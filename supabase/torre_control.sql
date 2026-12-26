-- ============================================================
-- TORRE DE CONTROL + permisos de lectura por rol
-- ------------------------------------------------------------
-- 1. Lectura para todos los usuarios con sesión en las tablas que hoy solo dejan ver lo propio
--    (avance, incidentes, suspensiones, novedades de maquinaria, fotos, adicionales, ítems).
--    Sin esto, un técnico solo ve su propio avance en informes y tablero, y gerencia o cliente no
--    ven nada: por eso muchos usuarios terminaron con rol de administrador.
--    Escribir sigue igual: lo propio, y administradores y líderes lo de todos.
-- 2. Función torre_control(desde, hasta, hoy): todos los indicadores de dirección calculados en la
--    base, en una sola consulta (exacta, sin el tope de 1.000 filas y rápida en el teléfono).
--    Corre con los permisos de quien la llama (security invoker).
-- Es seguro re-ejecutarlo.
-- ============================================================

do $$
declare t text;
begin
  foreach t in array array['avance_diario','incidentes_seg','suspensiones_clima','novedades_maquinaria',
                           'fotos_reporte','actividades_adicionales_reporte','ejecucion_items'] loop
    if to_regclass('public.'||t) is not null then
      execute format('drop policy if exists %I on public.%I', t||'_lectura', t);
      execute format('create policy %I on public.%I for select to authenticated using (true)', t||'_lectura', t);
    end if;
  end loop;
end $$;

create index if not exists avance_diario_actividad_idx on public.avance_diario (actividad_id);
create index if not exists avance_diario_fecha_idx     on public.avance_diario (fecha);
create index if not exists asistencia_real_fecha_idx   on public.asistencia_real (fecha);
create index if not exists reportes_avance_fecha_idx   on public.reportes_avance (fecha);
create index if not exists zodme_mov_fecha_idx         on public.zodme_movimientos (fecha);

create or replace function public.torre_control(p_desde date, p_hasta date, p_hoy date)
returns jsonb
language sql stable security invoker
set search_path = public
as $$
with
rech as (select distinct reporte_id from aprobacion_informes where estado = 'rechazado'),
reps as (
  select r.*, lower(trim(e.especialidad_es)) esp_k, trim(e.especialidad_es) esp
  from reportes_avance r left join especialidades_actividades e on e.id = r.especialidad_id
  where not exists (select 1 from rech x where x.reporte_id = r.id)
),
reps_r as (select * from reps where fecha between p_desde and p_hasta),
asis as (
  select a.fecha, a.asistio, coalesce(a.horas_trabajadas, 0) horas, r.esp_k
  from asistencia_real a left join reps r on r.id = a.reporte_id
  where a.fecha between p_desde and p_hasta
),
susp as (
  select s.fecha, coalesce(s.horas_perdidas, 0) horas, r.esp_k
  from suspensiones_clima s left join reps r on r.id = s.reporte_id
  where s.fecha between p_desde and p_hasta
),
zod as (select fecha, movimiento, coalesce(volumen_m3, 0) m3 from zodme_movimientos where fecha between p_desde and p_hasta),
metas as (
  select e.actividad_es actividad, trim(e.especialidad_es) esp, c.unidad_es unidad, c.meta_total meta,
         coalesce(c.acumulado_previo, 0) + coalesce((
           select sum(a.cantidad) from avance_diario a
           where a.actividad_id = c.actividad_id and lower(coalesce(a.unidad, '')) <> 'cualitativo'
             and not exists (select 1 from rech x where x.reporte_id = a.reporte_id)
         ), 0) acumulado,
         coalesce((
           select sum(a.cantidad) from avance_diario a
           where a.actividad_id = c.actividad_id and lower(coalesce(a.unidad, '')) <> 'cualitativo'
             and a.fecha between p_desde and p_hasta and not exists (select 1 from rech x where x.reporte_id = a.reporte_id)
         ), 0) en_rango
  from config_actividades c join especialidades_actividades e on e.id = c.actividad_id
  where c.tiene_meta and c.meta_total > 0 and coalesce(c.activo, true)
),
esp_hoy as (
  select lower(trim(e.especialidad_es)) esp_k, min(trim(e.especialidad_es)) esp
  from actividades_programadas p join especialidades_actividades e on e.id = p.especialidad_id
  where p.fecha = p_hoy group by 1
),
rep_hoy as (select esp_k, min(esp) esp, bool_or(estado = 'aprobado') aprobado from reps where fecha = p_hoy group by 1),
dias as (select generate_series(p_desde, p_hasta, interval '1 day')::date fecha)
select jsonb_build_object(
  'rango', jsonb_build_object(
    'reportes',        (select count(*) from reps_r),
    'aprobados',       (select count(*) from reps_r where estado = 'aprobado'),
    'presentes',       (select count(*) from asis where asistio),
    'ausentes',        (select count(*) from asis where asistio is false),
    'horas_trabajadas',(select coalesce(sum(horas), 0) from asis where asistio),
    'horas_perdidas',  (select coalesce(sum(horas), 0) from susp),
    'incidentes',      (select count(*) from incidentes_seg where fecha between p_desde and p_hasta and tipo <> 'sin_novedad'),
    'zodme_entrada',   (select coalesce(sum(m3), 0) from zod where movimiento = 'entrada'),
    'zodme_salida',    (select coalesce(sum(m3), 0) from zod where movimiento = 'salida'),
    'viajes',          (select count(*) from zod),
    'inspecciones_kit',(select count(*) from inspecciones_kit where fecha between p_desde and p_hasta)
  ),
  'global', jsonb_build_object(
    'hallazgos_abiertos', (select count(*) from hallazgos where coalesce(estado, 'abierto') <> 'cerrado'),
    'hallazgos_vencidos', (select count(*) from hallazgos where coalesce(estado, 'abierto') <> 'cerrado' and fecha_compromiso < p_hoy),
    'ultimo_accidente',   (select max(fecha) from incidentes_seg where tipo = 'accidente'),
    'ultimo_incidente',   (select max(fecha) from incidentes_seg where tipo in ('accidente', 'incidente')),
    'ultima_aprobacion',  (select max(fecha) from reportes_avance where estado = 'aprobado'),
    'por_aprobar',        (select count(*) from reps where estado <> 'aprobado' and fecha >= p_hoy - 30)
  ),
  'hoy', (select coalesce(jsonb_agg(jsonb_build_object(
            'esp', coalesce(h.esp, r.esp), 'programada', h.esp_k is not null,
            'reporte', case when r.esp_k is null then null when r.aprobado then 'aprobado' else 'enviado' end)
            order by coalesce(h.esp, r.esp)), '[]'::jsonb)
          from esp_hoy h full join rep_hoy r on r.esp_k = h.esp_k),
  'serie', (select jsonb_agg(jsonb_build_object(
              'fecha', d.fecha,
              'presentes', (select count(*) from asis a where a.fecha = d.fecha and a.asistio),
              'ausentes',  (select count(*) from asis a where a.fecha = d.fecha and a.asistio is false),
              'reportes',  (select count(*) from reps_r r where r.fecha = d.fecha),
              'horas_perdidas', (select coalesce(sum(horas), 0) from susp s where s.fecha = d.fecha),
              'zodme_m3',  (select coalesce(sum(m3), 0) from zod z where z.fecha = d.fecha)
            ) order by d.fecha) from dias d),
  'metas', (select coalesce(jsonb_agg(jsonb_build_object(
              'actividad', actividad, 'esp', esp, 'unidad', unidad, 'meta', meta, 'acumulado', acumulado,
              'en_rango', en_rango, 'pct', round(least(100, acumulado / meta * 100)::numeric, 1))
              order by acumulado / meta desc), '[]'::jsonb) from metas),
  'especialidades', (select coalesce(jsonb_agg(x order by x->>'esp'), '[]'::jsonb) from (
      select jsonb_build_object(
        'esp', min(r.esp),
        'reportes', count(*),
        'ultimo', max(r.fecha),
        'presentes', (select count(*) from asis a where a.esp_k = r.esp_k and a.asistio),
        'ausentes',  (select count(*) from asis a where a.esp_k = r.esp_k and a.asistio is false),
        'horas_perdidas', (select coalesce(sum(horas), 0) from susp s where s.esp_k = r.esp_k)
      ) x
      from reps_r r where r.esp_k is not null group by r.esp_k) q)
)
$$;

revoke execute on function public.torre_control(date, date, date) from public, anon;
grant execute on function public.torre_control(date, date, date) to authenticated;
