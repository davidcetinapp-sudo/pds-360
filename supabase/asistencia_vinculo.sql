-- ============================================================
-- ASISTENCIA LIGADA AL REPORTE
-- ------------------------------------------------------------
-- Problema: al enviar el reporte del día, la app liga la asistencia de la especialidad a ese
-- reporte. Pero la regla de la base solo deja actualizar filas propias: si la asistencia la tomó
-- otra persona, el cambio no se hacía y nadie se enteraba. Esa asistencia no salía en informes
-- ni en el tablero (1.309 registros).
--
-- 1. Función vincular_asistencia: liga la asistencia al reporte desde la base, con control:
--    solo quien hizo el reporte (o un administrador / líder), solo filas de esa misma fecha y que no
--    estén ligadas a otro reporte. Devuelve cuántas filas ligó, para avisar si faltó alguna.
-- 2. Recuperación: la asistencia sin reporte de días en que la especialidad sí envió reporte se
--    liga al primer reporte de ese día (como lo hace la app). Queda un respaldo para deshacer.
-- Es seguro re-ejecutarlo.
-- ============================================================

create or replace function public.vincular_asistencia(p_reporte uuid, p_presentes uuid[], p_ausentes uuid[], p_horas numeric)
returns integer
language plpgsql security definer
set search_path = public
as $$
declare r public.reportes_avance; n1 int := 0; n2 int := 0;
begin
  select * into r from public.reportes_avance where id = p_reporte;
  if not found then raise exception 'El reporte no existe'; end if;
  if r.usuario_id is distinct from auth.uid() and coalesce(public.get_my_role(), '') not in ('admin', 'lider') then
    raise exception 'Solo quien hizo el reporte puede ligar la asistencia' using errcode = '42501';
  end if;
  if coalesce(array_length(p_presentes, 1), 0) > 0 then
    update public.asistencia_real set reporte_id = p_reporte, horas_trabajadas = p_horas
    where id = any(p_presentes) and fecha = r.fecha and (reporte_id is null or reporte_id = p_reporte);
    get diagnostics n1 = row_count;
  end if;
  if coalesce(array_length(p_ausentes, 1), 0) > 0 then
    update public.asistencia_real set reporte_id = p_reporte, horas_trabajadas = 0
    where id = any(p_ausentes) and fecha = r.fecha and (reporte_id is null or reporte_id = p_reporte);
    get diagnostics n2 = row_count;
  end if;
  return n1 + n2;
end;
$$;
revoke execute on function public.vincular_asistencia(uuid, uuid[], uuid[], numeric) from public, anon;
grant execute on function public.vincular_asistencia(uuid, uuid[], uuid[], numeric) to authenticated;

-- Respaldo (solo lectura para el servidor) y recuperación
create table if not exists public.respaldo_vinculo_asistencia (
  asistencia_id uuid primary key, reporte_id uuid not null, ligado_en timestamptz not null default now()
);
alter table public.respaldo_vinculo_asistencia enable row level security;

with candidatos as (
  select a.id,
    (select r.id from public.reportes_avance r join public.especialidades_actividades e2 on e2.id = r.especialidad_id
      where r.fecha = a.fecha and lower(trim(e2.especialidad_es)) = lower(trim(e.especialidad_es))
      order by r.created_at limit 1) rid
  from public.asistencia_real a
  join public.actividades_programadas p on p.id = a.actividad_id
  join public.especialidades_actividades e on e.id = p.especialidad_id
  where a.reporte_id is null and a.fecha < current_date - 2
),
ligados as (
  update public.asistencia_real a set reporte_id = c.rid
  from candidatos c where c.id = a.id and c.rid is not null
  returning a.id, a.reporte_id
)
insert into public.respaldo_vinculo_asistencia (asistencia_id, reporte_id)
select id, reporte_id from ligados
on conflict (asistencia_id) do nothing;

-- Para deshacer la recuperación:
--   update public.asistencia_real a set reporte_id = null
--   from public.respaldo_vinculo_asistencia b where b.asistencia_id = a.id and a.reporte_id = b.reporte_id;
