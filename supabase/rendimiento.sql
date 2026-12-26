-- ============================================================
-- RENDIMIENTO Y AJUSTES DE SEGURIDAD (sin cambiar lo que cada rol puede hacer)
-- ------------------------------------------------------------
-- 1. Índices repetidos: se borran los duplicados.
-- 2. Índices en las columnas que unen las tablas grandes (reporte, programación, actividad).
-- 3. Reglas (RLS) que llamaban auth.uid() / get_my_role() una vez POR FILA: se envuelven en
--    (select …) para que Postgres las calcule una sola vez por consulta. Mismo resultado, más rápido.
-- 4. get_my_role(): sin ejecución para usuarios sin sesión.
-- Es seguro re-ejecutarlo.
-- ============================================================

-- 1) Duplicados (los originales idx_* se conservan)
drop index if exists public.avance_diario_actividad_idx;
drop index if exists public.avance_diario_fecha_idx;
drop index if exists public.reportes_avance_fecha_idx;

-- 2) Llaves foráneas más consultadas
create index if not exists asistencia_real_reporte_idx      on public.asistencia_real (reporte_id);
create index if not exists asistencia_real_actividad_idx    on public.asistencia_real (actividad_id);
create index if not exists avance_diario_reporte_idx        on public.avance_diario (reporte_id);
create index if not exists personal_asignado_actprog_idx    on public.personal_asignado (actividad_programada_id);
create index if not exists act_prog_programacion_idx        on public.actividades_programadas (programacion_id);
create index if not exists act_prog_especialidad_fecha_idx  on public.actividades_programadas (especialidad_id, fecha);
create index if not exists reportes_avance_esp_idx          on public.reportes_avance (especialidad_id);
create index if not exists suspensiones_clima_reporte_idx   on public.suspensiones_clima (reporte_id);
create index if not exists incidentes_seg_reporte_idx       on public.incidentes_seg (reporte_id);
create index if not exists novedades_maq_reporte_idx        on public.novedades_maquinaria (reporte_id);
create index if not exists act_adic_reporte_idx             on public.actividades_adicionales_reporte (reporte_id);
create index if not exists aprobacion_informes_reporte_idx  on public.aprobacion_informes (reporte_id);
create index if not exists notificaciones_usuario_idx       on public.notificaciones (usuario_id);
create index if not exists inspecciones_kit_kit_idx         on public.inspecciones_kit (kit_id);
create index if not exists hallazgos_kit_idx                on public.hallazgos (kit_id);

-- 3) auth.uid() / get_my_role() una vez por consulta
do $$
declare
  r record; q text; c text; q2 text; c2 text;
  envolver constant text := '(?<!select )(auth\.uid\(\)|get_my_role\(\))';
begin
  for r in select schemaname, tablename, policyname, qual, with_check from pg_policies where schemaname = 'public' loop
    q := r.qual; c := r.with_check;
    q2 := case when q is null then null else regexp_replace(q, envolver, '(select \1)', 'gi') end;
    c2 := case when c is null then null else regexp_replace(c, envolver, '(select \1)', 'gi') end;
    if q2 is distinct from q or c2 is distinct from c then
      execute format('alter policy %I on %I.%I', r.policyname, r.schemaname, r.tablename)
        || case when q2 is not null then format(' using (%s)', q2) else '' end
        || case when c2 is not null then format(' with check (%s)', c2) else '' end;
    end if;
  end loop;
end $$;

-- 4) Sin ejecución pública
revoke execute on function public.get_my_role() from public, anon;
grant execute on function public.get_my_role() to authenticated;
