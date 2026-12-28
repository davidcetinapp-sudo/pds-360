-- ============================================================
-- GUARDAR ASISTENCIA SIN DUPLICADOS
-- ------------------------------------------------------------
-- Problema: al guardar, la app insertaba las filas nuevas y después borraba las anteriores.
-- Si las anteriores las había guardado OTRA persona, la regla de la base no dejaba borrarlas
-- y no avisaba: la asistencia quedaba repetida (pasó con Forestal el 27 de diciembre).
-- reemplazar_asistencia hace las dos cosas juntas en la base: borra la asistencia aún no enviada
-- de esas actividades y fecha, e inserta la nueva. Lo ya ligado a un reporte no se toca.
-- Es seguro re-ejecutarlo.
-- ============================================================

create or replace function public.reemplazar_asistencia(p_fecha date, p_actividades uuid[], p_filas jsonb)
returns integer
language plpgsql security definer
set search_path = public
as $$
declare n integer := 0; f jsonb;
begin
  if auth.uid() is null or coalesce(public.get_my_role(), '') in ('', 'visualizador', 'cliente') then
    raise exception 'No tienes permiso para registrar asistencia' using errcode = '42501';
  end if;
  if exists (select 1 from unnest(p_actividades) a
             where not exists (select 1 from public.actividades_programadas ap where ap.id = a and ap.fecha = p_fecha)) then
    raise exception 'Hay actividades que no son de esta fecha';
  end if;
  delete from public.asistencia_real
   where fecha = p_fecha and actividad_id = any(p_actividades) and reporte_id is null;
  for f in select * from jsonb_array_elements(coalesce(p_filas, '[]'::jsonb)) loop
    if not ((f->>'actividad_id')::uuid = any(p_actividades)) then
      -- Cambio de actividad: la persona pasa a otra actividad del mismo día.
      if not exists (select 1 from public.actividades_programadas ap where ap.id = (f->>'actividad_id')::uuid and ap.fecha = p_fecha) then
        raise exception 'Asistencia con una actividad que no es de esta fecha';
      end if;
    end if;
    insert into public.asistencia_real (fecha, usuario_id, personal_id, documento_personal, actividad_id, asistio, motivo_ausencia, novedad,
      almuerzo_lugar1, almuerzo_lugar2, almuerzo_recibe, almuerzo_recibe_doc, almuerzo_en)
    values (p_fecha, auth.uid(), nullif(f->>'personal_id', '')::uuid, f->>'documento_personal', (f->>'actividad_id')::uuid,
      coalesce((f->>'asistio')::boolean, true), nullif(f->>'motivo_ausencia', ''), nullif(f->>'novedad', ''),
      nullif(f->>'almuerzo_lugar1', ''), nullif(f->>'almuerzo_lugar2', ''), nullif(f->>'almuerzo_recibe', ''),
      nullif(f->>'almuerzo_recibe_doc', ''), nullif(f->>'almuerzo_en', '')::timestamptz);
    n := n + 1;
  end loop;
  return n;
end;
$$;
revoke execute on function public.reemplazar_asistencia(date, uuid[], jsonb) from public, anon;
grant execute on function public.reemplazar_asistencia(date, uuid[], jsonb) to authenticated;
