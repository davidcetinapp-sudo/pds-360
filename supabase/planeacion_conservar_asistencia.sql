-- ============================================================
-- AL VOLVER A GUARDAR LA PLANEACIÓN, LA ASISTENCIA NO SE PIERDE
-- ------------------------------------------------------------
-- Problema: Planear guarda creando de nuevo todas las actividades del día y borrando las
-- anteriores. La asistencia ya tomada quedaba apuntando a actividades borradas (sin especialidad,
-- nadie la podía editar) y el personal adicional del almuerzo se borraba. Pasó el 21, 22, 26 y 28
-- de diciembre.
-- Solución: antes de borrar una actividad, su asistencia y su personal adicional pasan a la
-- actividad nueva equivalente del mismo día y de la misma planeación:
--   la que tiene planeada a esa persona (o donde es líder), y si hay varias, la de la misma
--   actividad, área y líder. Si no hay equivalente, se deja como estaba (el reporte lo avisa).
-- Es seguro re-ejecutarlo.
-- ============================================================

create or replace function public.actividad_nueva_para(p_old public.actividades_programadas, p_doc text)
returns uuid
language sql stable security definer set search_path = public as $$
  select n.id
    from public.actividades_programadas n
    left join public.lideres l on l.id = n.lider_id
   where n.fecha = p_old.fecha and n.id <> p_old.id
     and n.programacion_id is not distinct from p_old.programacion_id
     and n.created_at > p_old.created_at
     and (
       (p_doc is not null and (exists (select 1 from public.personal_asignado pa
                                        where pa.actividad_programada_id = n.id and trim(pa.documento_personal) = trim(p_doc))
                               or trim(l.documento) = trim(p_doc)))
       or (n.actividad_id = p_old.actividad_id and n.lider_id is not distinct from p_old.lider_id)
     )
   order by
     (p_doc is not null and (exists (select 1 from public.personal_asignado pa
                                      where pa.actividad_programada_id = n.id and trim(pa.documento_personal) = trim(p_doc))
                             or trim(l.documento) = trim(p_doc))) desc,
     (n.actividad_id = p_old.actividad_id) desc,
     (n.area_id is not distinct from p_old.area_id) desc,
     (n.lider_id is not distinct from p_old.lider_id) desc,
     n.created_at desc
   limit 1;
$$;
revoke execute on function public.actividad_nueva_para(public.actividades_programadas, text) from public, anon, authenticated;

create or replace function public.actividad_conservar_asistencia() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  update public.asistencia_real a
     set actividad_id = x.nueva
    from (select r.id, public.actividad_nueva_para(old, r.documento_personal) nueva
            from public.asistencia_real r where r.actividad_id = old.id) x
   where a.id = x.id and x.nueva is not null;
  update public.almuerzos_adicionales a
     set actividad_id = x.nueva
    from (select r.id, public.actividad_nueva_para(old, null) nueva
            from public.almuerzos_adicionales r where r.actividad_id = old.id) x
   where a.id = x.id and x.nueva is not null;
  return old;
end;
$$;
revoke execute on function public.actividad_conservar_asistencia() from public, anon, authenticated;
drop trigger if exists actividad_conservar_asistencia on public.actividades_programadas;
create trigger actividad_conservar_asistencia before delete on public.actividades_programadas
  for each row execute function public.actividad_conservar_asistencia();
