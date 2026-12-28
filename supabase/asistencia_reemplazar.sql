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

-- ¿La persona está planeada (o es líder) en esa actividad? ¿En alguna actividad del día?
create or replace function public.asis_planeado_en(p_doc text, p_act uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select exists(select 1 from public.personal_asignado pa where pa.actividad_programada_id = p_act and trim(pa.documento_personal) = trim(p_doc))
      or exists(select 1 from public.actividades_programadas ap join public.lideres l on l.id = ap.lider_id where ap.id = p_act and trim(l.documento) = trim(p_doc));
$$;
create or replace function public.asis_planeado_dia(p_doc text, p_fecha date) returns boolean
language sql stable security definer set search_path = public as $$
  select exists(select 1 from public.personal_asignado pa join public.actividades_programadas ap on ap.id = pa.actividad_programada_id
                 where ap.fecha = p_fecha and trim(pa.documento_personal) = trim(p_doc))
      or exists(select 1 from public.actividades_programadas ap join public.lideres l on l.id = ap.lider_id where ap.fecha = p_fecha and trim(l.documento) = trim(p_doc));
$$;
revoke execute on function public.asis_planeado_en(text, uuid) from public, anon;
revoke execute on function public.asis_planeado_dia(text, date) from public, anon;
grant execute on function public.asis_planeado_en(text, uuid) to authenticated;
grant execute on function public.asis_planeado_dia(text, date) to authenticated;

create or replace function public.reemplazar_asistencia(p_fecha date, p_actividades uuid[], p_filas jsonb)
returns integer
language plpgsql security definer
set search_path = public
as $$
declare n integer := 0; f jsonb; v_docs text[];
begin
  if auth.uid() is null or coalesce(public.get_my_role(), '') in ('', 'visualizador', 'cliente') then
    raise exception 'No tienes permiso para registrar asistencia' using errcode = '42501';
  end if;
  if exists (select 1 from unnest(p_actividades) a
             where not exists (select 1 from public.actividades_programadas ap where ap.id = a and ap.fecha = p_fecha)) then
    raise exception 'Hay actividades que no son de esta fecha';
  end if;
  -- Qué se reemplaza (solo lo aún no enviado de ese día):
  --  · de las personas que se guardan ahora: sus filas en estas actividades y las de un "cambio de
  --    actividad" anterior (actividad donde no estaban planeadas);
  --  · filas huérfanas en estas actividades (persona que ya no está planeada en ninguna actividad del día).
  -- NO se borra a quien otra especialidad pasó a estas actividades con "cambio de actividad".
  select coalesce(array_agg(distinct trim(x->>'documento_personal')), '{}') into v_docs
    from jsonb_array_elements(coalesce(p_filas, '[]'::jsonb)) x;
  delete from public.asistencia_real r
   where r.fecha = p_fecha and r.reporte_id is null
     and (
       (r.actividad_id = any(p_actividades)
         and (trim(r.documento_personal) = any(v_docs) or not public.asis_planeado_dia(r.documento_personal, p_fecha)))
       or (trim(r.documento_personal) = any(v_docs) and not (r.actividad_id = any(p_actividades))
         and not public.asis_planeado_en(r.documento_personal, r.actividad_id))
     );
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

-- ============================================================
-- PROTECCIÓN CONTRA VERSIONES VIEJAS DE LA APP
-- ------------------------------------------------------------
-- El 28 de diciembre un teléfono con la app abierta desde antes de la actualización volvió a
-- guardar la asistencia del 27: borró los almuerzos y repitió la de Forestal (ya enviada).
-- Este control en la base lo evita, venga de donde venga el guardado:
--  1. Si la persona ya está en el reporte enviado para esa actividad, no se vuelve a insertar.
--  2. Si asistió y llega sin almuerzo, conserva el almuerzo que ya tenía ese día.
-- ============================================================
create or replace function public.asistencia_proteger() returns trigger
language plpgsql security definer set search_path = public as $$
declare v record;
begin
  if new.reporte_id is null and exists (
       select 1 from public.asistencia_real b
        where b.fecha = new.fecha and b.actividad_id = new.actividad_id and b.reporte_id is not null
          and trim(b.documento_personal) = trim(new.documento_personal)) then
    return null;
  end if;
  if new.asistio and (new.almuerzo_lugar1 is null or new.almuerzo_lugar2 is null) then
    select b.almuerzo_lugar1, b.almuerzo_lugar2, b.almuerzo_recibe, b.almuerzo_recibe_doc, b.almuerzo_en into v
      from public.asistencia_real b
     where b.fecha = new.fecha and trim(b.documento_personal) = trim(new.documento_personal)
       and b.almuerzo_lugar1 is not null and b.almuerzo_lugar2 is not null
     order by (b.actividad_id = new.actividad_id) desc, b.almuerzo_en nulls last
     limit 1;
    if found then
      new.almuerzo_lugar1 := v.almuerzo_lugar1; new.almuerzo_lugar2 := v.almuerzo_lugar2;
      new.almuerzo_recibe := v.almuerzo_recibe; new.almuerzo_recibe_doc := v.almuerzo_recibe_doc;
      new.almuerzo_en := v.almuerzo_en;
    end if;
  end if;
  return new;
end;
$$;
revoke execute on function public.asistencia_proteger() from public, anon, authenticated;
drop trigger if exists asistencia_proteger on public.asistencia_real;
create trigger asistencia_proteger before insert on public.asistencia_real
  for each row execute function public.asistencia_proteger();
