-- ============================================================
-- ALMUERZOS ADICIONALES: personal que no está en la planeación
-- ------------------------------------------------------------
-- Ej.: asignan dos volquetas y hay que pedir el almuerzo de sus conductores sin saber quiénes son.
-- Cada grupo (actividad planeada del día) puede agregar filas con una descripción, la cantidad
-- y las mismas tres listas: Lugar, Lugar a detalle y Quién recibe.
-- No cuentan como asistencia: solo suman en el consolidado de almuerzos.
-- Se guardan con guardar_almuerzos_adicionales (reemplaza las del grupo en una sola operación).
-- Es seguro re-ejecutarlo.
-- ============================================================

create table if not exists public.almuerzos_adicionales (
  id                  uuid primary key default gen_random_uuid(),
  fecha               date not null,
  actividad_id        uuid not null references public.actividades_programadas(id) on delete cascade,
  descripcion         text not null,
  cantidad            integer not null default 1 check (cantidad between 1 and 200),
  almuerzo_lugar1     text not null,
  almuerzo_lugar2     text not null,
  almuerzo_recibe     text,
  almuerzo_recibe_doc text not null,
  almuerzo_en         timestamptz not null default now(),
  usuario_id          uuid default auth.uid(),
  created_at          timestamptz not null default now()
);
create index if not exists almuerzos_adicionales_fecha_idx on public.almuerzos_adicionales (fecha);
create index if not exists almuerzos_adicionales_act_idx on public.almuerzos_adicionales (actividad_id);

alter table public.almuerzos_adicionales enable row level security;
drop policy if exists almuerzos_adicionales_lectura on public.almuerzos_adicionales;
create policy almuerzos_adicionales_lectura on public.almuerzos_adicionales for select to authenticated using (true);
-- Escritura solo por la función de abajo.

create or replace function public.guardar_almuerzos_adicionales(p_fecha date, p_actividades uuid[], p_filas jsonb)
returns integer
language plpgsql security definer
set search_path = public
as $$
declare n integer := 0; f jsonb;
begin
  if auth.uid() is null or coalesce(public.get_my_role(), '') in ('', 'visualizador', 'cliente') then
    raise exception 'No tienes permiso para registrar almuerzos' using errcode = '42501';
  end if;
  if exists (select 1 from unnest(p_actividades) a
             where not exists (select 1 from public.actividades_programadas ap where ap.id = a and ap.fecha = p_fecha)) then
    raise exception 'Hay actividades que no son de esta fecha';
  end if;
  delete from public.almuerzos_adicionales where fecha = p_fecha and actividad_id = any(p_actividades);
  for f in select * from jsonb_array_elements(coalesce(p_filas, '[]'::jsonb)) loop
    if not ((f->>'actividad_id')::uuid = any(p_actividades)) then
      raise exception 'Almuerzo adicional de una actividad que no se está guardando';
    end if;
    insert into public.almuerzos_adicionales (fecha, actividad_id, descripcion, cantidad, almuerzo_lugar1, almuerzo_lugar2, almuerzo_recibe, almuerzo_recibe_doc, almuerzo_en)
    values (p_fecha, (f->>'actividad_id')::uuid, coalesce(nullif(trim(f->>'descripcion'), ''), 'Personal adicional'),
            greatest(1, coalesce((f->>'cantidad')::int, 1)), f->>'almuerzo_lugar1', f->>'almuerzo_lugar2',
            nullif(f->>'almuerzo_recibe', ''), f->>'almuerzo_recibe_doc', coalesce((f->>'almuerzo_en')::timestamptz, now()));
    n := n + 1;
  end loop;
  return n;
end;
$$;
revoke execute on function public.guardar_almuerzos_adicionales(date, uuid[], jsonb) from public, anon;
grant execute on function public.guardar_almuerzos_adicionales(date, uuid[], jsonb) to authenticated;
