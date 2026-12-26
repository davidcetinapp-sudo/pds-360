-- ============================================================
-- HALLAZGOS CON RESPONSABLE DESDE QUE NACEN
-- Las inspecciones de kit crean hallazgos (Adquirir / Cambiar) sin responsable, y nadie lo asignaba
-- después (52 de 52 abiertos sin responsable). Ahora la app pide el responsable al guardar una
-- inspección con hallazgos y estas funciones lo guardan (campo responsable_hallazgos del envío).
-- Al editar, si no llega responsable se conserva el que ya tenía.
-- ============================================================

CREATE OR REPLACE FUNCTION public.guardar_inspeccion_kit(p jsonb)
 RETURNS uuid
 LANGUAGE plpgsql
 SET search_path TO 'public'
AS $function$
declare
  v_id   uuid := (p->>'id')::uuid;
  v_kit  uuid := (p->>'kit_id')::uuid;
  v_fec  date := (p->>'fecha')::date;
  v_lug  text := p->>'lugar';
  v_cod  text;
  e      jsonb;
begin
  if exists (select 1 from public.inspecciones_kit where id = v_id) then
    return v_id;
  end if;
  select codigo into v_cod from public.kits where id = v_kit;
  if v_cod is null then raise exception 'El kit no existe'; end if;

  insert into public.inspecciones_kit (id, kit_id, fecha, nombre_registra, proyecto, lugar, elementos, observaciones, firma_inspector)
  values (v_id, v_kit, v_fec, p->>'nombre_registra', p->>'proyecto', v_lug, p->'elementos', nullif(p->>'observaciones',''), p->>'firma_inspector');

  for e in select * from jsonb_array_elements(p->'elementos') loop
    if e->>'conclusion' in ('Adquirir','Cambiar') then
      insert into public.hallazgos (origen, inspeccion_id, kit_id, fecha, punto, elemento, descripcion, accion, fecha_compromiso, responsable)
      values ('kit_ambiental', v_id, v_kit, v_fec, v_cod || ' · ' || v_lug, e->>'clave',
              (e->>'conclusion') || ' ' || lower(e->>'nombre')
                || case when coalesce(e->>'observacion','') <> '' then ' — ' || (e->>'observacion') else '' end,
              e->>'conclusion', v_fec + 7, nullif(trim(p->>'responsable_hallazgos'), ''))
      on conflict do nothing;
    end if;
  end loop;
  return v_id;
end $function$;

CREATE OR REPLACE FUNCTION public.editar_inspeccion_kit(p jsonb)
 RETURNS uuid
 LANGUAGE plpgsql
 SET search_path TO 'public'
AS $function$
declare
  v_id   uuid := (p->>'id')::uuid;
  v_fec  date := (p->>'fecha')::date;
  v_lug  text := p->>'lugar';
  v_dueno uuid; v_kit uuid; v_cod text;
  v_claves text[];
  e      jsonb;
  v_desc text;
begin
  select usuario_id, kit_id into v_dueno, v_kit from public.inspecciones_kit where id = v_id;
  if v_kit is null then raise exception 'La inspección no existe o ya fue eliminada'; end if;
  if not (coalesce(auth.uid() = v_dueno, false) or coalesce(get_my_role() in ('admin','lider'), false)) then
    raise exception 'Solo quien hizo la inspección, un líder o un administrador puede editarla';
  end if;
  select codigo into v_cod from public.kits where id = v_kit;

  update public.inspecciones_kit set
    fecha = v_fec, nombre_registra = p->>'nombre_registra', proyecto = p->>'proyecto', lugar = v_lug,
    elementos = p->'elementos', observaciones = nullif(p->>'observaciones',''),
    firma_inspector = p->>'firma_inspector',
    firma_jefe = null, firma_jefe_nombre = null, firma_hse = null, firma_hse_nombre = null
  where id = v_id;
  if not found then raise exception 'No tienes permiso para editar esta inspección'; end if;

  select coalesce(array_agg(x->>'clave'), '{}') into v_claves
    from jsonb_array_elements(p->'elementos') x where x->>'conclusion' in ('Adquirir','Cambiar');

  delete from public.hallazgos
   where inspeccion_id = v_id and estado = 'abierto' and not (elemento = any(v_claves));

  for e in select * from jsonb_array_elements(p->'elementos') loop
    if e->>'conclusion' in ('Adquirir','Cambiar') then
      v_desc := (e->>'conclusion') || ' ' || lower(e->>'nombre')
                || case when coalesce(e->>'observacion','') <> '' then ' — ' || (e->>'observacion') else '' end;
      update public.hallazgos set fecha = v_fec, punto = v_cod || ' · ' || v_lug, descripcion = v_desc, accion = e->>'conclusion',
             responsable = coalesce(nullif(trim(p->>'responsable_hallazgos'), ''), responsable)
       where inspeccion_id = v_id and elemento = e->>'clave' and estado = 'abierto';
      insert into public.hallazgos (origen, inspeccion_id, kit_id, fecha, punto, elemento, descripcion, accion, fecha_compromiso, responsable)
      values ('kit_ambiental', v_id, v_kit, v_fec, v_cod || ' · ' || v_lug, e->>'clave', v_desc, e->>'conclusion', v_fec + 7, nullif(trim(p->>'responsable_hallazgos'), ''))
      on conflict do nothing;
    end if;
  end loop;
  return v_id;
end $function$;
