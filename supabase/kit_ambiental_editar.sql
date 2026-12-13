-- Inspección Kit Ambiental: editar y eliminar inspecciones; eliminar kits sin inspecciones.
-- Idempotente. Se aplica después de kit_ambiental.sql.
-- Quién puede: la persona que hizo la inspección (o registró el kit), o admin / líder.

-- ── Eliminar inspección (sus hallazgos se borran en cascada) ─────────
drop policy if exists insp_kit_delete on public.inspecciones_kit;
create policy insp_kit_delete on public.inspecciones_kit for delete to authenticated
  using (auth.uid() = usuario_id or get_my_role() in ('admin','lider'));

-- ── Kits: el borrado solo para quien lo registró o admin / líder ─────
-- (un kit con inspecciones no se puede borrar: la llave es "on delete restrict"; se retira)
drop policy if exists kits_write on public.kits;
drop policy if exists kits_insert on public.kits;
create policy kits_insert on public.kits for insert to authenticated
  with check (get_my_role() in ('admin','lider','tecnico'));
drop policy if exists kits_update on public.kits;
create policy kits_update on public.kits for update to authenticated
  using (get_my_role() in ('admin','lider','tecnico'))
  with check (get_my_role() in ('admin','lider','tecnico'));
drop policy if exists kits_delete on public.kits;
create policy kits_delete on public.kits for delete to authenticated
  using (get_my_role() in ('admin','lider') or (auth.uid() = creado_por and get_my_role() = 'tecnico'));

-- ── Editar inspección + ajustar sus hallazgos en una transacción ─────
-- • Actualiza los datos, elementos, observaciones y firma de quien inspecciona.
-- • Las firmas del jefe de área y HSE se borran: firmaron otro contenido.
-- • Hallazgos abiertos: se borran los que ya no aplican, se actualizan los que siguen
--   y se crean los nuevos. Los hallazgos cerrados no se tocan.
create or replace function public.editar_inspeccion_kit(p jsonb) returns uuid
language plpgsql security invoker as $$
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
      update public.hallazgos set fecha = v_fec, punto = v_cod || ' · ' || v_lug, descripcion = v_desc, accion = e->>'conclusion'
       where inspeccion_id = v_id and elemento = e->>'clave' and estado = 'abierto';
      insert into public.hallazgos (origen, inspeccion_id, kit_id, fecha, punto, elemento, descripcion, accion, fecha_compromiso)
      values ('kit_ambiental', v_id, v_kit, v_fec, v_cod || ' · ' || v_lug, e->>'clave', v_desc, e->>'conclusion', v_fec + 7)
      on conflict do nothing;
    end if;
  end loop;
  return v_id;
end $$;
