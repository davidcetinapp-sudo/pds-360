-- ════════════════════════════════════════════════════════════════════
-- Inspección Kit Ambiental (formato F-AM-517-12) · Ambiental → Inspecciones
--
-- Tablas:
--   kits                 la lista de kits: crece, baja y se mueve
--   kit_movimientos      historial de traslados de cada kit
--   inspecciones_kit     cada inspección diligenciada (los 14 elementos en `elementos`)
--   hallazgos            matriz de hallazgos con su cierre
--
-- Guardados de varias tablas: siempre por función transaccional (RPC):
--   guardar_inspeccion_kit(jsonb)  inspección + hallazgos (Adquirir / Cambiar), idempotente por id
--   trasladar_kit(...)             cambia el lugar del kit y deja el movimiento en el historial
--
-- Se puede ejecutar más de una vez sin dañar nada.
-- ════════════════════════════════════════════════════════════════════

create table if not exists public.kits (
  id              uuid primary key default gen_random_uuid(),
  codigo          text not null,
  lugar           text not null,
  area_id         uuid references public.areas(id) on delete set null,
  suelo           text not null default 'natural' check (suelo in ('impermeabilizado','natural')),
  mantenimiento   boolean not null default false,
  frecuencia_mes  int not null default 1 check (frecuencia_mes between 1 and 4),
  activo          boolean not null default true,
  retirado_en     date,
  retiro_motivo   text,
  creado_por      uuid references auth.users(id) on delete set null default auth.uid(),
  created_at      timestamptz not null default now(),
  updated_at      timestamptz not null default now()
);
create unique index if not exists kits_codigo_uk on public.kits (upper(trim(codigo)));

create table if not exists public.kit_movimientos (
  id          uuid primary key default gen_random_uuid(),
  kit_id      uuid not null references public.kits(id) on delete cascade,
  desde       text,
  hacia       text not null,
  desde_area  uuid references public.areas(id) on delete set null,
  hacia_area  uuid references public.areas(id) on delete set null,
  fecha       date not null default current_date,
  motivo      text,
  usuario_id  uuid references auth.users(id) on delete set null default auth.uid(),
  created_at  timestamptz not null default now()
);
create index if not exists kit_mov_kit_idx on public.kit_movimientos (kit_id, fecha desc);

create table if not exists public.inspecciones_kit (
  id                 uuid primary key,              -- lo genera el teléfono: así un reenvío sin señal no duplica
  kit_id             uuid not null references public.kits(id) on delete restrict,
  fecha              date not null,
  nombre_registra    text not null,
  proyecto           text not null,
  lugar              text not null,                 -- el lugar que tenía el kit ese día
  elementos          jsonb not null,                -- [{clave, estado, conclusion, observacion}] × 14
  observaciones      text,
  firma_inspector    text,                          -- imagen PNG (data URL)
  firma_jefe         text,
  firma_jefe_nombre  text,
  firma_hse          text,
  firma_hse_nombre   text,
  usuario_id         uuid references auth.users(id) on delete set null default auth.uid(),
  created_at         timestamptz not null default now(),
  updated_at         timestamptz not null default now()
);
create index if not exists insp_kit_fecha_idx on public.inspecciones_kit (fecha desc);
create index if not exists insp_kit_kit_idx on public.inspecciones_kit (kit_id, fecha desc);

create table if not exists public.hallazgos (
  id                uuid primary key default gen_random_uuid(),
  origen            text not null default 'kit_ambiental',
  inspeccion_id     uuid references public.inspecciones_kit(id) on delete cascade,
  kit_id            uuid references public.kits(id) on delete set null,
  fecha             date not null,
  punto             text not null,
  elemento          text,
  descripcion       text not null,
  accion            text,                           -- Adquirir / Cambiar
  responsable       text,
  fecha_compromiso  date,
  estado            text not null default 'abierto' check (estado in ('abierto','cerrado')),
  cierre_fecha      date,
  cierre_obs        text,
  cierre_evidencia  text,                           -- foto (data URL comprimida)
  cerrado_por       uuid references auth.users(id) on delete set null,
  usuario_id        uuid references auth.users(id) on delete set null default auth.uid(),
  created_at        timestamptz not null default now(),
  updated_at        timestamptz not null default now()
);
create index if not exists hallazgos_estado_idx on public.hallazgos (estado, fecha_compromiso);
create unique index if not exists hallazgos_insp_elem_uk on public.hallazgos (inspeccion_id, elemento) where inspeccion_id is not null;

-- ── Permisos (RLS) ───────────────────────────────────────────────────
-- Ver: todos los usuarios con sesión. Escribir: admin, líder y técnico.
-- Las firmas del jefe de área y HSE las pueden poner también gerencia.
alter table public.kits             enable row level security;
alter table public.kit_movimientos  enable row level security;
alter table public.inspecciones_kit enable row level security;
alter table public.hallazgos        enable row level security;

drop policy if exists kits_select on public.kits;
create policy kits_select on public.kits for select to authenticated using (true);
drop policy if exists kits_write on public.kits;
create policy kits_write on public.kits for all to authenticated
  using (get_my_role() in ('admin','lider','tecnico'))
  with check (get_my_role() in ('admin','lider','tecnico'));

drop policy if exists kit_mov_select on public.kit_movimientos;
create policy kit_mov_select on public.kit_movimientos for select to authenticated using (true);
drop policy if exists kit_mov_insert on public.kit_movimientos;
create policy kit_mov_insert on public.kit_movimientos for insert to authenticated
  with check (get_my_role() in ('admin','lider','tecnico'));

drop policy if exists insp_kit_select on public.inspecciones_kit;
create policy insp_kit_select on public.inspecciones_kit for select to authenticated using (true);
drop policy if exists insp_kit_insert on public.inspecciones_kit;
create policy insp_kit_insert on public.inspecciones_kit for insert to authenticated
  with check (get_my_role() in ('admin','lider','tecnico'));
drop policy if exists insp_kit_update on public.inspecciones_kit;
create policy insp_kit_update on public.inspecciones_kit for update to authenticated
  using (auth.uid() = usuario_id or get_my_role() in ('admin','lider','gerencia'))
  with check (auth.uid() = usuario_id or get_my_role() in ('admin','lider','gerencia'));
drop policy if exists insp_kit_delete on public.inspecciones_kit;
create policy insp_kit_delete on public.inspecciones_kit for delete to authenticated
  using (get_my_role() = 'admin');

drop policy if exists hallazgos_select on public.hallazgos;
create policy hallazgos_select on public.hallazgos for select to authenticated using (true);
drop policy if exists hallazgos_write on public.hallazgos;
create policy hallazgos_write on public.hallazgos for all to authenticated
  using (get_my_role() in ('admin','lider','tecnico'))
  with check (get_my_role() in ('admin','lider','tecnico'));

-- ── updated_at ───────────────────────────────────────────────────────
create or replace function public.tocar_updated_at() returns trigger
language plpgsql as $$ begin new.updated_at := now(); return new; end $$;
drop trigger if exists kits_updated on public.kits;
create trigger kits_updated before update on public.kits for each row execute function public.tocar_updated_at();
drop trigger if exists insp_kit_updated on public.inspecciones_kit;
create trigger insp_kit_updated before update on public.inspecciones_kit for each row execute function public.tocar_updated_at();
drop trigger if exists hallazgos_updated on public.hallazgos;
create trigger hallazgos_updated before update on public.hallazgos for each row execute function public.tocar_updated_at();

-- ── Guardar inspección + hallazgos en una sola transacción ───────────
-- Recibe la inspección completa. Si ya existe ese id (reenvío desde la cola sin señal), no duplica.
-- Cada elemento con conclusión Adquirir o Cambiar abre un hallazgo en la matriz.
-- security invoker: se aplican las mismas políticas RLS del usuario.
create or replace function public.guardar_inspeccion_kit(p jsonb) returns uuid
language plpgsql security invoker as $$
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
      insert into public.hallazgos (origen, inspeccion_id, kit_id, fecha, punto, elemento, descripcion, accion, fecha_compromiso)
      values ('kit_ambiental', v_id, v_kit, v_fec, v_cod || ' · ' || v_lug, e->>'clave',
              (e->>'conclusion') || ' ' || lower(e->>'nombre')
                || case when coalesce(e->>'observacion','') <> '' then ' — ' || (e->>'observacion') else '' end,
              e->>'conclusion', v_fec + 7)
      on conflict do nothing;
    end if;
  end loop;
  return v_id;
end $$;

-- ── Trasladar un kit: cambia su lugar y deja el movimiento ───────────
create or replace function public.trasladar_kit(p_kit uuid, p_hacia text, p_hacia_area uuid, p_fecha date, p_motivo text)
returns void language plpgsql security invoker as $$
declare k public.kits%rowtype;
begin
  select * into k from public.kits where id = p_kit for update;
  if not found then raise exception 'El kit no existe'; end if;
  if coalesce(trim(p_hacia),'') = '' then raise exception 'Falta el nuevo lugar'; end if;
  insert into public.kit_movimientos (kit_id, desde, hacia, desde_area, hacia_area, fecha, motivo)
  values (p_kit, k.lugar, trim(p_hacia), k.area_id, p_hacia_area, coalesce(p_fecha, current_date), nullif(trim(p_motivo),''));
  update public.kits set lugar = trim(p_hacia), area_id = p_hacia_area where id = p_kit;
end $$;

-- ── Registrar un kit nuevo con su primera ubicación en el historial ──
create or replace function public.registrar_kit(p jsonb) returns uuid
language plpgsql security invoker as $$
declare v_id uuid;
begin
  insert into public.kits (codigo, lugar, area_id, suelo, mantenimiento, frecuencia_mes)
  values (upper(trim(p->>'codigo')), trim(p->>'lugar'), nullif(p->>'area_id','')::uuid,
          coalesce(p->>'suelo','natural'), coalesce((p->>'mantenimiento')::boolean,false),
          coalesce((p->>'frecuencia_mes')::int,1))
  returning id into v_id;
  insert into public.kit_movimientos (kit_id, desde, hacia, hacia_area, fecha, motivo)
  values (v_id, null, trim(p->>'lugar'), nullif(p->>'area_id','')::uuid, current_date, 'Registro del kit');
  return v_id;
end $$;

grant execute on function public.guardar_inspeccion_kit(jsonb) to authenticated;
grant execute on function public.trasladar_kit(uuid, text, uuid, date, text) to authenticated;
grant execute on function public.registrar_kit(jsonb) to authenticated;
