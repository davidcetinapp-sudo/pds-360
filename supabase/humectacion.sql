-- Ambiental · Registros · Humectación de vías (F-AM-509-12).
-- Traccar Client manda la ubicación de cada carrotanque todo el tiempo (también con la pantalla apagada);
-- el operador marca en PDS 360 Iniciar / Pausar / Se acabó el agua / Finalizar. Con eso se calculan
-- los tramos por vía y el agua repartida por tiempo.
-- Idempotente.

-- ── Catálogos ─────────────────────────────────────────────────────────────
create table if not exists public.hum_inspectores (
  id         uuid primary key default gen_random_uuid(),
  nombre     text not null,
  activo     boolean not null default true,
  orden      integer not null default 0,
  created_at timestamptz not null default now()
);
create unique index if not exists hum_inspectores_nombre_uk on public.hum_inspectores (lower(trim(nombre)));

create table if not exists public.hum_carrotanques (
  id           uuid primary key default gen_random_uuid(),
  placa        text not null,
  capacidad_m3 numeric(6,2) not null check (capacidad_m3 > 0),
  codigo       text not null,                       -- «Identificador del dispositivo» en Traccar Client
  activo       boolean not null default true,
  ult_ts       timestamptz,                         -- última ubicación recibida (para el mapa en vivo)
  ult_lat      double precision,
  ult_lon      double precision,
  ult_vel      real,                                -- km/h
  ult_bateria  real,
  ult_fuente   text,
  created_at   timestamptz not null default now()
);
create unique index if not exists hum_carrotanques_codigo_uk on public.hum_carrotanques (upper(trim(codigo)));
create unique index if not exists hum_carrotanques_placa_uk on public.hum_carrotanques (upper(replace(placa,' ','')));

-- Plano de vías. Cada vía guarda sus líneas en CTM12 (EPSG:9377): [[[E,N],…],…].
-- Los recorridos guardan el nombre y color de la vía del momento: cambiar el plano no los altera.
create table if not exists public.hum_vias (
  id         uuid primary key default gen_random_uuid(),
  nombre     text not null,
  capa       text,
  color      text not null default '#1f6fd1',
  lineas     jsonb not null,
  longitud_m numeric(10,1),
  activo     boolean not null default true,
  orden      integer not null default 0,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

-- ── Ubicaciones ───────────────────────────────────────────────────────────
create table if not exists public.hum_posiciones (
  id             bigint generated always as identity primary key,
  carrotanque_id uuid not null references public.hum_carrotanques(id) on delete cascade,
  ts             timestamptz not null,
  lat            double precision not null,
  lon            double precision not null,
  velocidad      real,          -- km/h
  rumbo          real,
  precision_m    real,
  bateria        real,
  fuente         text not null default 'traccar' check (fuente in ('traccar','app')),
  recibido       timestamptz not null default now()
);
create unique index if not exists hum_posiciones_uk on public.hum_posiciones (carrotanque_id, ts, fuente);
create index if not exists hum_posiciones_ts on public.hum_posiciones (ts);

-- ── Recorridos ────────────────────────────────────────────────────────────
create table if not exists public.hum_recorridos (
  id             uuid primary key,                  -- lo genera el teléfono: un reenvío nunca duplica
  fecha          date not null,
  inspector      text not null,
  carrotanque_id uuid references public.hum_carrotanques(id) on delete set null,
  placa          text not null,
  capacidad_m3   numeric(6,2) not null,
  clima          text check (clima in ('Soleado','Nublado','Lluvia')),
  estado         text not null default 'en_curso' check (estado in ('en_curso','pausado','sin_agua','finalizado')),
  inicio         timestamptz not null,
  agua_agotada   timestamptz,
  fin            timestamptz,
  pausas         jsonb not null default '[]'::jsonb,   -- [{desde, hasta}]
  inicio_lat double precision, inicio_lon double precision,
  agua_lat   double precision, agua_lon   double precision,
  fin_lat    double precision, fin_lon    double precision,
  agua_total_m3  numeric(6,2),
  observacion    text,
  tramos         jsonb,                              -- tramos por vía ya calculados (se fijan al cerrar)
  usuario_id     uuid references auth.users(id) on delete set null default auth.uid(),
  created_at     timestamptz not null default now(),
  updated_at     timestamptz not null default now()
);
create index if not exists hum_recorridos_fecha on public.hum_recorridos (fecha);
create index if not exists hum_recorridos_carro on public.hum_recorridos (carrotanque_id, inicio);

drop trigger if exists hum_recorridos_updated on public.hum_recorridos;
create trigger hum_recorridos_updated before update on public.hum_recorridos
  for each row execute function public.tocar_updated_at();
drop trigger if exists hum_vias_updated on public.hum_vias;
create trigger hum_vias_updated before update on public.hum_vias
  for each row execute function public.tocar_updated_at();

-- ── Permisos ──────────────────────────────────────────────────────────────
alter table public.hum_inspectores  enable row level security;
alter table public.hum_carrotanques enable row level security;
alter table public.hum_vias         enable row level security;
alter table public.hum_posiciones   enable row level security;
alter table public.hum_recorridos   enable row level security;

do $$
declare t text;
begin
  foreach t in array array['hum_inspectores','hum_carrotanques','hum_vias'] loop
    execute format('drop policy if exists %1$s_select on public.%1$s', t);
    execute format('create policy %1$s_select on public.%1$s for select to authenticated using (get_my_role() is not null)', t);
    execute format('drop policy if exists %1$s_admin on public.%1$s', t);
    execute format('create policy %1$s_admin on public.%1$s for all to authenticated using (get_my_role() in (''admin'',''lider'')) with check (get_my_role() in (''admin'',''lider''))', t);
  end loop;
end $$;

-- Carrotanques: guardan la última ubicación y el código de Traccar → solo el equipo (no el cliente).
drop policy if exists hum_carrotanques_select on public.hum_carrotanques;
create policy hum_carrotanques_select on public.hum_carrotanques for select to authenticated
  using (get_my_role() in ('admin','lider','tecnico','gerencia','visualizador','registrador'));

-- Ubicaciones y recorridos: los ve todo el equipo menos el cliente.
drop policy if exists hum_pos_select on public.hum_posiciones;
create policy hum_pos_select on public.hum_posiciones for select to authenticated
  using (get_my_role() in ('admin','lider','tecnico','gerencia','visualizador','registrador'));

drop policy if exists hum_rec_select on public.hum_recorridos;
create policy hum_rec_select on public.hum_recorridos for select to authenticated
  using (get_my_role() in ('admin','lider','tecnico','gerencia','visualizador','registrador'));
drop policy if exists hum_rec_insert on public.hum_recorridos;
create policy hum_rec_insert on public.hum_recorridos for insert to authenticated
  with check (get_my_role() in ('admin','lider') or (get_my_role() in ('tecnico','registrador') and usuario_id = auth.uid()));
drop policy if exists hum_rec_update on public.hum_recorridos;
create policy hum_rec_update on public.hum_recorridos for update to authenticated
  using (usuario_id = auth.uid() or get_my_role() in ('admin','lider'))
  with check (get_my_role() in ('admin','lider') or (get_my_role() in ('tecnico','registrador') and usuario_id = auth.uid()));
drop policy if exists hum_rec_delete on public.hum_recorridos;
create policy hum_rec_delete on public.hum_recorridos for delete to authenticated
  using (get_my_role() in ('admin','lider'));

-- ── Recepción de ubicaciones ─────────────────────────────────────────────
-- p_puntos: [{ts, lat, lon, vel, rumbo, prec, bat}] . Descarta puntos imposibles y repetidos.
create or replace function public.hum_puntos_validos(p_puntos jsonb)
returns table (ts timestamptz, lat float8, lon float8, vel real, rumbo real, prec real, bat real)
language sql immutable set search_path = public as $$
  select * from (
    select (x->>'ts')::timestamptz, (x->>'lat')::float8, (x->>'lon')::float8,
           nullif(x->>'vel','')::real, nullif(x->>'rumbo','')::real, nullif(x->>'prec','')::real, nullif(x->>'bat','')::real
    from jsonb_array_elements(case when jsonb_typeof(p_puntos)='array' then p_puntos else '[]'::jsonb end) x
    where jsonb_typeof(x)='object'
      and x->>'ts' ~ '^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}'
      and x->>'lat' ~ '^-?\d+(\.\d+)?$' and x->>'lon' ~ '^-?\d+(\.\d+)?$'
  ) p (ts, lat, lon, vel, rumbo, prec, bat)
  where lat between -90 and 90 and lon between -180 and 180 and not (lat = 0 and lon = 0)
$$;

create or replace function public.hum_guardar_puntos(p_carro uuid, p_puntos jsonb, p_fuente text)
returns integer language plpgsql security definer set search_path = public as $$
declare n integer;
begin
  create temp table if not exists _hum_p (ts timestamptz, lat float8, lon float8, vel real, rumbo real, prec real, bat real) on commit drop;
  delete from _hum_p where true;   -- con «where»: la base bloquea los delete sin condición (safeupdate)
  insert into _hum_p select * from public.hum_puntos_validos(p_puntos) v
   where v.ts between now() - interval '30 days' and now() + interval '10 minutes'
   limit 1000;                                        -- tope por envío

  insert into public.hum_posiciones (carrotanque_id, ts, lat, lon, velocidad, rumbo, precision_m, bateria, fuente)
  select distinct on (ts) p_carro, ts, lat, lon, vel, rumbo, prec, bat, p_fuente from _hum_p order by ts
  on conflict do nothing;
  get diagnostics n = row_count;

  update public.hum_carrotanques c set
    ult_ts = u.ts, ult_lat = u.lat, ult_lon = u.lon, ult_vel = u.vel, ult_bateria = coalesce(u.bat, c.ult_bateria), ult_fuente = p_fuente
  from (select * from _hum_p order by ts desc limit 1) u
  where c.id = p_carro and (c.ult_ts is null or u.ts > c.ult_ts);
  return n;
end $$;
revoke all on function public.hum_guardar_puntos(uuid, jsonb, text) from public, anon, authenticated;
revoke all on function public.hum_puntos_validos(jsonb) from public, anon;

-- Traccar Client (vía /api/traccar): se identifica con el código del carrotanque.
create or replace function public.hum_recibir_traccar(p_codigo text, p_puntos jsonb)
returns integer language plpgsql security definer set search_path = public as $$
declare v uuid;
begin
  select id into v from public.hum_carrotanques where upper(trim(codigo)) = upper(trim(p_codigo)) and activo;
  if v is null then return -1; end if;
  return public.hum_guardar_puntos(v, p_puntos, 'traccar');
end $$;
revoke all on function public.hum_recibir_traccar(text, jsonb) from public;
grant execute on function public.hum_recibir_traccar(text, jsonb) to anon, authenticated;

-- La propia app (respaldo mientras está abierta): solo quien registra recorridos.
create or replace function public.hum_recibir_app(p_carrotanque uuid, p_puntos jsonb)
returns integer language plpgsql security definer set search_path = public as $$
begin
  if get_my_role() not in ('admin','lider','tecnico','registrador') then raise exception 'Sin permiso para enviar ubicaciones'; end if;
  return public.hum_guardar_puntos(p_carrotanque, p_puntos, 'app');
end $$;
revoke all on function public.hum_recibir_app(uuid, jsonb) from public, anon;
grant execute on function public.hum_recibir_app(uuid, jsonb) to authenticated;

-- ── Limpieza de ubicaciones (para no llenar la base) ────────────────────
-- Cada recorrido guarda sus tramos (lo que pide el F-AM-509-12) y un trazo resumido (un punto cada ~15 s)
-- para el mapa y los exportes. Las ubicaciones sueltas se borran:
--   · las de un recorrido, 3 días después de que sus tramos quedaron guardados;
--   · las de tránsito (fuera de todo recorrido), 3 días después de tomadas.
-- Lo que aún no tiene tramos guardados (recorrido abierto o sin calcular) no se borra.
alter table public.hum_recorridos add column if not exists trazo jsonb;              -- [[segundos_unix, lat, lon], …]
alter table public.hum_recorridos add column if not exists tramos_fijados timestamptz; -- cuándo quedaron guardados los tramos

create or replace function public.hum_marcar_tramos() returns trigger language plpgsql as $$
begin
  if new.tramos is null or jsonb_typeof(new.tramos) <> 'array' or jsonb_array_length(new.tramos) = 0 then
    new.tramos_fijados := null;
  elsif tg_op = 'INSERT' or old.tramos is null then
    new.tramos_fijados := now();
  else
    new.tramos_fijados := coalesce(old.tramos_fijados, now());
  end if;
  return new;
end $$;
drop trigger if exists hum_recorridos_tramos on public.hum_recorridos;
create trigger hum_recorridos_tramos before insert or update on public.hum_recorridos
  for each row execute function public.hum_marcar_tramos();
update public.hum_recorridos set tramos_fijados = coalesce(updated_at, now())
 where tramos_fijados is null and tramos is not null and jsonb_typeof(tramos) = 'array' and jsonb_array_length(tramos) > 0;

create table if not exists public.hum_mantenimiento (clave text primary key, ult timestamptz not null);
alter table public.hum_mantenimiento enable row level security;   -- sin políticas: solo las funciones internas

create or replace function public.hum_limpiar_posiciones() returns integer
language plpgsql security definer set search_path = public as $$
declare n integer;
begin
  delete from public.hum_posiciones p
   where p.ts < now() - interval '3 days'
     and not exists (
       select 1 from public.hum_recorridos r
        where r.carrotanque_id = p.carrotanque_id
          and p.ts >= r.inicio - interval '1 minute'
          and p.ts <= coalesce(r.fin, r.agua_agotada, now()) + interval '1 minute'
          and (r.tramos_fijados is null or r.tramos_fijados > now() - interval '3 days'));
  get diagnostics n = row_count;
  insert into public.hum_mantenimiento values ('limpieza', now()) on conflict (clave) do update set ult = excluded.ult;
  return n;
end $$;
revoke all on function public.hum_limpiar_posiciones() from public, anon, authenticated;

-- Teléfonos que envían (conocidos o no): para diagnosticar y para asignar un teléfono a un carrotanque
-- sin escribir códigos. Una fila por identificador; los desconocidos se borran a los 7 días.
create table if not exists public.hum_intentos (
  codigo    text primary key,
  primero   timestamptz not null default now(),
  ultimo    timestamptz not null default now(),
  veces     integer not null default 1,
  conocido  boolean not null default false,
  recibidos integer not null default 0,
  guardados integer not null default 0,
  muestra   text
);
alter table public.hum_intentos enable row level security;
drop policy if exists hum_intentos_select on public.hum_intentos;
create policy hum_intentos_select on public.hum_intentos for select to authenticated using (get_my_role() in ('admin','lider'));
drop policy if exists hum_intentos_delete on public.hum_intentos;
create policy hum_intentos_delete on public.hum_intentos for delete to authenticated using (get_my_role() in ('admin','lider'));

-- Se ejecuta sola, como mucho una vez por hora, cuando llegan ubicaciones de Traccar.
drop function if exists public.hum_recibir_traccar(text, jsonb);
create or replace function public.hum_recibir_traccar(p_codigo text, p_puntos jsonb, p_muestra text default null)
returns integer language plpgsql security definer set search_path = public as $$
declare v uuid; n integer := 0; cod text := left(upper(trim(coalesce(p_codigo, ''))), 64); rec integer;
begin
  rec := case when jsonb_typeof(p_puntos) = 'array' then jsonb_array_length(p_puntos) else 0 end;
  select id into v from public.hum_carrotanques where upper(trim(codigo)) = cod and activo;
  if v is not null then n := public.hum_guardar_puntos(v, p_puntos, 'traccar'); end if;
  if cod <> '' and (v is not null or exists (select 1 from public.hum_intentos where codigo = cod)
                    or (select count(*) from public.hum_intentos where not conocido) < 50) then
    insert into public.hum_intentos as i (codigo, conocido, recibidos, guardados, muestra)
    values (cod, v is not null, rec, n, left(p_muestra, 400))
    on conflict (codigo) do update set ultimo = now(), veces = i.veces + 1, conocido = excluded.conocido,
      recibidos = i.recibidos + excluded.recibidos, guardados = i.guardados + excluded.guardados,
      muestra = coalesce(excluded.muestra, i.muestra);
  end if;
  if v is null then return -1; end if;
  if not exists (select 1 from public.hum_mantenimiento where clave = 'limpieza' and ult > now() - interval '1 hour') then
    perform public.hum_limpiar_posiciones();
    delete from public.hum_intentos where not conocido and ultimo < now() - interval '7 days';
  end if;
  return n;
end $$;
revoke all on function public.hum_recibir_traccar(text, jsonb, text) from public;
grant execute on function public.hum_recibir_traccar(text, jsonb, text) to anon, authenticated;
