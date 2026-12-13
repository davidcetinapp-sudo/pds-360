-- Control ZODME: listado de vehículos (placa → conductor) para diligenciar rápido.
-- El volumen NO se guarda aquí: lo escribe siempre quien registra el viaje.
-- Idempotente. Se aplica después de zodme.sql.

create table if not exists public.zodme_vehiculos (
  id          uuid primary key default gen_random_uuid(),
  placa       text not null,                    -- "ABC 123"
  conductor   text,
  activo      boolean not null default true,
  creado_por  uuid references auth.users(id) on delete set null default auth.uid(),
  created_at  timestamptz not null default now(),
  updated_at  timestamptz not null default now()
);
-- Una placa una sola vez, se escriba con o sin espacio.
-- Versión anterior tenía volumen habitual: se quita.
alter table public.zodme_vehiculos drop column if exists volumen_m3;
create unique index if not exists zodme_vehiculos_placa_uk on public.zodme_vehiculos (upper(replace(placa,' ','')));

drop trigger if exists zodme_veh_updated on public.zodme_vehiculos;
create trigger zodme_veh_updated before update on public.zodme_vehiculos
  for each row execute function public.tocar_updated_at();

alter table public.zodme_vehiculos enable row level security;
drop policy if exists zodme_veh_select on public.zodme_vehiculos;
create policy zodme_veh_select on public.zodme_vehiculos for select to authenticated using (true);
-- Quien registra movimientos puede agregar vehículos y cambiar el conductor.
drop policy if exists zodme_veh_insert on public.zodme_vehiculos;
create policy zodme_veh_insert on public.zodme_vehiculos for insert to authenticated
  with check (get_my_role() in ('admin','lider','tecnico'));
drop policy if exists zodme_veh_update on public.zodme_vehiculos;
create policy zodme_veh_update on public.zodme_vehiculos for update to authenticated
  using (get_my_role() in ('admin','lider','tecnico')) with check (get_my_role() in ('admin','lider','tecnico'));
drop policy if exists zodme_veh_delete on public.zodme_vehiculos;
create policy zodme_veh_delete on public.zodme_vehiculos for delete to authenticated
  using (get_my_role() in ('admin','lider'));

-- Listado inicial desde el registro: placas con 5 o más viajes; conductor = el más frecuente
-- en el último mes de trabajo de ese vehículo.
with v as (
  select placa, max(fecha) ult
  from public.zodme_movimientos
  where placa ~ '^[A-Z]{3} [0-9]{2,3}[A-Z]?$'
  group by placa having count(*) >= 5
), c as (
  select m.placa, trim(m.conductor) conductor,
         row_number() over (partition by m.placa order by count(*) desc, max(m.fecha) desc) r
  from public.zodme_movimientos m join v on v.placa = m.placa
  where nullif(trim(m.conductor),'') is not null and m.fecha > v.ult - 30
  group by m.placa, trim(m.conductor)
)
insert into public.zodme_vehiculos (placa, conductor, creado_por)
select v.placa, c.conductor, null from v left join c on c.placa = v.placa and c.r = 1
on conflict do nothing;
