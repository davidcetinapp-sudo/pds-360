-- Control ZODME: catálogo de materiales (se pueden agregar desde la app) y ajuste del histórico.
-- Idempotente. Se aplica después de zodme.sql.

create table if not exists public.zodme_materiales (
  id          uuid primary key default gen_random_uuid(),
  nombre      text not null,
  -- Movimiento que se marca solo al elegir el material (se puede cambiar a mano en cada registro).
  movimiento  text check (movimiento in ('entrada','salida')),
  activo      boolean not null default true,
  orden       int not null default 100,
  creado_por  uuid references auth.users(id) on delete set null default auth.uid(),
  created_at  timestamptz not null default now()
);
alter table public.zodme_materiales add column if not exists movimiento text check (movimiento in ('entrada','salida'));
create unique index if not exists zodme_materiales_nombre_uk on public.zodme_materiales (lower(trim(nombre)));

alter table public.zodme_materiales enable row level security;
drop policy if exists zodme_mat_select on public.zodme_materiales;
create policy zodme_mat_select on public.zodme_materiales for select to authenticated using (true);
-- Agregar: quien registra movimientos. Ocultar o reactivar: líder o administrador.
drop policy if exists zodme_mat_insert on public.zodme_materiales;
create policy zodme_mat_insert on public.zodme_materiales for insert to authenticated
  with check (get_my_role() in ('admin','lider','tecnico'));
drop policy if exists zodme_mat_update on public.zodme_materiales;
create policy zodme_mat_update on public.zodme_materiales for update to authenticated
  using (get_my_role() in ('admin','lider')) with check (get_my_role() in ('admin','lider'));

insert into public.zodme_materiales (nombre, movimiento, orden) values
  ('Descapote', 'entrada', 1), ('Excavación', 'salida', 2), ('Residuos vegetales', 'entrada', 3)
on conflict do nothing;

-- Histórico: "Raices" se registra ahora como "Residuos vegetales".
update public.zodme_movimientos set tipo_material = 'Residuos vegetales' where tipo_material = 'Raices';
