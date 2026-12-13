-- Control de movimientos del ZODME (formato F-AM-502-12).
-- Cada fila es un vehículo que entra o sale del ZODME. Idempotente.
-- Quién: registran admin, líder y técnico; editar o eliminar, quien lo registró o admin / líder.

create table if not exists public.zodme_movimientos (
  id             uuid primary key,              -- lo genera el teléfono: un reenvío sin señal no duplica
  fecha          date not null,
  movimiento     text not null check (movimiento in ('entrada','salida')),
  hora           time not null,
  placa          text not null,
  conductor      text,
  origen         text,                          -- frente de obra / polígono / circuito
  destino        text,                          -- disposición final
  tipo_material  text,
  volumen_m3     numeric(10,2) check (volumen_m3 is null or volumen_m3 >= 0),
  celda          text,                          -- celda / sector ZODME
  responsable    text,
  observaciones  text,
  usuario_id     uuid references auth.users(id) on delete set null default auth.uid(),
  created_at     timestamptz not null default now(),
  updated_at     timestamptz not null default now()
);
create index if not exists zodme_mov_fecha_idx on public.zodme_movimientos (fecha, hora);
create index if not exists zodme_mov_placa_idx on public.zodme_movimientos (upper(placa));

alter table public.zodme_movimientos enable row level security;

drop policy if exists zodme_select on public.zodme_movimientos;
create policy zodme_select on public.zodme_movimientos for select to authenticated using (true);
drop policy if exists zodme_insert on public.zodme_movimientos;
create policy zodme_insert on public.zodme_movimientos for insert to authenticated
  with check (get_my_role() in ('admin','lider','tecnico'));
drop policy if exists zodme_update on public.zodme_movimientos;
create policy zodme_update on public.zodme_movimientos for update to authenticated
  using (auth.uid() = usuario_id or get_my_role() in ('admin','lider'))
  with check (auth.uid() = usuario_id or get_my_role() in ('admin','lider'));
drop policy if exists zodme_delete on public.zodme_movimientos;
create policy zodme_delete on public.zodme_movimientos for delete to authenticated
  using (auth.uid() = usuario_id or get_my_role() in ('admin','lider'));

drop trigger if exists zodme_mov_updated on public.zodme_movimientos;
create trigger zodme_mov_updated before update on public.zodme_movimientos
  for each row execute function public.tocar_updated_at();

-- Registros históricos (cuaderno / Excel anterior): algunos no tienen hora, y los consolidados
-- diarios de raíces no tienen placa. Por eso hora y placa pueden quedar vacías.
alter table public.zodme_movimientos alter column hora drop not null;
alter table public.zodme_movimientos alter column placa drop not null;
