-- ============================================================
-- ALMUERZOS: dónde come cada persona que asistió y quién recibe el almuerzo
-- ------------------------------------------------------------
-- Al marcar la asistencia, cada persona que asistió debe tener:
--   Lugar 1 (circuito o zona), Lugar 2 (polígono o sitio) y quién recibe el almuerzo.
-- Con eso la app arma el reporte consolidado para logística.
-- Las listas de lugares quedan en la tabla lugares_almuerzo (el administrador las puede ampliar).
-- Solo agrega columnas y una tabla: no cambia ni borra datos. Es seguro re-ejecutarlo.
-- ============================================================

alter table public.asistencia_real
  add column if not exists almuerzo_lugar1      text,
  add column if not exists almuerzo_lugar2      text,
  add column if not exists almuerzo_recibe      text,
  add column if not exists almuerzo_recibe_doc  text,
  add column if not exists almuerzo_en          timestamptz;   -- cuándo se reportó (para saber quién reportó primero)

create table if not exists public.lugares_almuerzo (
  id      uuid primary key default gen_random_uuid(),
  lista   smallint not null check (lista in (1, 2)),
  nombre  text not null,
  orden   integer not null default 0,
  activo  boolean not null default true,
  unique (lista, nombre)
);
alter table public.lugares_almuerzo enable row level security;
drop policy if exists lugares_almuerzo_lectura on public.lugares_almuerzo;
create policy lugares_almuerzo_lectura on public.lugares_almuerzo for select to authenticated using (true);
drop policy if exists lugares_almuerzo_admin on public.lugares_almuerzo;
create policy lugares_almuerzo_admin on public.lugares_almuerzo for all to authenticated
  using ((select public.get_my_role()) = 'admin') with check ((select public.get_my_role()) = 'admin');

insert into public.lugares_almuerzo (lista, nombre, orden) values
  (1, 'Circuito 1', 10),
  (1, 'Circuito 2', 20),
  (1, 'Circuito 3', 30),
  (1, 'Circuito 4', 40),
  (1, 'Circuito 5', 50),
  (1, 'Circuito 6', 60),
  (1, 'Circuito 7', 70),
  (1, 'Circuito 8', 80),
  (1, 'Circuito 9', 90),
  (1, 'Circuito 10', 100),
  (1, 'Circuito 11', 110),
  (1, 'Circuito 12', 120),
  (1, 'Circuito 13', 130),
  (1, 'Casa Campo', 140),
  (1, 'Laboratorio de Arqueología', 150),
  (1, 'Campamento Norte', 160),
  (1, 'Campamento Sur', 170),
  (2, 'Polígono 1', 10),
  (2, 'Polígono 2', 20),
  (2, 'Polígono 3', 30),
  (2, 'Polígono 4', 40),
  (2, 'Polígono 5', 50),
  (2, 'Polígono 6', 60),
  (2, 'Polígono 7', 70),
  (2, 'Polígono 8', 80),
  (2, 'Polígono 9', 90),
  (2, 'Polígono 10', 100),
  (2, 'Polígono 11', 110),
  (2, 'Polígono 12', 120),
  (2, 'Polígono 13', 130),
  (2, 'Polígono 14', 140),
  (2, 'Polígono 15', 150),
  (2, 'Polígono 16', 160),
  (2, 'Polígono 17', 170),
  (2, 'Polígono 18', 180),
  (2, 'Polígono 19', 190),
  (2, 'Polígono 20', 200),
  (2, 'Polígono 21', 210),
  (2, 'Polígono 22', 220),
  (2, 'Polígono 23', 230),
  (2, 'Polígono 24', 240),
  (2, 'Polígono 25', 250),
  (2, 'Polígono 26', 260),
  (2, 'Polígono 27', 270),
  (2, 'Polígono 28', 280),
  (2, 'Previo 1', 290),
  (2, 'Previo 2', 300),
  (2, 'OC-1', 310),
  (2, 'OC-2', 320),
  (2, 'OC-3', 330),
  (2, 'OC-4', 340),
  (2, 'OC-5', 350),
  (2, 'OC-6', 360),
  (2, 'OC-7', 370),
  (2, 'Subestación', 380),
  (2, 'Área de siembra', 390),
  (2, 'Vivero', 400),
  (2, 'Área de reubicación de epífitas', 410),
  (2, 'Casa Campo', 420),
  (2, 'Laboratorio de Arqueología', 430),
  (2, 'Campamento Norte', 440),
  (2, 'Campamento Sur', 450)
on conflict (lista, nombre) do nothing;

-- Accesos (agregados después de la primera carga)
insert into public.lugares_almuerzo (lista, nombre, orden) values
  (2, 'Acceso 1', 371), (2, 'Acceso 2', 372), (2, 'Acceso 3', 373)
on conflict (lista, nombre) do nothing;
