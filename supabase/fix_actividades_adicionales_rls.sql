-- ============================================================
-- FIX: actividades adicionales bloqueaban el envío del informe
-- ------------------------------------------------------------
-- Causa: las tablas actividades_adicionales_catalogo y
-- actividades_adicionales_reporte se crearon en algún momento
-- desde el dashboard de Supabase, que activa RLS por defecto sin
-- ninguna política. Sin política, TODO insert de un usuario
-- autenticado normal es rechazado -> al agregar una actividad
-- adicional, el insert fallaba, y el informe completo se borraba
-- (ver app/page.tsx, función submit()).
--
-- Ejecutar UNA VEZ en: Supabase → SQL Editor → New query
-- Es seguro de re-ejecutar (usa "if not exists" / drop-if-exists).
-- ============================================================

-- Por si la tabla del catálogo no existiera aún en esta base:
create table if not exists public.actividades_adicionales_catalogo (
  id          uuid primary key default gen_random_uuid(),
  nombre      text not null,
  veces_usada integer not null default 0,
  activo      boolean not null default true,
  created_at  timestamptz default now()
);

alter table public.actividades_adicionales_catalogo enable row level security;
alter table public.actividades_adicionales_reporte  enable row level security;

drop policy if exists "aac_select" on public.actividades_adicionales_catalogo;
drop policy if exists "aac_write"  on public.actividades_adicionales_catalogo;
drop policy if exists "aar_all"    on public.actividades_adicionales_reporte;

create policy "aac_select" on public.actividades_adicionales_catalogo for select to authenticated using (true);
create policy "aac_write"  on public.actividades_adicionales_catalogo for all    to authenticated using (get_my_role() in ('admin','lider','tecnico'));

create policy "aar_all" on public.actividades_adicionales_reporte for all to authenticated using (
  exists (
    select 1 from public.reportes_avance r
    where r.id = actividades_adicionales_reporte.reporte_id
      and (r.usuario_id = auth.uid() or get_my_role() in ('admin','lider'))
  )
);
