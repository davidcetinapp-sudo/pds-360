-- ============================================================
-- FIX: permitir que un líder que también es personal (ej. Profesional
-- SIG, única persona en su área) se repita en varias actividades del
-- mismo día.
-- ------------------------------------------------------------
-- Causa: la tabla personal_asignado tenía un unique(fecha,
-- documento_personal, usuario_id), que impedía que el MISMO técnico
-- insertara dos filas para la misma persona el mismo día sin importar
-- la actividad. El bloqueo de "una persona = una actividad" ya se
-- valida en el frontend (app/page.tsx, función save()), con una
-- excepción para personas que están tanto en el catálogo de líderes
-- como en el de personal. Pero aunque el frontend las dejara pasar,
-- el insert en Supabase fallaba igual por este constraint (error
-- 23505). Este fix agrega actividad_programada_id a la clave única,
-- de modo que el constraint solo evita un duplicado real (misma
-- persona, misma actividad) y ya no bloquea repetir a alguien entre
-- distintas actividades del mismo día.
--
-- Ejecutar UNA VEZ en: Supabase → SQL Editor → New query
-- Es seguro de re-ejecutar (usa drop-if-exists).
-- ============================================================

alter table public.personal_asignado
  drop constraint if exists personal_asignado_fecha_documento_personal_usuario_id_key;

alter table public.personal_asignado
  add constraint personal_asignado_fecha_doc_user_act_key
  unique (fecha, documento_personal, usuario_id, actividad_programada_id);
