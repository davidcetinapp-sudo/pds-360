-- ============================================================
-- FIX DE SEGURIDAD: nadie puede darse permisos de administrador
-- ------------------------------------------------------------
-- Corrige dos fallas críticas de la tabla profiles:
--
-- 1. La política "profiles_update_self" deja que cada usuario actualice su propia
--    fila sin limitar columnas, incluida "rol". Un técnico podía volverse admin.
--    → Un trigger bloquea el cambio de rol, activo, especialidad_id y correo
--      salvo que lo haga un administrador o el servidor (llave de servicio).
--
-- 2. El trigger de registro tomaba el rol de los metadatos que envía quien se
--    registra. Con el registro público activo, cualquiera podía crearse como admin.
--    → Los usuarios nuevos entran como "visualizador" e INACTIVOS. El rol real lo
--      asigna el administrador desde la app (Usuarios), como hasta ahora.
--
-- No cambia datos existentes ni afecta el uso normal de la app.
-- Ejecutar UNA VEZ en: Supabase → SQL Editor → New query. Es seguro re-ejecutarlo.
--
-- Además, en Supabase → Authentication → Sign In / Providers, desactivar
-- "Allow new users to sign up": los usuarios los crea el administrador.
-- ============================================================

-- 1) Proteger columnas sensibles del perfil
create or replace function public.proteger_perfil()
returns trigger
language plpgsql
security invoker            -- a propósito: así current_user es quien hace el cambio
set search_path = public
as $$
begin
  -- Servidor (llave de servicio / editor SQL): permitido.
  if current_user not in ('authenticated', 'anon') then
    return new;
  end if;
  -- Un administrador de la app: permitido.
  if coalesce(public.get_my_role(), '') = 'admin' then
    return new;
  end if;
  if new.rol is distinct from old.rol
     or new.activo is distinct from old.activo
     or new.especialidad_id is distinct from old.especialidad_id
     or new.correo is distinct from old.correo
     or new.id is distinct from old.id then
    raise exception 'No tienes permiso para cambiar el rol, el estado o la especialidad de un usuario'
      using errcode = '42501';
  end if;
  return new;
end;
$$;

drop trigger if exists proteger_perfil on public.profiles;
create trigger proteger_perfil
  before update on public.profiles
  for each row execute function public.proteger_perfil();

-- 2) Registro: nunca tomar el rol de los metadatos del usuario
create or replace function public.handle_new_user()
returns trigger
language plpgsql
security definer
set search_path = public
as $$
begin
  insert into public.profiles (id, nombre, correo, rol, activo)
  values (
    new.id,
    coalesce(nullif(new.raw_user_meta_data->>'nombre', ''), split_part(new.email, '@', 1)),
    new.email,
    'visualizador',   -- mínimo privilegio; el admin asigna el rol real
    false             -- inactivo hasta que el admin lo active o lo cree desde la app
  )
  on conflict (id) do nothing;
  return new;
end;
$$;
