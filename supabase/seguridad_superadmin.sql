-- ============================================================
-- SEGURIDAD: control total para una sola cuenta (superadmin)
-- ------------------------------------------------------------
-- 1. Nueva marca profiles.superadmin. Solo el superadmin puede crear, borrar,
--    activar o desactivar usuarios y cambiar roles. Los demás administradores
--    conservan todo lo demás (aprobar, catálogos, informes…).
--    La marca solo se puede poner desde el servidor (editor SQL / llave de servicio).
-- 2. Nadie puede darse más permisos: un trigger bloquea cambios de rol, estado,
--    especialidad, correo o superadmin salvo que los haga el superadmin o el servidor.
-- 3. Registro público: las cuentas nuevas que no cree la app entran como
--    "visualizador" e INACTIVAS (nunca se toma el rol de los metadatos).
-- 4. Reglas que dejaban escribir a cualquiera:
--    - configuracion_mapa: solo administradores.
--    - notificaciones: cada quien solo puede avisar a administradores y líderes
--      (los administradores y líderes pueden avisar a cualquiera).
--    - log_cambios: solo lo escribe el servidor.
-- 5. Funciones con search_path fijo y sin ejecución pública innecesaria.
-- Es seguro re-ejecutarlo.
-- ============================================================

alter table public.profiles add column if not exists superadmin boolean not null default false;

create or replace function public.es_superadmin()
returns boolean
language sql stable security definer
set search_path = public
as $$
  select coalesce((select superadmin and activo from public.profiles where id = auth.uid()), false)
$$;
revoke execute on function public.es_superadmin() from public, anon;
grant execute on function public.es_superadmin() to authenticated;

-- 1-2) Proteger columnas sensibles del perfil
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
  -- La marca superadmin nunca se cambia desde la app.
  if tg_op = 'UPDATE' and new.superadmin is distinct from old.superadmin then
    raise exception 'La marca de control total solo se cambia desde el servidor' using errcode = '42501';
  end if;
  if tg_op = 'INSERT' and new.superadmin then
    raise exception 'La marca de control total solo se cambia desde el servidor' using errcode = '42501';
  end if;
  if public.es_superadmin() then
    return new;
  end if;
  if tg_op = 'INSERT' then
    raise exception 'Solo el administrador principal puede crear usuarios' using errcode = '42501';
  end if;
  if new.rol is distinct from old.rol
     or new.activo is distinct from old.activo
     or new.especialidad_id is distinct from old.especialidad_id
     or new.correo is distinct from old.correo
     or new.id is distinct from old.id then
    raise exception 'Solo el administrador principal puede cambiar el rol, el estado o la especialidad de un usuario'
      using errcode = '42501';
  end if;
  return new;
end;
$$;

drop trigger if exists proteger_perfil on public.profiles;
create trigger proteger_perfil
  before insert or update on public.profiles
  for each row execute function public.proteger_perfil();

-- Solo el superadmin administra perfiles ajenos (cada quien sigue editando su nombre).
drop policy if exists profiles_admin on public.profiles;
create policy profiles_admin on public.profiles for all to authenticated
  using (public.es_superadmin()) with check (public.es_superadmin());

-- 3) Registro: nunca tomar el rol de los metadatos del usuario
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
    'visualizador',   -- mínimo privilegio; el rol real lo asigna el administrador principal
    false             -- inactivo hasta que lo active o lo cree desde la app
  )
  on conflict (id) do nothing;
  return new;
end;
$$;
revoke execute on function public.handle_new_user() from public, anon, authenticated;

-- 4) Reglas abiertas
drop policy if exists mapa_update on public.configuracion_mapa;
create policy mapa_update on public.configuracion_mapa for all to authenticated
  using (public.get_my_role() = 'admin') with check (public.get_my_role() = 'admin');

drop policy if exists notif_insert on public.notificaciones;
create policy notif_insert on public.notificaciones for insert to authenticated
  with check (
    public.get_my_role() in ('admin', 'lider')
    or usuario_id = auth.uid()
    or exists (select 1 from public.profiles p where p.id = usuario_id and p.rol in ('admin', 'lider'))
  );

drop policy if exists log_insert on public.log_cambios;

-- 5) Funciones: search_path fijo
alter function public.get_my_role() set search_path = public;
revoke execute on function public.get_my_role() from anon;
alter function public.tocar_updated_at() set search_path = public;
do $$
declare f text;
begin
  foreach f in array array['guardar_inspeccion_kit','trasladar_kit','registrar_kit','editar_inspeccion_kit'] loop
    if exists (select 1 from pg_proc p join pg_namespace n on n.oid = p.pronamespace where n.nspname = 'public' and p.proname = f) then
      execute format('alter function public.%I set search_path = public', f);
    end if;
  end loop;
end $$;

-- Cuenta con control total
update public.profiles set superadmin = true, rol = 'admin', activo = true
where lower(correo) = 'davidcetinapp@gmail.com';
