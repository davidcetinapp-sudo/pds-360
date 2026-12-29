// app/api/admin/route.ts
// Operaciones de administración que requieren la service_role key (nunca va al navegador).
//
// SEGURIDAD: esta ruta usa la llave maestra de Supabase, así que SOLO puede ejecutarla un
// administrador con sesión válida. Cada petición debe traer el token de sesión del usuario en
// `Authorization: Bearer <token>`; se valida contra Supabase Auth.
// Crear, editar y eliminar usuarios: solo el administrador principal (profiles.superadmin).
// Ver la lista: cualquier administrador activo.
import { NextRequest, NextResponse } from 'next/server';
import { createClient } from '@supabase/supabase-js';

function adminClient() {
  return createClient(
    process.env.NEXT_PUBLIC_SUPABASE_URL!,
    process.env.SUPABASE_SERVICE_ROLE_KEY!,
    { auth: { autoRefreshToken: false, persistSession: false } }
  );
}

const ROLES = ['admin', 'lider', 'tecnico', 'gerencia', 'cliente', 'visualizador', 'registrador'];

/** Devuelve el id del admin que llama, o una respuesta de error si no está autorizado. */
async function exigirAdmin(req: NextRequest): Promise<{ id: string; superadmin: boolean } | NextResponse> {
  const auth = req.headers.get('authorization') || '';
  const token = auth.toLowerCase().startsWith('bearer ') ? auth.slice(7).trim() : '';
  if (!token) return NextResponse.json({ ok: false, error: 'Sesión requerida' }, { status: 401 });

  const admin = adminClient();
  const { data, error } = await admin.auth.getUser(token);
  if (error || !data.user) return NextResponse.json({ ok: false, error: 'Sesión inválida o vencida' }, { status: 401 });

  const { data: perfil } = await admin.from('profiles').select('rol,activo,superadmin').eq('id', data.user.id).single();
  if (!perfil || perfil.rol !== 'admin' || perfil.activo === false) {
    return NextResponse.json({ ok: false, error: 'Solo un administrador puede hacer esto' }, { status: 403 });
  }
  return { id: data.user.id, superadmin: perfil.superadmin === true };
}

export async function POST(req: NextRequest) {
  try {
    const quien = await exigirAdmin(req);
    if (quien instanceof NextResponse) return quien;

    const body = await req.json();
    const { action } = body;
    const admin = adminClient();
    if (action !== 'listUsers' && !quien.superadmin) {
      return NextResponse.json({ ok: false, error: 'Solo el administrador principal puede crear, editar o eliminar usuarios' }, { status: 403 });
    }

    if (action === 'createUser') {
      const email = body.email || body.correo;
      const password = body.password || body.clave;
      const { nombre, rol, especialidad_id } = body;
      if (!email || !password || !nombre || !rol) {
        return NextResponse.json({ ok: false, error: 'Faltan datos obligatorios' }, { status: 400 });
      }
      if (!ROLES.includes(rol)) return NextResponse.json({ ok: false, error: 'Rol no válido' }, { status: 400 });
      const { data, error } = await admin.auth.admin.createUser({
        email, password,
        email_confirm: true,
        user_metadata: { nombre },
      });
      if (error) return NextResponse.json({ ok: false, error: error.message }, { status: 400 });

      // El rol lo asigna el servidor (nunca los metadatos del usuario).
      const { error: pErr } = await admin.from('profiles').upsert({
        id: data.user.id, nombre, correo: email, rol,
        especialidad_id: especialidad_id || null, activo: true,
      });
      if (pErr) return NextResponse.json({ ok: false, error: pErr.message }, { status: 400 });
      return NextResponse.json({ ok: true, user_id: data.user.id });
    }

    if (action === 'deleteUser') {
      const { user_id } = body;
      if (!user_id) return NextResponse.json({ ok: false, error: 'Falta el usuario' }, { status: 400 });
      if (user_id === quien.id) return NextResponse.json({ ok: false, error: 'No puedes eliminar tu propio usuario' }, { status: 400 });
      const { error } = await admin.auth.admin.deleteUser(user_id);
      if (error) return NextResponse.json({ ok: false, error: error.message }, { status: 400 });
      return NextResponse.json({ ok: true });
    }

    if (action === 'updateUser') {
      const { user_id, nombre, rol, especialidad_id, activo, password } = body;
      if (!user_id) return NextResponse.json({ ok: false, error: 'Falta el usuario' }, { status: 400 });
      if (rol && !ROLES.includes(rol)) return NextResponse.json({ ok: false, error: 'Rol no válido' }, { status: 400 });
      if (password) {
        const { error } = await admin.auth.admin.updateUserById(user_id, { password });
        if (error) return NextResponse.json({ ok: false, error: error.message }, { status: 400 });
      }
      if (user_id === quien.id && (activo === false || (rol && rol !== 'admin'))) {
        return NextResponse.json({ ok: false, error: 'No puedes quitarte el acceso a ti mismo' }, { status: 400 });
      }
      const { error } = await admin.from('profiles').update({
        nombre, rol, especialidad_id: especialidad_id || null, activo,
        updated_at: new Date().toISOString(),
      }).eq('id', user_id);
      if (error) return NextResponse.json({ ok: false, error: error.message }, { status: 400 });
      return NextResponse.json({ ok: true });
    }

    if (action === 'listUsers') {
      const { data, error } = await admin.from('profiles').select('*').order('nombre');
      if (error) return NextResponse.json({ ok: false, error: error.message }, { status: 400 });
      return NextResponse.json({ ok: true, users: data });
    }

    return NextResponse.json({ ok: false, error: 'Acción no reconocida' }, { status: 400 });
  } catch (err: unknown) {
    return NextResponse.json({ ok: false, error: (err as Error)?.message || 'Error interno' }, { status: 500 });
  }
}
