// Versión publicada de la app. La pantalla la compara con la suya para avisar cuando hay una nueva:
// un teléfono con la app abierta desde antes de una actualización sigue usando la versión vieja.
export const dynamic = 'force-dynamic';

export function GET() {
  return Response.json(
    { v: process.env.VERCEL_GIT_COMMIT_SHA || 'local' },
    { headers: { 'Cache-Control': 'no-store' } },
  );
}
