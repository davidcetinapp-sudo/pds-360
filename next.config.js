/** @type {import('next').NextConfig} */
const nextConfig = {
  // Versión con la que se construyó la pantalla (ver app/api/version).
  env: { NEXT_PUBLIC_VERSION_APP: process.env.VERCEL_GIT_COMMIT_SHA || 'local' },
  async headers() {
    return [
      { source: '/(.*)', headers: [
          { key: 'X-Frame-Options', value: 'DENY' },
          { key: 'X-Content-Type-Options', value: 'nosniff' },
        ]},
      { source: '/sw.js', headers: [
          { key: 'Cache-Control', value: 'public, max-age=0, must-revalidate' },
          { key: 'Service-Worker-Allowed', value: '/' },
        ]},
    ];
  },
};
module.exports = nextConfig;
