// app/layout.tsx
import type { Metadata, Viewport } from 'next';
import Script from 'next/script';
import { Inter } from 'next/font/google';
import './globals.css';

const inter = Inter({ subsets: ['latin'], variable: '--font-inter', display: 'swap' });

export const metadata: Metadata = {
  title: 'Powerchina - PDS 360',
  description: 'Gestión integral de obra · Planeación y seguimiento · Proyecto PDS',
  manifest: '/manifest.json',
  applicationName: 'PDS 360',
  appleWebApp: { capable: true, title: 'PDS 360', statusBarStyle: 'default' },
  icons: {
    icon: [
      { url: '/icons/icon-192.png', sizes: '192x192', type: 'image/png' },
      { url: '/icons/icon-512.png', sizes: '512x512', type: 'image/png' },
    ],
    apple: [{ url: '/icons/apple-touch-icon.png', sizes: '180x180', type: 'image/png' }],
    shortcut: '/icons/icon-192.png',
  },
  robots: { index: false, follow: false },
};

export const viewport: Viewport = {
  themeColor: '#003b7a',
  width: 'device-width',
  initialScale: 1,
  maximumScale: 5,
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="es" className={inter.variable}>
      <head>
        <meta name="apple-mobile-web-app-capable" content="yes" />
        <meta name="mobile-web-app-capable" content="yes" />
        <link rel="apple-touch-icon" href="/icons/apple-touch-icon.png" />
      </head>
      <body className="bg-fondo text-tinta antialiased">
        {children}
        <Script id="sw-reg" strategy="afterInteractive">{`
          // Registra el service worker (permite abrir la app sin señal). Este script corre después de
          // cargar la página, así que el evento "load" casi siempre ya pasó: se registra de una vez.
          if ('serviceWorker' in navigator) {
            var registrarSW = function() {
              navigator.serviceWorker.register('/sw.js')
                .catch(function(e) { console.warn('SW:', e); });
            };
            if (document.readyState === 'complete') registrarSW();
            else window.addEventListener('load', registrarSW);
          }
        `}</Script>
      </body>
    </html>
  );
}
