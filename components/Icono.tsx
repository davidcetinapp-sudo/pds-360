// Íconos de línea propios de PDS 360 (sin librerías externas).

const TRAZOS = {
  forestal: <><path d="M12 2.5 6.5 10H9l-4 6h14l-4-6h2.5z" /><path d="M12 16v5" /></>,
  fauna: <><circle cx="6.5" cy="10" r="1.8" /><circle cx="10" cy="5.8" r="1.8" /><circle cx="14" cy="5.8" r="1.8" /><circle cx="17.5" cy="10" r="1.8" /><path d="M8 17.5c0-3 2-5.5 4-5.5s4 2.5 4 5.5c0 2-1.8 2.8-4 2-2.2.8-4 0-4-2z" /></>,
  epifitas: <><path d="M12 21v-9" /><path d="M12 12C12 7 8.5 4.5 4 4.5 4 9 7 12 12 12z" /><path d="M12 14.5c0-4 3-6.5 8-6.5 0 4.2-3 6.5-8 6.5z" /></>,
  arqueologia: <><path d="M9 3h6" /><path d="M10 3v3C7 7.5 5 10 5 13.5 5 18 8 21 12 21s7-3 7-7.5C19 10 17 7.5 14 6V3" /><path d="M5.6 11.5h12.8" /></>,
  abiotico: <><path d="M12 3s-6 7-6 11a6 6 0 0 0 12 0c0-4-6-11-6-11z" /><path d="M9.5 15a2.5 2.5 0 0 0 2.5 2.5" /></>,
  sig: <><path d="M12 3 3 8l9 5 9-5z" /><path d="M3 12.5l9 5 9-5" /><path d="M3 17l9 5 9-5" /></>,
  social: <><circle cx="9" cy="8" r="3" /><circle cx="17" cy="9" r="2.4" /><path d="M3 20c0-3.5 2.7-6 6-6s6 2.5 6 6" /><path d="M15.5 14.4c3 0 5.5 2 5.5 5" /></>,
  inicio: <><path d="M3 11 12 4l9 7" /><path d="M5 10v10h14V10" /></>,
  hoy: <><rect x="5" y="4" width="14" height="17" rx="2" /><path d="M9 3v3h6V3M9 11h6M9 15h4" /></>,
  planeacion: <><rect x="4" y="5" width="16" height="16" rx="2" /><path d="M8 3v4M16 3v4M4 10h16M8 14h3M8 17h6" /></>,
  asistencia: <><circle cx="10" cy="8" r="3.5" /><path d="M3.5 20c0-3.6 2.9-6.5 6.5-6.5 1.6 0 3 .5 4.1 1.4" /><path d="M15 18l2 2 4-4.5" /></>,
  reporte: <><path d="M6 3h9l4 4v14H6z" /><path d="M14 3v5h5M9 12h7M9 16h5" /></>,
  avance: <><path d="M4 20V11M10 20V5M16 20v-6M2 20h20" /></>,
  mas: <><path d="M4 7h16M4 12h16M4 17h16" /></>,
  alerta: <><path d="M12 3 2 20h20z" /><path d="M12 10v4M12 17h.01" /></>,
  camara: <><path d="M4 7h3l2-3h6l2 3h3v13H4z" /><circle cx="12" cy="13" r="3.5" /></>,
  humectacion: <><path d="M2.5 15.5V8.5h11v7" /><path d="M13.5 11h4l3 3v1.5h-7" /><circle cx="6.5" cy="17" r="1.8" /><circle cx="16.5" cy="17" r="1.8" /><path d="M8 2.5s-2 2.3-2 3.6a2 2 0 0 0 4 0C10 4.8 8 2.5 8 2.5z" /></>,
  ubicacion: <><path d="M12 21s7-6.5 7-12a7 7 0 0 0-14 0c0 5.5 7 12 7 12z" /><circle cx="12" cy="9" r="2.5" /></>,
  check: <path d="M5 12.5l4.5 4.5L19 7" />,
  nube: <><path d="M7 18a4.5 4.5 0 0 1-.6-9A6 6 0 0 1 18 9.5 4.3 4.3 0 0 1 17.5 18z" /><path d="M9.5 13.5l2 2 3.5-4" /></>,
  atras: <path d="M15 5l-7 7 7 7" />,
  adelante: <path d="M9 5l7 7-7 7" />,
  mas1: <path d="M12 5v14M5 12h14" />,
  menos: <path d="M5 12h14" />,
  maquina: <><path d="M3 17h13l3-5h-5l-2-4H6z" /><circle cx="7" cy="18" r="2" /><circle cx="15" cy="18" r="2" /></>,
  reloj: <><circle cx="12" cy="12" r="9" /><path d="M12 7v5l3 2" /></>,
  escudo: <><path d="M12 3l8 3v6c0 4.5-3.4 8-8 9-4.6-1-8-4.5-8-9V6z" /><path d="M9 12l2 2 4-4" /></>,
  nubeLluvia: <><path d="M7 15a4.5 4.5 0 0 1-.6-9A6 6 0 0 1 18 6.5 4.3 4.3 0 0 1 17.5 15z" /><path d="M8 18l-1 3M12 18l-1 3M16 18l-1 3" /></>,
  charla: <><path d="M4 5h16v11H9l-5 4z" /><path d="M8 9h8M8 12h5" /></>,
  enviar: <path d="M4 12 20 4l-6 16-3-7z" />,
  campana: <><path d="M6 16V11a6 6 0 0 1 12 0v5l1.5 2h-15z" /><path d="M10 20.5a2 2 0 0 0 4 0" /></>,
  usuario: <><circle cx="12" cy="8" r="4" /><path d="M4 21c0-4.4 3.6-8 8-8s8 3.6 8 8" /></>,
} as const;

export type NombreIcono = keyof typeof TRAZOS;

export function Icono({ nombre, className = '', titulo }: { nombre: NombreIcono | string; className?: string; titulo?: string }) {
  const trazo = TRAZOS[nombre as NombreIcono] ?? TRAZOS.hoy;
  return (
    <svg viewBox="0 0 24 24" className={`icono ${className}`} aria-hidden={titulo ? undefined : true} role={titulo ? 'img' : undefined}>
      {titulo && <title>{titulo}</title>}
      {trazo}
    </svg>
  );
}
