'use client';
// Mapa de Humectación: imagen satelital (Esri, gratis, sin llave) o calles (OpenStreetMap), con las vías
// del plano encima, los tracks de los recorridos y los carrotanques. Sin señal no cargan las imágenes
// de fondo, pero las vías y los recorridos sí se dibujan (son datos guardados en el teléfono).
import { useEffect, useRef } from 'react';
import 'leaflet/dist/leaflet.css';
import type * as LType from 'leaflet';
import { deCTM12 } from '@/lib/humectacion/ctm12';
import type { Via } from '@/lib/humectacion/vias';

export interface Marcador { id: string; lat: number; lon: number; color: string; texto: string; titulo?: string; onClick?: () => void; grande?: boolean }
export interface Linea { id: string; puntos: [number, number][]; color: string; grosor?: number; discontinua?: boolean }

const cacheLatLon = new WeakMap<Via, [number, number][][]>();
function viaLatLon(v: Via) {
  let r = cacheLatLon.get(v);
  if (!r) { r = v.lineas.map(l => l.map(([e, n]) => { const g = deCTM12(n, e); return [g.lat, g.lon] as [number, number]; })); cacheLatLon.set(v, r); }
  return r;
}

export function MapaHum({ vias, lineas = [], marcadores = [], centrar, alto = 360, resaltarVia, encuadre = 'vias' }: {
  vias: Via[]; lineas?: Linea[]; marcadores?: Marcador[]; centrar?: [number, number] | null; alto?: number | string;
  resaltarVia?: string | null; encuadre?: 'vias' | 'lineas' | 'marcadores';
}) {
  const caja = useRef<HTMLDivElement>(null);
  const mapa = useRef<LType.Map | null>(null);
  const L = useRef<typeof LType | null>(null);
  const capaVias = useRef<LType.LayerGroup | null>(null);
  const capaLineas = useRef<LType.LayerGroup | null>(null);
  const capaMarc = useRef<LType.LayerGroup | null>(null);
  const encuadrado = useRef<string>('');
  const listo = useRef<Promise<void> | null>(null);

  useEffect(() => {
    let vivo = true; let obs: ResizeObserver | null = null;
    listo.current = (async () => {
      const mod = await import('leaflet'); const Lf = (mod as unknown as { default?: typeof LType }).default || (mod as unknown as typeof LType);
      if (!vivo || !caja.current || mapa.current) return;
      L.current = Lf;
      const m = Lf.map(caja.current, { zoomControl: true, attributionControl: true, preferCanvas: true }).setView([6.513, -74.06], 14);
      const sat = Lf.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, maxNativeZoom: 18, attribution: 'Imagen © Esri' });
      const nombres = Lf.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, maxNativeZoom: 18 });
      const calles = Lf.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '© OpenStreetMap' });
      const satGrupo = Lf.layerGroup([sat, nombres]).addTo(m);
      Lf.control.layers({ 'Satélite': satGrupo, 'Calles': calles }, undefined, { position: 'topright' }).addTo(m);
      Lf.control.scale({ imperial: false }).addTo(m);
      capaVias.current = Lf.layerGroup().addTo(m);
      capaLineas.current = Lf.layerGroup().addTo(m);
      capaMarc.current = Lf.layerGroup().addTo(m);
      mapa.current = m;
      // Si el mapa nace dentro de una ventana que aún se está abriendo, se ajusta al tamaño final.
      obs = new ResizeObserver(() => { m.invalidateSize(); });
      obs.observe(caja.current);
      await new Promise(r => setTimeout(r, 60)); m.invalidateSize();
    })();
    return () => { vivo = false; obs?.disconnect(); mapa.current?.remove(); mapa.current = null; };
  }, []);

  // Vías del plano
  useEffect(() => {
    let vivo = true;
    void listo.current?.then(() => {
      const Lf = L.current, g = capaVias.current, m = mapa.current; if (!vivo || !Lf || !g || !m) return;
      g.clearLayers();
      for (const v of vias) {
        const res = resaltarVia === v.id;
        for (const l of viaLatLon(v)) {
          Lf.polyline(l, { color: '#ffffff', weight: res ? 10 : 6, opacity: 0.8, interactive: false }).addTo(g);
          Lf.polyline(l, { color: v.color, weight: res ? 7 : 3.5, opacity: 1 }).bindTooltip(v.nombre, { sticky: true }).addTo(g);
        }
      }
      if (encuadre === 'vias' && vias.length && encuadrado.current !== 'vias') {
        const b = Lf.latLngBounds(vias.flatMap(v => viaLatLon(v).flat()));
        if (b.isValid()) { m.invalidateSize(); m.fitBounds(b, { padding: [10, 10] }); encuadrado.current = 'vias'; }
      }
    });
    return () => { vivo = false; };
  }, [vias, resaltarVia, encuadre]);

  // Tracks
  useEffect(() => {
    let vivo = true;
    void listo.current?.then(() => {
      const Lf = L.current, g = capaLineas.current, m = mapa.current; if (!vivo || !Lf || !g || !m) return;
      g.clearLayers();
      for (const l of lineas) if (l.puntos.length > 1) {
        Lf.polyline(l.puntos, { color: '#000000', weight: (l.grosor || 4) + 3, opacity: 0.35, interactive: false }).addTo(g);
        Lf.polyline(l.puntos, { color: l.color, weight: l.grosor || 4, opacity: 0.95, dashArray: l.discontinua ? '6 8' : undefined, interactive: false }).addTo(g);
      }
      const clave = lineas.map(l => l.id).join(',');
      if (encuadre === 'lineas' && clave && encuadrado.current !== clave) {
        const b = Lf.latLngBounds(lineas.flatMap(l => l.puntos));
        if (b.isValid()) { m.invalidateSize(); m.fitBounds(b, { padding: [24, 24], maxZoom: 17 }); encuadrado.current = clave; }
      }
    });
    return () => { vivo = false; };
  }, [lineas, encuadre]);

  // Carrotanques / puntos
  useEffect(() => {
    let vivo = true;
    void listo.current?.then(() => {
      const Lf = L.current, g = capaMarc.current, m = mapa.current; if (!vivo || !Lf || !g || !m) return;
      g.clearLayers();
      for (const mk of marcadores) {
        const s = mk.grande ? 34 : 18;
        const html = mk.grande
          ? `<div style="display:flex;align-items:center;gap:4px;transform:translate(-${s / 2}px,-${s / 2}px)"><div style="width:${s}px;height:${s}px;border-radius:50%;background:${mk.color};border:3px solid #fff;box-shadow:0 1px 6px rgba(0,0,0,.5);display:grid;place-items:center;color:#fff;font:700 15px sans-serif">🚚</div><div style="background:#fff;border-radius:8px;padding:2px 7px;font:700 12px sans-serif;white-space:nowrap;box-shadow:0 1px 4px rgba(0,0,0,.35);color:#13233a">${mk.texto.replace(/</g, '&lt;')}</div></div>`
          : `<div style="width:${s}px;height:${s}px;border-radius:50%;background:${mk.color};border:3px solid #fff;box-shadow:0 0 0 2px ${mk.color};transform:translate(-${s / 2}px,-${s / 2}px)"></div>`;
        const mark = Lf.marker([mk.lat, mk.lon], { icon: Lf.divIcon({ html, className: '', iconSize: [0, 0] }), title: mk.titulo || mk.texto });
        if (mk.onClick) mark.on('click', mk.onClick);
        mark.addTo(g);
      }
      const clave = marcadores.map(x => x.id).sort().join(',');
      if (encuadre === 'marcadores' && clave && encuadrado.current !== clave) {
        const b = Lf.latLngBounds(marcadores.map(x => [x.lat, x.lon] as [number, number]));
        if (b.isValid()) { m.invalidateSize(); m.fitBounds(b.pad(0.3), { maxZoom: 16 }); encuadrado.current = clave; }
      }
    });
    return () => { vivo = false; };
  }, [marcadores, encuadre]);

  useEffect(() => {
    if (!centrar) return;
    void listo.current?.then(() => { mapa.current?.panTo(centrar, { animate: true }); });
  }, [centrar]);

  return <div ref={caja} style={{ height: alto }} className="w-full rounded-xl overflow-hidden border border-linea bg-[#dfe6ee] z-0 relative" />;
}
