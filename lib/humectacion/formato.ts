// Humectación de vías — exportes.
//  · Excel con la hoja del formato F-AM-509-12 «REGISTRO DE HUMECTACIÓN VÍAS» (una fila por vía de cada recorrido)
//    y una hoja «Datos SIG» con Norte / Este numéricos (en ArcGIS: X = Este, Y = Norte, EPSG:9377).
//  · CSV de los puntos del recorrido (Norte, Este, latitud, longitud).
//  · GeoJSON y KML de los tracks (WGS84, los abre ArcGIS / Google Earth).
import ExcelJS from 'exceljs';
import { aCTM12, textoCTM } from './ctm12';
import { textoPasadas, type Posicion, type Tramo } from './vias';
import type { Recorrido } from './cola';

export const CODIGO_FORMATO = 'F-AM-509-12';
export const LOGO = '/formatos/logo-powerchina.jpeg';

const pad = (n: number) => String(n).padStart(2, '0');
export function fechaDMY(iso: string) { if (!iso) return ''; const [y, m, d] = iso.slice(0, 10).split('-'); return `${d}/${m}/${y}`; }
/** Hora local de un instante ISO: «9:25 a.m.». */
export function hora12(iso: string | null | undefined) {
  if (!iso) return ''; const d = new Date(iso); const h = d.getHours();
  return `${h % 12 || 12}:${pad(d.getMinutes())} ${h < 12 ? 'a.m.' : 'p.m.'}`;
}
export function horaHM(iso: string | null | undefined) { if (!iso) return ''; const d = new Date(iso); return `${pad(d.getHours())}:${pad(d.getMinutes())}`; }
export const fmt = (n: number | null | undefined, dec = 2) => (n === null || n === undefined || Number.isNaN(+n) ? '' : (+n).toLocaleString('es-CO', { maximumFractionDigits: dec }));
export function duracion(seg: number) { const m = Math.round(seg / 60); return m < 60 ? `${m} min` : `${Math.floor(m / 60)} h ${m % 60} min`; }

export interface FilaRegistro {
  n: number; fecha: string; via: string; clima: string; requiere: string; horas: string;
  coordInicio: string; coordFin: string; agua: number; observaciones: string; firma: string;
  // datos SIG
  placa: string; entrada: string; salida: string; minutos: number; pasadas: string; metros: number; longitudRecorrida: number;
  nIni: number | null; eIni: number | null; nFin: number | null; eFin: number | null;
  latIni: number | null; lonIni: number | null; latFin: number | null; lonFin: number | null; recorrido: string;
}

const r3 = (x?: number | null) => (x == null ? null : Math.round(x * 1000) / 1000);
const r7 = (x?: number | null) => (x == null ? null : Math.round(x * 1e7) / 1e7);

/** Una fila por cada vía humectada de cada recorrido, en orden de fecha y hora. */
export function filasRegistro(recs: (Recorrido & { tramos: Tramo[] | null })[]): FilaRegistro[] {
  const out: FilaRegistro[] = [];
  const orden = [...recs].sort((a, b) => a.inicio.localeCompare(b.inicio));
  for (const r of orden) {
    const tramos = r.tramos || [];
    tramos.forEach((t, k) => {
      const obs = [`Se realizó humectación ${textoPasadas(t.pasadas).toLowerCase()}`, k === tramos.length - 1 && r.observacion ? r.observacion : ''].filter(Boolean).join('. ');
      out.push({
        n: out.length + 1, fecha: r.fecha, via: t.nombre, clima: r.clima || '', requiere: 'Sí',
        horas: `${hora12(t.entrada)} – ${hora12(t.salida)}`,
        coordInicio: textoCTM(t.inicio), coordFin: textoCTM(t.fin), agua: t.agua_m3, observaciones: obs, firma: r.inspector,
        placa: r.placa, entrada: horaHM(t.entrada), salida: horaHM(t.salida), minutos: Math.round(t.segundos / 60),
        pasadas: textoPasadas(t.pasadas), metros: t.metros_humectados, longitudRecorrida: t.metros_recorridos,
        nIni: r3(t.inicio?.n), eIni: r3(t.inicio?.e), nFin: r3(t.fin?.n), eFin: r3(t.fin?.e),
        latIni: r7(t.inicio?.lat), lonIni: r7(t.inicio?.lon), latFin: r7(t.fin?.lat), lonFin: r7(t.fin?.lon),
        recorrido: r.id,
      });
    });
  }
  return out;
}

const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
export function textoMes(desde: string, hasta: string) {
  const a = MESES[+desde.slice(5, 7) - 1], b = MESES[+hasta.slice(5, 7) - 1];
  return desde.slice(0, 7) === hasta.slice(0, 7) ? `${a} ${desde.slice(0, 4)}` : `${a} ${desde.slice(0, 4)} – ${b} ${hasta.slice(0, 4)}`;
}

async function logoBase64(): Promise<string | null> {
  try {
    const r = await fetch(LOGO); if (!r.ok) return null;
    const b = new Uint8Array(await r.arrayBuffer()); let s = ''; for (const x of b) s += String.fromCharCode(x);
    return btoa(s);
  } catch { return null; }
}

const borde: Partial<ExcelJS.Borders> = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };

export async function excelHumectacion(filas: FilaRegistro[], proyecto: string, responsable: string, mes: string): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook(); wb.creator = 'PDS 360';
  const ws = wb.addWorksheet('Registro', { views: [{ state: 'frozen', ySplit: 4 }], pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
  ws.columns = [6, 12, 42, 16, 15, 22, 32, 32, 12, 42, 22].map(w => ({ width: w }));
  ws.mergeCells('A1:B1'); ws.mergeCells('C1:J1'); ws.mergeCells('A2:B2'); ws.mergeCells('C2:H2'); ws.mergeCells('J2:K2'); ws.mergeCells('A3:B3'); ws.mergeCells('C3:K3');
  ws.getRow(1).height = 52; ws.getRow(2).height = 22; ws.getRow(3).height = 22; ws.getRow(4).height = 42;
  const t = ws.getCell('C1'); t.value = 'REGISTRO DE HUMECTACIÓN VÍAS'; t.font = { bold: true, size: 16 }; t.alignment = { horizontal: 'center', vertical: 'middle' };
  const c = ws.getCell('K1'); c.value = `${CODIGO_FORMATO}\nVersión: 1\n4/09/2026`; c.font = { bold: true, size: 9 }; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  const put = (ref: string, v: string, bold = false) => { const x = ws.getCell(ref); x.value = v; x.font = { bold, size: 10 }; x.alignment = { vertical: 'middle', horizontal: bold ? 'left' : 'left' }; };
  put('A2', 'PROYECTO', true); put('C2', proyecto); put('I2', 'MES', true); put('J2', mes);
  put('A3', 'RESPONSABLE', true); put('C3', responsable);
  const enc = ['N°', 'Fecha', 'Frente / Vía intervenida', 'Condición climática (Soleado/Nublado/Lluvia)', 'Requiere Humectación (Si / No)', 'Hora(s) de humectación', 'Coordenadas de Inicio', 'Coordenadas de Fin', 'Agua Utilizada (m3)', 'Observaciones', 'Firma'];
  ws.getRow(4).values = enc;
  ws.getRow(4).eachCell(x => { x.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } }; x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF003B7A' } }; x.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });
  for (const f of filas) {
    const row = ws.addRow([f.n, fechaDMY(f.fecha), f.via, f.clima, f.requiere, f.horas, f.coordInicio, f.coordFin, f.agua, f.observaciones, f.firma]);
    row.alignment = { vertical: 'middle', wrapText: true }; row.font = { size: 10 };
    [1, 2, 4, 5, 6, 9].forEach(i => { row.getCell(i).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });
    row.getCell(9).numFmt = '0.00';
  }
  const total = ws.addRow(['', '', '', '', '', '', '', 'Total', filas.reduce((s, f) => s + f.agua, 0), '', '']);
  total.font = { bold: true }; total.getCell(9).numFmt = '0.00'; total.getCell(8).alignment = { horizontal: 'right' };
  for (let r = 1; r <= ws.rowCount; r++) ws.getRow(r).eachCell({ includeEmpty: true }, x => { x.border = borde; });
  const logo = await logoBase64();
  if (logo) ws.addImage(wb.addImage({ base64: logo, extension: 'jpeg' }), { tl: { col: 0.15, row: 0.15 }, ext: { width: 150, height: 55 } });

  // Hoja con números para SIG
  const sig = wb.addWorksheet('Datos SIG', { views: [{ state: 'frozen', ySplit: 1 }] });
  sig.columns = [
    { header: 'N°', key: 'n', width: 6 }, { header: 'Fecha', key: 'fecha', width: 12 }, { header: 'Inspector', key: 'firma', width: 22 },
    { header: 'Carrotanque', key: 'placa', width: 12 }, { header: 'Vía', key: 'via', width: 30 }, { header: 'Clima', key: 'clima', width: 10 },
    { header: 'Hora entrada', key: 'entrada', width: 11 }, { header: 'Hora salida', key: 'salida', width: 11 }, { header: 'Minutos', key: 'minutos', width: 9 },
    { header: 'Pasadas', key: 'pasadas', width: 18 }, { header: 'Metros humectados', key: 'metros', width: 12 }, { header: 'Metros recorridos', key: 'longitudRecorrida', width: 12 },
    { header: 'Agua (m3)', key: 'agua', width: 10 },
    { header: 'Norte inicio (Y)', key: 'nIni', width: 15 }, { header: 'Este inicio (X)', key: 'eIni', width: 15 },
    { header: 'Norte fin (Y)', key: 'nFin', width: 15 }, { header: 'Este fin (X)', key: 'eFin', width: 15 },
    { header: 'Latitud inicio', key: 'latIni', width: 13 }, { header: 'Longitud inicio', key: 'lonIni', width: 13 },
    { header: 'Latitud fin', key: 'latFin', width: 13 }, { header: 'Longitud fin', key: 'lonFin', width: 13 },
    { header: 'Id recorrido', key: 'recorrido', width: 38 },
  ];
  for (const f of filas) sig.addRow({ ...f, fecha: fechaDMY(f.fecha) });
  sig.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  sig.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF003B7A' } };
  ['nIni', 'eIni', 'nFin', 'eFin'].forEach(k => { sig.getColumn(k).numFmt = '0.000'; });
  ['latIni', 'lonIni', 'latFin', 'lonFin'].forEach(k => { sig.getColumn(k).numFmt = '0.0000000'; });
  sig.getColumn('agua').numFmt = '0.00';
  sig.addRow([]); sig.addRow(['Coordenadas MAGNA-SIRGAS / Origen Nacional (CTM12, EPSG:9377). En ArcGIS: X = Este, Y = Norte.']);
  return wb;
}

export async function descargarBlob(blob: Blob, nombre: string) {
  const url = URL.createObjectURL(blob); const a = document.createElement('a');
  a.href = url; a.download = nombre; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}
export async function descargarExcel(wb: ExcelJS.Workbook, nombre: string) {
  const buf = await wb.xlsx.writeBuffer();
  await descargarBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), nombre);
}

export interface TrackRec { rec: Recorrido; puntos: Posicion[] }

/** CSV de puntos (separador «;» y punto decimal, abre bien en Excel en español y en ArcGIS). */
export function csvPuntos(tracks: TrackRec[]): string {
  const l = ['recorrido;fecha;hora;inspector;carrotanque;norte_y;este_x;latitud;longitud;velocidad_kmh'];
  for (const { rec, puntos } of tracks) for (const p of puntos) {
    const c = aCTM12(p.lat, p.lon);
    l.push([rec.id, fechaDMY(rec.fecha), horaHM(p.ts) + ':' + pad(new Date(p.ts).getSeconds()), `"${rec.inspector.replace(/"/g, '""')}"`, rec.placa,
      c.n.toFixed(3), c.e.toFixed(3), p.lat.toFixed(7), p.lon.toFixed(7), p.velocidad ?? ''].join(';'));
  }
  return '\uFEFF' + l.join('\r\n');
}

const propsRec = (r: Recorrido) => ({
  recorrido: r.id, fecha: fechaDMY(r.fecha), inspector: r.inspector, carrotanque: r.placa, clima: r.clima,
  inicio: horaHM(r.inicio), agua_agotada: horaHM(r.agua_agotada), fin: horaHM(r.fin), agua_total_m3: r.agua_total_m3,
});

/** GeoJSON (WGS84): una línea por recorrido y un punto por cada vía humectada. */
export function geojson(tracks: TrackRec[]): string {
  const features: unknown[] = [];
  for (const { rec, puntos } of tracks) {
    if (puntos.length > 1) features.push({ type: 'Feature', properties: { tipo: 'track', ...propsRec(rec) }, geometry: { type: 'LineString', coordinates: puntos.map(p => [+p.lon.toFixed(7), +p.lat.toFixed(7)]) } });
    for (const t of rec.tramos || []) if (t.inicio) features.push({
      type: 'Feature', properties: { tipo: 'via', via: t.nombre, entrada: horaHM(t.entrada), salida: horaHM(t.salida), pasadas: textoPasadas(t.pasadas), metros: t.metros_humectados, agua_m3: t.agua_m3, norte: +t.inicio.n.toFixed(3), este: +t.inicio.e.toFixed(3), ...propsRec(rec) },
      geometry: { type: 'Point', coordinates: [+t.inicio.lon.toFixed(7), +t.inicio.lat.toFixed(7)] },
    });
  }
  return JSON.stringify({ type: 'FeatureCollection', name: 'Humectacion_vias', features });
}

const escXml = (s: unknown) => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[c]!));
/** KML (Google Earth / ArcGIS «KML a capa»). */
export function kml(tracks: TrackRec[]): string {
  const pm = tracks.map(({ rec, puntos }) => {
    const d = `${rec.inspector} · ${rec.placa} · ${horaHM(rec.inicio)}–${horaHM(rec.fin || rec.agua_agotada)} · ${fmt(rec.agua_total_m3)} m³`;
    const linea = puntos.length > 1 ? `<Placemark><name>${escXml(fechaDMY(rec.fecha) + ' ' + rec.placa + ' ' + horaHM(rec.inicio))}</name><description>${escXml(d)}</description><styleUrl>#track</styleUrl><LineString><tessellate>1</tessellate><coordinates>${puntos.map(p => `${p.lon.toFixed(7)},${p.lat.toFixed(7)},0`).join(' ')}</coordinates></LineString></Placemark>` : '';
    const vias = (rec.tramos || []).filter(t => t.inicio).map(t => `<Placemark><name>${escXml(t.nombre)}</name><description>${escXml(`${horaHM(t.entrada)}–${horaHM(t.salida)} · ${textoPasadas(t.pasadas)} · ${t.metros_humectados} m · ${fmt(t.agua_m3)} m³ · ${textoCTM(t.inicio)}`)}</description><Point><coordinates>${t.inicio!.lon.toFixed(7)},${t.inicio!.lat.toFixed(7)},0</coordinates></Point></Placemark>`).join('');
    return `<Folder><name>${escXml(fechaDMY(rec.fecha) + ' · ' + rec.placa + ' · ' + horaHM(rec.inicio))}</name>${linea}${vias}</Folder>`;
  }).join('');
  return `<?xml version="1.0" encoding="UTF-8"?><kml xmlns="http://www.opengis.net/kml/2.2"><Document><name>Humectación de vías</name><Style id="track"><LineStyle><color>ff0080ff</color><width>4</width></LineStyle></Style>${pm}</Document></kml>`;
}
