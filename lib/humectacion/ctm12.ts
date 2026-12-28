// Conversión entre latitud/longitud (WGS84, lo que da el GPS) y MAGNA-SIRGAS / Origen Nacional
// (CTM12, EPSG:9377), en metros. Proyección Transversa de Mercator sobre GRS80 con:
//   latitud de origen 4°N, meridiano central 73°W, factor de escala 0,9992,
//   falso Este 5.000.000 m, falso Norte 2.000.000 m.
// Se usan las series de Krüger (precisión submilimétrica en Colombia). WGS84 y MAGNA-SIRGAS
// coinciden a nivel de centímetros, que es menos que el error del GPS del celular.

const a = 6378137;
const f = 1 / 298.257222101;
const k0 = 0.9992;
const FE = 5000000, FN = 2000000;
const lat0 = 4 * Math.PI / 180, lon0 = -73 * Math.PI / 180;

const n = f / (2 - f);
const n2 = n * n, n3 = n2 * n, n4 = n3 * n;
const A = a / (1 + n) * (1 + n2 / 4 + n4 / 64);
const alfa = [
  n / 2 - 2 * n2 / 3 + 5 * n3 / 16 + 41 * n4 / 180,
  13 * n2 / 48 - 3 * n3 / 5 + 557 * n4 / 1440,
  61 * n3 / 240 - 103 * n4 / 140,
  49561 * n4 / 161280,
];
const beta = [
  n / 2 - 2 * n2 / 3 + 37 * n3 / 96 - n4 / 360,
  n2 / 48 + n3 / 15 - 437 * n4 / 1440,
  17 * n3 / 480 - 37 * n4 / 840,
  4397 * n4 / 161280,
];
const delta = [
  2 * n - 2 * n2 / 3 - 2 * n3 + 116 * n4 / 45,
  7 * n2 / 3 - 8 * n3 / 5 - 227 * n4 / 45,
  56 * n3 / 15 - 136 * n4 / 35,
  4279 * n4 / 630,
];
const e = Math.sqrt(f * (2 - f));

/** Este y Norte de Transversa de Mercator con origen en el ecuador y en el meridiano central. */
function tm(latR: number, lonR: number) {
  const t = Math.sinh(Math.atanh(Math.sin(latR)) - e * Math.atanh(e * Math.sin(latR)));
  const dl = lonR - lon0;
  const xi = Math.atan2(t, Math.cos(dl));
  const eta = Math.atanh(Math.sin(dl) / Math.sqrt(1 + t * t));
  let x = eta, y = xi;
  for (let j = 1; j <= 4; j++) {
    x += alfa[j - 1] * Math.cos(2 * j * xi) * Math.sinh(2 * j * eta);
    y += alfa[j - 1] * Math.sin(2 * j * xi) * Math.cosh(2 * j * eta);
  }
  return { x: k0 * A * x, y: k0 * A * y };
}
const N0 = tm(lat0, lon0).y;

export interface PuntoCTM { n: number; e: number }

/** Latitud/longitud en grados → CTM12 (Norte, Este) en metros. */
export function aCTM12(lat: number, lon: number): PuntoCTM {
  const r = tm(lat * Math.PI / 180, lon * Math.PI / 180);
  return { e: FE + r.x, n: FN + r.y - N0 };
}

/** CTM12 (Norte, Este) en metros → latitud/longitud en grados. */
export function deCTM12(norte: number, este: number): { lat: number; lon: number } {
  const xi = (norte - FN + N0) / (k0 * A);
  const eta = (este - FE) / (k0 * A);
  let xp = xi, ep = eta;
  for (let j = 1; j <= 4; j++) {
    xp -= beta[j - 1] * Math.sin(2 * j * xi) * Math.cosh(2 * j * eta);
    ep -= beta[j - 1] * Math.cos(2 * j * xi) * Math.sinh(2 * j * eta);
  }
  const chi = Math.asin(Math.sin(xp) / Math.cosh(ep));
  let lat = chi;
  for (let j = 1; j <= 4; j++) lat += delta[j - 1] * Math.sin(2 * j * chi);
  const lon = lon0 + Math.atan2(Math.sinh(ep), Math.cos(xp));
  return { lat: lat * 180 / Math.PI, lon: lon * 180 / Math.PI };
}

/** Formato del proyecto: «N: 2277932.116 / E: 4881721.536». */
export function textoCTM(p: PuntoCTM | null | undefined): string {
  if (!p) return '';
  return `N: ${p.n.toFixed(3)} / E: ${p.e.toFixed(3)}`;
}
