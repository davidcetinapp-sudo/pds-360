// lib/excel.ts
// Lectura y escritura sencilla de Excel con ExcelJS (reemplaza a la librería `xlsx`, que tiene fallas de
// seguridad conocidas y sin arreglo). Solo formato .xlsx.
import ExcelJS from 'exceljs';

type Fila = Record<string, unknown>;

function valorCelda(v: ExcelJS.CellValue): unknown {
  if (v == null) return v;
  if (v instanceof Date) return v;
  if (typeof v === 'object') {
    const o = v as unknown as Record<string, unknown>;
    if ('result' in o) return o.result;                                   // fórmula
    if ('richText' in o) return (o.richText as { text: string }[]).map((t) => t.text).join('');
    if ('text' in o) return o.text;                                       // hipervínculo
    if ('error' in o) return '';
  }
  return v;
}

/** Filas de la primera hoja como objetos {encabezado: valor}. `vacio` rellena las celdas sin valor. */
export async function leerFilasExcel(archivo: ArrayBuffer, vacio?: unknown): Promise<Fila[]> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(archivo);
  const ws = wb.worksheets[0];
  if (!ws) return [];
  const encabezados: string[] = [];
  ws.getRow(1).eachCell({ includeEmpty: true }, (c, col) => { encabezados[col] = String(valorCelda(c.value) ?? '').trim(); });
  const filas: Fila[] = [];
  for (let r = 2; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const o: Fila = {};
    let tiene = false;
    encabezados.forEach((h, col) => {
      if (!h) return;
      const v = valorCelda(row.getCell(col).value);
      if (v !== null && v !== undefined && v !== '') { o[h] = v; tiene = true; }
      else if (vacio !== undefined) o[h] = vacio;
    });
    if (tiene) filas.push(o);
  }
  return filas;
}

export class LibroExcel {
  private wb = new ExcelJS.Workbook();
  get vacio() { return this.wb.worksheets.length === 0; }

  /** Agrega una hoja con encabezados en negrita a partir de una lista de objetos. */
  hoja(filas: Fila[], nombre: string) {
    const ws = this.wb.addWorksheet(nombre.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || 'Hoja');
    const cols: string[] = [];
    for (const f of filas) for (const k of Object.keys(f)) if (!cols.includes(k)) cols.push(k);
    ws.columns = cols.map((k) => ({
      header: k, key: k,
      width: Math.min(50, Math.max(10, k.length + 2, ...filas.slice(0, 200).map((f) => String(f[k] ?? '').length + 2))),
    }));
    ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF003B7A' } };
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    filas.forEach((f) => ws.addRow(f));
    return this;
  }

  async descargar(nombreArchivo: string) {
    const buf = await this.wb.xlsx.writeBuffer();
    const url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = document.createElement('a');
    a.href = url; a.download = nombreArchivo;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }
}
