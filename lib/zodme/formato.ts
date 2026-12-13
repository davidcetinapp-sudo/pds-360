// Control de movimientos del ZODME — formato F-AM-502-12.
// Réplica exacta del formato original: anchos de columna, altos de fila, letras, colores y logo.
// El Excel se llena sobre la plantilla original (public/formatos/F-AM-502-12.xlsx) y el PDF
// es la misma hoja dibujada en HTML, 31 filas por página con el encabezado repetido.
import ExcelJS from 'exceljs';

export type Movimiento='entrada'|'salida';
export interface MovZodme{
  id:string; fecha:string; movimiento:Movimiento; hora:string|null; placa:string|null; conductor:string|null;
  origen:string|null; destino:string|null; tipo_material:string|null; volumen_m3:number|null;
  celda:string|null; responsable:string|null; observaciones:string|null;
  usuario_id?:string|null; created_at?:string;
}

export const CODIGO_FORMATO='F-AM-502-12';
export const FILAS_POR_HOJA=31;
export const PLANTILLA='/formatos/F-AM-502-12.xlsx';
export const LOGO='/formatos/logo-powerchina.jpeg';

/** Material del catálogo (tabla zodme_materiales). Al elegirlo marca solo el movimiento. */
export interface MaterialZodme{ id?:string; nombre:string; movimiento:Movimiento|null; activo?:boolean; orden?:number }
/** Vehículo del listado (tabla zodme_vehiculos): al elegir la placa trae el conductor (el volumen lo escribe quien registra). */
export interface VehiculoZodme{ id:string; placa:string; conductor:string|null; activo?:boolean }
/** Catálogo base, por si aún no se ha podido leer la tabla (sin señal la primera vez). */
export const MATERIALES_BASE:MaterialZodme[]=[
  {nombre:'Descapote',movimiento:'entrada'},{nombre:'Excavación',movimiento:'salida'},{nombre:'Residuos vegetales',movimiento:'entrada'},
];

// ── Medidas del formato original (hoja "ZODME") ───────────────────────
// Anchos en caracteres de Excel para A..N y altos de fila en puntos.
const ANCHOS=[11.4140625,66.4140625,44.83203125,35.1640625,49.75,48.58203125,60.75,106.58203125,76.1640625,50.1640625,50.58203125,55.25,58.58203125,58.1640625];
const ALTOS_ENC=[40.5,30.75,55.5,48.75,54,51,58.5];
const ALTO_FILA=93.75;
const px=(w:number)=>Math.trunc(((256*w+Math.trunc(128/7))/256)*7);   // ancho de columna → píxeles (Calibri 11)
const pt=(n:number)=>n*4/3;                                            // puntos → píxeles
const COLS_PX=ANCHOS.map(px);
export const ANCHO_HOJA_PX=COLS_PX.reduce((a,b)=>a+b,0);
const ALTO_HOJA_PX=ALTOS_ENC.reduce((a,b)=>a+pt(b),0)+FILAS_POR_HOJA*pt(ALTO_FILA);
// Logo: misma posición que en el Excel (anclado en B1 con desplazamientos en EMU).
const EMU=9525;
const LOGO_POS={left:Math.round(630464/EMU), top:Math.round(239097/EMU), width:Math.round((3585369-630464)/EMU),
  height:Math.round(pt(ALTOS_ENC[0])+pt(ALTOS_ENC[1])+285750/EMU-239097/EMU)};
/** Letra de los datos. En la plantilla vacía es 12 pt, ilegible al imprimir la hoja a escala; se usa 28 pt. */
const TAM_DATOS=28;
/** Columnas centradas (índices desde B): fecha, entrada, salida, hora, placa y volumen. Las de texto van a la izquierda. */
const CENTRADAS=[0,1,2,3,4,9];

const esc=(s:unknown)=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]!));
export function fechaDMY(iso:string){ if(!iso) return ''; const[y,m,d]=iso.slice(0,10).split('-'); return `${d}/${m}/${y}`; }
export const horaHM=(h:string|null|undefined)=>(h||'').slice(0,5);
/** Hora para leer: "1:30 p.m.", "10:04 a.m.", "12:15 p.m.". */
export function hora12(h:string|null|undefined){
  const m=(h||'').match(/^(\d{1,2}):(\d{2})/); if(!m) return '';
  const hh=+m[1]; return `${hh%12||12}:${m[2]} ${hh<12?'a.m.':'p.m.'}`;
}
/** Placa como se escribe en Colombia: "THX 737" (tres letras, espacio, el resto). Sirve igual para agrupar. */
export function formatoPlaca(p:string|null|undefined){
  const t=(p||'').toUpperCase().replace(/[\s\-.]+/g,'');
  const m=t.match(/^([A-Z]{3})(\d{2,3}[A-Z]?)$/);
  return m?`${m[1]} ${m[2]}`:t;
}
export function fmtM3(n:number|null|undefined){ if(n===null||n===undefined||Number.isNaN(+n)) return ''; return (+n).toLocaleString('es-CO',{maximumFractionDigits:2}); }

/** Ordena como se escriben en el cuaderno: por fecha y hora. */
export function ordenar(movs:MovZodme[]){ return [...movs].sort((a,b)=>a.fecha.localeCompare(b.fecha)||(a.hora||'').localeCompare(b.hora||'')); }

/** Valores de una fila en el orden de columnas B..N del formato. */
function filaValores(m:MovZodme){
  return [fechaDMY(m.fecha), m.movimiento==='entrada'?'X':'', m.movimiento==='salida'?'X':'', hora12(m.hora), m.placa||'', m.conductor||'',
    m.origen||'', m.destino||'', m.tipo_material||'', fmtM3(m.volumen_m3), m.celda||'', m.responsable||'', m.observaciones||''];
}

// ── HTML (vista previa y PDF) ─────────────────────────────────────────
const FUENTE="Calibri,Carlito,'Segoe UI',Arial,sans-serif";
const B='border:1px solid #000;';
function hojaHTML(movs:MovZodme[], proyecto:string, responsable:string, logo:string){
  const td=(st:string,html:string,attrs='')=>`<td ${attrs} style="${st}">${html}</td>`;
  const lab=`font-weight:bold;font-size:${pt(36)}px;`;
  const h=(i:number)=>`height:${pt(ALTOS_ENC[i])}px`;
  const filas:string[]=[];
  // Filas 1–3: logo, título y código / versión / fecha
  filas.push(`<tr style="${h(0)}">${td('border:none','','rowspan="3"')}${td(`${B}position:relative;padding:0`,`<img src="${esc(logo)}" alt="POWERCHINA" style="position:absolute;left:${LOGO_POS.left}px;top:${LOGO_POS.top}px;width:${LOGO_POS.width}px;height:${LOGO_POS.height}px">`,'colspan="2" rowspan="3"')}`+
    td(`${B}background:#002060;color:#fff;font-weight:bold;font-size:${pt(75)}px;text-align:center;vertical-align:middle`,'CONTROL DE MOVIMIENTOS DEL ZODME','colspan="10" rowspan="3"')+
    td(`${B}font-weight:bold;font-size:${pt(26)}px;text-align:center;vertical-align:middle`,CODIGO_FORMATO)+'</tr>');
  filas.push(`<tr style="${h(1)}">${td(`${B}font-weight:bold;font-size:${pt(26)}px;text-align:center;vertical-align:middle`,'Versión: ')}</tr>`);
  filas.push(`<tr style="${h(2)}">${td(`${B}font-weight:bold;font-size:${pt(26)}px;text-align:center;vertical-align:middle`,'4/9/2026')}</tr>`);
  // Filas 4–5: proyecto y responsable
  filas.push(`<tr style="${h(3)}">${td('border:none','')}${td(`${B}${lab}vertical-align:middle;white-space:nowrap`,'PROYECTO')}${td(`${B}${lab}text-align:center;vertical-align:middle`,esc(proyecto),'colspan="12"')}</tr>`);
  filas.push(`<tr style="${h(4)}">${td('border:none','')}${td(`${B}${lab}vertical-align:middle;white-space:nowrap`,'RESPONSABLE')}${td(`${B}${lab}text-align:center;vertical-align:middle`,esc(responsable),'colspan="12"')}</tr>`);
  // Filas 6–7: títulos de columna
  const enc=`${B}${lab}text-align:center;vertical-align:middle;line-height:1.15`;
  const sub=(t:string,s:string)=>`${t}<br><span style="font-weight:normal">${s}</span>`;
  filas.push(`<tr style="${h(5)}">${td('border:none','')}${td(enc,'Fecha','rowspan="2"')}${td(enc,'Movimiento','colspan="2"')}${td(enc,'Hora','rowspan="2"')}${td(enc,'Placa','rowspan="2"')}${td(enc,'Conductor','rowspan="2"')}`+
    `${td(enc,sub('Origen','(Frente de obra / Poligono / Circuito)'),'rowspan="2"')}${td(enc,sub('Destino','(Disposición final)'),'rowspan="2"')}${td(enc,'Tipo de material','rowspan="2"')}`+
    `${td(enc,sub('Volumen','(m³)'),'rowspan="2"')}${td(enc,'Celda / Sector ZODME','rowspan="2"')}${td(enc,'Responsable','rowspan="2"')}${td(enc,'Observaciones','rowspan="2"')}</tr>`);
  filas.push(`<tr style="${h(6)}">${td('border:none','')}${td(enc,'Entrada')}${td(enc,'Salida')}</tr>`);
  // Filas 8–38: datos
  const dat=`${B}font-size:${pt(TAM_DATOS)}px;vertical-align:middle;padding:0 ${pt(4)}px;overflow:hidden;word-break:break-word;line-height:1.1;`;
  for(let i=0;i<FILAS_POR_HOJA;i++){
    const m=movs[i]; const v=m?filaValores(m):Array(13).fill('');
    filas.push(`<tr style="height:${pt(ALTO_FILA)}px">${td('border:none','')}${v.map((x,j)=>td(dat+(CENTRADAS.includes(j)?'text-align:center;':'text-align:left;'),esc(x))).join('')}</tr>`);
  }
  return `<table style="border-collapse:collapse;table-layout:fixed;width:${ANCHO_HOJA_PX}px;font-family:${FUENTE};color:#000;background:#fff">`+
    `<colgroup>${COLS_PX.map(w=>`<col style="width:${w}px">`).join('')}</colgroup><tbody>${filas.join('')}</tbody></table>`;
}

/** Divide en hojas de 31 filas (al menos una hoja, aunque no haya datos). */
export function paginar(movs:MovZodme[]){ const o=ordenar(movs); const p:MovZodme[][]=[]; for(let i=0;i<o.length;i+=FILAS_POR_HOJA) p.push(o.slice(i,i+FILAS_POR_HOJA)); return p.length?p:[[]]; }

/** Una hoja del formato (para la vista previa en la app). */
export function hojaFormatoHTML(movs:MovZodme[], proyecto:string, responsable:string, logo=LOGO){ return hojaHTML(movs,proyecto,responsable,logo); }

/** Abre el PDF: carta horizontal, una hoja del formato por página, como la configuración de impresión original. */
export function imprimirFormato(movs:MovZodme[], proyecto:string, responsable:string, titulo:string){
  const win=window.open('','_blank');
  if(!win) throw new Error('El navegador bloqueó la ventana del PDF. Permite las ventanas emergentes para esta página.');
  win.document.open();
  win.document.write('<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Generando…</title></head><body style="font-family:sans-serif;padding:24px;color:#555">Generando el formato…</body></html>');
  win.document.close();
  void (async()=>{
    let logo=new URL(LOGO,window.location.origin).href;
    try{
      const r=await fetch(logo);
      if(r.ok){ const blob=await r.blob(); logo=await new Promise<string>((res,rej)=>{ const fr=new FileReader(); fr.onload=()=>res(String(fr.result)); fr.onerror=()=>rej(fr.error); fr.readAsDataURL(blob); }); }
    }catch{ /* se usa la dirección del logo */ }
    if(win.closed) return;
    // Página carta horizontal con las márgenes del formato (izq. 0,28", der. 0,2", sup./inf. 0,75").
    const anchoUtil=(11-0.2756-0.1969)*96, altoUtil=(8.5-0.748*2)*96;
    const zoom=Math.min(anchoUtil/ANCHO_HOJA_PX, altoUtil/ALTO_HOJA_PX).toFixed(4);
    const hojas=paginar(movs).map(p=>`<div class="hoja">${hojaHTML(p,proyecto,responsable,logo)}</div>`).join('');
    win.document.open();
    win.document.write(`<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>${esc(titulo)}</title>
<style>@page{size:letter landscape;margin:0.748in 0.1969in 0.748in 0.2756in}html,body{margin:0;background:#fff}
.hoja{zoom:${zoom};break-after:page;page-break-after:always}.hoja:last-child{break-after:auto;page-break-after:auto}
@media screen{body{background:#eef1f5;padding:16px}.hoja{background:#fff;box-shadow:0 2px 12px rgba(0,0,0,.15);margin:0 auto 24px;width:max-content}}
*{-webkit-print-color-adjust:exact;print-color-adjust:exact}</style></head><body>${hojas}
<script>(function(){var imgs=[].slice.call(document.images);Promise.all(imgs.map(function(i){return i.complete?0:new Promise(function(r){i.onload=i.onerror=r})})).then(function(){setTimeout(function(){window.print()},300)})})()</script></body></html>`);
    win.document.close();
  })();
}

// ── Excel sobre la plantilla original ─────────────────────────────────
function aFecha(iso:string){ const[y,m,d]=iso.split('-').map(Number); return new Date(Date.UTC(y,m-1,d)); }

export async function excelFormato(movs:MovZodme[], proyecto:string, responsable:string):Promise<ExcelJS.Workbook>{
  const res=await fetch(PLANTILLA);
  if(!res.ok) throw new Error(`No se pudo abrir la plantilla del formato ${CODIGO_FORMATO}`);
  const wb=new ExcelJS.Workbook();
  await wb.xlsx.load(await res.arrayBuffer());
  const ws=wb.worksheets[0];
  ws.getCell('C4').value=proyecto;
  ws.getCell('C5').value=responsable;
  const lista=ordenar(movs);
  const hojas=Math.max(1,Math.ceil(lista.length/FILAS_POR_HOJA));
  const ultima=7+hojas*FILAS_POR_HOJA;
  // Más de 31 movimientos: se agregan filas con el mismo estilo de la fila 38 y un salto de página cada 31,
  // y las filas 1–7 se repiten arriba en cada página impresa.
  const modelo=ws.getRow(38);
  for(let r=39;r<=ultima;r++){
    const row=ws.getRow(r); row.height=ALTO_FILA;
    for(let c=1;c<=14;c++) row.getCell(c).style=JSON.parse(JSON.stringify(modelo.getCell(c).style||{}));
  }
  lista.forEach((m,i)=>{
    const row=ws.getRow(8+i);
    const v=filaValores(m);
    v.forEach((x,j)=>{
      const cell=row.getCell(2+j);
      const st=JSON.parse(JSON.stringify(cell.style||{}));
      st.font={...(st.font||{}),name:'Calibri',family:2,size:TAM_DATOS};
      st.alignment={...(st.alignment||{}),vertical:'middle',wrapText:true,...(CENTRADAS.includes(j)?{horizontal:'center',indent:0}:{horizontal:'left',indent:1})};
      cell.style=st;
      if(j===0){ cell.value=aFecha(m.fecha); cell.numFmt='dd/mm/yyyy'; }
      else if(j===9){ cell.value=m.volumen_m3===null||m.volumen_m3===undefined?null:+m.volumen_m3; cell.numFmt='#,##0.##'; }
      else cell.value=x||null;
    });
  });
  for(let h=1;h<hojas;h++) ws.getRow(7+h*FILAS_POR_HOJA).addPageBreak();
  ws.pageSetup.printArea=`A1:N${ultima}`;
  ws.pageSetup.printTitlesRow='1:7';
  ws.pageSetup.fitToPage=true; ws.pageSetup.fitToWidth=1; ws.pageSetup.fitToHeight=hojas;
  return wb;
}

export async function descargarExcel(wb:ExcelJS.Workbook, nombre:string){
  const buf=await wb.xlsx.writeBuffer();
  const blob=new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a'); a.href=url; a.download=nombre; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),4000);
}

export function nombreArchivo(desde:string, hasta:string){
  return `${CODIGO_FORMATO} Control ZODME ${desde}${hasta!==desde?` a ${hasta}`:''}`;
}
