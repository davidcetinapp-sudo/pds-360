// Formato F-AM-517-12 "Inspección Kit Ambiental": datos, vista del formato (pantalla y PDF) y Excel.
//
// · Excel: se usa el archivo original del sistema de calidad (public/formatos/F-AM-517-12.xlsx) como
//   plantilla y solo se llenan sus casillas; así el logo, colores, celdas, código y versión no cambian.
// · Pantalla y PDF: una réplica en HTML con las mismas medidas, colores y textos del formato.
import ExcelJS from 'exceljs';

export type Estado = 'Malo'|'Bueno'|'Inexistente'|'No aplica';
export type Conclusion = 'Adquirir'|'Cambiar'|'Conservar';
export const ESTADOS:Estado[] = ['Malo','Bueno','Inexistente','No aplica'];
export const CONCLUSIONES:Conclusion[] = ['Adquirir','Cambiar','Conservar'];
/** La app propone la conclusión según el estado; el técnico la puede cambiar. */
export const CONCLUSION_PROPUESTA:Partial<Record<Estado,Conclusion>> = { Malo:'Cambiar', Bueno:'Conservar', Inexistente:'Adquirir' };

export interface ElementoDef { clave:string; nombre:string; formato:string; cantidad:string; cantidadFormato:string }
/** Los 14 elementos, en el orden y con el texto del formato (fila 13 a 26). */
export const ELEMENTOS:ElementoDef[] = [
  {clave:'maleta',        nombre:'Maleta o recipiente contenedor de los elementos del kit', formato:'Maleta o recipiente contenedor de los elementos del kit', cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'gafas',         nombre:'Gafas de seguridad',                       formato:'Gafas de seguridad',                       cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'tapabocas',     nombre:'Tapabocas',                                formato:'Tapabocas',                                cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'guantes',       nombre:'Guantes de nitrilo',                       formato:'Guantes de nitrilo',                       cantidad:'1 Par',      cantidadFormato:'1 Par'},
  {clave:'cinta',         nombre:'Cinta de seguridad',                       formato:'Cinta de seguridad',                       cantidad:'1 Rollo',    cantidadFormato:'1 Rollo'},
  {clave:'pala',          nombre:'Recogedor o Pala',                         formato:'Recogedor o Pala',                         cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'absorbente',    nombre:'Material absorbente biodegradable',        formato:'Material absorbente biodegradable',        cantidad:'1 Paquete',  cantidadFormato:'1 Paquete'},
  {clave:'bolsas',        nombre:'Cantidad de Bolsas Rojas',                 formato:'Cantidad de Bolsas Rojas',                 cantidad:'2 Unidades', cantidadFormato:'2 Unidades'},
  {clave:'instructivo',   nombre:'Instructivo de uso de elementos del kit',  formato:'Instructivo de uso de elementos del kit',  cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'desengrasante', nombre:'Desengrasante',                            formato:'Desegrasante',                             cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'tela',          nombre:'Tela oleofílica',                          formato:'Tela oleofilica',                          cantidad:'2 Unidades', cantidadFormato:'2 Unidad'},
  {clave:'barrera',       nombre:'Barrera absorbente',                       formato:'Barrera absorbente',                       cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'masilla',       nombre:'Masilla epóxica',                          formato:'Masilla epoxica',                          cantidad:'1 Unidad',   cantidadFormato:'1 Unidad'},
  {clave:'estacas',       nombre:'Estacas de madera para señalizar',         formato:'Estacas de madera para señalizar',         cantidad:'4 Unidades', cantidadFormato:'4 Unidades'},
];

export interface ElemInsp { clave:string; nombre:string; estado:Estado|''; conclusion:Conclusion|''; observacion:string }
export interface Kit {
  id:string; codigo:string; lugar:string; area_id:string|null; suelo:'impermeabilizado'|'natural';
  mantenimiento:boolean; frecuencia_mes:number; activo:boolean; retirado_en:string|null; retiro_motivo:string|null; creado_por?:string|null; created_at?:string;
}
export interface Inspeccion {
  id:string; kit_id:string; fecha:string; nombre_registra:string; proyecto:string; lugar:string;
  elementos:ElemInsp[]; observaciones:string|null; firma_inspector:string|null; responsable_hallazgos?:string|null;
  firma_jefe?:string|null; firma_jefe_nombre?:string|null; firma_hse?:string|null; firma_hse_nombre?:string|null;
  usuario_id?:string|null; created_at?:string;
}

/** Notas fijas del formato (celda A30). */
export const NOTAS_FORMATO = '\n* Desengrasante solo aplica para el área de mantenimiento o suelos impermeabilizados.\n* Material absorbente biodegradable solo aplica para áreas o suelos impermeabilizados';

/** Según las notas del formato: qué elementos no aplican en un kit. */
export function noAplicaEn(kit:Pick<Kit,'suelo'|'mantenimiento'>):Set<string>{
  const s=new Set<string>();
  const imper=kit.suelo==='impermeabilizado';
  if(!imper&&!kit.mantenimiento) s.add('desengrasante');
  if(!imper) s.add('absorbente');
  return s;
}

/** Elementos vacíos para una inspección nueva; los que no aplican en el kit salen ya en "No aplica". */
export function elementosIniciales(kit:Pick<Kit,'suelo'|'mantenimiento'>):ElemInsp[]{
  const na=noAplicaEn(kit);
  return ELEMENTOS.map(e=>({clave:e.clave,nombre:e.nombre,estado:na.has(e.clave)?'No aplica':'',conclusion:'',observacion:''}));
}

/** Texto de "3. Observaciones generales": las del técnico, las de cada elemento y las notas fijas del formato. */
export function textoObservaciones(insp:Pick<Inspeccion,'observaciones'|'elementos'>):string{
  const lineas:string[]=[];
  if(insp.observaciones?.trim()) lineas.push(insp.observaciones.trim());
  for(const e of insp.elementos) if(e.observacion?.trim()) lineas.push(`${e.nombre}: ${e.observacion.trim()}`);
  return lineas.join('\n');
}

export function resumen(elementos:ElemInsp[]){
  const r={Conservar:0,Adquirir:0,Cambiar:0,'No aplica':0,buenos:0,aplican:0};
  for(const e of elementos){
    if(e.estado==='No aplica'){ r['No aplica']++; continue; }
    if(e.estado) r.aplican++;
    if(e.estado==='Bueno') r.buenos++;
    if(e.conclusion) r[e.conclusion]++;
  }
  return r;
}

export function fechaDMY(iso:string){ const[y,m,d]=(iso||'').slice(0,10).split('-'); return d?`${d}/${m}/${y}`:''; }

const esc=(s:unknown)=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]!));
const imgSegura=(s?:string|null)=>s&&/^data:image\/(png|jpeg);base64,[A-Za-z0-9+/=]+$/.test(s)?s:'';

// Medidas del formato original: ancho de columnas (A..K, en caracteres) y alto de filas (1..30, en puntos).
const ANCHOS=[10.71,13.57,10.71,13.14,10.71,10.71,10.71,10.71,13,10.71,10.71];
const ALTOS=[12.75,12.75,12.75,12.75,21.6,21.6,21.6,21.6,12.75,12.75,12.6,12.75,27.75,24.75,24,21.75,25.5,24,24.75,22.5,24,24,24,24,25.5,25.5,12.75,38.45,12.75,47.45];
const px=(ch:number)=>Math.round(ch*7+5);
const pt=(n:number)=>Math.round(n*4/3);
const AZUL_CLARO='#dce6f1', AZUL_OSC='#002060';

/**
 * El formato diligenciado en HTML, igual al del sistema de calidad. Se usa en la pantalla y en el PDF.
 * `logo` es la dirección del logo de Powerchina (el mismo que trae el archivo del formato).
 */
export function formatoHTML(insp:Inspeccion, logo:string):string{
  const b='border:1px solid #000;';
  const c=(txt:string,extra='',attrs='')=>`<td ${attrs} style="${b}text-align:center;vertical-align:middle;padding:1px 3px;${extra}">${txt}</td>`;
  const fila=(n:number,celdas:string)=>`<tr style="height:${pt(ALTOS[n-1])}px">${celdas}</tr>`;
  const bold='font-weight:700;';
  const obsUsuario=textoObservaciones(insp);
  const obs=(obsUsuario?obsUsuario:'')+NOTAS_FORMATO;
  const altoObs=Math.max(pt(47.45), obs.split('\n').length*15+8);
  const porClave=new Map(insp.elementos.map(e=>[e.clave,e]));
  const X=(on:boolean,color:string)=>on?`<span style="color:${color};font-size:26px;line-height:1">X</span>`:'';
  const firma=(src?:string|null,nombre?:string|null)=>{
    const s=imgSegura(src);
    return `${s?`<img src="${s}" alt="Firma" style="max-height:${pt(38.45)-14}px;max-width:95%;display:block;margin:0 auto">`:''}${nombre?`<div style="font-size:9px">${esc(nombre)}</div>`:''}`;
  };
  const filas:string[]=[];
  filas.push(fila(1,
    `<td colspan="2" rowspan="3" style="${b}text-align:center;vertical-align:middle;padding:2px"><img src="${esc(logo)}" alt="Powerchina" style="max-width:100%;max-height:${pt(12.75*3)-4}px"></td>`+
    c('INSPECCIÓN KIT AMBIENTAL',`${bold}font-size:22pt;color:#fff;background:${AZUL_OSC};`,'colspan="7" rowspan="3"')+
    c('F-AM-517-12',`font-size:10pt;color:#fff;background:${AZUL_OSC};`,'colspan="2"')));
  filas.push(fila(2,c('Versión: 5',`font-size:10pt;color:#fff;background:${AZUL_OSC};`,'colspan="2"')));
  filas.push(fila(3,c('4/9/2026',`font-size:10pt;color:#fff;background:${AZUL_OSC};`,'colspan="2"')));
  filas.push(fila(4,c('1. DATOS GENERALES DE LA INSPECCIÓN AL KIT',`${bold}background:${AZUL_CLARO};`,'colspan="11"')));
  const dato=(n:number,et:string,v:string)=>filas.push(fila(n,c(et,bold,'colspan="4"')+c(esc(v),bold,'colspan="7"')));
  dato(5,'Fecha de la inspección',fechaDMY(insp.fecha));
  dato(6,'Nombre de quien registra la información',insp.nombre_registra);
  dato(7,'Proyecto ',insp.proyecto);
  dato(8,'Lugar de Ubicación del Kit',insp.lugar);
  filas.push(fila(9,c('Frecuencia de inspección: 1 vez antes de iniciar un proyecto ',bold,'colspan="11"')));
  filas.push(fila(10,c('2. INSPECCIÓN DEL KIT  PARA ATENCIÓN DE EMERGENCIA DE DERRAME DE SUSTANCIAS PELIGROSAS',`${bold}background:${AZUL_CLARO};`,'colspan="11"')));
  filas.push(fila(11,c('ELEMENTO',bold,'colspan="3" rowspan="2"')+c('CANTIDAD REQUERIDA',bold,'rowspan="2"')+c('ESTADO DEL ELEMENTO',bold,'colspan="4"')+c('CONCLUSIÓN SEGÚN INSPECCIÓN',bold,'colspan="3"')));
  filas.push(fila(12,['MALO','BUENO','INEXISTENTE','NO APLICA'].map(t=>c(t,`${bold}font-size:8pt;background:#8db3e2;`)).join('')+['ADQUIRIR','CAMBIAR','CONSERVAR'].map(t=>c(t,`${bold}font-size:8pt;background:#d99594;`)).join('')));
  ELEMENTOS.forEach((d,i)=>{
    const e=porClave.get(d.clave);
    filas.push(fila(13+i,
      c(esc(d.formato),'','colspan="3"')+c(esc(d.cantidadFormato))+
      ESTADOS.map(s=>c(X(e?.estado===s,'#0070c0'))).join('')+
      CONCLUSIONES.map(s=>c(X(e?.conclusion===s,'#c00000'))).join('')));
  });
  filas.push(fila(27,c('FIRMA DE QUIEN REALIZA LA INSPECCIÓN',bold,'colspan="4"')+c('FIRMA DEL JEFE DE AREA',bold,'colspan="4"')+c('FIRMA RESPONSABLE HSE',bold,'colspan="3"')));
  filas.push(fila(28,c(firma(insp.firma_inspector),'','colspan="4"')+c(firma(insp.firma_jefe,insp.firma_jefe_nombre),'','colspan="4"')+c(firma(insp.firma_hse,insp.firma_hse_nombre),'','colspan="3"')));
  filas.push(fila(29,c('3. OBSERVACIONES GENERALES',`${bold}background:${AZUL_CLARO};`,'colspan="11"')));
  filas.push(`<tr style="height:${altoObs}px"><td colspan="11" style="${b}text-align:left;vertical-align:top;padding:2px 4px;font-size:9pt;white-space:pre-wrap">${esc(obs)}</td></tr>`);
  const cols=ANCHOS.map(w=>`<col style="width:${px(w)}px">`).join('');
  const ancho=ANCHOS.reduce((a,w)=>a+px(w),0);
  return `<table class="formato-f-am-517-12" style="border-collapse:collapse;table-layout:fixed;width:${ancho}px;font-family:Calibri,Carlito,'Segoe UI',Arial,sans-serif;font-size:10pt;color:#000;background:#fff"><colgroup>${cols}</colgroup><tbody>${filas.join('')}</tbody></table>`;
}
export const ANCHO_FORMATO_PX = ANCHOS.reduce((a,w)=>a+px(w),0);

/** Abre el formato listo para imprimir o guardar como PDF (tamaño carta, vertical). */
export function imprimirFormato(insp:Inspeccion, logoAbs:string, titulo:string){
  // La ventana se abre de inmediato (si no, el navegador la bloquea) y el logo se incrusta
  // como dataURL para que esté cargado antes de imprimir.
  const win=window.open('','_blank');
  if(!win) throw new Error('El navegador bloqueó la ventana del PDF. Permite las ventanas emergentes para esta página.');
  win.document.open();
  win.document.write('<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Generando…</title></head><body style="font-family:sans-serif;padding:24px;color:#555">Generando el formato…</body></html>');
  win.document.close();
  const zoom=(720/ANCHO_FORMATO_PX).toFixed(3);
  void (async()=>{
    let logo=logoAbs;
    try{
      const r=await fetch(logoAbs);
      if(r.ok){
        const blob=await r.blob();
        logo=await new Promise<string>((res,rej)=>{ const fr=new FileReader(); fr.onload=()=>res(String(fr.result)); fr.onerror=()=>rej(fr.error); fr.readAsDataURL(blob); });
      }
    }catch{ /* se usa la URL directa */ }
    if(win.closed) return;
    win.document.open();
    win.document.write(`<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>${esc(titulo)}</title>
<style>@page{size:letter portrait;margin:10mm}html,body{margin:0;background:#fff}
.hoja{zoom:${zoom};margin:0 auto}
@media screen{body{background:#eef1f5;padding:16px}.hoja{background:#fff;box-shadow:0 2px 12px rgba(0,0,0,.15);width:max-content}}
*{-webkit-print-color-adjust:exact;print-color-adjust:exact}</style></head>
<body><div class="hoja">${formatoHTML(insp,logo)}</div>
<script>(function(){var imgs=[].slice.call(document.images);Promise.all(imgs.map(function(i){return i.complete?0:new Promise(function(r){i.onload=i.onerror=r})})).then(function(){setTimeout(function(){window.print()},300)})})()</script></body></html>`);
    win.document.close();
  })();
}

function base64DeDataUrl(d:string){ return d.split(',')[1]||''; }
async function tamanoImagen(d:string):Promise<{w:number;h:number}>{
  return new Promise(res=>{ const i=new Image(); i.onload=()=>res({w:i.naturalWidth||300,h:i.naturalHeight||100}); i.onerror=()=>res({w:300,h:100}); i.src=d; });
}

/** Llena la plantilla original F-AM-517-12 con la inspección. */
export async function excelInspeccion(insp:Inspeccion):Promise<ExcelJS.Workbook>{
  const res=await fetch('/formatos/F-AM-517-12.xlsx');
  if(!res.ok) throw new Error('No se pudo abrir la plantilla del formato F-AM-517-12');
  const wb=new ExcelJS.Workbook();
  await wb.xlsx.load(await res.arrayBuffer());
  const ws=wb.worksheets[0];
  ws.getCell('E5').value=fechaDMY(insp.fecha);
  ws.getCell('E6').value=insp.nombre_registra;
  ws.getCell('E7').value=insp.proyecto;
  ws.getCell('E8').value=insp.lugar;
  const porClave=new Map(insp.elementos.map(e=>[e.clave,e]));
  ELEMENTOS.forEach((d,i)=>{
    const r=13+i, e=porClave.get(d.clave);
    ESTADOS.forEach((s,j)=>{ ws.getCell(r,5+j).value=e?.estado===s?'X':null; });
    CONCLUSIONES.forEach((s,j)=>{ ws.getCell(r,9+j).value=e?.conclusion===s?'X':null; });
  });
  // Firmas: imagen dentro de su casilla de la fila 28 (A:D, E:H, I:K)
  const casillas:[string|null|undefined,string|null|undefined,number,number][]=[
    [insp.firma_inspector,null,0,4],[insp.firma_jefe,insp.firma_jefe_nombre,4,8],[insp.firma_hse,insp.firma_hse_nombre,8,11]];
  for(const[src,nombre,c1] of casillas){
    if(nombre) { const cel=ws.getCell(28,c1+1); cel.value=nombre; cel.alignment={horizontal:'center',vertical:'bottom',wrapText:true}; cel.font={name:'Calibri',size:8}; }
    const s=imgSegura(src); if(!s) continue;
    const {w,h}=await tamanoImagen(s);
    const alto=nombre?36:46, ancho=Math.min(220, Math.round(w*alto/h));
    const id=wb.addImage({base64:base64DeDataUrl(s),extension:s.startsWith('data:image/png')?'png':'jpeg'});
    ws.addImage(id,{tl:{col:c1+0.4,row:27.04},ext:{width:ancho,height:alto},editAs:'oneCell'});
  }
  const obs=textoObservaciones(insp);
  const cel=ws.getCell('A30');
  const texto=(obs?obs:'')+NOTAS_FORMATO;
  cel.value=texto;
  ws.getRow(30).height=Math.max(47.45, texto.split('\n').length*12.5);
  return wb;
}

export async function descargarExcel(wb:ExcelJS.Workbook, nombre:string){
  const buf=await wb.xlsx.writeBuffer();
  const blob=new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a'); a.href=url; a.download=nombre; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),4000);
}

/** Nombre de archivo seguro: "F-AM-517-12 KIT-022 2026-12-13". */
export function nombreArchivo(codigo:string, fecha:string){ return `F-AM-517-12 ${codigo} ${fecha}`.replace(/[\\/:*?"<>|]+/g,'-'); }

export interface HallazgoRow {
  id:string; origen:string; inspeccion_id:string|null; kit_id:string|null; fecha:string; punto:string; elemento:string|null;
  descripcion:string; accion:string|null; responsable:string|null; fecha_compromiso:string|null; estado:'abierto'|'cerrado';
  cierre_fecha:string|null; cierre_obs:string|null; cierre_evidencia:string|null; created_at?:string;
}

const FUENTE_TITULO:Partial<ExcelJS.Font>={bold:true,color:{argb:'FFFFFFFF'}};
function encabezado(ws:ExcelJS.Worksheet, titulos:string[]){
  const r=ws.addRow(titulos);
  r.eachCell(c=>{ c.font=FUENTE_TITULO; c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF002060'}}; c.alignment={vertical:'middle',horizontal:'center',wrapText:true}; });
  r.height=30;
  ws.autoFilter={from:{row:1,column:1},to:{row:1,column:titulos.length}};
  ws.views=[{state:'frozen',ySplit:1}];
}

/** Excel consolidado del mes: todas las inspecciones (una fila cada una) y la matriz de hallazgos. */
export function excelConsolidado(insps:Inspeccion[], kits:Map<string,Kit>, hallazgos:HallazgoRow[], estadoHallazgo:(h:HallazgoRow)=>string):ExcelJS.Workbook{
  const wb=new ExcelJS.Workbook();
  const ws=wb.addWorksheet('Inspecciones');
  encabezado(ws,['Fecha','Kit','Lugar','Registra','Proyecto',...ELEMENTOS.flatMap(e=>[`${e.nombre} · Estado`,`${e.nombre} · Conclusión`,`${e.nombre} · Observación`]),'Conservar','Adquirir','Cambiar','No aplica','Observaciones generales']);
  for(const i of insps){
    const m=new Map(i.elementos.map(e=>[e.clave,e])); const r=resumen(i.elementos);
    ws.addRow([fechaDMY(i.fecha),kits.get(i.kit_id)?.codigo||'',i.lugar,i.nombre_registra,i.proyecto,
      ...ELEMENTOS.flatMap(e=>{const x=m.get(e.clave);return [x?.estado||'',x?.conclusion||'',x?.observacion||''];}),
      r.Conservar,r.Adquirir,r.Cambiar,r['No aplica'],i.observaciones||'']);
  }
  ws.columns.forEach((c,ix)=>{ c.width=ix<5?[11,10,28,26,30][ix]:14; });
  const wh=wb.addWorksheet('Matriz de hallazgos');
  encabezado(wh,['Fecha','Origen','Punto','Hallazgo','Responsable','Fecha de cierre','Estado','Cerrado el','Observación de cierre']);
  for(const h of hallazgos){
    wh.addRow([fechaDMY(h.fecha),h.origen==='kit_ambiental'?'Kit Ambiental':h.origen,h.punto,h.descripcion,h.responsable||'',fechaDMY(h.fecha_compromiso||''),estadoHallazgo(h),fechaDMY(h.cierre_fecha||''),h.cierre_obs||'']);
  }
  wh.columns.forEach((c,ix)=>{ c.width=[11,14,28,44,20,14,11,12,36][ix]; });
  return wb;
}
