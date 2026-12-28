// Almuerzos del día: consolidado para logística.
// Cada persona que asistió tiene Lugar 1 (circuito o zona), Lugar 2 (polígono o sitio) y quién
// recibe el almuerzo. El consolidado agrupa por Lugar 1 + Lugar 2, suma los almuerzos y deja como
// quien recibe al del PRIMER reporte de ese lugar (el más temprano).
import ExcelJS from 'exceljs';

export interface LugarAlmuerzo { id?:string; lista:1|2; nombre:string; orden:number; activo?:boolean }

/** Fila de asistencia_real con los campos que usa el consolidado. */
export interface FilaAsistAlmuerzo {
  documento_personal:string; asistio:boolean; actividad_id?:string|null;
  almuerzo_lugar1?:string|null; almuerzo_lugar2?:string|null; almuerzo_recibe?:string|null;
  almuerzo_recibe_doc?:string|null; almuerzo_en?:string|null; created_at?:string|null;
}

export interface Comensal { documento:string; nombre:string; especialidad:string; recibe:boolean; cantidad?:number; adicional?:boolean }
/** Almuerzo de personal que no está en la planeación (ej.: conductores de volquetas asignadas). */
export interface AlmuerzoAdicional {
  actividad_id:string; descripcion:string; cantidad:number;
  almuerzo_lugar1:string; almuerzo_lugar2:string; almuerzo_recibe?:string|null; almuerzo_recibe_doc:string; almuerzo_en?:string|null;
}
export interface GrupoAlmuerzo {
  lugar1:string; lugar2:string; recibe:string; recibeDoc:string; reportadoEn:string;
  cantidad:number; personas:Comensal[];
}
/** Misma persona con dos documentos en el catálogo: se cuenta una sola vez y se avisa. */
export interface Repetido { nombre:string; documentos:string[] }
export interface ConsolidadoAlmuerzos {
  fecha:string; grupos:GrupoAlmuerzo[]; total:number; sinLugar:Comensal[]; noAsistieron:Comensal[];
  repetidos:Repetido[];
  /** Asistencia guardada en una actividad que después se borró de la planeación (se cuenta, pero se avisa). */
  sinActividad:Comensal[];
}
const normNombre=(s:string)=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toUpperCase();

const momento=(f:FilaAsistAlmuerzo)=>f.almuerzo_en||f.created_at||'';

export function consolidarAlmuerzos(
  fecha:string, filas:FilaAsistAlmuerzo[], lugares:LugarAlmuerzo[],
  nombreDe:(doc:string)=>string, especialidadDe:(f:FilaAsistAlmuerzo)=>string,
  adicionales:AlmuerzoAdicional[]=[],
  actividadExiste:(f:FilaAsistAlmuerzo)=>boolean=()=>true,
):ConsolidadoAlmuerzos{
  // Cada persona almuerza una sola vez aunque esté en varias actividades: se toma su primer reporte.
  const porPersona=new Map<string,FilaAsistAlmuerzo>();
  const ausentes=new Map<string,FilaAsistAlmuerzo>();
  for(const f of filas){
    if(!f.asistio){ if(!ausentes.has(f.documento_personal.trim())) ausentes.set(f.documento_personal.trim(),f); continue; }
    const prev=porPersona.get(f.documento_personal.trim());
    const completa=(x:FilaAsistAlmuerzo)=>!!(x.almuerzo_lugar1&&x.almuerzo_lugar2);
    if(!prev||(completa(f)&&!completa(prev))||(completa(f)===completa(prev)&&momento(f)<momento(prev))) porPersona.set(f.documento_personal.trim(),f);
  }
  // La misma persona puede estar en el catálogo con dos documentos (error de digitación): si dos
  // documentos tienen exactamente el mismo nombre, almuerza una sola vez.
  const porNombre=new Map<string,string[]>();
  for(const d of porPersona.keys()){ const n=normNombre(nombreDe(d)); if(!n||/^\d+$/.test(n)) continue; porNombre.set(n,[...(porNombre.get(n)||[]),d]); }
  const repetidos:Repetido[]=[];
  for(const docs of porNombre.values()){
    if(docs.length<2) continue;
    const filasP=docs.map(d=>porPersona.get(d)!);
    const completa=(x:FilaAsistAlmuerzo)=>!!(x.almuerzo_lugar1&&x.almuerzo_lugar2);
    const mejor=filasP.slice().sort((a,b)=>Number(completa(b))-Number(completa(a))||momento(a).localeCompare(momento(b)))[0];
    docs.forEach(d=>{ if(porPersona.get(d)!==mejor) porPersona.delete(d); });
    repetidos.push({nombre:nombreDe(mejor.documento_personal),documentos:docs});
  }
  const orden=new Map<string,number>(); lugares.forEach(l=>orden.set(`${l.lista}|${l.nombre}`,l.orden));
  const ord=(lista:1|2,n:string)=>orden.get(`${lista}|${n}`)??99999;
  const grupos=new Map<string,GrupoAlmuerzo>();
  const sinLugar:Comensal[]=[];
  // Orden cronológico: así el primer reporte de cada lugar define quién recibe.
  // Los adicionales entran como filas con cantidad (pueden ser varias personas sin nombre).
  type Item={f:FilaAsistAlmuerzo; c:Comensal};
  const items:Item[]=[...porPersona.values()].map(f=>({f,c:{documento:f.documento_personal,nombre:nombreDe(f.documento_personal),especialidad:especialidadDe(f),recibe:false}}));
  adicionales.forEach((a,i)=>{
    const f:FilaAsistAlmuerzo={documento_personal:`adicional-${i}`,asistio:true,actividad_id:a.actividad_id,almuerzo_lugar1:a.almuerzo_lugar1,almuerzo_lugar2:a.almuerzo_lugar2,
      almuerzo_recibe:a.almuerzo_recibe,almuerzo_recibe_doc:a.almuerzo_recibe_doc,almuerzo_en:a.almuerzo_en};
    items.push({f,c:{documento:f.documento_personal,nombre:a.descripcion||'Personal adicional',especialidad:especialidadDe(f),recibe:false,cantidad:Math.max(1,a.cantidad||1),adicional:true}});
  });
  items.sort((a,b)=>momento(a.f).localeCompare(momento(b.f)));
  for(const {f,c} of items){
    if(!f.almuerzo_lugar1||!f.almuerzo_lugar2){ sinLugar.push(c); continue; }
    const k=`${f.almuerzo_lugar1}|${f.almuerzo_lugar2}`;
    let g=grupos.get(k);
    if(!g){
      g={lugar1:f.almuerzo_lugar1,lugar2:f.almuerzo_lugar2,recibe:f.almuerzo_recibe||'',recibeDoc:f.almuerzo_recibe_doc||'',reportadoEn:momento(f),cantidad:0,personas:[]};
      grupos.set(k,g);
    } else if(!g.recibe&&f.almuerzo_recibe){ g.recibe=f.almuerzo_recibe; g.recibeDoc=f.almuerzo_recibe_doc||''; }
    g.cantidad+=c.cantidad||1; g.personas.push(c);
  }
  const res=[...grupos.values()].sort((a,b)=>ord(1,a.lugar1)-ord(1,b.lugar1)||a.lugar1.localeCompare(b.lugar1,'es')||ord(2,a.lugar2)-ord(2,b.lugar2)||a.lugar2.localeCompare(b.lugar2,'es'));
  for(const g of res){
    g.personas.forEach(p=>{ p.recibe=!!g.recibeDoc&&p.documento.trim()===g.recibeDoc.trim(); });
    g.personas.sort((a,b)=>Number(b.recibe)-Number(a.recibe)||Number(!!a.adicional)-Number(!!b.adicional)||a.nombre.localeCompare(b.nombre,'es'));
  }
  // No asistieron: solo quien no tiene ninguna fila de asistencia en el día.
  const asistieronNombre=new Set([...porPersona.keys()].map(d=>normNombre(nombreDe(d))));
  const noAsistieron=[...ausentes.entries()].filter(([d])=>!porPersona.has(d)&&!asistieronNombre.has(normNombre(nombreDe(d))))
    .map(([d,f])=>({documento:d,nombre:nombreDe(f.documento_personal),especialidad:especialidadDe(f),recibe:false}))
    .sort((a,b)=>a.especialidad.localeCompare(b.especialidad,'es')||a.nombre.localeCompare(b.nombre,'es'));
  sinLugar.sort((a,b)=>a.especialidad.localeCompare(b.especialidad,'es')||a.nombre.localeCompare(b.nombre,'es'));
  const sinActividad=[...porPersona.values()].filter(f=>!actividadExiste(f))
    .map(f=>({documento:f.documento_personal,nombre:nombreDe(f.documento_personal),especialidad:'',recibe:false}))
    .sort((a,b)=>a.nombre.localeCompare(b.nombre,'es'));
  return{fecha,grupos:res,total:res.reduce((s,g)=>s+g.cantidad,0),sinLugar,noAsistieron,repetidos,sinActividad};
}

const esc=(t:string)=>String(t??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c] as string));

export function fechaLarga(iso:string){
  const d=new Date(`${iso}T12:00:00`);
  const s=d.toLocaleDateString('es-CO',{weekday:'long',day:'numeric',month:'long',year:'numeric'});
  return s.charAt(0).toUpperCase()+s.slice(1);
}

/** HTML para imprimir / guardar como PDF: página 1 resumen; después el desglose por lugar. */
export function htmlAlmuerzos(c:ConsolidadoAlmuerzos, proyecto:string):string{
  const css=`
    *{box-sizing:border-box;margin:0;padding:0}
    body{font-family:Arial,Helvetica,sans-serif;color:#13233a;font-size:12px;padding:14px}
    h1{font-size:20px;letter-spacing:.2px}
    .sub{color:#55657a;margin:4px 0 10px}
    .kpi{display:flex;gap:18px;font-weight:bold;color:#1d4f86;margin-bottom:12px;font-size:13px}
    table{width:100%;border-collapse:collapse}
    th,td{border:1px solid #b9c4d3;padding:6px 8px;text-align:left;vertical-align:top}
    th{background:#1e4a7a;color:#fff;font-size:11.5px}
    td.n{text-align:right;font-variant-numeric:tabular-nums;font-weight:bold}
    tr.l1 td{background:#e9f0fa;font-weight:bold;color:#1d4f86}
    tr.tot td{background:#1e4a7a;color:#fff;font-weight:bold;font-size:13px}
    .pagina{break-before:page;page-break-before:always}
    .grupo{break-inside:avoid;page-break-inside:avoid;margin-bottom:14px}
    .gcab{display:flex;justify-content:space-between;gap:10px;background:#dbe8f8;border:1px solid #b9c4d3;border-bottom:0;padding:8px 10px;font-weight:bold;color:#1d4f86;font-size:13px}
    .grec{padding:6px 10px;border:1px solid #b9c4d3;border-bottom:0;background:#fff8dc;color:#6b4e00}
    .nombres{display:grid;grid-template-columns:repeat(3,1fr);border-top:1px solid #b9c4d3;border-left:1px solid #b9c4d3}
    .nombres div{border-right:1px solid #b9c4d3;border-bottom:1px solid #b9c4d3;padding:5px 8px;display:flex;gap:8px}
    .nombres i{color:#7a8798;font-style:normal;min-width:22px;text-align:right;flex-shrink:0}
    .nombres small{color:#7a8798;display:block;font-size:9.5px}
    .dot{display:inline-block;width:8px;height:8px;border-radius:50%;background:#d62828;margin-right:5px}
    .nota{color:#55657a;font-size:10.5px;margin-top:8px}
    .seccion{display:inline-block;background:#1e4a7a;color:#fff;font-weight:bold;letter-spacing:1px;font-size:12px;padding:4px 12px;border-radius:3px;margin-bottom:8px}
    .alerta{border:1px solid #f0b4b4;background:#fdecec;color:#8a1c1c;padding:8px 10px;margin:10px 0}
    @page{size:A4 portrait;margin:10mm}
  `;
  // Resumen: Lugar 1 como encabezado de bloque y sus Lugar 2 debajo.
  const porL1=new Map<string,GrupoAlmuerzo[]>();
  c.grupos.forEach(g=>{ if(!porL1.has(g.lugar1)) porL1.set(g.lugar1,[]); porL1.get(g.lugar1)!.push(g); });
  const filasRes=[...porL1.entries()].map(([l1,gs])=>{
    const sub=gs.reduce((s,g)=>s+g.cantidad,0);
    return `<tr class="l1"><td colspan="2">${esc(l1)}</td><td class="n">${sub}</td><td></td></tr>`+
      gs.map(g=>`<tr><td></td><td>${esc(g.lugar2)}</td><td class="n">${g.cantidad}</td><td>${esc(g.recibe||'—')}</td></tr>`).join('');
  }).join('');
  const resumen=`
    <div class="seccion">RESUMEN</div>
    <h1>SOLICITUD DE ALMUERZOS · CONSOLIDADO</h1>
    <p class="sub">${esc(fechaLarga(c.fecha))} · ${esc(proyecto)}</p>
    <div class="kpi"><span>Total: ${c.total} almuerzos</span><span>${c.grupos.length} lugar${c.grupos.length===1?'':'es'} de entrega</span>${c.sinLugar.length?`<span style="color:#b42318">${c.sinLugar.length} sin almuerzo asignado</span>`:''}<span style="color:#55657a">${c.noAsistieron.length} no asistieron</span></div>
    ${c.repetidos.length?`<div class="alerta"><b>⚠ ${c.repetidos.length===1?'Una persona aparece':`${c.repetidos.length} personas aparecen`} con dos documentos en el catálogo</b> (se cuenta una sola vez): ${esc(c.repetidos.map(r=>`${r.nombre} (${r.documentos.join(' y ')})`).join('; '))}. Hay que corregir el catálogo.</div>`:''}
    ${c.sinActividad.length?`<div class="alerta"><b>⚠ ${c.sinActividad.length} persona${c.sinActividad.length>1?'s están':' está'} en una actividad que se borró de la planeación</b> (se cuentan en el total): ${esc(c.sinActividad.map(p=>p.nombre).join(', '))}. Ver «Personal sin almuerzo asociado».</div>`:''}
    ${c.sinLugar.length?`<div class="alerta"><b>⚠ ${c.sinLugar.length} persona${c.sinLugar.length>1?'s asistieron':' asistió'} sin almuerzo asignado.</b> No están en el total. Ver «Personal sin almuerzo asociado».</div>`:''}
    <table><thead><tr><th style="width:24%">Lista 1 · Lugar</th><th style="width:30%">Lista 2 · Lugar a detalle</th><th style="width:12%;text-align:right">Almuerzos</th><th>Quién recibe</th></tr></thead>
    <tbody>${filasRes||'<tr><td colspan="4">Sin almuerzos reportados</td></tr>'}<tr class="tot"><td colspan="2">TOTAL ALMUERZOS</td><td class="n">${c.total}</td><td></td></tr></tbody></table>
    <p class="nota">Si dos o más grupos comen en el mismo lugar, se suman y queda como quien recibe la persona del primer reporte.</p>`;
  const detalle=c.grupos.map(g=>`
    <div class="grupo">
      <div class="gcab"><span>${esc(g.lugar1)} · ${esc(g.lugar2)}</span><span>${g.cantidad} almuerzo${g.cantidad>1?'s':''}</span></div>
      <div class="grec"><span class="dot"></span>Recibe: <b>${esc(g.recibe||'Sin indicar')}</b></div>
      <div class="nombres">${(()=>{ let n=0; return g.personas.map(p=>{ const k=p.cantidad||1; const desde=n+1; n+=k;
        return `<div><i>${k>1?`${desde}-${n}`:desde}</i><span>${p.recibe?'<span class="dot"></span><b>':''}${esc(p.nombre)}${k>1?` × ${k}`:''}${p.recibe?'</b>':''}<small>${esc(p.especialidad)}${p.adicional?' · adicional':''}</small></span></div>`; }).join(''); })()}</div>
    </div>`).join('');
  const tabla=(l:Comensal[])=>`<div class="nombres">${l.map((p,i)=>`<div><i>${i+1}</i><span>${esc(p.nombre)}<small>${esc(p.especialidad)}</small></span></div>`).join('')}</div>`;
  const sin=`<div class="pagina"><div class="seccion" style="background:#8a1c1c">PERSONAL SIN ALMUERZO ASOCIADO</div><h1>PERSONAL SIN ALMUERZO ASOCIADO</h1><p class="sub">${esc(fechaLarga(c.fecha))} · quiénes no tienen almuerzo en este reporte</p>
    <div class="grupo"><div class="gcab" style="background:#fdecec;color:#8a1c1c"><span>⚠ Asistieron y NO tienen almuerzo asignado</span><span>${c.sinLugar.length}</span></div>
      ${c.sinLugar.length?tabla(c.sinLugar):'<div class="grec" style="background:#ecfdf3;color:#05603a;border-bottom:1px solid #b9c4d3">Todas las personas que asistieron tienen almuerzo asignado.</div>'}</div>
    <div class="grupo"><div class="gcab" style="background:#eef1f5;color:#344054"><span>No asistieron (no se pide almuerzo)</span><span>${c.noAsistieron.length}</span></div>
      ${c.noAsistieron.length?tabla(c.noAsistieron):'<div class="grec" style="background:#fff;color:#55657a;border-bottom:1px solid #b9c4d3">Nadie quedó marcado como ausente.</div>'}</div>
    ${c.sinActividad.length?`<div class="grupo"><div class="gcab" style="background:#fff4e5;color:#8a4b00"><span>⚠ Su actividad se borró de la planeación (revisar)</span><span>${c.sinActividad.length}</span></div>${tabla(c.sinActividad)}</div>`:''}
    ${c.repetidos.length?`<div class="grupo"><div class="gcab" style="background:#fff4e5;color:#8a4b00"><span>⚠ Misma persona con dos documentos en el catálogo (contada una vez)</span><span>${c.repetidos.length}</span></div>${tabla(c.repetidos.map(r=>({documento:r.documentos[0],nombre:r.nombre,especialidad:`Documentos: ${r.documentos.join(' y ')}`,recibe:false})))}</div>`:''}
  </div>`;
  return `<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Almuerzos ${esc(c.fecha)}</title><style>${css}</style></head><body>
    ${resumen}
    ${c.grupos.length?`<div class="pagina"><div class="seccion">DETALLE DE ALMUERZOS</div><h1>DETALLE DE ALMUERZOS</h1><p class="sub">${esc(fechaLarga(c.fecha))} · <span class="dot"></span>quien recibe los almuerzos</p>${detalle}</div>`:''}
    ${sin}
  </body></html>`;
}

export async function excelAlmuerzos(c:ConsolidadoAlmuerzos):Promise<Blob>{
  const wb=new ExcelJS.Workbook();
  // Fila 1: leyenda de la hoja; fila 2: encabezados (se congelan las dos).
  const cab=(ws:ExcelJS.Worksheet,leyenda:string,color='FF1E4A7A')=>{
    const n=ws.columnCount;
    ws.spliceRows(1,0,[leyenda]);
    ws.mergeCells(1,1,1,n);
    const t=ws.getRow(1); t.height=24;
    const c1=t.getCell(1); c1.font={bold:true,size:14,color:{argb:'FFFFFFFF'}}; c1.alignment={vertical:'middle'};
    c1.fill={type:'pattern',pattern:'solid',fgColor:{argb:color}};
    const r=ws.getRow(2); r.font={bold:true,color:{argb:'FFFFFFFF'}}; r.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF1E4A7A'}};
    ws.views=[{state:'frozen',ySplit:2}];
  };
  const r=wb.addWorksheet('RESUMEN');
  r.columns=[{header:'Lugar',width:26},{header:'Lugar a detalle',width:32},{header:'Almuerzos',width:12},{header:'Quién recibe',width:32}];
  c.grupos.forEach(g=>r.addRow([g.lugar1,g.lugar2,g.cantidad,g.recibe]));
  const t=r.addRow(['TOTAL','',c.total,'']); t.font={bold:true};
  cab(r,'RESUMEN');
  const d=wb.addWorksheet('DETALLE DE ALMUERZOS');
  d.columns=[{header:'Lugar',width:24},{header:'Lugar a detalle',width:30},{header:'N°',width:6},{header:'Nombre',width:34},{header:'Cantidad',width:10},{header:'Especialidad',width:22},{header:'Quién recibe',width:30}];
  c.grupos.forEach(g=>g.personas.forEach((p,i)=>d.addRow([g.lugar1,g.lugar2,i+1,p.adicional?`${p.nombre} (adicional)`:p.nombre,p.cantidad||1,p.especialidad,g.recibe])));
  cab(d,'DETALLE DE ALMUERZOS');
  const x=wb.addWorksheet('PERSONAL SIN ALMUERZO ASOCIADO');
  x.columns=[{header:'Situación',width:40},{header:'Nombre',width:34},{header:'Especialidad',width:22}];
  c.sinLugar.forEach(p=>x.addRow(['Asistió sin almuerzo asignado',p.nombre,p.especialidad]));
  c.noAsistieron.forEach(p=>x.addRow(['No asistió',p.nombre,p.especialidad]));
  c.sinActividad.forEach(p=>x.addRow(['Su actividad se borró de la planeación (revisar)',p.nombre,'']));
  c.repetidos.forEach(r=>x.addRow([`Dos documentos en el catálogo: ${r.documentos.join(' y ')}`,r.nombre,'']));
  cab(x,'PERSONAL SIN ALMUERZO ASOCIADO','FF8A1C1C');
  const buf=await wb.xlsx.writeBuffer();
  return new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
