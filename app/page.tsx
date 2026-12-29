'use client';
export const dynamic = 'force-dynamic';
// Powerchina PDS 360 v2.2
import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { supabase, type Profile, type UserRole } from '@/lib/supabase';
import { isAuthRetryableFetchError } from '@supabase/supabase-js';
import { Icono } from '@/components/Icono';
import { TorreControl } from '@/components/TorreControl';
import { KitAmbientalModule, GrillaModulos, KitDefs, codigoDeQR, type ModuloItem } from '@/components/KitAmbiental';
import { ICONOS_MODULO } from '@/lib/kit/arte';
import { limpiarCopias, enviarCola as enviarColaKit, pendientesDe as pendientesKit } from '@/lib/kit/cola';
import { ZodmeModule } from '@/components/Zodme';
import { HumectacionModule } from '@/components/Humectacion';
import { enviarColaHum, pendientesHum, limpiarCopiasHum } from '@/lib/humectacion/cola';
import { limpiarCopiasZodme, enviarCola as enviarColaZodme, pendientesDe as pendientesZodme } from '@/lib/zodme/cola';
import { ResponsiveContainer, RadialBarChart, RadialBar, PolarAngleAxis, LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, BarChart, Bar, PieChart, Pie, Cell, Legend, ComposedChart, ReferenceLine } from 'recharts';
import { LibroExcel, leerFilasExcel } from '@/lib/excel';
import ExcelJS from 'exceljs';
import { consolidarAlmuerzos, htmlAlmuerzos, excelAlmuerzos, type LugarAlmuerzo, type FilaAsistAlmuerzo, type AlmuerzoAdicional } from '@/lib/almuerzos';
import { PROYECTO_NOMBRE } from '@/lib/proyecto';

// ── TIPOS ─────────────────────────────────────────────────────────
type AppView = 'home'|'especialidad'|'configuracion'|'direccion'|'insp'|'kit'|'registros'|'zodme'|'humectacion'|'planear'|'asistencia'|'reporte'|'solicitudes'|'dashboard'|'informes'|'catalogos'|'maquinaria'|'config_act'|'usuarios';

interface EspAct  { id:string; especialidad_es:string; especialidad_en:string; actividad_es:string; actividad_en:string; activo?:boolean; }
interface Area     { id:string; area_es:string; area_en:string; activo?:boolean; }
interface Lider    { id:string; nombre:string; documento:string; cargo_es:string; activo?:boolean; }
interface Personal { id:string; nombre:string; documento:string; cargo_es:string; tipo?:string; empresa?:string; activo?:boolean; }
interface Maq      { id:string; tipo:string; item_id:string; nombre:string; estado:string; horas_acum_operativas?:number; horas_acum_standby?:number; }
interface ConfigAct{ id:string; actividad_id:string; especialidad_id:string; tipo:string; unidad_es:string; unidad_en?:string; meta_total?:number; tiene_meta?:boolean; es_medible?:boolean; rendimiento_esperado?:number; rendimiento_por?:string; acumulado_previo?:number; tiene_items_unicos?:boolean; tipo_grafica?:'barras'|'tendencia'|'curva_s'|'torta'|'gauge'|'ninguna'; }
interface ItemDatabase { id:string; config_actividad_id:string; nombre:string; columnas:{nombre:string;tipo:string}[]; bloqueo_tipo:'permanente'|'temporal'; activo:boolean; }
interface ItemDB { id:string; database_id:string; datos:Record<string,string>; bloqueado:boolean; bloqueado_fecha:string|null; bloqueado_en_reporte:string|null; }
interface Catalogs { especialidades_actividades:EspAct[]; areas:Area[]; lideres:Lider[]; personal:Personal[]; lugares_almuerzo?:LugarAlmuerzo[]; }
interface Notif    { id:string; titulo:string; mensaje:string; leida:boolean; created_at:string; }
interface SuspItem { uid:string; tipo_susp:string; otro_desc:string; hora_inicio:string; hora_fin:string; descripcion:string; }
interface SuspActividad { uid:string; actividad_id:string; tipo:string; otro_desc:string; parcial:boolean; hora_inicio:string; hora_fin:string; observacion:string; }
interface AsistItem{ personal_id:string; documento_personal:string; nombre:string; cargo_es:string; asistio:boolean; motivo_ausencia:string; ausencia_parcial:boolean; hora_ausencia_ini:string; hora_ausencia_fin:string; jornada_parcial:boolean; hora_jornada_ini:string; hora_jornada_fin:string; es_adicional?:boolean; asistencia_real_id?:string; actividad_es?:string; cambioActividad?:boolean; novedad?:string; }
interface AsistPersonaForm {
  personal_id:string; documento_personal:string; nombre:string; cargo_es:string;
  actividad_original_id:string; actividad_real_id:string;
  asistio:boolean; conJustificacion:boolean; motivo_ausencia:string; novedad:string;
  asistencia_real_id?:string; es_lider?:boolean;
  // Almuerzo: obligatorio si asistió (Lugar 1, Lugar 2 y quién recibe).
  almuerzo_lugar1:string; almuerzo_lugar2:string; almuerzo_recibe_doc:string; almuerzo_en?:string;
  // Ya ligada al reporte del día: se muestra, pero no se cambia ni se vuelve a guardar.
  enviada?:boolean;
}
interface AdicionalForm { uid:string; descripcion:string; cantidad:string; almuerzo_lugar1:string; almuerzo_lugar2:string; almuerzo_recibe_doc:string; almuerzo_en?:string }
interface AsistActividadGrupo {
  actividad_programada_id:string; especialidad_id:string; actividad_id:string; actividad_es:string;
  area_es:string; lider_nombre:string; lider_cargo:string; personas:AsistPersonaForm[];
  adicionales:AdicionalForm[];
}
interface AreaRep  { uid:string; area_id:string; cantidad:string; map_points?:MapPoint[]; }
interface ActRep   { uid:string; actividad_id:string; areas:AreaRep[]; descripcion_cualitativa:string; observacion_es:string; items_seleccionados:string[]; }
interface ActAdicCat { id:string; nombre:string; veces_usada:number; }
interface ActAdicItem { uid:string; nombre:string; descripcion:string; catalogoId:string|null; map_points?:MapPoint[]; }
interface PersSel  { personal_id:string; documento_personal:string; }
interface ActForm  {
  uid:string; especialidad_id:string; actividad_id:string;
  area_id:string; areas_adicionales:string[];
  lider_id:string; maquinaria_ids:string[];
  rendimiento_esperado:string; observacion_es:string; observacion_en:string;
  personal:PersSel[];
  map_points?:MapPoint[];
}

// ── UTILS ─────────────────────────────────────────────────────────
function today():string {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
}
// Traduce los errores técnicos de la base de datos o de la red a un mensaje que se entienda en campo.
// Conserva el inicio propio del mensaje (p. ej. "No se guardó el reporte: …") y cambia solo la parte técnica.
const ERRORES_CLAROS:[RegExp,string][]=[
  [/duplicate key value violates unique constraint/i,'ese dato ya existe (registro repetido).'],
  [/violates foreign key constraint/i,'hay otros registros que dependen de este dato.'],
  [/row-level security|permission denied|42501/i,'no tienes permiso para hacer esto.'],
  [/violates not-null constraint/i,'falta un dato obligatorio.'],
  [/violates check constraint/i,'algún dato no es válido.'],
  [/invalid input syntax/i,'un dato tiene un formato no válido.'],
  [/JWT expired|invalid JWT|refresh token/i,'tu sesión venció. Cierra sesión y vuelve a entrar.'],
  [/Invalid login credentials/i,'correo o clave incorrectos.'],
  [/Failed to fetch|NetworkError|Load failed|network request failed/i,'sin conexión a internet. Revisa la señal e intenta de nuevo; lo que escribiste sigue en pantalla.'],
];
function mensajeClaro(m:string):string{
  for(const[re,claro] of ERRORES_CLAROS){
    const x=re.exec(m); if(!x) continue;
    // Si el texto técnico venía precedido de "Algo: ", se mantiene ese inicio propio de la app.
    const antes=m.slice(0,x.index);
    const corte=antes.lastIndexOf(':');
    let prefijo=corte>=0?antes.slice(0,corte).trim():'';
    if(/^[A-Za-z]*Error$/.test(prefijo)) prefijo='';   // "TypeError", "AuthApiError"… no le dicen nada al usuario
    return prefijo?`${prefijo}: ${claro}`:claro.charAt(0).toUpperCase()+claro.slice(1);
  }
  return m;
}
function gid():string { return Math.random().toString(36).slice(2)+Date.now().toString(36); }
// Un proxy delante de la API de Supabase devuelve, para una url GET exacta ya vista antes, la
// misma respuesta vieja (confirmado con fecha/actividad_id/reporte_id repetidos) — no varía por
// Authorization ni respeta `Cache-Control` del cliente. Un valor fijo agregado a la url (ej.
// .order('id')) solo pospone el problema: la primera vez que carga una pantalla ANTES de guardar
// nada esa url también queda cacheada vacía. Se necesita un filtro que cambie en cada llamada —
// PostgREST no ignora parámetros desconocidos (los intenta parsear como filtro de columna y
// responde 400), así que se usa un filtro válido sobre `created_at` que siempre es verdadero
// (nunca hay filas con fecha de creación futura) pero cuyo valor cambia cada milisegundo.
function noCacheTs():string { return new Date(Date.now()+86400000).toISOString(); }
function sem(p:number):string { return p>=70?'🟢':p>=50?'🟡':'🔴'; }

// ── Traducción ES→ZH para el "Reporte personal diario" (Planear → Excel día) ──
// Diccionario técnico fijo: solo se traduce lo que conocemos con certeza (evita
// interpretaciones ambiguas). Cargos/actividades nuevos que no estén aquí salen
// en blanco en la columna china hasta que se agregue la traducción a esta lista.
const ZH_CARGOS_RAW:Record<string,string> = {
  'Arqueólogo':'考古', 'Inspector Ambiental':'环境监督员', 'Técnico Forestal':'森林技术员', 'Biólogo':'生物专家',
  'Ayudante de Obra':'小工', 'Motosierrista':'油锯工', 'Guadañador':'割草工', 'Médico Veterinario':'兽医',
  'Residente Ambiental':'环境驻场工程师', 'Profesional Ambiental':'环境工程师', 'Jefe de Biólogos':'生物专家负责人',
  'Ingeniero Forestal':'林业负责人', 'Profesional Abiótico':'非生物专家负责人', 'Especialista Social':'社区管理负责人',
  'Asistente Socioambiental':'社会环境助理',
  // verificados contra el catálogo real en Supabase (cargo_es de personal/lideres)
  'Ingeniera Forestal':'林业工程师', 'Bióloga':'生物专家', 'Biologos':'生物学家', 'Inspector SST':'安全监督员', 'Lider de Calidad':'质量负责人',
  'Profesional SIG':'GIS专业人员', 'Profesional de Arqueologia':'考古专业人员', 'Residente SST':'安全常驻工程师',
  'Oficial de Obra':'工长', 'Coordinador Ambiental':'环境协调员', 'Asistente de Recursos Humanos':'人力资源助理',
  'Jefe de Obra':'工程负责人', 'Topografo':'测量员', 'Asistente Administrativa - SST':'安全行政助理',
  'Auxiliar Logistico':'后勤助理', 'Cadenero':'测量助理', 'Operador Chiper':'粉碎机操作员',
  'Lider de Biologos':'生物专家负责人', 'Inspector de Arqueologia':'考古监督员', 'Inspectora Ambiental':'环境监督员',
  'Lider de Cuarilla':'班组负责人', 'Profesional SST':'安全专业人员', 'Ingeniero Residente':'常驻工程师',
  'Site Manager':'现场经理', 'Conductor':'司机', 'Conductor de Volqueta':'自卸车司机', 'Operador Multiple':'多功能设备操作员',
  'Auxiliar Tecnico Forestal':'森林技术助理', 'Operador de Motosierra':'油锯操作员', 'Ayudante Forestal':'林业助理工',
};
const ZH_ACTIVIDADES_RAW:Record<string,string> = {
  'monitoreo-arqueologia':'考古监测', 'excavacion-rescate':'考古抢救性发掘',
  'delimitacion de areas restriccion ambiemtal':'环境限制区域的划定', 'delimitacion de areas restriccion ambiental':'环境限制区域的划定',
  'manejo de residuos solidos':'固体废弃物管理', 'delimitacion de arboles de sombra':'保留树木保护范围划定',
  'rescate brinzales y latizales':'幼树及幼龄木移植保护', 'operacion de vivero':'苗圃运营', 'chipeado':'树枝粉碎',
  'apilado de residuos vegetales':'植物残体集中堆放', 'aprovechamiento forestal':'林木采伐及利用',
  'transformacion de madera':'木材加工利用', 'destoconado':'树桩清除', 'rescate y reubicacion de fauna':'野生动物救护与迁移',
  'ahuyamiento':'野生动物驱离', 'rescate de epifitas':'附生植物抢救', 'mantenimiento de epifitas':'附生植物养护',
  'acompañamiento descapote':'清表作业监督', 'acompanamiento descapote':'清表作业监督',
  // verificados contra el catálogo real en Supabase (actividad_es de especialidades_actividades)
  'Inventario Forestal':'森林资源清查', 'Rescate Brizales y Latizales':'幼树及幼龄木移植保护', 'Ahuyentamiento':'野生动物驱离',
  'Acompañamiento en destoconado':'树桩清除监督', 'Acompañamiento en chipeado':'树枝粉碎监督',
  'Acompañamiento en descapote':'清表作业监督', 'Manejo de panales y colmenas':'蜂巢管理',
  'Traslado, etiquetado de epifitas':'附生植物转移与标记', 'Reubicación de epifitas':'附生植物重新安置',
  'Levantamiento actas de vecindad':'邻里调查记录编制', 'Inducciones Socioambientales':'社会环境培训',
  'Gestión de cierre de actas de entorno y/o viales':'环境及道路记录结案管理', 'Monitoreo':'考古监测', 'Prospección':'考古勘探',
  'Laboratorio':'考古实验室', 'Gestión Documental':'文档管理', 'Arqueología publica':'公共考古', 'Oficina':'办公室行政工作',
  'Definición de Locaciones':'场地界定', 'Manejo de residuos liquidos':'液体废弃物管理', 'Manejo de sustancias quimicas':'化学品管理',
  'Delimitación de áreas con restricción ambiental':'环境限制区域的划定', 'Capacitaciones':'培训',
  'Actividades documentales':'文档整理工作', 'Poligonos para aprovechamiento forestal':'林木采伐范围划定',
  'Verificación de datos inventario forestal':'森林资源清查数据核实', 'Procesamiento de datos de inventario forestal':'森林资源清查数据处理',
  'Salidas cartográficas':'制图成果输出', 'Consolidación de datos':'数据整合',
  'Consolidado de aprovechamiento forestal del día anterior':'前一日林木采伐汇总', 'Avances de cambios menores':'小幅变更进展',
  'Material cartográfico para trabajo en campo':'现场作业地图资料', 'Retiro de cercos':'围栏拆除',
  'Actividades Administrativas':'行政工作', 'Seguimiento de nidos':'巢穴监测', 'Identificación de nidos':'巢穴识别',
  'Apoyo administrativo':'行政支持', 'Rocería':'割草作业', 'Señalización y Delimitación Material Descapote':'表土材料标识与划定',
  'Humectación de Vías':'道路洒水降尘', 'Piloto con accesorios de triturado de raíces':'根系粉碎附件试运行',
  'Atención a comentarios Informe mensual correspondiente a Mayo':'五月月度报告意见回复',
};
function stripAccents(s:string):string{ return s.normalize('NFD').replace(/[̀-ͯ]/g,''); }
function normKey(s:string):string{ return stripAccents((s||'').trim().toLowerCase()); }
function buildNormMap(raw:Record<string,string>):Map<string,string>{
  const m=new Map<string,string>();
  Object.entries(raw).forEach(([k,v])=>m.set(normKey(k),v));
  return m;
}
// Especialidades (7 conocidas hoy) para el encabezado bilingüe del "Reporte personal diario".
const ZH_ESPECIALIDADES_RAW:Record<string,string> = {
  'Ambiental':'环境', 'Arqueología':'考古', 'Arqueologia':'考古', 'Epifitas':'附生植物',
  'Fauna':'野生动物', 'Forestal':'林业', 'SIG':'地理信息系统', 'Social':'社会事务',
};
const ZH_CARGOS_MAP=buildNormMap(ZH_CARGOS_RAW);
const ZH_ACTIVIDADES_MAP=buildNormMap(ZH_ACTIVIDADES_RAW);
const ZH_ESPECIALIDADES_MAP=buildNormMap(ZH_ESPECIALIDADES_RAW);
function zhCargo(cargo:string):string{ return ZH_CARGOS_MAP.get(normKey(cargo))||''; }
function zhActividad(act:string):string{ return ZH_ACTIVIDADES_MAP.get(normKey(act))||''; }
function zhEspecialidad(esp:string):string{ return ZH_ESPECIALIDADES_MAP.get(normKey(esp))||''; }

// Columna LIDER del "Reporte personal diario": organización FIJA (un responsable por
// especialidad, no cambia con la planeación del día a día) — texto exacto de
// Notas/Reporte personal diario 01.xlsx. Quién lideró/asistió a cada actividad puntual ese día
// va aparte, en la columna Supervisor (ver buildAsistMatrizFilas).
const ESPECIALIDAD_LIDER_ESTATICO:Record<string,string> = {
  'ambiental':'JULIO ERNESTO SALAMANCA BASTIDAS / PROFESIONAL AMBIENTAL / 环境工程师',
  'arqueologia':'LUIS CARLOS ALVAREZ OCHOA / PROFESIONAL DE ARQUEOLOGIA / 考古专业人员',
  'epifitas':'JOYCI MARY RODRIGUEZ ORELLANO / LIDER DE BIOLOGOS / 生物专家负责人',
  'fauna':'JOYCI MARY RODRIGUEZ ORELLANO / LIDER DE BIOLOGOS / 生物专家负责人',
  'forestal':'LEIDY KATERINE ARIAS ARANZALES / INGENIERA FORESTAL / 林业工程师',
  'sig':'CAMILA ANDREA RODRIGUEZ BALLEN / PROFESIONAL SIG / 专业人员',
  'social':'JERALDINE VESGA BORJA / ESPECIALISTA SOCIAL / 社会事务专员',
};
function liderEstaticoEspecialidad(especialidad_es:string):string{
  return ESPECIALIDAD_LIDER_ESTATICO[normKey(especialidad_es)]||'';
}

// No se muestran en el resumen inferior de líderes sin actividad asignada ese día.
const CARGO_EXCLUIR_RESUMEN=new Set([
  'Oficial de Obra','Inspector SST','Coordinador Ambiental','Lider de Calidad','Topografo',
  'Residente SST','Ingeniero Residente','Asistente de Recursos Humanos','Jefe de Obra',
  'Profesional SST','Lider de Cuadrilla','Lider de Cuarilla',
].map(normKey));

// Única matriz de campo: solo estos 4 cargos (en este orden), igual que el reporte original en
// papel/Excel. Cualquier otro cargo asignado a una actividad no se cuenta en esta matriz.
const CAMPO_FIJO=['Ayudante de Obra','Motosierrista','Guadañador','Medico Veterinario'];
const CAMPO_FIJO_KEYS=CAMPO_FIJO.map(normKey);

// Matriz del "Reporte de distribución diaria del personal" (Asistencia → Excel/PDF día),
// igual al formato de Notas/Reporte personal diario 01.xlsx: una columna por cargo (orden fijo).
// "Supervisor" NO va aquí — es su propia columna con el nombre del líder que lideró/asistió esa
// actividad puntual ese día (no un conteo), justo antes de estos 15 cargos numéricos.
const MATRIZ_ASISTENCIA_CARGOS=[
  'Ayudante de Obra','Ingeniero Forestal','Técnico Forestal','Motosierrista','Guadañador',
  'Lider de Biologos','Biologos','Medico Veterinario','Profesional ambiental','Inspector Ambiental',
  'Profesional de Arqueología','Inspector de arqueología','Especialista Social','Asistente Socioambiental','Profesional SIG',
];
// Normaliza género/plural de una palabra para que "Bióloga"/"Biólogo"/"Biologos", o "Ingeniera
// Forestal"/"Ingeniero Forestal", etc. caigan en la misma columna sin mantener una lista manual de
// variantes (cualquier cargo -o/-a, -or/-ora o plural -os/-as se agrupa automáticamente). Se excluyen
// las palabras terminadas en "-ista" (especialista, motosierrista) porque son invariables.
function degenderWord(w:string):string{
  if(w.endsWith('ista')) return w;
  if(w.endsWith('ores')||w.endsWith('oras')) return w.slice(0,-4)+'or';
  if(w.endsWith('ora')) return w.slice(0,-3)+'or';
  if((w.endsWith('os')||w.endsWith('as'))&&w.length>4) return w.slice(0,-2)+'o';
  if(w.endsWith('a')&&w.length>2) return w.slice(0,-1)+'o';
  return w;
}
function matrizKey(cargo:string):string{
  return normKey(cargo).split(' ').filter(Boolean).map(degenderWord).join(' ');
}

const THIN_BORDER:Partial<ExcelJS.Borders> = {
  top:{style:'thin'}, left:{style:'thin'}, bottom:{style:'thin'}, right:{style:'thin'},
};
function bordeRango(ws:ExcelJS.Worksheet,r1:number,c1:number,r2:number,c2:number){
  for(let r=r1;r<=r2;r++) for(let c=c1;c<=c2;c++) ws.getCell(r,c).border=THIN_BORDER;
}

// Construye una hoja del "Reporte personal diario" (ES/中文) para UNA fecha, a partir de las
// actividades_programadas/personal_asignado ya filtradas a esa fecha. Compartida por el botón
// de un solo día y por el export por rango (una hoja por fecha en el mismo libro), para no
// duplicar la lógica de pivote/fórmulas/bordes. Usa ExcelJS (no XLSX/SheetJS) porque la versión
// libre de SheetJS no escribe bordes/estilos en el .xlsx generado.
function buildReporteDiarioSheet(
  wb:ExcelJS.Workbook,
  sheetName:string,
  acts:Record<string,unknown>[],
  pa:Record<string,unknown>[],
  persMap:Record<string,{nombre:string;cargo_es:string}>,
  catalogs:Catalogs,
):void{
  const numeroPorActividad=new Map<string,number>();
  let siguienteNumero=1;
  const supervisorLiderIds=new Set<string>();

  const filas=acts.map(a=>{
    const actId=a.actividad_id as string;
    if(!numeroPorActividad.has(actId)) numeroPorActividad.set(actId,siguienteNumero++);
    const actRow=catalogs.especialidades_actividades.find(e=>e.id===actId);
    const areaRow=catalogs.areas.find(ar=>ar.id===a.area_id as string);
    const areasAdic=((a.areas_adicionales as string[])||[]).map(id=>catalogs.areas.find(ar=>ar.id===id)?.area_es||id);
    const ubicacion=areasAdic.length?`${areaRow?.area_es||''}-${areasAdic.join(',')}`:(areaRow?.area_es||'');
    const liderRow=catalogs.lideres.find(l=>l.id===a.lider_id as string);
    if(liderRow) supervisorLiderIds.add(liderRow.id);
    const persAct=pa.filter(p=>p.actividad_programada_id===a.id as string);
    const counts:Record<string,number>={};
    persAct.forEach(p=>{
      const cargoRaw=persMap[p.personal_id as string]?.cargo_es||'';
      const nk=normKey(cargoRaw);
      if(!CAMPO_FIJO_KEYS.includes(nk)) return;
      counts[nk]=(counts[nk]||0)+1;
    });
    return{numero:numeroPorActividad.get(actId)!,actividad_es:actRow?.actividad_es||'',ubicacion,liderNombre:liderRow?.nombre||'',liderCargo:liderRow?.cargo_es||'',counts};
  });

  const lideresResumen=(catalogs.lideres||[]).filter(l=>
    l.activo!==false&&!supervisorLiderIds.has(l.id)&&!CARGO_EXCLUIR_RESUMEN.has(normKey(l.cargo_es||'')));
  const ordenCargos:string[]=[];
  const porCargo:Record<string,{nombre:string}[]>={};
  lideresResumen.forEach(l=>{
    const k=l.cargo_es||'—';
    if(!porCargo[k]){porCargo[k]=[];ordenCargos.push(k);}
    porCargo[k].push({nombre:l.nombre});
  });

  const ws=wb.addWorksheet(sheetName);
  ws.columns=[{width:6},{width:46},{width:20},{width:18},{width:18},{width:9},{width:9},{width:9},{width:9},{width:8}];

  ws.addRow(['','活动','','位置','主管',...CAMPO_FIJO_KEYS.map(k=>zhCargo(k)),'']);
  ws.addRow(['','  Actividad','','ubicacion','supervisor',...CAMPO_FIJO,'total']);
  ws.mergeCells(1,2,1,3);

  filas.forEach(f=>{
    const actZh=zhActividad(f.actividad_es);
    const cargoZh=zhCargo(f.liderCargo);
    const supervisorTxt=f.liderNombre?`${f.liderNombre}\n${f.liderCargo}${cargoZh?('/'+cargoZh):''}`:'';
    const valor=CAMPO_FIJO_KEYS.reduce((s,k)=>s+(f.counts[k]||0),0);
    const row=ws.addRow([f.numero,f.actividad_es,actZh,f.ubicacion,supervisorTxt,
      ...CAMPO_FIJO_KEYS.map(k=>f.counts[k]||''),
      { formula:`SUM(F${ws.rowCount+1}:I${ws.rowCount+1})`, result:valor }]);
    row.getCell(5).alignment={wrapText:true,vertical:'top'};
  });

  const filaTotalIni=3, filaTotalFin=2+filas.length;
  const totalValor=filas.reduce((s,f)=>s+CAMPO_FIJO_KEYS.reduce((s2,k)=>s2+(f.counts[k]||0),0),0)+filas.filter(f=>f.liderNombre).length;
  const filaTotalRow=ws.addRow(['','','','','','','','',
    '',{ formula:`SUM(J${filaTotalIni}:J${filaTotalFin})+COUNTIF(E${filaTotalIni}:E${filaTotalFin},"*")`, result:totalValor }]);
  filaTotalRow.font={bold:true};
  bordeRango(ws,1,1,ws.rowCount,10);

  const footerFirstRow=ws.rowCount+1;
  ordenCargos.forEach(cargo=>{
    const grupo=porCargo[cargo];
    const zh=zhCargo(cargo);
    const row=ws.addRow(['',`${cargo}${zh?('\n'+zh):''}`,grupo.length===1?grupo[0].nombre:'',grupo.length]);
    row.getCell(2).alignment={wrapText:true,vertical:'top'};
  });
  if(ordenCargos.length) bordeRango(ws,footerFirstRow,1,ws.rowCount,4);
}

// ── REPORTE DIARIO DE DISTRIBUCIÓN DEL PERSONAL (Asistencia → Excel / PDF día) ──────────────
// Replica el formato que la obra llena a mano ("Reporte de distribución diaria del personal"):
//  · Una fila por actividad REALIZADA ese día (por cada supervisor/ubicación); no se listan
//    actividades del catálogo que nadie hizo.
//  · Cada persona cuenta UNA sola vez, en una sola fila: así las filas suman exactamente el total.
//    Si alguien estuvo en varias actividades (p. ej. un supervisor que lidera 4), cuenta en la
//    PRIMERA en la que aparece; en las demás solo se relaciona (su nombre sigue como supervisor).
//  · Columnas de cargo (Residente ambiental + 15 del formato + cargos adicionales del catálogo)
//    cuentan a los que ASISTIERON. Al final de cada fila: Incapacidad, Inasistencia (resto de
//    ausencias), Asistencia y Total (= Incapacidad + Inasistencia + Asistencia). La incapacidad va
//    aparte (p. ej. una incapacidad prolongada) para que no cuente como inasistencia ni como asistencia.

interface AsistMatrizFila {
  especialidadDisplay:string; liderDisplay:string; actividad_es:string; ubicacion:string;
  supervisorDisplay:string; counts:Record<string,number>;
  incapacidad:number; inasistencia:number; asistencia:number; total:number;
}
interface CargosMatriz { nombres:string[]; keys:string[] }
interface ReporteAsistDia {
  cargos:CargosMatriz;
  filas:AsistMatrizFila[];
  incapacidad:number; inasistencia:number; asistencia:number; total:number;
  personalCatalogo:number; sinRegistrar:number;
  alcance:string; porEspecialidad:boolean;
}

const CARGOS_FORMATO_OBRA=['Residente ambiental',...MATRIZ_ASISTENCIA_CARGOS];
function zhCargoFormato(c:string){ return zhCargo(c)||(matrizKey(c)===matrizKey('Residente ambiental')?'环境驻场工程师':''); }
function esIncapacidad(m:string|null|undefined){ return /incapac|m[eé]dic/i.test(m||''); }

function cargosMatriz(catalogs:Catalogs, cargosDelDia:string[]):CargosMatriz{
  const nombres=[...CARGOS_FORMATO_OBRA];
  const keys=nombres.map(matrizKey);
  const extras=new Map<string,string>();
  const agregar=(c:string)=>{ const t=(c||'').trim(); if(!t) return; const k=matrizKey(t); if(!keys.includes(k)&&!extras.has(k)) extras.set(k,t); };
  (catalogs.personal||[]).filter(p=>p.activo!==false).forEach(p=>agregar(p.cargo_es));
  (catalogs.lideres||[]).filter(l=>l.activo!==false).forEach(l=>agregar(l.cargo_es));
  cargosDelDia.forEach(agregar);
  [...extras.entries()].sort((a,b)=>a[1].localeCompare(b[1],'es')).forEach(([k,n])=>{keys.push(k);nombres.push(n);});
  return {nombres,keys};
}

function buildReporteAsistDia(
  actsDia:Record<string,unknown>[],
  asist:Record<string,unknown>[],
  personalMap:Record<string,{nombre:string;cargo_es:string}>,
  catalogs:Catalogs,
  espFiltro='',
):ReporteAsistDia{
  // Dentro de una especialidad el reporte sale solo con ella; desde Dirección, con todo el proyecto.
  const idsEsp=espFiltro?idsMismaEspecialidad(catalogs,[espFiltro]):[];
  const alcance=espFiltro?(catalogs.especialidades_actividades.find(e=>e.id===espFiltro)?.especialidad_es||''):'Todas las especialidades';
  if(idsEsp.length){
    actsDia=actsDia.filter(a=>idsEsp.includes(a.especialidad_id as string));
    const ids=new Set(actsDia.map(a=>a.id as string));
    asist=asist.filter(a=>ids.has(a.actividad_id as string));
  }
  const filasCat=catalogs.especialidades_actividades||[];
  const lideres=catalogs.lideres||[];
  const persCat=catalogs.personal||[];
  const cargoDe=(a:Record<string,unknown>)=>{
    const doc=a.documento_personal as string;
    return personalMap[a.personal_id as string]?.cargo_es||lideres.find(x=>x.documento===doc)?.cargo_es||persCat.find(x=>x.documento===doc)?.cargo_es||'Sin cargo';
  };
  const cargos=cargosMatriz(catalogs,asist.map(cargoDe));

  // Orden: Residente ambiental primero, luego por especialidad y en el orden del catálogo de actividades.
  const espDe=(a:Record<string,unknown>)=>filasCat.find(e=>e.id===a.especialidad_id)?.especialidad_es||filasCat.find(e=>e.id===a.actividad_id)?.especialidad_es||'';
  const ordenAct=(a:Record<string,unknown>)=>{ const i=filasCat.findIndex(e=>e.id===a.actividad_id); return i<0?9999:i; };
  const liderDe=(a:Record<string,unknown>)=>lideres.find(l=>l.id===a.lider_id as string);
  const instancias=actsDia.slice().sort((a,b)=>{
    const ea=espDe(a), eb=espDe(b);
    const ra=normKey(ea).startsWith('residente')?0:1, rb=normKey(eb).startsWith('residente')?0:1;
    return ra-rb||ea.localeCompare(eb,'es')||ordenAct(a)-ordenAct(b)||(liderDe(a)?.nombre||'').localeCompare(liderDe(b)?.nombre||'','es');
  });

  const filas:AsistMatrizFila[]=instancias.map(inst=>{
    const esp=espDe(inst);
    const zh=zhEspecialidad(esp);
    const lid=liderDe(inst);
    const lidZh=lid?zhCargo(lid.cargo_es):'';
    const areaRow=catalogs.areas.find(ar=>ar.id===inst.area_id as string);
    const areasAdic=((inst.areas_adicionales as string[])||[]).map(id=>catalogs.areas.find(ar=>ar.id===id)?.area_es||id);
    return {
      especialidadDisplay:zh?`${esp.toUpperCase()} / ${zh}`:esp.toUpperCase(),
      liderDisplay:liderEstaticoEspecialidad(esp),
      actividad_es:filasCat.find(e=>e.id===inst.actividad_id)?.actividad_es||'',
      ubicacion:areasAdic.length?`${areaRow?.area_es||''} + ${areasAdic.join(', ')}`:(areaRow?.area_es||''),
      supervisorDisplay:lid?`${lid.nombre} / ${lid.cargo_es}${lidZh?(' / '+lidZh):''}`:'',
      counts:{}, incapacidad:0, inasistencia:0, asistencia:0, total:0,
    };
  });
  // Especialidad sin líder fijo (p. ej. Residente ambiental): se usa el nombre de su primer supervisor.
  filas.forEach(f=>{ if(!f.liderDisplay){ const primera=filas.findIndex(x=>x.especialidadDisplay===f.especialidadDisplay); f.liderDisplay=(liderDe(instancias[primera])?.nombre||'').toUpperCase(); } });

  // Cada persona en una sola fila.
  const idx=new Map(instancias.map((a,i)=>[a.id as string,i]));
  const porDoc=new Map<string,{fila:number;asistio:boolean;motivo:string;cargo:string}[]>();
  asist.forEach(a=>{
    const i=idx.get(a.actividad_id as string); if(i===undefined) return;
    const doc=String(a.documento_personal??'').trim();
    if(!porDoc.has(doc)) porDoc.set(doc,[]);
    porDoc.get(doc)!.push({fila:i,asistio:!!a.asistio,motivo:(a.motivo_ausencia as string)||'',cargo:cargoDe(a)});
  });
  porDoc.forEach(regs=>{
    const vino=regs.some(r=>r.asistio);
    // Cuenta en la PRIMERA fila (en el orden del reporte) donde aparece; en las demás solo se relaciona.
    const candidatos=regs.filter(r=>r.asistio===vino).sort((a,b)=>a.fila-b.fila);
    const r=candidatos[0];
    const f=filas[r.fila];
    if(vino){ const k=matrizKey(r.cargo); f.counts[k]=(f.counts[k]||0)+1; f.asistencia++; }
    else if(esIncapacidad(r.motivo)) f.incapacidad++;
    else f.inasistencia++;
  });
  filas.forEach(f=>{ f.total=f.incapacidad+f.inasistencia+f.asistencia; });

  const suma=(k:'incapacidad'|'inasistencia'|'asistencia'|'total')=>filas.reduce((s,f)=>s+f[k],0);
  const registrados=new Set(porDoc.keys());
  const activos=new Set<string>();
  persCat.filter(p=>p.activo!==false).forEach(p=>activos.add(p.documento.trim()));
  lideres.filter(l=>l.activo!==false).forEach(l=>activos.add(l.documento.trim()));
  const porEspecialidad=idsEsp.length>0;
  return {
    cargos,filas,
    incapacidad:suma('incapacidad'),inasistencia:suma('inasistencia'),asistencia:suma('asistencia'),total:suma('total'),
    // "Sin registrar" solo tiene sentido para todo el proyecto (el catálogo de personal no tiene especialidad).
    personalCatalogo:porEspecialidad?suma('total'):activos.size,
    sinRegistrar:porEspecialidad?0:[...activos].filter(d=>!registrados.has(d)).length,
    alcance,porEspecialidad,
  };
}

const CENTER_MID_WRAP:Partial<ExcelJS.Alignment> = {horizontal:'center', vertical:'middle', wrapText:true};
const RELLENO=(argb:string):ExcelJS.Fill=>({type:'pattern',pattern:'solid',fgColor:{argb}});

function fechaDMY(iso:string){ const [y,m,d]=iso.split('-'); return `${d}/${m}/${y}`; }

// Excel con el mismo diseño del formato de la obra (encabezado bilingüe, cargos en vertical con
// fondo salmón, Incapacidad azul, Inasistencia amarilla, Asistencia verde, celdas combinadas).
function buildAsistenciaDiariaSheet(
  wb:ExcelJS.Workbook, sheetName:string, rep:ReporteAsistDia, fecha:string,
  residente:string, coordinador:string,
):void{
  const {filas,cargos}=rep;
  const ws=wb.addWorksheet(sheetName,{pageSetup:{orientation:'portrait',fitToPage:true,fitToWidth:1,fitToHeight:0,paperSize:9}});
  const NC=cargos.nombres.length;
  const COL_LIDER=1, COL_ESP=2, COL_ACT=3, COL_SUP=5, COL_CARGO_INI=6;
  const COL_INC=COL_CARGO_INI+NC, COL_INA=COL_INC+1, COL_ASI=COL_INC+2, COL_TOT=COL_INC+3, N=COL_TOT;
  const W_LIDER=18, W_ESP=14, W_ACT=34, W_UBIC=22, W_SUP=24;
  ws.columns=[{width:W_LIDER},{width:W_ESP},{width:W_ACT},{width:W_UBIC},{width:W_SUP},...cargos.nombres.map(()=>({width:4.6})),{width:5.4},{width:5.4},{width:5.4},{width:8}];
  const lineas=(v:string,w:number)=>!v?1:Math.max(1,Math.ceil(v.length/Math.max(6,Math.round(w*1.7))));

  // Título
  const t=ws.addRow(['REPORTE DE DISTRIBUCIÓN DIARIA DEL PERSONAL / 每日人员分布报告']);
  t.height=30;
  const cFecha=Math.max(COL_SUP+1,N-7);
  ws.mergeCells(t.number,1,t.number,cFecha-1);
  ws.getCell(t.number,cFecha).value='FECHA / 日期';
  ws.mergeCells(t.number,cFecha,t.number,N-3);
  ws.getCell(t.number,N-2).value=fechaDMY(fecha);
  ws.mergeCells(t.number,N-2,t.number,N);
  for(let c=1;c<=N;c++){ const cell=ws.getCell(t.number,c); cell.font={size:18}; cell.alignment=CENTER_MID_WRAP; }
  bordeExterior(ws,t.number,1,t.number,N,'medium');
  ws.addRow([]).height=6;

  // Encabezados (chino arriba, español abajo)
  const zh=['负责人','专业','工作内容','位置','主管',...cargos.nombres.map(zhCargoFormato),'病假','缺勤','出勤','总计'];
  const es=['LIDER','ESPECIALIDAD','ACTIVIDAD','UBICACIÓN','SUPERVISOR',...cargos.nombres,'Incapacidad','Inasistencia','Asistencia','Total'];
  const zhRow=ws.addRow(zh); zhRow.height=44;
  const esRow=ws.addRow(es); esRow.height=96;
  const colorCol=(c:number)=>c===COL_INC?'FFDDEBF7':c===COL_INA?'FFFFFF00':c===COL_ASI?'FF92D050':(c>=COL_CARGO_INI&&c<COL_INC)?'FFF8CBAD':'';
  [zhRow,esRow].forEach(row=>{
    for(let c=1;c<=N;c++){
      const vertical=c>=COL_CARGO_INI&&c<COL_TOT;
      const cell=ws.getCell(row.number,c);
      cell.font={size:vertical?9:11,bold:row===esRow&&!vertical};
      cell.alignment=vertical?{horizontal:'center',vertical:'middle',wrapText:true,textRotation:90}:CENTER_MID_WRAP;
      const fondo=colorCol(c); if(fondo) cell.fill=RELLENO(fondo);
    }
  });
  bordeRango(ws,zhRow.number,1,esRow.number,N);
  bordeExterior(ws,zhRow.number,1,esRow.number,N,'medium');

  // Filas
  const primera=ws.rowCount+1;
  if(!filas.length){
    const r=ws.addRow(['Sin actividades planeadas para esta fecha']); ws.mergeCells(r.number,1,r.number,N); r.getCell(1).alignment=CENTER_MID_WRAP;
  }
  filas.forEach(f=>{
    const r=ws.addRow([f.liderDisplay,f.especialidadDisplay,f.actividad_es,f.ubicacion,f.supervisorDisplay,
      ...cargos.keys.map(k=>f.counts[k]||''),f.incapacidad||'',f.inasistencia||'',f.asistencia,f.total]);
    r.height=Math.max(28,Math.max(lineas(f.ubicacion,W_UBIC),lineas(f.supervisorDisplay,W_SUP),lineas(f.actividad_es,W_ACT))*13);
    for(let c=1;c<=N;c++){
      const cell=ws.getCell(r.number,c);
      cell.font={size:c<=COL_SUP?9:10};
      cell.alignment=c===COL_ACT?{vertical:'middle',wrapText:true}:CENTER_MID_WRAP;
    }
  });
  const ultima=ws.rowCount;
  bordeRango(ws,primera,1,ultima,N);
  bordeExterior(ws,primera,1,ultima,N,'medium');
  function combinar(col:number,clave:(i:number)=>string){
    let ini=0;
    for(let i=0;i<filas.length;i++){
      if(i===filas.length-1||clave(i)!==clave(i+1)){
        if(i>ini&&clave(i)) ws.mergeCells(primera+ini,col,primera+i,col);
        ini=i+1;
      }
    }
  }
  combinar(COL_LIDER,i=>filas[i].liderDisplay);
  combinar(COL_ESP,i=>filas[i].especialidadDisplay);
  combinar(COL_ACT,i=>`${filas[i].especialidadDisplay}||${filas[i].actividad_es}`);

  // Total
  const tot=ws.addRow([]);
  ws.getCell(tot.number,COL_INC-2).value='Total';
  ws.mergeCells(tot.number,COL_INC-2,tot.number,COL_INC-1);
  ws.getCell(tot.number,COL_INC).value=rep.incapacidad;
  ws.getCell(tot.number,COL_INA).value=rep.inasistencia;
  ws.getCell(tot.number,COL_ASI).value=rep.asistencia;
  ws.getCell(tot.number,COL_TOT).value=rep.total;
  for(let c=COL_INC-2;c<=N;c++){ const cell=ws.getCell(tot.number,c); cell.font={bold:true,size:11}; cell.alignment=CENTER_MID_WRAP; }
  bordeExterior(ws,tot.number,1,tot.number,N,'medium');

  // Firmas
  ws.addRow([]);
  const r1=ws.addRow(['RESIDENTE AMBIENTAL / 环境驻场工程师','',residente]);
  const r2=ws.addRow(['COORDINADOR AMBIENTAL / 环境协调员','',coordinador]);
  [r1,r2].forEach(r=>{
    ws.mergeCells(r.number,1,r.number,2);
    ws.mergeCells(r.number,3,r.number,4);
    for(let c=1;c<=4;c++){ ws.getCell(r.number,c).alignment=CENTER_MID_WRAP; ws.getCell(r.number,c).font={size:9}; }
    bordeRango(ws,r.number,1,r.number,4);
  });
}

function bordeExterior(ws:ExcelJS.Worksheet,r1:number,c1:number,r2:number,c2:number,style:ExcelJS.BorderStyle){
  for(let c=c1;c<=c2;c++){
    ws.getCell(r1,c).border={...ws.getCell(r1,c).border,top:{style}};
    ws.getCell(r2,c).border={...ws.getCell(r2,c).border,bottom:{style}};
  }
  for(let r=r1;r<=r2;r++){
    ws.getCell(r,c1).border={...ws.getCell(r,c1).border,left:{style}};
    ws.getCell(r,c2).border={...ws.getCell(r,c2).border,right:{style}};
  }
}

async function descargarWorkbook(wb:ExcelJS.Workbook, filename:string){
  const buffer=await wb.xlsx.writeBuffer();
  const blob=new Blob([buffer],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a');
  a.href=url; a.download=filename;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function uniqueEsp(rows:EspAct[]):EspAct[] {
  const s = new Set<string>();
  return rows.filter(r=>{ const k=(r.especialidad_es||'').toLowerCase(); if(s.has(k))return false; s.add(k); return true; });
}
function actsForEsp(rows:EspAct[], espId:string):EspAct[] {
  const e = rows.find(r=>r.id===espId);
  if(!e) return [];
  const t = (e.especialidad_es||'').toLowerCase();
  return rows.filter(r=>(r.especialidad_es||'').toLowerCase()===t);
}
// reportes_avance.estado solo admite 'borrador'/'aprobado' (constraint de la base) — un rechazo
// se registra unicamente en aprobacion_informes y el reporte se queda en 'borrador' para siempre.
// Cualquier pantalla que trate 'borrador' como "activo/pendiente" debe filtrar los rechazados
// con esta función o los sigue contando/mostrando como si nunca se hubieran decidido.
async function excluirRechazados<T extends Record<string,unknown>>(reps:T[]|null|undefined):Promise<T[]>{
  if(!reps?.length) return [];
  const ids=reps.map(r=>r.id as string);
  const{data:rech}=await supabase.from('aprobacion_informes').select('reporte_id').in('reporte_id',ids).eq('estado','rechazado');
  const rechazadosIds=new Set((rech||[]).map((r:Record<string,unknown>)=>r.reporte_id as string));
  return reps.filter(r=>!rechazadosIds.has(r.id as string));
}
function resumenPorActividad(avances:Record<string,unknown>[], configActs:ConfigAct[], catalogs:Catalogs|null){
  const porAct:Record<string,{nombre:string;unidad:string;meta:number|null;totalRango:number;acumuladoHistorico:number;pct:number|null}> = {};
  avances.forEach(av=>{
    const id=av.actividad_id as string;
    const aR=catalogs?.especialidades_actividades.find(e=>e.id===id);
    const cfg=configActs.find(c=>c.actividad_id===id);
    if(!porAct[id]) porAct[id]={nombre:aR?.actividad_es||id,unidad:cfg?.unidad_es||'',meta:cfg?.meta_total||null,totalRango:0,acumuladoHistorico:0,pct:null};
    porAct[id].totalRango+=parseFloat(String(av.cantidad||0));
    porAct[id].acumuladoHistorico=Math.max(porAct[id].acumuladoHistorico,parseFloat(String(av.acumulado_total_real||0)));
  });
  Object.values(porAct).forEach(a=>{if(a.meta)a.pct=Math.min(100,Math.round(a.acumuladoHistorico/a.meta*100));});
  return porAct;
}
function bucketizeSeries(rows:{fecha:string;cantidad:number}[]){
  if(!rows.length) return [] as {periodo:string;cantidad:number;acumulado:number}[];
  const fechas=rows.map(r=>r.fecha).sort();
  const dias=(new Date(fechas[fechas.length-1]).getTime()-new Date(fechas[0]).getTime())/86400000;
  const keyFn = dias<=31 ? (f:string)=>f
    : dias<=180 ? (f:string)=>{const d=new Date(f);const day=(d.getDay()+6)%7;d.setDate(d.getDate()-day);return d.toISOString().slice(0,10);}
    : (f:string)=>f.slice(0,7);
  const porPeriodo:Record<string,number>={};
  rows.forEach(r=>{const k=keyFn(r.fecha);porPeriodo[k]=(porPeriodo[k]||0)+r.cantidad;});
  let acum=0;
  return Object.entries(porPeriodo).sort(([a],[b])=>a.localeCompare(b)).map(([periodo,cantidad])=>{acum+=cantidad;return{periodo,cantidad,acumulado:acum};});
}
async function capturarElementoComoPng(elementId:string):Promise<string|null>{
  const cont=document.getElementById(elementId);
  if(!cont) return null;
  try{
    const{toPng}=await import('html-to-image');
    return await toPng(cont,{pixelRatio:2,backgroundColor:'#ffffff',cacheBust:true});
  }catch{ return null; }
}
// Dibuja el mapa + puntos numerados directamente en un canvas — no depende de que ya esté
// renderizado en pantalla, así funciona igual en exportaciones por rango (PDF/Excel) que en
// el día actual.
async function generarMapaPng(mapaUrl:string|null,points:{x:number;y:number}[],heightPx=150):Promise<string|null>{
  if(!mapaUrl||!points.length) return null;
  try{
    const img=new Image();
    img.crossOrigin='anonymous';
    await new Promise<void>((resolve,reject)=>{ img.onload=()=>resolve(); img.onerror=()=>reject(new Error('img load')); img.src=mapaUrl; });
    const scale=heightPx/(img.naturalHeight||heightPx);
    const w=Math.max(1,Math.round((img.naturalWidth||heightPx)*scale)), h=heightPx;
    const canvas=document.createElement('canvas');
    canvas.width=w*2; canvas.height=h*2;
    const ctx=canvas.getContext('2d');
    if(!ctx) return null;
    ctx.scale(2,2);
    ctx.drawImage(img,0,0,w,h);
    points.forEach((p,i)=>{
      const cx=w*p.x/100, cy=h*p.y/100;
      const r=Math.max(7,h*0.06);
      ctx.beginPath(); ctx.arc(cx,cy,r,0,2*Math.PI);
      ctx.fillStyle='#003b7a'; ctx.fill();
      ctx.lineWidth=2; ctx.strokeStyle='#ffffff'; ctx.stroke();
      ctx.fillStyle='#ffffff'; ctx.font=`bold ${Math.round(r)}px Arial`;
      ctx.textAlign='center'; ctx.textBaseline='middle';
      ctx.fillText(String(i+1),cx,cy+1);
    });
    return canvas.toDataURL('image/png');
  }catch{ return null; }
}
function horasLost(ss:SuspItem[]):number {
  return ss.reduce((a,s)=>{
    if(!s.hora_inicio||!s.hora_fin) return a;
    const[ih,im]=s.hora_inicio.split(':').map(Number);
    const[fh,fm]=s.hora_fin.split(':').map(Number);
    return a+Math.max(0,(fh+fm/60)-(ih+im/60));
  },0);
}
function emptyAct(especialidad_id=''):ActForm {
  return { uid:gid(), especialidad_id, actividad_id:'', area_id:'', areas_adicionales:[], lider_id:'', maquinaria_ids:[], rendimiento_esperado:'', observacion_es:'', observacion_en:'', personal:[] };
}

// Copias en el teléfono para abrir la app sin señal (inspecciones en campo). Se borran al cerrar sesión.
const CLAVE_PERFIL='pds360:perfil', CLAVE_CATALOGOS='pds360:catalogos';
/** Usuario de la sesión guardada en el teléfono, leída sin usar la red. */
function uidSesionGuardada():string|null{
  try{
    const k=Object.keys(localStorage).find(x=>/^sb-.+-auth-token$/.test(x)); if(!k) return null;
    const s=JSON.parse(localStorage.getItem(k)||'null') as {user?:{id?:string};refresh_token?:string}|null;
    if(!s?.refresh_token) return null;
    const u=s.user?.id||(JSON.parse(localStorage.getItem(k+'-user')||'null') as {user?:{id?:string}}|null)?.user?.id;
    return u||null;
  }catch{ return null; }
}
const esFallaDeRed=(e:unknown)=>/Failed to fetch|NetworkError|Load failed|network|fetch failed|sin respuesta|timeout|abort/i.test(String((e as {message?:string})?.message||e||''));
function perfilGuardado(id?:string):Profile|null{
  try{ const p=JSON.parse(localStorage.getItem(CLAVE_PERFIL)||'null') as Profile|null; return p&&p.activo&&(!id||p.id===id)?p:null; }catch{ return null; }
}

// ── APP ROOT ──────────────────────────────────────────────────────
export default function App() {
  const[profile,setProfile]=useState<Profile|null>(null);
  const[view,setView]=useState<AppView>('home');
  // Los catálogos guardados en el teléfono se muestran de una vez; luego se actualizan desde la red.
  const[catalogs,setCatalogs]=useState<Catalogs|null>(()=>{ if(typeof window==='undefined') return null; try{ const c=localStorage.getItem(CLAVE_CATALOGOS); return c?JSON.parse(c) as Catalogs:null; }catch{ return null; } });
  const[maquinaria,setMaq]=useState<Maq[]>([]);
  const[configActs,setCA]=useState<ConfigAct[]>([]);
  const[notifs,setNotifs]=useState<Notif[]>([]);
  const[loading,setLoading]=useState(true);
  const[toast,setToast]=useState<{k:'ok'|'err'|'info';m:string}|null>(null);
  // Especialidad en la que entró el usuario desde el inicio (Forestal, Fauna…): viaja a Planear, Asistencia y Reporte.
  const[espActiva,setEspActiva]=useState('');
  // Código de kit que llegó por el QR pegado en el kit (…/?kit=KIT-022): abre la inspección de ese kit.
  const[kitQR,setKitQR]=useState(()=>{ if(typeof window==='undefined') return ''; const k=new URLSearchParams(window.location.search).get('kit'); return k?codigoDeQR(k):''; });
  useEffect(()=>{ if(new URLSearchParams(window.location.search).has('kit')) window.history.replaceState(null,'',window.location.pathname); },[]);
  // Al entrar, el perfil queda guardado en el teléfono: así la app abre después sin señal.
  const entrar=useCallback((p:Profile)=>{
    setProfile(p); if(kitQR) setView('kit');
    try{ localStorage.setItem(CLAVE_PERFIL,JSON.stringify(p)); }catch{}
  },[kitQR]);

  // Apertura de la app. Primero sin red: si en el teléfono hay sesión y perfil guardados, se entra de una vez.
  // Luego, con red, se confirma la sesión y se actualiza el perfil. La sesión solo se cierra si el servidor
  // responde que ya no es válida; sin señal (o con señal débil) se sigue trabajando con la copia del teléfono.
  useEffect(()=>{
    let vivo=true;
    const uidLocal=uidSesionGuardada();
    const copia=uidLocal?perfilGuardado(uidLocal):null;
    const t0=copia?setTimeout(()=>{ if(vivo){ entrar(copia); setLoading(false); } },0):undefined;
    (async()=>{
      try {
        const{data:{session},error}=await supabase.auth.getSession();
        if(!vivo) return;
        if(session?.user){
          const{data:p,error:pe}=await supabase.from('profiles').select('*').eq('id',session.user.id).single();
          if(!vivo) return;
          if(p){
            const nuevo=p as Profile;
            if(!copia||copia.id!==nuevo.id) entrar(nuevo);
            else{ try{ localStorage.setItem(CLAVE_PERFIL,JSON.stringify(nuevo)); }catch{} if(JSON.stringify(copia)!==JSON.stringify(nuevo)) setProfile(nuevo); }
          } else if(!copia&&esFallaDeRed(pe)){ const c=perfilGuardado(session.user.id); if(c) entrar(c); }
        } else if(error&&!isAuthRetryableFetchError(error)&&!esFallaDeRed(error)){
          if(copia){ setProfile(null); setView('home'); }   // la sesión ya no es válida: hay que ingresar de nuevo
        }
      } catch(e){
        if(!copia){ const c=perfilGuardado(); if(c&&esFallaDeRed(e)) entrar(c); else console.error('Auth:',e); }
      }
      finally{ if(vivo) setLoading(false); }
    })();
    // Solo un cierre de sesión real saca de la app (no un intento fallido de renovar la sesión sin señal).
    const{data:{subscription}}=supabase.auth.onAuthStateChange((evento)=>{
      if(evento==='SIGNED_OUT'){ setProfile(null); setView('home'); }
    });
    return()=>{ vivo=false; if(t0) clearTimeout(t0); subscription.unsubscribe(); };
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[]);

  useEffect(()=>{
    if(toast){ const t=setTimeout(()=>setToast(null),4500); return()=>clearTimeout(t); }
  },[toast]);

  const showToast=useCallback((k:'ok'|'err'|'info',m:string)=>setToast({k,m:k==='err'?mensajeClaro(m):m}),[]);

  const loadCatalogs=useCallback(async()=>{
    try{
      const[ea,ar,li,pe,ma,ca,la]=await Promise.all([
        supabase.from('especialidades_actividades').select('*').order('especialidad_es'),
        supabase.from('areas').select('*').order('area_es'),
        supabase.from('lideres').select('*').order('nombre'),
        supabase.from('personal').select('*').order('nombre'),
        supabase.from('maquinaria').select('*').order('item_id'),
        supabase.from('config_actividades').select('*'),
        supabase.from('lugares_almuerzo').select('lista,nombre,orden,activo').eq('activo',true).order('orden'),
      ]);
      if(ea.error){ try{ const c=localStorage.getItem(CLAVE_CATALOGOS); if(c){ setCatalogs(JSON.parse(c) as Catalogs); return; } }catch{} }
      const cat={ especialidades_actividades:(ea.data||[]) as EspAct[], areas:(ar.data||[]) as Area[], lideres:(li.data||[]) as Lider[], personal:(pe.data||[]) as Personal[], lugares_almuerzo:(la.data||[]) as LugarAlmuerzo[] };
      setCatalogs(cat);
      if(!ea.error){ try{ localStorage.setItem(CLAVE_CATALOGOS,JSON.stringify(cat)); }catch{} }
      setMaq((ma.data||[]) as Maq[]);
      setCA((ca.data||[]) as ConfigAct[]);
    } catch(e){ console.error('Catálogos:',e); }
  },[]);

  const loadNotifs=useCallback(async(uid:string)=>{
    try{
      const{data}=await supabase.from('notificaciones').select('*').eq('usuario_id',uid).eq('leida',false).order('created_at',{ascending:false}).limit(20);
      setNotifs((data||[]) as Notif[]);
    } catch{ setNotifs([]); }
  },[]);

  useEffect(()=>{ if(profile){ loadCatalogs(); loadNotifs(profile.id); } },[profile,loadCatalogs,loadNotifs]);

  async function marcarLeidas(){
    if(!profile) return;
    try{ await supabase.from('notificaciones').update({leida:true}).eq('usuario_id',profile.id).eq('leida',false); } catch{}
    setNotifs([]);
  }

  // ── Registros guardados sin señal (ZODME e inspecciones de kit) ─────────
  // Se envían solos desde cualquier pantalla: al abrir la app, al volver la señal, al volver a la app y cada minuto.
  const[pendTel,setPendTel]=useState(0);
  // Aviso de versión nueva: con la app abierta desde antes de una actualización se seguía guardando
  // con la versión vieja (así se perdieron los almuerzos del 27 de diciembre).
  const[versionNueva,setVersionNueva]=useState(false);
  useEffect(()=>{
    const mia=process.env.NEXT_PUBLIC_VERSION_APP;
    if(!mia||mia==='local') return;
    const revisar=()=>{ if(document.visibilityState!=='visible') return;
      fetch('/api/version',{cache:'no-store'}).then(r=>r.ok?r.json():null).then(j=>{ if(j?.v&&j.v!=='local'&&j.v!==mia) setVersionNueva(true); }).catch(()=>{}); };
    revisar();
    document.addEventListener('visibilitychange',revisar);
    const t=setInterval(revisar,5*60000);
    return()=>{ document.removeEventListener('visibilitychange',revisar); clearInterval(t); };
  },[]);
  const vistaRef=useRef(view);
  useEffect(()=>{
    vistaRef.current=view; if(!profile) return;
    const t=setTimeout(()=>setPendTel(pendientesZodme(profile.id)+pendientesKit(profile.id)+pendientesHum(profile.id)),0);   // al cambiar de pantalla
    return()=>clearTimeout(t);
  },[view,profile]);
  const enviarPendientes=useCallback(async(avisar=false)=>{
    const uid=profile?.id; if(!uid) return 0;
    if(!pendientesZodme(uid)&&!pendientesKit(uid)&&!pendientesHum(uid)){ setPendTel(0); return 0; }
    const[z,k,h]=await Promise.all([enviarColaZodme(),enviarColaKit(),enviarColaHum()]);
    const quedan=z.pendientes+k.pendientes+h.pendientes; setPendTel(quedan);
    // Dentro de los módulos ZODME y Kit el aviso lo da el propio módulo.
    if(vistaRef.current!=='zodme'&&vistaRef.current!=='kit'&&vistaRef.current!=='humectacion'){
      const partes=[z.enviados?`${z.enviados} ${z.enviados===1?'registro del ZODME':'registros del ZODME'}`:'',k.enviadas?`${k.enviadas} ${k.enviadas===1?'inspección de kit':'inspecciones de kit'}`:'',h.enviados?`${h.enviados} ${h.enviados===1?'recorrido de humectación':'recorridos de humectación'}`:''].filter(Boolean);
      if(z.error||k.error||h.error) showToast('err',`Un registro guardado en el teléfono no se pudo enviar: ${z.error||k.error||h.error}`);
      else if(partes.length) showToast('ok',`Ya hay señal: se enviaron ${partes.join(' y ')} guardados en el teléfono`);
      else if(avisar&&quedan) showToast('info','Sigue sin señal. Se enviarán solos al volver la conexión.');
    }
    return quedan;
  },[profile?.id,showToast]);
  useEffect(()=>{
    if(!profile) return;
    // Pide al teléfono no borrar los datos guardados de la app (los registros sin enviar viven ahí).
    try{ void navigator.storage?.persist?.(); }catch{}
    const t0=setTimeout(()=>{ void enviarPendientes(); },1500);
    const alVolver=()=>{ void enviarPendientes(); };
    const alMostrar=()=>{ if(document.visibilityState==='visible') void enviarPendientes(); };
    window.addEventListener('online',alVolver);
    document.addEventListener('visibilitychange',alMostrar);
    const t=setInterval(alVolver,60000);
    return()=>{ clearTimeout(t0); clearInterval(t); window.removeEventListener('online',alVolver); document.removeEventListener('visibilitychange',alMostrar); };
  },[profile,enviarPendientes]);

  async function handleLogout(){
    // No cerrar sesión con registros sin enviar sin avisar: quedan en el teléfono y se envían
    // cuando este mismo usuario vuelva a entrar (nunca a nombre de otro).
    if(profile&&(pendientesZodme(profile.id)||pendientesKit(profile.id)||pendientesHum(profile.id))){
      const quedan=await enviarPendientes();
      if(quedan&&!window.confirm(`Hay ${quedan} ${quedan===1?'registro guardado':'registros guardados'} en este teléfono que aún no se ${quedan===1?'ha':'han'} enviado porque no hay señal.\n\nNo se pierden: se enviarán cuando vuelvas a entrar con tu usuario y haya señal.\n\nSi cierras sesión, para volver a entrar necesitarás señal.\n\n¿Cerrar sesión de todas formas?`)) return;
      if(quedan) return cerrarSesion();
    }
    // Evita cerrar la sesión sin querer: sin sesión, la app no abre en campo sin señal.
    if(!window.confirm('Si cierras sesión, para volver a entrar necesitarás señal (la app no abre sin señal hasta que vuelvas a ingresar).\n\n¿Cerrar sesión de todas formas?')) return;
    await cerrarSesion();
  }
  async function cerrarSesion(){
    const{error}=await supabase.auth.signOut({scope:'local'});
    // Sin señal la librería no alcanza al servidor y deja la sesión guardada: se borra del teléfono igual.
    if(error){ try{ Object.keys(localStorage).filter(k=>/^sb-.+-auth-token/.test(k)).forEach(k=>localStorage.removeItem(k)); }catch{} }
    try{ localStorage.removeItem(CLAVE_PERFIL); localStorage.removeItem(CLAVE_CATALOGOS); }catch{}
    limpiarCopias(); limpiarCopiasZodme(); limpiarCopiasHum();
    setProfile(null); setCatalogs(null); setView('home');
  }

  if(loading) return(
    <div className="min-h-screen flex flex-col items-center justify-center gap-3 text-slate-500">
      <div className="w-8 h-8 border-4 border-[#003b7a] border-t-transparent rounded-full animate-spin"/>
      <span className="text-sm">Iniciando PDS 360…</span>
    </div>
  );
  if(!profile) return <LoginScreen onLogin={entrar} showToast={showToast} toast={toast}/>;

  const u=profile;
  const canEdit=['admin','lider','tecnico'].includes(u.rol);
  const canPlanear=['admin','lider','tecnico','gerencia','cliente'].includes(u.rol);
  const canReporte=['admin','lider','tecnico','gerencia'].includes(u.rol);
  const canAsistencia=['admin','lider','tecnico','gerencia'].includes(u.rol);
  const canApprove=['admin','lider'].includes(u.rol);
  const canViewReports=['admin','lider','tecnico','gerencia'].includes(u.rol);
  const canViewDashboard=['admin','lider','tecnico','gerencia','visualizador'].includes(u.rol);

  function cambiarVista(v:AppView){
    if(u.rol==='visualizador'&&!['dashboard','home','especialidad'].includes(v)){
      showToast('info','Tu rol solo permite ver el Dashboard');return;
    }
    // Registrador: solo inspecciones (formatos) y registros de las especialidades
    if(u.rol==='registrador'&&!VISTAS_REGISTRADOR.includes(v)){
      showToast('info','Tu rol solo permite los módulos de Inspecciones y Registros');return;
    }
    setView(v);
  }

  return(
    <div className="min-h-screen flex flex-col">
      <Header user={u} onLogout={handleLogout} setView={cambiarVista} currentView={view} notifs={notifs} onReadNotifs={marcarLeidas}/>
      <main className="flex-1 p-3 sm:p-5 pb-28 md:pb-5 max-w-7xl mx-auto w-full">
        <RutaActual view={view} espActiva={espActiva} catalogs={catalogs} setView={cambiarVista}/>
        {versionNueva&&<div role="alert" className="mb-3 rounded-xl bg-marca text-white px-4 py-3 text-sm flex items-center justify-between gap-3">
          <span><b>Hay una versión nueva de la app.</b> Actualiza antes de guardar para no perder información.</span>
          <button className="shrink-0 rounded-lg bg-white text-marca font-bold px-3 py-1.5" onClick={()=>window.location.reload()}>Actualizar</button>
        </div>}
        {pendTel>0&&view!=='zodme'&&view!=='kit'&&view!=='humectacion'&&<div className="mb-3 rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-2.5 text-sm flex items-center justify-between gap-3">
          <span><b>{pendTel} {pendTel===1?'registro guardado':'registros guardados'} en el teléfono, sin enviar.</b> Se envían solos cuando haya señal.</span>
          <button className="btn-secondary !min-h-[36px] text-xs shrink-0" onClick={()=>{ void enviarPendientes(true); }}>Enviar ahora</button></div>}
        {view==='home'       &&<HomeScreen user={u} setView={cambiarVista} notifs={notifs} catalogs={catalogs} onEntrarEsp={setEspActiva}/>}
        {view==='especialidad'&&<EspecialidadHub user={u} catalogs={catalogs} espId={espActiva} setView={cambiarVista} showToast={showToast}/>}
        {view==='insp'&&<InspeccionesHub setView={cambiarVista} esp={catalogs?.especialidades_actividades.find(x=>x.id===espActiva)?.especialidad_es||''}/>}
        {view==='registros'&&<RegistrosHub setView={cambiarVista} esp={catalogs?.especialidades_actividades.find(x=>x.id===espActiva)?.especialidad_es||''}/>}
        {view==='zodme'&&<ZodmeModule key={espActiva===TODAS?'dir':'amb'} user={u} areas={catalogs?.areas||[]} showToast={showToast} inicial={espActiva===TODAS?'reportes':'dia'}/>}
        {view==='humectacion'&&<HumectacionModule key={espActiva===TODAS?'dir':'amb'} user={u} showToast={showToast} inicial={espActiva===TODAS?'vivo':undefined}/>}
        {view==='kit'&&<KitAmbientalModule key={espActiva===TODAS?'dir':'amb'} user={u} areas={catalogs?.areas||[]} showToast={showToast}
          inicial={espActiva===TODAS&&!kitQR?'resultados':'lista'} kitInicial={kitQR} onKitInicialUsado={()=>setKitQR('')}/>}
        {view==='planear'    &&canPlanear&&<PlaneacionModule key={espActiva} user={u} catalogs={catalogs} maquinaria={maquinaria} showToast={showToast} readOnly={u.rol==='cliente'} espInicial={espActiva===TODAS?'':espActiva} consolidado={espActiva===TODAS}/>}
        {view==='asistencia' &&canAsistencia&&<AsistenciaModule key={espActiva} user={u} catalogs={catalogs} showToast={showToast} setView={cambiarVista} espInicial={espActiva} bloquearEsp={!!espActiva&&espActiva!==TODAS}/>}
        {view==='reporte'    &&canReporte&&<ReporteModule key={espActiva} user={u} catalogs={catalogs} maquinaria={maquinaria} configActs={configActs} showToast={showToast} setView={cambiarVista} espInicial={espActiva} bloquearEsp={!!espActiva&&espActiva!==TODAS}/>}
        {view==='configuracion'&&<ConfiguracionHub user={u} setView={cambiarVista}/>}
        {view==='direccion'&&verDireccion(u)&&<DireccionHub user={u} setView={cambiarVista}/>}
        {view==='solicitudes'&&canApprove&&<SolicitudesModule user={u} catalogs={catalogs} showToast={showToast}/>}
        {view==='dashboard'  &&canViewDashboard&&<DashboardModule key={espActiva} catalogs={catalogs} configActs={configActs} showToast={showToast} espInicial={espActiva} bloquearEsp={!!espActiva&&espActiva!==TODAS}/>}
        {view==='informes'   &&canViewReports&&<InformesModule key={espActiva} user={u} catalogs={catalogs} configActs={configActs} maquinaria={maquinaria} showToast={showToast} espInicial={espActiva} bloquearEsp={!!espActiva&&espActiva!==TODAS}/>}
        {view==='catalogos'  &&u.rol==='admin'&&<CatalogosModule catalogs={catalogs} onRefresh={loadCatalogs} showToast={showToast}/>}
        {view==='maquinaria' &&u.rol==='admin'&&<MaquinariaModule maquinaria={maquinaria} onRefresh={loadCatalogs} showToast={showToast}/>}
        {view==='config_act' &&u.rol==='admin'&&<ConfigActModule user={u} configActs={configActs} catalogs={catalogs} onRefresh={loadCatalogs} showToast={showToast}/>}
        {view==='usuarios'   &&u.rol==='admin'&&<UsuariosModule showToast={showToast} yo={u}/>}
      </main>
      <Toast toast={toast}/>
      <MenuInferior user={u} currentView={view} setView={cambiarVista}/>
      <footer className="hidden md:block border-t border-linea text-center text-xs text-tenue py-3 no-print">Powerchina · PDS 360 · {new Date().getFullYear()}</footer>
    </div>
  );
}

// ── IDENTIDAD VISUAL DE LAS ESPECIALIDADES ────────────────────────
// Ícono y color por especialidad, reconocidos por su nombre (sin tildes ni mayúsculas).
// Cualquier especialidad nueva que no esté aquí recibe un ícono y color genéricos.
const ESTILO_ESP:{clave:string;icono:string;color:string}[]=[
  {clave:'forestal',icono:'forestal',color:'#2f7d32'},
  {clave:'fauna',icono:'fauna',color:'#b0672a'},
  {clave:'epifit',icono:'epifitas',color:'#0f8a84'},
  {clave:'arqueolog',icono:'arqueologia',color:'#b3471d'},
  {clave:'abiotic',icono:'abiotico',color:'#4a6a8e'},
  {clave:'ambiental',icono:'abiotico',color:'#4a6a8e'},
  {clave:'sig',icono:'sig',color:'#1769aa'},
  {clave:'social',icono:'social',color:'#7b3fa0'},
];
function estiloEsp(nombre:string){
  const k=normKey(nombre||'');
  return ESTILO_ESP.find(e=>k===e.clave||k.startsWith(e.clave))||{clave:k,icono:'hoy',color:'#003b7a'};
}
function IconoEsp({nombre,size=40}:{nombre:string;size?:number}){
  const e=estiloEsp(nombre);
  return <span className="grid place-items-center rounded-xl shrink-0" style={{width:size,height:size,background:`${e.color}1c`,color:e.color}}>
    <Icono nombre={e.icono} className={size>=40?'':'w-[18px] h-[18px]'}/>
  </span>;
}

// ── HEADER ────────────────────────────────────────────────────────
interface TabDef{ key:AppView; label:string; icono:string; show:boolean; grupo:'dia'|'seguimiento'|'admin'; ayuda?:string }
function tabsPara(user:Profile):TabDef[]{
  const r=user.rol;
  return [
    {key:'home',       label:'Inicio',       icono:'inicio',     grupo:'dia',          show:true},
    {key:'planear',    label:'Planear',      icono:'planeacion', grupo:'dia',          show:['admin','lider','tecnico','gerencia','cliente'].includes(r)},
    {key:'asistencia', label:'Asistencia',   icono:'asistencia', grupo:'dia',          show:['admin','lider','tecnico','gerencia'].includes(r)},
    {key:'reporte',    label:'Reporte',      icono:'reporte',    grupo:'dia',          show:['admin','lider','tecnico','gerencia'].includes(r)},
    {key:'dashboard',  label:'Dashboard',    icono:'avance',     grupo:'seguimiento',  show:['admin','lider','tecnico','gerencia','visualizador'].includes(r), ayuda:'Avance, metas y gráficas'},
    {key:'informes',   label:'Informes',     icono:'reporte',    grupo:'seguimiento',  show:['admin','lider','tecnico','gerencia'].includes(r), ayuda:'Excel y PDF por rango de fechas'},
    // Aprobar se retiró de los menús a pedido de la obra: el reporte enviado cuenta directamente.
    {key:'solicitudes',label:'Solicitudes',  icono:'charla',     grupo:'admin',        show:['admin','lider'].includes(r), ayuda:'Permisos para reportar días anteriores'},
    {key:'maquinaria', label:'Maquinaria',   icono:'maquina',    grupo:'admin',        show:r==='admin', ayuda:'Equipos, estado y horas'},
    {key:'config_act', label:'Config. act.', icono:'planeacion', grupo:'admin',        show:r==='admin', ayuda:'Tipo, unidad, meta y gráfica de cada actividad'},
    {key:'catalogos',  label:'Catálogos',    icono:'mas',        grupo:'admin',        show:r==='admin', ayuda:'Especialidades, áreas, personal, líderes y mapa'},
    {key:'usuarios',   label:'Usuarios',     icono:'usuario',    grupo:'admin',        show:r==='admin', ayuda:'Crear usuarios, roles y accesos'},
  ];
}
const ROL_TEXTO:Record<string,string>={admin:'Administrador',lider:'Líder',tecnico:'Técnico',gerencia:'Gerencia',cliente:'Cliente',visualizador:'Visualizador',registrador:'Registrador'};
function iniciales(nombre:string){ return (nombre||'?').split(/\s+/).filter(Boolean).slice(0,2).map(x=>x[0]).join('').toUpperCase(); }

function Header({user,onLogout,setView,currentView,notifs,onReadNotifs}:{
  user:Profile; onLogout:()=>void; setView:(v:AppView)=>void;
  currentView:AppView; notifs:Notif[]; onReadNotifs:()=>void;
}){
  const[showN,setShowN]=useState(false);
  const[showU,setShowU]=useState(false);
  const tabs=tabsPara(user).filter(t=>t.show);
  return(
    <header className="bg-white/95 backdrop-blur border-b border-linea sticky top-0 z-30 no-print">
      <div className="max-w-7xl mx-auto px-4 py-2.5 flex items-center justify-between gap-2">
        <button onClick={()=>setView('home')} className="flex items-center gap-2.5 text-left" aria-label="Ir al inicio">
          <img src="/icons/icon-192.png" alt="" className="h-9 w-9 rounded-lg object-contain bg-white border border-linea p-0.5"/>
          <span className="leading-tight">
            <span className="block font-extrabold text-marca text-[15px]">PDS 360</span>
            <span className="block text-[11px] text-suave">Powerchina</span>
          </span>
        </button>
        <div className="flex items-center gap-1.5">
          <div className="relative">
            <button onClick={()=>{setShowN(!showN);setShowU(false);if(!showN&&notifs.length)onReadNotifs();}} aria-label={`Notificaciones (${notifs.length})`}
              className="relative grid place-items-center w-10 h-10 rounded-full text-suave hover:bg-fondo">
              <Icono nombre="campana" className="w-[22px] h-[22px]"/>
              {notifs.length>0&&<span className="absolute top-0.5 right-0.5 bg-alerta text-white text-[10px] min-w-[18px] h-[18px] px-1 rounded-full grid place-items-center font-bold">{notifs.length>9?'9+':notifs.length}</span>}
            </button>
            {showN&&(
              <div className="absolute right-0 top-12 w-[min(20rem,calc(100vw-2rem))] card shadow-xl z-50 max-h-96 overflow-y-auto">
                <div className="px-4 py-3 border-b border-linea font-semibold text-sm">Notificaciones</div>
                {!notifs.length?<div className="p-5 text-sm text-suave text-center">Estás al día</div>:
                  notifs.map(n=>(
                    <div key={n.id} className="px-4 py-3 border-b border-linea last:border-0">
                      <div className="font-semibold text-sm">{n.titulo}</div>
                      <div className="text-[13px] text-suave mt-0.5">{n.mensaje}</div>
                      <div className="text-xs text-tenue mt-1">{new Date(n.created_at).toLocaleString('es-CO')}</div>
                    </div>
                  ))
                }
              </div>
            )}
          </div>
          <div className="relative">
            <button onClick={()=>{setShowU(!showU);setShowN(false);}} className="flex items-center gap-2 rounded-full pl-1 pr-1 sm:pr-3 py-1 hover:bg-fondo" aria-label="Mi cuenta">
              <span className="grid place-items-center w-9 h-9 rounded-full bg-marca-claro text-marca text-sm font-bold">{iniciales(user.nombre)}</span>
              <span className="hidden sm:block text-left leading-tight"><span className="block text-sm font-semibold">{user.nombre.split(' ')[0]}</span><span className="block text-[11px] text-suave">{ROL_TEXTO[user.rol]||user.rol}</span></span>
            </button>
            {showU&&(
              <div className="absolute right-0 top-12 w-60 card shadow-xl z-50 p-2">
                <div className="px-3 py-2"><div className="font-semibold text-sm">{user.nombre}</div><div className="text-xs text-suave">{user.correo} · {ROL_TEXTO[user.rol]||user.rol}</div></div>
                <button onClick={onLogout} className="w-full text-left px-3 py-2.5 rounded-lg text-sm font-semibold text-alerta hover:bg-alerta-claro">Cerrar sesión</button>
              </div>
            )}
          </div>
        </div>
      </div>
      {/* En computador: pestañas. En celular se usa el menú inferior. */}
      <nav className="hidden md:block max-w-7xl mx-auto px-2 overflow-x-auto" aria-label="Módulos">
        <div className="flex gap-1">{tabs.map(t=>(
          <button key={t.key} onClick={()=>setView(t.key)} aria-current={currentView===t.key?'page':undefined}
            className={`flex items-center gap-1.5 px-3 py-2.5 text-[13px] font-semibold border-b-2 whitespace-nowrap transition-colors ${currentView===t.key?'border-marca text-marca':'border-transparent text-suave hover:text-tinta'}`}>
            <Icono nombre={t.icono} className="w-[17px] h-[17px]"/>{t.label}
          </button>
        ))}</div>
      </nav>
    </header>
  );
}

// ── MENÚ INFERIOR (celular) ───────────────────────────────────────
function MenuInferior({user,currentView,setView}:{user:Profile;currentView:AppView;setView:(v:AppView)=>void}){
  const[mas,setMas]=useState(false);
  const tabs=tabsPara(user).filter(t=>t.show);
  const fijos=tabs.filter(t=>t.grupo==='dia').slice(0,4);
  const resto=tabs.filter(t=>!fijos.includes(t));
  const enResto=resto.some(t=>t.key===currentView);
  const ir=(v:AppView)=>{setMas(false);setView(v);window.scrollTo({top:0});};
  return(
    <>
      {mas&&(
        <div className="md:hidden fixed inset-0 z-40 bg-tinta/40 no-print" onClick={()=>setMas(false)}>
          <div className="absolute bottom-0 inset-x-0 bg-white rounded-t-3xl p-4 pb-24 max-h-[80vh] overflow-y-auto" onClick={e=>e.stopPropagation()}>
            <div className="w-10 h-1 rounded-full bg-linea mx-auto mb-4"/>
            {(['seguimiento','admin'] as const).map(g=>{
              const items=resto.filter(t=>t.grupo===g); if(!items.length) return null;
              return <div key={g} className="mb-4">
                <div className="text-xs font-bold uppercase tracking-wide text-suave mb-2 px-1">{g==='seguimiento'?'Seguimiento':'Configuración'}</div>
                <div className="grid grid-cols-3 gap-2">{items.map(t=>(
                  <button key={t.key} onClick={()=>ir(t.key)} className={`card p-3 flex flex-col items-center gap-1.5 text-xs font-semibold text-center ${currentView===t.key?'!border-marca text-marca':''}`}>
                    <Icono nombre={t.icono}/>{t.label}
                  </button>
                ))}</div>
              </div>;
            })}
          </div>
        </div>
      )}
      <nav className="md:hidden fixed bottom-0 inset-x-0 z-50 bg-white/95 backdrop-blur border-t border-linea no-print" style={{paddingBottom:'env(safe-area-inset-bottom)'}} aria-label="Menú principal">
        <div className="grid" style={{gridTemplateColumns:`repeat(${fijos.length+(resto.length?1:0)},minmax(0,1fr))`}}>
          {fijos.map(t=>(
            <button key={t.key} onClick={()=>ir(t.key)} aria-current={currentView===t.key?'page':undefined}
              className={`flex flex-col items-center gap-1 pt-2.5 pb-2 text-[11px] ${currentView===t.key?'text-marca font-bold':'text-tenue'}`}>
              <Icono nombre={t.icono}/>{t.label}
            </button>
          ))}
          {resto.length>0&&(
            <button onClick={()=>setMas(!mas)} className={`flex flex-col items-center gap-1 pt-2.5 pb-2 text-[11px] ${mas||enResto?'text-marca font-bold':'text-tenue'}`}>
              <Icono nombre="mas"/>Más
            </button>
          )}
        </div>
      </nav>
    </>
  );
}

function Toast({toast}:{toast:{k:string;m:string}|null}){
  if(!toast) return null;
  const c=toast.k==='ok'?'bg-verde':toast.k==='err'?'bg-alerta':'bg-tinta';
  return <div role="status" className={`fixed bottom-24 md:bottom-4 left-4 right-4 sm:left-auto sm:right-4 sm:max-w-sm ${c} text-white px-4 py-3 rounded-xl shadow-lg z-[60] text-sm font-medium no-print`}>{toast.m}</div>;
}

// ── LOGIN ─────────────────────────────────────────────────────────
function LoginScreen({onLogin,showToast,toast}:{
  onLogin:(p:Profile)=>void;
  showToast:(k:'ok'|'err'|'info',m:string)=>void;
  toast:{k:string;m:string}|null;
}){
  const[correo,setCorreo]=useState('');
  const[clave,setClave]=useState('');
  const[loading,setLoading]=useState(false);
  async function submit(e:React.FormEvent){
    e.preventDefault();
    if(!correo||!clave){showToast('err','Ingresa correo y clave');return;}
    setLoading(true);
    try{
      const{data,error}=await supabase.auth.signInWithPassword({email:correo,password:clave});
      if(error||!data.user) throw new Error(error?.message||'Credenciales inválidas');
      const{data:p}=await supabase.from('profiles').select('*').eq('id',data.user.id).single();
      if(!p) throw new Error('Perfil no encontrado. Contacta al administrador.');
      if(!(p as Profile).activo) throw new Error('Usuario inactivo. Contacta al administrador.');
      onLogin(p as Profile);
    } catch(e:unknown){
      if(esFallaDeRed(e)) showToast('err','Para ingresar se necesita señal. Ingresa una vez con internet; después la app abre y se diligencia sin señal mientras no cierres sesión.');
      else showToast('err',(e as Error)?.message||'Error de red');
    }
    finally{ setLoading(false); }
  }
  return(
    <div className="min-h-screen flex flex-col items-center justify-center p-4 bg-fondo">
      <div className="h-1.5 w-full max-w-md rounded-t-2xl flex overflow-hidden"><span className="flex-1 bg-marca"/><span className="flex-1 bg-verde"/><span className="w-12 bg-sol"/></div>
      <div className="card !rounded-t-none p-6 sm:p-8 w-full max-w-md">
        <div className="flex flex-col items-center mb-6">
          <img src="/icons/icon-192.png" alt="PDS" className="h-16 w-auto mb-3"/>
          <h1 className="text-2xl font-bold tracking-tight text-marca">PDS 360</h1>
          <p className="text-sm text-suave">Powerchina · Plan · Develop · Succeed</p>
        </div>
        <form onSubmit={submit} className="space-y-4">
          <div><label className="label">Correo</label><input className="input" type="email" autoComplete="username" value={correo} onChange={e=>setCorreo(e.target.value)}/></div>
          <div><label className="label">Clave</label><input className="input" type="password" autoComplete="current-password" value={clave} onChange={e=>setClave(e.target.value)}/></div>
          <button className="btn-primary w-full !min-h-[50px] !text-base" disabled={loading}>{loading?'Ingresando…':'Ingresar'}</button>
        </form>
      </div>
      <Toast toast={toast}/>
    </div>
  );
}

// ── HOME ──────────────────────────────────────────────────────────
function saludo(){ const h=new Date().getHours(); return h<12?'Buenos días':h<19?'Buenas tardes':'Buenas noches'; }
function fechaLarga(){ const s=new Date().toLocaleDateString('es-CO',{weekday:'long',day:'numeric',month:'long'}); return s.charAt(0).toUpperCase()+s.slice(1); }

interface EstadoEspHoy{ actividades:number; reporte:boolean }

function HomeScreen({user,setView,notifs,catalogs,onEntrarEsp}:{
  user:Profile; setView:(v:AppView)=>void; notifs:Notif[]; catalogs:Catalogs|null; onEntrarEsp:(espId:string)=>void;
}){
  const esCampo=['admin','lider','tecnico'].includes(user.rol);
  const esps=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false)):[],[catalogs]);
  const[estado,setEstado]=useState<Record<string,EstadoEspHoy>>({});
  const tabs=tabsPara(user).filter(t=>t.show&&t.key!=='home');

  // Qué pasó hoy en cada especialidad: actividades planeadas y si ya hay reporte.
  useEffect(()=>{
    if(!catalogs||!esps.length) return;
    let vivo=true;
    (async()=>{
      try{
        const nombreDe:Record<string,string>={};
        catalogs.especialidades_actividades.forEach(e=>{nombreDe[e.id]=normKey(e.especialidad_es||'');});
        const hoy=today();
        const[ap,rp]=await Promise.all([
          supabase.from('actividades_programadas').select('especialidad_id').eq('fecha',hoy).lte('created_at',noCacheTs()),
          supabase.from('reportes_avance').select('especialidad_id').eq('fecha',hoy).lte('created_at',noCacheTs()),
        ]);
        const out:Record<string,EstadoEspHoy>={};
        esps.forEach(e=>{out[normKey(e.especialidad_es||'')]={actividades:0,reporte:false};});
        (ap.data||[]).forEach((r:Record<string,unknown>)=>{const k=nombreDe[r.especialidad_id as string];if(k&&out[k])out[k].actividades++;});
        (rp.data||[]).forEach((r:Record<string,unknown>)=>{const k=nombreDe[r.especialidad_id as string];if(k&&out[k])out[k].reporte=true;});
        if(vivo) setEstado(out);
      }catch{/* el inicio funciona aunque falle este resumen */}
    })();
    return()=>{vivo=false;};
  },[catalogs,esps]);

  const miEsp=esps.find(e=>e.id===user.especialidad_id)||(user.especialidad_id&&catalogs?catalogs.especialidades_actividades.find(e=>e.id===user.especialidad_id):undefined);
  const miEstado=miEsp?estado[normKey(miEsp.especialidad_es||'')]:undefined;

  return(
    <div className="space-y-6 max-w-3xl mx-auto">
      <section className="flex items-center gap-4 pt-1">
        <span className="grid place-items-center w-14 h-14 rounded-2xl bg-marca text-white text-lg font-bold shrink-0">{iniciales(user.nombre)}</span>
        <div className="min-w-0">
          <p className="text-[13px] text-suave">{fechaLarga()}</p>
          <h1 className="text-[22px] sm:text-2xl font-bold tracking-tight leading-tight">{saludo()}, {user.nombre.split(' ')[0]}</h1>
          <p className="text-sm text-suave">{ROL_TEXTO[user.rol]||user.rol}{miEsp?` · ${miEsp.especialidad_es}`:''}</p>
        </div>
      </section>

      {esCampo&&miEsp&&miEstado&&!miEstado.reporte&&(
        <button onClick={()=>{onEntrarEsp(miEsp.id);setView('especialidad');}}
          className="btn-sol w-full !min-h-[52px] !text-base !rounded-2xl">
          {miEstado.actividades?`Continuar con mi día en ${miEsp.especialidad_es}`:`Planear el día de ${miEsp.especialidad_es}`}
          <Icono nombre="adelante" className="w-5 h-5"/>
        </button>
      )}

      {notifs.length>0&&(
        <div className="space-y-2">{notifs.slice(0,3).map(n=>(
          <div key={n.id} className="flex items-center gap-3 rounded-2xl bg-sol-claro border border-[#f2d675] px-3 py-2.5 text-sm">
            <span className="grid place-items-center w-8 h-8 rounded-lg bg-sol text-sol-osc shrink-0"><Icono nombre="alerta" className="w-[18px] h-[18px]"/></span>
            <span className="min-w-0"><b className="font-semibold">{n.titulo}</b> · {n.mensaje}</span>
          </div>
        ))}</div>
      )}

      {esps.length>0&&user.rol!=='visualizador'&&(
        <section>
          <h2 className="text-xs font-bold uppercase tracking-wide text-suave mb-2.5">Especialidades</h2>
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 gap-2.5">
            {esps.map(e=>{
              const st=estado[normKey(e.especialidad_es||'')];
              const texto=!st?'':st.reporte?'Reporte enviado':st.actividades?`${st.actividades} actividad${st.actividades>1?'es':''} hoy`:'Sin planeación hoy';
              const ok=!!st?.reporte;
              return(
                <button key={e.id} onClick={()=>{onEntrarEsp(e.id);setView('especialidad');}}
                  className="card p-3.5 flex flex-col gap-2.5 text-left hover:shadow-md hover:border-[#c9d3e3] transition">
                  <IconoEsp nombre={e.especialidad_es}/>
                  <span>
                    <span className="block font-bold text-[15px] leading-tight">{e.especialidad_es}</span>
                    {texto&&<span className="flex items-center gap-1.5 text-xs text-suave mt-1 whitespace-nowrap"><span className={`w-1.5 h-1.5 rounded-full ${ok?'bg-verde':st?.actividades?'bg-[#e0a800]':'bg-tenue'}`}/>{texto}</span>}
                  </span>
                </button>
              );
            })}
          </div>
        </section>
      )}

      {(verDireccion(user)||tabs.some(t=>t.grupo==='admin'))&&(
        <section>
          <h2 className="text-xs font-bold uppercase tracking-wide text-suave mb-2.5">Proyecto</h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
            {verDireccion(user)&&(
              <button onClick={()=>{onEntrarEsp(TODAS);setView('direccion');}} className="rounded-2xl bg-bosque text-white p-4 flex items-center gap-3 text-left hover:brightness-110 transition">
                <span className="grid place-items-center w-11 h-11 rounded-xl bg-sol text-bosque shrink-0"><Icono nombre="avance"/></span>
                <span><span className="block font-bold text-[16px]">Dirección</span><span className="block text-[13px] text-white/75">Planeaciones, asistencia, reportes, informes y dashboard de todo el proyecto</span></span>
              </button>
            )}
            {tabs.some(t=>t.grupo==='admin')&&(
              <button onClick={()=>setView('configuracion')} className="card p-4 flex items-center gap-3 text-left hover:shadow-md transition">
                <span className="grid place-items-center w-11 h-11 rounded-xl bg-marca-claro text-marca shrink-0"><Icono nombre="mas"/></span>
                <span><span className="block font-bold text-[16px]">Configuración</span><span className="block text-[13px] text-suave">Solicitudes, maquinaria, actividades, catálogos y usuarios</span></span>
              </button>
            )}
          </div>
        </section>
      )}
    </div>
  );
}

// ── BARRA DE RUTA ─────────────────────────────────────────────────
// Muestra dónde está el usuario (Forestal · Planeación, Dirección · Informes…) y cómo volver.
const NOMBRE_VISTA:Partial<Record<AppView,string>>={insp:'Inspecciones',kit:'Inspección Kit Ambiental',registros:'Registros',zodme:'Control ZODME',humectacion:'Humectación de vías',planear:'Planeación',asistencia:'Asistencia',reporte:'Reporte del día',dashboard:'Dashboard',informes:'Informes',
  solicitudes:'Solicitudes',maquinaria:'Maquinaria',config_act:'Configurar actividades',catalogos:'Catálogos',usuarios:'Usuarios'};
function RutaActual({view,espActiva,catalogs,setView}:{view:AppView;espActiva:string;catalogs:Catalogs|null;setView:(v:AppView)=>void}){
  const nombre=NOMBRE_VISTA[view]; if(!nombre) return null;
  const deConfig=['solicitudes','maquinaria','config_act','catalogos','usuarios'].includes(view);
  let padre:{texto:string;vista:AppView}|null=null;
  if(deConfig) padre={texto:'Configuración',vista:'configuracion'};
  else if(view==='kit'&&espActiva!==TODAS) padre={texto:'Inspecciones',vista:'insp'};
  else if((view==='zodme'||view==='humectacion')&&espActiva!==TODAS) padre={texto:'Registros',vista:'registros'};
  else if(espActiva===TODAS) padre={texto:'Dirección',vista:'direccion'};
  else if(espActiva){ const e=catalogs?.especialidades_actividades.find(x=>x.id===espActiva); if(e) padre={texto:e.especialidad_es,vista:'especialidad'}; }
  if(!padre) return null;
  return(
    <nav className="no-print flex items-center gap-1.5 text-[13px] mb-3 max-w-7xl" aria-label="Ruta">
      <button onClick={()=>setView(padre!.vista)} className="inline-flex items-center gap-1 font-semibold text-marca hover:underline"><Icono nombre="atras" className="w-4 h-4"/>{padre.texto}</button>
      <span className="text-tenue">/</span><span className="text-suave">{nombre}</span>
    </nav>
  );
}

// ── DIRECCIÓN Y CONFIGURACIÓN ─────────────────────────────────────
// "Todas las especialidades": valor especial de espActiva para las vistas del proyecto completo.
const TODAS='__todas';
const VISTAS_REGISTRADOR:AppView[]=['home','especialidad','insp','kit','registros','zodme','humectacion'];
function verDireccion(user:Profile){ return ['admin','lider','gerencia'].includes(user.rol); }

function MenuFunciones({titulo,subtitulo,icono,oscuro,items,setView,children}:{
  titulo:string; subtitulo:string; icono:string; oscuro?:boolean;
  items:{key:AppView;label:string;icono:string;ayuda:string}[]; setView:(v:AppView)=>void; children?:ReactNode;
}){
  return(
    <div className={`space-y-5 mx-auto ${children?'max-w-6xl':'max-w-3xl'}`}>
      <button onClick={()=>setView('home')} className="inline-flex items-center gap-1 text-[13px] font-medium text-suave hover:text-marca"><Icono nombre="atras" className="w-4 h-4"/>Inicio</button>
      <section className="flex items-center gap-3">
        <span className={`grid place-items-center w-[52px] h-[52px] rounded-2xl shrink-0 ${oscuro?'bg-bosque text-sol':'bg-marca-claro text-marca'}`}><Icono nombre={icono}/></span>
        <div><h1 className="text-2xl font-bold tracking-tight leading-tight">{titulo}</h1><p className="text-[13px] text-suave">{subtitulo}</p></div>
      </section>
      {children}
      {children&&<h2 className="text-lg font-bold pt-2">Herramientas de dirección</h2>}
      <div className={`grid grid-cols-1 sm:grid-cols-2 gap-2.5 ${children?'lg:grid-cols-3':''}`}>
        {items.map(t=>(
          <button key={t.key} onClick={()=>setView(t.key)} className="card p-4 flex items-center gap-3 text-left hover:shadow-md hover:border-[#c9d3e3] transition">
            <span className={`grid place-items-center w-11 h-11 rounded-xl shrink-0 ${oscuro?'bg-bosque text-sol':'bg-marca-claro text-marca'}`}><Icono nombre={t.icono}/></span>
            <span className="flex-1 min-w-0"><span className="block font-semibold">{t.label}</span><span className="block text-[13px] text-suave">{t.ayuda}</span></span>
            <Icono nombre="adelante" className="w-4 h-4 text-tenue"/>
          </button>
        ))}
      </div>
    </div>
  );
}

function DireccionHub({user,setView}:{user:Profile;setView:(v:AppView)=>void}){
  const ok=new Set(tabsPara(user).filter(t=>t.show).map(t=>t.key));
  const items=([
    {key:'planear',label:'Planeaciones',icono:'planeacion',ayuda:'Consultar y exportar la planeación por rango, PDF y Excel bilingüe'},
    {key:'asistencia',label:'Asistencia',icono:'asistencia',ayuda:'Todas las especialidades del día y reporte de distribución ES / 中文'},
    {key:'informes',label:'Informes',icono:'reporte',ayuda:'Excel y PDF del proyecto por rango de fechas'},
    {key:'dashboard',label:'Dashboard',icono:'avance',ayuda:'Avance, metas, asistencia, maquinaria e incidentes'},
    {key:'kit',label:'Inspección Kit Ambiental',icono:'check',ayuda:'Resumen o detalle de los kits, inspecciones y hallazgos'},
    {key:'zodme',label:'Control ZODME',icono:'maquina',ayuda:'Viajes y volúmenes por rango de fechas, Excel y PDF del F-AM-502-12'},
    {key:'humectacion',label:'Humectación de vías',icono:'humectacion',ayuda:'Carrotanques en vivo: regando o en tránsito; recorridos, Excel F-AM-509-12 y SIG'},
  ] as {key:AppView;label:string;icono:string;ayuda:string}[]).filter(t=>t.key==='kit'||t.key==='zodme'||(t.key==='humectacion'&&user.rol!=='cliente')||ok.has(t.key));
  return <MenuFunciones titulo="Dirección" subtitulo="Todo el proyecto, todas las especialidades" icono="avance" oscuro items={items} setView={setView}><TorreControl/></MenuFunciones>;
}

function ConfiguracionHub({user,setView}:{user:Profile;setView:(v:AppView)=>void}){
  const items=tabsPara(user).filter(t=>t.show&&t.grupo==='admin').map(t=>({key:t.key,label:t.key==='config_act'?'Configurar actividades':t.label,icono:t.icono,ayuda:t.ayuda||''}));
  return <MenuFunciones titulo="Configuración" subtitulo="Datos base y permisos de la app" icono="mas" items={items} setView={setView}/>;
}

// ── INICIO DE UNA ESPECIALIDAD ────────────────────────────────────
// Una sola pantalla para todas las especialidades (Forestal, Fauna, Ambiental…), con la cuadrícula
// de módulos ilustrados: Planeación, Asistencia, Reporte del día, Dashboard, Informes, Inspecciones
// y Registros. Arriba, el avance del día (3 tareas) y el botón para continuar con la siguiente.
// Inspecciones y Registros existen para todas; los formatos se agregan uno a uno por especialidad.
function esAmbiental(nombre:string){ return normKey(nombre||'').startsWith('ambiental'); }

function EspecialidadHub({user,catalogs,espId,setView}:{user:Profile;catalogs:Catalogs|null;espId:string;setView:(v:AppView)=>void;showToast:(k:'ok'|'err'|'info',m:string)=>void}){
  const esp=catalogs?.especialidades_actividades.find(e=>e.id===espId);
  const[st,setSt]=useState<{actividades:number;personas:number;reporte:boolean;asistencia:boolean}|null>(null);
  useEffect(()=>{
    if(!esp||!catalogs) return;
    let vivo=true;
    (async()=>{
      const k=normKey(esp.especialidad_es||'');
      const ids=catalogs.especialidades_actividades.filter(e=>normKey(e.especialidad_es||'')===k).map(e=>e.id);
      const hoy=today();
      const[ap,rp]=await Promise.all([
        supabase.from('actividades_programadas').select('id').eq('fecha',hoy).in('especialidad_id',ids).lte('created_at',noCacheTs()),
        supabase.from('reportes_avance').select('id').eq('fecha',hoy).in('especialidad_id',ids).lte('created_at',noCacheTs()),
      ]);
      if(ap.error&&rp.error) throw ap.error;
      const actIds=(ap.data||[]).map((r:Record<string,unknown>)=>r.id as string);
      let personas=0, asistencia=false;
      if(actIds.length){
        const[pa,as]=await Promise.all([
          supabase.from('personal_asignado').select('documento_personal').in('actividad_programada_id',actIds).lte('created_at',noCacheTs()),
          supabase.from('asistencia_real').select('id',{count:'exact',head:true}).eq('fecha',hoy).in('actividad_id',actIds).lte('created_at',noCacheTs()),
        ]);
        personas=new Set((pa.data||[]).map((r:Record<string,unknown>)=>r.documento_personal as string)).size;
        asistencia=(as.count||0)>0;
      }
      if(vivo) setSt({actividades:actIds.length,personas,reporte:(rp.data||[]).length>0,asistencia});
    })().catch(()=>{if(vivo)setSt(null);});
    return()=>{vivo=false;};
  },[esp,catalogs]);

  if(!esp) return <div className="card p-6 text-center text-suave">Elige una especialidad desde el inicio.</div>;
  const nombre=esp.especialidad_es;
  const e=estiloEsp(nombre);
  const ok=new Set(tabsPara(user).filter(t=>t.show).map(t=>t.key));
  const tareas=[
    {key:'planear' as AppView,titulo:'Planeación',hecha:!!st&&st.actividades>0},
    {key:'asistencia' as AppView,titulo:'Asistencia',hecha:!!st&&st.asistencia},
    {key:'reporte' as AppView,titulo:'Reporte del día',hecha:!!st&&st.reporte},
  ].filter(t=>ok.has(t.key));
  const siguiente=tareas.find(t=>!t.hecha);
  const hechas=tareas.filter(t=>t.hecha).length;
  const estadoDe=(k:AppView):Partial<Pick<ModuloItem,'estado'|'sub'>>=>{
    const t=tareas.find(x=>x.key===k); if(!t||!st) return {};
    return t.hecha?{estado:'hecha',sub:'Hecha hoy'}:{estado:siguiente?.key===k?'siguiente':'pendiente',sub:'Pendiente hoy'};
  };
  const ambiental=esAmbiental(nombre);
  const items:ModuloItem[]=[
    ...([
      {key:'planear',label:'Planeación',icono:'planeacion'},
      {key:'asistencia',label:'Asistencia',icono:'asistencia'},
      {key:'reporte',label:'Reporte del día',icono:'reporte'},
      {key:'dashboard',label:'Dashboard',icono:'dashboard'},
      {key:'informes',label:'Informes',icono:'informes'},
    ] as {key:AppView;label:string;icono:string}[]).filter(t=>ok.has(t.key)).map(t=>({...t,...estadoDe(t.key),onClick:()=>setView(t.key)})),
    {key:'insp',label:'Inspecciones',icono:'inspecciones',sub:ambiental?undefined:'Sin formatos aún',vacio:!ambiental,onClick:()=>setView('insp')},
    {key:'registros',label:'Registros',icono:'registros',sub:ambiental?undefined:'Sin formatos aún',vacio:!ambiental,onClick:()=>setView('registros')},
  ];
  return(
    <div className="space-y-6 max-w-4xl mx-auto">
      <button onClick={()=>setView('home')} className="inline-flex items-center gap-1 text-[13px] font-medium text-suave hover:text-marca"><Icono nombre="atras" className="w-4 h-4"/>Especialidades</button>
      <section className="flex items-center gap-3">
        <IconoEsp nombre={nombre} size={52}/>
        <div><p className="text-[13px] text-suave">{fechaLarga()}</p><h1 className="text-2xl font-bold tracking-tight leading-tight" style={{color:e.color}}>{nombre}</h1></div>
      </section>
      {tareas.length>0&&(
        <section className="card p-4 flex flex-wrap items-center gap-4">
          <div className="relative w-14 h-14 shrink-0" role="img" aria-label={`${hechas} de ${tareas.length} tareas de hoy`}>
            <svg viewBox="0 0 56 56" className="w-14 h-14 -rotate-90"><circle cx="28" cy="28" r="23" fill="none" stroke="#edf0f5" strokeWidth="7"/><circle cx="28" cy="28" r="23" fill="none" stroke={hechas===tareas.length?'#1d7a46':'#003b7a'} strokeWidth="7" strokeLinecap="round" strokeDasharray={`${(hechas/tareas.length)*144.5} 144.5`}/></svg>
            <span className="absolute inset-0 grid place-items-center text-sm font-extrabold">{hechas}/{tareas.length}</span>
          </div>
          <div className="min-w-0 flex-1">
            <p className="font-bold">{!st?'Revisando el día…':hechas===tareas.length?'Día completo':`${tareas.length-hechas} ${tareas.length-hechas>1?'tareas':'tarea'} por hacer hoy`}</p>
            {st&&<p className="text-[13px] text-suave">{st.actividades} {st.actividades===1?'actividad':'actividades'} · {st.personas} {st.personas===1?'persona planeada':'personas planeadas'} hoy</p>}
          </div>
          {st&&siguiente&&<button onClick={()=>setView(siguiente.key)} className="btn-sol w-full sm:w-auto !min-h-[46px]">Continuar con {siguiente.titulo.toLowerCase()}<Icono nombre="adelante" className="w-5 h-5"/></button>}
        </section>
      )}
      <GrillaModulos items={items}/>
    </div>
  );
}

function SinFormatos({tipo,esp}:{tipo:'inspección'|'registro';esp:string}){
  return(
    <div className="card p-6 text-center space-y-2 border-dashed">
      <div className="mx-auto kit-app-ic opacity-60 grayscale"><svg viewBox="0 0 64 64" aria-hidden="true" dangerouslySetInnerHTML={{__html:ICONOS_MODULO[tipo==='inspección'?'inspecciones':'registros']||''}}/></div>
      <p className="font-bold">Todavía no hay formatos de {tipo} para {esp}</p>
      <p className="text-[13px] text-suave max-w-md mx-auto">Se agregan uno a uno, como el Kit Ambiental y el Control ZODME. Envía el formato oficial (Excel o PDF) y se convierte en un módulo que funciona sin señal.</p>
    </div>
  );
}

function InspeccionesHub({setView,esp}:{setView:(v:AppView)=>void;esp:string}){
  return(
    <div className="space-y-6 max-w-4xl mx-auto">
      <KitDefs/>
      <section><h1 className="text-2xl font-bold tracking-tight">Inspecciones</h1><p className="text-[13px] text-suave">{esp||'Especialidad'} · los formatos se agregan uno a uno</p></section>
      {esAmbiental(esp)
        ?<GrillaModulos items={[{key:'kit',label:'Inspección Kit Ambiental',sub:'F-AM-517-12',icono:'kit',nuevo:true,onClick:()=>setView('kit')}]}/>
        :<SinFormatos tipo="inspección" esp={esp||'esta especialidad'}/>}
    </div>
  );
}

function RegistrosHub({setView,esp}:{setView:(v:AppView)=>void;esp:string}){
  return(
    <div className="space-y-6 max-w-4xl mx-auto">
      <section><h1 className="text-2xl font-bold tracking-tight">Registros</h1><p className="text-[13px] text-suave">{esp||'Especialidad'} · los formatos se agregan uno a uno</p></section>
      {esAmbiental(esp)
        ?<GrillaModulos items={[{key:'zodme',label:'Control ZODME',sub:'F-AM-502-12',icono:'zodme',onClick:()=>setView('zodme')},
          {key:'humectacion',label:'Humectación de vías',sub:'F-AM-509-12',icono:'humectacion',nuevo:true,onClick:()=>setView('humectacion')}]}/>
        :<SinFormatos tipo="registro" esp={esp||'esta especialidad'}/>}
    </div>
  );
}

// ── SELECTOR MÚLTIPLE DESPLEGABLE (checklist) ──────────────────────
function MultiSelectDropdown<T extends {id:string}>({label,options,selected,onChange,renderRow,placeholder='Todas'}:{
  label:string; options:T[]; selected:string[]; onChange:(v:string[])=>void;
  renderRow:(opt:T)=>ReactNode; placeholder?:string;
}){
  const[open,setOpen]=useState(false);
  const ref=useRef<HTMLDivElement>(null);
  useEffect(()=>{
    function onDoc(e:MouseEvent){ if(ref.current&&!ref.current.contains(e.target as Node)) setOpen(false); }
    document.addEventListener('mousedown',onDoc);
    return ()=>document.removeEventListener('mousedown',onDoc);
  },[]);
  function toggleOne(id:string){ onChange(selected.includes(id)?selected.filter(x=>x!==id):[...selected,id]); }
  return(
    <div className="relative" ref={ref}>
      <label className="label">{label}</label>
      <button type="button" onClick={()=>setOpen(o=>!o)} className="select w-full text-left flex items-center justify-between gap-2">
        <span className="truncate">{selected.length?`${selected.length} seleccionada(s)`:placeholder}</span>
        <span className="text-slate-400 flex-shrink-0">{open?'▲':'▼'}</span>
      </button>
      {open&&(
        <div className="absolute z-20 mt-1 w-full min-w-[260px] bg-white border border-slate-300 rounded-lg shadow-lg max-h-64 overflow-y-auto">
          <div className="flex justify-between px-3 py-2 border-b border-slate-100 sticky top-0 bg-white">
            <button type="button" className="text-xs text-blue-600 hover:underline" onClick={()=>onChange(options.map(o=>o.id))}>Todas</button>
            <button type="button" className="text-xs text-slate-500 hover:underline" onClick={()=>onChange([])}>Ninguna</button>
          </div>
          {options.length===0&&<div className="px-3 py-2 text-xs text-slate-400">Sin opciones</div>}
          {options.map(opt=>(
            <label key={opt.id} className="flex items-center gap-2 px-3 py-2 hover:bg-slate-50 cursor-pointer text-sm border-b border-slate-50 last:border-0">
              <input type="checkbox" checked={selected.includes(opt.id)} onChange={()=>toggleOne(opt.id)}/>
              <span className="flex-1 min-w-0">{renderRow(opt)}</span>
            </label>
          ))}
        </div>
      )}
    </div>
  );
}

// ── UBICACIÓN EN MAPA ───────────────────────────────────────────────
function useMapaUrl(){
  const[url,setUrl]=useState<string|null>(null);
  const[loaded,setLoaded]=useState(false);
  useEffect(()=>{
    supabase.from('configuracion_mapa').select('url').eq('id',1).maybeSingle()
      .then(({data})=>{ setUrl((data as{url:string|null}|null)?.url||null); setLoaded(true); });
  },[]);
  return{url,loaded};
}

interface MapPoint { x:number; y:number; }

function MapPinBadge({n,size=24}:{n:number;size?:number}){
  return(
    <div className="absolute -translate-x-1/2 -translate-y-1/2 rounded-full bg-[#003b7a] text-white font-bold border-2 border-white shadow flex items-center justify-center pointer-events-none"
      style={{width:size,height:size,fontSize:size*0.5}}>
      {n}
    </div>
  );
}

function MapPicker({value,onChange,readOnly=false}:{
  value:MapPoint[]; onChange:(v:MapPoint[])=>void; readOnly?:boolean;
}){
  const{url,loaded}=useMapaUrl();
  const[open,setOpen]=useState(false);
  function handleClick(e:React.MouseEvent<HTMLImageElement>){
    if(readOnly) return;
    const rect=e.currentTarget.getBoundingClientRect();
    const x=Math.max(0,Math.min(100,((e.clientX-rect.left)/rect.width)*100));
    const y=Math.max(0,Math.min(100,((e.clientY-rect.top)/rect.height)*100));
    onChange([...value,{x,y}]);
  }
  function quitarPunto(i:number){ onChange(value.filter((_,j)=>j!==i)); }
  return(
    <div>
      <div className="flex items-center gap-2">
        <button type="button" disabled={readOnly} onClick={()=>setOpen(true)}
          className={`text-xs px-3 py-1.5 rounded-lg border transition-colors ${value.length?'bg-emerald-50 border-emerald-300 text-emerald-700':'border-slate-300 text-slate-600 hover:border-[#003b7a]'}`}>
          📍 {value.length?`${value.length} ubicación(es) ✓`:'Seleccionar ubicación(es)'}
        </button>
        {value.length>0&&!readOnly&&<button type="button" onClick={()=>onChange([])} className="text-xs text-rose-500 hover:underline">Quitar todas</button>}
      </div>
      {open&&(
        <div className="fixed inset-0 bg-black/50 z-50 flex items-center justify-center p-4" onClick={()=>setOpen(false)}>
          <div className="bg-white rounded-xl p-4 max-w-3xl w-full" onClick={e=>e.stopPropagation()}>
            <div className="flex items-center justify-between mb-3">
              <h3 className="font-bold text-[#003b7a]">📍 Marcar ubicaciones en el mapa</h3>
              <button type="button" onClick={()=>setOpen(false)} className="text-slate-400 hover:text-slate-700">✕</button>
            </div>
            {!loaded&&<p className="text-sm text-slate-500 text-center py-8">Cargando mapa…</p>}
            {loaded&&!url&&<p className="text-sm text-amber-700 bg-amber-50 border border-amber-200 rounded p-3 text-center">El admin aún no ha subido el mapa del proyecto (Catálogos → Mapa del proyecto).</p>}
            {loaded&&url&&(
              <div className="relative inline-block w-full">
                {/* eslint-disable-next-line @next/next/no-img-element */}
                <img src={url} alt="Mapa del proyecto" className="w-full rounded-lg border border-slate-200 cursor-crosshair" onClick={handleClick}/>
                {value.map((p,i)=>(
                  <div key={i} className="absolute" style={{left:`${p.x}%`,top:`${p.y}%`}}>
                    <MapPinBadge n={i+1} size={26}/>
                  </div>
                ))}
              </div>
            )}
            {value.length>0&&(
              <div className="flex flex-wrap gap-2 mt-3">
                {value.map((_,i)=>(
                  <span key={i} className="text-xs bg-slate-100 rounded-full px-2 py-1 flex items-center gap-1">
                    <span className="font-bold text-[#003b7a]">{i+1}</span>
                    <button type="button" className="text-rose-500" onClick={()=>quitarPunto(i)}>✕</button>
                  </span>
                ))}
              </div>
            )}
            <p className="text-xs text-slate-400 mt-2">Cada clic agrega un punto numerado en el orden en que se ejecutó. No sirve para sitios fuera del área mostrada.</p>
            <button type="button" className="btn-primary text-sm mt-3 w-full" onClick={()=>setOpen(false)}>Listo</button>
          </div>
        </div>
      )}
    </div>
  );
}

function MapThumbnail({value,heightPx=150,id}:{value:MapPoint[]; heightPx?:number; id?:string}){
  const{url,loaded}=useMapaUrl();
  if(!loaded||!url||!value.length) return null;
  return(
    <div id={id} className="relative inline-block rounded-lg border border-slate-200 overflow-hidden bg-white" style={{height:heightPx}}>
      {/* eslint-disable-next-line @next/next/no-img-element */}
      <img src={url} alt="Ubicación" style={{height:heightPx,width:'auto',display:'block'}}/>
      {value.map((p,i)=>(
        <div key={i} className="absolute" style={{left:`${p.x}%`,top:`${p.y}%`}}><MapPinBadge n={i+1} size={Math.max(16,heightPx*0.13)}/></div>
      ))}
    </div>
  );
}

// ── PLANEACIÓN ────────────────────────────────────────────────────
function PlaneacionModule({user,catalogs,maquinaria,showToast,readOnly=false,espInicial='',consolidado=false}:{
  user:Profile; catalogs:Catalogs|null; maquinaria:Maq[];
  showToast:(k:'ok'|'err'|'info',m:string)=>void;
  readOnly?:boolean; espInicial?:string; consolidado?:boolean;
}){
  const[fecha,setFecha]=useState(today());
  const[actividades,setActividades]=useState<ActForm[]>([emptyAct(espInicial)]);
  const[blocked,setBlocked]=useState<{documento_personal:string;usuario_nombre:string}[]>([]);
  const[estado,setEstado]=useState<'nuevo'|'borrador'|'enviado'>('nuevo');
  const[saving,setSaving]=useState(false);
  const[progId,setProgId]=useState<string|null>(null);
  const[loadedUpdatedAt,setLoadedUpdatedAt]=useState<string|null>(null);
  const[diarioLoading,setDiarioLoading]=useState(false);

  // Export por rango
  const[showRange,setShowRange]=useState(false);
  const[rangeIni,setRangeIni]=useState(today());
  const[rangeFin,setRangeFin]=useState(today());
  const[rangeEsps,setRangeEsps]=useState<string[]>(()=>espInicial?filtroEspInicial(catalogs,espInicial):[]);
  const[rangeLoading,setRangeLoading]=useState(false);
  const espListRange=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades):[], [catalogs]);
  const{url:mapaUrl}=useMapaUrl();

  // Personas que figuran como líder Y como personal a la vez (ej. Profesional SIG,
  // única persona en su área): a ellas sí se les permite repetirse en varias
  // actividades del mismo día, porque no hay nadie más que las reemplace.
  const documentosLiderYPersonal=useMemo(()=>{
    if(!catalogs) return new Set<string>();
    const docsLideres=new Set(catalogs.lideres.map(l=>l.documento));
    return new Set(catalogs.personal.filter(p=>docsLideres.has(p.documento)).map(p=>p.documento));
  },[catalogs]);

  async function fetchRangeData(){
    setRangeLoading(true);
    try{
      // programaciones no tiene especialidad: el filtro se aplica a las actividades (antes fallaba siempre).
      const{data:progs}=await supabase.from('programaciones').select('*').gte('fecha',rangeIni).lte('fecha',rangeFin);
      if(!progs?.length){showToast('info','Sin planeaciones en ese rango');return null;}
      const progIds=(progs as Record<string,unknown>[]).map(p=>p.id as string);
      const idsFiltro=idsMismaEspecialidad(catalogs,rangeEsps);
      let qA=supabase.from('actividades_programadas').select('*').in('programacion_id',progIds);
      if(idsFiltro.length) qA=qA.in('especialidad_id',idsFiltro);
      const{data:acts}=await qA;
      if(!acts?.length){showToast('info','Sin actividades en ese rango');return null;}
      const actIds=(acts as Record<string,unknown>[]).map(a=>a.id as string);
      const{data:paRaw}=await supabase.from('personal_asignado').select('*').in('actividad_programada_id',actIds);
      const persIds=[...new Set((paRaw||[]).map((p:Record<string,unknown>)=>p.personal_id as string))];
      let persMap:Record<string,{nombre:string;cargo_es:string}>={};
      if(persIds.length){
        const{data:pData}=await supabase.from('personal').select('id,nombre,cargo_es').in('id',persIds);
        (pData||[]).forEach((p:Record<string,unknown>)=>{persMap[p.id as string]={nombre:p.nombre as string,cargo_es:p.cargo_es as string};});
      }
      const pa=(paRaw||[]).map((p:Record<string,unknown>)=>({...p,personal:persMap[p.personal_id as string]||{nombre:p.documento_personal as string,cargo_es:''}}));
      return{progs:progs as Record<string,unknown>[],acts:acts as Record<string,unknown>[],pa:pa as Record<string,unknown>[]};
    } catch(e:unknown){showToast('err',(e as Error)?.message||'Error cargando datos');return null;}
    finally{setRangeLoading(false);}
  }

  async function exportRangePDF(){
    const esCliente=user.rol==='cliente';
    const d=await fetchRangeData(); if(!d||!catalogs) return;
    const conMapaRange=d.acts.filter(a=>((a.map_points as MapPoint[])||[]).length>0);
    const imagenesMapasRange:Record<string,string|null>={};
    if(conMapaRange.length){
      showToast('info','Generando mapas para el PDF…');
      await Promise.all(conMapaRange.map(async a=>{ imagenesMapasRange[a.id as string]=await generarMapaPng(mapaUrl,(a.map_points as MapPoint[])||[],100); }));
    }
    const css=`
      *{box-sizing:border-box;margin:0;padding:0}
      body{font-family:Arial,sans-serif;font-size:11px;color:#1e293b;padding:20px}
      .hdr{border-bottom:3px solid #003b7a;padding-bottom:12px;margin-bottom:16px}
      .hdr h1{font-size:18px;color:#003b7a;font-weight:900}
      .hdr-meta{font-size:10px;color:#64748b;margin-top:4px}
      .hdr-meta strong{color:#1e293b}
      .fecha-bloque{margin-bottom:20px}
      .fecha-titulo{background:#f1f5f9;border-left:4px solid #003b7a;padding:6px 12px;font-weight:800;font-size:12px;color:#003b7a;margin-bottom:10px}
      .act-card{border:1px solid #e2e8f0;border-radius:8px;margin-bottom:12px;overflow:hidden;page-break-inside:avoid}
      .act-header{background:#003b7a;color:white;padding:7px 14px;font-size:11px;font-weight:700;display:flex;align-items:center;gap:8px}
      .act-header .act-num{font-size:10px;opacity:0.8;font-weight:400}
      .act-body{padding:12px 14px}
      .meta-grid{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px;margin-bottom:12px}
      .meta-item label{font-size:9px;color:#94a3b8;text-transform:uppercase;letter-spacing:0.5px;display:block;margin-bottom:2px}
      .meta-item span{font-size:11px;font-weight:700;color:#1e293b}
      .meta-item.wide{grid-column:span 2}
      .maq-row{background:#fef9c3;border:1px solid #fde68a;border-radius:6px;padding:6px 10px;font-size:10px;margin-bottom:10px}
      .maq-row label{color:#92400e;font-weight:700;margin-right:6px}
      .personal-titulo{font-size:9px;color:#64748b;text-transform:uppercase;letter-spacing:0.5px;font-weight:700;margin-bottom:4px}
      .personal-table{width:100%;border-collapse:collapse;font-size:10px}
      .personal-table th{background:#f8fafc;text-align:left;padding:4px 8px;font-size:9px;color:#94a3b8;text-transform:uppercase;letter-spacing:0.3px;border-bottom:1px solid #e2e8f0}
      .personal-table td{padding:4px 8px;border-bottom:1px solid #f8fafc}
      .personal-table tr:last-child td{border-bottom:none}
      .num-cell{color:#94a3b8;font-size:9px}
      .ftr{text-align:center;font-size:9px;color:#94a3b8;margin-top:24px;border-top:1px solid #e2e8f0;padding-top:8px}
    `;
    const byDate:Record<string,Record<string,unknown>[]>={};
    d.acts.forEach(a=>{
      const prog=d.progs.find(p=>p.id===a.programacion_id as string);
      const f2=prog?.fecha as string||'';
      if(!byDate[f2]) byDate[f2]=[];
      byDate[f2].push(a);
    });
    const bloquesHTML=Object.entries(byDate).sort(([a],[b])=>a.localeCompare(b)).map(([fch,acts])=>{
      const tarjetas=acts.map((act,idx)=>{
        const actRow=catalogs.especialidades_actividades.find(e=>e.id===act.actividad_id as string);
        const areaRow=catalogs.areas.find(ar=>ar.id===act.area_id as string);
        const liderRow=catalogs.lideres.find(l=>l.id===act.lider_id as string);
        const areasAdic=((act.areas_adicionales as string[])||[]).map(id=>catalogs.areas.find(ar=>ar.id===id)?.area_es||id);
        const areasAdicStr=areasAdic.length?` + ${areasAdic.join(', ')}`: '';
        const maqList=((act.maquinaria_ids as string[])||[]).map(id=>{const mq=maquinaria.find(x=>x.id===id);return mq?(mq.nombre||`${mq.item_id} (${mq.tipo})`):id;});
        const maqHTML=maqList.length?`<div class="maq-row"><label>🚜 Maquinaria:</label>${maqList.join(' · ')}</div>`:'';
        const mapaImgRange=imagenesMapasRange[act.id as string];
        const mapaHTML=mapaImgRange?`<div style="margin-bottom:10px"><img src="${mapaImgRange}" style="height:100px;border:1px solid #e2e8f0;border-radius:6px"/></div>`:'';
        const persAct=d.pa.filter(p=>p.actividad_programada_id===act.id as string);
        // Cliente: sin nombres ni documento de personal de campo, solo cargo + cantidad.
        let personalHTML='<div style="font-size:10px;color:#94a3b8;font-style:italic">Sin personal asignado</div>';
        if(persAct.length&&esCliente){
          const porCargo:Record<string,number>={};
          persAct.forEach(p=>{
            const cargo=(p.personal as Record<string,unknown>)?.cargo_es as string||'Sin cargo';
            porCargo[cargo]=(porCargo[cargo]||0)+1;
          });
          const filasCargo=Object.entries(porCargo).map(([cargo,n])=>`<tr><td>${cargo}</td><td>${n}</td></tr>`).join('');
          personalHTML=`
              <div class="personal-titulo">👥 Personal asignado</div>
              <table class="personal-table">
                <thead><tr><th>Cargo</th><th>Cantidad</th></tr></thead>
                <tbody>${filasCargo}</tbody>
              </table>`;
        } else if(persAct.length){
          const personalFilas=persAct.map((p,i)=>{
            const ps=p.personal as Record<string,unknown>;
            return `<tr><td class="num-cell">${i+1}</td><td><strong>${ps?.nombre as string||'—'}</strong></td><td>${p.documento_personal as string||'—'}</td><td>${ps?.cargo_es as string||'—'}</td></tr>`;
          }).join('');
          personalHTML=`
              <div class="personal-titulo">👥 Personal asignado</div>
              <table class="personal-table">
                <thead><tr><th>N</th><th>Nombre</th><th>Documento</th><th>Cargo</th></tr></thead>
                <tbody>${personalFilas}</tbody>
              </table>`;
        }
        return `
          <div class="act-card">
            <div class="act-header">
              <span>${actRow?.actividad_es||'Actividad'}</span>
              <span class="act-num">Actividad ${idx+1}</span>
            </div>
            <div class="act-body">
              <div class="meta-grid">
                <div class="meta-item"><label>Especialidad</label><span>${actRow?.especialidad_es||'—'}</span></div>
                <div class="meta-item"><label>Área principal</label><span>${areaRow?.area_es||'—'}${areasAdicStr}</span></div>
                <div class="meta-item"><label>Líder</label><span>${liderRow?.nombre||'—'}</span></div>
                ${act.rendimiento_esperado?`<div class="meta-item"><label>Rendimiento esperado</label><span>${act.rendimiento_esperado as string}</span></div>`:''}
                ${act.observacion_es?`<div class="meta-item wide"><label>Observación</label><span style="font-weight:400">${act.observacion_es as string}</span></div>`:''}
              </div>
              ${maqHTML}
              ${mapaHTML}
              ${personalHTML}
            </div>
          </div>`;
      }).join('');
      return `<div class="fecha-bloque"><div class="fecha-titulo">📅 ${fch}</div>${tarjetas}</div>`;
    }).join('');
    const totalPersonal=new Set(d.pa.map(p=>p.documento_personal as string)).size;
    const html=`<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"><title>Planeación PDS 360</title><style>${css}</style></head><body>
      <div class="hdr">
        <h1>Powerchina · PDS 360 — Planeación</h1>
        <div class="hdr-meta">Período: <strong>${rangeIni}</strong> al <strong>${rangeFin}</strong> &nbsp;·&nbsp; Actividades: <strong>${d.acts.length}</strong> &nbsp;·&nbsp; Personal único: <strong>${totalPersonal}</strong></div>
      </div>
      ${bloquesHTML}
      <div class="ftr">Powerchina PDS 360 · Generado: ${new Date().toLocaleString('es-CO')}</div>
    </body></html>`;
    const win=window.open('','_blank');
    if(win){win.document.write(html);win.document.close();setTimeout(()=>win.print(),600);}
  }

  const loadFecha=useCallback(async()=>{
    if(!fecha||readOnly) return; // cliente: no tiene planeación propia, no hace falta cargarla
    const{data:bl}=await supabase.from('personal_asignado')
      .select('documento_personal,usuario_id')
      .eq('fecha',fecha).neq('usuario_id',user.id);
    const docsBlocked=[...new Set((bl||[]).map((b:Record<string,unknown>)=>b.documento_personal as string))];
    let blockedNames:Record<string,string>={};
    if(docsBlocked.length){
      const{data:persB}=await supabase.from('personal').select('documento,nombre').in('documento',docsBlocked);
      (persB||[]).forEach((p:Record<string,unknown>)=>{blockedNames[p.documento as string]=p.nombre as string;});
    }
    setBlocked((bl||[]).map((b:Record<string,unknown>)=>({
      documento_personal:b.documento_personal as string,
      usuario_nombre:blockedNames[b.documento_personal as string]||b.documento_personal as string,
    })));
    const{data:prog}=await supabase.from('programaciones').select('*').eq('fecha',fecha).eq('usuario_id',user.id).maybeSingle();
    if(prog){
      setEstado(prog.estado as 'nuevo'|'borrador'|'enviado');
      setProgId(prog.id as string);
      setLoadedUpdatedAt(prog.updated_at as string||null);
      // noCacheTs(): esta misma consulta se repite justo después de "Guardar borrador" — ver
      // comentario en la función noCacheTs().
      const{data:acts}=await supabase.from('actividades_programadas').select('*').eq('programacion_id',prog.id).lte('created_at',noCacheTs());
      if(acts?.length){
        const{data:pa}=await supabase.from('personal_asignado').select('*').eq('programacion_id',prog.id).lte('created_at',noCacheTs());
        setActividades((acts||[]).map((a:Record<string,unknown>)=>({
          uid:gid(), especialidad_id:(a.especialidad_id as string)||'', actividad_id:(a.actividad_id as string)||'',
          area_id:(a.area_id as string)||'', areas_adicionales:(a.areas_adicionales as string[])||[],
          lider_id:(a.lider_id as string)||'', maquinaria_ids:(a.maquinaria_ids as string[])||[],
          rendimiento_esperado:(a.rendimiento_esperado as string)||'', observacion_es:(a.observacion_es as string)||'',
          observacion_en:(a.observacion_en as string)||'',
          map_points:(a.map_points as MapPoint[])||[],
          personal:(pa||[])
            .filter((p:Record<string,unknown>)=>p.actividad_programada_id===a.id)
            .map((p:Record<string,unknown>)=>({personal_id:p.personal_id as string,documento_personal:p.documento_personal as string})),
        })));
        return;
      }
    }
    setEstado('nuevo'); setProgId(null); setActividades([emptyAct(espInicial)]); setLoadedUpdatedAt(null);
  },[fecha,user.id,readOnly]);

  useEffect(()=>{loadFecha();},[loadFecha]);

  const blockedMap=useMemo(()=>{
    const m:Record<string,string>={};
    blocked.forEach(b=>{m[b.documento_personal]=b.usuario_nombre;});
    return m;
  },[blocked]);

  const isRO=estado==='enviado'||readOnly;

  async function save(est:'borrador'|'enviado'){
    for(let i=0;i<actividades.length;i++){
      const a=actividades[i];
      if(!a.especialidad_id||!a.actividad_id||!a.area_id||!a.lider_id){ showToast('err',`Actividad ${i+1}: completa todos los campos`); return; }
      if(!a.personal.length){ showToast('err',`Actividad ${i+1}: agrega al menos una persona`); return; }
    }
    const docCount=new Map<string,number>();
    actividades.forEach(a=>a.personal.forEach(p=>docCount.set(p.documento_personal,(docCount.get(p.documento_personal)||0)+1)));
    const docsDup=[...docCount.entries()].filter(([doc,n])=>n>1&&!documentosLiderYPersonal.has(doc)).map(([doc])=>doc);
    if(docsDup.length){
      const nombres=docsDup.map(doc=>catalogs?.personal.find(p=>p.documento===doc)?.nombre||doc).join(', ');
      showToast('err',`${nombres} está asignado en más de una actividad del mismo día. Quítalo de una de las dos.`);
      return;
    }
    if(est==='enviado'&&!window.confirm('¿Enviar planeación?')) return;
    setSaving(true);
    try{
      if(progId){
        // Si alguien más (misma cuenta en otra pestaña/tablet) guardó esta planeación
        // después de que la cargamos, no seguimos: evita que este guardado borre lo suyo.
        const{data:current}=await supabase.from('programaciones').select('updated_at').eq('id',progId).single();
        if(current&&loadedUpdatedAt&&current.updated_at!==loadedUpdatedAt){
          showToast('err','Otra persona guardó cambios en esta planeación después de que la cargaste. Recarga la fecha para ver lo último y vuelve a intentar.');
          setSaving(false);
          return;
        }
      }
      const{data:prog,error:pe}=await supabase.from('programaciones').upsert(
        {id:progId||undefined,fecha,usuario_id:user.id,usuario_nombre:user.nombre,estado:progId?estado:'borrador',updated_at:new Date().toISOString()},
        {onConflict:'fecha,usuario_id'}
      ).select().single();
      if(pe||!prog) throw new Error(pe?.message||'Error');
      // Guardamos las actividades nuevas ANTES de borrar las anteriores: si algo falla a mitad
      // de camino (ej. personal duplicado entre actividades), lo ya guardado no se pierde.
      // noCacheTs(): sin esto, un guardado repetido el mismo día puede leer [] cacheado aquí y
      // dejar huérfanas las actividades viejas que este guardado debería reemplazar.
      const{data:oldActs}=await supabase.from('actividades_programadas').select('id').eq('programacion_id',prog.id).lte('created_at',noCacheTs());
      const oldActIds=(oldActs||[]).map(a=>a.id as string);
      for(const act of actividades){
        const{data:aR,error:ae}=await supabase.from('actividades_programadas').insert({
          programacion_id:prog.id, fecha, usuario_id:user.id,
          especialidad_id:act.especialidad_id, actividad_id:act.actividad_id,
          area_id:act.area_id, areas_adicionales:act.areas_adicionales,
          lider_id:act.lider_id, maquinaria_ids:act.maquinaria_ids,
          rendimiento_esperado:act.rendimiento_esperado, observacion_es:act.observacion_es, observacion_en:act.observacion_en,
          map_points:act.map_points||[],
        }).select().single();
        if(ae||!aR) throw new Error(ae?.message||'Error en actividad');
        if(act.personal.length){
          const{error:paE}=await supabase.from('personal_asignado').insert(
            act.personal.map(p=>({
              programacion_id:prog.id, actividad_programada_id:aR.id,
              fecha, usuario_id:user.id, personal_id:p.personal_id, documento_personal:p.documento_personal,
            }))
          );
          if(paE?.code==='23505'){
            // Identificar quién está duplicado
            const docs=act.personal.map(p=>p.documento_personal);
            const{data:dup}=await supabase.from('personal_asignado')
              .select('documento_personal,personal!inner(nombre)').eq('fecha',fecha).in('documento_personal',docs);
            const nombres=(dup||[]).map((d:Record<string,unknown>)=>{
              const p=d.personal as Record<string,unknown>;
              return p?.nombre as string||d.documento_personal as string;
            }).join(', ');
            throw new Error(`Personal duplicado: ${nombres} ya está asignado hoy por otro técnico.`);
          }
          if(paE) throw new Error(paE.message);
        }
      }
      // Todo lo nuevo quedó guardado — recién ahora borramos lo anterior y confirmamos el estado.
      if(oldActIds.length) await supabase.from('actividades_programadas').delete().in('id',oldActIds);
      await supabase.from('programaciones').update({estado:est,updated_at:new Date().toISOString()}).eq('id',prog.id);
      setProgId(prog.id as string); setEstado(est);
      showToast('ok',est==='enviado'?'Planeación enviada ✓':'Borrador guardado ✓');
      await loadFecha();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setSaving(false); }
  }

  // Reporte personal diario (bilingüe ES/中文), consolidado de TODO el equipo para la fecha
  // seleccionada — no solo lo que el usuario actual tiene cargado en pantalla. Sigue el mismo
  // esquema del archivo Notas/Reporte personal diario.xlsx (ver buildReporteDiarioSheet arriba).
  async function exportarExcel(){
    if(!catalogs) return;
    setDiarioLoading(true);
    try{
      const{data:progs}=await supabase.from('programaciones').select('id').eq('fecha',fecha);
      if(!progs?.length){ showToast('info','Sin planeaciones para esta fecha'); return; }
      const progIds=(progs as{id:string}[]).map(p=>p.id);
      const idsFiltro=espInicial?idsMismaEspecialidad(catalogs,[espInicial]):[];
      let qA=supabase.from('actividades_programadas').select('*').in('programacion_id',progIds);
      if(idsFiltro.length) qA=qA.in('especialidad_id',idsFiltro);
      const{data:actsRaw}=await qA;
      if(!actsRaw?.length){ showToast('info','Sin actividades para esta fecha'); return; }
      const acts=actsRaw as Record<string,unknown>[];
      const actProgIds=acts.map(a=>a.id as string);
      const{data:paRaw}=await supabase.from('personal_asignado').select('*').in('actividad_programada_id',actProgIds);
      const pa=(paRaw||[]) as Record<string,unknown>[];
      const persIds=[...new Set(pa.map(p=>p.personal_id as string))];
      let persMap:Record<string,{nombre:string;cargo_es:string}>={};
      if(persIds.length){
        const{data:pData}=await supabase.from('personal').select('id,nombre,cargo_es').in('id',persIds);
        (pData||[]).forEach((p:Record<string,unknown>)=>{persMap[p.id as string]={nombre:p.nombre as string,cargo_es:p.cargo_es as string};});
      }

      const wb=new ExcelJS.Workbook();
      buildReporteDiarioSheet(wb,'Reporte',acts,pa,persMap,catalogs);
      await descargarWorkbook(wb,`Reporte_personal_diario_${fecha}.xlsx`);
      showToast('ok','Excel descargado');
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error generando el reporte'); }
    finally{ setDiarioLoading(false); }
  }

  // Mismo reporte bilingüe ES/中文, pero para el rango de fechas elegido en "Exportar por
  // rango": una hoja por fecha (con datos) dentro del mismo libro, en vez de una fila plana
  // por actividad — para que se pueda revisar/imprimir día por día igual que el reporte diario.
  async function exportRangeReporteDiario(){
    if(!catalogs) return;
    setRangeLoading(true);
    try{
      const{data:progsRaw}=await supabase.from('programaciones').select('*').gte('fecha',rangeIni).lte('fecha',rangeFin);
      if(!progsRaw?.length){ showToast('info','Sin planeaciones en ese rango'); return; }
      const progs=progsRaw as Record<string,unknown>[];
      const progIds=progs.map(p=>p.id as string);
      const idsFiltro=idsMismaEspecialidad(catalogs,rangeEsps);
      let qA=supabase.from('actividades_programadas').select('*').in('programacion_id',progIds);
      if(idsFiltro.length) qA=qA.in('especialidad_id',idsFiltro);
      const{data:actsRaw}=await qA;
      if(!actsRaw?.length){ showToast('info','Sin actividades en ese rango'); return; }
      const acts=actsRaw as Record<string,unknown>[];
      const actIds=acts.map(a=>a.id as string);
      const{data:paRaw}=await supabase.from('personal_asignado').select('*').in('actividad_programada_id',actIds);
      const pa=(paRaw||[]) as Record<string,unknown>[];
      const persIds=[...new Set(pa.map(p=>p.personal_id as string))];
      let persMap:Record<string,{nombre:string;cargo_es:string}>={};
      if(persIds.length){
        const{data:pData}=await supabase.from('personal').select('id,nombre,cargo_es').in('id',persIds);
        (pData||[]).forEach((p:Record<string,unknown>)=>{persMap[p.id as string]={nombre:p.nombre as string,cargo_es:p.cargo_es as string};});
      }

      const progIdsPorFecha=new Map<string,string[]>();
      progs.forEach(p=>{
        const f=p.fecha as string;
        const arr=progIdsPorFecha.get(f)||[];
        arr.push(p.id as string);
        progIdsPorFecha.set(f,arr);
      });

      const wb=new ExcelJS.Workbook();
      let hojasGeneradas=0;
      [...progIdsPorFecha.keys()].sort().forEach(f=>{
        const idsDia=new Set(progIdsPorFecha.get(f));
        const actsDia=acts.filter(a=>idsDia.has(a.programacion_id as string));
        if(!actsDia.length) return;
        const actIdsDia=new Set(actsDia.map(a=>a.id as string));
        const paDia=pa.filter(p=>actIdsDia.has(p.actividad_programada_id as string));
        buildReporteDiarioSheet(wb,f.slice(0,31),actsDia,paDia,persMap,catalogs);
        hojasGeneradas++;
      });
      if(!hojasGeneradas){ showToast('info','Sin actividades en ese rango'); return; }

      await descargarWorkbook(wb,`Reporte_personal_diario_${rangeIni}_${rangeFin}.xlsx`);
      showToast('ok','Excel descargado');
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error generando el reporte'); }
    finally{ setRangeLoading(false); }
  }

  async function imprimirPlan(){
    if(!catalogs) return;
    const imagenesMapas:Record<string,string|null>={};
    const conMapa=actividades.filter(a=>a.map_points?.length);
    if(conMapa.length){
      showToast('info','Generando mapas para el PDF…');
      await Promise.all(conMapa.map(async a=>{ imagenesMapas[a.uid]=await generarMapaPng(mapaUrl,a.map_points||[],110); }));
    }
    const lineas=actividades.map((a,idx)=>{
      const espRow=catalogs.especialidades_actividades.find(e=>e.id===a.especialidad_id);
      const actRow=catalogs.especialidades_actividades.find(e=>e.id===a.actividad_id);
      const areaRow=catalogs.areas.find(ar=>ar.id===a.area_id);
      const liderRow=catalogs.lideres.find(l=>l.id===a.lider_id);
      const areasAd=(a.areas_adicionales||[]).map(id=>catalogs.areas.find(ar=>ar.id===id)?.area_es||id).join(", ");
      const maqNombres=(a.maquinaria_ids||[]).map(id=>{const mq=maquinaria.find(x=>x.id===id);return mq?(mq.nombre||`${mq.item_id} (${mq.tipo})`):id;}).join(", ");
      const persRows=a.personal.map((ps,pi)=>{
        const p=catalogs.personal.find(x=>x.id===ps.personal_id);
        return "<tr><td>"+(pi+1)+"</td><td>"+(p?.nombre||ps.documento_personal)+"</td><td>"+(p?.documento||ps.documento_personal)+"</td><td>"+(p?.cargo_es||"")+"</td></tr>";
      }).join("");
      const mapaImg=imagenesMapas[a.uid];
      const mapaHTML=mapaImg?"<div class=field><label>Ubicación</label><img src='"+mapaImg+"' style='height:110px;border:1px solid #e2e8f0;border-radius:6px;margin-top:2px'/></div>":"";
      return "<div class=act><div class=act-h>Actividad "+(idx+1)+" — "+(actRow?.actividad_es||a.actividad_id)+"</div><div class=act-b><div class=grid><div class=field><label>Especialidad</label><span>"+(espRow?.especialidad_es||"—")+"</span></div><div class=field><label>Area</label><span>"+(areaRow?.area_es||"—")+"</span></div><div class=field><label>Lider</label><span>"+(liderRow?.nombre||"—")+" · "+(liderRow?.cargo_es||"")+"</span></div>"+(areasAd?"<div class=field><label>Areas adicionales</label><span>"+areasAd+"</span></div>":"")+(maqNombres?"<div class=field><label>Maquinaria</label><span>"+maqNombres+"</span></div>":"")+mapaHTML+"</div>"+(a.personal.length?"<table class=pt><thead><tr><th>N</th><th>Nombre</th><th>Documento</th><th>Cargo</th></tr></thead><tbody>"+persRows+"</tbody></table>":"<p style=color:#94a3b8>Sin personal asignado</p>")+"</div></div>";
    }).join("");
    const css="body{font-family:Arial,sans-serif;font-size:11px;color:#111;margin:20px}.hdr{display:flex;align-items:center;gap:12px;border-bottom:2px solid #003b7a;padding-bottom:10px;margin-bottom:16px}.hdr h1{font-size:16px;color:#003b7a;margin:0}.hdr p{margin:2px 0;font-size:10px;color:#555}.act{border:1px solid #cbd5e1;border-radius:6px;margin-bottom:12px;page-break-inside:avoid;overflow:hidden}.act-h{background:#003b7a;color:white;padding:6px 10px;font-weight:bold;font-size:11px}.act-b{padding:8px 10px}.grid{display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px;margin-bottom:8px}.field label{font-size:9px;color:#666;display:block;margin-bottom:1px}.field span{font-weight:bold}.pt{width:100%;border-collapse:collapse;font-size:10px;margin-top:6px}.pt th{background:#e2e8f0;text-align:left;padding:3px 6px;font-size:9px}.pt td{padding:3px 6px;border-bottom:1px solid #f1f5f9}.ftr{text-align:center;font-size:9px;color:#94a3b8;margin-top:20px;border-top:1px solid #e2e8f0;padding-top:8px}";
    const html="<!DOCTYPE html><html lang=es><head><meta charset=UTF-8><title>Planeacion "+fecha+"</title><style>"+css+"</style></head><body><div class=hdr><div><h1>Powerchina PDS 360 Planeacion</h1><p>Fecha: <strong>"+fecha+"</strong> Estado: <strong>"+estado.toUpperCase()+"</strong> Actividades: <strong>"+actividades.length+"</strong> Personal total: <strong>"+actividades.reduce((s,a)=>s+a.personal.length,0)+"</strong></p></div></div>"+lineas+"<div class=ftr>Powerchina PDS 360 Generado: "+new Date().toLocaleString("es-CO")+"</div></body></html>";
    const win=window.open("","_blank");
    if(win){win.document.write(html);win.document.close();setTimeout(()=>win.print(),500);}
  }

  return(
    <div className="space-y-4">
      {readOnly&&(
        <div className="bg-blue-50 border border-blue-200 rounded-xl px-4 py-3 flex items-center gap-3">
          <span className="text-blue-500 text-lg">👁️</span>
          <div>
            <div className="font-semibold text-sm text-blue-800">Vista de solo lectura / Read-only view</div>
            <div className="text-xs text-blue-600">Puedes consultar la planeación pero no puedes editarla · You can view the planning but not edit it</div>
          </div>
        </div>
      )}
      {!readOnly&&(
        <div className="card p-4 flex flex-col sm:flex-row gap-3 items-end justify-between flex-wrap">
          <div className="flex-1 min-w-[160px]"><label className="label">Fecha</label><input type="date" className="input" value={fecha} onChange={e=>{const v=e.target.value;setFecha(v);if(consolidado||espInicial){setRangeIni(v);setRangeFin(v);}}}/></div>
          <div className="flex items-center gap-3 flex-wrap">
            {!consolidado&&estado==='nuevo'&&<span className="badge bg-slate-200 text-slate-700">Nuevo</span>}
            {!consolidado&&estado==='borrador'&&<span className="badge-borrador">Borrador</span>}
            {!consolidado&&estado==='enviado'&&<span className="badge-enviado">Enviado</span>}
            <button className="btn-secondary text-xs" disabled={diarioLoading} onClick={exportarExcel}>{diarioLoading?'Cargando…':'📥 Excel día'}</button>
            {/* En Dirección el PDF del día incluye las planeaciones de todas las personas. */}
            <button className="btn-secondary text-xs" onClick={(consolidado||espInicial)?exportRangePDF:imprimirPlan}>🖨️ PDF día</button>
            <button className="btn-secondary text-xs" onClick={()=>setShowRange(v=>!v)}>📅 Exportar por rango</button>
          </div>
        </div>
      )}

      {(showRange||readOnly)&&(
        <div className="card p-4 space-y-3 border-2 border-blue-200 bg-blue-50">
          <h4 className="font-bold text-[#003b7a] text-sm">📅 Exportar planeación por rango</h4>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 items-end">
            <div><label className="label">Desde</label><input type="date" className="input" value={rangeIni} onChange={e=>setRangeIni(e.target.value)}/></div>
            <div><label className="label">Hasta</label><input type="date" className="input" value={rangeFin} onChange={e=>setRangeFin(e.target.value)}/></div>
          </div>
          <div>
            <label className="label">Especialidades (vacío = todas)</label>
            <div className="flex flex-wrap gap-2">
              {espListRange.map(e=>(
                <button key={e.id} disabled={!!espInicial} onClick={()=>setRangeEsps(prev=>prev.includes(e.id)?prev.filter(x=>x!==e.id):[...prev,e.id])}
                  className={`text-xs px-2 py-1 rounded border transition-colors ${rangeEsps.includes(e.id)?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-600 hover:border-[#003b7a]'}`}>
                  {e.especialidad_es}
                </button>
              ))}
              {rangeEsps.length>0&&!espInicial&&<button className="text-xs text-slate-500 underline" onClick={()=>setRangeEsps([])}>Limpiar</button>}
            </div>
          </div>
          <div className="flex gap-2 flex-wrap">
            <button className="btn-primary text-xs" disabled={rangeLoading} onClick={exportRangeReporteDiario}>{rangeLoading?'Cargando…':'📥 Reporte diario ES/中文 por rango'}</button>
            <button className="btn-secondary text-xs" disabled={rangeLoading} onClick={exportRangePDF}>{rangeLoading?'Cargando…':'🖨️ PDF por rango'}</button>
          </div>
        </div>
      )}

      <PlaneacionesDelDia fecha={fecha} espId={espInicial} user={user} catalogs={catalogs} todos={consolidado||readOnly}/>

      {!readOnly&&!consolidado&&<h3 className="text-xs font-bold uppercase tracking-wide text-suave pt-1">Mi planeación</h3>}
      {!readOnly&&!consolidado&&actividades.map((a,idx)=>(
        <ActCard key={a.uid} index={idx} act={a} catalogs={catalogs} maquinaria={maquinaria}
          blockedMap={blockedMap} readOnly={isRO} documentosLiderYPersonal={documentosLiderYPersonal} espFija={!!espInicial}
          otherUsedPersonalIds={actividades.filter(x=>x.uid!==a.uid).flatMap(x=>x.personal.map(p=>p.personal_id))}
          onChange={p=>setActividades(arr=>arr.map(x=>x.uid===a.uid?{...x,...p}:x))}
          onRemove={()=>setActividades(arr=>arr.length<=1?arr:arr.filter(x=>x.uid!==a.uid))}/>
      ))}

      {!readOnly&&!consolidado&&(
        <div className="flex flex-wrap gap-2">
          {!isRO&&<button className="btn-secondary" onClick={()=>setActividades(a=>[...a,emptyAct(espInicial)])}>+ Actividad</button>}
          {!isRO&&<><button className="btn-primary" disabled={saving} onClick={()=>save('borrador')}>{saving?'Guardando…':'Guardar borrador'}</button><button className="btn-success" disabled={saving} onClick={()=>save('enviado')}>{saving?'Enviando…':'Enviar planeación'}</button></>}
          {isRO&&<button className="btn-secondary" disabled={saving} onClick={async()=>{if(!window.confirm('¿Reabrir como borrador?'))return;setSaving(true);await supabase.from('programaciones').update({estado:'borrador'}).eq('id',progId!);setEstado('borrador');setSaving(false);}}>Reabrir</button>}
        </div>
      )}
    </div>
  );
}

// ── ActCard CON PANEL RESUMEN ─────────────────────────────────────
// ── PLANEACIONES DE OTRAS PERSONAS EN LA FECHA ────────────────────
// La pantalla de Planear edita la planeación propia; aquí se ven, en solo lectura, las que hicieron
// otras personas ese día en la especialidad elegida (o en todas, desde Dirección).
function PlaneacionesDelDia({fecha,espId,user,catalogs,todos=false}:{fecha:string;espId:string;user:Profile;catalogs:Catalogs|null;todos?:boolean}){
  interface ActOtra{ id:string; actividad:string; area:string; lider:string; personas:{nombre:string;cargo:string;doc:string}[] }
  interface PlanOtro{ id:string; autor:string; estado:string; especialidad:string; actividades:ActOtra[] }
  const[planes,setPlanes]=useState<PlanOtro[]|null>(null);
  const[abierto,setAbierto]=useState<string|null>(null);
  useEffect(()=>{
    if(!catalogs||!fecha) return;
    let vivo=true;
    (async()=>{
      const filas=catalogs.especialidades_actividades;
      let ids:string[]|null=null;
      if(espId&&espId!==TODAS){
        const k=normKey(filas.find(e=>e.id===espId)?.especialidad_es||'');
        ids=filas.filter(e=>normKey(e.especialidad_es||'')===k).map(e=>e.id);
      }
      let q=supabase.from('actividades_programadas').select('*').eq('fecha',fecha).lte('created_at',noCacheTs());
      if(!todos) q=q.neq('usuario_id',user.id);
      if(ids?.length) q=q.in('especialidad_id',ids);
      const{data:acts}=await q;
      const actsArr=(acts||[]) as Record<string,unknown>[];
      if(!actsArr.length){ if(vivo) setPlanes([]); return; }
      const progIds=[...new Set(actsArr.map(a=>a.programacion_id as string))];
      const actIds=actsArr.map(a=>a.id as string);
      const[{data:progs},{data:pa}]=await Promise.all([
        supabase.from('programaciones').select('id,usuario_nombre,estado').in('id',progIds),
        supabase.from('personal_asignado').select('actividad_programada_id,documento_personal').in('actividad_programada_id',actIds).lte('created_at',noCacheTs()),
      ]);
      const persona=(doc:string)=>{ const p=catalogs.personal.find(x=>x.documento===doc)||catalogs.lideres.find(x=>x.documento===doc); return {nombre:p?.nombre||doc,cargo:p?.cargo_es||'',doc}; };
      const out:PlanOtro[]=((progs||[]) as Record<string,unknown>[]).map(pr=>{
        const mias=actsArr.filter(a=>a.programacion_id===pr.id);
        return {
          id:pr.id as string, autor:(pr.usuario_nombre as string)||'—', estado:(pr.estado as string)||'',
          especialidad:[...new Set(mias.map(a=>filas.find(e=>e.id===a.especialidad_id)?.especialidad_es||''))].filter(Boolean).join(', '),
          actividades:mias.map(a=>{
            const lid=catalogs.lideres.find(l=>l.id===a.lider_id);
            return {
              id:a.id as string,
              actividad:filas.find(e=>e.id===a.actividad_id)?.actividad_es||'Actividad',
              area:catalogs.areas.find(x=>x.id===a.area_id)?.area_es||'',
              lider:lid?`${lid.nombre}${lid.cargo_es?` · ${lid.cargo_es}`:''}`:'',
              personas:((pa||[]) as Record<string,unknown>[]).filter(x=>x.actividad_programada_id===a.id).map(x=>persona(x.documento_personal as string)),
            };
          }),
        };
      }).sort((a,b)=>a.especialidad.localeCompare(b.especialidad,'es')||a.autor.localeCompare(b.autor,'es'));
      if(vivo) setPlanes(out);
    })().catch(()=>{ if(vivo) setPlanes([]); });
    return()=>{vivo=false;};
  },[fecha,espId,user.id,catalogs,todos]);

  if(planes===null) return null;
  const nAct=planes.reduce((s,p)=>s+p.actividades.length,0);
  const nPers=new Set(planes.flatMap(p=>p.actividades.flatMap(a=>a.personas.map(x=>x.doc)))).size;
  const nEsp=new Set(planes.map(p=>p.especialidad)).size;
  return(
    <section>
      <h3 className="text-xs font-bold uppercase tracking-wide text-suave mb-2">{todos?'Planeación de todo el proyecto':'Planeado por otras personas'} · {fecha}</h3>
      {todos&&planes.length>0&&(
        <div className="grid grid-cols-3 gap-2 mb-3">
          {[{v:nEsp,t:'Especialidades'},{v:nAct,t:'Actividades'},{v:nPers,t:'Personas (sin repetir)'}].map(k=>(
            <div key={k.t} className="card p-3 text-center"><b className="block text-2xl font-bold text-marca tabular-nums">{k.v}</b><span className="text-xs text-suave">{k.t}</span></div>
          ))}
        </div>
      )}
      {!planes.length?(
        <div className="card p-4 text-sm text-suave">{todos?'Nadie ha planeado para esta fecha.':`Nadie más ha planeado ${espId&&espId!==TODAS?'esta especialidad ':''}para esta fecha.`}</div>
      ):(
        <div className="card overflow-hidden">
          <div className="px-4 py-2.5 text-[13px] text-suave border-b border-linea">{planes.length} planeación(es) · {nAct} actividad(es) · {nPers} persona(s)</div>
          <ul className="divide-y divide-linea">
            {planes.map(p=>(
              <li key={p.id}>
                <button onClick={()=>setAbierto(abierto===p.id?null:p.id)} className="w-full text-left px-4 py-3 flex items-center gap-3 hover:bg-fondo">
                  <IconoEsp nombre={p.especialidad.split(',')[0]} size={36}/>
                  <span className="flex-1 min-w-0">
                    <span className="block font-semibold text-sm">{p.especialidad||'Sin especialidad'} · {p.autor}</span>
                    <span className="block text-xs text-suave">{p.actividades.length} actividad(es) · {p.actividades.reduce((s,a)=>s+a.personas.length,0)} persona(s)</span>
                  </span>
                  <span className={p.estado==='enviado'?'badge-enviado':'badge-borrador'}>{p.estado==='enviado'?'Enviada':'Borrador'}</span>
                  <Icono nombre={abierto===p.id?'atras':'adelante'} className={`w-4 h-4 text-tenue ${abierto===p.id?'-rotate-90':''}`}/>
                </button>
                {abierto===p.id&&(
                  <div className="px-4 pb-4 space-y-3">
                    {p.actividades.map(a=>(
                      <div key={a.id} className="rounded-xl border border-linea p-3">
                        <div className="font-semibold text-sm">{a.actividad}</div>
                        <div className="text-xs text-suave">{[a.area,a.lider&&`Líder: ${a.lider}`].filter(Boolean).join(' · ')}</div>
                        {a.personas.length>0&&<ol className="mt-2 text-[13px] space-y-0.5 list-decimal pl-5">{a.personas.map((x,i)=><li key={i}>{x.nombre}{x.cargo&&<span className="text-suave"> · {x.cargo}</span>}</li>)}</ol>}
                      </div>
                    ))}
                  </div>
                )}
              </li>
            ))}
          </ul>
        </div>
      )}
    </section>
  );
}

function ActCard({index,act,catalogs,maquinaria,blockedMap,readOnly,otherUsedPersonalIds,documentosLiderYPersonal,onChange,onRemove,espFija=false}:{
  index:number; act:ActForm; catalogs:Catalogs|null; maquinaria:Maq[];
  blockedMap:Record<string,string>; readOnly:boolean; otherUsedPersonalIds:string[];
  documentosLiderYPersonal:Set<string>; espFija?:boolean;
  onChange:(p:Partial<ActForm>)=>void; onRemove:()=>void;
}){
  const[search,setSearch]=useState('');
  const[liderSearch,setLiderSearch]=useState('');

  const esps=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false)):[],[catalogs]);
  const acts=useMemo(()=>catalogs&&act.especialidad_id?actsForEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false),act.especialidad_id):[],[catalogs,act.especialidad_id]);
  const persActivos=useMemo(()=>(catalogs?.personal||[]).filter(p=>p.activo!==false),[catalogs]);
  const persFilt=useMemo(()=>{
    const q=search.trim().toLowerCase();
    return q?persActivos.filter(p=>p.nombre.toLowerCase().includes(q)||p.documento.toLowerCase().includes(q)||p.cargo_es.toLowerCase().includes(q)):persActivos;
  },[persActivos,search]);

  const lideresActivos=useMemo(()=>(catalogs?.lideres||[]).filter(l=>l.activo!==false),[catalogs]);
  const lideresFilt=useMemo(()=>{
    const q=liderSearch.trim().toLowerCase();
    return q?lideresActivos.filter(l=>l.nombre.toLowerCase().includes(q)||l.documento.toLowerCase().includes(q)):lideresActivos;
  },[lideresActivos,liderSearch]);

  const liderSel=useMemo(()=>lideresActivos.find(l=>l.id===act.lider_id),[lideresActivos,act.lider_id]);
  const areaSel=useMemo(()=>(catalogs?.areas||[]).find(a=>a.id===act.area_id),[catalogs,act.area_id]);
  const actNombre=useMemo(()=>acts.find(a=>a.id===act.actividad_id)?.actividad_es||null,[acts,act.actividad_id]);

  // Panel resumen — personal seleccionado
  const persSelDetalle=useMemo(()=>
    act.personal.map(ps=>{
      const p=persActivos.find(x=>x.id===ps.personal_id);
      return p?{nombre:p.nombre,cargo:p.cargo_es}:{nombre:ps.documento_personal,cargo:''};
    }),
  [act.personal,persActivos]);

  const maqSel=useMemo(()=>
    act.maquinaria_ids.map(id=>maquinaria.find(m=>m.id===id)).filter(Boolean) as Maq[],
  [act.maquinaria_ids,maquinaria]);

  return(
    <div className="card p-0 overflow-hidden">
      <div className="flex items-center justify-between px-4 py-3 bg-[#003b7a] text-white">
        <span className="font-semibold">Actividad {index+1}</span>
        {!readOnly&&<button className="text-red-300 hover:text-white text-xs" onClick={onRemove}>✕ Eliminar</button>}
      </div>

      <div className="flex flex-col lg:flex-row gap-0">
        {/* FORMULARIO */}
        <div className="flex-1 p-4 space-y-3">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div><label className="label">Especialidad</label>
              <select className="select" disabled={readOnly||espFija} value={act.especialidad_id} onChange={e=>onChange({especialidad_id:e.target.value,actividad_id:''})}>
                <option value="">— Seleccionar —</option>
                {esps.map(e=><option key={e.id} value={e.id}>{e.especialidad_es}</option>)}
              </select>
            </div>
            <div><label className="label">Actividad</label>
              <select className="select" disabled={readOnly||!act.especialidad_id} value={act.actividad_id} onChange={e=>onChange({actividad_id:e.target.value})}>
                <option value="">— Seleccionar —</option>
                {acts.map(a=><option key={a.id} value={a.id}>{a.actividad_es}</option>)}
              </select>
            </div>
            <div><label className="label">Área principal</label>
              <select className="select" disabled={readOnly} value={act.area_id} onChange={e=>onChange({area_id:e.target.value})}>
                <option value="">— Seleccionar —</option>
                {(catalogs?.areas||[]).map(a=><option key={a.id} value={a.id}>{a.area_es}</option>)}
              </select>
            </div>
            <div><label className="label">Ubicación en mapa (opcional)</label>
              <MapPicker readOnly={readOnly} value={act.map_points||[]}
                onChange={v=>onChange({map_points:v})}/>
              {!!act.map_points?.length&&(
                <div className="mt-2"><MapThumbnail id={`activity-plan-map-${act.uid}`} value={act.map_points} heightPx={110}/></div>
              )}
            </div>
          </div>

          <div><label className="label">Áreas adicionales</label>
            <div className="flex flex-wrap gap-2">
              {(catalogs?.areas||[]).filter(a=>a.id!==act.area_id).map(a=>{
                const sel=act.areas_adicionales.includes(a.id);
                return <button key={a.id} disabled={readOnly}
                  onClick={()=>onChange({areas_adicionales:sel?act.areas_adicionales.filter(x=>x!==a.id):[...act.areas_adicionales,a.id]})}
                  className={`text-xs px-2 py-1 rounded border transition-colors ${sel?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-600 hover:border-[#003b7a]'}`}>
                  {a.area_es}
                </button>;
              })}
            </div>
          </div>

          {/* BÚSQUEDA DE LÍDER */}
          <div><label className="label">Líder de esta actividad</label>
            {act.lider_id&&<div className="mb-1 flex items-center gap-2">
              <span className="badge bg-[#003b7a] text-white">{liderSel?.nombre||act.lider_id}</span>
              {!readOnly&&<button className="text-xs text-rose-500 underline" onClick={()=>onChange({lider_id:''})}>Cambiar</button>}
            </div>}
            {!act.lider_id&&<>
              <input className="input mb-1" placeholder="🔎 Buscar líder…" value={liderSearch} onChange={e=>setLiderSearch(e.target.value)}/>
              <div className="border border-slate-200 rounded-md max-h-32 overflow-y-auto">
                {lideresFilt.map(l=>(
                  <button key={l.id} onClick={()=>{onChange({lider_id:l.id});setLiderSearch('');}}
                    className="w-full text-left px-3 py-2 border-b border-slate-100 hover:bg-blue-50 text-sm">
                    <span className="font-medium">{l.nombre}</span>
                    <span className="text-xs text-slate-500 ml-2">{l.cargo_es}</span>
                  </button>
                ))}
              </div>
            </>}
          </div>

          <div><label className="label">Maquinaria</label>
            <div className="flex flex-wrap gap-2">
              {maquinaria.filter(m=>m.estado==='activo').map(m=>{
                const sel=act.maquinaria_ids.includes(m.id);
                return <button key={m.id} disabled={readOnly}
                  onClick={()=>onChange({maquinaria_ids:sel?act.maquinaria_ids.filter(x=>x!==m.id):[...act.maquinaria_ids,m.id]})}
                  className={`text-xs px-2 py-1 rounded border transition-colors ${sel?'bg-orange-500 text-white border-orange-500':'border-slate-300 text-slate-600 hover:border-orange-400'}`}>
                  {m.nombre||`${m.item_id} (${m.tipo})`}
                </button>;
              })}
            </div>
          </div>

          <div>
            <div className="flex items-center justify-between mb-2">
              <label className="label !mb-0">Personal ({act.personal.length} sel.)</label>
              {!readOnly&&act.personal.length>0&&<button className="text-xs text-rose-500 underline" onClick={()=>onChange({personal:[]})}>Limpiar</button>}
            </div>
            <input className="input mb-2" placeholder="🔎 Buscar nombre, documento o cargo…" value={search} onChange={e=>setSearch(e.target.value)}/>
            <div className="border border-slate-200 rounded-md max-h-52 overflow-y-auto">
              {persFilt.map(p=>{
                const sel=!!act.personal.find(x=>x.documento_personal===p.documento);
                const bl=blockedMap[p.documento];
                const inOtherAct=!bl&&!documentosLiderYPersonal.has(p.documento)&&otherUsedPersonalIds.includes(p.id);
                return(
                  <div key={p.id} className="relative group">
                    <label className={`flex items-center gap-2 px-3 py-2 border-b border-slate-100 cursor-pointer text-sm ${bl?'bg-rose-50 cursor-not-allowed':inOtherAct&&!sel?'bg-orange-50':sel?'bg-blue-50':'hover:bg-slate-50'}`}>
                      <input type="checkbox" checked={sel} disabled={readOnly||!!bl}
                        onChange={()=>onChange({personal:sel?act.personal.filter(x=>x.documento_personal!==p.documento):[...act.personal,{personal_id:p.id,documento_personal:p.documento}]})}/>
                      <div className="flex-1 min-w-0">
                        <div className={`font-medium truncate ${bl?'text-slate-400':''}`}>{p.nombre}</div>
                        <div className="text-xs text-slate-500">{p.documento} · {p.cargo_es}</div>
                      </div>
                      {bl&&<span className="text-xs text-rose-500 font-medium flex-shrink-0">🔒 {bl}</span>}
                      {inOtherAct&&!sel&&<span className="text-xs text-orange-500 font-medium flex-shrink-0">⚡ Otra act.</span>}
                      {sel&&!bl&&<span className="badge bg-blue-100 text-blue-800 flex-shrink-0">✓</span>}
                    </label>
                    {bl&&<div className="absolute left-0 bottom-full mb-1 hidden group-hover:block z-20 bg-slate-800 text-white text-xs rounded p-2 shadow-lg whitespace-nowrap">Asignado por: <strong>{bl}</strong></div>}
                    {inOtherAct&&!bl&&<div className="absolute left-0 bottom-full mb-1 hidden group-hover:block z-20 bg-orange-700 text-white text-xs rounded p-2 shadow-lg whitespace-nowrap">Ya planificado en otra actividad de este día</div>}
                  </div>
                );
              })}
            </div>
          </div>
        </div>

        {/* PANEL RESUMEN — derecho */}
        <div className="lg:w-64 border-t lg:border-t-0 lg:border-l border-slate-200 bg-slate-50 p-4 flex-shrink-0 lg:sticky lg:top-4 lg:self-start">
          <div className="text-xs font-bold text-[#003b7a] uppercase mb-3">📋 Resumen</div>

          <div className="space-y-2 text-xs">
            {actNombre&&<div><span className="text-slate-400">Actividad:</span> <span className="font-medium text-[#003b7a]">{actNombre}</span></div>}
            <div><span className="text-slate-400">Área:</span> <span className="font-medium">{areaSel?.area_es||'—'}</span></div>
            <div><span className="text-slate-400">Líder:</span> <span className="font-medium">{liderSel?.nombre||'—'}</span>{liderSel&&<div className="text-slate-500">{liderSel.cargo_es}</div>}</div>

            {maqSel.length>0&&(
              <div><span className="text-slate-400">Maquinaria:</span>
                <div className="flex flex-wrap gap-1 mt-1">{maqSel.map(m=><span key={m.id} className="badge bg-orange-100 text-orange-700">{m.nombre||`${m.item_id} (${m.tipo})`}</span>)}</div>
              </div>
            )}

            <div className="border-t border-slate-200 pt-2">
              <span className="text-slate-400">Personal ({persSelDetalle.length}):</span>
              {!persSelDetalle.length&&<div className="text-slate-400 italic mt-1">Ninguno seleccionado</div>}
              <div className="mt-1 max-h-48 overflow-y-auto space-y-1">
                {persSelDetalle.map((p,i)=>(
                  <div key={i} className="bg-white rounded p-1.5 border border-slate-200">
                    <div className="font-medium text-slate-800 truncate">{p.nombre}</div>
                    <div className="text-slate-500 truncate">{p.cargo}</div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ── ASISTENCIA (asistencia real del día vs. lo planeado) ────────────
function imprimirAsistenciaDia(win:Window, rep:ReporteAsistDia, fecha:string, residente:string, coordinador:string){
  const {filas,cargos}=rep;
  const esc=(t:string)=>String(t??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c] as string));
  const css=`
    *{box-sizing:border-box;margin:0;padding:0}
    body{font-family:Arial,sans-serif;font-size:8px;color:#111;padding:10px}
    table{width:100%;border-collapse:collapse}
    td,th{border:1px solid #444;padding:2px 3px;text-align:center;vertical-align:middle}
    .tit td{font-size:14px;padding:6px;border:2px solid #111}
    th{font-weight:normal;font-size:7.5px}
    th.v{writing-mode:vertical-rl;transform:rotate(180deg);height:92px;white-space:normal;line-height:1.05;padding:2px 1px;width:16px}
    th.zh{font-size:7px;height:auto}
    .c{background:#f8cbad}.inc{background:#ddebf7}.ina{background:#ffff00}.asi{background:#92d050}
    td.txt{font-size:7.5px}
    td.act{text-align:left}
    tr.tot td{font-weight:bold;border-top:2px solid #111}
    .firmas{margin-top:10px;width:auto}
    .firmas td{font-size:8px;padding:3px 10px;text-align:left}
    @page{size:A4 portrait;margin:6mm}
  `;
  function rowspans(clave:(i:number)=>string):number[]{
    const s=new Array(filas.length).fill(0); let ini=0;
    for(let i=0;i<filas.length;i++){ if(i===filas.length-1||clave(i)!==clave(i+1)){ s[ini]=clave(i)?(i-ini+1):1; if(!clave(i)) for(let k=ini+1;k<=i;k++) s[k]=1; ini=i+1; } }
    return s;
  }
  const spL=rowspans(i=>filas[i].liderDisplay), spE=rowspans(i=>filas[i].especialidadDisplay), spA=rowspans(i=>`${filas[i].especialidadDisplay}||${filas[i].actividad_es}`);
  const celda=(span:number,txt:string,clase='txt')=>span>0?`<td class="${clase}"${span>1?` rowspan="${span}"`:''}>${esc(txt)}</td>`:'';
  const n=(v:number)=>v?String(v):'';
  const filasHtml=filas.map((f,i)=>`<tr>${celda(spL[i],f.liderDisplay)}${celda(spE[i],f.especialidadDisplay)}${celda(spA[i],f.actividad_es,'txt act')}<td class=txt>${esc(f.ubicacion)}</td><td class=txt>${esc(f.supervisorDisplay)}</td>${cargos.keys.map(k=>`<td>${n(f.counts[k]||0)}</td>`).join('')}<td>${n(f.incapacidad)}</td><td>${n(f.inasistencia)}</td><td>${f.asistencia}</td><td><b>${f.total}</b></td></tr>`).join('');
  const zhCols=cargos.nombres.map(c=>`<th class="zh c">${esc(zhCargoFormato(c))}</th>`).join('');
  const esCols=cargos.nombres.map(c=>`<th class="v c">${esc(c)}</th>`).join('');
  const ncol=5+cargos.nombres.length+4;
  const html=`<!DOCTYPE html><html lang=es><head><meta charset=UTF-8><title>Reporte de distribución diaria del personal ${fecha}</title><style>${css}</style></head><body>
    <table>
      <tr class=tit><td colspan="${ncol-7}">REPORTE DE DISTRIBUCIÓN DIARIA DEL PERSONAL / 每日人员分布报告</td><td colspan="4">FECHA / 日期</td><td colspan="3">${fechaDMY(fecha)}</td></tr>
      <tr><td colspan="${ncol}" style="border:none;height:4px"></td></tr>
      <tr><th class=zh>负责人</th><th class=zh>专业</th><th class=zh>工作内容</th><th class=zh>位置</th><th class=zh>主管</th>${zhCols}<th class="zh inc">病假</th><th class="zh ina">缺勤</th><th class="zh asi">出勤</th><th class=zh>总计</th></tr>
      <tr><th>LIDER</th><th>ESPECIALIDAD</th><th>ACTIVIDAD</th><th>UBICACIÓN</th><th>SUPERVISOR</th>${esCols}<th class="v inc">Incapacidad</th><th class="v ina">Inasistencia</th><th class="v asi">Asistencia</th><th>Total</th></tr>
      ${filasHtml||`<tr><td colspan="${ncol}">Sin actividades planeadas para esta fecha</td></tr>`}
      <tr class=tot><td colspan="${ncol-4}" style="text-align:right">Total${rep.porEspecialidad?` · ${esc(rep.alcance)}`:''}</td><td>${rep.incapacidad}</td><td>${rep.inasistencia}</td><td>${rep.asistencia}</td><td>${rep.total}</td></tr>
    </table>
    <table class=firmas>
      <tr><td><b>RESIDENTE AMBIENTAL</b> 环境驻场工程师</td><td>${esc(residente)||'—'}</td></tr>
      <tr><td><b>COORDINADOR AMBIENTAL</b> 环境协调员</td><td>${esc(coordinador)||'—'}</td></tr>
    </table>
    ${rep.porEspecialidad?'':`<p style="margin-top:6px;color:#555">Personal sin registrar hoy: ${rep.sinRegistrar} de ${rep.personalCatalogo} en los catálogos.</p>`}
  </body></html>`;
  // open() reemplaza el aviso "Generando reporte…" y deja el documento en modo estándar (con doctype).
  win.document.open();win.document.write(html);win.document.close();setTimeout(()=>win.print(),700);
}


// ── RESUMEN "TOTAL DEL PERSONAL Y ASISTENCIA DE HOY" ──────────────
// Se calcula en vivo con lo marcado en pantalla. Cada persona cuenta una sola vez aunque esté en
// varias actividades; si quedó ausente en una y presente en otra, cuenta como presente.
function ResumenAsistenciaHoy({grupos,catalogs,fecha,todas}:{grupos:AsistActividadGrupo[];catalogs:Catalogs;fecha:string;todas:boolean}){
  const marcas=new Map<string,{asistio:boolean;motivo:string;cargo:string}>();
  grupos.forEach(g=>g.personas.forEach(p=>{
    const prev=marcas.get(p.documento_personal);
    if(!prev) marcas.set(p.documento_personal,{asistio:p.asistio,motivo:p.motivo_ausencia,cargo:p.cargo_es||'Sin cargo'});
    else if(p.asistio&&!prev.asistio) marcas.set(p.documento_personal,{...prev,asistio:true});
  }));
  const lista=[...marcas.values()];
  const vinieron=lista.filter(m=>m.asistio).length;
  const noVinieron=lista.length-vinieron;
  const permiso=lista.filter(m=>!m.asistio&&/^permiso/i.test(m.motivo)).length;
  const incap=lista.filter(m=>!m.asistio&&/incapac/i.test(m.motivo)).length;
  // Personal del proyecto = catálogo de personal + líderes activos, sin repetir documento.
  const activosMap=new Map<string,{documento:string;cargo_es:string}>();
  catalogs.personal.filter(p=>p.activo!==false).forEach(p=>activosMap.set(p.documento,p));
  catalogs.lideres.filter(l=>l.activo!==false).forEach(l=>{ if(!activosMap.has(l.documento)) activosMap.set(l.documento,l); });
  const activos=[...activosMap.values()];
  const totalBase=todas?activos.length:marcas.size;
  const sinMarcar=todas?activos.filter(p=>!marcas.has(p.documento)).length:0;
  const porCargo=new Map<string,{nombre:string;vinieron:number;total:number}>();
  const fila=(c:string)=>{ const k=matrizKey(c||'Sin cargo'); if(!porCargo.has(k)) porCargo.set(k,{nombre:c||'Sin cargo',vinieron:0,total:0}); return porCargo.get(k)!; };
  if(todas) activos.forEach(p=>{fila(p.cargo_es).total++;}); else lista.forEach(m=>{fila(m.cargo).total++;});
  lista.filter(m=>m.asistio).forEach(m=>{ const f=fila(m.cargo); f.vinieron++; if(f.total<f.vinieron) f.total=f.vinieron; });
  const cargos=[...porCargo.values()].sort((a,b)=>b.total-a.total||a.nombre.localeCompare(b.nombre,'es'));
  const kpis:{v:number;t:string;c:string}[]=[
    {v:totalBase,t:todas?'Total del personal':'Planeados',c:'text-marca'},
    {v:vinieron,t:'Vinieron hoy',c:'text-verde'},
    {v:noVinieron,t:'No vinieron',c:'text-alerta'},
    {v:permiso,t:'Con permiso',c:'text-suave'},
    {v:incap,t:'Incapacitados',c:'text-marca'},
    ...(todas?[{v:sinMarcar,t:'Sin marcar',c:'text-tenue'}]:[]),
  ];
  return(
    <section className="card p-4">
      <h2 className="font-bold text-[17px] mb-3">Total del personal y asistencia de hoy</h2>
      <div className="grid grid-cols-3 gap-2">
        {kpis.map(k=><div key={k.t} className="rounded-xl border border-linea bg-fondo p-3 text-center"><b className={`block text-2xl font-bold tabular-nums ${k.c}`}>{k.v}</b><span className="text-xs text-suave">{k.t}</span></div>)}
      </div>
      <table className="w-full text-sm mt-4">
        <thead><tr className="text-xs text-suave"><th className="text-left font-semibold py-2">Cargo</th><th className="text-right font-semibold py-2">Vinieron</th><th className="text-right font-semibold py-2 pl-4">Total</th></tr></thead>
        <tbody className="divide-y divide-linea border-t border-linea">
          {cargos.map(c=><tr key={c.nombre}><td className="py-2 flex items-center gap-2"><Icono nombre="usuario" className="w-4 h-4 text-marca"/>{c.nombre}</td><td className="py-2 text-right font-semibold text-verde tabular-nums">{c.vinieron}</td><td className="py-2 text-right font-semibold text-marca tabular-nums pl-4">{c.total}</td></tr>)}
          <tr className="font-bold"><td className="py-2.5">Total</td><td className="py-2.5 text-right text-verde tabular-nums">{vinieron}</td><td className="py-2.5 text-right text-marca tabular-nums pl-4">{totalBase}</td></tr>
        </tbody>
      </table>
      <p className="text-xs text-tenue mt-2">Fecha {fecha}. Cada persona cuenta una sola vez aunque esté en varias actividades.{todas?' «Total» es el personal y los líderes activos de los catálogos.':' «Total» son las personas planeadas en esta especialidad.'}</p>
    </section>
  );
}

function almuerzoDe(r?:Record<string,unknown>|null){
  return{almuerzo_lugar1:(r?.almuerzo_lugar1 as string)||'',almuerzo_lugar2:(r?.almuerzo_lugar2 as string)||'',
    almuerzo_recibe_doc:((r?.almuerzo_recibe_doc as string)||'').trim(),almuerzo_en:(r?.almuerzo_en as string)||undefined};
}
const uuidLocal=()=>typeof crypto!=='undefined'&&'randomUUID' in crypto?crypto.randomUUID():`a${Date.now().toString(36)}${Math.random().toString(36).slice(2)}`;
const almuerzoCompleto=(p:{almuerzo_lugar1:string;almuerzo_lugar2:string;almuerzo_recibe_doc:string})=>!!(p.almuerzo_lugar1&&p.almuerzo_lugar2&&p.almuerzo_recibe_doc);
interface Receptor{ doc:string; nombre:string }
/** Todo el personal y los líderes activos, sin repetir documento: posibles receptores del almuerzo. */
function receptoresDe(catalogs:Catalogs):Receptor[]{
  const m=new Map<string,string>();
  // Documento sin espacios: en el catálogo hay documentos con espacios al inicio o al final.
  catalogs.lideres.filter(l=>l.activo!==false).forEach(l=>m.set(l.documento.trim(),l.nombre.trim()));
  catalogs.personal.filter(p=>p.activo!==false).forEach(p=>{ const d=p.documento.trim(); if(!m.has(d)) m.set(d,p.nombre.trim()); });
  return [...m.entries()].map(([doc,nombre])=>({doc,nombre})).sort((a,b)=>a.nombre.localeCompare(b.nombre,'es'));
}
function CamposAlmuerzo({v,onChange,lugares,receptores,cercanos,marcarFalta,compacto=false}:{
  v:{almuerzo_lugar1:string;almuerzo_lugar2:string;almuerzo_recibe_doc:string}; onChange:(p:{almuerzo_lugar1?:string;almuerzo_lugar2?:string;almuerzo_recibe_doc?:string})=>void;
  lugares:LugarAlmuerzo[]; receptores:Receptor[]; cercanos:Receptor[]; marcarFalta:boolean; compacto?:boolean;
}){
  const l1=lugares.filter(l=>l.lista===1), l2=lugares.filter(l=>l.lista===2);
  const cls=(val:string)=>`select text-sm ${marcarFalta&&!val?'!border-rose-500 !bg-rose-50':''}`;
  const docsCerca=new Set(cercanos.map(c=>c.doc));
  const tit='block text-[11px] font-bold text-slate-600 mb-0.5';
  return(
    <div className={`grid gap-2 ${compacto?'sm:grid-cols-3':'sm:grid-cols-3'}`}>
      <label className="block"><span className={tit}>Lista 1 · Lugar</span>
      <select className={`${cls(v.almuerzo_lugar1)} w-full`} value={v.almuerzo_lugar1} onChange={e=>onChange({almuerzo_lugar1:e.target.value})}>
        <option value="">Circuito o zona…</option>{l1.map(l=><option key={l.nombre}>{l.nombre}</option>)}
      </select></label>
      <label className="block"><span className={tit}>Lista 2 · Lugar a detalle</span>
      <select className={`${cls(v.almuerzo_lugar2)} w-full`} value={v.almuerzo_lugar2} onChange={e=>onChange({almuerzo_lugar2:e.target.value})}>
        <option value="">Polígono o sitio…</option>{l2.map(l=><option key={l.nombre}>{l.nombre}</option>)}
      </select></label>
      <label className="block"><span className={tit}>Lista 3 · Quién recibe</span>
      <select className={`${cls(v.almuerzo_recibe_doc)} w-full`} value={v.almuerzo_recibe_doc} onChange={e=>onChange({almuerzo_recibe_doc:e.target.value})}>
        <option value="">Persona que recibe…</option>
        {cercanos.length>0&&<optgroup label="De este grupo">{cercanos.map(r=><option key={'c'+r.doc} value={r.doc}>{r.nombre}</option>)}</optgroup>}
        <optgroup label="Todo el personal">{receptores.filter(r=>!docsCerca.has(r.doc)).map(r=><option key={r.doc} value={r.doc}>{r.nombre}</option>)}</optgroup>
      </select></label>
    </div>
  );
}

function PersonaAsistRow({persona,actsDelDia,catalogs,onChange,onReasignar,receptores,cercanos,marcarFalta}:{
  persona:AsistPersonaForm; actsDelDia:Record<string,unknown>[]; catalogs:Catalogs;
  onChange:(patch:Partial<AsistPersonaForm>)=>void;
  onReasignar:(especialidadId:string,actividadCatId:string,liderId:string,areaId:string)=>void;
  receptores:Receptor[]; cercanos:Receptor[]; marcarFalta:boolean;
}){
  const[showReasignar,setShowReasignar]=useState(false);
  const[espId,setEspId]=useState('');
  const[actCatId,setActCatId]=useState('');
  const[liderId,setLiderId]=useState('');
  const[areaId,setAreaId]=useState('');
  const[liderSearch,setLiderSearch]=useState('');

  const esps=useMemo(()=>uniqueEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false)),[catalogs]);
  const acts=useMemo(()=>espId?actsForEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false),espId):[],[catalogs,espId]);
  const destinoExistente=useMemo(()=>actCatId?actsDelDia.find(a=>a.actividad_id===actCatId):null,[actCatId,actsDelDia]);
  const lideresFilt=useMemo(()=>{
    const q=liderSearch.trim().toLowerCase();
    const activos=(catalogs.lideres||[]).filter(l=>l.activo!==false);
    return q?activos.filter(l=>l.nombre.toLowerCase().includes(q)):activos;
  },[catalogs,liderSearch]);

  const reasignado=persona.actividad_real_id!==persona.actividad_original_id;
  const destinoActual=reasignado?actsDelDia.find(a=>a.id===persona.actividad_real_id):null;
  const destinoActRow=destinoActual?catalogs.especialidades_actividades.find(e=>e.id===destinoActual.actividad_id as string):null;

  if(persona.enviada){
    const rec=receptores.find(r=>r.doc===persona.almuerzo_recibe_doc)?.nombre||persona.almuerzo_recibe_doc;
    return(
      <div className="p-2 rounded-lg border border-emerald-200 bg-emerald-50/60">
        <div className="flex items-center justify-between gap-2 flex-wrap">
          <div className="min-w-0">
            <div className="font-medium text-sm truncate">{persona.nombre}{persona.es_lider&&<span className="ml-1 text-xs font-normal text-amber-600">★ Líder</span>}</div>
            <div className="text-xs text-slate-500">{persona.documento_personal} · {persona.cargo_es}</div>
          </div>
          <span className={`text-xs px-2 py-1 rounded font-semibold ${persona.asistio?'bg-emerald-600 text-white':'bg-rose-600 text-white'}`}>{persona.asistio?'Asistió':'No asistió'}</span>
        </div>
        {persona.asistio&&persona.almuerzo_lugar2&&<div className="text-xs text-slate-600 mt-1">🍽️ {persona.almuerzo_lugar1} · {persona.almuerzo_lugar2} · recibe {rec}</div>}
        <div className="text-[11px] font-semibold text-emerald-700 mt-1">✓ Ya enviada en el reporte del día: no se puede cambiar aquí</div>
      </div>
    );
  }
  return(
    <div className={`p-2 rounded-lg border ${persona.asistio?'border-slate-200 bg-white':'border-rose-200 bg-rose-50'}`}>
      <div className="flex items-center justify-between gap-2 flex-wrap">
        <div className="min-w-0">
          <div className="font-medium text-sm truncate">{persona.nombre}{persona.es_lider&&<span className="ml-1 text-xs font-normal text-amber-600">★ Líder</span>}</div>
          <div className="text-xs text-slate-500">{persona.documento_personal} · {persona.cargo_es}</div>
          {reasignado&&destinoActRow&&<div className="text-xs text-blue-600 mt-0.5">🔄 Cambió a: {destinoActRow.actividad_es}</div>}
        </div>
        <div className="flex gap-1 flex-shrink-0">
          <button className={`text-xs px-2 py-1 rounded font-medium ${persona.asistio?'bg-emerald-600 text-white':'bg-slate-200 text-slate-600'}`} onClick={()=>onChange({asistio:true})}>Asistió</button>
          <button className={`text-xs px-2 py-1 rounded font-medium ${!persona.asistio?'bg-rose-600 text-white':'bg-slate-200 text-slate-600'}`} onClick={()=>onChange({asistio:false})}>No asistió</button>
          <button className="text-xs px-2 py-1 rounded font-medium bg-blue-100 text-blue-700" onClick={()=>setShowReasignar(v=>!v)}>🔄 Cambio de actividad</button>
        </div>
      </div>

      {persona.asistio&&(
        <div className={`mt-2 pl-2 border-l-2 ${marcarFalta&&!almuerzoCompleto(persona)?'border-rose-500':'border-amber-300'}`} id={`alm-${persona.documento_personal}`}>
          <div className="text-[11px] font-semibold text-amber-700 mb-1">🍽️ Almuerzo {marcarFalta&&!almuerzoCompleto(persona)&&<span className="text-rose-600">· obligatorio</span>}</div>
          <CamposAlmuerzo v={persona} onChange={onChange} lugares={catalogs.lugares_almuerzo||[]} receptores={receptores} cercanos={cercanos} marcarFalta={marcarFalta}/>
        </div>
      )}

      {!persona.asistio&&(
        <div className="mt-2 pl-2 border-l-2 border-rose-300 space-y-1">
          <div className="flex items-center gap-3 text-xs">
            <label className="flex items-center gap-1 cursor-pointer"><input type="radio" checked={persona.conJustificacion} onChange={()=>onChange({conJustificacion:true})}/> Con justificación</label>
            <label className="flex items-center gap-1 cursor-pointer"><input type="radio" checked={!persona.conJustificacion} onChange={()=>onChange({conJustificacion:false,motivo_ausencia:''})}/> Sin justificación</label>
          </div>
          {persona.conJustificacion&&(()=>{
            // El motivo se elige de una lista (para poder contar permisos, incapacidades…); "Otro" permite escribirlo.
            const cats=['Permiso','Incapacidad médica','Calamidad doméstica','Vacaciones'];
            const m=persona.motivo_ausencia||'';
            const cat=cats.find(c=>m===c)||(m?'Otro':'');
            const otro=cat==='Otro'?m.replace(/^Otro:\s*/,''):'';
            return <div className="grid sm:grid-cols-2 gap-2">
              <select className="select text-sm" value={cat} onChange={e=>onChange({motivo_ausencia:e.target.value==='Otro'?'Otro: ':e.target.value})} aria-label="Motivo de la ausencia">
                <option value="">Motivo…</option>{cats.map(c=><option key={c}>{c}</option>)}<option value="Otro">Otro</option>
              </select>
              {cat==='Otro'&&<input className="input text-sm" placeholder="¿Cuál motivo?" value={otro} onChange={e=>onChange({motivo_ausencia:`Otro: ${e.target.value}`})}/>}
            </div>;
          })()}
        </div>
      )}

      {showReasignar&&(
        <div className="mt-2 pl-2 border-l-2 border-blue-300 space-y-2 text-sm">
          <div className="grid grid-cols-2 gap-2">
            <select className="select text-sm" value={espId} onChange={e=>{setEspId(e.target.value);setActCatId('');}}>
              <option value="">— Especialidad —</option>
              {esps.map(e=><option key={e.id} value={e.id}>{e.especialidad_es}</option>)}
            </select>
            <select className="select text-sm" value={actCatId} disabled={!espId} onChange={e=>setActCatId(e.target.value)}>
              <option value="">— Actividad —</option>
              {acts.map(a=><option key={a.id} value={a.id}>{a.actividad_es}</option>)}
            </select>
          </div>
          {actCatId&&!destinoExistente&&(
            <div className="space-y-1 bg-blue-50 border border-blue-200 rounded p-2">
              <div className="text-xs text-blue-700">Esta actividad no está planeada hoy — indica líder y área para crearla.</div>
              <input className="input text-sm" placeholder="🔎 Buscar líder…" value={liderSearch} onChange={e=>{setLiderSearch(e.target.value);setLiderId('');}}/>
              {liderSearch&&!liderId&&(
                <div className="border border-slate-200 rounded max-h-28 overflow-y-auto bg-white">
                  {lideresFilt.map(l=><button key={l.id} className="w-full text-left px-2 py-1 text-xs hover:bg-blue-50" onClick={()=>{setLiderId(l.id);setLiderSearch(l.nombre);}}>{l.nombre} <span className="text-slate-400">{l.cargo_es}</span></button>)}
                </div>
              )}
              <select className="select text-sm" value={areaId} onChange={e=>setAreaId(e.target.value)}>
                <option value="">— Área —</option>
                {catalogs.areas.map(a=><option key={a.id} value={a.id}>{a.area_es}</option>)}
              </select>
            </div>
          )}
          {actCatId&&destinoExistente&&<div className="text-xs text-emerald-700 bg-emerald-50 border border-emerald-200 rounded p-2">Ya planeada — se usará esa actividad existente.</div>}
          <button className="btn-secondary text-xs" disabled={!actCatId} onClick={()=>{onReasignar(espId,actCatId,liderId,areaId);setShowReasignar(false);}}>Confirmar cambio</button>
        </div>
      )}

      <input className="input text-xs mt-2" placeholder="Observación (opcional)" value={persona.novedad} onChange={e=>onChange({novedad:e.target.value})}/>
    </div>
  );
}

function AsistenciaModule({user,catalogs,showToast,setView,espInicial='',bloquearEsp=false}:{
  user:Profile; catalogs:Catalogs|null; showToast:(k:'ok'|'err'|'info',m:string)=>void; setView:(v:AppView)=>void; espInicial?:string; bloquearEsp?:boolean;
}){
  const[fecha,setFecha]=useState(today());
  // Especialidad a reportar: por defecto la propia del usuario, pero cualquiera puede cambiarla
  // (ej. cubrir a alguien que no puede) y "" = Todas, para que admin pueda cargar/garantizar la
  // asistencia completa del día si hace falta.
  const[espId,setEspId]=useState(espInicial===TODAS?'':(espInicial||user.especialidad_id||''));
  const[grupos,setGrupos]=useState<AsistActividadGrupo[]>([]);
  const[actsDelDia,setActsDelDia]=useState<Record<string,unknown>[]>([]);
  const[loading,setLoading]=useState(false);
  const[saving,setSaving]=useState(false);
  const[exporting,setExporting]=useState(false);
  const[marcarFalta,setMarcarFalta]=useState(false);
  const[menuRep,setMenuRep]=useState<string|null>(null);
  const[grupoAlm,setGrupoAlm]=useState<Record<string,{almuerzo_lugar1:string;almuerzo_lugar2:string;almuerzo_recibe_doc:string}>>({});
  const receptores=useMemo(()=>catalogs?receptoresDe(catalogs):[],[catalogs]);
  const[residente,setResidente]=useState('NICOLE DANIELA OVALLE CASTELBLANCO');
  const[coordinador,setCoordinador]=useState('DAVID CETINA');

  const espList=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades):[],[catalogs]);
  const espIdsScope=useMemo(()=>{
    if(!espId||!catalogs) return null; // null = todas
    const espRow=catalogs.especialidades_actividades.find(e=>e.id===espId);
    const espName=(espRow?.especialidad_es||'').trim().toLowerCase();
    return espName?catalogs.especialidades_actividades.filter(e=>(e.especialidad_es||'').trim().toLowerCase()===espName).map(e=>e.id):[espId];
  },[espId,catalogs]);

  const load=useCallback(async()=>{
    if(!fecha||!catalogs) return;
    setLoading(true);
    try{
      // Ya no se limita a "mis propias actividades": se carga por especialidad (o todas), sin
      // importar quién las planeó, para que cualquiera pueda reportar la asistencia de un
      // compañero que no pueda hacerlo ese día.
      // noCacheTs() en todo lo de abajo: ver comentario en la función — mismo problema de cacheo
      // de GET aplica a actividades_programadas y personal_asignado, no solo a asistencia_real.
      let qActs=supabase.from('actividades_programadas').select('*').eq('fecha',fecha).lte('created_at',noCacheTs());
      if(espIdsScope) qActs=qActs.in('especialidad_id',espIdsScope);
      const{data:acts}=await qActs;
      const actsArr=(acts||[]) as Record<string,unknown>[];
      if(!actsArr.length){ setGrupos([]); setLoading(false); return; }
      const actIds=actsArr.map(a=>a.id as string);
      const[{data:pa},{data:asistExist},{data:todasActs},{data:adicExist}]=await Promise.all([
        supabase.from('personal_asignado').select('*').eq('fecha',fecha).lte('created_at',noCacheTs()),
        supabase.from('asistencia_real').select('*').eq('fecha',fecha).lte('created_at',noCacheTs()),
        supabase.from('actividades_programadas').select('*').eq('fecha',fecha).lte('created_at',noCacheTs()),
        supabase.from('almuerzos_adicionales').select('*').eq('fecha',fecha).in('actividad_id',actIds).lte('created_at',noCacheTs()),
      ]);
      const adicArr=(adicExist||[]) as Record<string,unknown>[];
      setActsDelDia((todasActs||[]) as Record<string,unknown>[]);
      // Se trae la planeación y la asistencia de todo el día: quien tuvo "cambio de actividad" tiene
      // su fila en una actividad de otra especialidad y también hay que encontrarla.
      const paDia=(pa||[]) as Record<string,unknown>[];
      const actIdSet=new Set(actIds);
      const paArr=paDia.filter(p=>actIdSet.has(p.actividad_programada_id as string));
      const personalIds=[...new Set(paArr.map(p=>p.personal_id as string))];
      let personalMap:Record<string,{nombre:string;cargo_es:string}>={};
      if(personalIds.length){
        const{data:pers}=await supabase.from('personal').select('id,nombre,cargo_es').in('id',personalIds);
        (pers||[]).forEach((p:Record<string,unknown>)=>{personalMap[p.id as string]={nombre:p.nombre as string,cargo_es:p.cargo_es as string};});
      }
      // Clave por documento (no por personal_id): los líderes también se marcan como asistencia
      // y no siempre tienen fila en la tabla `personal` (personal_id queda null para ellos).
      // Un mismo documento puede tener VARIAS filas guardadas — un líder puede liderar más de una
      // actividad el mismo día, cada una con su propia fila de asistencia. Si se toma "la última"
      // por documento (Map simple) se pierden/confunden las demás: por eso se guarda un arreglo
      // por documento y, para el líder, se busca la fila que corresponde EXACTAMENTE a esta
      // actividad (por actividad_id), no cualquiera del mismo documento.
      const asistExistArr=(asistExist||[]) as Record<string,unknown>[];
      const asistPorDoc=new Map<string,Record<string,unknown>[]>();
      // Documento sin espacios: el catálogo tiene algunos con espacios al inicio.
      const dk=(v:unknown)=>String(v??'').trim();
      asistExistArr.forEach(a=>{
        const doc=dk(a.documento_personal);
        if(!asistPorDoc.has(doc)) asistPorDoc.set(doc,[]);
        asistPorDoc.get(doc)!.push(a);
      });
      // Actividades del día donde cada documento está planeado o es líder.
      const planeadoEn=new Map<string,Set<string>>();
      const marcar=(doc:string,act:string)=>{ if(!planeadoEn.has(doc)) planeadoEn.set(doc,new Set()); planeadoEn.get(doc)!.add(act); };
      paDia.forEach(p=>marcar(dk(p.documento_personal),p.actividad_programada_id as string));
      ((todasActs||[]) as Record<string,unknown>[]).forEach(a=>{ const l=catalogs.lideres.find(x=>x.id===a.lider_id as string); if(l) marcar(dk(l.documento),a.id as string); });
      // Fila guardada de una persona para ESTA actividad: la de esta actividad, o la de un cambio de
      // actividad (otra actividad donde no estaba planeada). Si hay sin enviar y enviada, manda la sin enviar.
      const filaDe=(doc:string,actId:string)=>{
        const rs=asistPorDoc.get(doc)||[];
        const plan=planeadoEn.get(doc)||new Set<string>();
        const cand=rs.filter(r=>r.actividad_id===actId);
        const elegidas=cand.length?cand:rs.filter(r=>!plan.has(r.actividad_id as string));
        return elegidas.find(r=>!r.reporte_id)||elegidas[0];
      };

      const gruposArr:AsistActividadGrupo[]=actsArr.map(a=>{
        const actRow=catalogs.especialidades_actividades.find(e=>e.id===a.actividad_id as string);
        const areaRow=catalogs.areas.find(ar=>ar.id===a.area_id as string);
        const liderRow=catalogs.lideres.find(l=>l.id===a.lider_id as string);
        const personas:AsistPersonaForm[]=paArr.filter(p=>p.actividad_programada_id===a.id as string).map(p=>{
          const info=personalMap[p.personal_id as string]||{nombre:p.documento_personal as string,cargo_es:''};
          const prev=filaDe(dk(p.documento_personal),a.id as string);
          return{
            personal_id:p.personal_id as string, documento_personal:p.documento_personal as string,
            nombre:info.nombre, cargo_es:info.cargo_es,
            actividad_original_id:a.id as string,
            actividad_real_id:(prev?.actividad_id as string)||(a.id as string),
            asistio:prev?(prev.asistio as boolean):true,
            conJustificacion:prev?!!(prev.motivo_ausencia):false,
            motivo_ausencia:(prev?.motivo_ausencia as string)||'',
            novedad:(prev?.novedad as string)||'',
            asistencia_real_id:prev?.id as string|undefined,
            ...almuerzoDe(prev),
            enviada:!!prev?.reporte_id,
          };
        });
        if(liderRow){
          // Si el líder también quedó en la lista del personal planeado, aparece una sola vez (como líder):
          // si no, se guardaba dos veces.
          for(let i=personas.length-1;i>=0;i--) if(personas[i].documento_personal.trim()===liderRow.documento.trim()) personas.splice(i,1);
          // Solo cuenta como "ya guardado para ESTA actividad" si su actividad_id coincide
          // exactamente con la de este grupo — si no, es la fila de OTRA actividad que también
          // lidera, y aquí debe verse como si no tuviera nada guardado todavía (asistió por
          // defecto, sin reasignación).
          const prevLider=filaDe(dk(liderRow.documento),a.id as string);
          const personalMatch=catalogs.personal.find(p=>p.documento===liderRow.documento);
          personas.unshift({
            personal_id:personalMatch?.id||'', documento_personal:liderRow.documento,
            nombre:liderRow.nombre, cargo_es:liderRow.cargo_es,
            actividad_original_id:a.id as string,
            actividad_real_id:(prevLider?.actividad_id as string)||(a.id as string),
            asistio:prevLider?(prevLider.asistio as boolean):true,
            conJustificacion:prevLider?!!(prevLider.motivo_ausencia):false,
            motivo_ausencia:(prevLider?.motivo_ausencia as string)||'',
            novedad:(prevLider?.novedad as string)||'',
            asistencia_real_id:prevLider?.id as string|undefined,
            es_lider:true,
            ...almuerzoDe(prevLider),
            enviada:!!prevLider?.reporte_id,
          });
        }
        return{
          actividad_programada_id:a.id as string, especialidad_id:a.especialidad_id as string,
          actividad_id:a.actividad_id as string, actividad_es:actRow?.actividad_es||'',
          area_es:areaRow?.area_es||'', lider_nombre:liderRow?.nombre||'', lider_cargo:liderRow?.cargo_es||'',
          personas,
          adicionales:adicArr.filter(x=>x.actividad_id===a.id).map(x=>({uid:x.id as string,descripcion:(x.descripcion as string)||'',cantidad:String(x.cantidad??1),
            almuerzo_lugar1:(x.almuerzo_lugar1 as string)||'',almuerzo_lugar2:(x.almuerzo_lugar2 as string)||'',almuerzo_recibe_doc:(x.almuerzo_recibe_doc as string)||'',almuerzo_en:(x.almuerzo_en as string)||undefined})),
        };
      });
      setGrupos(gruposArr);
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error cargando'); }
    finally{ setLoading(false); }
  },[fecha,user.id,catalogs,espIdsScope]);

  useEffect(()=>{ load(); },[load]);

  function updatePersona(actIdx:number, docPersonal:string, patch:Partial<AsistPersonaForm>){
    setGrupos(prev=>prev.map((g,i)=>i!==actIdx?g:{...g,personas:g.personas.map(p=>p.documento_personal===docPersonal?{...p,...patch}:p)}));
  }
  function setAdicionales(actIdx:number, fn:(l:AdicionalForm[])=>AdicionalForm[]){
    setGrupos(prev=>prev.map((g,i)=>i!==actIdx?g:{...g,adicionales:fn(g.adicionales)}));
  }
  function agregarAdicional(actIdx:number){
    // Se precarga con el almuerzo del grupo (lo más común es que coman en el mismo sitio).
    const g=grupos[actIdx]; const base=grupoAlm[g.actividad_programada_id]||g.personas.find(p=>p.asistio&&almuerzoCompleto(p));
    setAdicionales(actIdx,l=>[...l,{uid:uuidLocal(),descripcion:'',cantidad:'1',almuerzo_lugar1:base?.almuerzo_lugar1||'',almuerzo_lugar2:base?.almuerzo_lugar2||'',almuerzo_recibe_doc:base?.almuerzo_recibe_doc||''}]);
  }
  /** Aplica Lugar 1, Lugar 2 y quién recibe a todos los que asistieron en el grupo. */
  function aplicarAlmuerzoGrupo(actIdx:number){
    const g=grupos[actIdx]; const v=grupoAlm[g.actividad_programada_id];
    if(!v||!almuerzoCompleto(v)){ showToast('err','Elige Lugar 1, Lugar 2 y quién recibe para aplicarlo al grupo'); return; }
    setGrupos(prev=>prev.map((x,i)=>i!==actIdx?x:{...x,personas:x.personas.map(p=>p.asistio&&!p.enviada?{...p,...v,almuerzo_en:undefined}:p)}));
    showToast('ok',`Almuerzo aplicado a ${g.personas.filter(p=>p.asistio&&!p.enviada).length} personas`);
  }

  async function reasignar(actIdx:number, docPersonal:string, especialidadId:string, actividadCatId:string, liderId:string, areaId:string){
    let destino=actsDelDia.find(a=>a.actividad_id===actividadCatId);
    if(!destino){
      if(!liderId||!areaId){ showToast('err','Elige líder y área para crear la actividad'); return; }
      try{
        const{data:prog,error:pe}=await supabase.from('programaciones').upsert(
          {fecha,usuario_id:user.id,usuario_nombre:user.nombre,estado:'borrador',updated_at:new Date().toISOString()},
          {onConflict:'fecha,usuario_id'}
        ).select().single();
        if(pe||!prog) throw new Error(pe?.message||'Error creando programación');
        const{data:nuevaAct,error:ae}=await supabase.from('actividades_programadas').insert({
          programacion_id:prog.id,fecha,usuario_id:user.id,especialidad_id:especialidadId,
          actividad_id:actividadCatId,area_id:areaId,lider_id:liderId,
        }).select().single();
        if(ae||!nuevaAct) throw new Error(ae?.message||'Error creando actividad');
        destino=nuevaAct as Record<string,unknown>;
        setActsDelDia(prev=>[...prev,destino!]);
      } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); return; }
    }
    updatePersona(actIdx,docPersonal,{actividad_real_id:destino!.id as string,asistio:true});
    showToast('ok','Persona reasignada ✓');
  }

  async function guardar(){
    setSaving(true);
    try{
      // Lo ya ligado al reporte del día no se vuelve a guardar (quedaría repetido).
      const todas=grupos.flatMap(g=>g.personas).filter(p=>!p.enviada);
      for(const p of todas){
        if(!p.asistio&&p.conJustificacion&&!p.motivo_ausencia.replace(/^Otro:\s*/,'').trim()){ showToast('err',`Falta el motivo de ausencia de ${p.nombre}`); setSaving(false); return; }
      }
      // Quien asistió tiene que tener dónde almorzar y quién le recibe el almuerzo.
      if((catalogs?.lugares_almuerzo||[]).length){
        const adicMal=grupos.flatMap(g=>g.adicionales).find(a=>!almuerzoCompleto(a)||!(parseInt(a.cantidad,10)>0));
        if(adicMal){
          setMarcarFalta(true);
          showToast('err',`Al personal adicional ${adicMal.descripcion?`«${adicMal.descripcion}» `:''}le falta la cantidad o alguna de las tres listas.`);
          document.getElementById(`adic-${adicMal.uid}`)?.scrollIntoView({behavior:'smooth',block:'center'});
          setSaving(false); return;
        }
        const faltan=todas.filter(p=>p.asistio&&!almuerzoCompleto(p));
        if(faltan.length){
          setMarcarFalta(true);
          showToast('err',`Falta el almuerzo de ${faltan.length} persona${faltan.length>1?'s':''}: ${faltan.slice(0,3).map(p=>p.nombre).join(', ')}${faltan.length>3?'…':''}. Elige Lista 1 · Lugar, Lista 2 · Lugar a detalle y Lista 3 · Quién recibe.`);
          document.getElementById(`alm-${faltan[0].documento_personal}`)?.scrollIntoView({behavior:'smooth',block:'center'});
          setSaving(false); return;
        }
      }
      // Misma persona con dos documentos del catálogo (p. ej. un dígito distinto): avisar antes de guardar.
      {
        const nn=(t:string)=>t.normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toUpperCase();
        const vistos=new Map<string,Set<string>>();
        todas.filter(p=>p.asistio).forEach(p=>{ const k=nn(p.nombre); if(!k) return; if(!vistos.has(k)) vistos.set(k,new Set()); vistos.get(k)!.add(p.documento_personal.trim()); });
        const dobles=[...vistos.entries()].filter(([,d])=>d.size>1);
        if(dobles.length&&!window.confirm(`Ojo: ${dobles.map(([n,d])=>`${n} aparece con ${d.size} documentos (${[...d].join(' y ')})`).join('; ')}. Si es la misma persona, quítala de una de las actividades en Planear: si no, se cuenta dos veces. ¿Guardar de todas formas?`)){ setSaving(false); return; }
      }
      const ahora=new Date().toISOString();
      // La hora del reporte del almuerzo se conserva si no cambió: así "quién reportó primero" no
      // se pierde cada vez que alguien vuelve a guardar la asistencia.
      const enDe=(p:AsistPersonaForm)=>p.asistio?(p.almuerzo_en||ahora):null;
      const actIdsScope=grupos.map(g=>g.actividad_programada_id);
      const conAlm=(catalogs?.lugares_almuerzo||[]).length>0;
      const filas=todas.map(p=>({
        fecha,usuario_id:user.id,personal_id:p.personal_id||null,documento_personal:p.documento_personal,
        actividad_id:p.actividad_real_id,asistio:p.asistio,
        motivo_ausencia:!p.asistio&&p.conJustificacion?p.motivo_ausencia.trim():null,
        novedad:p.novedad.trim()||null,
        reporte_id:null,
        ...(conAlm?{
          almuerzo_lugar1:p.asistio?p.almuerzo_lugar1||null:null,
          almuerzo_lugar2:p.asistio?p.almuerzo_lugar2||null:null,
          almuerzo_recibe_doc:p.asistio?p.almuerzo_recibe_doc||null:null,
          almuerzo_recibe:p.asistio?(receptores.find(r=>r.doc===p.almuerzo_recibe_doc.trim())?.nombre||todas.find(x=>x.documento_personal.trim()===p.almuerzo_recibe_doc.trim())?.nombre||null):null,
          almuerzo_en:enDe(p),
        }:{}),
      }));
      // Reemplazo en la base, en una sola operación: borra lo no enviado de estas actividades y
      // guarda lo nuevo. Antes se hacía desde el teléfono y, si lo anterior lo había guardado otra
      // persona, la base no dejaba borrarlo y la asistencia quedaba repetida.
      const{error:rpcErr}=await supabase.rpc('reemplazar_asistencia',{p_fecha:fecha,p_actividades:actIdsScope,p_filas:filas});
      if(rpcErr){
        const sinFuncion=/reemplazar_asistencia|PGRST202|42883/.test(`${rpcErr.code||''} ${rpcErr.message||''}`);
        if(!sinFuncion) throw rpcErr;
        // Respaldo mientras la función no exista en la base: insertar y luego borrar lo anterior.
        const{data:existentes}=actIdsScope.length?await supabase.from('asistencia_real').select('id')
          .eq('fecha',fecha).in('actividad_id',actIdsScope).is('reporte_id',null).lte('created_at',noCacheTs()):{data:[]};
        const idsAnteriores=(existentes||[]).map(r=>r.id as string);
        if(filas.length){ const{error:insErr}=await supabase.from('asistencia_real').insert(filas); if(insErr) throw insErr; }
        if(idsAnteriores.length){
          const{data:borr}=await supabase.from('asistencia_real').delete().in('id',idsAnteriores).select('id');
          if((borr||[]).length<idsAnteriores.length) showToast('err','Ojo: parte de la asistencia anterior la guardó otra persona y no se pudo reemplazar. Avisa al administrador.');
        }
      }
      if((catalogs?.lugares_almuerzo||[]).length&&actIdsScope.length){
        const filasAdic=grupos.flatMap(g=>g.adicionales.map(a=>({actividad_id:g.actividad_programada_id,descripcion:a.descripcion.trim(),cantidad:parseInt(a.cantidad,10)||1,
          almuerzo_lugar1:a.almuerzo_lugar1,almuerzo_lugar2:a.almuerzo_lugar2,almuerzo_recibe_doc:a.almuerzo_recibe_doc,
          almuerzo_recibe:receptores.find(r=>r.doc===a.almuerzo_recibe_doc.trim())?.nombre||null,almuerzo_en:a.almuerzo_en||ahora})));
        const{error:adErr}=await supabase.rpc('guardar_almuerzos_adicionales',{p_fecha:fecha,p_actividades:actIdsScope,p_filas:filasAdic});
        if(adErr){ showToast('err',`Asistencia guardada, pero no el personal adicional del almuerzo: ${adErr.message}`); load(); return; }
      }
      showToast('ok','Asistencia guardada ✓');
      load();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error guardando'); }
    finally{ setSaving(false); }
  }

  async function fetchAsistenciaDia(){
    const{data:acts,error:actsErr}=await supabase.from('actividades_programadas').select('*').eq('fecha',fecha).lte('created_at',noCacheTs());
    if(actsErr){ showToast('err',`Error cargando actividades: ${actsErr.message}`); return null; }
    const actsArr=(acts||[]) as Record<string,unknown>[];
    // No se corta si no hay nada planeado ese día: la matriz siempre muestra el catálogo completo
    // de actividades (en blanco donde no hubo planeación), así que se sigue de largo con 0 actos.
    const{data:asist,error:asistErr}=await supabase.from('asistencia_real').select('*').eq('fecha',fecha).lte('created_at',noCacheTs());
    if(asistErr){ showToast('err',`Error cargando asistencia: ${asistErr.message}`); return null; }
    const asistArr=(asist||[]) as Record<string,unknown>[];
    const personalIds=[...new Set(asistArr.map(a=>a.personal_id as string).filter(Boolean))];
    let personalMap:Record<string,{nombre:string;cargo_es:string}>={};
    if(personalIds.length){
      const{data:pers,error:persErr}=await supabase.from('personal').select('id,nombre,cargo_es').in('id',personalIds);
      if(persErr) showToast('err',`Error cargando personal: ${persErr.message}`);
      (pers||[]).forEach((p:Record<string,unknown>)=>{personalMap[p.id as string]={nombre:p.nombre as string,cargo_es:p.cargo_es as string};});
    }
    return{actsArr,asistArr,personalMap};
  }

  async function descargarExcelDia(){
    if(!catalogs) return;
    setExporting(true);
    try{
      const d=await fetchAsistenciaDia(); if(!d) return;
      const rep=buildReporteAsistDia(d.actsArr,d.asistArr,d.personalMap,catalogs,espId);
      const wb=new ExcelJS.Workbook();
      buildAsistenciaDiariaSheet(wb,'Asistencia',rep,fecha,residente,coordinador);
      await descargarWorkbook(wb,`Reporte_personal_diario_${fecha}.xlsx`);
      showToast('ok','Excel descargado');
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setExporting(false); }
  }

  async function imprimirDia(){
    if(!catalogs) return;
    // La ventana se abre YA, de forma síncrona dentro del click — si se abre después de un
    // await, la mayoría de navegadores bloquean el popup sin avisar (así se veía "no pasa nada").
    const win=window.open('','_blank');
    if(!win){ showToast('err','El navegador bloqueó la ventana. Permite pop-ups para este sitio e inténtalo de nuevo.'); return; }
    win.document.write('<p style="font-family:sans-serif;padding:20px;color:#64748b">Generando reporte…</p>');
    setExporting(true);
    try{
      const d=await fetchAsistenciaDia();
      if(!d){ win.close(); return; }
      const rep=buildReporteAsistDia(d.actsArr,d.asistArr,d.personalMap,catalogs,espId);
      imprimirAsistenciaDia(win,rep,fecha,residente,coordinador);
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); win.close(); }
    finally{ setExporting(false); }
  }

  /** Consolidado de almuerzos del día, de TODAS las especialidades. */
  async function consolidadoAlmuerzos(){
    if(!catalogs) return null;
    const d=await fetchAsistenciaDia(); if(!d) return null;
    const nombres=new Map<string,string>();
    catalogs.personal.forEach(p=>nombres.set(p.documento.trim(),p.nombre.trim()));
    catalogs.lideres.forEach(l=>nombres.set(l.documento.trim(),l.nombre.trim()));
    const espDeAct=new Map<string,string>();
    d.actsArr.forEach(a=>{ const e=catalogs.especialidades_actividades.find(x=>x.id===a.especialidad_id as string); espDeAct.set(a.id as string,e?.especialidad_es||''); });
    const porDoc=new Map<string,string>();
    d.asistArr.forEach(a=>{ const pid=a.personal_id as string; if(pid&&d.personalMap[pid]) porDoc.set(String(a.documento_personal).trim(),d.personalMap[pid].nombre); });
    const{data:adic,error:adErr}=await supabase.from('almuerzos_adicionales').select('*').eq('fecha',fecha).lte('created_at',noCacheTs());
    if(adErr) showToast('err',`No se pudo cargar el personal adicional: ${adErr.message}`);
    return consolidarAlmuerzos(fecha,d.asistArr as unknown as FilaAsistAlmuerzo[],catalogs.lugares_almuerzo||[],
      doc=>porDoc.get(doc.trim())||nombres.get(doc.trim())||doc, f=>espDeAct.get(f.actividad_id||'')||'', (adic||[]) as AlmuerzoAdicional[],
      f=>!f.actividad_id||espDeAct.has(f.actividad_id));
  }
  async function imprimirAlmuerzos(){
    const win=window.open('','_blank');
    if(!win){ showToast('err','El navegador bloqueó la ventana. Permite pop-ups para este sitio e inténtalo de nuevo.'); return; }
    win.document.write('<p style="font-family:sans-serif;padding:20px;color:#64748b">Generando reporte de almuerzos…</p>');
    setExporting(true);
    try{
      const c=await consolidadoAlmuerzos(); if(!c){ win.close(); return; }
      win.document.open(); win.document.write(htmlAlmuerzos(c,PROYECTO_NOMBRE)); win.document.close();
      setTimeout(()=>{ try{ win.focus(); win.print(); }catch{} },400);
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); win.close(); }
    finally{ setExporting(false); }
  }
  async function excelAlm(){
    setExporting(true);
    try{
      const c=await consolidadoAlmuerzos(); if(!c) return;
      const url=URL.createObjectURL(await excelAlmuerzos(c));
      const a=document.createElement('a'); a.href=url; a.download=`Almuerzos_${fecha}.xlsx`; document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url);
      showToast('ok',`Almuerzos: ${c.total} en ${c.grupos.length} lugares`);
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setExporting(false); }
  }

  if(!catalogs) return <div className="card p-6 text-center text-slate-500">Cargando…</div>;

  return(
    <div className="space-y-4">
      <div className="card p-4">
        <div className="flex items-center justify-between gap-2 mb-3"><b>Reportes del día</b><span className="text-xs text-slate-500">{fecha} · todas las especialidades</span></div>
        <div className="grid sm:grid-cols-2 gap-3">
          {([['asis','📋','Reporte de asistencia','Distribución del personal por actividad y cargo',imprimirDia,descargarExcelDia],
             ...((catalogs.lugares_almuerzo||[]).length?[['alm','🍽️','Reporte de almuerzos','Dónde come cada quien, quién recibe y quiénes no tienen almuerzo',imprimirAlmuerzos,excelAlm]]:[])] as [string,string,string,string,()=>void,()=>void][]).map(([k,ic,t,d,pdf,xls])=>(
            <div key={k} className={`rounded-xl border p-3 ${k==='alm'?'border-amber-300 bg-amber-50':'border-linea bg-fondo'}`}>
              <button type="button" className="w-full text-left" onClick={()=>setMenuRep(m=>m===k?null:k)} aria-expanded={menuRep===k}>
                <span className="flex items-center gap-2 font-bold"><span className="text-xl">{ic}</span>{t}<span className="ml-auto text-xs text-marca">{menuRep===k?'Cerrar':'Descargar ▾'}</span></span>
                <span className="block text-xs text-slate-500 mt-0.5">{d}</span>
              </button>
              {menuRep===k&&<div className="flex gap-2 mt-3">
                <button className="btn-primary flex-1 text-sm" disabled={exporting} onClick={()=>{setMenuRep(null);pdf();}}>PDF</button>
                <button className="btn-secondary flex-1 text-sm" disabled={exporting} onClick={()=>{setMenuRep(null);xls();}}>{exporting?'Generando…':'Excel'}</button>
              </div>}
            </div>
          ))}
        </div>
      </div>
      <div className="card p-4 flex flex-col sm:flex-row gap-3 items-end justify-between flex-wrap">
        <div className="flex-1 min-w-[160px]"><label className="label">Fecha</label><input type="date" className="input" value={fecha} onChange={e=>setFecha(e.target.value)}/></div>
        <div className="flex-1 min-w-[180px]">
          <label className="label">Especialidad a reportar</label>
          <select className="select" value={espId} disabled={bloquearEsp} onChange={e=>setEspId(e.target.value)}>
            <option value="">Todas las especialidades</option>
            {espList.map(e=><option key={e.id} value={e.id}>{e.especialidad_es}</option>)}
          </select>
        </div>
        <div className="flex items-end gap-2 flex-wrap">
          <div><label className="label">Residente Ambiental</label><input className="input text-sm w-40" placeholder="Nombre" value={residente} onChange={e=>setResidente(e.target.value)}/></div>
          <div><label className="label">Coordinador Ambiental</label><input className="input text-sm w-40" placeholder="Nombre" value={coordinador} onChange={e=>setCoordinador(e.target.value)}/></div>
        </div>
      </div>
      <p className="text-xs text-slate-500 -mt-2">
        Marca aquí la asistencia de {espId?'esta especialidad':'todas las especialidades'} para el día — no solo lo que tú planeaste. Útil para cubrir a alguien que no pueda reportar.
      </p>

      {!loading&&grupos.length>0&&<ResumenAsistenciaHoy grupos={grupos} catalogs={catalogs} fecha={fecha} todas={!espId}/>}

      {loading&&<div className="card p-6 text-center text-slate-500">Cargando…</div>}
      {!loading&&!grupos.length&&(
        <div className="card p-6 text-center text-slate-500">
          No hay actividades planeadas para el {fecha}{espId?' en esta especialidad':''}.
          <div className="mt-2"><button className="text-sm text-blue-600 underline" onClick={()=>setView('planear')}>Ir a Planear</button></div>
        </div>
      )}

      {grupos.map((g,gi)=>(
        <div key={g.actividad_programada_id} className="card p-0 overflow-hidden">
          <div className="px-4 py-3 bg-[#003b7a] text-white">
            <div className="font-semibold">{g.actividad_es}</div>
            <div className="text-xs text-blue-100">{g.area_es} · Líder: {g.lider_nombre}{g.lider_cargo?` (${g.lider_cargo})`:''}</div>
          </div>
          <div className="p-4 space-y-2">
            {!g.personas.length&&<div className="text-sm text-slate-400 italic">Sin personal planeado</div>}
            {(catalogs.lugares_almuerzo||[]).length>0&&g.personas.some(p=>p.asistio)&&(()=>{
              const v=grupoAlm[g.actividad_programada_id]||{almuerzo_lugar1:'',almuerzo_lugar2:'',almuerzo_recibe_doc:''};
              const listos=g.personas.filter(p=>p.asistio&&almuerzoCompleto(p)).length, total=g.personas.filter(p=>p.asistio).length;
              return <div className="rounded-xl border border-amber-300 bg-amber-50 p-3 space-y-2">
                <div className="flex items-center justify-between gap-2 flex-wrap">
                  <b className="text-sm text-amber-800">🍽️ Almuerzo de todo el grupo</b>
                  <span className={`text-xs font-semibold ${listos===total?'text-emerald-700':'text-amber-700'}`}>{listos} de {total} con almuerzo</span>
                </div>
                <CamposAlmuerzo v={v} onChange={pt=>setGrupoAlm(x=>({...x,[g.actividad_programada_id]:{...v,...pt}}))} lugares={catalogs.lugares_almuerzo||[]} receptores={receptores}
                  cercanos={g.personas.filter(x=>x.asistio).map(x=>({doc:x.documento_personal.trim(),nombre:x.nombre}))} marcarFalta={false}/>
                <button className="btn-secondary text-xs w-full sm:w-auto" onClick={()=>aplicarAlmuerzoGrupo(gi)}>Aplicar a los {total} que asistieron</button>
                <p className="text-[11px] text-amber-800/80">Si alguien come en otro sitio, cámbialo en su fila.</p>
                {g.adicionales.map(a=>{
                  const falta=marcarFalta&&(!almuerzoCompleto(a)||!(parseInt(a.cantidad,10)>0));
                  const upd=(pt:Partial<AdicionalForm>)=>setAdicionales(gi,l=>l.map(x=>x.uid===a.uid?{...x,...pt,...(('almuerzo_lugar1' in pt||'almuerzo_lugar2' in pt||'almuerzo_recibe_doc' in pt)?{almuerzo_en:undefined}:{})}:x));
                  return <div key={a.uid} id={`adic-${a.uid}`} className={`rounded-lg border bg-white p-2 space-y-2 ${falta?'border-rose-500':'border-amber-200'}`}>
                    <div className="flex items-end gap-2">
                      <label className="flex-1 min-w-0"><span className="block text-[11px] font-bold text-slate-600 mb-0.5">Personal adicional</span>
                        <input className="input text-sm" placeholder="Ej.: Conductores volquetas" value={a.descripcion} onChange={e=>upd({descripcion:e.target.value})}/></label>
                      <label className="w-20"><span className="block text-[11px] font-bold text-slate-600 mb-0.5">Cantidad</span>
                        <input className={`input text-sm tabular-nums ${falta&&!(parseInt(a.cantidad,10)>0)?'!border-rose-500':''}`} inputMode="numeric" value={a.cantidad} onChange={e=>upd({cantidad:e.target.value.replace(/\D/g,'').slice(0,3)})}/></label>
                      <button type="button" className="text-xs font-semibold text-rose-600 px-2 py-2" onClick={()=>setAdicionales(gi,l=>l.filter(x=>x.uid!==a.uid))} aria-label="Quitar personal adicional">Quitar</button>
                    </div>
                    <CamposAlmuerzo v={a} onChange={upd} lugares={catalogs.lugares_almuerzo||[]} receptores={receptores}
                      cercanos={g.personas.filter(x=>x.asistio).map(x=>({doc:x.documento_personal.trim(),nombre:x.nombre}))} marcarFalta={marcarFalta}/>
                  </div>;
                })}
                <button type="button" className="btn-secondary text-xs w-full border-dashed" onClick={()=>agregarAdicional(gi)}>＋ Agregar más personal para almuerzo</button>
                <p className="text-[11px] text-amber-800/80">Para personal que no está en la planeación (ej.: conductores de volquetas asignadas). Suma en el reporte de almuerzos, no en la asistencia.</p>
              </div>;
            })()}
            {g.personas.map(p=>(
              <PersonaAsistRow key={p.documento_personal} persona={p} actsDelDia={actsDelDia} catalogs={catalogs}
                onChange={patch=>updatePersona(gi,p.documento_personal,('almuerzo_lugar1' in patch||'almuerzo_lugar2' in patch||'almuerzo_recibe_doc' in patch)?{...patch,almuerzo_en:undefined}:patch)}
                receptores={receptores} marcarFalta={marcarFalta}
                cercanos={g.personas.filter(x=>x.asistio).map(x=>({doc:x.documento_personal.trim(),nombre:x.nombre}))}
                onReasignar={(espId,actCatId,liderId,areaId)=>reasignar(gi,p.documento_personal,espId,actCatId,liderId,areaId)}/>
            ))}
          </div>
        </div>
      ))}

      {!!grupos.length&&<button className="btn-primary" disabled={saving} onClick={guardar}>{saving?'Guardando…':'💾 Guardar asistencia'}</button>}
    </div>
  );
}

// ── REPORTE DIARIO ────────────────────────────────────────────────
function ReporteModule({user,catalogs,maquinaria,configActs,showToast,setView,espInicial='',bloquearEsp=false}:{
  user:Profile; catalogs:Catalogs|null; maquinaria:Maq[];
  configActs:ConfigAct[]; showToast:(k:'ok'|'err'|'info',m:string)=>void; setView:(v:AppView)=>void; espInicial?:string; bloquearEsp?:boolean;
}){
  const[step,setStep]=useState(1);
  const[fecha,setFecha]=useState(today());
  const[espId,setEspId]=useState((espInicial!==TODAS&&espInicial)||user.especialidad_id||'');
  const[jornadaHrs,setJornadaHrs]=useState(9);
  const[clima,setClima]=useState('despejado');
  const[susps,setSusps]=useState<SuspItem[]>([]);
  const[charla,setCharla]=useState(true);
  const[charlaTema,setCharlaTema]=useState('');
  const[asistencia,setAsistencia]=useState<AsistItem[]>([]);
  const[maqDia,setMaqDia]=useState<{uid:string;maquinaria_id:string;nombre:string;uso:'si'|'no'|null;planeada:boolean;es_adicional:boolean;parcial:boolean;hora_inicio:string;hora_fin:string;tiene_novedad:boolean;novedad:string}[]>([]);
  const[suspPorActividad,setSuspPorActividad]=useState<SuspActividad[]>([]);
  const[actReps,setActReps]=useState<ActRep[]>([]);
  const[incidente,setIncidente]=useState({tipo:'sin_novedad',descripcion:'',medidas:''});
  const[notaBit,setNotaBit]=useState('');
  const[saving,setSaving]=useState(false);
  const[solicitudOk,setSolicitudOk]=useState(false);
  const[itemDbs,setItemDbs]=useState<Record<string,{db:ItemDatabase;items:ItemDB[]}>>({}); // keyed by config_actividad_id
  const[itemDbSearch,setItemDbSearch]=useState<Record<string,string>>({});
  const[actAdicionales,setActAdicionales]=useState<ActAdicItem[]>([]);
  const[catAdicionales,setCatAdicionales]=useState<ActAdicCat[]>([]);
  const[mostrarFormAdicional,setMostrarFormAdicional]=useState(false);
  const[nuevaAdicionalNombre,setNuevaAdicionalNombre]=useState('');
  const[nuevaAdicionalDesc,setNuevaAdicionalDesc]=useState('');

  const horasClima=useMemo(()=>horasLost(susps),[susps]);
  const horasReal=Math.max(0,jornadaHrs-horasClima);
  const esDiaAnt=fecha<today();
  const STEPS=['Encabezado','Condiciones','Charla','Asistencia','Maquinaria','Avance','Seguridad','Enviar'];

  // ── Borrador en el teléfono ──
  // Todo lo que se escribe se guarda en el teléfono mientras se llena. Si la app se cierra,
  // se recarga o se acaba la batería, al volver se recupera donde se quedó.
  const espNombre=catalogs?.especialidades_actividades.find(e=>e.id===espId)?.especialidad_es||espId;
  const claveBorrador=`pds360:reporte:${user.id}:${fecha}:${normKey(espNombre)}`;
  type Borrador={step:number;jornadaHrs:number;clima:string;susps:SuspItem[];charla:boolean;charlaTema:string;maqDia:typeof maqDia;
    suspPorActividad:SuspActividad[];actReps:ActRep[];incidente:typeof incidente;notaBit:string;actAdicionales:ActAdicItem[];t:number};
  const borradorRef=useRef<Borrador|null>(null);      // borrador pendiente de mezclar con la maquinaria que llega después
  const restauradoPara=useRef('');                     // para qué fecha/especialidad ya se intentó restaurar
  const[borradorInfo,setBorradorInfo]=useState<{restaurado:boolean;guardadoEn:number|null}>({restaurado:false,guardadoEn:null});


  useEffect(()=>{
    if(restauradoPara.current!==claveBorrador) return;
    const id=setTimeout(()=>{
      try{
        const t=Date.now();
        localStorage.setItem(claveBorrador,JSON.stringify({step,jornadaHrs,clima,susps,charla,charlaTema,maqDia,suspPorActividad,actReps,incidente,notaBit,actAdicionales,t}));
        setBorradorInfo(x=>({...x,guardadoEn:t}));
      }catch{/* sin espacio o navegación privada: se sigue sin borrador */}
    },600);
    return()=>clearTimeout(id);
  },[claveBorrador,step,jornadaHrs,clima,susps,charla,charlaTema,maqDia,suspPorActividad,actReps,incidente,notaBit,actAdicionales]);

  function descartarBorrador(){
    if(!window.confirm('¿Borrar lo que llevabas de este reporte y empezar de nuevo?')) return;
    try{ localStorage.removeItem(claveBorrador); }catch{}
    borradorRef.current=null;
    setStep(1); setJornadaHrs(9); setClima('despejado'); setSusps([]); setCharla(true); setCharlaTema('');
    setSuspPorActividad([]); setIncidente({tipo:'sin_novedad',descripcion:'',medidas:''}); setNotaBit(''); setActAdicionales([]);
    setActReps(a=>a.map(x=>({...x,areas:[{uid:gid(),area_id:'',cantidad:''}],descripcion_cualitativa:'',observacion_es:'',items_seleccionados:[]})));
    setMaqDia(m=>m.filter(x=>x.planeada).map(x=>({...x,uso:null,parcial:false,hora_inicio:'',hora_fin:'',tiene_novedad:false,novedad:''})));
    setBorradorInfo({restaurado:false,guardadoEn:null});
  }

  useEffect(()=>{
    if(!fecha||!espId) return;
    if(esDiaAnt){
      supabase.from('solicitudes_reporte_pasado').select('*')
        .eq('tecnico_id',user.id).eq('fecha_reporte',fecha).eq('estado','aprobado').maybeSingle()
        .then(({data})=>setSolicitudOk(!!data));
    } else { setSolicitudOk(false); }
    (async()=>{
      // La asistencia ya NO se captura aquí: se lee de solo lectura lo que ya se guardó en el
      // módulo "Asistencia" (asistencia_real con reporte_id todavía null = pendiente de reporte).
      // Ya no se filtra por usuario_id: desde que Asistencia se marca por especialidad (no por
      // "mis propias actividades"), quien la haya reportado puede ser otra persona cubriendo — el
      // Reporte debe ver esos datos igual, no solo los que él mismo guardó.
      const espRow=catalogs?.especialidades_actividades.find(e=>e.id===espId);
      const espName=(espRow?.especialidad_es||'').trim().toLowerCase();
      const espIdsArr=espName&&catalogs?catalogs.especialidades_actividades.filter(e=>(e.especialidad_es||'').trim().toLowerCase()===espName).map(e=>e.id):[espId];
      const espIds=new Set(espIdsArr.length?espIdsArr:[espId]);
      const{data:actsEsp}=await supabase.from('actividades_programadas').select('id,especialidad_id,actividad_id,lider_id')
        .eq('fecha',fecha).in('especialidad_id',espIdsArr.length?espIdsArr:[espId]).lte('created_at',noCacheTs());
      const actsEspArr=(actsEsp||[]) as Record<string,unknown>[];
      if(!actsEspArr.length){ setAsistencia([]); return; }
      const actIdsEsp=actsEspArr.map(a=>a.id as string);
      const{data:asistRows}=await supabase.from('asistencia_real').select('*')
        .eq('fecha',fecha).in('actividad_id',actIdsEsp).is('reporte_id',null).lte('created_at',noCacheTs());
      const rows=(asistRows||[]) as Record<string,unknown>[];
      if(!rows.length){ setAsistencia([]); return; }
      const actMap:Record<string,{especialidad_id:string;actividad_id:string}>={};
      actsEspArr.forEach((a:Record<string,unknown>)=>{actMap[a.id as string]={especialidad_id:a.especialidad_id as string,actividad_id:a.actividad_id as string};});
      const filtered=rows.filter(r=>{
        const info=actMap[r.actividad_id as string];
        return info&&espIds.has(info.especialidad_id);
      });
      if(!filtered.length){ setAsistencia([]); return; }
      const docs=[...new Set(filtered.map(r=>r.documento_personal as string))];
      const personalIds=[...new Set(filtered.map(r=>r.personal_id as string))];
      const[{data:pers},{data:paOrig}]=await Promise.all([
        personalIds.length?supabase.from('personal').select('id,nombre,cargo_es').in('id',personalIds):Promise.resolve({data:[]}),
        docs.length?supabase.from('personal_asignado').select('documento_personal,actividad_programada_id').eq('fecha',fecha).in('documento_personal',docs).lte('created_at',noCacheTs()):Promise.resolve({data:[]}),
      ]);
      let personalMap:Record<string,{nombre:string;cargo_es:string}>={};
      (pers||[]).forEach((p:Record<string,unknown>)=>{personalMap[p.id as string]={nombre:p.nombre as string,cargo_es:p.cargo_es as string};});
      const origPorDoc:Record<string,string>={};
      (paOrig||[]).forEach((p:Record<string,unknown>)=>{ if(!origPorDoc[p.documento_personal as string]) origPorDoc[p.documento_personal as string]=p.actividad_programada_id as string; });
      // Los líderes no están en personal_asignado — su actividad "original" es donde figuran como lider_id.
      actsEspArr.forEach(a=>{
        const liderRow=catalogs?.lideres.find(l=>l.id===a.lider_id as string);
        if(liderRow&&!origPorDoc[liderRow.documento]) origPorDoc[liderRow.documento]=a.id as string;
      });
      setAsistencia(filtered.map(r=>{
        const info=personalMap[r.personal_id as string]
          ||(()=>{const l=catalogs?.lideres.find(x=>x.documento===r.documento_personal as string);return l?{nombre:l.nombre,cargo_es:l.cargo_es}:{nombre:r.documento_personal as string,cargo_es:''};})();
        const actInfo=actMap[r.actividad_id as string];
        const actRow=catalogs?.especialidades_actividades.find(e=>e.id===actInfo?.actividad_id);
        const origId=origPorDoc[r.documento_personal as string];
        return {
          personal_id:r.personal_id as string, documento_personal:r.documento_personal as string,
          nombre:info.nombre, cargo_es:info.cargo_es,
          asistio:r.asistio as boolean, motivo_ausencia:(r.motivo_ausencia as string)||'',
          ausencia_parcial:false, hora_ausencia_ini:'', hora_ausencia_fin:'',
          jornada_parcial:false, hora_jornada_ini:'', hora_jornada_fin:'', es_adicional:false,
          asistencia_real_id:r.id as string,
          actividad_es:actRow?.actividad_es||'',
          cambioActividad:!!origId&&origId!==(r.actividad_id as string),
          novedad:(r.novedad as string)||'',
        };
      }));
    })();
  },[fecha,espId,user.id,esDiaAnt,catalogs]);

  useEffect(()=>{
    if(!fecha||!espId) return;
    async function loadMaqPlaneada(){
      const espRow=catalogs?.especialidades_actividades.find(e=>e.id===espId);
      const espName=(espRow?.especialidad_es||'').trim().toLowerCase();
      const espIds=espName&&catalogs?catalogs.especialidades_actividades.filter(e=>(e.especialidad_es||'').trim().toLowerCase()===espName).map(e=>e.id):[espId];
      const{data:plans}=await supabase.from('actividades_programadas').select('maquinaria_ids').eq('fecha',fecha).in('especialidad_id',espIds.length?espIds:[espId]);
      const allIds=[...new Set((plans||[]).flatMap(p=>(p.maquinaria_ids||[]) as string[]))];
      if(allIds.length){
        const{data:maqRows}=await supabase.from('maquinaria').select('*').in('id',allIds);
        const base=(maqRows||[]).map(m=>({uid:gid(),maquinaria_id:m.id as string,nombre:(m.nombre as string)||`${m.item_id as string} (${m.tipo as string})`,uso:null as 'si'|'no'|null,planeada:true,es_adicional:false,parcial:false,hora_inicio:'',hora_fin:'',tiene_novedad:false,novedad:''}));
        const previa=borradorRef.current?.maqDia||[];
        setMaqDia([...base.map(m=>({...m,...(previa.find(p=>p.maquinaria_id===m.maquinaria_id&&p.planeada)||{}),uid:m.uid})),...previa.filter(p=>p.es_adicional)]);
      } else {
        setMaqDia([]);
      }
    }
    loadMaqPlaneada();
  },[fecha,espId,catalogs]);

  useEffect(()=>{
    if(!catalogs||!espId) return;
    const espRow=catalogs.especialidades_actividades.find(e=>e.id===espId);
    if(!espRow) return;
    const t=(espRow.especialidad_es||'').trim().toLowerCase();
    const acts=catalogs.especialidades_actividades.filter(e=>(e.especialidad_es||'').trim().toLowerCase()===t&&e.activo!==false);
    setActReps(acts.map(a=>({uid:gid(),actividad_id:a.id,areas:[{uid:gid(),area_id:'',cantidad:''}],descripcion_cualitativa:'',observacion_es:'',items_seleccionados:[]})));
    setSuspPorActividad([]);
    setActAdicionales([]);
    setMaqDia([]);
  },[catalogs,espId]);

  // Restaurar el borrador: va DESPUÉS del efecto que reinicia el formulario al cambiar de especialidad.
  useEffect(()=>{
    if(!catalogs||!espId||!fecha) return;
    restauradoPara.current='';
    borradorRef.current=null;
    let b:Borrador|null=null;
    try{ const crudo=localStorage.getItem(claveBorrador); if(crudo) b=JSON.parse(crudo) as Borrador; }catch{ b=null; }
    const conDatos=!!b&&(b.step>1||b.susps.length>0||!!b.charlaTema||!!b.notaBit||b.actAdicionales.length>0||b.incidente.tipo!=='sin_novedad'
      ||b.actReps.some(a=>a.descripcion_cualitativa||a.observacion_es||a.items_seleccionados.length||a.areas.some(x=>x.cantidad||x.area_id)));
    if(b&&conDatos){
      borradorRef.current=b;
      // Restaurar un borrador guardado en el teléfono es justamente sincronizar desde un sistema externo.
      // eslint-disable-next-line react-hooks/set-state-in-effect
      setStep(b.step); setJornadaHrs(b.jornadaHrs); setClima(b.clima); setSusps(b.susps); setCharla(b.charla); setCharlaTema(b.charlaTema);
      setSuspPorActividad(b.suspPorActividad); if(b.actReps.length) setActReps(b.actReps); setIncidente(b.incidente); setNotaBit(b.notaBit);
      setActAdicionales(b.actAdicionales);
      setBorradorInfo({restaurado:true,guardadoEn:b.t});
    } else {
      setBorradorInfo({restaurado:false,guardadoEn:null});
    }
    // Se habilita el guardado después de que los efectos de arriba reinician el formulario.
    const id=setTimeout(()=>{restauradoPara.current=claveBorrador;},0);
    return()=>clearTimeout(id);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[catalogs,espId,fecha]);

  useEffect(()=>{
    if(step!==6) return;
    supabase.from('actividades_adicionales_catalogo').select('*').eq('activo',true).order('veces_usada',{ascending:false}).limit(50)
      .then(({data})=>{ if(data) setCatAdicionales(data as ActAdicCat[]); });
    const cfgsConItems=configActs.filter(c=>c.tiene_items_unicos);
    if(!cfgsConItems.length) return;
    cfgsConItems.forEach(async(cfg)=>{
      if(itemDbs[cfg.id]) return; // ya cargado
      try{
        const{data:dbs}=await supabase.from('item_databases').select('*').eq('config_actividad_id',cfg.id).eq('activo',true);
        if(!dbs?.length) return;
        const db=dbs[0] as ItemDatabase;
        const{data:items}=await supabase.from('items_database').select('*').eq('database_id',db.id);
        setItemDbs(prev=>({...prev,[cfg.id]:{db,items:(items||[]) as ItemDB[]}}));
      } catch{}
    });
  // eslint-disable-next-line react-hooks/exhaustive-deps
  },[step]);

  async function submit(){
    if(!fecha||!espId){showToast('err','Falta fecha o especialidad');return;}
    if(esDiaAnt&&!solicitudOk&&user.rol!=='admin'){showToast('err','Necesitas aprobación para reportar día anterior. Ve a Solicitudes.');return;}
    if(!asistencia.length){
      const espRow=catalogs?.especialidades_actividades.find(e=>e.id===espId);
      const espName=(espRow?.especialidad_es||'').trim().toLowerCase();
      const espIdsChk=espName&&catalogs?catalogs.especialidades_actividades.filter(e=>(e.especialidad_es||'').trim().toLowerCase()===espName).map(e=>e.id):[espId];
      // noCacheTs(): aquí importa doble — si sirve un count viejo de 0, dejaría enviar el reporte
      // sin haber completado Asistencia.
      const{count}=await supabase.from('actividades_programadas').select('id',{count:'exact',head:true}).eq('fecha',fecha).in('especialidad_id',espIdsChk.length?espIdsChk:[espId]).lte('created_at',noCacheTs());
      if((count||0)>0){
        showToast('err','Hay actividades planeadas sin asistencia registrada. Completa "Asistencia" primero.');
        return;
      }
    }
    setSaving(true);
    let rid:string|null=null;
    let avisoAsis='';
    try{
      const{data:existingRaw}=await supabase.from('reportes_avance').select('id')
        .eq('fecha',fecha).eq('usuario_id',user.id).eq('especialidad_id',espId).in('estado',['borrador','aprobado']);
      // Un reporte rechazado se queda en estado 'borrador' para siempre (la base no admite
      // 'rechazado' en reportes_avance) — sin este filtro, un técnico nunca podría reenviar
      // el reporte del mismo día/especialidad después de que se lo rechazaran.
      const existing=await excluirRechazados(existingRaw as{id:string}[]|null);
      if(existing.length){
        showToast('err','Ya existe un reporte tuyo para esta fecha y especialidad. Si necesitas corregirlo, pide a un líder o admin.');
        return;
      }

      const{data:rep,error:re}=await supabase.from('reportes_avance').insert({
        fecha,usuario_id:user.id,usuario_nombre:user.nombre,especialidad_id:espId,
        jornada_horas:jornadaHrs,clima,charla_preturno:charla,charla_tema:charlaTema,estado:'borrador',
      }).select().single();
      if(re||!rep) throw new Error(re?.message||'Error');
      rid=rep.id as string;
      const errores:string[]=[];

      const batchRes=await Promise.all([
        susps.length?supabase.from('suspensiones_clima').insert(susps.map(s=>({
          reporte_id:rid,fecha,usuario_id:user.id,
          hora_inicio:s.hora_inicio||null,hora_fin:s.hora_fin||null,
          horas_perdidas:horasLost([s]),
          descripcion:`[${s.tipo_susp}${s.tipo_susp==='otro'?': '+s.otro_desc:''}] ${s.descripcion}`,
        }))):Promise.resolve(null),
        // La asistencia ya no se inserta acá: viene pre-cargada (solo lectura) desde el módulo
        // Asistencia. Acá solo "finalizamos" esas filas: les asignamos este reporte_id y calculamos
        // horas_trabajadas con la jornada de hoy (Asistencia no conoce la jornada todavía).
        (async()=>{
          if(!asistencia.length) return{error:null};
          let idsPresentes=asistencia.filter(a=>a.asistio&&a.asistencia_real_id).map(a=>a.asistencia_real_id!);
          let idsAusentes=asistencia.filter(a=>!a.asistio&&a.asistencia_real_id).map(a=>a.asistencia_real_id!);
          // Si alguien volvió a guardar la asistencia mientras se llenaba el reporte, las filas
          // cambiaron: se toman las actuales de la especialidad para no dejar ninguna sin ligar.
          {
            const espRow=catalogs?.especialidades_actividades.find(e=>e.id===espId);
            const espName=(espRow?.especialidad_es||'').trim().toLowerCase();
            const espIdsArr=espName&&catalogs?catalogs.especialidades_actividades.filter(e=>(e.especialidad_es||'').trim().toLowerCase()===espName).map(e=>e.id):[espId];
            const{data:actsAhora}=await supabase.from('actividades_programadas').select('id').eq('fecha',fecha).in('especialidad_id',espIdsArr.length?espIdsArr:[espId]).lte('created_at',noCacheTs());
            const idsAct=(actsAhora||[]).map(x=>x.id as string);
            if(idsAct.length){
              const{data:filasAhora,error:fe}=await supabase.from('asistencia_real').select('id,asistio').eq('fecha',fecha).in('actividad_id',idsAct).is('reporte_id',null).lte('created_at',noCacheTs());
              if(!fe&&(filasAhora||[]).length){
                idsPresentes=(filasAhora||[]).filter(x=>x.asistio).map(x=>x.id as string);
                idsAusentes=(filasAhora||[]).filter(x=>!x.asistio).map(x=>x.id as string);
              }
            }
          }
          // Se liga desde la base (vincular_asistencia): así también queda ligada la asistencia que
          // tomó otra persona de la especialidad, y se sabe si alguna fila no se pudo ligar.
          const{data:n,error}=await supabase.rpc('vincular_asistencia',{p_reporte:rid,p_presentes:idsPresentes,p_ausentes:idsAusentes,p_horas:horasReal});
          if(error) return{error};
          const esperadas=idsPresentes.length+idsAusentes.length;
          if(typeof n==='number'&&n<esperadas) avisoAsis=`Reporte guardado. Ojo: se ligaron ${n} de ${esperadas} registros de asistencia (los demás ya estaban en otro reporte).`;
          return{error:null};
        })(),
        maqDia.filter(m=>m.uso==='si').length?supabase.from('novedades_maquinaria').insert(
          maqDia.filter(m=>m.uso==='si').map(m=>({
            reporte_id:rid,fecha,usuario_id:user.id,maquinaria_id:m.maquinaria_id,
            descripcion:m.tiene_novedad?m.novedad:'',
            hora_inicio:m.parcial&&m.hora_inicio?m.hora_inicio:null,
            hora_fin:m.parcial&&m.hora_fin?m.hora_fin:null,
            horas_standby:0,es_adicional:m.es_adicional||false,
          }))
        ):Promise.resolve(null),
        incidente.tipo!=='sin_novedad'?supabase.from('incidentes_seg').insert({
          reporte_id:rid,fecha,usuario_id:user.id,
          tipo:incidente.tipo,descripcion:incidente.descripcion,medidas_tomadas:incidente.medidas,
        }):Promise.resolve(null),
        notaBit?supabase.from('bitacora_decisiones').insert({fecha,usuario_id:user.id,descripcion:notaBit,especialidad_id:espId}):Promise.resolve(null),
      ]);
      const batchLabels=['Suspensiones','Asistencia','Maquinaria','Incidente','Bitácora'];
      batchRes.forEach((r,i)=>{ const err=(r as{error?:{message:string}}|null)?.error; if(err) errores.push(`${batchLabels[i]}: ${err.message}`); });

      for(const ar of actReps){
        const cfg=configActs.find(c=>c.actividad_id===ar.actividad_id);
        if(!cfg||cfg.tipo==='D'){
          if(ar.descripcion_cualitativa.trim()){
            const{error:cualErr}=await supabase.from('avance_diario').insert({
              reporte_id:rid,fecha,usuario_id:user.id,actividad_id:ar.actividad_id,
              especialidad_id:espId,cantidad:0,unidad:'cualitativo',
              acumulado_anterior:0,acumulado_total:0,observacion_es:ar.descripcion_cualitativa,
            });
            if(cualErr) errores.push(`Avance cualitativo: ${cualErr.message}`);
          }
          continue;
        }
        if(cfg?.es_medible===false) continue;
        let avanceId:string|null=null;
        for(const area of ar.areas.filter(a=>a.area_id&&parseFloat(a.cantidad)>0)){
          const{data:prev}=await supabase.from('avance_diario').select('cantidad')
            .eq('actividad_id',ar.actividad_id).lte('fecha',fecha);
          const acumPrev=(prev||[]).reduce((s:number,r:Record<string,unknown>)=>s+parseFloat(String(r.cantidad||0)),0);
          const cantidad=parseFloat(area.cantidad);
          const{data:avRow,error:avErr}=await supabase.from('avance_diario').insert({
            reporte_id:rid,fecha,usuario_id:user.id,actividad_id:ar.actividad_id,
            especialidad_id:espId,area_id:area.area_id,cantidad,
            unidad:cfg?.unidad_es||'',acumulado_anterior:acumPrev,acumulado_total:acumPrev+cantidad,
            observacion_es:ar.observacion_es,map_points:area.map_points||[],
          }).select().single();
          if(avErr) errores.push(`Avance: ${avErr.message}`);
          if(avRow&&!avanceId) avanceId=(avRow as Record<string,unknown>).id as string;
        }
        // Guardar ítems seleccionados si la actividad tiene base de datos
        if(cfg?.tiene_items_unicos&&ar.items_seleccionados.length>0&&avanceId){
          const dbEntry=itemDbs[cfg.id];
          if(dbEntry){
            const bloqueoTipo=dbEntry.db.bloqueo_tipo;
            await supabase.from('items_usados').insert(ar.items_seleccionados.map(itemId=>({
              reporte_id:rid,avance_id:avanceId,item_id:itemId,fecha,
            })));
            await supabase.from('items_database').upsert(ar.items_seleccionados.map(itemId=>({
              id:itemId,bloqueado:true,
              bloqueado_fecha:bloqueoTipo==='temporal'?fecha:null,
              bloqueado_en_reporte:rid,
            })));
          }
        }
      }
      if(actAdicionales.length>0){
        const{error:adErr}=await supabase.from('actividades_adicionales_reporte').insert(
          actAdicionales.map(ad=>({reporte_id:rid,catalogo_id:ad.catalogoId||null,nombre:ad.nombre,descripcion_ejecutado:ad.descripcion,fecha,map_points:ad.map_points||[]}))
        );
        if(adErr) errores.push(`Adicionales: ${adErr.message}`);
      }
      // Suspensiones generales (sin actividad)
      // ya se guardan arriba en susps
      // Suspensiones por actividad — guardar en suspensiones_clima con actividad_id
      if(suspPorActividad.length>0){
        const{error:spaErr}=await supabase.from('suspensiones_clima').insert(
          suspPorActividad.map(s=>({
            reporte_id:rid,fecha,usuario_id:user.id,
            actividad_id:s.actividad_id,
            es_general:false,
            tipo_susp:s.tipo,
            otro_desc:s.otro_desc||null,
            hora_inicio:s.parcial&&s.hora_inicio?s.hora_inicio:null,
            hora_fin:s.parcial&&s.hora_fin?s.hora_fin:null,
            horas_perdidas:horasLost([s] as unknown as SuspItem[]),
            descripcion:`[${s.tipo}${s.tipo==='otro'?': '+s.otro_desc:''}] ${s.observacion||''}`,
          }))
        );
        if(spaErr) errores.push(`Suspensiones por actividad: ${spaErr.message}`);
      }

      if(errores.length) throw new Error(errores.join(' | '));

      try{
        const{data:la}=await supabase.from('profiles').select('id').in('rol',['admin','lider']);
        if(la?.length) await supabase.from('notificaciones').insert((la as {id:string}[]).map(x=>({
          usuario_id:x.id,tipo:'reporte_enviado',titulo:'Nuevo reporte enviado',
          mensaje:`${user.nombre} envió su reporte del ${fecha}`,data:{reporte_id:rid},
        })));
      } catch{}
      if(avisoAsis) showToast('info',avisoAsis); else showToast('ok','Reporte enviado ✓');
      setStep(1);
      try{ localStorage.removeItem(claveBorrador); }catch{}
      borradorRef.current=null; setBorradorInfo({restaurado:false,guardadoEn:null});
    } catch(e:unknown){
      // Nada de esto se guarda a medias: si algo falló, borramos el reporte parcial
      // (el cascade se lleva sus hijos) para que reintentar no deje duplicados rotos.
      if(rid) await supabase.from('reportes_avance').delete().eq('id',rid);
      showToast('err','No se guardó el reporte, intenta de nuevo: '+((e as Error)?.message||'Error'));
    }
    finally{ setSaving(false); }
  }

  const asistio=asistencia.filter(a=>a.asistio).length;
  const efic=asistencia.length>0?Math.round((asistio/asistencia.length)*100):100;

  const TIPOS_SUSP=[
    {v:'clima',l:'🌧️ Clima / lluvia'},
    {v:'protesta',l:'🚫 Orden público / protesta'},
    {v:'logistica',l:'🚛 Logística / transporte'},
    {v:'falla_equipo',l:'🔧 Falla de equipo'},
    {v:'decision',l:'📋 Decisión de dirección'},
    {v:'otro',l:'📝 Otro (especificar)'},
  ];

  if(esDiaAnt&&!solicitudOk&&step===1&&user.rol!=='admin'){
    return(
      <div className="card p-6 text-center space-y-4">
        <div className="text-4xl">🔒</div>
        <h3 className="font-bold text-[#003b7a] text-lg">Reporte de día anterior</h3>
        <p className="text-sm text-slate-600">Para reportar un día anterior necesitas autorización del líder o admin.</p>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-left max-w-md mx-auto">
          <div><label className="label">Fecha anterior</label><input type="date" className="input" value={fecha} onChange={e=>setFecha(e.target.value)} max={new Date(Date.now()-86400000).toISOString().split('T')[0]}/></div>
          <div><label className="label">Especialidad</label><select className="select" value={espId} disabled={bloquearEsp} onChange={e=>setEspId(e.target.value)}><option value="">— Seleccionar —</option>{catalogs&&uniqueEsp(catalogs.especialidades_actividades).map(e=><option key={e.id} value={e.id}>{e.especialidad_es}</option>)}</select></div>
        </div>
        <p className="text-xs text-slate-400">Ve a <strong>Solicitudes</strong> para pedir autorización.</p>
      </div>
    );
  }

  return(
    <div className="space-y-4">
      {borradorInfo.restaurado&&(
        <div className="flex flex-wrap items-center gap-x-3 gap-y-1 rounded-2xl bg-marca-claro text-marca px-4 py-3 text-sm">
          <Icono nombre="nube" className="w-5 h-5"/>
          <span className="flex-1 min-w-[12rem]"><b>Recuperamos tu reporte sin terminar.</b> Sigue donde quedaste.</span>
          <button type="button" onClick={descartarBorrador} className="font-semibold underline">Empezar de nuevo</button>
        </div>
      )}
      <div className="card p-3">
        {borradorInfo.guardadoEn&&<div className="flex items-center gap-1.5 text-xs font-semibold text-verde mb-2" aria-live="polite"><Icono nombre="nube" className="w-4 h-4"/>Guardado en el teléfono · {new Date(borradorInfo.guardadoEn).toLocaleTimeString('es-CO',{hour:'2-digit',minute:'2-digit'})}</div>}
        <div className="flex items-center gap-1 overflow-x-auto">
          {STEPS.map((s,i)=>{
            const n=i+1;
            return(
              <div key={n} className="flex items-center gap-1 flex-shrink-0">
                <button onClick={()=>setStep(n)} className={n<step?'step-done':n===step?'step-active':'step-pending'}>{n<step?'✓':n}</button>
                <span className={`text-xs whitespace-nowrap hidden sm:inline ${n===step?'font-semibold text-[#003b7a]':'text-slate-500'}`}>{s}</span>
                {i<STEPS.length-1&&<span className="text-slate-300 mx-1">›</span>}
              </div>
            );
          })}
        </div>
      </div>

      {step===1&&(
        <div className="card p-4 space-y-3">
          <h3 className="font-bold text-[#003b7a]">Paso 1 — Encabezado</h3>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div><label className="label">Fecha</label><input type="date" className="input" value={fecha} onChange={e=>setFecha(e.target.value)}/></div>
            <div><label className="label">Especialidad</label><select className="select" value={espId} disabled={bloquearEsp} onChange={e=>setEspId(e.target.value)}><option value="">— Seleccionar —</option>{catalogs&&uniqueEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false)).map(e=><option key={e.id} value={e.id}>{e.especialidad_es}</option>)}</select></div>
            <div><label className="label">Horas de jornada</label><input type="number" className="input" min={1} max={24} value={jornadaHrs} onChange={e=>setJornadaHrs(parseFloat(e.target.value)||9)}/></div>
          </div>
          <button className="btn-primary" onClick={()=>{if(!fecha||!espId){showToast('err','Completa fecha y especialidad');return;}setStep(2);}}>Siguiente →</button>
        </div>
      )}

      {step===2&&(
        <div className="card p-4 space-y-3">
          <h3 className="font-bold text-[#003b7a]">Paso 2 — Condiciones del día</h3>
          <div className="flex gap-2 flex-wrap">
            {['despejado','nublado','lluvia','tormenta','suspendido'].map(c=>(
              <button key={c} onClick={()=>setClima(c)} className={`text-sm px-3 py-1.5 rounded-full border transition-colors ${clima===c?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-600'}`}>
                {c==='despejado'?'☀️ Despejado':c==='nublado'?'☁️ Nublado':c==='lluvia'?'🌧️ Lluvia':c==='tormenta'?'⛈️ Tormenta':'🚫 Suspendido'}
              </button>
            ))}
          </div>

          <div className="space-y-3">
            {susps.map((s,i)=>(
              <div key={s.uid} className="border border-slate-200 rounded-lg p-3 bg-slate-50 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="text-sm font-medium text-slate-700">Suspensión {i+1}</span>
                  <button className="text-rose-500 text-xs" onClick={()=>setSusps(a=>a.filter(x=>x.uid!==s.uid))}>✕ Eliminar</button>
                </div>
                <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
                  <div><label className="label">Tipo</label>
                    <select className="select" value={s.tipo_susp} onChange={e=>setSusps(a=>a.map((x,j)=>j===i?{...x,tipo_susp:e.target.value}:x))}>
                      {TIPOS_SUSP.map(t=><option key={t.v} value={t.v}>{t.l}</option>)}
                    </select>
                  </div>
                  <div><label className="label">Hora inicio</label><input type="time" className="input" value={s.hora_inicio} onChange={e=>setSusps(a=>a.map((x,j)=>j===i?{...x,hora_inicio:e.target.value}:x))}/></div>
                  <div><label className="label">Hora fin</label><input type="time" className="input" value={s.hora_fin} onChange={e=>setSusps(a=>a.map((x,j)=>j===i?{...x,hora_fin:e.target.value}:x))}/></div>
                </div>
                {s.tipo_susp==='otro'&&<div><label className="label">¿Cuál otro motivo?</label><input className="input" value={s.otro_desc} onChange={e=>setSusps(a=>a.map((x,j)=>j===i?{...x,otro_desc:e.target.value}:x))} placeholder="Describe el motivo…"/></div>}
                <div><label className="label">Descripción adicional (opcional)</label><input className="input" value={s.descripcion} onChange={e=>setSusps(a=>a.map((x,j)=>j===i?{...x,descripcion:e.target.value}:x))} placeholder="Detalles…"/></div>
              </div>
            ))}
          </div>
          <button className="btn-secondary text-xs" onClick={()=>setSusps(a=>[...a,{uid:gid(),tipo_susp:'clima',otro_desc:'',hora_inicio:'',hora_fin:'',descripcion:''}])}>+ Agregar suspensión</button>
          {horasClima>0&&<p className="text-sm text-amber-600">⏱ {horasClima.toFixed(1)}h perdidas → {horasReal.toFixed(1)}h operativas</p>}
          <div className="flex gap-2"><button className="btn-secondary" onClick={()=>setStep(1)}>← Anterior</button><button className="btn-primary" onClick={()=>setStep(3)}>Siguiente →</button></div>
        </div>
      )}

      {step===3&&(
        <div className="card p-4 space-y-3">
          <h3 className="font-bold text-[#003b7a]">Paso 3 — Charla preturno</h3>
          <label className="flex items-center gap-3 cursor-pointer"><input type="checkbox" checked={charla} onChange={e=>setCharla(e.target.checked)} className="w-5 h-5"/><span className="text-sm font-medium">Se realizó la charla preturno</span></label>
          {charla&&<div><label className="label">Tema</label><input className="input" value={charlaTema} onChange={e=>setCharlaTema(e.target.value)} placeholder="Tema de la charla…"/></div>}
          <div className="flex gap-2"><button className="btn-secondary" onClick={()=>setStep(2)}>← Anterior</button><button className="btn-primary" onClick={()=>setStep(4)}>Siguiente →</button></div>
        </div>
      )}

      {step===4&&(
        <div className="card p-4 space-y-3">
          <h3 className="font-bold text-[#003b7a]">Paso 4 — Asistencia real</h3>
          <p className="text-xs text-slate-500 bg-slate-50 border border-slate-200 rounded p-2">
            Esto ya no se llena aquí — se trae de solo lectura desde el módulo <strong>Asistencia</strong>.
            ¿Necesitas corregir algo? Ve a Asistencia mientras el reporte no se haya enviado.
          </p>
          {!!asistencia.length&&(
            <div className="flex gap-4 text-sm flex-wrap">
              <span>Cargado: <strong>{asistencia.length}</strong></span>
              <span className="text-emerald-600">Asistió: <strong>{asistio}</strong></span>
              <span>Cumplimiento: <strong>{efic}%</strong> {sem(efic)}</span>
            </div>
          )}
          {!asistencia.length&&(
            <div className="text-sm text-amber-700 bg-amber-50 border border-amber-200 rounded p-3 flex items-center justify-between gap-2 flex-wrap">
              <span>No hay asistencia registrada para este día/especialidad todavía.</span>
              <button className="btn-secondary text-xs" onClick={()=>setView('asistencia')}>Ir a Asistencia</button>
            </div>
          )}
          <div className="space-y-2">
            {asistencia.map(a=>(
              <div key={a.personal_id} className={`p-3 border rounded-lg ${a.asistio?'border-slate-200':'border-rose-200 bg-rose-50'}`}>
                <div className="flex items-center justify-between gap-3 flex-wrap">
                  <div className="flex-1 min-w-0">
                    <div className={`text-sm font-medium ${a.asistio?'':'text-slate-400 line-through'}`}>{a.nombre}</div>
                    <div className="text-xs text-slate-400">{a.cargo_es}{a.actividad_es?` · ${a.actividad_es}`:''}</div>
                    {a.cambioActividad&&<div className="text-xs text-blue-600 mt-0.5">🔄 Cambio de actividad</div>}
                    {!a.asistio&&a.motivo_ausencia&&<div className="text-xs text-rose-600 mt-0.5">Motivo: {a.motivo_ausencia}</div>}
                    {!a.asistio&&!a.motivo_ausencia&&<div className="text-xs text-rose-500 mt-0.5">Sin justificación</div>}
                    {a.novedad&&<div className="text-xs text-slate-500 mt-0.5">Obs.: {a.novedad}</div>}
                  </div>
                  <span className={`badge ${a.asistio?'bg-emerald-100 text-emerald-700':'bg-rose-100 text-rose-700'}`}>{a.asistio?`Asistió · ${horasReal.toFixed(1)}h`:'No asistió'}</span>
                </div>
              </div>
            ))}
          </div>
          <div className="flex gap-2"><button className="btn-secondary" onClick={()=>setStep(3)}>← Anterior</button><button className="btn-primary" onClick={()=>setStep(5)}>Siguiente →</button></div>
        </div>
      )}

      {step===5&&(
        <div className="card p-4 space-y-3">
          <h3 className="font-bold text-[#003b7a]">🚜 Paso 5 — Maquinaria del día</h3>
          <p className="text-xs text-blue-700 bg-blue-50 border border-blue-200 rounded p-2">Maquinaria asignada en la planeación de hoy. Indica cuál se usó realmente.</p>
          {!maqDia.filter(m=>m.planeada).length&&<p className="text-sm text-amber-600 bg-amber-50 border border-amber-200 rounded p-2">⚠️ No había maquinaria planeada para hoy. Puedes agregar maquinaria adicional abajo.</p>}
          {maqDia.map((m,i)=>(
            <div key={m.uid} className={`border rounded-xl p-4 ${m.es_adicional?'border-amber-200 bg-amber-50':'border-slate-200'}`}>
              <div className="flex items-center justify-between mb-3">
                <div className="font-semibold text-[#003b7a]">{m.nombre}{m.es_adicional&&<span className="ml-2 text-xs text-amber-600 font-normal">★ Adicional</span>}</div>
                {m.es_adicional&&<button className="text-rose-400 text-sm" onClick={()=>setMaqDia(a=>a.filter((_,j)=>j!==i))}>✕ Quitar</button>}
              </div>
              <div className="flex gap-4 mb-2 items-center flex-wrap">
                <span className="text-sm text-slate-600">¿Se usó?</span>
                <label className="flex items-center gap-1 cursor-pointer text-sm">
                  <input type="radio" name={`uso-${m.uid}`} checked={m.uso==='si'} onChange={()=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,uso:'si' as const}:x))}/> Sí
                </label>
                <label className="flex items-center gap-1 cursor-pointer text-sm">
                  <input type="radio" name={`uso-${m.uid}`} checked={m.uso==='no'} onChange={()=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,uso:'no' as const,tiene_novedad:false,parcial:false}:x))}/> No
                </label>
              </div>
              {m.uso==='si'&&(
                <div className="space-y-2 mt-2">
                  <div className="flex gap-4 items-center flex-wrap">
                    <span className="text-sm text-slate-600">Jornada:</span>
                    <label className="flex items-center gap-1 cursor-pointer text-sm">
                      <input type="radio" name={`jorn-${m.uid}`} checked={!m.parcial} onChange={()=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,parcial:false,hora_inicio:'',hora_fin:''}:x))}/> Completa
                    </label>
                    <label className="flex items-center gap-1 cursor-pointer text-sm">
                      <input type="radio" name={`jorn-${m.uid}`} checked={m.parcial} onChange={()=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,parcial:true}:x))}/> Parcial
                    </label>
                    {m.parcial&&<>
                      <input type="time" className="input text-xs w-24" value={m.hora_inicio} onChange={e=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,hora_inicio:e.target.value}:x))} placeholder="Inicio"/>
                      <input type="time" className="input text-xs w-24" value={m.hora_fin} onChange={e=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,hora_fin:e.target.value}:x))} placeholder="Fin"/>
                    </>}
                  </div>
                  <label className="flex items-center gap-2 text-sm">
                    <input type="checkbox" checked={m.tiene_novedad} onChange={e=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,tiene_novedad:e.target.checked}:x))}/>
                    ¿Tiene novedad o standby?
                  </label>
                  {m.tiene_novedad&&(
                    <textarea className="input w-full text-sm" rows={2} placeholder="Describe la novedad de esta máquina…"
                      value={m.novedad} onChange={e=>setMaqDia(a=>a.map((x,j)=>j===i?{...x,novedad:e.target.value}:x))}/>
                  )}
                </div>
              )}
            </div>
          ))}
          <div>
            <label className="label">+ Agregar maquinaria no planeada</label>
            <select className="select" value="" onChange={e=>{
              if(!e.target.value) return;
              const maqRow=maquinaria.find(m=>m.id===e.target.value);
              if(!maqRow||maqDia.some(m=>m.maquinaria_id===maqRow.id)) return;
              setMaqDia(a=>[...a,{uid:gid(),maquinaria_id:maqRow.id,nombre:maqRow.nombre||`${maqRow.item_id} (${maqRow.tipo})`,uso:'si' as const,planeada:false,es_adicional:true,parcial:false,hora_inicio:'',hora_fin:'',tiene_novedad:false,novedad:''}]);
            }}>
              <option value="">— Seleccionar equipo —</option>
              {maquinaria.filter(m=>m.estado==='activo'&&!maqDia.some(x=>x.maquinaria_id===m.id)).map(m=><option key={m.id} value={m.id}>{m.nombre||`${m.item_id} (${m.tipo})`}</option>)}
            </select>
          </div>
          <div className="flex gap-2"><button className="btn-secondary" onClick={()=>setStep(4)}>← Anterior</button><button className="btn-primary" onClick={()=>setStep(6)}>Siguiente →</button></div>
        </div>
      )}

      {step===6&&(
        <div className="card p-4 space-y-4">
          <h3 className="font-bold text-[#003b7a]">Paso 6 — Avance de actividades</h3>
          <p className="text-xs text-blue-700 bg-blue-50 border border-blue-200 rounded p-2">💡 Puedes reportar múltiples áreas por actividad. El personal no se bloquea entre técnicos en el reporte.</p>
          {actReps.map((ar,ai)=>{
            const actRow=catalogs?.especialidades_actividades.find(e=>e.id===ar.actividad_id);
            const cfg=configActs.find(c=>c.actividad_id===ar.actividad_id);

            // Tipo D — Cualitativa
            if(cfg?.tipo==='D') return(
              <div key={ar.uid} className="border border-purple-200 rounded-lg p-3 bg-purple-50">
                <div className="font-medium text-sm text-purple-800 mb-2">{actRow?.actividad_es} <span className="text-xs font-normal">— Actividad cualitativa</span></div>
                <label className="label">Descripción de lo ejecutado hoy</label>
                <textarea className="textarea" rows={3} value={ar.descripcion_cualitativa}
                  onChange={e=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,descripcion_cualitativa:e.target.value}:x))}
                  placeholder="Describe qué se hizo hoy en esta actividad…"/>
              </div>
            );

            if(cfg?.es_medible===false) return(
              <div key={ar.uid} className="border border-slate-200 rounded-lg p-3 bg-slate-50">
                <div className="text-sm text-slate-500">{actRow?.actividad_es} — <em>Actividad no medible</em></div>
              </div>
            );

            if(!cfg) return(
              <div key={ar.uid} className="border border-amber-200 rounded-lg p-3 bg-amber-50">
                <div className="text-sm text-amber-700 mb-2">⚠️ {actRow?.actividad_es} — Aún no configurada por el admin en <strong>Config. Act.</strong> Mientras tanto, describe aquí lo ejecutado para que no se pierda:</div>
                <label className="label">Descripción de lo ejecutado hoy</label>
                <textarea className="textarea" rows={3} value={ar.descripcion_cualitativa}
                  onChange={e=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,descripcion_cualitativa:e.target.value}:x))}
                  placeholder="Describe qué se hizo hoy en esta actividad…"/>
              </div>
            );

            return(
              <div key={ar.uid} className="border border-slate-200 rounded-lg p-3 space-y-3">
                <div className="font-medium text-sm text-[#003b7a]">{actRow?.actividad_es}
                  <span className="ml-2 text-xs text-slate-400">Tipo {cfg.tipo} · {cfg.unidad_es}{cfg.tiene_meta&&cfg.meta_total?` · Meta: ${cfg.meta_total}`:''}</span>
                </div>
                {ar.areas.map((area,areai)=>(
                  <div key={area.uid} className="flex gap-2 items-end flex-wrap bg-slate-50 p-2 rounded border border-slate-100">
                    <div className="flex-1 min-w-[120px]">
                      <label className="label">Área trabajada</label>
                      <select className="select" value={area.area_id}
                        onChange={e=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,areas:x.areas.map((a2,k)=>k===areai?{...a2,area_id:e.target.value}:a2)}:x))}>
                        <option value="">— Área —</option>
                        {(catalogs?.areas||[]).map(a=><option key={a.id} value={a.id}>{a.area_es}</option>)}
                      </select>
                    </div>
                    <div className="w-32">
                      <label className="label">Cantidad ({cfg.unidad_es})</label>
                      <input type="number" className="input" min={0} value={area.cantidad}
                        onChange={e=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,areas:x.areas.map((a2,k)=>k===areai?{...a2,cantidad:e.target.value}:a2)}:x))}/>
                    </div>
                    <div>
                      <label className="label">Ubicación</label>
                      <MapPicker value={area.map_points||[]}
                        onChange={v=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,areas:x.areas.map((a2,k)=>k===areai?{...a2,map_points:v}:a2)}:x))}/>
                    </div>
                    {ar.areas.length>1&&(
                      <button className="btn-ghost text-rose-500 text-xs pb-2"
                        onClick={()=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,areas:x.areas.filter((_,k)=>k!==areai)}:x))}>
                        ✕ Quitar
                      </button>
                    )}
                  </div>
                ))}
                <button className="btn-secondary text-xs"
                  onClick={()=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,areas:[...x.areas,{uid:gid(),area_id:'',cantidad:''}]}:x))}>
                  + Agregar otra área
                </button>
                <div><label className="label">Observación</label>
                  <textarea className="textarea" rows={1} value={ar.observacion_es}
                    onChange={e=>setActReps(arr=>arr.map((x,j)=>j===ai?{...x,observacion_es:e.target.value}:x))}/>
                </div>
                {/* Suspensiones de esta actividad */}
                <div className="border-t border-slate-100 pt-3">
                  <div className="flex items-center justify-between mb-2">
                    <h5 className="text-xs font-semibold text-slate-600">⚠️ Suspensiones de esta actividad</h5>
                    <button className="text-xs text-blue-600 hover:underline"
                      onClick={()=>setSuspPorActividad(p=>[...p,{uid:gid(),actividad_id:ar.actividad_id,tipo:'clima',otro_desc:'',parcial:false,hora_inicio:'',hora_fin:'',observacion:''}])}>
                      + Agregar suspensión
                    </button>
                  </div>
                  {suspPorActividad.filter(s=>s.actividad_id===ar.actividad_id).map((s)=>{
                    const si=suspPorActividad.findIndex(x=>x.uid===s.uid);
                    return(
                      <div key={s.uid} className="bg-amber-50 border border-amber-200 rounded-lg p-3 mb-2 space-y-2">
                        <div className="flex gap-2 flex-wrap">
                          <select className="select text-xs flex-1" value={s.tipo}
                            onChange={e=>setSuspPorActividad(p=>p.map((x,j)=>j===si?{...x,tipo:e.target.value}:x))}>
                            <option value="clima">🌧 Clima / lluvia</option>
                            <option value="logistica">📦 Logística</option>
                            <option value="protesta">🚧 Orden público</option>
                            <option value="mecanico">🔧 Falla mecánica</option>
                            <option value="otro">📝 Otro</option>
                          </select>
                          {s.tipo==='otro'&&<input className="input text-xs flex-1" placeholder="Especificar…" value={s.otro_desc} onChange={e=>setSuspPorActividad(p=>p.map((x,j)=>j===si?{...x,otro_desc:e.target.value}:x))}/>}
                        </div>
                        <div className="flex gap-3 items-center flex-wrap">
                          <label className="flex items-center gap-1 text-xs cursor-pointer"><input type="radio" checked={!s.parcial} onChange={()=>setSuspPorActividad(p=>p.map((x,j)=>j===si?{...x,parcial:false}:x))}/> Todo el día</label>
                          <label className="flex items-center gap-1 text-xs cursor-pointer"><input type="radio" checked={s.parcial} onChange={()=>setSuspPorActividad(p=>p.map((x,j)=>j===si?{...x,parcial:true}:x))}/> Parcial</label>
                          {s.parcial&&<>
                            <input type="time" className="input text-xs w-24" value={s.hora_inicio} onChange={e=>setSuspPorActividad(p=>p.map((x,j)=>j===si?{...x,hora_inicio:e.target.value}:x))}/>
                            <input type="time" className="input text-xs w-24" value={s.hora_fin} onChange={e=>setSuspPorActividad(p=>p.map((x,j)=>j===si?{...x,hora_fin:e.target.value}:x))}/>
                          </>}
                        </div>
                        <textarea className="input w-full text-xs" rows={1} placeholder="Observación…" value={s.observacion} onChange={e=>setSuspPorActividad(p=>p.map((x,j)=>j===si?{...x,observacion:e.target.value}:x))}/>
                        <button className="text-xs text-rose-500 hover:underline" onClick={()=>setSuspPorActividad(p=>p.filter(x=>x.uid!==s.uid))}>Quitar suspensión</button>
                      </div>
                    );
                  })}
                </div>
                {cfg?.tiene_items_unicos&&(()=>{
                  const dbEntry=itemDbs[cfg.id];
                  if(!dbEntry) return <p className="text-xs text-amber-600">Cargando base de datos de ítems…</p>;
                  const srch=(itemDbSearch[cfg.id]||'').toLowerCase();
                  const totalCantidad=ar.areas.reduce((s,a)=>s+(parseFloat(a.cantidad)||0),0);
                  const disponibles=dbEntry.items.filter(it=>{
                    if(it.bloqueado&&it.bloqueado_fecha!==fecha) return false;
                    if(it.bloqueado&&!it.bloqueado_fecha) return false;
                    return true;
                  });
                  const filtrados=disponibles.filter(it=>srch?Object.values(it.datos).some(v=>String(v).toLowerCase().includes(srch)):true);
                  const bloqueados=dbEntry.items.filter(it=>it.bloqueado&&(!it.bloqueado_fecha||it.bloqueado_fecha!==fecha));
                  const cols=dbEntry.db.columnas.slice(0,3);
                  return(
                    <div className="border border-indigo-200 rounded-lg p-3 bg-indigo-50 space-y-2">
                      <div className="flex items-center justify-between flex-wrap gap-2">
                        <span className="text-xs font-semibold text-indigo-800">🗂️ {dbEntry.db.nombre}</span>
                        <span className={`text-xs px-2 py-0.5 rounded-full font-medium ${ar.items_seleccionados.length===totalCantidad&&totalCantidad>0?'bg-emerald-100 text-emerald-700':'bg-amber-100 text-amber-700'}`}>
                          Seleccionados: {ar.items_seleccionados.length} / {totalCantidad}
                        </span>
                      </div>
                      <input className="input text-xs" placeholder="🔍 Buscar ítem…" value={itemDbSearch[cfg.id]||''} onChange={e=>setItemDbSearch(p=>({...p,[cfg.id]:e.target.value}))}/>
                      <div className="max-h-48 overflow-y-auto space-y-1">
                        {filtrados.map(it=>{
                          const sel=ar.items_seleccionados.includes(it.id);
                          return(
                            <label key={it.id} className={`flex items-center gap-2 p-2 rounded border cursor-pointer text-xs transition-colors ${sel?'bg-indigo-100 border-indigo-400':'bg-white border-slate-200 hover:border-indigo-300'}`}>
                              <input type="checkbox" checked={sel} onChange={()=>{
                                setActReps(arr=>arr.map((x,j)=>j===ai?{...x,items_seleccionados:sel?x.items_seleccionados.filter(id=>id!==it.id):[...x.items_seleccionados,it.id]}:x));
                              }}/>
                              <span className="flex-1">{cols.map(c=>it.datos[c.nombre]).filter(Boolean).join(' — ')}</span>
                              <span className="text-emerald-600">disponible</span>
                            </label>
                          );
                        })}
                        {bloqueados.slice(0,3).map(it=>(
                          <div key={it.id} className="flex items-center gap-2 p-2 rounded border border-slate-200 bg-slate-50 text-xs text-slate-400">
                            <span className="w-4">🔒</span>
                            <span className="flex-1">{cols.map(c=>it.datos[c.nombre]).filter(Boolean).join(' — ')}</span>
                            <span>ya ejecutado</span>
                          </div>
                        ))}
                        {!filtrados.length&&!bloqueados.length&&<p className="text-xs text-slate-400 text-center py-2">Sin ítems disponibles.</p>}
                      </div>
                    </div>
                  );
                })()}
              </div>
            );
          })}
          {!actReps.length&&<p className="text-sm text-slate-500">Selecciona una especialidad en el Paso 1.</p>}

          {/* Actividades adicionales no planeadas */}
          <div className="mt-4 border-t border-slate-200 pt-4">
            <div className="flex items-center justify-between mb-3">
              <h4 className="font-bold text-[#003b7a] text-sm">➕ Actividades adicionales (no planeadas)</h4>
              <button className="btn-secondary text-sm" onClick={()=>setMostrarFormAdicional(true)}>+ Agregar actividad adicional</button>
            </div>
            {mostrarFormAdicional&&(
              <div className="border border-blue-200 bg-blue-50 rounded-xl p-4 mb-3 space-y-3">
                <div>
                  <label className="label">Actividad realizada</label>
                  <input list="catalogo-adicionales" className="input w-full" placeholder="Escribe o selecciona una actividad…"
                    value={nuevaAdicionalNombre} onChange={e=>setNuevaAdicionalNombre(e.target.value)}/>
                  <datalist id="catalogo-adicionales">
                    {catAdicionales.map(c=><option key={c.id} value={c.nombre}/>)}
                  </datalist>
                  {catAdicionales.some(c=>c.nombre.toLowerCase().includes(nuevaAdicionalNombre.toLowerCase())&&nuevaAdicionalNombre.length>2)&&(
                    <div className="text-xs text-blue-600 mt-1">💡 Selecciona del listado para mantener consistencia de nombres</div>
                  )}
                </div>
                <div>
                  <label className="label">Descripción de lo ejecutado</label>
                  <textarea className="textarea w-full" rows={2} placeholder="Describe qué se hizo exactamente…"
                    value={nuevaAdicionalDesc} onChange={e=>setNuevaAdicionalDesc(e.target.value)}/>
                </div>
                <div className="flex gap-2">
                  <button className="btn-primary text-sm" disabled={!nuevaAdicionalNombre.trim()||!nuevaAdicionalDesc.trim()} onClick={async()=>{
                    const nombre=nuevaAdicionalNombre.trim();
                    const existente=catAdicionales.find(c=>c.nombre.toLowerCase()===nombre.toLowerCase());
                    let catalogoId:string|null=existente?.id||null;
                    if(existente){
                      await supabase.from('actividades_adicionales_catalogo').update({veces_usada:existente.veces_usada+1}).eq('id',existente.id);
                    } else {
                      const{data:nueva}=await supabase.from('actividades_adicionales_catalogo').insert({nombre,veces_usada:1,activo:true}).select().single();
                      if(nueva){ catalogoId=(nueva as Record<string,unknown>).id as string; setCatAdicionales(p=>[...p,nueva as ActAdicCat]); }
                    }
                    setActAdicionales(p=>[...p,{uid:gid(),nombre,descripcion:nuevaAdicionalDesc.trim(),catalogoId}]);
                    setNuevaAdicionalNombre('');setNuevaAdicionalDesc('');setMostrarFormAdicional(false);
                  }}>Guardar actividad adicional</button>
                  <button className="btn-secondary text-sm" onClick={()=>{setMostrarFormAdicional(false);setNuevaAdicionalNombre('');setNuevaAdicionalDesc('');}}>Cancelar</button>
                </div>
              </div>
            )}
            {actAdicionales.map((ad,ai)=>(
              <div key={ad.uid} className="flex items-start justify-between bg-white border border-slate-200 rounded-lg p-3 mb-2 gap-2 flex-wrap">
                <div>
                  <div className="font-medium text-sm text-[#003b7a]">{ad.nombre}</div>
                  <div className="text-xs text-slate-500 mt-0.5">{ad.descripcion}</div>
                </div>
                <div className="flex items-center gap-2">
                  <MapPicker value={ad.map_points||[]}
                    onChange={v=>setActAdicionales(arr=>arr.map((x,j)=>j===ai?{...x,map_points:v}:x))}/>
                  <button className="text-rose-500 text-xs hover:underline shrink-0" onClick={()=>setActAdicionales(a=>a.filter((_,j)=>j!==ai))}>Quitar</button>
                </div>
              </div>
            ))}
            {!actAdicionales.length&&!mostrarFormAdicional&&<div className="text-xs text-slate-400 italic">Sin actividades adicionales este día.</div>}
          </div>

          <div className="flex gap-2"><button className="btn-secondary" onClick={()=>setStep(5)}>← Anterior</button><button className="btn-primary" onClick={()=>setStep(7)}>Siguiente →</button></div>
        </div>
      )}

      {step===7&&(
        <div className="card p-4 space-y-3">
          <h3 className="font-bold text-[#003b7a]">Paso 7 — Seguridad</h3>
          <div className="flex gap-2 flex-wrap">
            {['sin_novedad','casi_accidente','incidente','accidente'].map(t=>(
              <button key={t} onClick={()=>setIncidente(i=>({...i,tipo:t}))}
                className={`text-xs px-3 py-1.5 rounded-full border transition-colors ${incidente.tipo===t?t==='sin_novedad'?'bg-emerald-500 text-white border-emerald-500':t==='accidente'?'bg-rose-600 text-white border-rose-600':'bg-amber-500 text-white border-amber-500':'border-slate-300 text-slate-600'}`}>
                {t==='sin_novedad'?'✅ Sin novedad':t==='casi_accidente'?'⚠️ Casi accidente':t==='incidente'?'🔶 Incidente':'🚨 Accidente'}
              </button>
            ))}
          </div>
          {incidente.tipo!=='sin_novedad'&&(
            <>
              <div><label className="label">Descripción</label><textarea className="textarea" rows={2} value={incidente.descripcion} onChange={e=>setIncidente(i=>({...i,descripcion:e.target.value}))}/></div>
              <div><label className="label">Medidas tomadas</label><textarea className="textarea" rows={2} value={incidente.medidas} onChange={e=>setIncidente(i=>({...i,medidas:e.target.value}))}/></div>
            </>
          )}
          <div><label className="label">Nota de bitácora (opcional)</label><textarea className="textarea" rows={2} value={notaBit} onChange={e=>setNotaBit(e.target.value)} placeholder="Decisiones importantes del día…"/></div>
          <div className="flex gap-2"><button className="btn-secondary" onClick={()=>setStep(6)}>← Anterior</button><button className="btn-primary" onClick={()=>setStep(8)}>Siguiente →</button></div>
        </div>
      )}

      {step===8&&(
        <div className="card p-4 space-y-4">
          <h3 className="font-bold text-[#003b7a]">Paso 8 — Resumen y envío</h3>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            <div className="card p-3 text-center"><div className="text-2xl font-bold text-[#003b7a]">{asistio}</div><div className="text-xs text-slate-500">Personal activo</div></div>
            <div className="card p-3 text-center"><div className="text-2xl font-bold text-emerald-600">{(asistio*horasReal).toFixed(0)}h</div><div className="text-xs text-slate-500">Horas-hombre</div></div>
            <div className="card p-3 text-center"><div className="text-2xl font-bold text-amber-500">{horasClima.toFixed(1)}h</div><div className="text-xs text-slate-500">Perdidas</div></div>
            <div className="card p-3 text-center"><div className="text-2xl font-bold text-[#003b7a]">{actReps.filter(a=>a.areas.some(ar=>parseFloat(ar.cantidad)>0)||a.descripcion_cualitativa.trim().length>0).length}</div><div className="text-xs text-slate-500">Actividades</div></div>
          </div>
          <div className="bg-slate-50 rounded-lg p-3 text-sm space-y-1">
            <div><strong>Fecha:</strong> {fecha}</div>
            <div><strong>Clima:</strong> {clima}</div>
            <div><strong>Asistencia:</strong> {asistio}/{asistencia.length} ({efic}%) {sem(efic)}</div>
            <div><strong>Suspensiones:</strong> {susps.length} ({horasClima.toFixed(1)}h perdidas)</div>
            <div><strong>Incidente:</strong> {incidente.tipo}</div>
          </div>
          <div className="flex gap-2">
            <button className="btn-secondary" onClick={()=>setStep(7)}>← Anterior</button>
            <button className="btn-success" disabled={saving} onClick={submit}>{saving?'Enviando…':'✅ Enviar reporte'}</button>
          </div>
        </div>
      )}
    </div>
  );
}

// ── SOLICITUDES ───────────────────────────────────────────────────
function SolicitudesModule({user,catalogs,showToast}:{user:Profile;catalogs:Catalogs|null;showToast:(k:'ok'|'err'|'info',m:string)=>void}){
  const[solicitudes,setSolicitudes]=useState<Record<string,unknown>[]>([]);
  const[form,setForm]=useState({fecha_reporte:'',especialidad_id:'',motivo:''});
  const[saving,setSaving]=useState(false);
  const canApprove=user.rol==='admin'||user.rol==='lider';
  const espList=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades):[],[catalogs]);

  async function load(){
    try{
      let q=supabase.from('solicitudes_reporte_pasado').select('*').order('created_at',{ascending:false});
      if(!canApprove) q=q.eq('tecnico_id',user.id);
      const{data}=await q;setSolicitudes((data||[]) as Record<string,unknown>[]);
    } catch{ setSolicitudes([]); }
  }
  useEffect(()=>{load();},[]);

  async function crear(){
    if(!form.fecha_reporte||!form.especialidad_id||!form.motivo){showToast('err','Completa todos los campos');return;}
    if(form.fecha_reporte>=today()){showToast('err','Solo para días anteriores');return;}
    setSaving(true);
    try{
      const{error}=await supabase.from('solicitudes_reporte_pasado').insert({tecnico_id:user.id,tecnico_nombre:user.nombre,fecha_reporte:form.fecha_reporte,especialidad_id:form.especialidad_id,motivo:form.motivo});
      if(error) throw error;
      try{const{data:admins}=await supabase.from('profiles').select('id').in('rol',['admin','lider']);if(admins?.length)await supabase.from('notificaciones').insert((admins as {id:string}[]).map(a=>({usuario_id:a.id,tipo:'solicitud',titulo:'Solicitud de reporte pasado',mensaje:`${user.nombre} solicita reportar el ${form.fecha_reporte}`,data:{}})));}catch{}
      showToast('ok','Solicitud enviada.');setForm({fecha_reporte:'',especialidad_id:'',motivo:''});await load();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setSaving(false); }
  }

  async function decidir(id:string,estado:'aprobado'|'rechazado'){
    const mot=estado==='rechazado'?window.prompt('Motivo del rechazo:'):null;
    if(estado==='rechazado'&&!mot) return;
    await supabase.from('solicitudes_reporte_pasado').update({estado,aprobado_por:user.id,aprobado_en:new Date().toISOString(),comentario:mot||''}).eq('id',id);
    const sol=solicitudes.find(s=>s.id===id);
    if(sol) try{await supabase.from('notificaciones').insert({usuario_id:sol.tecnico_id,tipo:`solicitud_${estado}`,titulo:`Solicitud ${estado==='aprobado'?'aprobada ✅':'rechazada ❌'}`,mensaje:`Tu solicitud para reportar el ${sol.fecha_reporte as string} fue ${estado}`,data:{}});}catch{}
    showToast('ok',`Solicitud ${estado}`);await load();
  }

  return(
    <div className="space-y-4">
      {(user.rol==='tecnico'||user.rol==='lider')&&(
        <div className="card p-4 space-y-3">
          <h3 className="font-bold text-[#003b7a]">📝 Solicitar permiso — reportar día anterior</h3>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div><label className="label">Fecha anterior</label><input type="date" className="input" value={form.fecha_reporte} max={new Date(Date.now()-86400000).toISOString().split('T')[0]} onChange={e=>setForm({...form,fecha_reporte:e.target.value})}/></div>
            <div><label className="label">Especialidad</label><select className="select" value={form.especialidad_id} onChange={e=>setForm({...form,especialidad_id:e.target.value})}><option value="">— Seleccionar —</option>{espList.map(e=><option key={e.id} value={e.id}>{e.especialidad_es}</option>)}</select></div>
            <div><label className="label">Motivo</label><input className="input" value={form.motivo} onChange={e=>setForm({...form,motivo:e.target.value})} placeholder="¿Por qué no reportaste ese día?"/></div>
          </div>
          <button className="btn-primary text-sm" disabled={saving} onClick={crear}>{saving?'Enviando…':'Enviar solicitud'}</button>
        </div>
      )}
      <div className="card p-4">
        <h3 className="font-bold text-[#003b7a] mb-3">{canApprove?'Solicitudes recibidas':'Mis solicitudes'}</h3>
        {!solicitudes.length&&<p className="text-sm text-slate-500">Sin solicitudes.</p>}
        <div className="space-y-3">{solicitudes.map(s=>(
          <div key={s.id as string} className={`border rounded-lg p-3 ${s.estado==='aprobado'?'border-emerald-400 bg-emerald-50':s.estado==='rechazado'?'border-rose-400 bg-rose-50':'border-slate-200'}`}>
            <div className="flex items-start justify-between gap-2 flex-wrap">
              <div>
                <div className="font-medium text-sm">{s.tecnico_nombre as string} — <strong>{s.fecha_reporte as string}</strong></div>
                <div className="text-xs text-slate-500 mt-0.5">Motivo: {s.motivo as string}</div>
                {(s.comentario as string)&&<div className="text-xs text-slate-500">Resp: {s.comentario as string}</div>}
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                <span className={`badge ${s.estado==='aprobado'?'bg-emerald-100 text-emerald-800':s.estado==='rechazado'?'bg-rose-100 text-rose-800':'badge-borrador'}`}>{s.estado as string}</span>
                {canApprove&&s.estado==='pendiente'&&<><button className="btn-success text-xs" onClick={()=>decidir(s.id as string,'aprobado')}>✓ Aprobar</button><button className="btn-danger text-xs" onClick={()=>decidir(s.id as string,'rechazado')}>✗ Rechazar</button></>}
              </div>
            </div>
          </div>
        ))}</div>
      </div>
    </div>
  );
}

// ── DASHBOARD MEJORADO ────────────────────────────────────────────
// Todos los ids de fila de las especialidades indicadas (en el catálogo, cada actividad es una fila que
// repite el nombre de su especialidad; las tablas guardan el id de cualquiera de esas filas).
function idsMismaEspecialidad(catalogs:Catalogs|null, ids:string[]):string[]{
  if(!catalogs||!ids.length) return [];
  const nombres=new Set(catalogs.especialidades_actividades.filter(e=>ids.includes(e.id)).map(e=>normKey(e.especialidad_es||'')));
  return catalogs.especialidades_actividades.filter(e=>nombres.has(normKey(e.especialidad_es||''))).map(e=>e.id);
}
function FiltroEspFijo({catalogs,espId}:{catalogs:Catalogs|null;espId:string}){
  const n=catalogs?.especialidades_actividades.find(e=>e.id===espId)?.especialidad_es||'';
  return <div><label className="label">Especialidad</label><div className="input flex items-center gap-2 bg-fondo font-semibold"><IconoEsp nombre={n} size={26}/>{n}</div></div>;
}

// Id de la especialidad elegida, expresado como lo usan los filtros de Dashboard e Informes (uno por nombre).
function filtroEspInicial(catalogs:Catalogs|null,espId:string):string[]{
  if(!catalogs||!espId) return [];
  const nombre=normKey(catalogs.especialidades_actividades.find(e=>e.id===espId)?.especialidad_es||'');
  const rep=uniqueEsp(catalogs.especialidades_actividades).find(e=>normKey(e.especialidad_es||'')===nombre);
  return rep?[rep.id]:[];
}

function DashboardModule({catalogs,configActs,showToast,espInicial='',bloquearEsp=false}:{catalogs:Catalogs|null;configActs:ConfigAct[];showToast:(k:'ok'|'err'|'info',m:string)=>void;espInicial?:string;bloquearEsp?:boolean}){
  const[fechaIni,setFechaIni]=useState(new Date(Date.now()-7*86400000).toISOString().split('T')[0]);
  const[fechaFin,setFechaFin]=useState(today());
  const[espIds,setEspIds]=useState<string[]>(()=>filtroEspInicial(catalogs,espInicial));
  const[actIds,setActIds]=useState<string[]>([]);
  const[incluirPersonal,setIncluirPersonal]=useState(false);
  const[incluirMaquinaria,setIncluirMaquinaria]=useState(false);
  const[data,setData]=useState<Record<string,unknown>|null>(null);
  const[loading,setLoading]=useState(false);
  const[historicoPorAct,setHistoricoPorAct]=useState<Record<string,{fecha:string;area_id:string;cantidad:number}[]>>({});
  const espList=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades):[],[catalogs]);
  const actList=useMemo(()=>{
    if(!catalogs) return [];
    if(!espIds.length) return catalogs.especialidades_actividades.filter(a=>a.activo!==false);
    const nombres=new Set(espIds.map(id=>espList.find(e=>e.id===id)?.especialidad_es?.toLowerCase()).filter(Boolean));
    return catalogs.especialidades_actividades.filter(a=>a.activo!==false&&nombres.has((a.especialidad_es||'').toLowerCase()));
  },[catalogs,espIds,espList]);

  async function cargarHistorico(actividadId:string){
    if(historicoPorAct[actividadId]) return;
    const{data:rows}=await supabase.from('avance_diario').select('fecha,area_id,cantidad').eq('actividad_id',actividadId).neq('unidad','cualitativo');
    setHistoricoPorAct(prev=>({...prev,[actividadId]:(rows||[]) as {fecha:string;area_id:string;cantidad:number}[]}));
  }

  async function load(){
    setLoading(true);
    try{
      let qR=supabase.from('reportes_avance').select('*').gte('fecha',fechaIni).lte('fecha',fechaFin);
      if(espIds.length) qR=qR.in('especialidad_id',espIds);
      const[repsRes,incid,maqD]=await Promise.all([
        qR,
        supabase.from('incidentes_seg').select('*').gte('fecha',fechaIni).lte('fecha',fechaFin).neq('tipo','sin_novedad'),
        incluirMaquinaria?supabase.from('maquinaria').select('*'):Promise.resolve({data:[]}),
      ]);
      // Un reporte rechazado se queda en 'borrador' para siempre (la base no admite 'rechazado'
      // en reportes_avance) — sin excluirlo, sus datos seguirían sumando en el dashboard.
      const reps=await excluirRechazados(repsRes.data as Record<string,unknown>[]|null);
      const repIds=reps.map((r:Record<string,unknown>)=>r.id as string);
      // Cargar avances, asistencia, cualitativas y adicionales filtrados por reportes
      const[avances,asist,adics,susps]=await Promise.all([
        repIds.length?supabase.from('avance_diario').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
        repIds.length&&incluirPersonal?supabase.from('asistencia_real').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
        repIds.length?supabase.from('actividades_adicionales_reporte').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
        repIds.length?supabase.from('suspensiones_clima').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
      ]);
      const aD=(asist.data||[]) as Record<string,unknown>[];
      let avD=(avances.data||[]) as Record<string,unknown>[];
      if(actIds.length) avD=avD.filter(a=>actIds.includes(a.actividad_id as string));
      const adicD=(adics.data||[]) as Record<string,unknown>[];
      const suspD=(susps.data||[]) as Record<string,unknown>[];
      const horasH=aD.filter(a=>a.asistio).reduce((s,a)=>s+parseFloat(String(a.horas_trabajadas||0)),0);
      const horasP=suspD.reduce((s,a)=>s+parseFloat(String(a.horas_perdidas||0)),0);
      const pl=aD.length,re=aD.filter(a=>a.asistio).length;

      // Avance por actividad (solo cuantitativas)
      const avPorAct:Record<string,number>={};
      avD.filter(av=>av.unidad!=='cualitativo').forEach(av=>{
        const id=av.actividad_id as string;
        avPorAct[id]=(avPorAct[id]||0)+parseFloat(String(av.cantidad||0));
      });
      // Cualitativas
      const cualD=avD.filter(av=>av.unidad==='cualitativo') as Record<string,unknown>[];

      // Avance por día (para la línea de tendencia)
      const avPorDia:Record<string,number>={};
      avD.filter(av=>av.unidad!=='cualitativo').forEach(av=>{
        const f=av.fecha as string;
        avPorDia[f]=(avPorDia[f]||0)+parseFloat(String(av.cantidad||0));
      });

      // Incidentes por tipo (para el donut)
      const incPorTipo:Record<string,number>={};
      ((incid.data||[]) as Record<string,unknown>[]).forEach(i=>{
        const t=(i.tipo as string)||'otro';
        incPorTipo[t]=(incPorTipo[t]||0)+1;
      });

      // Horas maquinaria por novedades
      const{data:novedades}=incluirMaquinaria?await supabase.from('novedades_maquinaria').select('*').gte('fecha',fechaIni).lte('fecha',fechaFin):{data:[]};
      const horasSB=(novedades||[]).reduce((s:number,n:Record<string,unknown>)=>s+parseFloat(String(n.horas_standby||0)),0);

      const avanceRaw=avD.filter(av=>av.unidad!=='cualitativo').map(av=>({fecha:av.fecha as string,actividad_id:av.actividad_id as string,area_id:av.area_id as string,cantidad:parseFloat(String(av.cantidad||0))}));
      setData({reportes:reps,horas_hombre:Math.round(horasH),horas_perdidas:Math.round(horasP),eficiencia_personal:pl>0?Math.round(re/pl*100):100,incidentes:incid.data||[],maquinaria:maqD.data||[],avance_por_actividad:avPorAct,avance_por_dia:avPorDia,avance_raw:avanceRaw,incidentes_por_tipo:incPorTipo,cualitativas:cualD,adicionales:adicD,asistencia:aD,suspensiones:suspD,total_personal_dias:aD.length,horas_standby_total:horasSB.toFixed(1)});
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setLoading(false); }
  }

  useEffect(()=>{load();},[]);

  const actividadesConConfig=useMemo(()=>{
    if(!catalogs||!data) return [];
    const avPorAct=data.avance_por_actividad as Record<string,number>;
    return configActs
      .filter(c=>!espIds.length||espIds.some(id=>{const e=espList.find(x=>x.id===id);return e&&(catalogs.especialidades_actividades.find(x=>x.id===c.actividad_id)?.especialidad_es||'').toLowerCase()===e.especialidad_es.toLowerCase();}))
      .filter(c=>!actIds.length||actIds.includes(c.actividad_id))
      .map(c=>{
        const actRow=catalogs.especialidades_actividades.find(e=>e.id===c.actividad_id);
        const avanceHoy=avPorAct[c.actividad_id]||0;
        const acumPrevio=c.acumulado_previo||0;
        const total=avanceHoy+acumPrevio;
        const pct=c.meta_total&&c.tiene_meta?Math.min(100,Math.round(total/c.meta_total*100)):null;
        return{...c,actividad_nombre:actRow?.actividad_es||c.actividad_id,avance_periodo:avanceHoy,total_acumulado:total,pct};
      });
  },[catalogs,configActs,data,espIds,actIds,espList]);

  const avanceGeneral=useMemo(()=>{
    const conMeta=actividadesConConfig.filter(a=>a.meta_total&&a.tiene_meta);
    const sumTotal=conMeta.reduce((s,a)=>s+(a.total_acumulado||0),0);
    const sumMeta=conMeta.reduce((s,a)=>s+(a.meta_total||0),0);
    return sumMeta>0?Math.min(100,Math.round(sumTotal/sumMeta*100)):null;
  },[actividadesConConfig]);

  const tendenciaDiaria=useMemo(()=>{
    if(!data) return [];
    const porDia=(data.avance_por_dia||{}) as Record<string,number>;
    return Object.entries(porDia).sort(([a],[b])=>a.localeCompare(b)).map(([fecha,cantidad])=>({fecha:fecha.slice(5),cantidad}));
  },[data]);

  const incidentesDonut=useMemo(()=>{
    if(!data) return [];
    const porTipo=(data.incidentes_por_tipo||{}) as Record<string,number>;
    const nombres:Record<string,string>={protesta:'Orden público',logistica:'Logística',falla_equipo:'Falla de equipo',decision:'Decisión dirección',otro:'Otro',accidente:'Accidente',incidente:'Incidente'};
    return Object.entries(porTipo).map(([tipo,cantidad])=>({tipo:nombres[tipo]||tipo,cantidad}));
  },[data]);

  const asistenciaPorEsp=useMemo(()=>{
    if(!data) return [];
    const asistD=(data.asistencia||[]) as Record<string,unknown>[];
    const repsD=(data.reportes||[]) as Record<string,unknown>[];
    const repEspMap:Record<string,string>={};
    repsD.forEach(r=>{repEspMap[r.id as string]=r.especialidad_id as string;});
    const porEsp:Record<string,{asistio:number;ausente:number}>={};
    asistD.forEach(a=>{
      const espId=repEspMap[a.reporte_id as string]||'';
      const nom=catalogs?.especialidades_actividades.find(e=>e.id===espId)?.especialidad_es||'Sin especialidad';
      if(!porEsp[nom]) porEsp[nom]={asistio:0,ausente:0};
      if(a.asistio) porEsp[nom].asistio++; else porEsp[nom].ausente++;
    });
    delete porEsp['Sin especialidad'];
    return Object.entries(porEsp).map(([especialidad,v])=>({especialidad,...v}));
  },[data,catalogs]);

  return(
    <div className="space-y-4">
      <div className="card p-4 space-y-3 no-print">
        <div className="flex gap-3 items-end flex-wrap">
          <div className="flex-1 min-w-[130px]"><label className="label">Desde</label><input type="date" className="input" value={fechaIni} onChange={e=>setFechaIni(e.target.value)}/></div>
          <div className="flex-1 min-w-[130px]"><label className="label">Hasta</label><input type="date" className="input" value={fechaFin} onChange={e=>setFechaFin(e.target.value)}/></div>
          <button className="btn-primary" onClick={load} disabled={loading}>{loading?'Cargando…':'Actualizar'}</button>
        </div>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
          {bloquearEsp?<FiltroEspFijo catalogs={catalogs} espId={espIds[0]||espInicial}/>:<MultiSelectDropdown label="Especialidades" options={espList} selected={espIds} onChange={v=>{setEspIds(v);setActIds([]);}} renderRow={e=><span>{e.especialidad_es}</span>} placeholder="Todas las especialidades"/>}
          <MultiSelectDropdown label="Actividades" options={actList} selected={actIds} onChange={setActIds} renderRow={a=><span className="grid grid-cols-2 gap-2"><span className="text-xs text-slate-400 truncate">{a.especialidad_es}</span><span className="font-medium truncate">{a.actividad_es}</span></span>} placeholder="Todas las actividades"/>
        </div>
        <div className="flex items-center gap-4 flex-wrap">
          <label className="flex items-center gap-2 text-sm cursor-pointer"><input type="checkbox" checked={incluirPersonal} onChange={e=>setIncluirPersonal(e.target.checked)}/> Incluir personal/asistencia</label>
          <label className="flex items-center gap-2 text-sm cursor-pointer"><input type="checkbox" checked={incluirMaquinaria} onChange={e=>setIncluirMaquinaria(e.target.checked)}/> Incluir maquinaria</label>
        </div>
      </div>

      {data&&(
        <>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            <MC label="Eficiencia personal" value={incluirPersonal?`${data.eficiencia_personal as number}%`:'—'} sub="asistencia" color={!incluirPersonal?'text-slate-400':(data.eficiencia_personal as number)>=90?'text-emerald-600':(data.eficiencia_personal as number)>=70?'text-amber-500':'text-rose-600'}/>
            <MC label="Horas-hombre" value={incluirPersonal?`${data.horas_hombre as number}h`:'—'} sub="productivas"/>
            <MC label="Horas stand-by" value={incluirMaquinaria?`${data.horas_standby_total as string}h`:'—'} sub="maquinaria"/>
            <MC label="Incidentes" value={(data.incidentes as unknown[]).length} sub="seguridad" color={(data.incidentes as unknown[]).length>0?'text-rose-600':'text-emerald-600'}/>
          </div>

          {/* GAUGES Y DONUT */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            {incluirPersonal&&<GaugeCard label="Eficiencia personal" value={data.eficiencia_personal as number} sub="asistencia del período" color={(data.eficiencia_personal as number)>=90?'#10b981':(data.eficiencia_personal as number)>=70?'#f59e0b':'#ef4444'}/>}
            {avanceGeneral!==null&&<GaugeCard label="Avance general del proyecto" value={avanceGeneral} sub="acumulado vs. meta" color="#003b7a"/>}
            {incidentesDonut.length>0&&<IncidentDonut data={incidentesDonut}/>}
          </div>

          {/* LÍNEA DE TENDENCIA DIARIA */}
          {tendenciaDiaria.length>=2&&<TrendLineCard title="📈 Avance diario del período" data={tendenciaDiaria} dataKey="cantidad" color="#003b7a"/>}

          {/* AVANCE POR ACTIVIDAD — GRÁFICAS */}
          {actividadesConConfig.length>0&&(
            <div className="card p-4">
              <h3 className="font-bold text-[#003b7a] mb-4">📊 Avance por actividad</h3>
              <div className="space-y-5">
                {actividadesConConfig.map((c,i)=>(
                  <ActivityChart key={i} c={c} catalogs={catalogs}
                    rowsRango={((data?.avance_raw||[]) as {fecha:string;actividad_id:string;area_id:string;cantidad:number}[]).filter(r=>r.actividad_id===c.actividad_id)}
                    rowsCompleto={historicoPorAct[c.actividad_id]}
                    onNecesitoCompleto={cargarHistorico}/>
                ))}
              </div>
            </div>
          )}

          {/* ACTIVIDADES CUALITATIVAS EN DASHBOARD */}
          {data&&((data.cualitativas||[]) as unknown[]).length>0&&(
            <div className="card p-4">
              <h3 className="font-bold text-[#003b7a] mb-3">📋 Actividades cualitativas reportadas</h3>
              <div className="space-y-2">
                {((data.cualitativas||[]) as Record<string,unknown>[]).map((a,i)=>{
                  const aR=catalogs?.especialidades_actividades.find(e=>e.id===(a.actividad_id as string));
                  return(
                    <div key={i} className="bg-purple-50 border border-purple-200 rounded-lg p-3">
                      <div className="font-semibold text-sm text-purple-800">{aR?.actividad_es||'Actividad'}</div>
                      <div className="text-xs text-slate-500 mt-0.5">{a.fecha as string}</div>
                      <div className="text-xs text-slate-600 mt-1 italic">"{a.observacion_es as string||'Sin descripción'}"</div>
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {/* ACTIVIDADES ADICIONALES EN DASHBOARD */}
          {data&&((data.adicionales||[]) as unknown[]).length>0&&(
            <div className="card p-4">
              <h3 className="font-bold text-[#003b7a] mb-3">➕ Actividades adicionales</h3>
              <div className="space-y-2">
                {((data.adicionales||[]) as Record<string,unknown>[]).map((a,i)=>(
                  <div key={i} className="bg-indigo-50 border border-indigo-200 rounded-lg p-3">
                    <div className="font-semibold text-sm text-indigo-800">{a.nombre as string}</div>
                    <div className="text-xs text-slate-500 mt-0.5">{a.fecha as string}</div>
                    <div className="text-xs text-slate-600 mt-1 italic">"{a.descripcion_ejecutado as string||''}"</div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* BARRA APILADA ASISTENCIA */}
          {incluirPersonal&&asistenciaPorEsp.length>0&&<StackedAttendanceChart data={asistenciaPorEsp}/>}

          {/* PERSONAL POR ESPECIALIDAD EN DASHBOARD */}
          {data&&((data.asistencia||[]) as unknown[]).length>0&&(()=>{
            const asistD=(data.asistencia as Record<string,unknown>[]);
            const repsD=(data.reportes as Record<string,unknown>[]);
            const repEspMap:Record<string,string>={};
            repsD.forEach(r=>{repEspMap[r.id as string]=r.especialidad_id as string;});
            const porEsp:Record<string,Record<string,{nombre:string;cargo:string;totalHoras:number;asistio:boolean;motivo:string}>>={};
            asistD.forEach(a=>{
              const espId=repEspMap[a.reporte_id as string]||'';
              const espNom=catalogs?.especialidades_actividades.find(e=>e.id===espId)?.especialidad_es||'Sin especialidad';
              if(!porEsp[espNom]) porEsp[espNom]={};
              const doc=a.documento_personal as string;
              const persInfo=catalogs?.personal.find(p=>p.documento===doc);
              if(!porEsp[espNom][doc]) porEsp[espNom][doc]={nombre:persInfo?.nombre||doc,cargo:persInfo?.cargo_es||'—',totalHoras:0,asistio:false,motivo:''};
              porEsp[espNom][doc].totalHoras+=parseFloat(String(a.horas_trabajadas||0));
              if(a.asistio) porEsp[espNom][doc].asistio=true;
              if(a.motivo_ausencia) porEsp[espNom][doc].motivo=a.motivo_ausencia as string;
            });
            delete porEsp['Sin especialidad'];
            if(!Object.keys(porEsp).length) return null;
            return(
              <div className="card p-4">
                <h3 className="font-bold text-[#003b7a] mb-3">👥 Personal por especialidad</h3>
                <div className="space-y-4">
                  {Object.entries(porEsp).map(([espNom,docs])=>{
                    const lista=Object.values(docs);
                    return(
                      <div key={espNom}>
                        <div className="text-xs font-bold text-[#003b7a] uppercase tracking-wide mb-2 bg-blue-50 px-3 py-1.5 rounded-lg">🌿 {espNom}</div>
                        <table className="w-full text-xs border-collapse">
                          <thead><tr className="bg-slate-50"><th className="text-left px-3 py-2 font-medium text-slate-500">Nombre</th><th className="text-left px-3 py-2 font-medium text-slate-500">Cargo</th><th className="text-center px-3 py-2 font-medium text-slate-500">Estado</th><th className="text-center px-3 py-2 font-medium text-slate-500">Horas</th><th className="text-left px-3 py-2 font-medium text-slate-500">Motivo</th></tr></thead>
                          <tbody>{lista.map((p,i)=>(
                            <tr key={i} className="border-t border-slate-100">
                              <td className="px-3 py-1.5 font-medium">{p.nombre}</td>
                              <td className="px-3 py-1.5 text-slate-500">{p.cargo}</td>
                              <td className="px-3 py-1.5 text-center">{p.asistio?<span className="text-emerald-600 font-bold">✅</span>:<span className="text-rose-600 font-bold">❌</span>}</td>
                              <td className="px-3 py-1.5 text-center"><span className="bg-blue-50 text-blue-700 font-bold px-2 py-0.5 rounded">{p.totalHoras}h</span></td>
                              <td className="px-3 py-1.5 text-slate-400 italic">{p.motivo||'—'}</td>
                            </tr>
                          ))}</tbody>
                        </table>
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })()}

          {/* MAQUINARIA */}
          {(data.maquinaria as unknown[]).length>0&&(
            <div className="card p-4">
              <h3 className="font-bold text-[#003b7a] mb-3">🔧 Maquinaria acumulada</h3>
              <div className="overflow-x-auto">
                <table className="table w-full">
                  <thead><tr><th>Equipo</th><th>Tipo</th><th>Estado</th><th>Horas op.</th><th>Stand-by</th><th>Eficiencia</th></tr></thead>
                  <tbody>
                    {(data.maquinaria as Record<string,unknown>[]).map(m=>{
                      const op=m.horas_acum_operativas as number||0;
                      const sb=m.horas_acum_standby as number||0;
                      const t=op+sb;
                      const ef=t>0?Math.round(op/t*100):100;
                      return(
                        <tr key={m.id as string}>
                          <td className="font-medium">{m.item_id as string}</td>
                          <td>{m.tipo as string}</td>
                          <td><span className={`badge ${m.estado==='activo'?'bg-emerald-100 text-emerald-700':m.estado==='mantenimiento'?'bg-amber-100 text-amber-700':'bg-slate-100 text-slate-600'}`}>{m.estado as string}</span></td>
                          <td className="text-emerald-600">{op.toFixed(1)}h</td>
                          <td className="text-amber-500">{sb.toFixed(1)}h</td>
                          <td>
                            <div className="flex items-center gap-2">
                              <div className="flex-1 bg-slate-200 rounded-full h-2"><div className={`h-2 rounded-full ${ef>=80?'bg-emerald-500':ef>=50?'bg-amber-500':'bg-rose-500'}`} style={{width:`${ef}%`}}/></div>
                              <span className="text-xs font-medium">{ef}%</span>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}
function MC({label,value,sub,color='text-[#003b7a]'}:{label:string;value:unknown;sub:string;color?:string}){
  return <div className="card p-4 text-center"><div className={`text-2xl sm:text-3xl font-bold ${color}`}>{String(value)}</div><div className="text-xs font-semibold text-slate-700 mt-1">{label}</div><div className="text-xs text-slate-400">{sub}</div></div>;
}

// ── GAUGE (semicírculo) ─────────────────────────────────────────────
function GaugeCard({label,value,sub,color='#003b7a'}:{label:string;value:number|null;sub:string;color?:string}){
  const v=value??0;
  const data=[{name:label,value:v,fill:color}];
  return(
    <div className="card p-4">
      <div className="text-xs font-semibold text-slate-700 uppercase tracking-wide text-center mb-1">{label}</div>
      <div className="relative h-32">
        <ResponsiveContainer width="100%" height="100%">
          <RadialBarChart innerRadius="70%" outerRadius="100%" barSize={14} data={data} startAngle={180} endAngle={0} cy="85%">
            <PolarAngleAxis type="number" domain={[0,100]} angleAxisId={0} tick={false}/>
            <RadialBar background={{fill:'#f1f5f9'}} dataKey="value" cornerRadius={8} angleAxisId={0}/>
          </RadialBarChart>
        </ResponsiveContainer>
        <div className="absolute inset-0 flex items-end justify-center pb-2">
          <div className="text-center">
            <div className="text-3xl font-black" style={{color}}>{value===null?'—':`${value}%`}</div>
          </div>
        </div>
      </div>
      <div className="text-xs text-slate-400 text-center">{sub}</div>
    </div>
  );
}

// ── LÍNEA DE TENDENCIA ────────────────────────────────────────────
function TrendLineCard({title,data,dataKey,color='#003b7a'}:{title:string;data:Record<string,unknown>[];dataKey:string;color?:string}){
  return(
    <div className="card p-4">
      <h3 className="font-bold text-[#003b7a] mb-3">{title}</h3>
      <ResponsiveContainer width="100%" height={220}>
        <LineChart data={data} margin={{top:5,right:10,left:-20,bottom:0}}>
          <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0"/>
          <XAxis dataKey="fecha" tick={{fontSize:11,fill:'#64748b'}}/>
          <YAxis tick={{fontSize:11,fill:'#64748b'}}/>
          <Tooltip contentStyle={{fontSize:12,borderRadius:8,border:'1px solid #e2e8f0'}}/>
          <Line type="monotone" dataKey={dataKey} stroke={color} strokeWidth={2.5} dot={{r:3,fill:color}}/>
        </LineChart>
      </ResponsiveContainer>
    </div>
  );
}

// ── BARRA APILADA ASISTENCIA ──────────────────────────────────────
function StackedAttendanceChart({data}:{data:{especialidad:string;asistio:number;ausente:number}[]}){
  return(
    <div className="card p-4">
      <h3 className="font-bold text-[#003b7a] mb-3">👥 Asistencia por especialidad</h3>
      <ResponsiveContainer width="100%" height={Math.max(180,data.length*46)}>
        <BarChart data={data} layout="vertical" margin={{top:5,right:20,left:10,bottom:0}}>
          <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" horizontal={false}/>
          <XAxis type="number" tick={{fontSize:11,fill:'#64748b'}} allowDecimals={false}/>
          <YAxis type="category" dataKey="especialidad" tick={{fontSize:11,fill:'#334155'}} width={110}/>
          <Tooltip contentStyle={{fontSize:12,borderRadius:8,border:'1px solid #e2e8f0'}}/>
          <Legend wrapperStyle={{fontSize:12}}/>
          <Bar dataKey="asistio" name="Asistió" stackId="a" fill="#10b981" radius={[0,4,4,0]}/>
          <Bar dataKey="ausente" name="Ausente" stackId="a" fill="#f43f5e"/>
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

// ── DONUT INCIDENTES ──────────────────────────────────────────────
const DONUT_COLORS=['#003b7a','#f59e0b','#ef4444','#10b981','#8b5cf6','#64748b'];
function IncidentDonut({data}:{data:{tipo:string;cantidad:number}[]}){
  return(
    <div className="card p-4">
      <h3 className="font-bold text-[#003b7a] mb-3">⚠️ Incidentes por tipo</h3>
      <ResponsiveContainer width="100%" height={220}>
        <PieChart>
          <Pie data={data} dataKey="cantidad" nameKey="tipo" innerRadius={50} outerRadius={80} paddingAngle={2}>
            {data.map((_,i)=><Cell key={i} fill={DONUT_COLORS[i%DONUT_COLORS.length]}/>)}
          </Pie>
          <Tooltip contentStyle={{fontSize:12,borderRadius:8,border:'1px solid #e2e8f0'}}/>
          <Legend wrapperStyle={{fontSize:11}}/>
        </PieChart>
      </ResponsiveContainer>
    </div>
  );
}

// ── GRÁFICA CONFIGURABLE POR ACTIVIDAD ─────────────────────────────
interface ActConfigConEstado extends ConfigAct { actividad_nombre:string; avance_periodo:number; total_acumulado:number; pct:number|null; }
function ActivityChart({c,catalogs,rowsRango,rowsCompleto,onNecesitoCompleto}:{
  c:ActConfigConEstado; catalogs:Catalogs|null;
  rowsRango:{fecha:string;area_id:string;cantidad:number}[];
  rowsCompleto?:{fecha:string;area_id:string;cantidad:number}[];
  onNecesitoCompleto:(actividadId:string)=>void;
}){
  const[modo,setModo]=useState<'rango'|'completo'>('rango');
  const tipoG=c.tipo_grafica||'ninguna';
  const pct=c.pct??null;
  const color=pct===null?'bg-slate-400':pct>=90?'bg-emerald-500':pct>=50?'bg-blue-500':'bg-amber-500';
  const textColor=pct===null?'text-slate-500':pct>=90?'text-emerald-700':pct>=50?'text-blue-700':'text-amber-700';
  const bgLight=pct===null?'bg-slate-50':pct>=90?'bg-emerald-50':pct>=50?'bg-blue-50':'bg-amber-50';
  const emoji=pct===null?'📋':pct>=90?'✅':pct>=50?'🔵':'⚠️';
  const gaugeColor=pct===null?'#64748b':pct>=90?'#10b981':pct>=50?'#3b82f6':'#f59e0b';

  function toggleModo(m:'rango'|'completo'){ setModo(m); if(m==='completo') onNecesitoCompleto(c.actividad_id); }

  const rows=modo==='completo'?(rowsCompleto||[]):rowsRango;
  const serie=useMemo(()=>bucketizeSeries(rows.map(r=>({fecha:r.fecha,cantidad:r.cantidad}))),[rows]);
  const porArea=useMemo(()=>{
    const m:Record<string,number>={};
    rows.forEach(r=>{const nom=catalogs?.areas.find(a=>a.id===r.area_id)?.area_es||'Sin área';m[nom]=(m[nom]||0)+r.cantidad;});
    return Object.entries(m).map(([area,cantidad])=>({area,cantidad}));
  },[rows,catalogs]);

  return(
    <div className="rounded-xl border border-slate-200 overflow-hidden">
      <div className={`${bgLight} px-4 py-3 flex items-center justify-between flex-wrap gap-2`}>
        <div>
          <div className="font-bold text-sm text-[#003b7a]">{emoji} {c.actividad_nombre}</div>
          <div className="text-xs text-slate-500 mt-0.5">{c.unidad_es||'—'}</div>
        </div>
        <div className="flex items-center gap-3">
          {tipoG!=='ninguna'&&tipoG!=='gauge'&&(
            <div className="flex gap-1">
              <button type="button" onClick={()=>toggleModo('rango')} className={`text-[10px] px-2 py-1 rounded border ${modo==='rango'?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-500'}`}>Rango</button>
              <button type="button" onClick={()=>toggleModo('completo')} className={`text-[10px] px-2 py-1 rounded border ${modo==='completo'?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-500'}`}>Histórico completo</button>
            </div>
          )}
          <div className="text-right">
            <div className={`text-2xl font-black ${textColor}`}>{c.total_acumulado}</div>
            {c.meta_total&&c.tiene_meta&&<div className="text-xs text-slate-500">de {c.meta_total} {c.unidad_es}</div>}
          </div>
        </div>
      </div>

      {tipoG==='ninguna'&&(
        <>
          {c.meta_total&&c.tiene_meta&&pct!==null&&(
            <div className="px-4 pb-3 pt-2 bg-white">
              <div className="flex justify-between text-xs text-slate-500 mb-1.5">
                <span>Acumulado previo: <strong>{c.acumulado_previo||0}</strong></span>
                <span>Este período: <strong>+{c.avance_periodo}</strong></span>
                <span className={`font-bold text-sm ${textColor}`}>{pct}%</span>
              </div>
              <div className="w-full bg-slate-200 rounded-full h-5 overflow-hidden relative">
                <div className={`h-5 rounded-full transition-all duration-700 ${color}`} style={{width:`${Math.max(2,pct)}%`}}/>
                <span className="absolute inset-0 flex items-center justify-center text-xs font-bold text-white drop-shadow">{pct}% completado</span>
              </div>
              <div className="flex justify-between text-xs text-slate-400 mt-1"><span>0</span><span>{c.meta_total} {c.unidad_es}</span></div>
            </div>
          )}
          {c.tipo==='D'&&<div className="px-4 pb-3 pt-1 bg-white text-xs text-purple-600 italic">Actividad cualitativa — sin meta numérica</div>}
          {(!c.meta_total||!c.tiene_meta)&&c.tipo!=='D'&&<div className="px-4 pb-3 pt-1 bg-white text-xs text-slate-500 italic">Acumulativo sin meta · Total ejecutado: {c.total_acumulado} {c.unidad_es}</div>}
        </>
      )}

      {tipoG==='gauge'&&(
        <div id={`activity-chart-${c.actividad_id}`} className="p-4 bg-white">
          <div className="relative h-32">
            <ResponsiveContainer width="100%" height="100%">
              <RadialBarChart innerRadius="70%" outerRadius="100%" barSize={14} data={[{value:pct??0}]} startAngle={180} endAngle={0} cy="85%">
                <PolarAngleAxis type="number" domain={[0,100]} angleAxisId={0} tick={false}/>
                <RadialBar background={{fill:'#f1f5f9'}} dataKey="value" cornerRadius={8} angleAxisId={0} fill={gaugeColor}/>
              </RadialBarChart>
            </ResponsiveContainer>
            <div className="absolute inset-0 flex items-end justify-center pb-2">
              <div className={`text-3xl font-black ${textColor}`}>{pct===null?'—':`${pct}%`}</div>
            </div>
          </div>
        </div>
      )}

      {tipoG==='barras'&&(
        <div id={`activity-chart-${c.actividad_id}`} className="p-3 bg-white">
          {serie.length?<ResponsiveContainer width="100%" height={200}>
            <BarChart data={serie}>
              <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0"/><XAxis dataKey="periodo" tick={{fontSize:10,fill:'#64748b'}}/><YAxis tick={{fontSize:10,fill:'#64748b'}}/>
              <Tooltip contentStyle={{fontSize:12,borderRadius:8,border:'1px solid #e2e8f0'}}/><Bar dataKey="cantidad" fill="#003b7a" radius={[4,4,0,0]}/>
            </BarChart>
          </ResponsiveContainer>:<p className="text-xs text-slate-400 text-center py-6">Sin datos en este período</p>}
        </div>
      )}

      {tipoG==='tendencia'&&(
        <div id={`activity-chart-${c.actividad_id}`} className="p-3 bg-white">
          {serie.length?<ResponsiveContainer width="100%" height={200}>
            <LineChart data={serie}>
              <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0"/><XAxis dataKey="periodo" tick={{fontSize:10,fill:'#64748b'}}/><YAxis tick={{fontSize:10,fill:'#64748b'}}/>
              <Tooltip contentStyle={{fontSize:12,borderRadius:8,border:'1px solid #e2e8f0'}}/><Line type="monotone" dataKey="acumulado" stroke="#003b7a" strokeWidth={2.5} dot={{r:3}}/>
            </LineChart>
          </ResponsiveContainer>:<p className="text-xs text-slate-400 text-center py-6">Sin datos en este período</p>}
        </div>
      )}

      {tipoG==='curva_s'&&(
        <div id={`activity-chart-${c.actividad_id}`} className="p-3 bg-white">
          {serie.length?<ResponsiveContainer width="100%" height={220}>
            <ComposedChart data={serie}>
              <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0"/><XAxis dataKey="periodo" tick={{fontSize:10,fill:'#64748b'}}/><YAxis tick={{fontSize:10,fill:'#64748b'}}/>
              <Tooltip contentStyle={{fontSize:12,borderRadius:8,border:'1px solid #e2e8f0'}}/><Legend wrapperStyle={{fontSize:11}}/>
              <Bar dataKey="cantidad" name="Período" fill="#93c5fd" radius={[4,4,0,0]}/>
              <Line type="monotone" dataKey="acumulado" name="Acumulado" stroke="#003b7a" strokeWidth={2.5} dot={{r:3}}/>
              {c.meta_total&&<ReferenceLine y={c.meta_total} stroke="#ef4444" strokeDasharray="4 4" label={{value:'Meta',fontSize:10,fill:'#ef4444'}}/>}
            </ComposedChart>
          </ResponsiveContainer>:<p className="text-xs text-slate-400 text-center py-6">Sin datos en este período</p>}
        </div>
      )}

      {tipoG==='torta'&&(
        <div id={`activity-chart-${c.actividad_id}`} className="p-3 bg-white">
          {porArea.length?<ResponsiveContainer width="100%" height={220}>
            <PieChart>
              <Pie data={porArea} dataKey="cantidad" nameKey="area" innerRadius={45} outerRadius={80} paddingAngle={2}>
                {porArea.map((_,i)=><Cell key={i} fill={DONUT_COLORS[i%DONUT_COLORS.length]}/>)}
              </Pie>
              <Tooltip contentStyle={{fontSize:12,borderRadius:8,border:'1px solid #e2e8f0'}}/><Legend wrapperStyle={{fontSize:11}}/>
            </PieChart>
          </ResponsiveContainer>:<p className="text-xs text-slate-400 text-center py-6">Sin datos en este período</p>}
        </div>
      )}
    </div>
  );
}

// ── INFORMES ──────────────────────────────────────────────────────
function InformesModule({user,catalogs,configActs,maquinaria,showToast,espInicial='',bloquearEsp=false}:{
  user:Profile; catalogs:Catalogs|null; configActs:ConfigAct[]; maquinaria:Maq[]; espInicial?:string; bloquearEsp?:boolean;
  showToast:(k:'ok'|'err'|'info',m:string)=>void;
}){
  const[fechaIni,setFechaIni]=useState(new Date(Date.now()-7*86400000).toISOString().split('T')[0]);
  const[fechaFin,setFechaFin]=useState(today());
  const[espIds,setEspIds]=useState<string[]>(()=>filtroEspInicial(catalogs,espInicial));
  const[areaIds,setAreaIds]=useState<string[]>([]);
  const[actIds,setActIds]=useState<string[]>([]);
  const[incluirPersonal,setIncluirPersonal]=useState(false);
  const[incluirMaquinaria,setIncluirMaquinaria]=useState(false);
  const[modo,setModo]=useState<'resumen'|'detallado'>('resumen');
  const[data,setData]=useState<Record<string,unknown>|null>(null);
  const[loading,setLoading]=useState(false);
  const{url:mapaUrl}=useMapaUrl();
  const[historicoPorAct,setHistoricoPorAct]=useState<Record<string,{fecha:string;area_id:string;cantidad:number}[]>>({});
  const espList=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades):[],[catalogs]);
  function nombreMaquina(id:string){
    const m=maquinaria.find(x=>x.id===id);
    return m?`${m.item_id||m.nombre||''} (${m.tipo||''})`:'Máquina no encontrada';
  }
  async function cargarHistorico(actividadId:string){
    if(historicoPorAct[actividadId]) return;
    const{data:rows}=await supabase.from('avance_diario').select('fecha,area_id,cantidad').eq('actividad_id',actividadId).neq('unidad','cualitativo');
    setHistoricoPorAct(prev=>({...prev,[actividadId]:(rows||[]) as {fecha:string;area_id:string;cantidad:number}[]}));
  }
  const actividadesConGrafica=useMemo(()=>{
    if(!catalogs||!data) return [] as ActConfigConEstado[];
    const avances=(data.avances||[]) as Record<string,unknown>[];
    return configActs
      .filter(c=>!actIds.length||actIds.includes(c.actividad_id))
      .filter(c=>avances.some(av=>av.actividad_id===c.actividad_id))
      .map(c=>{
        const actRow=catalogs.especialidades_actividades.find(e=>e.id===c.actividad_id);
        const filasAct=avances.filter(av=>av.actividad_id===c.actividad_id);
        const avanceHoy=filasAct.reduce((s,av)=>s+parseFloat(String(av.cantidad||0)),0);
        const acumHist=filasAct.reduce((mx,av)=>Math.max(mx,parseFloat(String(av.acumulado_total_real||0))),0);
        const pct=c.meta_total&&c.tiene_meta?Math.min(100,Math.round(acumHist/c.meta_total*100)):null;
        return{...c,actividad_nombre:actRow?.actividad_es||c.actividad_id,avance_periodo:avanceHoy,total_acumulado:acumHist,pct};
      });
  },[catalogs,configActs,data,actIds]);
  const actList=useMemo(()=>{
    if(!catalogs) return [];
    if(!espIds.length) return catalogs.especialidades_actividades.filter(a=>a.activo!==false);
    const nombres=new Set(espIds.map(id=>espList.find(e=>e.id===id)?.especialidad_es?.toLowerCase()).filter(Boolean));
    return catalogs.especialidades_actividades.filter(a=>a.activo!==false&&nombres.has((a.especialidad_es||'').toLowerCase()));
  },[catalogs,espIds,espList]);

  useEffect(()=>{ if(catalogs) fetchData(); },[catalogs]);

  async function fetchData(){
    setLoading(true);
    try{
      let qR=supabase.from('reportes_avance').select('*').gte('fecha',fechaIni).lte('fecha',fechaFin);
      if(espIds.length) qR=qR.in('especialidad_id',espIds);
      const{data:repsRaw}=await qR;
      // Un reporte rechazado se queda en estado 'borrador' (la base no admite 'rechazado' en
      // reportes_avance) — sin excluirlo aquí, sus cantidades seguirían sumando al acumulado
      // aunque un líder ya haya dicho explícitamente que ese dato no es válido.
      const reps=await excluirRechazados(repsRaw as Record<string,unknown>[]|null);
      const repIds=reps.map((r:Record<string,unknown>)=>r.id as string);
      const[av,as2,sc,maqNov,adics]=await Promise.all([
        repIds.length?supabase.from('avance_diario').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
        repIds.length&&incluirPersonal?supabase.from('asistencia_real').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
        repIds.length?supabase.from('suspensiones_clima').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
        repIds.length&&incluirMaquinaria?supabase.from('novedades_maquinaria').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
        repIds.length?supabase.from('actividades_adicionales_reporte').select('*').in('reporte_id',repIds):Promise.resolve({data:[]}),
      ]);
      let avD=(av.data||[]) as Record<string,unknown>[];
      if(areaIds.length) avD=avD.filter(a=>areaIds.includes(a.area_id as string));
      if(actIds.length) avD=avD.filter(a=>actIds.includes(a.actividad_id as string));
      const aD=(as2.data||[]) as Record<string,unknown>[];
      const horasH=aD.filter(a=>a.asistio).reduce((s,a)=>s+parseFloat(String(a.horas_trabajadas||0)),0);
      const horasC=((sc.data||[]) as Record<string,unknown>[]).reduce((s,a)=>s+parseFloat(String(a.horas_perdidas||0)),0);

      // Calcular acumulado real sumando toda la cantidad historica de cada actividad, en vez de
      // confiar en el acumulado_total que quedo guardado en cada fila al momento de insertarla:
      // si dos cuadrillas reportan la misma actividad casi al mismo tiempo, cada una calcula su
      // "acumulado previo" antes de que la otra termine de guardar, y el mayor de los dos pisa
      // (no suma) al otro — el avance de una cuadrilla queda fuera del acumulado/% mostrado
      // aunque su dato crudo sí está guardado. Sumar la cantidad cruda de nuevo aquí es inmune
      // a ese cruce.
      const actIdsUnicos=[...new Set(avD.map(a=>a.actividad_id as string))];
      const acumuladoPorActividad:Record<string,number>={};
      if(actIdsUnicos.length){
        const{data:histRows}=await supabase.from('avance_diario').select('actividad_id,cantidad,reporte_id')
          .in('actividad_id',actIdsUnicos).neq('unidad','cualitativo').lte('fecha',fechaFin);
        // Esta suma historica mira MAS ALLA del rango/reportes ya filtrados arriba (recorre
        // toda la actividad hasta fechaFin), asi que hay que volver a excluir los reportes
        // rechazados aqui tambien — de lo contrario sus cantidades se cuelan en el acumulado.
        const histReporteIds=[...new Set((histRows||[]).map((r:Record<string,unknown>)=>r.reporte_id as string))];
        let rechazadosHist=new Set<string>();
        if(histReporteIds.length){
          const{data:rech}=await supabase.from('aprobacion_informes').select('reporte_id')
            .in('reporte_id',histReporteIds).eq('estado','rechazado');
          rechazadosHist=new Set((rech||[]).map((r:Record<string,unknown>)=>r.reporte_id as string));
        }
        (histRows||[]).filter((r:Record<string,unknown>)=>!rechazadosHist.has(r.reporte_id as string)).forEach((r:Record<string,unknown>)=>{
          const id=r.actividad_id as string;
          acumuladoPorActividad[id]=(acumuladoPorActividad[id]||0)+parseFloat(String(r.cantidad||0));
        });
      }
      const avConMeta:Record<string,unknown>[]=avD.map(av=>{
        const cfg=configActs.find(c=>c.actividad_id===(av.actividad_id as string));
        const acumPrevio=cfg?.acumulado_previo||0;
        const acumHist=acumuladoPorActividad[av.actividad_id as string]||0;
        return{...av,acumulado_total_real:acumHist+acumPrevio};
      });
      const avancesNorm=avConMeta.filter(a=>a.unidad!=='cualitativo');
      const cualitativas=avConMeta.filter(a=>a.unidad==='cualitativo');
      const adicionales=(adics.data||[]) as Record<string,unknown>[];
      const suspensiones=(sc.data||[]) as Record<string,unknown>[];
      const maquinaria=(maqNov.data||[]) as Record<string,unknown>[];

      setData({reportes:reps||[],avances:avancesNorm,cualitativas,adicionales,asistencia:aD,suspensiones,maquinaria,totales:{horas_hombre:Math.round(horasH),horas_perdidas_clima:Math.round(horasC),dias:repIds.length}});
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setLoading(false); }
  }

  async function imprimirPlan(){
    try{
    if(!data){showToast('err','No hay datos. Consulta primero.');return;}
    if(!(data.avances as unknown[]).length&&!((data.cualitativas||[]) as unknown[]).length&&!((data.adicionales||[]) as unknown[]).length){showToast('info','No hay actividades en el período seleccionado');return;}
    const graficasParaCapturar=actividadesConGrafica.filter(c=>(c.tipo_grafica||'ninguna')!=='ninguna');
    const imagenesGraficas:Record<string,string|null>={};
    // Filas con ubicación en mapa (dibujadas directamente en canvas, no dependen de lo que esté en pantalla)
    const filasConMapa=((data.avances||[]) as Record<string,unknown>[]).filter(av=>((av.map_points as MapPoint[])||[]).length>0);
    const imagenesMapas:Record<string,string|null>={};
    if(graficasParaCapturar.length||filasConMapa.length){
      showToast('info','Generando gráficas para el PDF…');
      await Promise.all(graficasParaCapturar.map(async c=>{ imagenesGraficas[c.actividad_id]=await capturarElementoComoPng(`activity-chart-${c.actividad_id}`); }));
      await Promise.all(filasConMapa.map(async av=>{
        imagenesMapas[av.id as string]=await generarMapaPng(mapaUrl,(av.map_points as MapPoint[])||[],130);
      }));
    }
    const avances=data.avances as Record<string,unknown>[];
    const cual=((data.cualitativas||[]) as Record<string,unknown>[]);
    const adic=((data.adicionales||[]) as Record<string,unknown>[]);
    const susps=((data.suspensiones||[]) as Record<string,unknown>[]);
    const maqNovs=((data.maquinaria||[]) as Record<string,unknown>[]);
    const reps=data.reportes as Record<string,unknown>[];
    const resumen=data.totales as Record<string,unknown>;
    const repEspMap:Record<string,string>={};
    reps.forEach(r=>{repEspMap[r.id as string]=r.especialidad_id as string;});
    const getEspNom=(eId:string)=>catalogs?.especialidades_actividades.find(e=>e.id===eId)?.especialidad_es||eId;
    const isCliente=user.rol==='cliente';

    // Agrupar todo por especialidad
    const porEsp:Record<string,{
      avances:Record<string,unknown>[];cual:Record<string,unknown>[];adic:Record<string,unknown>[];
      personal:Record<string,unknown>[];susps:Record<string,unknown>[];maq:Record<string,unknown>[];
    }>={};
    const addE=(espId:string,tipo:'avances'|'cual'|'adic'|'personal'|'susps'|'maq',item:Record<string,unknown>)=>{
      if(!espId) return;
      const n=getEspNom(espId);
      if(!porEsp[n]) porEsp[n]={avances:[],cual:[],adic:[],personal:[],susps:[],maq:[]};
      porEsp[n][tipo].push(item);
    };
    avances.forEach(av=>addE(av.especialidad_id as string,'avances',av));
    cual.forEach(av=>addE(av.especialidad_id as string,'cual',av));
    adic.forEach(ad=>addE(repEspMap[ad.reporte_id as string]||'','adic',ad));
    ((data.asistencia||[]) as Record<string,unknown>[]).forEach(a=>addE(repEspMap[a.reporte_id as string]||'','personal',a));
    susps.forEach(s=>addE(repEspMap[s.reporte_id as string]||'','susps',s));
    maqNovs.forEach(m=>addE(repEspMap[m.reporte_id as string]||'','maq',m));
    delete porEsp[''];

    const css=`body{font-family:Arial,sans-serif;font-size:11px;color:#1e293b;margin:20px}
    h1{font-size:18px;color:#003b7a;margin:0;font-weight:900}
    .sub{font-size:10px;color:#555;margin:2px 0}
    .kpis{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin:14px 0}
    .kpi{border:1px solid #e2e8f0;border-radius:8px;padding:8px;text-align:center}
    .kpi-val{font-size:20px;font-weight:900;color:#003b7a}
    .kpi-lbl{font-size:9px;color:#64748b}
    .esp-block{margin-bottom:24px;page-break-inside:avoid}
    .esp-tit{background:#003b7a;color:white;padding:7px 12px;border-radius:6px;font-weight:800;font-size:12px;margin-bottom:10px}
    .fecha-block{border-left:3px solid #003b7a;padding-left:10px;margin-bottom:10px}
    .fecha-tit{font-weight:700;color:#003b7a;font-size:10px;margin-bottom:5px}
    .act-row{padding:4px 0;border-bottom:1px solid #f1f5f9;font-size:10px;display:flex;justify-content:space-between}
    .act-nom{font-weight:600}.act-area{font-size:9px;color:#94a3b8}
    .act-val{text-align:right;font-weight:700;color:#003b7a}
    .act-obs{font-size:9px;color:#64748b;font-style:italic;margin-top:2px}
    .cual-row{padding:4px 0;border-bottom:1px solid #f1f5f9;font-size:10px}
    .cual-badge{background:#ede9fe;color:#7c3aed;font-size:8px;padding:1px 5px;border-radius:10px;margin-right:4px;font-weight:700}
    .adic-badge{background:#e0e7ff;color:#4338ca;font-size:8px;padding:1px 5px;border-radius:10px;margin-right:4px;font-weight:700}
    .obs{font-size:9px;color:#64748b;font-style:italic;padding-left:8px;margin-top:2px}
    .sec-tit{font-size:9px;color:#475569;font-weight:700;text-transform:uppercase;letter-spacing:0.4px;margin:10px 0 4px;border-top:1px solid #e2e8f0;padding-top:8px}
    .tbl{width:100%;border-collapse:collapse;font-size:10px}
    .tbl th{background:#f8fafc;text-align:left;padding:3px 8px;font-size:9px;color:#94a3b8;text-transform:uppercase;border-bottom:1px solid #e2e8f0}
    .tbl td{padding:3px 8px;border-bottom:1px solid #f8fafc}
    .tbl tr:last-child td{border-bottom:none}
    .susp-row{background:#fef9c3;border:1px solid #fde68a;border-radius:4px;padding:4px 8px;margin-bottom:4px;font-size:9px}
    .maq-row{background:#f1f5f9;border:1px solid #e2e8f0;border-radius:4px;padding:4px 8px;margin-bottom:4px;font-size:9px}
    .chart-block{margin-bottom:12px;page-break-inside:avoid}
    .chart-tit{font-weight:700;color:#003b7a;font-size:10px;margin-bottom:4px}
    .chart-img{width:100%;max-width:650px;border:1px solid #e2e8f0;border-radius:6px}
    .map-row{display:flex;flex-wrap:wrap;gap:8px;margin-top:6px}
    .map-img{height:110px;border:1px solid #e2e8f0;border-radius:6px}
    .ftr{text-align:center;font-size:9px;color:#94a3b8;margin-top:20px;border-top:1px solid #e2e8f0;padding-top:8px}`;

    const gruposHTML=Object.entries(porEsp).map(([espNom,items])=>{
      // Actividades A/B/C — tabla resumen + gráfica, una por una (para que el lector asocie cada gráfica a su actividad)
      const porActEsp=resumenPorActividad(items.avances,configActs,catalogs);
      const actividadesHTML=Object.entries(porActEsp).map(([actId,a])=>{
        const tablaHTML=`<table class="tbl"><thead><tr><th>Actividad</th><th>Total rango</th><th>Acumulado histórico</th><th>Meta</th><th>%</th></tr></thead><tbody><tr><td><strong>${a.nombre}</strong></td><td>${a.totalRango} ${a.unidad}</td><td>${a.acumuladoHistorico} ${a.unidad}</td><td>${a.meta||'—'}</td><td>${a.pct!==null?a.pct+'%':'—'}</td></tr></tbody></table>`;
        const img=imagenesGraficas[actId];
        const imgHTML=img?`<img src="${img}" class="chart-img"/>`:'';
        const filasConMapaEsp=items.avances.filter(av=>av.actividad_id===actId&&((av.map_points as MapPoint[])||[]).length>0);
        const mapaImgs=filasConMapaEsp.map(av=>imagenesMapas[av.id as string]).filter(Boolean);
        const mapaHTML=mapaImgs.length?`<div class="map-row">${mapaImgs.map(m=>`<img src="${m}" class="map-img"/>`).join('')}</div>`:'';
        return `<div class="chart-block">${tablaHTML}${imgHTML}${mapaHTML}</div>`;
      }).join('');
      const resumenHTML=Object.keys(porActEsp).length?`<div class="sec-tit">📊 Actividades</div>${actividadesHTML}`:'';

      // Avances por fecha — solo en modo Detallado
      const porFecha:Record<string,Record<string,unknown>[]>={};
      items.avances.forEach(av=>{const f=av.fecha as string;if(!porFecha[f])porFecha[f]=[];porFecha[f].push(av);});
      const fechasHTML=modo!=='detallado'?'':Object.entries(porFecha).sort(([fa],[fb])=>fa.localeCompare(fb)).map(([fecha,avs])=>{
        const avHTML=avs.map(av=>{
          const aR=catalogs?.especialidades_actividades.find(e=>e.id===(av.actividad_id as string));
          const arR=catalogs?.areas.find(a=>a.id===(av.area_id as string));
          const cfg=configActs.find(c=>c.actividad_id===(av.actividad_id as string));
          const pct=cfg?.meta_total&&cfg.tiene_meta?Math.min(100,Math.round((av.acumulado_total_real as number)/cfg.meta_total*100)):null;
          const esAjuste=String(av.observacion_es||'').startsWith('[AJUSTE]');
          const obsTexto=esAjuste?String(av.observacion_es||'').replace('[AJUSTE] ',''):(av.observacion_es as string||'');
          const ajusteBadge=esAjuste?'<span class="adic-badge" style="background:#fef3c7;color:#92400e">⚖️ AJUSTE</span> ':'';
          const obsHTML=obsTexto&&!isCliente?`<div class="act-obs">${esAjuste?'':'💬 '}"${obsTexto}"</div>`:'';
          const areaHTML=esAjuste?'':`<div class="act-area">📍 ${arR?.area_es||'—'}</div>`;
          return `<div class="act-row"><div><div class="act-nom">${ajusteBadge}${aR?.actividad_es||''}</div>${areaHTML}${obsHTML}</div><div><div class="act-val">${(av.cantidad as number)>0?'+':''}${av.cantidad as number} ${av.unidad as string}</div><div style="font-size:9px;color:#64748b">Acum: ${av.acumulado_total_real as number}${pct!==null?` · ${pct}%`:''}</div></div></div>`;
        }).join('');
        return `<div class="fecha-block"><div class="fecha-tit">📅 ${fecha}</div>${avHTML}</div>`;
      }).join('');

      // Cualitativas
      const cualHTML=items.cual.length?`<div class="sec-tit">📋 Actividades cualitativas</div>${items.cual.map(a=>{
        const aR=catalogs?.especialidades_actividades.find(e=>e.id===(a.actividad_id as string));
        return `<div class="cual-row"><div><span class="cual-badge">CUALITATIVA</span><strong>${aR?.actividad_es||''}</strong> <span style="font-size:9px;color:#94a3b8">${a.fecha as string}</span></div><div class="obs">"${(a.observacion_es as string)||''}"</div></div>`;
      }).join('')}`:'';

      // Adicionales
      const adicHTML=items.adic.length?`<div class="sec-tit">➕ Actividades adicionales</div>${items.adic.map(a=>`<div class="cual-row"><div><span class="adic-badge">ADICIONAL</span><strong>${a.nombre as string}</strong> <span style="font-size:9px;color:#94a3b8">${a.fecha as string}</span></div><div class="obs">"${(a.descripcion_ejecutado as string)||''}"</div></div>`).join('')}`:'';

      // Personal
      const porDoc:Record<string,{nombre:string;cargo:string;horas:number;asistio:boolean;motivo:string;novedad:string}>={};
      items.personal.forEach(a=>{
        const doc=a.documento_personal as string;
        const pi=catalogs?.personal.find(p=>p.documento===doc);
        if(!porDoc[doc]) porDoc[doc]={nombre:pi?.nombre||doc,cargo:pi?.cargo_es||'—',horas:0,asistio:false,motivo:'',novedad:''};
        porDoc[doc].horas+=parseFloat(String(a.horas_trabajadas||0));
        if(a.asistio) porDoc[doc].asistio=true;
        if(a.motivo_ausencia) porDoc[doc].motivo=a.motivo_ausencia as string;
        if(a.novedad) porDoc[doc].novedad=a.novedad as string;
      });
      const listaP=Object.values(porDoc);
      const personalHTML=listaP.length?`<div class="sec-tit">👥 Personal — ${espNom}</div><table class="tbl"><thead><tr><th>N</th><th>Nombre</th><th>Cargo</th><th>Estado</th><th>Horas</th><th>Motivo / Novedad</th></tr></thead><tbody>${listaP.map((p,i)=>`<tr><td>${i+1}</td><td><strong>${p.nombre}</strong></td><td>${p.cargo}</td><td>${p.asistio?'<span style="color:#16a34a;font-weight:700">✅ Asistió</span>':'<span style="color:#dc2626;font-weight:700">❌ Ausente</span>'}</td><td><span style="background:#eff6ff;color:#1d4ed8;font-weight:700;padding:1px 5px;border-radius:4px">${p.horas}h</span></td><td style="color:#64748b;font-style:italic">${p.motivo||p.novedad||'—'}</td></tr>`).join('')}</tbody></table>`:'';

      // Suspensiones
      const suspsHTML=items.susps.length?`<div class="sec-tit">⚠️ Suspensiones</div>${items.susps.map(s=>`<div class="susp-row"><strong>${s.es_general?'General':'Por actividad'}</strong> · ${s.descripcion as string}${s.hora_inicio?` · ${s.hora_inicio as string}–${s.hora_fin as string}`:''}</div>`).join('')}`:'';

      // Maquinaria
      const maqHTML=items.maq.length?`<div class="sec-tit">🚜 Maquinaria</div>${items.maq.map(m=>{
        const mn=nombreMaquina(m.maquinaria_id as string);
        return `<div class="maq-row"><strong>${mn}</strong>${m.hora_inicio?` · ${m.hora_inicio as string}–${m.hora_fin as string}`:''}${m.descripcion?` · ${m.descripcion as string}`:''}${m.novedad?` · Novedad: ${m.novedad as string}`:''}</div>`;
      }).join('')}`:'';

      return `<div class="esp-block"><div class="esp-tit">🌿 ${espNom}</div>${resumenHTML}${fechasHTML}${cualHTML}${adicHTML}${isCliente?'':personalHTML}${isCliente?'':suspsHTML}${isCliente?'':maqHTML}</div>`;
    }).join('');

    const html=`<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"><title>Informe PDS 360</title><style>${css}</style></head><body>
    <h1>Powerchina · PDS 360 — Informe de Avance</h1>
    <p class="sub">Período: <strong>${fechaIni}</strong> al <strong>${fechaFin}</strong></p>
    <div class="kpis">
      <div class="kpi"><div class="kpi-val">${(resumen.dias as number)||0}</div><div class="kpi-lbl">Reportes</div></div>
      <div class="kpi"><div class="kpi-val">${(resumen.horas_hombre as number)||0}h</div><div class="kpi-lbl">Horas-hombre</div></div>
      <div class="kpi"><div class="kpi-val">${(resumen.horas_perdidas_clima as number)||0}h</div><div class="kpi-lbl">Horas perdidas</div></div>
    </div>
    ${gruposHTML}
    <div class="ftr">Powerchina PDS 360 · Generado: ${new Date().toLocaleString('es-CO')}</div>
    </body></html>`;
    const win=window.open('','_blank');
    if(win){win.document.write(html);win.document.close();setTimeout(()=>win.print(),600);}
    }catch(e:unknown){console.error('Error PDF:',e);showToast('err','Error generando PDF: '+((e as Error)?.message||'Error desconocido'));}
  }

  async function exportExcel(){
    if(!data) return;
    const isC=user.rol==='cliente';
    const avances=data.avances as Record<string,unknown>[];
    const reportes=data.reportes as Record<string,unknown>[];
    const asistencia=data.asistencia as Record<string,unknown>[];
    const rows=avances.map(av=>{
      const aR=catalogs?.especialidades_actividades.find(e=>e.id===(av.actividad_id as string));
      const arR=catalogs?.areas.find(a=>a.id===(av.area_id as string));
      const rep=reportes.find(r=>r.id===av.reporte_id);
      const cfg=configActs.find(c=>c.actividad_id===(av.actividad_id as string));
      const pct=cfg?.meta_total&&cfg.tiene_meta?Math.round((av.acumulado_total_real as number)/cfg.meta_total*100):null;
      const o:Record<string,unknown>={
        Fecha:av.fecha, Especialidad:aR?.especialidad_es||'', Actividad:aR?.actividad_es||'',
        Área:arR?.area_es||'', Cantidad_Hoy:av.cantidad, Unidad:av.unidad,
        Acumulado:av.acumulado_total_real,
        Meta:cfg?.meta_total||'—', Avance_Pct:pct!==null?`${pct}%`:'—',
      };
      if(!isC) o.Técnico=rep?.usuario_nombre||'';
      return o;
    });
    const cual=((data.cualitativas||[]) as Record<string,unknown>[]);
    const adic=((data.adicionales||[]) as Record<string,unknown>[]);
    const cualRows=cual.map(a=>{
      const aR=catalogs?.especialidades_actividades.find(e=>e.id===(a.actividad_id as string));
      return{Fecha:a.fecha,Especialidad:aR?.especialidad_es||'',Actividad:aR?.actividad_es||'',Tipo:'Cualitativa','Descripción / Observación':a.observacion_es||''};
    });
    const adicRows=adic.map(a=>({'Fecha':a.fecha,'Actividad adicional':a.nombre,Tipo:'Adicional (no planeada)','Descripción ejecutado':a.descripcion_ejecutado||''}));
    const porAct=resumenPorActividad(avances,configActs,catalogs);
    const resumenRows=Object.values(porAct).map(a=>({
      Actividad:a.nombre,Unidad:a.unidad,Total_Rango:a.totalRango,
      Acumulado_Historico:a.acumuladoHistorico,Meta:a.meta||'—',
      Avance_Pct:a.pct!==null?`${a.pct}%`:'—',
    }));
    // Detalle por período (día/semana/mes) por actividad con gráfica configurada — para armar la gráfica en Excel
    const detalleRows:Record<string,unknown>[]=[];
    actividadesConGrafica.filter(c=>(c.tipo_grafica||'ninguna')!=='ninguna').forEach(c=>{
      const filas=avances.filter(av=>av.actividad_id===c.actividad_id).map(av=>({fecha:av.fecha as string,cantidad:parseFloat(String(av.cantidad||0))}));
      bucketizeSeries(filas).forEach(s=>detalleRows.push({Actividad:c.actividad_nombre,Periodo:s.periodo,Cantidad:s.cantidad,Acumulado:s.acumulado}));
    });
    const wb=new LibroExcel();
    if(resumenRows.length) wb.hoja(resumenRows,'Resumen');
    if(detalleRows.length) wb.hoja(detalleRows,'Detalle por período');
    if(modo==='detallado') wb.hoja(rows,'Avance');
    if(cualRows.length) wb.hoja(cualRows,'Cualitativas');
    if(adicRows.length) wb.hoja(adicRows,'Adicionales');
    // Personal con nombres
    const aRows=asistencia.map(a=>{
      const pi=catalogs?.personal.find(p=>p.documento===(a.documento_personal as string));
      return{
        Fecha:a.fecha,
        Nombre:pi?.nombre||a.documento_personal,
        Documento:a.documento_personal,
        Cargo:pi?.cargo_es||'—',
        Asistió:(a.asistio as boolean)?'Sí':'No',
        Horas_trabajadas:a.horas_trabajadas,
        Motivo:a.motivo_ausencia||'—',
        Novedad:(a.novedad as string)||'—',
        Ausencia_parcial:(a.ausencia_parcial as boolean)?'Sí':'No',
        Hora_ausencia_ini:(a.hora_ausencia_ini as string)||'—',
        Hora_ausencia_fin:(a.hora_ausencia_fin as string)||'—',
      };
    });
    if(aRows.length) wb.hoja(aRows,'Personal');
    // Suspensiones
    const suspRows=((data.suspensiones||[]) as Record<string,unknown>[]).map(s=>({
      Fecha:s.fecha,Tipo:s.tipo_susp||'clima',General:(s.es_general as boolean)?'Sí':'No',
      Descripcion:s.descripcion,Hora_inicio:s.hora_inicio||'—',Hora_fin:s.hora_fin||'—',
      Horas_perdidas:s.horas_perdidas||0,
    }));
    if(suspRows.length) wb.hoja(suspRows,'Suspensiones');
    // Maquinaria
    const maqRows=((data.maquinaria||[]) as Record<string,unknown>[]).map(m=>({
      Fecha:m.fecha,Maquinaria:nombreMaquina(m.maquinaria_id as string),
      Hora_inicio:m.hora_inicio||'—',Hora_fin:m.hora_fin||'—',
      Descripcion:m.descripcion||'—',Novedad:(m.novedad as string)||'—',
    }));
    if(maqRows.length) wb.hoja(maqRows,'Maquinaria');
    if(wb.vacio) wb.hoja(rows,'Avance');
    const espsSel=espIds.length>0?'_seleccion':'_todas';
    await wb.descargar(`PDS360_${fechaIni}_${fechaFin}${espsSel}.xlsx`);
    showToast('ok','Excel descargado');
  }

  return(
    <div className="space-y-4">
      <div className="card p-4 space-y-3 no-print">
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 items-end">
          <div><label className="label">Desde</label><input type="date" className="input" value={fechaIni} onChange={e=>setFechaIni(e.target.value)}/></div>
          <div><label className="label">Hasta</label><input type="date" className="input" value={fechaFin} onChange={e=>setFechaFin(e.target.value)}/></div>
          <button className="btn-primary" onClick={fetchData} disabled={loading}>{loading?'Cargando…':'Consultar'}</button>
        </div>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          {bloquearEsp?<FiltroEspFijo catalogs={catalogs} espId={espIds[0]||espInicial}/>:<MultiSelectDropdown label="Especialidades" options={espList} selected={espIds} onChange={setEspIds} renderRow={e=><span>{e.especialidad_es}</span>} placeholder="Todas las especialidades"/>}
          <MultiSelectDropdown label="Áreas" options={catalogs?.areas||[]} selected={areaIds} onChange={setAreaIds} renderRow={a=><span>{a.area_es}</span>} placeholder="Todas las áreas"/>
          <MultiSelectDropdown label="Actividades" options={actList} selected={actIds} onChange={setActIds} renderRow={a=><span className="grid grid-cols-2 gap-2"><span className="text-xs text-slate-400 truncate">{a.especialidad_es}</span><span className="font-medium truncate">{a.actividad_es}</span></span>} placeholder="Todas las actividades"/>
        </div>
        <div className="flex items-center gap-4 flex-wrap">
          <label className="flex items-center gap-2 text-sm cursor-pointer"><input type="checkbox" checked={incluirPersonal} onChange={e=>setIncluirPersonal(e.target.checked)}/> Incluir personal/asistencia</label>
          <label className="flex items-center gap-2 text-sm cursor-pointer"><input type="checkbox" checked={incluirMaquinaria} onChange={e=>setIncluirMaquinaria(e.target.checked)}/> Incluir maquinaria</label>
        </div>
        <div>
          <label className="label">Nivel de detalle</label>
          <div className="flex gap-2">
            <button type="button" onClick={()=>setModo('resumen')} className={`text-xs px-3 py-1.5 rounded-lg border transition-colors ${modo==='resumen'?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-600'}`}>📋 Resumen (solo totales del rango)</button>
            <button type="button" onClick={()=>setModo('detallado')} className={`text-xs px-3 py-1.5 rounded-lg border transition-colors ${modo==='detallado'?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-600'}`}>📅 Detallado (día a día)</button>
          </div>
        </div>
        <div className="flex items-center gap-3 flex-wrap">

          <button className="btn-secondary text-xs" onClick={exportExcel} disabled={!data}>📥 Excel</button>
          <button className="btn-secondary text-xs" onClick={imprimirPlan}>🖨️ PDF / Imprimir</button>
        </div>
      </div>

      <div className="print-area space-y-4">
        {data&&(
          <>
            {/* Encabezado de impresión */}
            <div className="hidden print:flex items-center gap-3 mb-4 pb-4 border-b-2 border-[#003b7a]">
              <img src="/icons/icon-192.png" alt="PC" className="h-12 w-auto"/>
              <div><div className="font-bold text-xl text-[#003b7a]">Powerchina · PDS 360</div><div className="text-sm text-slate-500">Informe de avance · {fechaIni} a {fechaFin}</div></div>
            </div>

            <div className="card p-4">
              <h3 className="font-bold text-[#003b7a] mb-3">Resumen del período</h3>
              <div className="grid grid-cols-3 gap-3 text-center">
                <div><div className="text-xl font-bold text-[#003b7a]">{(data.totales as Record<string,unknown>).dias as number}</div><div className="text-xs text-slate-500">Reportes</div></div>
                <div><div className="text-xl font-bold text-emerald-600">{(data.totales as Record<string,unknown>).horas_hombre as number}h</div><div className="text-xs text-slate-500">Horas-hombre</div></div>
                <div><div className="text-xl font-bold text-amber-500">{(data.totales as Record<string,unknown>).horas_perdidas_clima as number}h</div><div className="text-xs text-slate-500">Perdidas</div></div>
              </div>
            </div>

            {/* Vista agrupada por especialidad: actividad (tabla resumen + gráfica) → cualitativas → adicionales → día a día → personal/maquinaria */}
            {(()=>{
              const repsG=data.reportes as Record<string,unknown>[];
              const avG=data.avances as Record<string,unknown>[];
              const cualG=((data.cualitativas||[]) as Record<string,unknown>[]);
              const adicG=((data.adicionales||[]) as Record<string,unknown>[]);
              const asistG=((data.asistencia||[]) as Record<string,unknown>[]);
              const suspG=((data.suspensiones||[]) as Record<string,unknown>[]);
              const maqG=((data.maquinaria||[]) as Record<string,unknown>[]);
              const repEspMap:Record<string,string>={};
              repsG.forEach(r=>{repEspMap[r.id as string]=r.especialidad_id as string;});

              // Agrupar por especialidad
              const porEsp:Record<string,{
                avances:Record<string,unknown>[];
                cual:Record<string,unknown>[];
                adic:Record<string,unknown>[];
                personal:Record<string,unknown>[];
                susps:Record<string,unknown>[];
                maq:Record<string,unknown>[];
              }>={};

              const getEspNom=(espId:string)=>catalogs?.especialidades_actividades.find(e=>e.id===espId)?.especialidad_es||espId;

              const addToEsp=(espId:string,tipo:'avances'|'cual'|'adic'|'personal'|'susps'|'maq',item:Record<string,unknown>)=>{
                if(!espId) return;
                const nom=getEspNom(espId);
                if(!porEsp[nom]) porEsp[nom]={avances:[],cual:[],adic:[],personal:[],susps:[],maq:[]};
                porEsp[nom][tipo].push(item);
              };

              avG.forEach(av=>addToEsp(av.especialidad_id as string,'avances',av));
              cualG.forEach(av=>addToEsp(av.especialidad_id as string,'cual',av));
              adicG.forEach(ad=>addToEsp(repEspMap[ad.reporte_id as string]||'','adic',ad));
              asistG.forEach(a=>addToEsp(repEspMap[a.reporte_id as string]||'','personal',a));
              suspG.forEach(s=>addToEsp(repEspMap[s.reporte_id as string]||'','susps',s));
              maqG.forEach(m=>addToEsp(repEspMap[m.reporte_id as string]||'','maq',m));

              delete porEsp[''];
              if(!Object.keys(porEsp).length) return null;

              return(
                <div className="space-y-4">
                  {Object.entries(porEsp).map(([espNom,items])=>(
                    <div key={espNom} className="card p-4">
                      {/* Cabecera especialidad */}
                      <div className="bg-[#003b7a] text-white px-4 py-2 rounded-lg mb-4 font-bold text-sm">🌿 {espNom}</div>

                      {/* ACTIVIDADES A/B/C — tabla resumen + gráfica, una por una */}
                      {actividadesConGrafica.filter(c=>items.avances.some(av=>av.actividad_id===c.actividad_id)).map((c,i)=>(
                        <div key={i} className="mb-5">
                          <table className="w-full text-xs border-collapse mb-2">
                            <thead><tr className="bg-slate-50">
                              <th className="text-left px-3 py-2 font-medium text-slate-500">Actividad</th>
                              <th className="text-center px-3 py-2 font-medium text-slate-500">Total del rango</th>
                              <th className="text-center px-3 py-2 font-medium text-slate-500">Acumulado histórico</th>
                              <th className="text-center px-3 py-2 font-medium text-slate-500">Meta</th>
                              <th className="text-center px-3 py-2 font-medium text-slate-500">% Avance</th>
                            </tr></thead>
                            <tbody><tr className="border-t border-slate-100">
                              <td className="px-3 py-1.5 font-medium text-[#003b7a]">{c.actividad_nombre}</td>
                              <td className="px-3 py-1.5 text-center">{c.avance_periodo} {c.unidad_es}</td>
                              <td className="px-3 py-1.5 text-center">{c.total_acumulado} {c.unidad_es}</td>
                              <td className="px-3 py-1.5 text-center">{c.meta_total||'—'}</td>
                              <td className="px-3 py-1.5 text-center font-bold">{c.pct!==null?`${c.pct}%`:'—'}</td>
                            </tr></tbody>
                          </table>
                          <ActivityChart c={c} catalogs={catalogs}
                            rowsRango={((data.avances||[]) as Record<string,unknown>[]).filter(av=>av.actividad_id===c.actividad_id).map(av=>({fecha:av.fecha as string,area_id:av.area_id as string,cantidad:parseFloat(String(av.cantidad||0))}))}
                            rowsCompleto={historicoPorAct[c.actividad_id]}
                            onNecesitoCompleto={cargarHistorico}/>
                          {(()=>{
                            const filas=items.avances.filter(av=>av.actividad_id===c.actividad_id&&((av.map_points as MapPoint[])||[]).length>0);
                            if(!filas.length) return null;
                            return(
                              <div className="mt-2 flex flex-wrap gap-2">
                                {filas.map((av,fi)=>(
                                  <MapThumbnail key={fi} id={`activity-map-${c.actividad_id}-${fi}`} value={(av.map_points as MapPoint[])||[]} heightPx={130}/>
                                ))}
                              </div>
                            );
                          })()}
                        </div>
                      ))}

                      {/* AVANCES CUANTITATIVOS agrupados por fecha — solo en modo Detallado */}
                      {modo==='detallado'&&(()=>{
                        const porFecha:Record<string,Record<string,unknown>[]>={};
                        items.avances.forEach(av=>{
                          const f=av.fecha as string;
                          if(!porFecha[f]) porFecha[f]=[];
                          porFecha[f].push(av);
                        });
                        return Object.entries(porFecha).sort(([a],[b])=>a.localeCompare(b)).map(([fecha2,avs])=>{
                          const repDia=(data.reportes as Record<string,unknown>[]).find(r=>r.fecha===fecha2&&(catalogs?.especialidades_actividades.find(e=>e.id===(r.especialidad_id as string))?.especialidad_es||'')=== espNom);
                          return(
                          <div key={fecha2} className="mb-3 border-l-4 border-[#003b7a] pl-4">
                            <div className="font-bold text-xs text-[#003b7a] mb-2">📅 {fecha2}</div>
                            {repDia&&<div className="bg-slate-50 border border-slate-200 rounded-lg p-3 mb-3 text-xs"><div className="grid grid-cols-2 sm:grid-cols-4 gap-2"><div><span className="text-slate-400">Jornada</span><div className="font-medium">{repDia.jornada_horas as number}h</div></div><div><span className="text-slate-400">Clima</span><div className="font-medium">{(repDia.clima as string)||'—'}</div></div>{(repDia.charla_preturno as boolean)&&<div className="col-span-2"><span className="text-slate-400">Charla pre-turno</span><div className="font-medium">✅ {(repDia.charla_tema as string)||'Charla realizada'}</div></div>}</div></div>}
                            {avs.map((av,i)=>{
                              const aR=catalogs?.especialidades_actividades.find(e=>e.id===(av.actividad_id as string));
                              const arR=catalogs?.areas.find(a=>a.id===(av.area_id as string));
                              const cfg=configActs.find(c=>c.actividad_id===(av.actividad_id as string));
                              const pct=cfg?.meta_total&&cfg.tiene_meta?Math.min(100,Math.round((av.acumulado_total_real as number)/cfg.meta_total*100)):null;
                              return(
                                <div key={i} className="py-2 border-b border-slate-100">
                                  <div className="flex items-start justify-between flex-wrap gap-2">
                                    <div>
                                      <div className="font-medium text-sm text-[#003b7a]">{aR?.actividad_es||''}</div>
                                      <div className="text-xs text-slate-400">📍 {arR?.area_es||'—'}</div>
                                    </div>
                                    <div className="text-right">
                                      <div className="font-bold text-sm text-[#003b7a]">{av.cantidad as number} {av.unidad as string}</div>
                                      <div className="text-xs text-slate-400">Acum: {av.acumulado_total_real as number}{pct!==null&&<span className={`ml-1 font-bold ${pct>=90?'text-emerald-600':pct>=50?'text-blue-600':'text-amber-600'}`}>({pct}%)</span>}</div>
                                    </div>
                                  </div>
                                  {(av.observacion_es as string)&&user.rol!=='cliente'&&<div className="text-xs text-slate-500 mt-1 italic pl-2">💬 "{av.observacion_es as string}"</div>}
                                </div>
                              );
                            })}
                          </div>
                        );});
                      })()}

                      {/* CUALITATIVAS */}
                      {items.cual.length>0&&(
                        <div className="mt-3 mb-3">
                          <div className="text-xs font-bold text-purple-700 uppercase tracking-wide mb-2">📋 Actividades cualitativas</div>
                          {items.cual.map((a,i)=>{
                            const aR=catalogs?.especialidades_actividades.find(e=>e.id===(a.actividad_id as string));
                            return(
                              <div key={i} className="bg-purple-50 border border-purple-200 rounded-lg p-3 mb-2">
                                <div className="font-semibold text-sm text-purple-800">{aR?.actividad_es||'Actividad'}</div>
                                <div className="text-xs text-slate-500 mt-0.5">{a.fecha as string}</div>
                                <div className="text-xs text-slate-600 mt-1 italic">"{a.observacion_es as string||'Sin descripción'}"</div>
                              </div>
                            );
                          })}
                        </div>
                      )}

                      {/* ADICIONALES */}
                      {items.adic.length>0&&(
                        <div className="mt-3 mb-3">
                          <div className="text-xs font-bold text-indigo-700 uppercase tracking-wide mb-2">➕ Actividades adicionales</div>
                          {items.adic.map((a,i)=>(
                            <div key={i} className="bg-indigo-50 border border-indigo-200 rounded-lg p-3 mb-2">
                              <div className="font-semibold text-sm text-indigo-800">{a.nombre as string}</div>
                              <div className="text-xs text-slate-500 mt-0.5">{a.fecha as string}</div>
                              <div className="text-xs text-slate-600 mt-1 italic">"{a.descripcion_ejecutado as string||''}"</div>
                            </div>
                          ))}
                        </div>
                      )}

                      {/* PERSONAL al final de la especialidad — oculto para cliente */}
                      {items.personal.length>0&&user.rol!=='cliente'&&(()=>{
                        const porDoc:Record<string,{nombre:string;cargo:string;totalHoras:number;asistio:boolean;motivo:string;novedad:string}>={};
                        items.personal.forEach(a=>{
                          const doc=a.documento_personal as string;
                          const persInfo=catalogs?.personal.find(p=>p.documento===doc);
                          if(!porDoc[doc]) porDoc[doc]={
                            nombre:persInfo?.nombre||doc,
                            cargo:persInfo?.cargo_es||'—',
                            totalHoras:0,asistio:false,motivo:'',novedad:''
                          };
                          porDoc[doc].totalHoras+=parseFloat(String(a.horas_trabajadas||0));
                          if(a.asistio) porDoc[doc].asistio=true;
                          if(a.motivo_ausencia) porDoc[doc].motivo=a.motivo_ausencia as string;
                          if(a.novedad) porDoc[doc].novedad=a.novedad as string;
                        });
                        const lista=Object.values(porDoc);
                        return(
                          <div className="mt-4 border-t border-slate-200 pt-3">
                            <div className="text-xs font-bold text-slate-600 uppercase tracking-wide mb-2">👥 Personal — {espNom}</div>
                            <table className="w-full text-xs border-collapse">
                              <thead><tr className="bg-slate-50">
                                <th className="text-left px-3 py-2 font-medium text-slate-500">Nombre</th>
                                <th className="text-left px-3 py-2 font-medium text-slate-500">Cargo</th>
                                <th className="text-center px-3 py-2 font-medium text-slate-500">Estado</th>
                                <th className="text-center px-3 py-2 font-medium text-slate-500">Horas</th>
                                <th className="text-left px-3 py-2 font-medium text-slate-500">Motivo / Novedad</th>
                              </tr></thead>
                              <tbody>{lista.map((p,i)=>(
                                <tr key={i} className="border-t border-slate-100">
                                  <td className="px-3 py-1.5 font-medium">{p.nombre}</td>
                                  <td className="px-3 py-1.5 text-slate-500">{p.cargo}</td>
                                  <td className="px-3 py-1.5 text-center">{p.asistio?<span className="text-emerald-600 font-bold">✅</span>:<span className="text-rose-600 font-bold">❌</span>}</td>
                                  <td className="px-3 py-1.5 text-center"><span className="bg-blue-50 text-blue-700 font-bold px-2 py-0.5 rounded">{p.totalHoras}h</span></td>
                                  <td className="px-3 py-1.5 text-slate-400 italic text-xs">{p.motivo||p.novedad||'—'}</td>
                                </tr>
                              ))}</tbody>
                            </table>
                          </div>
                        );
                      })()}

                      {/* SUSPENSIONES Y MAQUINARIA al final de la especialidad — oculto para cliente */}
                      {(items.susps.length>0||items.maq.length>0)&&user.rol!=='cliente'&&(
                        <div className="mt-4 border-t border-slate-200 pt-3">
                          <div className="text-xs font-bold text-slate-600 uppercase tracking-wide mb-2">⚠️ Suspensiones y maquinaria — {espNom}</div>

                          {items.susps.length>0&&(
                            <div className="mb-3">
                              <div className="text-xs font-semibold text-amber-700 mb-1">Suspensiones</div>
                              {items.susps.map((s,i)=>(
                                <div key={i} className="bg-amber-50 border border-amber-200 rounded-lg p-2 mb-1 text-xs">
                                  <span className="font-medium">{s.es_general?'🌐 General':'📌 Por actividad'}</span>
                                  {(s.hora_inicio as string)&&<span className="ml-2 text-slate-500">{s.hora_inicio as string} — {s.hora_fin as string}</span>}
                                  <div className="text-slate-600 mt-0.5">{s.descripcion as string}</div>
                                </div>
                              ))}
                            </div>
                          )}

                          {items.maq.length>0&&(
                            <div>
                              <div className="text-xs font-semibold text-slate-600 mb-1">🚜 Maquinaria</div>
                              {items.maq.map((m,i)=>{
                                const maqNom=nombreMaquina(m.maquinaria_id as string);
                                return(
                                  <div key={i} className="bg-slate-50 border border-slate-200 rounded-lg p-2 mb-1 text-xs">
                                    <span className="font-medium">{maqNom}</span>
                                    {(m.hora_inicio as string)&&<span className="ml-2 text-slate-500">{m.hora_inicio as string} — {m.hora_fin as string}</span>}
                                    {(m.descripcion as string)&&<div className="text-slate-600 mt-0.5">{m.descripcion as string}</div>}
                                    {(m.novedad as string)&&<div className="text-slate-600 mt-0.5">Novedad: {m.novedad as string}</div>}
                                  </div>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      )}
                    </div>
                  ))}
                </div>
              );
            })()}

            {!(data.avances as unknown[]).length&&!((data.cualitativas||[]) as unknown[]).length&&!((data.adicionales||[]) as unknown[]).length&&<div className="card p-6 text-center text-slate-500">Sin datos de avance para este período. Consulta primero.</div>}
          </>
        )}
        {!data&&<div className="card p-6 text-center text-slate-500">Selecciona el período y haz clic en Consultar.</div>}
      </div>
    </div>
  );
}

// ── CATÁLOGOS — con botones siempre visibles ───────────────────────
function ItemDatabasesSection(){
  const[databases,setDatabases]=useState<Record<string,unknown>[]>([]);
  const[dbSeleccionada,setDbSeleccionada]=useState<string|null>(null);
  const[items,setItems]=useState<Record<string,unknown>[]>([]);
  const[filtro,setFiltro]=useState<'todos'|'disponibles'|'bloqueados'>('todos');

  useEffect(()=>{
    supabase.from('item_databases')
      .select('*, config_actividades(actividad_id, especialidades_actividades(actividad_es))')
      .eq('activo',true)
      .then(({data})=>setDatabases(data||[]));
  },[]);

  async function cargarItems(dbId:string){
    setDbSeleccionada(dbId);
    const{data}=await supabase.from('items_database').select('*').eq('database_id',dbId).order('created_at');
    setItems(data||[]);
  }

  async function desbloquearItem(itemId:string){
    await supabase.from('items_database').update({bloqueado:false,bloqueado_fecha:null,bloqueado_en_reporte:null}).eq('id',itemId);
    setItems(prev=>prev.map(i=>i.id===itemId?{...i,bloqueado:false}:i));
  }

  const itemsFiltrados=items.filter(i=>{
    if(filtro==='disponibles') return !i.bloqueado;
    if(filtro==='bloqueados') return i.bloqueado;
    return true;
  });

  return(
    <div className="card p-4 mt-2">
      <h3 className="font-bold text-[#003b7a] mb-3">📦 Bases de datos de ítems</h3>
      {databases.length===0&&(
        <div className="text-sm text-slate-500 italic">No hay bases de datos configuradas. Ve a Config. Act. para agregar una.</div>
      )}
      {databases.length>0&&(
        <div className="mb-4">
          <select className="select w-full" value={dbSeleccionada||''} onChange={e=>cargarItems(e.target.value)}>
            <option value="">Selecciona una base de datos…</option>
            {databases.map(db=>(
              <option key={db.id as string} value={db.id as string}>
                {db.nombre as string} — {((db.config_actividades as Record<string,unknown>)?.especialidades_actividades as Record<string,string>)?.actividad_es||''}
              </option>
            ))}
          </select>
        </div>
      )}
      {dbSeleccionada&&(
        <>
          <div className="flex gap-2 mb-3">
            {(['todos','disponibles','bloqueados'] as const).map(f=>(
              <button key={f} className={`text-xs px-3 py-1.5 rounded-lg font-medium ${filtro===f?'bg-[#003b7a] text-white':'bg-slate-100 text-slate-600'}`} onClick={()=>setFiltro(f)}>
                {f==='todos'?'Todos':f==='disponibles'?'✅ Disponibles':'🔒 Bloqueados'}
              </button>
            ))}
            <span className="text-xs text-slate-500 ml-auto self-center">{itemsFiltrados.length} ítems</span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="bg-slate-50">
                  {items[0]&&Object.keys(items[0].datos as Record<string,string>).map(col=>(
                    <th key={col} className="text-left px-3 py-2 font-medium text-slate-600">{col}</th>
                  ))}
                  <th className="px-3 py-2 text-left font-medium text-slate-600">Estado</th>
                  <th className="px-3 py-2"></th>
                </tr>
              </thead>
              <tbody>
                {itemsFiltrados.map(item=>{
                  const datos=item.datos as Record<string,string>;
                  const bloqueado=item.bloqueado as boolean;
                  return(
                    <tr key={item.id as string} className="border-t border-slate-100">
                      {Object.values(datos).map((v,i)=>(
                        <td key={i} className="px-3 py-2 text-slate-700">{v}</td>
                      ))}
                      <td className="px-3 py-2">
                        {bloqueado?<span className="text-rose-600 font-medium">🔒 Bloqueado</span>:<span className="text-emerald-600 font-medium">✅ Disponible</span>}
                      </td>
                      <td className="px-3 py-2">
                        {bloqueado&&(
                          <button className="text-xs text-blue-600 hover:underline" onClick={()=>desbloquearItem(item.id as string)}>Desbloquear</button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </>
      )}
    </div>
  );
}

function CatalogosModule({catalogs,onRefresh,showToast}:{catalogs:Catalogs|null;onRefresh:()=>void;showToast:(k:'ok'|'err'|'info',m:string)=>void}){
  return(
    <div className="space-y-4">
      <CatMgr title="Especialidades y Actividades" table="especialidades_actividades" nameField="actividad_es"
        fields={[{n:'especialidad_es',l:'Especialidad (ES)'},{n:'especialidad_en',l:'Especialidad (EN)'},{n:'actividad_es',l:'Actividad (ES)'},{n:'actividad_en',l:'Actividad (EN)'}]}
        rows={(catalogs?.especialidades_actividades||[]) as unknown as Record<string,unknown>[]} onChanged={onRefresh} showToast={showToast}/>
      <CatMgr title="Áreas" table="areas" nameField="area_es"
        fields={[{n:'area_es',l:'Área (ES)'},{n:'area_en',l:'Área (EN)'}]}
        rows={(catalogs?.areas||[]) as unknown as Record<string,unknown>[]} onChanged={onRefresh} showToast={showToast}/>
      <CatMgr title="Líderes" table="lideres" nameField="nombre"
        fields={[{n:'nombre',l:'Nombre'},{n:'documento',l:'Documento'},{n:'cargo_es',l:'Cargo (ES)'},{n:'cargo_en',l:'Cargo (EN)'}]}
        rows={(catalogs?.lideres||[]) as unknown as Record<string,unknown>[]} onChanged={onRefresh} showToast={showToast}/>
      <CatMgr title="Personal" table="personal" nameField="nombre"
        fields={[{n:'nombre',l:'Nombre'},{n:'documento',l:'Documento'},{n:'cargo_es',l:'Cargo (ES)'},{n:'cargo_en',l:'Cargo (EN)'},{n:'tipo',l:'Tipo'},{n:'empresa',l:'Empresa'}]}
        rows={(catalogs?.personal||[]) as unknown as Record<string,unknown>[]} onChanged={onRefresh} showToast={showToast}/>
      <ItemDatabasesSection />
      <MapaProyectoSection showToast={showToast}/>
    </div>
  );
}

function MapaProyectoSection({showToast}:{showToast:(k:'ok'|'err'|'info',m:string)=>void}){
  const{url,loaded}=useMapaUrl();
  const[busy,setBusy]=useState(false);

  async function subirMapa(file:File){
    setBusy(true);
    try{
      const ext=file.name.split('.').pop()||'png';
      const path=`mapa-${Date.now()}.${ext}`;
      const{error:upErr}=await supabase.storage.from('mapas').upload(path,file,{upsert:true});
      if(upErr) throw upErr;
      const{data:pub}=supabase.storage.from('mapas').getPublicUrl(path);
      const{error:dbErr}=await supabase.from('configuracion_mapa').update({url:pub.publicUrl,updated_at:new Date().toISOString()}).eq('id',1);
      if(dbErr) throw dbErr;
      showToast('ok','Mapa actualizado ✓');
      window.location.reload();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error subiendo el mapa'); }
    finally{ setBusy(false); }
  }

  return(
    <div className="card p-4">
      <h3 className="font-bold text-[#003b7a] mb-2">🗺️ Mapa del proyecto</h3>
      <p className="text-xs text-slate-500 mb-3">Se usa para marcar la ubicación de actividades en Planeación, Reporte e Informes. Sube una imagen (PNG/JPG) del mapa de circuitos.</p>
      {loaded&&url&&(
        <div className="mb-3">
          {/* eslint-disable-next-line @next/next/no-img-element */}
          <img src={url} alt="Mapa actual" className="max-h-60 rounded-lg border border-slate-200"/>
        </div>
      )}
      {loaded&&!url&&<p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded p-2 mb-3">Aún no hay un mapa cargado.</p>}
      <label className="btn-secondary text-sm cursor-pointer inline-block">
        {busy?'Subiendo…':'📤 Subir / reemplazar mapa'}
        <input type="file" accept="image/*" className="hidden" disabled={busy} onChange={e=>{const f=e.target.files?.[0];if(f) subirMapa(f);}}/>
      </label>
    </div>
  );
}

function CatMgr({title,table,nameField,fields,rows,onChanged,showToast}:{
  title:string; table:string; nameField:string; fields:{n:string;l:string}[];
  rows:Record<string,unknown>[]; onChanged:()=>void;
  showToast:(k:'ok'|'err'|'info',m:string)=>void;
}){
  const[form,setForm]=useState<Record<string,string>>({});
  const[search,setSearch]=useState('');
  const[filtro,setFiltro]=useState<'activos'|'inactivos'|'todos'>('activos');
  const[busy,setBusy]=useState(false);

  const filtered=useMemo(()=>{
    let list=rows;
    if(filtro==='activos') list=list.filter(r=>r.activo!==false);
    else if(filtro==='inactivos') list=list.filter(r=>r.activo===false);
    const q=search.trim().toLowerCase();
    return q?list.filter(r=>fields.some(f=>String(r[f.n]||'').toLowerCase().includes(q))):list;
  },[rows,search,fields,filtro]);

  async function addOne(){
    if(!form[fields[0].n]){showToast('err',`Falta ${fields[0].l}`);return;}
    setBusy(true);
    try{
      const{error}=await supabase.from(table).insert({...form,activo:true});
      if(error) throw error;
      showToast('ok','Agregado'); setForm({}); onChanged();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setBusy(false); }
  }

  async function toggleActivo(row:Record<string,unknown>){
    const nuevo=row.activo===false;
    if(!window.confirm(`¿${nuevo?'Activar':'Desactivar'} "${row[nameField]}"?\n${!nuevo?'Ya no estará disponible para nuevas asignaciones. Los registros históricos se mantienen.':''}`)) return;
    const{error}=await supabase.from(table).update({activo:nuevo}).eq('id',row.id);
    if(error){showToast('err',error.message);return;}
    showToast('ok',nuevo?'Activado ✓':'Desactivado ✓'); onChanged();
  }

  async function eliminar(row:Record<string,unknown>){
    if(!window.confirm(`⚠️ ¿ELIMINAR PERMANENTEMENTE "${row[nameField]}"?\n\nSe recomienda DESACTIVAR para mantener el historial.`)) return;
    setBusy(true);
    try{
      const{error}=await supabase.from(table).delete().eq('id',row.id);
      if(error) throw error;
      showToast('ok','Eliminado'); onChanged();
    } catch(e:unknown){ showToast('err',`No se puede eliminar: ${(e as Error)?.message}. Intenta desactivarlo.`); }
    finally{ setBusy(false); }
  }

  async function loadExcel(file:File){
    setBusy(true);
    try{
      const buf=await file.arrayBuffer();
      const xlData=await leerFilasExcel(buf,'');
      const norm=xlData.map(row=>{
        const o:Record<string,unknown>={activo:true};
        for(const k in row){ o[String(k).trim().toLowerCase().replace(/\s+/g,'_')]=row[k]; }
        return o;
      });
      if(!norm.length){showToast('err','Excel vacío');return;}
      if(!window.confirm(`¿Reemplazar "${title}" con ${norm.length} filas del Excel?`)) return;
      await supabase.from(table).delete().neq('id','00000000-0000-0000-0000-000000000000');
      const{error}=await supabase.from(table).insert(norm);
      if(error) throw error;
      showToast('ok',`Catálogo actualizado con ${norm.length} registros`); onChanged();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setBusy(false); }
  }

  const activos=rows.filter(r=>r.activo!==false).length;
  const inactivos=rows.filter(r=>r.activo===false).length;

  function downloadExcel(){
    const data=rows.map(r=>{
      const o:Record<string,unknown>={};
      fields.forEach(f=>{ o[f.n]=r[f.n]??''; });
      o.activo=r.activo!==false;
      return o;
    });
    void new LibroExcel().hoja(data,table).descargar(`${table}.xlsx`);
  }

  return(
    <div className="card p-4">
      <div className="flex items-center justify-between flex-wrap gap-2 mb-3">
        <div>
          <h3 className="font-bold text-[#003b7a]">{title}</h3>
          <div className="text-xs text-slate-500">{activos} activos · {inactivos} inactivos · {rows.length} total</div>
        </div>
        <div className="flex gap-2">
          <button className="btn-secondary text-xs" disabled={!rows.length} onClick={downloadExcel}>📤 Descargar catálogo</button>
          <label className="btn-secondary cursor-pointer text-xs">📥 Cargar Excel
            <input type="file" accept=".xlsx" hidden onChange={e=>{const f=e.target.files?.[0];if(f)loadExcel(f);e.currentTarget.value='';}}/>
          </label>
        </div>
      </div>

      <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2 mb-2">
        {fields.map(f=><div key={f.n}><label className="label">{f.l}</label><input className="input" value={form[f.n]||''} onChange={e=>setForm({...form,[f.n]:e.target.value})}/></div>)}
      </div>
      <button className="btn-primary text-xs mb-3" disabled={busy} onClick={addOne}>+ Agregar registro</button>

      <div className="flex gap-2 mb-3 flex-wrap">
        <input className="input flex-1 min-w-[160px]" placeholder="🔎 Buscar…" value={search} onChange={e=>setSearch(e.target.value)}/>
        {(['activos','inactivos','todos'] as const).map(f=>(
          <button key={f} onClick={()=>setFiltro(f)}
            className={`text-xs px-3 py-1.5 rounded border transition-colors ${filtro===f?'bg-[#003b7a] text-white border-[#003b7a]':'border-slate-300 text-slate-600'}`}>
            {f.charAt(0).toUpperCase()+f.slice(1)}
          </button>
        ))}
      </div>

      {filtered.length>0?(
        <div className="space-y-2 max-h-80 overflow-y-auto">
          {filtered.slice(0,200).map((r,i)=>(
            <div key={i} className={`flex items-center gap-2 p-2 rounded-lg border ${r.activo===false?'bg-slate-50 border-slate-200 opacity-60':'bg-white border-slate-200 hover:border-slate-300'}`}>
              <div className="flex-1 min-w-0">
                <div className="font-medium text-sm truncate">{String(r[nameField]||'')}</div>
                <div className="text-xs text-slate-500 truncate">
                  {fields.filter(f=>f.n!==nameField).map(f=>String(r[f.n]||'')).filter(Boolean).join(' · ')}
                </div>
              </div>
              <div className="flex-shrink-0">
                {r.activo===false?<span className="badge bg-rose-100 text-rose-700 text-xs">Inactivo</span>:<span className="badge bg-emerald-100 text-emerald-700 text-xs">Activo</span>}
              </div>
              <div className="flex gap-1 flex-shrink-0">
                <button
                  className={`text-xs px-2 py-1 rounded font-medium transition-colors ${r.activo===false?'bg-emerald-100 text-emerald-700 hover:bg-emerald-200':'bg-amber-100 text-amber-700 hover:bg-amber-200'}`}
                  onClick={()=>toggleActivo(r)}>
                  {r.activo===false?'Activar':'Desactivar'}
                </button>
                <button
                  className="text-xs px-2 py-1 rounded font-medium bg-rose-100 text-rose-700 hover:bg-rose-200 transition-colors"
                  onClick={()=>eliminar(r)} disabled={busy}>
                  Eliminar
                </button>
              </div>
            </div>
          ))}
          {filtered.length>200&&<div className="text-xs text-slate-500 text-center py-2">Mostrando 200 de {filtered.length}. Usa el buscador para ver más.</div>}
        </div>
      ):<div className="text-sm text-slate-500 text-center py-4">Sin registros con los filtros actuales.</div>}
    </div>
  );
}

// ── MAQUINARIA ────────────────────────────────────────────────────
function MaquinariaModule({maquinaria,onRefresh,showToast}:{maquinaria:Maq[];onRefresh:()=>void;showToast:(k:'ok'|'err'|'info',m:string)=>void}){
  const[form,setForm]=useState({tipo:'motosierra',tipoCustom:'',item_id:'',nombre:'',estado:'activo'});
  const[busy,setBusy]=useState(false);

  async function addOne(){
    if(!form.item_id){showToast('err','Falta ID del equipo');return;}
    if(form.tipo==='otro'&&!form.tipoCustom.trim()){showToast('err','Especifica el tipo de maquinaria');return;}
    const tipoFinal=form.tipo==='otro'?form.tipoCustom.trim():form.tipo;
    setBusy(true);
    try{const{error}=await supabase.from('maquinaria').insert({tipo:tipoFinal,item_id:form.item_id,nombre:form.nombre,estado:form.estado,horas_acum_operativas:0,horas_acum_standby:0});if(error)throw error;showToast('ok','Equipo agregado');setForm({tipo:'motosierra',tipoCustom:'',item_id:'',nombre:'',estado:'activo'});onRefresh();}
    catch(e:unknown){showToast('err',(e as Error)?.message||'Error');}
    finally{setBusy(false);}
  }
  async function cambiarEstado(m:Maq,nuevoEstado:string){
    if(!window.confirm(`¿Cambiar estado de ${m.item_id} a "${nuevoEstado}"?`))return;
    await supabase.from('maquinaria').update({estado:nuevoEstado}).eq('id',m.id);
    showToast('ok','Estado actualizado');onRefresh();
  }
  async function eliminar(m:Maq){
    if(!window.confirm(`⚠️ ¿ELIMINAR ${m.item_id}?`))return;
    setBusy(true);
    try{const{error}=await supabase.from('maquinaria').delete().eq('id',m.id);if(error)throw error;showToast('ok','Eliminado');onRefresh();}
    catch(e:unknown){showToast('err',`No se puede eliminar: ${(e as Error)?.message}`);}
    finally{setBusy(false);}
  }

  return(
    <div className="card p-4 space-y-3">
      <h3 className="font-bold text-[#003b7a]">Maquinaria ({maquinaria.length} equipos)</h3>
      <div className="bg-slate-50 rounded-lg p-3 border border-slate-200 space-y-3">
        <div className="font-semibold text-sm text-slate-700">Agregar equipo</div>
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
          <div><label className="label">Tipo</label>
            <select className="select" value={form.tipo} onChange={e=>setForm({...form,tipo:e.target.value,tipoCustom:''})}>
              <option value="motosierra">Motosierra</option>
              <option value="chipeadora">Chipeadora</option>
              <option value="camion">Camión</option>
              <option value="volqueta">Volqueta</option>
              <option value="excavadora">Excavadora</option>
              <option value="retroexcavadora">Retroexcavadora</option>
              <option value="otro">Otro…</option>
            </select>
          </div>
          {form.tipo==='otro'&&<div><label className="label">¿Cuál tipo?</label><input className="input" value={form.tipoCustom} onChange={e=>setForm({...form,tipoCustom:e.target.value})} placeholder="Ej: Volqueta doble troque"/></div>}
          <div><label className="label">ID único</label><input className="input" value={form.item_id} onChange={e=>setForm({...form,item_id:e.target.value})} placeholder="MS-009"/></div>
          <div><label className="label">Nombre / descripción</label><input className="input" value={form.nombre} onChange={e=>setForm({...form,nombre:e.target.value})}/></div>
          <div><label className="label">Estado inicial</label><select className="select" value={form.estado} onChange={e=>setForm({...form,estado:e.target.value})}><option value="activo">Activo</option><option value="inactivo">Inactivo</option><option value="mantenimiento">Mantenimiento</option></select></div>
        </div>
        <button className="btn-primary text-xs" disabled={busy} onClick={addOne}>+ Agregar equipo</button>
      </div>

      <div className="overflow-x-auto">
        <table className="table w-full text-sm">
          <thead><tr><th>Código</th><th>Tipo</th><th>Nombre</th><th>Horas op.</th><th>Stand-by</th><th>Estado</th><th></th></tr></thead>
          <tbody>
            {maquinaria.map(m=>(
              <tr key={m.id} className={m.estado==='inactivo'?'opacity-50':''}>
                <td className="font-semibold text-[#003b7a]">{m.item_id}</td>
                <td>{m.tipo}</td>
                <td className="text-slate-600">{m.nombre||'—'}</td>
                <td className="text-emerald-600">{(m.horas_acum_operativas||0).toFixed(1)}h</td>
                <td className="text-amber-500">{(m.horas_acum_standby||0).toFixed(1)}h</td>
                <td>
                  <select className="select text-xs w-32" value={m.estado} onChange={e=>cambiarEstado(m,e.target.value)}>
                    <option value="activo">Activo</option>
                    <option value="inactivo">Inactivo</option>
                    <option value="mantenimiento">Mantenimiento</option>
                  </select>
                </td>
                <td>
                  <button className="text-xs px-2 py-1 rounded bg-rose-100 text-rose-700 hover:bg-rose-200" onClick={()=>eliminar(m)} disabled={busy}>Eliminar</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {!maquinaria.length&&<div className="text-sm text-slate-500 text-center py-4">Sin equipos registrados.</div>}
      </div>
    </div>
  );
}

// ── CONFIG ACTIVIDADES — con nombres visibles y editar/eliminar ────
function ConfigActModule({user,configActs,catalogs,onRefresh,showToast}:{
  user:Profile; configActs:ConfigAct[]; catalogs:Catalogs|null; onRefresh:()=>void;
  showToast:(k:'ok'|'err'|'info',m:string)=>void;
}){
  const[form,setForm]=useState({especialidad_id:'',actividad_id:'',tipo:'A',unidad_es:'',unidad_en:'',meta_total:'',acumulado_previo:'',rendimiento_esperado:'',rendimiento_por:'cuadrilla',tiene_meta:true,es_medible:true,tipo_grafica:'ninguna' as 'barras'|'tendencia'|'curva_s'|'torta'|'gauge'|'ninguna'});
  const[busy,setBusy]=useState(false);
  const[dbForm,setDbForm]=useState({nombre:'',bloqueo_tipo:'permanente' as 'permanente'|'temporal',columnas:[{nombre:'ID',tipo:'text'},{nombre:'Nombre',tipo:'text'}] as {nombre:string;tipo:string}[]});
  const[dbBusy,setDbBusy]=useState(false);
  const[existingDb,setExistingDb]=useState<ItemDatabase|null>(null);
  const[dbItems,setDbItems]=useState<ItemDB[]>([]);
  const[showDbPanel,setShowDbPanel]=useState(false);
  const[tieneDatabase,setTieneDatabase]=useState(false);
  const[dbNombre,setDbNombre]=useState('');
  const[dbColumnas,setDbColumnas]=useState<string[]>(['ID']);
  const[dbBloqueoTipo,setDbBloqueoTipo]=useState<'permanente'|'temporal'>('permanente');
  const[dbItemsNuevos,setDbItemsNuevos]=useState<Record<string,string>[]>([]);
  const[nuevaColumna,setNuevaColumna]=useState('');
  const[itemManual,setItemManual]=useState<Record<string,string>>({});
  const[mostrarFormItem,setMostrarFormItem]=useState(false);
  const[ajusteFor,setAjusteFor]=useState<string|null>(null);
  const[ajusteForm,setAjusteForm]=useState({fecha:today(),cantidad:'',motivo:''});
  const[ajusteBusy,setAjusteBusy]=useState(false);

  async function recalcularAcumulado(actividadId:string){
    const{data}=await supabase.from('avance_diario').select('id,fecha,created_at,cantidad')
      .eq('actividad_id',actividadId).neq('unidad','cualitativo').order('fecha',{ascending:true}).order('created_at',{ascending:true});
    let run=0;
    for(const r of (data||[]) as Record<string,unknown>[]){
      const anterior=run;
      run+=parseFloat(String(r.cantidad||0));
      if(r.acumulado_anterior!==anterior||r.acumulado_total!==run){
        await supabase.from('avance_diario').update({acumulado_anterior:anterior,acumulado_total:run}).eq('id',r.id as string);
      }
    }
  }

  async function guardarAjuste(cfg:ConfigAct){
    const cant=parseFloat(ajusteForm.cantidad);
    if(!ajusteForm.fecha){showToast('err','Indica la fecha del ajuste');return;}
    if(!cant||isNaN(cant)){showToast('err','Indica una cantidad de ajuste distinta de cero (puede ser negativa)');return;}
    if(!ajusteForm.motivo.trim()){showToast('err','Indica el motivo del ajuste');return;}
    setAjusteBusy(true);
    try{
      const{data:rep,error:re}=await supabase.from('reportes_avance').insert({
        fecha:ajusteForm.fecha,usuario_id:user.id,usuario_nombre:`${user.nombre} (ajuste admin)`,
        especialidad_id:cfg.especialidad_id,jornada_horas:0,clima:'despejado',charla_preturno:false,
        estado:'aprobado',aprobado_por:user.id,aprobado_en:new Date().toISOString(),
      }).select().single();
      if(re||!rep) throw new Error(re?.message||'Error creando el reporte de ajuste');
      const{error:avErr}=await supabase.from('avance_diario').insert({
        reporte_id:(rep as Record<string,unknown>).id as string,fecha:ajusteForm.fecha,usuario_id:user.id,
        actividad_id:cfg.actividad_id,especialidad_id:cfg.especialidad_id,area_id:null,
        cantidad:cant,unidad:cfg.unidad_es,acumulado_anterior:0,acumulado_total:0,
        observacion_es:`[AJUSTE] ${ajusteForm.motivo.trim()}`,
      });
      if(avErr) throw new Error(avErr.message);
      await recalcularAcumulado(cfg.actividad_id);
      showToast('ok','✅ Ajuste registrado y acumulado recalculado');
      setAjusteFor(null); setAjusteForm({fecha:today(),cantidad:'',motivo:''});
      onRefresh();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setAjusteBusy(false); }
  }

  async function loadItemDb(cfgId:string){
    const{data}=await supabase.from('item_databases').select('*').eq('config_actividad_id',cfgId).maybeSingle();
    if(data){
      const db=data as ItemDatabase;
      setExistingDb(db);
      setDbForm({nombre:db.nombre,bloqueo_tipo:db.bloqueo_tipo,columnas:db.columnas as {nombre:string;tipo:string}[]});
      const{data:items}=await supabase.from('items_database').select('*').eq('database_id',db.id).limit(5);
      setDbItems((items||[]) as ItemDB[]);
    } else { setExistingDb(null); }
    setShowDbPanel(true);
  }

  async function saveItemDb(cfgId:string){
    if(!dbForm.nombre.trim()||!dbForm.columnas.length){showToast('err','Nombre y al menos una columna requeridos');return;}
    setDbBusy(true);
    try{
      if(existingDb){
        await supabase.from('item_databases').update({nombre:dbForm.nombre,bloqueo_tipo:dbForm.bloqueo_tipo,columnas:dbForm.columnas}).eq('id',existingDb.id);
      } else {
        await supabase.from('item_databases').insert({config_actividad_id:cfgId,nombre:dbForm.nombre,bloqueo_tipo:dbForm.bloqueo_tipo,columnas:dbForm.columnas,activo:true});
        await supabase.from('config_actividades').update({tiene_items_unicos:true}).eq('id',cfgId);
      }
      showToast('ok','Base de datos guardada'); onRefresh(); loadItemDb(cfgId);
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setDbBusy(false); }
  }

  function uploadItemsExcel(cfgId:string,file:File){
    const cfg=configActs.find(c=>c.id===cfgId);
    if(!cfg) return;
    const reader=new FileReader();
    reader.onload=async(ev)=>{
      try{
        const rows=await leerFilasExcel(ev.target?.result as ArrayBuffer);
        if(!rows.length){showToast('err','Excel vacío');return;}
        let dbId=existingDb?.id;
        if(!dbId){
          const{data:newDb}=await supabase.from('item_databases').insert({config_actividad_id:cfgId,nombre:dbForm.nombre||'Base de datos',bloqueo_tipo:dbForm.bloqueo_tipo,columnas:dbForm.columnas,activo:true}).select().single();
          if(newDb) dbId=(newDb as Record<string,unknown>).id as string;
          await supabase.from('config_actividades').update({tiene_items_unicos:true}).eq('id',cfgId);
        }
        if(!dbId) return;
        const payload=rows.map(r=>({database_id:dbId,datos:Object.fromEntries(Object.entries(r).map(([k,v])=>[k,String(v||'')])),bloqueado:false,bloqueado_fecha:null,bloqueado_en_reporte:null}));
        await supabase.from('items_database').insert(payload);
        showToast('ok',`${payload.length} ítems cargados`); onRefresh(); loadItemDb(cfgId);
      } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error al leer Excel'); }
    };
    reader.readAsArrayBuffer(file);
  }
  const esps=useMemo(()=>catalogs?uniqueEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false)):[],[catalogs]);
  const acts=useMemo(()=>catalogs&&form.especialidad_id?actsForEsp(catalogs.especialidades_actividades.filter(e=>e.activo!==false),form.especialidad_id):[],[catalogs,form.especialidad_id]);
  const allActs=useMemo(()=>catalogs?.especialidades_actividades||[],[catalogs]);

  function selAct(actId:string){
    const cfg=configActs.find(c=>c.actividad_id===actId);
    if(cfg) setForm({...form,actividad_id:actId,tipo:cfg.tipo||'A',unidad_es:cfg.unidad_es||'',unidad_en:cfg.unidad_en||'',meta_total:String(cfg.meta_total||''),tiene_meta:cfg.tiene_meta!==false,es_medible:cfg.es_medible!==false,acumulado_previo:String(cfg.acumulado_previo||''),rendimiento_esperado:String(cfg.rendimiento_esperado||''),tipo_grafica:cfg.tipo_grafica||'ninguna'});
    else setForm({...form,actividad_id:actId,tipo_grafica:'ninguna'});
  }

  async function save(){
    if(!form.actividad_id){showToast('err','Selecciona una actividad');return;}
    if(form.tipo!=='D'&&!form.unidad_es){showToast('err','Ingresa la unidad de medida');return;}
    if(form.tipo==='A'&&!form.meta_total){showToast('err','Ingresa la meta total (requerida para tipo A)');return;}
    setBusy(true);
    try{
      const payload=form.tipo==='D'?{
        especialidad_id:form.especialidad_id,actividad_id:form.actividad_id,
        tipo:'D',es_medible:false,tiene_meta:false,meta_total:null,
        unidad_es:'cualitativo',unidad_en:'qualitative',
        tiene_items_unicos:false,rendimiento_esperado:null,rendimiento_por:null,
        acumulado_previo:0,activo:true,tipo_grafica:'ninguna',
      }:{
        especialidad_id:form.especialidad_id,actividad_id:form.actividad_id,
        tipo:form.tipo,unidad_es:form.unidad_es||'N/A',unidad_en:form.unidad_en||'N/A',
        tiene_meta:!!(form.tiene_meta&&form.es_medible),
        es_medible:!!form.es_medible,
        meta_total:form.tiene_meta&&form.es_medible&&form.meta_total?parseFloat(form.meta_total):null,
        acumulado_previo:parseFloat(form.acumulado_previo||'0'),
        rendimiento_esperado:form.rendimiento_esperado?parseFloat(form.rendimiento_esperado):null,
        rendimiento_por:form.rendimiento_por,activo:true,tipo_grafica:form.tipo_grafica,
      };
      const{error}=await supabase.from('config_actividades').upsert(payload as unknown as Record<string,unknown>,{onConflict:'actividad_id'});
      if(error) throw error;
      if(tieneDatabase&&dbNombre.trim()&&dbItemsNuevos.length>0){
        const{data:savedCfg}=await supabase.from('config_actividades').select('id').eq('actividad_id',form.actividad_id).single();
        if(savedCfg){
          const cfgId=(savedCfg as Record<string,unknown>).id as string;
          const{data:dbSaved}=await supabase.from('item_databases').upsert({config_actividad_id:cfgId,nombre:dbNombre.trim(),columnas:dbColumnas.map(c=>({nombre:c})),bloqueo_tipo:dbBloqueoTipo,activo:true}).select().single();
          if(dbSaved){
            const dbId=(dbSaved as Record<string,unknown>).id as string;
            await supabase.from('items_database').delete().eq('database_id',dbId);
            await supabase.from('items_database').insert(dbItemsNuevos.map(item=>({database_id:dbId,datos:item,bloqueado:false})));
          }
        }
      }
      showToast('ok','✅ Configuración guardada'); onRefresh();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setBusy(false); }
  }

  async function eliminarConfig(actId:string){
    if(!window.confirm('¿Eliminar la configuración? Los técnicos no podrán reportar esta actividad hasta que la reconfigures.')) return;
    const{error}=await supabase.from('config_actividades').delete().eq('actividad_id',actId);
    if(error){showToast('err',error.message);return;}
    showToast('ok','Configuración eliminada'); onRefresh();
  }

  return(
    <div className="card p-4 space-y-4">
      <div>
        <h3 className="font-bold text-[#003b7a]">Configuración de actividades ({configActs.length} configuradas)</h3>
        <p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded p-2 mt-2">⚠️ Configura cada actividad aquí antes de que los técnicos puedan reportarla.</p>
      </div>

      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <div><label className="label">Especialidad</label>
          <select className="select" value={form.especialidad_id} onChange={e=>setForm({...form,especialidad_id:e.target.value,actividad_id:''})}>
            <option value="">— Seleccionar —</option>
            {esps.map(e=><option key={e.id} value={e.id}>{e.especialidad_es}</option>)}
          </select>
        </div>
        <div><label className="label">Actividad</label>
          <select className="select" value={form.actividad_id} disabled={!form.especialidad_id} onChange={e=>selAct(e.target.value)}>
            <option value="">— Seleccionar —</option>
            {acts.map(a=>{const yaConf=configActs.some(c=>c.actividad_id===a.id);return<option key={a.id} value={a.id}>{a.actividad_es}{yaConf?' ✓':''}</option>;})}
          </select>
        </div>
      </div>

      <div className="bg-slate-50 rounded-lg p-4 space-y-4 border border-slate-200">
        <div><label className="label">Tipo de actividad</label>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
            {[{v:'A',l:'A — Con meta',d:'Cantidad con meta total definida'},{v:'B',l:'B — Acumulativa',d:'Acumula sin límite'},{v:'C',l:'C — Ítems únicos',d:'Ítems con ID único'},{v:'D',l:'D — Cualitativa',d:'Solo descripción, sin cantidad'}].map(t=>(
              <button key={t.v} onClick={()=>{
                if(t.v==='D') setForm({...form,tipo:'D',es_medible:false,tiene_meta:false,unidad_es:'cualitativo',unidad_en:'qualitative'});
                else if(t.v==='B'||t.v==='C') setForm({...form,tipo:t.v,tiene_meta:false,es_medible:true});
                else setForm({...form,tipo:t.v,tiene_meta:true,es_medible:true});
              }}
                className={`p-2 rounded-lg border text-xs text-left transition-colors ${form.tipo===t.v?'bg-[#003b7a] text-white border-[#003b7a]':'bg-white border-slate-300 text-slate-700 hover:border-[#003b7a]'}`}>
                <div className="font-bold">{t.l}</div>
                <div className={`mt-0.5 ${form.tipo===t.v?'text-blue-200':'text-slate-400'}`}>{t.d}</div>
              </button>
            ))}
          </div>
        </div>

        {form.tipo!=='D'&&(
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
            <div><label className="label">Unidad de medida (ES)</label><input className="input" value={form.unidad_es} onChange={e=>setForm({...form,unidad_es:e.target.value})} placeholder="árboles, m³, ha…"/></div>
            <div><label className="label">Unidad (EN)</label><input className="input" value={form.unidad_en} onChange={e=>setForm({...form,unidad_en:e.target.value})}/></div>
            {(form.tipo==='A')&&<>
              <div><label className="label">Meta total del proyecto</label><input type="number" className="input" value={form.meta_total} onChange={e=>setForm({...form,meta_total:e.target.value})} placeholder="Ej: 3466"/></div>
            </>}
            {(form.tipo==='A'||form.tipo==='B')&&<>
              <div><label className="label">Acumulado previo (ya ejecutado antes)</label><input type="number" className="input" value={form.acumulado_previo} onChange={e=>setForm({...form,acumulado_previo:e.target.value})} placeholder="0"/></div>
            </>}
            <div><label className="label">Rendimiento esperado</label><input type="number" className="input" value={form.rendimiento_esperado} onChange={e=>setForm({...form,rendimiento_esperado:e.target.value})}/></div>
            <div><label className="label">Rendimiento por</label>
              <select className="select" value={form.rendimiento_por} onChange={e=>setForm({...form,rendimiento_por:e.target.value})}>
                <option value="cuadrilla">cuadrilla/día</option><option value="persona">persona/día</option><option value="equipo">equipo/día</option>
              </select>
            </div>
          </div>
        )}
        {form.tipo==='D'&&<p className="text-xs text-purple-700 bg-purple-50 border border-purple-200 rounded p-2">En el reporte diario, el técnico solo podrá escribir una descripción de lo ejecutado. No se pide cantidad ni área.</p>}

        {form.tipo!=='D'&&(
          <div>
            <label className="label">Gráfica en el Dashboard</label>
            <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
              {[{v:'ninguna',l:'Ninguna',d:'Barra de progreso simple'},{v:'barras',l:'📊 Barras',d:'Cantidad por período'},{v:'tendencia',l:'📈 Tendencia',d:'Línea en el tiempo'},{v:'curva_s',l:'📐 Curva S',d:'Barras + acumulado'},{v:'torta',l:'🥧 Torta/Dona',d:'Reparto por área'},{v:'gauge',l:'⏱️ Gauge',d:'% vs meta'}].map(g=>(
                <button key={g.v} type="button" onClick={()=>setForm({...form,tipo_grafica:g.v as typeof form.tipo_grafica})}
                  className={`p-2 rounded-lg border text-xs text-left transition-colors ${form.tipo_grafica===g.v?'bg-[#003b7a] text-white border-[#003b7a]':'bg-white border-slate-300 text-slate-700 hover:border-[#003b7a]'}`}>
                  <div className="font-bold">{g.l}</div>
                  <div className={`mt-0.5 ${form.tipo_grafica===g.v?'text-blue-200':'text-slate-400'}`}>{g.d}</div>
                </button>
              ))}
            </div>
          </div>
        )}
      </div>

      {/* BASE DE DATOS DE ÍTEMS */}
      <div className="border border-slate-200 rounded-xl p-4 mt-4">
        <div className="flex items-center justify-between mb-3">
          <div>
            <div className="font-bold text-sm text-[#003b7a]">📦 Base de datos de ítems</div>
            <div className="text-xs text-slate-500">Ej: inventario de árboles, puntos de muestreo</div>
          </div>
          <div className="flex gap-2">
            <button type="button" className={`text-sm px-4 py-1.5 rounded-lg font-medium ${!tieneDatabase?'bg-[#003b7a] text-white':'bg-slate-100 text-slate-600'}`} onClick={()=>setTieneDatabase(false)}>No</button>
            <button type="button" className={`text-sm px-4 py-1.5 rounded-lg font-medium ${tieneDatabase?'bg-[#003b7a] text-white':'bg-slate-100 text-slate-600'}`} onClick={()=>setTieneDatabase(true)}>Sí</button>
          </div>
        </div>
        {tieneDatabase&&(
          <div className="space-y-4">
            <div>
              <label className="text-xs font-medium text-slate-600 block mb-1">Nombre de la base</label>
              <input className="input w-full" placeholder="Ej: Inventario árboles BSL8" value={dbNombre} onChange={e=>setDbNombre(e.target.value)}/>
            </div>
            <div>
              <label className="text-xs font-medium text-slate-600 block mb-2">Tipo de bloqueo al usar un ítem</label>
              <div className="flex gap-6">
                <label className="flex items-start gap-2 cursor-pointer">
                  <input type="radio" name="bloqueo_nuevo" checked={dbBloqueoTipo==='permanente'} onChange={()=>setDbBloqueoTipo('permanente')} className="mt-0.5"/>
                  <div><div className="text-sm font-medium">Permanente</div><div className="text-xs text-slate-500">Bloqueado para siempre al usarse</div></div>
                </label>
                <label className="flex items-start gap-2 cursor-pointer">
                  <input type="radio" name="bloqueo_nuevo" checked={dbBloqueoTipo==='temporal'} onChange={()=>setDbBloqueoTipo('temporal')} className="mt-0.5"/>
                  <div><div className="text-sm font-medium">Temporal</div><div className="text-xs text-slate-500">Bloqueado solo el día que se usa</div></div>
                </label>
              </div>
            </div>
            <div>
              <label className="text-xs font-medium text-slate-600 block mb-2">Columnas de la base</label>
              <div className="flex flex-wrap gap-2 mb-2">
                {dbColumnas.map((col,i)=>(
                  <div key={i} className="flex items-center gap-1 bg-blue-50 border border-blue-200 rounded-lg px-2 py-1">
                    <span className="text-sm text-blue-800 font-medium">{col}</span>
                    {dbColumnas.length>1&&<button type="button" className="text-blue-400 hover:text-rose-500 ml-1" onClick={()=>setDbColumnas(prev=>prev.filter((_,idx)=>idx!==i))}>✕</button>}
                  </div>
                ))}
              </div>
              <div className="flex gap-2">
                <input className="input flex-1 text-sm" placeholder="Nombre de columna..." value={nuevaColumna} onChange={e=>setNuevaColumna(e.target.value)}
                  onKeyDown={e=>{if(e.key==='Enter'&&nuevaColumna.trim()){setDbColumnas(p=>[...p,nuevaColumna.trim()]);setNuevaColumna('');}}}/>
                <button type="button" className="btn-secondary text-sm" onClick={()=>{if(nuevaColumna.trim()){setDbColumnas(p=>[...p,nuevaColumna.trim()]);setNuevaColumna('');}}}>+ Columna</button>
              </div>
            </div>
            <div>
              <label className="text-xs font-medium text-slate-600 block mb-2">Ítems ({dbItemsNuevos.length} cargados)</label>
              <div className="flex gap-2 mb-3">
                <label className="btn-secondary text-sm cursor-pointer">
                  📥 Cargar Excel
                  <input type="file" accept=".xlsx" className="hidden" onChange={async e=>{
                    const file=e.target.files?.[0];if(!file)return;
                    const rows=await leerFilasExcel(await file.arrayBuffer());
                    if(rows.length>0){
                      const cols=Object.keys(rows[0]);
                      setDbColumnas(cols);
                      setDbItemsNuevos(rows.map(r=>Object.fromEntries(Object.entries(r).map(([k,v])=>[k,String(v)]))));
                    }
                  }}/>
                </label>
                <button type="button" className="btn-secondary text-sm" onClick={()=>{setItemManual(Object.fromEntries(dbColumnas.map(c=>[c,''])));setMostrarFormItem(true);}}>+ Agregar manual</button>
              </div>
              {mostrarFormItem&&(
                <div className="border border-blue-200 bg-blue-50 rounded-xl p-3 mb-3">
                  <div className="grid grid-cols-2 gap-2 mb-2">
                    {dbColumnas.map(col=>(
                      <div key={col}>
                        <label className="text-xs text-slate-500 block mb-0.5">{col}</label>
                        <input className="input w-full text-sm" placeholder={col} value={itemManual[col]||''} onChange={e=>setItemManual(p=>({...p,[col]:e.target.value}))}/>
                      </div>
                    ))}
                  </div>
                  <div className="flex gap-2">
                    <button type="button" className="btn-primary text-sm" onClick={()=>{setDbItemsNuevos(p=>[...p,{...itemManual}]);setMostrarFormItem(false);}}>Agregar</button>
                    <button type="button" className="btn-secondary text-sm" onClick={()=>setMostrarFormItem(false)}>Cancelar</button>
                  </div>
                </div>
              )}
              {dbItemsNuevos.length>0&&(
                <div className="border border-slate-200 rounded-lg overflow-hidden">
                  <div className="bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-600 border-b">Vista previa — {dbItemsNuevos.length} ítems</div>
                  <div className="overflow-x-auto max-h-40">
                    <table className="w-full text-xs">
                      <thead><tr className="bg-slate-100">
                        {dbColumnas.map(col=><th key={col} className="text-left px-3 py-2 font-medium text-slate-600">{col}</th>)}
                        <th className="px-2 py-2"></th>
                      </tr></thead>
                      <tbody>
                        {dbItemsNuevos.slice(0,8).map((item,i)=>(
                          <tr key={i} className="border-t border-slate-100">
                            {dbColumnas.map(col=><td key={col} className="px-3 py-1.5 text-slate-700">{item[col]||'—'}</td>)}
                            <td className="px-2 py-1.5"><button type="button" className="text-rose-400 text-xs" onClick={()=>setDbItemsNuevos(p=>p.filter((_,idx)=>idx!==i))}>✕</button></td>
                          </tr>
                        ))}
                        {dbItemsNuevos.length>8&&<tr><td colSpan={dbColumnas.length+1} className="px-3 py-2 text-slate-400 text-center italic">... y {dbItemsNuevos.length-8} ítems más</td></tr>}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          </div>
        )}
      </div>

      <button className="btn-primary" disabled={busy||!form.actividad_id} onClick={save}>{busy?'Guardando…':'💾 Guardar configuración'}</button>

      {(()=>{
        const cfg=configActs.find(c=>c.actividad_id===form.actividad_id);
        if(!cfg) return null;
        return(
          <div className="border border-indigo-200 rounded-lg p-4 bg-indigo-50 space-y-3">
            <div className="flex items-center justify-between">
              <span className="font-semibold text-sm text-indigo-800">🗂️ Base de datos de ítems</span>
              {!showDbPanel&&<button className="text-xs text-indigo-600 underline" onClick={()=>loadItemDb(cfg.id)}>Configurar</button>}
            </div>
            {cfg.tiene_items_unicos&&!showDbPanel&&<p className="text-xs text-emerald-700">✅ Esta actividad tiene base de datos configurada. ({dbItems.length} ítems cargados)</p>}
            {showDbPanel&&(
              <div className="space-y-3">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div><label className="label">Nombre de la base</label><input className="input" value={dbForm.nombre} onChange={e=>setDbForm(f=>({...f,nombre:e.target.value}))} placeholder="Inventario de árboles BSL8"/></div>
                  <div><label className="label">Tipo de bloqueo</label>
                    <select className="select" value={dbForm.bloqueo_tipo} onChange={e=>setDbForm(f=>({...f,bloqueo_tipo:e.target.value as 'permanente'|'temporal'}))}>
                      <option value="permanente">Permanente (se bloquea para siempre)</option>
                      <option value="temporal">Temporal (se bloquea solo el día que se usa)</option>
                    </select>
                  </div>
                </div>
                <div>
                  <label className="label">Columnas de la base de datos</label>
                  <div className="space-y-1.5">
                    {dbForm.columnas.map((col,ci)=>(
                      <div key={ci} className="flex gap-2 items-center">
                        <input className="input flex-1" value={col.nombre} onChange={e=>setDbForm(f=>({...f,columnas:f.columnas.map((c2,k)=>k===ci?{...c2,nombre:e.target.value}:c2)}))} placeholder="Nombre columna"/>
                        <select className="select w-28" value={col.tipo} onChange={e=>setDbForm(f=>({...f,columnas:f.columnas.map((c2,k)=>k===ci?{...c2,tipo:e.target.value}:c2)}))}>
                          <option value="text">Texto</option><option value="number">Número</option>
                        </select>
                        {dbForm.columnas.length>1&&<button className="text-rose-500 text-xs px-2" onClick={()=>setDbForm(f=>({...f,columnas:f.columnas.filter((_,k)=>k!==ci)}))}>✕</button>}
                      </div>
                    ))}
                    <button className="btn-secondary text-xs" onClick={()=>setDbForm(f=>({...f,columnas:[...f.columnas,{nombre:'',tipo:'text'}]}))}>+ Columna</button>
                  </div>
                </div>
                <div className="flex gap-2 flex-wrap items-center">
                  <button className="btn-primary text-sm" disabled={dbBusy} onClick={()=>saveItemDb(cfg.id)}>{dbBusy?'Guardando…':'💾 Guardar base de datos'}</button>
                  <label className="btn-secondary text-sm cursor-pointer">
                    📥 Cargar ítems desde Excel
                    <input type="file" accept=".xlsx" className="hidden" onChange={e=>{if(e.target.files?.[0]) uploadItemsExcel(cfg.id,e.target.files[0]);}}/>
                  </label>
                </div>
                {existingDb&&<p className="text-xs text-slate-500">Base existente: <strong>{existingDb.nombre}</strong> · {dbItems.length} ítems precargados (muestra). Bloqueo: {existingDb.bloqueo_tipo}.</p>}
              </div>
            )}
          </div>
        );
      })()}

      {configActs.length>0&&(
        <div>
          <div className="font-semibold text-sm text-slate-700 mb-2">Actividades configuradas ({configActs.length})</div>
          <div className="space-y-2 max-h-72 overflow-y-auto">
            {configActs.map((c,i)=>{
              const actRow=allActs.find(e=>e.id===c.actividad_id);
              return(
                <div key={i} className="rounded-lg border border-slate-200 bg-white">
                  <div className="flex items-center gap-2 p-3">
                    <div className="flex-1 min-w-0">
                      <div className="font-medium text-sm truncate text-[#003b7a]">{actRow?.actividad_es||'—'}</div>
                      <div className="text-xs text-slate-500">{actRow?.especialidad_es||'—'}</div>
                      <div className="text-xs text-slate-400 mt-0.5">
                        {c.tipo==='D'?'Cualitativa':c.tipo==='A'&&c.meta_total?`Meta: ${c.meta_total} ${c.unidad_es}`:c.tipo==='B'?`Acumulativo · ${c.unidad_es}`:`Tipo ${c.tipo} · ${c.unidad_es}`}
                      </div>
                    </div>
                    <span className={`badge flex-shrink-0 ${c.tipo==='A'?'bg-blue-100 text-blue-800':c.tipo==='B'?'bg-green-100 text-green-800':c.tipo==='C'?'bg-purple-100 text-purple-800':'bg-rose-100 text-rose-800'}`}>{c.tipo}</span>
                    <div className="flex gap-1 flex-shrink-0">
                      {c.tipo!=='D'&&<button className="text-xs px-2 py-1 rounded bg-slate-100 text-slate-700 hover:bg-slate-200" onClick={()=>{setAjusteFor(ajusteFor===c.actividad_id?null:c.actividad_id);setAjusteForm({fecha:today(),cantidad:'',motivo:''});}}>⚖️ Ajustar</button>}
                      <button className="text-xs px-2 py-1 rounded bg-amber-100 text-amber-700 hover:bg-amber-200" onClick={()=>{const e=allActs.find(x=>x.id===c.actividad_id);if(e){const espRow=allActs.find(x=>x.especialidad_es===e.especialidad_es);setForm({...form,especialidad_id:espRow?.id||'',actividad_id:c.actividad_id});selAct(c.actividad_id);}}} >Editar</button>
                      <button className="text-xs px-2 py-1 rounded bg-rose-100 text-rose-700 hover:bg-rose-200" onClick={()=>eliminarConfig(c.actividad_id)}>Eliminar</button>
                    </div>
                  </div>
                  {ajusteFor===c.actividad_id&&(
                    <div className="border-t border-slate-100 p-3 bg-slate-50 space-y-2">
                      <p className="text-xs text-slate-500">Registra una corrección al acumulado de <strong>{actRow?.actividad_es}</strong>. Queda como un movimiento auditable (fecha, cantidad y motivo) — no se sobrescribe nada, se suma o resta al histórico.</p>
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                        <div><label className="label">Fecha del ajuste</label><input type="date" className="input" value={ajusteForm.fecha} onChange={e=>setAjusteForm(f=>({...f,fecha:e.target.value}))}/></div>
                        <div><label className="label">Cantidad ({c.unidad_es}) — negativa para restar</label><input type="number" className="input" value={ajusteForm.cantidad} onChange={e=>setAjusteForm(f=>({...f,cantidad:e.target.value}))} placeholder="Ej: 250 o -80"/></div>
                        <div className="sm:col-span-1"><label className="label">Motivo</label><input className="input" value={ajusteForm.motivo} onChange={e=>setAjusteForm(f=>({...f,motivo:e.target.value}))} placeholder="Ej: reportes en papel de junio no digitalizados"/></div>
                      </div>
                      <div className="flex gap-2">
                        <button className="btn-primary text-xs" disabled={ajusteBusy} onClick={()=>guardarAjuste(c)}>{ajusteBusy?'Guardando…':'💾 Guardar ajuste'}</button>
                        <button className="btn-secondary text-xs" onClick={()=>setAjusteFor(null)}>Cancelar</button>
                      </div>
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}

// ── USUARIOS ──────────────────────────────────────────────────────
// Llama a /api/admin con el token de la sesión: la ruta solo atiende a administradores.
async function adminApi(body:Record<string,unknown>):Promise<{ok:boolean;error?:string}>{
  const{data:{session}}=await supabase.auth.getSession();
  if(!session) return {ok:false,error:'Tu sesión venció. Vuelve a iniciar sesión.'};
  const r=await fetch('/api/admin',{method:'POST',headers:{'Content-Type':'application/json',Authorization:`Bearer ${session.access_token}`},body:JSON.stringify(body)});
  try{ return await r.json() as {ok:boolean;error?:string}; }catch{ return {ok:false,error:`Error del servidor (${r.status})`}; }
}

function UsuariosModule({showToast,yo}:{showToast:(k:'ok'|'err'|'info',m:string)=>void;yo:Profile}){
  const puede=yo.superadmin===true;
  const[users,setUsers]=useState<Profile[]>([]);
  const[form,setForm]=useState({nombre:'',correo:'',clave:'',rol:'tecnico' as UserRole,especialidad_id:''});
  const[busy,setBusy]=useState(false);
  const[loading,setLoading]=useState(true);
  const[search,setSearch]=useState('');

  async function loadUsers(){setLoading(true);const{data}=await supabase.from('profiles').select('*').order('nombre');setUsers((data||[]) as Profile[]);setLoading(false);}
  useEffect(()=>{loadUsers();},[]);

  const filtered=useMemo(()=>{const q=search.trim().toLowerCase();return q?users.filter(u=>u.nombre.toLowerCase().includes(q)||u.correo.toLowerCase().includes(q)):users;},[users,search]);

  async function createUser(){
    if(!form.nombre||!form.correo||!form.clave){showToast('err','Nombre, correo y clave son obligatorios');return;}
    if(form.clave.length<8){showToast('err','La clave debe tener mínimo 8 caracteres');return;}
    setBusy(true);
    try{
      const d=await adminApi({action:'createUser',email:form.correo,password:form.clave,nombre:form.nombre,rol:form.rol,especialidad_id:form.especialidad_id});
      if(!d.ok) throw new Error(d.error||'Error al crear usuario');
      showToast('ok','Usuario creado ✓');
      setForm({nombre:'',correo:'',clave:'',rol:'tecnico',especialidad_id:''});
      loadUsers();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setBusy(false); }
  }

  async function toggleActivo(u:Profile){
    if(!window.confirm(`¿${!u.activo?'Activar':'Desactivar'} a ${u.nombre}?\n${u.activo?'El usuario no podrá ingresar a la app.':''}`)) return;
    const{data:cambiadas,error}=await supabase.from('profiles').update({activo:!u.activo,updated_at:new Date().toISOString()}).eq('id',u.id).select('id');
    if(!error&&!cambiadas?.length){showToast('err','Solo el administrador principal puede hacer este cambio');return;}
    if(error){showToast('err','No se pudo cambiar: '+error.message);return;}
    showToast('ok',!u.activo?`${u.nombre} activado`:`${u.nombre} desactivado`);
    loadUsers();
  }

  async function cambiarRol(u:Profile,rol:string){
    if(!window.confirm(`¿Cambiar el rol de ${u.nombre} a "${rol}"?`)) return;
    const{data:cambiadas,error}=await supabase.from('profiles').update({rol,updated_at:new Date().toISOString()}).eq('id',u.id).select('id');
    if(!error&&!cambiadas?.length){showToast('err','Solo el administrador principal puede hacer este cambio');return;}
    if(error){showToast('err','No se pudo cambiar el rol: '+error.message);return;}
    showToast('ok','Rol actualizado'); loadUsers();
  }

  async function eliminar(u:Profile){
    if(!window.confirm(`⚠️ ¿ELIMINAR al usuario ${u.nombre}?\n\nEsto eliminará su acceso. Sus reportes se mantienen.`)) return;
    setBusy(true);
    try{
      const d=await adminApi({action:'deleteUser',user_id:u.id});
      if(!d.ok) throw new Error(d.error||'Error');
      showToast('ok','Usuario eliminado'); loadUsers();
    } catch(e:unknown){ showToast('err',(e as Error)?.message||'Error'); }
    finally{ setBusy(false); }
  }

  const ROLES=['admin','lider','tecnico','gerencia','cliente','visualizador','registrador'];

  return(
    <div className="card p-4 space-y-4">
      <h3 className="font-bold text-[#003b7a]">Usuarios ({users.length})</h3>
      {!puede&&<div className="text-sm bg-amber-50 border border-amber-200 text-amber-800 rounded-lg p-3">Solo el administrador principal puede crear usuarios, cambiar roles o desactivar cuentas. Aquí puedes consultar la lista.</div>}
      {puede&&<div className="bg-slate-50 rounded-lg p-3 space-y-2 border border-slate-200">
        <div className="font-semibold text-sm text-slate-700 mb-2">Crear nuevo usuario</div>
        <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
          <div><label className="label">Nombre completo</label><input className="input" value={form.nombre} onChange={e=>setForm({...form,nombre:e.target.value})}/></div>
          <div><label className="label">Correo</label><input className="input" type="email" value={form.correo} onChange={e=>setForm({...form,correo:e.target.value})}/></div>
          <div><label className="label">Clave inicial (min. 8)</label><input className="input" type="password" value={form.clave} onChange={e=>setForm({...form,clave:e.target.value})}/></div>
          <div><label className="label">Rol</label>
            <select className="select" value={form.rol} onChange={e=>setForm({...form,rol:e.target.value as UserRole})}>
              {ROLES.map(r=><option key={r} value={r}>{r.charAt(0).toUpperCase()+r.slice(1)}</option>)}
            </select>
          </div>
        </div>
        <button className="btn-primary text-xs mt-1" disabled={busy} onClick={createUser}>{busy?'Creando…':'+ Crear usuario'}</button>
      </div>}

      <input className="input" placeholder="🔎 Buscar por nombre o correo…" value={search} onChange={e=>setSearch(e.target.value)}/>

      {loading?<div className="text-sm text-slate-500 text-center py-4">Cargando usuarios…</div>:(
        <div className="space-y-2">
          {filtered.map(u=>(
            <div key={u.id} className="border border-slate-200 rounded-xl p-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
              <div className="flex items-center gap-3 min-w-0">
                <div className={`w-10 h-10 rounded-full flex items-center justify-center text-white font-bold text-sm flex-shrink-0 ${u.activo?'bg-[#003b7a]':'bg-slate-400'}`}>
                  {u.nombre?.charAt(0)?.toUpperCase()||'?'}
                </div>
                <div className="min-w-0">
                  <div className="font-semibold text-sm text-[#003b7a]">{u.nombre||'Sin nombre'}</div>
                  <div className="text-xs text-slate-500">{u.correo}</div>
                  <div className="flex items-center gap-2 mt-1">
                    <span className={`text-xs font-bold uppercase px-2 py-0.5 rounded-full ${
                      u.rol==='admin'?'bg-red-100 text-red-700':
                      u.rol==='lider'?'bg-purple-100 text-purple-700':
                      u.rol==='tecnico'?'bg-blue-100 text-blue-700':
                      u.rol==='gerencia'?'bg-amber-100 text-amber-700':
                      u.rol==='cliente'?'bg-green-100 text-green-700':
                      'bg-slate-100 text-slate-600'
                    }`}>{u.rol}</span>
                    {u.superadmin&&<span className="text-xs font-bold px-2 py-0.5 rounded-full bg-[#003b7a] text-white">Principal</span>}
                    {!u.activo&&<span className="text-xs text-rose-500 font-medium">● Inactivo</span>}
                  </div>
                </div>
              </div>
              {puede&&u.id!==yo.id&&<div className="flex items-center gap-2 flex-wrap">
                <select className="select text-xs" value={u.rol} onChange={e=>cambiarRol(u,e.target.value)}>
                  {ROLES.map(r=><option key={r} value={r}>{r}</option>)}
                </select>
                <button className={`text-xs px-3 py-1.5 rounded-lg font-medium ${u.activo?'bg-amber-100 text-amber-700 hover:bg-amber-200':'bg-emerald-100 text-emerald-700 hover:bg-emerald-200'}`} onClick={()=>toggleActivo(u)}>
                  {u.activo?'Desactivar':'Activar'}
                </button>
                <button className="text-xs px-3 py-1.5 rounded-lg font-medium bg-rose-100 text-rose-700 hover:bg-rose-200" onClick={()=>eliminar(u)} disabled={busy}>Eliminar</button>
              </div>}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
