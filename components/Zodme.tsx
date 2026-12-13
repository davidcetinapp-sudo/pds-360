'use client';
// Registros · Control de movimientos del ZODME (F-AM-502-12).
// Reemplaza el cuaderno de la entrada: cada carro que entra o sale queda registrado al momento,
// también sin señal. Reportes por rango de fechas con tablero, y Excel / PDF idénticos al formato.
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { ResponsiveContainer, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend } from 'recharts';
import { supabase, type Profile } from '@/lib/supabase';
import { Icono } from '@/components/Icono';
import { Badge, Encabezado, Modal } from '@/components/KitAmbiental';
import {
  CODIGO_FORMATO, MATERIALES_BASE, formatoPlaca, descargarExcel, excelFormato, fechaDMY, fmtM3, hojaFormatoHTML, hora12, horaHM,
  imprimirFormato, nombreArchivo, ordenar, ANCHO_HOJA_PX, type MaterialZodme, type MovZodme, type Movimiento, type VehiculoZodme,
} from '@/lib/zodme/formato';
import { encolar, enviarCola, esErrorDeRed, fila, guardarMateriales, guardarRecientes, guardarVehiculos, leerCola, leerMateriales, leerRecientes, leerVehiculos, quitarDeCola } from '@/lib/zodme/cola';
import { PROYECTO_NOMBRE } from '@/lib/proyecto';

type Toast=(k:'ok'|'err'|'info',m:string)=>void;
interface AreaMin{ id:string; area_es:string }
export type VistaZodme='dia'|'form'|'reportes'|'vehiculos';

const COLOR_ENTRADA='#1f5fae', COLOR_SALIDA='#d98a00';   // validados para daltonismo (ΔE 29,5)
const iso=(d:Date)=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
const hoyISO=()=>iso(new Date());
const horaAhora=()=>{ const d=new Date(); return `${String(d.getHours()).padStart(2,'0')}:${String(d.getMinutes()).padStart(2,'0')}`; };
const sumarDias=(f:string,n:number)=>{ const[y,m,d]=f.split('-').map(Number); return iso(new Date(y,m-1,d+n)); };
const noCacheTs=()=>new Date(Date.now()+86400000).toISOString();
const uuid=()=>(typeof crypto!=='undefined'&&'randomUUID' in crypto)?crypto.randomUUID():'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g,c=>{const r=Math.random()*16|0;return (c==='x'?r:(r&3|8)).toString(16);});
const normPlaca=(p:string|null|undefined)=>formatoPlaca(p);
const fechaLarga=(f:string)=>{ const[y,m,d]=f.split('-').map(Number); return new Date(y,m-1,d).toLocaleDateString('es-CO',{weekday:'long',day:'numeric',month:'long'}); };

const puedeRegistrar=(u:Profile)=>['admin','lider','tecnico'].includes(u.rol);
const puedeModificar=(u:Profile,m:MovZodme)=>(!!m.usuario_id&&m.usuario_id===u.id)||['admin','lider'].includes(u.rol);

/** Valores ya usados, del más frecuente al menos frecuente. */
function frecuentes(lista:(string|null|undefined)[], extra:string[]=[]){
  const c=new Map<string,number>();
  for(const v of lista){ const t=(v||'').trim(); if(t) c.set(t,(c.get(t)||0)+1); }
  for(const v of extra) if(!c.has(v)) c.set(v,0);
  return [...c.entries()].sort((a,b)=>b[1]-a[1]||a[0].localeCompare(b[0])).map(x=>x[0]);
}

/** Todas las filas de un rango (Supabase entrega máximo 1000 por consulta). */
async function cargarRango(desde:string, hasta:string):Promise<MovZodme[]>{
  const out:MovZodme[]=[];
  for(let i=0;;i+=1000){
    const{data,error}=await supabase.from('zodme_movimientos').select('*').gte('fecha',desde).lte('fecha',hasta)
      .lte('created_at',noCacheTs()).order('fecha').order('hora').order('created_at').range(i,i+999);
    if(error) throw error;
    out.push(...(data as MovZodme[]));
    if(!data||data.length<1000) break;
  }
  return out;
}

// ══════════════════════════════════════════════════════════════════════
export function ZodmeModule({user,areas,showToast,inicial='dia'}:{user:Profile;areas:AreaMin[];showToast:Toast;inicial?:VistaZodme}){
  const[vista,setVista]=useState<VistaZodme>(inicial);
  const[dia,setDia]=useState(hoyISO());
  const[movsDia,setMovsDia]=useState<MovZodme[]>([]);
  const[recientes,setRecientes]=useState<MovZodme[]>(()=>typeof window!=='undefined'?leerRecientes():[]);
  const[cola,setCola]=useState(()=>typeof window!=='undefined'?leerCola().length:0);
  const[sinSenal,setSinSenal]=useState(false);
  const[cargando,setCargando]=useState(true);
  const[version,setVersion]=useState(0);
  const[editando,setEditando]=useState<MovZodme|null>(null);
  const[nuevoTipo,setNuevoTipo]=useState<Movimiento>('entrada');
  const[materiales,setMateriales]=useState<MaterialZodme[]>(()=>{ const l=typeof window!=='undefined'?leerMateriales():[]; return l.length?l:MATERIALES_BASE; });
  useEffect(()=>{
    let vivo=true;
    supabase.from('zodme_materiales').select('id,nombre,movimiento,activo,orden').eq('activo',true).order('orden').order('nombre')
      .then(({data,error})=>{ if(!vivo||error||!data?.length) return; setMateriales(data as MaterialZodme[]); guardarMateriales(data as MaterialZodme[]); });
    return()=>{ vivo=false; };
  },[]);
  // Listado de vehículos: placa → conductor y volumen. Copia en el teléfono para usarlo sin señal.
  const[vehiculos,setVehiculos]=useState<VehiculoZodme[]>(()=>typeof window!=='undefined'?leerVehiculos():[]);
  const cargarVehiculos=useCallback(async()=>{
    const{data,error}=await supabase.from('zodme_vehiculos').select('id,placa,conductor,volumen_m3,activo').eq('activo',true).order('placa');
    if(error||!data) return;
    setVehiculos(data as VehiculoZodme[]); guardarVehiculos(data as VehiculoZodme[]);
  },[]);
  useEffect(()=>{ const t=setTimeout(()=>{ void cargarVehiculos(); },0); return()=>clearTimeout(t); },[cargarVehiculos]);
  /** Crea o actualiza un vehículo. Lanza error con un mensaje claro. */
  async function guardarVehiculo(v:{id?:string;placa:string;conductor:string|null;volumen_m3:number|null}):Promise<VehiculoZodme>{
    const placa=normPlaca(v.placa);
    const dup=vehiculos.find(x=>x.id!==v.id&&normPlaca(x.placa)===placa);
    if(dup) throw new Error(`La placa ${placa} ya está en el listado.`);
    const datos={placa,conductor:v.conductor,volumen_m3:v.volumen_m3};
    const q=v.id?supabase.from('zodme_vehiculos').update(datos).eq('id',v.id):supabase.from('zodme_vehiculos').insert(datos);
    const{data,error}=await q.select('id,placa,conductor,volumen_m3,activo');
    if(error){
      if(esErrorDeRed(error)) throw new Error('Se necesita señal para guardar el vehículo.');
      if(error.code==='23505') throw new Error(`La placa ${placa} ya está en el listado.`);
      throw new Error(`No se guardó el vehículo: ${error.message}`);
    }
    if(!data?.length) throw new Error('No tienes permiso para cambiar el listado de vehículos.');
    const g=data[0] as VehiculoZodme;
    setVehiculos(l=>{ const n=[...l.filter(x=>x.id!==g.id),g].sort((a,b)=>a.placa.localeCompare(b.placa)); guardarVehiculos(n); return n; });
    return g;
  }
  async function quitarVehiculo(v:VehiculoZodme){
    const{data,error}=await supabase.from('zodme_vehiculos').delete().eq('id',v.id).select('id');
    if(error) throw new Error(esErrorDeRed(error)?'Se necesita señal para quitar el vehículo.':`No se quitó: ${error.message}`);
    if(!data?.length) throw new Error('Solo un líder o un administrador puede quitar vehículos.');
    setVehiculos(l=>{ const n=l.filter(x=>x.id!==v.id); guardarVehiculos(n); return n; });
    showToast('ok',`${v.placa} quitado del listado`);
  }
  /** Al guardar un movimiento: agrega la placa nueva al listado o actualiza el conductor habitual. Sin señal no estorba. */
  async function recordarVehiculo(m:MovZodme, actualizarConductor:boolean){
    if(!m.placa) return;
    const v=vehiculos.find(x=>normPlaca(x.placa)===normPlaca(m.placa));
    try{
      if(!v) await guardarVehiculo({placa:m.placa,conductor:m.conductor,volumen_m3:m.volumen_m3});
      else if(actualizarConductor&&m.conductor&&m.conductor!==v.conductor){
        await guardarVehiculo({id:v.id,placa:v.placa,conductor:m.conductor,volumen_m3:v.volumen_m3});
        showToast('info',`${v.placa}: ahora el conductor es ${m.conductor}`);
      }
    }catch{ /* sin señal o sin permiso: el movimiento ya quedó guardado */ }
  }

  async function agregarMaterial(nombre:string, movimiento:Movimiento):Promise<MaterialZodme>{
    const ya=materiales.find(m=>m.nombre.trim().toLowerCase()===nombre.toLowerCase());
    if(ya) return ya;
    const{data,error}=await supabase.from('zodme_materiales').insert({nombre,movimiento,orden:100}).select('id,nombre,movimiento,activo,orden').single();
    if(error){
      if(esErrorDeRed(error)) throw new Error('Se necesita señal para agregar un material nuevo.');
      if(error.code==='23505') throw new Error(`«${nombre}» ya existe en la lista.`);
      throw new Error(`No se agregó el material: ${error.message}`);
    }
    const nuevo=data as MaterialZodme; const l=[...materiales,nuevo]; setMateriales(l); guardarMateriales(l);
    showToast('ok',`Material «${nombre}» agregado`);
    return nuevo;
  }

  const recargar=useCallback(()=>{ setCargando(true); setVersion(v=>v+1); },[]);
  const cambiarDia=(d:string)=>{ setCargando(true); setDia(d); };

  useEffect(()=>{
    let vivo=true; const d=dia;
    (async()=>{ try{
      const[a,b]=await Promise.all([
        supabase.from('zodme_movimientos').select('*').eq('fecha',d).lte('created_at',noCacheTs()).order('hora').order('created_at'),
        supabase.from('zodme_movimientos').select('*').lte('created_at',noCacheTs()).order('fecha',{ascending:false}).order('hora',{ascending:false,nullsFirst:false}).limit(600),
      ]);
      const err=a.error||b.error; if(err) throw err;
      if(!vivo) return;
      setMovsDia(a.data as MovZodme[]); setRecientes(b.data as MovZodme[]); guardarRecientes(b.data as MovZodme[]); setSinSenal(false);
    }catch(e){
      if(!vivo) return;
      if(esErrorDeRed(e)){ setSinSenal(true); setMovsDia(leerRecientes().filter(m=>m.fecha===d)); }
      else showToast('err',`No se pudo cargar el registro del ZODME: ${(e as Error).message}`);
    }finally{ if(vivo) setCargando(false); } })();
    return()=>{ vivo=false; };
  },[dia,version,showToast]);

  const sincronizar=useCallback(async(avisar=false)=>{
    const r=await enviarCola(); setCola(r.pendientes);
    if(r.error) showToast('err',`Un registro guardado en el teléfono no se pudo enviar: ${r.error}`);
    else if(r.enviados){ showToast('ok',`${r.enviados} ${r.enviados===1?'registro enviado':'registros enviados'}`); recargar(); }
    else if(avisar&&r.pendientes) showToast('info','Sigue sin señal. Se enviarán solos al volver la conexión.');
  },[recargar,showToast]);
  useEffect(()=>{
    const t0=setTimeout(()=>sincronizar(),0);
    const alVolver=()=>sincronizar();
    window.addEventListener('online',alVolver);
    const t=setInterval(()=>sincronizar(),45000);
    return()=>{ clearTimeout(t0); window.removeEventListener('online',alVolver); clearInterval(t); };
  },[sincronizar]);

  // Lo del día incluye lo que aún está en el teléfono.
  const pendientes=useMemo(()=>{ void cola; return typeof window!=='undefined'?leerCola():[]; },[cola]);
  const delDia=useMemo(()=>{
    const ids=new Set(movsDia.map(m=>m.id));
    return ordenar([...movsDia,...pendientes.filter(p=>p.fecha===dia&&!ids.has(p.id))]);
  },[movsDia,pendientes,dia]);

  // Guardar uno nuevo: primero al teléfono, luego se intenta enviar.
  async function guardarNuevo(m:MovZodme){
    encolar(m);
    setMovsDia(p=>m.fecha===dia?[...p.filter(x=>x.id!==m.id),m]:p);
    setRecientes(p=>[m,...p]);
    const r=await enviarCola(); setCola(r.pendientes);
    const pend=leerCola().some(c=>c.id===m.id);
    if(r.error) showToast('err',`Quedó guardado en el teléfono, pero no se pudo enviar: ${r.error}`);
    else if(pend) showToast('info',`${m.placa||'El registro'} guardado en el teléfono. Se enviará al volver la señal.`);
    else showToast('ok',`${m.movimiento==='entrada'?'Entrada':'Salida'} de ${m.placa} registrada`);
    if(!pend) recargar();
  }
  async function guardarEdicion(m:MovZodme){
    if(leerCola().some(c=>c.id===m.id)){ encolar(m); setCola(leerCola().length); showToast('ok','Cambios guardados en el teléfono'); return; }
    const{data,error}=await supabase.from('zodme_movimientos').update(fila(m)).eq('id',m.id).select('id');
    if(error) throw new Error(esErrorDeRed(error)?'Se necesita señal para cambiar un registro ya enviado.':`No se guardaron los cambios: ${error.message}`);
    if(!data?.length) throw new Error('No tienes permiso para cambiar este registro.');
    showToast('ok','Cambios guardados'); recargar();
  }
  async function eliminar(m:MovZodme){
    if(leerCola().some(c=>c.id===m.id)){ quitarDeCola(m.id); setCola(leerCola().length); }
    else{
      const{data,error}=await supabase.from('zodme_movimientos').delete().eq('id',m.id).select('id');
      if(error) throw new Error(esErrorDeRed(error)?'Se necesita señal para eliminar un registro ya enviado.':`No se eliminó: ${error.message}`);
      if(!data?.length) throw new Error('No tienes permiso para eliminar este registro.');
    }
    setMovsDia(p=>p.filter(x=>x.id!==m.id));
    showToast('ok','Registro eliminado'); recargar();
  }

  const abrirNuevo=(t:Movimiento)=>{ setEditando(null); setNuevoTipo(t); setVista('form'); window.scrollTo({top:0}); };
  const volver=()=>{ setVista('dia'); setEditando(null); window.scrollTo({top:0}); };

  return(
    <div className="max-w-5xl mx-auto">
      {sinSenal&&<div className="mb-3 rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-2.5 text-sm"><b>Sin señal.</b> Puedes seguir registrando: queda en el teléfono y se envía al volver la conexión.</div>}
      {cola>0&&<div className="mb-3 rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-2.5 text-sm flex items-center justify-between gap-3">
        <span><b>{cola} {cola===1?'registro':'registros'} por enviar.</b> Están guardados en el teléfono y se envían solos al volver la señal.</span>
        <button className="btn-secondary !min-h-[36px] text-xs shrink-0" onClick={()=>sincronizar(true)}>Enviar ahora</button></div>}

      {vista==='dia'&&<VistaDia user={user} dia={dia} setDia={cambiarDia} movs={delDia} pendientes={pendientes} cargando={cargando}
        onNuevo={abrirNuevo} onAbrir={m=>{ setEditando(m); setVista('form'); window.scrollTo({top:0}); }} onReportes={()=>{ setVista('reportes'); window.scrollTo({top:0}); }}
        onVehiculos={()=>{ setVista('vehiculos'); window.scrollTo({top:0}); }}/>}
      {vista==='form'&&<FormMovimiento key={editando?.id||`nuevo-${nuevoTipo}`} user={user} areas={areas} recientes={recientes} tipoInicial={nuevoTipo}
        materiales={materiales} onAgregarMaterial={agregarMaterial} vehiculos={vehiculos} onRecordarVehiculo={recordarVehiculo}
        edicion={editando} soloLectura={!!editando&&!puedeModificar(user,editando)} showToast={showToast}
        onVolver={volver} onGuardarNuevo={guardarNuevo} onGuardarEdicion={async m=>{ await guardarEdicion(m); volver(); }} onEliminar={async m=>{ await eliminar(m); volver(); }}/>}
      {vista==='vehiculos'&&<Vehiculos user={user} vehiculos={vehiculos} recientes={recientes} onGuardar={guardarVehiculo} onQuitar={quitarVehiculo}
        onRecargar={cargarVehiculos} showToast={showToast} onVolver={volver}/>}
      {vista==='reportes'&&<Reportes user={user} showToast={showToast} onVolver={inicial==='reportes'?undefined:volver}/>}
    </div>
  );
}

// ── 1. El día ──────────────────────────────────────────────────────────
function VistaDia({user,dia,setDia,movs,pendientes,cargando,onNuevo,onAbrir,onReportes,onVehiculos}:{
  user:Profile; dia:string; setDia:(d:string)=>void; movs:MovZodme[]; pendientes:MovZodme[]; cargando:boolean;
  onNuevo:(t:Movimiento)=>void; onAbrir:(m:MovZodme)=>void; onReportes:()=>void; onVehiculos:()=>void;
}){
  const ent=movs.filter(m=>m.movimiento==='entrada'), sal=movs.filter(m=>m.movimiento==='salida');
  const m3=(l:MovZodme[])=>l.reduce((a,m)=>a+(+(m.volumen_m3||0)),0);
  const pend=new Set(pendientes.map(p=>p.id));
  const esHoy=dia===hoyISO();
  return(
    <div className="space-y-4">
      <Encabezado titulo="Control de movimientos del ZODME" sub={`Registros · ${CODIGO_FORMATO}`}
        derecha={<div className="flex flex-wrap gap-2">
          <button className="btn-secondary !min-h-[40px]" onClick={onVehiculos}><Icono nombre="maquina" className="w-5 h-5"/>Vehículos</button>
          <button className="btn-secondary !min-h-[40px]" onClick={onReportes}><Icono nombre="avance" className="w-5 h-5"/>Reportes y descargas</button></div>}/>
      <div className="flex items-center gap-2">
        <button className="btn-secondary !min-h-[40px] !px-3" aria-label="Día anterior" onClick={()=>setDia(sumarDias(dia,-1))}><Icono nombre="atras" className="w-5 h-5"/></button>
        <input type="date" className="input !min-h-[40px] max-w-[180px]" value={dia} max={hoyISO()} onChange={e=>e.target.value&&setDia(e.target.value)} aria-label="Día"/>
        <button className="btn-secondary !min-h-[40px] !px-3" aria-label="Día siguiente" disabled={esHoy} onClick={()=>setDia(sumarDias(dia,1))}><Icono nombre="adelante" className="w-5 h-5"/></button>
        <span className="text-[13px] text-suave capitalize hidden sm:inline">{esHoy?'Hoy · ':''}{fechaLarga(dia)}</span>
      </div>
      <div className="grid grid-cols-2 gap-3">
        <Tile titulo="Entradas" valor={ent.length} detalle={`${fmtM3(m3(ent))||0} m³`} color={COLOR_ENTRADA}/>
        <Tile titulo="Salidas" valor={sal.length} detalle={`${fmtM3(m3(sal))||0} m³`} color={COLOR_SALIDA}/>
      </div>
      {puedeRegistrar(user)&&<div className="grid grid-cols-2 gap-3">
        <button className="btn-primary !min-h-[56px] !text-base" onClick={()=>onNuevo('entrada')}>+ Registrar entrada</button>
        <button className="btn-sol !min-h-[56px] !text-base" onClick={()=>onNuevo('salida')}>+ Registrar salida</button>
      </div>}
      <section>
        <h2 className="text-xs font-bold uppercase tracking-wide text-suave mb-2">Movimientos {esHoy?'de hoy':`del ${fechaDMY(dia)}`} · {movs.length}</h2>
        <div className="card divide-y divide-linea">
          {movs.map(m=>(
            <button key={m.id} onClick={()=>onAbrir(m)} className="w-full p-3 flex items-center gap-3 text-left hover:bg-fondo">
              <span className="w-1.5 self-stretch rounded-full" style={{background:m.movimiento==='entrada'?COLOR_ENTRADA:COLOR_SALIDA}} aria-hidden="true"/>
              <span className="text-[14px] font-bold tabular-nums w-[74px] shrink-0 whitespace-nowrap">{hora12(m.hora)||'—'}</span>
              <span className="flex-1 min-w-0">
                <b className="block text-[15px] tracking-wide">{normPlaca(m.placa)||'Sin placa'}{m.conductor?<span className="font-medium text-suave tracking-normal"> · {m.conductor}</span>:null}</b>
                <span className="block text-[12.5px] text-suave truncate">{[m.tipo_material,[m.origen,m.destino].filter(Boolean).join(' → '),m.celda].filter(Boolean).join(' · ')||'Sin detalle'}</span>
              </span>
              <span className="text-right shrink-0">
                <b className="block text-[15px] tabular-nums">{m.volumen_m3!==null&&m.volumen_m3!==undefined?`${fmtM3(m.volumen_m3)} m³`:'—'}</b>
                {pend.has(m.id)?<Badge tono="sol">En el teléfono</Badge>:<Badge tono={m.movimiento==='entrada'?'azul':'sol'}>{m.movimiento==='entrada'?'Entrada':'Salida'}</Badge>}
              </span>
            </button>))}
          {!movs.length&&<p className="p-4 text-sm text-suave">{cargando?'Cargando…':'No hay movimientos registrados este día.'}</p>}
        </div>
      </section>
    </div>
  );
}

function Tile({titulo,valor,detalle,color}:{titulo:string;valor:string|number;detalle?:string;color?:string}){
  return(
    <div className="card p-3.5">
      <div className="flex items-center gap-1.5 text-[12.5px] font-semibold text-suave">{color&&<span className="w-2.5 h-2.5 rounded-sm" style={{background:color}} aria-hidden="true"/>}{titulo}</div>
      <div className="text-[26px] font-bold tabular-nums leading-tight">{valor}</div>
      {detalle&&<div className="text-[13px] text-suave tabular-nums">{detalle}</div>}
    </div>
  );
}

// ── Elegir vehículo: listado con búsqueda; los más usados primero ─────
const sinEsp=(t:string)=>t.toUpperCase().replace(/[\s\-.]+/g,'');
const sinTildes=(t:string)=>t.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
function ordenarPorUso(vehiculos:VehiculoZodme[], recientes:MovZodme[]){
  const uso=new Map<string,number>();
  for(const m of recientes){ const p=normPlaca(m.placa); if(p) uso.set(p,(uso.get(p)||0)+1); }
  return [...vehiculos].sort((a,b)=>(uso.get(normPlaca(b.placa))||0)-(uso.get(normPlaca(a.placa))||0)||a.placa.localeCompare(b.placa));
}
function filtrarVeh(l:VehiculoZodme[], q:string){
  const t=q.trim(); if(!t) return l;
  const p=sinEsp(t), n=sinTildes(t);
  return l.filter(v=>sinEsp(v.placa).includes(p)||sinTildes(v.conductor||'').includes(n));
}

function SelectorVehiculo({vehiculos,recientes,actual,onElegir,onCerrar}:{
  vehiculos:VehiculoZodme[]; recientes:MovZodme[]; actual:string; onElegir:(placa:string)=>void; onCerrar:()=>void;
}){
  const[q,setQ]=useState('');
  const ordenados=useMemo(()=>ordenarPorUso(vehiculos,recientes),[vehiculos,recientes]);
  const lista=filtrarVeh(ordenados,q);
  const placaNueva=normPlaca(q);
  const esPlaca=/^[A-Z]{3} \d{2,3}[A-Z]?$/.test(placaNueva)||/^[A-Z0-9]{5,7}$/.test(sinEsp(q));
  const yaExiste=vehiculos.some(v=>normPlaca(v.placa)===placaNueva);
  return(
    <Modal titulo="Elegir vehículo" onCerrar={onCerrar}>
      <div className="space-y-3">
        <input className="input !text-lg tracking-wide" autoFocus aria-label="Buscar placa o conductor" placeholder="Buscar placa o conductor" value={q}
          onChange={e=>setQ(e.target.value)} onKeyDown={e=>{ if(e.key==='Enter'){ e.preventDefault(); if(lista.length===1) onElegir(lista[0].placa); else if(esPlaca&&!yaExiste) onElegir(placaNueva); } }}/>
        {esPlaca&&!yaExiste&&<button type="button" className="w-full rounded-xl border-2 border-dashed border-marca text-marca font-bold p-3 text-left"
          onClick={()=>onElegir(placaNueva)}>+ Usar placa nueva <span className="tracking-widest">{placaNueva}</span>
          <span className="block text-[12.5px] font-medium text-suave">Se agrega al listado al guardar el registro.</span></button>}
        <div className="divide-y divide-linea -mx-1 max-h-[55vh] overflow-y-auto">
          {lista.map(v=>(
            <button key={v.id} type="button" onClick={()=>onElegir(v.placa)}
              className={`w-full px-2 py-3 flex items-center gap-3 text-left rounded-lg hover:bg-fondo ${normPlaca(actual)===normPlaca(v.placa)?'bg-fondo':''}`}>
              <b className="text-[17px] tracking-widest w-[92px] shrink-0">{v.placa}</b>
              <span className="flex-1 min-w-0 text-[14px] truncate">{v.conductor||<span className="text-tenue">Sin conductor</span>}</span>
              {v.volumen_m3!==null&&v.volumen_m3!==undefined&&<span className="text-[13px] text-suave tabular-nums shrink-0">{fmtM3(v.volumen_m3)} m³</span>}
            </button>))}
          {!lista.length&&<p className="text-sm text-suave p-3">{vehiculos.length?'Ningún vehículo coincide.':'Aún no hay vehículos en el listado.'} {esPlaca?'Usa el botón de arriba para la placa nueva.':'Escribe la placa completa para agregarla.'}</p>}
        </div>
      </div>
    </Modal>
  );
}

// ── Listado de vehículos: agregar, cambiar conductor, quitar ──────────
function Vehiculos({user,vehiculos,recientes,onGuardar,onQuitar,onRecargar,showToast,onVolver}:{
  user:Profile; vehiculos:VehiculoZodme[]; recientes:MovZodme[]; showToast:Toast; onVolver:()=>void; onRecargar:()=>Promise<void>;
  onGuardar:(v:{id?:string;placa:string;conductor:string|null;volumen_m3:number|null})=>Promise<VehiculoZodme>; onQuitar:(v:VehiculoZodme)=>Promise<void>;
}){
  const[q,setQ]=useState('');
  const[edit,setEdit]=useState<{id?:string;placa:string;conductor:string;volumen:string}|null>(null);
  const[original,setOriginal]=useState<VehiculoZodme|null>(null);
  const[ocupado,setOcupado]=useState(false);
  const[confirmarQuitar,setConfirmarQuitar]=useState(false);
  useEffect(()=>{ void onRecargar(); },[onRecargar]);
  const ordenados=useMemo(()=>ordenarPorUso(vehiculos,recientes),[vehiculos,recientes]);
  const viajes=useMemo(()=>{ const c=new Map<string,number>(); for(const m of recientes){ const p=normPlaca(m.placa); if(p) c.set(p,(c.get(p)||0)+1); } return c; },[recientes]);
  const lista=filtrarVeh(ordenados,q);
  const puede=puedeRegistrar(user), puedeQuitar=['admin','lider'].includes(user.rol);
  const abrir=(v:VehiculoZodme|null)=>{ setOriginal(v); setConfirmarQuitar(false);
    setEdit(v?{id:v.id,placa:v.placa,conductor:v.conductor||'',volumen:v.volumen_m3===null||v.volumen_m3===undefined?'':String(v.volumen_m3)}:{placa:'',conductor:'',volumen:''}); };
  async function guardar(){
    if(!edit) return;
    const placa=normPlaca(edit.placa);
    if(!/^[A-Z0-9 ]{5,8}$/.test(placa)){ showToast('err','Escribe una placa válida, por ejemplo ABC 123'); return; }
    const vol=edit.volumen.trim()===''?null:Number(edit.volumen.replace(',','.'));
    if(vol!==null&&(Number.isNaN(vol)||vol<0)){ showToast('err','El volumen debe ser un número, por ejemplo 15'); return; }
    setOcupado(true);
    try{ await onGuardar({id:edit.id,placa,conductor:edit.conductor.trim()||null,volumen_m3:vol}); showToast('ok',edit.id?`${placa} actualizado`:`${placa} agregado al listado`); setEdit(null); }
    catch(e){ showToast('err',(e as Error).message); }
    finally{ setOcupado(false); }
  }
  return(
    <div className="space-y-4">
      <Encabezado titulo="Vehículos" sub={`Control ZODME · ${vehiculos.length} en el listado`} onVolver={onVolver} textoVolver="Movimientos del día"
        derecha={puede?<button className="btn-primary !min-h-[40px]" onClick={()=>abrir(null)}>+ Agregar vehículo</button>:undefined}/>
      <p className="text-[13px] text-suave">Al registrar un movimiento se elige la placa de este listado y el conductor y el volumen se llenan solos. Si cambia el conductor de un vehículo, cámbialo aquí o directamente al registrar.</p>
      <input className="input" aria-label="Buscar vehículo" placeholder="Buscar placa o conductor" value={q} onChange={e=>setQ(e.target.value)}/>
      <div className="card divide-y divide-linea">
        {lista.map(v=>(
          <button key={v.id} type="button" className="w-full p-3 flex items-center gap-3 text-left hover:bg-fondo" onClick={()=>abrir(v)}>
            <b className="text-[16px] tracking-widest w-[92px] shrink-0">{v.placa}</b>
            <span className="flex-1 min-w-0"><span className="block text-[14px] truncate">{v.conductor||<span className="text-tenue">Sin conductor</span>}</span>
              <span className="block text-[12px] text-suave">{v.volumen_m3!==null&&v.volumen_m3!==undefined?`${fmtM3(v.volumen_m3)} m³ por viaje`:'Sin volumen'}{viajes.get(normPlaca(v.placa))?` · ${viajes.get(normPlaca(v.placa))} viajes recientes`:''}</span></span>
            <Icono nombre="adelante" className="w-4 h-4 text-tenue shrink-0"/>
          </button>))}
        {!lista.length&&<p className="p-4 text-sm text-suave">{vehiculos.length?'Ningún vehículo coincide.':'Aún no hay vehículos. Agrega el primero.'}</p>}
      </div>
      {edit&&<Modal titulo={edit.id?`Vehículo ${original?.placa||''}`:'Agregar vehículo'} onCerrar={()=>setEdit(null)}>
        {confirmarQuitar&&original
          ?<div className="space-y-3">
              <p className="text-[15px]">¿Quitar <b>{original.placa}</b> del listado? Los registros que ya tiene no se borran.</p>
              <div className="flex gap-2"><button className="btn-secondary flex-1" onClick={()=>setConfirmarQuitar(false)}>Cancelar</button>
                <button className="btn-primary flex-1 !bg-alerta !border-alerta" disabled={ocupado} onClick={async()=>{ setOcupado(true); try{ await onQuitar(original); setEdit(null); }catch(e){ showToast('err',(e as Error).message); }finally{ setOcupado(false); } }}>{ocupado?'Quitando…':'Sí, quitar'}</button></div>
            </div>
          :<div className="space-y-3">
              <div><label className="label" htmlFor="v-placa">Placa</label><input id="v-placa" className="input !text-lg !font-bold tracking-widest uppercase" disabled={!puede||ocupado} value={edit.placa} placeholder="ABC 123"
                onChange={e=>setEdit({...edit,placa:e.target.value.toUpperCase()})} onBlur={e=>setEdit({...edit,placa:normPlaca(e.target.value)})}/></div>
              <div><label className="label" htmlFor="v-cond">Conductor</label><input id="v-cond" className="input" disabled={!puede||ocupado} value={edit.conductor} onChange={e=>setEdit({...edit,conductor:e.target.value})}/></div>
              <div><label className="label" htmlFor="v-vol">Volumen por viaje (m³)</label><input id="v-vol" className="input tabular-nums" inputMode="decimal" disabled={!puede||ocupado} value={edit.volumen} placeholder="15"
                onChange={e=>setEdit({...edit,volumen:e.target.value.replace(/[^\d.,]/g,'')})}/></div>
              {puede?<div className="flex gap-2">
                {edit.id&&puedeQuitar&&<button className="btn-secondary !text-alerta" disabled={ocupado} onClick={()=>setConfirmarQuitar(true)}>Quitar</button>}
                <button className="btn-primary flex-1" disabled={ocupado} onClick={guardar}>{ocupado?'Guardando…':edit.id?'Guardar cambios':'Agregar'}</button></div>
                :<p className="text-xs text-tenue">Solo quien registra movimientos puede cambiar el listado.</p>}
            </div>}
      </Modal>}
    </div>
  );
}

// ── 2. Registrar / editar un movimiento ────────────────────────────────
interface Campos{ movimiento:Movimiento; fecha:string; hora:string; placa:string; conductor:string; origen:string; destino:string;
  tipo_material:string; volumen:string; celda:string; responsable:string; observaciones:string }

function FormMovimiento({user,areas,recientes,tipoInicial,materiales,onAgregarMaterial,vehiculos,onRecordarVehiculo,edicion,soloLectura,showToast,onVolver,onGuardarNuevo,onGuardarEdicion,onEliminar}:{
  user:Profile; areas:AreaMin[]; recientes:MovZodme[]; tipoInicial:Movimiento; edicion:MovZodme|null; soloLectura:boolean; showToast:Toast;
  materiales:MaterialZodme[]; onAgregarMaterial:(nombre:string,mov:Movimiento)=>Promise<MaterialZodme>;
  vehiculos:VehiculoZodme[]; onRecordarVehiculo:(m:MovZodme,actualizarConductor:boolean)=>Promise<void>;
  onVolver:()=>void; onGuardarNuevo:(m:MovZodme)=>Promise<void>; onGuardarEdicion:(m:MovZodme)=>Promise<void>; onEliminar:(m:MovZodme)=>Promise<void>;
}){
  const inicial=():Campos=>edicion
    ?{movimiento:edicion.movimiento,fecha:edicion.fecha,hora:horaHM(edicion.hora),placa:edicion.placa||'',conductor:edicion.conductor||'',origen:edicion.origen||'',destino:edicion.destino||'',
      tipo_material:edicion.tipo_material||'',volumen:edicion.volumen_m3===null||edicion.volumen_m3===undefined?'':String(edicion.volumen_m3),celda:edicion.celda||'',responsable:edicion.responsable||'',observaciones:edicion.observaciones||''}
    :{movimiento:tipoInicial,fecha:hoyISO(),hora:horaAhora(),placa:'',conductor:'',origen:'',destino:'',tipo_material:'',volumen:'',celda:'',responsable:user.nombre,observaciones:''};
  const[c,setC]=useState<Campos>(inicial);
  const[guardando,setGuardando]=useState(false);
  const[confirmar,setConfirmar]=useState(false);
  const set=(p:Partial<Campos>)=>setC(x=>({...x,...p}));
  const[nuevoMat,setNuevoMat]=useState<{nombre:string;mov:Movimiento}|null>(null);
  const[agregando,setAgregando]=useState(false);
  /** Elegir un material marca solo la entrada o salida que le corresponde (se puede cambiar a mano). */
  const elegirMaterial=(m:MaterialZodme)=>{
    if(c.tipo_material===m.nombre){ set({tipo_material:''}); return; }
    set({tipo_material:m.nombre,...(m.movimiento?{movimiento:m.movimiento}:{})});
  };
  async function confirmarMaterial(){
    if(!nuevoMat) return; const nombre=nuevoMat.nombre.trim().replace(/\s+/g,' ');
    if(!nombre){ showToast('err','Escribe el nombre del material'); return; }
    setAgregando(true);
    try{ const m=await onAgregarMaterial(nombre.charAt(0).toUpperCase()+nombre.slice(1),nuevoMat.mov); set({tipo_material:m.nombre,...(m.movimiento?{movimiento:m.movimiento}:{})}); setNuevoMat(null); }
    catch(e){ showToast('err',(e as Error).message); }
    finally{ setAgregando(false); }
  }

  const sug=useMemo(()=>({
    conductores:frecuentes(recientes.map(m=>m.conductor)),
    origenes:frecuentes(recientes.map(m=>m.origen),areas.map(a=>a.area_es)),
    destinos:frecuentes(recientes.map(m=>m.destino)),
    celdas:frecuentes(recientes.map(m=>m.celda)),
  }),[recientes,areas]);
  // Placa: se elige del listado de vehículos y trae conductor y volumen.
  const[elegirVeh,setElegirVeh]=useState(false);
  const[editarResp,setEditarResp]=useState(false);
  const vehActual=useMemo(()=>{ const p=normPlaca(c.placa); return p?vehiculos.find(v=>normPlaca(v.placa)===p):undefined; },[c.placa,vehiculos]);
  const ultimoDePlaca=useMemo(()=>{ const p=normPlaca(c.placa); return p?recientes.find(m=>normPlaca(m.placa)===p):undefined; },[c.placa,recientes]);
  const cambioConductor=!!vehActual&&!!c.conductor.trim()&&c.conductor.trim()!==(vehActual.conductor||'');
  const[recordarConductor,setRecordarConductor]=useState(true);
  const elegirPlaca=(placa:string)=>{
    const p=normPlaca(placa);
    const v=p?vehiculos.find(x=>normPlaca(x.placa)===p):undefined;
    const u=!v&&p?recientes.find(m=>normPlaca(m.placa)===p):undefined;   // placa sin listado: lo del último viaje
    const cond=v?.conductor??u?.conductor??null, vol=v?.volumen_m3??u?.volumen_m3??null;
    setC(x=>({...x,placa:p,conductor:cond||'',...(vol!==null&&vol!==undefined&&(!x.volumen||!edicion)?{volumen:String(vol).replace('.',',')}:{})}));
    setRecordarConductor(true); setElegirVeh(false);
  };

  function armar():MovZodme|null{
    const placa=normPlaca(c.placa);
    if(!placa&&!(edicion&&!edicion.placa)){ showToast('err','Escribe la placa del vehículo'); return null; }
    const vol=c.volumen.trim()===''?null:Number(c.volumen.replace(',','.'));
    if(vol===null&&!edicion){ showToast('err','Escribe el volumen en m³'); return null; }
    if(vol!==null&&(Number.isNaN(vol)||vol<0)){ showToast('err','El volumen debe ser un número, por ejemplo 14 o 7,5'); return null; }
    if(!c.hora&&!edicion){ showToast('err','Falta la hora'); return null; }
    const t=(s:string)=>s.trim()||null;
    return {id:edicion?.id||uuid(),fecha:c.fecha,movimiento:c.movimiento,hora:c.hora||null,placa:placa||null,conductor:t(c.conductor),origen:t(c.origen),destino:t(c.destino),
      tipo_material:t(c.tipo_material),volumen_m3:vol,celda:t(c.celda),responsable:t(c.responsable),observaciones:t(c.observaciones),
      usuario_id:edicion?edicion.usuario_id:user.id,created_at:edicion?.created_at};
  }
  async function guardar(otro:boolean){
    if(elegirVeh) return;
    const m=armar(); if(!m) return;
    setGuardando(true);
    try{
      if(edicion){ await onGuardarEdicion(m); void onRecordarVehiculo(m,cambioConductor&&recordarConductor); return; }
      await onGuardarNuevo(m);
      void onRecordarVehiculo(m,cambioConductor&&recordarConductor);
      if(otro){ // Siguiente carro: se conservan origen, destino, material, celda y responsable.
        setC(x=>({...x,placa:'',conductor:'',volumen:'',observaciones:'',hora:horaAhora()}));
        window.scrollTo({top:0,behavior:'smooth'});
      } else onVolver();
    }catch(e){ showToast('err',(e as Error).message); }
    finally{ setGuardando(false); }
  }

  const dis=soloLectura||guardando;
  const lista=(id:string,v:string[])=><datalist id={id}>{v.slice(0,40).map(x=><option key={x} value={x}/>)}</datalist>;
  return(
    <div className="space-y-4">
      <Encabezado titulo={edicion?(soloLectura?'Registro':'Editar registro'):c.movimiento==='entrada'?'Registrar entrada':'Registrar salida'}
        sub={`Control ZODME · ${CODIGO_FORMATO}`} onVolver={onVolver} textoVolver="Movimientos del día"/>
      <div className="card p-4 space-y-3 max-w-xl">
        <div>
          <div className="label">Movimiento</div>
          <div className="grid grid-cols-2 gap-2">
            {(['entrada','salida'] as const).map(t=>(
              <button key={t} type="button" disabled={dis} aria-pressed={c.movimiento===t} onClick={()=>set({movimiento:t})}
                className={`min-h-[48px] rounded-xl border-2 font-bold text-[15px] transition ${c.movimiento===t?'text-white':'bg-white text-tinta border-linea'}`}
                style={c.movimiento===t?{background:t==='entrada'?COLOR_ENTRADA:COLOR_SALIDA,borderColor:t==='entrada'?COLOR_ENTRADA:COLOR_SALIDA}:undefined}>
                {t==='entrada'?'Entrada':'Salida'}</button>))}
          </div>
        </div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="label" htmlFor="z-fecha">Fecha</label><input id="z-fecha" type="date" className="input" disabled={dis} value={c.fecha} max={hoyISO()} onChange={e=>set({fecha:e.target.value})}/></div>
          <div><label className="label" htmlFor="z-hora">Hora</label><input id="z-hora" type="time" className="input" disabled={dis} value={c.hora} onChange={e=>set({hora:e.target.value})}/></div>
        </div>
        <div className="grid grid-cols-2 gap-2">
          <div><span className="label" id="z-placa-l">Placa</span>
            <button id="z-placa" type="button" aria-labelledby="z-placa-l" disabled={dis} onClick={()=>setElegirVeh(true)}
              className="input !text-lg !font-bold tracking-widest text-left flex items-center justify-between gap-1">
              <span className={c.placa?'':'text-tenue font-medium tracking-normal !text-base'}>{c.placa||'Elegir…'}</span><span aria-hidden="true" className="text-suave text-sm">▾</span></button></div>
          <div><label className="label" htmlFor="z-cond">Conductor</label>
            <input id="z-cond" className="input" list="z-l-cond" autoComplete="off" disabled={dis} value={c.conductor} onChange={e=>set({conductor:e.target.value})}/>{lista('z-l-cond',sug.conductores)}</div>
        </div>
        {cambioConductor&&!dis&&<label className="flex items-start gap-2 text-[13px] -mt-1 cursor-pointer">
          <input type="checkbox" className="mt-0.5 w-4 h-4" checked={recordarConductor} onChange={e=>setRecordarConductor(e.target.checked)}/>
          <span>Dejar a <b>{c.conductor.trim()}</b> como conductor de {vehActual?.placa} (antes: {vehActual?.conductor||'sin conductor'})</span></label>}
        {ultimoDePlaca&&!edicion&&!elegirVeh&&<p className="text-[12.5px] text-suave -mt-1">Último registro de {normPlaca(ultimoDePlaca.placa)}: {fechaDMY(ultimoDePlaca.fecha)} · {fmtM3(ultimoDePlaca.volumen_m3)} m³{ultimoDePlaca.tipo_material?` · ${ultimoDePlaca.tipo_material}`:''}</p>}
        <div><label className="label" htmlFor="z-ori">Origen <span className="font-normal text-suave">(frente de obra / polígono / circuito)</span></label>
          <input id="z-ori" className="input" list="z-l-ori" autoComplete="off" disabled={dis} value={c.origen} onChange={e=>set({origen:e.target.value})}/>{lista('z-l-ori',sug.origenes)}</div>
        <div><label className="label" htmlFor="z-des">Destino <span className="font-normal text-suave">(disposición final)</span></label>
          <input id="z-des" className="input" list="z-l-des" autoComplete="off" disabled={dis} value={c.destino} onChange={e=>set({destino:e.target.value})}/>{lista('z-l-des',sug.destinos)}</div>
        <div><div className="label">Tipo de material <span className="font-normal text-suave">(marca solo si es entrada o salida)</span></div>
          <div className="flex flex-wrap">{materiales.map(m=><button key={m.nombre} type="button" disabled={dis} aria-pressed={c.tipo_material===m.nombre}
            className={`kit-chip ${c.tipo_material===m.nombre?'s az':''}`} onClick={()=>elegirMaterial(m)}>{m.nombre}
            {m.movimiento&&<span className="ml-1 text-[11px] font-semibold opacity-80">· {m.movimiento==='entrada'?'Entrada':'Salida'}</span>}</button>)}
            {!dis&&!nuevoMat&&<button type="button" className="kit-chip !border-dashed" onClick={()=>setNuevoMat({nombre:'',mov:c.movimiento})}>+ Agregar material</button>}</div>
          {nuevoMat&&<div className="rounded-xl border border-linea bg-fondo p-3 space-y-2 mt-1">
            <label className="label" htmlFor="z-nmat">Nuevo material</label>
            <input id="z-nmat" className="input" autoFocus disabled={agregando} value={nuevoMat.nombre} placeholder="Ej.: Material de relleno"
              onChange={e=>setNuevoMat({...nuevoMat,nombre:e.target.value})} onKeyDown={e=>{ if(e.key==='Enter'){ e.preventDefault(); confirmarMaterial(); } }}/>
            <div className="text-[13px] text-suave">Cuando se elija, marcar:</div>
            <div className="grid grid-cols-2 gap-2">{(['entrada','salida'] as const).map(t=>
              <button key={t} type="button" disabled={agregando} aria-pressed={nuevoMat.mov===t} onClick={()=>setNuevoMat({...nuevoMat,mov:t})}
                className={`min-h-[40px] rounded-xl border-2 font-bold text-[14px] ${nuevoMat.mov===t?'text-white':'bg-white text-tinta border-linea'}`}
                style={nuevoMat.mov===t?{background:t==='entrada'?COLOR_ENTRADA:COLOR_SALIDA,borderColor:t==='entrada'?COLOR_ENTRADA:COLOR_SALIDA}:undefined}>
                {t==='entrada'?'Entrada':'Salida'}</button>)}</div>
            <div className="flex gap-2">
              <button type="button" className="btn-secondary flex-1 !min-h-[40px]" disabled={agregando} onClick={()=>setNuevoMat(null)}>Cancelar</button>
              <button type="button" className="btn-primary flex-1 !min-h-[40px]" disabled={agregando} onClick={confirmarMaterial}>{agregando?'Agregando…':'Agregar'}</button>
            </div>
          </div>}
          {!!c.tipo_material&&!materiales.some(m=>m.nombre===c.tipo_material)&&<p className="text-[12.5px] text-suave mt-1">Material de este registro: <b>{c.tipo_material}</b></p>}
        </div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="label" htmlFor="z-vol">Volumen (m³)</label>
            <input id="z-vol" className="input !text-lg !font-bold tabular-nums" inputMode="decimal" disabled={dis} value={c.volumen} placeholder="14" onChange={e=>set({volumen:e.target.value.replace(/[^\d.,]/g,'')})}/></div>
          <div><label className="label" htmlFor="z-cel">Celda / Sector ZODME</label>
            <input id="z-cel" className="input" list="z-l-cel" autoComplete="off" disabled={dis} value={c.celda} onChange={e=>set({celda:e.target.value})}/>{lista('z-l-cel',sug.celdas)}</div>
        </div>
        {editarResp
          ?<div><label className="label" htmlFor="z-resp">Responsable</label><input id="z-resp" className="input" autoFocus disabled={dis} value={c.responsable} onChange={e=>set({responsable:e.target.value})}/></div>
          :<div className="flex items-center justify-between gap-2 rounded-xl bg-fondo px-3 py-2.5 text-[14px]">
            <span><span className="text-suave">Responsable:</span> <b>{c.responsable||'—'}</b></span>
            {!dis&&<button type="button" className="text-marca font-semibold text-[13px]" onClick={()=>setEditarResp(true)}>Cambiar</button>}</div>}
        <div><label className="label" htmlFor="z-obs">Observaciones</label><textarea id="z-obs" className="input !min-h-[64px]" rows={2} disabled={dis} value={c.observaciones} onChange={e=>set({observaciones:e.target.value})}/></div>

        {!soloLectura&&(edicion
          ?<div className="grid grid-cols-2 gap-2">
              <button className="btn-secondary !text-alerta" disabled={guardando} onClick={()=>setConfirmar(true)}>Eliminar</button>
              <button className="btn-primary" disabled={guardando} onClick={()=>guardar(false)}>{guardando?'Guardando…':'Guardar cambios'}</button>
            </div>
          :<div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <button className="btn-sol !min-h-[52px] !text-base" disabled={guardando} onClick={()=>guardar(true)}>{guardando?'Guardando…':'Guardar y registrar otro'}</button>
              <button className="btn-primary !min-h-[52px]" disabled={guardando} onClick={()=>guardar(false)}>Guardar</button>
            </div>)}
        {!edicion&&<p className="text-xs text-tenue">«Guardar y registrar otro» deja listos el origen, destino, material y celda para el siguiente carro. Sin señal también funciona.</p>}
        {soloLectura&&<p className="text-xs text-tenue">Solo quien lo registró, un líder o un administrador puede cambiarlo.</p>}
      </div>
      {elegirVeh&&<SelectorVehiculo vehiculos={vehiculos} recientes={recientes} actual={c.placa} onElegir={elegirPlaca} onCerrar={()=>setElegirVeh(false)}/>}
      {confirmar&&edicion&&<Modal titulo="Eliminar registro" onCerrar={()=>setConfirmar(false)}>
        <div className="space-y-3">
          <p className="text-[15px]">¿Eliminar la {edicion.movimiento} de <b>{edicion.placa||'sin placa'}</b> del <b>{fechaDMY(edicion.fecha)}</b> a las <b>{hora12(edicion.hora)}</b>?</p>
          <p className="text-sm text-suave">No se puede deshacer.</p>
          <div className="flex gap-2">
            <button className="btn-secondary flex-1" onClick={()=>setConfirmar(false)}>Cancelar</button>
            <button className="btn-primary flex-1 !bg-alerta !border-alerta" disabled={guardando}
              onClick={async()=>{ setGuardando(true); try{ await onEliminar(edicion); }catch(e){ showToast('err',(e as Error).message); setGuardando(false); } }}>
              {guardando?'Eliminando…':'Sí, eliminar'}</button>
          </div>
        </div>
      </Modal>}
    </div>
  );
}

// ── 3. Reportes y descargas ────────────────────────────────────────────
function rangoRapido(k:'hoy'|'semana'|'mes'|'anterior'):[string,string]{
  const h=new Date();
  if(k==='hoy') return [iso(h),iso(h)];
  if(k==='semana'){ const d=(h.getDay()+6)%7; return [iso(new Date(h.getFullYear(),h.getMonth(),h.getDate()-d)),iso(h)]; }
  if(k==='mes') return [iso(new Date(h.getFullYear(),h.getMonth(),1)),iso(h)];
  return [iso(new Date(h.getFullYear(),h.getMonth()-1,1)),iso(new Date(h.getFullYear(),h.getMonth(),0))];
}

function agrupar(movs:MovZodme[], clave:(m:MovZodme)=>string){
  const g=new Map<string,{nombre:string;viajes:number;m3:number}>();
  for(const m of movs){ const k=clave(m)||'Sin dato'; const x=g.get(k)||{nombre:k,viajes:0,m3:0}; x.viajes++; x.m3+=+(m.volumen_m3||0); g.set(k,x); }
  return [...g.values()].map(x=>({...x,m3:Math.round(x.m3*100)/100})).sort((a,b)=>b.m3-a.m3||b.viajes-a.viajes);
}

function Reportes({user,showToast,onVolver}:{user:Profile;showToast:Toast;onVolver?:()=>void}){
  const[desde,setDesde]=useState(()=>rangoRapido('mes')[0]);
  const[hasta,setHasta]=useState(()=>rangoRapido('mes')[1]);
  const[movs,setMovs]=useState<MovZodme[]>([]);
  const[cargando,setCargando]=useState(true);
  const[filtro,setFiltro]=useState<'todos'|Movimiento>('todos');
  const[responsable,setResponsable]=useState('');
  const[verFormato,setVerFormato]=useState(false);
  const[descargando,setDescargando]=useState(false);

  const cambiarRango=(d:string,h:string)=>{ setCargando(true); setDesde(d); setHasta(h); };
  useEffect(()=>{
    let vivo=true;
    (async()=>{ try{ const r=await cargarRango(desde,hasta); if(vivo) setMovs(r); }
      catch(e){ if(vivo) showToast('err',esErrorDeRed(e)?'Sin señal: los reportes necesitan conexión.':`No se pudo cargar el reporte: ${(e as Error).message}`); }
      finally{ if(vivo) setCargando(false); } })();
    return()=>{ vivo=false; };
  },[desde,hasta,showToast]);

  const lista=useMemo(()=>filtro==='todos'?movs:movs.filter(m=>m.movimiento===filtro),[movs,filtro]);
  // Responsable del encabezado: el que más registró en el rango (se puede cambiar).
  const respSugerido=useMemo(()=>frecuentes(movs.map(m=>m.responsable))[0]||user.nombre,[movs,user.nombre]);
  const resp=responsable||respSugerido;

  const k=useMemo(()=>{
    const ent=movs.filter(m=>m.movimiento==='entrada'), sal=movs.filter(m=>m.movimiento==='salida');
    const s=(l:MovZodme[])=>l.reduce((a,m)=>a+(+(m.volumen_m3||0)),0);
    const dias=new Set(movs.map(m=>m.fecha)).size;
    return {viajes:movs.length,m3:s(movs),ent:ent.length,entM3:s(ent),sal:sal.length,salM3:s(sal),
      vehiculos:new Set(movs.map(m=>normPlaca(m.placa)).filter(Boolean)).size,prom:movs.length?s(movs)/movs.length:0,dias};
  },[movs]);
  const porDia=useMemo(()=>{
    const g=new Map<string,{fecha:string;dia:string;entrada:number;salida:number;viajes:number}>();
    for(let f=desde;f<=hasta;f=sumarDias(f,1)){ g.set(f,{fecha:f,dia:fechaDMY(f).slice(0,5),entrada:0,salida:0,viajes:0}); if(g.size>400) break; }
    for(const m of movs){ const x=g.get(m.fecha); if(!x) continue; x[m.movimiento]+=+(m.volumen_m3||0); x.viajes++; }
    return [...g.values()].map(x=>({...x,entrada:Math.round(x.entrada*100)/100,salida:Math.round(x.salida*100)/100}));
  },[movs,desde,hasta]);
  const porMaterial=useMemo(()=>agrupar(lista,m=>m.tipo_material||''),[lista]);
  const porOrigen=useMemo(()=>agrupar(lista,m=>m.origen||''),[lista]);
  const porCelda=useMemo(()=>agrupar(lista,m=>m.celda||''),[lista]);
  const porPlaca=useMemo(()=>{ const g=agrupar(lista,m=>normPlaca(m.placa)||'Sin placa'); const cond=new Map(lista.map(m=>[normPlaca(m.placa),m.conductor||''])); return g.map(x=>({...x,conductor:cond.get(x.nombre)||''})).sort((a,b)=>b.viajes-a.viajes||b.m3-a.m3); },[lista]);

  async function excel(){
    setDescargando(true);
    try{ const wb=await excelFormato(movs,PROYECTO_NOMBRE,resp); await descargarExcel(wb,`${nombreArchivo(desde,hasta)}.xlsx`); }
    catch(e){ showToast('err',(e as Error).message); }
    finally{ setDescargando(false); }
  }
  function pdf(){ try{ imprimirFormato(movs,PROYECTO_NOMBRE,resp,nombreArchivo(desde,hasta)); }catch(e){ showToast('err',(e as Error).message); } }
  const hojas=Math.max(1,Math.ceil(movs.length/31));

  return(
    <div className="space-y-4">
      <Encabezado titulo="Reportes del ZODME" sub={`Control de movimientos · ${CODIGO_FORMATO}`} onVolver={onVolver} textoVolver="Movimientos del día"/>
      {/* Filtros en una sola fila */}
      <div className="card p-3 flex flex-wrap items-end gap-2">
        <div><label className="label" htmlFor="r-desde">Desde</label><input id="r-desde" type="date" className="input !min-h-[40px]" value={desde} max={hasta} onChange={e=>e.target.value&&cambiarRango(e.target.value,hasta)}/></div>
        <div><label className="label" htmlFor="r-hasta">Hasta</label><input id="r-hasta" type="date" className="input !min-h-[40px]" value={hasta} min={desde} onChange={e=>e.target.value&&cambiarRango(desde,e.target.value)}/></div>
        <div className="flex flex-wrap gap-1.5">
          {([['hoy','Hoy'],['semana','Esta semana'],['mes','Este mes'],['anterior','Mes anterior']] as const).map(([kk,t])=>{ const[d,h]=rangoRapido(kk); const act=d===desde&&h===hasta;
            return <button key={kk} className={`kit-chip !mb-0 ${act?'s az':''}`} onClick={()=>cambiarRango(d,h)}>{t}</button>; })}
        </div>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-3 gap-3">
        <Tile titulo="Viajes" valor={k.viajes} detalle={`${k.dias} ${k.dias===1?'día con registros':'días con registros'}`}/>
        <Tile titulo="Volumen total" valor={`${fmtM3(k.m3)||0} m³`} detalle={`Promedio ${fmtM3(k.prom)||0} m³ por viaje`}/>
        <Tile titulo="Vehículos" valor={k.vehiculos} detalle="placas distintas"/>
        <Tile titulo="Entradas" valor={k.ent} detalle={`${fmtM3(k.entM3)||0} m³`} color={COLOR_ENTRADA}/>
        <Tile titulo="Salidas" valor={k.sal} detalle={`${fmtM3(k.salM3)||0} m³`} color={COLOR_SALIDA}/>
        <Tile titulo="Balance en el ZODME" valor={`${fmtM3(k.entM3-k.salM3)||0} m³`} detalle="entradas menos salidas"/>
      </div>

      {/* Descargas */}
      <div className="card p-4 space-y-3">
        <h2 className="font-bold">Formato {CODIGO_FORMATO} · {fechaDMY(desde)}{hasta!==desde?` a ${fechaDMY(hasta)}`:''}</h2>
        <p className="text-[13px] text-suave">{movs.length} {movs.length===1?'movimiento':'movimientos'} · {hojas} {hojas===1?'hoja':'hojas'} de 31 filas, con el encabezado del formato en cada una.</p>
        <div className="max-w-md"><label className="label" htmlFor="r-resp">Responsable (encabezado del formato)</label>
          <input id="r-resp" className="input" value={resp} onChange={e=>setResponsable(e.target.value)}/></div>
        <div className="grid grid-cols-2 sm:grid-cols-3 gap-2 max-w-xl">
          <button className="btn-primary" disabled={descargando||cargando} onClick={excel}><Icono nombre="reporte" className="w-5 h-5"/>{descargando?'Generando…':'Descargar Excel'}</button>
          <button className="btn-sol" disabled={cargando} onClick={pdf}><Icono nombre="reporte" className="w-5 h-5"/>Descargar PDF</button>
          <button className="btn-secondary col-span-2 sm:col-span-1" onClick={()=>setVerFormato(v=>!v)}>{verFormato?'Ocultar formato':'Ver formato'}</button>
        </div>
        {verFormato&&<VistaPrevia movs={movs} responsable={resp}/>}
      </div>

      {/* Tablero */}
      <div className="flex items-center gap-1.5 flex-wrap">
        <span className="text-[13px] font-semibold text-suave mr-1">Ver:</span>
        {([['todos','Todos'],['entrada','Entradas'],['salida','Salidas']] as const).map(([v,t])=>
          <button key={v} className={`kit-chip !mb-0 ${filtro===v?'s az':''}`} onClick={()=>setFiltro(v)}>{t}</button>)}
        <span className="text-[12px] text-suave">(material, origen, celda y vehículos)</span>
      </div>
      {cargando?<p className="text-sm text-suave">Cargando…</p>:!movs.length?<div className="card p-6 text-center text-suave">No hay movimientos en este rango de fechas.</div>:<>
        <Grafica titulo="Volumen por día (m³)">
          <ResponsiveContainer width="100%" height={260}>
            <BarChart data={porDia} margin={{top:8,right:8,left:-8,bottom:0}} barCategoryGap={porDia.length>20?1:'20%'}>
              <CartesianGrid vertical={false} stroke="#eef0f4"/>
              <XAxis dataKey="dia" tick={{fontSize:11,fill:'#5b6478'}} tickLine={false} axisLine={{stroke:'#d5dae3'}} minTickGap={12}/>
              <YAxis tick={{fontSize:11,fill:'#5b6478'}} tickLine={false} axisLine={false} width={48}/>
              <Tooltip cursor={{fill:'rgba(15,23,41,.05)'}} formatter={(v,n)=>[`${fmtM3(Number(v))} m³`,n==='entrada'?'Entrada':'Salida']} labelFormatter={(l,p)=>{ const x=p?.[0]?.payload as {fecha:string;viajes:number}|undefined; return x?`${fechaDMY(x.fecha)} · ${x.viajes} ${x.viajes===1?'viaje':'viajes'}`:String(l); }}/>
              <Legend formatter={v=><span style={{color:'#0f1729',fontSize:12}}>{v==='entrada'?'Entrada':'Salida'}</span>} iconType="square" iconSize={10}/>
              <Bar dataKey="entrada" stackId="v" fill={COLOR_ENTRADA} stroke="#fff" strokeWidth={1}/>
              <Bar dataKey="salida" stackId="v" fill={COLOR_SALIDA} stroke="#fff" strokeWidth={1} radius={[4,4,0,0]}/>
            </BarChart>
          </ResponsiveContainer>
        </Grafica>
        <div className="grid md:grid-cols-2 gap-4">
          <BarrasH titulo="Volumen por tipo de material" datos={porMaterial}/>
          <BarrasH titulo="Volumen por origen" datos={porOrigen}/>
          <BarrasH titulo="Volumen por celda / sector ZODME" datos={porCelda}/>
          <Grafica titulo="Vehículos con más viajes">
            <div className="overflow-x-auto"><table className="w-full text-[13.5px]">
              <thead><tr className="text-left text-suave text-[12px]"><th className="py-1.5 font-semibold">Placa</th><th className="font-semibold">Conductor</th><th className="text-right font-semibold">Viajes</th><th className="text-right font-semibold">m³</th></tr></thead>
              <tbody>{porPlaca.slice(0,10).map(x=><tr key={x.nombre} className="border-t border-linea"><td className="py-1.5 font-bold tracking-wide">{x.nombre}</td><td className="text-suave truncate max-w-[140px]">{x.conductor||'—'}</td><td className="text-right tabular-nums">{x.viajes}</td><td className="text-right tabular-nums">{fmtM3(x.m3)}</td></tr>)}</tbody>
            </table></div>
          </Grafica>
        </div>
        <Grafica titulo={`Detalle · ${lista.length} ${lista.length===1?'movimiento':'movimientos'}`}>
          <div className="overflow-auto max-h-[420px]"><table className="w-full text-[13px] whitespace-nowrap">
            <thead className="sticky top-0 bg-white"><tr className="text-left text-suave text-[12px]">{['Fecha','Mov.','Hora','Placa','Conductor','Origen','Destino','Material','m³','Celda','Responsable','Observaciones'].map(h=><th key={h} className={`py-1.5 pr-3 font-semibold ${h==='m³'?'text-right':''}`}>{h}</th>)}</tr></thead>
            <tbody>{lista.map(m=><tr key={m.id} className="border-t border-linea">
              <td className="py-1.5 pr-3 tabular-nums">{fechaDMY(m.fecha)}</td><td className="pr-3"><Badge tono={m.movimiento==='entrada'?'azul':'sol'}>{m.movimiento==='entrada'?'Entrada':'Salida'}</Badge></td>
              <td className="pr-3 tabular-nums whitespace-nowrap">{hora12(m.hora)}</td><td className="pr-3 font-bold">{normPlaca(m.placa)}</td><td className="pr-3">{m.conductor}</td><td className="pr-3">{m.origen}</td><td className="pr-3">{m.destino}</td>
              <td className="pr-3">{m.tipo_material}</td><td className="pr-3 text-right tabular-nums">{fmtM3(m.volumen_m3)}</td><td className="pr-3">{m.celda}</td><td className="pr-3">{m.responsable}</td><td className="pr-3 max-w-[260px] truncate">{m.observaciones}</td></tr>)}</tbody>
          </table></div>
        </Grafica>
      </>}
    </div>
  );
}

function Grafica({titulo,children}:{titulo:string;children:React.ReactNode}){
  return <section className="card p-4"><h3 className="font-bold text-[15px] mb-2">{titulo}</h3>{children}</section>;
}

/** Barras horizontales de un solo color (magnitud), con el valor escrito al final de cada barra. */
function BarrasH({titulo,datos}:{titulo:string;datos:{nombre:string;viajes:number;m3:number}[]}){
  const top=datos.slice(0,8);
  const max=Math.max(1,...top.map(d=>d.m3));
  return(
    <Grafica titulo={titulo}>
      {!top.length?<p className="text-sm text-suave">Sin datos.</p>:<ul className="space-y-2.5">{top.map(d=>(
        <li key={d.nombre} title={`${d.nombre}: ${fmtM3(d.m3)} m³ en ${d.viajes} ${d.viajes===1?'viaje':'viajes'}`}>
          <div className="flex justify-between gap-2 text-[13px]"><span className="truncate">{d.nombre}</span><span className="tabular-nums shrink-0"><b>{fmtM3(d.m3)} m³</b> <span className="text-suave">· {d.viajes} {d.viajes===1?'viaje':'viajes'}</span></span></div>
          <div className="h-2.5 rounded-full bg-[#eef0f4] mt-1"><div className="h-full rounded-full" style={{width:`${Math.max(2,d.m3/max*100)}%`,background:COLOR_ENTRADA}}/></div>
        </li>))}
        {datos.length>8&&<li className="text-[12px] text-suave">y {datos.length-8} más en el detalle</li>}
      </ul>}
    </Grafica>
  );
}

/** Primera hoja del formato, escalada al ancho de la pantalla. */
function VistaPrevia({movs,responsable}:{movs:MovZodme[];responsable:string}){
  const caja=useRef<HTMLDivElement>(null);
  const[ancho,setAncho]=useState(0);
  useEffect(()=>{
    const el=caja.current; if(!el) return;
    const ro=new ResizeObserver(()=>setAncho(el.clientWidth-18)); ro.observe(el);
    return()=>ro.disconnect();
  },[]);
  const zoom=ancho?Math.min(1,ancho/ANCHO_HOJA_PX):0.2;
  const primera=ordenar(movs).slice(0,31);
  return(
    <div ref={caja} className="border border-linea rounded-xl p-2 overflow-hidden bg-white">
      <div style={{zoom}} dangerouslySetInnerHTML={{__html:hojaFormatoHTML(primera,PROYECTO_NOMBRE,responsable)}}/>
      {movs.length>31&&<p className="text-[12px] text-suave mt-1">Vista de la primera hoja. El Excel y el PDF traen todas.</p>}
    </div>
  );
}
