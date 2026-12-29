'use client';
// Ambiental → Inspecciones → Inspección Kit Ambiental (formato F-AM-517-12).
// Pantallas: kits del mes · formulario (datos, elementos en 3D, firma) · formato diligenciado (Excel y PDF)
// · administrar kits (registrar, trasladar, retirar, cargar varios, QR) · resultados del mes · matriz de hallazgos.
// Funciona sin señal: la lista de kits queda en el teléfono y cada inspección se guarda primero ahí.
import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import ExcelJS from 'exceljs';
import QRCode from 'qrcode';
import jsQR from 'jsqr';
import { supabase, type Profile } from '@/lib/supabase';
import { Icono } from '@/components/Icono';
import { ARTE_KIT, ICONOS_MODULO, KIT_DEFS } from '@/lib/kit/arte';
import {
  CONCLUSIONES, CONCLUSION_PROPUESTA, ELEMENTOS, ESTADOS, descargarExcel, elementosIniciales, excelConsolidado, excelInspeccion,
  fechaDMY, formatoHTML, imprimirFormato, nombreArchivo, resumen, ANCHO_FORMATO_PX,
  type Conclusion, type ElemInsp, type Estado, type HallazgoRow, type Inspeccion, type Kit,
} from '@/lib/kit/formato';
import {
  borrarBorrador, encolar, enviarCola, esErrorDeRed, guardarBorrador, guardarCopiaInsps, guardarCopiaKits,
  leerBorrador, leerCola, leerCopiaInsps, leerCopiaKits,
  quitarDeCola,
} from '@/lib/kit/cola';
import { PROYECTO_NOMBRE } from '@/lib/proyecto';

type Toast=(k:'ok'|'err'|'info',m:string)=>void;
interface AreaMin{ id:string; area_es:string }
export type VistaKit='lista'|'form'|'editar'|'formato'|'admin'|'resultados'|'hallazgos';

const LOGO='/formatos/logo-powerchina.jpeg';
const MESES=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const hoyISO=()=>{ const d=new Date(); return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`; };
const mesDe=(iso:string)=>iso.slice(0,7);
const nombreMes=(mes:string)=>{ const[y,m]=mes.split('-').map(Number); return `${MESES[m-1]} ${y}`; };
const finDeMes=(mes:string)=>{ const[y,m]=mes.split('-').map(Number); const d=new Date(y,m,0).getDate(); return `${mes}-${String(d).padStart(2,'0')}`; };
// Ver nota de noCacheTs en app/page.tsx: un filtro que cambia en cada consulta evita respuestas viejas del proxy.
const noCacheTs=()=>new Date(Date.now()+86400000).toISOString();
const uuid=()=>(typeof crypto!=='undefined'&&'randomUUID' in crypto)?crypto.randomUUID():'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g,c=>{const r=Math.random()*16|0;return (c==='x'?r:(r&3|8)).toString(16);});
const puedeInspeccionar=(u:Profile)=>['admin','lider','tecnico','registrador'].includes(u.rol);
const puedeFirmarRevision=(u:Profile)=>['admin','lider','gerencia','registrador'].includes(u.rol);
/** Editar o eliminar una inspección: quien la hizo, o líder / administrador. */
const puedeModificar=(u:Profile,i:Inspeccion)=>(!!i.usuario_id&&i.usuario_id===u.id)||['admin','lider'].includes(u.rol);
/** Eliminar un kit sin inspecciones: quien lo registró, o líder / administrador. */
const puedeEliminarKit=(u:Profile,k:Kit)=>['admin','lider'].includes(u.rol)||(['tecnico','registrador'].includes(u.rol)&&k.creado_por===u.id);
const frecuenciaTexto=(k:Kit)=>k.frecuencia_mes>1?`Prioritario · ${k.frecuencia_mes} al mes`:'Mensual · 1 al mes';
const TONO:Record<string,string>={Bueno:'g',Conservar:'g',Malo:'a',Cambiar:'a',Inexistente:'r',Adquirir:'r','No aplica':'n'};
const COLS_INSP='id,kit_id,fecha,nombre_registra,proyecto,lugar,elementos,observaciones,usuario_id,created_at';
const COLS_HALL='id,origen,inspeccion_id,kit_id,fecha,punto,elemento,descripcion,accion,responsable,fecha_compromiso,estado,cierre_fecha,cierre_obs,created_at';

export function estadoHallazgo(h:HallazgoRow):'Abierto'|'Vencido'|'Cerrado'{
  if(h.estado==='cerrado') return 'Cerrado';
  return h.fecha_compromiso&&h.fecha_compromiso<hoyISO()?'Vencido':'Abierto';
}

// ── Piezas visuales compartidas ───────────────────────────────────────
/** Degradados de los dibujos del kit; se ponen una sola vez en la pantalla. */
export function KitDefs(){
  return <svg width="0" height="0" style={{position:'absolute'}} aria-hidden="true" focusable="false"><defs dangerouslySetInnerHTML={{__html:KIT_DEFS}}/></svg>;
}
function ArteSVG({clave,className}:{clave:string;className?:string}){
  return <svg viewBox="0 0 120 120" aria-hidden="true" className={className} dangerouslySetInnerHTML={{__html:ARTE_KIT[clave]||''}}/>;
}

export interface ModuloItem{ key:string; label:string; icono:string; sub?:string; nuevo?:boolean; estado?:'hecha'|'pendiente'|'siguiente'; vacio?:boolean; onClick:()=>void }
/** Cuadrícula de módulos con íconos ilustrados (Ambiental e Inspecciones). */
export function GrillaModulos({items}:{items:ModuloItem[]}){
  return(
    <div className="grid grid-cols-3 sm:grid-cols-4 lg:grid-cols-7 gap-x-3 gap-y-6">
      {items.map(it=>(
        <button key={it.key} onClick={it.onClick} className="flex flex-col items-center gap-2 text-center text-[13.5px] font-semibold group">
          <span className={`kit-app-ic relative ${it.nuevo?'nuevo':''} ${it.vacio?'opacity-55 grayscale':''} ${it.estado==='siguiente'?'outline outline-[3px] outline-sol outline-offset-[3px]':''} group-hover:shadow-lg transition`}>
            <svg viewBox="0 0 64 64" aria-hidden="true" dangerouslySetInnerHTML={{__html:ICONOS_MODULO[it.icono]||''}}/>
            {it.estado==='hecha'&&<span className="kit-estado absolute -top-1.5 -right-1.5 grid place-items-center w-6 h-6 rounded-full bg-verde text-white ring-2 ring-white" aria-label="Hecha"><Icono nombre="check" className="w-3.5 h-3.5"/></span>}
            {it.estado&&it.estado!=='hecha'&&<span className="absolute -top-1 -right-1 w-3.5 h-3.5 rounded-full bg-sol ring-2 ring-white" aria-label="Pendiente hoy"/>}
          </span>
          <span className="leading-tight">{it.label}{it.sub&&<span className={`block font-medium text-[12px] ${it.estado==='hecha'?'text-verde':it.estado?'text-sol-osc':'text-suave'}`}>{it.sub}</span>}</span>
        </button>
      ))}
    </div>
  );
}

export function Badge({tono,children}:{tono:'rojo'|'sol'|'verde'|'azul'|'gris';children:ReactNode}){
  const c={rojo:'bg-alerta-claro text-alerta',sol:'bg-sol-claro text-sol-osc',verde:'bg-verde-claro text-verde',azul:'bg-marca-claro text-marca',gris:'bg-[#eef0f4] text-suave'}[tono];
  return <span className={`text-[11px] font-bold px-2 py-0.5 rounded-full whitespace-nowrap ${c}`}>{children}</span>;
}

export function Encabezado({titulo,sub,onVolver,textoVolver,derecha}:{titulo:string;sub?:string;onVolver?:()=>void;textoVolver?:string;derecha?:ReactNode}){
  return(
    <div className="space-y-2">
      {onVolver&&<button onClick={onVolver} className="inline-flex items-center gap-1 text-[13px] font-medium text-suave hover:text-marca"><Icono nombre="atras" className="w-4 h-4"/>{textoVolver||'Volver'}</button>}
      <div className="flex items-end justify-between gap-3 flex-wrap">
        <div><h1 className="text-2xl font-bold tracking-tight leading-tight">{titulo}</h1>{sub&&<p className="text-[13px] text-suave">{sub}</p>}</div>
        {derecha}
      </div>
    </div>
  );
}

export function Modal({titulo,onCerrar,children}:{titulo:string;onCerrar:()=>void;children:ReactNode}){
  return(
    <div className="fixed inset-0 z-[70] bg-tinta/50 flex items-end sm:items-center justify-center p-0 sm:p-4" onClick={onCerrar}>
      <div role="dialog" aria-modal="true" aria-label={titulo} className="bg-white w-full sm:max-w-lg rounded-t-3xl sm:rounded-2xl p-5 max-h-[90vh] overflow-y-auto" onClick={e=>e.stopPropagation()}>
        <div className="flex items-center justify-between mb-3"><h2 className="text-lg font-bold">{titulo}</h2><button onClick={onCerrar} className="w-9 h-9 grid place-items-center rounded-full hover:bg-fondo text-suave" aria-label="Cerrar">✕</button></div>
        {children}
      </div>
    </div>
  );
}

// ── Firma con el dedo ─────────────────────────────────────────────────
function PadFirma({onCambio,alto=170}:{onCambio:(png:string|null)=>void;alto?:number}){
  const ref=useRef<HTMLCanvasElement>(null);
  const dibujando=useRef(false); const hay=useRef(false);
  const preparar=useCallback(()=>{
    const cv=ref.current; if(!cv) return;
    const r=window.devicePixelRatio||1, w=cv.clientWidth;
    cv.width=Math.round(w*r); cv.height=Math.round(alto*r);
    const ctx=cv.getContext('2d')!; ctx.scale(r,r); ctx.lineWidth=2.4; ctx.lineCap='round'; ctx.lineJoin='round'; ctx.strokeStyle='#0b2a6b';
  },[alto]);
  useEffect(()=>{ preparar(); },[preparar]);
  const pos=(e:React.PointerEvent)=>{ const b=ref.current!.getBoundingClientRect(); return {x:e.clientX-b.left,y:e.clientY-b.top}; };
  return(
    <div>
      <canvas ref={ref} style={{height:alto,touchAction:'none'}} className="w-full rounded-xl border-[1.5px] border-dashed border-[#c9d3e3] bg-white"
        onPointerDown={e=>{ ref.current!.setPointerCapture(e.pointerId); dibujando.current=true; const p=pos(e); const ctx=ref.current!.getContext('2d')!; ctx.beginPath(); ctx.moveTo(p.x,p.y); ctx.lineTo(p.x+.1,p.y+.1); ctx.stroke(); hay.current=true; }}
        onPointerMove={e=>{ if(!dibujando.current) return; const p=pos(e); const ctx=ref.current!.getContext('2d')!; ctx.lineTo(p.x,p.y); ctx.stroke(); }}
        onPointerUp={()=>{ dibujando.current=false; if(hay.current) onCambio(ref.current!.toDataURL('image/png')); }}
        onPointerCancel={()=>{ dibujando.current=false; }}
        aria-label="Espacio para firmar con el dedo"/>
      <div className="flex justify-between items-center mt-1"><span className="text-xs text-tenue">Firma con el dedo dentro del recuadro</span>
        <button type="button" className="text-sm font-semibold text-marca" onClick={()=>{ hay.current=false; preparar(); onCambio(null); }}>Borrar firma</button></div>
    </div>
  );
}

// ── Foto comprimida (evidencia de cierre) ─────────────────────────────
async function comprimirFoto(file:File, max=1280, calidad=.72):Promise<string>{
  const url=URL.createObjectURL(file);
  try{
    const img=await new Promise<HTMLImageElement>((res,rej)=>{ const i=new Image(); i.onload=()=>res(i); i.onerror=()=>rej(new Error('No se pudo leer la foto')); i.src=url; });
    const k=Math.min(1,max/Math.max(img.width,img.height));
    const cv=document.createElement('canvas'); cv.width=Math.round(img.width*k); cv.height=Math.round(img.height*k);
    cv.getContext('2d')!.drawImage(img,0,0,cv.width,cv.height);
    return cv.toDataURL('image/jpeg',calidad);
  } finally { URL.revokeObjectURL(url); }
}

// ── Lector de QR con la cámara ────────────────────────────────────────
function LectorQR({onCodigo,onCerrar}:{onCodigo:(texto:string)=>void;onCerrar:()=>void}){
  const video=useRef<HTMLVideoElement>(null);
  const[error,setError]=useState('');
  useEffect(()=>{
    let stream:MediaStream|null=null, raf=0, vivo=true;
    const cv=document.createElement('canvas'); const ctx=cv.getContext('2d',{willReadFrequently:true});
    (async()=>{
      try{
        stream=await navigator.mediaDevices.getUserMedia({video:{facingMode:'environment'},audio:false});
        if(!vivo||!video.current){ stream.getTracks().forEach(t=>t.stop()); return; }
        video.current.srcObject=stream; await video.current.play();
        const leer=()=>{
          if(!vivo) return;
          const v=video.current;
          if(v&&ctx&&v.readyState>=2&&v.videoWidth){
            cv.width=v.videoWidth; cv.height=v.videoHeight; ctx.drawImage(v,0,0);
            const d=ctx.getImageData(0,0,cv.width,cv.height);
            const r=jsQR(d.data,d.width,d.height,{inversionAttempts:'dontInvert'});
            if(r?.data){ onCodigo(r.data); return; }
          }
          raf=requestAnimationFrame(leer);
        };
        leer();
      }catch{ if(vivo) setError('No se pudo abrir la cámara. Revisa el permiso de cámara del navegador, o escanea el código con la cámara del teléfono.'); }
    })();
    return()=>{ vivo=false; cancelAnimationFrame(raf); stream?.getTracks().forEach(t=>t.stop()); };
  },[onCodigo]);
  return(
    <Modal titulo="Escanear QR del kit" onCerrar={onCerrar}>
      {error?<p className="text-sm text-alerta">{error}</p>:
        <div className="relative rounded-2xl overflow-hidden bg-black aspect-square">
          <video ref={video} playsInline muted className="w-full h-full object-cover"/>
          <div className="absolute inset-[18%] border-[3px] border-sol rounded-2xl"/>
        </div>}
      <p className="text-[13px] text-suave mt-3">Apunta al código QR pegado en el kit.</p>
    </Modal>
  );
}

/** Lee el código del kit desde el QR (dirección con ?kit=… o el código solo). */
export function codigoDeQR(texto:string):string{
  try{ const u=new URL(texto); const k=u.searchParams.get('kit'); if(k) return k.trim().toUpperCase(); }catch{}
  return texto.trim().toUpperCase();
}

// ══════════════════════════════════════════════════════════════════════
// MÓDULO
// ══════════════════════════════════════════════════════════════════════
export function KitAmbientalModule({user,areas,showToast,inicial='lista',kitInicial,onKitInicialUsado}:{
  user:Profile; areas:AreaMin[]; showToast:Toast; inicial?:VistaKit; kitInicial?:string; onKitInicialUsado?:()=>void;
}){
  const[vista,setVista]=useState<VistaKit>(inicial);
  const[mes,setMes]=useState(mesDe(hoyISO()));
  const[kits,setKits]=useState<Kit[]>(()=>leerCopiaKits());
  const[insps,setInsps]=useState<Inspeccion[]>(()=>leerCopiaInsps(mesDe(hoyISO())));
  const[hallazgos,setHallazgos]=useState<HallazgoRow[]>([]);
  const[sinSenal,setSinSenal]=useState(false);
  const[cargando,setCargando]=useState(true);
  const[cola,setCola]=useState(()=>typeof window!=='undefined'?leerCola().length:0);
  const[version,setVersion]=useState(0);
  const[kitForm,setKitForm]=useState<Kit|null>(null);
  const[formato,setFormato]=useState<{insp:Inspeccion;pendiente:boolean}|null>(null);
  const[escaneando,setEscaneando]=useState(false);
  const[edicion,setEdicion]=useState<Inspeccion|null>(null);

  const recargar=useCallback(()=>{ setCargando(true); setVersion(v=>v+1); },[]);
  const cambiarMes=useCallback((m:string)=>{ setCargando(true); setMes(m); },[]);
  useEffect(()=>{
    let vivo=true; const m=mes;
    (async()=>{ try{
      const[k,i,h]=await Promise.all([
        supabase.from('kits').select('*').lte('created_at',noCacheTs()).order('codigo'),
        supabase.from('inspecciones_kit').select(COLS_INSP).gte('fecha',`${m}-01`).lte('fecha',finDeMes(m)).lte('created_at',noCacheTs()).order('fecha',{ascending:false}),
        supabase.from('hallazgos').select(COLS_HALL).lte('created_at',noCacheTs()).order('fecha',{ascending:false}),
      ]);
      const err=k.error||i.error||h.error; if(err) throw err;
      if(!vivo) return;
      setKits(k.data as Kit[]); guardarCopiaKits(k.data as Kit[]);
      setInsps(i.data as Inspeccion[]); if(m===mesDe(hoyISO())) guardarCopiaInsps(m,i.data as Inspeccion[]);
      setHallazgos(h.data as HallazgoRow[]);
      setSinSenal(false);
    }catch(e){
      if(!vivo) return;
      if(esErrorDeRed(e)){ setSinSenal(true); setKits(leerCopiaKits()); setInsps(leerCopiaInsps(m)); }
      else showToast('err',`No se pudo cargar la información de los kits: ${(e as Error).message}`);
    }finally{ if(vivo) setCargando(false); } })();
    return()=>{ vivo=false; };
  },[mes,version,showToast]);

  const sincronizar=useCallback(async(avisar=false)=>{
    const r=await enviarCola();
    setCola(r.pendientes);
    if(r.error) showToast('err',`Una inspección guardada en el teléfono no se pudo enviar: ${r.error}`);
    else if(r.enviadas){ showToast('ok',`${r.enviadas} ${r.enviadas===1?'inspección enviada':'inspecciones enviadas'}`); recargar(); }
    else if(avisar&&r.pendientes) showToast('info','Sigue sin señal. Se enviarán solas al volver la conexión.');
  },[recargar,showToast]);

  useEffect(()=>{
    const t0=setTimeout(()=>sincronizar(),0);
    const alVolver=()=>sincronizar();
    window.addEventListener('online',alVolver);
    const t=setInterval(()=>sincronizar(),45000);
    return()=>{ clearTimeout(t0); window.removeEventListener('online',alVolver); clearInterval(t); };
  },[sincronizar]);

  const kitsPorId=useMemo(()=>new Map(kits.map(k=>[k.id,k])),[kits]);
  const kitsPorCodigo=useMemo(()=>new Map(kits.map(k=>[k.codigo.trim().toUpperCase(),k])),[kits]);

  const iniciar=useCallback((k:Kit)=>{
    if(!puedeInspeccionar(user)){ showToast('info','Tu rol puede revisar las inspecciones, pero no diligenciarlas.'); return; }
    if(!k.activo){ showToast('err',`${k.codigo} está retirado.`); return; }
    setKitForm(k); setVista('form'); window.scrollTo({top:0});
  },[user,showToast]);

  const porCodigo=useCallback((texto:string)=>{
    setEscaneando(false);
    const cod=codigoDeQR(texto); const k=kitsPorCodigo.get(cod);
    if(k) iniciar(k); else showToast('err',`No se encontró el kit ${cod} en la lista.`);
  },[kitsPorCodigo,iniciar,showToast]);

  // Llegó desde un QR (pds-360…/?kit=KIT-022)
  useEffect(()=>{
    if(!kitInicial||!kits.length) return;
    const k=kitsPorCodigo.get(kitInicial.trim().toUpperCase());
    const t=setTimeout(()=>{
      onKitInicialUsado?.();
      if(k) iniciar(k); else showToast('err',`No se encontró el kit ${kitInicial} en la lista.`);
    },0);
    return()=>clearTimeout(t);
  },[kitInicial,kits.length,kitsPorCodigo,iniciar,onKitInicialUsado,showToast]);

  const abrirFormato=useCallback(async(insp:Inspeccion)=>{
    const pend=leerCola().some(c=>c.id===insp.id);
    setFormato({insp,pendiente:pend}); setVista('formato'); window.scrollTo({top:0});
    if(pend) return;
    const{data}=await supabase.from('inspecciones_kit').select('*').eq('id',insp.id).lte('created_at',noCacheTs()).maybeSingle();
    if(data) setFormato({insp:data as Inspeccion,pendiente:false});
  },[]);

  async function alEnviar(insp:Inspeccion){
    encolar(insp); borrarBorrador(insp.kit_id);
    setInsps(p=>[insp,...p.filter(x=>x.id!==insp.id)]);
    // Queda en el teléfono y se muestra de una vez; el envío sigue en segundo plano (con señal débil no se espera).
    setCola(leerCola().length);
    setFormato({insp,pendiente:true}); setVista('formato'); window.scrollTo({top:0});
    const r=await enviarCola();
    setCola(r.pendientes);
    const pend=leerCola().some(c=>c.id===insp.id);
    if(r.error) showToast('err',`La inspección quedó guardada en el teléfono, pero no se pudo enviar: ${r.error}`);
    else if(pend) showToast('info','Guardada en el teléfono. Se enviará sola al volver la señal.');
    else { showToast('ok','Inspección enviada'); recargar(); }
    setFormato(f=>f&&f.insp.id===insp.id?{insp,pendiente:pend}:f);
  }

  // Guardar los cambios de una inspección. Si aún está en la cola (no se ha enviado), se reemplaza allí.
  async function alGuardarEdicion(insp:Inspeccion){
    if(leerCola().some(c=>c.id===insp.id)){ borrarBorrador(`ed-${insp.id}`); setEdicion(null); await alEnviar(insp); return; }
    const{error}=await supabase.rpc('editar_inspeccion_kit',{p:insp});
    if(error){
      if(esErrorDeRed(error)) throw new Error('Sin señal: los cambios quedaron en el teléfono. Vuelve a tocar "Guardar cambios" cuando tengas conexión.');
      throw new Error(`No se guardaron los cambios: ${error.message}`);
    }
    borrarBorrador(`ed-${insp.id}`); setEdicion(null);
    showToast('ok','Cambios guardados'); recargar();
    await abrirFormato(insp);
  }

  // Eliminar una inspección (y los hallazgos que abrió).
  async function eliminarInspeccion(insp:Inspeccion){
    if(leerCola().some(c=>c.id===insp.id)){
      quitarDeCola(insp.id); setCola(leerCola().length);
    } else {
      const{data,error}=await supabase.from('inspecciones_kit').delete().eq('id',insp.id).select('id');
      if(error) throw new Error(esErrorDeRed(error)?'Se necesita señal para eliminar una inspección ya enviada.':`No se eliminó: ${error.message}`);
      if(!data?.length) throw new Error('No tienes permiso para eliminar esta inspección.');
    }
    borrarBorrador(`ed-${insp.id}`);
    setInsps(p=>p.filter(x=>x.id!==insp.id));
    showToast('ok','Inspección eliminada'); recargar(); volverLista();
  }

  const volverLista=()=>{ setVista('lista'); setKitForm(null); setEdicion(null); window.scrollTo({top:0}); };

  return(
    <div className="max-w-5xl mx-auto">
      <KitDefs/>
      {sinSenal&&<div className="mb-3 rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-2.5 text-sm"><b>Sin señal.</b> Estás viendo la última copia guardada en el teléfono. Puedes inspeccionar igual: se envía al volver la conexión.</div>}
      {cola>0&&vista!=='formato'&&<div className="mb-3 rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-2.5 text-sm flex items-center justify-between gap-3">
        <span><b>{cola} {cola===1?'inspección':'inspecciones'} por enviar.</b> Están guardadas en el teléfono y se envían solas al volver la señal.</span>
        <button className="btn-secondary !min-h-[36px] text-xs shrink-0" onClick={()=>sincronizar(true)}>Enviar ahora</button></div>}

      {vista==='lista'&&<ListaMes user={user} mes={mesDe(hoyISO())} kits={kits} insps={insps} hallazgos={hallazgos} cargando={cargando}
        onInspeccionar={iniciar} onEscanear={()=>setEscaneando(true)} onIr={v=>{setVista(v);window.scrollTo({top:0});}} onFormato={abrirFormato} kitsPorId={kitsPorId}/>}
      {vista==='form'&&kitForm&&!edicion&&<FormInspeccion key={kitForm.id} kit={kitForm} user={user} onCancelar={volverLista} onEnviar={alEnviar} showToast={showToast}/>}
      {vista==='editar'&&edicion&&kitsPorId.get(edicion.kit_id)&&<FormInspeccion key={`ed-${edicion.id}`} kit={kitsPorId.get(edicion.kit_id)!} user={user} edicion={edicion}
        onCancelar={()=>{ const i=edicion; setEdicion(null); abrirFormato(i); }} onEnviar={alGuardarEdicion} showToast={showToast}/>}
      {vista==='formato'&&formato&&<VistaFormato insp={formato.insp} pendiente={formato.pendiente} kit={kitsPorId.get(formato.insp.kit_id)} user={user}
        showToast={showToast} onVolver={volverLista} onActualizada={i=>setFormato({insp:i,pendiente:false})} cola={cola}
        onEditar={i=>{ setEdicion(i); setVista('editar'); window.scrollTo({top:0}); }} onEliminar={eliminarInspeccion}/>}
      {vista==='admin'&&<AdminKits user={user} kits={kits} areas={areas} showToast={showToast} onVolver={volverLista} onCambio={recargar} onFormato={abrirFormato} onInspeccionar={iniciar}/>}
      {vista==='resultados'&&<Resultados mes={mes} setMes={cambiarMes} kits={kits} insps={insps} hallazgos={hallazgos} cargando={cargando}
        onVolver={volverLista} onFormato={abrirFormato} kitsPorId={kitsPorId} showToast={showToast} onHallazgos={()=>setVista('hallazgos')}/>}
      {vista==='hallazgos'&&<MatrizHallazgos user={user} hallazgos={hallazgos} showToast={showToast} onVolver={volverLista} onCambio={recargar}/>}
      {escaneando&&<LectorQR onCodigo={porCodigo} onCerrar={()=>setEscaneando(false)}/>}
    </div>
  );
}

// ── 1. Kits del mes ────────────────────────────────────────────────────
function estadoKitMes(k:Kit, insps:Inspeccion[], abiertos:number){
  const delKit=insps.filter(i=>i.kit_id===k.id).sort((a,b)=>b.fecha.localeCompare(a.fecha));
  const n=delKit.length;
  let sub:string;
  if(k.frecuencia_mes>1) sub=`Prioritario · ${n} de ${k.frecuencia_mes} este mes`;
  else sub=n?`Mensual · ${fechaDMY(delKit[0].fecha).slice(0,5)}`:'Mensual · sin inspección';
  const tono:'rojo'|'sol'|'verde'=abiertos>0?'rojo':n<k.frecuencia_mes?'sol':'verde';
  const texto=abiertos>0?'Hallazgo':n<k.frecuencia_mes?'Pendiente':'OK';
  return {n,sub,tono,texto};
}
const DOT={rojo:'#d7263d',sol:'#e0a800',verde:'#1d7a46'};

function ListaMes({user,mes,kits,insps,hallazgos,cargando,onInspeccionar,onEscanear,onIr,onFormato,kitsPorId}:{
  user:Profile; mes:string; kits:Kit[]; insps:Inspeccion[]; hallazgos:HallazgoRow[]; cargando:boolean;
  onInspeccionar:(k:Kit)=>void; onEscanear:()=>void; onIr:(v:VistaKit)=>void; onFormato:(i:Inspeccion)=>void; kitsPorId:Map<string,Kit>;
}){
  const[q,setQ]=useState('');
  const activos=kits.filter(k=>k.activo);
  const abiertosPorKit=useMemo(()=>{ const m=new Map<string,number>(); hallazgos.forEach(h=>{ if(h.estado!=='cerrado'&&h.kit_id) m.set(h.kit_id,(m.get(h.kit_id)||0)+1); }); return m; },[hallazgos]);
  const delMes=insps.filter(i=>mesDe(i.fecha)===mes);
  const inspeccionados=new Set(delMes.map(i=>i.kit_id)).size;
  const abiertos=hallazgos.filter(h=>h.estado!=='cerrado').length;
  const filtro=q.trim().toLowerCase();
  const lista=activos.filter(k=>!filtro||k.codigo.toLowerCase().includes(filtro)||k.lugar.toLowerCase().includes(filtro))
    .map(k=>({k,...estadoKitMes(k,delMes,abiertosPorKit.get(k.id)||0)}))
    .sort((a,b)=>({rojo:0,sol:1,verde:2}[a.tono]-{rojo:0,sol:1,verde:2}[b.tono])||a.k.codigo.localeCompare(b.k.codigo));
  const pct=activos.length?Math.round(inspeccionados/activos.length*100):0;
  return(
    <div className="space-y-4">
      <Encabezado titulo="Kits ambientales" sub={`Ambiental · Inspecciones · ${nombreMes(mes)} · F-AM-517-12`}/>
      <div className="card p-4">
        <div className="flex items-baseline justify-between gap-3"><b className="text-[15px]">{inspeccionados} de {activos.length} inspeccionados este mes</b><span className="text-sm text-suave">{pct}%</span></div>
        <div className="h-2.5 rounded-full bg-linea mt-2 overflow-hidden"><div className="h-full bg-marca rounded-full" style={{width:`${pct}%`}}/></div>
      </div>
      {puedeInspeccionar(user)&&<button className="btn-primary w-full !min-h-[52px] !text-base" onClick={onEscanear}><Icono nombre="camara" className="w-5 h-5"/>Escanear QR del kit</button>}
      <div className="grid grid-cols-3 gap-2">
        <button className="card p-3 text-center text-[13px] font-semibold hover:shadow-md" onClick={()=>onIr('admin')}><Icono nombre="mas" className="w-5 h-5 mx-auto mb-1 text-marca"/>Administrar kits</button>
        <button className="card p-3 text-center text-[13px] font-semibold hover:shadow-md" onClick={()=>onIr('resultados')}><Icono nombre="avance" className="w-5 h-5 mx-auto mb-1 text-marca"/>Resultados</button>
        <button className="card p-3 text-center text-[13px] font-semibold hover:shadow-md" onClick={()=>onIr('hallazgos')}><Icono nombre="alerta" className="w-5 h-5 mx-auto mb-1 text-alerta"/>Hallazgos{abiertos>0&&<span className="block text-alerta text-xs">{abiertos} abiertos</span>}</button>
      </div>
      <input className="input" placeholder="Buscar por código o lugar" value={q} onChange={e=>setQ(e.target.value)} aria-label="Buscar kit"/>
      {cargando&&!kits.length?<div className="card p-6 text-center text-suave">Cargando kits…</div>:
       !activos.length?<div className="card p-6 text-center text-suave">Todavía no hay kits registrados. Entra a <b>Administrar kits</b> para registrarlos.</div>:
      <div className="space-y-2">
        {lista.map(({k,sub,tono,texto})=>(
          <button key={k.id} onClick={()=>onInspeccionar(k)} className="card w-full p-3 flex items-center gap-3 text-left hover:shadow-md">
            <span className="w-2.5 h-2.5 rounded-full shrink-0" style={{background:DOT[tono]}}/>
            <span className="flex-1 min-w-0"><b className="block text-[14px] truncate">{k.codigo} · {k.lugar}</b><span className="text-[12.5px] text-suave">{sub}</span></span>
            <Badge tono={tono}>{texto}</Badge>
          </button>
        ))}
        {!lista.length&&<div className="card p-4 text-center text-suave text-sm">Ningún kit coincide con la búsqueda.</div>}
      </div>}
      {delMes.length>0&&<section>
        <h2 className="text-xs font-bold uppercase tracking-wide text-suave mb-2 mt-2">Inspecciones de este mes</h2>
        <div className="card divide-y divide-linea">
          {delMes.slice(0,30).map(i=>{ const r=resumen(i.elementos); return(
            <button key={i.id} onClick={()=>onFormato(i)} className="w-full p-3 flex items-center gap-3 text-left hover:bg-fondo">
              <span className="flex-1 min-w-0"><b className="block text-[14px] truncate">{kitsPorId.get(i.kit_id)?.codigo||'Kit'} · {fechaDMY(i.fecha)}</b>
                <span className="text-[12.5px] text-suave">{i.nombre_registra} · {r.Conservar} conservar · {r.Adquirir} adquirir · {r.Cambiar} cambiar</span></span>
              <span className="text-marca text-[13px] font-semibold shrink-0">Ver formato</span>
            </button>); })}
        </div>
      </section>}
    </div>
  );
}

// ── 2. Formulario: datos generales, elementos en 3D, firma ─────────────
interface Borrador{ paso:1|2|3; fecha:string; nombre:string; proyecto:string; lugar:string; elementos:ElemInsp[]; idx:number; observaciones:string; responsable?:string }

function PasosForm({paso}:{paso:number}){
  return(
    <ol className="grid grid-cols-3 gap-1.5 text-[12px] font-semibold">
      {['Datos generales','Elementos','Firmar y enviar'].map((t,i)=>(
        <li key={t} className={`rounded-lg px-2 py-1.5 text-center ${paso===i+1?'bg-marca text-white':paso>i+1?'bg-verde-claro text-verde':'bg-fondo text-suave'}`}>{i+1}. {t}</li>
      ))}
    </ol>
  );
}

function FormInspeccion({kit,user,onCancelar,onEnviar,showToast,edicion}:{kit:Kit;user:Profile;onCancelar:()=>void;onEnviar:(i:Inspeccion)=>Promise<void>;showToast:Toast;edicion?:Inspeccion}){
  // El borrador de una edición se guarda aparte del de una inspección nueva del mismo kit.
  const claveB=edicion?`ed-${edicion.id}`:kit.id;
  const[b,setB]=useState<Borrador>(()=>leerBorrador<Borrador>(claveB)||(edicion
    ?{paso:1,fecha:edicion.fecha,nombre:edicion.nombre_registra,proyecto:edicion.proyecto,lugar:edicion.lugar,elementos:edicion.elementos.map(x=>({...x,observacion:x.observacion||''})),idx:0,observaciones:edicion.observaciones||''}
    :{paso:1,fecha:hoyISO(),nombre:user.nombre,proyecto:PROYECTO_NOMBRE,lugar:kit.lugar,elementos:elementosIniciales(kit),idx:0,observaciones:''}));
  const[firma,setFirma]=useState<string|null>(edicion?.firma_inspector||null);
  const[refirmar,setRefirmar]=useState(!edicion?.firma_inspector);
  const firmasRevision=!!(edicion?.firma_jefe||edicion?.firma_hse);
  const[enviando,setEnviando]=useState(false);
  const[anim,setAnim]=useState(0);
  const escenario=useRef<HTMLDivElement>(null);
  useEffect(()=>{ guardarBorrador(claveB,b); },[claveB,b]);
  const set=(p:Partial<Borrador>)=>setB(x=>({...x,...p}));
  const e=b.elementos[b.idx]; const def=ELEMENTOS[b.idx];
  const setEl=(p:Partial<ElemInsp>)=>setB(x=>({...x,elementos:x.elementos.map((el,i)=>i===x.idx?{...el,...p}:el)}));
  const ir=(i:number)=>{
    set({idx:i}); setAnim(a=>a+1);
    // En el teléfono, si la figura 3D quedó fuera de la vista, se vuelve a mostrar.
    const el=escenario.current;
    if(el&&window.innerWidth<1024){ const t=el.getBoundingClientRect().top; if(t<0||t>window.innerHeight*0.4) el.scrollIntoView({behavior:'smooth',block:'start'}); }
  };
  const r=resumen(b.elementos);
  const faltan=b.elementos.filter(x=>!x.estado||(x.estado!=='No aplica'&&!x.conclusion));
  const revisados=b.elementos.filter(x=>x.estado).length;
  const nHallazgos=r.Adquirir+r.Cambiar;

  async function enviar(){
    if(faltan.length){ showToast('err',`Falta completar: ${faltan.map(x=>x.nombre).join(', ')}`); set({paso:2,idx:b.elementos.indexOf(faltan[0])}); return; }
    if(!firma){ showToast('err','Falta la firma de quien realiza la inspección'); return; }
    if(nHallazgos>0&&!(b.responsable||'').trim()){ showToast('err','Indica quién es el responsable de cerrar los hallazgos'); document.getElementById('k-resp')?.focus(); return; }
    setEnviando(true);
    try{
      await onEnviar({id:edicion?.id||uuid(),kit_id:kit.id,fecha:b.fecha,nombre_registra:b.nombre.trim(),proyecto:b.proyecto.trim(),lugar:b.lugar.trim(),
        elementos:b.elementos.map(x=>({...x,conclusion:x.estado==='No aplica'?'':x.conclusion,observacion:x.observacion.trim()})),
        observaciones:b.observaciones.trim()||null,firma_inspector:firma,responsable_hallazgos:nHallazgos>0?(b.responsable||'').trim():null,usuario_id:edicion?edicion.usuario_id:user.id,created_at:edicion?.created_at});
    }catch(err){ showToast('err',(err as Error).message); }
    finally{ setEnviando(false); }
  }


  return(
    <div className="space-y-4">
      <Encabezado titulo={edicion?'Editar inspección':'Inspección Kit Ambiental'} sub={`${kit.codigo} · ${b.lugar} · F-AM-517-12`} onVolver={onCancelar} textoVolver={edicion?'Formato diligenciado':'Kits ambientales'}/>
      {edicion&&<div className="rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-2.5 text-sm"><b>Estás editando la inspección del {fechaDMY(edicion.fecha)}.</b> Los hallazgos abiertos se ajustan a los cambios; los cerrados no se tocan.{firmasRevision?' Al guardar se borran las firmas del jefe de área y HSE: deben firmar de nuevo.':''}</div>}
      <PasosForm paso={b.paso}/>
      {b.paso===1&&<div className="card p-4 space-y-3 max-w-xl">
        <h2 className="font-bold">1. Datos generales de la inspección al kit</h2>
        <div><label className="label" htmlFor="k-fecha">Fecha de la inspección</label><input id="k-fecha" type="date" className="input" value={b.fecha} max={hoyISO()} onChange={ev=>set({fecha:ev.target.value})}/></div>
        <div><label className="label" htmlFor="k-nom">Nombre de quien registra la información</label><input id="k-nom" className="input" value={b.nombre} onChange={ev=>set({nombre:ev.target.value})}/></div>
        <div><label className="label" htmlFor="k-pro">Proyecto</label><input id="k-pro" className="input" value={b.proyecto} onChange={ev=>set({proyecto:ev.target.value})}/></div>
        <div><label className="label" htmlFor="k-lug">Lugar de ubicación del kit</label><input id="k-lug" className="input" value={b.lugar} onChange={ev=>set({lugar:ev.target.value})}/>
          <p className="text-xs text-tenue mt-1">Es el lugar registrado del kit. Si lo encontraste en otro sitio, corrígelo aquí y luego trasládalo en Administrar kits.</p></div>
        <button className="btn-primary w-full !min-h-[50px]" disabled={!b.fecha||!b.nombre.trim()||!b.proyecto.trim()||!b.lugar.trim()} onClick={()=>{set({paso:2});setAnim(a=>a+1);window.scrollTo({top:0});}}>Comenzar inspección<Icono nombre="adelante" className="w-5 h-5"/></button>
      </div>}

      {b.paso===2&&<div className="grid lg:grid-cols-[minmax(0,1.25fr)_minmax(0,1fr)] gap-4">
        <div ref={escenario} className="kit3d-stage scroll-mt-20">
          <div className="kit3d-floor"/><div className="kit3d-ring"/><div className="kit3d-ring r2"/>
          <div className="kit3d-hud tl">PDS 360 · {kit.codigo}</div><div className="kit3d-hud tr">{b.idx+1} / {ELEMENTOS.length}</div>
          <div className="kit3d-hud bl">Cantidad requerida · {def.cantidad}</div><div className="kit3d-hud br">Escaneo IA</div>
          <div key={anim} className="kit3d-holo in"><ArteSVG clave={def.clave}/></div>
          <div className="kit3d-scan"/>
          <div className="kit3d-tit" aria-live="polite">{def.nombre}</div>
        </div>
        <div className="card p-4">
          <div className="text-[13px] font-bold text-suave mb-1.5">Maletín {kit.codigo} · {revisados} de {ELEMENTOS.length} revisados</div>
          <div className="kit3d-maleta mb-3">
            {b.elementos.map((x,i)=>{ const cl=x.estado==='Bueno'?'ok':(x.estado==='Malo'||x.estado==='Inexistente')?'mal':x.estado==='No aplica'?'na':'';
              return <button key={x.clave} type="button" className={`kit3d-slot ${cl} ${i===b.idx?'act':''}`} onClick={()=>ir(i)} title={x.nombre} aria-label={x.nombre}><ArteSVG clave={x.clave}/></button>; })}
          </div>
          <div className="text-[13px] font-bold mb-1.5">Estado</div>
          <div className="flex flex-wrap">{ESTADOS.map(v=><button key={v} type="button" aria-pressed={e.estado===v} className={`kit-chip ${e.estado===v?'s '+TONO[v]:''}`}
            onClick={()=>setEl({estado:v as Estado,conclusion:CONCLUSION_PROPUESTA[v as Estado]||''})}>{v}</button>)}</div>
          <div className="text-[13px] font-bold mb-1.5 mt-2">Conclusión <span className="font-medium text-suave">la app la propone; se puede cambiar</span></div>
          <div className="flex flex-wrap">{CONCLUSIONES.map(v=><button key={v} type="button" aria-pressed={e.conclusion===v} disabled={e.estado==='No aplica'} className={`kit-chip ${e.conclusion===v?'s '+TONO[v]:''}`}
            onClick={()=>setEl({conclusion:v as Conclusion})}>{v}</button>)}</div>
          <label className="block text-[13px] font-bold mb-1.5 mt-2" htmlFor="k-obs-el">Observación (opcional)</label>
          <textarea id="k-obs-el" className="input !min-h-[64px]" rows={2} placeholder="Ej.: lente rayado, se solicita cambio" value={e.observacion} onChange={ev=>setEl({observacion:ev.target.value})}/>
          <div className="flex gap-2 mt-3">
            <button className="btn-secondary flex-1" onClick={()=>b.idx>0?ir(b.idx-1):set({paso:1})}>Anterior</button>
            {b.idx<ELEMENTOS.length-1
              ?<button className="btn-primary flex-1" onClick={()=>ir(b.idx+1)}>Siguiente</button>
              :<button className="btn-primary flex-1" onClick={()=>{ if(faltan.length){ showToast('err',`Falta completar: ${faltan.map(x=>x.nombre).join(', ')}`); ir(b.elementos.indexOf(faltan[0])); } else { set({paso:3}); window.scrollTo({top:0}); } }}>Terminar</button>}
          </div>
        </div>
      </div>}

      {b.paso===3&&<div className="card p-4 space-y-4 max-w-xl">
        <div className="rounded-xl border border-linea p-3"><b>Resumen</b><p className="text-sm text-suave">{r.Conservar} conservar · {r.Adquirir} adquirir · {r.Cambiar} cambiar · {r['No aplica']} no aplica</p>
          {!edicion&&(r.Adquirir+r.Cambiar)>0&&<p className="text-[13px] text-alerta mt-1">Se abrirá{r.Adquirir+r.Cambiar>1?'n':''} {r.Adquirir+r.Cambiar} hallazgo{r.Adquirir+r.Cambiar>1?'s':''} en la matriz.</p>}</div>
        {nHallazgos>0&&<div><label className="label" htmlFor="k-resp">Responsable de cerrar {nHallazgos>1?`los ${nHallazgos} hallazgos`:'el hallazgo'} <span className="text-alerta">*</span></label>
          <input id="k-resp" className="input" placeholder="Nombre de quien compra o cambia los elementos" value={b.responsable||''} onChange={ev=>set({responsable:ev.target.value})}/>
          <p className="text-xs text-tenue mt-1">Plazo: 7 días desde la inspección. Se puede cambiar después en la matriz de hallazgos.</p></div>}
        <div><div className="label">Firma de quien realiza la inspección</div>
          {refirmar?<PadFirma onCambio={setFirma}/>
            :<div className="rounded-xl border border-linea p-2 flex items-center justify-between gap-3">
              {firma&&<img src={firma} alt="Firma guardada" className="h-16 max-w-[60%] object-contain"/>}
              <button type="button" className="text-sm font-semibold text-marca" onClick={()=>{setFirma(null);setRefirmar(true);}}>Firmar de nuevo</button></div>}</div>
        <div><label className="label" htmlFor="k-obs">Observaciones generales</label><textarea id="k-obs" className="input !min-h-[80px]" rows={3} value={b.observaciones} onChange={ev=>set({observaciones:ev.target.value})}/></div>
        <div className="flex gap-2">
          <button className="btn-secondary flex-1" onClick={()=>{set({paso:2});setAnim(a=>a+1);}}>Volver a elementos</button>
          <button className="btn-sol flex-[2] !min-h-[50px] !text-base" disabled={enviando} onClick={enviar}>{enviando?'Guardando…':edicion?'Guardar cambios':'Enviar inspección'}</button>
        </div>
        <p className="text-xs text-tenue">{edicion?'Para guardar los cambios de una inspección ya enviada se necesita señal; mientras tanto quedan en el teléfono.':'Sin señal también funciona: queda guardada en el teléfono y se envía sola al volver la conexión.'}</p>
      </div>}
    </div>
  );
}

// ── 3. Formato diligenciado ────────────────────────────────────────────
function VistaFormato({insp,pendiente,kit,user,showToast,onVolver,onActualizada,cola,onEditar,onEliminar}:{
  insp:Inspeccion; pendiente:boolean; kit?:Kit; user:Profile; showToast:Toast; onVolver:()=>void; onActualizada:(i:Inspeccion)=>void; cola:number;
  onEditar:(i:Inspeccion)=>void; onEliminar:(i:Inspeccion)=>Promise<void>;
}){
  const[confirmar,setConfirmar]=useState(false); const[borrando,setBorrando]=useState(false);
  const modifica=puedeModificar(user,insp);
  const nHall=resumen(insp.elementos); const hallazgosInsp=nHall.Adquirir+nHall.Cambiar;
  async function eliminar(){
    setBorrando(true);
    try{ await onEliminar(insp); }catch(e){ showToast('err',(e as Error).message); setBorrando(false); }
  }
  const caja=useRef<HTMLDivElement>(null);
  const[zoom,setZoom]=useState(1);
  const[firmando,setFirmando]=useState<'jefe'|'hse'|null>(null);
  const[fNombre,setFNombre]=useState(''); const[fImg,setFImg]=useState<string|null>(null); const[guardando,setGuardando]=useState(false);
  useEffect(()=>{
    const el=caja.current; if(!el) return;
    const ro=new ResizeObserver(()=>setZoom(Math.min(1,(el.clientWidth-18)/ANCHO_FORMATO_PX)));
    ro.observe(el); return()=>ro.disconnect();
  },[]);
  const codigo=kit?.codigo||'KIT';
  const logoAbs=typeof window!=='undefined'?new URL(LOGO,window.location.origin).href:LOGO;
  async function excel(){
    try{ const wb=await excelInspeccion(insp); await descargarExcel(wb,`${nombreArchivo(codigo,insp.fecha)}.xlsx`); }
    catch(e){ showToast('err',(e as Error).message); }
  }
  function pdf(){ try{ imprimirFormato(insp,logoAbs,nombreArchivo(codigo,insp.fecha)); }catch(e){ showToast('err',(e as Error).message); } }
  async function guardarFirma(){
    if(!fImg||!fNombre.trim()){ showToast('err','Escribe el nombre y firma'); return; }
    setGuardando(true);
    const campos=firmando==='jefe'?{firma_jefe:fImg,firma_jefe_nombre:fNombre.trim()}:{firma_hse:fImg,firma_hse_nombre:fNombre.trim()};
    const{data,error}=await supabase.from('inspecciones_kit').update(campos).eq('id',insp.id).select('*').maybeSingle();
    setGuardando(false);
    if(error||!data){ showToast('err',`No se guardó la firma: ${error?.message||'sin permiso'}`); return; }
    onActualizada(data as Inspeccion); setFirmando(null); setFImg(null); showToast('ok','Firma guardada');
  }
  return(
    <div className="space-y-4">
      <Encabezado titulo="Formato diligenciado" sub={`${codigo} · ${fechaDMY(insp.fecha)} · F-AM-517-12`} onVolver={onVolver} textoVolver="Kits ambientales"/>
      {pendiente?<div className="rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-2.5 text-sm"><b>Guardada en el teléfono.</b> {cola||1} {(cola||1)===1?'inspección':'inspecciones'} por enviar; se envían solas al volver la señal.</div>
        :<div className="rounded-xl bg-verde-claro text-verde px-4 py-2.5 text-sm font-semibold">Inspección guardada en PDS 360.</div>}
      <div className="grid grid-cols-2 gap-2 max-w-md">
        <button className="btn-primary" onClick={excel}><Icono nombre="reporte" className="w-5 h-5"/>Descargar Excel</button>
        <button className="btn-sol" onClick={pdf}><Icono nombre="reporte" className="w-5 h-5"/>Descargar PDF</button>
      </div>
      {modifica&&kit&&<div className="grid grid-cols-2 gap-2 max-w-md">
        <button className="btn-secondary" onClick={()=>onEditar(insp)}>Editar inspección</button>
        <button className="btn-secondary !text-alerta" onClick={()=>setConfirmar(true)}>Eliminar</button>
      </div>}
      <div ref={caja} className="card p-2 overflow-hidden">
        <div style={{zoom}} dangerouslySetInnerHTML={{__html:formatoHTML(insp,LOGO)}}/>
      </div>
      {!pendiente&&puedeFirmarRevision(user)&&<div className="flex flex-wrap gap-2">
        {!insp.firma_jefe&&<button className="btn-secondary" onClick={()=>{setFirmando('jefe');setFNombre(user.nombre);}}>Firmar como jefe de área</button>}
        {!insp.firma_hse&&<button className="btn-secondary" onClick={()=>{setFirmando('hse');setFNombre(user.nombre);}}>Firmar como responsable HSE</button>}
      </div>}
      {confirmar&&<Modal titulo="Eliminar inspección" onCerrar={()=>setConfirmar(false)}>
        <div className="space-y-3">
          <p className="text-[15px]">¿Eliminar la inspección de <b>{codigo}</b> del <b>{fechaDMY(insp.fecha)}</b>?</p>
          <p className="text-sm text-suave">{hallazgosInsp?`También se eliminan los hallazgos que abrió, incluidos los cerrados. `:''}No se puede deshacer.</p>
          <div className="flex gap-2">
            <button className="btn-secondary flex-1" onClick={()=>setConfirmar(false)}>Cancelar</button>
            <button className="btn-primary flex-1 !bg-alerta !border-alerta" disabled={borrando} onClick={eliminar}>{borrando?'Eliminando…':'Sí, eliminar'}</button>
          </div>
        </div>
      </Modal>}
      {firmando&&<Modal titulo={firmando==='jefe'?'Firma del jefe de área':'Firma responsable HSE'} onCerrar={()=>setFirmando(null)}>
        <div className="space-y-3">
          <div><label className="label" htmlFor="f-nom">Nombre</label><input id="f-nom" className="input" value={fNombre} onChange={e=>setFNombre(e.target.value)}/></div>
          <PadFirma onCambio={setFImg}/>
          <button className="btn-primary w-full" disabled={guardando} onClick={guardarFirma}>{guardando?'Guardando…':'Guardar firma'}</button>
        </div>
      </Modal>}
    </div>
  );
}

// ── 4. Administrar kits ────────────────────────────────────────────────
interface Mov{ id:string; kit_id:string; desde:string|null; hacia:string; fecha:string; motivo:string|null; created_at:string }

function AdminKits({user,kits,areas,showToast,onVolver,onCambio,onFormato,onInspeccionar}:{
  user:Profile; kits:Kit[]; areas:AreaMin[]; showToast:Toast; onVolver:()=>void; onCambio:()=>void; onFormato:(i:Inspeccion)=>void; onInspeccionar:(k:Kit)=>void;
}){
  const[q,setQ]=useState(''); const[filtro,setFiltro]=useState<'activos'|'retirados'|'todos'>('activos');
  const[nuevo,setNuevo]=useState(false); const[editar,setEditar]=useState<Kit|null>(null); const[detalle,setDetalle]=useState<Kit|null>(null);
  const[carga,setCarga]=useState(false);
  const edita=puedeInspeccionar(user);
  const activos=kits.filter(k=>k.activo), prior=activos.filter(k=>k.frecuencia_mes>1), retirados=kits.filter(k=>!k.activo);
  const f=q.trim().toLowerCase();
  const lista=kits.filter(k=>filtro==='todos'||(filtro==='activos'?k.activo:!k.activo)).filter(k=>!f||k.codigo.toLowerCase().includes(f)||k.lugar.toLowerCase().includes(f));
  const det=detalle?kits.find(k=>k.id===detalle.id)||detalle:null;

  async function imprimirQR(lst:Kit[]){
    if(!lst.length){ showToast('info','No hay kits para imprimir'); return; }
    const win=window.open('','_blank'); if(!win){ showToast('err','El navegador bloqueó la ventana. Permite las ventanas emergentes.'); return; }
    win.document.open(); win.document.write('<p style="font-family:sans-serif">Generando códigos…</p>'); win.document.close();
    const esc=(s:string)=>s.replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]!));
    const tarjetas=await Promise.all(lst.map(async k=>{
      const url=`${window.location.origin}/?kit=${encodeURIComponent(k.codigo)}`;
      const png=await QRCode.toDataURL(url,{margin:1,width:360,errorCorrectionLevel:'M'});
      return `<div class="t"><img src="${png}" alt=""><b>${esc(k.codigo)}</b><span>${esc(k.lugar)}</span><small>Escanea para inspeccionar · F-AM-517-12</small></div>`;
    }));
    win.document.open();
    win.document.write(`<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Códigos QR de los kits</title><style>
      @page{size:letter;margin:10mm}body{font-family:Inter,Arial,sans-serif;margin:0}.g{display:grid;grid-template-columns:repeat(3,1fr);gap:8mm}
      .t{border:1.5px dashed #15803d;border-radius:4mm;padding:4mm;text-align:center;break-inside:avoid;display:flex;flex-direction:column;align-items:center;gap:1mm}
      .t img{width:42mm;height:42mm}.t b{font-size:16pt}.t span{font-size:10pt}.t small{font-size:7.5pt;color:#555}</style></head>
      <body><div class="g">${tarjetas.join('')}</div><script>window.onload=function(){setTimeout(function(){window.print()},300)}</script></body></html>`);
    win.document.close();
  }

  if(det) return <KitDetalle kit={det} user={user} areas={areas} showToast={showToast} onVolver={()=>setDetalle(null)} onCambio={onCambio}
    onEditar={()=>setEditar(det)} onFormato={onFormato} onImprimirQR={()=>imprimirQR([det])} onInspeccionar={onInspeccionar}
    editarModal={editar&&<FormKit kit={editar} kits={kits} areas={areas} showToast={showToast} onCerrar={()=>setEditar(null)} onGuardado={()=>{setEditar(null);onCambio();}}/>}/>;

  return(
    <div className="space-y-4">
      <Encabezado titulo="Administrar kits" sub="Ambiental · Inspecciones" onVolver={onVolver} textoVolver="Kits ambientales"/>
      <div className="rounded-xl bg-marca-claro border border-[#c9d8f0] px-4 py-2.5 text-[14px] font-bold">{activos.length} activos · {prior.length} prioritarios · {retirados.length} retirados</div>
      {edita&&<div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
        <button className="btn-sol !min-h-[48px]" onClick={()=>setNuevo(true)}>+ Registrar kit</button>
        <button className="btn-primary !min-h-[48px]" onClick={()=>imprimirQR(lista.filter(k=>k.activo))}>Imprimir códigos QR</button>
        <button className="btn-secondary !min-h-[48px]" onClick={()=>setCarga(true)}>Cargar varios desde Excel</button>
      </div>}
      <div className="flex gap-2 flex-wrap items-center">
        <input className="input flex-1 min-w-[200px]" placeholder="Buscar por código o lugar" value={q} onChange={e=>setQ(e.target.value)} aria-label="Buscar kit"/>
        {(['activos','retirados','todos'] as const).map(x=><button key={x} className={`kit-chip !mb-0 ${filtro===x?'s az':''}`} onClick={()=>setFiltro(x)}>{x[0].toUpperCase()+x.slice(1)}</button>)}
      </div>
      <div className="space-y-2">
        {lista.map(k=>(
          <button key={k.id} onClick={()=>setDetalle(k)} className={`card w-full p-3 flex items-center gap-3 text-left hover:shadow-md ${k.activo?'':'opacity-60'}`}>
            <span className="flex-1 min-w-0"><b className="block text-[14px] truncate">{k.codigo} · {k.activo?k.lugar:'(retirado)'}</b>
              <span className="text-[12.5px] text-suave">{k.activo?frecuenciaTexto(k):`Retirado el ${fechaDMY(k.retirado_en||'')} · historial guardado`}</span></span>
            {!k.activo?<Badge tono="gris">Retirado</Badge>:k.frecuencia_mes>1?<Badge tono="rojo">Prioritario</Badge>:<Badge tono="azul">Activo</Badge>}
          </button>
        ))}
        {!lista.length&&<div className="card p-5 text-center text-suave text-sm">{kits.length?'Ningún kit coincide.':'Todavía no hay kits. Registra el primero o cárgalos desde un Excel.'}</div>}
      </div>
      {nuevo&&<FormKit kits={kits} areas={areas} showToast={showToast} onCerrar={()=>setNuevo(false)} onGuardado={()=>{setNuevo(false);onCambio();}}/>}
      {carga&&<CargaMasiva kits={kits} areas={areas} showToast={showToast} onCerrar={()=>setCarga(false)} onGuardado={()=>{setCarga(false);onCambio();}}/>}
    </div>
  );
}

function Chips<T extends string|number|boolean>({opciones,valor,onCambio}:{opciones:{v:T;t:string}[];valor:T;onCambio:(v:T)=>void}){
  return <div className="flex flex-wrap">{opciones.map(o=><button key={String(o.v)} type="button" aria-pressed={valor===o.v} className={`kit-chip ${valor===o.v?'s az':''}`} onClick={()=>onCambio(o.v)}>{o.t}</button>)}</div>;
}

function FormKit({kit,kits,areas,showToast,onCerrar,onGuardado}:{kit?:Kit;kits:Kit[];areas:AreaMin[];showToast:Toast;onCerrar:()=>void;onGuardado:()=>void}){
  const[codigo,setCodigo]=useState(kit?.codigo||''); const[lugar,setLugar]=useState(kit?.lugar||'');
  const[area,setArea]=useState(kit?.area_id||''); const[suelo,setSuelo]=useState<Kit['suelo']>(kit?.suelo||'natural');
  const[mant,setMant]=useState(kit?.mantenimiento||false); const[frec,setFrec]=useState(kit?.frecuencia_mes||1);
  const[g,setG]=useState(false);
  const sugerido=useMemo(()=>{ const n=kits.map(k=>/(\d+)\s*$/.exec(k.codigo)?.[1]).filter(Boolean).map(Number); return `KIT-${String((n.length?Math.max(...n):0)+1).padStart(3,'0')}`; },[kits]);
  async function guardar(){
    const cod=codigo.trim().toUpperCase();
    if(!cod||!lugar.trim()){ showToast('err','Escribe el código y el lugar del kit'); return; }
    if(kits.some(k=>k.codigo.trim().toUpperCase()===cod&&k.id!==kit?.id)){ showToast('err',`Ya existe un kit con el código ${cod}`); return; }
    setG(true);
    const{error}=kit
      ?await supabase.from('kits').update({codigo:cod,area_id:area||null,suelo,mantenimiento:mant,frecuencia_mes:frec}).eq('id',kit.id)
      :await supabase.rpc('registrar_kit',{p:{codigo:cod,lugar:lugar.trim(),area_id:area||'',suelo,mantenimiento:mant,frecuencia_mes:frec}});
    setG(false);
    if(error){ showToast('err',`No se guardó el kit: ${error.message}`); return; }
    showToast('ok',kit?'Kit actualizado':`Kit ${cod} registrado`); onGuardado();
  }
  return(
    <Modal titulo={kit?`Editar ${kit.codigo}`:'Registrar kit'} onCerrar={onCerrar}>
      <div className="space-y-3">
        <div><label className="label" htmlFor="fk-cod">Código del kit</label><input id="fk-cod" className="input" value={codigo} placeholder={sugerido} onChange={e=>setCodigo(e.target.value)}/>
          {!kit&&!codigo&&<button type="button" className="text-xs text-marca font-semibold mt-1" onClick={()=>setCodigo(sugerido)}>Usar {sugerido}</button>}</div>
        <div><label className="label" htmlFor="fk-lug">Lugar de ubicación (como sale en el formato)</label>
          <input id="fk-lug" className="input" value={lugar} disabled={!!kit} onChange={e=>setLugar(e.target.value)}/>
          {kit&&<p className="text-xs text-tenue mt-1">Para cambiar el lugar usa <b>Trasladar kit</b>, así queda en el historial.</p>}</div>
        <div><label className="label" htmlFor="fk-area">Área o frente</label>
          <select id="fk-area" className="input" value={area} disabled={!!kit} onChange={e=>setArea(e.target.value)}><option value="">Sin área</option>{areas.map(a=><option key={a.id} value={a.id}>{a.area_es}</option>)}</select></div>
        <div><div className="label">Tipo de suelo</div><Chips opciones={[{v:'impermeabilizado' as const,t:'Impermeabilizado'},{v:'natural' as const,t:'Natural'}]} valor={suelo} onCambio={setSuelo}/></div>
        <div><div className="label">¿Es de mantenimiento?</div><Chips opciones={[{v:true,t:'Sí'},{v:false,t:'No'}]} valor={mant} onCambio={setMant}/></div>
        <div><div className="label">Frecuencia</div><Chips opciones={[{v:1,t:'1 al mes'},{v:2,t:'2'},{v:4,t:'4'}]} valor={frec} onCambio={setFrec}/></div>
        <div className="rounded-xl bg-verde-claro border border-[#b7e0c6] text-bosque p-3 text-[13px]">Con esto la app sabe si Desengrasante y Material absorbente aplican, y los marca &quot;No aplica&quot; sola.</div>
        <button className="btn-primary w-full !min-h-[48px]" disabled={g} onClick={guardar}>{g?'Guardando…':'Guardar kit'}</button>
      </div>
    </Modal>
  );
}

function KitDetalle({kit,user,areas,showToast,onVolver,onCambio,onEditar,onFormato,onImprimirQR,onInspeccionar,editarModal}:{
  kit:Kit; user:Profile; areas:AreaMin[]; showToast:Toast; onVolver:()=>void; onCambio:()=>void; onEditar:()=>void;
  onFormato:(i:Inspeccion)=>void; onImprimirQR:()=>void; onInspeccionar:(k:Kit)=>void; editarModal:ReactNode;
}){
  const[movs,setMovs]=useState<Mov[]>([]); const[ins,setIns]=useState<Inspeccion[]>([]);
  const[qr,setQr]=useState(''); const[trasladar,setTrasladar]=useState(false); const[retirar,setRetirar]=useState(false);
  const[cargado,setCargado]=useState(false); const[borrarKit,setBorrarKit]=useState(false); const[borrando,setBorrando]=useState(false);
  const edita=puedeInspeccionar(user);
  const[ver,setVer]=useState(0);
  const cargar=()=>setVer(v=>v+1);
  useEffect(()=>{
    let vivo=true;
    (async()=>{ const[m,i]=await Promise.all([
      supabase.from('kit_movimientos').select('*').eq('kit_id',kit.id).lte('created_at',noCacheTs()).order('fecha',{ascending:false}).order('created_at',{ascending:false}),
      supabase.from('inspecciones_kit').select(COLS_INSP).eq('kit_id',kit.id).lte('created_at',noCacheTs()).order('fecha',{ascending:false}),
    ]);
    if(vivo){ setMovs((m.data||[]) as Mov[]); setIns((i.data||[]) as Inspeccion[]); setCargado(!m.error&&!i.error); } })();
    return()=>{ vivo=false; };
  },[kit.id,ver]);
  useEffect(()=>{ QRCode.toDataURL(`${window.location.origin}/?kit=${encodeURIComponent(kit.codigo)}`,{margin:1,width:220}).then(setQr).catch(()=>setQr('')); },[kit.codigo]);
  const area=areas.find(a=>a.id===kit.area_id)?.area_es;
  // Historial: cada ubicación con su periodo y cuántas inspecciones tuvo allí.
  const periodos=movs.map((m,ix)=>{ const hasta=ix>0?movs[ix-1].fecha:null; const n=ins.filter(i=>i.fecha>=m.fecha&&(!hasta||i.fecha<hasta)).length; return {...m,hasta,n}; });
  // Solo se puede eliminar un kit sin inspecciones (por ejemplo, uno creado para practicar).
  const eliminable=cargado&&!ins.length&&!leerCola().some(c=>c.kit_id===kit.id)&&puedeEliminarKit(user,kit);
  async function eliminarKit(){
    setBorrando(true);
    const{data,error}=await supabase.from('kits').delete().eq('id',kit.id).select('id');
    setBorrando(false);
    if(error){ showToast('err',error.code==='23503'?'Este kit ya tiene inspecciones: no se puede eliminar, solo retirar.':`No se eliminó: ${error.message}`); return; }
    if(!data?.length){ showToast('err','No tienes permiso para eliminar este kit.'); return; }
    setBorrarKit(false); showToast('ok',`Kit ${kit.codigo} eliminado`); onCambio(); onVolver();
  }
  async function reactivar(){
    const{error}=await supabase.from('kits').update({activo:true,retirado_en:null,retiro_motivo:null}).eq('id',kit.id);
    if(error) showToast('err',error.message); else { showToast('ok','Kit reactivado'); onCambio(); }
  }
  return(
    <div className="space-y-4">
      <Encabezado titulo={kit.codigo} sub={kit.activo?kit.lugar:`Retirado el ${fechaDMY(kit.retirado_en||'')}${kit.retiro_motivo?` · ${kit.retiro_motivo}`:''}`} onVolver={onVolver} textoVolver="Administrar kits"/>
      <div className="grid md:grid-cols-[minmax(0,1fr)_240px] gap-4">
        <div className="card p-4 space-y-1.5 text-[14px]">
          <p><span className="text-suave">Lugar actual:</span> <b>{kit.lugar}</b></p>
          <p><span className="text-suave">Área o frente:</span> {area||'—'}</p>
          <p><span className="text-suave">Tipo de suelo:</span> {kit.suelo==='impermeabilizado'?'Impermeabilizado':'Natural'} · <span className="text-suave">Mantenimiento:</span> {kit.mantenimiento?'Sí':'No'}</p>
          <p><span className="text-suave">Frecuencia:</span> {frecuenciaTexto(kit)}</p>
          {edita&&<div className="flex flex-wrap gap-2 pt-2">
            {kit.activo&&<button className="btn-sol" onClick={()=>onInspeccionar(kit)}>Inspeccionar</button>}
            {kit.activo&&<button className="btn-primary" onClick={()=>setTrasladar(true)}>Trasladar kit</button>}
            <button className="btn-secondary" onClick={onEditar}>Editar</button>
            {kit.activo?<button className="btn-secondary !text-alerta" onClick={()=>setRetirar(true)}>Retirar</button>:<button className="btn-secondary" onClick={reactivar}>Reactivar</button>}
            {eliminable&&<button className="btn-secondary !text-alerta" onClick={()=>setBorrarKit(true)}>Eliminar kit</button>}
          </div>}
        </div>
        <div className="card p-4 text-center">{qr&&<img src={qr} alt={`Código QR de ${kit.codigo}`} className="mx-auto w-40 h-40"/>}
          <button className="text-sm font-semibold text-marca mt-1" onClick={onImprimirQR}>Imprimir QR</button></div>
      </div>
      <section>
        <h2 className="text-xs font-bold uppercase tracking-wide text-suave mb-2">Historial de ubicaciones</h2>
        <div className="space-y-2">{periodos.map((p,ix)=>(
          <div key={p.id} className="bg-white border border-linea rounded-xl px-3 py-2 border-l-4" style={{borderLeftColor:ix===0&&kit.activo?'#003b7a':'#8a93a6'}}>
            <b className="block text-[14px]">{p.hacia}</b>
            <span className="text-[12.5px] text-suave">{p.hasta?`${fechaDMY(p.fecha)} → ${fechaDMY(p.hasta)}`:`desde ${fechaDMY(p.fecha)} · actual`} · {p.n} {p.n===1?'inspección':'inspecciones'}{p.motivo?` · ${p.motivo}`:''}</span>
          </div>))}
          {!periodos.length&&<p className="text-sm text-suave">Sin movimientos registrados.</p>}
        </div>
      </section>
      <section>
        <h2 className="text-xs font-bold uppercase tracking-wide text-suave mb-2">Inspecciones del kit</h2>
        <div className="card divide-y divide-linea">{ins.map(i=>{ const r=resumen(i.elementos); return(
          <button key={i.id} onClick={()=>onFormato(i)} className="w-full p-3 flex items-center gap-3 text-left hover:bg-fondo">
            <span className="flex-1 min-w-0"><b className="block text-[14px]">{fechaDMY(i.fecha)} · {i.lugar}</b><span className="text-[12.5px] text-suave">{i.nombre_registra} · {r.Adquirir} adquirir · {r.Cambiar} cambiar</span></span>
            <span className="text-marca text-[13px] font-semibold">Ver formato</span></button>); })}
          {!ins.length&&<p className="p-3 text-sm text-suave">Todavía no tiene inspecciones.</p>}
        </div>
      </section>
      {trasladar&&<Trasladar kit={kit} areas={areas} showToast={showToast} onCerrar={()=>setTrasladar(false)} onGuardado={()=>{setTrasladar(false);onCambio();cargar();}}/>}
      {borrarKit&&<Modal titulo="Eliminar kit" onCerrar={()=>setBorrarKit(false)}>
        <div className="space-y-3">
          <p className="text-[15px]">¿Eliminar el kit <b>{kit.codigo}</b> ({kit.lugar})?</p>
          <p className="text-sm text-suave">No tiene inspecciones. Se borra también su historial de ubicaciones. No se puede deshacer.</p>
          <div className="flex gap-2">
            <button className="btn-secondary flex-1" onClick={()=>setBorrarKit(false)}>Cancelar</button>
            <button className="btn-primary flex-1 !bg-alerta !border-alerta" disabled={borrando} onClick={eliminarKit}>{borrando?'Eliminando…':'Sí, eliminar'}</button>
          </div>
        </div>
      </Modal>}
      {retirar&&<Retirar kit={kit} showToast={showToast} onCerrar={()=>setRetirar(false)} onGuardado={()=>{setRetirar(false);onCambio();}}/>}
      {editarModal}
    </div>
  );
}

function Trasladar({kit,areas,showToast,onCerrar,onGuardado}:{kit:Kit;areas:AreaMin[];showToast:Toast;onCerrar:()=>void;onGuardado:()=>void}){
  const[hacia,setHacia]=useState(''); const[area,setArea]=useState(''); const[fecha,setFecha]=useState(hoyISO()); const[motivo,setMotivo]=useState(''); const[g,setG]=useState(false);
  async function ok(){
    if(!hacia.trim()){ showToast('err','Escribe a dónde pasa el kit'); return; }
    setG(true);
    const{error}=await supabase.rpc('trasladar_kit',{p_kit:kit.id,p_hacia:hacia.trim(),p_hacia_area:area||null,p_fecha:fecha,p_motivo:motivo.trim()});
    setG(false);
    if(error){ showToast('err',`No se trasladó: ${error.message}`); return; }
    showToast('ok',`${kit.codigo} trasladado a ${hacia.trim()}`); onGuardado();
  }
  return(
    <Modal titulo={`Trasladar ${kit.codigo}`} onCerrar={onCerrar}>
      <div className="space-y-3">
        <div><div className="label">Está en</div><div className="input bg-fondo">{kit.lugar}</div></div>
        <div><label className="label" htmlFor="tr-h">Pasa a</label><input id="tr-h" className="input !border-marca" value={hacia} onChange={e=>setHacia(e.target.value)} placeholder="Ej.: Frente norte, torre 20"/></div>
        <div><label className="label" htmlFor="tr-a">Área o frente</label><select id="tr-a" className="input" value={area} onChange={e=>setArea(e.target.value)}><option value="">Sin área</option>{areas.map(a=><option key={a.id} value={a.id}>{a.area_es}</option>)}</select></div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="label" htmlFor="tr-f">Fecha</label><input id="tr-f" type="date" className="input" value={fecha} max={hoyISO()} onChange={e=>setFecha(e.target.value)}/></div>
          <div><label className="label" htmlFor="tr-m">Motivo</label><input id="tr-m" className="input" value={motivo} onChange={e=>setMotivo(e.target.value)} placeholder="avance de obra"/></div>
        </div>
        <button className="btn-primary w-full !min-h-[48px]" disabled={g} onClick={ok}>{g?'Guardando…':'Confirmar traslado'}</button>
      </div>
    </Modal>
  );
}

function Retirar({kit,showToast,onCerrar,onGuardado}:{kit:Kit;showToast:Toast;onCerrar:()=>void;onGuardado:()=>void}){
  const[motivo,setMotivo]=useState(''); const[g,setG]=useState(false);
  async function ok(){
    setG(true);
    const{error}=await supabase.from('kits').update({activo:false,retirado_en:hoyISO(),retiro_motivo:motivo.trim()||null}).eq('id',kit.id);
    setG(false);
    if(error){ showToast('err',error.message); return; }
    showToast('ok',`${kit.codigo} retirado`); onGuardado();
  }
  return(
    <Modal titulo={`Retirar ${kit.codigo}`} onCerrar={onCerrar}>
      <p className="text-sm text-suave mb-3">El kit sale de la lista del mes, pero sus inspecciones y hallazgos quedan guardados. Se puede reactivar después.</p>
      <label className="label" htmlFor="re-m">Motivo (opcional)</label><input id="re-m" className="input" value={motivo} onChange={e=>setMotivo(e.target.value)}/>
      <button className="btn-danger w-full !min-h-[48px] mt-3" disabled={g} onClick={ok}>{g?'Guardando…':'Retirar kit'}</button>
    </Modal>
  );
}

// Cargar muchos kits de una vez: pegar desde Excel o subir el archivo.
const ENCABEZADOS_CARGA=['Código','Lugar','Área o frente','Tipo de suelo (Impermeabilizado/Natural)','Mantenimiento (Sí/No)','Inspecciones al mes (1, 2 o 4)'];
interface FilaCarga{ codigo:string; lugar:string; area_id:string; suelo:Kit['suelo']; mantenimiento:boolean; frecuencia_mes:number; problema?:string }
function interpretarFilas(filas:string[][], kits:Kit[], areas:AreaMin[]):FilaCarga[]{
  const norm=(s:string)=>s.normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase().trim();
  const existentes=new Set(kits.map(k=>k.codigo.trim().toUpperCase()));
  const vistos=new Set<string>();
  return filas.filter(f=>f.some(c=>c&&c.trim())).filter(f=>!/^c[oó]digo$/i.test((f[0]||'').trim())).map(f=>{
    const codigo=(f[0]||'').trim().toUpperCase(), lugar=(f[1]||'').trim();
    const area=areas.find(a=>norm(a.area_es)===norm(f[2]||''));
    const fr=parseInt(f[5]||'1',10);
    const fila:FilaCarga={codigo,lugar,area_id:area?.id||'',suelo:/imper/i.test(f[3]||'')?'impermeabilizado':'natural',mantenimiento:/^s/i.test(norm(f[4]||'')),frecuencia_mes:[1,2,4].includes(fr)?fr:1};
    if(!codigo||!lugar) fila.problema='Falta código o lugar';
    else if(existentes.has(codigo)) fila.problema='Ya existe';
    else if(vistos.has(codigo)) fila.problema='Repetido en la lista';
    else if(f[2]&&!area) fila.problema='Área no encontrada (se registra sin área)';
    vistos.add(codigo);
    return fila;
  });
}
function CargaMasiva({kits,areas,showToast,onCerrar,onGuardado}:{kits:Kit[];areas:AreaMin[];showToast:Toast;onCerrar:()=>void;onGuardado:()=>void}){
  const[texto,setTexto]=useState(''); const[filas,setFilas]=useState<FilaCarga[]>([]); const[g,setG]=useState(false);
  const validas=filas.filter(f=>!f.problema||f.problema.startsWith('Área'));
  function desdeTexto(t:string){ setTexto(t); setFilas(interpretarFilas(t.split(/\r?\n/).map(l=>l.split(/\t|;/)),kits,areas)); }
  async function desdeArchivo(file:File){
    try{
      const wb=new ExcelJS.Workbook(); await wb.xlsx.load(await file.arrayBuffer());
      const ws=wb.worksheets[0]; const out:string[][]=[];
      ws.eachRow(r=>{ const v=r.values as unknown[]; out.push([1,2,3,4,5,6].map(i=>{ const x=v[i]; return x==null?'':typeof x==='object'&&'text' in (x as object)?String((x as {text:string}).text):String(x); })); });
      setFilas(interpretarFilas(out,kits,areas));
    }catch{ showToast('err','No se pudo leer el archivo. Usa la plantilla en formato .xlsx'); }
  }
  async function plantilla(){
    const wb=new ExcelJS.Workbook(); const ws=wb.addWorksheet('Kits');
    ws.addRow(ENCABEZADOS_CARGA).font={bold:true}; ws.addRow(['KIT-001','Almacén general',areas[0]?.area_es||'','Natural','No',1]);
    ws.columns.forEach(c=>{c.width=24;}); await descargarExcel(wb,'Plantilla kits ambientales.xlsx');
  }
  async function guardar(){
    setG(true); let ok=0; const fallas:string[]=[];
    for(const f of validas){
      const{error}=await supabase.rpc('registrar_kit',{p:{codigo:f.codigo,lugar:f.lugar,area_id:f.area_id,suelo:f.suelo,mantenimiento:f.mantenimiento,frecuencia_mes:f.frecuencia_mes}});
      if(error) fallas.push(`${f.codigo}: ${error.message}`); else ok++;
    }
    setG(false);
    if(fallas.length) showToast('err',`${ok} registrados; no se pudo: ${fallas.slice(0,3).join(' · ')}`); else showToast('ok',`${ok} kits registrados`);
    onGuardado();
  }
  return(
    <Modal titulo="Cargar varios kits" onCerrar={onCerrar}>
      <div className="space-y-3 text-sm">
        <p className="text-suave">Columnas: {ENCABEZADOS_CARGA.join(' · ')}. Solo código y lugar son obligatorios.</p>
        <button className="text-marca font-semibold" onClick={plantilla}>Descargar plantilla de Excel</button>
        <div><label className="label" htmlFor="cm-f">Subir el Excel</label><input id="cm-f" type="file" accept=".xlsx" className="input" onChange={e=>{const f=e.target.files?.[0]; if(f) desdeArchivo(f);}}/></div>
        <div><label className="label" htmlFor="cm-t">O pegar las filas copiadas de Excel</label><textarea id="cm-t" className="input !min-h-[110px] font-mono text-xs" value={texto} onChange={e=>desdeTexto(e.target.value)} placeholder={'KIT-001\tAlmacén general\nKIT-002\tPatio de maquinaria'}/></div>
        {filas.length>0&&<div className="rounded-xl border border-linea max-h-56 overflow-y-auto divide-y divide-linea">
          {filas.map((f,i)=><div key={i} className="px-3 py-1.5 flex justify-between gap-2"><span><b>{f.codigo||'—'}</b> · {f.lugar||'—'}</span>{f.problema&&<span className={f.problema.startsWith('Área')?'text-sol-osc':'text-alerta'}>{f.problema}</span>}</div>)}
        </div>}
        <button className="btn-primary w-full !min-h-[48px]" disabled={g||!validas.length} onClick={guardar}>{g?'Registrando…':`Registrar ${validas.length} kit${validas.length===1?'':'s'}`}</button>
      </div>
    </Modal>
  );
}

// ── 5. Resultados del mes (Ambiental y Dirección: resumen o detalle) ───
function Resultados({mes,setMes,kits,insps,hallazgos,cargando,onVolver,onFormato,kitsPorId,showToast,onHallazgos}:{
  mes:string; setMes:(m:string)=>void; kits:Kit[]; insps:Inspeccion[]; hallazgos:HallazgoRow[]; cargando:boolean; onVolver:()=>void;
  onFormato:(i:Inspeccion)=>void; kitsPorId:Map<string,Kit>; showToast:Toast; onHallazgos:()=>void;
}){
  const[detalle,setDetalle]=useState(false);
  const delMes=insps.filter(i=>mesDe(i.fecha)===mes);
  const activos=kits.filter(k=>k.activo);
  const inspeccionados=new Set(delMes.map(i=>i.kit_id)).size;
  let buenos=0, aplican=0; delMes.forEach(i=>{ const r=resumen(i.elementos); buenos+=r.buenos; aplican+=r.aplican; });
  const pctBuenos=aplican?Math.round(buenos/aplican*100):0;
  const abiertos=hallazgos.filter(h=>h.estado!=='cerrado').length;
  const vencidos=hallazgos.filter(h=>estadoHallazgo(h)==='Vencido').length;
  const esActual=mes===mesDe(hoyISO());
  const[y,m]=mes.split('-').map(Number); const dias=new Date(y,m,0).getDate(); const hoyDia=new Date().getDate();
  const prior=activos.filter(k=>k.frecuencia_mes>1);
  const esperadas=(k:Kit)=>esActual?Math.ceil(k.frecuencia_mes*hoyDia/dias):k.frecuencia_mes;
  const priorAlDia=prior.filter(k=>delMes.filter(i=>i.kit_id===k.id).length>=esperadas(k)).length;
  const conteo=ELEMENTOS.map(e=>({nombre:e.nombre,n:new Set(delMes.filter(i=>i.elementos.some(x=>x.clave===e.clave&&(x.conclusion==='Adquirir'||x.conclusion==='Cambiar'))).map(i=>i.kit_id)).size}))
    .filter(x=>x.n>0).sort((a,b)=>b.n-a.n);
  const mx=conteo[0]?.n||1;
  const porKit=activos.map(k=>{ const lst=delMes.filter(i=>i.kit_id===k.id).sort((a,b)=>b.fecha.localeCompare(a.fecha)); return {k,n:lst.length,ultima:lst[0],abiertos:hallazgos.filter(h=>h.kit_id===k.id&&h.estado!=='cerrado').length}; })
    .sort((a,b)=>b.abiertos-a.abiertos||a.n/a.k.frecuencia_mes-b.n/b.k.frecuencia_mes||a.k.codigo.localeCompare(b.k.codigo));
  async function excel(){
    try{
      const wb=excelConsolidado([...delMes].sort((a,b)=>a.fecha.localeCompare(b.fecha)),kitsPorId,hallazgos.filter(h=>mesDe(h.fecha)===mes||h.estado!=='cerrado'),estadoHallazgo);
      await descargarExcel(wb,`Inspección Kit Ambiental consolidado ${mes}.xlsx`);
    }catch(e){ showToast('err',(e as Error).message); }
  }
  return(
    <div className="space-y-4">
      <Encabezado titulo="Resultados del mes" sub="Inspección Kit Ambiental · F-AM-517-12" onVolver={onVolver} textoVolver="Kits ambientales"
        derecha={<input type="month" className="input !w-auto" value={mes} max={mesDe(hoyISO())} onChange={e=>e.target.value&&setMes(e.target.value)} aria-label="Mes"/>}/>
      {cargando&&<p className="text-sm text-suave">Cargando…</p>}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-2.5">
        <div className="card p-3"><b className="block text-2xl font-extrabold">{inspeccionados}/{activos.length}</b><span className="text-[12.5px] text-suave">kits inspeccionados</span></div>
        <div className="card p-3"><b className="block text-2xl font-extrabold text-verde">{pctBuenos}%</b><span className="text-[12.5px] text-suave">elementos en buen estado</span></div>
        <button className="card p-3 text-left hover:shadow-md" onClick={onHallazgos}><b className="block text-2xl font-extrabold text-alerta">{abiertos}</b><span className="text-[12.5px] text-suave">hallazgos abiertos{vencidos?` · ${vencidos} vencidos`:''}</span></button>
        <div className="card p-3"><b className="block text-2xl font-extrabold">{priorAlDia}</b><span className="text-[12.5px] text-suave">prioritarios al día de {prior.length}</span></div>
      </div>
      <div className="flex flex-wrap gap-2">
        <button className={`kit-chip !mb-0 ${!detalle?'s az':''}`} onClick={()=>setDetalle(false)}>Resumen</button>
        <button className={`kit-chip !mb-0 ${detalle?'s az':''}`} onClick={()=>setDetalle(true)}>Detalle por kit</button>
        <button className="btn-secondary ml-auto" onClick={excel}><Icono nombre="reporte" className="w-5 h-5"/>Excel consolidado del mes</button>
      </div>
      {!detalle?<div className="card p-4">
        <h3 className="font-bold mb-2">Elementos que más faltan o están malos</h3>
        {conteo.length?conteo.map(x=>(
          <div key={x.nombre} className="grid grid-cols-[minmax(0,12em)_minmax(0,1fr)_2.5em] gap-2 items-center text-sm my-1.5">
            <span className="truncate">{x.nombre}</span><div className="h-2.5 rounded bg-linea overflow-hidden"><i className="block h-full bg-alerta rounded" style={{width:`${x.n/mx*100}%`}}/></div><b className="text-right tabular-nums">{x.n}</b>
          </div>)):<p className="text-sm text-suave">Ningún elemento quedó en Adquirir o Cambiar este mes.</p>}
        <p className="text-xs text-tenue mt-2">Número de kits donde el elemento quedó en Adquirir o Cambiar este mes.</p>
      </div>:
      <div className="card overflow-x-auto">
        <table className="w-full text-sm"><thead><tr className="text-left text-suave text-[12.5px] border-b border-linea">
          <th className="p-2.5">Kit</th><th className="p-2.5">Lugar</th><th className="p-2.5">Inspecciones</th><th className="p-2.5">Última</th><th className="p-2.5">Hallazgos abiertos</th></tr></thead>
          <tbody>{porKit.map(({k,n,ultima,abiertos:a})=>(
            <tr key={k.id} className="border-b border-linea last:border-0">
              <td className="p-2.5 font-semibold whitespace-nowrap">{k.codigo}</td><td className="p-2.5">{k.lugar}</td>
              <td className="p-2.5 whitespace-nowrap"><span className={n>=k.frecuencia_mes?'text-verde font-semibold':'text-sol-osc'}>{n} de {k.frecuencia_mes}</span></td>
              <td className="p-2.5 whitespace-nowrap">{ultima?<button className="text-marca font-semibold" onClick={()=>onFormato(ultima)}>{fechaDMY(ultima.fecha)}</button>:'—'}</td>
              <td className="p-2.5">{a?<span className="text-alerta font-semibold">{a}</span>:'0'}</td>
            </tr>))}</tbody>
        </table>
        {!porKit.length&&<p className="p-4 text-sm text-suave">No hay kits activos.</p>}
      </div>}
    </div>
  );
}

// ── 6. Matriz de hallazgos ─────────────────────────────────────────────
function MatrizHallazgos({user,hallazgos,showToast,onVolver,onCambio}:{user:Profile;hallazgos:HallazgoRow[];showToast:Toast;onVolver:()=>void;onCambio:()=>void}){
  const[filtro,setFiltro]=useState<'abiertos'|'vencidos'|'cerrados'|'todos'>('abiertos');
  const[sel,setSel]=useState<HallazgoRow|null>(null);
  const abiertos=hallazgos.filter(h=>h.estado!=='cerrado').length, vencidos=hallazgos.filter(h=>estadoHallazgo(h)==='Vencido').length;
  const lista=hallazgos.filter(h=>{ const e=estadoHallazgo(h); return filtro==='todos'||(filtro==='abiertos'?e!=='Cerrado':filtro==='vencidos'?e==='Vencido':e==='Cerrado'); })
    .sort((a,b)=>(a.estado==='cerrado'?1:0)-(b.estado==='cerrado'?1:0)||(a.fecha_compromiso||'').localeCompare(b.fecha_compromiso||''));
  const COLOR={Abierto:'#e0a800',Vencido:'#d7263d',Cerrado:'#1d7a46'};
  const TONO_E={Abierto:'sol',Vencido:'rojo',Cerrado:'verde'} as const;
  async function excel(){
    const wb=new ExcelJS.Workbook(); const ws=wb.addWorksheet('Matriz de hallazgos');
    const t=ws.addRow(['Fecha','Origen','Punto','Hallazgo','Responsable','Fecha de cierre','Estado','Cerrado el','Observación de cierre']);
    t.eachCell(c=>{c.font={bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF002060'}};});
    lista.forEach(h=>ws.addRow([fechaDMY(h.fecha),'Kit Ambiental',h.punto,h.descripcion,h.responsable||'',fechaDMY(h.fecha_compromiso||''),estadoHallazgo(h),fechaDMY(h.cierre_fecha||''),h.cierre_obs||'']));
    ws.columns.forEach((c,i)=>{c.width=[11,14,28,44,20,14,11,12,36][i];}); ws.autoFilter={from:'A1',to:'I1'};
    await descargarExcel(wb,`Matriz de hallazgos ${hoyISO()}.xlsx`);
  }
  return(
    <div className="space-y-4">
      <Encabezado titulo="Matriz de hallazgos" sub="Ambiental · todos los formatos de inspección" onVolver={onVolver} textoVolver="Kits ambientales"/>
      <div className="rounded-xl bg-alerta-claro border border-[#f4c7cf] px-4 py-2.5 text-[14px] font-bold text-alerta">{abiertos} abiertos · {vencidos} vencidos</div>
      <div className="flex flex-wrap gap-2 items-center">
        {(['abiertos','vencidos','cerrados','todos'] as const).map(x=><button key={x} className={`kit-chip !mb-0 ${filtro===x?'s az':''}`} onClick={()=>setFiltro(x)}>{x[0].toUpperCase()+x.slice(1)}</button>)}
        <button className="btn-secondary ml-auto" onClick={excel}><Icono nombre="reporte" className="w-5 h-5"/>Excel</button>
      </div>
      <div className="md:hidden space-y-2">{lista.map(h=>{ const e=estadoHallazgo(h); return(
        <button key={h.id} onClick={()=>setSel(h)} className="w-full text-left bg-white border border-linea rounded-xl px-3 py-2 border-l-4" style={{borderLeftColor:COLOR[e]}}>
          <b className="block text-[13.5px]">{h.punto.split(' · ')[0]} · {h.descripcion}</b>
          <span className="text-[12px] text-suave">Kit Ambiental · {e==='Cerrado'?`Cerrado ${fechaDMY(h.cierre_fecha||'')}${h.cierre_obs?'':''}`:`${e==='Vencido'?'vencido':'vence'} ${fechaDMY(h.fecha_compromiso||'')}`}{h.responsable?` · ${h.responsable}`:''}</span>
        </button>); })}</div>
      <div className="hidden md:block card overflow-x-auto">
        <table className="w-full text-sm"><thead><tr className="text-left text-suave text-[12.5px] border-b border-linea">
          {['Fecha','Origen','Punto','Hallazgo','Responsable','Cierre','Estado'].map(t=><th key={t} className="p-2.5 whitespace-nowrap">{t}</th>)}</tr></thead>
          <tbody>{lista.map(h=>{ const e=estadoHallazgo(h); return(
            <tr key={h.id} className="border-b border-linea last:border-0 hover:bg-fondo cursor-pointer" onClick={()=>setSel(h)}>
              <td className="p-2.5 whitespace-nowrap">{fechaDMY(h.fecha)}</td><td className="p-2.5">Kit Ambiental</td><td className="p-2.5">{h.punto}</td>
              <td className="p-2.5">{h.descripcion}</td><td className="p-2.5">{h.responsable||<span className="text-tenue">Sin asignar</span>}</td>
              <td className="p-2.5 whitespace-nowrap">{fechaDMY((e==='Cerrado'?h.cierre_fecha:h.fecha_compromiso)||'')}</td><td className="p-2.5"><Badge tono={TONO_E[e]}>{e}</Badge></td>
            </tr>); })}</tbody></table>
      </div>
      {!lista.length&&<div className="card p-5 text-center text-suave text-sm">No hay hallazgos {filtro==='todos'?'':filtro}.</div>}
      {sel&&<DetalleHallazgo h={sel} user={user} showToast={showToast} onCerrar={()=>setSel(null)} onGuardado={()=>{setSel(null);onCambio();}}/>}
    </div>
  );
}

function DetalleHallazgo({h,user,showToast,onCerrar,onGuardado}:{h:HallazgoRow;user:Profile;showToast:Toast;onCerrar:()=>void;onGuardado:()=>void}){
  const[resp,setResp]=useState(h.responsable||''); const[fc,setFc]=useState(h.fecha_compromiso||'');
  const[cerrar,setCerrar]=useState(false); const[obs,setObs]=useState(''); const[foto,setFoto]=useState<string|null>(null); const[fCierre,setFCierre]=useState(hoyISO());
  const[evid,setEvid]=useState<string|null>(null); const[g,setG]=useState(false);
  const edita=puedeInspeccionar(user); const e=estadoHallazgo(h);
  useEffect(()=>{ if(h.estado!=='cerrado') return; supabase.from('hallazgos').select('cierre_evidencia').eq('id',h.id).maybeSingle().then(({data})=>setEvid((data as {cierre_evidencia:string|null}|null)?.cierre_evidencia||null)); },[h.id,h.estado]);
  async function guardar(campos:Partial<HallazgoRow>){
    setG(true); const{error}=await supabase.from('hallazgos').update(campos).eq('id',h.id); setG(false);
    if(error){ showToast('err',`No se guardó: ${error.message}`); return; }
    showToast('ok','Hallazgo actualizado'); onGuardado();
  }
  return(
    <Modal titulo="Hallazgo" onCerrar={onCerrar}>
      <div className="space-y-3 text-sm">
        <div><b className="text-[15px]">{h.descripcion}</b><p className="text-suave">{h.punto} · {fechaDMY(h.fecha)} · Kit Ambiental</p><div className="mt-1"><Badge tono={e==='Cerrado'?'verde':e==='Vencido'?'rojo':'sol'}>{e}</Badge></div></div>
        {h.estado==='cerrado'?<div className="rounded-xl bg-verde-claro p-3"><b>Cerrado el {fechaDMY(h.cierre_fecha||'')}</b>{h.cierre_obs&&<p>{h.cierre_obs}</p>}
          {evid&&<img src={evid} alt="Evidencia de cierre" className="mt-2 rounded-lg max-h-64"/>}
          {edita&&<button className="text-marca font-semibold mt-2" disabled={g} onClick={()=>guardar({estado:'abierto',cierre_fecha:null,cierre_obs:null,cierre_evidencia:null})}>Reabrir</button>}</div>
        :<>
          <div className="grid grid-cols-2 gap-2">
            <div><label className="label" htmlFor="h-r">Responsable</label><input id="h-r" className="input" disabled={!edita} value={resp} onChange={x=>setResp(x.target.value)} placeholder="Ej.: Almacén"/></div>
            <div><label className="label" htmlFor="h-f">Fecha de cierre</label><input id="h-f" type="date" className="input" disabled={!edita} value={fc} onChange={x=>setFc(x.target.value)}/></div>
          </div>
          {edita&&<button className="btn-secondary w-full" disabled={g} onClick={()=>guardar({responsable:resp.trim()||null,fecha_compromiso:fc||null})}>Guardar responsable y fecha</button>}
          {edita&&!cerrar&&<button className="btn-primary w-full" onClick={()=>setCerrar(true)}>Cerrar hallazgo con evidencia</button>}
          {cerrar&&<div className="rounded-xl border border-linea p-3 space-y-2">
            <div><label className="label" htmlFor="h-foto">Foto de cierre</label><input id="h-foto" type="file" accept="image/*" capture="environment" className="input"
              onChange={async x=>{ const f=x.target.files?.[0]; if(!f) return; try{ setFoto(await comprimirFoto(f)); }catch(err){ showToast('err',(err as Error).message); } }}/></div>
            {foto&&<img src={foto} alt="Foto de cierre" className="rounded-lg max-h-48"/>}
            <div><label className="label" htmlFor="h-o">Qué se hizo</label><textarea id="h-o" className="input !min-h-[64px]" value={obs} onChange={x=>setObs(x.target.value)} placeholder="Ej.: se repusieron las bolsas rojas"/></div>
            <div><label className="label" htmlFor="h-fc">Fecha</label><input id="h-fc" type="date" className="input" value={fCierre} max={hoyISO()} onChange={x=>setFCierre(x.target.value)}/></div>
            <button className="btn-success w-full !min-h-[48px]" disabled={g||!foto||!obs.trim()} onClick={()=>guardar({estado:'cerrado',cierre_fecha:fCierre,cierre_obs:obs.trim(),cierre_evidencia:foto,responsable:resp.trim()||null,fecha_compromiso:fc||null})}>{g?'Guardando…':'Cerrar hallazgo'}</button>
            {(!foto||!obs.trim())&&<p className="text-xs text-tenue">Para cerrar se necesita la foto y qué se hizo.</p>}
          </div>}
        </>}
      </div>
    </Modal>
  );
}
