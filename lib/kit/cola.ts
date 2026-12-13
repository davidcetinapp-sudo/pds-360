// Trabajo sin señal del módulo Inspección Kit Ambiental.
//
// · Cola: cada inspección terminada se guarda primero en el teléfono y se envía a la base cuando hay
//   señal. El id lo genera el teléfono, así que un reenvío nunca duplica (la función de la base lo ignora).
// · Copia local: la lista de kits y las inspecciones del mes quedan guardadas para poder abrir el
//   módulo y escoger el kit sin señal.
import { supabase } from '@/lib/supabase';
import type { Inspeccion, Kit } from './formato';

const CLAVE_COLA = 'pds360:kit:cola';
const CLAVE_KITS = 'pds360:kit:kits';
const CLAVE_INSPS = 'pds360:kit:insps';
const CLAVE_BORRADOR = 'pds360:kit:borrador:';

function leer<T>(clave:string, def:T):T{
  try{ const s=localStorage.getItem(clave); return s?JSON.parse(s) as T:def; }catch{ return def; }
}
function escribir(clave:string, v:unknown){
  try{ localStorage.setItem(clave, JSON.stringify(v)); }
  catch{ throw new Error('El teléfono no tiene espacio para guardar la inspección. Libera espacio e intenta de nuevo.'); }
}

export function leerCola():Inspeccion[]{ return leer<Inspeccion[]>(CLAVE_COLA, []); }
export function encolar(insp:Inspeccion){
  const cola=leerCola().filter(i=>i.id!==insp.id);
  cola.push(insp);
  escribir(CLAVE_COLA, cola);
}
/** Pendientes que puede enviar este usuario. */
export function pendientesDe(uid?:string|null){ return leerCola().filter(i=>!uid||!i.usuario_id||i.usuario_id===uid).length; }
export function enCola(id:string){ return leerCola().some(i=>i.id===id); }
export function quitarDeCola(id:string){ escribir(CLAVE_COLA, leerCola().filter(i=>i.id!==id)); }

export function esErrorDeRed(e:unknown){
  const m=String((e as {message?:string})?.message||e||'');
  return /Failed to fetch|NetworkError|Load failed|network|fetch failed|timeout/i.test(m) || (typeof navigator!=='undefined'&&!navigator.onLine);
}

let enviando:Promise<{enviadas:number;pendientes:number;error?:string}>|null=null;
/** Envía las inspecciones guardadas en el teléfono. Si no hay señal, quedan para el siguiente intento. */
export function enviarCola(){
  if(enviando) return enviando;
  enviando=(async()=>{
    const{data:{session}}=await supabase.auth.getSession();
    const uid=session?.user?.id;
    if(!uid) return {enviadas:0,pendientes:leerCola().length};
    let enviadas=0; let error:string|undefined;
    for(const insp of leerCola()){
      if(insp.usuario_id&&insp.usuario_id!==uid) continue;   // de otro usuario: espera a que vuelva a entrar
      const{error:e}=await supabase.rpc('guardar_inspeccion_kit',{p:insp});
      if(e){
        if(esErrorDeRed(e)) break;          // sin señal: se intenta más tarde
        error=e.message; break;             // otro problema (permiso, dato): se avisa y no se borra
      }
      escribir(CLAVE_COLA, leerCola().filter(i=>i.id!==insp.id));
      enviadas++;
    }
    return {enviadas, pendientes:pendientesDe(uid), error};
  })().catch(e=>({enviadas:0,pendientes:leerCola().length,error:esErrorDeRed(e)?undefined:String((e as Error)?.message||e)}))
     .finally(()=>{ enviando=null; });
  return enviando;
}

export function guardarCopiaKits(kits:Kit[]){ try{ escribir(CLAVE_KITS, kits); }catch{} }
export function leerCopiaKits():Kit[]{ return leer<Kit[]>(CLAVE_KITS, []); }
export function guardarCopiaInsps(mes:string, insps:Inspeccion[]){ try{ escribir(CLAVE_INSPS, {mes, insps}); }catch{} }
export function leerCopiaInsps(mes:string):Inspeccion[]{ const c=leer<{mes:string;insps:Inspeccion[]}|null>(CLAVE_INSPS, null); return c&&c.mes===mes?c.insps:[]; }

export function guardarBorrador(kitId:string, v:unknown){ try{ escribir(CLAVE_BORRADOR+kitId, v); }catch{} }
export function leerBorrador<T>(kitId:string):T|null{ return leer<T|null>(CLAVE_BORRADOR+kitId, null); }
export function borrarBorrador(kitId:string){ try{ localStorage.removeItem(CLAVE_BORRADOR+kitId); }catch{} }

/** Al cerrar sesión: se borran las copias, pero NO la cola (son inspecciones aún sin enviar). */
export function limpiarCopias(){
  try{
    localStorage.removeItem(CLAVE_KITS); localStorage.removeItem(CLAVE_INSPS);
    Object.keys(localStorage).filter(k=>k.startsWith(CLAVE_BORRADOR)).forEach(k=>localStorage.removeItem(k));
  }catch{}
}
