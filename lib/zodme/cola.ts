// Registro ZODME sin señal: los movimientos nuevos se guardan en el teléfono y se envían al volver la conexión.
// El id lo genera el teléfono, así que un reenvío nunca duplica (si ya existe, se da por enviado).
import { supabase } from '@/lib/supabase';
import type { MaterialZodme, MovZodme, VehiculoZodme } from './formato';

const CLAVE_COLA='pds360:zodme:cola';
const CLAVE_RECIENTES='pds360:zodme:recientes';
const CLAVE_MATERIALES='pds360:zodme:materiales';
const CLAVE_VEHICULOS='pds360:zodme:vehiculos';

function leer<T>(k:string, def:T):T{ try{ const v=localStorage.getItem(k); return v?JSON.parse(v) as T:def; }catch{ return def; } }
function escribir(k:string, v:unknown){
  try{ localStorage.setItem(k, JSON.stringify(v)); }
  catch{ throw new Error('El teléfono no tiene espacio para guardar el registro. Libera espacio e intenta de nuevo.'); }
}

export function leerCola():MovZodme[]{ return leer<MovZodme[]>(CLAVE_COLA, []); }
export function encolar(m:MovZodme){ escribir(CLAVE_COLA, [...leerCola().filter(x=>x.id!==m.id), m]); }
export function quitarDeCola(id:string){ escribir(CLAVE_COLA, leerCola().filter(x=>x.id!==id)); }

export function esErrorDeRed(e:unknown){
  const m=String((e as {message?:string})?.message||e||'');
  return /Failed to fetch|NetworkError|Load failed|network|ERR_INTERNET_DISCONNECTED|fetch failed/i.test(m)||(typeof navigator!=='undefined'&&!navigator.onLine);
}

/** Envía los pendientes uno a uno. Se detiene si no hay señal. */
export async function enviarCola():Promise<{enviados:number;pendientes:number;error?:string}>{
  let enviados=0; let error:string|undefined;
  for(const m of leerCola()){
    const{error:e}=await supabase.from('zodme_movimientos').insert(fila(m));
    if(!e||e.code==='23505'){ quitarDeCola(m.id); enviados++; continue; }
    if(esErrorDeRed(e)) break;
    error=e.message; break;
  }
  return {enviados,pendientes:leerCola().length,error};
}

/** Solo las columnas de la tabla (sin campos calculados). */
export function fila(m:MovZodme){
  return {id:m.id,fecha:m.fecha,movimiento:m.movimiento,hora:m.hora,placa:m.placa,conductor:m.conductor,origen:m.origen,destino:m.destino,
    tipo_material:m.tipo_material,volumen_m3:m.volumen_m3,celda:m.celda,responsable:m.responsable,observaciones:m.observaciones};
}

/** Copia de los últimos registros: sirve para sugerir placas y conductores, y para ver el día sin señal. */
export function guardarRecientes(movs:MovZodme[]){ try{ escribir(CLAVE_RECIENTES, movs.slice(0,600)); }catch{} }
export function leerRecientes():MovZodme[]{ return leer<MovZodme[]>(CLAVE_RECIENTES, []); }

/** Catálogo de materiales guardado en el teléfono, para usarlo sin señal. */
export function guardarMateriales(l:MaterialZodme[]){ try{ escribir(CLAVE_MATERIALES, l); }catch{} }
export function leerMateriales():MaterialZodme[]{ return leer<MaterialZodme[]>(CLAVE_MATERIALES, []); }
/** Listado de vehículos guardado en el teléfono, para elegir placa sin señal. */
export function guardarVehiculos(l:VehiculoZodme[]){ try{ escribir(CLAVE_VEHICULOS, l); }catch{} }
export function leerVehiculos():VehiculoZodme[]{ return leer<VehiculoZodme[]>(CLAVE_VEHICULOS, []); }
export function limpiarCopiasZodme(){ try{ for(const k of [CLAVE_RECIENTES,CLAVE_MATERIALES,CLAVE_VEHICULOS]) localStorage.removeItem(k); }catch{} }
