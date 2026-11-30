// API del informe Altavista en Netlify.
//  GET  /api/datos  -> datos publicados (lectura pública del enlace; sin archivos de origen).
//  POST /api/datos  -> solo administradores (Authorization: Bearer <ADMIN_TOKEN>):
//       { accion: "cargar", lotes: [{nombre, hash, hojas}] }  -> agrega entregas y recalcula
//       { accion: "revertir" }                                  -> vuelve a la publicación anterior
// Las entregas originales (filas crudas) se guardan en Netlify Blobs, nunca en GET ni en Git.
import { procesarLotes } from './lib/motor.mjs';

const K_RAW = 'entregas_crudas', K_PUB = 'publicado', K_HIST = 'historial';
const HIST_MAX = 5;
const json = (obj, status = 200) => new Response(JSON.stringify(obj), {
  status, headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' } });
export const ahoraEcuador = () => new Date().toLocaleString('sv-SE', { timeZone: 'America/Guayaquil' }).slice(0, 16);

export function crearManejador({ store, adminToken, ahora = ahoraEcuador }) {
  return async function handler(req) {
    if (req.method === 'GET') {
      const pub = await store.get(K_PUB, { type: 'json' });
      return pub ? json(pub) : json({ error: 'Aún no hay datos publicados.' }, 404);
    }
    if (req.method !== 'POST') return json({ error: 'Método no permitido.' }, 405);
    if (!adminToken || req.headers.get('authorization') !== `Bearer ${adminToken}`) return json({ error: 'No autorizado.' }, 401);

    let body;
    try { body = await req.json(); } catch { return json({ error: 'Cuerpo no válido.' }, 400); }
    const raw = (await store.get(K_RAW, { type: 'json' })) || [];
    const hist = (await store.get(K_HIST, { type: 'json' })) || [];

    if (body.accion === 'revertir') {
      const previa = hist.pop();
      if (!previa) return json({ error: 'No hay publicación anterior.' }, 409);
      await store.setJSON(K_RAW, previa.raw);
      await store.setJSON(K_PUB, previa.publicado);
      await store.setJSON(K_HIST, hist);
      return json({ ok: true, mensaje: `Restaurada la publicación del ${previa.fecha}.` });
    }

    if (body.accion !== 'cargar' || !Array.isArray(body.lotes) || !body.lotes.length)
      return json({ error: 'Acción no válida.' }, 400);
    for (const l of body.lotes) {
      if (!l || typeof l.nombre !== 'string' || typeof l.hash !== 'string' || !l.hojas || typeof l.hojas !== 'object')
        return json({ error: 'Entrega mal formada.' }, 400);
    }

    const nuevos = body.lotes.filter(l => !raw.some(r => r.hash === l.hash));
    // Las entregas se procesan en orden de ID LOTE (L001 antes que L002), no en el orden en que se suben.
    const loteDe = l => String(l.hojas?.Ventas?.filas?.[0]?.['ID LOTE'] ?? '');
    const candidatas = [...raw, ...nuevos].sort((a, b) => loteDe(a).localeCompare(loteDe(b)));
    const resultado = procesarLotes(candidatas, ahora());

    // Si una entrega nueva no tiene las hojas o columnas requeridas, no se carga nada y se conserva lo publicado.
    const nombresNuevos = new Set(nuevos.map(l => l.nombre));
    const errores = resultado.errores_archivo.filter(e => nombresNuevos.has(e.archivo));
    if (errores.length) return json({ ok: false, error: 'Entrega rechazada: no se cargó nada.', detalle: errores }, 422);

    const previo = await store.get(K_PUB, { type: 'json' });
    if (previo) {
      hist.push({ fecha: previo.ultima_actualizacion_ok_ecuador, raw, publicado: previo });
      await store.setJSON(K_HIST, hist.slice(-HIST_MAX));
    }
    await store.setJSON(K_RAW, candidatas);
    await store.setJSON(K_PUB, resultado);
    return json({ ok: true, control: resultado.control, lotes: resultado.lotes,
      novedades: resultado.novedades.length, ultima_actualizacion_ok_ecuador: resultado.ultima_actualizacion_ok_ecuador,
      nuevas_entregas: nuevos.map(l => l.nombre) });
  };
}

// Entrada de Netlify (los blobs se importan aquí para que las pruebas no los necesiten)
export default async (req) => {
  const { getStore } = await import('@netlify/blobs');
  return crearManejador({ store: getStore('altavista'), adminToken: process.env.ADMIN_TOKEN })(req);
};
export const config = { path: '/api/datos' };
