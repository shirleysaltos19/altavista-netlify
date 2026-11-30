// Prueba la API con un almacén en memoria: carga, reintento idempotente, entrega inválida y reversión.
import { readFileSync } from 'fs';
import { crearManejador } from '../netlify/functions/datos.mjs';
const lotes = JSON.parse(readFileSync(process.env.ENTRADA || 'entrada.json', 'utf8'));
const mem = new Map();
const store = { get: async (k) => (mem.has(k) ? JSON.parse(mem.get(k)) : null), setJSON: async (k, v) => mem.set(k, JSON.stringify(v)) };
const h = crearManejador({ store, adminToken: 'secreto', ahora: () => '2026-11-30 08:55' });
const post = (body, tok = 'secreto') => h(new Request('http://x/api/datos', { method: 'POST',
  headers: { 'content-type': 'application/json', authorization: `Bearer ${tok}` }, body: JSON.stringify(body) }));
const get = () => h(new Request('http://x/api/datos'));
let fallos = 0; const ok = (c, m) => { console.log((c ? 'OK  ' : 'FALLA ') + m); if (!c) fallos++; };

ok((await get()).status === 404, 'sin datos publicados: 404');
ok((await post({ accion: 'cargar', lotes: lotes }, 'malo')).status === 401, 'token incorrecto: 401');
let r = await post({ accion: 'cargar', lotes: [lotes[0]] });
ok(r.status === 200, 'carga L001');
r = await post({ accion: 'cargar', lotes: [lotes[1]] });
let b = await r.json();
ok(b.control.total_venta_lineas === 159100.19 && b.control.total_comision === 2399.35, `carga L002: venta ${b.control.total_venta_lineas}, comisión ${b.control.total_comision}`);
const antes = await (await get()).json();
r = await post({ accion: 'cargar', lotes: lotes });  // reenvío de ambas entregas
b = await r.json();
const despues = await (await get()).json();
ok(JSON.stringify(antes.grupos) === JSON.stringify(despues.grupos) && antes.control.total_venta_lineas === despues.control.total_venta_lineas, 'recargar las mismas entregas no cambia resultados');
const malo = { nombre: 'mala.xlsx', hash: 'x1', hojas: { Ventas: { hdr: ['ID LINEA'], filas: [] }, Metas: { hdr: ['ID EJECUTIVO', 'ID MARCA', '2026-10'], filas: [] } } };
r = await post({ accion: 'cargar', lotes: [malo] });
ok(r.status === 422, 'entrega sin columnas: 422, no se carga nada');
ok(JSON.stringify((await (await get()).json()).grupos) === JSON.stringify(despues.grupos), 'tras entrega rechazada se conserva lo publicado');
r = await post({ accion: 'revertir' });
ok(r.status === 200, 'revertir publicación');
ok(fallos === 0, fallos ? `${fallos} fallas` : 'todas las pruebas de API pasaron');
process.exit(fallos ? 1 : 0);
