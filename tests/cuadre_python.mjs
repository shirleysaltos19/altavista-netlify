import { readFileSync } from 'fs';
import { procesarLotes } from '../netlify/functions/lib/motor.mjs';
const lotes = JSON.parse(readFileSync(process.env.ENTRADA || 'entrada.json', 'utf8'));
const ref = JSON.parse(readFileSync(process.env.REFERENCIA || 'dataset.json', 'utf8'));
const js = procesarLotes(lotes, 'test');
const fail = [];
const eq = (a, b, msg) => { if (JSON.stringify(a) !== JSON.stringify(b)) fail.push(msg); };
eq(js.control.lineas_vigentes, ref.control.lineas_vigentes, 'lineas');
eq(js.control.total_venta_lineas, ref.control.total_venta_lineas, 'venta lineas');
eq(js.control.total_venta_grupos, ref.control.total_venta_grupos, 'venta grupos');
eq(js.control.total_meta_en_grupos, ref.control.total_meta_en_grupos, 'meta grupos');
eq(js.control.total_comision, ref.control.total_comision, 'comision total');
eq(js.fecha_corte, ref.fecha_corte, 'fecha corte');
const cnt = a => a.reduce((m, n) => (m[n.tipo] = (m[n.tipo] || 0) + 1, m), {});
eq(cnt(js.novedades), cnt(ref.novedades), 'novedades por tipo');
eq(js.novedades.map(n => `${n.lote}|${n.fila}|${n.id_linea}|${n.tipo}`), ref.novedades.map(n => `${n.lote}|${n.fila}|${n.id_linea}|${n.tipo}`), 'novedades filas');
const gk = g => `${g.mes}|${g.ejecutivo}|${g.marca_id}`;
const gm = new Map(ref.grupos.map(g => [gk(g), g]));
let dif = 0;
for (const g of js.grupos) {
  const r = gm.get(gk(g));
  if (!r) { fail.push('grupo extra ' + gk(g)); continue; }
  for (const k of ['meta', 'venta', 'brecha', 'tasa', 'comision', 'estado', 'alcanza_meta']) {
    const a = g[k], b = r[k];
    const same = (typeof a === 'number' && typeof b === 'number') ? Math.abs(a - b) < 1e-6 : a === b;
    if (!same) { dif++; if (dif < 6) fail.push(`${gk(g)} ${k}: js=${a} py=${b}`); }
  }
}
if (js.grupos.length !== ref.grupos.length) fail.push(`nº grupos js=${js.grupos.length} py=${ref.grupos.length}`);
console.log('grupos js', js.grupos.length, 'py', ref.grupos.length, '| lineas', js.lineas.length, '| novedades', js.novedades.length);
console.log('control js', JSON.stringify(js.control));
console.log(fail.length ? 'DIFERENCIAS:\n' + fail.join('\n') : 'CUADRE OK: JS = Python');
