// Motor de reglas Altavista en JavaScript (port exacto de motor_altavista.py).
// Aritmética entera: importes en centavos, precios en diezmilésimas, tasas en millonésimas.
export const VENTAS_COLS = ['ID LINEA','ID FACTURA','NUMERO LINEA','FECHA','ID EJECUTIVO','ID CLIENTE','ID PRODUCTO',
  'TIPO MOVIMIENTO','CANTIDAD','PRECIO UNITARIO','DESCUENTO','VERSION','FECHA MODIFICACION','ID LOTE'];
const CONTENIDO = VENTAS_COLS.filter(c => c !== 'ID LOTE');
const MES_RE = /^\d{4}-\d{2}$/;

const vacio = v => v === null || v === undefined || (typeof v === 'string' && v.trim() === '');

// Serial de Excel -> 'AAAA-MM-DD' (solo enteros en rango razonable; texto no es fecha).
export function fechaISO(v) {
  if (typeof v !== 'number' || !Number.isInteger(v) || v < 36526 || v > 73051) return null;
  const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
  return d.toISOString().slice(0, 10);
}
const mesDe = iso => iso.slice(0, 7);

// Redondeo half-up de centavos: base4 en diezmilésimas (>=0) -> centavos enteros
const aCentavos = base4 => Math.floor((base4 + 50) / 100);

function importeCentavos(r) {
  const prec4 = Math.round(r['PRECIO UNITARIO'] * 10000);
  const desc4 = Math.round(r['DESCUENTO'] * 10000);
  const c = aCentavos(r['CANTIDAD'] * prec4 - desc4);
  return r['TIPO MOVIMIENTO'] === 'DEVOLUCION' ? -c : c;
}

function validar(r, e) {
  for (const c of VENTAS_COLS) if (vacio(r[c])) return `Campo vacío: ${c}`;
  const iso = fechaISO(r['FECHA']);
  if (!iso) return `Fecha inexistente o inválida ('${r['FECHA']}')`;
  if (!e.ejecutivos[r['ID EJECUTIVO']]) return `Código no existe en Ejecutivos: ${r['ID EJECUTIVO']}`;
  if (!e.clientes[r['ID CLIENTE']]) return `Código no existe en Clientes: ${r['ID CLIENTE']}`;
  if (!e.productos[r['ID PRODUCTO']]) return `Código no existe en Productos: ${r['ID PRODUCTO']}`;
  if (!['VENTA', 'DEVOLUCION'].includes(r['TIPO MOVIMIENTO'])) return `Tipo de movimiento no válido: ${r['TIPO MOVIMIENTO']}`;
  const c = r['CANTIDAD'];
  if (!(typeof c === 'number' && Number.isInteger(c) && c > 0)) return `Cantidad no es entero positivo: ${c}`;
  const p = r['PRECIO UNITARIO'];
  if (!(typeof p === 'number' && p > 0)) return `Precio no positivo: ${p}`;
  const d = r['DESCUENTO'];
  if (typeof d !== 'number' || d < 0) return `Descuento negativo o inválido: ${d}`;
  if (Math.round(d * 10000) > Math.round(c * p * 10000)) return `Descuento (${d}) mayor que cantidad × precio`;
  const v = r['VERSION'];
  if (!(typeof v === 'number' && Number.isInteger(v) && v >= 1)) return `Versión no válida: ${v}`;
  return null;
}

// Estado persistente: se reconstruye completo desde todas las entregas, en orden.
export function procesarLotes(lotes, ahoraEcuador) {
  const e = { clientes: {}, ejecutivos: {}, productos: {}, metas: new Map(), metasMarca: {}, tramos: [],
              ventas: new Map(), novedades: [], lotes: [], errores: [], hashes: new Set() };
  for (const lote of lotes) procesarEntrega(e, lote);
  return calcular(e, ahoraEcuador);
}

function nov(e, lote, archivo, hoja, fila, id, tipo, motivo) {
  e.novedades.push({ lote, archivo, hoja, fila, id_linea: id || '', tipo, motivo });
}

function procesarEntrega(e, { nombre, hash, hojas }) {
  const ventas = hojas.Ventas, metas = hojas.Metas;
  if (hash && e.hashes.has(hash)) {
    e.lotes.push({ lote: '', archivo: nombre, estado: 'Entrega ya cargada antes (mismo archivo): sin efecto' });
    return;
  }
  if (hash) e.hashes.add(hash);
  if (!ventas || !metas) { e.errores.push({ archivo: nombre, error: 'Falta la hoja Ventas o Metas; no se carga ninguna fila.' }); return; }
  const faltan = VENTAS_COLS.filter(c => !ventas.hdr.includes(c));
  if (faltan.length) { e.errores.push({ archivo: nombre, error: `Faltan columnas en Ventas: ${faltan.join(', ')}; no se carga ninguna fila.` }); return; }
  const meses = metas.hdr.filter(h => MES_RE.test(h || ''));
  if (!metas.hdr.includes('ID EJECUTIVO') || !metas.hdr.includes('ID MARCA') || !meses.length) {
    e.errores.push({ archivo: nombre, error: 'Metas sin ID EJECUTIVO / ID MARCA o sin meses AAAA-MM; no se carga.' }); return;
  }
  const lote = (ventas.filas[0] && ventas.filas[0]['ID LOTE']) || 'LOTE';
  const filaArchivo = 2;

  // 1) Catálogos (si vienen)
  const cat = (hoja, clave, campos, destino) => {
    if (!hojas[hoja]) return;
    for (const r of hojas[hoja].filas) destino[r[clave]] = Object.fromEntries(campos.map(c => [c, r[c] ?? null]));
  };
  cat('Clientes', 'ID CLIENTE', ['CLIENTE', 'ID REGION', 'REGION', 'SEGMENTO', 'ESTADO'], e.clientes);
  cat('Ejecutivos', 'ID EJECUTIVO', ['EJECUTIVO', 'ID REGION', 'REGION', 'ESTADO'], e.ejecutivos);
  cat('Productos', 'ID PRODUCTO', ['PRODUCTO', 'ID MARCA', 'MARCA', 'ID CATEGORIA', 'CATEGORIA', 'ESTADO'], e.productos);
  if (hojas.Tramos_Comision && hojas.Tramos_Comision.filas.length) {
    e.tramos = hojas.Tramos_Comision.filas.map(r => ({
      desde: fechaISO(r['VIGENCIA DESDE']), hasta: fechaISO(r['VIGENCIA HASTA']),
      cdesde: Math.round(r['CUMPLIMIENTO DESDE'] * 1000),
      chasta: r['CUMPLIMIENTO HASTA'] == null ? null : Math.round(r['CUMPLIMIENTO HASTA'] * 1000),
      tasa6: Math.round(r['TASA COMISION'] * 1000000) }));
  }

  // 2) Metas: ancho -> (mes, ejecutivo, marca). Vacío = sin meta. Valores en centavos.
  metas.filas.forEach((r, i) => {
    for (const mes of meses) {
      const je = r['ID EJECUTIVO'], mk = r['ID MARCA'];
      if (vacio(je) || vacio(mk)) { nov(e, lote, nombre, 'Metas', i + 2, '', 'RECHAZO', 'Fila de meta sin ID EJECUTIVO o ID MARCA'); continue; }
      const v = r[mes];
      if (vacio(v)) { e.metas.set(`${mes}|${je}|${mk}`, null); continue; }
      if (!(typeof v === 'number' && v >= 0)) { nov(e, lote, nombre, 'Metas', i + 2, '', 'RECHAZO', `Meta no numérica o negativa en ${mes}: ${v}`); continue; }
      e.metas.set(`${mes}|${je}|${mk}`, Math.round(v * 100));
      e.metasMarca[`${je}|${mk}`] = r['MARCA'];
    }
  });

  // 3) Ventas: versiones, repeticiones, conflictos, rechazos
  const cuenta = { ok: 0, rep: 0, conf: 0, corr: 0, rech: 0, vant: 0 };
  ventas.filas.forEach((r, i) => {
    const fila = i + 2, id = r['ID LINEA'];
    const motivo = validar(r, e);
    if (motivo) { nov(e, lote, nombre, 'Ventas', fila, id, 'RECHAZO', motivo); cuenta.rech++; return; }
    const contenido = JSON.stringify(CONTENIDO.map(c => r[c]));
    const ver = r['VERSION'];
    const act = e.ventas.get(id);
    if (!act) { e.ventas.set(id, { version: ver, contenido, fila, lote, r }); cuenta.ok++; }
    else if (ver > act.version) {
      nov(e, lote, nombre, 'Ventas', fila, id, 'CORRECCION', `Versión ${act.version} (${act.lote}) reemplazada por versión ${ver}`);
      e.ventas.set(id, { version: ver, contenido, fila, lote, r }); cuenta.corr++;
    } else if (ver < act.version) {
      nov(e, lote, nombre, 'Ventas', fila, id, 'VERSION_ANTERIOR', `Versión ${ver} es anterior a la cargada (${act.version}); no se aplica`); cuenta.vant++;
    } else if (contenido === act.contenido) {
      nov(e, lote, nombre, 'Ventas', fila, id, 'REPETICION', `Misma versión ${ver} y mismo contenido ya cargados en ${act.lote} (fila ${act.fila}); sin efecto`); cuenta.rep++;
    } else {
      nov(e, lote, nombre, 'Ventas', fila, id, 'CONFLICTO', `Misma versión ${ver} con contenido distinto; se conserva lo cargado en ${act.lote} (fila ${act.fila})`); cuenta.conf++;
    }
  });
  e.lotes.push({ lote, archivo: nombre, filas_ventas_leidas: ventas.filas.length, aceptadas_nuevas: cuenta.ok,
    correcciones: cuenta.corr, repeticiones: cuenta.rep, conflictos: cuenta.conf, versiones_anteriores: cuenta.vant, rechazadas: cuenta.rech });
}

function calcular(e, ahoraEcuador) {
  const lineas = [];
  for (const [id, s] of e.ventas) {
    const r = s.r, prod = e.productos[r['ID PRODUCTO']], cli = e.clientes[r['ID CLIENTE']], ej = e.ejecutivos[r['ID EJECUTIVO']];
    const fecha = fechaISO(r['FECHA']);
    const signo = r['TIPO MOVIMIENTO'] === 'DEVOLUCION' ? -1 : 1;
    lineas.push({ id, factura: r['ID FACTURA'], fecha, mes: mesDe(fecha), ejecutivo: r['ID EJECUTIVO'], ejecutivo_nombre: ej.EJECUTIVO,
      region_ejecutivo: ej.REGION, cliente: r['ID CLIENTE'], cliente_nombre: cli.CLIENTE, region: cli.REGION, segmento: cli.SEGMENTO,
      cliente_estado: cli.ESTADO, producto: r['ID PRODUCTO'], producto_nombre: prod.PRODUCTO, marca_id: prod.ID_MARCA ?? prod['ID MARCA'],
      marca: prod.MARCA, categoria: prod.CATEGORIA, producto_estado: prod.ESTADO, tipo: r['TIPO MOVIMIENTO'],
      cantidad: signo * r['CANTIDAD'], importe_c: importeCentavos(r), lote: s.lote });
  }
  const ventaPorGrupo = new Map();
  for (const l of lineas) { const k = `${l.mes}|${l.ejecutivo}|${l.marca_id}`; ventaPorGrupo.set(k, (ventaPorGrupo.get(k) || 0) + l.importe_c); }
  const claves = new Set([...ventaPorGrupo.keys(), ...e.metas.keys()]);
  const grupos = [];
  let totalMetaFuente = 0;
  for (const v of e.metas.values()) if (v !== null) totalMetaFuente += v;
  for (const k of [...claves].sort()) {
    const [mes, ej, mk] = k.split('|');
    const venta_c = ventaPorGrupo.get(k) || 0;
    const metaRaw = e.metas.get(k);
    const meta_c = metaRaw == null || metaRaw === 0 ? null : metaRaw;
    const marca = e.metasMarca[`${ej}|${mk}`] || (Object.values(e.productos).find(p => p['ID MARCA'] === mk) || {}).MARCA || '';
    const ej_n = e.ejecutivos[ej] ? e.ejecutivos[ej].EJECUTIVO : ej;
    const reg = e.ejecutivos[ej] ? e.ejecutivos[ej].REGION : '';
    let g = { mes, ejecutivo: ej, ejecutivo_nombre: ej_n, region: reg, marca_id: mk, marca, meta: null, venta: venta_c / 100,
      cumplimiento: null, brecha: null, tasa: 0, comision: 0, estado: 'Sin meta', alcanza_meta: false };
    if (meta_c !== null) {
      const ini = `${mes}-01`;
      let tasa6 = 0;
      for (const t of e.tramos) {
        const vigente = t.desde && t.desde <= ini && (t.hasta === null || ini < t.hasta);
        if (!vigente) continue;
        // cumplimiento = venta_c / meta_c, comparado sin redondeo: venta_c*1000 vs umbral*meta_c
        if (venta_c * 1000 >= t.cdesde * meta_c && (t.chasta === null || venta_c * 1000 < t.chasta * meta_c)) { tasa6 = t.tasa6; break; }
      }
      const com_c = Math.floor((Math.max(venta_c, 0) * tasa6 + 500000) / 1000000);
      g = { ...g, meta: meta_c / 100, cumplimiento: Math.round((venta_c / meta_c) * 1e6) / 1e6,
        brecha: (venta_c - meta_c) / 100, tasa: tasa6 / 1000000, comision: com_c / 100, estado: 'Con meta',
        alcanza_meta: venta_c >= meta_c };
    }
    grupos.push(g);
  }
  for (const l of lineas) l.importe = l.importe_c / 100;
  const sum = (arr, f) => arr.reduce((s, x) => s + f(x), 0);
  const control = {
    total_meta_fuente: totalMetaFuente / 100,
    total_meta_en_grupos: Math.round(sum(grupos, g => g.meta || 0) * 100) / 100,
    total_venta_lineas: sum(lineas, l => l.importe_c) / 100,
    total_venta_grupos: [...ventaPorGrupo.values()].reduce((a, b) => a + b, 0) / 100,
    total_comision: Math.round(sum(grupos, g => g.comision) * 100) / 100,
    lineas_vigentes: lineas.length,
  };
  const fecha_corte = lineas.reduce((m, l) => (l.fecha > m ? l.fecha : m), '');
  const meses = [...new Set(grupos.map(g => g.mes))].sort();
  const cuentaT = t => e.novedades.filter(n => n.tipo === t).length;
  const nota = [
    `Entregas: ${e.lotes.filter(l => !l.estado).map(l => `${l.lote} (${l.filas_ventas_leidas} filas)`).join(' y ') || 'ninguna'}. Resultado: ${lineas.length} líneas vigentes y ${e.novedades.length} novedades registradas.`,
    `Rechazos (${cuentaT('RECHAZO')}): cada uno aparece en la pestaña de novedades con su motivo y su fila.`,
    `Repeticiones (${cuentaT('REPETICION')}): misma versión y mismo contenido; se registran y no suman.`,
    `Correcciones (${cuentaT('CORRECCION')}): la nueva versión reemplaza a la anterior; no se suma.`,
    `Conflictos (${cuentaT('CONFLICTO')}): se conserva lo ya cargado y se registra.`,
    'Metas: formato ancho pasado a una fila por mes, ejecutivo y marca. Celda vacía = sin meta; meta 0 = «Sin meta».',
    `Control de cruce: metas fuente ${control.total_meta_fuente} = metas en grupos ${control.total_meta_en_grupos}. Venta de líneas ${control.total_venta_lineas} = venta de grupos ${control.total_venta_grupos}.`,
    'Supuesto: las hojas de catálogo que no vienen en una entrega conservan la última versión cargada.',
    'Tramos vigentes según VIGENCIA DESDE / HASTA de la última hoja Tramos_Comision cargada.',
    'Los clientes o productos inactivos conservan sus ventas válidas históricas.',
  ];
  return {
    ultima_actualizacion_ok_ecuador: ahoraEcuador, fecha_corte, lineas, grupos, control,
    novedades: e.novedades, lotes: e.lotes, errores_archivo: e.errores,
    clientes: e.clientes, ejecutivos: e.ejecutivos, productos: e.productos, meses, nota,
  };
}
