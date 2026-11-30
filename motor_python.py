"""Motor de carga y cálculo: Suministros Altavista. Uso: python3 -I motor.py salida.json archivo1.xlsx archivo2.xlsx ..."""
import sys, json, datetime as dt, re
from decimal import Decimal, ROUND_HALF_UP, getcontext
import openpyxl, hashlib
from datetime import timezone, timedelta
getcontext().prec = 28
Q2 = Decimal('0.01')
VENTAS_COLS = ['ID LINEA','ID FACTURA','NUMERO LINEA','FECHA','ID EJECUTIVO','ID CLIENTE','ID PRODUCTO',
               'TIPO MOVIMIENTO','CANTIDAD','PRECIO UNITARIO','DESCUENTO','VERSION','FECHA MODIFICACION','ID LOTE']
CONTENT_COLS = [c for c in VENTAS_COLS if c != 'ID LOTE']

def D(x):
    return Decimal(str(x))

def rnd(x):
    return x.quantize(Q2, rounding=ROUND_HALF_UP)

class Estado:
    def __init__(self):
        self.clientes, self.ejecutivos, self.productos = {}, {}, {}
        self.metas = {}          # (mes, ejec, marca_id) -> int|None
        self.metas_marca = {}    # (ejec, marca_id) -> nombre
        self.tramos = []
        self.ventas = {}         # ID LINEA -> dict(version, contenido, fila, lote, registro)
        self.novedades = []
        self.lotes = []          # trazabilidad de cargas
        self.archivo_errores = []
        self.hashes = set()

def nov(e, lote, archivo, hoja, fila, id_linea, tipo, motivo):
    e.novedades.append({'lote': lote, 'archivo': archivo, 'hoja': hoja, 'fila': fila,
                        'id_linea': id_linea, 'tipo': tipo, 'motivo': motivo})

def validar_linea(r, e):
    """Devuelve motivo de rechazo o None si la fila es válida."""
    for c in VENTAS_COLS:
        if r.get(c) is None or (isinstance(r.get(c), str) and r.get(c).strip() == ''):
            return f'Campo vacío: {c}'
    if not isinstance(r['FECHA'], dt.datetime):
        return f"Fecha inexistente o inválida ({r['FECHA']!r})"
    if r['ID EJECUTIVO'] not in e.ejecutivos: return f"Código no existe en Ejecutivos: {r['ID EJECUTIVO']}"
    if r['ID CLIENTE'] not in e.clientes: return f"Código no existe en Clientes: {r['ID CLIENTE']}"
    if r['ID PRODUCTO'] not in e.productos: return f"Código no existe en Productos: {r['ID PRODUCTO']}"
    if r['TIPO MOVIMIENTO'] not in ('VENTA', 'DEVOLUCION'): return f"Tipo de movimiento no válido: {r['TIPO MOVIMIENTO']}"
    c = r['CANTIDAD']
    if not (isinstance(c, (int, float)) and float(c).is_integer() and c > 0): return f'Cantidad no es entero positivo: {c}'
    p = r['PRECIO UNITARIO']
    if not (isinstance(p, (int, float)) and p > 0): return f'Precio no positivo: {p}'
    d = r['DESCUENTO']
    if not isinstance(d, (int, float)) or d < 0: return f'Descuento negativo o inválido: {d}'
    if D(d) > D(c) * D(p): return f'Descuento ({d}) mayor que cantidad × precio ({D(c)*D(p)})'
    if not (isinstance(r['VERSION'], (int, float)) and float(r['VERSION']).is_integer() and r['VERSION'] >= 1):
        return f"Versión no válida: {r['VERSION']}"
    return None

def importe(r):
    base = rnd(D(r['CANTIDAD']) * D(r['PRECIO UNITARIO']) - D(r['DESCUENTO']))
    return -base if r['TIPO MOVIMIENTO'] == 'DEVOLUCION' else base

def leer_hoja(ws):
    filas = list(ws.iter_rows(values_only=True))
    if not filas: return [], []
    hdr = [str(h).strip() if h is not None else '' for h in filas[0]]
    out = []
    for i, row in enumerate(filas[1:], start=2):
        if all(v is None or (isinstance(v, str) and v.strip() == '') for v in row): continue
        d = {h: row[j] if j < len(row) else None for j, h in enumerate(hdr) if h}
        d['_fila'] = i
        out.append(d)
    return hdr, out

def cargar_archivo(e, path, lote_id):
    nombre = path.split('/')[-1]
    with open(path, 'rb') as fh: h = hashlib.sha256(fh.read()).hexdigest()
    if h in e.hashes:
        e.lotes.append({'lote': lote_id, 'archivo': nombre, 'estado': 'Entrega ya cargada antes (mismo archivo): sin efecto'})
        return True
    e.hashes.add(h)
    wb = openpyxl.load_workbook(path, data_only=True)
    # Validación de estructura: si falta Ventas/Metas o una columna requerida, no se carga nada del archivo.
    if 'Ventas' not in wb.sheetnames or 'Metas' not in wb.sheetnames:
        e.archivo_errores.append({'archivo': nombre, 'error': 'Falta la hoja Ventas o Metas; no se carga ninguna fila.'})
        return False
    hv, filas_v = leer_hoja(wb['Ventas'])
    faltan = [c for c in VENTAS_COLS if c not in hv]
    if faltan:
        e.archivo_errores.append({'archivo': nombre, 'error': f'Faltan columnas en Ventas: {faltan}; no se carga ninguna fila.'})
        return False
    hm, filas_m = leer_hoja(wb['Metas'])
    meses = [h for h in hm if re.fullmatch(r'\d{4}-\d{2}', h or '')]
    if not {'ID EJECUTIVO', 'ID MARCA'} <= set(hm) or not meses:
        e.archivo_errores.append({'archivo': nombre, 'error': 'Metas sin columnas ID EJECUTIVO / ID MARCA o sin meses AAAA-MM; no se carga.'})
        return False

    # 1) Catálogos (si vienen): upsert por ID. Ausentes = se conservan los de la carga anterior.
    if 'Clientes' in wb.sheetnames:
        _, fc = leer_hoja(wb['Clientes'])
        for r in fc: e.clientes[r['ID CLIENTE']] = {k: r.get(k) for k in ['CLIENTE','ID REGION','REGION','SEGMENTO','ESTADO']}
    if 'Ejecutivos' in wb.sheetnames:
        _, fe = leer_hoja(wb['Ejecutivos'])
        for r in fe: e.ejecutivos[r['ID EJECUTIVO']] = {k: r.get(k) for k in ['EJECUTIVO','ID REGION','REGION','ESTADO']}
    if 'Productos' in wb.sheetnames:
        _, fp = leer_hoja(wb['Productos'])
        for r in fp: e.productos[r['ID PRODUCTO']] = {k: r.get(k) for k in ['PRODUCTO','ID MARCA','MARCA','ID CATEGORIA','CATEGORIA','ESTADO']}
    if 'Tramos_Comision' in wb.sheetnames:
        _, ft = leer_hoja(wb['Tramos_Comision'])
        if ft:
            e.tramos = [{'id': r['ID TRAMO'], 'desde_vig': r['VIGENCIA DESDE'], 'hasta_vig': r['VIGENCIA HASTA'],
                         'cdesde': D(r['CUMPLIMIENTO DESDE']), 'chasta': None if r['CUMPLIMIENTO HASTA'] is None else D(r['CUMPLIMIENTO HASTA']),
                         'tasa': D(r['TASA COMISION'])} for r in ft]

    # 2) Metas: formato ancho -> (mes, ejecutivo, marca). Celda vacía = sin meta.
    for r in filas_m:
        for mes in meses:
            key_e, key_m = r.get('ID EJECUTIVO'), r.get('ID MARCA')
            v = r.get(mes)
            if key_e is None or key_m is None:
                nov(e, lote_id, nombre, 'Metas', r['_fila'], '', 'RECHAZO', 'Fila de meta sin ID EJECUTIVO o ID MARCA'); continue
            if v is None or v == '':
                e.metas[(mes, key_e, key_m)] = None; continue
            if not (isinstance(v, (int, float)) and v >= 0):
                nov(e, lote_id, nombre, 'Metas', r['_fila'], '', 'RECHAZO', f'Meta no numérica o negativa en {mes}: {v}'); continue
            e.metas[(mes, key_e, key_m)] = D(v)
            e.metas_marca[(key_e, key_m)] = r.get('MARCA')

    # 3) Ventas: versiones, repeticiones, conflictos y rechazos.
    n_ok = n_rep = n_conf = n_corr = n_rech = n_vant = 0
    for r in filas_v:
        f, lin = r['_fila'], r.get('ID LINEA')
        motivo = validar_linea(r, e)
        if motivo:
            nov(e, lote_id, nombre, 'Ventas', f, lin or '', 'RECHAZO', motivo); n_rech += 1; continue
        contenido = tuple(str(r[c]) for c in CONTENT_COLS)
        ver = int(r['VERSION'])
        actual = e.ventas.get(lin)
        if actual is None:
            e.ventas[lin] = {'version': ver, 'contenido': contenido, 'fila': f, 'lote': lote_id, 'r': r}
            n_ok += 1
        elif ver > actual['version']:
            nov(e, lote_id, nombre, 'Ventas', f, lin, 'CORRECCION',
                f"Versión {actual['version']} ({actual['lote']}) reemplazada por versión {ver}")
            e.ventas[lin] = {'version': ver, 'contenido': contenido, 'fila': f, 'lote': lote_id, 'r': r}
            n_corr += 1
        elif ver < actual['version']:
            nov(e, lote_id, nombre, 'Ventas', f, lin, 'VERSION_ANTERIOR',
                f"Versión {ver} es anterior a la cargada ({actual['version']}); no se aplica"); n_vant += 1
        elif contenido == actual['contenido']:
            nov(e, lote_id, nombre, 'Ventas', f, lin, 'REPETICION',
                f"Misma versión {ver} y mismo contenido ya cargados en {actual['lote']} (fila {actual['fila']}); sin efecto"); n_rep += 1
        else:
            nov(e, lote_id, nombre, 'Ventas', f, lin, 'CONFLICTO',
                f"Misma versión {ver} con contenido distinto; se conserva lo cargado en {actual['lote']} (fila {actual['fila']})"); n_conf += 1
    e.lotes.append({'lote': lote_id, 'archivo': nombre, 'filas_ventas_leidas': len(filas_v),
                    'aceptadas_nuevas': n_ok, 'correcciones': n_corr, 'repeticiones': n_rep,
                    'conflictos': n_conf, 'versiones_anteriores': n_vant, 'rechazadas': n_rech})
    return True

def calcular(e):
    # Líneas vigentes = último estado válido de cada ID LINEA
    lineas = []
    for lin, s in e.ventas.items():
        r = s['r']
        f = r['FECHA']
        prod = e.productos[r['ID PRODUCTO']]
        cli = e.clientes[r['ID CLIENTE']]
        ej = e.ejecutivos[r['ID EJECUTIVO']]
        lineas.append({'id': lin, 'factura': r['ID FACTURA'], 'fecha': f.strftime('%Y-%m-%d'), 'mes': f.strftime('%Y-%m'),
                       'ejecutivo': r['ID EJECUTIVO'], 'ejecutivo_nombre': ej['EJECUTIVO'], 'region_ejecutivo': ej['REGION'],
                       'cliente': r['ID CLIENTE'], 'cliente_nombre': cli['CLIENTE'], 'region': cli['REGION'],
                       'segmento': cli['SEGMENTO'], 'cliente_estado': cli['ESTADO'],
                       'producto': r['ID PRODUCTO'], 'producto_nombre': prod['PRODUCTO'], 'marca_id': prod['ID MARCA'],
                       'marca': prod['MARCA'], 'categoria': prod['CATEGORIA'], 'producto_estado': prod['ESTADO'],
                       'tipo': r['TIPO MOVIMIENTO'], 'cantidad': int(r['CANTIDAD']) * (-1 if r['TIPO MOVIMIENTO']=='DEVOLUCION' else 1),
                       'importe': float(importe(r)), 'lote': s['lote']})
    # Venta neta y meta por grupo MES + EJECUTIVO + MARCA
    grupos = {}
    for l in lineas:
        k = (l['mes'], l['ejecutivo'], l['marca_id'])
        grupos[k] = grupos.get(k, Decimal(0)) + D(l['importe'])
    claves = set(grupos) | set(e.metas.keys())
    tramos_ord = e.tramos
    salida = []
    total_meta_fuente = sum((v for v in e.metas.values() if v is not None), Decimal(0))
    for (mes, ej, mk) in sorted(claves):
        venta = rnd(grupos.get((mes, ej, mk), Decimal(0)))
        meta_raw = e.metas.get((mes, ej, mk))
        meta = None if meta_raw is None or meta_raw == 0 else meta_raw
        marca = e.metas_marca.get((ej, mk)) or next((p['MARCA'] for p in e.productos.values() if p['ID MARCA'] == mk), '')
        ejn = e.ejecutivos.get(ej, {}).get('EJECUTIVO', ej)
        reg = e.ejecutivos.get(ej, {}).get('REGION', '')
        if meta is None:
            cumpl = None; tasa = Decimal(0); com = Decimal(0); estado = 'Sin meta'; brecha = None
        else:
            cumpl = (venta / meta)              # sin redondear, para elegir tramo
            tasa = Decimal(0)
            mes_ini = dt.datetime.strptime(mes + '-01', '%Y-%m-%d')
            for t in tramos_ord:
                vig_ok = t['desde_vig'] <= mes_ini and (t['hasta_vig'] is None or mes_ini < t['hasta_vig'])
                if not vig_ok: continue
                if cumpl >= t['cdesde'] and (t['chasta'] is None or cumpl < t['chasta']):
                    tasa = t['tasa']; break
            com = rnd(max(venta, Decimal(0)) * tasa)
            estado = 'Con meta'; brecha = venta - meta
        salida.append({'mes': mes, 'ejecutivo': ej, 'ejecutivo_nombre': ejn, 'region': reg, 'marca_id': mk, 'marca': marca,
                       'meta': None if meta is None else float(meta), 'venta': float(venta),
                       'cumplimiento': None if cumpl is None else float(round(cumpl, 6)),
                       'brecha': None if brecha is None else float(rnd(brecha)),
                       'tasa': float(tasa), 'comision': float(com), 'estado': estado,
                       'alcanza_meta': bool(meta is not None and venta >= meta)})
    control = {
        'total_meta_fuente': float(total_meta_fuente),
        'total_meta_en_grupos': round(sum(g['meta'] or 0 for g in salida), 2),
        'total_venta_lineas': float(rnd(sum((D(l['importe']) for l in lineas), Decimal(0)))),
        'total_venta_grupos': float(rnd(sum((D(g['venta']) for g in salida), Decimal(0)))),
        'total_comision': float(sum((D(g['comision']) for g in salida), Decimal(0))),
        'lineas_vigentes': len(lineas),
    }
    return lineas, salida, control

def main():
    out, archivos = sys.argv[1], sys.argv[2:]
    e = Estado()
    for i, p in enumerate(archivos, start=1):
        wb = openpyxl.load_workbook(p, data_only=True)
        lote = None
        if 'Ventas' in wb.sheetnames:
            for r in leer_hoja(wb['Ventas'])[1][:1]: lote = r.get('ID LOTE')
        cargar_archivo(e, p, lote or f'LOTE{i}')
    lineas, grupos, control = calcular(e)
    fecha_corte = max(l['fecha'] for l in lineas)
    res = {'ultima_actualizacion_ok_ecuador': dt.datetime.now(timezone(timedelta(hours=-5))).strftime('%Y-%m-%d %H:%M'), 'fecha_corte': fecha_corte,
           'lineas': lineas, 'grupos': grupos, 'control': control,
           'novedades': e.novedades, 'lotes': e.lotes, 'errores_archivo': e.archivo_errores,
           'clientes': e.clientes, 'ejecutivos': e.ejecutivos, 'productos': e.productos,
           'meses': sorted({g['mes'] for g in grupos})}
    with open(out, 'w', encoding='utf-8') as f: json.dump(res, f, ensure_ascii=False, indent=1, default=str)
    print('OK', out)

if __name__ == '__main__':
    main()
