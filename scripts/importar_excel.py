"""Genera data/semilla.json a partir del Excel de Presupuesto, Márgenes y Caja de Anaconda.

Uso: python3 scripts/importar_excel.py <ruta.xlsx> data/semilla.json
"""
import json
import sys
from datetime import date

import openpyxl

SRC, DST = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(SRC, data_only=True)
pv = wb["Prevision de Ventas"]
pr = wb["Precios"]
inv = wb["INVENTARIOS"]


def num(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def ym(y, m):
    return f"{y:04d}-{m:02d}"


# Columnas de la hoja: C=2025-11 ... W=2027-07
COLS = {}
y, m = 2025, 11
for c in range(3, 24):
    COLS[ym(y, m)] = c
    m += 1
    if m == 13:
        y, m = y + 1, 1

MESES = []
y, m = 2025, 11
while (y, m) <= (2027, 12):
    MESES.append(ym(y, m))
    m += 1
    if m == 13:
        y, m = y + 1, 1

ULTIMO_REAL = "2026-10"

# --- Canales -----------------------------------------------------------
# id, nombre, fila ventas, fila compras, fila bloque gastos, col precio en Precios, días cobro
CANALES = [
    ("exp", "Exportación", 8, 117, 235, 4, 0),
    ("del", "Delivery", 20, 132, 245, 6, 30),
    ("dis", "Distribuidores", 32, 148, 255, 8, 30),
    ("ret", "Retail", 44, 163, 265, 10, 60),
    ("hor", "Tiendas / Horeca", 56, 178, 275, 12, 30),
    ("onl", "Online", 68, 193, 285, 14, 0),
    ("ven", "Vending / Aerolíneas", 80, 208, 295, 16, 30),
]
FAMILIAS = ["Palomitas", "Nachos", "Popped", "Guisantos", "Coco", "Ñam", "Popped Ametller", "Otros"]

canales = []
for cid, nombre, fv, fc, fg, _, dias in CANALES:
    col27 = COLS["2027-01"]
    canales.append({
        "id": cid,
        "nombre": nombre,
        "diasCobro": dias,
        "pctPortes": round(num(pv.cell(fg + 2, col27).value), 4),
        "pctMarketing": round(num(pv.cell(fg + 4, col27).value), 4),
        "pctOtros": round(num(pv.cell(fg + 6, col27).value), 4),
    })

# --- SKUs ---------------------------------------------------------------
# fila en Precios, fila en INVENTARIOS (None si no hay desglose), familia, uds/caja
SKUS = [
    ("2701", "Palomitas Sal Rosa del Himalaya", 3, 4, "Palomitas", 12),
    ("2703", "Palomitas Sweet & Salty", 4, 5, "Palomitas", 12),
    ("2712", "Palomitas Chocolate & Salt", 5, 6, "Palomitas", 12),
    ("2709", "Nachos Garbanzo", 6, 7, "Nachos", 10),
    ("2715", "Nachos Veggie", 7, 8, "Nachos", 10),
    ("2705", "Popped Lentejas", 8, 9, "Popped", 10),
    ("2704", "Guisantos", 9, 10, "Guisantos", 14),
    ("2706", "Coco Chips", 10, 11, "Coco", 12),
    ("NAM", "Ñam", 11, None, "Ñam", 12),
    ("AMET", "Popped Ametller", 12, None, "Popped Ametller", 10),
]
skus = []
for cod, nombre, fp, fi, fam, udc in SKUS:
    if fi:
        mat = num(inv.cell(fi, 4).value)
        caja = num(inv.cell(fi, 5).value)
        film = num(inv.cell(fi, 6).value)
        log = num(inv.cell(fi, 7).value)
        if log < 0:  # Coco: ajuste negativo de portes → se descuenta del material
            mat += log
            log = 0.0
    else:
        mat, caja, film, log = num(pr.cell(fp, 3).value), 0.0, 0.0, 0.0
    precios = {}
    for cid, _, _, _, _, colp, _ in CANALES:
        p = num(pr.cell(fp, colp).value)
        precios[cid] = round(p, 4) if p > 0.2 else 0
    skus.append({
        "id": cod,
        "nombre": nombre,
        "familia": fam,
        "activo": True,
        "udsCaja": udc,
        "costes": {"material": round(mat, 4), "logistica": round(log, 4), "film": round(film, 4), "caja": round(caja, 4)},
        "precios": precios,
        "pvp": round(num(pr.cell(fp, 18).value), 2),
    })
SKU_FAM = {}
for s in skus:
    SKU_FAM.setdefault(s["familia"], []).append(s)

# --- Datos reales -------------------------------------------------------
real = {}
for mes, c in COLS.items():
    if mes > ULTIMO_REAL:
        break
    reg = {"canales": {}, "familias": {}}
    sv = sc = sg = 0.0
    for cid, _, fv, fc, fg, _, _ in CANALES:
        v = num(pv.cell(fv, c).value)
        co = num(pv.cell(fc, c).value)
        po = num(pv.cell(fg + 1, c).value)
        mk = num(pv.cell(fg + 3, c).value)
        ot = num(pv.cell(fg + 5, c).value)
        reg["canales"][cid] = {"ventas": round(v, 2), "coste": round(co, 2), "portes": round(po, 2),
                               "marketing": round(mk, 2), "otros": round(ot, 2)}
        sv += v; sc += co; sg += po + mk + ot
        fams = {}
        for i, f in enumerate(FAMILIAS):
            val = num(pv.cell(fv + 1 + i, c).value)
            if val:
                fams[f] = round(val, 2)
        if fams:
            reg["familias"][cid] = fams
    tot_v = num(pv.cell(7, c).value)
    tot_c = num(pv.cell(100, c).value)
    tot_g = num(pv.cell(230, c).value)
    reg["otrosIngresos"] = round(tot_v - sv, 2)          # Ñam directo, transporte facturado, ajustes
    reg["otrosCostes"] = round(tot_c - sc, 2)            # muestras, compras no asignadas
    reg["otrosGastosExpl"] = round(tot_g - sg, 2)        # logística de muestras, etc.
    reg["estructura"] = {}
    for r in range(313, 368):
        nom = pv.cell(r, 1).value
        if not nom:
            continue
        val = num(pv.cell(r, c).value)
        if val:
            reg["estructura"][str(nom).strip()] = round(val, 2)
    reg["ebitdaExcel"] = round(num(pv.cell(369, c).value), 2)
    real[mes] = reg

# --- Estructura prevista ----------------------------------------------------
partidas = []
for r in range(313, 368):
    nom = pv.cell(r, 1).value
    if not nom:
        continue
    vals = {}
    for mes in MESES:
        if mes <= ULTIMO_REAL:
            continue
        c = COLS.get(mes, COLS["2027-07"])  # ago-dic 2027 = julio 2027
        v = num(pv.cell(r, c).value)
        if v:
            vals[mes] = round(v, 2)
    partidas.append({"nombre": str(nom).strip(), "valores": vals})

# --- Objetivos en € por canal, cliente y SKU (desde la previsión del Excel) ---
# La previsión del Excel va por familia; se reparte a partes iguales entre los SKU de la
# familia que tienen precio en el canal. Cliente inicial: "General".
CLIENTE_GENERAL = "General"
objetivos_eur = {}
for cid, _, fv, _, _, _, _ in CANALES:
    for mes in MESES:
        if mes <= ULTIMO_REAL:
            continue
        c = COLS.get(mes, COLS["2027-07"])
        for i, f in enumerate(FAMILIAS):
            eur = num(pv.cell(fv + 1 + i, c).value)
            if eur <= 0 or f not in SKU_FAM:
                continue
            lista = [s for s in SKU_FAM[f] if s["precios"][cid] > 0]
            if not lista:
                continue
            for s in lista:
                objetivos_eur.setdefault(f"{cid}|{CLIENTE_GENERAL}|{s['id']}", {})[mes] = round(eur / len(lista), 2)
objetivos = objetivos_eur  # para el recuento final

# --- Facturación por cliente en los últimos 12 meses reales (hoja Pendiente Clientes) ---
from datetime import datetime
fact = {}
pc = wb["Pendiente Clientes"]
ini = datetime(2025, 11, 1)
fin = datetime(int(ULTIMO_REAL[:4]), int(ULTIMO_REAL[5:]), 1)
fin = datetime(fin.year + (fin.month == 12), fin.month % 12 + 1, 1)
for r in pc.iter_rows(min_row=2, values_only=True):
    f, cli, imp = r[1], r[3], r[4]
    if isinstance(f, datetime) and isinstance(imp, (int, float)) and cli and ini <= f < fin:
        k = " ".join(str(cli).split())
        fact[k] = round(fact.get(k, 0) + imp, 2)
facturacion_clientes = dict(sorted(fact.items(), key=lambda x: -x[1]))

prevision_excel = {mes: round(num(pv.cell(7, COLS[mes]).value), 2) for mes in COLS if mes > ULTIMO_REAL}

modelo = {
    "version": 2,
    "empresa": "Anaconda Foods",
    "generado": date.today().isoformat(),
    "fuente": SRC.split("/")[-1],
    "meses": MESES,
    "ultimoReal": ULTIMO_REAL,
    "canales": canales,
    "familias": FAMILIAS[:-1],
    "skus": skus,
    "real": real,
    "objetivosEur": objetivos_eur,
    "clientes": {c[0]: [CLIENTE_GENERAL] for c in CANALES},
    "facturacionClientes": facturacion_clientes,
    "estructura": partidas,
    "previsionExcel": prevision_excel,
    "stock": {s["id"]: {"producto": 0, "film": 0, "cajas": 0} for s in skus},
    "comprasHistoricas": [],
    "supuestos": {
        "cajaInicial": round(num(pv.cell(381, COLS["2026-10"]).value), 2),
        "mesCajaInicial": "2026-11",
        "diasPagoProveedores": 30,
        "mesesCobertura": 1,
        "aportaciones": {"2026-11": 20000},
        "cobrosConocidos": {"2026-11": round(num(pv.cell(386, COLS["2026-11"]).value), 2),
                             "2026-12": round(num(pv.cell(386, COLS["2026-12"]).value), 2),
                             "2027-01": round(num(pv.cell(386, COLS["2027-01"]).value), 2)},
        "pagosConocidos": {"2026-11": round(num(pv.cell(412, COLS["2026-11"]).value) + num(pv.cell(384, COLS["2026-11"]).value), 2)},
        "notas": "Importes sin IVA. Cobros/pagos conocidos de nov-26: facturas emitidas pendientes y pagos de compras y deudas de estructura según el Excel.",
    },
}
with open(DST, "w", encoding="utf-8") as fh:
    json.dump(modelo, fh, ensure_ascii=False, indent=1)
print("OK", DST, len(objetivos), "líneas de objetivo")
