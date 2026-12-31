# -*- coding: utf-8 -*-
# =============================================================================
# run_movimientos_cuentas.py  v1.0  (2026-12-31)
# MOVIMIENTOS POR CUENTA CON INDICADOR DE IMPUESTO
#
# Baja de SAP solo los movimientos de una lista de cuentas (BSIS + BSAS) para un
# rango de meses y los entrega en Excel. No corre el reporte de ITBMS.
# Usa la misma configuracion que run_itbms.py: config\sap_config.ini
#
# USO (desde la carpeta de los reportes):
#   python run_movimientos_cuentas.py --meses 11          prueba con un mes
#   python run_movimientos_cuentas.py --meses 1-11        enero a noviembre
#
# OPCIONES:
#   --sociedad DC00        sociedad (por defecto DC00)
#   --anio 2026            anio calendario (por defecto 2026)
#   --meses 1-11           un mes (11) o un rango (1-11)
#   --cuentas archivo.txt  otra lista de cuentas, una por linea
#   --continuar            si la corrida se corto, reutiliza las cuentas ya bajadas
#   --hilos 4              descargas en paralelo
#
# SIGNO: debito positivo, credito negativo (igual que la hoja F.01 del ITBMS).
# =============================================================================
import argparse
import calendar
import concurrent.futures
import configparser
import os
import shutil
import sys
import time
import traceback
from datetime import datetime

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_DIR = os.path.join(SCRIPT_DIR, "config")
CONFIG_FILE = os.path.join(CONFIG_DIR, "sap_config.ini")
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "output")
DEST_NAME = "SAP_MOVCUENTAS"          # propio, para no pisar el de los otros reportes

PAGINA = 50000                        # filas por llamada a SAP
MAX_FILAS_ARCHIVO = 800000            # filas de detalle por Excel (limite de hoja: 1,048,576)

CUENTAS = """
S411501AT0 S411501ATI S411501CT0 S411501FT0 S411102HT0 S411102ET0 S411101QT0
S411101ST0 S8219100T0 S432101ST0 S411102JT0 S411103JT0 S411102ZT0 S411514AT0
S431109ZT0 S411911AT0 S411901QT0 S411902HT0 S411903GT0 S411904ET0 S411911CT0
S411911ET0 S411911FT0 S411901ST0 S411901ZT0 S431101AT0 S431101CT0 S431102HT0
S431101FT0 S431101QT0 S4311100T0 S432101AT0 S431104ET0 S431119HT0 S431109ST0
S431109QT0 S438102AT0 S432101CT0 S432101FT0 S432101AT1 S432101CT1 S432102HT0
S4321019T1 S432101FT1 S432102ET0 S432101QT0 S432101ZT0 S431119ET0 S431101ZT0
S437101AT0 S437101CT0 S437101FT0 S8231100T0 S6171010T0 S438104AT0 S6241200TP
S7537400TP
"""

MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]

CAMPOS = ["BUKRS", "HKONT", "GJAHR", "MONAT", "BELNR", "BUZEI", "BUDAT", "BLDAT", "BLART",
          "SHKZG", "DMBTR", "MWSKZ", "XBLNR", "ZUONR", "KOSTL", "SGTXT"]

SIN_INDICADOR = "(sin indicador)"


# -----------------------------------------------------------------------------
# Parametros
# -----------------------------------------------------------------------------
def leer_argumentos():
    p = argparse.ArgumentParser(description="Movimientos por cuenta con indicador de impuesto")
    p.add_argument("--sociedad", default="DC00")
    p.add_argument("--anio", type=int, default=2026)
    p.add_argument("--meses", default="1-11")
    p.add_argument("--cuentas", default=None)
    p.add_argument("--continuar", action="store_true")
    p.add_argument("--hilos", type=int, default=4)
    a = p.parse_args()

    try:
        partes = [int(x) for x in a.meses.split("-")]
    except ValueError:
        p.error("--meses debe ser un mes (11) o un rango (1-11)")
    if len(partes) not in (1, 2) or not all(1 <= m <= 12 for m in partes):
        p.error("--meses debe ser un mes (11) o un rango (1-11)")
    a.m0, a.m1 = min(partes), max(partes)
    a.sociedad = a.sociedad.strip().upper()

    texto = CUENTAS
    if a.cuentas:
        with open(a.cuentas, "r", encoding="utf-8-sig") as f:
            texto = f.read()
    a.lista = list(dict.fromkeys(c.strip().upper() for c in texto.replace(",", " ").split()))
    if not a.lista:
        p.error("la lista de cuentas esta vacia")
    return a


# -----------------------------------------------------------------------------
# Conexion a SAP (misma configuracion que run_itbms.py)
# -----------------------------------------------------------------------------
def conectar():
    cfg = configparser.ConfigParser()
    if not cfg.read(CONFIG_FILE):
        raise FileNotFoundError(f"No existe {CONFIG_FILE}. Corre el script desde la carpeta de los reportes.")
    java_home = cfg.get("ENVIRONMENT", "java_home")
    os.environ["JAVA_HOME"] = java_home
    os.environ["PATH"] = (cfg.get("ENVIRONMENT", "sapjco_dir") + os.pathsep
                          + os.path.join(java_home, "bin") + os.pathsep + os.environ.get("PATH", ""))
    os.environ["CLASSPATH"] = cfg.get("ENVIRONMENT", "sapjco_jar")

    # JCo busca el .jcoDestination en la carpeta actual: se fija antes de arrancar Java
    os.chdir(CONFIG_DIR)
    with open(DEST_NAME + ".jcoDestination", "w") as f:
        f.write("jco.client.ashost=" + cfg.get("SAP", "ashost") + "\n")
        f.write("jco.client.sysnr=" + cfg.get("SAP", "sysnr") + "\n")
        f.write("jco.client.client=" + cfg.get("SAP", "client") + "\n")
        f.write("jco.client.user=" + cfg.get("SAP", "user") + "\n")
        f.write("jco.client.passwd=" + cfg.get("SAP", "passwd") + "\n")

    heap = cfg.get("ENVIRONMENT", "java_max_heap", fallback="6g").strip()
    import jnius_config
    if not jnius_config.vm_running:
        jnius_config.add_options("-Xmx" + heap)
    from jnius import autoclass
    print(f"  Java: memoria maxima {heap}")
    manager = autoclass("com.sap.conn.jco.JCoDestinationManager")
    return manager.getDestination(DEST_NAME)


def leer_tabla(destino, tabla, campos, opciones, filas=PAGINA, saltar=0):
    """Una llamada a RFC_READ_TABLE. Devuelve una lista de filas."""
    fn = destino.getRepository().getFunctionTemplate("RFC_READ_TABLE").getFunction()
    imp = fn.getImportParameterList()
    imp.setValue("QUERY_TABLE", tabla)
    imp.setValue("DELIMITER", "|")
    imp.setValue("ROWCOUNT", str(filas))
    imp.setValue("ROWSKIPS", str(saltar))
    tablas = fn.getTableParameterList()
    t_campos = tablas.getTable("FIELDS")
    for c in campos:
        t_campos.appendRow()
        t_campos.setValue("FIELDNAME", c)
    t_opc = tablas.getTable("OPTIONS")
    for o in opciones:
        if len(o) > 72:
            raise ValueError(f"Condicion de mas de 72 caracteres: {o}")
        t_opc.appendRow()
        t_opc.setValue("TEXT", o)
    try:
        fn.execute(destino)
    except Exception as e:
        if "TABLE_WITHOUT_DATA" in str(e):
            return []
        raise

    # Cortar por posicion y no por "|", porque el texto del documento puede traer ese caracter
    t_campos = fn.getTableParameterList().getTable("FIELDS")
    cortes = []
    for i in range(t_campos.getNumRows()):
        t_campos.setRow(i)
        ini = int(t_campos.getString("OFFSET"))
        cortes.append((ini, ini + int(t_campos.getString("LENGTH"))))
    datos = fn.getTableParameterList().getTable("DATA")
    res = []
    for i in range(datos.getNumRows()):
        datos.setRow(i)
        wa = datos.getString("WA")
        res.append([wa[a:b].strip() for a, b in cortes])
    return res


def con_reintento(fn, *args, **kw):
    for intento in (1, 2, 3):
        try:
            return fn(*args, **kw)
        except Exception as e:
            if intento == 3 or "OutOfMemory" in str(e) or "NOT_AUTHORIZED" in str(e):
                raise
            time.sleep(5 * intento)


# -----------------------------------------------------------------------------
# Descarga de una cuenta
# -----------------------------------------------------------------------------
def bajar_rango(destino, tabla, soc, cuenta, d0, d1):
    """Todo lo de una cuenta entre dos fechas. Si no cabe en una llamada, la divide en
    meses y luego en dias: asi casi nunca hace falta paginar y no se repiten filas."""
    opciones = [f"BUKRS = '{soc}' AND HKONT = '{cuenta}'",
                f"AND BUDAT >= '{d0:%Y%m%d}' AND BUDAT <= '{d1:%Y%m%d}'"]
    filas = con_reintento(leer_tabla, destino, tabla, CAMPOS, opciones)
    if len(filas) < PAGINA:
        return filas

    if (d0.year, d0.month) != (d1.year, d1.month):
        res = []
        for m in range(d0.month, d1.month + 1):
            ult = calendar.monthrange(d0.year, m)[1]
            res += bajar_rango(destino, tabla, soc, cuenta,
                               datetime(d0.year, m, 1), datetime(d0.year, m, ult))
        return res
    if d0 != d1:
        res = []
        for d in range(d0.day, d1.day + 1):
            dia = datetime(d0.year, d0.month, d)
            res += bajar_rango(destino, tabla, soc, cuenta, dia, dia)
        return res

    saltar = PAGINA                       # un solo dia con mas de 50,000 lineas
    while True:
        pag = con_reintento(leer_tabla, destino, tabla, CAMPOS, opciones, PAGINA, saltar)
        filas += pag
        saltar += len(pag)
        if len(pag) < PAGINA:
            return filas


def bajar_cuenta(destino, soc, cuenta, d0, d1, cache):
    import pandas as pd
    filas = []
    for tabla in ("BSIS", "BSAS"):
        filas += bajar_rango(destino, tabla, soc, cuenta, d0, d1)
    df = pd.DataFrame(filas, columns=CAMPOS)
    n = len(df)
    df = df.drop_duplicates(subset=["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI"])
    repetidas = n - len(df)
    monto = pd.to_numeric(df["DMBTR"], errors="raise").astype(float)
    df["IMPORTE"] = monto.where(df["SHKZG"] != "H", -monto).round(2)
    df["MES"] = df["BUDAT"].str[4:6].astype(int) if len(df) else 0
    df = df.drop(columns=["DMBTR", "BUKRS"])
    ruta = os.path.join(cache, cuenta + ".pkl")
    df.to_pickle(ruta + ".tmp")
    os.replace(ruta + ".tmp", ruta)
    return len(df), repetidas


# -----------------------------------------------------------------------------
# Nombres de cuentas y saldos del mayor (para el control)
# -----------------------------------------------------------------------------
def bloques(lista, n):
    for i in range(0, len(lista), n):
        yield lista[i:i + n]


def condicion_cuentas(campo, cuentas):
    lineas = [f"AND ( {campo} = '{cuentas[0]}'"]
    lineas += [f"OR {campo} = '{c}'" for c in cuentas[1:]]
    lineas[-1] += " )"
    return lineas


def nombres_cuentas(destino, cuentas):
    nombres = {}
    for b in bloques(cuentas, 20):
        for sak, txt in con_reintento(leer_tabla, destino, "SKAT", ["SAKNR", "TXT50"],
                                      ["SPRAS = 'S'"] + condicion_cuentas("SAKNR", b)):
            nombres.setdefault(sak, txt)
    return nombres


def saldos_mayor(destino, soc, cuentas, ejercicios):
    """Movimiento por periodo segun el mayor de SAP. {(cuenta, ejercicio, periodo): saldo}
    Prueba el mayor nuevo y luego el clasico; si no hay acceso devuelve (None, motivo)."""
    campos_h = [f"HSL{i:02d}" for i in range(1, 17)]
    motivo = ""
    for tabla, c_soc, ledger in (("FAGLFLEXT", "RBUKRS", "0L"), ("GLT0", "BUKRS", "00")):
        try:
            res, hay = {}, False
            for ej in ejercicios:
                for b in bloques(cuentas, 20):
                    filas = leer_tabla(destino, tabla, ["RACCT"] + campos_h,
                                       [f"RLDNR = '{ledger}' AND RRCTY = '0' AND RVERS = '001'",
                                        f"AND {c_soc} = '{soc}' AND RYEAR = '{ej}'"]
                                       + condicion_cuentas("RACCT", b))
                    for f in filas:
                        hay = True
                        for i, v in enumerate(f[1:], 1):
                            v = v.replace(" ", "")
                            v = -float(v[:-1]) if v.endswith("-") else float(v or 0)
                            k = (f[0], ej, i)
                            res[k] = res.get(k, 0.0) + v
            if hay:
                return res, tabla
            motivo += f"{tabla}: sin datos. "
        except Exception as e:
            motivo += f"{tabla}: {str(e).splitlines()[0][:120]}. "
    return None, motivo.strip()


# -----------------------------------------------------------------------------
# Excel
# -----------------------------------------------------------------------------
def estilos():
    from openpyxl.styles import Alignment, Font, PatternFill
    return {"enc": (Font(name="Arial", size=10, bold=True, color="FFFFFF"),
                    PatternFill("solid", fgColor="1F3864"),
                    Alignment(horizontal="center", vertical="center", wrap_text=True)),
            "tot": Font(name="Arial", size=10, bold=True),
            "norm": Font(name="Arial", size=10),
            "tit": Font(name="Arial", size=12, bold=True),
            "rojo": PatternFill("solid", fgColor="FFC7CE")}


def celda(ws, valor, font=None, fill=None, alin=None, fmt=None):
    from openpyxl.cell import WriteOnlyCell
    c = WriteOnlyCell(ws, value=valor)
    if font: c.font = font
    if fill: c.fill = fill
    if alin: c.alignment = alin
    if fmt: c.number_format = fmt
    return c


def hoja(wb, nombre, encabezados, anchos, est, titulo=None, notas=()):
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet(nombre)
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    fila = 1
    n_previas = (1 if titulo else 0) + len(notas) + (1 if titulo or notas else 0)
    fila += n_previas
    ws.freeze_panes = f"A{fila + 1}"
    if titulo:
        ws.append([celda(ws, titulo, est["tit"])])
    for n in notas:
        ws.append([celda(ws, n, est["norm"])])
    if n_previas:
        ws.append([])
    f, p, al = est["enc"]
    ws.append([celda(ws, h, f, p, al) for h in encabezados])
    return ws, fila


NUM = "#,##0.00"

ENC_DETALLE = ["Sociedad", "Cuenta", "Nombre de la cuenta", "Indicador de impuesto",
               "Fecha contable", "Mes", "Ejercicio/Periodo SAP", "No. documento", "Posición", "Clase doc.",
               "Referencia", "D/H", "Importe en moneda local", "Asignación", "Centro de costo",
               "Fecha documento", "Texto"]
ANCHOS_DETALLE = [10, 13, 46, 12, 12, 6, 13, 13, 9, 8, 19, 6, 17, 20, 13, 12, 48]


def fecha(s):
    try:
        return datetime(int(s[:4]), int(s[4:6]), int(s[6:8]))
    except ValueError:
        return None


def limpio(s):
    """Quita caracteres de control que Excel no acepta."""
    return s if s.isprintable() else "".join(ch for ch in s if ch.isprintable())


def escribir_detalle(wb, nombre, df, soc, nombres, est):
    ws, _ = hoja(wb, nombre, ENC_DETALLE, ANCHOS_DETALLE, est)
    ws.auto_filter.ref = f"A1:Q{len(df) + 1}"
    fechas = {s: fecha(s) for s in set(df["BUDAT"]) | set(df["BLDAT"])}

    def f_celda(s):
        v = fechas[s]
        return None if v is None else celda(ws, v, fmt="dd/mm/yyyy")

    cols = ["HKONT", "MWSKZ", "BUDAT", "MES", "GJAHR", "MONAT", "BELNR", "BUZEI", "BLART", "XBLNR",
            "SHKZG", "IMPORTE", "ZUONR", "KOSTL", "BLDAT", "SGTXT"]
    for (cta, ind, bud, mes, gj, per, bel, buz, cl, ref, dh, imp, zu, ko, bld, tx) in \
            zip(*[df[c].tolist() for c in cols]):
        tx, ref, zu = limpio(tx), limpio(ref), limpio(zu)
        # Un texto que empieza con "=" se guardaria como formula
        if tx[:1] == "=": tx = " " + tx
        if ref[:1] == "=": ref = " " + ref
        if zu[:1] == "=": zu = " " + zu
        ws.append([soc, cta, nombres.get(cta, ""), ind, f_celda(bud), mes, f"{gj}/{per}", bel, buz, cl,
                   ref, dh, celda(ws, imp, fmt=NUM), zu, ko, f_celda(bld), tx])


def main():
    a = leer_argumentos()
    t0 = time.time()
    soc, m0, m1, anio = a.sociedad, a.m0, a.m1, a.anio
    d0 = datetime(anio, m0, 1)
    d1 = datetime(anio, m1, calendar.monthrange(anio, m1)[1])
    meses = list(range(m0, m1 + 1))
    etiqueta = f"{soc}_{anio}_{m0:02d}" + (f"-{m1:02d}" if m1 != m0 else "")

    print("=" * 74)
    print("  MOVIMIENTOS POR CUENTA CON INDICADOR DE IMPUESTO  v1.0")
    print(f"  Sociedad {soc} | {d0:%d/%m/%Y} a {d1:%d/%m/%Y} | {len(a.lista)} cuentas")
    print("=" * 74, flush=True)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    cache = os.path.join(OUTPUT_DIR, "cache_movimientos", etiqueta)
    if not a.continuar and os.path.isdir(cache):
        shutil.rmtree(cache)
    os.makedirs(cache, exist_ok=True)

    import pandas as pd
    from openpyxl import Workbook

    print("Conectando a SAP...", flush=True)
    destino = conectar()
    nombres = nombres_cuentas(destino, a.lista)
    print(f"  Conectado. Nombres encontrados: {len(nombres)} de {len(a.lista)} cuentas", flush=True)

    # --- 1. Descarga --------------------------------------------------------
    pendientes = [c for c in a.lista if not os.path.exists(os.path.join(cache, c + ".pkl"))]
    if len(pendientes) < len(a.lista):
        print(f"  Reutilizando {len(a.lista) - len(pendientes)} cuentas ya bajadas")
    errores, hechas = {}, 0
    with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, a.hilos)) as ex:
        futs = {ex.submit(bajar_cuenta, destino, soc, c, d0, d1, cache): c for c in pendientes}
        for fut in concurrent.futures.as_completed(futs):
            c = futs[fut]
            hechas += 1
            try:
                n, rep = fut.result()
                extra = f"  (se quitaron {rep} repetidas)" if rep else ""
                print(f"  [{hechas}/{len(pendientes)}] {c}: {n:,} lineas{extra}   "
                      f"[{(time.time() - t0) / 60:.1f} min]", flush=True)
            except Exception as e:
                errores[c] = str(e).splitlines()[0][:200]
                print(f"  [{hechas}/{len(pendientes)}] {c}: ERROR {errores[c]}", flush=True)

    # --- 2. Resumenes -------------------------------------------------------
    print("Armando resumen...", flush=True)
    partes, por_periodo, n_mes, n_cta = [], [], {m: 0 for m in meses}, {}
    for c in a.lista:
        ruta = os.path.join(cache, c + ".pkl")
        if not os.path.exists(ruta):
            continue
        df = pd.read_pickle(ruta)
        n_cta[c] = len(df)
        if df.empty:
            continue
        for m, n in df["MES"].value_counts().items():
            n_mes[int(m)] += int(n)
        partes.append(df.groupby(["HKONT", "MWSKZ", "MES"], as_index=False)["IMPORTE"].sum())
        por_periodo.append(df.groupby(["HKONT", "GJAHR", "MONAT"], as_index=False)["IMPORTE"].sum())
    total = sum(n_mes.values())
    if total == 0 and not errores:
        print("SAP no devolvio movimientos para esas cuentas y fechas. No se genera Excel.")
        return 1
    resumen, pares = {}, {}
    if partes:
        for cta, ind, m, v in pd.concat(partes).itertuples(index=False):
            resumen.setdefault((cta, ind), {})[int(m)] = v
        for cta, gj, per, v in pd.concat(por_periodo).itertuples(index=False):
            pares[(cta, gj, int(per))] = v

    # Control contra el mayor: mismos ejercicios/periodos que aparecen en el detalle
    periodos = sorted({(gj, per) for _, gj, per in pares})
    mayor, fuente = (None, "sin movimientos")
    if periodos:
        mayor, fuente = saldos_mayor(destino, soc, a.lista, sorted({g for g, _ in periodos}))

    # --- 3. Excel -----------------------------------------------------------
    est = estilos()
    sufijo = "_INCOMPLETO" if errores else ""
    base = os.path.join(OUTPUT_DIR, f"Movimientos_Cuentas_{etiqueta}{sufijo}")
    generados = []

    wb = Workbook(write_only=True)
    enc = ["Cuenta", "Nombre de la cuenta", "Indicador de impuesto"] + [MESES[m - 1] for m in meses] + ["Total"]
    ws, fe = hoja(wb, "Resumen", enc, [13, 48, 16] + [16] * (len(meses) + 1), est,
                  f"Movimientos por cuenta e indicador de impuesto - {soc} - {d0:%d/%m/%Y} a {d1:%d/%m/%Y}",
                  ["Montos en moneda local. Débito positivo, crédito negativo (las ventas salen en negativo)."])
    orden = {c: i for i, c in enumerate(a.lista)}
    claves = sorted(resumen, key=lambda k: (orden[k[0]], k[1]))
    ws.auto_filter.ref = f"A{fe}:{chr(64 + len(enc))}{fe + len(claves)}"
    tot = {m: 0.0 for m in meses}
    for cta, ind in claves:
        v = resumen[(cta, ind)]
        for m in meses:
            tot[m] += v.get(m, 0.0)
        ws.append([celda(ws, cta, est["norm"]), celda(ws, nombres.get(cta, ""), est["norm"]),
                   celda(ws, ind or SIN_INDICADOR, est["norm"])]
                  + [celda(ws, round(v.get(m, 0.0), 2), est["norm"], fmt=NUM) for m in meses]
                  + [celda(ws, round(sum(v.values()), 2), est["tot"], fmt=NUM)])
    ws.append([celda(ws, "TOTAL", est["tot"]), None, None]
              + [celda(ws, round(tot[m], 2), est["tot"], fmt=NUM) for m in meses]
              + [celda(ws, round(sum(tot.values()), 2), est["tot"], fmt=NUM)])

    # Hoja de control
    notas = []
    if mayor is None:
        notas.append(f"No se pudo comparar contra el mayor de SAP ({fuente})")
    else:
        notas.append(f"Compara la suma del detalle contra el movimiento del mayor de SAP (tabla {fuente}), "
                     "mismos periodos. La diferencia debe ser 0.")
    ws, _ = hoja(wb, "Control", ["Cuenta", "Nombre de la cuenta", "Líneas", "Suma del detalle",
                                 "Mayor de SAP", "Diferencia", "Estado"],
                 [13, 48, 12, 18, 18, 16, 60], est, "Control de la descarga por cuenta", notas)
    con_dif, sin_mov = [], []
    for c in a.lista:
        det = round(sum(v for (k, _, _), v in pares.items() if k == c), 2)
        may = None if mayor is None else round(sum(mayor.get((c, g, p), 0.0) for g, p in periodos), 2)
        dif = None if may is None else round(det - may, 2)
        if c in errores:
            estado = "ERROR al bajar: " + errores[c]
        elif dif is not None and abs(dif) >= 0.01:
            estado = "Revisar: no coincide con el mayor"
            con_dif.append((c, dif))
        elif n_cta.get(c, 0) == 0:
            estado = "Sin movimientos en el rango" + ("" if c in nombres else " (verificar el código: no aparece en el plan de cuentas)")
            sin_mov.append(c)
        else:
            estado = "OK" if may is not None else "Sin comparar"
        pinta = est["rojo"] if (c in errores or (dif is not None and abs(dif) >= 0.01)) else None
        ws.append([celda(ws, c, est["norm"]), celda(ws, nombres.get(c, ""), est["norm"]),
                   celda(ws, n_cta.get(c, 0), est["norm"], fmt="#,##0"),
                   celda(ws, det, est["norm"], fmt=NUM), celda(ws, may, est["norm"], fmt=NUM),
                   celda(ws, dif, est["norm"], pinta, fmt=NUM), celda(ws, estado, est["norm"], pinta)])

    # Detalle: una hoja por mes; si no cabe en un archivo, se reparte en varios
    def mes_completo(m):
        dfs = []
        for c in a.lista:
            ruta = os.path.join(cache, c + ".pkl")
            if n_cta.get(c):
                d = pd.read_pickle(ruta)
                d = d[d["MES"] == m]
                if len(d):
                    dfs.append(d.sort_values(["BUDAT", "BELNR", "BUZEI"]))
        return pd.concat(dfs, ignore_index=True)

    varios = total > MAX_FILAS_ARCHIVO
    if varios:
        wb.save(base + "_Resumen.xlsx")
        generados.append(base + "_Resumen.xlsx")
        wb, en_archivo, num = None, 0, 0

    def cerrar(wb_):
        ruta = f"{base}_Detalle_{num:02d}.xlsx"
        wb_.save(ruta)
        generados.append(ruta)
        print(f"  Guardado {os.path.basename(ruta)}   [{(time.time() - t0) / 60:.1f} min]", flush=True)

    for m in meses:
        if not n_mes[m]:
            continue
        print(f"Escribiendo {MESES[m - 1]}: {n_mes[m]:,} lineas...", flush=True)
        df = mes_completo(m)
        if not varios:
            escribir_detalle(wb, f"{m:02d}_{MESES[m - 1]}", df, soc, nombres, est)
            continue
        trozos = [df.iloc[i:i + MAX_FILAS_ARCHIVO] for i in range(0, len(df), MAX_FILAS_ARCHIVO)]
        for i, t in enumerate(trozos, 1):
            if wb is not None and en_archivo + len(t) > MAX_FILAS_ARCHIVO:
                cerrar(wb)
                wb = None
            if wb is None:
                wb, en_archivo, num = Workbook(write_only=True), 0, num + 1
            parte = f"_p{i}" if len(trozos) > 1 else ""
            escribir_detalle(wb, f"{m:02d}_{MESES[m - 1]}{parte}", t, soc, nombres, est)
            en_archivo += len(t)
    if varios:
        if wb is not None:
            cerrar(wb)
    else:
        wb.save(base + ".xlsx")
        generados.append(base + ".xlsx")

    # --- 4. Cierre ----------------------------------------------------------
    print("=" * 74)
    print(f"  Lineas: {total:,} | Total neto: {sum(tot.values()):,.2f} | {(time.time() - t0) / 60:.1f} min")
    if mayor is None:
        print(f"  Control contra el mayor: no disponible ({fuente})")
    elif con_dif:
        print(f"  Control contra el mayor: {len(con_dif)} cuentas con diferencia (ver hoja Control)")
        for c, d in con_dif:
            print(f"     {c}: {d:,.2f}")
    else:
        print(f"  Control contra el mayor ({fuente}): todas las cuentas bajadas coinciden")
    if sin_mov:
        print(f"  Cuentas sin movimientos: {', '.join(sin_mov)}")
    for g in generados:
        print("  Archivo: " + g)
    if errores:
        print(f"  ATENCION: {len(errores)} cuentas NO se pudieron bajar: {', '.join(errores)}")
        print("  Vuelve a correr el mismo comando agregando  --continuar")
        return 1
    print("=" * 74)
    return 0


if __name__ == "__main__":
    codigo = 1
    try:
        codigo = main()
    except KeyboardInterrupt:
        print("\nCancelado por el usuario. Para seguir donde quedo, agrega  --continuar")
    except Exception as e:
        print("\nERROR: " + str(e))
        traceback.print_exc()
    finally:
        # No dejar en disco el archivo de conexion (contiene la clave)
        try:
            os.remove(os.path.join(CONFIG_DIR, DEST_NAME + ".jcoDestination"))
        except OSError:
            pass
    sys.exit(codigo)
