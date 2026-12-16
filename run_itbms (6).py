#!/usr/bin/env python
# =============================================================================
# run_itbms.py - ITBMS Report Generator (SAP Direct via JCo)
# InServicios Panama - Auto-triggered from Excel Control Panel
# =============================================================================
# VERSION: 4.2 - Feedback de Finanzas del 16-dic-2026
# - Hoja nueva "Dif_Decimales_Debito" (ambas sociedades): por documento, base
#   gravada x tasa contra el debito fiscal contabilizado, para C5 (10%) y C4
#   (7%), con la diferencia por decimales. Equivale a la hoja "indicador c5 i4
#   vs debito fiscal" de Finanzas. Sale de la tabla de impuestos de SAP (BSET).
# - Tesoro Nacional: si el nombre contiene TESORO NAL y ADUANA, siempre se
#   cambia a Jaime R Sevillano (tipo N), sin importar el tipo de documento.
# - NP00 casilla 39: importaciones = proveedores tipo E con cualquier indicador
#   (sin las filas de credito fiscal de aduana, que no tienen indicador);
#   locales = I0 + I1 + IA menos importaciones (regla de Finanzas).
# =============================================================================
# VERSION: 4.1 - NP00 con las mismas mejoras de DC00 (Dic 2026)
# - NP00: el formulario ITBMS_CN sale en el formato oficial de Finanzas (hoja
#   "ITBMS 11"), armado con las filas NP00 de BD_Cuentas_Formulario. Las cuentas
#   de venta con indicador que no estan en la base salen en rojo (I-K) y en la
#   hoja Cuentas_No_Listadas.
# - NP00: el credito sale del Informe_Compras (solo filas con Suma = S), igual
#   que DC00. La fila 115 compara contra las cuentas y muestra el ITBMS de las
#   filas con N.
# - NP00: los asientos manuales y los ajustes manuales de POS de la cuenta
#   S2562010TP se presentan como I3 (casilla 26), como en el oficial.
# - Documentos manuales exentos con estado "Manual_4000_Incluir?" o
#   "Manual_4300_Incluir?": salen con Suma = N; Finanzas decide.
# - Documento manual 4xxx con ITBMS cuya tasa por linea no es 7% ni 10%: la
#   linea con ITBMS pasa a I2 con base = ITBMS / 7% y el exceso se resta de las
#   lineas exentas del mismo documento (el total del documento no cambia).
# - Tesoro Nacional renombrado a Jaime R Sevillano sale con tipo N.
# - Credito fiscal de aduana cuyo unico proveedor encontrado es el Tesoro
#   Nacional: se marca "proveedor no identificado" para revision.
# =============================================================================
# VERSION: 4.0 - Bases en ITBMS_Control y formulario DC00 en formato oficial (Dic 2026)
# - Bases de datos en el libro de control (ITBMS_Control.xlsm, misma carpeta):
#     BD_Cuentas_Formulario : fila del formulario, cuenta, indicador y operacion
#     BD_Proveedores        : nombre, tipo de persona, RUC y DV
#     BD_Indicadores        : indicadores de impuesto
#   Si el libro o una hoja no existe se usa config/Proveedores.xlsx como antes.
#   Guardar ITBMS_Control antes de correr: el reporte lee lo guardado en disco.
# - DC00: el formulario ITBMS_CN sale en el formato oficial de Finanzas
#   (ITBMS-DCSA). Cada linea de ingresos se arma con las cuentas e indicadores
#   de BD_Cuentas_Formulario. Las cuentas de venta con indicador que no estan
#   en la base aparecen en rojo (columnas I-K) y en la hoja Cuentas_No_Listadas;
#   suman en el total del bloque, no quedan dentro del redondeo.
# - RUC y DV del Informe_Compras salen de BD_Proveedores cuando el proveedor
#   esta en la base (antes solo se tomaba el tipo de persona; RUC y DV venian
#   de SAP, truncados).
# - NP00 conserva su formulario actual.
# =============================================================================
# VERSION: 3.11 - Informe_Compras con columna "Suma" (S/N) por documento (Dic 2026)
# - Informe_Compras: nueva columna amarilla N "Suma" (S/N) y columna O "Nota".
#   Solo las filas con S suman en el formulario, en el resumen por indicador y
#   en la conciliacion. Las filas con N quedan visibles en gris. Finanzas cambia
#   S/N en la celda y todo se recalcula (formula viva).
# - Quedan VISIBLES con N (antes no aparecian): documentos manuales 04*/4* que
#   las reglas excluyen, los asientos manuales de la cuenta de ITBMS (sin
#   indicador) y los documentos compensados (ej. accrual de ICO). Se elimina
#   la hoja Asientos_Manuales: esas lineas ahora son filas del informe.
# - Regla nueva: documento manual 04*/4* con referencia "RECLASIFICACION" sale
#   con N (criterio de Finanzas, dic-2026).
# - ITBMS POS/MPOS pasa a I2 (casilla 22), criterio de Finanzas dic-2026. Se
#   agrega la fila "ITBMS POS - ajustes manuales": asientos manuales de la
#   cuenta S2562010TP con referencia "IMPUESTO ITBMS" (S por defecto).
# - Creditos fiscales de aduana: la columna de documento muestra la tasa real
#   (7% o 10%); antes mostraba siempre "7%". Si no se identifica el proveedor,
#   el estado es "Creditos_Fiscales / proveedor no identificado", con nota.
#   Segunda busqueda del proveedor por las posiciones del propio documento.
# - config/Asientos_Manuales_Incluir.xlsx y _Excluir.xlsx (opcionales) fijan
#   S o N por numero de documento para cualquier fila del informe.
# - NP00: mismo informe; su credito sigue anclado a las cuentas de ITBMS.
# =============================================================================
# VERSION: 3.10 - DC00: credito fiscal desde el Informe de Compras (Dic 2026)
# - DC00: el credito fiscal del formulario sale del Informe_Compras, igual que
#   el oficial de Finanzas (antes se forzaba al saldo de las cuentas de ITBMS).
#   Total credito = ITBMS del informe + asientos manuales marcados con S.
# - DC00: los asientos manuales (hoja Asientos_Manuales) salen con N por
#   defecto: no cuentan como credito hasta que Finanzas los marque con S.
#   Archivo opcional config/Asientos_Manuales_Incluir.xlsx (Sociedad, Ejercicio,
#   No_doc, Motivo) para dejarlos en S en cada corrida.
# - DC00: fila 80 = cuentas de ITBMS vs credito del formulario, con la
#   diferencia no explicada (debe ser 0).
# - Resumen_Cuentas_ITBMS: junto a cada cuenta de credito se muestra lo
#   incluido desde el informe, los asientos manuales incluidos, la diferencia
#   y una nota con el motivo.
# - NP00 no cambia (asientos manuales con S por defecto, como en v3.9).
# =============================================================================
# VERSION: 3.9 - Asientos manuales: neteo automatico e incluir/excluir (Dic 2026)
# - NETEO: un documento del Informe_Compras cuyo ITBMS sale de lineas SIN
#   indicador de impuesto en S2561010TP/S2562010TP, y que esta compensado en
#   las mismas cuentas por otro documento de signo contrario e igual monto
#   (ej. accrual de ICO y su reverso), se retira del informe. Ambas sociedades.
# - NUEVA hoja Asientos_Manuales: lista toda linea contabilizada en las cuentas
#   de credito SIN indicador de impuesto que no esta en el informe (no POS/MPOS,
#   no aduana, no cierre). Columna amarilla "Incluir en credito (S/N)":
#   con N el monto sale del credito fiscal del formulario (formula viva).
# - Archivo opcional config/Asientos_Manuales_Excluir.xlsx (Sociedad, Ejercicio,
#   No_doc, Motivo): los documentos listados salen con N en cada corrida.
# - DC00: fila 50 del formulario = asientos manuales incluidos (antes dentro
#   del ajuste por redondeo de la fila 47). Conciliacion_ITBMS los reconoce.
# - Sin asientos manuales el resultado es identico a v3.8.
# =============================================================================
# VERSION: 3.8 - DC00 ingresos por regla universal (Dic 2026)
# - DC00: los ingresos gravados ya no dependen de una lista de cuentas. Toda
#   cuenta de venta (S411*, sin devoluciones S4119*) u otros ingresos (S82*)
#   con indicador C5 va a la casilla 13 (10%) y con C4 a la casilla 11 (7%).
#   Las cuentas no listadas aparecen en una linea propia y visible (fila 11
#   para 7%, fila 26 para exentas) en vez de quedar dentro del "redondeo".
# - DC00: ventas exentas de cerveza y market place incluyen el indicador C1.
# - DC00: las lineas de "no gravadas" S82* excluyen su parte C4/C5 (ya
#   declarada como gravada).
# - Las filas 10 y 15 (redondeo) no cambian de posicion. NP00 no cambia.
# =============================================================================
# VERSION: 3.7.1 - Memoria de la JVM configurable (Dic 2026)
# - Fix "OutOfMemoryError: Java heap space" tras el cambio a Java 11 (Temurin):
#   la JVM arranca con -Xmx tomado de sap_config.ini [ENVIRONMENT]
#   java_max_heap (por defecto 6g). Unico cambio de esta version.
# =============================================================================
# VERSION: 3.7 - Hoja Mezcladores oculta (Sep 2026)
# - La hoja Mezcladores (extracto de ventas del PRDHA) queda oculta: mide las
#   ventas totales del producto, no la base gravada 7% de la casilla 11, y la
#   diferencia (ventas exentas/NC del producto) confundia al cliente.
# =============================================================================
# VERSION: 3.6.2 - FIX orden del modo rango (Sep 2026)
# - El bloque RANGE MODE se ejecuta ahora INMEDIATAMENTE despues de leer los
#   parametros. En v3.6/3.6.1 quedaba despues de calendar.monthrange(), que
#   hacia int("1-3") y crasheaba antes de detectar el rango
#   (ValueError: invalid literal for int() with base 10: '1-3').
# - Los meses hijos de un rango appendean run_log.txt (antes cada hijo lo
#   truncaba y se perdia el log del padre y de los meses previos).
# =============================================================================
# VERSION: 3.6.1 - Tolerancia a params.json con rango sin comillas (Sep 2026)
# - El VBA del ITBMS_Control escribe report_month sin comillas; "1-3" rompia
#   el JSON. El script ahora lo corrige y reintenta. Fix definitivo: agregar
#   comillas en el VBA al escribir report_month.
# =============================================================================
# VERSION: 3.6 - Modo RANGO de meses + performance (Sep 2026)
# - RANGE MODE: report_month acepta "1-8" (misma celda del ITBMS_Control) y
#   genera un Excel por mes reutilizando el flujo probado de un solo mes
#   (subproceso por mes, resumen y status consolidado; mismo fiscal_year
#   para todo el rango; funciona con NP00 y DC00 segun company_code).
# - PERF: BSIS del mes en 4 cortes paralelos de HKONT (cobertura completa
#   por construccion); BSET por lotes de BELNR del mes en vez del anio
#   fiscal completo (patron run_compras v5.0); pool de descargas 4 -> 6.
# =============================================================================
# VERSION: 3.5.1 - Fix len(NaN) en write_dataframe_to_sheet (Sep 2026)
# - Incorpora al canonico el hotfix de pandas 2.x (astype(str) preserva NaN
#   como float) que las entregas v3.2-v3.5 pisaban por partir de una base
#   anterior al arreglo manual en el servidor.
# =============================================================================
# VERSION: 3.5 - MPOS a casilla 26 + metadata I3 (Sep 2026)
# - MPOS/POS: criterio oficial confirmado por partida doble en Ago-2026
#   (formulario ITBMS-DCSA + INFORME 43): el ITBMS de datafono es uso comun.
#   Ahora entra al Informe_Compras como fila I3 ('itbms'/'CAJA'/doc 0000000007)
#   y la casilla 26 lo captura via SUMIF I3; C50 (casilla 22) queda en 0.
#   Cierra el gap de $1,884.27 del formulario de Agosto DC00.
# - Metadata I3 (pendiente de Abril): filas de caja agrupadas por texto SAP,
#   NOMBRE desde el texto (antes NaN), Factura='CAJA', doc '0000000007'.
# - Conciliacion ajustada: la fila MPOS concilia por grupo (como los CF).
# =============================================================================
# VERSION: 3.4 - Hoja Conciliacion_ITBMS
# Changes from v3.3 (Ago 2026):
# - NUEVA hoja Conciliacion_ITBMS (ambas sociedades): cruce por documento entre
#   el ITBMS del Informe_Compras y las cuentas de credito (sin reclasif.), con
#   semaforo de GAP (tolerancia $1), categorias automaticas (conciliados 1-a-1,
#   Creditos Fiscales aduana, POS/MPOS), partidas abiertas con detalle
#   accionable, panel de debito (S2563010TP por indicador + plugs con alerta) y
#   listados completos. GAP impreso en el log de cada corrida.
#   Validado Julio 2026: DC00 gap $0.00 / NP00 gap -$0.98 (= nota ID/I4 oficial).
# =============================================================================
# VERSION: 3.3 - NP00 cierre + pairing CF 1-a-1 + formato oficial
# Changes from v3.2 (Ago 2026):
# - FIX pairing 1-a-1 en Creditos Fiscales: una compensacion 02000* ya no anula
#   multiples facturas del mismo XBLNR/monto (caso IMERYS NP00 Jul: +$1,828.04
#   de credito recuperado; elimina la fila manual "IMERYS 92522-71A" del oficial)
# - NP00 template: plugs de redondeo casillas 11 (fila 10) y 13 (fila 15) vs
#   S2563010TP por indicador; 402 con formulas por indicador (familia desc.) +
#   entradas manuales naranjas (Maquinaria, Devolucion venta exenta - fuente por
#   confirmar con finanzas); checks de debito en fila 42 (G42=10% / H42=7%)
# - COMUN ambas sociedades: importaciones casillas 22/23 = gross-up de Creditos
#   Fiscales por tasa (D48/D51, despeje algebraico); C50 = plug vs credito
#   contabilizado; check de credito en fila 80 (I80)
# - Formato con colores del oficial (azul claro/medio, verde en ITBMS por pagar)
# - Diferencias residuales esperadas NP00 vs oficial: ~$0.98 en credito (nota
#   "ID/I4" del propio oficial: registros con indicador ID que finanzas ajusta a
#   mano) y 402 en 0 hasta entrada manual (sin efecto fiscal)
# =============================================================================
# VERSION: 3.2 - DC00 (DCSA) INGRESOS + COMPRAS branch
# Changes from v3.1 (Ago 2026):
# - NUEVO: override de casillas de COMPRAS 22/23 para DC00 (validado vs
#   oficial Julio 2026, 16/16 lineas al centavo):
#   * Casilla 23: C52 = compras cerveza I5; D51 = importaciones 10% via
#     gross-up de Creditos Fiscales (despeje algebraico por tasa)
#   * Casilla 22: C50 = ITBMS POS/MPOS de S2562010TP (lineas positivas
#     "ITBMS*" excl. intercompany, /0.07) - resuelve el Fix F pendiente;
#     D48 = importaciones 7% CF; C47 = plug de redondeo vs ancla
#   * Ancla de credito: G79 cuadra EXACTO contra S2561010TP+S2562010TP+
#     S2556401TP contabilizadas; auto-check en fila 80 (I80 debe dar 0)
# - Gap total de ITBMS por pagar DC00: de $999,109.70 a $0.08 (residuo
#   conocido de $23 en casilla 18 via % mixto).
# =============================================================================
# VERSION: 3.1 - DC00 (DCSA) INGRESOS branch
# Changes from v3.0 (Aug 2026):
# - NUEVO: seccion INGRESOS especifica para DC00 replicando el proceso oficial
#   de finanzas (hoja ITBMS-DCSA): clasificacion por Indicador_Impuestos de F.01
#   (C5=10%, C4=7%, C1=exento, vacio=segun cuenta), REGALIA = gross-up de gastos
#   ITBMS (S6241200TP + S7537400TP saldo/tasa), DIF REDONDEO = plug contra el
#   debito fiscal contabilizado S2563010TP por indicador, bloque Descuentos 402
#   separado por tasa (wildcards S4119*/S431*/S432*/S437*/S438*).
# - Auto-validacion en ITBMS_CN filas 40-41: debito calculado vs S2563010TP
#   por indicador (C5 y C4). Si CHECK <> 0, revisar clasificacion.
# - % credito mixto (C82/D82) remapeado a celdas DC00 (D4+D12+D17+D27 / D17+D27).
# - NP00 NO se toca: mantiene el template de ingresos original intacto.
# - Residuo conocido DC00: casilla 18 (no gravadas) difiere ~$23 vs oficial por
#   ajuste manual de finanzas en linea "otros" sin cuenta identificable en F.01.
#   Genera CERO debito fiscal (casilla informativa).
# =============================================================================
# VERSION: 3.0 - Full Databricks v4.8 Logic Match
# Changes from v2.0:
# - SGTXT and SKFBT added to BSAK/BSIK download
# - vendor_info groups by document (not doc+lifnr) matching Databricks
# - 4300* ITBMS indicator changed from I3 to I0
# - 4300* Impte_Base uses monto_linea (coalesce SKFBT/DMBTR) - itbms_linea
# - 4300* text matching for ITBMS allocation per vendor line
# - 4300* Estado_Transaccion with full exclusion logic
# - Creditos Fiscales rewritten to match Databricks v4.1:
#   * Full BSEG query for S2556401TP (not from df_cuentas_itbms_2)
#   * Vendor PO lookup (bktxt -> ebeln -> lifnr)
#   * Counterpart 02000* document detection
#   * Reclasificacion ITBMS exclusion
# - ITBMS_CN: Full DGI template with ~100 rows and formulas
#   * INGRESOS section (rows 2-43) with F.01 SUMIFS formulas
#   * COMPRAS section (rows 45-79) with Informe_Compras SUMIF formulas
#   * Calculations (rows 82-90): % credito, gasto, ITBMS por pagar
#   * Reconciliation (rows 96-105): SAP vs DGI comparison
# - Resumen_Cuentas_ITBMS uses SUMIFS formulas (not data dump)
# - NUMBER_FORMAT updated to '#,##0.00_);(#,##0.00)'
# - Combinado_1 filter logic matches Databricks exactly
# =============================================================================
import os
import sys
import json
import time
import traceback
import configparser
import concurrent.futures
from datetime import datetime

# =============================================================================
# STEP 1: Read parameters and configuration
# =============================================================================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# v3.6: acepta la ruta de params como argumento (usado por el modo rango);
# sin argumento se comporta igual que siempre (params.json junto al script)
PARAMS_FILE = sys.argv[1] if len(sys.argv) > 1 else os.path.join(SCRIPT_DIR, "params.json")
CONFIG_FILE = os.path.join(SCRIPT_DIR, "config", "sap_config.ini")
STATUS_FILE = os.path.join(SCRIPT_DIR, "status.json")
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "output")
LOG_FILE = os.path.join(SCRIPT_DIR, "run_log.txt")

# Redirect all print output to log file AND console
import io
class TeeWriter:
    def __init__(self, *writers):
        self.writers = writers
    def write(self, data):
        for w in self.writers:
            try:
                w.write(data)
            except UnicodeEncodeError:
                # Fallback for consoles (Windows cp1252) that can't handle non-ASCII chars.
                # Strip non-encodable chars rather than crash the whole script.
                enc = getattr(w, 'encoding', None) or 'ascii'
                w.write(data.encode(enc, errors='replace').decode(enc, errors='replace'))
            w.flush()
    def flush(self):
        for w in self.writers:
            w.flush()

# v3.6.2: los meses hijos de un rango APPENDEAN al log (cada open 'w' de un
# hijo truncaba lo escrito por el padre y por los meses anteriores)
_log_mode = 'a' if os.environ.get("ITBMS_RANGE_CHILD") == "1" else 'w'
_log_fh = open(LOG_FILE, _log_mode, encoding='utf-8')
sys.stdout = TeeWriter(sys.__stdout__, _log_fh)
sys.stderr = TeeWriter(sys.__stderr__, _log_fh)

RANGE_IDX = 0     # v3.6: >0 cuando este proceso es un mes hijo de un rango
RANGE_TOTAL = 1

def update_status(status, message="", progress=0):
    """Write status file so Excel can poll progress."""
    # v3.6: en modo rango, el hijo escala su progreso al total del rango y
    # nunca escribe COMPLETE (el padre lo escribe al terminar todos los meses)
    if RANGE_IDX:
        progress = int(((RANGE_IDX - 1) + min(progress, 100) / 100.0) / RANGE_TOTAL * 100)
        message = f"[Mes {RANGE_IDX}/{RANGE_TOTAL}] {message}"
        if status == "COMPLETE":
            status = "RUNNING"
    with open(STATUS_FILE, 'w') as f:
        json.dump({
            "status": status,
            "message": message,
            "progress": progress,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }, f)

try:
    update_status("RUNNING", "Initializing...", 0)

    # Read parameters from JSON (written by Excel VBA)
    if not os.path.exists(PARAMS_FILE):
        raise FileNotFoundError(f"params.json not found at {PARAMS_FILE}")

    with open(PARAMS_FILE, 'r') as f:
        _params_txt = f.read()
    try:
        params = json.loads(_params_txt)
    except json.JSONDecodeError:
        # v3.6.1: el VBA escribe report_month sin comillas; con un rango
        # ("1-3") eso es JSON invalido ("Expecting ',' delimiter"). Se
        # envuelven en comillas los valores tipo N-M y se reintenta.
        import re as _re
        _fixed = _re.sub(r':\s*(\d+\s*-\s*\d+)\s*([,}\r\n])', r': "\1"\2', _params_txt)
        params = json.loads(_fixed)
        print("params.json: valor de rango sin comillas corregido automaticamente")

    REPORT_YEAR = str(params.get("report_year", "2025"))
    REPORT_MONTH = str(params.get("report_month", "6"))
    BUKRS = str(params.get("company_code", "NP00"))
    GJAHR = str(params.get("fiscal_year", "2026"))

    # =========================================================================
    # v3.6.2 RANGE MODE (movido ANTES de todo calculo con el mes)
    # FIX: en v3.6/3.6.1 este bloque estaba despues de calendar.monthrange(),
    # que ejecutaba int("1-3") y reventaba antes de llegar aqui. - report_month "1-8" genera un Excel por mes
    # =========================================================================
    # El mismo fiscal_year (GJAHR) aplica a todo el rango, tal como lo captura
    # el ITBMS_Control (Report Year + Fiscal Year). Si un rango cruzara de anio
    # fiscal, correr dos rangos. Cada mes corre el flujo probado de un solo mes
    # como subproceso; el padre orquesta, resume y escribe el status final.
    RANGE_IDX = int(params.get("_range_index", 0))
    RANGE_TOTAL = int(params.get("_range_total", 1))

    _rm_raw = str(params.get("report_month", "")).strip()
    if "-" in _rm_raw and not RANGE_IDX:
        import subprocess
        _p0, _p1 = _rm_raw.split("-", 1)
        _m0, _m1 = int(_p0), int(_p1)
        if _m1 < _m0:
            _m0, _m1 = _m1, _m0
        _months = list(range(_m0, _m1 + 1))
        _n = len(_months)
        print(f"RANGE MODE: {_n} meses ({_m0:02d} a {_m1:02d}) | BUKRS={BUKRS} | "
              f"REPORT_YEAR={REPORT_YEAR} | GJAHR={GJAHR}")
        print("Se generara un Excel independiente por mes (declaracion DGI mensual).")
        _range_t0 = time.time()
        _resumen = []
        for _ix, _m in enumerate(_months, 1):
            _mt0 = time.time()
            _cp = dict(params)
            _cp["report_month"] = str(_m)
            _cp["_range_index"] = _ix
            _cp["_range_total"] = _n
            _cpf = os.path.join(SCRIPT_DIR, f"params_range_{BUKRS}_{_m:02d}.json")
            with open(_cpf, "w") as _f:
                json.dump(_cp, _f)
            print(f"\n{'='*70}\nRANGE: iniciando mes {_m:02d} ({_ix}/{_n})\n{'='*70}")
            _env = dict(os.environ)
            _env["ITBMS_RANGE_CHILD"] = "1"
            _rc = subprocess.call([sys.executable, os.path.abspath(__file__), _cpf], env=_env)
            _mins = (time.time() - _mt0) / 60.0
            _resumen.append((_m, _rc, _mins))
            print(f"RANGE: mes {_m:02d} termino rc={_rc} en {_mins:.1f} min")
            try:
                os.remove(_cpf)
            except OSError:
                pass
        _ok = sum(1 for _, _rc, _ in _resumen if _rc == 0)
        print(f"\n{'='*70}")
        print(f"RANGE RESUMEN: {_ok}/{_n} meses OK en {(time.time()-_range_t0)/60.0:.1f} min totales")
        for _m, _rc, _mins in _resumen:
            print(f"  mes {_m:02d}: {'OK' if _rc == 0 else 'ERROR rc=%s' % _rc} ({_mins:.1f} min)")
        if _ok == _n:
            update_status("COMPLETE", f"Rango {_m0:02d}-{_m1:02d} {BUKRS}: {_n} reportes generados", 100)
        else:
            update_status("ERROR", f"Rango {_m0:02d}-{_m1:02d}: {_ok}/{_n} meses OK - ver run_log", 100)
        sys.exit(0 if _ok == _n else 1)

    # Derived parameters
    MONAT = REPORT_MONTH.zfill(2)
    MONTH_NAMES = {
        '01': 'Enero', '02': 'Febrero', '03': 'Marzo', '04': 'Abril',
        '05': 'Mayo', '06': 'Junio', '07': 'Julio', '08': 'Agosto',
        '09': 'Septiembre', '10': 'Octubre', '11': 'Noviembre', '12': 'Diciembre'
    }
    MONTH_NAME = MONTH_NAMES.get(MONAT, f"Mes_{MONAT}")

    import calendar
    last_day = calendar.monthrange(int(REPORT_YEAR), int(REPORT_MONTH))[1]
    DATE_START_SAP = f"{REPORT_YEAR}{MONAT}01"       # For SAP RFC queries (YYYYMMDD)
    DATE_END_SAP = f"{REPORT_YEAR}{MONAT}{last_day:02d}"
    DATE_START_DISPLAY = f"{REPORT_YEAR}-{MONAT}-01"  # For pandas comparisons (YYYY-MM-DD)
    DATE_END_DISPLAY = f"{REPORT_YEAR}-{MONAT}-{last_day:02d}"
    # Initially set DATE_START/DATE_END as SAP format (used in RFC calls)
    # After data download, these will be updated to display format
    DATE_START = DATE_START_SAP
    DATE_END = DATE_END_SAP

    OUTPUT_FILENAME = f"ITBMS_{MONTH_NAME}_{BUKRS}_{REPORT_YEAR}.xlsx"

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # ITBMS account lists
    CUENTAS_ITBMS_1 = ['S2561010TP', 'S2562010TP']
    CUENTAS_ITBMS_2 = ['S2556401TP', 'S2563010TP', 'S2563050T0']
    ITBMS_ACCOUNTS = ['S2561010TP', 'S2562010TP']  # For manual doc ITBMS lookup

    TAX_CODES = ['IO', 'I0', 'I1', 'I2', 'I3', 'I4', 'I5', 'IA', 'IB', 'IC', 'ID', 'J6', '2']

    # v4.4: Datos de Jaime R Sevillano (Tesoro Nacional replacement)
    JAIME_SEVILLANO_NOMBRE = "JAIME R SEVILLANO"
    JAIME_SEVILLANO_RUC = "8-364-119"
    JAIME_SEVILLANO_DV = "34"
    TESORO_NACIONAL_LIFNR = "0000901756"

    EXCLUSION_KEYWORDS = [
        'VIATICO', 'VIÁTICO', 'LIQUIDACION',
        'ANULACION', 'REVERSION', 'IMPUESTO', 'TESORO', 'PROVISION',
        'MUNICIPIO',
        'LEASIN', 'LEASI', 'LEASE', 'LEASING'
    ]

    # CUSTOMER FEEDBACK (Apr 2026, NP00 Caso B): REEMBOLSO/REMBOLSO are special-cased.
    # They should ONLY exclude when found in the Referencia field (XBLNR/Factura),
    # NOT in line item or header text fields. The rationale: docs frequently have
    # "Reembolso" in their position/header texts (e.g., "Reembolso expatriado marzo 2026")
    # but represent legitimate reportable expenses to vendors. Only when the vendor's
    # actual invoice reference itself contains "Reembolso" does the doc represent a
    # true employee reimbursement that should be excluded from the ITBMS report.
    REEMBOLSO_KEYWORDS = ['REEMBOLSO', 'REMBOLSO']

    # NAME1 (vendor name) uses a REDUCED keyword list. The LEASING-family
    # words are removed because some legitimate vendors are named e.g.
    # "ARREND LEASING S A" - their company name contains "LEASING" but
    # individual transactions are not operational leasing. LEASING words
    # remain in the scan for transactional fields (sgtxt, BKTXT, etc.)
    # where they actually indicate a leasing operation.
    LEASING_KEYWORDS = {'LEASIN', 'LEASI', 'LEASE', 'LEASING'}
    EXCLUSION_KEYWORDS_NAME1 = [kw for kw in EXCLUSION_KEYWORDS if kw not in LEASING_KEYWORDS]

    # Read SAP config
    config = configparser.ConfigParser()
    config.read(CONFIG_FILE)
    SAP_HOST = config.get("SAP", "ashost")
    SAP_SYSNR = config.get("SAP", "sysnr")
    SAP_CLIENT = config.get("SAP", "client")
    SAP_USER = config.get("SAP", "user")
    SAP_PASSWD = config.get("SAP", "passwd")
    JAVA_HOME = config.get("ENVIRONMENT", "java_home")
    SAPJCO_JAR = config.get("ENVIRONMENT", "sapjco_jar")
    SAPJCO_DIR = config.get("ENVIRONMENT", "sapjco_dir")
    PROVEEDORES_PATH = os.path.join(SCRIPT_DIR, "config", config.get("FILES", "proveedores"))

    update_status("RUNNING", "Loading libraries...", 5)

    # =============================================================================
    # STEP 2: Setup JVM and SAP Connection
    # =============================================================================
    os.environ['JAVA_HOME'] = JAVA_HOME
    os.environ['PATH'] = JAVA_HOME + r'\bin;' + os.environ['PATH']
    os.environ['CLASSPATH'] = SAPJCO_JAR
    os.environ['PATH'] = SAPJCO_DIR + ';' + os.environ['PATH']

    # Memoria maxima de la JVM (Java heap). Con Java 11 (Temurin) el limite por
    # defecto se queda corto para las descargas grandes en paralelo y SAP JCo
    # falla con "OutOfMemoryError: Java heap space". Se puede ajustar en
    # sap_config.ini, seccion [ENVIRONMENT]: java_max_heap = 6g
    # Debe fijarse ANTES de importar jnius (la JVM arranca en ese import).
    JAVA_MAX_HEAP = config.get("ENVIRONMENT", "java_max_heap", fallback="6g").strip()
    import jnius_config
    if not jnius_config.vm_running:
        jnius_config.add_options('-Xmx' + JAVA_MAX_HEAP)
    print(f"JVM max heap: -Xmx{JAVA_MAX_HEAP}")

    from jnius import autoclass
    import pandas as pd
    import numpy as np

    update_status("RUNNING", "Connecting to SAP...", 10)

    # Connect to SAP
    JCoDestinationManager = autoclass("com.sap.conn.jco.JCoDestinationManager")

    # JCo looks for .jcoDestination file in the current working directory
    config_dir = os.path.join(SCRIPT_DIR, "config")
    os.makedirs(config_dir, exist_ok=True)
    original_cwd = os.getcwd()
    os.chdir(config_dir)

    dest_name = "SAP_CONNECT"
    dest_file = dest_name + ".jcoDestination"

    # Write .jcoDestination file using plain Python (avoids Java I/O issues)
    with open(dest_file, 'w') as f:
        f.write(f"jco.client.ashost={SAP_HOST}\n")
        f.write(f"jco.client.sysnr={SAP_SYSNR}\n")
        f.write(f"jco.client.client={SAP_CLIENT}\n")
        f.write(f"jco.client.user={SAP_USER}\n")
        f.write(f"jco.client.passwd={SAP_PASSWD}\n")

    destination = JCoDestinationManager.getDestination(dest_name)

    update_status("RUNNING", "SAP connected successfully", 15)

    # =============================================================================
    # STEP 3: RFC_READ_TABLE helper (exact copy from working notebook)
    # =============================================================================
    def read_sap_table(destination, table_name, fields=None, options=None, max_rows=0, batch_size=50000):
        # PERF: default batch_size increased 10k → 50k. Cuts roundtrips per table by 5x.
        # SAP RFC_READ_TABLE handles 50k rows comfortably; the bottleneck is per-call
        # network/SAP overhead, so fewer/larger calls win.
        repo = destination.getRepository()
        func_template = repo.getFunctionTemplate("RFC_READ_TABLE")

        if func_template is None:
            raise Exception("RFC_READ_TABLE not found. Check SAP authorizations.")

        all_data = []
        row_offset = 0
        total_rows_read = 0

        while True:
            function = func_template.getFunction()
            imports = function.getImportParameterList()

            imports.setValue("QUERY_TABLE", table_name)
            imports.setValue("DELIMITER", "|")
            imports.setValue("ROWSKIPS", str(row_offset))

            if max_rows > 0:
                remaining = max_rows - total_rows_read
                imports.setValue("ROWCOUNT", str(min(batch_size, remaining)))
            else:
                imports.setValue("ROWCOUNT", str(batch_size))

            if fields:
                fields_table = function.getTableParameterList().getTable("FIELDS")
                for f in fields:
                    fields_table.appendRow()
                    fields_table.setValue("FIELDNAME", f)

            if options:
                options_table = function.getTableParameterList().getTable("OPTIONS")
                for opt in options:
                    while len(opt) > 72:
                        split_at = opt[:72].rfind(' ')
                        if split_at == -1:
                            split_at = 72
                        options_table.appendRow()
                        options_table.setValue("TEXT", opt[:split_at])
                        opt = opt[split_at:].lstrip()
                    if opt:
                        options_table.appendRow()
                        options_table.setValue("TEXT", opt)

            function.execute(destination)

            fields_result = function.getTableParameterList().getTable("FIELDS")
            col_names = []
            for i in range(fields_result.getNumRows()):
                fields_result.setRow(i)
                col_names.append(fields_result.getString("FIELDNAME").strip())

            data_table = function.getTableParameterList().getTable("DATA")
            batch_count = data_table.getNumRows()

            for i in range(batch_count):
                data_table.setRow(i)
                raw_line = data_table.getString("WA")
                values = raw_line.split("|")
                values = [v.strip() for v in values]
                if len(values) >= len(col_names):
                    all_data.append(values[:len(col_names)])
                else:
                    values.extend([''] * (len(col_names) - len(values)))
                    all_data.append(values)

            total_rows_read += batch_count
            row_offset += batch_count

            if batch_count < batch_size:
                break
            if max_rows > 0 and total_rows_read >= max_rows:
                break

        df = pd.DataFrame(all_data, columns=col_names)
        return df

    # =============================================================================
    # STEP 4: Download SAP Tables (PARALLELIZED - 8 independent tables in threads)
    # =============================================================================
    # PERF: previously these 8 tables were downloaded sequentially (one after another).
    # They have no inter-dependencies - all depend only on `destination`. Running them
    # in parallel via ThreadPoolExecutor cuts the download phase from ~N×T to ~max(T)
    # where T is the slowest table. JCo destinations support concurrent RFC calls
    # (each thread creates its own function instance via getFunction()).
    # max_workers=4 keeps SAP server happy (avoids overwhelming with too many parallel RFCs).

    update_status("RUNNING", "Downloading SAP tables in parallel...", 22)

    # Define each download as a closure (captures destination, BUKRS, GJAHR, MONAT, dates)
    def _dl_skat():
        return read_sap_table(destination, "SKAT",
            fields=["SPRAS", "KTOPL", "SAKNR", "TXT20", "TXT50"],
            options=["SPRAS = 'S'"])

    def _dl_lfa1():
        return read_sap_table(destination, "LFA1",
            fields=["LIFNR", "NAME1", "STCD1", "STCD2"])

    # v3.6 PERF: BSIS del mes en 4 cortes lexicograficos de HKONT descargados
    # en paralelo (la union cubre TODAS las cuentas por construccion). BSIS es
    # la tabla mas pesada del ITBMS (~700-750K filas/mes DC00) y era el techo
    # de la fase paralela; los cortes reparten la carga entre workers.
    _BSIS_FIELDS = ["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI", "MONAT",
                    "BUDAT", "SHKZG", "DMBTR", "MWSKZ", "ZUONR",
                    "SGTXT", "AUGBL", "AUGDT", "KOSTL", "AUFNR", "BSCHL", "PSWSL"]

    def _dl_bsis_slice(extra):
        return read_sap_table(destination, "BSIS",
            fields=_BSIS_FIELDS,
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'",
                     f"AND MONAT = '{MONAT}'", extra])

    def _dl_bsis_a():
        return _dl_bsis_slice("AND HKONT < 'S25'")

    def _dl_bsis_b():
        return _dl_bsis_slice("AND HKONT >= 'S25' AND HKONT < 'S256'")

    def _dl_bsis_c():
        return _dl_bsis_slice("AND HKONT >= 'S256' AND HKONT < 'S26'")

    def _dl_bsis_d():
        return _dl_bsis_slice("AND HKONT >= 'S26'")

    def _dl_bsas():
        return read_sap_table(destination, "BSAS",
            fields=["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI", "MONAT",
                    "BUDAT", "SHKZG", "DMBTR", "MWSKZ"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND MONAT = '{MONAT}'"])

    def _dl_bsak():
        # v3.2: Remove AUGDT filter. Query by BUDAT only.
        # The Databricks data lake BSIK retains items that have since been cleared
        # in live SAP (moved to BSAK with AUGDT in Feb/Mar). To capture these
        # in live SAP, we must query BSAK without AUGDT restriction.
        # BUDAT filter ensures we only get docs posted in the reporting month.
        return read_sap_table(destination, "BSAK",
            fields=["BUKRS", "LIFNR", "ZUONR", "GJAHR", "BELNR", "BUZEI",
                    "BUDAT", "AUGDT", "SHKZG", "WAERS", "MWSKZ", "MWSK1", "MWSK2", "MWSK3",
                    "SGTXT",
                    "DMBTR", "WRBTR", "MWSTS", "SKFBT",
                    "DMBT1", "DMBT2", "DMBT3",
                    "WRBT1", "WRBT2", "WRBT3", "MWST2", "MWST3"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'",
                     f"AND BUDAT >= '{DATE_START_SAP}'", f"AND BUDAT <= '{DATE_END_SAP}'"])

    def _dl_bsik():
        return read_sap_table(destination, "BSIK",
            fields=["BUKRS", "LIFNR", "ZUONR", "GJAHR", "BELNR", "BUZEI",
                    "BUDAT", "SHKZG", "WAERS", "MWSKZ", "MWSK1", "MWSK2", "MWSK3",
                    "SGTXT",
                    "DMBTR", "WRBTR", "MWSTS", "SKFBT",
                    "DMBT1", "DMBT2", "DMBT3",
                    "WRBT1", "WRBT2", "WRBT3", "MWST2", "MWST3"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'",
                     f"AND BUDAT >= '{DATE_START_SAP}'", f"AND BUDAT <= '{DATE_END_SAP}'"])

    def _dl_bkpf():
        # PERF: Add MONAT filter. Previously downloaded entire year (1.5M+ rows for DC00).
        # Filtering by current month cuts to ~120K rows (~92% reduction).
        return read_sap_table(destination, "BKPF",
            fields=["BUKRS", "BELNR", "GJAHR", "BLART", "BUDAT", "BLDAT",
                    "XBLNR", "BKTXT", "USNAM", "CPUDT", "MONAT", "AWTYP", "AWKEY"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'",
                     f"AND MONAT = '{MONAT}'"])

    def _dl_bset():
        return read_sap_table(destination, "BSET",
            fields=["BUKRS", "BELNR", "GJAHR", "BUZEI", "MWSKZ", "SHKZG", "HWBAS", "HWSTE"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'"])

    def _dl_ekko():
        # EKKO: Purchase Order header — needed to resolve LIFNR (vendor) from PO number
        # extracted from Texto_Cabecera of 02000* aduana docs. The mapping
        # PO → LIFNR → LFA1.NAME1 fills in vendor names that don't appear directly
        # on the 02000* document and is also the basis for tax rate detection
        # (AMBEV LUXEMBOURG → 10% ITBMS for liquor imports).
        # Filtering by BUKRS only — PO list is moderate and we need to be able to
        # resolve POs that may have been created in prior periods.
        return read_sap_table(destination, "EKKO",
            fields=["EBELN", "LIFNR", "BSART", "BUKRS"],
            options=[f"BUKRS = '{BUKRS}'"])

    download_specs = {
        'skat': _dl_skat,
        'lfa1': _dl_lfa1,
        'bsis_a': _dl_bsis_a,
        'bsis_b': _dl_bsis_b,
        'bsis_c': _dl_bsis_c,
        'bsis_d': _dl_bsis_d,
        'bsas': _dl_bsas,
        'bsak': _dl_bsak,
        'bsik': _dl_bsik,
        'bkpf': _dl_bkpf,
        # v3.6: BSET sale de la fase paralela (era anio fiscal completo) y se
        # descarga despues por lotes de BELNR del mes - ver bloque post-descargas
        'ekko': _dl_ekko,
    }

    parallel_start = time.time()
    results = {}
    parallel_errors = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as executor:
        future_to_name = {executor.submit(fn): name for name, fn in download_specs.items()}
        completed = 0
        for future in concurrent.futures.as_completed(future_to_name):
            name = future_to_name[future]
            completed += 1
            try:
                results[name] = future.result()
                print(f"  [OK] [{completed}/{len(download_specs)}] {name.upper()}: {len(results[name])} records")
            except Exception as e:
                print(f"  [FAIL] [{completed}/{len(download_specs)}] {name.upper()} FAILED: {e}")
                parallel_errors[name] = str(e)
                results[name] = pd.DataFrame()
            update_status("RUNNING", f"SAP downloads: {completed}/{len(download_specs)}",
                          22 + int((completed / len(download_specs)) * 36))

    skat = results['skat']
    lfa1 = results['lfa1']
    bsis = pd.concat([results.get('bsis_a', pd.DataFrame()), results.get('bsis_b', pd.DataFrame()),
                      results.get('bsis_c', pd.DataFrame()), results.get('bsis_d', pd.DataFrame())],
                     ignore_index=True)
    print(f"BSIS (4 cortes unidos): {len(bsis)} records")
    bsas = results['bsas']
    bsak = results['bsak']
    bsik = results['bsik']
    bkpf = results['bkpf']

    # v3.6 PERF: BSET por lotes de BELNR del mes (antes bajaba el anio fiscal
    # completo, ~615-660K filas de las que se descartaba ~87% al filtrar al
    # mes). Universo = docs de BKPF del mes. Patron probado en run_compras v5.0.
    update_status("RUNNING", "Downloading BSET (batched)...", 58)
    _bset_t0 = time.time()
    _bset_belnrs = sorted(bkpf['BELNR'].astype(str).str.strip().unique()) if len(bkpf) else []
    _bset_batches = [_bset_belnrs[i:i + 300] for i in range(0, len(_bset_belnrs), 300)]
    _bset_frames = [None] * len(_bset_batches)

    def _dl_bset_batch(ix):
        _inv = " OR ".join([f"BELNR = '{b}'" for b in _bset_batches[ix]])
        return read_sap_table(destination, "BSET",
            fields=["BUKRS", "BELNR", "GJAHR", "BUZEI", "MWSKZ", "SHKZG", "HWBAS", "HWSTE"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {_inv} )"])

    _bset_errs = 0
    with concurrent.futures.ThreadPoolExecutor(max_workers=3) as _bx:
        _bfuts = {_bx.submit(_dl_bset_batch, _i): _i for _i in range(len(_bset_batches))}
        _bdone = 0
        for _bf in concurrent.futures.as_completed(_bfuts):
            _bi = _bfuts[_bf]
            _bdone += 1
            try:
                _bset_frames[_bi] = _bf.result()
            except Exception:
                _bset_errs += 1
                _bset_frames[_bi] = pd.DataFrame()
            if _bdone % 200 == 0:
                print(f"  BSET progress: {_bdone}/{len(_bset_batches)} batches ({time.time() - _bset_t0:.0f}s)")
    bset = pd.concat([f for f in _bset_frames if f is not None], ignore_index=True) if _bset_frames else pd.DataFrame(
        columns=["BUKRS", "BELNR", "GJAHR", "BUZEI", "MWSKZ", "SHKZG", "HWBAS", "HWSTE"])
    print(f"BSET (batched, mes): {len(bset)} records in {time.time() - _bset_t0:.0f}s "
          f"({len(_bset_batches)} batches; errors: {_bset_errs})")

    ekko = results.get('ekko', pd.DataFrame())
    if 'EBELN' in ekko.columns:
        ekko['EBELN'] = ekko['EBELN'].astype(str).str.strip()
        ekko['LIFNR'] = ekko['LIFNR'].astype(str).str.strip()
    print(f"EKKO: {len(ekko)} POs available for vendor resolution")

    parallel_elapsed = time.time() - parallel_start
    print(f"BSAK + BSIK raw total: {len(bsak) + len(bsik)} records")
    print(f"  (Databricks reference: BSAK=960, BSIK=1330, combined deduped=1693)")
    print(f"Parallel SAP downloads completed in {parallel_elapsed:.1f}s")
    if parallel_errors:
        print(f"WARNING: {len(parallel_errors)} table(s) failed: {list(parallel_errors.keys())}")

    # --- Mezcladores (D7 in ITBMS_CN) ---
    update_status("RUNNING", "Processing Mezcladores...", 59)
    mezcladores_valor_neto_override = params.get("mezcladores_valor_neto", None)
    
    if mezcladores_valor_neto_override is not None:
        print(f"Mezcladores: Using override value from params.json: {mezcladores_valor_neto_override}")
        vbrk = pd.DataFrame()
        vbrp = pd.DataFrame()
        mara = pd.DataFrame()
    else:
        try:
            # Step 1: MARA - get Mezcladores materials
            mara = read_sap_table(destination, "MARA",
                fields=["MATNR", "PRDHA"],
                options=["PRDHA = '003036104720823224'"])
            mara['MATNR'] = mara['MATNR'].str.strip()
            print(f"MARA (Mezcladores): {len(mara)} records")

            # Step 2: VBRK - get period invoices
            vbrk = read_sap_table(destination, "VBRK",
                fields=["VBELN", "BUKRS", "FKDAT"],
                options=[f"BUKRS = '{BUKRS}'",
                         f"AND FKDAT >= '{DATE_START_SAP}'", f"AND FKDAT <= '{DATE_END_SAP}'"])
            vbrk['VBELN'] = vbrk['VBELN'].str.strip()
            print(f"VBRK: {len(vbrk)} records")

            # Step 3: VBRP - BATCHED query (same pattern as BSEG)
            # PERF: previously this looped one VBELN at a time, causing 1 SAP roundtrip per
            # invoice. For DC00 with thousands of invoices, this took 2-3 HOURS sequentially.
            # New: batch 300 VBELNs per call. Reduces 10,000 calls → ~34 calls.
            if len(mara) > 0 and len(vbrk) > 0:
                mara_set = set(mara['MATNR'].unique())
                vbrk_vbelns = sorted(vbrk['VBELN'].unique())
                vbrp_frames = []
                vbrp_batch_size = 300
                n_batches = (len(vbrk_vbelns) + vbrp_batch_size - 1) // vbrp_batch_size
                print(f"VBRP: querying {len(vbrk_vbelns)} VBELNs in {n_batches} batches of {vbrp_batch_size}")
                vbrp_start = time.time()
                for i in range(0, len(vbrk_vbelns), vbrp_batch_size):
                    batch = vbrk_vbelns[i:i+vbrp_batch_size]
                    in_values = " OR ".join([f"VBELN = '{v}'" for v in batch])
                    try:
                        chunk = read_sap_table(destination, "VBRP",
                            fields=["VBELN", "MATNR", "FKIMG", "NETWR", "WAVWR"],
                            options=[in_values])
                        if len(chunk) > 0:
                            chunk['MATNR'] = chunk['MATNR'].str.strip()
                            mezc = chunk[chunk['MATNR'].isin(mara_set)]
                            if len(mezc) > 0:
                                vbrp_frames.append(mezc)
                    except Exception as ex:
                        print(f"  VBRP batch {i//vbrp_batch_size + 1} failed: {ex}")
                    batch_num = i // vbrp_batch_size + 1
                    if batch_num % 5 == 0 or batch_num == n_batches:
                        elapsed = time.time() - vbrp_start
                        print(f"  VBRP progress: {batch_num}/{n_batches} batches ({elapsed:.0f}s elapsed)")
                vbrp = pd.concat(vbrp_frames, ignore_index=True) if vbrp_frames else pd.DataFrame()
                vbrp_elapsed = time.time() - vbrp_start
                print(f"VBRP (Mezcladores): {len(vbrp)} records in {vbrp_elapsed:.0f}s")
            else:
                vbrp = pd.DataFrame()
        except Exception as e:
            print(f"WARNING: Mezcladores query failed: {e}")
            vbrk = pd.DataFrame()
            vbrp = pd.DataFrame()
            mara = pd.DataFrame()

    # --- BSEG and RSEG: filtered by document numbers ---
    update_status("RUNNING", "Downloading BSEG (filtered)...", 64)
    bseg_phase_start = time.time()

    # PERF: BKPF is filtered to current MONAT at SAP level. BSET is NOT (no MONAT field).
    # Filter BSET in pandas to only current-month BELNRs (using BKPF/BSAS/BSIS/BSAK/BSIK
    # which are all already month-filtered). This drops past-month tax rows we wouldn't use
    # anyway, saves memory in data conversion, and trims the BSEG query universe.
    current_month_belnrs = set()
    for df in [bsis, bsas, bsak, bsik, bkpf]:
        if 'BELNR' in df.columns and len(df) > 0:
            current_month_belnrs.update(df['BELNR'].astype(str).str.strip().unique())

    bset_before = len(bset)
    if len(bset) > 0 and 'BELNR' in bset.columns:
        bset_belnr_strip = bset['BELNR'].astype(str).str.strip()
        bset = bset[bset_belnr_strip.isin(current_month_belnrs)].copy()
        bset.reset_index(drop=True, inplace=True)
    print(f"BSET filtered to current month: {bset_before} -> {len(bset)} rows")

    all_belnrs = current_month_belnrs
    if 'BELNR' in bset.columns and len(bset) > 0:
        all_belnrs = all_belnrs | set(bset['BELNR'].astype(str).str.strip().unique())
    all_belnrs = sorted([b for b in all_belnrs if b])
    print(f"BSEG universe: {len(all_belnrs)} unique BELNRs to query")

    bseg_frames = []
    bseg_errors = []
    # PERF: 300 docs/batch (was 50). With BSEG also parallelized, throughput is N×.
    batch_docs = 300
    bseg_fields_full = ["BUKRS", "BELNR", "GJAHR", "BUZEI", "HKONT", "SHKZG",
                    "DMBTR", "WRBTR", "MWSKZ", "KOART", "KTOSL", "LIFNR", "ZUONR",
                    "SGTXT", "BSCHL", "KOSTL", "AUFNR", "PSWSL", "SKFBT", "HWBAS",
                    "EBELN"]
    bseg_fields_reduced = ["BUKRS", "BELNR", "GJAHR", "BUZEI", "HKONT", "SHKZG",
                    "DMBTR", "MWSKZ", "KOART", "LIFNR", "ZUONR",
                    "SGTXT", "BSCHL", "KOSTL", "AUFNR", "PSWSL"]

    # First batch sync to detect field issues (TABLE_WITHOUT_DATA) before parallel run.
    bseg_fields = bseg_fields_full
    if len(all_belnrs) > 0:
        first_batch = all_belnrs[:batch_docs]
        first_in_values = " OR ".join([f"BELNR = '{b}'" for b in first_batch])
        try:
            first_chunk = read_sap_table(destination, "BSEG",
                fields=bseg_fields,
                options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {first_in_values} )"])
            bseg_frames.append(first_chunk)
        except Exception as e:
            err_msg = str(e)
            if "TABLE_WITHOUT_DATA" in err_msg:
                print(f"BSEG: full fields failed (TABLE_WITHOUT_DATA), retrying with reduced fields")
                bseg_fields = bseg_fields_reduced
                try:
                    first_chunk = read_sap_table(destination, "BSEG",
                        fields=bseg_fields,
                        options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {first_in_values} )"])
                    bseg_frames.append(first_chunk)
                    bseg_errors.append("Reduced fields (removed KTOSL/SKFBT/HWBAS)")
                except Exception as e2:
                    bseg_errors.append(f"Reduced fields also failed: {str(e2)}")
            else:
                bseg_errors.append(err_msg)

    # PERF: Parallelize remaining BSEG batches. Was sequential — for DC00 with ~100K BELNRs
    # this was the dominant cost (8-17 min). With 3 parallel workers: 3-6 min.
    # max_workers=3 to be conservative on SAP load (each BSEG query is heavy).
    remaining_belnrs = all_belnrs[batch_docs:]
    n_remaining_batches = (len(remaining_belnrs) + batch_docs - 1) // batch_docs
    if n_remaining_batches > 0:
        print(f"BSEG: 1 batch done sync, queueing {n_remaining_batches} more batches in parallel (3 workers)")

        def _dl_bseg_batch(batch):
            in_values = " OR ".join([f"BELNR = '{b}'" for b in batch])
            return read_sap_table(destination, "BSEG",
                fields=bseg_fields,
                options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {in_values} )"])

        completed = 1
        with concurrent.futures.ThreadPoolExecutor(max_workers=3) as executor:
            futures = []
            for i in range(0, len(remaining_belnrs), batch_docs):
                batch = remaining_belnrs[i:i+batch_docs]
                futures.append(executor.submit(_dl_bseg_batch, batch))
            for future in concurrent.futures.as_completed(futures):
                try:
                    chunk = future.result()
                    bseg_frames.append(chunk)
                    completed += 1
                    if completed % 20 == 0 or completed == n_remaining_batches + 1:
                        elapsed = time.time() - bseg_phase_start
                        update_status("RUNNING", f"BSEG: {completed}/{n_remaining_batches + 1} batches", 66)
                        print(f"  BSEG progress: {completed}/{n_remaining_batches + 1} batches ({elapsed:.0f}s elapsed)")
                except Exception as e:
                    bseg_errors.append(str(e))
                    completed += 1

    bseg = pd.concat(bseg_frames, ignore_index=True) if bseg_frames else pd.DataFrame()
    bseg_elapsed = time.time() - bseg_phase_start
    print(f"BSEG: {len(bseg)} records downloaded in {bseg_elapsed:.0f}s "
          f"({n_remaining_batches + 1} batches; errors: {len(bseg_errors)})")

    # Ensure required columns exist even if empty
    for col in ['HKONT', 'KOART', 'KTOSL', 'LIFNR', 'ZUONR', 'SGTXT', 'BSCHL',
                'KOSTL', 'AUFNR', 'PSWSL', 'SKFBT', 'HWBAS', 'SHKZG', 'DMBTR', 'MWSKZ',
                'EBELN', 'WRBTR']:
        if col not in bseg.columns:
            bseg[col] = '' if col in ('EBELN',) else 0.0 if col in ('WRBTR',) else ''

    # Ensure SGTXT and SKFBT exist on BSAK/BSIK (may fail on some SAP systems)
    for df_vend in [bsak, bsik]:
        for col in ['SGTXT', 'SKFBT']:
            if col not in df_vend.columns:
                df_vend[col] = '' if col == 'SGTXT' else 0.0

    update_status("RUNNING", "Downloading RSEG (filtered)...", 70)
    rseg_phase_start = time.time()
    if 'AWKEY' in bkpf.columns:
        awkey_belnrs = bkpf['AWKEY'].str[:10].str.strip().unique()
        awkey_belnrs = sorted([b for b in awkey_belnrs if b])
    else:
        awkey_belnrs = []
    print(f"RSEG: {len(awkey_belnrs)} unique AWKEY BELNRs to query")

    rseg_frames = []
    n_rseg_batches = (len(awkey_belnrs) + batch_docs - 1) // batch_docs if awkey_belnrs else 0

    if n_rseg_batches > 0:
        def _dl_rseg_batch(batch):
            in_values = " OR ".join([f"BELNR = '{b}'" for b in batch])
            return read_sap_table(destination, "RSEG",
                fields=["BELNR", "GJAHR", "BUZEI", "XEKBZ"],
                options=[f"XEKBZ = 'X'", f"AND ( {in_values} )"])

        with concurrent.futures.ThreadPoolExecutor(max_workers=3) as executor:
            futures = []
            for i in range(0, len(awkey_belnrs), batch_docs):
                batch = awkey_belnrs[i:i+batch_docs]
                futures.append(executor.submit(_dl_rseg_batch, batch))
            rseg_completed = 0
            for future in concurrent.futures.as_completed(futures):
                try:
                    chunk = future.result()
                    rseg_frames.append(chunk)
                except Exception as e:
                    pass  # RSEG errors are ok
                rseg_completed += 1

    rseg = pd.concat(rseg_frames, ignore_index=True) if rseg_frames else pd.DataFrame()
    rseg_elapsed = time.time() - rseg_phase_start
    print(f"RSEG: {len(rseg)} records downloaded in {rseg_elapsed:.0f}s ({n_rseg_batches} batches)")

    # =============================================================================
    # STEP 5: Data Type Conversions
    # =============================================================================
    print("Converting data types...")
    conv_start = time.time()

    def to_numeric(df, cols):
        """Convert columns to numeric, coercing errors to 0."""
        for c in cols:
            if c in df.columns:
                df[c] = pd.to_numeric(df[c].astype(str).str.strip(), errors='coerce').fillna(0)
        return df

    def to_str_stripped(df, cols):
        """Strip whitespace from string columns."""
        for c in cols:
            if c in df.columns:
                df[c] = df[c].astype(str).str.strip()
        return df

    # BSIS / BSAS
    bsis = to_numeric(bsis, ['DMBTR'])
    bsis = to_str_stripped(bsis, ['BUKRS', 'HKONT', 'BELNR', 'SHKZG', 'MWSKZ', 'MONAT'])
    bsas = to_numeric(bsas, ['DMBTR'])
    bsas = to_str_stripped(bsas, ['BUKRS', 'HKONT', 'BELNR', 'SHKZG', 'MWSKZ', 'MONAT'])

    # BSAK / BSIK
    bsak = to_numeric(bsak, ['DMBTR', 'WRBTR', 'MWSTS', 'SKFBT', 'DMBT1', 'DMBT2', 'DMBT3',
                               'WRBT1', 'WRBT2', 'WRBT3', 'MWST2', 'MWST3'])
    bsak = to_str_stripped(bsak, ['BUKRS', 'LIFNR', 'BELNR', 'GJAHR', 'BUZEI',
                                    'SHKZG', 'WAERS', 'MWSKZ', 'MWSK1', 'MWSK2', 'MWSK3',
                                    'ZUONR', 'SGTXT', 'BUDAT', 'AUGDT'])
    bsik = to_numeric(bsik, ['DMBTR', 'WRBTR', 'MWSTS', 'SKFBT', 'DMBT1', 'DMBT2', 'DMBT3',
                               'WRBT1', 'WRBT2', 'WRBT3', 'MWST2', 'MWST3'])
    bsik = to_str_stripped(bsik, ['BUKRS', 'LIFNR', 'BELNR', 'GJAHR', 'BUZEI',
                                    'SHKZG', 'WAERS', 'MWSKZ', 'MWSK1', 'MWSK2', 'MWSK3',
                                    'ZUONR', 'SGTXT'])

    # BSEG
    bseg = to_numeric(bseg, ['DMBTR', 'SKFBT', 'HWBAS'])
    bseg = to_str_stripped(bseg, ['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'HKONT', 'SHKZG',
                                   'MWSKZ', 'KOART', 'KTOSL', 'LIFNR', 'ZUONR', 'SGTXT',
                                   'BSCHL', 'KOSTL', 'AUFNR', 'PSWSL'])

    # BKPF
    bkpf = to_str_stripped(bkpf, ['BUKRS', 'BELNR', 'GJAHR', 'BLART', 'XBLNR', 'BKTXT',
                                    'USNAM', 'MONAT', 'AWTYP', 'AWKEY'])

    # BSET
    bset = to_numeric(bset, ['HWBAS', 'HWSTE'])
    bset = to_str_stripped(bset, ['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'MWSKZ', 'SHKZG'])

    # v4.2: diferencias por decimales del debito fiscal, por documento (C5 10% / C4 7%)
    DEC_DEBITO = {}
    try:
        _bd = bset[bset['MWSKZ'].isin(['C4', 'C5'])].copy()
        _sg = np.where(_bd['SHKZG'] == 'H', 1.0, -1.0)   # H = credito (venta) positivo; S = devolucion
        _bd['_base'] = _bd['HWBAS'].abs() * _sg
        _bd['_imp'] = _bd['HWSTE'].abs() * _sg
        for _cod, _tasa in (('C5', 0.10), ('C4', 0.07)):
            _g = (_bd[_bd['MWSKZ'] == _cod].groupby('BELNR', as_index=False)[['_base', '_imp']].sum()
                  .sort_values('BELNR'))
            _g['_calc'] = _g['_base'] * _tasa
            _g['_dif'] = _g['_imp'] - _g['_calc']
            DEC_DEBITO[_cod] = _g
            print(f"Decimales debito {_cod}: {len(_g)} documentos | base {_g['_base'].sum():,.2f} | "
                  f"debito {_g['_imp'].sum():,.2f} | diferencia {_g['_dif'].sum():,.2f}")
    except Exception as _e:
        DEC_DEBITO = {}
        print(f"  aviso: no se pudo calcular Dif_Decimales_Debito: {type(_e).__name__}: {_e}")

    # RSEG
    rseg = to_str_stripped(rseg, ['BELNR', 'GJAHR', 'XEKBZ'])

    # SKAT
    skat = to_str_stripped(skat, ['SAKNR', 'TXT50'])

    # LFA1
    lfa1 = to_str_stripped(lfa1, ['LIFNR', 'NAME1', 'STCD1', 'STCD2'])

    # VBRK/VBRP/MARA
    if len(vbrk) > 0:
        vbrk = to_str_stripped(vbrk, ['VBELN', 'BUKRS'])
        # Convert FKDAT inline (convert_sap_date not yet defined at this point)
        s = vbrk['FKDAT'].astype(str).str.strip()
        mask = s.str.match(r'^\d{8}$')
        vbrk.loc[mask, 'FKDAT'] = s[mask].str[:4] + '-' + s[mask].str[4:6] + '-' + s[mask].str[6:8]
    if len(vbrp) > 0:
        vbrp = to_numeric(vbrp, ['FKIMG', 'NETWR', 'WAVWR'])
        vbrp = to_str_stripped(vbrp, ['VBELN', 'MATNR'])
    if len(mara) > 0:
        mara = to_str_stripped(mara, ['MATNR', 'PRDHA'])

    print("Data type conversions complete.")

    # Convert SAP date fields (YYYYMMDD) to display format (YYYY-MM-DD)
    def convert_sap_date(df, date_cols):
        """Convert YYYYMMDD to YYYY-MM-DD format."""
        for col in date_cols:
            if col in df.columns:
                s = df[col].astype(str).str.strip()
                # Only convert values that look like YYYYMMDD (8 digits)
                mask = s.str.match(r'^\d{8}$')
                df.loc[mask, col] = s[mask].str[:4] + '-' + s[mask].str[4:6] + '-' + s[mask].str[6:8]
        return df

    # Convert date fields on all tables
    bsis = convert_sap_date(bsis, ['BUDAT'])
    bsas = convert_sap_date(bsas, ['BUDAT'])
    bsak = convert_sap_date(bsak, ['BUDAT', 'AUGDT'])
    bsik = convert_sap_date(bsik, ['BUDAT'])
    bkpf = convert_sap_date(bkpf, ['BUDAT', 'BLDAT', 'CPUDT'])

    # Also update DATE_START/DATE_END to match the converted format
    DATE_START = DATE_START_DISPLAY  # Now "YYYY-MM-DD"
    DATE_END = DATE_END_DISPLAY      # Now "YYYY-MM-DD"

    print(f"Date format converted. Date range: {DATE_START} to {DATE_END}")
    conv_elapsed = time.time() - conv_start
    print(f"All data type conversions complete in {conv_elapsed:.0f}s")

    update_status('RUNNING', 'Data types converted', 76)

    # =============================================================================
    # STEP 6: F.01 - Saldos de Cuentas G/L
    # =============================================================================
    print("\nGenerating F.01 - G/L Account Balances...")

    # BSIS data
    bsis_f01 = bsis.copy()
    bsis_f01 = bsis_f01.merge(skat, left_on='HKONT', right_on='SAKNR', how='inner')
    bsis_f01['Saldo_Item'] = np.where(
        bsis_f01['SHKZG'] == 'S', bsis_f01['DMBTR'],
        np.where(bsis_f01['SHKZG'] == 'H', -bsis_f01['DMBTR'], bsis_f01['DMBTR'])
    )
    bsis_f01 = bsis_f01[['BUKRS', 'HKONT', 'TXT50', 'MONAT', 'MWSKZ', 'Saldo_Item']]
    bsis_f01.columns = ['Sociedad', 'Cuenta', 'Nombre', 'Mes', 'Indicador_Impuestos', 'Saldo_Item']

    # BSAS data
    bsas_f01 = bsas.copy()
    bsas_f01 = bsas_f01.merge(skat, left_on='HKONT', right_on='SAKNR', how='inner')
    bsas_f01['Saldo_Item'] = np.where(
        bsas_f01['SHKZG'] == 'S', bsas_f01['DMBTR'],
        np.where(bsas_f01['SHKZG'] == 'H', -bsas_f01['DMBTR'], bsas_f01['DMBTR'])
    )
    bsas_f01 = bsas_f01[['BUKRS', 'HKONT', 'TXT50', 'MONAT', 'MWSKZ', 'Saldo_Item']]
    bsas_f01.columns = ['Sociedad', 'Cuenta', 'Nombre', 'Mes', 'Indicador_Impuestos', 'Saldo_Item']

    # Union and aggregate
    df_f01 = pd.concat([bsis_f01, bsas_f01], ignore_index=True)
    df_f01 = df_f01.groupby(
        ['Sociedad', 'Cuenta', 'Nombre', 'Mes', 'Indicador_Impuestos'],
        as_index=False
    ).agg({'Saldo_Item': 'sum'}).rename(columns={'Saldo_Item': 'Saldo'})
    df_f01 = df_f01.sort_values(['Cuenta', 'Mes', 'Indicador_Impuestos']).reset_index(drop=True)

    print(f"F.01: {len(df_f01)} records")

    # =============================================================================
    # STEP 7: Cuentas_ITBMS (S2561010TP, S2562010TP)
    # =============================================================================
    print("\nGenerating Cuentas_ITBMS...")

    def build_cuentas_itbms(bseg_df, bkpf_df, lfa1_df, cuentas_list, date_start, date_end):
        """Build FS010-like detail for given ITBMS accounts."""
        bs = bseg_df[bseg_df['HKONT'].isin(cuentas_list)].copy()

        # Rename BKPF columns before merge
        bk = bkpf_df.rename(columns={
            'BUDAT': 'BUDAT_bk', 'MONAT': 'MONAT_bk', 'BLDAT': 'BLDAT_bk'
        }).copy()

        merged = bs.merge(bk, on=['BUKRS', 'BELNR', 'GJAHR'], how='inner')

        # Filter by posting date
        merged = merged[(merged['BUDAT_bk'] >= date_start) & (merged['BUDAT_bk'] <= date_end)]

        # Join with LFA1
        merged = merged.merge(lfa1_df[['LIFNR', 'NAME1']], on='LIFNR', how='left')

        # Calculate Importe_en_ML
        merged['Importe_en_ML'] = np.where(
            merged['SHKZG'] == 'S', merged['DMBTR'],
            np.where(merged['SHKZG'] == 'H', -merged['DMBTR'], merged['DMBTR'])
        )

        # Build Ejerc_mes
        merged['Ejerc_mes'] = merged['GJAHR'] + '/' + merged['MONAT_bk'].str.strip().str.zfill(2)

        # Select and rename columns
        result = pd.DataFrame({
            'St': '@01\\QContab.@',
            'Asignacion': merged['ZUONR'].values,
            'No_doc': merged['BELNR'].values,
            'Div': None,
            'Clase': merged['BLART'].values,
            'CT': merged['BSCHL'].values,
            'II': merged['MWSKZ'].values,
            'Doc_comp': merged.get('AUGBL', pd.Series([None] * len(merged))).values,
            'Texto': merged['SGTXT'].values,
            'Ce_coste': merged['KOSTL'].values,
            'Ejerc_mes': merged['Ejerc_mes'].values,
            'Cuenta': merged['HKONT'].values,
            'DH': merged['SHKZG'].values,
            'Ce': None,
            'VP': None,
            'CPag': None,
            'Lib_mayor': merged['HKONT'].values,
            'I1': '00',
            'Referencia_de_pago': None,
            'LCom': None,
            'Status': None,
            'Texto_cab_documento': merged['BKTXT'].values,
            'Bco_prp': None,
            'ClMo': None,
            'Pago': None,
            'Deudor': None,
            'Acreedor': merged['LIFNR'].values,
            'RecPag_Pag': None,
            'TpBc': None,
            'Nombre_1': merged['NAME1'].values,
            'Cta_alt': merged['HKONT'].values,
            'Usuario': merged['USNAM'].values,
            'Stat': None,
            'C': None,
            'Pos': merged['BUZEI'].values,
            'Referencia': merged['XBLNR'].values,
            'Factura': None,
            'Doc_ventas': None,
            'Ref_fact': merged['BELNR'].values,
            'CeBe': None,
            'ClCta': merged['KOART'].values,
            'Orden': merged['AUFNR'].values,
            'Fecha_doc': merged['BLDAT_bk'].values,
            'Importe_en_ML': merged['Importe_en_ML'].values,
            'ML': merged['PSWSL'].values,
            'Fecha_pago': None,
            'Clasif': merged['BSCHL'].values,
            'Fecha_tes': None,
            'Registrado': merged['CPUDT'].values,
            'Fe_contab': merged['BUDAT_bk'].values,
            'Compens': merged.get('AUGDT', pd.Series([None] * len(merged))).values
        })

        return result.sort_values(['Cuenta', 'No_doc']).reset_index(drop=True)

    df_cuentas_itbms = build_cuentas_itbms(bseg, bkpf, lfa1, CUENTAS_ITBMS_1, DATE_START, DATE_END)
    print(f"Cuentas_ITBMS: {len(df_cuentas_itbms)} records")

    # =============================================================================
    # STEP 8: Cuentas_ITBMS_2 (S2556401TP, S2563010TP, S2563050T0)
    # =============================================================================
    print("\nGenerating Cuentas_ITBMS_2...")
    df_cuentas_itbms_2 = build_cuentas_itbms(bseg, bkpf, lfa1, CUENTAS_ITBMS_2, DATE_START, DATE_END)
    print(f"Cuentas_ITBMS_2: {len(df_cuentas_itbms_2)} records")

    # =============================================================================
    # STEP 9: Resumen_Cuentas_ITBMS (Pivot Summary)
    # =============================================================================
    print("\nGenerating Resumen_Cuentas_ITBMS...")

    all_cuentas = pd.concat([
        df_cuentas_itbms[['Cuenta', 'Importe_en_ML']],
        df_cuentas_itbms_2[['Cuenta', 'Importe_en_ML']]
    ], ignore_index=True)

    df_resumen = all_cuentas.groupby('Cuenta', as_index=False).agg(
        Sum_of_Importe_en_ML=('Importe_en_ML', 'sum')
    ).sort_values('Cuenta').reset_index(drop=True)

    print(f"Resumen: {len(df_resumen)} accounts")
    update_status('RUNNING', 'Resumen built', 78)

    # =============================================================================
    # STEP 10: INFORME_COMPRAS - Vendor Items Raw (v4.8 Logic)
    # =============================================================================
    print("\n" + "=" * 70)
    print("GENERATING INFORME_COMPRAS (v4.8 Databricks Logic)")
    print("=" * 70)

    # Union BSAK + BSIK
    vendor_cols = ['BUKRS', 'LIFNR', 'ZUONR', 'GJAHR', 'BELNR', 'BUZEI', 'BUDAT',
                   'SHKZG', 'WAERS', 'MWSKZ', 'MWSK1', 'MWSK2', 'MWSK3', 'SGTXT',
                   'DMBTR', 'WRBTR', 'MWSTS', 'SKFBT', 'DMBT1', 'DMBT2', 'DMBT3',
                   'WRBT1', 'WRBT2', 'WRBT3', 'MWST2', 'MWST3']

    vendor_items_raw = pd.concat([
        bsak[vendor_cols].assign(vendor_source='BSAK'),
        bsik[vendor_cols].assign(vendor_source='BSIK')
    ], ignore_index=True)

    # Deduplicate by document key (same as Databricks)
    vendor_items_raw = vendor_items_raw.drop_duplicates(
        subset=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI'], keep='first'
    )

    print(f"Vendor items raw (deduped): {len(vendor_items_raw)} records")

    # =============================================================================
    # STEP 11: Vendor Info (mwskz from BSAK/BSIK for later Estado logic)
    # =============================================================================
    vendor_info = vendor_items_raw.groupby(['BUKRS', 'BELNR', 'GJAHR']).agg(
        LIFNR=('LIFNR', 'first'),
        ZUONR_v=('ZUONR', 'first'),
        BUDAT_v=('BUDAT', 'first'),
        WAERS_v=('WAERS', 'first'),
        shkzg_vendor=('SHKZG', 'first'),
        mwskz_vendor=('MWSKZ', 'first'),
        vendor_source=('vendor_source', 'first')
    ).reset_index()

    # =============================================================================
    # STEP 12: Tax Data Priority Cascade (BSET -> BSEG_TAX -> VENDOR_LINE)
    # =============================================================================
    print("Building tax data priority cascade (v4.8)...")

    # Unique vendor documents
    vendor_docs = vendor_items_raw[['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()

    # Priority 1: BSET
    tax_bset = bset[bset['MWSKZ'].isin(TAX_CODES)].copy()
    tax_bset = tax_bset.merge(vendor_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='inner')
    tax_bset = tax_bset[['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'MWSKZ', 'SHKZG', 'HWBAS', 'HWSTE']].drop_duplicates()
    tax_bset['data_source'] = 'BSET'

    bset_docs = tax_bset[['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()

    # Priority 2: BSEG tax lines (fallback)
    tax_bseg_lines = bseg[
        (bseg['KTOSL'].isin(['ZB3', 'ZS1', 'MW1', 'MWS'])) &
        (bseg['MWSKZ'].isin(TAX_CODES))
    ].copy()
    tax_bseg_lines = tax_bseg_lines.merge(vendor_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='inner')
    # Exclude documents already in BSET
    tax_bseg_lines = tax_bseg_lines.merge(bset_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='left', indicator=True)
    tax_bseg_lines = tax_bseg_lines[tax_bseg_lines['_merge'] == 'left_only'].drop(columns=['_merge'])
    tax_bseg_lines['HWSTE'] = tax_bseg_lines['DMBTR']
    tax_bseg_lines = tax_bseg_lines[['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'MWSKZ', 'SHKZG', 'HWBAS', 'HWSTE']].drop_duplicates()
    tax_bseg_lines['data_source'] = 'BSEG_TAX'

    bseg_tax_docs = tax_bseg_lines[['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()

    # Non-USD documents
    non_usd_docs = vendor_items_raw[vendor_items_raw['WAERS'] != 'USD'][['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()
    non_usd_docs['is_non_usd'] = True

    # Priority 3: Vendor line items (last fallback)
    tax_vendor_line = bseg[
        (bseg['KOART'] == 'K') &
        (bseg['MWSKZ'].isin(TAX_CODES))
    ].copy()
    tax_vendor_line = tax_vendor_line.merge(vendor_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='inner')
    tax_vendor_line = tax_vendor_line.merge(bset_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='left', indicator=True)
    tax_vendor_line = tax_vendor_line[tax_vendor_line['_merge'] == 'left_only'].drop(columns=['_merge'])
    tax_vendor_line = tax_vendor_line.merge(bseg_tax_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='left', indicator=True)
    tax_vendor_line = tax_vendor_line[tax_vendor_line['_merge'] == 'left_only'].drop(columns=['_merge'])
    tax_vendor_line = tax_vendor_line.merge(non_usd_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='left')

    tax_vendor_line['HWBAS'] = np.where(
        tax_vendor_line['is_non_usd'] == True,
        tax_vendor_line['DMBTR'].abs(),
        np.where((tax_vendor_line['SKFBT'].notna()) & (tax_vendor_line['SKFBT'] != 0),
                 tax_vendor_line['SKFBT'].abs(),
                 tax_vendor_line['DMBTR'].abs())
    )
    tax_vendor_line['HWSTE'] = 0.0
    tax_vendor_line = tax_vendor_line[['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'MWSKZ', 'SHKZG', 'HWBAS', 'HWSTE']].drop_duplicates()
    tax_vendor_line['data_source'] = 'VENDOR_LINE'

    # Combine all
    tax_data = pd.concat([tax_bset, tax_bseg_lines, tax_vendor_line], ignore_index=True)
    print(f"Tax data combined: {len(tax_data)} records")
    print(tax_data.groupby('data_source').size())

    update_status('RUNNING', 'Tax cascade done', 80)

    # =============================================================================
    # STEP 13: ITBMS from Accounts (for 4000* manual docs)
    # =============================================================================
    print("Getting ITBMS from accounts (for 4000* docs)...")

    itbms_lines = bseg[bseg['HKONT'].isin(ITBMS_ACCOUNTS)].copy()
    itbms_lines['itbms_monto'] = np.where(
        itbms_lines['SHKZG'] == 'S', itbms_lines['DMBTR'],
        np.where(itbms_lines['SHKZG'] == 'H', -itbms_lines['DMBTR'], itbms_lines['DMBTR'])
    )
    itbms_by_doc = itbms_lines.groupby(['BUKRS', 'BELNR', 'GJAHR']).agg(
        itbms_from_accounts=('itbms_monto', 'sum')
    ).reset_index()

    # =============================================================================
    # STEP 14: Alternative Vendors for Tesoro Nacional
    # =============================================================================
    print("Getting alternative vendors for Tesoro Nacional...")

    bseg_k = bseg[bseg['KOART'] == 'K'].copy()
    alt_vendors_by_doc = bseg_k.groupby(['BUKRS', 'BELNR', 'GJAHR']).apply(
        lambda x: x[x['LIFNR'] != TESORO_NACIONAL_LIFNR]['LIFNR'].iloc[0] if len(x[x['LIFNR'] != TESORO_NACIONAL_LIFNR]) > 0 else None
    ).reset_index(name='alt_lifnr')
    alt_vendors_by_doc = alt_vendors_by_doc[alt_vendors_by_doc['alt_lifnr'].notna()]

    alt_vendor_master = lfa1[lfa1['LIFNR'].isin(alt_vendors_by_doc['alt_lifnr'].unique())][['LIFNR', 'NAME1', 'STCD1', 'STCD2']].copy()
    alt_vendor_master.columns = ['alt_lifnr', 'alt_name1', 'alt_stcd1', 'alt_stcd2']

    # =============================================================================
    # STEP 15: Document Lines and Headers
    # =============================================================================
    print("Preparing document lines and headers...")

    tax_docs = tax_data[['BELNR', 'GJAHR']].drop_duplicates()

    # Document lines from BSEG (zuonr, sgtxt for K lines)
    doc_lines = bseg[bseg['KOART'] == 'K'].merge(tax_docs, on=['BELNR', 'GJAHR'], how='inner')
    doc_lines = doc_lines.groupby(['BELNR', 'GJAHR']).agg(
        zuonr=('ZUONR', 'min'),
        sgtxt=('SGTXT', 'max')
    ).reset_index()

    # RSEG for t_imputa
    rseg_xekbz = rseg[rseg['XEKBZ'] == 'X'][['BELNR', 'GJAHR']].drop_duplicates()
    rseg_xekbz.columns = ['rseg_belnr', 'rseg_gjahr']

    # Document headers with t_imputa
    doc_headers = bkpf.merge(tax_docs, on=['BELNR', 'GJAHR'], how='inner').copy()
    doc_headers['awkey_belnr'] = doc_headers['AWKEY'].str[:10]
    doc_headers['awkey_gjahr'] = doc_headers['AWKEY'].str[10:14]
    doc_headers = doc_headers.merge(
        rseg_xekbz,
        left_on=['awkey_belnr', 'awkey_gjahr'],
        right_on=['rseg_belnr', 'rseg_gjahr'],
        how='left'
    )

    doc_headers['t_imputa'] = np.where(
        doc_headers['AWTYP'].isin(['BKPF', 'BKPFF']), 'MS',
        np.where(
            (doc_headers['AWTYP'] == 'RMRP') & doc_headers['rseg_belnr'].notna(), 'CI',
            'MS'
        )
    )
    doc_headers = doc_headers[['BELNR', 'GJAHR', 'BUDAT', 'XBLNR', 'BKTXT', 'AWTYP',
                                't_imputa', 'MONAT']].drop_duplicates()

    # Vendor master
    vendor_lifnrs = vendor_items_raw[['LIFNR']].drop_duplicates()
    vendor_master = lfa1.merge(vendor_lifnrs, on='LIFNR', how='inner')[['LIFNR', 'NAME1', 'STCD1', 'STCD2']].drop_duplicates()

    # DIAGNOSTIC: Check if Tesoro Nacional vendor is in the data
    tesoro_lifnr = '0000901756'
    print(f"\n--- TESORO NACIONAL DIAGNOSTIC ---")
    print(f"LIFNR '{tesoro_lifnr}' in vendor_items_raw: {(vendor_items_raw['LIFNR'] == tesoro_lifnr).any()}")
    print(f"LIFNR '{tesoro_lifnr}' in vendor_lifnrs: {(vendor_lifnrs['LIFNR'] == tesoro_lifnr).any()}")
    print(f"LIFNR '{tesoro_lifnr}' in lfa1: {(lfa1['LIFNR'] == tesoro_lifnr).any()}")
    print(f"LIFNR '{tesoro_lifnr}' in vendor_master: {(vendor_master['LIFNR'] == tesoro_lifnr).any()}")
    # Check with contains (in case of padding)
    print(f"LIFNR contains '901756' in vendor_items_raw: {vendor_items_raw['LIFNR'].str.contains('901756', na=False).any()}")
    print(f"LIFNR contains '901756' in lfa1: {lfa1['LIFNR'].str.contains('901756', na=False).any()}")
    # Show actual LIFNR values that contain 901756
    tesoro_in_vir = vendor_items_raw[vendor_items_raw['LIFNR'].str.contains('901756', na=False)]['LIFNR'].unique()
    tesoro_in_lfa = lfa1[lfa1['LIFNR'].str.contains('901756', na=False)][['LIFNR', 'NAME1']].drop_duplicates()
    print(f"LIFNR values containing '901756' in vendor_items_raw: {tesoro_in_vir}")
    print(f"LIFNR/NAME1 containing '901756' in LFA1: {tesoro_in_lfa.to_string()}")
    # Check NAME1 for TESORO NACIONAL
    tesoro_names = lfa1[lfa1['NAME1'].str.upper().str.contains('TESORO', na=False)][['LIFNR', 'NAME1']].drop_duplicates()
    print(f"LFA1 records with NAME1 containing 'TESORO': {tesoro_names.to_string()}")
    print(f"--- END DIAGNOSTIC ---\n")

    # =============================================================================
    # STEP 16: Build Base Report (v4.8 - with Tesoro Nacional handling)
    # =============================================================================
    print("Building base report (v4.8)...")

    # Filter out 4300* docs (handled separately)
    tax_data_normal = tax_data[~tax_data['BELNR'].str.startswith('4300')].copy()

    # Start with tax_data
    base = tax_data_normal.copy()

    # Join vendor_info (now has LIFNR as column, not key)
    base = base.merge(vendor_info[['BUKRS', 'BELNR', 'GJAHR', 'LIFNR', 'mwskz_vendor']],
                      on=['BUKRS', 'BELNR', 'GJAHR'], how='left', suffixes=('', '_vi'))
    if 'LIFNR_vi' in base.columns:
        # vendor_info LIFNR is the definitive vendor for the document
        base['LIFNR'] = base['LIFNR_vi']
        base.drop(columns=['LIFNR_vi'], inplace=True, errors='ignore')

    # Join doc_lines
    base = base.merge(doc_lines, on=['BELNR', 'GJAHR'], how='left')

    # Join doc_headers
    base = base.merge(doc_headers, on=['BELNR', 'GJAHR'], how='left', suffixes=('', '_h'))

    # Join vendor_master
    base = base.merge(vendor_master, on='LIFNR', how='left')

    # DIAGNOSTIC: Check Tesoro Nacional after vendor_master join
    tesoro_docs = base[base['LIFNR'] == '0000901756']
    print(f"Docs with LIFNR=0000901756 in base: {len(tesoro_docs)}")
    if len(tesoro_docs) > 0:
        print(f"  NAME1 values: {tesoro_docs['NAME1'].unique()}")
        print(f"  NAME1 null count: {tesoro_docs['NAME1'].isna().sum()}")
        print(f"  BELNR samples: {tesoro_docs['BELNR'].head(5).tolist()}")
    else:
        # Check if LIFNR is NaN for docs we expect to be Tesoro Nacional
        print(f"  LIFNR null count in base: {base['LIFNR'].isna().sum()}")
        print(f"  LIFNR unique count: {base['LIFNR'].nunique()}")
        # Check a known Tesoro doc
        known_tesoro_docs = ['3900000086', '3900000090', '3900000091', '3900000103']
        for doc in known_tesoro_docs:
            row = base[base['BELNR'] == doc]
            if len(row) > 0:
                print(f"  Doc {doc}: LIFNR='{row['LIFNR'].values[0]}', NAME1='{row['NAME1'].values[0]}'")
            else:
                print(f"  Doc {doc}: NOT FOUND in base")

    # Join itbms_by_doc
    base = base.merge(itbms_by_doc, on=['BUKRS', 'BELNR', 'GJAHR'], how='left')

    # Join alt_vendors_by_doc and alt_vendor_master
    base = base.merge(alt_vendors_by_doc, on=['BUKRS', 'BELNR', 'GJAHR'], how='left')
    base = base.merge(alt_vendor_master, on='alt_lifnr', how='left')

    # Computed columns (v4.8)
    base['is_doc_4000'] = (base['BELNR'].str[:4] == '4000') | (base['BELNR'].str[:4] == '0400')
    base['is_doc_3100_3900'] = (base['BELNR'].str[:4] == '3100') | (base['BELNR'].str[:4] == '3900')

    base['t_compra'] = np.where(
        base['MWSKZ'].isin(['IO', 'I0', 'I1', 'I2', 'I3', 'I4', 'IA', 'IB', 'IC', 'ID', 'J6']), 'CL',
        np.where(base['MWSKZ'] == '2', 'IM', None)
    )

    # Tesoro Nacional detection - v3.5 FIX
    # The vendor_info.first(LIFNR) is non-deterministic and may pick a non-Tesoro
    # vendor line. Instead, check if ANY vendor line on the document has a Tesoro
    # Nacional LIFNR, by building a lookup from vendor_items_raw directly.
    tesoro_lifnrs = set(lfa1[lfa1['NAME1'].str.upper().str.contains('TESORO NACIONAL', na=False)]['LIFNR'].unique())
    print(f"Tesoro Nacional LIFNRs from LFA1: {len(tesoro_lifnrs)}")

    # Build set of (BUKRS, BELNR, GJAHR) that have ANY Tesoro Nacional vendor line
    tesoro_doc_set = vendor_items_raw[vendor_items_raw['LIFNR'].isin(tesoro_lifnrs)][['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()
    tesoro_doc_set['_is_tesoro_doc'] = True
    print(f"Documents with Tesoro Nacional vendor line: {len(tesoro_doc_set)}")

    # DIAGNOSTIC: Check how many Tesoro docs are in tax_data vs base
    tesoro_belnrs = set(tesoro_doc_set['BELNR'].unique())
    tax_belnrs = set(tax_data_normal['BELNR'].unique())
    base_belnrs = set(base['BELNR'].unique())
    tesoro_in_tax = tesoro_belnrs & tax_belnrs
    tesoro_in_base = tesoro_belnrs & base_belnrs
    tesoro_3900_docs = [b for b in tesoro_belnrs if b.startswith('3900') or b.startswith('2000') or b.startswith('020')]
    tesoro_3900_in_base = [b for b in tesoro_3900_docs if b in base_belnrs]
    tesoro_3900_not_in_base = [b for b in tesoro_3900_docs if b not in base_belnrs]
    print(f"  Tesoro docs in tax_data_normal: {len(tesoro_in_tax)}")
    print(f"  Tesoro docs in base: {len(tesoro_in_base)}")
    print(f"  Tesoro 3900*/2000*/020* docs total: {len(tesoro_3900_docs)}")
    print(f"  Tesoro 3900*/2000*/020* in base: {len(tesoro_3900_in_base)}")
    print(f"  Tesoro 3900*/2000*/020* NOT in base: {len(tesoro_3900_not_in_base)}")
    if tesoro_3900_not_in_base:
        print(f"  Missing 3900* samples: {tesoro_3900_not_in_base[:10]}")
        # Check if these docs are in vendor_docs (BSET joined with vendor)
        vendor_doc_belnrs = set(tax_data['BELNR'].unique())
        missing_in_tax = [b for b in tesoro_3900_not_in_base if b not in vendor_doc_belnrs]
        missing_in_vendor = [b for b in tesoro_3900_not_in_base if b not in set(vendor_items_raw['BELNR'].unique())]
        print(f"  Of those missing: not in tax_data at all: {len(missing_in_tax)}")
        print(f"  Of those missing: not in vendor_items_raw: {len(missing_in_vendor)}")
        # Check BSET for these docs
        bset_belnrs = set(bset['BELNR'].unique())
        missing_not_in_bset = [b for b in tesoro_3900_not_in_base if b not in bset_belnrs]
        print(f"  Of those missing: not in BSET: {len(missing_not_in_bset)}")
        if len(missing_not_in_bset) < len(tesoro_3900_not_in_base):
            in_bset_but_not_base = [b for b in tesoro_3900_not_in_base if b in bset_belnrs]
            print(f"  IN BSET but not in base: {in_bset_but_not_base[:5]}")
            # Check what MWSKZ these have in BSET
            for doc in in_bset_but_not_base[:3]:
                doc_bset = bset[bset['BELNR'] == doc][['BELNR', 'MWSKZ', 'HWBAS', 'HWSTE']]
                print(f"    BSET for {doc}: {doc_bset.to_dict('records')}")

    # Merge this flag into base
    # Ensure types match
    for df_tmp in [tesoro_doc_set, base]:
        df_tmp['GJAHR'] = df_tmp['GJAHR'].astype(str).str.strip()
        df_tmp['BUKRS'] = df_tmp['BUKRS'].astype(str).str.strip()
        df_tmp['BELNR'] = df_tmp['BELNR'].astype(str).str.strip()

    # DIAGNOSTIC: Check specific 3900* docs
    sample_3900 = [b for b in tesoro_doc_set['BELNR'].unique() if str(b).startswith('3900')][:5]
    print(f"  Sample 3900* docs in tesoro_doc_set: {sample_3900}")
    for doc in sample_3900:
        in_tds = tesoro_doc_set[tesoro_doc_set['BELNR'] == doc][['BUKRS', 'BELNR', 'GJAHR']].to_dict('records')
        in_base = base[base['BELNR'] == doc][['BUKRS', 'BELNR', 'GJAHR']].head(1).to_dict('records')
        print(f"    {doc} in tesoro_doc_set: {in_tds}")
        print(f"    {doc} in base:           {in_base}")

    base = base.merge(tesoro_doc_set, on=['BUKRS', 'BELNR', 'GJAHR'], how='left')
    print(f"  _is_tesoro_doc True after merge: {base['_is_tesoro_doc'].sum()}")
    
    # Check: which docs got flagged?
    flagged = base[base['_is_tesoro_doc'] == True]['BELNR'].unique()
    flagged_3900 = [b for b in flagged if str(b).startswith('3900') or str(b).startswith('2000') or str(b).startswith('020')]
    print(f"  Flagged docs total: {len(flagged)}, of which 3900*/2000*/020*: {len(flagged_3900)}")
    if len(flagged_3900) == 0:
        print(f"  Flagged doc BELNRs (first 10): {list(flagged[:10])}")
    
    base['is_tesoro_nacional'] = base['_is_tesoro_doc'].fillna(False)
    base.drop(columns=['_is_tesoro_doc'], inplace=True, errors='ignore')

    # Also detect via NAME1 as fallback (for docs where vendor_info LIFNR IS Tesoro Nacional)
    base['is_tesoro_nacional'] = (
        base['is_tesoro_nacional'] |
        base['NAME1'].str.upper().str.contains('TESORO NACIONAL', na=False)
    )

    base['is_tesoro_3900_2000'] = (
        base['is_tesoro_nacional'] &
        (base['BELNR'].str[:4].isin(['3900', '2000']) | (base['BELNR'].str[:3] == '020'))
    )
    print(f"is_tesoro_nacional True count: {base['is_tesoro_nacional'].sum()}")
    print(f"is_tesoro_3900_2000 True count: {base['is_tesoro_3900_2000'].sum()}")

    # Final vendor info (use alt vendor for Tesoro Nacional)
    base['final_name1'] = np.where(
        base['is_tesoro_nacional'] & base['alt_name1'].notna(),
        base['alt_name1'],
        base['NAME1']
    )
    base['final_stcd1'] = np.where(
        base['is_tesoro_nacional'] & base['alt_stcd1'].notna(),
        base['alt_stcd1'],
        base['STCD1']
    )
    base['final_stcd2'] = np.where(
        base['is_tesoro_nacional'] & base['alt_stcd2'].notna(),
        base['alt_stcd2'],
        base['STCD2']
    )

    base['stcd_concat'] = base['final_stcd1'].fillna('') + base['final_stcd2'].fillna('')
    base['identificacion_fiscal'] = np.where(
        base['stcd_concat'].str.len() >= 2,
        base['stcd_concat'].str[:-2],
        base['stcd_concat']
    )
    base['dv'] = np.where(
        base['stcd_concat'].str.len() >= 2,
        base['stcd_concat'].str[-2:],
        ''
    )

    base['Nombre'] = base['final_name1']

    # Factura: NC prefix handling
    base['Factura'] = base['XBLNR'].fillna('')
    mask_nc = (base['Factura'].str[:2].str.upper() == 'NC') & (base['Factura'].str[2:3] != '-')
    base.loc[mask_nc, 'Factura'] = 'NC-' + base.loc[mask_nc, 'Factura'].str[2:]

    # Impte_Base
    base['Impte_Base'] = np.where(
        (base['data_source'] == 'BSET') & (base['SHKZG'] == 'H'), base['HWBAS'] * -1,
        np.where(base['data_source'] == 'BSEG_TAX', base['HWBAS'].abs(),
        np.where(base['data_source'] == 'VENDOR_LINE', base['HWBAS'],
        base['HWBAS']))
    )

    # Importe (v4.8: use itbms_from_accounts for 4000* with mwskz='**')
    base['Importe_base'] = np.where(
        (base['data_source'] == 'BSET') & (base['SHKZG'] == 'H'), base['HWSTE'] * -1,
        np.where(base['data_source'] == 'BSEG_TAX', base['HWSTE'].abs(),
        np.where(base['data_source'] == 'VENDOR_LINE', base['HWSTE'],
        base['HWSTE']))
    )
    base['Importe'] = np.where(
        (base['is_doc_4000']) & (base['mwskz_vendor'] == '**') & (base['itbms_from_accounts'].notna()),
        base['itbms_from_accounts'],
        base['Importe_base']
    )

    print(f"Base report (pre-estado): {len(base)} records")
    update_status('RUNNING', 'Base report built', 82)

    # =============================================================================
    # STEP 17: Estado_Transaccion Base Logic (v4.8)
    # =============================================================================
    print("Applying Estado_Transaccion logic (v4.8)...")

    def _strip_accents(text):
        """Remove Spanish accents: REVERSIÓN -> REVERSION, etc."""
        import unicodedata
        if not isinstance(text, str):
            text = '' if text is None else str(text)
        return ''.join(
            c for c in unicodedata.normalize('NFD', text)
            if unicodedata.category(c) != 'Mn'
        )

    def contains_keywords(series, keywords):
        """Check if any keyword is found in the series (case-insensitive, accent-insensitive).
        Both the haystack text AND the keyword list are stripped of accents before
        substring matching. This makes 'REVERSIÓN' match keyword 'REVERSION', etc.
        """
        s = series.fillna('').astype(str).map(_strip_accents).str.upper()
        kws_norm = [_strip_accents(kw).upper() for kw in keywords]
        result = pd.Series(False, index=series.index)
        for kw in kws_norm:
            result = result | s.str.contains(kw, na=False, regex=False)
        return result

    # Tarjeta condition
    tarjeta_fields = ['zuonr', 'XBLNR', 'sgtxt', 'BKTXT']
    tarjeta_keywords = ['TARJETA', 'GASTOS TARJETA']

    tarjeta_cond = pd.Series(False, index=base.index)
    for field in tarjeta_fields:
        if field in base.columns:
            s = base[field].fillna('').str.upper()
            for kw in tarjeta_keywords:
                tarjeta_cond = tarjeta_cond | s.str.contains(kw, na=False)

    # Exclusion condition (v4.8: also check Factura/XBLNR)
    # NAME1 (vendor name) uses a reduced keyword list - see EXCLUSION_KEYWORDS_NAME1.
    # CUSTOMER FEEDBACK (Apr 2026, DC00 Caso D): TESORO exclusion is OVERRIDDEN by ADUANA.
    # When a doc has TESORO (typically Tesoro Nacional payments we exclude) but also mentions
    # ADUANA (customs operations like JAIME R SEVILLANO broker invoices), it should be INCLUDED.
    # Other keywords (VIATICO, LIQUIDACION, etc.) still exclude regardless of ADUANA.

    # General keywords (excluding TESORO — handled separately below)
    excluir_cond_general = pd.Series(False, index=base.index)
    other_keywords = [k for k in EXCLUSION_KEYWORDS if k.upper() != 'TESORO']
    for field in ['zuonr', 'XBLNR', 'sgtxt', 'BKTXT', 'Factura']:
        if field in base.columns:
            excluir_cond_general = excluir_cond_general | contains_keywords(base[field], other_keywords)
    if 'NAME1' in base.columns:
        # EXCLUSION_KEYWORDS_NAME1 already excludes LEASING-family; also drop TESORO here
        name1_keywords = [k for k in EXCLUSION_KEYWORDS_NAME1 if k.upper() != 'TESORO']
        excluir_cond_general = excluir_cond_general | contains_keywords(base['NAME1'], name1_keywords)

    # TESORO scan (separate, so ADUANA can override)
    tesoro_cond = pd.Series(False, index=base.index)
    for field in ['zuonr', 'XBLNR', 'sgtxt', 'BKTXT', 'Factura', 'NAME1']:
        if field in base.columns:
            tesoro_cond = tesoro_cond | contains_keywords(base[field], ['TESORO'])

    # ADUANA detection — present in any text field
    aduana_present = pd.Series(False, index=base.index)
    for field in ['zuonr', 'XBLNR', 'sgtxt', 'BKTXT', 'Factura', 'NAME1']:
        if field in base.columns:
            aduana_present = aduana_present | contains_keywords(base[field], ['ADUANA'])

    # TESORO exclusion is canceled when ADUANA is also present
    tesoro_cond_final = tesoro_cond & ~aduana_present

    excluir_cond = excluir_cond_general | tesoro_cond_final

    # REEMBOLSO/REMBOLSO: special-case keywords scanned ONLY in Referencia (XBLNR/Factura),
    # NOT in line item or header text fields. Customer rule (NP00 Caso B Apr 2026).
    for field in ['XBLNR', 'Factura']:
        if field in base.columns:
            excluir_cond = excluir_cond | contains_keywords(base[field], REEMBOLSO_KEYWORDS)

    # Apply base estado
    base['Estado_Transaccion_Base'] = np.where(
        tarjeta_cond, 'Tarjeta_Credito',
        np.where(excluir_cond, 'EXCLUIR', 'INCLUIR')
    )

    # =============================================================================
    # STEP 18: Reversal Pattern Detection
    # =============================================================================
    print("Detecting reversal patterns...")

    work = base[['t_compra', 't_imputa', 'identificacion_fiscal', 'dv', 'Nombre',
                 'BELNR', 'MWSKZ', 'zuonr', 'Factura', 'BUDAT', 'MONAT',
                 'Impte_Base', 'Importe', 'sgtxt', 'BKTXT', 'Estado_Transaccion_Base',
                 'HWBAS', 'HWSTE', 'data_source', 'mwskz_vendor', 'is_doc_4000',
                 'is_tesoro_nacional', 'is_tesoro_3900_2000', 'itbms_from_accounts',
                 'is_doc_3100_3900']].copy()
    work.rename(columns={
        'BELNR': 'Doc_Contable', 'MWSKZ': 'ITBMS', 'zuonr': 'Concepto_Pago',
        'BUDAT': 'Fe_Contab', 'MONAT': 'Mes', 'sgtxt': 'Texto_Posicion',
        'BKTXT': 'Texto_Cabecera', 't_imputa': 'input'
    }, inplace=True)

    # Pattern detection
    work['abs_base'] = work['Impte_Base'].abs()
    work['pattern_key'] = (
        work['identificacion_fiscal'].fillna('') + '|' +
        work['Factura'].fillna('').str.upper().str.strip() + '|' +
        work['abs_base'].astype(str)
    )

    pattern_counts = work.groupby('pattern_key').size().reset_index(name='pattern_count')
    work = work.merge(pattern_counts, on='pattern_key', how='left')

    # Doc prefix flags
    work['doc_prefix'] = work['Doc_Contable'].str[:3]
    work['is_negative_200'] = ((work['Impte_Base'] < 0) & (work['doc_prefix'].isin(['020', '200']))).astype(int)
    work['is_positive_390'] = ((work['Impte_Base'] > 0) & (work['doc_prefix'] == '390')).astype(int)

    # Group-level counts
    grp_counts = work.groupby('pattern_key').agg(
        neg_count_200=('is_negative_200', 'sum'),
        pos_count_390=('is_positive_390', 'sum')
    ).reset_index()
    work = work.merge(grp_counts, on='pattern_key', how='left', suffixes=('', '_grp'))

    # Doc rank
    work['doc_rank'] = work.groupby('pattern_key').cumcount() + 1

    # =============================================================================
    # STEP 19: Tesoro Nacional 2000/3900 Compensation Pattern (v4.4)
    # =============================================================================
    print("Detecting Tesoro Nacional compensation patterns (v4.4)...")

    # Tesoro compensation window
    work['tesoro_pattern_key'] = (
        work['is_tesoro_3900_2000'].astype(str) + '|' +
        work['Factura'].fillna('').str.upper().str.strip() + '|' +
        work['abs_base'].astype(str)
    )

    work['is_tesoro_2000_neg'] = (
        (work['is_tesoro_3900_2000']) &
        (work['Doc_Contable'].str[:4].isin(['2000']) | (work['Doc_Contable'].str[:3] == '020')) &
        (work['Impte_Base'] < 0) &
        (~work['Factura'].fillna('').str.upper().str.startswith('NC-'))
    ).astype(int)

    work['is_tesoro_3900_pos'] = (
        (work['is_tesoro_3900_2000']) &
        (work['Doc_Contable'].str[:4] == '3900') &
        (work['Impte_Base'] > 0)
    ).astype(int)

    tesoro_grp = work.groupby('tesoro_pattern_key').agg(
        tesoro_neg_count=('is_tesoro_2000_neg', 'sum'),
        tesoro_pos_count=('is_tesoro_3900_pos', 'sum')
    ).reset_index()
    work = work.merge(tesoro_grp, on='tesoro_pattern_key', how='left')

    work['is_tesoro_compensation'] = (
        (work['is_tesoro_3900_2000']) &
        (work['tesoro_neg_count'] >= 1) &
        (work['tesoro_pos_count'] >= 1) &
        ((work['is_tesoro_2000_neg'] == 1) | (work['is_tesoro_3900_pos'] == 1))
    )

    print(f"Tesoro Nacional compensation pairs: {work['is_tesoro_compensation'].sum()}")

    # =============================================================================
    # STEP 20: Final Estado_Transaccion (v4.5 - complete rules)
    # =============================================================================
    print("Applying final Estado_Transaccion rules (v4.5)...")

    # Default to base
    work['Estado_Transaccion'] = work['Estado_Transaccion_Base'].copy()

    # Rule 1: Tesoro compensation
    mask_tesoro_comp = work['is_tesoro_compensation']
    work.loc[mask_tesoro_comp, 'Estado_Transaccion'] = 'Excluir_2000_compensacion'

    # Rule 2: Nota de Credito (NC- prefix)
    mask_nc = work['Factura'].fillna('').str.upper().str[:3] == 'NC-'
    work.loc[mask_nc & ~mask_tesoro_comp, 'Estado_Transaccion'] = 'Nota_de_Credito'

    # Rule 3: 3-doc reversal pattern (EXCLUIR_ANULACION / INCLUIR_ANULACION)
    mask_3doc = (work['pattern_count'] == 3) & (work['neg_count_200'] == 1) & (work['pos_count_390'] == 2)
    mask_excluir_anulacion_1 = mask_3doc & (work['is_negative_200'] == 1) & (work['doc_rank'] == 1)
    mask_excluir_anulacion_2 = mask_3doc & (work['is_positive_390'] == 1) & (work['doc_rank'] == 2)
    mask_incluir_anulacion = mask_3doc & (work['is_positive_390'] == 1) & (work['doc_rank'] == 3)

    work.loc[mask_excluir_anulacion_1 & ~mask_tesoro_comp & ~mask_nc, 'Estado_Transaccion'] = 'EXCLUIR_ANULACION'
    work.loc[mask_excluir_anulacion_2 & ~mask_tesoro_comp & ~mask_nc, 'Estado_Transaccion'] = 'EXCLUIR_ANULACION'
    work.loc[mask_incluir_anulacion & ~mask_tesoro_comp & ~mask_nc, 'Estado_Transaccion'] = 'INCLUIR_ANULACION'

    # Rule 4: Manual 4000* docs with mwskz='**'
    mask_4000_dblstar = (work['is_doc_4000']) & (work['mwskz_vendor'] == '**')
    mask_4000_incluir = mask_4000_dblstar & (work['itbms_from_accounts'].notna()) & (work['Estado_Transaccion_Base'] != 'EXCLUIR')
    mask_4000_incluir_q = mask_4000_dblstar & (work['itbms_from_accounts'].isna()) & (work['Estado_Transaccion_Base'] != 'EXCLUIR')

    work.loc[mask_4000_incluir & ~mask_tesoro_comp & ~mask_nc & ~mask_3doc, 'Estado_Transaccion'] = 'Manual_4000_Incluir'
    work.loc[mask_4000_incluir_q & ~mask_tesoro_comp & ~mask_nc & ~mask_3doc, 'Estado_Transaccion'] = 'Manual_4000_Incluir?'

    # Rule 5: Tesoro 3900*/2000* with EXCLUIR base -> INCLUIR
    mask_tesoro_excluir = (work['is_tesoro_3900_2000']) & (work['Estado_Transaccion_Base'] == 'EXCLUIR')
    work.loc[mask_tesoro_excluir & ~mask_tesoro_comp, 'Estado_Transaccion'] = 'INCLUIR'

    # Rule 6: 3100*/3900* with mwskz='**' -> Incluir_Multiple_Tax
    mask_3100_3900_dblstar = (work['is_doc_3100_3900']) & (work['mwskz_vendor'] == '**') & (work['Estado_Transaccion_Base'] != 'EXCLUIR')
    work.loc[mask_3100_3900_dblstar & ~mask_tesoro_comp & ~mask_nc & ~mask_3doc & ~mask_4000_dblstar, 'Estado_Transaccion'] = 'Incluir_Multiple_Tax'

    # Rule 7: Negative with INCLUIR base -> Excluir?
    mask_neg_incluir = (work['Impte_Base'] < 0) & (work['Estado_Transaccion_Base'] == 'INCLUIR')
    work.loc[mask_neg_incluir & (work['Estado_Transaccion'] == 'INCLUIR'), 'Estado_Transaccion'] = 'Excluir?'

    # Rule 8: Empty mwskz_vendor -> Excluir?
    mask_empty_mwskz = (work['mwskz_vendor'].isna()) | (work['mwskz_vendor'].str.strip() == '')
    work.loc[mask_empty_mwskz & (work['Estado_Transaccion'] == 'INCLUIR'), 'Estado_Transaccion'] = 'Excluir?'

    # Rule 9: mwskz='**' on non-4000/non-3100-3900 -> Excluir?
    mask_dblstar_other = (work['mwskz_vendor'] == '**') & (~work['is_doc_4000']) & (~work['is_doc_3100_3900'])
    work.loc[mask_dblstar_other & (work['Estado_Transaccion'] == 'INCLUIR'), 'Estado_Transaccion'] = 'Excluir?'

    # Rule 10: 4000*/0400* manual docs with REAL ITBMS tax - rescue from exclusion
    # Customer feedback (Mar 2026): manual docs (4000*/0400*) where the G/L
    # actually shows ITBMS recorded (itbms_from_accounts > 0) must enter the
    # report even if a keyword previously sent them to EXCLUIR / Excluir? /
    # EXCLUIR_ANULACION. Also, if the indicador (MWSKZ) is the manual default
    # I0 but there IS tax, it should be I2 (directamente gravada 7%).
    # Other indicadores (I3, IB, IC, ID, J6, etc.) are left as-is.
    # Does NOT touch: Excluir_2000_compensacion (Tesoro), Excluir_tiene_contraparte,
    # Manual_4000_Incluir already set, etc.
    rescue_states = ['EXCLUIR', 'Excluir?']  # NOT EXCLUIR_ANULACION (real reversals stay out)
    mask_4000_rescue = (
        work['is_doc_4000']
        & work['itbms_from_accounts'].notna()
        & (work['itbms_from_accounts'].abs() > 0.005)
        & work['Estado_Transaccion'].isin(rescue_states)
    )
    n_rescued = mask_4000_rescue.sum()
    work.loc[mask_4000_rescue, 'Estado_Transaccion'] = 'Manual_4000_Incluir_ConImpuesto'

    # Fix indicador for rescued docs: I0 -> I2 only (preserve I3/IB/IC/etc.)
    mask_i0_to_i2 = mask_4000_rescue & (work['ITBMS'] == 'I0')
    n_indicator_changed = mask_i0_to_i2.sum()
    work.loc[mask_i0_to_i2, 'ITBMS'] = 'I2'

    if n_rescued > 0:
        print(f"Rule 10: rescued {n_rescued} manual 4000*/0400* docs with ITBMS -> Manual_4000_Incluir_ConImpuesto")
        print(f"         of those, indicador I0->I2: {n_indicator_changed}")

    # Build df_data_normal
    df_data_normal = work[[
        't_compra', 'input', 'identificacion_fiscal', 'dv', 'Nombre', 'Doc_Contable', 'ITBMS',
        'Concepto_Pago', 'Factura', 'Fe_Contab', 'Mes', 'Impte_Base', 'Importe', 'Texto_Posicion',
        'Texto_Cabecera', 'Estado_Transaccion', 'is_tesoro_3900_2000'
    ]].copy()

    print(f"Datos normales: {len(df_data_normal)} records")
    print("\nEstado_Transaccion distribution (pre-counterpart-check):")
    print(df_data_normal['Estado_Transaccion'].value_counts())

    # =============================================================================
    # STEP 20B: 02/200 Counterpart Detection (1-to-1 pairing) - Customer feedback v2
    # =============================================================================
    # For docs starting with '02' or '200' (candidates), find a matching
    # counterpart row in the SAME month with:
    #   - same identificacion_fiscal
    #   - same Factura (case-insensitive, trimmed)
    #   - opposite Impte_Base (abs(neg) ~= abs(pos), tolerance +/-0.01)
    #
    # KEY CHANGE from v1: pairing is now strict 1-to-1. Each candidate gets at
    # most ONE partner; each partner row can be used by at most ONE pairing.
    # This fixes the bug where an asymmetric cluster (e.g., 2 negatives + 3
    # positives for same client+factura) wrongly excluded ALL 5 rows. Now only
    # 4 are excluded (2 legitimate pairs) and the orphan positive stays in.
    #
    # Outcomes:
    #   - Paired row (candidate OR its partner) -> 'Excluir_tiene_contraparte'
    #     (both sides of the cancellation drop from final report)
    #   - 02/200 candidate WITHOUT partner -> 'Incluir?_no_contraparte'
    #     (only if its current state was Excluir?/EXCLUIR_ANULACION/INCLUIR;
    #     EXCLUIR by keyword and other exclusion states are preserved)
    #   - Orphan that is NOT a 02/200 candidate: untouched (stays as it was)
    # =============================================================================
    print("\nApplying 02/200 counterpart-detection rule (1-to-1 pairing)...")

    COUNTERPART_TOL = 0.01

    # CUSTOMER FEEDBACK (Jun 2026, DC00 Caso #6 NAVISAF + RED BULL): when a 02/200 doc and its
    # counterpart share the same factura AND the vendor is a known aduana broker, the
    # official report KEEPS both rows in INCLUIR (instead of excluding the pair). Same
    # principle as Caso D ADUANA override but applied at counterpart-detection stage.
    # The broker list mirrors what we see in the official report.
    BROKER_VENDOR_PATTERNS = ['JAIME R SEVILLANO', 'RED BULL GMBH', 'NAVISAF SAS']

    df_data_normal['_doc_str'] = df_data_normal['Doc_Contable'].astype(str)
    df_data_normal['_is_02_200'] = (
        df_data_normal['_doc_str'].str[:2] == '02'
    ) | (
        df_data_normal['_doc_str'].str[:3] == '200'
    )
    print(f"  Candidate 02/200 rows: {df_data_normal['_is_02_200'].sum()}")

    df_data_normal['_match_key'] = (
        df_data_normal['identificacion_fiscal'].fillna('').astype(str).str.strip()
        + '||'
        + df_data_normal['Factura'].fillna('').astype(str).str.upper().str.strip()
    )

    # Track row indices that have been "consumed" by a pairing.
    paired_indices = set()
    # Track broker pairs separately — they get kept in INCLUIR state (override).
    broker_paired_indices = set()

    cand_idx = sorted(
        df_data_normal[df_data_normal['_is_02_200']].index.tolist(),
        key=lambda i: str(df_data_normal.at[i, 'Doc_Contable'])
    )

    for i in cand_idx:
        if i in paired_indices or i in broker_paired_indices:
            continue

        key_i = df_data_normal.at[i, '_match_key']
        amt_i = df_data_normal.at[i, 'Impte_Base']

        same_key_unpaired = df_data_normal[
            (df_data_normal['_match_key'] == key_i)
            & (df_data_normal.index != i)
            & (~df_data_normal.index.isin(paired_indices))
            & (~df_data_normal.index.isin(broker_paired_indices))
        ]
        if len(same_key_unpaired) == 0:
            continue

        cancels = same_key_unpaired[
            (same_key_unpaired['Impte_Base'] + amt_i).abs() <= COUNTERPART_TOL
        ]
        if len(cancels) > 0:
            partner_idx = cancels.index[0]

            # Check if either side is a known aduana broker -> override exclusion
            nombre_i = str(df_data_normal.at[i, 'Nombre'] or '').upper()
            nombre_p = str(df_data_normal.at[partner_idx, 'Nombre'] or '').upper()
            combined = nombre_i + ' || ' + nombre_p
            is_broker = any(p in combined for p in BROKER_VENDOR_PATTERNS)

            if is_broker:
                broker_paired_indices.add(i)
                broker_paired_indices.add(partner_idx)
            else:
                paired_indices.add(i)
                paired_indices.add(partner_idx)

    # Apply state changes
    # Case A: paired rows (non-broker) -> Excluir_tiene_contraparte
    n_with_partner = len(paired_indices)
    n_broker_kept = len(broker_paired_indices)
    for idx in paired_indices:
        df_data_normal.at[idx, 'Estado_Transaccion'] = 'Excluir_tiene_contraparte'

    # Case B: 02/200 candidates that did NOT find a partner -> Incluir?_no_contraparte
    # Broker-paired rows do NOT enter this branch (they found a partner; we kept both).
    overridable_states = ['Excluir?', 'EXCLUIR_ANULACION', 'INCLUIR']
    mask_no_partner = (
        df_data_normal['_is_02_200']
        & (~df_data_normal.index.isin(paired_indices))
        & (~df_data_normal.index.isin(broker_paired_indices))
        & df_data_normal['Estado_Transaccion'].isin(overridable_states)
    )
    n_no_partner = mask_no_partner.sum()
    df_data_normal.loc[mask_no_partner, 'Estado_Transaccion'] = 'Incluir?_no_contraparte'

    print(f"  02/200 rows WITH partner (paired 1-to-1) -> Excluir_tiene_contraparte: {n_with_partner}")
    print(f"  02/200 rows WITHOUT partner -> Incluir?_no_contraparte: {n_no_partner}")
    print(f"  02/200 broker pairs KEPT (override) -> stay in current state: {n_broker_kept}")

    # Drop helper columns so they don't leak into output sheets
    df_data_normal = df_data_normal.drop(columns=['_doc_str', '_is_02_200', '_match_key'])

    print("\nEstado_Transaccion distribution (post-counterpart-check):")
    print(df_data_normal['Estado_Transaccion'].value_counts())

    # =============================================================================
    # STEP 20C: Rule 11 - Rescue 3900* negatives stuck in Excluir?
    # =============================================================================
    # Customer feedback (Mar 2026): vendor invoices in 3900* prefix that have
    # negative Impte_Base without an NC- prefix in factura were being marked
    # as 'Excluir?' by the legacy "negative + INCLUIR base -> suspicious" rule.
    # Per the customer, these are legitimate notas de credito / ajustes that
    # MUST enter the report. The accountant evaluates manually whether they
    # actually offset against positive counterparts.
    #
    # This rule is ADDITIVE - does NOT touch existing logic. Runs AFTER Step 20B
    # so 02/200 counterpart pairing already happened. Only rescues 3900* docs
    # currently in 'Excluir?' state (i.e., what Rule 7 caught).
    # =============================================================================
    print("\nApplying Rule 11: Rescue 3900* negatives stuck in Excluir?...")

    mask_rule11 = (
        df_data_normal['Doc_Contable'].astype(str).str.startswith('3900')
        & (df_data_normal['Estado_Transaccion'] == 'Excluir?')
        & (df_data_normal['Impte_Base'] < 0)
    )
    n_rule11 = mask_rule11.sum()
    df_data_normal.loc[mask_rule11, 'Estado_Transaccion'] = 'Incluir_Negativo_Rescatado'

    if n_rule11 > 0:
        print(f"  Rule 11: rescued {n_rule11} negative 3900* docs from Excluir? -> Incluir_Negativo_Rescatado")
    else:
        print("  Rule 11: no docs matched (none to rescue this run)")

    # =============================================================================
    # STEP 20D: Rule 12 - Anulación de SEGUROS (insurance pairing)
    # =============================================================================
    # Customer feedback (Mar 2026): insurance vendors (ASSA COMPAÑIA DE SEGUROS,
    # etc.) periodically have matching positive/negative pairs that cancel each
    # other - pólizas + reversiones/reclamaciones for the same amount. The
    # customer excludes ALL paired docs from the report (because net effect = 0).
    #
    # Detection:
    #   - Vendor name contains 'SEGURO' or 'ASEGUR' (case-insensitive)
    # Pairing logic (1-to-1, similar to Step 20B counterpart):
    #   - Group SEGUROS rows by identificacion_fiscal + abs(Impte_Base)
    #   - Within each group, pair positives with negatives (1-to-1)
    #   - Paired rows -> 'Excluir_seguros_anulacion' (new state, drops from report)
    #   - Orphans (no pair) stay in their current state (legitimate insurance payments)
    #
    # Runs AFTER Rule 11 so any rescued negatives are also candidates for pairing.
    # OVERRIDES any prior state for paired rows (more specific classification).
    # =============================================================================
    print("\nApplying Rule 12: Anulación de SEGUROS...")

    df_data_normal['_nombre_u'] = df_data_normal['Nombre'].fillna('').astype(str).str.upper()
    df_data_normal['_is_seguros'] = (
        df_data_normal['_nombre_u'].str.contains('SEGURO', na=False, regex=False)
        | df_data_normal['_nombre_u'].str.contains('ASEGUR', na=False, regex=False)
    )
    n_seguros_rows = df_data_normal['_is_seguros'].sum()
    print(f"  Candidate SEGUROS rows: {n_seguros_rows}")

    paired_seguros = set()
    if n_seguros_rows > 0:
        seguros_df = df_data_normal[df_data_normal['_is_seguros']].copy()
        seguros_df['_match_key'] = (
            seguros_df['identificacion_fiscal'].fillna('').astype(str).str.strip()
            + '||'
            + seguros_df['Impte_Base'].abs().round(2).astype(str)
        )

        for key, group in seguros_df.groupby('_match_key'):
            if len(group) < 2:
                continue
            positives = group[group['Impte_Base'] > 0].index.tolist()
            negatives = group[group['Impte_Base'] < 0].index.tolist()
            n_pairs = min(len(positives), len(negatives))
            for i in range(n_pairs):
                paired_seguros.add(positives[i])
                paired_seguros.add(negatives[i])

    n_paired_seguros = len(paired_seguros)
    for idx in paired_seguros:
        df_data_normal.at[idx, 'Estado_Transaccion'] = 'Excluir_seguros_anulacion'

    df_data_normal = df_data_normal.drop(columns=['_nombre_u', '_is_seguros'])

    if n_paired_seguros > 0:
        print(f"  Rule 12: paired {n_paired_seguros} SEGUROS rows -> Excluir_seguros_anulacion")
        print(f"           (orphans without pair remain in their original state)")
    else:
        print("  Rule 12: no SEGUROS cancellation pairs found")

    print("\nEstado_Transaccion distribution (post Rule 11 + 12):")
    print(df_data_normal['Estado_Transaccion'].value_counts())

    update_status('RUNNING', 'Estado_Transaccion done', 84)

    # =============================================================================
    # STEP 21: Process 4300* Documents (if any)
    # =============================================================================
    print("\nProcessing 4300* documents...")

    # Check if there are 4300* docs
    docs_4300_in_bset = bset[
        (bset['MWSKZ'].isin(TAX_CODES)) &
        (bset['BELNR'].str.startswith('4300'))
    ][['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()

    if len(docs_4300_in_bset) > 0:
        print(f"Found {len(docs_4300_in_bset)} 4300* docs with BSET data")

        # Get vendor lines for 4300*
        vendor_lines_4300 = vendor_items_raw[vendor_items_raw['BELNR'].str.startswith('4300')].copy()
        vendor_lines_4300 = vendor_lines_4300.merge(docs_4300_in_bset, on=['BUKRS', 'BELNR', 'GJAHR'], how='inner')

        # monto_linea = coalesce(SKFBT, DMBTR) - matches Databricks
        vendor_lines_4300['monto_linea'] = np.where(
            (vendor_lines_4300['SKFBT'].notna()) & (vendor_lines_4300['SKFBT'] != 0),
            vendor_lines_4300['SKFBT'],
            vendor_lines_4300['DMBTR']
        )

        # Join with headers and vendor master
        vendor_lines_4300 = vendor_lines_4300.merge(
            doc_headers[['BELNR', 'GJAHR', 'XBLNR', 'BKTXT', 't_imputa']],
            on=['BELNR', 'GJAHR'], how='left'
        )
        vendor_lines_4300 = vendor_lines_4300.merge(
            vendor_master, on='LIFNR', how='left'
        )
        vendor_lines_4300 = vendor_lines_4300.merge(
            itbms_by_doc, on=['BUKRS', 'BELNR', 'GJAHR'], how='left'
        )

        # =================================================================
        # 4300* ITBMS Allocation (Amount-Based)
        # =================================================================
        # Customer feedback (Mar 2026): the old text-matching approach
        # (months / "COMISION") could assign ITBMS to multiple vendor lines
        # when their texts both matched the ITBMS text. Example: doc 4300000766
        # had two vendor lines both with "ARZO 2025" in XBLNR and an ITBMS line
        # with "Comision por admin. mar" - both matched on "MAR" and both
        # received the 69.16 ITBMS, duplicating the tax.
        #
        # New rule: identify the gravada line by amount.
        #   base_gravada = total_ITBMS_doc / 0.07
        #   target = base_gravada + total_ITBMS_doc
        #   Find vendor line whose abs(monto_linea) == target (tolerance +/-0.02).
        #   That line: itbms_linea = total_ITBMS, indicador_4300 = 'I2'.
        #   Other lines: itbms_linea = 0, indicador_4300 = 'I0'.
        #
        # Applies to:
        #   - Single vendor line with ITBMS: that line is gravada (I2)
        #   - Multi-vendor with ITBMS: split per amount match
        #   - No ITBMS: all I0
        # =================================================================
        TAX_RATE_4300 = 0.07
        AMOUNT_TOL_4300 = 0.02

        # Initialize columns with defaults
        vendor_lines_4300['itbms_linea'] = 0.0
        vendor_lines_4300['indicador_4300'] = 'I0'

        if len(vendor_lines_4300) > 0:
            # Process each (BUKRS, BELNR, GJAHR) doc separately
            doc_groups = vendor_lines_4300.groupby(['BUKRS', 'BELNR', 'GJAHR']).groups
            for (bukrs, belnr, gjahr), group_idx in doc_groups.items():
                group_idx = list(group_idx)
                total_itbms = vendor_lines_4300.at[group_idx[0], 'itbms_from_accounts']
                if pd.isna(total_itbms):
                    total_itbms = 0.0

                has_itbms = abs(total_itbms) > 0.005
                if not has_itbms:
                    continue  # All lines stay at default (itbms_linea=0, indicador=I0)

                n_lines = len(group_idx)

                if n_lines == 1:
                    # Single vendor line takes all the ITBMS
                    idx = group_idx[0]
                    vendor_lines_4300.at[idx, 'itbms_linea'] = total_itbms
                    vendor_lines_4300.at[idx, 'indicador_4300'] = 'I2'
                    continue

                # Multi-vendor with ITBMS: amount-based detection
                base = total_itbms / TAX_RATE_4300
                target = base + total_itbms
                abs_monto = vendor_lines_4300.loc[group_idx, 'monto_linea'].abs()
                matches = (abs_monto - target).abs() < AMOUNT_TOL_4300

                if matches.sum() >= 1:
                    first_match_idx = abs_monto.index[matches][0]
                    vendor_lines_4300.at[first_match_idx, 'itbms_linea'] = total_itbms
                    vendor_lines_4300.at[first_match_idx, 'indicador_4300'] = 'I2'
                    if matches.sum() > 1:
                        print(f"  WARNING 4300* {belnr}: {matches.sum()} vendor lines match target {target:.2f}"
                              f" - assigned to first. Review needed.")
                else:
                    # Fallback: no amount match found. Put ITBMS on first line, keep I0.
                    idx = group_idx[0]
                    vendor_lines_4300.at[idx, 'itbms_linea'] = total_itbms
                    print(f"  WARNING 4300* {belnr}: multi-vendor with ITBMS={total_itbms:.2f},"
                          f" no line matches target {target:.2f}."
                          f" Vendor amounts: {abs_monto.tolist()}."
                          f" ITBMS placed on first line, marked I0.")

            n_i2 = (vendor_lines_4300['indicador_4300'] == 'I2').sum()
            n_i0 = (vendor_lines_4300['indicador_4300'] == 'I0').sum()
            print(f"  4300* allocation: {n_i2} gravada (I2), {n_i0} exenta/no-itbms (I0)")

        vendor_lines_4300['itbms_linea'] = vendor_lines_4300['itbms_linea'].fillna(0)

        # Build 4300* records
        vendor_lines_4300['stcd_concat'] = vendor_lines_4300['STCD1'].fillna('') + vendor_lines_4300['STCD2'].fillna('')
        vendor_lines_4300['identificacion_fiscal'] = np.where(
            vendor_lines_4300['stcd_concat'].str.len() >= 2,
            vendor_lines_4300['stcd_concat'].str[:-2],
            vendor_lines_4300['stcd_concat']
        )
        vendor_lines_4300['dv'] = np.where(
            vendor_lines_4300['stcd_concat'].str.len() >= 2,
            vendor_lines_4300['stcd_concat'].str[-2:],
            ''
        )

        # Factura
        vendor_lines_4300['Factura'] = vendor_lines_4300['XBLNR'].fillna('')

        # Monto: Impte_Base = monto_linea - itbms_linea, Importe = itbms_linea
        vendor_lines_4300['Impte_Base'] = vendor_lines_4300['monto_linea'] - vendor_lines_4300['itbms_linea']
        vendor_lines_4300['Importe'] = vendor_lines_4300['itbms_linea']

        # Estado_Transaccion for 4300*
        vendor_lines_4300['is_tarjeta'] = False
        vendor_lines_4300['is_excluded'] = False
        vendor_lines_4300['_has_aduana'] = False
        vendor_lines_4300['_has_tesoro'] = False
        # Tarjeta detection + non-TESORO exclusions + ADUANA / TESORO presence
        other_keywords_4300 = [k for k in EXCLUSION_KEYWORDS if k.upper() != 'TESORO']
        for field in ['ZUONR', 'XBLNR', 'SGTXT', 'BKTXT', 'NAME1']:
            if field in vendor_lines_4300.columns:
                s = vendor_lines_4300[field].fillna('').str.upper()
                for kw in ['TARJETA', 'GASTOS TARJETA']:
                    vendor_lines_4300['is_tarjeta'] = vendor_lines_4300['is_tarjeta'] | s.str.contains(kw, na=False)
                for kw in other_keywords_4300:
                    vendor_lines_4300['is_excluded'] = vendor_lines_4300['is_excluded'] | s.str.contains(kw.upper(), na=False)
                vendor_lines_4300['_has_aduana'] = vendor_lines_4300['_has_aduana'] | s.str.contains('ADUANA', na=False)
                vendor_lines_4300['_has_tesoro'] = vendor_lines_4300['_has_tesoro'] | s.str.contains('TESORO', na=False)
        # TESORO excludes unless ADUANA is also present (DC00 Caso D — broker aduanero)
        vendor_lines_4300['is_excluded'] = vendor_lines_4300['is_excluded'] | (
            vendor_lines_4300['_has_tesoro'] & ~vendor_lines_4300['_has_aduana']
        )
        # REEMBOLSO/REMBOLSO: scan ONLY in Referencia (XBLNR). Customer rule NP00 Caso B Apr 2026.
        for field in ['XBLNR']:
            if field in vendor_lines_4300.columns:
                s = vendor_lines_4300[field].fillna('').str.upper()
                for kw in REEMBOLSO_KEYWORDS:
                    vendor_lines_4300['is_excluded'] = vendor_lines_4300['is_excluded'] | s.str.contains(kw, na=False)

        vendor_lines_4300['has_itbms_accounts'] = vendor_lines_4300['itbms_from_accounts'].notna()
        vendor_lines_4300['Estado_Transaccion'] = np.where(
            vendor_lines_4300['is_tarjeta'], 'Tarjeta_Credito',
            np.where(vendor_lines_4300['is_excluded'], 'EXCLUIR',
                np.where(vendor_lines_4300['has_itbms_accounts'],
                         'Manual_4300_Incluir', 'Manual_4300_Incluir?'))
        )

        df_data_4300 = pd.DataFrame({
            't_compra': 'CL',
            'input': vendor_lines_4300['t_imputa'].values,
            'identificacion_fiscal': vendor_lines_4300['identificacion_fiscal'].values,
            'dv': vendor_lines_4300['dv'].values,
            'Nombre': vendor_lines_4300['NAME1'].values,
            'Doc_Contable': vendor_lines_4300['BELNR'].values,
            'ITBMS': vendor_lines_4300['indicador_4300'].values,  # I2 for gravada, I0 for exenta (set by allocate_itbms_4300)
            'Concepto_Pago': vendor_lines_4300['ZUONR'].values,
            'Factura': vendor_lines_4300['Factura'].values,
            'Fe_Contab': vendor_lines_4300['BUDAT'].values,
            'Mes': int(MONAT),
            'Impte_Base': vendor_lines_4300['Impte_Base'].values,
            'Importe': vendor_lines_4300['Importe'].values,
            'Texto_Posicion': vendor_lines_4300.get('SGTXT', pd.Series([None]*len(vendor_lines_4300))).values,
            'Texto_Cabecera': vendor_lines_4300['BKTXT'].values,
            'Estado_Transaccion': vendor_lines_4300['Estado_Transaccion'].values,
            'is_tesoro_3900_2000': False
        })

        print(f"4300* records: {len(df_data_4300)}")
    else:
        print("No 4300* documents found")
        df_data_4300 = pd.DataFrame(columns=df_data_normal.columns)

    # =============================================================================
    # STEP 22: Combine Normal + 4300* data
    # =============================================================================
    df_data_original = pd.concat([df_data_normal, df_data_4300], ignore_index=True)
    print(f"df_data_original (combined): {len(df_data_original)} records")

    # SNAPSHOT for hidden trace sheet: _Data_Original
    # (Normal + 4300* records, BEFORE Creditos Fiscales are appended)
    snap_data_original = df_data_original.copy()

    # =============================================================================
    # STEP 23: Creditos Fiscales (S2556401TP) - Databricks v4.1 Logic
    # =============================================================================
    print("\nProcessing Creditos Fiscales (S2556401TP) - v4.1 logic...")

    # Initialize snapshot for hidden trace sheet (will stay empty if no CF found)
    snap_creditos_fiscales = pd.DataFrame()

    # Step 14 from Databricks: Full query from BSEG, not from df_cuentas_itbms_2
    # 1. Find vendor via PO number in BSEG (ebeln -> lifnr)
    if 'EBELN' not in bseg.columns:
        bseg['EBELN'] = ''

    bseg_vendor_po = bseg[
        (bseg['LIFNR'].str.strip() != '') & (bseg['LIFNR'].notna()) &
        (bseg['EBELN'].str.strip() != '') & (bseg['EBELN'].notna())
    ].groupby('EBELN').agg(lifnr_po=('LIFNR', 'max')).reset_index()

    # 2. Get BSEG lines for S2556401TP
    creditos_bseg = bseg[
        (bseg['BUKRS'] == BUKRS) &
        (bseg['HKONT'] == 'S2556401TP') &
        (bseg['GJAHR'] == GJAHR)
    ].copy()

    if len(creditos_bseg) > 0:
        # Join with BKPF for budat filter
        creditos_base = creditos_bseg.merge(
            bkpf[['BUKRS', 'BELNR', 'GJAHR', 'BUDAT', 'XBLNR', 'BKTXT']],
            on=['BUKRS', 'BELNR', 'GJAHR'], how='inner'
        )
        creditos_base = creditos_base[
            (creditos_base['BUDAT'] >= DATE_START) &
            (creditos_base['BUDAT'] <= DATE_END)
        ]

        if len(creditos_base) > 0:
            # Extract orden_compra from bktxt (first 10 chars)
            creditos_base['orden_compra'] = creditos_base['BKTXT'].fillna('').str[:10].str.strip()

            # Join with vendor PO lookup (via BSEG vendor lines)
            creditos_base = creditos_base.merge(
                bseg_vendor_po,
                left_on='orden_compra', right_on='EBELN', how='left'
            )

            # CUSTOMER FEEDBACK (Apr 2026, DC00 Caso A): for 02000* aduana docs the BSEG
            # vendor-line lookup often fails because the 02000 doc itself has no vendor line.
            # Fall back to EKKO (PO header table) to resolve LIFNR directly from the PO
            # number stored in BKTXT (pattern: 4400xxxxxx-xxxxxx-VARIOS).
            # This resolves the NaN Nombre issue AND enables vendor-based rate detection.
            if 'ekko' in dir() and len(ekko) > 0 and 'EBELN' in ekko.columns:
                ekko_lookup = ekko.drop_duplicates(subset=['EBELN']).set_index('EBELN')['LIFNR']
                fallback_lifnr = creditos_base['orden_compra'].map(ekko_lookup)
                creditos_base['lifnr_po'] = creditos_base['lifnr_po'].fillna(fallback_lifnr)
                resolved_count = fallback_lifnr.notna().sum()
                print(f"Creditos_Fiscales EKKO fallback: resolved {resolved_count} additional LIFNRs from POs")

            # v3.11: segunda busqueda cuando el texto de cabecera no trae una OC valida
            # (ej. OC con 9 digitos). 1) OC de las posiciones del propio documento;
            # 2) acreedor de las posiciones del propio documento.
            try:
                _cf_sin = creditos_base['lifnr_po'].isna() | (creditos_base['lifnr_po'].astype(str).str.strip() == '')
                if _cf_sin.any():
                    _cf_bs = bseg[bseg['BELNR'].isin(creditos_base.loc[_cf_sin, 'BELNR'])]
                    _cf_po = (_cf_bs[_cf_bs['EBELN'].fillna('').astype(str).str.strip() != '']
                              .groupby('BELNR')['EBELN'].first())
                    _cf_l1 = creditos_base.loc[_cf_sin, 'BELNR'].map(_cf_po)
                    if 'ekko' in dir() and len(ekko) > 0 and 'EBELN' in ekko.columns:
                        _cf_l1 = _cf_l1.map(ekko.drop_duplicates(subset=['EBELN']).set_index('EBELN')['LIFNR'])
                    else:
                        _cf_l1 = _cf_l1.map(bseg_vendor_po.set_index('EBELN')['lifnr_po'])
                    _cf_ac = (_cf_bs[_cf_bs['LIFNR'].fillna('').astype(str).str.strip() != '']
                              .groupby('BELNR')['LIFNR'].first())
                    _cf_l2 = creditos_base.loc[_cf_sin, 'BELNR'].map(_cf_ac)
                    _cf_new = _cf_l1.where(_cf_l1.notna() & (_cf_l1.astype(str).str.strip() != ''), _cf_l2)
                    creditos_base.loc[_cf_sin, 'lifnr_po'] = _cf_new
                    print(f"Creditos_Fiscales v3.11: {int(_cf_sin.sum())} sin proveedor por texto de cabecera; "
                          f"resueltos por posiciones del documento: {int(_cf_new.notna().sum())}")
            except Exception as _cf_e:
                print(f"  aviso: segunda busqueda de proveedor de creditos fiscales no disponible: {_cf_e}")

            # Join with LFA1 for vendor info
            creditos_base = creditos_base.merge(
                lfa1[['LIFNR', 'NAME1', 'STCD1', 'STCD2']],
                left_on='lifnr_po', right_on='LIFNR', how='left',
                suffixes=('', '_vendor')
            )

            # Calculate amounts (Databricks logic)
            creditos_base['ImpteBase'] = np.where(
                creditos_base['SHKZG'] == 'S', creditos_base['DMBTR'],
                np.where(creditos_base['SHKZG'] == 'H', -creditos_base['DMBTR'],
                         creditos_base['DMBTR'])
            )

            # WRBTR for Importe/ITBMS (foreign currency amount)
            if 'WRBTR' not in creditos_base.columns:
                creditos_base['WRBTR'] = creditos_base['DMBTR']
            else:
                creditos_base['WRBTR'] = pd.to_numeric(creditos_base['WRBTR'], errors='coerce').fillna(creditos_base['DMBTR'])

            creditos_base['Importe_cf'] = np.where(
                creditos_base['SHKZG'] == 'S', creditos_base['WRBTR'],
                np.where(creditos_base['SHKZG'] == 'H', -creditos_base['WRBTR'],
                         creditos_base['WRBTR'])
            )

            # CUSTOMER FEEDBACK (Apr 2026, DC00 Caso A): AMBEV LUXEMBOURG aduana imports
            # use 10% ITBMS rate (liquor), all other Creditos_Fiscales aduana docs use 7%.
            # The rate determines how MONTO is back-calculated from the detected ITBMS in
            # G/L accounts: MONTO = ITBMS / rate.
            # NP00 Caso A confirmation: non-AMBEV vendors (INDEL, KHS, IMERYS, etc.) → 7%.
            # Liquor vendors get 10% ITBMS rate (vs 7% default).
            # AMBEV LUXEMBOURG: confirmed by customer Apr 2026 (DC00 Caso A).
            # CERVECERIA NACIONAL DOMINICANA: discovered Jun 2026 — same pattern as AMBEV LUX
            # (cerveza importada con registro de aduana). ITBMS matches at cent but MONTO was
            # off by ratio 10/7 ($115K diff on a single doc). Customer-confirmed extension.
            LIQUOR_VENDOR_PATTERNS = ['AMBEV LUXEMBOURG', 'CERVECERIA NACIONAL DOMINICANA']
            nombre_upper_cf = creditos_base['NAME1'].fillna('').astype(str).str.upper() \
                if 'NAME1' in creditos_base.columns else pd.Series([''] * len(creditos_base))
            is_liquor_cf = pd.Series(False, index=creditos_base.index)
            for pat in LIQUOR_VENDOR_PATTERNS:
                is_liquor_cf = is_liquor_cf | nombre_upper_cf.str.contains(pat, na=False)
            creditos_base['_rate_cf'] = np.where(is_liquor_cf, 0.10, 0.07)
            creditos_base['MONTO_cf'] = creditos_base['Importe_cf'] / creditos_base['_rate_cf']
            creditos_base['ITBMS_cf'] = creditos_base['Importe_cf']
            print(f"Creditos_Fiscales rate detection: {is_liquor_cf.sum()} rows @ 10%, "
                  f"{(~is_liquor_cf).sum()} rows @ 7%")

            # Factura (NC prefix handling)
            creditos_base['Factura'] = creditos_base['XBLNR'].fillna('')
            mask_nc_cf = (creditos_base['Factura'].str[:2].str.upper() == 'NC') & (creditos_base['Factura'].str[2:3] != '-')
            creditos_base.loc[mask_nc_cf, 'Factura'] = 'NC-' + creditos_base.loc[mask_nc_cf, 'Factura'].str[2:]

            # Exclusion flags (Databricks logic)
            creditos_base['is_reclasificacion'] = creditos_base['SGTXT'].fillna('').str.upper().str.startswith('RECLASIFICACION ITBMS')
            creditos_base['is_02000_doc'] = creditos_base['BELNR'].str.startswith('02000')

            # Counterpart detection: find 02000* docs that pair with non-02000* docs
            # (same xblnr, same month, amounts cancel out)
            cf_for_counterpart = creditos_base[['BUKRS', 'BELNR', 'GJAHR', 'XBLNR', 'BUDAT', 'ImpteBase']].copy()
            cf_non02 = cf_for_counterpart[~cf_for_counterpart['BELNR'].str.startswith('02000')]
            cf_02 = cf_for_counterpart[cf_for_counterpart['BELNR'].str.startswith('02000')]

            counterpart_belnrs = set()       # NON-02000* docs that pair with a 02000*
            matched_02000_belnrs = set()     # 02000* docs that have a same-month counterpart
            if len(cf_non02) > 0 and len(cf_02) > 0:
                # Cross-join by matching xblnr and month, find canceling pairs
                pairs = cf_non02.merge(cf_02, on=['BUKRS', 'GJAHR'], suffixes=('_a', '_b'))
                pairs['xblnr_match'] = pairs['XBLNR_a'].fillna('').str.upper().str.strip() == pairs['XBLNR_b'].fillna('').str.upper().str.strip()
                pairs['month_match'] = pd.to_datetime(pairs['BUDAT_a'], errors='coerce').dt.month == pd.to_datetime(pairs['BUDAT_b'], errors='coerce').dt.month
                pairs['amt_cancel'] = (pairs['ImpteBase_a'] + pairs['ImpteBase_b']).abs() < 0.01
                matching = pairs[pairs['xblnr_match'] & pairs['month_match'] & pairs['amt_cancel']]
                # v3.3 FIX (pairing 1-a-1): cada doc solo puede cancelarse con UN partner.
                # Antes se usaban sets de TODOS los matches del cross-join, con lo que una
                # sola compensacion 02000* anulaba N facturas del mismo XBLNR/monto.
                # Caso real (IMERYS, NP00 Jul-2026): 1 compensacion (200001051, -1,828.04)
                # excluia 2 facturas (3900009497/98, +1,828.04 c/u), perdiendo $1,828.04 de
                # credito fiscal vs el saldo contabilizado de S2556401TP. El oficial lo
                # corregia con una fila manual "IMERYS 92522-71A". Con pairing 1-a-1 la
                # factura sin par queda viva y entra al reporte.
                matching = matching.sort_values(['BELNR_a', 'BELNR_b'])
                _used_a, _used_b = set(), set()
                for _, _p in matching.iterrows():
                    if _p['BELNR_a'] in _used_a or _p['BELNR_b'] in _used_b:
                        continue
                    _used_a.add(_p['BELNR_a'])
                    _used_b.add(_p['BELNR_b'])
                counterpart_belnrs = _used_a               # non-02000* paired 1-a-1
                matched_02000_belnrs = _used_b             # 02000* paired 1-a-1

            creditos_base['is_counterpart_of_02000'] = creditos_base['BELNR'].isin(counterpart_belnrs)
            creditos_base['is_02000_paired'] = creditos_base['BELNR'].isin(matched_02000_belnrs)

            # Estado_Transaccion for Creditos Fiscales
            # CUSTOMER FEEDBACK (Apr 2026): 02000* docs without same-month counterpart are
            # prior-period reversals (e.g., 2025 entries being reversed this month) and MUST
            # be included in the report. Previous logic excluded ALL 02000* indiscriminately
            # via `is_02000_doc`. New logic excludes only 02000* that have a same-month
            # counterpart pair (which would otherwise net to zero). Unpaired 02000* docs go
            # to Creditos_Fiscales (entran al reporte). Note: their Nombre may come blank
            # because they are 02000-source docs without direct vendor master link; resolving
            # the Nombre via PO/EKKO lookup is a follow-up improvement (Option 2).
            creditos_base['Estado_Transaccion'] = np.where(
                creditos_base['is_reclasificacion'], 'Creditos_Fiscales_Excluir',
                np.where(creditos_base['is_02000_paired'], 'Creditos_Fiscales_Excluir',
                    np.where(creditos_base['is_counterpart_of_02000'], 'Creditos_Fiscales_Excluir',
                             'Creditos_Fiscales'))
            )

            print(f"Creditos Fiscales total: {len(creditos_base)}")
            print(f"  Creditos_Fiscales: {(creditos_base['Estado_Transaccion'] == 'Creditos_Fiscales').sum()}")
            print(f"  Excluir: {(creditos_base['Estado_Transaccion'] == 'Creditos_Fiscales_Excluir').sum()}")

            # Build Creditos Fiscales records for Combinado
            # Use LFA1 vendor name (from PO lookup) and stcd1/stcd2
            df_creditos = pd.DataFrame({
                't_compra': 'CL',
                'input': 'MS',
                'identificacion_fiscal': creditos_base.get('STCD1', pd.Series([None]*len(creditos_base))).values,
                'dv': creditos_base.get('STCD2', pd.Series([None]*len(creditos_base))).values,
                'Nombre': creditos_base.get('NAME1', pd.Series([None]*len(creditos_base))).values,
                'Doc_Contable': creditos_base['BELNR'].values,
                'ITBMS': '',  # Creditos Fiscales have no ITBMS indicator
                'Concepto_Pago': creditos_base['SGTXT'].values,
                'Factura': creditos_base['Factura'].values,
                'Fe_Contab': creditos_base['BUDAT'].values,
                'Mes': int(MONAT),
                'Impte_Base': creditos_base['MONTO_cf'].values,
                'Importe': creditos_base['ITBMS_cf'].values,
                'Texto_Posicion': creditos_base['SGTXT'].values,
                'Texto_Cabecera': creditos_base['BKTXT'].values,
                'Estado_Transaccion': creditos_base['Estado_Transaccion'].values,
                'is_tesoro_3900_2000': False
            })

            df_data_original = pd.concat([df_data_original, df_creditos], ignore_index=True)
            print(f"Added {len(df_creditos)} Creditos Fiscales records to df_data_original")

            # SNAPSHOT for hidden trace sheet: _Data_Creditos_Fiscales
            snap_creditos_fiscales = df_creditos.copy()
        else:
            print("No Creditos Fiscales in date range")
    else:
        print("No S2556401TP lines found in BSEG")

    # =============================================================================
    # STEP 24: Load Proveedores.xlsx and Create Final Output
    # =============================================================================
    print(f"\nLoading proveedores: {PROVEEDORES_PATH}")

    # v4.0: las bases viven en el libro de control; Proveedores.xlsx queda como respaldo
    CONTROL_PATH = os.path.join(SCRIPT_DIR, config.get("FILES", "control_workbook", fallback="ITBMS_Control.xlsm"))

    def _leer_bd(hoja):
        """Lee una hoja BD_* del libro de control. Devuelve None si no esta disponible."""
        if not os.path.exists(CONTROL_PATH):
            return None
        _ruta = CONTROL_PATH
        try:
            return pd.read_excel(_ruta, sheet_name=hoja, header=0, dtype=str)
        except PermissionError:
            try:
                import shutil, tempfile
                _tmp = os.path.join(tempfile.gettempdir(), "ITBMS_Control_lectura.xlsm")
                shutil.copy2(CONTROL_PATH, _tmp)
                return pd.read_excel(_tmp, sheet_name=hoja, header=0, dtype=str)
            except Exception as _e:
                print(f"  aviso: no se pudo leer {hoja} del libro de control: {_e}")
                return None
        except Exception as _e:
            print(f"  aviso: hoja {hoja} no disponible en el libro de control ({type(_e).__name__})")
            return None

    BD_CUENTAS = _leer_bd('BD_Cuentas_Formulario')
    _bd_prov = _leer_bd('BD_Proveedores')
    _bd_ind = _leer_bd('BD_Indicadores')
    print(f"Libro de control: {CONTROL_PATH} | BD_Cuentas_Formulario: {'si' if BD_CUENTAS is not None else 'no'} | "
          f"BD_Proveedores: {'si' if _bd_prov is not None else 'no'} | BD_Indicadores: {'si' if _bd_ind is not None else 'no'}")

    if _bd_prov is not None and _bd_prov.shape[1] >= 4 and len(_bd_prov) > 0:
        df_proveedor = _bd_prov.iloc[:, :4].copy()
        print(f"Proveedores desde BD_Proveedores (libro de control): {len(df_proveedor)}")
    else:
        df_proveedor = pd.read_excel(PROVEEDORES_PATH, sheet_name='Proveedor', header=0, dtype=str).iloc[:, :4]
        print(f"Proveedores desde {PROVEEDORES_PATH}: {len(df_proveedor)}")
    df_proveedor.columns = ['NOMBRE', 'Tipo_Persona', 'RUC', 'DV']
    df_proveedor = df_proveedor[df_proveedor['NOMBRE'].fillna('').astype(str).str.strip() != ''].copy()
    df_proveedor['NOMBRE_UPPER'] = df_proveedor['NOMBRE'].astype(str).str.upper().str.strip()
    df_proveedor['Tipo_Persona'] = df_proveedor['Tipo_Persona'].fillna('').astype(str).str.strip().replace('nan', '')
    df_proveedor['RUC'] = df_proveedor['RUC'].fillna('').astype(str).str.strip().replace('nan', '')
    df_proveedor['DV'] = (df_proveedor['DV'].fillna('').astype(str).str.strip().replace('nan', '')
                          .str.replace(r'\.0$', '', regex=True))
    df_proveedor['DV'] = df_proveedor['DV'].map(lambda _v: _v.zfill(2) if isinstance(_v, str) and _v.isdigit() else _v)
    # v4.0: RUC y DV de la base para reemplazar el dato de SAP cuando el proveedor esta en la base.
    # DV vacio en la base: '00' si el proveedor es extranjero (E), como en el informe oficial; si no, el de SAP.
    df_proveedor['RUC'] = df_proveedor['RUC'].str.replace(r'\.0$', '', regex=True)
    _prov_bd = (df_proveedor[df_proveedor['RUC'].ne('')]
                .drop_duplicates(subset=['NOMBRE_UPPER'])
                .set_index('NOMBRE_UPPER')[['RUC', 'DV', 'Tipo_Persona']])

    def _ruc_dv_bd(nombre_upper, ruc_sap, dv_sap):
        _ruc = nombre_upper.map(_prov_bd['RUC'])
        _dv = nombre_upper.map(_prov_bd['DV']).fillna('')
        _tp = nombre_upper.map(_prov_bd['Tipo_Persona']).fillna('')
        _ok = _ruc.notna()
        _dv_out = np.where(_ok & (_dv != ''), _dv, np.where(_ok & (_tp == 'E'), '00', dv_sap))
        return (_ruc.where(_ok, ruc_sap), pd.Series(_dv_out, index=nombre_upper.index), int(_ok.sum()))

    if _bd_ind is not None and _bd_ind.shape[1] >= 4 and len(_bd_ind) > 0:
        df_indicador = _bd_ind.iloc[:, :4].copy()
    else:
        df_indicador = pd.read_excel(PROVEEDORES_PATH, sheet_name='Indicador', header=0)
    df_indicador.columns = ['CODIGO', 'NOMBRE_IND', 'Num', 'Num2']
    df_indicador['CODIGO'] = df_indicador['CODIGO'].astype(str).replace('nan', '')
    df_indicador['Num'] = pd.to_numeric(df_indicador['Num'], errors='coerce').fillna(0).astype(int)
    df_indicador['Num2'] = pd.to_numeric(df_indicador['Num2'], errors='coerce').fillna(0).astype(int)

    print(f"Proveedores: {len(df_proveedor)}, Indicadores: {len(df_indicador)}")

    # =============================================================================
    # STEP 25: Create Combinado_1 (with Jaime Sevillano for Tesoro Nacional)
    # =============================================================================
    print("Creating Combinado_1...")

    combinado_1 = df_data_original.copy()

    # Split: non-Creditos_Fiscales vs Creditos_Fiscales
    mask_cf = combinado_1['Estado_Transaccion'].str.startswith('Creditos_Fiscales')
    combinado_normal = combinado_1[~mask_cf].copy()
    combinado_cf = combinado_1[mask_cf].copy()

    # --- Process normal records (matching Databricks Step 16) ---
    combinado_normal['NOMBRE_UPPER'] = combinado_normal['Nombre'].fillna('').str.upper().str.strip()
    combinado_normal = combinado_normal.merge(
        df_proveedor[['NOMBRE_UPPER', 'Tipo_Persona']].drop_duplicates(subset=['NOMBRE_UPPER']),
        on='NOMBRE_UPPER', how='left'
    )
    combinado_normal = combinado_normal.merge(
        df_indicador[['CODIGO', 'Num', 'Num2']].drop_duplicates(subset=['CODIGO']),
        left_on='ITBMS', right_on='CODIGO', how='left'
    )

    # Replace Tesoro Nacional with Jaime R Sevillano
    mask_tesoro_rename = (
        combinado_normal['is_tesoro_3900_2000'] &
        (combinado_normal['Estado_Transaccion'] == 'INCLUIR')
    )
    # v4.2 (Finanzas 16-dic-2026): TESORO NAL + ADUANA en el nombre -> siempre Jaime R Sevillano
    _nom_tes = combinado_normal['Nombre'].fillna('').astype(str).str.upper()
    mask_tesoro_rename = mask_tesoro_rename | (_nom_tes.str.contains('TESORO NAL', regex=False)
                                               & _nom_tes.str.contains('ADUANA', regex=False))
    print(f"Tesoro Nacional renamed to Jaime Sevillano: {mask_tesoro_rename.sum()} records")

    # CUSTOMER FEEDBACK (Apr 2026, DC00 Caso G): Manual 4xxx docs with ITBMS > 0 must
    # have their INDICADOR overridden based on the detected tax rate:
    #   * Rate ≈ 7%   → I2
    #   * Rate ≈ 10%  → IA
    # Reason: SAP records sometimes carry MWSKZ=I0 on the vendor line even when the
    # tax accrual is present in the offsetting G/L. The customer's reporting rule
    # is to use the indicator derived from the actual tax behavior, not the line MWSKZ.
    manual_4_states = ['Manual_4000_Incluir', 'Manual_4000_Incluir_ConImpuesto',
                       'Manual_4000_Incluir?',
                       'Manual_4300_Incluir', 'Manual_4300_Incluir?']
    is_manual_4 = combinado_normal['Estado_Transaccion'].isin(manual_4_states)
    has_itbms = combinado_normal['Importe'].abs() > 0.005
    safe_base = combinado_normal['Impte_Base'].abs().where(combinado_normal['Impte_Base'].abs() > 0.01, np.nan)
    rate_calc = (combinado_normal['Importe'].abs() / safe_base).fillna(0)

    indicador_override = combinado_normal['ITBMS'].copy()
    mask_i2 = is_manual_4 & has_itbms & rate_calc.between(0.065, 0.075)
    mask_ia = is_manual_4 & has_itbms & rate_calc.between(0.095, 0.105)
    indicador_override.loc[mask_i2] = 'I2'
    indicador_override.loc[mask_ia] = 'IA'
    print(f"Manual 4xxx INDICADOR override: {mask_i2.sum()} -> I2 (7%), {mask_ia.sum()} -> IA (10%)")

    _ruc_n, _dv_n, _n_bd = _ruc_dv_bd(combinado_normal['NOMBRE_UPPER'], combinado_normal['identificacion_fiscal'], combinado_normal['dv'])
    print(f"RUC/DV tomados de la base de proveedores: {_n_bd} de {len(combinado_normal)} filas")
    combinado_normal_out = pd.DataFrame({
        'TIPO': np.where(mask_tesoro_rename, 'N', combinado_normal['Tipo_Persona'].fillna('')),  # v4.1
        'RUC': np.where(mask_tesoro_rename, JAIME_SEVILLANO_RUC, _ruc_n),
        'DV': np.where(mask_tesoro_rename, JAIME_SEVILLANO_DV, _dv_n),
        'NOMBRE O RAZON SOCIAL': np.where(mask_tesoro_rename, JAIME_SEVILLANO_NOMBRE, combinado_normal['Nombre']),
        'Factura': combinado_normal['Factura'],
        'FECHA': combinado_normal['Fe_Contab'],
        'INDICADOR': indicador_override,
        'ind_1': combinado_normal['Num'].fillna(0),
        'ind2': combinado_normal['Num2'].fillna(0),
        'MONTO': combinado_normal['Impte_Base'],
        'ITBMS_AMT': combinado_normal['Importe'],
        'Nro documento': combinado_normal['Doc_Contable'],
        'Estado_Transaccion': combinado_normal['Estado_Transaccion']
    })

    # --- Process Creditos Fiscales (matching Databricks Step 16 cred section) ---
    if len(combinado_cf) > 0:
        combinado_cf['NOMBRE_UPPER'] = combinado_cf['Nombre'].fillna('').str.upper().str.strip()
        combinado_cf = combinado_cf.merge(
            df_proveedor[['NOMBRE_UPPER', 'Tipo_Persona']].drop_duplicates(subset=['NOMBRE_UPPER']),
            on='NOMBRE_UPPER', how='left'
        )

        combinado_cf_out = pd.DataFrame({
            'TIPO': combinado_cf['Tipo_Persona'].fillna(''),
            'RUC': _ruc_dv_bd(combinado_cf['NOMBRE_UPPER'], combinado_cf['identificacion_fiscal'], combinado_cf['dv'])[0],
            'DV': _ruc_dv_bd(combinado_cf['NOMBRE_UPPER'], combinado_cf['identificacion_fiscal'], combinado_cf['dv'])[1],
            'NOMBRE O RAZON SOCIAL': combinado_cf['Nombre'],
            'Factura': combinado_cf['Factura'],
            'FECHA': combinado_cf['Fe_Contab'],
            'INDICADOR': '',  # Creditos Fiscales: no indicador
            'ind_1': 6,  # Fixed value per Databricks
            'ind2': 2,   # Fixed value per Databricks
            'MONTO': combinado_cf['Impte_Base'],  # MONTO = wrbtr/0.07
            'ITBMS_AMT': combinado_cf['Importe'],  # ITBMS = wrbtr
            'Nro documento': '7%',  # Marker for Creditos Fiscales
            'Estado_Transaccion': combinado_cf['Estado_Transaccion']
        })

        df_combinado = pd.concat([combinado_normal_out, combinado_cf_out], ignore_index=True)
    else:
        df_combinado = combinado_normal_out.copy()

    # SNAPSHOT for hidden trace sheet: _Combinado_1
    # (ALL records including EXCLUIR/EXCLUIR_ANULACION/etc., before exclusion filter)
    snap_combinado_1 = df_combinado.copy()

    # Filter: remove exclusion states (matching Databricks + new counterpart rule)
    estados_excluir = [
        'EXCLUIR',
        'EXCLUIR_ANULACION',
        'Creditos_Fiscales_Excluir',
        'Excluir_2000_compensacion',
        'Excluir_tiene_contraparte',  # 02/200 docs with same-month counterpart
        'Excluir_seguros_anulacion',  # NEW: SEGUROS pairs that cancel each other
    ]
    df_combinado_filtered = df_combinado[~df_combinado['Estado_Transaccion'].isin(estados_excluir)].copy()

    print(f"Combinado_1 (after exclusions): {len(df_combinado_filtered)} records")
    print("Estado_Transaccion breakdown:")
    print(df_combinado_filtered['Estado_Transaccion'].value_counts())

    # =============================================================================
    # STEP 26: Create txt (final filtered data) - remove Excluir? states
    # =============================================================================
    print("Creating txt (final filtered data)...")

    # CUSTOMER FEEDBACK (Apr 2026, DC00 Caso E + NP00 Caso C): docs 4xxx* with the
    # "Manual_4xxx_Incluir?" state (originally marked uncertain because they had no ITBMS
    # detected in G/L accounts) MUST BE INCLUDED in the report. The customer rule: all
    # docs starting with 4 should enter the report regardless of whether ITBMS is present.
    # Only "Excluir?" (truly uncertain exclusions) stays in the filter list.
    estados_no_txt = ['Excluir?']
    df_txt = df_combinado_filtered[~df_combinado_filtered['Estado_Transaccion'].isin(estados_no_txt)].copy()

    print(f"txt records: {len(df_txt)}")
    print("Estado_Transaccion breakdown:")
    print(df_txt['Estado_Transaccion'].value_counts())

    # =============================================================================
    # STEP 27: Create Informe_Compras (from txt, matching Databricks Step 17->INFORME_COMPRAS)
    # =============================================================================
    print("Creating Informe_Compras...")

    df_informe_compras = df_txt[[
        'TIPO', 'RUC', 'DV', 'NOMBRE O RAZON SOCIAL', 'Factura', 'FECHA',
        'ind_1', 'INDICADOR', 'ind2', 'MONTO', 'ITBMS_AMT', 'Nro documento',
        'Estado_Transaccion'
    ]].copy()
    df_informe_compras.columns = [
        'TIPO', 'RUC', 'DV', 'NOMBRE_RAZON_SOCIAL', 'Factura', 'FECHA',
        'IND', 'INDICADOR', 'IND2', 'MONTO', 'ITBMS', 'No_documento',
        'Estado_Transaccion'
    ]

    print(f"Informe_Compras (from txt): {len(df_informe_compras)} records")

    # SNAPSHOT for hidden trace sheet: _Informe_Compras_PreI3
    # (Informe_Compras as built from txt, BEFORE Cuentas_ITBMS I3 rows are appended)
    snap_informe_pre_i3 = df_informe_compras.copy()

    # =========================================================================
    # STEP 27B: Add Cuentas_ITBMS rows (I3 docs not already in Informe_Compras)
    # =========================================================================
    # Pull from Cuentas_ITBMS (S2561010TP, S2562010TP) where II='I3'
    # and the document is NOT already in Informe_Compras
    existing_docs = set(df_informe_compras['No_documento'].unique())
    cuentas_i3 = df_cuentas_itbms[df_cuentas_itbms['II'] == 'I3'].copy()
    cuentas_i3_new = cuentas_i3[~cuentas_i3['No_doc'].isin(existing_docs)].copy()

    print(f"Cuentas_ITBMS I3 rows total: {len(cuentas_i3)}")
    print(f"Cuentas_ITBMS I3 rows NOT in Informe_Compras: {len(cuentas_i3_new)}")

    if len(cuentas_i3_new) > 0:
        # v3.5: metadata I3 (criterio oficial): agrupar por texto SAP, NOMBRE
        # desde el texto (antes NaN), Factura='CAJA', doc '0000000007'
        _i3_txt = cuentas_i3_new['Texto'].fillna('').astype(str).str.strip()
        _i3_nom = _i3_txt.where(_i3_txt != '', cuentas_i3_new['Nombre_1'].fillna('').astype(str))
        _i3_grp = (cuentas_i3_new.assign(_nom=_i3_nom)
                   .groupby('_nom', as_index=False)['Importe_en_ML'].sum())
        cuentas_extra = pd.DataFrame({
            'TIPO': '',
            'RUC': '',
            'DV': '',
            'NOMBRE_RAZON_SOCIAL': _i3_grp['_nom'].values,
            'Factura': 'CAJA',
            'FECHA': DATE_END,
            'IND': 6,
            'INDICADOR': 'I3',
            'IND2': 2,
            'MONTO': (_i3_grp['Importe_en_ML'] / 0.07).values,
            'ITBMS': _i3_grp['Importe_en_ML'].values,
            'No_documento': '0000000007',
            'Estado_Transaccion': 'Cuentas_ITBMS_I3'
        })
        df_informe_compras = pd.concat([df_informe_compras, cuentas_extra], ignore_index=True)
        print(f"Added {len(cuentas_extra)} Cuentas_ITBMS I3 rows to Informe_Compras (agrupadas por texto)")

    # =========================================================================
    # v3.11 - COLUMNA "Suma" (S/N) Y FILAS QUE VIENEN DE LA CUENTA DE ITBMS
    # =========================================================================
    # Suma = 'S': la fila suma en formulario, resumen y conciliacion.
    # Suma = 'N': la fila queda visible pero no suma. Finanzas puede cambiarla.
    import unicodedata as _ud

    def _norm_txt(_s):
        _s = '' if _s is None or (isinstance(_s, float) and pd.isna(_s)) else str(_s)
        return ''.join(_c for _c in _ud.normalize('NFKD', _s) if not _ud.combining(_c)).upper().strip()

    df_informe_compras['Suma'] = 'S'
    df_informe_compras['Nota'] = ''

    # ---- Lineas de las cuentas de ITBMS credito (mayor)
    _lg = pd.concat([df_cuentas_itbms, df_cuentas_itbms_2], ignore_index=True).copy()
    _lg['No_doc'] = _lg['No_doc'].astype(str).str.strip().str.zfill(10)
    _lg['Importe_en_ML'] = pd.to_numeric(_lg['Importe_en_ML'], errors='coerce').fillna(0.0)
    for _c in ('Texto', 'Texto_cab_documento', 'Referencia', 'II', 'Fe_contab'):
        if _c not in _lg.columns:
            _lg[_c] = ''
    _lg_txt = _lg['Texto'].map(_norm_txt)
    _lg_cab = _lg['Texto_cab_documento'].map(_norm_txt)
    _lg_ref = _lg['Referencia'].map(_norm_txt)
    _lg_sin_ind = _lg['II'].fillna('').astype(str).str.strip() == ''
    _lg_cierre = _lg_txt.str.startswith('RECLASIFICACION ITBMS') | _lg_cab.str.startswith('RECLASIFICACION ITBMS')
    _lg_2562 = _lg['Cuenta'] == 'S2562010TP'
    # ITBMS POS/MPOS: lineas positivas con texto ITBMS* (excl. intercompany)
    _lg_pos = (_lg_2562 & (_lg['Importe_en_ML'] > 0) & _lg_txt.str.startswith('ITBMS')
               & ~_lg_txt.str.contains('INTERCOMPANY'))
    # Ajustes manuales de POS: sin indicador, referencia IMPUESTO ITBMS (criterio Finanzas dic-2026)
    _lg_pos_man = (_lg_2562 & _lg_sin_ind & ~_lg_cierre & ~_lg_pos & _lg_ref.str.startswith('IMPUESTO ITBMS'))

    _filas_nuevas = []
    _mpos_itbms = round(float(_lg.loc[_lg_pos, 'Importe_en_ML'].sum()), 2)
    if _mpos_itbms != 0:
        _filas_nuevas.append({
            'TIPO': '', 'RUC': '', 'DV': '', 'NOMBRE_RAZON_SOCIAL': 'ITBMS POS/MPOS', 'Factura': 'CAJA',
            'FECHA': DATE_END, 'IND': 6, 'INDICADOR': 'I2', 'IND2': 2,
            'MONTO': _mpos_itbms / 0.07, 'ITBMS': _mpos_itbms, 'No_documento': '0000000007',
            'Estado_Transaccion': 'ITBMS_POS', 'Suma': 'S',
            'Nota': f"Cuenta S2562010TP | {int(_lg_pos.sum())} lineas POS/MPOS (texto ITBMS*)"})
        print(f"ITBMS POS/MPOS agregado como I2: base {_mpos_itbms/0.07:,.2f} / ITBMS {_mpos_itbms:,.2f} ({int(_lg_pos.sum())} lineas S2562010TP)")
    _posman_itbms = round(float(_lg.loc[_lg_pos_man, 'Importe_en_ML'].sum()), 2)
    if int(_lg_pos_man.sum()) > 0 and _posman_itbms != 0:
        _pm_docs = sorted(set(_lg.loc[_lg_pos_man, 'No_doc']))
        _filas_nuevas.append({
            'TIPO': '', 'RUC': '', 'DV': '', 'NOMBRE_RAZON_SOCIAL': 'ITBMS POS - ajustes manuales', 'Factura': 'IMPUESTO ITBMS',
            'FECHA': DATE_END, 'IND': 6, 'INDICADOR': 'I2', 'IND2': 2,
            'MONTO': _posman_itbms / 0.07, 'ITBMS': _posman_itbms, 'No_documento': '0000000007',
            'Estado_Transaccion': 'ITBMS_POS_Manual', 'Suma': 'S',
            'Nota': (f"Cuenta S2562010TP | {int(_lg_pos_man.sum())} asientos manuales con referencia IMPUESTO ITBMS: "
                     + ", ".join(_pm_docs[:12]) + (" ..." if len(_pm_docs) > 12 else ""))})
        print(f"ITBMS POS ajustes manuales (ref. IMPUESTO ITBMS): ITBMS {_posman_itbms:,.2f} ({int(_lg_pos_man.sum())} lineas)")
    if _filas_nuevas:
        df_informe_compras = pd.concat([df_informe_compras, pd.DataFrame(_filas_nuevas)], ignore_index=True)

    # ---- Asientos manuales: lineas SIN indicador en S2561010TP / S2562010TP que no son POS ni cierre
    _am_cand = _lg[_lg['Cuenta'].isin(['S2561010TP', 'S2562010TP']) & _lg_sin_ind & ~_lg_cierre & ~_lg_pos
                   & ~_lg_pos_man & (_lg['Importe_en_ML'].abs() > 0.004)].copy()

    _inf_doc = df_informe_compras['No_documento'].astype(str).str.strip().str.zfill(10)
    _inf_est = df_informe_compras['Estado_Transaccion'].astype(str)
    _inf_norm = ~(_inf_est.str.startswith('Creditos_Fiscales') | _inf_est.str.startswith('ITBMS_POS')
                  | (_inf_est == 'Cuentas_ITBMS_I3'))
    _inf_itbms_doc = (pd.to_numeric(df_informe_compras['ITBMS'], errors='coerce').fillna(0.0)[_inf_norm]
                      .groupby(_inf_doc[_inf_norm]).sum())
    _inf_itbms_doc = _inf_itbms_doc[_inf_itbms_doc.abs() > 0.005]

    # ---- NETEO: documento del informe compensado en la cuenta por otro de signo contrario -> N
    _am_fuera = _am_cand[~_am_cand['No_doc'].isin(_inf_itbms_doc.index)]
    _am_dentro = _am_cand[_am_cand['No_doc'].isin(_inf_itbms_doc.index)]
    _am_usadas = {}       # indice de linea fuera -> doc del informe que compensa
    AM_COMPENSADOS = {}   # doc del informe -> docs que lo compensan
    for _am_d, _am_g in _am_dentro.groupby('No_doc'):
        if abs(float(_am_g['Importe_en_ML'].sum()) - float(_inf_itbms_doc[_am_d])) > 0.01:
            continue
        _am_par = []
        for _am_i, _am_l in _am_g.iterrows():
            _am_q = _am_fuera[(_am_fuera['Cuenta'] == _am_l['Cuenta'])
                              & ((_am_fuera['Importe_en_ML'] + _am_l['Importe_en_ML']).abs() < 0.005)
                              & ~_am_fuera.index.isin(list(_am_usadas.keys()) + _am_par)]
            if len(_am_q) == 0:
                _am_par = None
                break
            _am_par.append(_am_q.index[0])
        if _am_par:
            for _k in _am_par:
                _am_usadas[_k] = _am_d
            AM_COMPENSADOS[_am_d] = sorted(set(_am_fuera.loc[_am_par, 'No_doc']))
    for _am_d, _am_c in AM_COMPENSADOS.items():
        _m = (_inf_doc == _am_d) & _inf_norm
        df_informe_compras.loc[_m, 'Suma'] = 'N'
        df_informe_compras.loc[_m, 'Nota'] = f"Compensado en la cuenta de ITBMS por doc {', '.join(_am_c)} (neto 0)"
        print(f"  v3.11 neteo: doc {_am_d} queda con N (ITBMS {float(_inf_itbms_doc[_am_d]):,.2f}); compensado por {', '.join(_am_c)}")
    if not AM_COMPENSADOS:
        print("  v3.11 neteo: sin documentos compensados en el mes")

    # ---- REGLA: documento manual 04*/4* con referencia RECLASIFICACION -> N
    _es_manual_doc = _inf_doc.str.startswith('04') | _inf_doc.str.startswith('4')
    _es_reclas = df_informe_compras['Factura'].map(_norm_txt).str.startswith('RECLASIF')
    _m = _es_manual_doc & _es_reclas & _inf_norm & (df_informe_compras['Suma'] == 'S')
    df_informe_compras.loc[_m, 'Suma'] = 'N'
    df_informe_compras.loc[_m, 'Nota'] = "Reclasificacion: no se considera (regla Finanzas dic-2026)"
    print(f"  v3.11 regla RECLASIFICACION: {int(_m.sum())} filas con N")

    # ---- Documentos manuales 04*/4* excluidos por las reglas: visibles con N
    _ex_estados = [_e for _e in (estados_excluir + estados_no_txt) if _e != 'Creditos_Fiscales_Excluir']
    _ex_doc = df_combinado['Nro documento'].astype(str).str.strip().str.zfill(10)
    _ex = df_combinado[df_combinado['Estado_Transaccion'].isin(_ex_estados)
                       & (_ex_doc.str.startswith('04') | _ex_doc.str.startswith('4'))]
    if len(_ex) > 0:
        _ex_out = _ex[['TIPO', 'RUC', 'DV', 'NOMBRE O RAZON SOCIAL', 'Factura', 'FECHA', 'ind_1', 'INDICADOR',
                       'ind2', 'MONTO', 'ITBMS_AMT', 'Nro documento', 'Estado_Transaccion']].copy()
        _ex_out.columns = ['TIPO', 'RUC', 'DV', 'NOMBRE_RAZON_SOCIAL', 'Factura', 'FECHA', 'IND', 'INDICADOR',
                           'IND2', 'MONTO', 'ITBMS', 'No_documento', 'Estado_Transaccion']
        _ex_out['Suma'] = 'N'
        _ex_out['Nota'] = "Documento manual excluido por regla: " + _ex_out['Estado_Transaccion'].astype(str)
        df_informe_compras = pd.concat([df_informe_compras, _ex_out], ignore_index=True)
    print(f"  v3.11 documentos manuales 04*/4* excluidos por regla, visibles con N: {len(_ex)}")

    # ---- Asientos manuales de la cuenta que no estan en el informe: visibles con N
    _docs_inf_todos = set(df_informe_compras['No_documento'].astype(str).str.strip().str.zfill(10))
    _am_solo = _am_cand[~_am_cand['No_doc'].isin(_docs_inf_todos)]
    _am_par_txt = {}
    _libres = list(_am_solo.index)
    for _i in list(_libres):
        if _i not in _libres or _i in _am_usadas:
            continue
        for _k in _libres:
            if _k == _i or _k in _am_usadas:
                continue
            if (_am_solo.loc[_k, 'Cuenta'] == _am_solo.loc[_i, 'Cuenta']
                    and _am_solo.loc[_k, 'No_doc'] != _am_solo.loc[_i, 'No_doc']
                    and abs(float(_am_solo.loc[_k, 'Importe_en_ML']) + float(_am_solo.loc[_i, 'Importe_en_ML'])) < 0.005):
                _am_par_txt[_i] = f"se compensa con doc {_am_solo.loc[_k, 'No_doc']} (neto 0)"
                _am_par_txt[_k] = f"se compensa con doc {_am_solo.loc[_i, 'No_doc']} (neto 0)"
                _libres.remove(_i)
                _libres.remove(_k)
                break
    _am_rows = []
    for _i, _a in _am_solo.iterrows():
        _imp = float(_a['Importe_en_ML'])
        _nota = f"Cuenta {_a['Cuenta']} | asiento manual sin indicador"
        if _i in _am_usadas:
            _nota += f" | compensa al doc {_am_usadas[_i]} (neto 0)"
        elif _i in _am_par_txt:
            _nota += " | " + _am_par_txt[_i]
        _nom = str(_a['Texto']).strip() if str(_a['Texto']).strip() not in ('', 'nan') else str(_a['Texto_cab_documento']).strip()
        _ref = str(_a['Referencia']).strip()
        _am_rows.append({
            'TIPO': '', 'RUC': '', 'DV': '', 'NOMBRE_RAZON_SOCIAL': _nom,
            'Factura': '' if _ref == 'nan' else _ref,
            'FECHA': _a['Fe_contab'], 'IND': 6, 'INDICADOR': 'I2', 'IND2': 2,
            'MONTO': _imp / 0.07, 'ITBMS': _imp, 'No_documento': _a['No_doc'],
            'Estado_Transaccion': 'Asiento_Manual', 'Suma': 'N', 'Nota': _nota})
    if _am_rows:
        df_informe_compras = pd.concat([df_informe_compras, pd.DataFrame(_am_rows)], ignore_index=True)
    print(f"  v3.11 asientos manuales de la cuenta visibles con N: {len(_am_rows)} lineas / "
          f"ITBMS {sum(_r['ITBMS'] for _r in _am_rows):,.2f}")

    # ---- v4.1 NP00: asientos manuales y ajustes POS de S2562010TP van como I3 (casilla 26), como en el oficial
    if BUKRS == 'NP00':
        _m = (df_informe_compras['Estado_Transaccion'].isin(['Asiento_Manual', 'ITBMS_POS_Manual'])
              & df_informe_compras['Nota'].fillna('').astype(str).str.contains('S2562010TP'))
        if _m.any():
            _i3 = df_indicador[df_indicador['CODIGO'] == 'I3']
            df_informe_compras.loc[_m, 'INDICADOR'] = 'I3'
            if len(_i3) > 0:
                df_informe_compras.loc[_m, 'IND'] = int(_i3['Num'].iloc[0])
                df_informe_compras.loc[_m, 'IND2'] = int(_i3['Num2'].iloc[0])
        print(f"  v4.1 NP00: asientos manuales / POS manual de S2562010TP como I3: {int(_m.sum())} filas")

    # ---- v4.1: documento manual 4xxx con ITBMS y tasa por linea distinta de 7% / 10%
    _inf_doc41 = df_informe_compras['No_documento'].astype(str).str.strip().str.zfill(10)
    _mo41 = pd.to_numeric(df_informe_compras['MONTO'], errors='coerce').fillna(0.0)
    _it41 = pd.to_numeric(df_informe_compras['ITBMS'], errors='coerce').fillna(0.0)
    _tasa41 = (_it41.abs() / _mo41.abs().where(_mo41.abs() > 0.01)).fillna(0)
    _m41 = (df_informe_compras['Estado_Transaccion'].isin(['Manual_4000_Incluir', 'Manual_4000_Incluir?',
                                                           'Manual_4300_Incluir', 'Manual_4300_Incluir?'])
            & (_it41.abs() > 0.005) & ~_tasa41.between(0.065, 0.075) & ~_tasa41.between(0.095, 0.105)
            & df_informe_compras['INDICADOR'].isin(['I0', 'I1', 'IA']))
    _n41 = 0
    _i2 = df_indicador[df_indicador['CODIGO'] == 'I2']
    for _i in list(df_informe_compras.index[_m41]):
        _base_n = round(float(_it41[_i]) / 0.07, 2)
        _exceso = round(_base_n - float(_mo41[_i]), 2)
        _otras = df_informe_compras.index[(_inf_doc41 == _inf_doc41[_i]) & (_it41.abs() <= 0.005)
                                          & df_informe_compras['INDICADOR'].isin(['I0', 'I1', 'IA'])]
        if _exceso > 0.005 and float(_mo41[_otras].sum()) + 0.005 < _exceso:
            continue  # no hay base exenta suficiente en el documento: no se toca
        df_informe_compras.loc[_i, 'INDICADOR'] = 'I2'
        if len(_i2) > 0:
            df_informe_compras.loc[_i, 'IND'] = int(_i2['Num'].iloc[0])
            df_informe_compras.loc[_i, 'IND2'] = int(_i2['Num2'].iloc[0])
        df_informe_compras.loc[_i, 'MONTO'] = _base_n
        df_informe_compras.loc[_i, 'Nota'] = (f"Base gravada = ITBMS / 7% ({_base_n:,.2f}); la linea original era "
                                              f"{float(_mo41[_i]):,.2f}. La diferencia se resto de las lineas exentas del documento.")
        _resta = _exceso
        _igual = [_k for _k in _otras if abs(float(_mo41[_k]) - _resta) < 0.005]
        for _k in (_igual[:1] or sorted(_otras, key=lambda _z: -float(_mo41[_z]))):
            if _resta <= 0.005:
                break
            _q = min(_resta, float(_mo41[_k]))
            df_informe_compras.loc[_k, 'MONTO'] = round(float(_mo41[_k]) - _q, 2)
            df_informe_compras.loc[_k, 'Nota'] = f"Se restaron {_q:,.2f} que pasaron a la linea gravada I2 del mismo documento."
            _resta = round(_resta - _q, 2)
        _n41 += 1
    print(f"  v4.1 documentos manuales con ITBMS y tasa por linea distinta de 7%/10%: {_n41} lineas pasadas a I2")

    # ---- v4.1: documentos manuales exentos con estado "Incluir?" -> N (Finanzas decide)
    _it_doc41 = pd.to_numeric(df_informe_compras['ITBMS'], errors='coerce').fillna(0.0).abs().groupby(_inf_doc41).transform('sum')
    _m = (df_informe_compras['Estado_Transaccion'].isin(['Manual_4000_Incluir?', 'Manual_4300_Incluir?'])
          & (_it_doc41 <= 0.005) & (df_informe_compras['Suma'] == 'S'))
    df_informe_compras.loc[_m, 'Suma'] = 'N'
    df_informe_compras.loc[_m, 'Nota'] = "Documento manual exento por confirmar (Incluir?): sale con N; Finanzas decide."
    print(f"  v4.1 documentos manuales exentos 'Incluir?' con N: {int(_m.sum())} filas")

    # ---- Listas opcionales por numero de documento: fijan S o N en cada corrida
    def _leer_lista_docs(_nombre):
        _res = {}
        _ruta = os.path.join(SCRIPT_DIR, "config", _nombre)
        if not os.path.exists(_ruta):
            print(f"  v3.11 {_nombre} no existe (opcional)")
            return _res
        try:
            _cfg = pd.read_excel(_ruta, sheet_name=0, header=0, dtype=str)
            _cfg.columns = [str(_c).strip() for _c in _cfg.columns]
            for _, _r in _cfg.iterrows():
                if str(_r.get('Sociedad', '')).strip().upper() != BUKRS:
                    continue
                if str(_r.get('Ejercicio', '')).strip().split('.')[0] != str(GJAHR):
                    continue
                _n = str(_r.get('No_doc', '')).strip().split('.')[0]
                if _n and _n.lower() != 'nan':
                    _mo = _r.get('Motivo', '')
                    _res[_n.zfill(10)] = '' if pd.isna(_mo) else str(_mo)
            print(f"  v3.11 {_nombre}: {len(_res)} documentos para {BUKRS} / {GJAHR}")
        except Exception as _e:
            print(f"  aviso: no se pudo leer {_nombre}: {_e}")
        return _res

    AM_INCLUIR = _leer_lista_docs("Asientos_Manuales_Incluir.xlsx")
    AM_EXCLUIR = _leer_lista_docs("Asientos_Manuales_Excluir.xlsx")
    _inf_doc = df_informe_compras['No_documento'].astype(str).str.strip().str.zfill(10)
    for _lista, _val, _txt in ((AM_INCLUIR, 'S', 'Incluido'), (AM_EXCLUIR, 'N', 'Excluido')):
        for _dn, _mo in _lista.items():
            if _dn == '0000000007':
                continue
            _m = _inf_doc == _dn
            if _m.any():
                df_informe_compras.loc[_m, 'Suma'] = _val
                df_informe_compras.loc[_m, 'Nota'] = (df_informe_compras.loc[_m, 'Nota'].astype(str)
                    + f" | {_txt} por lista de config" + (f": {_mo}" if _mo else ""))

    # ---- Creditos fiscales de aduana: tasa real en la columna de documento y aviso sin proveedor
    _cf_m = df_informe_compras['Estado_Transaccion'].astype(str) == 'Creditos_Fiscales'
    if _cf_m.any():
        _cf_mo = pd.to_numeric(df_informe_compras.loc[_cf_m, 'MONTO'], errors='coerce')
        _cf_it = pd.to_numeric(df_informe_compras.loc[_cf_m, 'ITBMS'], errors='coerce')
        _cf_tasa = (_cf_it / _cf_mo).round(2)
        df_informe_compras.loc[_cf_m, 'No_documento'] = _cf_tasa.map(
            lambda _t: f"{int(round(_t * 100))}%" if pd.notna(_t) and _t > 0 else '7%')
        _cf_nom41 = df_informe_compras['NOMBRE_RAZON_SOCIAL'].fillna('').astype(str).str.strip()
        _cf_sin_nom = _cf_m & (_cf_nom41.isin(['', 'nan']) | _cf_nom41.str.upper().str.startswith('TESORO NAL'))  # v4.1
        df_informe_compras.loc[_cf_sin_nom, 'Estado_Transaccion'] = 'Creditos_Fiscales / proveedor no identificado'
        df_informe_compras.loc[_cf_sin_nom, 'Nota'] = ("REVISAR: no se identifico el proveedor (orden de compra invalida en el "
            "texto de cabecera). Se uso la tasa por defecto 7%; si es AMBEV LUXEMBOURG o CERVECERIA NACIONAL DOMINICANA corresponde 10%.")
        print(f"  v3.11 creditos fiscales: {int(_cf_m.sum())} filas; sin proveedor identificado: {int(_cf_sin_nom.sum())}")

    df_informe_compras['Nota'] = df_informe_compras['Nota'].fillna('').astype(str).str.strip(' |')
    print(f"  v3.11 Informe_Compras: {int((df_informe_compras['Suma'] == 'S').sum())} filas con S, "
          f"{int((df_informe_compras['Suma'] == 'N').sum())} filas con N")

    print(f"Informe_Compras (final): {len(df_informe_compras)} records")

    # Pivot summary
    df_informe_pivot = df_informe_compras[df_informe_compras['Suma'] == 'S'].groupby('INDICADOR').agg(
        Sum_of_MONTO=('MONTO', 'sum'),
        Sum_of_ITBMS=('ITBMS', 'sum')
    ).reset_index().sort_values('INDICADOR')

    print("\nPivot by INDICADOR:")
    print(df_informe_pivot.to_string(index=False))

    update_status('RUNNING', 'Informe_Compras complete', 86)

    # =============================================================================
    # STEP 27C: Mezcladores Query (VBRK/VBRP/MARA → D7 in ITBMS_CN)
    # =============================================================================
    print("\nCalculating Mezcladores (VBRP/VBRK/MARA)...")
    mezcladores_valor_neto = 0
    df_mezcladores = pd.DataFrame()

    if mezcladores_valor_neto_override is not None:
        mezcladores_valor_neto = float(mezcladores_valor_neto_override)
        df_mezcladores = pd.DataFrame({'PRDHA': ['003036104720823224'], 'Valor_Neto': [mezcladores_valor_neto]})
        print(f"Mezcladores from params.json: Valor_Neto={mezcladores_valor_neto:,.2f}")
    elif len(vbrk) > 0 and len(vbrp) > 0 and len(mara) > 0:
        # Join VBRP → VBRK on VBELN
        vbrp_k = vbrp.merge(vbrk[['VBELN', 'BUKRS', 'FKDAT']], on='VBELN', how='inner')
        # Join → MARA on MATNR (only Mezcladores hierarchy)
        vbrp_km = vbrp_k.merge(mara[['MATNR', 'PRDHA']], on='MATNR', how='inner')

        if len(vbrp_km) > 0:
            df_mezcladores = vbrp_km.groupby('PRDHA').agg(
                Cantidad=('FKIMG', 'sum'),
                Valor_Neto=('NETWR', 'sum'),
                Costos_Internos=('WAVWR', 'sum')
            ).reset_index()
            mezcladores_valor_neto = df_mezcladores['Valor_Neto'].sum()
            print(f"Mezcladores result: {len(df_mezcladores)} rows, Valor_Neto={mezcladores_valor_neto:,.2f}")
        else:
            print("No Mezcladores data found after joins")
    else:
        print("VBRK/VBRP/MARA not available - Mezcladores = 0")

    # =============================================================================
    # STEP 28: Generate Excel File (with full ITBMS_CN template)
    # =============================================================================
    update_status('RUNNING', 'Generating Excel file...', 88)

    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    print("\nGenerating Excel file...")

    # Assign pandas DataFrames to match variable names
    pdf_f01 = df_f01
    pdf_cuentas_itbms = df_cuentas_itbms
    pdf_cuentas_itbms_2 = df_cuentas_itbms_2
    pdf_resumen = df_resumen
    pdf_informe_compras = df_informe_compras
    pdf_informe_pivot = df_informe_pivot

    wb = Workbook()

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    NUMBER_FORMAT = '#,##0.00_);(#,##0.00)'
    PERCENT_FORMAT = '0%'

    # Formatting styles (matching Databricks)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    orange_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    bold_font = Font(bold=True)
    red_font = Font(color="FF0000", bold=True)
    black_font = Font(color="000000")
    light_blue_fill = PatternFill(start_color="DAEEF3", end_color="DAEEF3", fill_type="solid")
    light_violet_fill = PatternFill(start_color="E4DFEC", end_color="E4DFEC", fill_type="solid")
    light_red_fill = PatternFill(start_color="F2DCDB", end_color="F2DCDB", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    dark_blue_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")

    black_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    def write_dataframe_to_sheet(ws, df, apply_style=True):
        """Write a DataFrame to a worksheet with headers."""
        for col_idx, col_name in enumerate(df.columns, 1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            if apply_style:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
                cell.border = thin_border
        for row_idx, row in enumerate(df.itertuples(index=False), 2):
            for col_idx, value in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center")
        for col_idx in range(1, len(df.columns) + 1):
            col_name = df.columns[col_idx - 1]
            max_length = len(str(col_name))
            # v3.5.1: str(val) por elemento - en pandas 2.x astype(str)
            # preserva los NaN como float y len() crashea. Este fix ya lo
            # habia aplicado Irving a mano y las entregas v3.2-v3.5 lo
            # pisaron sin querer; queda incorporado al canonico.
            for val in df.iloc[:, col_idx-1].head(100):
                lv = len(str(val))
                if lv > max_length:
                    max_length = lv
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
        ws.freeze_panes = "A2"
        if len(df) > 0:
            ws.auto_filter.ref = ws.dimensions

    def set_cell(ws, cell_ref, value, bold=False, fill=None, font_color=None, number_format=None):
        ws[cell_ref] = value
        if bold:
            ws[cell_ref].font = Font(bold=True, color=font_color) if font_color else Font(bold=True)
        elif font_color:
            ws[cell_ref].font = Font(color=font_color)
        if fill:
            ws[cell_ref].fill = fill
        if number_format:
            ws[cell_ref].number_format = number_format

    # ============================================================================
    # Sheet 1: ITBMS_CN (Main calculation form with formulas)
    # FULL TEMPLATE matching Databricks output exactly
    # ============================================================================
    ws_cn = wb.active
    ws_cn.title = "ITBMS_CN"

    # Apply white background to entire working area
    for row in range(1, 115):
        for col in range(1, 12):
            ws_cn.cell(row=row, column=col).fill = white_fill

    # Apply NUMBER_FORMAT to all numeric cells
    numeric_columns = [3, 4, 5, 6, 7, 9]
    for row in range(4, 110):
        for col in numeric_columns:
            ws_cn.cell(row=row, column=col).number_format = NUMBER_FORMAT

    # Apply PERCENT_FORMAT to specific cells
    percent_cells = ['E4', 'E13', 'E39', 'E40', 'F46', 'F51', 'F55', 'F64', 'F76', 'F77', 'E82']
    for cell_ref in percent_cells:
        ws_cn[cell_ref].number_format = PERCENT_FORMAT

    # Light blue frame
    for row in range(2, 92):
        ws_cn.cell(row=row, column=1).fill = light_blue_fill
    for row in range(2, 92):
        ws_cn.cell(row=row, column=8).fill = light_blue_fill
    for col in range(1, 9):
        ws_cn.cell(row=2, column=col).fill = light_blue_fill
    for col in range(1, 9):
        ws_cn.cell(row=91, column=col).fill = light_blue_fill
    for col in range(4, 9):
        ws_cn.cell(row=44, column=col).fill = light_blue_fill
    for col in range(1, 9):
        ws_cn.cell(row=80, column=col).fill = light_blue_fill
    ws_cn['G85'].fill = light_blue_fill
    for col in range(1, 9):
        ws_cn.cell(row=87, column=col).fill = light_blue_fill

    # Light violet for income detail cells
    violet_cells = [5, 6, 7, 8, 9, 10, 11, 12, 14, 17, 18, 19, 20] + list(range(23, 36))
    for row in violet_cells:
        ws_cn.cell(row=row, column=4).fill = light_violet_fill

    # ============================================================================
    # INGRESOS SECTION (Rows 2-43)
    # ============================================================================
    set_cell(ws_cn, 'B2', "INGRESOS", bold=True)
    set_cell(ws_cn, 'G2', f"{REPORT_YEAR}-{MONAT}-01", bold=True)

    # --- Row 4: Operaciones gravadas 7% ---
    set_cell(ws_cn, 'B4', "Operaciones gravadas del periodo", bold=True)
    set_cell(ws_cn, 'C4', 11, bold=True)
    ws_cn['D4'] = "=SUM(D5:D12)"
    ws_cn['D4'].font = Font(bold=True)
    ws_cn['D4'].fill = yellow_fill
    ws_cn['D4'].number_format = NUMBER_FORMAT
    set_cell(ws_cn, 'E4', 0.07)
    ws_cn['G4'] = "=+D4*E4"
    ws_cn['G4'].font = Font(bold=True)
    ws_cn['G4'].number_format = NUMBER_FORMAT

    # Row 5: Otros ingresos (S8211010T0 con C3 y C4, x -1)
    set_cell(ws_cn, 'B5', "Otros ingresos")
    ws_cn['D5'] = '=(SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C3",\'F.01\'!B:B,"S8211010T0")+SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C4",\'F.01\'!B:B,"S8211010T0"))*-1'

    # Row 6: INGRESO DE SERVICIO I.G
    set_cell(ws_cn, 'B6', "INGRESO DE SERVICIO I.G")
    ws_cn['D6'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C4",\'F.01\'!B:B,"S8213020V0")*-1'

    # Row 7: Mezcladores (from VBRP/VBRK/MARA query)
    set_cell(ws_cn, 'B7', "Mezcladores")
    ws_cn['D7'] = '=IF(ISERROR(Mezcladores!B2),0,Mezcladores!B2)'

    # Row 8: Ingreso por Subproductos grabados
    set_cell(ws_cn, 'B8', "Ingreso por Subproductos grabados")
    ws_cn['D8'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C4",\'F.01\'!B:B,"S5550000T0")*-1'

    # Row 9: Alquiler
    set_cell(ws_cn, 'B9', "Alquiler")
    ws_cn['D9'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C4",\'F.01\'!B:B,"S8213250V0")*-1'

    # Row 10: AJUSTE DE REDONDEO (plug vs debito contabilizado 7% - v3.3)
    set_cell(ws_cn, 'B10', "AJUSTE DE REDONDEO (plug vs S2563010TP C4)")
    ws_cn['D10'] = ('=(-SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S2563010TP",\'F.01\'!E:E,"C4")'
                    '-D39*0.07)/0.07-D5-D6-D7-D8-D9-D11-D12')
    ws_cn['D10'].number_format = NUMBER_FORMAT

    # Row 11: Costo de venta de activo fijo a tercero
    set_cell(ws_cn, 'B11', "Costo de venta de activo fijo a tercero")
    ws_cn['D11'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S8131050V0")*-1'

    # Row 12: Venta de Activos, terreno/acciones
    set_cell(ws_cn, 'B12', "Venta de Activos, terreno/ acciones")
    ws_cn['D12'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S8111010T0")*-1'

    # --- Row 13: Operaciones gravadas 10% ---
    set_cell(ws_cn, 'B13', "Operaciones gravadas del periodo", bold=True)
    set_cell(ws_cn, 'C13', 13, bold=True)
    ws_cn['D13'] = "=D14+D15"
    ws_cn['D13'].font = Font(bold=True)
    ws_cn['D13'].fill = yellow_fill
    ws_cn['D13'].number_format = NUMBER_FORMAT
    set_cell(ws_cn, 'E13', 0.10)
    ws_cn['G13'] = "=+(D13*E13)"
    ws_cn['G13'].font = Font(bold=True)
    ws_cn['G13'].number_format = NUMBER_FORMAT

    # Row 14: Ventas
    set_cell(ws_cn, 'B14', "Ventas")
    ws_cn['D14'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C5",\'F.01\'!B:B,"S411105AV0")*-1'

    # Row 15: diferencia por redondeo (plug vs debito contabilizado 10% - v3.3)
    set_cell(ws_cn, 'B15', "diferencia por redondeo (plug vs S2563010TP C5)")
    ws_cn['D15'] = ('=(-SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S2563010TP",\'F.01\'!E:E,"C5")'
                    '-D40*0.1)/0.1-D14')
    ws_cn['D15'].number_format = NUMBER_FORMAT

    # --- Row 16: Operaciones exentas ---
    set_cell(ws_cn, 'B16', "Operaciones exentas", bold=True)
    set_cell(ws_cn, 'C16', 17, bold=True)
    ws_cn['D16'] = "=SUM(D17:D20)"
    ws_cn['D16'].font = Font(bold=True)
    ws_cn['D16'].fill = yellow_fill
    ws_cn['D16'].number_format = NUMBER_FORMAT
    set_cell(ws_cn, 'G16', 0)
    ws_cn['I16'] = "=+D16"

    # Row 17: Gaseosa
    set_cell(ws_cn, 'B17', "Gaseosa")
    ws_cn['D17'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S411105CV0")*-1'

    # Row 18: Agua
    set_cell(ws_cn, 'B18', "Agua")
    ws_cn['D18'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S411105EV0")*-1'

    # Row 19: Malta
    set_cell(ws_cn, 'B19', "Malta")
    ws_cn['D19'] = '=SUMIF(\'F.01\'!B:B,"S411105FV0",\'F.01\'!F:F)*-1'

    # Row 20: mezcladores
    set_cell(ws_cn, 'B20', "mezcladores")
    ws_cn['D20'] = "=-D7"
    ws_cn['D20'].font = Font(color="FF0000")

    # --- Row 22: Operaciones no gravadas ---
    set_cell(ws_cn, 'B22', "Operaciones no gravadas", bold=True)
    set_cell(ws_cn, 'C22', 18, bold=True)
    ws_cn['D22'] = "=SUM(D23:D35)"
    ws_cn['D22'].font = Font(bold=True)
    ws_cn['D22'].fill = yellow_fill
    ws_cn['D22'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B23', "Intereses sobre depositos bancarios /FONDO CESANTIA")
    ws_cn['D23'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S9115100T0")*-1+SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S9115101T0")*-1'

    set_cell(ws_cn, 'B24', "Ingreso por Subproductos")
    ws_cn['D24'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C1",\'F.01\'!B:B,"S5550000T0")*-1'

    set_cell(ws_cn, 'B25', "Ingreso por Subproductos (pales)")
    ws_cn['D25'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S8211113G0")*-1'

    set_cell(ws_cn, 'B26', "Ingresos Diversos de Terceros")
    # S8211010T0 con C1, C2 y V0, multiplicado por -1
    ws_cn['D26'] = '=(SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C1",\'F.01\'!B:B,"S8211010T0")+SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C2",\'F.01\'!B:B,"S8211010T0")+SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"V0",\'F.01\'!B:B,"S8211010T0"))*-1'

    set_cell(ws_cn, 'B27', "Venta integroup exportacion")
    ws_cn['D27'] = '=SUMIF(\'F.01\'!B:B,"S4111052V0",\'F.01\'!F:F)*-1+SUMIF(\'F.01\'!B:B,"S413101AT0",\'F.01\'!F:F)*-1'

    set_cell(ws_cn, 'B28', "Gastos Diversos Intercompania")
    ws_cn['D28'] = '=SUMIF(\'F.01\'!B:B,"S8213050V0",\'F.01\'!F:F)*-1'

    set_cell(ws_cn, 'B29', "Venta de Activos, terreno/ acciones")
    ws_cn['D29'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C1",\'F.01\'!B:B,"S8111010T0")*-1+SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C2",\'F.01\'!B:B,"S8111010T0")*-1'

    set_cell(ws_cn, 'B30', "Diferencia de cambio")
    ws_cn['D30'] = '=SUMIF(\'F.01\'!B:B,"S8231100T0",\'F.01\'!F:F)*-1'

    set_cell(ws_cn, 'B31', "Perdida por Inefectividad realizada de")
    set_cell(ws_cn, 'D31', 0)  # Manual entry - Ingrid will fill this in
    ws_cn['B31'].fill = orange_fill

    set_cell(ws_cn, 'B32', "VR Perdida coberturas flujo caja FX Rea")
    ws_cn['D32'] = '=SUMIF(\'F.01\'!B:B,"S8220200T0",\'F.01\'!F:F)*-1'
    ws_cn['B32'].fill = orange_fill

    set_cell(ws_cn, 'B33', "VTA MATERIALES DIVERSOS INTERCOMPAÑIAS")
    ws_cn['D33'] = '=SUMIF(\'F.01\'!B:B,"S8213101V0",\'F.01\'!F:F)*-1'

    set_cell(ws_cn, 'B34', "ingresos por interes act. Y costo planes jubilacion")
    ws_cn['D34'] = '=SUMIF(\'F.01\'!B:B,"S9111183T0",\'F.01\'!F:F)*-1+SUMIF(\'F.01\'!B:B,"S9111180T0",\'F.01\'!F:F)*-1'

    set_cell(ws_cn, 'B35', "INGRESO DE SERVICIO I.G")
    ws_cn['D35'] = '=SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C1",\'F.01\'!B:B,"S8213020V0")*-1+SUMIFS(\'F.01\'!F:F,\'F.01\'!E:E,"C2",\'F.01\'!B:B,"S8213020V0")*-1'

    # --- Row 36: DEVOLUCION EN VENTA (v3.3: formulas por indicador + manual) ---
    set_cell(ws_cn, 'B36', "DEVOLUCION EN VENTA", bold=True)
    set_cell(ws_cn, 'C36', 402, bold=True)
    ws_cn['D36'] = "=+D37+D38+D39+D40+D41"
    ws_cn['D36'].fill = yellow_fill
    ws_cn['D36'].number_format = NUMBER_FORMAT

    _fam_desc_np = ["S4119*", "S431*", "S432*", "S437*", "S438*"]

    def _desc_np(indicador):
        return "(" + "+".join(
            'SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"{0}",\'F.01\'!E:E,"{1}")'.format(p, indicador)
            for p in _fam_desc_np) + ")"

    set_cell(ws_cn, 'B37', "Devolucion en compra Maquinaria (ENTRADA MANUAL)")
    set_cell(ws_cn, 'D37', 0)
    ws_cn['B37'].fill = orange_fill
    ws_cn['D37'].fill = orange_fill
    ws_cn['G37'] = "=D37*0.07"
    ws_cn['G37'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B38', "Devolucion en venta exenta (ENTRADA MANUAL - fuente por confirmar con finanzas)")
    set_cell(ws_cn, 'D38', 0)
    ws_cn['B38'].fill = orange_fill
    ws_cn['D38'].fill = orange_fill

    set_cell(ws_cn, 'B39', "Devolucion gravada 7% (familia desc. C4)")
    ws_cn['D39'] = "=-" + _desc_np('C4')
    ws_cn['D39'].number_format = NUMBER_FORMAT
    set_cell(ws_cn, 'E39', 0.07)
    ws_cn['G39'] = "=D39*E39"
    ws_cn['G39'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B40', "Devolucion gravada 10% (familia desc. C5)")
    ws_cn['D40'] = "=-" + _desc_np('C5')
    ws_cn['D40'].number_format = NUMBER_FORMAT
    set_cell(ws_cn, 'E40', 0.10)
    ws_cn['G40'] = "=D40*E40"
    ws_cn['G40'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B41', "Devolucion exenta (familia desc. C1 + sin indicador)")
    ws_cn['D41'] = "=-(" + _desc_np('C1') + "+" + _desc_np('') + ")"
    ws_cn['D41'].number_format = NUMBER_FORMAT

    # --- Row 42: auto-checks de debito vs contabilizado (v3.3, layout NP00) ---
    set_cell(ws_cn, 'B42', "CHECK debito vs S2563010TP  ->  DIF 10% (G) / DIF 7% (H):")
    ws_cn['G42'] = ('=G13+G40+SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S2563010TP",\'F.01\'!E:E,"C5")')
    ws_cn['H42'] = ('=G4+G39+SUMIFS(\'F.01\'!F:F,\'F.01\'!B:B,"S2563010TP",\'F.01\'!E:E,"C4")')
    ws_cn['G42'].number_format = NUMBER_FORMAT
    ws_cn['H42'].number_format = NUMBER_FORMAT
    ws_cn['G42'].fill = yellow_fill
    ws_cn['H42'].fill = yellow_fill

    # --- Row 43: Total de debito fiscal ---
    ws_cn['A43'] = "=+A22+A16+A13+A4"
    ws_cn['A43'].font = Font(bold=True)
    set_cell(ws_cn, 'B43', "Total de debito fiscal", bold=True)
    ws_cn['D43'] = "=+D4+D13+D16+D22+D36"
    ws_cn['D43'].font = Font(bold=True)
    ws_cn['D43'].number_format = NUMBER_FORMAT
    ws_cn['G43'] = "=SUM(G4:G41)"
    ws_cn['G43'].font = Font(bold=True)
    ws_cn['G43'].number_format = NUMBER_FORMAT

    # ============================================================================
    # DC00 (DCSA) INGRESOS OVERRIDE - replica el proceso oficial de finanzas
    # ============================================================================
    # DC00 tiene un plan de cuentas de ventas distinto a NP00 (S411501*/S411102*/
    # S4119*/S431*/S432*/S437*/S438*). El proceso oficial clasifica por
    # Indicador_Impuestos del F.01: C5=10%, C4=7%, C1=exento, vacio=segun cuenta.
    # Este bloque SOBREESCRIBE las filas 2-43 escritas por el template NP00.
    # Validado contra ITBMS_DC00_JULIO_2026 oficial: 28/31 lineas al centavo,
    # debito fiscal total EXACTO vs S2563010TP por indicador.
    if BUKRS == "DC00":
        print("BUKRS=DC00: aplicando template INGRESOS DCSA (clasificacion por indicador F.01)...")

        # --- Limpiar filas 2-43 del template NP00 (valores, formatos, fills) ---
        _default_fill = PatternFill()
        _default_font = Font()
        _default_border = Border()
        for _row in ws_cn.iter_rows(min_row=2, max_row=43, min_col=1, max_col=10):
            for _c in _row:
                _c.value = None
                _c.fill = _default_fill
                _c.font = _default_font
                _c.border = _default_border
                _c.number_format = 'General'

        # --- Helpers de formulas sobre F.01 ---
        # _sif(cuenta)            -> SUMIF por cuenta (todos los indicadores)
        # _sif(cuenta, 'C5')      -> SUMIFS por cuenta + indicador
        # _sif(cuenta, '')        -> SUMIFS por cuenta + indicador VACIO (sin indicador)
        def _sif(cuenta, indicador=None):
            if indicador is None:
                return "SUMIF('F.01'!B:B,\"{0}\",'F.01'!F:F)".format(cuenta)
            return ("SUMIFS('F.01'!F:F,'F.01'!B:B,\"{0}\",'F.01'!E:E,\"{1}\")"
                    .format(cuenta, indicador))

        # Familia de devoluciones/descuentos de venta (wildcards Excel)
        _FAM_DESC = ["S4119*", "S431*", "S432*", "S437*", "S438*"]

        def _desc(indicador):
            return "(" + "+".join(_sif(p, indicador) for p in _FAM_DESC) + ")"

        # v3.8 - REGLA UNIVERSAL de ingresos por indicador.
        # Universo = cuentas de venta S411* (sin devoluciones S4119*, que van
        # en descuentos) + otros ingresos S82*. No depende de nombres de cuenta.
        def _univ(indicador):
            return ("(" + _sif('S411*', indicador) + "-" + _sif('S4119*', indicador)
                    + "+" + _sif('S82*', indicador) + ")")

        # Ventas exentas del universo S411* (C1 + sin indicador), sin devoluciones
        def _univ_exento():
            return ("(" + _sif('S411*', 'C1') + "+" + _sif('S411*', '')
                    + "-" + _sif('S4119*', 'C1') + "-" + _sif('S4119*', '') + ")")

        # Parte exenta (C1 + sin indicador) de una cuenta
        def _ex(cuenta):
            return "(" + _sif(cuenta, 'C1') + "+" + _sif(cuenta, '') + ")"

        # Saldo de una cuenta sin su parte gravada (C4/C5)
        def _no_grav(cuenta):
            return ("(" + _sif(cuenta) + "-" + _sif(cuenta, 'C4')
                    + "-" + _sif(cuenta, 'C5') + ")")

        # Cuentas no listadas presentes este mes (solo para el texto de la fila)
        def _no_listadas(indicadores, listadas):
            try:
                _f = pdf_f01.copy()
                _f['Cuenta'] = _f['Cuenta'].astype(str)
                _f['_ind'] = _f['Indicador_Impuestos'].fillna('').astype(str).str.strip()
                _m = (((_f['Cuenta'].str.startswith('S411') & ~_f['Cuenta'].str.startswith('S4119'))
                       | (_f['Cuenta'].str.startswith('S82') & ('' not in indicadores)))
                      & _f['_ind'].isin(indicadores) & ~_f['Cuenta'].isin(listadas)
                      & (_f['Saldo'].abs() > 0.004))
                _c = sorted(_f.loc[_m, 'Cuenta'].unique())
                return (": " + ", ".join(_c)) if _c else " (ninguna este mes)"
            except Exception as _e:
                print(f"  aviso: no se pudo listar cuentas no listadas: {_e}")
                return ""

        # --- Encabezado ---
        set_cell(ws_cn, 'B2', "INGRESOS", bold=True)
        set_cell(ws_cn, 'C2', "DC00 - DCSA (clasificacion por indicador F.01)")
        set_cell(ws_cn, 'G2', f"{REPORT_YEAR}-{MONAT}-01", bold=True)

        # ------------------------------------------------------------------
        # Casilla 11: Operaciones gravadas 7% (filas 4-10)
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B4', "Operaciones gravadas del periodo", bold=True)
        set_cell(ws_cn, 'C4', 11, bold=True)
        ws_cn['D4'] = "=SUM(D5:D11)"
        ws_cn['D4'].font = Font(bold=True)
        ws_cn['D4'].fill = yellow_fill
        ws_cn['D4'].number_format = NUMBER_FORMAT
        set_cell(ws_cn, 'E4', 0.07)
        ws_cn['G4'] = "=+D4*E4"
        ws_cn['G4'].font = Font(bold=True)
        ws_cn['G4'].number_format = NUMBER_FORMAT

        set_cell(ws_cn, 'B5', "Mezcladores (gaseosa 7% - S411501CT0 C4)")
        ws_cn['D5'] = "=-" + _sif('S411501CT0', 'C4')

        set_cell(ws_cn, 'B6', "Venta market place 7% (S411102JT0 C4)")
        ws_cn['D6'] = "=-" + _sif('S411102JT0', 'C4')

        set_cell(ws_cn, 'B7', "Ingreso venta gaseosa C4 - porte credito (S411514AT0 C4)")
        ws_cn['D7'] = "=-" + _sif('S411514AT0', 'C4')

        set_cell(ws_cn, 'B8', "Ingreso venta cerveza 7% (S411501ATI C4)")
        ws_cn['D8'] = "=-" + _sif('S411501ATI', 'C4')

        set_cell(ws_cn, 'B9', "REGALIA AL 7% (gross-up gastos ITBMS C4 / 0.07)")
        ws_cn['D9'] = "=(" + _sif('S6241200TP', 'C4') + "+" + _sif('S7537400TP', 'C4') + ")/0.07"

        set_cell(ws_cn, 'B10', "DIFERENCIA DE REDONDEO POR MILESIMAS (plug vs S2563010TP C4)")
        ws_cn['D10'] = "=(-" + _sif('S2563010TP', 'C4') + "-D36*0.07)/0.07-SUM(D5:D9)-D11"

        # v3.8 - Fila 11: toda cuenta de ingreso con C4 que no esta en las filas 5-8
        _LISTADAS_7 = ['S411501CT0', 'S411102JT0', 'S411514AT0', 'S411501ATI']
        set_cell(ws_cn, 'B11', "Otros ingresos 7% no listados (S411*/S82* con C4)"
                 + _no_listadas(['C4'], _LISTADAS_7))
        ws_cn['D11'] = "=-" + _univ('C4') + "-SUM(D5:D8)"

        for _r in range(5, 12):
            ws_cn[f'D{_r}'].number_format = NUMBER_FORMAT

        # ------------------------------------------------------------------
        # Casilla 13: Operaciones gravadas 10% (filas 12-15)
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B12', "Operaciones gravadas del periodo", bold=True)
        set_cell(ws_cn, 'C12', 13, bold=True)
        ws_cn['D12'] = "=SUM(D13:D15)"
        ws_cn['D12'].font = Font(bold=True)
        ws_cn['D12'].fill = yellow_fill
        ws_cn['D12'].number_format = NUMBER_FORMAT
        set_cell(ws_cn, 'E12', 0.10)
        ws_cn['G12'] = "=+D12*E12"
        ws_cn['G12'].font = Font(bold=True)
        ws_cn['G12'].number_format = NUMBER_FORMAT

        # v3.8 - regla universal: toda cuenta S411* (sin S4119*) / S82* con C5
        _LISTADAS_10 = ['S411501AT0', 'S411501ATI', 'S411102HT0', 'S411514AT0']
        set_cell(ws_cn, 'B13', "VENTAS GRAVADAS 10% (toda cuenta S411*/S82* con C5). Nuevas"
                 + _no_listadas(['C5'], _LISTADAS_10))
        ws_cn['D13'] = "=-" + _univ('C5')

        set_cell(ws_cn, 'B14', "REGALIA AL 10% (gross-up gastos ITBMS C5 / 0.10)")
        ws_cn['D14'] = "=(" + _sif('S6241200TP', 'C5') + "+" + _sif('S7537400TP', 'C5') + ")/0.1"

        set_cell(ws_cn, 'B15', "DIFERENCIA DE REDONDEO POR MILESIMAS (plug vs S2563010TP C5)")
        ws_cn['D15'] = "=(-" + _sif('S2563010TP', 'C5') + "-D35*0.1)/0.1-D13-D14"

        for _r in range(13, 16):
            ws_cn[f'D{_r}'].number_format = NUMBER_FORMAT

        # ------------------------------------------------------------------
        # Casilla 15: Ventas Cigarrillos (fila 16)
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B16', "Ventas Cigarrillos", bold=True)
        set_cell(ws_cn, 'C16', 15, bold=True)
        set_cell(ws_cn, 'D16', 0)
        ws_cn['D16'].fill = yellow_fill
        ws_cn['D16'].number_format = NUMBER_FORMAT
        set_cell(ws_cn, 'E16', 0.15)
        ws_cn['G16'] = "=+D16*E16"
        ws_cn['G16'].number_format = NUMBER_FORMAT

        # ------------------------------------------------------------------
        # Casilla 17: Operaciones exentas (filas 17-25)
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B17', "Operaciones exentas", bold=True)
        set_cell(ws_cn, 'C17', 17, bold=True)
        ws_cn['D17'] = "=SUM(D18:D26)"
        ws_cn['D17'].font = Font(bold=True)
        ws_cn['D17'].fill = yellow_fill
        ws_cn['D17'].number_format = NUMBER_FORMAT
        set_cell(ws_cn, 'G17', 0)

        set_cell(ws_cn, 'B18', "Gaseosa (S411501CT0 total + S411102ZT0)")
        ws_cn['D18'] = "=-(" + _sif('S411501CT0') + "+" + _sif('S411102ZT0') + ")"

        set_cell(ws_cn, 'B19', "Malta (S411501FT0)")
        ws_cn['D19'] = "=-" + _sif('S411501FT0')

        set_cell(ws_cn, 'B20', "Agua (S411102ET0 + ingreso diferido S4311100T0)")
        ws_cn['D20'] = "=-(" + _sif('S411102ET0') + "+" + _sif('S4311100T0') + ")"

        set_cell(ws_cn, 'B21', "Mezcladores REV. (reversa 7% de gaseosa)")
        ws_cn['D21'] = "=-D5"
        ws_cn['D21'].font = Font(color="FF0000")

        # v3.8 - exento = indicador C1 + sin indicador
        set_cell(ws_cn, 'B22', "Venta market place exenta (S411102JT0 C1 + sin indicador)")
        ws_cn['D22'] = "=-" + _ex('S411102JT0')

        set_cell(ws_cn, 'B23', "VENTA CERVEZA EXENTAS (S411501AT0+ATI C1 + sin indicador)")
        ws_cn['D23'] = "=-(" + _ex('S411501AT0') + "+" + _ex('S411501ATI') + ")"

        set_cell(ws_cn, 'B24', "Credit as a product Nabs (S411101QT0 + S411514AT0 C1)")
        ws_cn['D24'] = "=-(" + _sif('S411101QT0') + "+" + _sif('S411514AT0', 'C1') + ")"

        set_cell(ws_cn, 'B25', "Recuperacion de gastos Above the Line (S6171010T0)")
        ws_cn['D25'] = "=-" + _sif('S6171010T0')

        # v3.8 - Fila 26: toda venta exenta S411* que no esta en las filas 18-24
        _LISTADAS_EX = ['S411501CT0', 'S411102ZT0', 'S411501FT0', 'S411102ET0', 'S411102JT0',
                        'S411501AT0', 'S411501ATI', 'S411101QT0', 'S411514AT0']
        set_cell(ws_cn, 'B26', "Otras ventas exentas no listadas (S411* C1 / sin indicador)"
                 + _no_listadas(['C1', ''], _LISTADAS_EX))
        ws_cn['D26'] = ("=-" + _univ_exento() + "+("
                        + "+".join(_ex(_c) for _c in _LISTADAS_EX) + ")")

        for _r in range(18, 27):
            ws_cn[f'D{_r}'].number_format = NUMBER_FORMAT

        # ------------------------------------------------------------------
        # Casilla 18: Operaciones no gravadas (filas 27-32)
        # NOTA: residuo conocido ~$23 vs oficial (ajuste manual de finanzas en
        # "otros" sin cuenta en F.01). Genera CERO debito - casilla informativa.
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B27', "Operaciones no gravadas", bold=True)
        set_cell(ws_cn, 'C27', 18, bold=True)
        ws_cn['D27'] = "=SUM(D28:D32)"
        ws_cn['D27'].font = Font(bold=True)
        ws_cn['D27'].fill = yellow_fill
        ws_cn['D27'].number_format = NUMBER_FORMAT

        set_cell(ws_cn, 'B28', "Intereses sobre depositos bancarios (S9115101T0)")
        ws_cn['D28'] = "=-" + _sif('S9115101T0')

        # v3.8 - las cuentas S82* excluyen su parte C4/C5 (declarada como gravada)
        set_cell(ws_cn, 'B29', "Ingresos Diversos de Terceros (S8211010T0 sin C4/C5)")
        ws_cn['D29'] = "=-" + _no_grav('S8211010T0')

        set_cell(ws_cn, 'B30', "Otros ingresos no gravados - Compensacion (S8211650T0 sin C4/C5)")
        ws_cn['D30'] = "=-" + _no_grav('S8211650T0')

        set_cell(ws_cn, 'B31', "VTA MATERIALES DIVERSOS INTERCOMPANIAS (S8213101V0 sin C4/C5)")
        ws_cn['D31'] = "=-" + _no_grav('S8213101V0')

        set_cell(ws_cn, 'B32', "Diferencia de cambio (S8231100T0 sin C4/C5)")
        ws_cn['D32'] = "=-" + _no_grav('S8231100T0')

        for _r in range(28, 33):
            ws_cn[f'D{_r}'].number_format = NUMBER_FORMAT

        # ------------------------------------------------------------------
        # Casilla 402: Descuentos / Devoluciones en venta (filas 34-38)
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B34', "Descuentos / Devoluciones en venta", bold=True)
        set_cell(ws_cn, 'C34', 402, bold=True)
        ws_cn['D34'] = "=SUM(D35:D38)"
        ws_cn['D34'].font = Font(bold=True)
        ws_cn['D34'].fill = yellow_fill
        ws_cn['D34'].number_format = NUMBER_FORMAT
        ws_cn['G34'] = "=SUM(G35:G38)"
        ws_cn['G34'].font = Font(bold=True)
        ws_cn['G34'].number_format = NUMBER_FORMAT

        set_cell(ws_cn, 'B35', "Devolucion y descuento ventas 10% (familia desc. C5)")
        ws_cn['D35'] = "=-" + _desc('C5')
        set_cell(ws_cn, 'E35', 0.10)
        ws_cn['G35'] = "=+D35*E35"

        set_cell(ws_cn, 'B36', "Devolucion y descuento ventas 7% (familia desc. C4)")
        ws_cn['D36'] = "=-" + _desc('C4')
        set_cell(ws_cn, 'E36', 0.07)
        ws_cn['G36'] = "=+D36*E36"

        set_cell(ws_cn, 'B37', "Devolucion y descuento ventas exentas (C1 + sin indicador)")
        ws_cn['D37'] = "=-(" + _desc('C1') + "+" + _desc('') + ")+" + _sif('S4311100T0', '')
        set_cell(ws_cn, 'G37', 0)

        set_cell(ws_cn, 'B38', "Devol Vtas de Beb. Cigarrillos 15% (ENTRADA MANUAL)")
        set_cell(ws_cn, 'D38', 0)
        ws_cn['B38'].fill = orange_fill
        ws_cn['D38'].fill = orange_fill
        set_cell(ws_cn, 'E38', 0.15)
        set_cell(ws_cn, 'G38', 0)

        for _r in range(35, 39):
            ws_cn[f'D{_r}'].number_format = NUMBER_FORMAT
            ws_cn[f'G{_r}'].number_format = NUMBER_FORMAT

        # ------------------------------------------------------------------
        # Auto-validacion (filas 40-41): debito calculado vs contabilizado
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B40', "CHECK debito 10%: (G12+G35) vs -S2563010TP C5  ->  DIF:")
        ws_cn['G40'] = "=+G12+G35"
        ws_cn['H40'] = "=-" + _sif('S2563010TP', 'C5')
        ws_cn['I40'] = "=+G40-H40"
        set_cell(ws_cn, 'B41', "CHECK debito 7%: (G4+G36) vs -S2563010TP C4  ->  DIF:")
        ws_cn['G41'] = "=+G4+G36"
        ws_cn['H41'] = "=-" + _sif('S2563010TP', 'C4')
        ws_cn['I41'] = "=+G41-H41"
        for _r in (40, 41):
            for _col in ('G', 'H', 'I'):
                ws_cn[f'{_col}{_r}'].number_format = NUMBER_FORMAT
            ws_cn[f'I{_r}'].fill = yellow_fill

        # ------------------------------------------------------------------
        # Fila 43: Total de debito fiscal
        # ------------------------------------------------------------------
        set_cell(ws_cn, 'B43', "Total de debito fiscal", bold=True)
        ws_cn['D43'] = "=+D4+D12+D16+D17+D27+D34"
        ws_cn['D43'].font = Font(bold=True)
        ws_cn['D43'].number_format = NUMBER_FORMAT
        ws_cn['G43'] = "=+G4+G12+G16+G34"
        ws_cn['G43'].font = Font(bold=True)
        ws_cn['G43'].number_format = NUMBER_FORMAT

        print("Template INGRESOS DC00 (DCSA) aplicado: filas 2-43 reescritas.")

    # ============================================================================
    # COMPRAS SECTION (Rows 45-79)
    # ============================================================================
    set_cell(ws_cn, 'C45', "Locales", bold=True)
    set_cell(ws_cn, 'D45', "Importaciones", bold=True)

    # --- Row 46: Compras directamente gravadas (22) ---
    set_cell(ws_cn, 'A46', 22, bold=True)
    set_cell(ws_cn, 'B46', "Compras directamente gravadas")
    ws_cn['C46'] = "=SUM(C47:C50)"
    ws_cn['C46'].font = Font(bold=True)
    ws_cn['C46'].fill = yellow_fill
    ws_cn['C46'].number_format = NUMBER_FORMAT
    ws_cn['D46'] = "=SUM(D47:D50)"
    ws_cn['D46'].font = Font(bold=True)
    ws_cn['D46'].fill = yellow_fill
    ws_cn['D46'].number_format = NUMBER_FORMAT
    ws_cn['E46'] = "=+C46+D46"
    set_cell(ws_cn, 'F46', 0.07)
    ws_cn['G46'] = "=+E46*F46"
    ws_cn['G46'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B48', "locales")
    ws_cn['C48'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"I2",Informe_Compras!N:N,"S")'
    ws_cn['C48'].fill = light_red_fill
    ws_cn['D48'].fill = light_red_fill
    # v3.3: importaciones = gross-up de Creditos Fiscales de aduana por tasa
    # (despeje: base7 = (0.10*base_total - ITBMS_total)/0.03 ; base10 = resto)
    _cf_base_c = 'SUMIFS(Informe_Compras!J:J,Informe_Compras!M:M,"Creditos_Fiscales*",Informe_Compras!N:N,"S")'
    _cf_itbms_c = 'SUMIFS(Informe_Compras!K:K,Informe_Compras!M:M,"Creditos_Fiscales*",Informe_Compras!N:N,"S")'
    ws_cn['D48'] = "=(0.1*" + _cf_base_c + "-" + _cf_itbms_c + ")/0.03"
    ws_cn['D48'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B49', "otras")
    ws_cn['C49'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"IB",Informe_Compras!N:N,"S")'

    # v3.3: plug de redondeo para que el credito total (G79) cuadre EXACTO
    # contra las cuentas contabilizadas S2561010TP + S2562010TP + S2556401TP
    _ancla_cred_c = ('(SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2561010TP",Resumen_Cuentas_ITBMS!B:B)'
                     '+SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2562010TP",Resumen_Cuentas_ITBMS!B:B)'
                     '+SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2556401TP",Resumen_Cuentas_ITBMS!B:B))')
    set_cell(ws_cn, 'B50', "otras -ajuste al itbms-alquiler (plug vs credito contabilizado)")
    ws_cn['C50'] = "=(" + _ancla_cred_c + "-G51-G55-G64)/0.07-(C48+C49+D48)"
    ws_cn['C50'].number_format = NUMBER_FORMAT

    # --- Row 51: Compra cerveza 10% (23) ---
    set_cell(ws_cn, 'A51', 23, bold=True)
    set_cell(ws_cn, 'B51', "Compra cerveza 10%")
    ws_cn['C51'] = "=C52"
    ws_cn['C51'].fill = yellow_fill
    ws_cn['D51'].fill = yellow_fill
    # v3.3: importaciones al 10% = resto de los Creditos Fiscales de aduana
    ws_cn['D51'] = "=" + _cf_base_c + "-D48"
    ws_cn['D51'].number_format = NUMBER_FORMAT
    ws_cn['E51'] = "=+D51+C51"
    set_cell(ws_cn, 'F51', 0.10)
    ws_cn['G51'] = "=+F51*E51"
    ws_cn['G51'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'C52', 0)

    # --- Row 55: Compras gravadas mixtas (26) ---
    set_cell(ws_cn, 'A55', 26, bold=True)
    set_cell(ws_cn, 'B55', "Compras gravadas mixtas")
    ws_cn['C55'] = "=SUM(C56:C61)"
    ws_cn['C55'].font = Font(bold=True)
    ws_cn['C55'].fill = yellow_fill
    ws_cn['C55'].number_format = NUMBER_FORMAT
    ws_cn['D55'] = "=SUM(D56:D61)"
    ws_cn['E55'] = "=+C55+D55"
    set_cell(ws_cn, 'F55', 0.07)
    ws_cn['G55'] = "=+E55*F55"
    ws_cn['G55'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B57', "locales")
    ws_cn['C57'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"I3",Informe_Compras!N:N,"S")'
    ws_cn['C57'].fill = light_red_fill

    set_cell(ws_cn, 'B58', "otras")
    ws_cn['C58'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"IC",Informe_Compras!N:N,"S")+SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"ID",Informe_Compras!N:N,"S")'
    ws_cn['C58'].fill = light_red_fill

    set_cell(ws_cn, 'B59', "Honorarios auditores")
    set_cell(ws_cn, 'B60', "otra corrida")
    set_cell(ws_cn, 'B61', "correccion de alquiler")

    # --- Row 64: Compras gravadas exentas (34) ---
    set_cell(ws_cn, 'A64', 34, bold=True)
    set_cell(ws_cn, 'B64', "Compras gravadas exentas")
    ws_cn['C64'] = "=SUM(C65:C68)"
    ws_cn['C64'].font = Font(bold=True)
    ws_cn['C64'].fill = yellow_fill
    ws_cn['C64'].number_format = NUMBER_FORMAT
    ws_cn['D64'] = "=SUM(D65:D68)"
    ws_cn['E64'] = "=+C64+D64"
    set_cell(ws_cn, 'F64', 0.07)
    ws_cn['G64'] = "=+E64*F64"
    ws_cn['G64'].number_format = NUMBER_FORMAT

    set_cell(ws_cn, 'B66', "locales")
    ws_cn['C66'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"I4",Informe_Compras!N:N,"S")'
    ws_cn['C66'].fill = light_red_fill

    set_cell(ws_cn, 'B67', "otras")

    set_cell(ws_cn, 'B68', "locales empaque agua-malta")
    ws_cn['C68'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"J6",Informe_Compras!N:N,"S")'

    # --- Row 70: Compra e importaciones exentas ---
    set_cell(ws_cn, 'B70', "Compra e importaciones exentas")

    # --- Row 72: locales (39) ---
    set_cell(ws_cn, 'A72', 39, bold=True)
    set_cell(ws_cn, 'B72', "locales")
    ws_cn['C72'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"I0",Informe_Compras!N:N,"S")+SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"I1",Informe_Compras!N:N,"S")+SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"IA",Informe_Compras!N:N,"S")-D72'
    ws_cn['C72'].fill = yellow_fill
    ws_cn['C72'].font = Font(bold=True)
    ws_cn['D72'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!A:A,"E",Informe_Compras!M:M,"<>Creditos_Fiscales*",Informe_Compras!N:N,"S")'
    ws_cn['D72'].fill = yellow_fill
    ws_cn['D72'].font = Font(bold=True)

    set_cell(ws_cn, 'B73', "otras")

    # --- Row 75: Devoluciones en compras (20) ---
    set_cell(ws_cn, 'A75', 20, bold=True)
    set_cell(ws_cn, 'B75', "Devoluciones en compras", bold=True)
    ws_cn['C75'].fill = yellow_fill
    ws_cn['D75'].fill = yellow_fill
    ws_cn['E75'] = "=+D75"

    set_cell(ws_cn, 'B76', "Devolucion gravada 7%")
    set_cell(ws_cn, 'F76', 0.07, bold=True)

    set_cell(ws_cn, 'B77', "Devolucion gravada 10%")
    set_cell(ws_cn, 'F77', 0.10)

    set_cell(ws_cn, 'B78', "Devolucion exenta")

    # --- Row 79: Total de itbms cargado ---
    set_cell(ws_cn, 'B79', "Total de itbms cargado", bold=True)
    ws_cn['G79'] = "=SUM(G46:G78)"
    ws_cn['G79'].font = Font(bold=True)
    ws_cn['G79'].number_format = NUMBER_FORMAT

    # v3.3: auto-check de credito vs contabilizado (ambas sociedades)
    set_cell(ws_cn, 'B80', "CHECK credito: G79 vs S2561010TP+S2562010TP+S2556401TP  ->  DIF:")
    ws_cn['H80'] = "=" + _ancla_cred_c
    ws_cn['I80'] = "=+G79-H80"
    ws_cn['H80'].number_format = NUMBER_FORMAT
    ws_cn['I80'].number_format = NUMBER_FORMAT
    ws_cn['I80'].fill = yellow_fill

    # ============================================================================
    # CALCULATIONS SECTION (Rows 82-90)
    # ============================================================================
    set_cell(ws_cn, 'B82', "% de credito por operaciones mixtas")
    ws_cn['C82'] = "=+D4+D13+D16+D22"
    ws_cn['D82'] = "=+D16+D22"
    ws_cn['E82'] = "=+D82/C82"
    ws_cn['E82'].number_format = '0.00%'
    ws_cn['G82'] = "=+E82*G55"
    ws_cn['G82'].number_format = NUMBER_FORMAT

    # DC00: remapear % credito mixto a las celdas del layout DCSA
    # (validado vs oficial fila 87: 24,359,565.81 / 5,351,190.36 = 21.97%)
    if BUKRS == "DC00":
        ws_cn['C82'] = "=+D4+D12+D17+D27"
        ws_cn['D82'] = "=+D17+D27"

        # ====================================================================
        # DC00 COMPRAS OVERRIDE - casillas 22 y 23 (validado vs oficial Julio)
        # ====================================================================
        # El template NP00 deja casilla 23 (compra cerveza 10%) en 0 y omite
        # el ITBMS POS/MPOS y las importaciones. Para DC00 (comercializadora):
        #  - C52 = compras cerveza locales = INDICADOR I5 del Informe_Compras
        #  - D51/D48 = importaciones = gross-up de Creditos Fiscales aduana
        #    por tasa, despejado de: base_total y ITBMS_total (2 ecuaciones):
        #    base7 = (0.10*base_total - ITBMS_total)/0.03 ; base10 = resto
        #  - C50 = ITBMS POS/MPOS: lineas positivas de S2562010TP con texto
        #    "ITBMS*" (MPOS/BOLSA/recibos/LP) excluyendo intercompany, /0.07
        #    (reconstruye la fila manual "BANESCO ITBMS POST" de finanzas)
        #  - C47 = ajuste por redondeo (plug) para que el credito total (G79)
        #    cuadre EXACTO contra las cuentas contabilizadas:
        #    S2561010TP + S2562010TP + S2556401TP (via Resumen_Cuentas_ITBMS)
        _cf_base = 'SUMIFS(Informe_Compras!J:J,Informe_Compras!M:M,"Creditos_Fiscales*",Informe_Compras!N:N,"S")'
        _cf_itbms = 'SUMIFS(Informe_Compras!K:K,Informe_Compras!M:M,"Creditos_Fiscales*",Informe_Compras!N:N,"S")'
        _ancla_cred = ('(SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2561010TP",Resumen_Cuentas_ITBMS!B:B)'
                       '+SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2562010TP",Resumen_Cuentas_ITBMS!B:B)'
                       '+SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2556401TP",Resumen_Cuentas_ITBMS!B:B))')
        _ctas_cred = _ancla_cred   # saldo de las cuentas de ITBMS credito (solo para el check de la fila 80)
        # v3.10: el credito sale del Informe_Compras (como el oficial) + asientos manuales con S
        _ancla_cred = '(SUMIFS(Informe_Compras!K:K,Informe_Compras!N:N,"S"))'
        _mpos = ('(SUMIFS(Cuentas_ITBMS!AR:AR,Cuentas_ITBMS!L:L,"S2562010TP",'
                 'Cuentas_ITBMS!I:I,"ITBMS*",Cuentas_ITBMS!AR:AR,">0")'
                 '-SUMIFS(Cuentas_ITBMS!AR:AR,Cuentas_ITBMS!L:L,"S2562010TP",'
                 'Cuentas_ITBMS!I:I,"ITBMS*INTERCOMPANY*",Cuentas_ITBMS!AR:AR,">0"))')

        # Casilla 22 (fila 46-50)
        set_cell(ws_cn, 'B47', "ajuste por redondeo (ITBMS del informe vs base x tasa)")
        ws_cn['C47'] = ("=(" + _ancla_cred + "-G51-G55-G64)/0.07"
                        "-(C48+C49+C50+D48)")
        ws_cn['C47'].number_format = NUMBER_FORMAT
        # v3.5: MPOS movido a casilla 26 (mixtas) via fila I3 del informe -
        # criterio oficial confirmado en Ago-2026 (formulario + INFORME 43).
        # C57 (SUMIF I3) lo captura automaticamente; C50 queda en 0.
        # v3.9: fila 50 = asientos manuales sin indicador marcados con S
        # (antes quedaban dentro del ajuste por redondeo de la fila 47)
        # v3.11: los asientos manuales con S son filas I2 del informe (entran en la fila 48)
        set_cell(ws_cn, 'B50', "(ITBMS POS/MPOS y asientos manuales con S: en compras locales I2, fila 48)")
        set_cell(ws_cn, 'C50', 0)
        set_cell(ws_cn, 'B48', "locales (I2)")
        set_cell(ws_cn, 'B49', "otras (IB)")
        ws_cn['D48'] = "=(0.1*" + _cf_base + "-" + _cf_itbms + ")/0.03"
        ws_cn['D48'].number_format = NUMBER_FORMAT

        # Casilla 23 (fila 51-52)
        set_cell(ws_cn, 'B52', "Compras directas cerveza locales (I5)")
        ws_cn['C52'] = '=SUMIFS(Informe_Compras!J:J,Informe_Compras!H:H,"I5",Informe_Compras!N:N,"S")'
        ws_cn['C52'].number_format = NUMBER_FORMAT
        ws_cn['D51'] = "=" + _cf_base + "-D48"
        ws_cn['D51'].number_format = NUMBER_FORMAT

        # Auto-check credito: G79 vs cuentas contabilizadas (debe dar 0)
        # v3.10: H80 = saldo de las cuentas; I80 = diferencia NO explicada por asientos manuales con N
        set_cell(ws_cn, 'B80', "CHECK: cuentas ITBMS credito (H80) - credito del formulario (G79) - filas del informe con N  ->  DIF no explicada:")
        ws_cn['H80'] = "=" + _ctas_cred
        ws_cn['I80'] = '=+H80-G79-SUMIFS(Informe_Compras!K:K,Informe_Compras!N:N,"N")'
        ws_cn['H80'].number_format = NUMBER_FORMAT
        ws_cn['I80'].number_format = NUMBER_FORMAT
        ws_cn['I80'].fill = yellow_fill
        print("DC00: casillas de compras 22/23 remapeadas (I5, MPOS, importaciones CF, plug).")

    # ============================================================================
    # FORMATO OFICIAL (v3.3) - colores del formulario de finanzas, ambas sociedades
    # ============================================================================
    # Paleta extraida del oficial (ITBMS-DCSA / ITBMS 11): fondo azul claro en el
    # area del formulario, azul medio en totales, amarillo en subtotales (ya
    # aplicado), verde en el ITBMS por pagar. Solo se pintan celdas sin fill para
    # conservar amarillos/naranjas/rojos existentes.
    _azul_claro = PatternFill("solid", fgColor="D9E2F3")
    _azul_medio = PatternFill("solid", fgColor="B4C6E7")
    _verde_res = PatternFill("solid", fgColor="92D050")
    for _row in ws_cn.iter_rows(min_row=2, max_row=92, min_col=1, max_col=9):
        for _c in _row:
            if _c.fill is None or _c.fill.patternType is None:
                _c.fill = _azul_claro
    for _ref in ('B43', 'C43', 'D43', 'E43', 'F43', 'G43',
                 'B79', 'C79', 'D79', 'E79', 'F79', 'G79',
                 'B86', 'C86', 'D86', 'E86', 'F86', 'G86'):
        ws_cn[_ref].fill = _azul_medio
        ws_cn[_ref].font = Font(bold=True)
    ws_cn['G90'].fill = _verde_res
    ws_cn['G90'].font = Font(bold=True)
    ws_cn['B90'].fill = _verde_res
    ws_cn['B90'].font = Font(bold=True)

    set_cell(ws_cn, 'B84', "Gasto por registrar")
    set_cell(ws_cn, 'F84', 0)
    ws_cn['G84'] = "=+G82+G64-F84"
    ws_cn['G84'].number_format = NUMBER_FORMAT
    ws_cn['G84'].fill = light_blue_fill
    ws_cn['I84'] = "=G84*0.95"
    set_cell(ws_cn, 'J84', "VIC")

    ws_cn['I85'] = "=+G84-I84"
    set_cell(ws_cn, 'J85', "Gasto ZBB")

    set_cell(ws_cn, 'B86', "Total de credito fiscal", bold=True)
    ws_cn['G86'] = "=+G79-G84"
    ws_cn['G86'].font = Font(bold=True)
    ws_cn['G86'].number_format = NUMBER_FORMAT
    ws_cn['I86'] = "=SUM(I84:I85)"

    set_cell(ws_cn, 'B90', "ITBMS por pagar", bold=True)
    ws_cn['G90'] = "=+G43-G86"
    ws_cn['G90'].font = Font(bold=True)
    ws_cn['G90'].number_format = NUMBER_FORMAT
    ws_cn['G91'].fill = yellow_fill
    ws_cn['H91'].fill = yellow_fill

    # ============================================================================
    # RECONCILIATION SECTION (Rows 96-105)
    # ============================================================================
    white_font = Font(color="FFFFFF", bold=False)
    white_bold_font = Font(color="FFFFFF", bold=True)
    thin_side = Side(style='thin', color='000000')

    ws_cn['B96'] = "CONCEPTO"
    ws_cn['B96'].fill = dark_blue_fill
    ws_cn['B96'].font = white_bold_font
    ws_cn['C96'] = "MONTO"
    ws_cn['C96'].fill = dark_blue_fill
    ws_cn['C96'].font = white_bold_font

    set_cell(ws_cn, 'B97', "PAGO ITBMS DGI")
    ws_cn['C97'] = "=-G90"
    ws_cn['C97'].number_format = NUMBER_FORMAT
    ws_cn.merge_cells('D97:H97')
    ws_cn['D97'] = BUKRS
    ws_cn['D97'].alignment = Alignment(horizontal='center', vertical='center')
    ws_cn['D97'].border = Border(left=thin_side, top=thin_side, bottom=thin_side)
    ws_cn['E97'].border = Border(top=thin_side, bottom=thin_side)
    ws_cn['F97'].border = Border(top=thin_side, bottom=thin_side)
    ws_cn['G97'].border = Border(top=thin_side, bottom=thin_side)
    ws_cn['H97'].border = Border(right=thin_side, top=thin_side, bottom=thin_side)

    set_cell(ws_cn, 'B98', "RECLASIFICACION A VARIACION DE CALCULO")
    ws_cn['C98'] = "=H103*-1"
    ws_cn['C98'].number_format = NUMBER_FORMAT
    for col_ref in ['D98', 'E98', 'F98']:
        ws_cn[col_ref].border = black_border
    ws_cn['G98'] = "DR"
    ws_cn['G98'].border = black_border
    ws_cn['H98'] = "CR"
    ws_cn['H98'].border = black_border

    set_cell(ws_cn, 'B99', "GASTO ITBMS")
    ws_cn['C99'] = "=+I86"
    ws_cn['C99'].number_format = NUMBER_FORMAT
    ws_cn['D99'] = 50
    ws_cn['D99'].border = black_border
    ws_cn['E99'] = "S2556401TP"
    ws_cn['E99'].border = black_border
    ws_cn['F99'] = "ITBMS - Aduana Credito Fiscal"
    ws_cn['F99'].border = black_border
    ws_cn['G99'].border = black_border
    ws_cn['H99'] = '=SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2556401TP",Resumen_Cuentas_ITBMS!B:B)'
    ws_cn['H99'].number_format = NUMBER_FORMAT
    ws_cn['H99'].border = black_border

    ws_cn['B100'] = "DIFERENCIA DE PAGO VS SAP"
    ws_cn['B100'].fill = dark_blue_fill
    ws_cn['B100'].font = white_font
    ws_cn['C100'] = "=SUM(C97:C99)"
    ws_cn['C100'].number_format = NUMBER_FORMAT
    ws_cn['C100'].fill = dark_blue_fill
    ws_cn['C100'].font = white_font
    ws_cn['D100'] = 50
    ws_cn['D100'].border = black_border
    ws_cn['E100'] = "S2561010TP"
    ws_cn['E100'].border = black_border
    ws_cn['F100'] = "ITBMS Credito Fiscal"
    ws_cn['F100'].border = black_border
    ws_cn['G100'].border = black_border
    ws_cn['H100'] = '=SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2561010TP",Resumen_Cuentas_ITBMS!B:B)'
    ws_cn['H100'].number_format = NUMBER_FORMAT
    ws_cn['H100'].border = black_border

    set_cell(ws_cn, 'B101', "REGISTRO DE PLASTIGLAS")
    set_cell(ws_cn, 'C101', 0)
    ws_cn['C101'].number_format = NUMBER_FORMAT
    ws_cn['D101'] = 50
    ws_cn['D101'].border = black_border
    ws_cn['E101'] = "S2562010TP"
    ws_cn['E101'].border = black_border
    ws_cn['F101'] = "ITBMS Uso Comun"
    ws_cn['F101'].border = black_border
    ws_cn['G101'].border = black_border
    ws_cn['H101'] = '=SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2562010TP",Resumen_Cuentas_ITBMS!B:B)'
    ws_cn['H101'].number_format = NUMBER_FORMAT
    ws_cn['H101'].border = black_border

    set_cell(ws_cn, 'B102', "REGISTRO CON INDICADOR ID Y I4")
    ws_cn['C102'] = '=(SUMIFS(Informe_Compras!K:K,Informe_Compras!H:H,"ID",Informe_Compras!N:N,"S")+SUMIFS(Informe_Compras!K:K,Informe_Compras!H:H,"I4",Informe_Compras!N:N,"S"))*-1'
    ws_cn['C102'].number_format = NUMBER_FORMAT
    ws_cn['D102'] = 40
    ws_cn['D102'].border = black_border
    ws_cn['E102'] = "S2563010TP"
    ws_cn['E102'].border = black_border
    ws_cn['F102'] = "ITBMS Debito Fiscal"
    ws_cn['F102'].border = black_border
    ws_cn['G102'] = '=SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2563010TP",Resumen_Cuentas_ITBMS!B:B)'
    ws_cn['G102'].number_format = NUMBER_FORMAT
    ws_cn['G102'].border = black_border
    ws_cn['H102'].border = black_border

    ws_cn['D103'] = 50
    ws_cn['D103'].border = black_border
    ws_cn['E103'] = "S2563050T0"
    ws_cn['E103'].border = black_border
    ws_cn['F103'] = "Variacion en el Calculo"
    ws_cn['F103'].border = black_border
    ws_cn['G103'].border = black_border
    ws_cn['H103'] = "=+H99+H100+H101+G102"
    ws_cn['H103'].number_format = NUMBER_FORMAT
    ws_cn['H103'].border = black_border

    set_cell(ws_cn, 'B104', "REGISTRO CON ITBMS QUE NO ESTA INF43")

    ws_cn['B105'] = "DIFERENCIA QUE DEBE QUEDAR"
    ws_cn['B105'].fill = yellow_fill
    ws_cn['C105'] = "=+C101+C102+C103+C104+C100"
    ws_cn['C105'].number_format = NUMBER_FORMAT
    ws_cn['C105'].fill = yellow_fill

    # Column widths for ITBMS_CN
    ws_cn.column_dimensions['A'].width = 5
    ws_cn.column_dimensions['B'].width = 50
    ws_cn.column_dimensions['C'].width = 18
    ws_cn.column_dimensions['D'].width = 18
    ws_cn.column_dimensions['E'].width = 15
    ws_cn.column_dimensions['F'].width = 35
    ws_cn.column_dimensions['G'].width = 18
    ws_cn.column_dimensions['H'].width = 18
    ws_cn.column_dimensions['I'].width = 20
    ws_cn.column_dimensions['J'].width = 15

    update_status('RUNNING', 'ITBMS_CN created', 90)

    # ============================================================================
    # Sheet 2: F.01
    # ============================================================================
    ws_f01 = wb.create_sheet("F.01")
    write_dataframe_to_sheet(ws_f01, pdf_f01)

    # ============================================================================
    # Sheet 3: Resumen_Cuentas_ITBMS (with SUMIFS formulas, NOT data dump)
    # ============================================================================
    ws_resumen = wb.create_sheet("Resumen_Cuentas_ITBMS")

    # First pivot block: S2561010TP, S2562010TP
    ws_resumen['A1'] = "Referencia"
    ws_resumen['B1'] = "(Multiple Items)"
    ws_resumen['A3'] = "Row Labels"
    ws_resumen['A3'].font = Font(bold=True)
    ws_resumen['B3'] = "Sum of Importe en ML"
    ws_resumen['B3'].font = Font(bold=True)

    cuentas_pivot1 = ['S2561010TP', 'S2562010TP']
    row_num = 4
    for cuenta in cuentas_pivot1:
        ws_resumen.cell(row=row_num, column=1, value=cuenta)
        formula = f'=SUMIFS(Cuentas_ITBMS!AR:AR,Cuentas_ITBMS!Q:Q,"{cuenta}",Cuentas_ITBMS!V:V,"<>*RECLASIFICACION ITBMS*")'
        ws_resumen.cell(row=row_num, column=2, value=formula)
        ws_resumen.cell(row=row_num, column=2).number_format = NUMBER_FORMAT
        row_num += 1
    ws_resumen.cell(row=row_num, column=1, value="Grand Total")
    ws_resumen.cell(row=row_num, column=1).font = Font(bold=True)
    ws_resumen.cell(row=row_num, column=2, value=f"=SUM(B4:B{row_num-1})")
    ws_resumen.cell(row=row_num, column=2).font = Font(bold=True)
    ws_resumen.cell(row=row_num, column=2).number_format = NUMBER_FORMAT

    # Second pivot block: S2556401TP, S2563010TP, S2563050T0
    ws_resumen['A10'] = "Referencia"
    ws_resumen['B10'] = "(Multiple Items)"
    ws_resumen['A12'] = "Row Labels"
    ws_resumen['A12'].font = Font(bold=True)
    ws_resumen['B12'] = "Sum of Importe en ML"
    ws_resumen['B12'].font = Font(bold=True)

    cuentas_pivot2 = ['S2556401TP', 'S2563010TP', 'S2563050T0']
    row_num = 13
    for cuenta in cuentas_pivot2:
        ws_resumen.cell(row=row_num, column=1, value=cuenta)
        formula = f'=SUMIFS(Cuentas_ITBMS_2!AR:AR,Cuentas_ITBMS_2!Q:Q,"{cuenta}",Cuentas_ITBMS_2!V:V,"<>*RECLASIFICACION ITBMS*")'
        ws_resumen.cell(row=row_num, column=2, value=formula)
        ws_resumen.cell(row=row_num, column=2).number_format = NUMBER_FORMAT
        row_num += 1
    ws_resumen.cell(row=row_num, column=1, value="Grand Total")
    ws_resumen.cell(row=row_num, column=1).font = Font(bold=True)
    ws_resumen.cell(row=row_num, column=2, value=f"=SUM(B13:B{row_num-1})")
    ws_resumen.cell(row=row_num, column=2).font = Font(bold=True)
    ws_resumen.cell(row=row_num, column=2).number_format = NUMBER_FORMAT

    ws_resumen.column_dimensions['A'].width = 15
    ws_resumen.column_dimensions['B'].width = 22

    # ============================================================================
    # Sheet 4: Cuentas_ITBMS
    # ============================================================================
    ws_cuentas = wb.create_sheet("Cuentas_ITBMS")
    write_dataframe_to_sheet(ws_cuentas, pdf_cuentas_itbms)

    # ============================================================================
    # Sheet 5: Cuentas_ITBMS_2
    # ============================================================================
    ws_cuentas_2 = wb.create_sheet("Cuentas_ITBMS_2")
    write_dataframe_to_sheet(ws_cuentas_2, pdf_cuentas_itbms_2)

    # ============================================================================
    # Sheet 5b: Conciliacion_ITBMS (v3.4) - Informe_Compras vs cuentas contables
    # ============================================================================
    # Cruce por documento entre el ITBMS del Informe_Compras y las cuentas de
    # credito (S2561010TP + S2562010TP + S2556401TP, sin reclasificaciones), con
    # categorias automaticas: conciliados 1-a-1, Creditos Fiscales de aduana
    # (cruzan por total, el informe no lleva su BELNR), ITBMS POS/MPOS (agregado
    # en casilla 22) y partidas abiertas (el gap accionable). Incluye panel de
    # debito (S2563010TP por indicador + plugs del formulario) y listados
    # completos. Validado con Julio 2026: DC00 gap $0.00 / NP00 gap -$0.98 (ID/I4).
    # ============================================================================
    # v4.0 - DC00: FORMULARIO EN EL FORMATO OFICIAL DE FINANZAS (ITBMS-DCSA)
    # ============================================================================
    # Las lineas de ingresos salen de la base BD_Cuentas_Formulario del libro de
    # control (Fila del formulario, Cuenta, Indicador, Operacion). Las compras
    # salen del Informe_Compras (solo filas con Suma = S).
    FORM_V4 = False
    CELDA_DEBITO, CELDA_PLUG7, CELDA_PLUG10 = 'G43', 'D10', 'D15'
    if BUKRS in ('DC00', 'NP00') and BD_CUENTAS is not None and len(BD_CUENTAS) > 0:
        _bd = BD_CUENTAS.copy()
        _bd.columns = [str(_c).strip() for _c in _bd.columns]
        _falt = [_c for _c in ('Sociedad', 'Fila', 'Linea', 'Cuenta', 'Indicador', 'Operacion') if _c not in _bd.columns]
        if _falt:
            print(f"  aviso: BD_Cuentas_Formulario sin columnas {_falt}; se conserva el formato anterior")
        else:
            _bd = _bd[_bd['Sociedad'].fillna('').astype(str).str.strip().str.upper() == BUKRS].copy()
            _bd['Fila'] = pd.to_numeric(_bd['Fila'], errors='coerce')
            _bd = _bd[_bd['Fila'].notna() & (_bd['Cuenta'].fillna('').astype(str).str.strip() != '')]
            _bd['Fila'] = _bd['Fila'].astype(int)
            _bd['Cuenta'] = _bd['Cuenta'].astype(str).str.strip()
            _bd['Indicador'] = _bd['Indicador'].fillna('TODOS').astype(str).str.strip().str.upper().replace({'': 'TODOS'})
            _bd['Operacion'] = _bd['Operacion'].fillna('-SALDO').astype(str).str.strip().str.upper().replace({'': '-SALDO'})
            FORM_V4 = len(_bd) > 0

    if FORM_V4:
        print(f"{BUKRS} formato oficial: {len(_bd)} filas en BD_Cuentas_Formulario")
        wb.remove(ws_cn)
        ws_cn = wb.create_sheet("ITBMS_CN", 0)
        ws = ws_cn
        _f01 = "'F.01'"

        def _s(cuenta, ind=None):
            if ind is None:
                return f'SUMIF({_f01}!B:B,"{cuenta}",{_f01}!F:F)'
            return f'SUMIFS({_f01}!F:F,{_f01}!B:B,"{cuenta}",{_f01}!E:E,"{ind}")'

        def _termino(cuenta, ind, op):
            if ind == 'TODOS':
                _e = _s(cuenta)
            elif ind == 'SIN':
                _e = _s(cuenta, '')
            elif ind == 'RESTO':
                _e = f"({_s(cuenta)}-{_s(cuenta, 'C4')}-{_s(cuenta, 'C5')})"
            else:
                _e = _s(cuenta, ind)
            if op == '+SALDO':
                return '+' + _e
            if op == 'SALDO/7%':
                return '+' + _e + '/0.07'
            if op == 'SALDO/10%':
                return '+' + _e + '/0.1'
            return '-' + _e

        def _linea_bd(fila):
            _g = _bd[_bd['Fila'] == fila]
            if len(_g) == 0:
                return 0
            return '=' + ''.join(_termino(_r['Cuenta'], _r['Indicador'], _r['Operacion']) for _, _r in _g.iterrows())

        # ---- cuentas del mes con indicador que no estan en la base (no quedan dentro del redondeo)
        import fnmatch as _fn
        _fa = pdf_f01.copy()
        _fa['Cuenta'] = _fa['Cuenta'].astype(str).str.strip()
        _fa['_ind'] = _fa['Indicador_Impuestos'].fillna('').astype(str).str.strip()
        _fa['Saldo'] = pd.to_numeric(_fa['Saldo'], errors='coerce').fillna(0.0)
        _fa = _fa.groupby(['Cuenta', '_ind'], as_index=False)['Saldo'].sum()
        _fa = _fa[_fa['Saldo'].abs() > 0.004]
        _bd_ing = _bd

        def _cubierta(cuenta, ind):
            for _, _r in _bd_ing.iterrows():
                if not _fn.fnmatchcase(cuenta, _r['Cuenta']):
                    continue
                _i = _r['Indicador']
                if _i == 'TODOS' or _i == ind or (_i == 'SIN' and ind == '') or (_i == 'RESTO' and ind not in ('C4', 'C5')):
                    return True
            return False

        _es_venta = _fa['Cuenta'].str.startswith('S411') & ~_fa['Cuenta'].str.startswith('S4119')
        _es_otro = _fa['Cuenta'].str.startswith('S82')
        NO_LISTADAS = []   # (cuenta, indicador, saldo, bloque)

        def _no_listadas(mask, inds, bloque):
            _terms, _det = [], []
            for _, _r in _fa[mask & _fa['_ind'].isin(inds)].iterrows():
                if _cubierta(_r['Cuenta'], _r['_ind']):
                    continue
                _terms.append('-' + _s(_r['Cuenta'], _r['_ind']))
                _det.append(f"{_r['Cuenta']} {_r['_ind'] or 'sin ind.'}")
                NO_LISTADAS.append((_r['Cuenta'], _r['_ind'] or '(sin)', float(_r['Saldo']), bloque))
            return ('=' + ''.join(_terms)) if _terms else 0, ', '.join(_det)

        _nl7, _nl7_t = _no_listadas(_es_venta | _es_otro, ['C4'], 'Gravadas 7%')
        _nl10, _nl10_t = _no_listadas(_es_venta | _es_otro, ['C5'], 'Gravadas 10%')
        _nlex, _nlex_t = _no_listadas(_es_venta, ['C1', ''], 'Exentas')

        _bold = Font(bold=True)
        _azul = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
        _rojo = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        _INF = 'Informe_Compras'

        def _p(ref, val, bold=False, fill=None, nf=NUMBER_FORMAT):
            ws[ref] = val
            if bold:
                ws[ref].font = _bold
            if fill is not None:
                ws[ref].fill = fill
            if nf and ref[0] not in 'AB':
                ws[ref].number_format = nf

        def _ind(ind, col='J'):
            return f'SUMIFS({_INF}!{col}:{col},{_INF}!H:H,"{ind}",{_INF}!N:N,"S")'

        if BUKRS == 'DC00':
            for _cl, _w in zip('ABCDEFGHIJK', (6, 46, 22, 22, 18, 18, 18, 16, 30, 18, 60)):
                ws.column_dimensions[_cl].width = _w
            _p('B1', "Distribuidora Comercial Group S. de R.L. (DC00) - Papel de trabajo ITBMS", bold=True)
            _p('G2', f"{MONTH_NAME} {REPORT_YEAR}", bold=True)
            _p('I2', "Formato oficial Finanzas | automatizado v4.0")
            _p('I3', "Cuentas con indicador que NO estan en BD_Cuentas_Formulario", bold=True)
            _p('J3', "Monto", bold=True)
            _p('K3', "Detalle (agregar a la base en ITBMS_Control)", bold=True)

            _etq = {
                4: 'Operaciones gravadas del periodo', 5: 'Otros ingresos', 6: 'Venta de activo', 7: 'Mezcladores', 8: 'Servicios',
                9: 'venta market place', 10: 'Ajustes otros', 11: 'Indemnizaciones Recibidas Terceros',
                12: 'Ingresos servicios Intercompany', 13: 'Ingres venta de gaseosa C4', 14: 'Ingreso por venta de cerveza al C4',
                15: 'REGALIA AL 7%', 16: 'DIFERENCIA DE REDONDEO POR MILES REG.',
                17: 'Operaciones gravadas del periodo', 18: 'VENTA DE CERVEZA  10%', 19: 'REGALIA AL 10%',
                20: 'Indemnizaciones Recibidas Terceros', 21: 'DIFERENCIA DE REDONDEO POR MILES REG.', 22: 'Ventas Cigarrillos',
                24: 'Operaciones exentas', 25: 'Gaseosa', 26: 'Malta', 27: 'Agua', 28: 'Mezcladores REV.', 29: 'Venta integrup',
                30: 'venta market place', 31: 'VENTA DE CERVEZA EXENTAS', 32: 'Credit as a product Nabs',
                33: 'recuperacion de gasto above the line', 34: 'Lacteos  y jugos miselanos',
                35: 'Operaciones no gravadas', 36: 'Intereses sobre depositos bancarios', 37: 'Ingresos Diversos de Terceros',
                38: 'Ingreso por Alquileres Diversos', 39: 'Ingresos Diversos  otros', 40: 'Ingresos servicios Intercompany',
                41: 'Dividendos', 42: 'VTA MATERIALES DIVERSOS INTERCOMPANIAS', 43: 'Reclamo aseguradora', 44: 'Diferencia de cambio',
                45: 'Descuentos', 46: 'Devolucion y descuento ventas Cerveza', 47: 'Devolucion y descuento ventas exenta',
                48: 'Devolucion y descuento ventas', 49: 'DIVIDENDOS', 50: 'Total de debito fiscal'}
            for _r, _t in _etq.items():
                _p(f'B{_r}', _t, bold=_r in (4, 17, 22, 24, 35, 45, 50))
            _calc = {16, 21, 28}
            for _r in list(range(5, 16)) + list(range(18, 21)) + [22] + list(range(25, 35)) + list(range(36, 45)) + [46, 47, 48]:
                if _r in _calc:
                    continue
                _p(f'D{_r}', _linea_bd(_r))
                if _r not in (15, 19, 36, 37, 38, 39, 40, 41, 42, 43, 44) and _r < 45:
                    _p(f'C{_r}', 'ingreso', nf=None)
            _p('D28', '=-D7')
            _p('D49', 0, fill=yellow_fill)

            # Gravadas 7% (casilla 11)
            _p('C4', 11, bold=True, nf='0'); _p('E4', 0.07, nf='0%')
            _p('J4', _nl7, fill=(_rojo if _nl7 != 0 else None)); _p('K4', _nl7_t, nf=None)
            _p('D16', '=(-' + _s('S2563010TP', 'C4') + ')/0.07-D48-SUM(D5:D15)-J4')
            _p('D4', '=SUM(D5:D16)+J4', bold=True, fill=_azul); _p('G4', '=+D4*E4', bold=True)
            # Gravadas 10% (casilla 13)
            _p('C17', 13, bold=True, nf='0'); _p('E17', 0.1, nf='0%')
            _p('J17', _nl10, fill=(_rojo if _nl10 != 0 else None)); _p('K17', _nl10_t, nf=None)
            _p('D21', '=(-' + _s('S2563010TP', 'C5') + ')/0.1-D46-SUM(D18:D20)-J17')
            _p('D17', '=SUM(D18:D21)+J17', bold=True, fill=_azul); _p('G17', '=+D17*E17', bold=True)
            # Cigarrillos (casilla 15)
            _p('C22', 15, bold=True, nf='0'); _p('E22', 0.15, nf='0%'); _p('G22', '=+D22*E22')
            # Exentas (casilla 17)
            _p('C24', 17, bold=True, nf='0')
            _p('J24', _nlex, fill=(_rojo if _nlex != 0 else None)); _p('K24', _nlex_t, nf=None)
            _p('D24', '=SUM(D25:D34)+J24', bold=True, fill=_azul); _p('G24', 0)
            # No gravadas (casilla 18)
            _p('C35', 18, bold=True, nf='0'); _p('D35', '=SUM(D36:D44)', bold=True, fill=_azul); _p('F35', '=+D35+E35')
            # Descuentos (402 / 403)
            _p('C45', 402, bold=True, nf='0'); _p('D45', '=SUM(D46:D49)', bold=True, fill=_azul)
            _p('E45', 403, bold=True, nf='0'); _p('F45', '=SUM(F46:F49)', bold=True); _p('G45', '=+F45', bold=True)
            _p('E46', 0.1, nf='0%'); _p('F46', '=+D46*E46'); _p('F47', '=+D47*E47')
            _p('E48', 0.07, nf='0%'); _p('F48', '=+D48*E48'); _p('E49', 0.15, nf='0%')
            _p('D50', '=+D35+D24+D17+D4+D45+D22+D49', bold=True, fill=_azul)
            _p('G50', '=SUM(G4:G49)', bold=True, fill=_azul)

            # ---------------- COMPRAS
            _p('C52', 'Locales', bold=True, nf=None); _p('D52', 'Importaciones', bold=True, nf=None)
            _cf = f'SUMIFS({_INF}!J:J,{_INF}!M:M,"Creditos_Fiscales*",{_INF}!N:N,"S")'
            _cf_it = f'SUMIFS({_INF}!K:K,{_INF}!M:M,"Creditos_Fiscales*",{_INF}!N:N,"S")'
            _ancla = f'SUMIFS({_INF}!K:K,{_INF}!N:N,"S")'
            _p('A54', 22, bold=True, nf='0'); _p('B54', 'Compras  directamente grabadas', bold=True)
            _p('C54', '=+C55+C56+C57', bold=True, fill=_azul); _p('D54', '=+D55+D56+D57', bold=True, fill=_azul)
            _p('E54', '=+C54+D54'); _p('F54', 0.07, nf='0%'); _p('G54', '=+E54*F54', bold=True)
            _p('B55', 'Compras locales'); _p('C55', '=' + _ind('I2'))
            _p('D55', f'=({_cf}*0.1-{_cf_it})/0.03')
            _p('B56', 'Servicios locales'); _p('C56', '=' + _ind('IB'))
            _p('B57', 'ajuste por redondeo'); _p('C57', f'=({_ancla}-G59-G60-G61-G63-G71)/0.07-(C55+C56+D55)')
            _p('A58', 23, bold=True, nf='0'); _p('B58', 'Compras directas total 10%', bold=True)
            _p('C58', '=+C59+C60+C61', bold=True, fill=_azul); _p('D58', '=+D59+D60', bold=True, fill=_azul); _p('E58', '=+C58+D58')
            _p('B59', 'Compras directas cerveza'); _p('C59', '=' + _ind('I5')); _p('D59', f'=({_cf_it}-{_cf}*0.07)/0.03')
            _p('E59', '=+C59+D59'); _p('F59', 0.1, nf='0%'); _p('G59', '=+E59*F59', bold=True)
            _p('B60', 'ajuste por redondeo'); _p('E60', '=+C60+D60'); _p('F60', 0.1, nf='0%'); _p('G60', '=+E60*F60')
            _p('B61', 'Ajuste de ITBMS'); _p('E61', '=+C61+D61'); _p('F61', 0.15, nf='0%'); _p('G61', '=+E61*F61')
            _p('A63', 26, bold=True, nf='0'); _p('B63', 'Compras  grabadas mixtas', bold=True)
            _p('C63', '=SUM(C64:C69)', bold=True, fill=_azul); _p('D63', '=SUM(D64:D69)', bold=True, fill=_azul)
            _p('E63', '=+C63+D63'); _p('F63', 0.07, nf='0%'); _p('G63', '=+E63*F63', bold=True)
            _p('B65', 'Compras locales'); _p('C65', '=' + _ind('I3'))
            _p('B66', 'Servicios locales'); _p('C66', '=' + _ind('IC') + '+' + _ind('ID'))
            _p('B67', 'Alquiler'); _p('B68', 'otros ajuste por presentacion venta Activo')
            _p('B69', 'otros'); _p('C69', '=' + _ind('I4') + '+' + _ind('J6'))
            _p('A71', 34, bold=True, nf='0'); _p('B71', 'Compras  grabadas exentas', bold=True)
            _p('C71', '=SUM(C72:C75)', bold=True); _p('D71', '=SUM(D72:D75)', bold=True); _p('E71', '=+C71+D71')
            _p('F71', 0.07, nf='0%'); _p('G71', '=+E71*F71')
            _p('B73', 'locales'); _p('C73', 0); _p('D73', 0); _p('B74', 'otras'); _p('B75', 'locales empaque agua-malta')
            _p('B77', 'Compra e importaciones exentas', bold=True)
            _p('A79', 39, bold=True, nf='0'); _p('B79', 'locales')
            _p('D79', f'=SUMIFS({_INF}!J:J,{_INF}!A:A,"E",{_INF}!M:M,"<>Creditos_Fiscales*",{_INF}!N:N,"S",{_INF}!H:H,"I0")'
                      f'+SUMIFS({_INF}!J:J,{_INF}!A:A,"E",{_INF}!M:M,"<>Creditos_Fiscales*",{_INF}!N:N,"S",{_INF}!H:H,"I1")'
                      f'+SUMIFS({_INF}!J:J,{_INF}!A:A,"E",{_INF}!M:M,"<>Creditos_Fiscales*",{_INF}!N:N,"S",{_INF}!H:H,"IA")')
            _p('C79', '=' + _ind('I0') + '+' + _ind('I1') + '+' + _ind('IA') + '-D79')
            _p('B80', 'otras')
            _p('A81', 20, bold=True, nf='0'); _p('B81', 'Devoluciones en compras', bold=True)
            _p('C81', '=+C82+C84+C83'); _p('D81', '=+D82+D83+D84'); _p('E81', '=+D81+C81'); _p('F81', '=+F82+F83'); _p('G81', '=+F81')
            _p('B82', 'Devolucion gravada 7%'); _p('E82', 0.07, nf='0%'); _p('F82', '=+C82*E82')
            _p('B83', 'Devolucion gravada 10%'); _p('E83', 0.1, nf='0%'); _p('F83', '=+C83*E83')
            _p('B84', 'Devolucion exenta')
            _p('B86', 'sub Total de credito  fiscal', bold=True); _p('G86', '=SUM(G54:G84)', bold=True, fill=_azul)
            _p('B87', '% de credito por operaciones mixtas'); _p('C87', '=+D4+D17+D24+D35'); _p('D87', '=+D24+D35')
            _p('E87', '=IF(C87=0,0,+D87/C87)', nf='0.00%'); _p('G87', '=+E87*G63')
            _p('B88', 'Gasto por registrar'); _p('G88', '=+G87+G71'); _p('I88', '=+G88*95%')
            _p('B89', 'DIF. PAPEL DE T. VS DECLARACION'); _p('I89', '=+G88-I88')
            _p('B90', 'Total de credito  fiscal', bold=True); _p('G90', '=+G86-G88', bold=True, fill=_azul); _p('I90', '=+I88+I89')
            _p('B91', 'Saldo credito mes anterior'); _p('G91', 0, fill=yellow_fill)
            _p('B92', 'ITBMS por pagar', bold=True); _p('G92', '=+G50-G90-G91-G89', bold=True, fill=yellow_fill)
            _p('F93', 'registro de variacion', nf=None); _p('G93', '=-G110')
            _p('F94', 'diferencia', nf=None); _p('G94', '=+G93+I90-G92'); _p('G95', '=+G94/7%')

            # ---------------- Cuadre del debito contra la cuenta S2563010TP
            for _c, _t in zip('CDEF', ('conceptos', 'montos', 'conceptos', 'montos')):
                _p(f'{_c}97', _t, bold=True, nf=None)
            _p('C98', 'Cuenta debito fiscal C5', nf=None); _p('D98', '=' + _s('S2563010TP', 'C5'))
            _p('E98', 'Cuenta debito c4', nf=None); _p('F98', '=' + _s('S2563010TP', 'C4'))
            _p('C99', 'suma de ingreso', nf=None); _p('D99', '=+G17'); _p('E99', 'suma de ingreso', nf=None); _p('F99', '=+G4')
            _p('C100', 'dev.de producto', nf=None); _p('D100', '=+F46'); _p('E100', 'dev producto', nf=None); _p('F100', '=+F48')
            _p('C101', 'diferencia', bold=True, nf=None); _p('D101', '=SUM(D98:D100)', bold=True)
            _p('E101', 'diferencia', bold=True, nf=None); _p('F101', '=SUM(F98:F100)', bold=True)
            _p('D102', '=+D101/10%'); _p('F102', '=+F101/7%')

            # ---------------- Cuentas de ITBMS (mayor) vs formulario
            _res = 'Resumen_Cuentas_ITBMS'
            _p('C104', 'Distribuidora Comercial Group S DE R.L.', bold=True, nf=None)
            _p('F105', 'DR', bold=True, nf=None); _p('G105', 'CR', bold=True, nf=None)
            for _r, _cta, _nom in ((106, 'S2556401TP', 'ITBMS - Aduana Credito Fiscal'), (107, 'S2561010TP', 'ITBMS Credito Fiscal'),
                                   (108, 'S2562010TP', 'ITBMS Uso Comun')):
                _p(f'C{_r}', 50, nf='0'); _p(f'D{_r}', _cta, nf=None); _p(f'E{_r}', _nom, nf=None)
                _p(f'G{_r}', f'=SUMIF({_res}!A:A,"{_cta}",{_res}!B:B)')
            _p('C109', 40, nf='0'); _p('D109', 'S2563010TP', nf=None); _p('E109', 'ITBMS Debito Fiscal', nf=None)
            _p('F109', '=-(' + _s('S2563010TP', 'C4') + '+' + _s('S2563010TP', 'C5') + ')')
            _p('C110', 50, nf='0'); _p('D110', 'S2563050T0', nf=None); _p('E110', 'Variacion en el Calculo', nf=None)
            _p('G110', '=+G106+G107+G108-F109')
            _p('E111', 'Diferencias (deben ser 0):', bold=True, nf=None)
            _p('F111', '=+F109-G50'); _p('G111', '=+G106+G107+G108-G86')
            _p('H111', f'=SUMIFS({_INF}!K:K,{_INF}!N:N,"N")'); _p('I111', '=+G111-H111', bold=True)
            _p('H110', 'ITBMS de filas con N', nf=None); _p('I110', 'Diferencia no explicada', nf=None)
            ws.freeze_panes = 'C4'
            CELDA_DEBITO, CELDA_PLUG7, CELDA_PLUG10 = 'G50', 'D16', 'D21'
        elif BUKRS == 'NP00':
            # ================= NP00: formato oficial de Finanzas (hoja "ITBMS 11") =================
            for _cl, _w in zip('ABCDEFGHIJK', (6, 50, 22, 22, 18, 18, 18, 22, 26, 18, 60)):
                ws.column_dimensions[_cl].width = _w
            _p('B1', "Cerveceria Nacional (NP00) - Papel de trabajo ITBMS", bold=True)
            _p('B2', 'INGRESOS', bold=True); _p('G2', f"{MONTH_NAME} {REPORT_YEAR}", bold=True)
            _p('I2', "Formato oficial Finanzas | automatizado v4.1")
            _p('I3', "Cuentas con indicador que NO estan en BD_Cuentas_Formulario", bold=True)
            _p('J3', "Monto", bold=True)
            _p('K3', "Detalle (agregar a la base en ITBMS_Control)", bold=True)
            _etq = {
                4: 'Operaciones gravadas del periodo', 5: 'INGRESO FINTECH', 6: 'Otros ingresos', 7: 'INGRESO DE SERVICIO I.G',
                8: 'Mezcladores', 9: 'Ingreso por Subproductos grabados', 10: 'Alquiler', 11: 'AJUSTE DE REDONDEO',
                12: 'Costo de venta de activo fijo a tercero', 13: 'Venta de Activos, terreno/ acciones',
                14: 'Operaciones gravadas del periodo', 15: 'Ventas', 16: 'diferencia por redondeo',
                17: 'Operaciones exentas', 18: 'Gaseosa', 19: 'agua', 20: 'Malta', 21: 'mezcladores',
                23: 'Operaciones no gravadas', 24: 'Intereses sobre depositos bancarios /FONDO CESANTIA',
                25: 'Ingreso por Subproductos', 26: 'Ingreso por Subproductos (pales)', 27: 'Ingresos Diversos de Terceros',
                28: 'Venta integroup exportacion', 29: 'Gastos Diversos Intercompania', 30: 'Venta de Activos, terreno/ acciones',
                31: 'Diferencia de cambio', 32: 'Perdida por Inefectividad realizada de', 33: 'VR Perdida coberturas flujo caja FX Rea',
                34: 'VTA MATERIALES DIVERSOS INTERCOMPANIAS', 35: 'ingresos por interes act. Y costo planes jubilacion',
                36: 'Costo de venta de activo fijo a tercero', 37: 'INGRESO DE SERVICIO I.G',
                38: 'INGRESO FINTECH (informativo, fuera de la suma)',
                39: 'DEVOLUCION EN VENTA', 40: 'Devolucion en compra Maquinaria', 41: 'Devolucion en compra exento',
                42: 'Devolucion gravada 7%', 43: 'Devolucion gravada 10%', 44: 'Devolucion exenta', 46: 'Total de debito fiscal'}
            for _r, _t in _etq.items():
                _p(f'B{_r}', _t, bold=_r in (4, 14, 17, 23, 39, 46))
            for _r in [5, 6, 7, 9, 10, 12, 13, 15, 18, 19, 20] + list(range(24, 39)) + [42, 43, 44]:
                _p(f'D{_r}', _linea_bd(_r))
            _p('D8', '=IF(ISERROR(Mezcladores!B2),0,Mezcladores!B2)')
            _p('D21', '=-D8')
            _p('D40', 0, fill=yellow_fill); _p('D41', 0, fill=yellow_fill)
            ws['D38'].fill = yellow_fill
            # Gravadas 7% (casilla 11)
            _p('C4', 11, bold=True, nf='0'); _p('E4', 0.07, nf='0%')
            _p('J4', _nl7, fill=(_rojo if _nl7 != 0 else None)); _p('K4', _nl7_t, nf=None)
            _p('D11', '=(-' + _s('S2563010TP', 'C4') + ')/0.07-D42-(D5+D6+D7+D8+D9+D10+D12+D13)-J4')
            _p('D4', '=SUM(D5:D13)+J4', bold=True, fill=_azul); _p('G4', '=+D4*E4', bold=True)
            # Gravadas 10% (casilla 13)
            _p('C14', 13, bold=True, nf='0'); _p('E14', 0.1, nf='0%')
            _p('J14', _nl10, fill=(_rojo if _nl10 != 0 else None)); _p('K14', _nl10_t, nf=None)
            _p('D16', '=(-' + _s('S2563010TP', 'C5') + ')/0.1-D43-D15-J14')
            _p('D14', '=SUM(D15:D16)+J14', bold=True, fill=_azul); _p('G14', '=+(D14*E14)', bold=True)
            # Exentas (casilla 17)
            _p('C17', 17, bold=True, nf='0')
            _p('J17', _nlex, fill=(_rojo if _nlex != 0 else None)); _p('K17', _nlex_t, nf=None)
            _p('D17', '=SUM(D18:D21)+J17', bold=True, fill=_azul); _p('F17', '=+D17+E17'); _p('G17', 0)
            # No gravadas (casilla 18): la fila 38 queda fuera de la suma, como en el oficial
            _p('C23', 18, bold=True, nf='0'); _p('D23', '=SUM(D24:D37)', bold=True, fill=_azul); _p('F23', '=+D23+E23')
            # Devoluciones en venta (402)
            _p('C39', 402, bold=True, nf='0'); _p('D39', '=SUM(D40:D44)', bold=True, fill=_azul)
            _p('G40', '=D40*0.07')
            _p('E42', 0.07, nf='0%'); _p('G42', '=D42*E42'); _p('E43', 0.1, nf='0%'); _p('G43', '=D43*E43')
            _p('D46', '=+D23+D17+D14+D4+D39', bold=True, fill=_azul); _p('G46', '=SUM(G4:G45)', bold=True, fill=_azul)

            # ---------------- COMPRAS (solo filas con Suma = S del Informe_Compras)
            _cf = f'SUMIFS({_INF}!J:J,{_INF}!M:M,"Creditos_Fiscales*",{_INF}!N:N,"S")'
            _cf_it = f'SUMIFS({_INF}!K:K,{_INF}!M:M,"Creditos_Fiscales*",{_INF}!N:N,"S")'
            _ancla = f'SUMIFS({_INF}!K:K,{_INF}!N:N,"S")'
            _p('C48', 'Locales', bold=True, nf=None); _p('D48', 'Importaciones', bold=True, nf=None)
            _p('A49', 22, bold=True, nf='0'); _p('B49', 'Compras  directamente gravadas', bold=True)
            _p('C49', '=SUM(C50:C53)', bold=True, fill=_azul); _p('D49', '=SUM(D50:D53)', bold=True, fill=_azul)
            _p('E49', '=+C49+D49'); _p('F49', 0.07, nf='0%'); _p('G49', '=+E49*F49', bold=True)
            _p('B51', 'locales'); _p('C51', '=' + _ind('I2')); _p('D51', f'=({_cf}*0.1-{_cf_it})/0.03')
            _p('B52', 'otras'); _p('C52', '=' + _ind('IB'))
            _p('B53', 'otras -ajuste al itbms-alquiler (redondeo)')
            _p('C53', f'=({_ancla}-G54-G58-G67)/0.07-(C51+C52+D51)')
            _p('A54', 23, bold=True, nf='0'); _p('B54', 'Compra cerveza 10%', bold=True)
            _p('C54', '=+C55', bold=True, fill=_azul); _p('D54', '=+D55', bold=True, fill=_azul)
            _p('E54', '=+D54+C54'); _p('F54', 0.1, nf='0%'); _p('G54', '=+F54*E54', bold=True)
            _p('C55', '=' + _ind('I5')); _p('D55', f'=({_cf_it}-{_cf}*0.07)/0.03')
            _p('A58', 26, bold=True, nf='0'); _p('B58', 'Compras  gravadas mixtas', bold=True)
            _p('C58', '=SUM(C59:C64)', bold=True, fill=_azul); _p('D58', '=SUM(D59:D64)', bold=True, fill=_azul)
            _p('E58', '=+C58+D58'); _p('F58', 0.07, nf='0%'); _p('G58', '=+E58*F58', bold=True)
            _p('B60', 'locales'); _p('C60', '=' + _ind('I3')); _p('D60', 0)
            _p('B61', 'otras'); _p('C61', '=' + _ind('IC') + '+' + _ind('ID'))
            _p('B62', 'Honorarios auditores'); _p('B63', 'otra corrida'); _p('B64', 'correccion de alquiler')
            _p('A67', 34, bold=True, nf='0'); _p('B67', 'Compras  gravadas exentas', bold=True)
            _p('C67', '=SUM(C68:C71)', bold=True); _p('D67', '=SUM(D68:D71)', bold=True); _p('E67', '=+C67+D67')
            _p('F67', 0.07, nf='0%'); _p('G67', '=+E67*F67')
            _p('B69', 'locales'); _p('C69', '=' + _ind('I4')); _p('B70', 'otras')
            _p('B71', 'locales empaque agua-malta'); _p('C71', '=' + _ind('J6'))
            _p('B73', 'Compra e importaciones exentas', bold=True)
            _p('A75', 39, bold=True, nf='0'); _p('B75', 'locales')
            # v4.2 (Finanzas 16-dic-2026): importaciones = proveedores tipo E con cualquier indicador, sin credito de aduana
            _p('D75', f'=SUMIFS({_INF}!J:J,{_INF}!A:A,"E",{_INF}!M:M,"<>Creditos_Fiscales*",{_INF}!H:H,"<>",{_INF}!N:N,"S")')
            _p('C75', '=' + _ind('I0') + '+' + _ind('I1') + '+' + _ind('IA') + '-D75')
            _p('B76', 'otras')
            _p('A78', 20, bold=True, nf='0'); _p('B78', 'Devoluciones en compras', bold=True)
            _p('C78', '=+C79+C80+C81'); _p('D78', '=+D79+D80+D81'); _p('E78', '=+D78+C78'); _p('F78', '=+F79+F80'); _p('G78', '=-F78')
            _p('B79', 'Devolucion gravada 7%'); _p('E79', 0.07, nf='0%'); _p('F79', '=+C79*E79')
            _p('B80', 'Devolucion gravada 10%'); _p('E80', 0.1, nf='0%'); _p('F80', '=+C80*E80')
            _p('B81', 'Devolucion exenta')
            _p('B82', 'Total de itbms cargado', bold=True); _p('G82', '=SUM(G49:G81)', bold=True, fill=_azul)
            _p('B85', '% de credito por operaciones mixtas'); _p('C85', '=+D4+D14+D17+D23'); _p('D85', '=+D17+D23')
            _p('E85', '=IF(C85=0,0,+D85/C85)', nf='0.00%'); _p('G85', '=+E85*G58')
            _p('B87', 'Gasto por registrar'); _p('F87', 0); _p('G87', '=+G85+G67-F87'); _p('I87', '=+G87*95%'); _p('J87', 'VIC', nf=None)
            _p('I88', '=+G87-I87-C103-C104'); _p('J88', 'Gasto ZBB', nf=None)
            _p('B89', 'Total de credito  fiscal', bold=True); _p('G89', '=+G82-G87', bold=True, fill=_azul); _p('I89', '=SUM(I87:I88)')
            _p('B93', 'ITBMS por pagar', bold=True); _p('G93', '=+G46-G89', bold=True, fill=yellow_fill)

            # ---------------- Nota de registro
            _p('B97', 'NOTA', bold=True); _p('C97', 'SOPORTE DE REG ID I4', nf=None)
            _p('B99', 'REGISTRO DE VARIACION'); _p('C99', '=-F112')
            _p('B100', 'GASTO ITBMS'); _p('C100', '=+I89')
            _p('B101', 'PAGO'); _p('C101', '=-G93')
            _p('B102', 'DIFERENCIA'); _p('C102', '=+C101+C100+C99')
            _p('B103', 'I4'); _p('C103', f'=SUMIFS({_INF}!K:K,{_INF}!H:H,"I4",{_INF}!N:N,"S")')
            _p('B104', 'ID'); _p('C104', f'=SUMIFS({_INF}!K:K,{_INF}!H:H,"ID",{_INF}!N:N,"S")')
            _p('B105', 'TOTAL DE DIFERENCIA', bold=True); _p('C105', '=+C102-C103-C104', bold=True)
            # ---------------- Cuentas de ITBMS (mayor) vs formulario
            _res = 'Resumen_Cuentas_ITBMS'
            _p('B106', 'NP', bold=True); _p('E107', 'DR', bold=True, nf=None); _p('F107', 'CR', bold=True, nf=None)
            for _r, _cta, _nom in ((108, 'S2556401TP', 'ITBMS - Aduana Credito Fiscal'), (109, 'S2561010TP', 'ITBMS Credito Fiscal'),
                                   (110, 'S2562010TP', 'ITBMS Uso Comun')):
                _p(f'B{_r}', 50); ws[f'B{_r}'].number_format = '0'
                _p(f'C{_r}', _cta, nf=None); _p(f'D{_r}', _nom, nf=None)
                _p(f'F{_r}', f'=SUMIF({_res}!A:A,"{_cta}",{_res}!B:B)')
            _p('B111', 40); ws['B111'].number_format = '0'
            _p('C111', 'S2563010TP', nf=None); _p('D111', 'ITBMS Debito Fiscal', nf=None)
            _p('E111', '=-(' + _s('S2563010TP', 'C4') + '+' + _s('S2563010TP', 'C5') + ')')
            _p('B112', 50); ws['B112'].number_format = '0'
            _p('C112', 'S2563050T0', nf=None); _p('D112', 'Variacion en el Calculo', nf=None)
            _p('F112', '=+F108+F109+F110-E111')
            _p('D114', 'Debito: cuenta - formulario', nf=None); _p('F114', 'Credito: cuentas - formulario', nf=None)
            _p('G114', 'ITBMS de filas con N', nf=None); _p('H114', 'Diferencia no explicada', nf=None)
            _p('C115', 'Diferencias (deben ser 0):', bold=True, nf=None)
            _p('D115', '=+E111-G46'); _p('F115', '=+F108+F109+F110-G82')
            _p('G115', f'=SUMIFS({_INF}!K:K,{_INF}!N:N,"N")'); _p('H115', '=+F115-G115', bold=True)
            ws.freeze_panes = 'C4'
            CELDA_DEBITO, CELDA_PLUG7, CELDA_PLUG10 = 'G46', 'D11', 'D16'

        # ---- hoja de cuentas no listadas
        ws_nl = wb.create_sheet("Cuentas_No_Listadas")
        for _j, _h in enumerate(['Cuenta', 'Indicador', 'Saldo F.01', 'Bloque del formulario', 'Que hacer'], start=1):
            _cell = ws_nl.cell(row=1, column=_j, value=_h)
            _cell.font = header_font
            _cell.fill = header_fill
        for _i, (_c1, _c2, _c3, _c4) in enumerate(NO_LISTADAS, start=2):
            ws_nl.cell(row=_i, column=1, value=_c1)
            ws_nl.cell(row=_i, column=2, value=_c2)
            ws_nl.cell(row=_i, column=3, value=_c3).number_format = NUMBER_FORMAT
            ws_nl.cell(row=_i, column=4, value=_c4)
            ws_nl.cell(row=_i, column=5, value="Agregar la cuenta y su indicador a BD_Cuentas_Formulario (ITBMS_Control) en la fila del formulario que corresponda.")
        if not NO_LISTADAS:
            ws_nl['A2'] = "(todas las cuentas de venta con indicador estan en la base)"
        for _cl, _w in zip('ABCDE', (16, 12, 18, 24, 100)):
            ws_nl.column_dimensions[_cl].width = _w
        print(f"{BUKRS} formato oficial: cuentas con indicador fuera de la base: {len(NO_LISTADAS)}")
        for _c1, _c2, _c3, _c4 in NO_LISTADAS:
            print(f"    {_c1} {_c2}: {_c3:,.2f} ({_c4})")
    elif BUKRS in ('DC00', 'NP00'):
        print("  aviso: no se encontro BD_Cuentas_Formulario en el libro de control; se conserva el formato anterior del formulario")

    # ============================================================================
    # v4.2 - Hoja Dif_Decimales_Debito
    # ============================================================================
    try:
        if DEC_DEBITO:
            ws_dec = wb.create_sheet("Dif_Decimales_Debito")
            ws_dec['A1'] = (f"{BUKRS} - Diferencias por decimales del debito fiscal, por documento ({MONTH_NAME} {REPORT_YEAR}). "
                            "Fuente: tabla de impuestos de SAP (BSET).")
            ws_dec['A1'].font = Font(bold=True)
            ws_dec['A2'] = ("Base = base gravada del documento. Calculado = base x tasa. Debito = impuesto contabilizado en el "
                            "documento. Diferencia = debito - calculado (centavos por redondeo de cada factura).")
            _f01d = "'F.01'"
            for _cod, _tasa, _c0 in (('C5', 0.10, 1), ('C4', 0.07, 8)):
                _g = DEC_DEBITO.get(_cod)
                _n = 0 if _g is None else len(_g)
                _L = [get_column_letter(_c0 + _k) for _k in range(5)]
                ws_dec.cell(4, _c0, f"Indicador {_cod} - tasa {int(round(_tasa * 100))}%").font = Font(bold=True)
                for _k, _h in enumerate(['Total', 'Base gravada', f"Calculado {int(round(_tasa * 100))}%",
                                         'Debito fiscal contabilizado', 'Diferencia']):
                    _c = ws_dec.cell(5, _c0 + _k, _h)
                    _c.font = header_font
                    _c.fill = header_fill
                    _c2 = ws_dec.cell(10, _c0 + _k, 'Documento' if _k == 0 else _h)
                    _c2.font = header_font
                    _c2.fill = header_fill
                _fin = 10 + max(_n, 1)
                ws_dec.cell(6, _c0, 'Suma de documentos')
                for _k in (1, 2, 3, 4):
                    ws_dec.cell(6, _c0 + _k, f"=SUM({_L[_k]}11:{_L[_k]}{_fin})").number_format = NUMBER_FORMAT
                ws_dec.cell(7, _c0, 'Cuenta S2563010TP (F.01)')
                ws_dec.cell(7, _c0 + 3, f'=-SUMIFS({_f01d}!F:F,{_f01d}!B:B,"S2563010TP",{_f01d}!E:E,"{_cod}")').number_format = NUMBER_FORMAT
                ws_dec.cell(8, _c0, 'Documentos vs cuenta (debe ser 0)')
                ws_dec.cell(8, _c0 + 3, f"={_L[3]}6-{_L[3]}7").number_format = NUMBER_FORMAT
                if _n:
                    for _i, (_doc, _ba, _im, _ca, _di) in enumerate(zip(_g['BELNR'], _g['_base'], _g['_imp'], _g['_calc'], _g['_dif']), start=11):
                        ws_dec.cell(_i, _c0, str(_doc))
                        ws_dec.cell(_i, _c0 + 1, round(float(_ba), 2)).number_format = NUMBER_FORMAT
                        ws_dec.cell(_i, _c0 + 2, f"={_L[1]}{_i}*{_tasa}").number_format = '#,##0.0000'
                        ws_dec.cell(_i, _c0 + 3, round(float(_im), 2)).number_format = NUMBER_FORMAT
                        _cd = ws_dec.cell(_i, _c0 + 4, f"={_L[3]}{_i}-{_L[2]}{_i}")
                        _cd.number_format = '#,##0.0000'
                        if abs(float(_di)) >= 0.05:
                            _cd.fill = yellow_fill
                for _k, _w in enumerate((30, 18, 18, 26, 14)):
                    ws_dec.column_dimensions[_L[_k]].width = _w
            ws_dec['A3'] = "En amarillo: documentos con diferencia de 0.05 o mas (no es solo redondeo; revisar, p. ej. impuesto sin base)."
            ws_dec.freeze_panes = 'A11'
            print("Hoja Dif_Decimales_Debito generada")
    except Exception as _e:
        print(f"  aviso: no se pudo escribir Dif_Decimales_Debito: {type(_e).__name__}: {_e}")

    print("\nGenerating Conciliacion_ITBMS...")
    TOL_CONC = 1.00       # umbral del semaforo de credito
    TOL_PLUG = 1000.00    # umbral de alerta para plugs de redondeo del debito

    _all_ctas = pd.concat([pdf_cuentas_itbms, pdf_cuentas_itbms_2], ignore_index=True).copy()
    _all_ctas['No_doc'] = _all_ctas['No_doc'].astype(str).str.strip().str.zfill(10)
    _txt_pos = _all_ctas['Texto'].fillna('').astype(str).str.upper()
    _txt_cab = _all_ctas['Texto_cab_documento'].fillna('').astype(str).str.upper()
    _es_reclas = _txt_pos.str.startswith('RECLASIFICACION ITBMS') | _txt_cab.str.startswith('RECLASIFICACION ITBMS')

    _CTAS_CRED = ['S2561010TP', 'S2562010TP', 'S2556401TP']
    _cred = _all_ctas[_all_ctas['Cuenta'].isin(_CTAS_CRED) & ~_es_reclas].copy()
    _deb = _all_ctas[(_all_ctas['Cuenta'] == 'S2563010TP') & ~_es_reclas].copy()

    # v3.11: solo las filas con Suma = S cuentan como "informe"
    _inf = pdf_informe_compras[pdf_informe_compras['Suma'] == 'S'].copy()
    _inf['__doc'] = _inf['No_documento'].astype(str).str.strip().str.zfill(10)
    _inf_estado = _inf['Estado_Transaccion'].astype(str)
    _inf_cf_mask = _inf_estado.str.startswith('Creditos_Fiscales')
    _cf_inf_total = float(_inf.loc[_inf_cf_mask, 'ITBMS'].fillna(0).sum())
    # v3.5: la fila MPOS del informe (ITBMS_POS_I3) concilia por grupo contra
    # las lineas de S2562010TP, no por documento (doc pseudo '0000000007')
    _mpos_inf_total = float(_inf.loc[_inf_estado.str.startswith('ITBMS_POS'), 'ITBMS'].fillna(0).sum())
    _inf_special = _inf_cf_mask | _inf_estado.str.startswith('ITBMS_POS')
    _inf_docs = (_inf[~_inf_special].groupby('__doc')['ITBMS'].sum())
    _inf_docs = _inf_docs[_inf_docs.abs() > 0.005]

    _cred_docs = _cred.groupby('No_doc')['Importe_en_ML'].sum()
    _conc = pd.merge(_cred_docs.rename('Contabilizado'), _inf_docs.rename('Informe'),
                     left_index=True, right_index=True, how='outer')
    _tiene_ctas = _conc['Contabilizado'].notna()
    _tiene_inf = _conc['Informe'].notna()
    _conc = _conc.fillna(0.0)
    _conc['Dif'] = _conc['Contabilizado'] - _conc['Informe']

    _docs_match = set(_conc.index[_tiene_ctas & _tiene_inf & (_conc['Dif'].abs() < 0.01)])
    _docs_difmonto = set(_conc.index[_tiene_ctas & _tiene_inf & (_conc['Dif'].abs() >= 0.01)])
    _docs_solo_inf = set(_conc.index[~_tiene_ctas & _tiene_inf])
    _docs_solo_ctas = set(_conc.index[_tiene_ctas & ~_tiene_inf])

    # Clasificar las lineas contabilizadas sin match por doc
    _huerf = _cred[_cred['No_doc'].isin(_docs_solo_ctas)].copy()
    _h_txt = _huerf['Texto'].fillna('').astype(str).str.upper()
    _h_cf = _huerf['Cuenta'] == 'S2556401TP'
    _h_mpos = ((_huerf['Cuenta'] == 'S2562010TP') & (_huerf['Importe_en_ML'] > 0)
               & _h_txt.str.startswith('ITBMS') & ~_h_txt.str.contains('INTERCOMPANY'))
    # v3.11: ajustes manuales de POS (referencia IMPUESTO ITBMS) concilian con la fila ITBMS_POS_Manual
    if 'Referencia' in _huerf.columns and (_inf_estado == 'ITBMS_POS_Manual').any():
        _h_ref = _huerf['Referencia'].fillna('').astype(str).str.upper().str.strip()
        _h_mpos = _h_mpos | ((_huerf['Cuenta'] == 'S2562010TP') & _h_ref.str.startswith('IMPUESTO ITBMS')
                             & (_huerf['II'].fillna('').astype(str).str.strip() == ''))
    _huerf['Categoria'] = 'ABIERTA'
    _huerf.loc[_h_mpos, 'Categoria'] = 'POS_MPOS'
    _huerf.loc[_h_cf, 'Categoria'] = 'CREDITO_FISCAL'

    _cf_ctas_total = float(_huerf.loc[_huerf['Categoria'] == 'CREDITO_FISCAL', 'Importe_en_ML'].sum())
    _mpos_total = float(_huerf.loc[_huerf['Categoria'] == 'POS_MPOS', 'Importe_en_ML'].sum())
    # v3.9: asientos manuales = lineas abiertas SIN indicador de impuesto
    _h_manual = ((_huerf['Categoria'] == 'ABIERTA') & _huerf['Cuenta'].isin(['S2561010TP', 'S2562010TP'])
                 & (_huerf['II'].fillna('').astype(str).str.strip() == ''))
    _huerf.loc[_h_manual, 'Categoria'] = 'ASIENTO_MANUAL'
    _manuales = _huerf[_huerf['Categoria'] == 'ASIENTO_MANUAL'].copy()
    _manual_total = float(_manuales['Importe_en_ML'].sum())
    _abiertas = _huerf[_huerf['Categoria'] == 'ABIERTA']
    _match_total = float(_conc.loc[list(_docs_match), 'Contabilizado'].sum()) if _docs_match else 0.0
    _cred_total = float(_cred['Importe_en_ML'].sum())
    _inf_total = float(_inf['ITBMS'].fillna(0).sum())
    _solo_inf_total = float(_conc.loc[list(_docs_solo_inf), 'Informe'].sum()) if _docs_solo_inf else 0.0
    _difm_total = float(_conc.loc[list(_docs_difmonto), 'Dif'].sum()) if _docs_difmonto else 0.0
    _gap = _cred_total - (_inf_total + _mpos_total - _mpos_inf_total) - _manual_total
    print(f"Conciliacion ITBMS credito: contabilizado {_cred_total:,.2f} | informe {_inf_total:,.2f} "
          f"| POS/MPOS {_mpos_total:,.2f} | GAP {_gap:,.2f}")
    print(f"  Docs: {len(_docs_match)} conciliados | {len(_abiertas)} lineas abiertas | "
          f"{len(_docs_solo_inf)} solo-informe | {len(_docs_difmonto)} dif-monto | CF dif {(_cf_ctas_total - _cf_inf_total):,.2f}")

    # --- Escritura de la hoja ---
    ws_conc = wb.create_sheet("Conciliacion_ITBMS")
    _c_azul_osc = PatternFill("solid", fgColor="1F4E79")
    _c_azul_med = PatternFill("solid", fgColor="B4C6E7")
    _c_azul_cla = PatternFill("solid", fgColor="D9E2F3")
    _c_verde = PatternFill("solid", fgColor="92D050")
    _c_rojo = PatternFill("solid", fgColor="FF6B6B")
    _c_naranja = PatternFill("solid", fgColor="FFC000")
    _f_blanco = Font(bold=True, color="FFFFFF")
    ws_conc.column_dimensions['A'].width = 14
    ws_conc.column_dimensions['B'].width = 52
    for _cl in 'CDEF':
        ws_conc.column_dimensions[_cl].width = 16
    ws_conc.column_dimensions['G'].width = 40

    def _titulo(r, texto):
        ws_conc.merge_cells(f'A{r}:G{r}')
        ws_conc[f'A{r}'] = texto
        ws_conc[f'A{r}'].font = _f_blanco
        ws_conc[f'A{r}'].fill = _c_azul_osc
        return r + 1

    def _linea(r, label, valor, formula=None, bold=False, fill=None):
        ws_conc[f'B{r}'] = label
        if formula:
            ws_conc[f'C{r}'] = formula
        else:
            ws_conc[f'C{r}'] = valor
        ws_conc[f'C{r}'].number_format = NUMBER_FORMAT
        if bold:
            ws_conc[f'B{r}'].font = Font(bold=True)
            ws_conc[f'C{r}'].font = Font(bold=True)
        if fill:
            ws_conc[f'B{r}'].fill = fill
            ws_conc[f'C{r}'].fill = fill
        return r + 1

    _r = _titulo(1, f"CONCILIACION ITBMS {BUKRS} - Informe de Compras vs Cuentas Contables")
    _r += 1

    # Panel A - semaforo credito
    _r = _titulo(_r, "A. CREDITO FISCAL - RESUMEN")
    _r = _linea(_r, "ITBMS segun Informe_Compras (formula viva)", None,
                formula='=SUMIFS(Informe_Compras!K:K,Informe_Compras!N:N,"S")')
    _r = _linea(_r, "(+) ITBMS POS/MPOS contabilizado no incluido en informe", _mpos_total - _mpos_inf_total)
    _r = _linea(_r, f"(+) Asientos manuales sin indicador ({len(_manuales)} lineas con N en Informe_Compras)", _manual_total)
    _r = _linea(_r, "(=) Total informe ajustado", _inf_total + _mpos_total - _mpos_inf_total + _manual_total, bold=True)
    _r = _linea(_r, "ITBMS contabilizado S2561010TP+S2562010TP+S2556401TP (formula viva)", None,
                formula=('=SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2561010TP",Resumen_Cuentas_ITBMS!B:B)'
                         '+SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2562010TP",Resumen_Cuentas_ITBMS!B:B)'
                         '+SUMIF(Resumen_Cuentas_ITBMS!A:A,"S2556401TP",Resumen_Cuentas_ITBMS!B:B)'))
    _estado_ok = abs(_gap) <= TOL_CONC
    _r = _linea(_r, "GAP (contabilizado - informe ajustado)", _gap, bold=True,
                fill=(_c_verde if _estado_ok else _c_rojo))
    ws_conc[f'D{_r-1}'] = "CUADRADO" if _estado_ok else "REVISAR"
    ws_conc[f'D{_r-1}'].font = Font(bold=True)
    ws_conc[f'D{_r-1}'].fill = _c_verde if _estado_ok else _c_rojo
    _r += 1

    # Panel B - categorias
    _r = _titulo(_r, "B. CATEGORIAS DE CONCILIACION")
    _r = _linea(_r, f"Docs conciliados 1-a-1 al centavo ({len(_docs_match)} docs)", _match_total)
    _r = _linea(_r, f"Creditos Fiscales aduana - contabilizado S2556401TP ({(_huerf['Categoria']=='CREDITO_FISCAL').sum()} lineas)", _cf_ctas_total)
    _r = _linea(_r, "Creditos Fiscales aduana - en Informe_Compras", _cf_inf_total)
    _r = _linea(_r, "   Diferencia CF (debe ser 0)", _cf_ctas_total - _cf_inf_total,
                fill=(None if abs(_cf_ctas_total - _cf_inf_total) <= TOL_CONC else _c_rojo))
    _r = _linea(_r, f"ITBMS POS/MPOS contabilizado ({(_huerf['Categoria']=='POS_MPOS').sum()} lineas S2562010TP)", _mpos_total)
    _r = _linea(_r, "ITBMS POS/MPOS en informe (fila CAJA I3)", _mpos_inf_total)
    _r = _linea(_r, "   Diferencia MPOS (debe ser 0)", _mpos_total - _mpos_inf_total,
                fill=(None if abs(_mpos_total - _mpos_inf_total) <= TOL_CONC else _c_rojo))
    _r += 1

    # Panel C - partidas abiertas
    _r = _titulo(_r, f"C. PARTIDAS ABIERTAS - EL GAP EN DETALLE "
                     f"({len(_abiertas)} contabilizadas sin informe / {len(_docs_solo_inf)} en informe sin contabilizar / {len(_docs_difmonto)} con diferencia)")
    _hdrs = ['Origen', 'Documento', 'Cuenta', 'Importe ctas', 'Importe informe', 'Dif', 'Texto / Proveedor']
    for _j, _h in enumerate(_hdrs):
        _cell = ws_conc.cell(row=_r, column=_j + 1, value=_h)
        _cell.font = Font(bold=True)
        _cell.fill = _c_azul_med
    _r += 1
    if len(_abiertas) == 0 and not _docs_solo_inf and not _docs_difmonto:
        ws_conc[f'B{_r}'] = "(sin partidas abiertas - conciliacion completa)"
        ws_conc[f'B{_r}'].fill = _c_verde
        _r += 1
    for _, _a in _abiertas.iterrows():
        _vals = ['CONTAB. SIN INFORME', _a['No_doc'], _a['Cuenta'], float(_a['Importe_en_ML']), None,
                 float(_a['Importe_en_ML']), str(_a.get('Texto', '') or _a.get('Nombre_1', ''))[:60]]
        for _j, _v in enumerate(_vals):
            _cell = ws_conc.cell(row=_r, column=_j + 1, value=_v)
            if _j in (3, 4, 5):
                _cell.number_format = NUMBER_FORMAT
            _cell.fill = _c_naranja if _j == 0 else _c_azul_cla
        _r += 1
    for _d in sorted(_docs_solo_inf):
        _v_inf = float(_conc.loc[_d, 'Informe'])
        _nom = _inf.loc[_inf['__doc'] == _d, 'NOMBRE_RAZON_SOCIAL']
        _vals = ['INFORME SIN CONTAB.', _d, '', None, _v_inf, -_v_inf,
                 str(_nom.iloc[0]) if len(_nom) else '']
        for _j, _v in enumerate(_vals):
            _cell = ws_conc.cell(row=_r, column=_j + 1, value=_v)
            if _j in (3, 4, 5):
                _cell.number_format = NUMBER_FORMAT
            _cell.fill = _c_naranja if _j == 0 else _c_azul_cla
        _r += 1
    for _d in sorted(_docs_difmonto):
        _vals = ['DIFERENCIA MONTO', _d, '', float(_conc.loc[_d, 'Contabilizado']),
                 float(_conc.loc[_d, 'Informe']), float(_conc.loc[_d, 'Dif']), '']
        for _j, _v in enumerate(_vals):
            _cell = ws_conc.cell(row=_r, column=_j + 1, value=_v)
            if _j in (3, 4, 5):
                _cell.number_format = NUMBER_FORMAT
            _cell.fill = _c_rojo if _j == 0 else _c_azul_cla
        _r += 1
    _r += 1

    # Panel D - debito
    _r = _titulo(_r, "D. DEBITO FISCAL - S2563010TP vs FORMULARIO")
    _deb_por_ind = _deb.groupby(_deb['II'].fillna('(sin)').astype(str))['Importe_en_ML'].sum()
    _r = _linea(_r, "Debito calculado formulario (formula viva)", None, formula='=ITBMS_CN!' + CELDA_DEBITO)
    _r = _linea(_r, "Debito contabilizado S2563010TP sin reclasif. (valor del mes)",
                float(-_deb['Importe_en_ML'].sum()), bold=True)
    for _ind, _v in _deb_por_ind.items():
        _r = _linea(_r, f"   S2563010TP indicador {_ind}", float(_v))
    _r = _linea(_r, "Plug redondeo 7% del formulario (formula viva)", None, formula='=ITBMS_CN!' + CELDA_PLUG7)
    ws_conc[f'D{_r-1}'] = f"alerta si |plug| > {TOL_PLUG:,.0f}"
    _r = _linea(_r, "Plug redondeo 10% del formulario (formula viva)", None, formula='=ITBMS_CN!' + CELDA_PLUG10)
    ws_conc[f'D{_r-1}'] = f"alerta si |plug| > {TOL_PLUG:,.0f}"
    _r += 1

    # Panel E - listados completos
    _r = _titulo(_r, f"E. LISTADO COMPLETO - DOCS CONCILIADOS 1-A-1 ({len(_docs_match)} docs)")
    for _j, _h in enumerate(['', 'Documento', '', 'Importe ctas', 'Importe informe', 'Dif']):
        if _h:
            _cell = ws_conc.cell(row=_r, column=_j + 1, value=_h)
            _cell.font = Font(bold=True)
            _cell.fill = _c_azul_med
    _r += 1
    for _d in sorted(_docs_match):
        ws_conc.cell(row=_r, column=2, value=_d)
        ws_conc.cell(row=_r, column=4, value=float(_conc.loc[_d, 'Contabilizado'])).number_format = NUMBER_FORMAT
        ws_conc.cell(row=_r, column=5, value=float(_conc.loc[_d, 'Informe'])).number_format = NUMBER_FORMAT
        ws_conc.cell(row=_r, column=6, value=float(_conc.loc[_d, 'Dif'])).number_format = NUMBER_FORMAT
        _r += 1
    _r += 1

    _deb_atip = _deb[~_deb['II'].fillna('').astype(str).isin(['C4', 'C5'])]
    _r = _titulo(_r, f"F. DEBITO - LINEAS ATIPICAS S2563010TP (indicador distinto de C4/C5: {len(_deb_atip)} "
                     f"de {len(_deb)} lineas; detalle completo del mes en Cuentas_ITBMS_2)")
    for _j, _h in enumerate(['', 'Documento', 'Indicador', 'Importe', '', '', 'Texto']):
        if _h:
            _cell = ws_conc.cell(row=_r, column=_j + 1, value=_h)
            _cell.font = Font(bold=True)
            _cell.fill = _c_azul_med
    _r += 1
    if len(_deb_atip) == 0:
        ws_conc[f'B{_r}'] = "(sin lineas atipicas - todo el debito del mes lleva indicador C4/C5)"
        ws_conc[f'B{_r}'].fill = _c_verde
        _r += 1
    for _, _l in _deb_atip.iterrows():
        ws_conc.cell(row=_r, column=2, value=str(_l['No_doc']))
        ws_conc.cell(row=_r, column=3, value=str(_l['II']) if pd.notna(_l['II']) else '(sin)')
        ws_conc.cell(row=_r, column=4, value=float(_l['Importe_en_ML'])).number_format = NUMBER_FORMAT
        ws_conc.cell(row=_r, column=7, value=str(_l.get('Texto', ''))[:60])
        _r += 1

    ws_conc.sheet_view.showGridLines = False
    print(f"Conciliacion_ITBMS: hoja generada ({_r} filas)")
    update_status('RUNNING', 'Conciliacion ITBMS built', 79)

    # ============================================================================
    # Sheet 6: Informe_Compras
    # ============================================================================
    # ============================================================================
    # v3.10 - Resumen_Cuentas_ITBMS: cuentas vs lo incluido en el formulario
    # ============================================================================
    # Por cada cuenta de credito: saldo contabilizado (col B, ya existente),
    # lo que esta representado en el Informe_Compras, los asientos manuales
    # marcados con S (formula viva), la diferencia y una nota con el motivo.
    _rs_cat = pd.Series('INFORME', index=_cred.index)
    _rs_cat.loc[_huerf.index] = _huerf['Categoria']
    if abs(_mpos_inf_total) < 0.005:
        _rs_cat = _rs_cat.replace({'POS_MPOS': 'POS_SIN_INFORME'})
    # Lineas I3 que el informe trae agrupadas por texto (filas Cuentas_ITBMS_I3): estan en el informe
    _rs_i3_inf = float(_inf.loc[_inf_estado == 'Cuentas_ITBMS_I3', 'ITBMS'].fillna(0).sum())
    _rs_i3_idx = _huerf.index[(_huerf['Categoria'] == 'ABIERTA')
                              & (_huerf['II'].fillna('').astype(str).str.strip() == 'I3')]
    if len(_rs_i3_idx) and abs(float(_huerf.loc[_rs_i3_idx, 'Importe_en_ML'].sum()) - _rs_i3_inf) < 0.01:
        _rs_cat.loc[_rs_i3_idx] = 'INFORME'
    _rs_en_inf = _rs_cat.isin(['INFORME', 'POS_MPOS', 'CREDITO_FISCAL'])
    _rs_hdr = ['Incluido desde Informe_Compras', 'Asientos manuales marcados con S',
               'Total incluido en el formulario', 'Diferencia (cuenta - incluido)', 'Nota: por que la diferencia']
    for _rs_hr in (3, 12):
        for _j, _h in enumerate(_rs_hdr, start=3):
            _cell = ws_resumen.cell(row=_rs_hr, column=_j, value=_h)
            _cell.font = Font(bold=True)
            _cell.alignment = Alignment(wrap_text=True, vertical='center')
    for _cl, _w in zip('BCDEFG', (22, 24, 22, 22, 22, 110)):
        ws_resumen.column_dimensions[_cl].width = _w
    for _rs_r in range(4, 20):
        _rs_cta = ws_resumen.cell(row=_rs_r, column=1).value
        if _rs_cta not in _CTAS_CRED:
            if _rs_cta in ('S2563010TP', 'S2563050T0'):
                ws_resumen.cell(row=_rs_r, column=7, value="Cuenta de debito / variacion: no forma parte del credito fiscal.")
            continue
        _rs_l = _cred[_cred['Cuenta'] == _rs_cta]
        _rs_inf = float(_rs_l.loc[_rs_en_inf.loc[_rs_l.index], 'Importe_en_ML'].sum())
        ws_resumen.cell(row=_rs_r, column=3, value=round(_rs_inf, 2)).number_format = NUMBER_FORMAT
        ws_resumen.cell(row=_rs_r, column=4, value=(f'=SUMIFS(Informe_Compras!K:K,Informe_Compras!M:M,"Asiento_Manual",'
                                 f'Informe_Compras!N:N,"S",Informe_Compras!O:O,"*"&A{_rs_r}&"*")')).number_format = NUMBER_FORMAT
        ws_resumen.cell(row=_rs_r, column=5, value=f'=C{_rs_r}+D{_rs_r}').number_format = NUMBER_FORMAT
        ws_resumen.cell(row=_rs_r, column=6, value=f'=B{_rs_r}-E{_rs_r}').number_format = NUMBER_FORMAT
        _rs_partes = []
        _rs_m = _rs_l[_rs_cat.loc[_rs_l.index] == 'ASIENTO_MANUAL']
        if len(_rs_m):
            _rs_top = _rs_m.assign(_abs=_rs_m['Importe_en_ML'].abs()).sort_values('_abs', ascending=False).head(3)
            _rs_det = "; ".join(f"{_x['No_doc']} {str(_x.get('Texto', ''))[:28]} {float(_x['Importe_en_ML']):,.2f}"
                                for _, _x in _rs_top.iterrows())
            _rs_partes.append(f"{len(_rs_m)} asientos manuales sin indicador por {float(_rs_m['Importe_en_ML'].sum()):,.2f} "
                              f"(filas Asiento_Manual del Informe_Compras; cuentan solo las marcadas con S). Mayores: {_rs_det}")
        _rs_a = _rs_l[_rs_cat.loc[_rs_l.index] == 'ABIERTA']
        if len(_rs_a):
            _rs_partes.append(f"{len(_rs_a)} lineas con indicador sin documento en el informe por "
                              f"{float(_rs_a['Importe_en_ML'].sum()):,.2f} (ver Conciliacion_ITBMS, panel C)")
        _rs_p = _rs_l[_rs_cat.loc[_rs_l.index] == 'POS_SIN_INFORME']
        if len(_rs_p):
            _rs_partes.append(f"ITBMS POS/MPOS no incluido en el informe por {float(_rs_p['Importe_en_ML'].sum()):,.2f}")
        _rs_dm = [_dd for _dd in _docs_difmonto if _dd in set(_rs_l['No_doc'])]
        if _rs_dm:
            _rs_partes.append(f"{len(_rs_dm)} documentos con monto distinto entre cuenta e informe (ver Conciliacion_ITBMS)")
        _cell = ws_resumen.cell(row=_rs_r, column=7,
                                value=(" | ".join(_rs_partes) if _rs_partes
                                       else "Sin diferencia: todo lo contabilizado esta en el Informe_Compras."))
        _cell.alignment = Alignment(wrap_text=True, vertical='top')
    ws_resumen['A20'] = "TOTAL CREDITO (S2561010TP + S2562010TP + S2556401TP)"
    ws_resumen['A20'].font = Font(bold=True)
    for _j, _cl in enumerate('BCDEF', start=2):
        _cell = ws_resumen.cell(row=20, column=_j,
                                value=(f'=SUMIF($A$4:$A$19,"S2561010TP",{_cl}$4:{_cl}$19)'
                                       f'+SUMIF($A$4:$A$19,"S2562010TP",{_cl}$4:{_cl}$19)'
                                       f'+SUMIF($A$4:$A$19,"S2556401TP",{_cl}$4:{_cl}$19)'))
        _cell.number_format = NUMBER_FORMAT
        _cell.font = Font(bold=True)
    ws_resumen['G20'] = ("Columna C = saldo de las lineas de la cuenta cuyo documento esta en el Informe_Compras "
                         "(incluye la fila POS/MPOS y los creditos de aduana). El credito del formulario se calcula con el ITBMS del informe.")
    ws_resumen['G20'].alignment = Alignment(wrap_text=True, vertical='top')

    ws_informe = wb.create_sheet("Informe_Compras")
    write_dataframe_to_sheet(ws_informe, pdf_informe_compras)
    informe_data_rows = len(pdf_informe_compras) + 1

    # v3.11: columna N "Suma" (S/N) con lista desplegable; filas con N en gris
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.comments import Comment
    ws_informe['N1'] = "Suma (S/N)"
    ws_informe['N1'].comment = Comment(
        "S = la fila suma en el formulario, el resumen y la conciliacion. "
        "N = queda visible pero no suma. Cambie el valor para incluir o excluir el documento.", "InServicios")
    _dv_suma = DataValidation(type="list", formula1='"S,N"', allow_blank=False, showDropDown=False)
    _dv_suma.error = "Escriba S o N"
    _dv_suma.errorTitle = "Suma"
    ws_informe.add_data_validation(_dv_suma)
    _dv_suma.add(f"N2:N{informe_data_rows}")
    _suma_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    for _r in range(2, informe_data_rows + 1):
        _cell = ws_informe.cell(row=_r, column=14)
        _cell.fill = _suma_fill
        _cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_informe.conditional_formatting.add(
        f"A2:M{informe_data_rows}",
        FormulaRule(formula=['$N2="N"'], font=Font(color="808080", italic=True),
                    fill=PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")))
    ws_informe.conditional_formatting.add(
        f"O2:O{informe_data_rows}",
        FormulaRule(formula=['LEFT($O2,7)="REVISAR"'], font=Font(color="9C0006", bold=True),
                    fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")))
    ws_informe.column_dimensions['N'].width = 11
    ws_informe.column_dimensions['O'].width = 60

    # Pivot by INDICADOR (right side)
    pivot_header_fill = PatternFill(start_color="DAEEF3", end_color="DAEEF3", fill_type="solid")
    ws_informe['P6'] = "Row Labels"
    ws_informe['P6'].font = Font(bold=True)
    ws_informe['P6'].fill = pivot_header_fill
    ws_informe['Q6'] = "Sum of MONTO"
    ws_informe['Q6'].font = Font(bold=True)
    ws_informe['Q6'].fill = pivot_header_fill
    ws_informe['R6'] = "ITBMS 7%"
    ws_informe['R6'].font = Font(bold=True)

    indicadores = ['I0', 'I1', 'I2', 'I3', 'I4', 'IA', 'IB', 'IC', 'ID', 'J6']
    pivot_row = 7
    for indicador in indicadores:
        ws_informe.cell(row=pivot_row, column=16, value=indicador)
        ws_informe.cell(row=pivot_row, column=17, value=f'=SUMIFS($J$2:$J${informe_data_rows},$H$2:$H${informe_data_rows},"{indicador}",$N$2:$N${informe_data_rows},"S")')
        ws_informe.cell(row=pivot_row, column=17).number_format = NUMBER_FORMAT
        ws_informe.cell(row=pivot_row, column=18, value=f"=Q{pivot_row}*0.07")
        ws_informe.cell(row=pivot_row, column=18).number_format = NUMBER_FORMAT
        pivot_row += 1
    ws_informe.cell(row=pivot_row, column=16, value="Grand Total")
    ws_informe.cell(row=pivot_row, column=16).font = Font(bold=True)
    ws_informe.cell(row=pivot_row, column=17, value=f"=SUM(Q7:Q{pivot_row-1})")
    ws_informe.cell(row=pivot_row, column=17).font = Font(bold=True)
    ws_informe.cell(row=pivot_row, column=17).number_format = NUMBER_FORMAT
    ws_informe.cell(row=pivot_row, column=18, value=f"=SUM(R7:R{pivot_row-1})")
    ws_informe.cell(row=pivot_row, column=18).font = Font(bold=True)
    ws_informe.cell(row=pivot_row, column=18).number_format = NUMBER_FORMAT

    # Second pivot by TIPO
    ws_informe['P18'] = "No documento"
    ws_informe['P19'] = "(Multiple Items)"
    ws_informe['P22'] = "Row Labels"
    ws_informe['P22'].font = Font(bold=True)
    ws_informe['P22'].fill = pivot_header_fill
    ws_informe['Q22'] = "Sum of MONTO"
    ws_informe['Q22'].font = Font(bold=True)
    ws_informe['Q22'].fill = pivot_header_fill
    ws_informe['R22'] = "Sum of ITBMS"
    ws_informe['R22'].font = Font(bold=True)
    ws_informe['R22'].fill = pivot_header_fill
    ws_informe['S22'] = "ITBMS 7%"
    ws_informe['S22'].font = Font(bold=True)

    tipos = ['E', 'J', 'N']
    pivot_row = 23
    for tipo in tipos:
        ws_informe.cell(row=pivot_row, column=16, value=tipo)
        ws_informe.cell(row=pivot_row, column=17, value=f'=SUMIFS($J$2:$J${informe_data_rows},$A$2:$A${informe_data_rows},"{tipo}",$N$2:$N${informe_data_rows},"S")')
        ws_informe.cell(row=pivot_row, column=17).number_format = NUMBER_FORMAT
        ws_informe.cell(row=pivot_row, column=18, value=f'=SUMIFS($K$2:$K${informe_data_rows},$A$2:$A${informe_data_rows},"{tipo}",$N$2:$N${informe_data_rows},"S")')
        ws_informe.cell(row=pivot_row, column=18).number_format = NUMBER_FORMAT
        ws_informe.cell(row=pivot_row, column=19, value=f"=Q{pivot_row}*0.07")
        ws_informe.cell(row=pivot_row, column=19).number_format = NUMBER_FORMAT
        pivot_row += 1
    ws_informe.cell(row=pivot_row, column=16, value="Grand Total")
    ws_informe.cell(row=pivot_row, column=16).font = Font(bold=True)
    ws_informe.cell(row=pivot_row, column=17, value=f"=SUM(Q23:Q{pivot_row-1})")
    ws_informe.cell(row=pivot_row, column=17).font = Font(bold=True)
    ws_informe.cell(row=pivot_row, column=17).number_format = NUMBER_FORMAT
    ws_informe.cell(row=pivot_row, column=18, value=f"=SUM(R23:R{pivot_row-1})")
    ws_informe.cell(row=pivot_row, column=18).font = Font(bold=True)
    ws_informe.cell(row=pivot_row, column=18).number_format = NUMBER_FORMAT
    ws_informe.cell(row=pivot_row, column=19, value=f"=SUM(S23:S{pivot_row-1})")
    ws_informe.cell(row=pivot_row, column=19).font = Font(bold=True)
    ws_informe.cell(row=pivot_row, column=19).number_format = NUMBER_FORMAT
    ws_informe.column_dimensions['O'].width = 12
    ws_informe.column_dimensions['P'].width = 12
    ws_informe.column_dimensions['Q'].width = 18
    ws_informe.column_dimensions['R'].width = 15
    ws_informe.column_dimensions['S'].width = 15

    # ============================================================================
    # Sheet 7: Mezcladores (VBRP/VBRK/MARA query result)
    # ============================================================================
    ws_mezc = wb.create_sheet("Mezcladores")
    # v3.7: hoja oculta - es el extracto de VENTAS del PRDHA de mezcladores
    # (todas las ventas del producto, gravadas o no); la casilla 11 usa solo la
    # porcion C4 de S411501CT0 (F.01). La diferencia entre ambas es normal
    # (ventas exentas/NC del producto) y confundia al cliente. Se conserva
    # oculta para auditoria (clic derecho > Mostrar).
    ws_mezc.sheet_state = 'hidden'
    ws_mezc['A1'] = 'Valor_Neto'
    ws_mezc['A1'].font = Font(bold=True)
    if len(df_mezcladores) > 0:
        ws_mezc['A2'] = 'Total'
        ws_mezc['B1'] = 'Valor_Neto'
        ws_mezc['B1'].font = Font(bold=True)
        ws_mezc['B2'] = mezcladores_valor_neto
        ws_mezc['B2'].number_format = '#,##0.00'
        # Also write detail rows
        ws_mezc['A4'] = 'PRDHA'
        ws_mezc['B4'] = 'Cantidad'
        ws_mezc['C4'] = 'Valor_Neto'
        ws_mezc['D4'] = 'Costos_Internos'
        for hdr_cell in ['A4', 'B4', 'C4', 'D4']:
            ws_mezc[hdr_cell].font = Font(bold=True)
        for idx, row in df_mezcladores.iterrows():
            r = 5 + idx
            ws_mezc.cell(row=r, column=1, value=row['PRDHA'])
            ws_mezc.cell(row=r, column=2, value=row['Cantidad'])
            ws_mezc.cell(row=r, column=3, value=row['Valor_Neto'])
            ws_mezc.cell(row=r, column=4, value=row['Costos_Internos'])
            ws_mezc.cell(row=r, column=3).number_format = '#,##0.00'
            ws_mezc.cell(row=r, column=4).number_format = '#,##0.00'
    else:
        ws_mezc['B1'] = 'Valor_Neto'
        ws_mezc['B1'].font = Font(bold=True)
        ws_mezc['A2'] = 'No data'
        ws_mezc['B2'] = 0

    # ============================================================================
    # Sheet 8: Documentacion
    # ============================================================================
    ws_docs = wb.create_sheet("Documentacion")

    ws_docs['A1'] = "DOCUMENTACION DEL REPORTE ITBMS"
    ws_docs['A1'].font = Font(bold=True, size=14)
    ws_docs.merge_cells('A1:G1')

    ws_docs['A3'] = "GENERADO POR PYTHON + SAP JCo (RFC_READ_TABLE) - v3.0 Full Databricks Logic"
    ws_docs['A3'].font = Font(bold=True, size=12)

    ws_docs['A5'] = "PARAMETROS DEL REPORTE:"
    ws_docs['A5'].font = Font(bold=True)
    ws_docs['A6'] = f"  Sociedad: {BUKRS}"
    ws_docs['A7'] = f"  Periodo: {MONTH_NAME} {REPORT_YEAR}"
    ws_docs['A8'] = f"  Ano Fiscal SAP: {GJAHR}"
    ws_docs['A9'] = f"  Mes Contable (MONAT): {MONAT}"
    ws_docs['A10'] = f"  Fecha de generacion: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"

    ws_docs['A12'] = "FLUJO DE DATOS Y ESTRUCTURA:"
    ws_docs['A12'].font = Font(bold=True, size=12)

    ws_docs['A14'] = "1. F.01 - Saldos de Cuentas G/L"
    ws_docs['A14'].font = Font(bold=True)
    ws_docs['B15'] = "Fuente: SAP BSIS + BSAS"
    ws_docs['B16'] = f"Registros: {len(pdf_f01)}"

    ws_docs['A18'] = "2. Cuentas_ITBMS - Detalle S2561010TP, S2562010TP"
    ws_docs['A18'].font = Font(bold=True)
    ws_docs['B19'] = "Fuente: SAP BSEG + BKPF + LFA1"
    ws_docs['B20'] = f"Registros: {len(pdf_cuentas_itbms)}"

    ws_docs['A22'] = "3. Cuentas_ITBMS_2 - Detalle S2556401TP, S2563010TP, S2563050T0"
    ws_docs['A22'].font = Font(bold=True)
    ws_docs['B23'] = f"Registros: {len(pdf_cuentas_itbms_2)}"

    ws_docs['A25'] = "4. Resumen_Cuentas_ITBMS - Pivot por cuenta"
    ws_docs['A25'].font = Font(bold=True)
    ws_docs['B26'] = f"Cuentas: {len(pdf_resumen)}"

    ws_docs['A28'] = "5. Informe_Compras - INFORME 43 v4.8"
    ws_docs['A28'].font = Font(bold=True)
    ws_docs['B29'] = "Fuente: Logica completa INFORME 43 DE COMPRAS v4.8"
    ws_docs['B30'] = "Incluye: BSET priority cascade, Estado_Transaccion, Tesoro Nacional,"
    ws_docs['B31'] = "  4000*/4300* manual docs, 3100*/3900* Incluir_Multiple_Tax, Creditos Fiscales"
    ws_docs['B32'] = f"Registros finales: {len(pdf_informe_compras)}"

    ws_docs['A34'] = "INDICADORES DE IMPUESTOS (ITBMS):"
    ws_docs['A34'].font = Font(bold=True, size=12)
    ws_docs['A35'] = "I0/I1/IA = Exentas | I2/IB = Directamente gravadas 7%"
    ws_docs['A36'] = "I3/IC/ID = Gravadas mixtas 7% | I4 = Gravadas exentas | J6 = Empaque agua-malta"

    ws_docs['A38'] = "ITBMS_CN FORMULAS UPDATE (Feb 2026):"
    ws_docs['A38'].font = Font(bold=True, size=12)
    ws_docs['B39'] = "Todas las formulas de INGRESOS ahora vinculadas a F.01"
    ws_docs['B40'] = "Nuevas cuentas: S8131050V0, S411105EV0, S8211113G0, S8211010T0,"
    ws_docs['B41'] = "  S413101AT0, S8213050V0, S9112012T0, S8220200T0, S8213101V0,"
    ws_docs['B42'] = "  S9111183T0, S9111180T0"

    if BUKRS == "DC00":
        ws_docs['A43'] = "INGRESOS DC00 (DCSA) - v3.1 (Ago 2026):"
        ws_docs['A43'].font = Font(bold=True, size=12)
        ws_docs['B43'] = ("Clasificacion por Indicador_Impuestos de F.01: C5=10%, C4=7%, C1=exento, "
                          "vacio=segun cuenta. REGALIA = gastos ITBMS (S6241200TP+S7537400TP) / tasa. "
                          "DIF REDONDEO = plug vs debito contabilizado S2563010TP por indicador. "
                          "Checks en ITBMS_CN filas 40-41 deben dar DIF=0. "
                          "Fila 38 (Devol Cigarrillos) es ENTRADA MANUAL de finanzas. "
                          "v3.8: regla universal - toda cuenta S411* (sin S4119*) / S82* con C5 "
                          "va a 10% y con C4 a 7%; las no listadas salen en filas 11 y 26.")

    ws_docs['A44'] = "HOJAS OCULTAS DE TRAZABILIDAD (Informe_Compras):"
    ws_docs['A44'].font = Font(bold=True, size=12)
    ws_docs['B45'] = "Para mostrar: click derecho en pestana > Mostrar / Unhide"
    ws_docs['B46'] = "Flujo del proceso (mismo que el notebook Databricks original):"
    ws_docs['B47'] = "  1. _Data_Original = registros Normal (BSAK/BSIK) + 4300* (antes de Creditos Fiscales)"
    ws_docs['B48'] = "  2. _Data_Creditos_Fiscales = registros S2556401TP procesados (con Estado_Transaccion)"
    ws_docs['B49'] = "  3. _Combinado_1 = TODOS los registros (incluye EXCLUIR, EXCLUIR_ANULACION,"
    ws_docs['B50'] = "     Creditos_Fiscales_Excluir, Excluir_2000_compensacion) antes del filtro"
    ws_docs['B51'] = "  4. _Informe_Compras_PreI3 = Informe_Compras antes de agregar filas I3 de Cuentas_ITBMS"

    ws_docs.column_dimensions['A'].width = 18
    ws_docs.column_dimensions['B'].width = 70

    # Sheet 8: Preguntas_Dudas
    ws_preguntas = wb.create_sheet("Preguntas_Dudas")
    ws_preguntas['B5'] = "Preguntas:"
    ws_preguntas['B6'] = "- Notas y dudas del reporte van aqui"

    # ============================================================================
    # HIDDEN TRACE SHEETS: process trail for Informe_Compras
    # Replicates the 4-step flow from the original Databricks notebook so the
    # customer can trace how each document arrived at Informe_Compras.
    # All sheets are hidden by default. Customer can right-click the tab bar
    # in Excel > Mostrar / Unhide to inspect.
    # ============================================================================
    def add_hidden_trace_sheet(workbook, sheet_name, df):
        """Append a sheet with df contents, marked hidden."""
        ws = workbook.create_sheet(sheet_name)
        if df is None or len(df) == 0:
            ws['A1'] = f"(Sin registros para {sheet_name} en este periodo)"
            ws.sheet_state = 'hidden'
            return
        write_dataframe_to_sheet(ws, df)
        ws.sheet_state = 'hidden'

    print("\nAdding hidden trace sheets...")
    add_hidden_trace_sheet(wb, "_Data_Original", snap_data_original)
    print(f"  _Data_Original: {len(snap_data_original)} records (hidden)")
    add_hidden_trace_sheet(wb, "_Data_Creditos_Fiscales", snap_creditos_fiscales)
    print(f"  _Data_Creditos_Fiscales: {len(snap_creditos_fiscales)} records (hidden)")
    add_hidden_trace_sheet(wb, "_Combinado_1", snap_combinado_1)
    print(f"  _Combinado_1: {len(snap_combinado_1)} records (hidden)")
    add_hidden_trace_sheet(wb, "_Informe_Compras_PreI3", snap_informe_pre_i3)
    print(f"  _Informe_Compras_PreI3: {len(snap_informe_pre_i3)} records (hidden)")

    # ============================================================================
    # Save workbook
    # ============================================================================
    full_output_path = os.path.join(OUTPUT_DIR, OUTPUT_FILENAME)
    wb.save(full_output_path)

    print(f"\n{'='*70}")
    print(f"REPORTE GENERADO EXITOSAMENTE")
    print(f"{'='*70}")
    print(f"Archivo: {full_output_path}")
    print(f"File exists: {os.path.exists(full_output_path)}")
    print(f"File size: {os.path.getsize(full_output_path) / 1024:.1f} KB")
    print(f"{'='*70}")

    # =============================================================================
    # STEP 29: Summary and Validation
    # =============================================================================
    print("=" * 70)
    print("FINAL REPORT SUMMARY")
    print("=" * 70)
    print(f"Company: {BUKRS}")
    print(f"Period: {MONTH_NAME} {REPORT_YEAR}")
    print(f"Fiscal Year: {GJAHR}")
    print("=" * 70)
    print(f"\nWORKSHEETS:")
    print(f"  1. ITBMS_CN (Formulario DGI con formulas - FULL TEMPLATE)")
    print(f"  2. F.01: {len(pdf_f01):>10} records")
    print(f"  3. Resumen_Cuentas_ITBMS (with SUMIFS formulas)")
    print(f"  4. Cuentas_ITBMS: {len(pdf_cuentas_itbms):>10} records")
    print(f"  5. Cuentas_ITBMS_2: {len(pdf_cuentas_itbms_2):>10} records")
    print(f"  6. Informe_Compras (v4.8): {len(pdf_informe_compras):>10} records")
    print(f"  7. Documentacion")
    print(f"  8. Preguntas_Dudas")
    print("=" * 70)

    print(f"\nVALIDATION:")
    _val_s = pdf_informe_compras[pdf_informe_compras['Suma'] == 'S']
    print(f"  MONTO total (filas con S): {_val_s['MONTO'].sum():>20,.2f}")
    print(f"  ITBMS total (filas con S): {_val_s['ITBMS'].sum():>20,.2f}")

    print(f"\nBy ITBMS Account:")
    for _, row in pdf_resumen.iterrows():
        print(f"  {row['Cuenta']}: {row['Sum_of_Importe_en_ML']:>15,.2f}")

    print(f"\nBy INDICADOR:")
    for _, row in pdf_informe_pivot.iterrows():
        print(f"  {row['INDICADOR']}: MONTO={row['Sum_of_MONTO']:>15,.2f}, ITBMS={row['Sum_of_ITBMS']:>12,.2f}")

    update_status('COMPLETE', f'Report saved: {OUTPUT_FILENAME}', 100)

except Exception as e:
    error_msg = f'{str(e)}\n{traceback.format_exc()}'
    update_status('ERROR', error_msg, 0)
    print(f"ERROR: {error_msg}")
    sys.exit(1)
