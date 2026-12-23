#!/usr/bin/env python
# =============================================================================
# run_compras.py - Reporte de Compras Generator (SAP Direct via JCo)
# InServicios Panama - Auto-triggered from Excel Control Panel
# =============================================================================
# VERSION: 5.5 - Mismas reglas del Informe_Compras de run_itbms v4.3 (Dic 2026)
# - Informe_Compras: columna amarilla N "Suma" (S/N) y columna O "Nota". Las filas
#   con N quedan visibles en gris y no suman. Resumen por indicador (columnas P-R)
#   y hoja txt con formula viva: se recalculan al cambiar S/N.
# - Visibles con N: documentos manuales 04*/4* excluidos por regla, asientos
#   manuales de la cuenta de ITBMS (sin indicador), documentos compensados
#   (ej. accrual de ICO), referencia RECLASIFICACION y manuales "Incluir?" exentos.
# - ITBMS POS/MPOS pasa de I3 a I2, y se agrega la fila "ITBMS POS - ajustes
#   manuales" (referencia IMPUESTO ITBMS). En NP00 los ajustes manuales de
#   S2562010TP van como I3.
# - Documento manual 4xxx con ITBMS cuya tasa por linea no es 7%/10%: base = ITBMS/7%.
# - TESORO NAL + ADUANA en el nombre: siempre Jaime R Sevillano, tipo N.
# - Creditos fiscales de aduana: tasa real (7%/10%) en No_documento, segunda
#   busqueda del proveedor y aviso "proveedor no identificado".
# - config/Asientos_Manuales_Incluir.xlsx y _Excluir.xlsx (opcionales) fijan S/N.
# - Fix: un mes sin creditos fiscales ya no detiene el reporte (df_creditos vacio).
# =============================================================================
# VERSION: 5.4 - Proveedores e indicadores desde ITBMS_Control (Dic 2026)
# - Proveedores e indicadores se leen de las hojas BD_Proveedores y
#   BD_Indicadores de ITBMS_Control.xlsm (misma carpeta). Si no existen se usa
#   config/Proveedores.xlsx como antes. Guardar ITBMS_Control antes de correr.
# - RUC y DV salen de la base cuando el proveedor esta en ella (antes solo el
#   tipo de persona; RUC y DV venian de SAP).
# =============================================================================
# VERSION: 5.3.1 - Memoria de la JVM configurable (Dic 2026)
# - Fix "OutOfMemoryError: Java heap space" tras el cambio a Java 11 (Temurin):
#   la JVM arranca con -Xmx tomado de sap_config.ini [ENVIRONMENT]
#   java_max_heap (por defecto 6g). Unico cambio de esta version.
# =============================================================================
# VERSION: 5.3 - Hoja txt en absolutos (Sep 2026)
# - txt (archivo final DGI) = filas EXACTAS del Informe_Compras final (con I3
#   de caja y MPOS incluidos) con MONTO/ITBMS en valor absoluto - feedback de
#   finanzas: mismos numeros del informe, negativos a positivos.
# =============================================================================
# VERSION: 5.2 - MPOS como I3 + metadata I3 (Sep 2026)
# - Fila 'itbms'/'CAJA' I3 con el ITBMS POS/MPOS (S2562010TP, criterio oficial
#   Ago-2026) - iguala el pivot I3 al INFORME 43 oficial
# - Metadata I3: filas de caja agrupadas por texto SAP, NOMBRE desde texto,
#   Factura='CAJA', doc '0000000007' (pendiente de Abril)
# =============================================================================
# VERSION: 5.1 - Fixes post-corrida (Sep 2026)
# - FIX crash Excel (write_df): en pandas 2.x astype(str) preserva NaN como
#   float y len() revienta. str(v) por elemento (mismo bug que ITBMS/retencion)
# - Pairing 1-a-1 en Creditos Fiscales portado de run_itbms v3.3 (una
#   compensacion 02000* ya no anula multiples facturas del mismo monto)
# =============================================================================
# VERSION: 5.0 - Performance fix (Sep 2026): timeout -> ~15 min
# - BSIS/BSAS filtradas en SAP a las 5 cuentas ITBMS (solo aportan BELNRs al
#   universo; las hojas de cuentas salen de BSEG): ~717K filas/mes -> ~45K
# - BKPF y BSET fuera de la descarga anual (BKPF llego a 2.4M filas del anio
#   fiscal): ahora por lotes de BELNR del universo del reporte
# - Universo BSEG: vendor items + docs de cuentas ITBMS del mes (~47K docs,
#   antes 2.4M -> 8,000+ lotes secuenciales = el timeout)
# - BSEG/BKPF/BSET por lotes con 3 workers paralelos (patron ITBMS);
#   fallback de campos reducidos de BSEG preservado
# =============================================================================
# VERSION: 1.0 - Databricks v4.8 Logic Match
# Generates: Pasos, DATA_original, DATA_Creditos_Fiscales, Combinado_1, txt, Validacion_ITBMS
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
PARAMS_FILE = os.path.join(SCRIPT_DIR, "params.json")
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

_log_fh = open(LOG_FILE, 'w', encoding='utf-8')
sys.stdout = TeeWriter(sys.__stdout__, _log_fh)
sys.stderr = TeeWriter(sys.__stderr__, _log_fh)

def update_status(status, message="", progress=0):
    """Write status file so Excel can poll progress."""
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
        params = json.load(f)

    REPORT_YEAR = str(params.get("report_year", "2025"))
    REPORT_MONTH = str(params.get("report_month", "6"))
    BUKRS = str(params.get("company_code", "NP00"))
    GJAHR = str(params.get("fiscal_year", "2026"))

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

    OUTPUT_FILENAME = f"INFORME_43_DE_COMPRAS_{BUKRS}_{MONTH_NAME}_{REPORT_YEAR}.xlsx"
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

    update_status("RUNNING", "Downloading 8 SAP tables in parallel...", 22)

    def _dl_skat():
        return read_sap_table(destination, "SKAT",
            fields=["SPRAS", "KTOPL", "SAKNR", "TXT20", "TXT50"],
            options=["SPRAS = 'S'"])

    def _dl_lfa1():
        return read_sap_table(destination, "LFA1",
            fields=["LIFNR", "NAME1", "STCD1", "STCD2"])

    def _dl_bsis():
        # v5.0 PERF: bsis solo aporta BELNRs al universo BSEG (las hojas de
        # cuentas salen de BSEG). Filtrada en SAP a las 5 cuentas ITBMS:
        # ~717K filas/mes -> ~45K.
        return read_sap_table(destination, "BSIS",
            fields=["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI", "MONAT",
                    "BUDAT", "SHKZG", "DMBTR", "MWSKZ", "ZUONR",
                    "SGTXT", "AUGBL", "AUGDT", "KOSTL", "AUFNR", "BSCHL", "PSWSL"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND MONAT = '{MONAT}'",
                     f"AND ( HKONT = 'S2561010TP' OR HKONT = 'S2562010TP' OR HKONT = 'S2556401TP' OR HKONT = 'S2563010TP' OR HKONT = 'S2563050T0' )"])

    def _dl_bsas():
        # v5.0 PERF: idem bsis - solo universo, filtrada a las 5 cuentas ITBMS
        return read_sap_table(destination, "BSAS",
            fields=["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI", "MONAT",
                    "BUDAT", "SHKZG", "DMBTR", "MWSKZ"],
            options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND MONAT = '{MONAT}'",
                     f"AND ( HKONT = 'S2561010TP' OR HKONT = 'S2562010TP' OR HKONT = 'S2556401TP' OR HKONT = 'S2563010TP' OR HKONT = 'S2563050T0' )"])

    def _dl_bsak():
        # v3.2: Remove AUGDT filter. Query by BUDAT only.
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

    def _dl_ekko():
        # EKKO: Purchase Order header — needed to resolve LIFNR (vendor) from PO number
        # extracted from Texto_Cabecera of 02000* aduana docs. The mapping
        # PO → LIFNR → LFA1.NAME1 fills in vendor names that don't appear directly on
        # 02000* documents and is also the basis for tax rate detection (AMBEV LUXEMBOURG
        # → 10% ITBMS for liquor imports).
        return read_sap_table(destination, "EKKO",
            fields=["EBELN", "LIFNR", "BSART", "BUKRS"],
            options=[f"BUKRS = '{BUKRS}'"])

    download_specs = {
        'skat': _dl_skat,
        'lfa1': _dl_lfa1,
        'bsis': _dl_bsis,
        'bsas': _dl_bsas,
        'bsak': _dl_bsak,
        'bsik': _dl_bsik,
        'ekko': _dl_ekko,
    }

    parallel_start = time.time()
    results = {}
    parallel_errors = {}
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as executor:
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
    bsis = results['bsis']
    bsas = results['bsas']
    bsak = results['bsak']
    bsik = results['bsik']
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

    # --- Universo de documentos del reporte (v5.0) ---
    # Antes incluia los BELNR de BKPF y BSET del ANIO FISCAL (2.4M docs en
    # Ago-2026 DC00 -> 8,000+ lotes BSEG secuenciales = horas). El universo
    # correcto: vendor items del mes + docs de las 5 cuentas ITBMS del mes.
    all_belnrs = set()
    for df in [bsis, bsas, bsak, bsik]:
        if 'BELNR' in df.columns:
            all_belnrs.update(df['BELNR'].str.strip().unique())
    all_belnrs = sorted([b for b in all_belnrs if b])
    print(f"Documento universe (vendor + cuentas ITBMS): {len(all_belnrs)} BELNRs")

    def _batched_read(table, fields, belnrs, batch_size=300, workers=3, extra_opts=None, tag=""):
        # v5.0: descarga por lotes de BELNR con workers paralelos (patron ITBMS)
        batches = [belnrs[i:i+batch_size] for i in range(0, len(belnrs), batch_size)]
        frames = [None] * len(batches)
        errors = []
        t0 = time.time()

        def _one(ix):
            in_values = " OR ".join([f"BELNR = '{b}'" for b in batches[ix]])
            opts = [f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'"]
            if extra_opts:
                opts += extra_opts
            opts.append(f"AND ( {in_values} )")
            return read_sap_table(destination, table, fields=fields, options=opts)

        with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(_one, ix): ix for ix in range(len(batches))}
            done = 0
            for fut in concurrent.futures.as_completed(futs):
                ix = futs[fut]
                done += 1
                try:
                    frames[ix] = fut.result()
                except Exception as e:
                    errors.append(str(e))
                    frames[ix] = pd.DataFrame()
                if done % 20 == 0:
                    print(f"  {tag} progress: {done}/{len(batches)} batches ({time.time()-t0:.0f}s)")
        out = pd.concat([f for f in frames if f is not None], ignore_index=True) if frames else pd.DataFrame()
        print(f"{tag}: {len(out)} records in {time.time()-t0:.0f}s ({len(batches)} batches; errors: {len(errors)})")
        return out

    update_status("RUNNING", "Downloading BKPF (filtered)...", 60)
    # v5.0: BKPF por lotes del universo (headers de los docs del reporte)
    bkpf = _batched_read("BKPF",
        ["BUKRS", "BELNR", "GJAHR", "BLART", "BUDAT", "BLDAT",
         "XBLNR", "BKTXT", "USNAM", "CPUDT", "MONAT", "AWTYP", "AWKEY"],
        all_belnrs, tag="BKPF")
    if len(bkpf) == 0:
        bkpf = pd.DataFrame(columns=["BUKRS", "BELNR", "GJAHR", "BLART", "BUDAT", "BLDAT",
                                     "XBLNR", "BKTXT", "USNAM", "CPUDT", "MONAT", "AWTYP", "AWKEY"])

    update_status("RUNNING", "Downloading BSET (filtered)...", 62)
    # v5.0: BSET por lotes del universo (antes anio completo ~650K filas)
    bset = _batched_read("BSET",
        ["BUKRS", "BELNR", "GJAHR", "BUZEI", "MWSKZ", "SHKZG", "HWBAS", "HWSTE"],
        all_belnrs, tag="BSET")
    if len(bset) == 0:
        bset = pd.DataFrame(columns=["BUKRS", "BELNR", "GJAHR", "BUZEI", "MWSKZ", "SHKZG", "HWBAS", "HWSTE"])

    # --- BSEG: filtered by document numbers ---
    update_status("RUNNING", "Downloading BSEG (filtered)...", 64)

    # v5.0: primer lote sincrono para detectar campos no soportados; el resto
    # en paralelo con _batched_read (patron ITBMS: 3 workers)
    bseg_errors = []
    bseg_fields = ["BUKRS", "BELNR", "GJAHR", "BUZEI", "HKONT", "SHKZG",
                    "DMBTR", "WRBTR", "MWSKZ", "KOART", "KTOSL", "LIFNR", "ZUONR",
                    "SGTXT", "BSCHL", "KOSTL", "AUFNR", "PSWSL", "SKFBT", "HWBAS",
                    "EBELN"]
    batch_docs = 300
    _first = all_belnrs[:batch_docs]
    _rest = all_belnrs[batch_docs:]
    _first_frames = []
    if _first:
        _in_values = " OR ".join([f"BELNR = '{b}'" for b in _first])
        try:
            _first_frames.append(read_sap_table(destination, "BSEG", fields=bseg_fields,
                options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {_in_values} )"]))
        except Exception as e:
            err_msg = str(e)
            bseg_errors.append(err_msg)
            if "TABLE_WITHOUT_DATA" in err_msg:
                bseg_fields = ["BUKRS", "BELNR", "GJAHR", "BUZEI", "HKONT", "SHKZG",
                                "DMBTR", "MWSKZ", "KOART", "LIFNR", "ZUONR",
                                "SGTXT", "BSCHL", "KOSTL", "AUFNR", "PSWSL"]
                try:
                    _first_frames.append(read_sap_table(destination, "BSEG", fields=bseg_fields,
                        options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {_in_values} )"]))
                    bseg_errors = ["Reduced fields (removed KTOSL/SKFBT/HWBAS/WRBTR/EBELN)"]
                except Exception as e2:
                    bseg_errors.append(f"Reduced fields also failed: {str(e2)}")
    _bseg_rest = _batched_read("BSEG", bseg_fields, _rest, batch_size=batch_docs, tag="BSEG") if _rest else pd.DataFrame()
    bseg = pd.concat(_first_frames + ([_bseg_rest] if len(_bseg_rest) else []), ignore_index=True) if (_first_frames or len(_bseg_rest)) else pd.DataFrame()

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
    if 'AWKEY' in bkpf.columns:
        awkey_belnrs = bkpf['AWKEY'].str[:10].str.strip().unique()
        awkey_belnrs = sorted([b for b in awkey_belnrs if b])
    else:
        awkey_belnrs = []

    rseg_frames = []
    for i in range(0, len(awkey_belnrs), batch_docs):
        batch = awkey_belnrs[i:i+batch_docs]
        in_values = " OR ".join([f"BELNR = '{b}'" for b in batch])
        try:
            chunk = read_sap_table(destination, "RSEG",
                fields=["BELNR", "GJAHR", "BUZEI", "XEKBZ"],
                options=[f"XEKBZ = 'X'", f"AND ( {in_values} )"])
            rseg_frames.append(chunk)
        except Exception as e:
            pass  # RSEG errors are ok
    rseg = pd.concat(rseg_frames, ignore_index=True) if rseg_frames else pd.DataFrame()

    # =============================================================================
    # STEP 5: Data Type Conversions
    # =============================================================================
    print("Converting data types...")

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

    # RSEG
    rseg = to_str_stripped(rseg, ['BELNR', 'GJAHR', 'XEKBZ'])

    # SKAT
    skat = to_str_stripped(skat, ['SAKNR', 'TXT50'])

    # LFA1
    lfa1 = to_str_stripped(lfa1, ['LIFNR', 'NAME1', 'STCD1', 'STCD2'])

    # VBRK/VBRP/MARA
    # (VBRK/VBRP/MARA not needed for Compras report)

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

    update_status('RUNNING', 'Data types converted', 76)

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

    # General keywords (excluding TESORO — handled separately below)
    excluir_cond_general = pd.Series(False, index=base.index)
    other_keywords = [k for k in EXCLUSION_KEYWORDS if k.upper() != 'TESORO']
    for field in ['zuonr', 'XBLNR', 'sgtxt', 'BKTXT', 'Factura']:
        if field in base.columns:
            excluir_cond_general = excluir_cond_general | contains_keywords(base[field], other_keywords)
    if 'NAME1' in base.columns:
        name1_keywords = [k for k in EXCLUSION_KEYWORDS_NAME1 if k.upper() != 'TESORO']
        excluir_cond_general = excluir_cond_general | contains_keywords(base['NAME1'], name1_keywords)

    # TESORO scan (separate, so ADUANA can override)
    tesoro_cond = pd.Series(False, index=base.index)
    for field in ['zuonr', 'XBLNR', 'sgtxt', 'BKTXT', 'Factura', 'NAME1']:
        if field in base.columns:
            tesoro_cond = tesoro_cond | contains_keywords(base[field], ['TESORO'])

    # ADUANA detection
    aduana_present = pd.Series(False, index=base.index)
    for field in ['zuonr', 'XBLNR', 'sgtxt', 'BKTXT', 'Factura', 'NAME1']:
        if field in base.columns:
            aduana_present = aduana_present | contains_keywords(base[field], ['ADUANA'])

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
    #   - 02/200 candidate WITHOUT partner -> 'Incluir?_no_contraparte'
    #     (only if its current state was Excluir?/EXCLUIR_ANULACION/INCLUIR)
    #   - Orphan that is NOT a 02/200 candidate: untouched (stays as it was)
    # =============================================================================
    print("\nApplying 02/200 counterpart-detection rule (1-to-1 pairing)...")

    COUNTERPART_TOL = 0.01

    # CUSTOMER FEEDBACK (Jun 2026, DC00 Caso #6): when a 02/200 doc pairs with a counterpart
    # and the vendor is a known aduana broker, KEEP both rows (override exclusion).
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

    paired_indices = set()
    broker_paired_indices = set()  # broker pairs — keep both in INCLUIR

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

    n_with_partner = len(paired_indices)
    n_broker_kept = len(broker_paired_indices)
    for idx in paired_indices:
        df_data_normal.at[idx, 'Estado_Transaccion'] = 'Excluir_tiene_contraparte'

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
            doc_groups = vendor_lines_4300.groupby(['BUKRS', 'BELNR', 'GJAHR']).groups
            for (bukrs, belnr, gjahr), group_idx in doc_groups.items():
                group_idx = list(group_idx)
                total_itbms = vendor_lines_4300.at[group_idx[0], 'itbms_from_accounts']
                if pd.isna(total_itbms):
                    total_itbms = 0.0

                has_itbms = abs(total_itbms) > 0.005
                if not has_itbms:
                    continue

                n_lines = len(group_idx)

                if n_lines == 1:
                    idx = group_idx[0]
                    vendor_lines_4300.at[idx, 'itbms_linea'] = total_itbms
                    vendor_lines_4300.at[idx, 'indicador_4300'] = 'I2'
                    continue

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
            'ITBMS': vendor_lines_4300['indicador_4300'].values,  # I2 for gravada, I0 for exenta (set by amount-based allocation)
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

    # =============================================================================
    # STEP 23: Creditos Fiscales (S2556401TP) - Databricks v4.1 Logic
    # =============================================================================
    print("\nProcessing Creditos Fiscales (S2556401TP) - v4.1 logic...")

    df_creditos = pd.DataFrame(columns=df_data_original.columns)  # v5.5: mes sin creditos fiscales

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
            if 'ekko' in dir() and len(ekko) > 0 and 'EBELN' in ekko.columns:
                ekko_lookup = ekko.drop_duplicates(subset=['EBELN']).set_index('EBELN')['LIFNR']
                fallback_lifnr = creditos_base['orden_compra'].map(ekko_lookup)
                creditos_base['lifnr_po'] = creditos_base['lifnr_po'].fillna(fallback_lifnr)
                resolved_count = fallback_lifnr.notna().sum()
                print(f"Creditos_Fiscales EKKO fallback: resolved {resolved_count} additional LIFNRs from POs")

            # v5.5: segunda busqueda cuando el texto de cabecera no trae una OC valida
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
                    print(f"Creditos_Fiscales v5.5: {int(_cf_sin.sum())} sin proveedor por texto de cabecera; "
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
            # use 10% ITBMS rate (liquor); all other Creditos_Fiscales aduana docs use 7%.
            # MONTO = ITBMS / rate.
            # Liquor vendors get 10% ITBMS rate (vs 7% default).
            # AMBEV LUXEMBOURG + CERVECERIA NACIONAL DOMINICANA (both cerveza importada with
            # registro de aduana). Customer-confirmed Jun 2026.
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
                # v5.1 FIX (pairing 1-a-1, portado de run_itbms v3.3): cada doc
                # solo puede cancelarse con UN partner. Antes una compensacion
                # 02000* anulaba N facturas del mismo XBLNR/monto (Ago-2026:
                # compras excluia 9 CF vs 7 del ITBMS con la misma data).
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

    _bd_prov = _leer_bd('BD_Proveedores')
    _bd_ind = _leer_bd('BD_Indicadores')
    print(f"Libro de control: {CONTROL_PATH} | BD_Proveedores: {'si' if _bd_prov is not None else 'no'} | BD_Indicadores: {'si' if _bd_ind is not None else 'no'}")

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
    # v5.5 (Finanzas 16-dic-2026): TESORO NAL + ADUANA en el nombre -> siempre Jaime R Sevillano
    _nom_tes = combinado_normal['Nombre'].fillna('').astype(str).str.upper()
    mask_tesoro_rename = mask_tesoro_rename | (_nom_tes.str.contains('TESORO NAL', regex=False)
                                               & _nom_tes.str.contains('ADUANA', regex=False))
    print(f"Tesoro Nacional renamed to Jaime Sevillano: {mask_tesoro_rename.sum()} records")

    # CUSTOMER FEEDBACK (Apr 2026, DC00 Caso G): Manual 4xxx docs with ITBMS > 0 must
    # have their INDICADOR overridden based on the detected tax rate (7% → I2, 10% → IA).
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
        'TIPO': np.where(mask_tesoro_rename, 'N', combinado_normal['Tipo_Persona'].fillna('')),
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

    # Filter: remove exclusion states (matching Databricks)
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
    # "Manual_4xxx_Incluir?" state must be INCLUDED. Only Excluir? stays filtered.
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
    # v5.5 - COLUMNA "Suma" (S/N) Y FILAS QUE VIENEN DE LA CUENTA DE ITBMS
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
        print(f"  v5.5 neteo: doc {_am_d} queda con N (ITBMS {float(_inf_itbms_doc[_am_d]):,.2f}); compensado por {', '.join(_am_c)}")
    if not AM_COMPENSADOS:
        print("  v5.5 neteo: sin documentos compensados en el mes")

    # ---- REGLA: documento manual 04*/4* con referencia RECLASIFICACION -> N
    _es_manual_doc = _inf_doc.str.startswith('04') | _inf_doc.str.startswith('4')
    _es_reclas = df_informe_compras['Factura'].map(_norm_txt).str.startswith('RECLASIF')
    _m = _es_manual_doc & _es_reclas & _inf_norm & (df_informe_compras['Suma'] == 'S')
    df_informe_compras.loc[_m, 'Suma'] = 'N'
    df_informe_compras.loc[_m, 'Nota'] = "Reclasificacion: no se considera (regla Finanzas dic-2026)"
    print(f"  v5.5 regla RECLASIFICACION: {int(_m.sum())} filas con N")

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
    print(f"  v5.5 documentos manuales 04*/4* excluidos por regla, visibles con N: {len(_ex)}")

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
    print(f"  v5.5 asientos manuales de la cuenta visibles con N: {len(_am_rows)} lineas / "
          f"ITBMS {sum(_r['ITBMS'] for _r in _am_rows):,.2f}")

    # ---- NP00: asientos manuales y ajustes POS de S2562010TP van como I3 (casilla 26), como en el oficial
    if BUKRS == 'NP00':
        _m = (df_informe_compras['Estado_Transaccion'].isin(['Asiento_Manual', 'ITBMS_POS_Manual'])
              & df_informe_compras['Nota'].fillna('').astype(str).str.contains('S2562010TP'))
        if _m.any():
            _i3 = df_indicador[df_indicador['CODIGO'] == 'I3']
            df_informe_compras.loc[_m, 'INDICADOR'] = 'I3'
            if len(_i3) > 0:
                df_informe_compras.loc[_m, 'IND'] = int(_i3['Num'].iloc[0])
                df_informe_compras.loc[_m, 'IND2'] = int(_i3['Num2'].iloc[0])
        print(f"  NP00: asientos manuales / POS manual de S2562010TP como I3: {int(_m.sum())} filas")

    # ---- Documento manual 4xxx con ITBMS y tasa por linea distinta de 7% / 10%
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
    print(f"  documentos manuales con ITBMS y tasa por linea distinta de 7%/10%: {_n41} lineas pasadas a I2")

    # ---- Documentos manuales exentos con estado "Incluir?" -> N (Finanzas decide)
    _it_doc41 = pd.to_numeric(df_informe_compras['ITBMS'], errors='coerce').fillna(0.0).abs().groupby(_inf_doc41).transform('sum')
    _m = (df_informe_compras['Estado_Transaccion'].isin(['Manual_4000_Incluir?', 'Manual_4300_Incluir?'])
          & (_it_doc41 <= 0.005) & (df_informe_compras['Suma'] == 'S'))
    df_informe_compras.loc[_m, 'Suma'] = 'N'
    df_informe_compras.loc[_m, 'Nota'] = "Documento manual exento por confirmar (Incluir?): sale con N; Finanzas decide."
    print(f"  documentos manuales exentos 'Incluir?' con N: {int(_m.sum())} filas")

    # ---- Listas opcionales por numero de documento: fijan S o N en cada corrida
    def _leer_lista_docs(_nombre):
        _res = {}
        _ruta = os.path.join(SCRIPT_DIR, "config", _nombre)
        if not os.path.exists(_ruta):
            print(f"  v5.5 {_nombre} no existe (opcional)")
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
            print(f"  v5.5 {_nombre}: {len(_res)} documentos para {BUKRS} / {GJAHR}")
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
        _cf_sin_nom = _cf_m & (_cf_nom41.isin(['', 'nan']) | _cf_nom41.str.upper().str.startswith('TESORO NAL'))
        df_informe_compras.loc[_cf_sin_nom, 'Estado_Transaccion'] = 'Creditos_Fiscales / proveedor no identificado'
        df_informe_compras.loc[_cf_sin_nom, 'Nota'] = ("REVISAR: no se identifico el proveedor (orden de compra invalida en el "
            "texto de cabecera). Se uso la tasa por defecto 7%; si es AMBEV LUXEMBOURG o CERVECERIA NACIONAL DOMINICANA corresponde 10%.")
        print(f"  v5.5 creditos fiscales: {int(_cf_m.sum())} filas; sin proveedor identificado: {int(_cf_sin_nom.sum())}")

    df_informe_compras['Nota'] = df_informe_compras['Nota'].fillna('').astype(str).str.strip(' |')
    print(f"  v5.5 Informe_Compras: {int((df_informe_compras['Suma'] == 'S').sum())} filas con S, "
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
    # STEP 28: Generate Excel File (Databricks-style worksheets)
    # =============================================================================
    update_status('RUNNING', 'Generating Excel file...', 88)
    print("\nGenerating Excel file...")

    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))

    def write_df(ws, df):
        """Write DataFrame to worksheet with formatting."""
        for ci, cn in enumerate(df.columns, 1):
            c = ws.cell(row=1, column=ci, value=cn)
            c.font = header_font
            c.fill = header_fill
            c.alignment = header_alignment
            c.border = thin_border
        for ri, row in enumerate(df.itertuples(index=False), 2):
            for ci, val in enumerate(row, 1):
                c = ws.cell(row=ri, column=ci, value=val)
                c.border = thin_border
        for ci, cn in enumerate(df.columns, 1):
            mx = len(str(cn))
            # v5.1: str(v) por elemento - en pandas 2.x astype(str) preserva
            # los NaN como float y len() crashea (TypeError float has no len)
            for v in df.iloc[:, ci-1].head(100):
                lv = len(str(v))
                if lv > mx:
                    mx = lv
            ws.column_dimensions[get_column_letter(ci)].width = min(mx + 2, 50)
        ws.freeze_panes = "A2"
        if len(df) > 0:
            ws.auto_filter.ref = ws.dimensions

    # ---- Sheet 1: Pasos ----
    ws_pasos = wb.active
    ws_pasos.title = "Pasos"
    pasos_content = f"""INFORME 43 DE COMPRAS - {BUKRS}
Periodo: {DATE_START} a {DATE_END}
Ano Fiscal SAP: {GJAHR}
Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

ESTADOS DE TRANSACCION
================================================================================
INCLUIR                    - Documento normal, incluir en txt
EXCLUIR                    - Excluido por palabra clave
Tarjeta_Credito            - Gastos de tarjeta de credito
Nota_de_Credito            - Factura empieza con NC-
EXCLUIR_ANULACION          - Parte de patron de anulacion (excluir)
INCLUIR_ANULACION          - Parte de patron de anulacion (incluir)
Excluir?                   - Requiere revision manual
Excluir_2000_compensacion  - Tesoro Nacional: par 2000*/3900* compensacion
Incluir_Multiple_Tax       - Doc 3100*/3900* con mwskz='**'
Manual_4000_Incluir        - Doc 4000* con cuentas ITBMS
Manual_4300_Incluir        - Doc 4300* con ITBMS (lineas de BSIK)
Creditos_Fiscales          - Credito fiscal a incluir
Creditos_Fiscales_Excluir  - Credito fiscal excluido
Cuentas_ITBMS_I3           - I3 tax code from Cuentas_ITBMS
ITBMS_POS                  - ITBMS POS/MPOS de la cuenta S2562010TP
ITBMS_POS_Manual           - Ajustes manuales de POS (referencia IMPUESTO ITBMS)
Asiento_Manual             - Asiento de la cuenta de ITBMS sin indicador (sale con N)
Creditos_Fiscales / proveedor no identificado - Revisar proveedor y tasa (7% por defecto)

COLUMNA SUMA (S/N) EN INFORME_COMPRAS
================================================================================
S = la fila suma en el resumen y sale en la hoja txt.
N = la fila queda visible en gris, no suma y no sale en txt.
Al cambiar S/N en la columna N, el resumen y la hoja txt se actualizan solos.
Los cambios hechos en este archivo no pasan al reporte ITBMS ni a una nueva corrida.
"""
    for i, line in enumerate(pasos_content.split('\n'), 1):
        ws_pasos.cell(row=i, column=1, value=line).data_type = 's'  # v5.5: '====' no es formula
    ws_pasos.column_dimensions['A'].width = 100

    # ---- Sheet 2: DATA_original ----
    ws_data = wb.create_sheet("DATA_original")
    write_df(ws_data, df_data_original)
    print(f"  DATA_original: {len(df_data_original)} records")

    # ---- Sheet 3: DATA_Creditos_Fiscales ----
    ws_cred = wb.create_sheet("DATA_Creditos_Fiscales")
    write_df(ws_cred, df_creditos)
    print(f"  DATA_Creditos_Fiscales: {len(df_creditos)} records")

    # ---- Sheet 4: Combinado_1 ----
    ws_comb = wb.create_sheet("Combinado_1")
    df_comb_display = df_combinado_filtered.rename(columns={'ITBMS_AMT': 'ITBMS'}).copy()
    write_df(ws_comb, df_comb_display)
    print(f"  Combinado_1: {len(df_combinado_filtered)} records")

    # ---- Sheet 5: txt / Sheet 6: Informe_Compras ----
    # v5.3 (feedback finanzas): txt es el archivo final para la DGI = filas del
    # Informe_Compras con MONTO e ITBMS en VALOR ABSOLUTO.
    # v5.5: solo las filas con Suma = S, con formula viva (sigue los cambios de S/N).
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import FormulaRule
    ws_txt = wb.create_sheet("txt")
    ws_inf = wb.create_sheet("Informe_Compras")
    _inf_out = df_informe_compras.copy()
    for _c in ('TIPO', 'RUC', 'DV', 'NOMBRE_RAZON_SOCIAL', 'Factura', 'INDICADOR', 'Nota'):
        _inf_out[_c] = _inf_out[_c].map(lambda _v: None if pd.isna(_v) or str(_v).strip() in ('', 'nan', 'None') else _v)
    write_df(ws_inf, _inf_out)
    _fin = len(_inf_out) + 1

    ws_inf['N1'] = "Suma (S/N)"
    ws_inf['N1'].comment = Comment(
        "S = la fila suma en el resumen y sale en la hoja txt. "
        "N = queda visible pero no suma. Cambie el valor para incluir o excluir el documento.", "InServicios")
    _dv_suma = DataValidation(type="list", formula1='"S,N"', allow_blank=False, showDropDown=False)
    _dv_suma.error = "Escriba S o N"
    _dv_suma.errorTitle = "Suma"
    ws_inf.add_data_validation(_dv_suma)
    _dv_suma.add(f"N2:N{_fin}")
    _suma_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    for _r in range(2, _fin + 1):
        _cell = ws_inf.cell(row=_r, column=14)
        _cell.fill = _suma_fill
        _cell.alignment = Alignment(horizontal="center", vertical="center")
        # Auxiliares ocultas: T = filas con S acumuladas; U = posicion de la fila n de txt
        ws_inf.cell(row=_r, column=20, value=f'=N(T{_r-1})+(N{_r}="S")')
        ws_inf.cell(row=_r, column=21, value=f'=IFERROR(MATCH({_r-1},$T$1:$T${_fin},0),0)')
    ws_inf.conditional_formatting.add(
        f"A2:M{_fin}",
        FormulaRule(formula=['$N2="N"'], font=Font(color="808080", italic=True),
                    fill=PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")))
    ws_inf.conditional_formatting.add(
        f"O2:O{_fin}",
        FormulaRule(formula=['LEFT($O2,7)="REVISAR"'], font=Font(color="9C0006", bold=True),
                    fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")))
    ws_inf.column_dimensions['N'].width = 11
    ws_inf.column_dimensions['O'].width = 60
    ws_inf.column_dimensions['T'].hidden = True
    ws_inf.column_dimensions['U'].hidden = True

    # Resumen por indicador (solo filas con S), formula viva
    for _k, _h in enumerate(['Indicador', 'MONTO', 'ITBMS']):
        _c = ws_inf.cell(row=6, column=16 + _k, value=_h)
        _c.font = header_font
        _c.fill = header_fill
    _inds = sorted(set(_inf_out['INDICADOR'].dropna().astype(str)) | {'I0', 'I1', 'I2', 'I3', 'I4', 'I5', 'IA', 'IB', 'IC', 'ID', 'J6'})
    _r = 7
    for _ind in _inds:
        ws_inf.cell(row=_r, column=16, value=_ind)
        for _k, _col in ((17, 'J'), (18, 'K')):
            ws_inf.cell(row=_r, column=_k, value=f'=SUMIFS(${_col}$2:${_col}${_fin},$H$2:$H${_fin},"{_ind}",$N$2:$N${_fin},"S")')
        _r += 1
    ws_inf.cell(row=_r, column=16, value='Aduana (creditos fiscales)')
    for _k, _col in ((17, 'J'), (18, 'K')):
        ws_inf.cell(row=_r, column=_k, value=f'=SUMIFS(${_col}$2:${_col}${_fin},$M$2:$M${_fin},"Creditos_Fiscales*",$N$2:$N${_fin},"S")')
    _r += 1
    ws_inf.cell(row=_r, column=16, value='Total').font = Font(bold=True)
    for _k, _col in ((17, 'Q'), (18, 'R')):
        ws_inf.cell(row=_r, column=_k, value=f'=SUM({_col}7:{_col}{_r-1})').font = Font(bold=True)
    ws_inf.cell(row=_r + 1, column=16, value='Diferencia vs filas con S (debe ser 0)')
    for _k, _col, _t in ((17, 'J', 'Q'), (18, 'K', 'R')):
        ws_inf.cell(row=_r + 1, column=_k, value=f'=ROUND({_t}{_r}-SUMIFS(${_col}$2:${_col}${_fin},$N$2:$N${_fin},"S"),2)')
    for _x in range(7, _r + 2):
        for _k in (17, 18):
            ws_inf.cell(row=_x, column=_k).number_format = '#,##0.00'
    ws_inf.column_dimensions['P'].width = 38
    ws_inf.column_dimensions['Q'].width = 18
    ws_inf.column_dimensions['R'].width = 18
    ws_inf.auto_filter.ref = f"A1:O{_fin}"

    # txt: fila n = n-esima fila con S del informe
    _txt_cols = list(_inf_out.columns[:13])
    write_df(ws_txt, _inf_out[_inf_out['Suma'] == 'S'][_txt_cols].head(100))  # formato y anchos
    for _r in range(2, _fin + 1):
        for _k in range(1, 14):
            _L = get_column_letter(_k)
            _ix = f"INDEX(Informe_Compras!${_L}$1:${_L}${_fin},Informe_Compras!$U{_r})"
            _e = f"ABS({_ix})" if _txt_cols[_k - 1] in ('MONTO', 'ITBMS') else f'IF({_ix}="","",{_ix})'
            _c = ws_txt.cell(row=_r, column=_k, value=f'=IF(Informe_Compras!$U{_r}=0,"",{_e})')
            _c.border = thin_border
    ws_txt.auto_filter.ref = f"A1:M{_fin}"
    wb.calculation.fullCalcOnLoad = True
    _n_s = int((df_informe_compras['Suma'] == 'S').sum())
    print(f"  txt (filas con S, en absolutos): {_n_s} records")
    print(f"  Informe_Compras: {len(df_informe_compras)} records ({_n_s} con S)")

    # ---- Sheet 7: Validacion_ITBMS ----
    # Build validation
    txt_by_doc = df_txt.groupby('Nro documento').agg(
        MONTO=('MONTO', 'sum'),
        ITBMS_txt=('ITBMS_AMT', 'sum'),
        NOMBRE=('NOMBRE O RAZON SOCIAL', 'first'),
        Estado=('Estado_Transaccion', 'first')
    ).reset_index()

    txt_by_doc['ITBMS_7pct'] = txt_by_doc['MONTO'] * 0.07
    txt_by_doc['Diff_7pct'] = txt_by_doc['ITBMS_txt'] - txt_by_doc['ITBMS_7pct']
    txt_by_doc['Status'] = np.where(
        abs(txt_by_doc['ITBMS_txt'] - txt_by_doc['ITBMS_7pct']) < 1.0, 'OK',
        np.where(txt_by_doc['ITBMS_txt'] == 0, 'OK - ITBMS es 0', 'REVISAR')
    )
    txt_by_doc = txt_by_doc.rename(columns={'Nro documento': 'Doc'})
    txt_by_doc = txt_by_doc.sort_values(['Status', 'Doc'])

    ws_val = wb.create_sheet("Validacion_ITBMS")
    write_df(ws_val, txt_by_doc)
    print(f"  Validacion_ITBMS: {len(txt_by_doc)} records")

    # Save
    output_path = os.path.join(OUTPUT_DIR, OUTPUT_FILENAME)
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)

    file_exists = os.path.exists(output_path)
    file_size = os.path.getsize(output_path) / 1024 if file_exists else 0

    print(f"\n{'='*60}")
    print(f"REPORTE DE COMPRAS GENERADO EXITOSAMENTE")
    print(f"{'='*60}")
    print(f"Archivo: {output_path}")
    print(f"File exists: {file_exists}")
    print(f"File size: {file_size:.1f} KB")
    print(f"{'='*60}")

    # =============================================================================
    # STEP 29: Summary
    # =============================================================================
    print(f"\nRESUMEN FINAL")
    print("="*60)
    print(f"DATA_Original:          {len(df_data_original):>8} registros")
    print(f"DATA_Creditos_Fiscales: {len(df_creditos):>8} registros")
    print(f"Combinado_1:            {len(df_combinado_filtered):>8} registros")
    _val_s = df_informe_compras[df_informe_compras['Suma'] == 'S']
    print(f"txt (Final DGI):        {len(_val_s):>8} registros")
    print(f"Informe_Compras:        {len(df_informe_compras):>8} registros")
    print("="*60)

    print(f"\nMONTO total (filas con S): {_val_s['MONTO'].sum():>20,.2f}")
    print(f"ITBMS total (filas con S): {_val_s['ITBMS'].sum():>20,.2f}")

    print(f"\nEstado_Transaccion (filas con S):")
    print(_val_s['Estado_Transaccion'].value_counts().to_string())

    update_status('COMPLETE', f'Report generated: {OUTPUT_FILENAME}', 100)
    os.chdir(original_cwd)

except Exception as e:
    error_msg = traceback.format_exc()
    print(f"\nERROR: {error_msg}")
    update_status('ERROR', str(e)[:200], 0)
    raise
