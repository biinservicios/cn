#!/usr/bin/env python
# =============================================================================
# run_retencion.py - Retention Report 50% ITBMS (SAP Direct via JCo)
# InServicios Panama - Auto-triggered from Excel Control Panel
# =============================================================================
# VERSION: 4.4 - Proveedores desde ITBMS_Control (Dic 2026)
# - RUC/DV/TIPO se leen de la hoja BD_Proveedores de ITBMS_Control.xlsm (misma
#   carpeta). Si no existe se usa config/Proveedores.xlsx como antes.
#   Guardar ITBMS_Control antes de correr. DV numerico se escribe a 2 digitos.
# =============================================================================
# VERSION: 4.3.1 - Memoria de la JVM configurable (Dic 2026)
# - Fix "OutOfMemoryError: Java heap space" tras el cambio a Java 11 (Temurin):
#   la JVM arranca con -Xmx tomado de sap_config.ini [ENVIRONMENT]
#   java_max_heap (por defecto 6g). Unico cambio de esta version.
# =============================================================================
# VERSION: 4.3 - Feedback finanzas Ago-2026 (Sep 2026)
# - Retencion del TXTDGI con SIGNO: las notas de credito van negativas
#   (antes todo positivo; el total neto ahora resta las NC)
# - Referencia con prefijo NC- en notas de credito (formato oficial)
# - RUC/DV/TIPO enriquecidos desde config\Proveedores.xlsx (mismo maestro de
#   run_compras, cruce por nombre): RUC con guiones y DV correcto para DGI
# =============================================================================
# VERSION: 4.2 - Hoja TXTDGI + pairing reversal (Sep 2026)
# - NUEVA hoja TXTDGI con el formato oficial DGI, validada al centavo contra
#   RET_50_DC00_AGOSTO: universo INCLUIR + notas de credito con ITBMS != 0,
#   retencion = ROUND_HALF_UP(|itbms|*0.5) en positivo, indicador = 4
# - Pairing 1-a-1 del hermano del reversal (EXCLUIR_REVERSAL_PAR): el par
#   completo queda fuera del TXTDGI, como en el oficial
# =============================================================================
# VERSION: 4.1 - Fixes post-corrida (Sep 2026)
# - FIX crash Excel: en pandas 2.x astype(str) preserva NaN como float y
#   len() revienta (TypeError float has no len). str(v) por elemento.
# - BKPF por lotes de BELNR del universo (~2.3K docs) en vez del mes completo
#   (~300K docs en DC00): de minutos a segundos.
# =============================================================================
# VERSION: 4.0 - Performance fix (Sep 2026): corrida de horas/cuelgue -> minutos
# - BSIS/BSAS: filtradas en SAP a la cuenta de retencion S2564050T0
#   (antes bajaba ~700K lineas del mes de TODAS las cuentas para usar cientos)
# - BKPF: filtrado al MES (antes anio fiscal completo ~350K filas con paginado
#   ROWSKIPS cuadratico = el cuelgue observado)
# - BSET: por lotes de BELNR del universo del reporte (antes anio completo ~650K)
# - Universo BSEG: solo docs del mes vendor+retencion (antes incluia los BELNR
#   de BKPF y BSET anuales -> miles de llamadas RFC)
# - batch_docs 50 -> 250; RSEG eliminado (se descargaba y nunca se usaba)
# =============================================================================
# VERSION: 1.0 - Databricks Logic Match
# Generates: Retention_Report, Summary worksheets
# =============================================================================
import os
import sys
import json
import time
import traceback
import configparser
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
            w.write(data)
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

    OUTPUT_FILENAME = f"ITBMS_SOP_50PCT_{BUKRS}_{MONTH_NAME}_{REPORT_YEAR}.xlsx"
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
        'REEMBOLSO', 'REMBOLSO', 'VIATICO', 'VIÁTICO', 'LIQUIDACION',
        'ANULACION', 'REVERSION', 'IMPUESTO', 'TESORO', 'PROVISION',
        'LEASIN', 'LEASI', 'LEASE', 'LEASING'
    ]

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
    def read_sap_table(destination, table_name, fields=None, options=None, max_rows=0, batch_size=10000):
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
    # STEP 4: Download SAP Tables
    # =============================================================================
    update_status("RUNNING", "Downloading SKAT...", 18)
    skat = read_sap_table(destination, "SKAT",
        fields=["SPRAS", "KTOPL", "SAKNR", "TXT20", "TXT50"],
        options=["SPRAS = 'S'"])

    update_status("RUNNING", "Downloading LFA1...", 22)
    lfa1 = read_sap_table(destination, "LFA1",
        fields=["LIFNR", "NAME1", "STCD1", "STCD2"])

    update_status("RUNNING", "Downloading BSIS (S2564050T0)...", 28)
    # v4.0 PERF: el reporte solo usa BSIS de la cuenta de retencion S2564050T0
    # (linea ret_bsis). Antes bajaba TODAS las cuentas del mes (~700K filas en
    # DC00) para usar unos cientos. Filtro en SAP: de minutos a segundos.
    bsis = read_sap_table(destination, "BSIS",
        fields=["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI", "MONAT",
                "BUDAT", "SHKZG", "DMBTR", "MWSKZ", "ZUONR",
                "SGTXT", "AUGBL", "AUGDT", "KOSTL", "AUFNR", "BSCHL", "PSWSL"],
        options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND MONAT = '{MONAT}'",
                 f"AND HKONT = 'S2564050T0'"])
    print(f"BSIS S2564050T0 downloaded: {len(bsis)} records")

    update_status("RUNNING", "Downloading BSAS (S2564050T0)...", 34)
    # v4.0 PERF: BSAS solo aporta BELNRs al universo BSEG; acotado a la cuenta
    # de retencion (retenciones ya compensadas del mes).
    bsas = read_sap_table(destination, "BSAS",
        fields=["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI", "MONAT",
                "BUDAT", "SHKZG", "DMBTR", "MWSKZ"],
        options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND MONAT = '{MONAT}'",
                 f"AND HKONT = 'S2564050T0'"])
    print(f"BSAS S2564050T0 downloaded: {len(bsas)} records")

    update_status("RUNNING", "Downloading BSAK...", 40)
    # v3.2: Remove AUGDT filter. Query by BUDAT only.
    # The Databricks data lake BSIK retains items that have since been cleared
    # in live SAP (moved to BSAK with AUGDT in Feb/Mar). To capture these
    # in live SAP, we must query BSAK without AUGDT restriction.
    # BUDAT filter ensures we only get docs posted in the reporting month.
    bsak = read_sap_table(destination, "BSAK",
        fields=["BUKRS", "LIFNR", "ZUONR", "GJAHR", "BELNR", "BUZEI",
                "BUDAT", "AUGDT", "SHKZG", "WAERS", "MWSKZ", "MWSK1", "MWSK2", "MWSK3",
                "SGTXT",
                "DMBTR", "WRBTR", "MWSTS", "SKFBT",
                "DMBT1", "DMBT2", "DMBT3",
                "WRBT1", "WRBT2", "WRBT3", "MWST2", "MWST3"],
        options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'",
                 f"AND BUDAT >= '{DATE_START_SAP}'", f"AND BUDAT <= '{DATE_END_SAP}'"])
    print(f"BSAK downloaded: {len(bsak)} records")

    update_status("RUNNING", "Downloading BSIK...", 46)
    bsik = read_sap_table(destination, "BSIK",
        fields=["BUKRS", "LIFNR", "ZUONR", "GJAHR", "BELNR", "BUZEI",
                "BUDAT", "SHKZG", "WAERS", "MWSKZ", "MWSK1", "MWSK2", "MWSK3",
                "SGTXT",
                "DMBTR", "WRBTR", "MWSTS", "SKFBT",
                "DMBT1", "DMBT2", "DMBT3",
                "WRBT1", "WRBT2", "WRBT3", "MWST2", "MWST3"],
        options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'",
                 f"AND BUDAT >= '{DATE_START_SAP}'", f"AND BUDAT <= '{DATE_END_SAP}'"])
    print(f"BSIK downloaded: {len(bsik)} records")
    print(f"BSAK + BSIK raw total: {len(bsak) + len(bsik)} records")
    print(f"  (Databricks reference: BSAK=960, BSIK=1330, combined deduped=1693)")

    # --- Universo de documentos del reporte (v4.0) ---
    # Antes incluia los BELNR de bkpf y bset ANUALES -> BSEG intentaba bajar
    # cientos de miles de docs en lotes de 50 (miles de llamadas RFC, horas).
    # El universo correcto son los docs del mes: vendor items + retenciones.
    all_belnrs = set()
    for df in [bsis, bsas, bsak, bsik]:
        if 'BELNR' in df.columns:
            all_belnrs.update(df['BELNR'].str.strip().unique())
    all_belnrs = sorted([b for b in all_belnrs if b])
    print(f"Documento universe (vendor + retencion): {len(all_belnrs)} BELNRs")

    batch_docs = 250   # v4.0: 50 -> 250 (menos llamadas RFC; OPTIONS se parte en filas de 72 chars automaticamente)

    update_status("RUNNING", "Downloading BKPF (filtered)...", 52)
    # v4.1 PERF: BKPF por lotes de BELNR del universo del reporte. El BKPF del
    # mes en DC00 son ~300K docs (volumen real de la comercializadora); el
    # reporte solo usa los headers de sus ~2.3K docs.
    bkpf_frames = []
    for i in range(0, len(all_belnrs), batch_docs):
        batch = all_belnrs[i:i+batch_docs]
        in_values = " OR ".join([f"BELNR = '{b}'" for b in batch])
        try:
            chunk = read_sap_table(destination, "BKPF",
                fields=["BUKRS", "BELNR", "GJAHR", "BLART", "BUDAT", "BLDAT",
                        "XBLNR", "BKTXT", "USNAM", "CPUDT", "MONAT", "AWTYP", "AWKEY"],
                options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {in_values} )"])
            bkpf_frames.append(chunk)
        except Exception as e:
            print(f"  BKPF batch {i//batch_docs + 1} failed: {e}")
        if (i // batch_docs + 1) % 5 == 0:
            print(f"  BKPF progress: {i//batch_docs + 1}/{(len(all_belnrs)-1)//batch_docs + 1} batches")
    bkpf = pd.concat(bkpf_frames, ignore_index=True) if bkpf_frames else pd.DataFrame(
        columns=["BUKRS", "BELNR", "GJAHR", "BLART", "BUDAT", "BLDAT",
                 "XBLNR", "BKTXT", "USNAM", "CPUDT", "MONAT", "AWTYP", "AWKEY"])
    print(f"BKPF (filtered) downloaded: {len(bkpf)} records")

    update_status("RUNNING", "Downloading BSET (filtered)...", 58)
    # v4.0 PERF: BSET no tiene fecha -> antes bajaba el anio completo (~650K
    # filas). Ahora por lotes de BELNR del universo del reporte: segundos.
    bset_frames = []
    for i in range(0, len(all_belnrs), batch_docs):
        batch = all_belnrs[i:i+batch_docs]
        in_values = " OR ".join([f"BELNR = '{b}'" for b in batch])
        try:
            chunk = read_sap_table(destination, "BSET",
                fields=["BUKRS", "BELNR", "GJAHR", "BUZEI", "MWSKZ", "SHKZG", "HWBAS", "HWSTE"],
                options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {in_values} )"])
            bset_frames.append(chunk)
        except Exception as e:
            print(f"  BSET batch {i//batch_docs + 1} failed: {e}")
        if (i // batch_docs + 1) % 5 == 0:
            print(f"  BSET progress: {i//batch_docs + 1}/{(len(all_belnrs)-1)//batch_docs + 1} batches")
    bset = pd.concat(bset_frames, ignore_index=True) if bset_frames else pd.DataFrame(
        columns=["BUKRS", "BELNR", "GJAHR", "BUZEI", "MWSKZ", "SHKZG", "HWBAS", "HWSTE"])
    print(f"BSET (filtered) downloaded: {len(bset)} records")

    # --- BSEG: filtered by document numbers ---
    update_status("RUNNING", "Downloading BSEG (filtered)...", 64)

    bseg_frames = []
    bseg_errors = []
    bseg_fields = ["BUKRS", "BELNR", "GJAHR", "BUZEI", "HKONT", "SHKZG",
                    "DMBTR", "WRBTR", "MWSKZ", "KOART", "KTOSL", "LIFNR", "ZUONR",
                    "SGTXT", "BSCHL", "KOSTL", "AUFNR", "PSWSL", "SKFBT", "HWBAS",
                    "EBELN"]

    for i in range(0, len(all_belnrs), batch_docs):
        batch = all_belnrs[i:i+batch_docs]
        in_values = " OR ".join([f"BELNR = '{b}'" for b in batch])
        try:
            chunk = read_sap_table(destination, "BSEG",
                fields=bseg_fields,
                options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {in_values} )"])
            bseg_frames.append(chunk)
        except Exception as e:
            err_msg = str(e)
            bseg_errors.append(err_msg)
            # If first batch fails with TABLE_WITHOUT_DATA for bad field, try reduced fields
            if i == 0 and "TABLE_WITHOUT_DATA" in err_msg:
                bseg_fields = ["BUKRS", "BELNR", "GJAHR", "BUZEI", "HKONT", "SHKZG",
                                "DMBTR", "MWSKZ", "KOART", "LIFNR", "ZUONR",
                                "SGTXT", "BSCHL", "KOSTL", "AUFNR", "PSWSL"]
                try:
                    chunk = read_sap_table(destination, "BSEG",
                        fields=bseg_fields,
                        options=[f"BUKRS = '{BUKRS}'", f"AND GJAHR = '{GJAHR}'", f"AND ( {in_values} )"])
                    bseg_frames.append(chunk)
                    bseg_errors = ["Reduced fields (removed KTOSL/SKFBT/HWBAS)"]
                except Exception as e2:
                    bseg_errors.append(f"Reduced fields also failed: {str(e2)}")

        if (i // batch_docs + 1) % 20 == 0:
            update_status("RUNNING", f"BSEG: {len(bseg_frames)} batches done...", 66)

    bseg = pd.concat(bseg_frames, ignore_index=True) if bseg_frames else pd.DataFrame()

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

    # v4.0: RSEG eliminado - se descargaba (miles de llamadas RFC con el BKPF
    # anual) pero NUNCA se usaba en el reporte (codigo muerto heredado del
    # ITBMS). Se mantiene la variable vacia por compatibilidad.
    rseg = pd.DataFrame(columns=["BELNR", "GJAHR", "BUZEI", "XEKBZ"])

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


    update_status('RUNNING', 'Data types converted', 76)

    print(f"Date format converted. Date range: {DATE_START} to {DATE_END}")

    # =============================================================================
    # STEP 6: ITBMS Report - Unpivot vendor items and build tax data
    # =============================================================================
    print("\n" + "="*60)
    print("GENERATING RETENTION REPORT (50% ITBMS)")
    print("="*60)

    update_status('RUNNING', 'Building ITBMS data...', 78)

    # Combine BSAK + BSIK
    vendor_items_raw = pd.concat([bsak, bsik], ignore_index=True)
    vendor_items_raw = vendor_items_raw.drop_duplicates(subset=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI'])
    print(f"Vendor items raw: {len(vendor_items_raw)} records")

    TAX_CODES = ['IO', 'I0', 'I1', 'I2', 'I3', 'I4', 'I5', 'IA', 'IB', 'IC', 'ID', 'J6', '2']

    # --- Unpivot vendor items ---
    # Main tax code (non-** records)
    mask_main = (~vendor_items_raw['MWSKZ'].isin(['**', ''])) & (vendor_items_raw['MWSKZ'].isin(TAX_CODES))
    vendor_main = vendor_items_raw[mask_main][
        ['BUKRS', 'LIFNR', 'ZUONR', 'GJAHR', 'BELNR', 'BUZEI', 'BUDAT', 'SHKZG', 'WAERS']
    ].copy()
    vendor_main['tax_code'] = vendor_items_raw.loc[mask_main, 'MWSKZ']
    vendor_main['base_amount'] = vendor_items_raw.loc[mask_main, 'DMBTR']
    vendor_main['tax_amount'] = vendor_items_raw.loc[mask_main, 'MWSTS']

    # mwsk1 (** records with mwsk1 in TAX_CODES)
    frames_unpivot = [vendor_main]
    mask_star = vendor_items_raw['MWSKZ'] == '**'
    for suffix, tax_col, base_col, tax_amt_col in [
        ('1', 'MWSK1', 'DMBT1', None),
        ('2', 'MWSK2', 'DMBT2', 'MWST2'),
        ('3', 'MWSK3', 'DMBT3', 'MWST3')
    ]:
        if tax_col in vendor_items_raw.columns:
            mask = mask_star & vendor_items_raw[tax_col].notna() & (vendor_items_raw[tax_col] != '') & vendor_items_raw[tax_col].isin(TAX_CODES)
            if mask.any():
                chunk = vendor_items_raw[mask][
                    ['BUKRS', 'LIFNR', 'ZUONR', 'GJAHR', 'BELNR', 'BUZEI', 'BUDAT', 'SHKZG', 'WAERS']
                ].copy()
                chunk['tax_code'] = vendor_items_raw.loc[mask, tax_col]
                chunk['base_amount'] = vendor_items_raw.loc[mask, base_col]
                chunk['tax_amount'] = vendor_items_raw.loc[mask, tax_amt_col] if tax_amt_col and tax_amt_col in vendor_items_raw.columns else 0.0
                frames_unpivot.append(chunk)

    vendor_unpivot = pd.concat(frames_unpivot, ignore_index=True)
    print(f"Vendor items unpivoted: {len(vendor_unpivot)} records")

    # --- Tax data from BSET ---
    bset_tax = bset[bset['MWSKZ'].isin(TAX_CODES)][['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'MWSKZ', 'SHKZG', 'HWBAS', 'HWSTE']].drop_duplicates()
    bset_docs = bset_tax[['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()

    # Tax data from BSEG (fallback)
    bseg_tax_mask = (bseg['KTOSL'].isin(['ZB3', 'ZS1', 'MW1', 'MWS'])) & (bseg['MWSKZ'].isin(TAX_CODES))
    bseg_tax = bseg[bseg_tax_mask][['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'MWSKZ', 'SHKZG', 'HWBAS', 'DMBTR']].copy()
    bseg_tax = bseg_tax.rename(columns={'DMBTR': 'HWSTE'})
    bseg_tax = bseg_tax.merge(bset_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='left', indicator=True)
    bseg_tax = bseg_tax[bseg_tax['_merge'] == 'left_only'].drop(columns=['_merge']).drop_duplicates()
    bseg_docs = bseg_tax[['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()

    # Tax data from vendor line (fallback 3)
    all_tax_docs = pd.concat([bset_docs, bseg_docs]).drop_duplicates()
    non_usd = vendor_items_raw[vendor_items_raw['WAERS'] != 'USD'][['BUKRS', 'BELNR', 'GJAHR']].drop_duplicates()
    non_usd['is_non_usd'] = True

    bseg_k = bseg[(bseg['KOART'] == 'K') & (bseg['MWSKZ'].isin(TAX_CODES))].copy()
    bseg_k = bseg_k.merge(all_tax_docs, on=['BUKRS', 'BELNR', 'GJAHR'], how='left', indicator=True)
    bseg_k = bseg_k[bseg_k['_merge'] == 'left_only'].drop(columns=['_merge'])
    bseg_k = bseg_k.merge(non_usd, on=['BUKRS', 'BELNR', 'GJAHR'], how='left')
    bseg_k['HWBAS'] = np.where(bseg_k['is_non_usd'] == True, bseg_k['DMBTR'].abs(),
                                 np.where(bseg_k['SKFBT'].notna() & (bseg_k['SKFBT'] != 0), bseg_k['SKFBT'].abs(), bseg_k['DMBTR'].abs()))
    bseg_k['HWSTE'] = 0.0
    vendor_line_tax = bseg_k[['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'MWSKZ', 'SHKZG', 'HWBAS', 'HWSTE']].drop_duplicates()

    # Combine tax data
    tax_data = pd.concat([bset_tax, bseg_tax, vendor_line_tax], ignore_index=True)
    print(f"Tax data combined: {len(tax_data)} records")

    # --- Vendor info ---
    vendor_info = vendor_items_raw.groupby(['BUKRS', 'BELNR', 'GJAHR']).agg(
        LIFNR=('LIFNR', 'first')
    ).reset_index()

    # --- ITBMS report (individual tax code rows) ---
    itbms_report = tax_data.merge(vendor_info, on=['BUKRS', 'BELNR', 'GJAHR'], how='left')
    itbms_report = itbms_report[itbms_report['HWSTE'] != 0].copy()
    itbms_report['Pago'] = np.where(itbms_report['SHKZG'] == 'H', itbms_report['HWBAS'] * -1, itbms_report['HWBAS'])
    itbms_report['ITBMS'] = np.where(itbms_report['SHKZG'] == 'H', itbms_report['HWSTE'] * -1, itbms_report['HWSTE'])
    print(f"ITBMS report: {len(itbms_report)} records")

    # Aggregated ITBMS (fallback)
    itbms_agg = itbms_report.groupby(['BUKRS', 'BELNR', 'GJAHR']).agg(
        LIFNR_agg=('LIFNR', 'first'),
        Pago_Total=('Pago', 'sum'),
        ITBMS_Total=('ITBMS', 'sum')
    ).reset_index()

    # =============================================================================
    # STEP 7: Retention entries from S2564050T0 (BSIS)
    # =============================================================================
    update_status('RUNNING', 'Building retention entries...', 82)
    print("\nBuilding retention entries from S2564050T0...")

    # Filter BSIS for retention account
    ret_bsis = bsis[bsis['HKONT'] == 'S2564050T0'].copy()
    print(f"BSIS S2564050T0: {len(ret_bsis)} records")

    # Join with BKPF
    ret = ret_bsis.merge(bkpf[['BUKRS', 'BELNR', 'GJAHR', 'XBLNR', 'BKTXT', 'BLART', 'USNAM', 'CPUDT']],
                          on=['BUKRS', 'BELNR', 'GJAHR'], how='inner')

    # Join with BSEG for LIFNR and MWSKZ
    bseg_k_info = bseg[bseg['KOART'] == 'K'][['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'LIFNR', 'MWSKZ']].drop_duplicates()
    ret = ret.merge(bseg_k_info, on=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI'], how='left', suffixes=('', '_bseg'))
    print(f"Retention entries after joins: {len(ret)} records")

    # =============================================================================
    # STEP 8: Vendor fallback
    # =============================================================================
    bsik_vendor = bsik[bsik['LIFNR'].notna() & (bsik['LIFNR'] != '')].groupby(
        ['BUKRS', 'BELNR', 'GJAHR']).agg(LIFNR_fb=('LIFNR', 'first')).reset_index()
    bsak_vendor = bsak[bsak['LIFNR'].notna() & (bsak['LIFNR'] != '')].groupby(
        ['BUKRS', 'BELNR', 'GJAHR']).agg(LIFNR_fb=('LIFNR', 'first')).reset_index()
    vendor_fallback = pd.concat([bsik_vendor, bsak_vendor]).drop_duplicates(subset=['BUKRS', 'BELNR', 'GJAHR'])

    # =============================================================================
    # STEP 9: Match retention entries with ITBMS data
    # =============================================================================
    update_status('RUNNING', 'Matching retention with ITBMS...', 85)
    print("\nMatching retention entries with ITBMS report...")

    # Prepare importe_ml
    ret['importe_ml'] = np.where(ret['SHKZG'] == 'H', -ret['DMBTR'], ret['DMBTR'])

    # Join with itbms_report (match by document AND |dmbtr| ≈ |ITBMS|/2)
    ret_with_itbms = ret.merge(
        itbms_report[['BUKRS', 'BELNR', 'GJAHR', 'LIFNR', 'Pago', 'ITBMS']].rename(
            columns={'LIFNR': 'LIFNR_itbms', 'Pago': 'Pago_itbms', 'ITBMS': 'ITBMS_itbms'}),
        on=['BUKRS', 'BELNR', 'GJAHR'], how='left'
    )

    # Filter matches: |dmbtr| ≈ |ITBMS|/2 (within 0.50)
    ret_with_itbms['match_diff'] = (ret_with_itbms['DMBTR'].abs() - ret_with_itbms['ITBMS_itbms'].abs() / 2).abs()
    matched = ret_with_itbms[ret_with_itbms['match_diff'] < 0.5].copy()
    unmatched = ret_with_itbms[~ret_with_itbms.index.isin(matched.index)].copy()

    # For unmatched, use aggregated ITBMS
    unmatched_docs = ret[~ret.index.isin(matched.index)].copy()
    unmatched_with_agg = unmatched_docs.merge(
        itbms_agg.rename(columns={'LIFNR_agg': 'LIFNR_itbms', 'Pago_Total': 'Pago_itbms', 'ITBMS_Total': 'ITBMS_itbms'}),
        on=['BUKRS', 'BELNR', 'GJAHR'], how='left'
    )

    # Combine matched + unmatched
    if len(matched) > 0:
        matched_out = matched[['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'LIFNR_itbms', 'Pago_itbms', 'ITBMS_itbms']].drop_duplicates(
            subset=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI'])
    else:
        matched_out = pd.DataFrame(columns=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'LIFNR_itbms', 'Pago_itbms', 'ITBMS_itbms'])

    if len(unmatched_with_agg) > 0:
        unmatched_out = unmatched_with_agg[['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'LIFNR_itbms', 'Pago_itbms', 'ITBMS_itbms']].drop_duplicates(
            subset=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI'])
    else:
        unmatched_out = pd.DataFrame(columns=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI', 'LIFNR_itbms', 'Pago_itbms', 'ITBMS_itbms'])

    itbms_merged = pd.concat([matched_out, unmatched_out]).drop_duplicates(subset=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI'])

    # Merge back to retention entries
    report = ret.merge(itbms_merged, on=['BUKRS', 'BELNR', 'GJAHR', 'BUZEI'], how='left')

    # Vendor fallback
    report = report.merge(vendor_fallback, on=['BUKRS', 'BELNR', 'GJAHR'], how='left')
    report['vendor_lifnr'] = report['LIFNR_itbms'].fillna(report['LIFNR_fb']).fillna(report['LIFNR'])

    # Join LFA1
    report = report.merge(lfa1.rename(columns={'LIFNR': 'vendor_lifnr', 'NAME1': 'nombre', 'STCD1': 'ruc', 'STCD2': 'dv'}),
                           on='vendor_lifnr', how='left')
    report['nombre'] = report['nombre'].fillna('SIN PROVEEDOR')

    print(f"Report after all joins: {len(report)} records")

    # =============================================================================
    # STEP 10: Calculate derived columns
    # =============================================================================
    update_status('RUNNING', 'Calculating report columns...', 88)

    report['ITBMS_final'] = report['ITBMS_itbms'].fillna(0)
    report['Pago_final'] = report['Pago_itbms'].fillna(0)
    report['retencion_50pct'] = np.where(report['ITBMS_final'] != 0, (report['ITBMS_final'] / 2) * -1, 0)
    report['diferencia_validacion'] = np.where(
        report['SHKZG'] == 'H',
        report['DMBTR'].abs() - report['ITBMS_final'].abs() / 2,
        report['DMBTR'] - (report['ITBMS_final'].abs() / 2) * -1
    )
    report['ITBMS_Recal'] = np.where(
        abs(report['diferencia_validacion']) > 0.05,
        report['ITBMS_final'] + (2 * report['diferencia_validacion']),
        report['ITBMS_final']
    )
    report['Monto_Recal'] = np.where(
        abs(report['diferencia_validacion']) > 0.05,
        report['ITBMS_Recal'] / 0.07,
        report['Pago_final']
    )
    report['es_nota_credito'] = np.where(
        report['XBLNR'].fillna('').str.upper().str.startswith('NC') | (report['BLART'] == 'KG'),
        'SI', 'NO'
    )
    report['estado_doc'] = np.where(
        report['AUGBL'].fillna('') == '', 'ABIERTA', 'COMPENSADA'
    )

    # =============================================================================
    # STEP 11: Estado_Transaccion
    # =============================================================================
    EXCLUSION_KW = ['REEMBOLSO', 'VIATICO', 'LIQUIDACION', 'ANULACION',
                     'REVERSION', 'IMPUESTO', 'TESORO', 'PROVISION']

    def check_excl(series, keywords):
        s = series.fillna('').str.upper()
        result = pd.Series(False, index=series.index)
        for kw in keywords:
            result = result | s.str.contains(kw, na=False)
        return result

    excl_cond = check_excl(report['XBLNR'], EXCLUSION_KW) | check_excl(report['BKTXT'], EXCLUSION_KW)
    report['Estado_Transaccion_Base'] = np.where(excl_cond, 'EXCLUIR', 'INCLUIR')

    # Reversal pattern detection
    report['abs_importe'] = report['importe_ml'].abs()
    grp_cols = ['XBLNR', 'BKTXT']
    # Simple pattern: group by referencia + abs amount
    report['pattern_key'] = report['XBLNR'].fillna('') + '|' + report['BKTXT'].fillna('') + '|' + report['abs_importe'].round(2).astype(str)
    pattern_counts = report.groupby('pattern_key').agg(
        cnt=('BELNR', 'count'),
        pos_cnt=('importe_ml', lambda x: (x > 0).sum()),
        neg_cnt=('importe_ml', lambda x: (x < 0).sum())
    ).reset_index()
    report = report.merge(pattern_counts, on='pattern_key', how='left')

    # Final Estado
    report['Estado_Transaccion'] = report['Estado_Transaccion_Base']

    # KR docs
    report.loc[report['BLART'] == 'KR', 'Estado_Transaccion'] = 'EXCLUIR'
    # SU docs
    report.loc[report['BLART'] == 'SU', 'Estado_Transaccion'] = 'SIN_ITBMS?'
    # Pattern 2 (1 pos + 1 neg)
    mask_p2 = (report['cnt'] == 2) & (report['pos_cnt'] == 1) & (report['neg_cnt'] == 1)
    report.loc[mask_p2, 'Estado_Transaccion'] = 'Excluir?'
    # Pattern 3 (1 pos + 2 neg) - reversal
    mask_p3 = (report['cnt'] == 3) & (report['pos_cnt'] == 1) & (report['neg_cnt'] == 2)
    report.loc[mask_p3 & (report['importe_ml'] > 0), 'Estado_Transaccion'] = 'EXCLUIR_REVERSAL'
    # Positive with no ITBMS
    mask_pos_no_itbms = (report['importe_ml'] > 0) & ((report['ITBMS_final'].isna()) | (report['ITBMS_final'] == 0))
    report.loc[mask_pos_no_itbms & (report['Estado_Transaccion'] == 'INCLUIR'), 'Estado_Transaccion'] = 'Excluir_No_ITBMS?'
    # Positive docs
    report.loc[(report['importe_ml'] > 0) & (report['Estado_Transaccion'] == 'INCLUIR'), 'Estado_Transaccion'] = 'Excluir?'

    # v4.2: pairing 1-a-1 del hermano del reversal. Cuando un asiento queda
    # EXCLUIR_REVERSAL, su contrapartida (mismo |importe|, signo opuesto) suele
    # quedar en INCLUIR y el oficial la excluye del TXTDGI (el par completo se
    # anula). Ago-2026 DC00: AB +118.18 / RE -118.18 (ITBMS 236.36).
    _rev_rows = report[report['Estado_Transaccion'] == 'EXCLUIR_REVERSAL']
    _used_pair = set()
    for _ri, _rv in _rev_rows.iterrows():
        _cand = report[(report['Estado_Transaccion'] == 'INCLUIR')
                       & (report['importe_ml'].round(2) == round(-_rv['importe_ml'], 2))
                       & (~report.index.isin(_used_pair))]
        if len(_cand) > 0:
            _pi = _cand.index[0]
            report.loc[_pi, 'Estado_Transaccion'] = 'EXCLUIR_REVERSAL_PAR'
            _used_pair.add(_pi)

    print(f"\nEstado_Transaccion distribution:")
    print(report['Estado_Transaccion'].value_counts().to_string())

    # =============================================================================
    # STEP 12: Build final output
    # =============================================================================
    update_status('RUNNING', 'Building final output...', 90)

    report = report.sort_values(['BUDAT', 'BELNR', 'BUZEI'])
    report['fila'] = range(1, len(report) + 1)

    # =========================================================================
    # v4.3: enriquecer RUC/DV/TIPO desde config\Proveedores.xlsx - el mismo
    # maestro que usa run_compras (hoja 'Proveedor', cruce por NOMBRE). El RUC
    # del maestro viene formateado con guiones y el DV correcto para la DGI
    # (LFA1 trae el RUC sin guiones y sin DV en varios proveedores).
    # =========================================================================
    try:
        _prov_path = os.path.join(SCRIPT_DIR, "config", "Proveedores.xlsx")
        # v4.4: la base de proveedores vive en ITBMS_Control.xlsm (hoja BD_Proveedores);
        # si no esta disponible se usa config/Proveedores.xlsx como antes
        _ctl_path = os.path.join(SCRIPT_DIR, config.get("FILES", "control_workbook", fallback="ITBMS_Control.xlsm"))
        _dfp = None
        if os.path.exists(_ctl_path):
            try:
                try:
                    _dfp = pd.read_excel(_ctl_path, sheet_name='BD_Proveedores', header=0, dtype=str)
                except PermissionError:
                    import shutil, tempfile
                    _tmp = os.path.join(tempfile.gettempdir(), "ITBMS_Control_lectura.xlsm")
                    shutil.copy2(_ctl_path, _tmp)
                    _dfp = pd.read_excel(_tmp, sheet_name='BD_Proveedores', header=0, dtype=str)
            except Exception as _e:
                print(f"  aviso: BD_Proveedores no disponible en el libro de control ({type(_e).__name__})")
                _dfp = None
        if _dfp is not None and _dfp.shape[1] >= 4 and len(_dfp) > 0:
            _dfp = _dfp.iloc[:, :4].copy()
            print(f"Proveedores desde BD_Proveedores (libro de control): {len(_dfp)}")
        else:
            _dfp = pd.read_excel(_prov_path, sheet_name='Proveedor', header=0, dtype=str).iloc[:, :4]
            print(f"Proveedores desde {_prov_path}: {len(_dfp)}")
        _dfp.columns = ['NOMBRE', 'Tipo_Persona', 'RUC', 'DV']
        for _c in ['Tipo_Persona', 'RUC', 'DV']:
            _dfp[_c] = (_dfp[_c].fillna('').astype(str).str.strip().replace('nan', '')
                        .str.replace(r'\.0$', '', regex=True))
        _dfp['DV'] = _dfp['DV'].map(lambda _v: _v.zfill(2) if isinstance(_v, str) and _v.isdigit() else _v)
        _dfp['NOMBRE_UPPER'] = _dfp['NOMBRE'].astype(str).str.upper().str.strip()
        _dfp = _dfp.drop_duplicates(subset=['NOMBRE_UPPER'])
        report['_NU'] = report['nombre'].fillna('').astype(str).str.upper().str.strip()
        report = report.merge(
            _dfp[['NOMBRE_UPPER', 'Tipo_Persona', 'RUC', 'DV']].rename(
                columns={'Tipo_Persona': '_tipo_m', 'RUC': '_ruc_m', 'DV': '_dv_m'}),
            left_on='_NU', right_on='NOMBRE_UPPER', how='left')
        # pandas 2.x: ruc/dv pueden venir con dtype numerico (todo NaN) y el
        # setitem de strings crasharia; se castea a object antes de asignar
        report['ruc'] = report['ruc'].astype(object)
        report['dv'] = report['dv'].astype(object)
        _has_ruc = report['_ruc_m'].fillna('').astype(str).str.strip() != ''
        report.loc[_has_ruc, 'ruc'] = report.loc[_has_ruc, '_ruc_m']
        _has_dv = report['_dv_m'].fillna('').astype(str).str.strip() != ''
        report.loc[_has_dv, 'dv'] = report.loc[_has_dv, '_dv_m']
        report['tipo_maestro'] = report['_tipo_m'].fillna('')
        print(f"Proveedores.xlsx: RUC enriquecido en {int(_has_ruc.sum())} filas, "
              f"DV en {int(_has_dv.sum())} (cruce por nombre)")
        report = report.drop(columns=['_NU', 'NOMBRE_UPPER', '_tipo_m', '_ruc_m', '_dv_m'])
    except Exception as _pe:
        print(f"WARNING: no se pudo cargar Proveedores.xlsx ({_pe}) - se usan RUC/DV de LFA1")
        report['tipo_maestro'] = ''

    output_cols = pd.DataFrame({
        'fila': report['fila'],
        'nombre': report['nombre'],
        'n_proveedor': report['vendor_lifnr'],
        'tipo_persona': '',
        'ruc': report['ruc'],
        'dv': report['dv'],
        'n_documento': report['BELNR'],
        'posicion': report['BUZEI'],
        'cl_doc': report['BLART'],
        'referencia': report['XBLNR'],
        'texto_cab_documento': report['BKTXT'],
        'fe_documento': report.get('BLDAT', ''),
        'fe_contabilizacion': report['BUDAT'],
        'per': report['MONAT'],
        'indic_imptos': '',
        'ITBMS': report['ITBMS_final'],
        'Pago': report['Pago_final'],
        'd_h': report['SHKZG'],
        'importe_ml': report['importe_ml'],
        'pago_informe_compra': None,
        'itbms_informe_compra': None,
        'retencion_50pct_calculada': report['retencion_50pct'],
        'diferencia_validacion': report['diferencia_validacion'],
        'ITBMS_Recal': report['ITBMS_Recal'],
        'Monto_Recal': report['Monto_Recal'],
        'texto': report['SGTXT'],
        'asignacion': report['ZUONR'],
        'moneda': report.get('WAERS', 'USD'),
        'estado': report['estado_doc'],
        'fe_compensacion': report.get('AUGDT', ''),
        'doc_compensacion': report.get('AUGBL', ''),
        'usuario': report['USNAM'],
        'fe_entrada': report['CPUDT'],
        'cuenta': report['HKONT'],
        'sociedad': report['BUKRS'],
        'ejercicio': report['GJAHR'],
        'es_nota_credito': report['es_nota_credito'],
        'flag_neteo': 'OK',
        'Estado_Transaccion': report['Estado_Transaccion']
    })

    print(f"\nFinal report: {len(output_cols)} records")

    # =============================================================================
    # STEP 13: Generate Excel
    # =============================================================================
    update_status('RUNNING', 'Generating Excel file...', 92)
    print("\nGenerating Excel file...")

    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))

    def write_df(ws, df):
        for ci, cn in enumerate(df.columns, 1):
            c = ws.cell(row=1, column=ci, value=cn)
            c.font = header_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = thin_border
        for ri, row in enumerate(df.itertuples(index=False), 2):
            for ci, val in enumerate(row, 1):
                c = ws.cell(row=ri, column=ci, value=val)
                c.border = thin_border
        for ci, cn in enumerate(df.columns, 1):
            mx = len(str(cn))
            # v4.1: str(v) por elemento - en pandas 2.x astype(str) preserva
            # los NaN como float y len() crashea (TypeError float has no len)
            for v in df.iloc[:, ci-1].head(100):
                lv = len(str(v))
                if lv > mx: mx = lv
            ws.column_dimensions[get_column_letter(ci)].width = min(mx + 2, 50)
        ws.freeze_panes = "A2"
        if len(df) > 0:
            ws.auto_filter.ref = ws.dimensions

    # Sheet 1: Retention Report
    ws = wb.active
    ws.title = "Retention_Report"
    write_df(ws, output_cols)
    print(f"  Retention_Report: {len(output_cols)} records")

    # Sheet 2: TXTDGI (v4.2) - formato oficial DGI para la declaracion
    # Reglas derivadas del oficial RET_50 (validadas al centavo, Ago-2026):
    #  - universo: INCLUIR con ITBMS != 0, MAS las notas de credito con
    #    ITBMS != 0 aunque esten en Excluir? (retencion negativa neta)
    #  - retencion = ROUND_HALF_UP(|itbms| * 0.5, 2), mostrada en positivo
    #    (el redondeo por defecto de Python/pandas es half-even y difiere)
    #  - indicador = 4 (codigo DGI de retencion 50%)
    import decimal as _dec

    def _half_up(v):
        # v4.3: la retencion conserva el SIGNO del itbms (feedback finanzas:
        # una nota de credito resta retencion, va negativa en el TXTDGI)
        _r = float(_dec.Decimal(str(abs(v) * 0.5)).quantize(
            _dec.Decimal('0.01'), rounding=_dec.ROUND_HALF_UP))
        return _r if v >= 0 else -_r

    # Nota de credito de facto: Excluir? con ITBMS negativo (reversa de
    # retencion), tenga o no el prefijo NC en la referencia (Ago-2026: la
    # referencia SAP era "177." y el oficial la anoto a mano como "NC-177.")
    _mask_txt = (((report['Estado_Transaccion'] == 'INCLUIR')
                  | ((report['Estado_Transaccion'] == 'Excluir?')
                     & ((report['es_nota_credito'] == 'SI')
                        | (report['ITBMS_final'].fillna(0) < 0))))
                 & (report['ITBMS_final'].fillna(0) != 0))
    txtdgi = report[_mask_txt].copy()

    def _tipo_persona(ruc):
        # Cedula natural panamena: primer segmento provincia de 1-2 digitos
        # (8-733-1789 -> N). RUC juridico: primer segmento largo (38566-4-... -> J).
        s = str(ruc or '').strip().upper()
        first = s.split('-')[0] if '-' in s else s
        if first.isdigit() and 1 <= len(first) <= 2:
            return 'N'                      # cedula: provincia 1-13
        if first.isalpha() and 1 <= len(first) <= 2:
            return 'N'                      # cedula extranjero/naturalizado: E-, N-, PE-
        return 'J'

    # v4.3: prefijo NC- en la referencia de notas de credito (formato oficial)
    _es_nc = ((txtdgi.get('es_nota_credito', pd.Series('', index=txtdgi.index)).astype(str) == 'SI')
              | (txtdgi['ITBMS_final'].fillna(0) < 0))
    _ref = txtdgi['XBLNR'].fillna('').astype(str).str.strip()
    _ref = _ref.where(~_es_nc | _ref.str.upper().str.startswith('NC'), 'NC-' + _ref)

    # v4.3: TIPO del maestro Proveedores cuando existe; heuristica del RUC si no
    _tipo_m = txtdgi.get('tipo_maestro', pd.Series('', index=txtdgi.index)).fillna('').astype(str).str.strip().str.upper()
    _tipo_final = _tipo_m.where(_tipo_m.isin(['J', 'N']), txtdgi['ruc'].apply(_tipo_persona))

    txtdgi_out = pd.DataFrame({
        'TIPO': _tipo_final,
        'RUC': txtdgi['ruc'],
        'DV': txtdgi['dv'],
        'PROVEEDOR': txtdgi['nombre'],
        'Referencia': _ref,
        'monto de factura': txtdgi['Pago_final'].round(2),
        'itbms': txtdgi['ITBMS_final'].round(2),
        'indicador': 4,
        'retencion': txtdgi['ITBMS_final'].apply(_half_up),
    })
    ws_txt = wb.create_sheet("TXTDGI")
    write_df(ws_txt, txtdgi_out)
    print(f"  TXTDGI: {len(txtdgi_out)} filas | monto {txtdgi_out['monto de factura'].sum():,.2f} "
          f"| itbms {txtdgi_out['itbms'].sum():,.2f} | retencion {txtdgi_out['retencion'].sum():,.2f}")

    # Sheet 3: Summary
    ws_sum = wb.create_sheet("Summary")
    ws_sum['A1'] = f"RETENTION REPORT 50% ITBMS - {BUKRS}"
    ws_sum['A1'].font = Font(bold=True, size=14)
    ws_sum['A3'] = f"Period: {DATE_START} to {DATE_END}"
    ws_sum['A4'] = f"Fiscal Year: {GJAHR}"
    ws_sum['A5'] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws_sum['A7'] = "Estado_Transaccion Breakdown:"
    ws_sum['A7'].font = Font(bold=True)
    estado_counts = report['Estado_Transaccion'].value_counts()
    for i, (estado, count) in enumerate(estado_counts.items()):
        ws_sum.cell(row=8+i, column=1, value=estado)
        ws_sum.cell(row=8+i, column=2, value=count)
    ws_sum.column_dimensions['A'].width = 30
    ws_sum.column_dimensions['B'].width = 10

    # Save
    output_path = os.path.join(OUTPUT_DIR, OUTPUT_FILENAME)
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(output_path)

    print(f"\n{'='*60}")
    print(f"RETENTION REPORT GENERATED SUCCESSFULLY")
    print(f"{'='*60}")
    print(f"File: {output_path}")
    print(f"Records: {len(output_cols)}")
    print(f"{'='*60}")

    update_status('COMPLETE', f'Report generated: {OUTPUT_FILENAME}', 100)
    os.chdir(original_cwd)

except Exception as e:
    error_msg = traceback.format_exc()
    print(f"\nERROR: {error_msg}")
    update_status('ERROR', str(e)[:200], 0)
    raise
