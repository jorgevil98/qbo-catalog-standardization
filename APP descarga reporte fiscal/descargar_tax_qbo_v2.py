"""
descargar_tax_qbo_v2.py
---------------------
Extrae informacion fiscal de QuickBooks Online por API directa.

Este script NO usa la Reports API porque los reportes resumidos no traen
el detalle fiscal suficiente. Consulta entidades transaccionales y extrae:
  - TxnTaxDetail.TotalTax
  - TxnTaxDetail.TaxLine
  - TaxCodeRef por linea
  - catalogos TaxCode y TaxRate

Uso recomendado:
  python descargar_tax_qbo_v2.py

Uso con parametros opcionales:
  python descargar_tax_qbo_v2.py --desde 01012026 --hasta 31012026

Requisitos:
  - credenciales.json en la misma carpeta del script.
  - El JSON debe tener:
      client_id
      client_secret
      refresh_token
      realm_id
      environment: "production" o "sandbox"

Outputs:
  - Carpeta QBO_Tax_Output_V2/Tax_<YYYYMMDD_YYYYMMDD>/
  - Un archivo Excel .xlsx con tablas estructuradas:
      Resumen
      Ventas_Detalle
      Compras_Detalle
      TaxLines_Documento
      TaxCodes
      TaxRates
  - JSON crudo por entidad consultada en subcarpeta JSON_Raw
  - log de ejecucion dentro de la carpeta del rango
"""

import argparse
import base64
import json
import logging
import socket
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib import error, parse, request

SCRIPT_DIR = Path(__file__).parent.resolve()
CREDENCIALES_PATH = SCRIPT_DIR / "credenciales.json"
VERSION = "v2"
OUTPUT_ROOT = SCRIPT_DIR / "QBO_Tax_Output_V2"
TOKEN_URL = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer"

API_BASE = {
    "production": "https://quickbooks.api.intuit.com",
    "sandbox": "https://sandbox-quickbooks.api.intuit.com",
}

MINOR_VERSION = 70
PAGE_SIZE = 1000

# V2: no se escriben archivos CSV. Toda la salida tabular va a un solo XLSX.
# La carpeta de salida es obligatoria y se crea con parents=True.

SALES_ENTITIES = [
    # signo fiscal: Invoice y SalesReceipt aumentan impuesto cobrado;
    # CreditMemo y RefundReceipt normalmente lo reducen.
    ("Invoice", "Ventas", 1),
    ("SalesReceipt", "Ventas", 1),
    ("CreditMemo", "Ventas", -1),
    ("RefundReceipt", "Ventas", -1),
]

PURCHASE_ENTITIES = [
    # Bill y Purchase aumentan impuesto pagado/acreditable;
    # VendorCredit normalmente lo reduce.
    ("Bill", "Compras", 1),
    ("Purchase", "Compras", 1),
    ("VendorCredit", "Compras", -1),
]

# ============================================================
# UTILIDADES GENERALES
# ============================================================


def setup_logging(log_dir: Path) -> logging.Logger:
    log_path = log_dir / "descarga_tax_qbo_v2.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
        force=True,
    )
    return logging.getLogger("qbo_tax")


def crear_output_dir(desde_compact: str, hasta_compact: str) -> Path:
    """Crea y valida la carpeta de salida del rango.

    Estructura:
      <carpeta_script>/QBO_Tax_Output_V2/Tax_<YYYYMMDD_YYYYMMDD>/
    """
    output_dir = OUTPUT_ROOT / f"Tax_{desde_compact}_{hasta_compact}"
    output_dir.mkdir(parents=True, exist_ok=True)
    if not output_dir.exists() or not output_dir.is_dir():
        raise RuntimeError(f"No se pudo crear la carpeta de salida: {output_dir}")
    return output_dir


def trim(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_fecha_ddmmyyyy(value: str) -> str:
    """Convierte DDMMYYYY a YYYY-MM-DD."""
    raw = trim(value)
    try:
        dt = datetime.strptime(raw, "%d%m%Y")
    except ValueError:
        raise ValueError(f"Fecha invalida: '{value}'. Use formato DDMMYYYY, por ejemplo 31012026.")
    return dt.strftime("%Y-%m-%d")


def pedir_fecha(nombre: str) -> str:
    while True:
        valor = input(f"{nombre} (DDMMYYYY): ").strip()
        try:
            return parse_fecha_ddmmyyyy(valor)
        except ValueError as exc:
            print(f"  ERROR: {exc}")


def fecha_compacta(fecha_iso: str) -> str:
    return fecha_iso.replace("-", "")


def ensure_list(value):
    if value is None:
        return []
    if isinstance(value, list):
        return value
    return [value]


def get_ref_value(ref) -> str:
    if isinstance(ref, dict):
        return trim(ref.get("value") or ref.get("Value") or "")
    return trim(ref)


def get_ref_name(ref) -> str:
    if isinstance(ref, dict):
        return trim(ref.get("name") or ref.get("Name") or "")
    return ""


def get_any_detail(line: dict):
    """Devuelve (detail_type, detail_dict) para una linea QBO."""
    detail_type = trim(line.get("DetailType"))
    if detail_type and isinstance(line.get(detail_type), dict):
        return detail_type, line.get(detail_type)

    # Fallback por si DetailType no viene o viene distinto.
    for key, value in line.items():
        if key.endswith("Detail") and isinstance(value, dict):
            return key, value
    return detail_type, {}


def signed_number(value, sign: int):
    try:
        return sign * float(value or 0)
    except (TypeError, ValueError):
        return ""


# ============================================================
# CREDENCIALES
# ============================================================


def cargar_credenciales():
    if not CREDENCIALES_PATH.exists():
        plantilla = {
            "client_id": "PEGAR_CLIENT_ID_AQUI",
            "client_secret": "PEGAR_CLIENT_SECRET_AQUI",
            "refresh_token": "PEGAR_REFRESH_TOKEN_AQUI",
            "realm_id": "PEGAR_REALM_ID_AQUI",
            "environment": "production",
        }
        CREDENCIALES_PATH.write_text(json.dumps(plantilla, indent=2), encoding="utf-8")
        print(f"\nERROR: No existia '{CREDENCIALES_PATH.name}'.")
        print("Se creo una plantilla vacia. Editala con tus credenciales y volve a correr.\n")
        sys.exit(1)

    creds = json.loads(CREDENCIALES_PATH.read_text(encoding="utf-8"))
    required = ["client_id", "client_secret", "refresh_token", "realm_id", "environment"]
    missing = [k for k in required if not trim(creds.get(k))]
    if missing:
        raise ValueError(f"Faltan campos en credenciales.json: {missing}")

    if "PEGAR_" in creds.get("client_id", ""):
        print(f"\nERROR: Edita {CREDENCIALES_PATH.name} con tus credenciales reales.\n")
        sys.exit(1)

    env = creds.get("environment", "production").lower()
    if env not in API_BASE:
        raise ValueError("environment debe ser 'production' o 'sandbox'.")
    creds["environment"] = env
    return creds


def guardar_credenciales(creds: dict):
    CREDENCIALES_PATH.write_text(json.dumps(creds, indent=2), encoding="utf-8")


# ============================================================
# CLIENTE QBO
# ============================================================


class QBOError(Exception):
    def __init__(self, status, body, intuit_tid=""):
        self.status = status
        self.body = body
        self.intuit_tid = intuit_tid
        super().__init__(f"HTTP {status} (tid: {intuit_tid}) - {body}")


class QBOClient:
    def __init__(self, credenciales: dict, log: logging.Logger):
        self.creds = credenciales
        self.log = log
        self.access_token = None
        self.base_url = API_BASE[self.creds["environment"]]
        self.realm_id = self.creds["realm_id"]

    def refresh_access_token(self):
        self.log.info("Refrescando access token...")
        auth = base64.b64encode(
            f"{self.creds['client_id']}:{self.creds['client_secret']}".encode("utf-8")
        ).decode("utf-8")

        headers = {
            "Authorization": f"Basic {auth}",
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
        }
        data = parse.urlencode({
            "grant_type": "refresh_token",
            "refresh_token": self.creds["refresh_token"],
        }).encode("utf-8")

        req = request.Request(TOKEN_URL, data=data, headers=headers, method="POST")
        try:
            with request.urlopen(req, timeout=60) as resp:
                body = json.loads(resp.read().decode("utf-8"))
        except error.HTTPError as exc:
            body_err = exc.read().decode("utf-8", errors="replace")
            self.log.error(f"Error refrescando token: HTTP {exc.code} - {body_err}")
            raise

        self.access_token = body["access_token"]
        self.log.info(f"  Token OK (vence en {body.get('expires_in', '?')}s)")

        nuevo_refresh = body.get("refresh_token")
        if nuevo_refresh and nuevo_refresh != self.creds["refresh_token"]:
            self.log.info("  Intuit roto el refresh_token; guardando refresh_token nuevo")
            self.creds["refresh_token"] = nuevo_refresh
            guardar_credenciales(self.creds)

    def _headers(self):
        return {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json",
        }

    def _request(self, method: str, url: str, body=None, intentos=3):
        if self.access_token is None:
            self.refresh_access_token()

        for intento in range(1, intentos + 1):
            try:
                data = json.dumps(body).encode("utf-8") if body else None
                req = request.Request(url, data=data, headers=self._headers(), method=method)
                with request.urlopen(req, timeout=90) as resp:
                    intuit_tid = resp.headers.get("intuit_tid", "")
                    text = resp.read().decode("utf-8")
                    return json.loads(text) if text else {}, intuit_tid

            except error.HTTPError as exc:
                body_err = exc.read().decode("utf-8", errors="replace")
                intuit_tid = exc.headers.get("intuit_tid", "")

                if exc.code == 401 and intento < intentos:
                    self.log.warning("  401 Unauthorized; refrescando token y reintentando...")
                    self.refresh_access_token()
                    continue

                if (exc.code == 429 or exc.code >= 500) and intento < intentos:
                    espera = 2 ** intento
                    self.log.warning(f"  HTTP {exc.code}; reintentando en {espera}s... tid={intuit_tid}")
                    time.sleep(espera)
                    continue

                raise QBOError(exc.code, body_err, intuit_tid)

            except (TimeoutError, socket.timeout, error.URLError) as exc:
                if intento < intentos:
                    espera = 2 ** intento
                    self.log.warning(f"  Error red/timeout; reintentando en {espera}s... {exc}")
                    time.sleep(espera)
                    continue
                raise QBOError(599, f"Error red/timeout despues de {intentos} intentos: {exc}", "")

    def query_raw(self, sql: str):
        url = (
            f"{self.base_url}/v3/company/{self.realm_id}/query"
            f"?query={parse.quote(sql)}&minorversion={MINOR_VERSION}"
        )
        resp, _ = self._request("GET", url)
        return resp.get("QueryResponse", {})

    def query_entity_paged(self, entity: str, where_clause: str = ""):
        resultados = []
        start = 1
        while True:
            sql = f"SELECT * FROM {entity}"
            if where_clause:
                sql += f" WHERE {where_clause}"
            sql += f" STARTPOSITION {start} MAXRESULTS {PAGE_SIZE}"

            qr = self.query_raw(sql)
            batch = qr.get(entity, []) or []
            resultados.extend(batch)
            if len(batch) < PAGE_SIZE:
                break
            start += PAGE_SIZE
        return resultados


# ============================================================
# EXTRACCION FISCAL
# ============================================================


def consultar_catalogos_tax(qbo: QBOClient, log: logging.Logger):
    tax_codes = []
    tax_rates = []

    try:
        log.info("Consultando catalogo TaxCode...")
        tax_codes = qbo.query_entity_paged("TaxCode")
        log.info(f"  TaxCode: {len(tax_codes)} registros")
    except QBOError as exc:
        log.warning(f"No se pudo consultar TaxCode: HTTP {exc.status} - {exc.body[:250]}")

    try:
        log.info("Consultando catalogo TaxRate...")
        tax_rates = qbo.query_entity_paged("TaxRate")
        log.info(f"  TaxRate: {len(tax_rates)} registros")
    except QBOError as exc:
        log.warning(f"No se pudo consultar TaxRate: HTTP {exc.status} - {exc.body[:250]}")

    tax_code_by_id = {trim(t.get("Id")): t for t in tax_codes if trim(t.get("Id"))}
    tax_rate_by_id = {trim(t.get("Id")): t for t in tax_rates if trim(t.get("Id"))}
    return tax_codes, tax_rates, tax_code_by_id, tax_rate_by_id


def extract_tax_rate_refs_from_taxcode(tax_code: dict):
    """Intenta obtener rate refs asociados al TaxCode."""
    refs = []
    if not isinstance(tax_code, dict):
        return refs

    for list_key in ("SalesTaxRateList", "PurchaseTaxRateList"):
        rate_list = tax_code.get(list_key) or {}
        details = ensure_list(rate_list.get("TaxRateDetail")) if isinstance(rate_list, dict) else []
        for detail in details:
            ref = detail.get("TaxRateRef") if isinstance(detail, dict) else None
            rid = get_ref_value(ref)
            if rid:
                refs.append(rid)
    return list(dict.fromkeys(refs))


def tax_code_info(tax_code_ref, tax_code_by_id: dict, tax_rate_by_id: dict):
    tax_code_id = get_ref_value(tax_code_ref)
    tax_code_name = get_ref_name(tax_code_ref)
    tax_code = tax_code_by_id.get(tax_code_id, {})
    if not tax_code_name:
        tax_code_name = trim(tax_code.get("Name"))

    rate_ids = extract_tax_rate_refs_from_taxcode(tax_code)
    rate_names = []
    rate_values = []
    for rid in rate_ids:
        rate = tax_rate_by_id.get(rid, {})
        rate_names.append(trim(rate.get("Name")))
        rate_values.append(trim(rate.get("RateValue")))

    return {
        "TaxCodeId": tax_code_id,
        "TaxCodeName": tax_code_name,
        "TaxRateRefIds": ";".join(rate_ids),
        "TaxRateNames": ";".join(rate_names),
        "TaxRateValues": ";".join(rate_values),
    }


def extract_line_tax_code(detail: dict):
    return detail.get("TaxCodeRef") or detail.get("TaxInclusiveAmt") or {}


def extract_line_account(detail: dict):
    account_ref = detail.get("AccountRef") or detail.get("ExpenseAccountRef") or {}
    return get_ref_value(account_ref), get_ref_name(account_ref)


def extract_line_item(detail: dict):
    item_ref = detail.get("ItemRef") or {}
    return get_ref_value(item_ref), get_ref_name(item_ref)


def get_party(txn: dict, group: str):
    if group == "Ventas":
        ref = txn.get("CustomerRef") or {}
    else:
        ref = txn.get("VendorRef") or txn.get("EntityRef") or {}
    return get_ref_value(ref), get_ref_name(ref)


def flatten_transaction_lines(entity: str, group: str, sign: int, txn: dict, tax_code_by_id, tax_rate_by_id):
    rows = []
    txn_tax = txn.get("TxnTaxDetail") or {}
    total_tax = txn_tax.get("TotalTax", 0)
    party_id, party_name = get_party(txn, group)
    currency_ref = txn.get("CurrencyRef") or {}

    for i, line in enumerate(ensure_list(txn.get("Line")), start=1):
        if not isinstance(line, dict):
            continue

        detail_type, detail = get_any_detail(line)
        if not detail:
            continue

        # Saltar lineas de subtotal/grupo que no aportan tax code transaccional.
        if detail_type in ("SubTotalLineDetail", "DescriptionOnly", "DiscountLineDetail"):
            continue

        tax_ref = detail.get("TaxCodeRef") or {}
        tc_info = tax_code_info(tax_ref, tax_code_by_id, tax_rate_by_id)
        account_id, account_name = extract_line_account(detail)
        item_id, item_name = extract_line_item(detail)

        rows.append({
            "Grupo": group,
            "TipoTransaccion": entity,
            "TxnId": trim(txn.get("Id")),
            "SyncToken": trim(txn.get("SyncToken")),
            "Fecha": trim(txn.get("TxnDate")),
            "NumeroDocumento": trim(txn.get("DocNumber")),
            "ClienteProveedorId": party_id,
            "ClienteProveedor": party_name,
            "Moneda": get_ref_value(currency_ref),
            "TipoCambio": trim(txn.get("ExchangeRate")),
            "TotalDocumento": signed_number(txn.get("TotalAmt"), sign),
            "TotalTaxDocumento": signed_number(total_tax, sign),
            "LineNum": i,
            "LineId": trim(line.get("Id")),
            "DetailType": detail_type,
            "DescripcionLinea": trim(line.get("Description") or detail.get("Description")),
            "MontoLinea": signed_number(line.get("Amount"), sign),
            "TaxCodeId": tc_info["TaxCodeId"],
            "TaxCodeName": tc_info["TaxCodeName"],
            "TaxRateRefIds": tc_info["TaxRateRefIds"],
            "TaxRateNames": tc_info["TaxRateNames"],
            "TaxRateValues": tc_info["TaxRateValues"],
            "CuentaId": account_id,
            "Cuenta": account_name,
            "ItemId": item_id,
            "Item": item_name,
            "PrivateNote": trim(txn.get("PrivateNote")),
        })
    return rows


def flatten_tax_lines(entity: str, group: str, sign: int, txn: dict, tax_rate_by_id):
    rows = []
    txn_tax = txn.get("TxnTaxDetail") or {}
    party_id, party_name = get_party(txn, group)
    currency_ref = txn.get("CurrencyRef") or {}
    tax_lines = ensure_list(txn_tax.get("TaxLine"))

    for i, tax_line in enumerate(tax_lines, start=1):
        if not isinstance(tax_line, dict):
            continue
        detail = tax_line.get("TaxLineDetail") or {}
        rate_ref = detail.get("TaxRateRef") or {}
        rate_id = get_ref_value(rate_ref)
        rate_name = get_ref_name(rate_ref)
        rate = tax_rate_by_id.get(rate_id, {})
        if not rate_name:
            rate_name = trim(rate.get("Name"))

        rows.append({
            "Grupo": group,
            "TipoTransaccion": entity,
            "TxnId": trim(txn.get("Id")),
            "Fecha": trim(txn.get("TxnDate")),
            "NumeroDocumento": trim(txn.get("DocNumber")),
            "ClienteProveedorId": party_id,
            "ClienteProveedor": party_name,
            "Moneda": get_ref_value(currency_ref),
            "TipoCambio": trim(txn.get("ExchangeRate")),
            "TotalDocumento": signed_number(txn.get("TotalAmt"), sign),
            "TotalTaxDocumento": signed_number(txn_tax.get("TotalTax", 0), sign),
            "TaxLineNum": i,
            "TaxLineAmount": signed_number(tax_line.get("Amount"), sign),
            "TaxRateRefId": rate_id,
            "TaxRateName": rate_name,
            "TaxRateValueCatalogo": trim(rate.get("RateValue")),
            "TaxPercentPayload": trim(detail.get("TaxPercent")),
            "NetAmountTaxable": signed_number(detail.get("NetAmountTaxable"), sign),
            "PercentBased": trim(detail.get("PercentBased")),
        })
    return rows


# ============================================================
# ESCRITURA DE ARCHIVOS
# ============================================================


def write_json(path: Path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def excel_value(value):
    """Convierte valores complejos a texto para evitar celdas inválidas."""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def agregar_hoja_tabla(wb, sheet_name: str, table_name: str, rows: list, fieldnames: list):
    """Agrega una hoja con encabezados y tabla estructurada de Excel."""
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font, PatternFill, Alignment

    ws = wb.create_sheet(title=sheet_name[:31])
    ws.append(fieldnames)

    for row in rows:
        ws.append([excel_value(row.get(field, "")) for field in fieldnames])

    # Encabezado visible incluso cuando no hay registros.
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False

    # Tabla estructurada solo si hay al menos una fila de datos.
    if len(rows) > 0 and len(fieldnames) > 0:
        last_col = get_column_letter(len(fieldnames))
        last_row = len(rows) + 1
        tab = Table(displayName=table_name, ref=f"A1:{last_col}{last_row}")
        style = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        tab.tableStyleInfo = style
        ws.add_table(tab)
    elif len(fieldnames) > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(fieldnames))}1"

    # Formatos y anchos.
    numeric_keywords = (
        "Total", "Monto", "Amount", "Tax", "RateValue", "RateValues",
        "TipoCambio", "ExchangeRate", "NetAmount", "Percent",
    )
    text_keywords = (
        "Id", "TxnId", "SyncToken", "NumeroDocumento", "TaxCodeId",
        "TaxRateRefId", "TaxRateRefIds", "CuentaId", "ItemId",
        "ClienteProveedorId",
    )

    for col_idx, field in enumerate(fieldnames, start=1):
        letter = get_column_letter(col_idx)
        values = [field] + [trim(row.get(field, "")) for row in rows[:200]]
        width = min(max(max((len(v) for v in values), default=10) + 2, 10), 45)
        ws.column_dimensions[letter].width = width

        is_text = any(k.lower() in field.lower() for k in text_keywords)
        is_num = any(k.lower() in field.lower() for k in numeric_keywords) and not is_text

        for cell in ws[letter][1:]:
            if is_text:
                cell.number_format = "@"
            elif is_num:
                cell.number_format = "#,##0.00"
            if isinstance(cell.value, str) and len(cell.value) > 60:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    return ws


def crear_workbook_excel(
    output_path: Path,
    desde: str,
    hasta: str,
    ventas_rows: list,
    compras_rows: list,
    taxline_rows: list,
    tax_codes_rows: list,
    tax_rates_rows: list,
    detalle_fields: list,
    taxline_fields: list,
):
    """Crea un Excel .xlsx con tablas reales, evitando CSV/comas."""
    try:
        from openpyxl import Workbook
        from openpyxl.worksheet.table import Table, TableStyleInfo
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError(
            "Falta la libreria openpyxl. Instalela con: pip install openpyxl"
        ) from exc

    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws.sheet_view.showGridLines = False

    resumen_rows = [
        ["Campo", "Valor"],
        ["Fecha inicial", desde],
        ["Fecha final", hasta],
        ["Lineas ventas", len(ventas_rows)],
        ["Lineas compras", len(compras_rows)],
        ["TaxLines documento", len(taxline_rows)],
        ["TaxCodes", len(tax_codes_rows)],
        ["TaxRates", len(tax_rates_rows)],
        ["Nota", "Este archivo se genera como .xlsx con tablas estructuradas; no usa CSV separado por comas."],
    ]
    for row in resumen_rows:
        ws.append(row)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 95
    ws["B9"].alignment = Alignment(wrap_text=True)

    tab = Table(displayName="tblResumen", ref=f"A1:B{len(resumen_rows)}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)

    agregar_hoja_tabla(wb, "Ventas_Detalle", "tblVentasDetalle", ventas_rows, detalle_fields)
    agregar_hoja_tabla(wb, "Compras_Detalle", "tblComprasDetalle", compras_rows, detalle_fields)
    agregar_hoja_tabla(wb, "TaxLines_Documento", "tblTaxLinesDocumento", taxline_rows, taxline_fields)
    agregar_hoja_tabla(wb, "TaxCodes", "tblTaxCodes", tax_codes_rows, list(tax_codes_rows[0].keys()) if tax_codes_rows else ["Id", "Name", "Description", "Active", "Taxable", "TaxRateIds", "TaxRateNames", "TaxRateValues", "RawJson"])
    agregar_hoja_tabla(wb, "TaxRates", "tblTaxRates", tax_rates_rows, list(tax_rates_rows[0].keys()) if tax_rates_rows else ["Id", "Name", "Description", "Active", "RateValue", "SpecialTaxType", "AgencyRefId", "AgencyRefName", "RawJson"])

    wb.save(output_path)


def flatten_tax_codes(tax_codes: list, tax_rate_by_id: dict):
    rows = []
    for tc in tax_codes:
        rate_ids = extract_tax_rate_refs_from_taxcode(tc)
        rate_names = []
        rate_values = []
        for rid in rate_ids:
            rate = tax_rate_by_id.get(rid, {})
            rate_names.append(trim(rate.get("Name")))
            rate_values.append(trim(rate.get("RateValue")))

        rows.append({
            "Id": trim(tc.get("Id")),
            "Name": trim(tc.get("Name")),
            "Description": trim(tc.get("Description")),
            "Active": trim(tc.get("Active")),
            "Taxable": trim(tc.get("Taxable")),
            "TaxRateIds": ";".join(rate_ids),
            "TaxRateNames": ";".join(rate_names),
            "TaxRateValues": ";".join(rate_values),
            "RawJson": json.dumps(tc, ensure_ascii=False),
        })
    return rows


def flatten_tax_rates(tax_rates: list):
    rows = []
    for tr in tax_rates:
        agency_ref = tr.get("AgencyRef") or {}
        rows.append({
            "Id": trim(tr.get("Id")),
            "Name": trim(tr.get("Name")),
            "Description": trim(tr.get("Description")),
            "Active": trim(tr.get("Active")),
            "RateValue": trim(tr.get("RateValue")),
            "SpecialTaxType": trim(tr.get("SpecialTaxType")),
            "AgencyRefId": get_ref_value(agency_ref),
            "AgencyRefName": get_ref_name(agency_ref),
            "RawJson": json.dumps(tr, ensure_ascii=False),
        })
    return rows


# ============================================================
# MAIN
# ============================================================


def main():
    parser = argparse.ArgumentParser(description="Descarga informacion fiscal de QBO por API.")
    parser.add_argument("--desde", help="Fecha inicial en formato DDMMYYYY")
    parser.add_argument("--hasta", help="Fecha final en formato DDMMYYYY")
    args = parser.parse_args()

    if args.desde:
        desde = parse_fecha_ddmmyyyy(args.desde)
    else:
        desde = pedir_fecha("Fecha inicial")

    if args.hasta:
        hasta = parse_fecha_ddmmyyyy(args.hasta)
    else:
        hasta = pedir_fecha("Fecha final")

    if desde > hasta:
        raise ValueError("La fecha inicial no puede ser mayor que la fecha final.")

    desde_compact = fecha_compacta(desde)
    hasta_compact = fecha_compacta(hasta)
    output_dir = crear_output_dir(desde_compact, hasta_compact)
    raw_dir = output_dir / "JSON_Raw"
    raw_dir.mkdir(parents=True, exist_ok=True)

    print("\n============================================================")
    print(f"DESCARGADOR QBO TAX {VERSION}")
    print("============================================================")
    print(f"Carpeta del script : {SCRIPT_DIR}")
    print(f"Carpeta de salida : {output_dir}")
    print(f"JSON crudos       : {raw_dir}")
    print("Salida principal  : Excel .xlsx con tablas estructuradas")
    print("CSV               : NO genera CSV")
    print("============================================================\n")

    log = setup_logging(output_dir)
    where_dates = f"TxnDate >= '{desde}' AND TxnDate <= '{hasta}'"

    log.info(f"Version script: {VERSION}")
    log.info(f"Rango solicitado: {desde} a {hasta}")
    log.info(f"Carpeta de salida: {output_dir}")
    creds = cargar_credenciales()
    qbo = QBOClient(creds, log)

    tax_codes, tax_rates, tax_code_by_id, tax_rate_by_id = consultar_catalogos_tax(qbo, log)

    ventas_rows = []
    compras_rows = []
    taxline_rows = []
    raw_summary = {}

    entidades = SALES_ENTITIES + PURCHASE_ENTITIES

    for entity, group, sign in entidades:
        log.info(f"Consultando {entity}...")
        try:
            registros = qbo.query_entity_paged(entity, where_dates)
            log.info(f"  {entity}: {len(registros)} registros")
        except QBOError as exc:
            log.warning(f"  No se pudo consultar {entity}: HTTP {exc.status} - {exc.body[:250]}")
            registros = []

        raw_summary[entity] = registros
        raw_path = raw_dir / f"QBO_RAW_{entity}_{desde_compact}_{hasta_compact}.json"
        write_json(raw_path, registros)

        for txn in registros:
            line_rows = flatten_transaction_lines(entity, group, sign, txn, tax_code_by_id, tax_rate_by_id)
            doc_tax_rows = flatten_tax_lines(entity, group, sign, txn, tax_rate_by_id)
            if group == "Ventas":
                ventas_rows.extend(line_rows)
            else:
                compras_rows.extend(line_rows)
            taxline_rows.extend(doc_tax_rows)

    # Campos ordenados para archivos principales
    detalle_fields = [
        "Grupo", "TipoTransaccion", "TxnId", "SyncToken", "Fecha", "NumeroDocumento",
        "ClienteProveedorId", "ClienteProveedor", "Moneda", "TipoCambio",
        "TotalDocumento", "TotalTaxDocumento", "LineNum", "LineId", "DetailType",
        "DescripcionLinea", "MontoLinea", "TaxCodeId", "TaxCodeName", "TaxRateRefIds",
        "TaxRateNames", "TaxRateValues", "CuentaId", "Cuenta", "ItemId", "Item", "PrivateNote",
    ]

    taxline_fields = [
        "Grupo", "TipoTransaccion", "TxnId", "Fecha", "NumeroDocumento",
        "ClienteProveedorId", "ClienteProveedor", "Moneda", "TipoCambio",
        "TotalDocumento", "TotalTaxDocumento", "TaxLineNum", "TaxLineAmount",
        "TaxRateRefId", "TaxRateName", "TaxRateValueCatalogo", "TaxPercentPayload",
        "NetAmountTaxable", "PercentBased",
    ]

    tax_codes_rows = flatten_tax_codes(tax_codes, tax_rate_by_id)
    tax_rates_rows = flatten_tax_rates(tax_rates)

    path_excel = output_dir / f"QBO_Fiscal_Tax_{desde_compact}_{hasta_compact}.xlsx"
    path_raw_all = raw_dir / f"QBO_RAW_Tax_Transacciones_{desde_compact}_{hasta_compact}.json"

    crear_workbook_excel(
        path_excel,
        desde,
        hasta,
        ventas_rows,
        compras_rows,
        taxline_rows,
        tax_codes_rows,
        tax_rates_rows,
        detalle_fields,
        taxline_fields,
    )
    write_json(path_raw_all, raw_summary)

    log.info("Proceso terminado.")
    log.info(f"  Excel fiscal: {path_excel.name}")
    log.info(f"  Ventas detalle: {len(ventas_rows)} lineas")
    log.info(f"  Compras detalle: {len(compras_rows)} lineas")
    log.info(f"  TaxLines documento: {len(taxline_rows)} lineas")
    log.info(f"  TaxCodes: {len(tax_codes_rows)} registros")
    log.info(f"  TaxRates: {len(tax_rates_rows)} registros")
    log.info(f"  JSON crudos: {raw_dir}")

    print("\nProceso terminado correctamente.")
    print("\nCarpeta creada/usada:")
    print(f"  {output_dir}")
    print("\nArchivo principal Excel:")
    print(f"  {path_excel}")
    print("\nJSON crudos:")
    print(f"  {raw_dir}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nProceso cancelado por el usuario.")
        sys.exit(130)
    except Exception as exc:
        print(f"\nERROR: {exc}")
        sys.exit(1)
