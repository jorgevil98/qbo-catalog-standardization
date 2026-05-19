"""
cargar_a_qbo_liberacion_v13_diccionario_qbo.py
---------------------------
Carga catalogo de cuentas a QBO via API directa (sin SaasAnt).

Lee la plantilla de homologacion V1.2 y ejecuta sobre QBO:
  1. Inactivar cuentas marcadas Inactivar=Si
  2. Crear/actualizar cuentas asignadas (por niveles)
  3. Crear cuentas nuevas del catalogo estandar (por niveles)

Uso:
  python cargar_a_qbo.py                              (abre selectores)
  python cargar_a_qbo.py plantilla.xlsm               (selector solo del export)
  python cargar_a_qbo.py plantilla.xlsm export.xlsx   (sin selectores)

Flags:
  --dry-run             Simula sin escribir en QBO (recomendado primera vez)
  --solo-inactivar      Solo procesa inactivaciones, ignora updates/adds
  --solo-nivel N        Procesa solo el nivel N (1, 2, 3...)
  --max N               Procesa max N cuentas (para pruebas pequenas)
  --pausar              Pide confirmacion antes de cada bloque
  --omitir-preflight    Omite validacion previa tabla_org vs QBO real

Credenciales: se selecciona manualmente el archivo JSON de credenciales antes de iniciar.
"""

import sys
import os
import socket
import json
import time
import base64
import logging
import argparse
import re
from datetime import datetime
from pathlib import Path
from urllib import request, parse, error

# ============================================================
# REUSAR LOGICA DEL SCRIPT DE EXCEL
# ============================================================

# Asumimos que estandarizar_qbo.py esta en la misma carpeta
SCRIPT_DIR = Path(__file__).parent.resolve()
sys.path.insert(0, str(SCRIPT_DIR))

try:
    from estandarizar_qbo import (
        leer_tabla_org, leer_tabla_std,
        traducir_tipos, traducir_moneda,
        calcular_nivel, obtener_parent_corto, obtener_nombre_corto,
        normalizar, trim,
        MAPEO_MONEDA,
    )
except ImportError:
    print("ERROR: No se encuentra estandarizar_qbo.py en la misma carpeta.")
    print("Asegurate de tener ambos archivos juntos.")
    sys.exit(1)


# ============================================================
# CONFIGURACION DE LOGGING
# ============================================================

def setup_logging():
    log_path = SCRIPT_DIR / "carga_qbo.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ]
    )
    return logging.getLogger("qbo_carga")


# ============================================================
# CREDENCIALES (archivo separado)
# ============================================================

CREDENCIALES_PATH = None


def cargar_credenciales(path_credenciales):
    """Carga credenciales desde el JSON seleccionado por el usuario."""
    path = Path(path_credenciales).resolve()
    if not path.exists():
        print(f"\nERROR: No existe el archivo de credenciales seleccionado: {path}\n")
        sys.exit(1)

    creds = json.loads(path.read_text(encoding="utf-8"))

    requeridos = ["client_id", "client_secret", "refresh_token", "realm_id", "environment"]
    faltantes = [k for k in requeridos if not trim(creds.get(k))]
    if faltantes:
        print(f"\nERROR: El archivo de credenciales no tiene estos campos: {', '.join(faltantes)}\n")
        sys.exit(1)

    if "PEGAR_" in creds.get("client_id", ""):
        print(f"\nERROR: El archivo seleccionado parece una plantilla vacia: {path.name}\n")
        sys.exit(1)

    env = creds.get("environment")
    if env not in API_BASE:
        print(f"\nERROR: environment debe ser 'production' o 'sandbox'. Valor actual: {env}\n")
        sys.exit(1)

    return creds, path


def guardar_credenciales(creds, path_credenciales):
    """Reescribe el archivo de credenciales seleccionado cuando rota el refresh_token."""
    Path(path_credenciales).resolve().write_text(json.dumps(creds, indent=2), encoding="utf-8")


# ============================================================
# URLs DE INTUIT
# ============================================================

TOKEN_URL = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer"

API_BASE = {
    "production": "https://quickbooks.api.intuit.com",
    "sandbox":    "https://sandbox-quickbooks.api.intuit.com",
}


# ============================================================
# CLIENTE API
# ============================================================

class QBOClient:
    """Cliente para hablar con QBO via API REST."""

    def __init__(self, credenciales, log, credenciales_path=None):
        self.creds = credenciales
        self.creds_path = credenciales_path
        self.log = log
        self.access_token = None
        self.base_url = API_BASE[credenciales["environment"]]
        self.realm_id = credenciales["realm_id"]

    def refresh_access_token(self):
        """Obtiene un access_token nuevo usando el refresh_token."""
        self.log.info("Refrescando access token...")

        auth = base64.b64encode(
            f"{self.creds['client_id']}:{self.creds['client_secret']}".encode()
        ).decode()
        headers = {
            "Authorization": f"Basic {auth}",
            "Content-Type":  "application/x-www-form-urlencoded",
            "Accept":        "application/json",
        }
        data = parse.urlencode({
            "grant_type":    "refresh_token",
            "refresh_token": self.creds["refresh_token"],
        }).encode()

        req = request.Request(TOKEN_URL, data=data, headers=headers, method="POST")

        try:
            with request.urlopen(req, timeout=60) as r:
                resp = json.loads(r.read().decode())
        except error.HTTPError as e:
            body = e.read().decode()
            self.log.error(f"Error refrescando token: HTTP {e.code} - {body}")
            raise

        self.access_token = resp["access_token"]
        self.log.info(f"  Token OK (vence en {resp.get('expires_in', '?')}s)")

        # Si Intuit roto el refresh_token, actualizar archivo
        nuevo_refresh = resp.get("refresh_token")
        if nuevo_refresh and nuevo_refresh != self.creds["refresh_token"]:
            self.log.info("  Intuit roto el refresh_token, guardando el nuevo")
            self.creds["refresh_token"] = nuevo_refresh
            if self.creds_path:
                guardar_credenciales(self.creds, self.creds_path)

    def _headers(self):
        return {
            "Authorization": f"Bearer {self.access_token}",
            "Accept":        "application/json",
            "Content-Type":  "application/json",
        }

    def _request(self, method, url, body=None, intentos=3):
        """Hace un request con reintentos y captura intuit_tid."""
        if self.access_token is None:
            self.refresh_access_token()

        for intento in range(1, intentos + 1):
            try:
                data = json.dumps(body).encode() if body else None
                req = request.Request(url, data=data, headers=self._headers(), method=method)

                with request.urlopen(req, timeout=60) as r:
                    intuit_tid = r.headers.get("intuit_tid", "")
                    response_text = r.read().decode()
                    if response_text:
                        return json.loads(response_text), intuit_tid
                    return {}, intuit_tid

            except error.HTTPError as e:
                body_err = e.read().decode()
                intuit_tid = e.headers.get("intuit_tid", "")

                # 401: token expiro, refrescar y reintentar
                if e.code == 401 and intento < intentos:
                    self.log.warning(f"  401 Unauthorized, refrescando token...")
                    self.refresh_access_token()
                    continue

                # 429 o 5xx: backoff y reintentar
                if (e.code == 429 or e.code >= 500) and intento < intentos:
                    espera = 2 ** intento
                    self.log.warning(f"  HTTP {e.code}, reintentando en {espera}s... (tid: {intuit_tid})")
                    time.sleep(espera)
                    continue

                self.log.error(f"  HTTP {e.code} (tid: {intuit_tid}) - {body_err}")
                raise QBOError(e.code, body_err, intuit_tid)

            except (TimeoutError, socket.timeout) as e:
                # Si Intuit no responde dentro del timeout, no se debe caer todo el proceso.
                # Se reintenta; si agota intentos, se registra como QBOError para que
                # el item quede en informe y el flujo continue con la siguiente cuenta.
                if intento < intentos:
                    espera = 2 ** intento
                    self.log.warning(f"  TIMEOUT API QBO, reintentando en {espera}s... ({e})")
                    time.sleep(espera)
                    continue
                self.log.error(f"  TIMEOUT API QBO despues de {intentos} intentos: {e}")
                raise QBOError(408, f"Timeout API QBO despues de {intentos} intentos: {e}", "")

            except error.URLError as e:
                if intento < intentos:
                    espera = 2 ** intento
                    self.log.warning(f"  ERROR RED/API QBO, reintentando en {espera}s... ({e})")
                    time.sleep(espera)
                    continue
                self.log.error(f"  ERROR RED/API QBO despues de {intentos} intentos: {e}")
                raise QBOError(599, f"Error de red/API QBO despues de {intentos} intentos: {e}", "")

    def query(self, sql):
        """Ejecuta query SQL-like contra QBO."""
        url = f"{self.base_url}/v3/company/{self.realm_id}/query?query={parse.quote(sql)}&minorversion=70"
        resp, _ = self._request("GET", url)
        return resp.get("QueryResponse", {})

    def listar_cuentas(self):
        """Lista TODAS las cuentas de QBO (paginado)."""
        cuentas = []
        start = 1
        page_size = 1000
        while True:
            qr = self.query(f"SELECT * FROM Account STARTPOSITION {start} MAXRESULTS {page_size}")
            batch = qr.get("Account", [])
            cuentas.extend(batch)
            if len(batch) < page_size:
                break
            start += page_size
        return cuentas

    def obtener_home_currency(self):
        """Obtiene la moneda local de la compania desde Preferences.
        Si QBO no devuelve el dato, el caller decide el fallback.
        """
        try:
            qr = self.query("SELECT * FROM Preferences")
            prefs = (qr.get("Preferences") or [{}])[0]
            cp = prefs.get("CurrencyPrefs") or {}
            hc = cp.get("HomeCurrency") or {}
            if isinstance(hc, dict):
                return normalizar_currency_ref(hc.get("value") or hc.get("name") or "")
            return normalizar_currency_ref(hc)
        except Exception as e:
            self.log.warning(f"  No se pudo leer Preferences.HomeCurrency: {e}")
            return None

    def crear_cuenta(self, payload):
        """Crea una cuenta. Devuelve el Account creado."""
        url = f"{self.base_url}/v3/company/{self.realm_id}/account?minorversion=70"
        resp, tid = self._request("POST", url, body=payload)
        return resp.get("Account", {}), tid

    def actualizar_cuenta(self, payload):
        """Actualiza una cuenta existente (sparse update)."""
        # Para update, payload debe traer Id, SyncToken, y "sparse":true
        url = f"{self.base_url}/v3/company/{self.realm_id}/account?minorversion=70"
        resp, tid = self._request("POST", url, body=payload)
        return resp.get("Account", {}), tid


class QBOError(Exception):
    def __init__(self, status, body, intuit_tid):
        self.status = status
        self.body = body
        self.intuit_tid = intuit_tid
        super().__init__(f"HTTP {status} (tid: {intuit_tid}): {body}")


# ============================================================
# LOGICA DE NEGOCIO
# ============================================================

def construir_payload_create(name, account_type, account_subtype,
                             account_number, parent_id, currency_ref):
    """Arma el JSON para crear una cuenta nueva."""
    payload = {
        "Name": name,
        "AccountType": account_type,
    }
    if account_subtype:
        payload["AccountSubType"] = account_subtype
    if account_number:
        payload["AcctNum"] = str(account_number)
    if parent_id:
        payload["ParentRef"] = {"value": str(parent_id)}
        payload["SubAccount"] = True
    if currency_ref:
        payload["CurrencyRef"] = {"value": currency_ref}
    return payload


def construir_payload_update(cuenta_qbo, nuevo_name=None, nuevo_acctnum=None,
                             nuevo_parent_id=None, vaciar_parent=False,
                             activa=None, nuevo_account_type=None,
                             nuevo_account_subtype=None):
    """Arma payload de update (sparse) sobre una cuenta existente."""
    payload = {
        "Id": cuenta_qbo["Id"],
        "SyncToken": cuenta_qbo["SyncToken"],
        "sparse": True,
    }
    if nuevo_name is not None:
        payload["Name"] = nuevo_name
    if nuevo_acctnum is not None:
        payload["AcctNum"] = str(nuevo_acctnum)
    # En UPDATE no se envia AccountType ni AccountSubType.
    # QBO puede rechazar cambios de tipo/detalle en cuentas con subcuentas
    # o cuentas especiales como Opening Balance Equity. Los parametros se
    # conservan por compatibilidad de firma, pero se ignoran a proposito.
    if vaciar_parent:
        payload["SubAccount"] = False
        # No sobrescribir nuevo_name si el caller ya lo envio.
        # Esto es critico en la preparacion A#: si se vacia el parent
        # y se deja el nombre corto original, QBO puede devolver Duplicate Name.
        payload.setdefault("Name", cuenta_qbo.get("Name", ""))
        # No enviar AccountType aqui. Antes se enviaba para vaciar parent,
        # pero eso provoca errores reales en QBO como:
        # "You cannot change the detail type of an account to Opening Balance Equity".
        # Para sparse update basta con Id, SyncToken, Name/AcctNum y SubAccount=False.
    elif nuevo_parent_id is not None:
        payload["ParentRef"] = {"value": str(nuevo_parent_id)}
        payload["SubAccount"] = True
    if activa is not None:
        payload["Active"] = activa
    return payload


def normalizar_currency_ref(moneda_str):
    """Convierte 'Costa Rica Colon' o 'CRC' al codigo que QBO usa en CurrencyRef."""
    if not moneda_str:
        return None
    s = trim(moneda_str).upper()
    # Mapeos directos
    mapeo = {
        "CRC": "CRC",
        "COSTA RICA COLON": "CRC",
        "COSTA RICAN COLON": "CRC",
        "USD": "USD",
        "UNITED STATES DOLLAR": "USD",
        "EUR": "EUR",
    }
    return mapeo.get(s, s if len(s) == 3 else None)

def normalizar_espacios(s):
    """Normaliza SOLO espacios: trim y colapsa espacios internos. No cambia tildes ni mayusculas."""
    return re.sub(r"\s+", " ", trim(s))


def clave_espacios(s):
    """Clave de comparacion: solo espacios + casefold. No elimina tildes."""
    return normalizar_espacios(s).casefold()


def es_cuenta_qbo_protegida(cuenta_qbo):
    """
    Criterio v4: cuenta de sistema SOLO si:
      1) El nombre corto/FQN coincide exactamente con uno de los nombres definidos; y
      2) la cuenta no tiene Account Number.

    No se usa TaxAccount=True ni palabras genericas como "impuesto" porque generan
    falsos positivos en cuentas normales del catalogo.
    """
    if not cuenta_qbo:
        return False

    acctnum = trim(cuenta_qbo.get("AcctNum"))
    if acctnum:
        return False

    nombre = clave_espacios(cuenta_qbo.get("Name"))
    full_name = clave_espacios(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name"))

    nombres_sistema = {
        "fondos sin depositar",
        "undeposited funds",
        "iva suspense",
        "retained earnings",
        "opening balance equity",
        "fondos propios del saldo inicial",
        "gastos de pagos de facturas de proveedores en efectivo sin aplicar",
        "unapplied cash bill payment expense",
        "unapplied cash payment income",
        "activo de inventario",
        "inventory asset",
        "uncategorised asset",
        "uncategorized asset",
        "uncategorised income",
        "uncategorized income",
        "uncategorised expense",
        "uncategorized expense",
    }

    return nombre in nombres_sistema or full_name in nombres_sistema


API_TYPE_FIXES = {
    # Correcciones API QBO para AccountType.
    # El API no acepta valores en español como "Otros ingresos".
    "Otros ingresos": "Other Income",
    "Otros Ingresos": "Other Income",
    "Otros gastos": "Other Expense",
    "Otros Gastos": "Other Expense",
    "Ingresos": "Income",
    "Ingreso": "Income",
    "Gastos": "Expense",
    "Gasto": "Expense",
    "Costo de ventas": "Cost of Goods Sold",
    "Costos de ventas": "Cost of Goods Sold",
    "Costo de las ventas": "Cost of Goods Sold",
    "Banco": "Bank",
    "Bancos": "Bank",
    "Efectivo y equivalentes de efectivo": "Bank",
    "Cuentas por cobrar": "Accounts Receivable",
    "Cuentas por cobrar (C/C)": "Accounts Receivable",
    "Cuentas por cobrar (CC)": "Accounts Receivable",
    "Cuentas por pagar": "Accounts Payable",
    "Cuentas por pagar (C/P)": "Accounts Payable",
    "Cuentas por pagar (CP)": "Accounts Payable",
    "Tarjeta de crédito": "Credit Card",
    "Tarjetas de crédito": "Credit Card",
    "Activo fijo": "Fixed Asset",
    "Activos fijos": "Fixed Asset",
    "Otros activos": "Other Asset",
    "Activos no corrientes": "Other Asset",
    "Activo corriente": "Other Current Asset",
    "Activos Corrientes": "Other Current Asset",
    "Activos corrientes": "Other Current Asset",
    "Otros activos corrientes": "Other Current Asset",
    "Pasivo corriente": "Other Current Liability",
    "Pasivos corrientes": "Other Current Liability",
    "Tipo de cuenta de otros pasivos no corrientes": "Other Current Liability",
    "Pasivo no corriente": "Long Term Liability",
    "Pasivos no corrientes": "Long Term Liability",
    "Pasivo a largo plazo": "Long Term Liability",
    "Patrimonio": "Equity",
    "Fondos propios del propietario": "Equity",
    "Fondos propios del propertario": "Equity",
}

# Diccionario adicional para preflight y ejecución API.
# La función traducir_tipos() del archivo estandarizar_qbo.py traduce por par
# Tipo/Subtipo, pero en preflight se estaba quedando corta cuando el texto venía
# en español o con variaciones de QBO/SaasAnt. Este diccionario evita falsos
# positivos como Licencias vs Licenses y corrige tipos españoles de tabla_org.
TYPE_ALIAS_API = {
    normalizar(k): v for k, v in API_TYPE_FIXES.items()
}

SUBTYPE_ALIAS_API = {
    # Bancos / efectivo
    normalizar("Efectivo disponible"): "CashOnHand",
    normalizar("Efectivo y equivalentes de efectivo"): "CashAndCashEquivalents",
    normalizar("Mercado Monetario"): "MoneyMarket",
    normalizar("Money Market"): "MoneyMarket",

    # CxC / CxP
    normalizar("Cuentas por cobrar (C/C)"): "AccountsReceivable",
    normalizar("Cuentas por cobrar (CC)"): "AccountsReceivable",
    normalizar("Cuentas por cobrar"): "AccountsReceivable",
    normalizar("Cuentas por pagar (C/P)"): "AccountsPayable",
    normalizar("Cuentas por pagar (CP)"): "AccountsPayable",
    normalizar("Cuentas por pagar"): "AccountsPayable",

    # Activos
    normalizar("Gastos pagados por anticipado"): "PrepaidExpenses",
    normalizar("Otros activos corrientes"): "OtherCurrentAssets",
    normalizar("Activos disponibles para venta"): "AssetsAvailableForSale",
    normalizar("Inventario"): "Inventory",
    normalizar("Otros activos fijos"): "OtherFixedAssets",
    normalizar("Other fixed assets"): "OtherFixedAssets",
    normalizar("OtherFixedAssets"): "OtherFixedAssets",
    normalizar("Licencias"): "Licenses",
    normalizar("Licenses"): "Licenses",
    normalizar("Otros activos no corrientes"): "OtherLongTermAssets",
    normalizar("Otros activos a largo plazo"): "OtherLongTermAssets",
    normalizar("Other Long Term Assets"): "OtherLongTermAssets",
    normalizar("Other Long-term Assets"): "OtherLongTermAssets",
    normalizar("OtherLongTermAssets"): "OtherLongTermAssets",
    normalizar("Depósitos en garantía"): "SecurityDeposits",
    normalizar("Depositos en garantia"): "SecurityDeposits",
    normalizar("Security Deposits"): "SecurityDeposits",
    normalizar("SecurityDeposits"): "SecurityDeposits",

    # Pasivos
    normalizar("Otros pasivos corrientes"): "CurrentLiabilities",
    normalizar("Current Liabilities"): "CurrentLiabilities",
    normalizar("CurrentLiabilities"): "CurrentLiabilities",
    normalizar("Otros pasivos no corrientes"): "OtherLongTermLiabilities",
    normalizar("OtherLongTermLiabilities"): "OtherLongTermLiabilities",
    normalizar("Deuda a largo plazo"): "OtherLongTermLiabilities",
    normalizar("Impuestos sobre servicios y ventas por pagar"): "GlobalTaxPayable",
    normalizar("Sales and Service tax payable"): "GlobalTaxPayable",
    normalizar("SalesTaxPayable"): "GlobalTaxPayable",
    normalizar("GlobalTaxPayable"): "GlobalTaxPayable",

    # Patrimonio
    normalizar("Capital Social"): "ShareCapital",
    normalizar("Contribuciones de socio"): "ShareCapital",
    normalizar("Ganancia acumulada"): "RetainedEarnings",
    normalizar("Dividendo desembolsado"): "DividendDisbursed",

    # Ingresos / costos / gastos
    normalizar("Ingresos de ventas de productos"): "SalesOfProductIncome",
    normalizar("Ingreso por ventas de productos"): "SalesOfProductIncome",
    normalizar("Ingreso por tasas/servicios"): "ServiceFeeIncome",
    normalizar("Otros ingresos varios"): "OtherMiscellaneousIncome",
    normalizar("Other Miscellaneous Income"): "OtherMiscellaneousIncome",
    normalizar("Other Income"): "OtherMiscellaneousIncome",
    normalizar("OtherIncome"): "OtherMiscellaneousIncome",
    normalizar("Otros costos de las ventas - CDS"): "OtherCostsOfServiceCos",
    normalizar("Otros costos de ventas - CDS"): "OtherCostsOfServiceCos",
    normalizar("Gastos administrativos generales y de oficina"): "OfficeGeneralAdministrativeExpenses",
    normalizar("AdministrativeExpenses"): "OfficeGeneralAdministrativeExpenses",
    normalizar("Office/General Administrative Expenses"): "OfficeGeneralAdministrativeExpenses",
    normalizar("Gastos de nominas"): "PayrollExpenses",
    normalizar("Pérdida o ganancia de cambio"): "ExchangeGainOrLoss",
    normalizar("Perdida o ganancia de cambio"): "ExchangeGainOrLoss",
    normalizar("Exchange Gain or Loss"): "ExchangeGainOrLoss",
    normalizar("Otros gastos"): "OtherMiscellaneousExpense",
    normalizar("Otros gastos varios"): "OtherMiscellaneousExpense",
    normalizar("Other external services"): "OtherMiscellaneousExpense",
    normalizar("OtherMiscellaneousServiceCost"): "OtherMiscellaneousExpense",
    normalizar("OtherMiscellaneousExpense"): "OtherMiscellaneousExpense",
}

# Correcciones específicas por par Tipo/Subtipo.
# Tienen prioridad sobre traducir_tipos() porque corrigen casos donde el diccionario
# heredado trae una combinación incorrecta para el catálogo real de QBO.
TYPE_SUBTYPE_PAIR_FIXES = {
    # Pasivos: el subtipo define si es corriente o no corriente.
    (normalizar("Tipo de cuenta de otros pasivos no corrientes"), normalizar("Otros pasivos corrientes")): ("Other Current Liability", "CurrentLiabilities"),
    (normalizar("Pasivos corrientes"), normalizar("Otros pasivos corrientes")): ("Other Current Liability", "CurrentLiabilities"),
    (normalizar("Pasivos no corrientes"), normalizar("Otros pasivos no corrientes")): ("Long Term Liability", "OtherLongTermLiabilities"),
    (normalizar("Pasivo a largo plazo"), normalizar("Deuda a largo plazo")): ("Long Term Liability", "OtherLongTermLiabilities"),

    # Activos: según la lista de QBO, Licenses y Other Long-term Assets son Other Asset,
    # no Fixed Asset. Other fixed assets sí es Fixed Asset.
    (normalizar("Activos no corrientes"), normalizar("Licencias")): ("Other Asset", "Licenses"),
    (normalizar("Otros activos"), normalizar("Licencias")): ("Other Asset", "Licenses"),
    (normalizar("Activos fijos"), normalizar("Licencias")): ("Other Asset", "Licenses"),
    (normalizar("Activos no corrientes"), normalizar("Otros activos no corrientes")): ("Other Asset", "OtherLongTermAssets"),
    (normalizar("Otros activos"), normalizar("Otros activos no corrientes")): ("Other Asset", "OtherLongTermAssets"),
    (normalizar("Activos fijos"), normalizar("Otros activos no corrientes")): ("Other Asset", "OtherLongTermAssets"),
    (normalizar("Activos fijos"), normalizar("Otros activos fijos")): ("Fixed Asset", "OtherFixedAssets"),
    (normalizar("Activo fijo"), normalizar("Otros activos fijos")): ("Fixed Asset", "OtherFixedAssets"),

    (normalizar("Otros gastos"), normalizar("Otros gastos")): ("Other Expense", "OtherMiscellaneousExpense"),
    (normalizar("Otros gastos"), normalizar("Otros gastos varios")): ("Other Expense", "OtherMiscellaneousExpense"),
    (normalizar("Tipo de cuenta de otros pasivos no corrientes"), normalizar("Impuestos sobre servicios y ventas por pagar")): ("Other Current Liability", "GlobalTaxPayable"),
}


def normalizar_tipo_api(tipo):
    tp = trim(tipo)
    if not tp:
        return ""
    if tp in API_TYPE_FIXES:
        return API_TYPE_FIXES[tp]
    return TYPE_ALIAS_API.get(normalizar(tp), tp)


API_SUBTYPE_FIXES = {
    # Correcciones API QBO: SaasAnt acepta textos legibles, pero el API espera enums.
    "Money Market": "MoneyMarket",
    "AdministrativeExpenses": "OfficeGeneralAdministrativeExpenses",
    "Office/General Administrative Expenses": "OfficeGeneralAdministrativeExpenses",
    "Other Miscellaneous Income": "OtherMiscellaneousIncome",
    "Other external services": "OtherMiscellaneousExpense",
    "Exchange Gain or Loss": "ExchangeGainOrLoss",
    "Sales and Service tax payable": "GlobalTaxPayable",
    "SalesTaxPayable": "GlobalTaxPayable",
    "Otros ingresos": "OtherMiscellaneousIncome",
    "Other Income": "OtherMiscellaneousIncome",
    "OtherIncome": "OtherMiscellaneousIncome",
    "Licencias": "Licenses",
    "Otros pasivos corrientes": "CurrentLiabilities",
    "Otros pasivos no corrientes": "OtherLongTermLiabilities",
    "Otros gastos": "OtherMiscellaneousExpense",
    "Otros gastos varios": "OtherMiscellaneousExpense",
}


def normalizar_subtipo_api(subtipo):
    st = trim(subtipo)
    if not st:
        return ""
    if st in API_SUBTYPE_FIXES:
        return API_SUBTYPE_FIXES[st]
    return SUBTYPE_ALIAS_API.get(normalizar(st), st)


def traducir_tipos_api_qbo(tipo, subtipo):
    """Traduce Tipo/Subtipo de plantilla a enums QBO.

    Orden:
      1. Corrección específica por par Tipo/Subtipo.
      2. Diccionario heredado traducir_tipos().
      3. Normalizadores individuales de tipo y subtipo.

    Esto evita falsos errores de preflight por textos españoles como
    'Licencias', 'Pasivos corrientes', 'Cuentas por pagar (C/P)', etc.
    """
    tipo_in = trim(tipo)
    subtipo_in = trim(subtipo)
    pair_key = (normalizar(tipo_in), normalizar(subtipo_in))
    if pair_key in TYPE_SUBTYPE_PAIR_FIXES:
        return TYPE_SUBTYPE_PAIR_FIXES[pair_key]

    try:
        tipo_api, subtipo_api = traducir_tipos(tipo_in, subtipo_in)
    except Exception:
        tipo_api, subtipo_api = tipo_in, subtipo_in

    tipo_api = normalizar_tipo_api(tipo_api or tipo_in)
    subtipo_api = normalizar_subtipo_api(subtipo_api or subtipo_in)

    # Reaplicar corrección de tipo por subtipo cuando el par heredado devolvió
    # un tipo equivocado. Ejemplo real: subtipo 'Otros pasivos corrientes' no
    # puede terminar como Long Term Liability.
    if subtipo_api == "CurrentLiabilities":
        tipo_api = "Other Current Liability"
    elif subtipo_api == "OtherLongTermLiabilities":
        tipo_api = "Long Term Liability"
    elif subtipo_api in ("Licenses", "OtherLongTermAssets", "SecurityDeposits", "Goodwill", "OrganizationalCosts", "LeaseBuyout", "AccumulatedAmortizationOfOtherAssets"):
        tipo_api = "Other Asset"
    elif subtipo_api in ("OtherFixedAssets", "Buildings", "FurnitureAndFixtures", "LeaseholdImprovements", "MachineryAndEquipment", "Vehicles", "AccumulatedDepreciation", "AccumulatedAmortization", "IntangibleAssets", "Land"):
        tipo_api = "Fixed Asset"
    elif subtipo_api == "AccountsReceivable":
        tipo_api = "Accounts Receivable"
    elif subtipo_api == "AccountsPayable":
        tipo_api = "Accounts Payable"
    elif subtipo_api == "GlobalTaxPayable":
        tipo_api = "Other Current Liability"
    elif subtipo_api == "OtherMiscellaneousExpense":
        # Mantener Other Expense si ya venía así; si venía Expense por diccionario, se respeta Expense.
        if normalizar(tipo_in) == normalizar("Otros gastos") or tipo_api == "Other Expense":
            tipo_api = "Other Expense"

    return tipo_api, subtipo_api

# ============================================================
# PROCESAMIENTO PRINCIPAL
# ============================================================

class Cargador:
    """Orquesta la carga completa a QBO."""

    def __init__(self, qbo, log, dry_run=False, pausar=False, max_cuentas=None):
        self.qbo = qbo
        self.log = log
        self.dry_run = dry_run
        self.pausar = pausar
        self.max_cuentas = max_cuentas
        # Diccionarios para resolver matches
        self.cuentas_qbo_por_num = {}
        self.cuentas_qbo_por_name = {}
        self.cuentas_qbo_por_fqn = {}  # FullyQualifiedName
        self.cuentas_qbo_por_name_esp = {}  # clave con SOLO espacios normalizados
        self.cuentas_qbo_por_fqn_esp = {}   # clave con SOLO espacios normalizados
        self.cuentas_qbo_por_id  = {}
        self.home_currency = None
        self.std_currency_by_fqn = {}
        self.std_type_by_fqn = {}
        self.std_subtype_by_fqn = {}
        # Despues de crear, indexamos por FullyQualifiedName para que las hijas encuentren su padre
        self.fqn_a_id_recien_creadas = {}
        # Contadores
        self.stats = {
            "inactivadas": 0, "creadas": 0, "actualizadas": 0,
            "errores": 0, "skipped": 0, "liberadas": 0, "sistema": 0
        }
        # Para el informe final
        self.preparadas_inactivar = []  # lista de dicts para pestana "2. Cuentas para inactivar"
        self.validacion_catalogo = []   # lista de dicts para pestana "1. Validacion de catalogo"
        self.errores_carga = []         # lista de dicts para pestana "4. Errores"
        self.liberaciones_c = []        # bitacora interna: liberaciones temporales C# (no va al informe final)
        self.cuentas_sistema = []       # lista de dicts para pestana "5. Cuentas sistema"
        self.ids_cuentas_sistema = set()
        self.ids_errores_sistema_homologacion = set()
        self.contador_a_inicial = 1     # se ajusta despues de detectar A# preexistentes
        self.contador_c_inicial = 1     # se ajusta despues de detectar C# preexistentes
        self.contador_c = 1
        self.plan_por_fqn = {}
        self.fqn_procesados_ok = set()
        self.fqn_con_error = set()
        # v9: cuentas fuente que deben liberarse con A# y recrearse, no actualizarse.
        self.extra_inactivar_rows = []
        self.extra_inactivar_ids = set()
        self.force_create_by_cuenta_nueva = {}

    def confirmar(self, mensaje):
        """Pide confirmacion si --pausar esta activo."""
        if not self.pausar:
            return True
        resp = input(f"\n  >>> {mensaje} [s/N]: ").strip().lower()
        return resp in ("s", "si", "y", "yes")

    def indexar_cuentas_qbo(self):
        """Trae todas las cuentas de QBO y las indexa."""
        self.log.info("Listando cuentas actuales en QBO...")
        cuentas = self.qbo.listar_cuentas()
        self.home_currency = self.qbo.obtener_home_currency() or "CRC"
        self.log.info(f"  {len(cuentas)} cuentas encontradas en QBO")
        self.log.info(f"  Moneda local detectada: {self.home_currency}")

        for c in cuentas:
            num = trim(c.get("AcctNum"))
            name = trim(c.get("Name"))
            fqn  = trim(c.get("FullyQualifiedName"))
            cid  = c.get("Id")
            if num:  self.cuentas_qbo_por_num[num] = c
            if name:
                self.cuentas_qbo_por_name[name] = c
                self.cuentas_qbo_por_name_esp[clave_espacios(name)] = c
            if fqn:
                self.cuentas_qbo_por_fqn[fqn] = c
                self.cuentas_qbo_por_fqn_esp[clave_espacios(fqn)] = c
            if cid:  self.cuentas_qbo_por_id[cid] = c

    # -------------------------------------------------------
    # PREFLIGHT: tabla_org vs QBO real antes de modificar
    # -------------------------------------------------------

    def _tipo_subtipo_api_para_preflight(self, tipo_plantilla, subtipo_plantilla):
        """Traduce Tipo/Subtipo de la plantilla a valores API cuando el diccionario
        permite hacerlo con seguridad. Si el tipo/subtipo no se puede traducir
        de forma confiable, devuelve None para evitar falsos positivos.
        """
        tipo_in = trim(tipo_plantilla)
        subtipo_in = trim(subtipo_plantilla)

        if not tipo_in and not subtipo_in:
            return None, None

        try:
            tipo_api, subtipo_api = traducir_tipos_api_qbo(tipo_in, subtipo_in)
        except Exception:
            tipo_api, subtipo_api = normalizar_tipo_api(tipo_in), normalizar_subtipo_api(subtipo_in)

        tipos_api_validos = {
            "Bank", "Accounts Receivable", "Other Current Asset", "Fixed Asset",
            "Other Asset", "Accounts Payable", "Credit Card",
            "Other Current Liability", "Long Term Liability", "Equity",
            "Income", "Other Income", "Cost of Goods Sold", "Expense",
            "Other Expense",
        }

        # AccountSubType en QBO normalmente es un enum sin espacios ni parentesis.
        # Si el diccionario devuelve texto descriptivo en espanol, no se compara.
        if tipo_api not in tipos_api_validos:
            tipo_api = None

        if subtipo_api:
            if re.search(r"[áéíóúÁÉÍÓÚñÑ()/]", subtipo_api) or re.search(r"\s", subtipo_api):
                subtipo_api = None

        return tipo_api, subtipo_api

    def _registrar_preflight_row(self, filas, severidad, fila_org, cuenta_qbo, metodo, motivos,
                                  tipo_tpl_api=None, subtipo_tpl_api=None):
        """Agrega una fila al reporte preflight."""
        currency_qbo = self._currency_from_account(cuenta_qbo) if cuenta_qbo else ""
        cref = cuenta_qbo.get("CurrencyRef") if cuenta_qbo else ""
        if isinstance(cref, dict):
            currency_qbo_exp = normalizar_currency_ref(cref.get("value") or cref.get("name") or "")
        else:
            currency_qbo_exp = normalizar_currency_ref(cref)

        filas.append({
            "Severidad": severidad,
            "Fila tabla_org": fila_org.get("_fila_tabla_org", ""),
            "Metodo match": metodo,
            "Cuenta_Actual plantilla": trim(fila_org.get("Cuenta_Actual")),
            "Nombre_Actual plantilla": trim(fila_org.get("Nombre_Actual")),
            "Moneda actual plantilla": trim(fila_org.get("Moneda actual") or fila_org.get("Moneda_Actual") or fila_org.get("Currency_Actual")),
            "Tipo plantilla": trim(fila_org.get("Tipo")),
            "Subtipo plantilla": trim(fila_org.get("Subtipo")),
            "Tipo plantilla API": tipo_tpl_api or "",
            "Subtipo plantilla API": subtipo_tpl_api or "",
            "QbId": cuenta_qbo.get("Id", "") if cuenta_qbo else "",
            "Cuenta QBO": trim(cuenta_qbo.get("AcctNum")) if cuenta_qbo else "",
            "Nombre QBO": trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name")) if cuenta_qbo else "",
            "Moneda QBO efectiva": currency_qbo,
            "Moneda QBO explicita": currency_qbo_exp or "",
            "Tipo QBO": trim(cuenta_qbo.get("AccountType")) if cuenta_qbo else "",
            "Subtipo QBO": trim(cuenta_qbo.get("AccountSubType")) if cuenta_qbo else "",
            "Motivo": " | ".join(motivos),
        })

    def generar_informe_preflight(self, filas, carpeta_salida):
        """Guarda Excel de diferencias de preflight en la carpeta de la plantilla."""
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter

        nombre = f"Preflight_tabla_org_vs_QBO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        path = Path(carpeta_salida) / nombre

        wb = Workbook()
        ws = wb.active
        ws.title = "Diferencias"

        headers = [
            "Severidad", "Fila tabla_org", "Metodo match",
            "Cuenta_Actual plantilla", "Nombre_Actual plantilla",
            "Moneda actual plantilla", "Tipo plantilla", "Subtipo plantilla",
            "Tipo plantilla API", "Subtipo plantilla API",
            "QbId", "Cuenta QBO", "Nombre QBO",
            "Moneda QBO efectiva", "Moneda QBO explicita",
            "Tipo QBO", "Subtipo QBO", "Motivo",
        ]

        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(color="FFFFFF", bold=True)
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(wrap_text=True, vertical="center")

        for r, row in enumerate(filas, 2):
            for c, h in enumerate(headers, 1):
                ws.cell(row=r, column=c, value=row.get(h, ""))
            sev = row.get("Severidad", "")
            if sev == "ERROR":
                fill = PatternFill("solid", fgColor="FFC7CE")
            elif sev == "ADVERTENCIA":
                fill = PatternFill("solid", fgColor="FFEB9C")
            else:
                fill = None
            if fill:
                for c in range(1, len(headers) + 1):
                    ws.cell(row=r, column=c).fill = fill

        widths = {
            1: 14, 2: 12, 3: 14, 4: 22, 5: 55, 6: 18, 7: 22, 8: 28,
            9: 20, 10: 24, 11: 12, 12: 18, 13: 60, 14: 18, 15: 18,
            16: 22, 17: 28, 18: 80,
        }
        for col_idx, width in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        wb.save(path)
        return path

    def preflight_tabla_org_vs_qbo(self, filas_org, carpeta_salida):
        """Valida que tabla_org coincida contra el catalogo real actual de QBO.

        Si hay diferencias bloqueantes, genera un Excel en la misma carpeta de la
        plantilla y devuelve False. Si todo esta conforme, devuelve True y el
        proceso puede continuar.

        La validacion busca evitar casos donde la plantilla dice USD pero QBO real
        tiene CRC, o donde cuenta/nombre/tipo no corresponden al estado actual de QBO.
        """
        self.log.info("\n" + "=" * 60)
        self.log.info("PREFLIGHT: VALIDANDO tabla_org CONTRA QBO REAL")
        self.log.info("=" * 60)

        filas_reporte = []
        errores = 0
        advertencias = 0
        vistos_num = {}
        vistos_qbo_id = {}

        for idx, f in enumerate(filas_org, start=2):
            fila = dict(f)
            fila["_fila_tabla_org"] = idx

            cuenta_tpl = trim(fila.get("Cuenta_Actual"))
            nombre_tpl = trim(fila.get("Nombre_Actual"))

            # Filas sin cuenta actual y sin nombre actual no representan una cuenta QBO a validar.
            if not cuenta_tpl and not nombre_tpl:
                continue

            motivos = []
            metodo = ""

            cuenta_qbo = None
            if cuenta_tpl:
                cuenta_qbo = self.cuentas_qbo_por_num.get(cuenta_tpl)
                if cuenta_qbo:
                    metodo = "Cuenta_Actual"

            if cuenta_qbo is None and nombre_tpl:
                cuenta_qbo = (
                    self.cuentas_qbo_por_fqn.get(nombre_tpl)
                    or self.cuentas_qbo_por_name.get(nombre_tpl)
                    or self.cuentas_qbo_por_fqn_esp.get(clave_espacios(nombre_tpl))
                    or self.cuentas_qbo_por_name_esp.get(clave_espacios(nombre_tpl))
                )
                if cuenta_qbo:
                    metodo = "Nombre_Actual"

            if cuenta_qbo is None:
                errores += 1
                self._registrar_preflight_row(
                    filas_reporte,
                    "ERROR",
                    fila,
                    None,
                    "No encontrada",
                    ["Cuenta de tabla_org no encontrada en QBO real por Cuenta_Actual ni Nombre_Actual"],
                )
                continue

            qbo_id = str(cuenta_qbo.get("Id", ""))
            qbo_num = trim(cuenta_qbo.get("AcctNum"))
            qbo_fqn = trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name"))
            qbo_name = trim(cuenta_qbo.get("Name"))

            if cuenta_tpl:
                if cuenta_tpl in vistos_num:
                    motivos.append(f"Cuenta_Actual duplicada en tabla_org; ya aparece en fila {vistos_num[cuenta_tpl]}")
                else:
                    vistos_num[cuenta_tpl] = idx

            if qbo_id:
                if qbo_id in vistos_qbo_id:
                    motivos.append(f"La misma cuenta QBO Id={qbo_id} ya fue relacionada con la fila {vistos_qbo_id[qbo_id]}")
                else:
                    vistos_qbo_id[qbo_id] = idx

            if cuenta_tpl and qbo_num and cuenta_tpl != qbo_num:
                motivos.append(f"Numero no coincide: plantilla={cuenta_tpl}, QBO={qbo_num}")
            elif cuenta_tpl and not qbo_num:
                motivos.append(f"Plantilla trae Cuenta_Actual={cuenta_tpl}, pero QBO no tiene AcctNum")

            if nombre_tpl:
                claves_qbo_nombre = {clave_espacios(qbo_fqn), clave_espacios(qbo_name)}
                if clave_espacios(nombre_tpl) not in claves_qbo_nombre:
                    motivos.append(f"Nombre no coincide: plantilla='{nombre_tpl}', QBO='{qbo_fqn}'")

            moneda_tpl_raw = trim(
                fila.get("Moneda actual")
                or fila.get("Moneda_Actual")
                or fila.get("Currency_Actual")
            )
            moneda_tpl = normalizar_currency_ref(moneda_tpl_raw)
            moneda_qbo = self._currency_from_account(cuenta_qbo)

            if moneda_tpl_raw:
                if not moneda_tpl:
                    motivos.append(f"Moneda actual de plantilla no reconocida: '{moneda_tpl_raw}'")
                elif moneda_qbo and moneda_tpl != moneda_qbo:
                    motivos.append(f"Moneda real no coincide: plantilla={moneda_tpl}, QBO={moneda_qbo}")
            else:
                # Si la plantilla no trae moneda actual, no se puede garantizar que sea segura.
                motivos.append(f"Moneda actual vacia en tabla_org; QBO real={moneda_qbo}")

            tipo_tpl_api, subtipo_tpl_api = self._tipo_subtipo_api_para_preflight(
                fila.get("Tipo"),
                fila.get("Subtipo"),
            )

            tipo_qbo = trim(cuenta_qbo.get("AccountType"))
            subtipo_qbo = trim(cuenta_qbo.get("AccountSubType"))

            if tipo_tpl_api and tipo_qbo and tipo_tpl_api != tipo_qbo:
                motivos.append(f"Tipo real no coincide: plantilla={tipo_tpl_api}, QBO={tipo_qbo}")

            if subtipo_tpl_api and subtipo_qbo and subtipo_tpl_api != subtipo_qbo:
                motivos.append(f"Subtipo real no coincide: plantilla={subtipo_tpl_api}, QBO={subtipo_qbo}")

            if motivos:
                errores += 1
                self._registrar_preflight_row(
                    filas_reporte,
                    "ERROR",
                    fila,
                    cuenta_qbo,
                    metodo,
                    motivos,
                    tipo_tpl_api=tipo_tpl_api,
                    subtipo_tpl_api=subtipo_tpl_api,
                )

        if filas_reporte:
            path = self.generar_informe_preflight(filas_reporte, carpeta_salida)
            self.log.error(f"  PREFLIGHT BLOQUEADO: {errores} diferencias encontradas.")
            self.log.error(f"  Informe generado: {path}")
            self.log.error("  No se ejecutara ninguna modificacion en QBO hasta corregir tabla_org.")
            return False

        self.log.info("  PREFLIGHT OK: tabla_org coincide con el catalogo real de QBO.")
        return True

    def detectar_a_preexistentes(self):
        """Detecta cuentas que ya tienen AcctNum=A# en QBO (residuo de corridas previas).
        Las agrega a preparadas_inactivar con marca QBO_A*."""
        import re
        patron_a = re.compile(r'^A\d+$')
        # Numero maximo de A# ya usado, para que el contador siga desde ahi
        max_a = 0
        for cuenta in self.cuentas_qbo_por_id.values():
            num = trim(cuenta.get("AcctNum"))
            if num and patron_a.match(num):
                n = int(num[1:])
                if n > max_a:
                    max_a = n
                saldo = float(cuenta.get("CurrentBalance", 0) or 0)
                full_name = trim(cuenta.get("FullyQualifiedName") or cuenta.get("Name"))
                self.preparadas_inactivar.append({
                    "Number": num,
                    "Full name": full_name,
                    "Type": trim(cuenta.get("AccountType")),
                    "Detail type": trim(cuenta.get("AccountSubType")),
                    "Total balance": saldo,
                    "Origen_marca": "QBO_A*",
                    "encontrada": True,
                    "saldo": saldo,
                })
        self.contador_a_inicial = max_a + 1
        if max_a > 0:
            self.log.info(f"  Detectadas {sum(1 for p in self.preparadas_inactivar if p['Origen_marca'] == 'QBO_A*')} cuentas A# preexistentes en QBO (max A{max_a})")

    def buscar_cuenta_qbo(self, cuenta_actual, nombre_actual):
        """Intenta encontrar una cuenta en QBO por numero, fqn o name."""
        if cuenta_actual:
            c = self.cuentas_qbo_por_num.get(trim(cuenta_actual))
            if c: return c
        if nombre_actual:
            na = trim(nombre_actual)
            c = (self.cuentas_qbo_por_fqn.get(na)
                 or self.cuentas_qbo_por_name.get(na)
                 or self.cuentas_qbo_por_fqn_esp.get(clave_espacios(na))
                 or self.cuentas_qbo_por_name_esp.get(clave_espacios(na)))
            if c: return c
        return None

    def buscar_padre_id(self, parent_fqn):
        """Busca el Id del padre por FullyQualifiedName (en QBO + creadas en esta corrida)."""
        if not parent_fqn:
            return None
        # Primero en QBO original
        c = self.cuentas_qbo_por_fqn.get(parent_fqn) or self.cuentas_qbo_por_fqn_esp.get(clave_espacios(parent_fqn))
        if c: return c["Id"]
        # Despues en lo recien creado
        if parent_fqn in self.fqn_a_id_recien_creadas:
            return self.fqn_a_id_recien_creadas.get(parent_fqn)
        parent_key = clave_espacios(parent_fqn)
        for fqn, qbo_id in self.fqn_a_id_recien_creadas.items():
            if clave_espacios(fqn) == parent_key:
                return qbo_id
        return None

    def construir_parent_fqn(self, nombre_nuevo):
        """Para A:B:C devuelve 'A:B' (path del padre)."""
        if not nombre_nuevo or ":" not in nombre_nuevo:
            return None
        return nombre_nuevo.rsplit(":", 1)[0]

    # -------------------------------------------------------
    # INDICES, ERRORES CONTROLADOS Y CUENTAS TEMPORALES
    # -------------------------------------------------------

    def _reindexar_cuenta(self, cuenta):
        """Actualiza los indices locales despues de modificar/crear una cuenta.
        Evita errores logicos donde el script sigue creyendo que un numero viejo
        sigue ocupado o que un numero nuevo no existe.
        """
        if not cuenta:
            return
        cid = cuenta.get("Id")
        if not cid:
            return

        for dic in (self.cuentas_qbo_por_num, self.cuentas_qbo_por_name, self.cuentas_qbo_por_fqn,
                    self.cuentas_qbo_por_name_esp, self.cuentas_qbo_por_fqn_esp):
            for k, v in list(dic.items()):
                if isinstance(v, dict) and v.get("Id") == cid:
                    del dic[k]

        num = trim(cuenta.get("AcctNum"))
        name = trim(cuenta.get("Name"))
        fqn = trim(cuenta.get("FullyQualifiedName"))

        if num:
            self.cuentas_qbo_por_num[num] = cuenta
        if name:
            self.cuentas_qbo_por_name[name] = cuenta
            self.cuentas_qbo_por_name_esp[clave_espacios(name)] = cuenta
        if fqn:
            self.cuentas_qbo_por_fqn[fqn] = cuenta
            self.cuentas_qbo_por_fqn_esp[clave_espacios(fqn)] = cuenta
        self.cuentas_qbo_por_id[cid] = cuenta

    def _obtener_cuenta_por_id(self, qbo_id):
        if not qbo_id:
            return None
        return self.cuentas_qbo_por_id.get(str(qbo_id)) or self.cuentas_qbo_por_id.get(qbo_id)

    def _obtener_cuenta_item(self, item):
        """Devuelve la cuenta QBO fuente de un item de homologacion."""
        cuenta = self._obtener_cuenta_por_id(item.get("qbo_id"))
        if cuenta:
            return cuenta
        return self.buscar_cuenta_qbo(item.get("cuenta_actual"), item.get("nombre_actual"))

    def detectar_c_preexistentes(self):
        """Detecta cuentas C# preexistentes para no reutilizar temporales de liberacion."""
        patron_c = re.compile(r'^C\d+$')
        max_c = 0
        cantidad = 0
        for cuenta in self.cuentas_qbo_por_id.values():
            num = trim(cuenta.get("AcctNum"))
            if num and patron_c.match(num):
                cantidad += 1
                max_c = max(max_c, int(num[1:]))
        self.contador_c_inicial = max_c + 1
        self.contador_c = self.contador_c_inicial
        if max_c > 0:
            self.log.info(f"  Detectadas {cantidad} cuentas C# preexistentes en QBO (max C{max_c})")

    def _nombre_temporal_a(self, nombre_base, nuevo_num):
        sufijo = f" {nuevo_num}"
        base = trim(nombre_base) or "Cuenta temporal"
        max_len = 100
        if len(base) + len(sufijo) > max_len:
            base = base[:max_len - len(sufijo)]
        return f"{base}{sufijo}"

    def _nombre_temporal_c(self, nombre_base, n):
        sufijo = f" C{n}"
        base = trim(nombre_base) or "Cuenta temporal"
        max_len = 100
        if len(base) + len(sufijo) > max_len:
            base = base[:max_len - len(sufijo)]
        return f"{base}{sufijo}"

    def _siguiente_c_disponible(self, cuenta_id=None, nombre_base=""):
        """Devuelve un C# y nombre temporal disponibles en los indices locales."""
        while True:
            n = self.contador_c
            num = f"C{n}"
            nombre = self._nombre_temporal_c(nombre_base, n)
            ocupa_num = self.cuentas_qbo_por_num.get(num)
            ocupa_nombre = self.cuentas_qbo_por_name.get(nombre)
            num_libre = not ocupa_num or ocupa_num.get("Id") == cuenta_id
            nombre_libre = not ocupa_nombre or ocupa_nombre.get("Id") == cuenta_id
            if num_libre and nombre_libre:
                self.contador_c += 1
                return n, num, nombre
            self.contador_c += 1

    def _currency_from_account(self, cuenta_qbo):
        """Lee CurrencyRef del Account. Si viene vacio, asume moneda local de la compania."""
        if not cuenta_qbo:
            return self.home_currency or "CRC"
        cref = cuenta_qbo.get("CurrencyRef") or {}
        if isinstance(cref, dict):
            code = normalizar_currency_ref(cref.get("value") or cref.get("name") or "")
        else:
            code = normalizar_currency_ref(cref)
        return code or self.home_currency or "CRC"

    def _currency_from_account_explicit(self, cuenta_qbo):
        """Lee CurrencyRef solo si QBO lo trae explicitamente. Si no viene, devuelve None."""
        if not cuenta_qbo:
            return None
        cref = cuenta_qbo.get("CurrencyRef") or {}
        if isinstance(cref, dict):
            return normalizar_currency_ref(cref.get("value") or cref.get("name") or "")
        return normalizar_currency_ref(cref)

    def _validar_moneda_update(self, item, cuenta_qbo):
        """Valida moneda con prioridad en la plantilla.

        La validacion anterior generaba falsos positivos porque algunas cuentas existentes
        no devuelven CurrencyRef explicito aunque la plantilla/export indique USD.
        Regla v4:
          - Si Moneda actual en tabla_org existe y coincide con Moneda destino, permitir.
          - Si Moneda actual en tabla_org existe y difiere, registrar error.
          - Si no hay Moneda actual, solo bloquear si QBO trae CurrencyRef explicito distinto.
        """
        destino = normalizar_currency_ref(item.get("currency")) or self.home_currency or "CRC"
        moneda_actual_tpl = normalizar_currency_ref(item.get("moneda_actual"))
        if moneda_actual_tpl:
            if destino and moneda_actual_tpl != destino:
                self._registrar_error_item(
                    "Validacion moneda",
                    item,
                    f"Moneda de plantilla inconsistente: actual={moneda_actual_tpl}, destino={destino}",
                    cuenta_qbo=cuenta_qbo,
                )
                return False
            return True

        actual_explicita = self._currency_from_account_explicit(cuenta_qbo)
        if actual_explicita and destino and actual_explicita != destino:
            self._registrar_error_item(
                "Validacion moneda",
                item,
                f"Cambio de moneda no permitido en cuenta existente: actual={actual_explicita}, destino={destino}",
                cuenta_qbo=cuenta_qbo,
            )
            return False
        return True

    def _validar_moneda_parent(self, item, parent_id, parent_fqn, child_currency):
        """QBO exige que una subcuenta use la misma moneda que su cuenta madre.

        Regla v4: validar primero contra tabla_std, porque la plantilla ya define la
        moneda correcta de la jerarquia. Solo usar QBO como respaldo si no existe
        el padre en tabla_std y QBO trae CurrencyRef explicito.
        """
        if not parent_id:
            return True
        child_currency = child_currency or self.home_currency or "CRC"

        parent_key = clave_espacios(parent_fqn or "")
        parent_currency_std = self.std_currency_by_fqn.get(parent_key)
        if parent_currency_std:
            if child_currency and parent_currency_std != child_currency:
                self._registrar_error_item(
                    "Validacion moneda",
                    item,
                    f"Moneda de plantilla inconsistente entre hija y madre: hija={child_currency}, padre={parent_currency_std}. Padre='{parent_fqn}'",
                    parent_fqn=parent_fqn or "",
                )
                return False
            return True

        parent = self._obtener_cuenta_por_id(parent_id)
        parent_currency = self._currency_from_account_explicit(parent)
        if parent_currency and child_currency and parent_currency != child_currency:
            self._registrar_error_item(
                "Validacion moneda",
                item,
                f"Moneda de subcuenta no coincide con moneda del padre: hija={child_currency}, padre={parent_currency}. Padre='{parent_fqn}'",
                cuenta_qbo=parent,
                parent_fqn=parent_fqn or "",
            )
            return False
        return True

    def _resolver_moneda_create_por_madre(self, item, parent_id, parent_fqn, child_currency):
        """Para CREATE, QBO exige que subcuenta y madre tengan la misma moneda.

        Regla operativa v8: si la cuenta tiene madre, la moneda del payload
        se alinea con la moneda de la madre. La prioridad para detectar moneda
        de la madre es:
          1. CurrencyRef explicito de QBO;
          2. moneda del padre en tabla_std;
          3. moneda local / child_currency como fallback.

        Esto evita falsos errores cuando el hijo viene USD pero el parent real
        que QBO encontro o creo no esta usando USD, y evita mandar un payload
        que QBO ya sabemos que va a rechazar.
        """
        child_currency = normalizar_currency_ref(child_currency) or self.home_currency or "CRC"
        if not parent_id:
            return child_currency

        parent = self._obtener_cuenta_por_id(parent_id)
        parent_key = clave_espacios(parent_fqn or "")
        parent_currency = None
        if parent:
            parent_currency = self._currency_from_account_explicit(parent)
        if not parent_currency:
            parent_currency = self.std_currency_by_fqn.get(parent_key)
        if not parent_currency:
            parent_currency = self._currency_from_account(parent)
        parent_currency = normalizar_currency_ref(parent_currency) or child_currency

        if parent_currency and child_currency and parent_currency != child_currency:
            self.log.warning(
                f"  [MONEDA-MADRE] {item.get('cuenta_nueva')} usa CurrencyRef='{parent_currency}' por su madre '{parent_fqn}' "
                f"(antes='{child_currency}')"
            )
            item["currency"] = parent_currency
        return parent_currency or child_currency

    def _aplicar_tipo_madre(self, item, parent_id, parent_fqn):
        """Ajusta AccountType y AccountSubType de la hija a los de su madre.

        Regla operativa definida: para evitar errores de QBO en subcuentas,
        la hija hereda tipo y subtipo de la madre. Esto aplica antes de CREATE.
        En UPDATE no se envian tipo/subtipo al API, pero el item queda alineado
        para validacion e informe.
        """
        if not parent_id:
            return

        parent_type = None
        parent_subtype = None

        parent = self._obtener_cuenta_por_id(parent_id)
        if parent:
            parent_type = trim(parent.get("AccountType"))
            parent_subtype = normalizar_subtipo_api(trim(parent.get("AccountSubType")))

        if parent_fqn:
            parent_key = clave_espacios(parent_fqn)
            if not parent_type:
                parent_type = self.std_type_by_fqn.get(parent_key)
            if not parent_subtype:
                parent_subtype = self.std_subtype_by_fqn.get(parent_key)

        if parent_type and trim(item.get("account_type")) != parent_type:
            self.log.warning(
                f"  [TIPO-MADRE] {item.get('cuenta_nueva')} usa AccountType='{parent_type}' por su madre '{parent_fqn}' "
                f"(antes='{item.get('account_type')}')"
            )
            item["account_type"] = parent_type

        if parent_subtype and normalizar_subtipo_api(trim(item.get("account_subtype"))) != parent_subtype:
            self.log.warning(
                f"  [SUBTIPO-MADRE] {item.get('cuenta_nueva')} usa AccountSubType='{parent_subtype}' por su madre '{parent_fqn}' "
                f"(antes='{item.get('account_subtype')}')"
            )
            item["account_subtype"] = parent_subtype

    def _registrar_error_item(self, origen, item, mensaje, cuenta_qbo=None, parent_fqn=""):
        """Registra errores logicos o de QBO con el mismo formato del informe."""
        self.stats["errores"] += 1
        if item.get("nombre_nuevo"):
            self.fqn_con_error.add(clave_espacios(item.get("nombre_nuevo")))
        self.log.error(f"  [ERROR-LOGICO] {mensaje}")
        self.errores_carga.append({
            "Origen": origen,
            "Archivo": "tabla_org" if item.get("accion") == "asignada" else "tabla_std",
            "Name": self._nombre_final_item(item),
            "Account Number": item.get("cuenta_nueva", ""),
            "Error": mensaje,
            "S.No": "",
            "QbId": (cuenta_qbo or {}).get("Id", item.get("qbo_id", "")),
            "Account Type": item.get("account_type", ""),
            "Account Subtype": item.get("account_subtype", ""),
            "Parent Account": parent_fqn or self.construir_parent_fqn(item.get("nombre_nuevo", "")) or "",
            "Description": "",
            "Opening Balance": "",
            "Opening Balance Date": "",
            "Currency Code": normalizar_currency_ref(item.get("currency", "")) or "",
        })
        self.validacion_catalogo.append({
            "Number": item.get("cuenta_nueva", ""),
            "Full name": item.get("nombre_nuevo", ""),
            "Estado": "Error",
            "Fuente": "Homologación" if item.get("accion") == "asignada" else "Estándar",
            "Observación": mensaje,
        })

    def _registrar_cuenta_sistema(self, cuenta_qbo, fila_org=None):
        """Registra cuenta protegida de QBO como Cuenta de sistema, no como saltada."""
        if not cuenta_qbo:
            return
        cid = cuenta_qbo.get("Id", "")
        if cid in self.ids_cuentas_sistema:
            return
        self.ids_cuentas_sistema.add(cid)
        self.stats["sistema"] += 1
        row = {
            "QbId": cid,
            "Account Number": trim(cuenta_qbo.get("AcctNum")),
            "Name": trim(cuenta_qbo.get("Name")),
            "Full name": trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name")),
            "Account Type": trim(cuenta_qbo.get("AccountType")),
            "Account Subtype": trim(cuenta_qbo.get("AccountSubType")),
            "Cuenta_Actual": trim((fila_org or {}).get("Cuenta_Actual")),
            "Nombre_Actual": trim((fila_org or {}).get("Nombre_Actual")),
            "Cuenta_Nueva": trim((fila_org or {}).get("Cuenta_Nueva")),
            "Nombre_Nuevo": trim((fila_org or {}).get("Nombre_Nuevo")),
            "Estado": "Cuenta de sistema",
            "Observación": "Cuenta protegida de QBO; no se modifica por API",
        }
        self.cuentas_sistema.append(row)
        self.validacion_catalogo.append({
            "Number": row["Account Number"],
            "Full name": row["Full name"],
            "Estado": "Cuenta de sistema",
            "Fuente": "QBO",
            "Observación": row["Observación"],
        })

    def _registrar_error_sistema_homologacion(self, cuenta_qbo, fila_org):
        """Si una cuenta de sistema trae homologacion, se registra error controlado."""
        cuenta_nueva = trim(fila_org.get("Cuenta_Nueva"))
        nombre_nuevo = trim(fila_org.get("Nombre_Nuevo"))
        if not cuenta_nueva and not nombre_nuevo:
            return
        cid = cuenta_qbo.get("Id", "") if cuenta_qbo else ""
        key = (cid, cuenta_nueva, nombre_nuevo)
        if key in self.ids_errores_sistema_homologacion:
            return
        self.ids_errores_sistema_homologacion.add(key)
        item = {
            "accion": "asignada",
            "cuenta_nueva": cuenta_nueva,
            "nombre_nuevo": nombre_nuevo,
            "cuenta_actual": trim(fila_org.get("Cuenta_Actual")),
            "nombre_actual": trim(fila_org.get("Nombre_Actual")),
            "qbo_id": cid,
            "account_type": trim(cuenta_qbo.get("AccountType")) if cuenta_qbo else "",
            "account_subtype": trim(cuenta_qbo.get("AccountSubType")) if cuenta_qbo else "",
            "currency": trim((cuenta_qbo.get("CurrencyRef") or {}).get("value", "")) if cuenta_qbo else "",
            "cambiar_nombre": False,
        }
        self._registrar_error_item(
            "Cuenta de sistema",
            item,
            "No se puede cambiar cuenta de sistema",
            cuenta_qbo=cuenta_qbo,
        )


    def _preparar_indices_std(self, filas_std):
        """Construye indices de la tabla estándar para validar padres, moneda, tipo y subtipo.

        v10: calcula tipo/subtipo EFECTIVO por jerarquia. Si una cuenta tiene padre,
        hereda AccountType y AccountSubType del padre desde la propia tabla estándar.
        Así la detección previa de A# + CREATE ve lo mismo que luego se enviará al API.
        """
        self.std_currency_by_fqn = {
            clave_espacios(s.get("Nombre_Nuevo")): normalizar_currency_ref(s.get("Moneda"))
            for s in filas_std if trim(s.get("Nombre_Nuevo"))
        }
        self.std_type_by_fqn = {}
        self.std_subtype_by_fqn = {}

        filas_ordenadas = sorted(
            [s for s in filas_std if trim(s.get("Nombre_Nuevo"))],
            key=lambda r: calcular_nivel(trim(r.get("Nombre_Nuevo")))
        )
        for s_std in filas_ordenadas:
            fqn_std = trim(s_std.get("Nombre_Nuevo"))
            tipo_tmp, subtipo_tmp = traducir_tipos_api_qbo(trim(s_std.get("Tipo")), trim(s_std.get("Subtipo")))

            parent_fqn = self.construir_parent_fqn(fqn_std)
            if parent_fqn:
                parent_key = clave_espacios(parent_fqn)
                tipo_tmp = self.std_type_by_fqn.get(parent_key, tipo_tmp)
                subtipo_tmp = self.std_subtype_by_fqn.get(parent_key, subtipo_tmp)

            key_std = clave_espacios(fqn_std)
            self.std_type_by_fqn[key_std] = tipo_tmp
            self.std_subtype_by_fqn[key_std] = subtipo_tmp

    def analizar_recreaciones_previas(self, filas_org, filas_std):
        """Detecta antes de A# qué cuentas asignadas deben recrearse.

        Si la moneda cambia, si el tipo actual no calza con la madre destino,
        o si el parent destino resuelve a la misma cuenta fuente, el flujo correcto es:
        A# para la cuenta vieja + CREATE para la cuenta destino.
        """
        self._preparar_indices_std(filas_std)
        std_por_num = {trim(s.get("Cuenta_Nueva")): s for s in filas_std if trim(s.get("Cuenta_Nueva"))}
        detectadas = 0
        for f in filas_org:
            if trim(f.get("Inactivar")).lower() == "si":
                continue
            cuenta_nueva = trim(f.get("Cuenta_Nueva"))
            nombre_nuevo = trim(f.get("Nombre_Nuevo"))
            if not cuenta_nueva or not nombre_nuevo:
                continue
            cuenta_qbo = self.buscar_cuenta_qbo(trim(f.get("Cuenta_Actual")), trim(f.get("Nombre_Actual")))
            if not cuenta_qbo or es_cuenta_qbo_protegida(cuenta_qbo):
                continue
            std = std_por_num.get(cuenta_nueva)
            if not std:
                continue
            razones = []

            moneda_destino = normalizar_currency_ref(std.get("Moneda") or f.get("Moneda"))
            moneda_actual_plantilla = normalizar_currency_ref(
                f.get("Moneda actual") or f.get("Moneda_Actual") or f.get("Currency_Actual")
            )
            moneda_actual_qbo = self._currency_from_account_explicit(cuenta_qbo)
            moneda_actual = moneda_actual_plantilla or moneda_actual_qbo
            if moneda_actual and moneda_destino and moneda_actual != moneda_destino:
                razones.append(f"moneda actual={moneda_actual}, destino={moneda_destino}")

            parent_fqn = self.construir_parent_fqn(nombre_nuevo)
            if parent_fqn:
                parent_key = clave_espacios(parent_fqn)
                parent_type_std = self.std_type_by_fqn.get(parent_key)
                actual_type = trim(cuenta_qbo.get("AccountType"))
                if parent_type_std and actual_type and actual_type != parent_type_std:
                    razones.append(f"tipo actual={actual_type}, tipo madre destino={parent_type_std}")
                parent_actual = self.cuentas_qbo_por_fqn.get(parent_fqn) or self.cuentas_qbo_por_fqn_esp.get(parent_key)
                if parent_actual and parent_actual.get("Id") == cuenta_qbo.get("Id"):
                    razones.append("parent destino resuelve a la misma cuenta fuente")

            if razones:
                cid = cuenta_qbo.get("Id")
                if cid and cid not in self.extra_inactivar_ids:
                    f2 = dict(f)
                    f2["_motivo_recrear"] = "; ".join(razones)
                    self.extra_inactivar_rows.append(f2)
                    self.extra_inactivar_ids.add(cid)
                self.force_create_by_cuenta_nueva[cuenta_nueva] = "; ".join(razones)
                detectadas += 1
        if detectadas:
            self.log.info(f"  v9: {detectadas} cuentas asignadas se trataran como A# + CREATE por restricciones QBO")

    def _nombre_final_item(self, item):
        """Nombre corto que se enviara a QBO para create/update."""
        if item.get("cambiar_nombre") and item.get("nombre_actual"):
            na = item.get("nombre_actual")
            return na.rsplit(":", 1)[1] if ":" in na else na
        return obtener_nombre_corto(item.get("nombre_nuevo"))

    def _inferir_fqn_con_nombre(self, cuenta_qbo, nuevo_nombre):
        fqn = trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name"))
        if not fqn or ":" not in fqn:
            return nuevo_nombre
        return f"{fqn.rsplit(':', 1)[0]}:{nuevo_nombre}"

    def _liberar_cuenta_temporal(self, cuenta_qbo, motivo, item_actual):
        """Mueve temporalmente una cuenta futura a C# para liberar numero/nombre destino."""
        if not cuenta_qbo:
            return True
        if es_cuenta_qbo_protegida(cuenta_qbo):
            self._registrar_error_item(
                "Liberacion C#",
                item_actual,
                "No se puede liberar conflicto porque la cuenta bloqueante es cuenta de sistema",
                cuenta_qbo=cuenta_qbo,
            )
            return False

        cid = cuenta_qbo.get("Id")
        old_num = trim(cuenta_qbo.get("AcctNum"))
        old_name = trim(cuenta_qbo.get("Name"))
        old_fqn = trim(cuenta_qbo.get("FullyQualifiedName") or old_name)
        n, nuevo_num, nuevo_name = self._siguiente_c_disponible(cid, old_name)

        self.log.info(
            f"  [LIBERAR-C#] {old_num or '(sin num)'} | {old_fqn} -> "
            f"AcctNum={nuevo_num}, Name='{nuevo_name}' ({motivo})"
        )

        self.liberaciones_c.append({
            "QbId": cid,
            "Numero anterior": old_num,
            "Nombre anterior": old_name,
            "Full name anterior": old_fqn,
            "Nuevo numero temporal": nuevo_num,
            "Nuevo nombre temporal": nuevo_name,
            "Motivo": motivo,
            "Cuenta que necesitaba liberar": item_actual.get("cuenta_nueva", ""),
            "Nombre destino": self._nombre_final_item(item_actual),
        })

        if not self.dry_run:
            try:
                payload = construir_payload_update(
                    cuenta_qbo,
                    nuevo_name=nuevo_name,
                    nuevo_acctnum=nuevo_num,
                )
                resp, tid = self.qbo.actualizar_cuenta(payload)
                cuenta_actualizada = resp or cuenta_qbo
                self._reindexar_cuenta(cuenta_actualizada)
            except QBOError as e:
                self._registrar_error_item(
                    "Liberacion C#",
                    item_actual,
                    f"Error liberando cuenta a {nuevo_num}: {e.body[:300]}",
                    cuenta_qbo=cuenta_qbo,
                )
                return False
        else:
            cuenta_qbo["AcctNum"] = nuevo_num
            cuenta_qbo["Name"] = nuevo_name
            cuenta_qbo["FullyQualifiedName"] = self._inferir_fqn_con_nombre(cuenta_qbo, nuevo_name)
            self._reindexar_cuenta(cuenta_qbo)

        self.stats["liberadas"] += 1
        # La liberacion C# es solo una maniobra temporal para liberar el numero/nombre.
        # No se registra como resultado final en validacion_catalogo ni en el informe.
        return True

    def preliberar_conflictos_c(self, cola_ejecucion):
        """Ejecuta la liberacion C# UNA SOLA VEZ, despues de la etapa A# y
        antes de procesar el primer CREATE/UPDATE.

        La regla replica el flujo probado en plantillas:
        - Se construye primero la cola final de ejecucion.
        - Si una cuenta destino necesita un numero o nombre que hoy ocupa otra cuenta,
          esa cuenta bloqueante se mueve temporalmente a C#.
        - Cuando a la cuenta bloqueante le llegue su turno posterior, se actualiza por QbId
          y termina con su numero/nombre definitivo.

        C# NO es resultado final; solo libera el camino antes de correr las plantillas.
        """
        if not cola_ejecucion:
            return True

        self.log.info("\n" + "=" * 60)
        self.log.info("ETAPA 1B: LIBERACION TEMPORAL C#")
        self.log.info("(se ejecuta una sola vez despues de A# y antes del primer CREATE/UPDATE)")
        self.log.info("=" * 60)

        if not self.confirmar("Procesar liberaciones temporales C# requeridas por la cola?"):
            self.log.warning("  Liberacion C# salteada por usuario")
            return False

        liberadas_en_etapa = 0
        for item in cola_ejecucion:
            target_num = trim(item.get("cuenta_nueva"))
            target_name = self._nombre_final_item(item)
            current_id = item.get("qbo_id") if item.get("operacion") == "update" else None

            bloqueantes = {}

            if target_num:
                c_num = self.cuentas_qbo_por_num.get(target_num)
                if c_num and str(c_num.get("Id")) != str(current_id):
                    bloqueantes.setdefault(str(c_num.get("Id")), {"cuenta": c_num, "motivos": []})["motivos"].append(
                        f"numero destino {target_num} ocupado por cuenta actual"
                    )

            if target_name:
                c_name = (self.cuentas_qbo_por_name.get(target_name)
                          or self.cuentas_qbo_por_name_esp.get(clave_espacios(target_name)))
                if c_name and str(c_name.get("Id")) != str(current_id):
                    bloqueantes.setdefault(str(c_name.get("Id")), {"cuenta": c_name, "motivos": []})["motivos"].append(
                        f"nombre destino '{target_name}' ocupado por cuenta actual"
                    )

            for datos in bloqueantes.values():
                cuenta = datos["cuenta"]
                motivo = "; ".join(datos["motivos"])
                if self._liberar_cuenta_temporal(cuenta, motivo, item):
                    liberadas_en_etapa += 1

        self.log.info(f"  Liberaciones C# ejecutadas en etapa previa: {liberadas_en_etapa}")
        return True

    def liberar_conflictos_antes_de_procesar(self, item, cola_ejecucion):
        """Compatibilidad: ya no se usa para liberar durante cada item.
        La liberacion correcta se ejecuta en preliberar_conflictos_c().
        """
        return True

    # -------------------------------------------------------
    # ETAPA 1: INACTIVAR
    # -------------------------------------------------------

    def inactivar(self, filas_org):
        self.log.info("\n" + "=" * 60)
        self.log.info("ETAPA 1: PREPARAR CUENTAS PARA INACTIVAR")
        self.log.info("(renombrar con A#, vaciar parent, queda Active=true)")
        self.log.info("=" * 60)

        candidatas_base = [f for f in filas_org if trim(f.get("Inactivar")).lower() == "si"]
        candidatas = []
        ids_agregados = set()
        for f in candidatas_base + self.extra_inactivar_rows:
            ctmp = self.buscar_cuenta_qbo(trim(f.get("Cuenta_Actual")), trim(f.get("Nombre_Actual")))
            cid = ctmp.get("Id") if ctmp else None
            clave = cid or (trim(f.get("Cuenta_Actual")), trim(f.get("Nombre_Actual")))
            if clave in ids_agregados:
                continue
            ids_agregados.add(clave)
            candidatas.append(f)
        if self.max_cuentas:
            candidatas = candidatas[:self.max_cuentas]

        self.log.info(f"  {len(candidatas)} cuentas a preparar con A# ({len(candidatas_base)} marcadas + {len(self.extra_inactivar_rows)} por recreacion)")
        if not self.confirmar(f"Procesar {len(candidatas)} preparaciones de inactivacion?"):
            self.log.warning("  Salteado por usuario")
            return

        contador_a = self.contador_a_inicial
        for f in candidatas:
            ca = trim(f.get("Cuenta_Actual"))
            na = trim(f.get("Nombre_Actual"))
            cuenta_qbo = self.buscar_cuenta_qbo(ca, na)

            if not cuenta_qbo:
                self.log.warning(f"  [NO ENCONTRADA] Inactivar=Si pero no existe en QBO: {ca or '(sin num)'} | {na}")
                self.preparadas_inactivar.append({
                    "Number": "",
                    "Full name": na,
                    "Type": "",
                    "Detail type": "",
                    "Total balance": 0,
                    "Origen_marca": "Plantilla_no_match",
                    "encontrada": False,
                    "saldo": 0,
                })
                self.stats["skipped"] += 1
                continue

            if es_cuenta_qbo_protegida(cuenta_qbo):
                full_name_protegida = trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name"))
                self.log.warning(
                    f"  [CUENTA-SISTEMA] No se prepara con A#: {ca or '(sin num)'} | {full_name_protegida}"
                )
                self._registrar_cuenta_sistema(cuenta_qbo, f)
                self._registrar_error_sistema_homologacion(cuenta_qbo, f)
                continue

            acctnum_actual = trim(cuenta_qbo.get("AcctNum"))
            if re.match(r"^A\d+$", acctnum_actual):
                self.log.warning(f"  [YA-A#] Ya preparada previamente con {acctnum_actual}: {ca or '(sin num)'} | {na}")
                self.preparadas_inactivar.append({
                    "Number": acctnum_actual,
                    "Full name": trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name")),
                    "Type": trim(cuenta_qbo.get("AccountType")),
                    "Detail type": trim(cuenta_qbo.get("AccountSubType")),
                    "Total balance": float(cuenta_qbo.get("CurrentBalance", 0) or 0),
                    "Origen_marca": "QBO_A*_YA_PREPARADA",
                    "encontrada": True,
                    "saldo": float(cuenta_qbo.get("CurrentBalance", 0) or 0),
                    "cuenta_actual": ca,
                    "nombre_actual": na,
                })
                continue

            while True:
                nuevo_num = f"A{contador_a}"
                ocupado = self.cuentas_qbo_por_num.get(nuevo_num)
                if not ocupado or ocupado.get("Id") == cuenta_qbo.get("Id"):
                    break
                self.log.warning(f"  [A#-OCUPADO] {nuevo_num} ya existe; se intenta A{contador_a + 1}")
                contador_a += 1

            saldo = float(cuenta_qbo.get("CurrentBalance", 0) or 0)
            full_name = trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name"))
            name_actual_corto = trim(cuenta_qbo.get("Name")) or (full_name.rsplit(":", 1)[-1] if full_name else "Cuenta")
            nuevo_name_a = self._nombre_temporal_a(name_actual_corto, nuevo_num)
            self.log.info(f"  [A#] {ca or '(sin num)'} '{full_name}' -> AcctNum={nuevo_num}, Name={nuevo_name_a}, parent vacio, Active=true (saldo={saldo})")

            self.preparadas_inactivar.append({
                "Number": nuevo_num,
                "Full name": full_name,
                "Type": trim(cuenta_qbo.get("AccountType")),
                "Detail type": trim(cuenta_qbo.get("AccountSubType")),
                "Total balance": saldo,
                "Origen_marca": "Recrear_A#" if f.get("_motivo_recrear") else "Plantilla_Inactivar=Si",
                "encontrada": True,
                "saldo": saldo,
                "cuenta_actual": ca,
                "nombre_actual": na,
                "motivo_recrear": f.get("_motivo_recrear", ""),
            })

            if not self.dry_run:
                try:
                    payload = construir_payload_update(
                        cuenta_qbo,
                        nuevo_name=nuevo_name_a,
                        nuevo_acctnum=nuevo_num,
                        vaciar_parent=True,
                    )
                    resp, tid = self.qbo.actualizar_cuenta(payload)
                    self.stats["inactivadas"] += 1
                    self._reindexar_cuenta(resp or cuenta_qbo)
                except QBOError as e:
                    self.log.error(f"    ERROR (tid {e.intuit_tid}): {e.body[:300]}")
                    self.stats["errores"] += 1
                    self.errores_carga.append({
                        "Origen": "Inactivacion A#",
                        "Archivo": "tabla_org",
                        "Name": full_name,
                        "Account Number": nuevo_num,
                        "Error": e.body[:500],
                        "S.No": "",
                        "QbId": cuenta_qbo.get("Id", ""),
                        "Account Type": trim(cuenta_qbo.get("AccountType")),
                        "Account Subtype": trim(cuenta_qbo.get("AccountSubType")),
                        "Parent Account": "",
                        "Description": "",
                        "Opening Balance": "",
                        "Opening Balance Date": "",
                        "Currency Code": trim((cuenta_qbo.get("CurrencyRef") or {}).get("value", "")),
                    })
            else:
                cuenta_qbo["AcctNum"] = nuevo_num
                cuenta_qbo["Name"] = nuevo_name_a
                cuenta_qbo["FullyQualifiedName"] = nuevo_name_a
                cuenta_qbo["SubAccount"] = False
                self._reindexar_cuenta(cuenta_qbo)
                self.stats["inactivadas"] += 1

            contador_a += 1
        self.contador_a_inicial = max(self.contador_a_inicial, contador_a)

    # -------------------------------------------------------
    # ETAPA 2+: PROCESAR POR NIVELES
    # -------------------------------------------------------

    def procesar_niveles(self, filas_org, filas_std, solo_nivel=None, desde_nivel=None, desde_operacion=None, sin_preliberar_c=False):
        """Procesa el plan en el orden probado:
        Inactivar ya se ejecuto antes; luego por nivel: CREATE primero, UPDATE despues.
        Si se usa desde_nivel/desd_operacion, permite continuar una corrida interrumpida
        sin repetir bloques anteriores.
        """
        plan = self._construir_plan(filas_org, filas_std)
        if solo_nivel is not None:
            plan = [i for i in plan if i["nivel"] == solo_nivel]

        bloques = []
        for nivel in sorted({i["nivel"] for i in plan}):
            items_nivel = [i for i in plan if i["nivel"] == nivel]
            for operacion, etiqueta in (("create", "CREAR"), ("update", "ACTUALIZAR")):
                items = [i for i in items_nivel if i["operacion"] == operacion]
                if self.max_cuentas:
                    items = items[:self.max_cuentas]
                if items:
                    bloques.append({"nivel": nivel, "operacion": operacion, "etiqueta": etiqueta, "items": items})

        if desde_nivel is not None:
            desde_op = (desde_operacion or "create").lower()
            if desde_op in ("crear", "create"):
                desde_op = "create"
            elif desde_op in ("actualizar", "update"):
                desde_op = "update"
            else:
                desde_op = "create"
            orden_op = {"create": 1, "update": 2}
            bloques = [
                b for b in bloques
                if b["nivel"] > desde_nivel
                or (b["nivel"] == desde_nivel and orden_op[b["operacion"]] >= orden_op[desde_op])
            ]
            self.log.info(f"  Modo continuar: desde nivel {desde_nivel} - {desde_op.upper()}")

        cola_ejecucion = []
        for b in bloques:
            cola_ejecucion.extend(b["items"])
        for pos, item in enumerate(cola_ejecucion):
            item["_pos"] = pos

        self.plan_por_fqn = {clave_espacios(i.get("nombre_nuevo")): i for i in cola_ejecucion if trim(i.get("nombre_nuevo"))}

        # La liberacion C# correcta se hace una sola vez aqui:
        # despues de A# y antes de ejecutar la primera plantilla/bloque.
        # En modo continuar, normalmente ya fue ejecutada en la corrida previa.
        if not bloques:
            self.log.info("  No hay bloques por procesar con los filtros indicados.")
            return
        if sin_preliberar_c:
            self.log.info("  Se omite ETAPA 1B C# por parametro de continuacion.")
        else:
            if not self.preliberar_conflictos_c(cola_ejecucion):
                self.log.warning("  Se detiene procesamiento de niveles porque se omitio/fallo la liberacion C# previa")
                return

        for bloque in bloques:
            nivel = bloque["nivel"]
            etiqueta = bloque["etiqueta"]
            items = bloque["items"]

            self.log.info("\n" + "=" * 60)
            self.log.info(f"ETAPA NIVEL {nivel} - {etiqueta}: {len(items)} cuentas")
            self.log.info("=" * 60)

            if not self.confirmar(f"Procesar nivel {nivel} - {etiqueta} ({len(items)} cuentas)?"):
                self.log.warning(f"  Nivel {nivel} - {etiqueta} salteado por usuario")
                continue

            for item in items:
                self._procesar_item(item)

    def _construir_plan(self, filas_org, filas_std):
        """Construye lista de acciones a ejecutar con operacion create/update ya resuelta."""
        plan = []
        asignadas = set()
        std_por_num = {trim(s.get("Cuenta_Nueva")): s for s in filas_std if trim(s.get("Cuenta_Nueva"))}
        self._preparar_indices_std(filas_std)
        secuencia = 0

        for f in filas_org:
            inactivar = trim(f.get("Inactivar")).lower()
            cuenta_actual = trim(f.get("Cuenta_Actual"))
            nombre_actual = trim(f.get("Nombre_Actual"))
            cuenta_nueva = trim(f.get("Cuenta_Nueva"))
            nombre_nuevo = trim(f.get("Nombre_Nuevo"))
            cambiar_nombre = trim(f.get("Cambiar_Nombre")).lower() == "si"
            cuenta_qbo_tmp = self.buscar_cuenta_qbo(cuenta_actual, nombre_actual)

            if cuenta_qbo_tmp and es_cuenta_qbo_protegida(cuenta_qbo_tmp):
                self._registrar_cuenta_sistema(cuenta_qbo_tmp, f)
                if cuenta_nueva:
                    asignadas.add(cuenta_nueva)
                self._registrar_error_sistema_homologacion(cuenta_qbo_tmp, f)
                continue

            if inactivar == "si":
                continue

            if not cuenta_nueva:
                continue

            asignadas.add(cuenta_nueva)
            std_row = std_por_num.get(cuenta_nueva)
            if not std_row:
                msg = f"Cuenta_Nueva {cuenta_nueva} no esta en tabla_std"
                self.log.warning(f"  {msg}")
                dummy = {
                    "accion": "asignada", "cuenta_nueva": cuenta_nueva,
                    "nombre_nuevo": nombre_nuevo, "cuenta_actual": cuenta_actual,
                    "nombre_actual": nombre_actual, "qbo_id": cuenta_qbo_tmp.get("Id", "") if cuenta_qbo_tmp else "",
                    "account_type": "", "account_subtype": "", "currency": "", "cambiar_nombre": cambiar_nombre,
                }
                self._registrar_error_item("Validacion plantilla", dummy, msg, cuenta_qbo=cuenta_qbo_tmp)
                continue

            tipo_es = trim(std_row.get("Tipo"))
            subtipo_es = trim(std_row.get("Subtipo"))
            moneda = trim(std_row.get("Moneda"))
            tipo_saa, subtipo_saa = traducir_tipos_api_qbo(tipo_es, subtipo_es)
            qbo_id = cuenta_qbo_tmp.get("Id") if cuenta_qbo_tmp else ""
            motivo_forzar_create = self.force_create_by_cuenta_nueva.get(cuenta_nueva, "")
            operacion = "create" if motivo_forzar_create else ("update" if qbo_id else "create")
            if motivo_forzar_create:
                qbo_id = ""
                self.validacion_catalogo.append({
                    "Number": cuenta_nueva,
                    "Full name": nombre_nuevo,
                    "Estado": "Recrear",
                    "Fuente": "Homologación",
                    "Observación": f"No se actualiza cuenta fuente; se preparo con A# y se creara destino. Motivo: {motivo_forzar_create}",
                })
            secuencia += 1
            plan.append({
                "nivel": calcular_nivel(nombre_nuevo),
                "accion": "asignada",
                "operacion": operacion,
                "secuencia": secuencia,
                "qbo_id": qbo_id,
                "cuenta_actual": cuenta_actual,
                "nombre_actual": nombre_actual,
                "cuenta_nueva": cuenta_nueva,
                "nombre_nuevo": nombre_nuevo,
                "cambiar_nombre": cambiar_nombre,
                "account_type": tipo_saa,
                "account_subtype": subtipo_saa,
                "currency": moneda,
                "moneda_actual": trim(f.get("Moneda actual")) or trim(f.get("Moneda_Actual")) or trim(f.get("Currency_Actual")),
                "motivo_forzar_create": motivo_forzar_create,
            })

        for s in filas_std:
            cuenta_nueva = trim(s.get("Cuenta_Nueva"))
            if not cuenta_nueva or cuenta_nueva in asignadas:
                continue

            nombre_nuevo = trim(s.get("Nombre_Nuevo"))

            # Idempotencia para reintentos: si una cuenta estándar ya existe en QBO
            # por numero o por nombre/FQN, no se intenta crear de nuevo. Esto permite
            # repetir la corrida sobre una base de pruebas sin multiplicar errores de
            # duplicado por cuentas que ya fueron creadas correctamente en pasadas previas.
            cuenta_std_existente = self.buscar_cuenta_qbo(cuenta_nueva, nombre_nuevo)
            if cuenta_std_existente:
                # Idempotencia: si ya existe, no se crea; pero DEBE quedar disponible
                # como parent para sus hijas en esta misma corrida.
                self._reindexar_cuenta(cuenta_std_existente)
                self.fqn_a_id_recien_creadas[nombre_nuevo] = cuenta_std_existente.get("Id")
                self.fqn_procesados_ok.add(clave_espacios(nombre_nuevo))
                self.validacion_catalogo.append({
                    "Number": cuenta_nueva,
                    "Full name": nombre_nuevo,
                    "Estado": "Ya existe",
                    "Fuente": "Estándar",
                    "Observación": "Cuenta estándar ya existe en QBO; se indexa como parent disponible y no se crea de nuevo",
                })
                continue

            tipo_es = trim(s.get("Tipo"))
            subtipo_es = trim(s.get("Subtipo"))
            moneda = trim(s.get("Moneda"))
            tipo_saa, subtipo_saa = traducir_tipos_api_qbo(tipo_es, subtipo_es)
            secuencia += 1
            plan.append({
                "nivel": calcular_nivel(nombre_nuevo),
                "accion": "nueva",
                "operacion": "create",
                "secuencia": secuencia,
                "qbo_id": "",
                "cuenta_actual": "",
                "nombre_actual": "",
                "cuenta_nueva": cuenta_nueva,
                "nombre_nuevo": nombre_nuevo,
                "cambiar_nombre": False,
                "account_type": tipo_saa,
                "account_subtype": subtipo_saa,
                "currency": moneda,
                "moneda_actual": "",
            })

        return plan

    def _preparar_a_en_tiempo(self, cuenta_qbo, item, motivo):
        """Prepara una cuenta fuente con A# durante el procesamiento si se detecta
        tarde que no puede actualizarse y debe recrearse.
        """
        if not cuenta_qbo:
            return False
        if es_cuenta_qbo_protegida(cuenta_qbo):
            self._registrar_error_item("Recrear A#", item, "No se puede preparar A# porque la cuenta fuente es de sistema", cuenta_qbo=cuenta_qbo)
            return False

        acctnum_actual = trim(cuenta_qbo.get("AcctNum"))
        if re.match(r"^A\d+$", acctnum_actual):
            return True

        contador_a = self.contador_a_inicial
        while True:
            nuevo_num = f"A{contador_a}"
            ocupado = self.cuentas_qbo_por_num.get(nuevo_num)
            if not ocupado or ocupado.get("Id") == cuenta_qbo.get("Id"):
                break
            contador_a += 1
        self.contador_a_inicial = contador_a + 1

        full_name = trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name"))
        name_actual_corto = trim(cuenta_qbo.get("Name")) or (full_name.rsplit(":", 1)[-1] if full_name else "Cuenta")
        nuevo_name_a = self._nombre_temporal_a(name_actual_corto, nuevo_num)
        saldo = float(cuenta_qbo.get("CurrentBalance", 0) or 0)
        self.log.warning(f"  [RECREAR-A#] {acctnum_actual or '(sin num)'} | {full_name} -> AcctNum={nuevo_num}, Name={nuevo_name_a}. Motivo: {motivo}")

        self.preparadas_inactivar.append({
            "Number": nuevo_num,
            "Full name": full_name,
            "Type": trim(cuenta_qbo.get("AccountType")),
            "Detail type": trim(cuenta_qbo.get("AccountSubType")),
            "Total balance": saldo,
            "Origen_marca": "Recrear_A#_TARDIO",
            "encontrada": True,
            "saldo": saldo,
            "cuenta_actual": item.get("cuenta_actual", ""),
            "nombre_actual": item.get("nombre_actual", ""),
            "motivo_recrear": motivo,
        })

        if not self.dry_run:
            try:
                payload = construir_payload_update(
                    cuenta_qbo,
                    nuevo_name=nuevo_name_a,
                    nuevo_acctnum=nuevo_num,
                    vaciar_parent=True,
                )
                resp, tid = self.qbo.actualizar_cuenta(payload)
                self._reindexar_cuenta(resp or cuenta_qbo)
            except QBOError as e:
                self._registrar_error_item("Recrear A#", item, f"Error preparando A# tardio: {e.body[:300]}", cuenta_qbo=cuenta_qbo)
                return False
        else:
            cuenta_qbo["AcctNum"] = nuevo_num
            cuenta_qbo["Name"] = nuevo_name_a
            cuenta_qbo["FullyQualifiedName"] = nuevo_name_a
            cuenta_qbo["SubAccount"] = False
            self._reindexar_cuenta(cuenta_qbo)

        self.stats["inactivadas"] += 1
        return True

    def _forzar_create_despues_de_a(self, item, cuenta_qbo, motivo):
        """Convierte un UPDATE inviable en A# + CREATE dentro de la misma corrida."""
        if not self._preparar_a_en_tiempo(cuenta_qbo, item, motivo):
            return False
        item["operacion"] = "create"
        item["accion"] = "asignada"
        item["qbo_id"] = ""
        item["motivo_forzar_create"] = motivo
        self.force_create_by_cuenta_nueva[item.get("cuenta_nueva", "")] = motivo
        return True

    def _crear_cuenta_desde_item(self, item, parent_id, parent_fqn, name_corto, cn, nn, accion, currency_ref):
        """Crea una cuenta usando el item actual y registra resultado/informe."""
        currency_ref = self._resolver_moneda_create_por_madre(item, parent_id, parent_fqn, currency_ref)
        if not self._validar_moneda_parent(item, parent_id, parent_fqn, currency_ref):
            return
        etiqueta = "CREATE-asig" if accion == "asignada" else "CREATE-new"
        self.log.info(f"  [{etiqueta}] {cn} | {name_corto} (parent_id={parent_id})")
        if not self.dry_run:
            try:
                payload = construir_payload_create(
                    name=name_corto,
                    account_type=normalizar_tipo_api(item["account_type"]),
                    account_subtype=normalizar_subtipo_api(item.get("account_subtype")),
                    account_number=cn,
                    parent_id=parent_id,
                    currency_ref=currency_ref,
                )
                resp, tid = self.qbo.crear_cuenta(payload)
                self._reindexar_cuenta(resp)
                self.fqn_a_id_recien_creadas[nn] = resp.get("Id")
                self.stats["creadas"] += 1
                self.fqn_procesados_ok.add(clave_espacios(nn))
                self.validacion_catalogo.append({"Number": cn, "Full name": nn, "Estado": "Creada", "Fuente": "Estándar" if accion == "nueva" else "Homologación", "Observación": ""})
            except QBOError as e:
                self.log.error(f"    ERROR create (tid {e.intuit_tid}): {e.body[:300]}")
                self.stats["errores"] += 1
                self.errores_carga.append({
                    "Origen": "Create", "Archivo": "tabla_std" if accion == "nueva" else "tabla_org", "Name": name_corto,
                    "Account Number": cn, "Error": e.body[:500], "S.No": "", "QbId": "",
                    "Account Type": item["account_type"], "Account Subtype": item["account_subtype"],
                    "Parent Account": parent_fqn or "", "Description": "", "Opening Balance": "",
                    "Opening Balance Date": "", "Currency Code": currency_ref or "",
                })
                self.validacion_catalogo.append({"Number": cn, "Full name": nn, "Estado": "Error", "Fuente": "Estándar" if accion == "nueva" else "Homologación", "Observación": e.body[:200]})
        else:
            cuenta_simulada = {
                "Id": f"dry-{cn}", "SyncToken": "0", "AcctNum": cn, "Name": name_corto,
                "FullyQualifiedName": nn, "AccountType": normalizar_tipo_api(item["account_type"]),
                "AccountSubType": normalizar_subtipo_api(item.get("account_subtype")),
                "CurrencyRef": {"value": currency_ref} if currency_ref else {},
            }
            self._reindexar_cuenta(cuenta_simulada)
            self.stats["creadas"] += 1
            self.fqn_procesados_ok.add(clave_espacios(nn))
            self.fqn_a_id_recien_creadas[nn] = cuenta_simulada["Id"]
            self.validacion_catalogo.append({"Number": cn, "Full name": nn, "Estado": "Creada", "Fuente": "Estándar" if accion == "nueva" else "Homologación", "Observación": "DRY-RUN"})

    def _procesar_item(self, item):
        """Procesa una accion individual (update o create)."""
        cn = item["cuenta_nueva"]
        nn = item["nombre_nuevo"]
        accion = item["accion"]
        operacion = item.get("operacion")
        name_corto = self._nombre_final_item(item)

        parent_fqn = self.construir_parent_fqn(nn)
        parent_id = self.buscar_padre_id(parent_fqn) if parent_fqn else None

        if parent_fqn and not parent_id:
            parent_key = clave_espacios(parent_fqn)
            if parent_key in self.plan_por_fqn:
                obs_parent = (
                    f"Padre '{parent_fqn}' existe en la cola de procesamiento, "
                    f"pero no esta disponible al procesar esta cuenta. "
                    f"Debe revisarse si el padre fallo, fue omitido o no se actualizo antes."
                )
            else:
                obs_parent = f"Padre '{parent_fqn}' no existe en QBO ni en la cola de procesamiento"
            self.log.warning(f"  [SKIP] {obs_parent} para {cn} | {nn}")
            self.stats["skipped"] += 1
            self.validacion_catalogo.append({
                "Number": cn,
                "Full name": nn,
                "Estado": "Inconsistente",
                "Fuente": "Homologación" if accion == "asignada" else "Estándar",
                "Observación": obs_parent,
            })
            return

        currency_ref = normalizar_currency_ref(item["currency"]) or self.home_currency or "CRC"
        self._aplicar_tipo_madre(item, parent_id, parent_fqn)

        if operacion != "update":
            currency_ref = self._resolver_moneda_create_por_madre(item, parent_id, parent_fqn, currency_ref)

        if operacion == "update":
            cuenta_qbo = self._obtener_cuenta_item(item)
            if not cuenta_qbo:
                self._registrar_error_item("Update", item, "No se encontro cuenta QBO fuente para actualizar", parent_fqn=parent_fqn or "")
                return
            if es_cuenta_qbo_protegida(cuenta_qbo):
                self._registrar_cuenta_sistema(cuenta_qbo)
                self._registrar_error_item("Cuenta de sistema", item, "No se puede cambiar cuenta de sistema", cuenta_qbo=cuenta_qbo, parent_fqn=parent_fqn or "")
                return
            if parent_id and str(parent_id) == str(cuenta_qbo.get("Id")):
                motivo = "parent destino resuelve a la misma cuenta fuente"
                if self._forzar_create_despues_de_a(item, cuenta_qbo, motivo):
                    return self._crear_cuenta_desde_item(item, parent_id, parent_fqn, name_corto, cn, nn, accion, currency_ref)
                return
            if not self._validar_moneda_update(item, cuenta_qbo):
                return
            if not self._validar_moneda_parent(item, parent_id, parent_fqn, currency_ref):
                return

            # Validacion previa: QBO exige que subcuenta y madre tengan el mismo AccountType.
            # No intentamos corregirlo cambiando el tipo del UPDATE, porque QBO no permite
            # cambiar el tipo de una cuenta que tiene subcuentas. Si difiere, se informa
            # como error controlado y se continua con la siguiente cuenta.
            if parent_id:
                parent = self._obtener_cuenta_por_id(parent_id)
                parent_type = trim(parent.get("AccountType")) if parent else ""
                actual_type = trim(cuenta_qbo.get("AccountType"))
                if parent_type and actual_type and parent_type != actual_type:
                    motivo = f"tipo actual={actual_type}, tipo madre destino={parent_type}"
                    if self._forzar_create_despues_de_a(item, cuenta_qbo, motivo):
                        return self._crear_cuenta_desde_item(item, parent_id, parent_fqn, name_corto, cn, nn, accion, currency_ref)
                    return

            self.log.info(f"  [UPDATE] {item['cuenta_actual']} -> {cn} | {name_corto}")
            if not self.dry_run:
                try:
                    # En UPDATE no se cambia AccountType/AccountSubType.
                    # QBO rechaza cambios de tipo en cuentas con subcuentas y, para
                    # homologacion, el objetivo operativo aqui es liberar/renombrar/numerar/mover.
                    # Los tipos se controlan en CREATE y en validaciones de plantilla.
                    payload = construir_payload_update(
                        cuenta_qbo,
                        nuevo_name=name_corto,
                        nuevo_acctnum=cn,
                        nuevo_parent_id=parent_id,
                        vaciar_parent=(parent_id is None),
                    )
                    resp, tid = self.qbo.actualizar_cuenta(payload)
                    cuenta_actualizada = resp or cuenta_qbo
                    self._reindexar_cuenta(cuenta_actualizada)
                    self.fqn_a_id_recien_creadas[nn] = cuenta_actualizada.get("Id")
                    self.stats["actualizadas"] += 1
                    self.fqn_procesados_ok.add(clave_espacios(nn))
                    self.validacion_catalogo.append({"Number": cn, "Full name": nn, "Estado": "Actualizada", "Fuente": "Homologación", "Observación": ""})
                except QBOError as e:
                    self.log.error(f"    ERROR update (tid {e.intuit_tid}): {e.body[:300]}")
                    self.stats["errores"] += 1
                    self.errores_carga.append({
                        "Origen": "Update", "Archivo": "tabla_org", "Name": name_corto, "Account Number": cn,
                        "Error": e.body[:500], "S.No": "", "QbId": cuenta_qbo.get("Id", ""),
                        "Account Type": item["account_type"], "Account Subtype": item["account_subtype"],
                        "Parent Account": parent_fqn or "", "Description": "", "Opening Balance": "",
                        "Opening Balance Date": "", "Currency Code": currency_ref or "",
                    })
                    self.validacion_catalogo.append({"Number": cn, "Full name": nn, "Estado": "Error", "Fuente": "Homologación", "Observación": e.body[:200]})
            else:
                cuenta_qbo["AcctNum"] = cn
                cuenta_qbo["Name"] = name_corto
                cuenta_qbo["FullyQualifiedName"] = nn
                self._reindexar_cuenta(cuenta_qbo)
                self.stats["actualizadas"] += 1
                self.fqn_procesados_ok.add(clave_espacios(nn))
                self.fqn_a_id_recien_creadas[nn] = cuenta_qbo.get("Id", f"dry-{cn}")
                self.validacion_catalogo.append({"Number": cn, "Full name": nn, "Estado": "Actualizada", "Fuente": "Homologación", "Observación": "DRY-RUN"})
            return

        return self._crear_cuenta_desde_item(item, parent_id, parent_fqn, name_corto, cn, nn, accion, currency_ref)

    # -------------------------------------------------------
    # RESUMEN
    # -------------------------------------------------------

    def imprimir_resumen(self):
        self.log.info("\n" + "=" * 60)
        self.log.info("RESUMEN" + ("  (DRY-RUN, no se modifico QBO)" if self.dry_run else ""))
        self.log.info("=" * 60)
        self.log.info(f"  Inactivadas:   {self.stats['inactivadas']}")
        self.log.info(f"  Actualizadas:  {self.stats['actualizadas']}")
        self.log.info(f"  Creadas:       {self.stats['creadas']}")
        self.log.info(f"  Saltadas:      {self.stats['skipped']}")
        self.log.info(f"  Cuentas sist.: {self.stats['sistema']}")
        self.log.info(f"  Errores:       {self.stats['errores']}")
        self.log.info("")

    def generar_informe(self, carpeta_salida):
        """Genera el informe final en formato Excel con 5 pestanas."""
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment

        nombre = "Informe_estandarizacion_DRYRUN.xlsx" if self.dry_run \
                 else f"Informe_estandarizacion_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        path = Path(carpeta_salida) / nombre

        wb = Workbook()

        # Estilos
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill("solid", fgColor="1A4D2E")
        title_font = Font(bold=True, size=14, color="1A4D2E")

        # --------------------------------------------------
        # Pestana 1: Informe (resumen ejecutivo)
        # --------------------------------------------------
        ws = wb.active
        ws.title = "Informe"
        ws["A1"] = "INFORME DE ESTANDARIZACION DE CATALOGO QBO"
        ws["A1"].font = title_font
        ws.merge_cells("A1:E1")

        ws["A2"] = ("Modo: DRY-RUN (simulacion, NO se modifico QBO)"
                    if self.dry_run else "Modo: EJECUCION REAL")
        ws["A2"].font = Font(italic=True, size=10)
        ws["A2"].fill = PatternFill("solid", fgColor="FFF5E0")
        ws.merge_cells("A2:E2")

        headers = ["Metrica", "Valor", "Pestana", "Accion requerida", "Nota"]
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=4, column=c, value=h)
            cell.font = header_font
            cell.fill = header_fill

        # Conteo de validacion catalogo por estado
        por_estado = {}
        for v in self.validacion_catalogo:
            por_estado[v["Estado"]] = por_estado.get(v["Estado"], 0) + 1

        # Conteo inactivar
        con_saldo = [p for p in self.preparadas_inactivar
                     if p.get("encontrada") and abs(p.get("saldo", 0)) > 0.01]
        sin_saldo = [p for p in self.preparadas_inactivar
                     if p.get("encontrada") and abs(p.get("saldo", 0)) <= 0.01]
        no_encontradas = [p for p in self.preparadas_inactivar
                          if not p.get("encontrada")]

        filas_resumen = [
            ("Actualizadas correctamente", por_estado.get("Actualizada", 0),
             "1. Validacion de catalogo", "No", "Coinciden con homologacion"),
            ("Creadas (coinciden con catalogo)", por_estado.get("Creada", 0),
             "1. Validacion de catalogo", "No", ""),
            ("Inconsistentes (sin padre o sin mapeo)", por_estado.get("Inconsistente", 0),
             "1. Validacion de catalogo", "Si",
             "Revisar manualmente, padre no encontrado"),
            ("Cuentas preparadas para inactivar (sin saldo)", len(sin_saldo),
             "2. Cuentas para inactivar", "Si - manual en QBO",
             "Marcar como inactivas manualmente"),
            ("Cuentas para inactivar con saldo", len(con_saldo),
             "3. Inactivar con saldo", "Si - reclasificar saldo",
             "Reclasificar saldo y luego inactivar"),
            ("No encontradas en QBO (Inactivar=Si pero no existe)",
             len(no_encontradas), "2. Cuentas para inactivar", "Revisar",
             "Probablemente ya inactivas"),
            ("Cuentas de sistema QBO", len(self.cuentas_sistema),
             "5. Cuentas sistema", "Revisar",
             "No se modifican por API"),
            ("Errores durante la carga", len(self.errores_carga),
             "4. Errores", "Si" if self.errores_carga else "No",
             "Revisar mensajes y reintentar"),
        ]

        for i, fila in enumerate(filas_resumen, 5):
            for c, v in enumerate(fila, 1):
                cell = ws.cell(row=i, column=c, value=v)
                if c == 4 and "Si" in str(v):
                    cell.fill = PatternFill("solid", fgColor="FFE4E1")

        # Ajustar anchos
        ws.column_dimensions["A"].width = 45
        ws.column_dimensions["B"].width = 10
        ws.column_dimensions["C"].width = 25
        ws.column_dimensions["D"].width = 25
        ws.column_dimensions["E"].width = 50

        # --------------------------------------------------
        # Pestana 2: 1. Validacion de catalogo
        # --------------------------------------------------
        ws = wb.create_sheet("1. Validacion de catalogo")
        cols = ["Number", "Full name", "Estado", "Fuente", "Observacion"]
        for c, h in enumerate(cols, 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = header_font
            cell.fill = header_fill

        for i, v in enumerate(self.validacion_catalogo, 2):
            ws.cell(row=i, column=1, value=v.get("Number"))
            ws.cell(row=i, column=2, value=v.get("Full name"))
            ws.cell(row=i, column=3, value=v.get("Estado"))
            ws.cell(row=i, column=4, value=v.get("Fuente"))
            ws.cell(row=i, column=5, value=v.get("Observación") or v.get("Observacion"))

            # Colorear segun estado
            estado = v.get("Estado", "")
            if estado == "Error":
                fill_color = "FFCCCC"
            elif estado == "Inconsistente":
                fill_color = "FFE4B5"
            elif estado in ("Actualizada", "Creada"):
                fill_color = "E0FFE0"
            elif estado == "Ya existe":
                fill_color = "E2F0D9"
            elif estado == "Cuenta de sistema":
                fill_color = "FFF2CC"
            else:
                fill_color = None
            if fill_color:
                for c in range(1, 6):
                    ws.cell(row=i, column=c).fill = PatternFill("solid", fgColor=fill_color)

        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 60
        ws.column_dimensions["C"].width = 15
        ws.column_dimensions["D"].width = 15
        ws.column_dimensions["E"].width = 50

        # --------------------------------------------------
        # Pestana 3: 2. Cuentas para inactivar (todas las preparadas)
        # --------------------------------------------------
        ws = wb.create_sheet("2. Cuentas para inactivar")
        cols = ["Number", "Full name", "Type", "Detail type", "Total balance", "Origen_marca"]
        for c, h in enumerate(cols, 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = header_font
            cell.fill = header_fill

        # Listar solo las preparadas SIN saldo (las con saldo van en pestana 3)
        idx = 2
        for p in self.preparadas_inactivar:
            if not p.get("encontrada"):
                # Igual la mostramos pero con marca
                for c, k in enumerate(cols, 1):
                    ws.cell(row=idx, column=c, value=p.get(k, ""))
                # Marcar en amarillo
                for c in range(1, 7):
                    ws.cell(row=idx, column=c).fill = PatternFill("solid", fgColor="FFFACD")
                idx += 1
            elif abs(p.get("saldo", 0)) <= 0.01:
                for c, k in enumerate(cols, 1):
                    ws.cell(row=idx, column=c, value=p.get(k, ""))
                idx += 1

        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 50
        ws.column_dimensions["C"].width = 25
        ws.column_dimensions["D"].width = 25
        ws.column_dimensions["E"].width = 15
        ws.column_dimensions["F"].width = 25

        # --------------------------------------------------
        # Pestana 4: 3. Inactivar con saldo
        # --------------------------------------------------
        ws = wb.create_sheet("3. Inactivar con saldo")
        cols = ["Number", "Full name", "Type", "Detail type", "Total balance",
                "Cuenta a reclasificar madre", "Cuenta a reclasificar hija"]
        for c, h in enumerate(cols, 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = header_font
            cell.fill = header_fill

        for i, p in enumerate(con_saldo, 2):
            ws.cell(row=i, column=1, value=p.get("Number"))
            ws.cell(row=i, column=2, value=p.get("Full name"))
            ws.cell(row=i, column=3, value=p.get("Type"))
            ws.cell(row=i, column=4, value=p.get("Detail type"))
            ws.cell(row=i, column=5, value=p.get("Total balance"))
            # Columnas F y G quedan vacias para que el contador las complete
            for c in range(1, 8):
                ws.cell(row=i, column=c).fill = PatternFill("solid", fgColor="FFE4B5")

        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 50
        ws.column_dimensions["C"].width = 25
        ws.column_dimensions["D"].width = 25
        ws.column_dimensions["E"].width = 15
        ws.column_dimensions["F"].width = 30
        ws.column_dimensions["G"].width = 30

        # --------------------------------------------------
        # Pestana 5: 4. Errores
        # --------------------------------------------------
        ws = wb.create_sheet("4. Errores")
        cols = ["Origen", "Archivo", "S.No", "Error", "QbId", "Name",
                "Account Type", "Account Subtype", "Account Number",
                "Parent Account", "Description", "Opening Balance",
                "Opening Balance Date", "Currency Code"]
        for c, h in enumerate(cols, 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = header_font
            cell.fill = header_fill

        for i, e in enumerate(self.errores_carga, 2):
            for c, k in enumerate(cols, 1):
                ws.cell(row=i, column=c, value=e.get(k, ""))
            for c in range(1, len(cols) + 1):
                ws.cell(row=i, column=c).fill = PatternFill("solid", fgColor="FFCCCC")

        ws.column_dimensions["A"].width = 15
        ws.column_dimensions["B"].width = 15
        ws.column_dimensions["D"].width = 60
        ws.column_dimensions["F"].width = 40

        # --------------------------------------------------
        # Pestana 6: 5. Cuentas sistema
        # --------------------------------------------------
        ws = wb.create_sheet("5. Cuentas sistema")
        cols = ["QbId", "Account Number", "Name", "Full name", "Account Type",
                "Account Subtype", "Cuenta_Actual", "Nombre_Actual", "Cuenta_Nueva",
                "Nombre_Nuevo", "Estado", "Observación"]
        for c, h in enumerate(cols, 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = header_font
            cell.fill = header_fill
        for i, e in enumerate(self.cuentas_sistema, 2):
            for c, k in enumerate(cols, 1):
                ws.cell(row=i, column=c, value=e.get(k, ""))
            for c in range(1, len(cols) + 1):
                ws.cell(row=i, column=c).fill = PatternFill("solid", fgColor="FFF2CC")
        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 35
        ws.column_dimensions["D"].width = 55
        ws.column_dimensions["E"].width = 25
        ws.column_dimensions["F"].width = 30
        ws.column_dimensions["I"].width = 20
        ws.column_dimensions["J"].width = 55
        ws.column_dimensions["L"].width = 45

        # Guardar
        wb.save(path)
        self.log.info(f"\n  Informe generado en: {path}")
        return path


# ============================================================
# UI
# ============================================================

def seleccionar_archivo(titulo, filtros):
    try:
        import tkinter as tk
        from tkinter import filedialog
    except ImportError:
        return None
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(title=titulo, filetypes=filtros)
    root.destroy()
    return path or None


def main():
    parser = argparse.ArgumentParser(description="Carga catalogo a QBO via API")
    parser.add_argument("plantilla", nargs="?", help="Plantilla V1.2 (xlsm)")
    parser.add_argument("--credenciales", default=None,
                        help="Archivo JSON de credenciales QBO. Si se omite, abre selector.")
    parser.add_argument("--dry-run", action="store_true",
                        help="Simula sin escribir en QBO")
    parser.add_argument("--solo-inactivar", action="store_true",
                        help="Solo procesa inactivaciones")
    parser.add_argument("--solo-nivel", type=int, default=None,
                        help="Procesa solo el nivel N")
    parser.add_argument("--max", type=int, default=None,
                        help="Maximo N cuentas (para pruebas)")
    parser.add_argument("--pausar", action="store_true",
                        help="Pide confirmacion antes de cada bloque")
    parser.add_argument("--desde-nivel", type=int, default=None,
                        help="Continua desde el nivel N sin repetir inactivacion/A#")
    parser.add_argument("--desde-operacion", choices=["crear", "actualizar", "create", "update"], default="crear",
                        help="Operacion desde la cual continuar dentro del nivel: crear o actualizar")
    parser.add_argument("--sin-preliberar-c", action="store_true",
                        help="Omite la etapa 1B C#; util para continuar una corrida donde C# ya fue ejecutado")
    parser.add_argument("--omitir-preflight", action="store_true",
                        help="Omite la validacion previa tabla_org vs QBO real")
    args = parser.parse_args()

    log = setup_logging()

    # Selector de plantilla
    plantilla = args.plantilla
    if not plantilla:
        log.info("Seleccionando plantilla de homologacion V1.2...")
        plantilla = seleccionar_archivo(
            "Selecciona la plantilla de homologacion V1.2",
            [("Excel", "*.xlsm *.xlsx"), ("Todos", "*.*")]
        )
        if not plantilla:
            log.error("Operacion cancelada.")
            return 1

    log.info("=" * 70)
    log.info("  CARGADOR QBO via API")
    log.info("=" * 70)
    log.info(f"  Plantilla: {plantilla}")
    log.info(f"  Modo:      {'DRY-RUN (simulacion)' if args.dry_run else 'EJECUCION REAL'}")
    if args.pausar:        log.info(f"  Pausar:    SI")
    if args.solo_inactivar: log.info(f"  Solo inactivar: SI")
    if args.solo_nivel:    log.info(f"  Solo nivel: {args.solo_nivel}")
    if args.desde_nivel:   log.info(f"  Continuar desde: nivel {args.desde_nivel} - {args.desde_operacion}")
    if args.sin_preliberar_c: log.info(f"  Omitir preliberacion C#: SI")
    if args.omitir_preflight: log.info(f"  Omitir preflight tabla_org vs QBO real: SI")
    if args.max:           log.info(f"  Max cuentas: {args.max}")
    log.info("")

    # Seleccionar y cargar credenciales QBO. No se leen automaticamente.
    credenciales_path = args.credenciales
    if not credenciales_path:
        log.info("Seleccionando archivo de credenciales QBO...")
        credenciales_path = seleccionar_archivo(
            "Selecciona el archivo de credenciales QBO (.json)",
            [("JSON", "*.json"), ("Todos", "*.*")]
        )
        if not credenciales_path:
            log.error("Operacion cancelada: no se selecciono archivo de credenciales.")
            return 1
    creds, credenciales_path = cargar_credenciales(credenciales_path)
    log.info(f"  Credenciales: {Path(credenciales_path).name} | environment={creds.get('environment')} | realm_id={creds.get('realm_id')}")

    # Leer plantilla
    log.info("Leyendo plantilla...")
    filas_org = leer_tabla_org(plantilla)
    filas_std = leer_tabla_std(plantilla)
    log.info(f"  tabla_org: {len(filas_org)} filas")
    log.info(f"  tabla_std: {len(filas_std)} filas")

    # Conectar a QBO
    qbo = QBOClient(creds, log, credenciales_path=credenciales_path)
    qbo.refresh_access_token()

    # Procesar
    cargador = Cargador(qbo, log,
                        dry_run=args.dry_run,
                        pausar=args.pausar,
                        max_cuentas=args.max)

    cargador.indexar_cuentas_qbo()

    # Preflight bloqueante: antes de modificar QBO, confirmar que tabla_org
    # coincide con el catalogo real actual de la compania conectada.
    # En modo continuar (--desde-nivel) se omite por defecto porque QBO ya puede
    # tener A#/C# aplicados de una corrida previa.
    if args.desde_nivel is None and not args.omitir_preflight:
        carpeta_preflight = Path(plantilla).resolve().parent
        if not cargador.preflight_tabla_org_vs_qbo(filas_org, carpeta_preflight):
            return 2
    elif args.desde_nivel is not None and not args.omitir_preflight:
        log.info("  Preflight tabla_org vs QBO omitido por modo continuar (--desde-nivel).")

    cargador.detectar_a_preexistentes()
    cargador.detectar_c_preexistentes()
    if args.desde_nivel is None:
        cargador.analizar_recreaciones_previas(filas_org, filas_std)

    # Si se continua desde un nivel especifico, se asume que A# y normalmente C#
    # ya fueron ejecutados en la corrida anterior. No se repite inactivacion.
    if not args.solo_nivel and args.desde_nivel is None:
        cargador.inactivar(filas_org)

    if not args.solo_inactivar:
        cargador.procesar_niveles(
            filas_org,
            filas_std,
            solo_nivel=args.solo_nivel,
            desde_nivel=args.desde_nivel,
            desde_operacion=args.desde_operacion,
            sin_preliberar_c=(args.sin_preliberar_c or args.desde_nivel is not None),
        )

    cargador.imprimir_resumen()

    # Generar informe Excel en la misma carpeta donde esta la plantilla
    carpeta_informe = Path(plantilla).resolve().parent
    cargador.generar_informe(carpeta_informe)

    return 0


if __name__ == "__main__":
    sys.exit(main())