"""
cargar_a_qbo.py
---------------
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

Credenciales: archivo credenciales.json en la misma carpeta del script.
"""

import sys
import os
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

CREDENCIALES_PATH = SCRIPT_DIR / "credenciales.json"

def cargar_credenciales():
    """Carga credenciales del archivo JSON. Si no existe, lo crea con plantilla."""
    if not CREDENCIALES_PATH.exists():
        plantilla = {
            "client_id": "PEGAR_CLIENT_ID_AQUI",
            "client_secret": "PEGAR_CLIENT_SECRET_AQUI",
            "refresh_token": "PEGAR_REFRESH_TOKEN_AQUI",
            "realm_id": "PEGAR_REALM_ID_AQUI",
            "environment": "production"
        }
        CREDENCIALES_PATH.write_text(json.dumps(plantilla, indent=2), encoding="utf-8")
        print(f"\nERROR: No existia '{CREDENCIALES_PATH.name}'.")
        print(f"Cree una plantilla vacia. Editala con tus credenciales y volve a correr.\n")
        sys.exit(1)

    creds = json.loads(CREDENCIALES_PATH.read_text(encoding="utf-8"))

    if "PEGAR_" in creds.get("client_id", ""):
        print(f"\nERROR: Edita {CREDENCIALES_PATH.name} con tus credenciales reales.\n")
        sys.exit(1)

    return creds


def guardar_credenciales(creds):
    """Reescribe el archivo de credenciales (cuando rota el refresh_token)."""
    CREDENCIALES_PATH.write_text(json.dumps(creds, indent=2), encoding="utf-8")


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

    def __init__(self, credenciales, log):
        self.creds = credenciales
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
            with request.urlopen(req) as r:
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
            guardar_credenciales(self.creds)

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

                with request.urlopen(req) as r:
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
                             activa=None):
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
    if vaciar_parent:
        payload["SubAccount"] = False
        payload["Name"] = cuenta_qbo.get("Name", "")
        payload["AccountType"] = cuenta_qbo["AccountType"]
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

def es_cuenta_qbo_protegida(cuenta_qbo):
    """
    Detecta cuentas especiales/sistema de QBO que no deben pasar por la etapa A#.
    Estas cuentas se omiten en inactivacion, pero pueden seguir al flujo de homologacion
    si la plantilla trae Cuenta_Nueva / Nombre_Nuevo.
    """
    nombre = trim(cuenta_qbo.get("Name")).upper()
    full_name = trim(cuenta_qbo.get("FullyQualifiedName")).upper()
    subtype = trim(cuenta_qbo.get("AccountSubType")).upper()
    tipo = trim(cuenta_qbo.get("AccountType")).upper()

    texto = f"{nombre} {full_name} {subtype} {tipo}"

    patrones = [
        "UNDEPOSITED FUNDS",
        "FONDOS SIN DEPOSITAR",
        "RETAINED EARNINGS",
        "UTILIDADES RETENIDAS",
        "IVA SUSPENSE",
        "TAX",
        "IMPUESTO",
        "PAYROLL CLEARING",
        "NOMINA TRANSITORIA",
        "NÓMINA TRANSITORIA",
        "UNCATEGORIZED INCOME",
        "UNCATEGORISED INCOME",
        "INGRESOS SIN CATEGORIZAR",
        "UNCATEGORIZED EXPENSE",
        "UNCATEGORISED EXPENSE",
        "GASTOS SIN CATEGORIZAR",
        "BILLABLE EXPENSE INCOME",
        "INGRESOS DE GASTOS FACTURABLES",
        "UNAPPLIED CASH BILL PAYMENT EXPENSE",
        "GASTOS DE PAGOS DE FACTURAS DE PROVEEDORES EN EFECTIVO SIN APLICAR",
    ]

    return any(p in texto for p in patrones)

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
        self.cuentas_qbo_por_id  = {}
        # Despues de crear, indexamos por FullyQualifiedName para que las hijas encuentren su padre
        self.fqn_a_id_recien_creadas = {}
        # Contadores
        self.stats = {
            "inactivadas": 0, "creadas": 0, "actualizadas": 0,
            "errores": 0, "skipped": 0
        }
        # Para el informe final
        self.preparadas_inactivar = []  # lista de dicts para pestana "2. Cuentas para inactivar"
        self.validacion_catalogo = []   # lista de dicts para pestana "1. Validacion de catalogo"
        self.errores_carga = []         # lista de dicts para pestana "4. Errores"
        self.contador_a_inicial = 1     # se ajusta despues de detectar A# preexistentes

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
        self.log.info(f"  {len(cuentas)} cuentas encontradas en QBO")

        for c in cuentas:
            num = trim(c.get("AcctNum"))
            name = trim(c.get("Name"))
            fqn  = trim(c.get("FullyQualifiedName"))
            cid  = c.get("Id")
            if num:  self.cuentas_qbo_por_num[num] = c
            if name: self.cuentas_qbo_por_name[name] = c
            if fqn:  self.cuentas_qbo_por_fqn[fqn] = c
            if cid:  self.cuentas_qbo_por_id[cid] = c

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
            c = self.cuentas_qbo_por_fqn.get(na) or self.cuentas_qbo_por_name.get(na)
            if c: return c
        return None

    def buscar_padre_id(self, parent_fqn):
        """Busca el Id del padre por FullyQualifiedName (en QBO + creadas en esta corrida)."""
        if not parent_fqn:
            return None
        # Primero en QBO original
        c = self.cuentas_qbo_por_fqn.get(parent_fqn)
        if c: return c["Id"]
        # Despues en lo recien creado
        return self.fqn_a_id_recien_creadas.get(parent_fqn)

    def construir_parent_fqn(self, nombre_nuevo):
        """Para A:B:C devuelve 'A:B' (path del padre)."""
        if not nombre_nuevo or ":" not in nombre_nuevo:
            return None
        return nombre_nuevo.rsplit(":", 1)[0]

    # -------------------------------------------------------
    # ETAPA 1: INACTIVAR
    # -------------------------------------------------------

    def inactivar(self, filas_org):
        self.log.info("\n" + "=" * 60)
        self.log.info("ETAPA 1: PREPARAR CUENTAS PARA INACTIVAR")
        self.log.info("(renombrar con A#, vaciar parent, queda Active=true)")
        self.log.info("=" * 60)

        candidatas = [f for f in filas_org
                      if trim(f.get("Inactivar")).lower() == "si"]

        if self.max_cuentas:
            candidatas = candidatas[:self.max_cuentas]

        self.log.info(f"  {len(candidatas)} cuentas marcadas para inactivar")

        if not self.confirmar(f"Procesar {len(candidatas)} preparaciones de inactivacion?"):
            self.log.warning("  Salteado por usuario")
            return

        contador_a = self.contador_a_inicial
        for f in candidatas:
            ca = trim(f.get("Cuenta_Actual"))
            na = trim(f.get("Nombre_Actual"))

            cuenta_qbo = self.buscar_cuenta_qbo(ca, na)
            if not cuenta_qbo:
                self.log.warning(f"  [SKIP] No encontrada en QBO: {ca or '(sin num)'} | {na}")
                self.preparadas_inactivar.append({
                    "Number": f"A{contador_a}",
                    "Full name": na,
                    "Type": "",
                    "Detail type": "",
                    "Total balance": 0,
                    "Origen_marca": "Plantilla_no_match",
                    "encontrada": False,
                    "saldo": 0,
                })
                self.stats["skipped"] += 1
                contador_a += 1
                continue

            # Cuentas especiales de QBO: no se preparan con A#
            if es_cuenta_qbo_protegida(cuenta_qbo):
                full_name_protegida = trim(cuenta_qbo.get("FullyQualifiedName") or cuenta_qbo.get("Name"))
                self.log.warning(
                    f"  [SKIP-PROTEGIDA] Cuenta especial QBO, no se prepara con A#: "
                    f"{ca or '(sin num)'} | {full_name_protegida}"
                )
                self.preparadas_inactivar.append({
                    "Number": trim(cuenta_qbo.get("AcctNum")),
                    "Full name": full_name_protegida,
                    "Type": trim(cuenta_qbo.get("AccountType")),
                    "Detail type": trim(cuenta_qbo.get("AccountSubType")),
                    "Total balance": float(cuenta_qbo.get("CurrentBalance", 0) or 0),
                    "Origen_marca": "QBO_PROTEGIDA_NO_A#",
                    "encontrada": True,
                    "saldo": float(cuenta_qbo.get("CurrentBalance", 0) or 0),
                    "cuenta_actual": ca,
                    "nombre_actual": na,
                })
                self.stats["skipped"] += 1
                continue

            # Si la cuenta ya fue preparada en una corrida anterior con A#, no volver a procesarla
            acctnum_actual = trim(cuenta_qbo.get("AcctNum"))
            if re.match(r"^A\d+$", acctnum_actual):
                self.log.warning(
                    f"  [SKIP] Ya preparada previamente con {acctnum_actual}: "
                    f"{ca or '(sin num)'} | {na}"
                )
                self.stats["skipped"] += 1
                continue

            nuevo_num = f"A{contador_a}"
            saldo = float(cuenta_qbo.get("CurrentBalance", 0) or 0)
            # Nombre actual corto
            name_actual_corto = trim(cuenta_qbo.get("Name"))
            full_name = trim(cuenta_qbo.get("FullyQualifiedName") or name_actual_corto)

            self.log.info(f"  [A#] {ca or '(sin num)'} '{full_name}' -> AcctNum={nuevo_num}, parent vacio, Active=true (saldo={saldo})")

            self.preparadas_inactivar.append({
                "Number": nuevo_num,
                "Full name": full_name,
                "Type": trim(cuenta_qbo.get("AccountType")),
                "Detail type": trim(cuenta_qbo.get("AccountSubType")),
                "Total balance": saldo,
                "Origen_marca": "Plantilla_Inactivar=Si",
                "encontrada": True,
                "saldo": saldo,
                "cuenta_actual": ca,
                "nombre_actual": na,
            })

            if not self.dry_run:
                try:
                    payload = construir_payload_update(
                        cuenta_qbo,
                        nuevo_acctnum=nuevo_num,
                        vaciar_parent=True,
                        # NO inactivar (Active queda true)
                    )
                    resp, tid = self.qbo.actualizar_cuenta(payload)
                    self.stats["inactivadas"] += 1
                    cuenta_qbo["SyncToken"] = resp.get("SyncToken", cuenta_qbo["SyncToken"])

                    # Actualizar el número local para que el índice refleje el cambio
                    cuenta_qbo["AcctNum"] = nuevo_num

                except QBOError as e:
                    self.log.error(f"    ERROR (tid {e.intuit_tid}): {e.body[:200]}")
                    self.stats["errores"] += 1
                    self.errores_carga.append({
                        "Origen": "Inactivacion",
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

                # Siempre avanzar el consecutivo, haya éxito o error,
                # para no reutilizar el mismo A# en la siguiente cuenta.
                contador_a += 1

            else:
                self.stats["inactivadas"] += 1
                contador_a += 1

    # -------------------------------------------------------
    # ETAPA 2+: PROCESAR POR NIVELES
    # -------------------------------------------------------

    def procesar_niveles(self, filas_org, filas_std):
        # Construir el plan: cada elemento es (nivel, accion, datos)
        plan = self._construir_plan(filas_org, filas_std)

        # Agrupar por nivel
        niveles = {}
        for item in plan:
            niveles.setdefault(item["nivel"], []).append(item)

        for nivel in sorted(niveles.keys()):
            items = niveles[nivel]
            if self.max_cuentas:
                items = items[:self.max_cuentas]

            self.log.info("\n" + "=" * 60)
            self.log.info(f"ETAPA NIVEL {nivel}: {len(items)} cuentas")
            self.log.info("=" * 60)

            if not self.confirmar(f"Procesar nivel {nivel} ({len(items)} cuentas)?"):
                self.log.warning(f"  Nivel {nivel} salteado por usuario")
                continue

            for item in items:
                self._procesar_item(item)

    def _construir_plan(self, filas_org, filas_std):
        """Construye lista de acciones a ejecutar (update + create)."""
        plan = []

        # Set de Cuenta_Nueva asignadas en tabla_org
        asignadas = set()

        # Pasada 1: filas de tabla_org con Cuenta_Nueva
        for f in filas_org:
            inactivar = trim(f.get("Inactivar")).lower()

            cuenta_actual_tmp = trim(f.get("Cuenta_Actual"))
            nombre_actual_tmp = trim(f.get("Nombre_Actual"))
            cuenta_qbo_tmp = self.buscar_cuenta_qbo(cuenta_actual_tmp, nombre_actual_tmp)

            # Si es Inactivar=Si, normalmente no entra al plan.
            # Excepcion: si es cuenta protegida de QBO, no se prepara con A#,
            # pero si trae Cuenta_Nueva / Nombre_Nuevo, se deja seguir al flujo de homologacion.
            if inactivar == "si":
                if not cuenta_qbo_tmp or not es_cuenta_qbo_protegida(cuenta_qbo_tmp):
                    continue

            cuenta_nueva = trim(f.get("Cuenta_Nueva"))
            if not cuenta_nueva:
                continue

            asignadas.add(cuenta_nueva)
            nombre_nuevo = trim(f.get("Nombre_Nuevo"))
            cambiar_nombre = trim(f.get("Cambiar_Nombre")).lower() == "si"

            # Buscar info del catalogo std
            std_row = next((s for s in filas_std
                            if trim(s.get("Cuenta_Nueva")) == cuenta_nueva), None)
            if not std_row:
                self.log.warning(f"  Cuenta_Nueva {cuenta_nueva} no esta en tabla_std")
                continue

            tipo_es = trim(std_row.get("Tipo"))
            subtipo_es = trim(std_row.get("Subtipo"))
            moneda = trim(std_row.get("Moneda"))
            tipo_saa, subtipo_saa = traducir_tipos(tipo_es, subtipo_es)

            plan.append({
                "nivel": calcular_nivel(nombre_nuevo),
                "accion": "asignada",
                "cuenta_actual": trim(f.get("Cuenta_Actual")),
                "nombre_actual": trim(f.get("Nombre_Actual")),
                "cuenta_nueva": cuenta_nueva,
                "nombre_nuevo": nombre_nuevo,
                "cambiar_nombre": cambiar_nombre,
                "account_type": tipo_saa,
                "account_subtype": subtipo_saa,
                "currency": moneda,
            })

        # Pasada 2: cuentas del std que NO estan asignadas (crear nuevas)
        for s in filas_std:
            cuenta_nueva = trim(s.get("Cuenta_Nueva"))
            if not cuenta_nueva or cuenta_nueva in asignadas:
                continue

            nombre_nuevo = trim(s.get("Nombre_Nuevo"))
            tipo_es = trim(s.get("Tipo"))
            subtipo_es = trim(s.get("Subtipo"))
            moneda = trim(s.get("Moneda"))
            tipo_saa, subtipo_saa = traducir_tipos(tipo_es, subtipo_es)

            plan.append({
                "nivel": calcular_nivel(nombre_nuevo),
                "accion": "nueva",
                "cuenta_actual": "",
                "nombre_actual": "",
                "cuenta_nueva": cuenta_nueva,
                "nombre_nuevo": nombre_nuevo,
                "cambiar_nombre": False,
                "account_type": tipo_saa,
                "account_subtype": subtipo_saa,
                "currency": moneda,
            })

        return plan

    def _procesar_item(self, item):
        """Procesa una accion individual (update o create)."""
        cn = item["cuenta_nueva"]
        nn = item["nombre_nuevo"]
        accion = item["accion"]

        # Resolver name corto
        if item["cambiar_nombre"] and item["nombre_actual"]:
            na = item["nombre_actual"]
            name_corto = na.rsplit(":", 1)[1] if ":" in na else na
        else:
            name_corto = obtener_nombre_corto(nn)

        # Resolver parent_id
        parent_fqn = self.construir_parent_fqn(nn)
        parent_id = self.buscar_padre_id(parent_fqn) if parent_fqn else None

        if parent_fqn and not parent_id:
            self.log.warning(f"  [SKIP] No encuentro padre '{parent_fqn}' para {cn} | {nn}")
            self.stats["skipped"] += 1
            self.validacion_catalogo.append({
                "Number": cn,
                "Full name": nn,
                "Estado": "Inconsistente",
                "Fuente": "Homologación" if accion == "asignada" else "Estándar",
                "Observación": f"Padre '{parent_fqn}' no encontrado",
            })
            return

        currency_ref = normalizar_currency_ref(item["currency"])

        if accion == "asignada":
            # Existe en QBO?
            cuenta_qbo = self.buscar_cuenta_qbo(item["cuenta_actual"], item["nombre_actual"])
            if cuenta_qbo:
                # UPDATE
                self.log.info(f"  [UPDATE] {item['cuenta_actual']} -> {cn} | {name_corto}")
                if not self.dry_run:
                    try:
                        payload = construir_payload_update(
                            cuenta_qbo,
                            nuevo_name=name_corto,
                            nuevo_acctnum=cn,
                            nuevo_parent_id=parent_id,
                            vaciar_parent=(parent_id is None),
                        )
                        resp, tid = self.qbo.actualizar_cuenta(payload)
                        cuenta_qbo["SyncToken"] = resp.get("SyncToken", cuenta_qbo["SyncToken"])
                        cuenta_qbo["FullyQualifiedName"] = nn
                        self.cuentas_qbo_por_fqn[nn] = cuenta_qbo
                        self.fqn_a_id_recien_creadas[nn] = cuenta_qbo["Id"]
                        self.stats["actualizadas"] += 1
                        self.validacion_catalogo.append({
                            "Number": cn,
                            "Full name": nn,
                            "Estado": "Actualizada",
                            "Fuente": "Homologación",
                            "Observación": "",
                        })
                    except QBOError as e:
                        self.log.error(f"    ERROR update (tid {e.intuit_tid}): {e.body[:200]}")
                        self.stats["errores"] += 1
                        self.errores_carga.append({
                            "Origen": "Update",
                            "Archivo": "tabla_org",
                            "Name": name_corto,
                            "Account Number": cn,
                            "Error": e.body[:500],
                            "S.No": "",
                            "QbId": cuenta_qbo.get("Id", ""),
                            "Account Type": item["account_type"],
                            "Account Subtype": item["account_subtype"],
                            "Parent Account": parent_fqn or "",
                            "Description": "",
                            "Opening Balance": "",
                            "Opening Balance Date": "",
                            "Currency Code": currency_ref or "",
                        })
                        self.validacion_catalogo.append({
                            "Number": cn,
                            "Full name": nn,
                            "Estado": "Error",
                            "Fuente": "Homologación",
                            "Observación": e.body[:200],
                        })
                else:
                    self.stats["actualizadas"] += 1
                    self.fqn_a_id_recien_creadas[nn] = f"dry-{cn}"
                    self.validacion_catalogo.append({
                        "Number": cn,
                        "Full name": nn,
                        "Estado": "Actualizada",
                        "Fuente": "Homologación",
                        "Observación": "DRY-RUN",
                    })
                return

            # No existe en QBO pero la asigne -> CREATE
            self.log.info(f"  [CREATE-asig] {cn} | {name_corto} (parent_id={parent_id})")
        else:
            self.log.info(f"  [CREATE-new]  {cn} | {name_corto} (parent_id={parent_id})")

        if not self.dry_run:
            try:
                payload = construir_payload_create(
                    name=name_corto,
                    account_type=item["account_type"],
                    account_subtype=item["account_subtype"],
                    account_number=cn,
                    parent_id=parent_id,
                    currency_ref=currency_ref,
                )
                resp, tid = self.qbo.crear_cuenta(payload)
                self.fqn_a_id_recien_creadas[nn] = resp.get("Id")
                self.cuentas_qbo_por_fqn[nn] = resp
                self.stats["creadas"] += 1
                self.validacion_catalogo.append({
                    "Number": cn,
                    "Full name": nn,
                    "Estado": "Creada",
                    "Fuente": "Estándar" if accion == "nueva" else "Homologación",
                    "Observación": "",
                })
            except QBOError as e:
                self.log.error(f"    ERROR create (tid {e.intuit_tid}): {e.body[:300]}")
                self.stats["errores"] += 1
                self.errores_carga.append({
                    "Origen": "Create",
                    "Archivo": "tabla_std" if accion == "nueva" else "tabla_org",
                    "Name": name_corto,
                    "Account Number": cn,
                    "Error": e.body[:500],
                    "S.No": "",
                    "QbId": "",
                    "Account Type": item["account_type"],
                    "Account Subtype": item["account_subtype"],
                    "Parent Account": parent_fqn or "",
                    "Description": "",
                    "Opening Balance": "",
                    "Opening Balance Date": "",
                    "Currency Code": currency_ref or "",
                })
                self.validacion_catalogo.append({
                    "Number": cn,
                    "Full name": nn,
                    "Estado": "Error",
                    "Fuente": "Estándar" if accion == "nueva" else "Homologación",
                    "Observación": e.body[:200],
                })
        else:
            self.stats["creadas"] += 1
            self.fqn_a_id_recien_creadas[nn] = f"dry-{cn}"
            self.validacion_catalogo.append({
                "Number": cn,
                "Full name": nn,
                "Estado": "Creada",
                "Fuente": "Estándar" if accion == "nueva" else "Homologación",
                "Observación": "DRY-RUN",
            })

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
    if args.max:           log.info(f"  Max cuentas: {args.max}")
    log.info("")

    # Cargar credenciales
    creds = cargar_credenciales()

    # Leer plantilla
    log.info("Leyendo plantilla...")
    filas_org = leer_tabla_org(plantilla)
    filas_std = leer_tabla_std(plantilla)
    log.info(f"  tabla_org: {len(filas_org)} filas")
    log.info(f"  tabla_std: {len(filas_std)} filas")

    # Conectar a QBO
    qbo = QBOClient(creds, log)
    qbo.refresh_access_token()

    # Procesar
    cargador = Cargador(qbo, log,
                        dry_run=args.dry_run,
                        pausar=args.pausar,
                        max_cuentas=args.max)

    cargador.indexar_cuentas_qbo()
    cargador.detectar_a_preexistentes()

    if not args.solo_nivel:
        cargador.inactivar(filas_org)

    if not args.solo_inactivar:
        if args.solo_nivel:
            # filtrar plan solo al nivel pedido
            plan = cargador._construir_plan(filas_org, filas_std)
            niveles_dict = {args.solo_nivel: [i for i in plan if i["nivel"] == args.solo_nivel]}
            items = niveles_dict[args.solo_nivel]
            if args.max:
                items = items[:args.max]
            log.info(f"\nProcesando solo nivel {args.solo_nivel}: {len(items)} cuentas")
            for item in items:
                cargador._procesar_item(item)
        else:
            cargador.procesar_niveles(filas_org, filas_std)

    cargador.imprimir_resumen()

    # Generar informe Excel en la misma carpeta donde esta la plantilla
    carpeta_informe = Path(plantilla).resolve().parent
    cargador.generar_informe(carpeta_informe)

    return 0


if __name__ == "__main__":
    sys.exit(main())