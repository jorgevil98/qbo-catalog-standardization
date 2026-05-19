"""
test_conexion_qbo.py
--------------------
Script de prueba para validar la conexión a QBO via API.
SOLO LECTURA - no modifica nada en QBO.

Hace 3 cosas:
  1. Refresca el access_token usando el refresh_token.
  2. Consulta info de la empresa (CompanyInfo).
  3. Lista las primeras 5 cuentas del Chart of Accounts.

Uso:
  1. Editar las credenciales abajo en el bloque CONFIGURACION.
  2. python test_conexion_qbo.py
"""

import base64
import json
import sys
from urllib import request, parse, error


# ============================================================
# CONFIGURACION - PEGAR TUS CREDENCIALES AQUI
# ============================================================

CLIENT_ID     = "AB70IcIEAt3K4E7zojhuxF8nhlSOiVttbSVhVt8ys4R3mXkR78"
CLIENT_SECRET = "kbfk2tSEbZWAheSB9nBu0OYNiTnR2uxKIfJLpnnf"
REFRESH_TOKEN = "RT1-112-H0-1787244488racwyysk1br2ovaffu0o"
REALM_ID      = "9341456694995899"

# Ambiente: "production" o "sandbox"
ENVIRONMENT   = "production"


# ============================================================
# URLs de Intuit (no tocar)
# ============================================================

TOKEN_URL = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer"

API_BASE = {
    "production": "https://quickbooks.api.intuit.com",
    "sandbox":    "https://sandbox-quickbooks.api.intuit.com",
}


# ============================================================
# FUNCIONES
# ============================================================

def refrescar_access_token():
    """Usa el refresh_token para obtener un access_token nuevo (vale 1h).
    Devuelve dict con 'access_token' y 'refresh_token' (este ultimo puede
    haber cambiado - hay que guardarlo si cambia).
    """
    print("[1/3] Refrescando access token...")

    auth = base64.b64encode(f"{CLIENT_ID}:{CLIENT_SECRET}".encode()).decode()
    headers = {
        "Authorization": f"Basic {auth}",
        "Content-Type":  "application/x-www-form-urlencoded",
        "Accept":        "application/json",
    }
    data = parse.urlencode({
        "grant_type":    "refresh_token",
        "refresh_token": REFRESH_TOKEN,
    }).encode()

    req = request.Request(TOKEN_URL, data=data, headers=headers, method="POST")

    try:
        with request.urlopen(req) as r:
            resp = json.loads(r.read().decode())
    except error.HTTPError as e:
        print(f"   ERROR HTTP {e.code}: {e.read().decode()}")
        sys.exit(1)
    except error.URLError as e:
        print(f"   ERROR de red: {e.reason}")
        sys.exit(1)

    print(f"   OK - access_token vigente por {resp.get('expires_in', '?')} segundos")

    # Si Intuit nos devolvio un refresh_token distinto, avisarlo
    if resp.get("refresh_token") and resp["refresh_token"] != REFRESH_TOKEN:
        print()
        print("   ATENCION: Intuit rotó tu refresh_token. Anotalo y reemplazalo")
        print("   en este script para la próxima corrida:")
        print(f"   Nuevo refresh_token: {resp['refresh_token']}")
        print()

    return resp


def consultar_qbo(access_token, query):
    """Ejecuta una query SQL-like contra QBO y devuelve el JSON parseado."""
    base = API_BASE[ENVIRONMENT]
    url = f"{base}/v3/company/{REALM_ID}/query?query={parse.quote(query)}&minorversion=70"

    headers = {
        "Authorization": f"Bearer {access_token}",
        "Accept":        "application/json",
    }

    req = request.Request(url, headers=headers, method="GET")
    try:
        with request.urlopen(req) as r:
            return json.loads(r.read().decode())
    except error.HTTPError as e:
        print(f"   ERROR HTTP {e.code}: {e.read().decode()}")
        return None


def main():
    # Verificar que las credenciales fueron editadas
    if "PEGAR_TU_" in CLIENT_ID or "PEGAR_TU_" in REFRESH_TOKEN:
        print("ERROR: Editá las credenciales en el bloque CONFIGURACION del script.")
        sys.exit(1)

    print()
    print("=" * 70)
    print("  PRUEBA DE CONEXION A QBO  -  Solo lectura")
    print("=" * 70)
    print(f"  Ambiente: {ENVIRONMENT}")
    print(f"  Realm ID: {REALM_ID}")
    print()

    # 1. Refrescar token
    tokens = refrescar_access_token()
    access_token = tokens["access_token"]

    # 2. Info de empresa
    print("\n[2/3] Consultando info de la empresa...")
    resp = consultar_qbo(access_token, "SELECT * FROM CompanyInfo")
    if resp and "QueryResponse" in resp and "CompanyInfo" in resp["QueryResponse"]:
        info = resp["QueryResponse"]["CompanyInfo"][0]
        print(f"   Nombre legal:  {info.get('LegalName', '(no especificado)')}")
        print(f"   Nombre de la empresa: {info.get('CompanyName', '(no especificado)')}")
        print(f"   País:          {info.get('Country', '?')}")
        print(f"   Moneda:        {info.get('Currency', '?')}")
    else:
        print("   ERROR consultando CompanyInfo")
        sys.exit(1)

    # 3. Listar primeras 5 cuentas
    print("\n[3/3] Listando las primeras 5 cuentas del Chart of Accounts...")
    resp = consultar_qbo(access_token, "SELECT * FROM Account MAXRESULTS 5")
    if resp and "QueryResponse" in resp and "Account" in resp["QueryResponse"]:
        cuentas = resp["QueryResponse"]["Account"]
        print(f"   Encontradas {len(cuentas)} cuentas (de {resp['QueryResponse'].get('maxResults', '?')} mostradas):")
        print()
        print(f"   {'Id':>5}  {'Number':<15}  {'Name':<40}  {'Type'}")
        print(f"   {'-'*5}  {'-'*15}  {'-'*40}  {'-'*20}")
        for c in cuentas:
            cid    = c.get("Id", "")
            num    = c.get("AcctNum", "") or ""
            nombre = c.get("FullyQualifiedName", c.get("Name", ""))
            tipo   = c.get("AccountType", "")
            print(f"   {cid:>5}  {num:<15}  {nombre[:40]:<40}  {tipo}")
    else:
        print("   ERROR consultando cuentas")
        sys.exit(1)

    # Conteo total
    print()
    print("\n   Contando total de cuentas...")
    resp = consultar_qbo(access_token, "SELECT COUNT(*) FROM Account")
    if resp and "QueryResponse" in resp:
        total = resp["QueryResponse"].get("totalCount", "?")
        print(f"   Total de cuentas en la empresa: {total}")

    print()
    print("=" * 70)
    print("  CONEXION OK - Todo funciona correctamente")
    print("=" * 70)
    print()


if __name__ == "__main__":
    main()