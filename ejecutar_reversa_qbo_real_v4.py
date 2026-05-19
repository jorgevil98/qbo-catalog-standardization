# -*- coding: utf-8 -*-
r"""
ejecutar_reversa_qbo_real_v3.py
------------------------------------------------------------
EJECUTA CAMBIOS REALES EN QBO. No tiene modo dry-run.

Hace exactamente dos cosas, en este orden:
  1. Inactiva las cuentas creadas por error desde la hoja INACTIVAR_CREADAS.
  2. Restaura las cuentas modificadas/A# desde la hoja RENOMBRAR_A_TEMP:
       - restaura Name
       - restaura AcctNum
       - restaura ParentRef/SubAccount si viene en la plantilla
       - deja Active=True

Solo procesa filas con Ejecutar = Si / Sí / S / X / TRUE / 1.

Uso:
  python ejecutar_reversa_qbo_real_v3.py

Uso con rutas:
  python ejecutar_reversa_qbo_real_v3.py --credenciales "C:\ruta\credenciales.json" --plantilla "C:\ruta\Plantilla_reversa.xlsx"
"""

from __future__ import annotations

import argparse
import base64
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib import error, parse, request

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: falta openpyxl. Instale con: pip install openpyxl")
    sys.exit(1)

TOKEN_URL = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer"
API_BASE = {
    "production": "https://quickbooks.api.intuit.com",
    "sandbox": "https://sandbox-quickbooks.api.intuit.com",
}


def trim(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def norm_key(value: Any) -> str:
    return re.sub(r"\s+", " ", trim(value)).casefold()


def es_si(value: Any) -> bool:
    return norm_key(value) in {"si", "sí", "s", "yes", "y", "true", "1", "x"}


def stamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def seleccionar_archivo(titulo: str, filetypes: List[Tuple[str, str]]) -> str:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        path = filedialog.askopenfilename(title=titulo, filetypes=filetypes)
        root.destroy()
        return path or ""
    except Exception:
        return ""


def first_value(row: Dict[str, Any], names: List[str]) -> str:
    # Match exact header first.
    for n in names:
        if n in row and trim(row.get(n)):
            return trim(row.get(n))
    # Match case/space-insensitive header.
    lookup = {norm_key(k): k for k in row.keys()}
    for n in names:
        k = lookup.get(norm_key(n))
        if k and trim(row.get(k)):
            return trim(row.get(k))
    return ""


class QBOError(Exception):
    def __init__(self, status: int, body: str, intuit_tid: str = ""):
        self.status = status
        self.body = body
        self.intuit_tid = intuit_tid
        super().__init__(f"HTTP {status} tid={intuit_tid}: {body}")


class QBOClient:
    def __init__(self, creds: Dict[str, Any], creds_path: Path):
        self.creds = creds
        self.creds_path = creds_path
        self.access_token: Optional[str] = None
        self.base_url = API_BASE[creds["environment"]]
        self.realm_id = creds["realm_id"]

    def refresh_access_token(self) -> None:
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
            with request.urlopen(req, timeout=60) as r:
                resp = json.loads(r.read().decode("utf-8"))
        except error.HTTPError as e:
            body = e.read().decode("utf-8", errors="replace")
            raise QBOError(e.code, body, e.headers.get("intuit_tid", ""))
        self.access_token = resp["access_token"]
        new_refresh = resp.get("refresh_token")
        if new_refresh and new_refresh != self.creds.get("refresh_token"):
            self.creds["refresh_token"] = new_refresh
            self.creds_path.write_text(json.dumps(self.creds, indent=2), encoding="utf-8")

    def headers(self) -> Dict[str, str]:
        if not self.access_token:
            self.refresh_access_token()
        return {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json",
        }

    def _request(self, method: str, url: str, body: Optional[Dict[str, Any]] = None, retries: int = 3) -> Tuple[Dict[str, Any], str]:
        for intento in range(1, retries + 1):
            try:
                data = json.dumps(body).encode("utf-8") if body is not None else None
                req = request.Request(url, data=data, headers=self.headers(), method=method)
                with request.urlopen(req, timeout=60) as r:
                    tid = r.headers.get("intuit_tid", "")
                    txt = r.read().decode("utf-8")
                    return (json.loads(txt) if txt else {}), tid
            except error.HTTPError as e:
                body_err = e.read().decode("utf-8", errors="replace")
                tid = e.headers.get("intuit_tid", "")
                if e.code == 401 and intento < retries:
                    self.refresh_access_token()
                    continue
                if (e.code == 429 or e.code >= 500) and intento < retries:
                    time.sleep(2 ** intento)
                    continue
                raise QBOError(e.code, body_err, tid)
        return {}, ""

    def query(self, sql: str) -> Dict[str, Any]:
        url = f"{self.base_url}/v3/company/{self.realm_id}/query?query={parse.quote(sql)}&minorversion=70"
        resp, _ = self._request("GET", url)
        return resp.get("QueryResponse", {})

    def listar_cuentas(self) -> List[Dict[str, Any]]:
        cuentas: List[Dict[str, Any]] = []
        start = 1
        page_size = 1000
        usar_active = True
        while True:
            sql = (
                f"SELECT * FROM Account WHERE Active IN (true, false) STARTPOSITION {start} MAXRESULTS {page_size}"
                if usar_active else
                f"SELECT * FROM Account STARTPOSITION {start} MAXRESULTS {page_size}"
            )
            try:
                qr = self.query(sql)
            except QBOError:
                if usar_active:
                    usar_active = False
                    start = 1
                    cuentas = []
                    continue
                raise
            batch = qr.get("Account", []) or []
            cuentas.extend(batch)
            if len(batch) < page_size:
                break
            start += page_size
        return cuentas

    def actualizar_cuenta(self, payload: Dict[str, Any]) -> Tuple[Dict[str, Any], str]:
        url = f"{self.base_url}/v3/company/{self.realm_id}/account?minorversion=70"
        resp, tid = self._request("POST", url, body=payload)
        return resp.get("Account", {}), tid


def cargar_credenciales(path_str: str) -> Tuple[Dict[str, Any], Path]:
    path = Path(path_str).resolve()
    if not path.exists():
        raise FileNotFoundError(f"No existe archivo de credenciales: {path}")
    creds = json.loads(path.read_text(encoding="utf-8"))
    requeridos = ["client_id", "client_secret", "refresh_token", "realm_id", "environment"]
    faltantes = [k for k in requeridos if not trim(creds.get(k))]
    if faltantes:
        raise ValueError(f"Credenciales incompletas. Faltan: {', '.join(faltantes)}")
    if creds["environment"] not in API_BASE:
        raise ValueError("environment debe ser 'production' o 'sandbox'")
    return creds, path


def leer_hoja(path: Path, nombres_posibles: List[str]) -> Tuple[str, List[Dict[str, Any]]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    sheet_name = ""
    for s in nombres_posibles:
        if s in wb.sheetnames:
            sheet_name = s
            break
    if not sheet_name:
        wb.close()
        return "", []
    ws = wb[sheet_name]
    rows = ws.iter_rows(values_only=True)
    try:
        headers = [trim(v) for v in next(rows)]
    except StopIteration:
        wb.close()
        return sheet_name, []
    out: List[Dict[str, Any]] = []
    for row in rows:
        d = {headers[i]: row[i] if i < len(row) else None for i in range(len(headers)) if headers[i]}
        if any(trim(v) for v in d.values()):
            out.append(d)
    wb.close()
    return sheet_name, out


def indices_cuentas(cuentas: List[Dict[str, Any]]) -> Dict[str, Dict[str, Dict[str, Any]]]:
    by_id: Dict[str, Dict[str, Any]] = {}
    by_fqn_key: Dict[str, Dict[str, Any]] = {}
    by_num: Dict[str, Dict[str, Any]] = {}
    for c in cuentas:
        cid = trim(c.get("Id"))
        fqn = trim(c.get("FullyQualifiedName") or c.get("Name"))
        num = trim(c.get("AcctNum"))
        if cid:
            by_id[cid] = c
        if fqn:
            by_fqn_key[norm_key(fqn)] = c
        if num:
            by_num[num] = c
    return {"by_id": by_id, "by_fqn_key": by_fqn_key, "by_num": by_num}


def buscar_parent_id(row: Dict[str, Any], idx: Dict[str, Dict[str, Dict[str, Any]]]) -> str:
    parent_id = first_value(row, ["Parent_objetivo_QbId", "Parent objetivo QbId", "Parent_QbId"])
    if parent_id:
        return parent_id
    parent_fqn = first_value(row, ["Parent_objetivo_FQN", "Parent objetivo", "Parent objetivo FQN", "Parent_objetivo"])
    if parent_fqn:
        parent = idx["by_fqn_key"].get(norm_key(parent_fqn))
        if parent:
            return trim(parent.get("Id"))
    return ""


def payload_inactivar(account: Dict[str, Any]) -> Dict[str, Any]:
    """Payload para inactivar una cuenta.

    QBO Account exige Name aun en sparse update cuando se modifica Active.
    La v3 enviaba solo Id/SyncToken/Active y QBO devolvia:
    code 2020: Name requerido.
    """
    name_actual = trim(account.get("Name"))
    if not name_actual:
        fqn = trim(account.get("FullyQualifiedName"))
        name_actual = fqn.rsplit(":", 1)[-1] if fqn else "Cuenta"
    payload = {
        "Id": trim(account.get("Id")),
        "SyncToken": trim(account.get("SyncToken")),
        "sparse": True,
        "Name": name_actual,
        "Active": False,
    }
    return payload


def payload_restaurar(account: Dict[str, Any], row: Dict[str, Any], parent_id: str) -> Dict[str, Any]:
    name_obj = first_value(row, ["Name_objetivo_corto", "Nombre objetivo", "Nuevo Name objetivo", "Name objetivo"])
    acct_obj = first_value(row, ["AcctNum_objetivo_manual", "Numero objetivo", "Número objetivo", "Nuevo Account Number objetivo", "Account Number objetivo"])
    parent_fqn = first_value(row, ["Parent_objetivo_FQN", "Parent objetivo", "Parent objetivo FQN", "Parent_objetivo"])
    payload: Dict[str, Any] = {
        "Id": trim(account.get("Id")),
        "SyncToken": trim(account.get("SyncToken")),
        "sparse": True,
        "Active": True,
    }
    if name_obj:
        payload["Name"] = name_obj
    if acct_obj:
        payload["AcctNum"] = acct_obj
    if parent_id:
        payload["ParentRef"] = {"value": parent_id}
        payload["SubAccount"] = True
    elif not parent_fqn:
        payload["SubAccount"] = False
    return payload


def registrar(log: List[Dict[str, Any]], accion: str, row: Dict[str, Any], estado: str, mensaje: str, payload: Optional[Dict[str, Any]] = None, tid: str = "") -> None:
    log.append({
        "Accion": accion,
        "Estado": estado,
        "Mensaje": mensaje,
        "QbId": first_value(row, ["QbId", "QbId actual"]),
        "AcctNum_actual_QBO": first_value(row, ["AcctNum_actual_QBO", "Account Number / Temporal", "Temporal"]),
        "Name_actual_QBO": first_value(row, ["Name_actual_QBO", "Full name / Cuenta", "Cuenta / Full name"]),
        "AcctNum_objetivo": first_value(row, ["AcctNum_objetivo_manual", "Numero objetivo", "Número objetivo", "Nuevo Account Number objetivo"]),
        "Name_objetivo": first_value(row, ["Name_objetivo_corto", "Nombre objetivo", "Nuevo Name objetivo"]),
        "Parent_objetivo": first_value(row, ["Parent_objetivo_FQN", "Parent objetivo", "Parent objetivo FQN"]),
        "intuit_tid": tid,
        "Payload": json.dumps(payload or {}, ensure_ascii=False),
    })


def debe_ejecutar(row: Dict[str, Any]) -> bool:
    # Si existe columna Ejecutar, solo procesa Si.
    for k in row.keys():
        if norm_key(k) == "ejecutar":
            return es_si(row.get(k))
    # Si no existe columna Ejecutar, no ejecutar implícitamente.
    return False


def ejecutar_inactivar_creadas(qbo: QBOClient, filas: List[Dict[str, Any]], idx: Dict[str, Dict[str, Dict[str, Any]]], log: List[Dict[str, Any]]) -> None:
    total = sum(1 for r in filas if debe_ejecutar(r))
    procesadas = 0
    print(f"Inactivando cuentas creadas: {total} filas con Ejecutar=Si")
    for row in filas:
        if not debe_ejecutar(row):
            continue
        procesadas += 1
        if procesadas == 1 or procesadas % 25 == 0 or procesadas == total:
            print(f"  INACTIVAR_CREADA {procesadas}/{total}")
        qbid = first_value(row, ["QbId", "QbId actual"])
        if not qbid:
            registrar(log, "INACTIVAR_CREADA", row, "ERROR", "Fila sin QbId")
            continue
        account = idx["by_id"].get(qbid)
        if not account:
            registrar(log, "INACTIVAR_CREADA", row, "ERROR", "QbId no existe en QBO actual")
            continue
        if account.get("Active") is False:
            registrar(log, "INACTIVAR_CREADA", row, "SKIP", "La cuenta ya está inactiva")
            continue
        payload = payload_inactivar(account)
        try:
            resp, tid = qbo.actualizar_cuenta(payload)
            if resp:
                idx["by_id"][qbid] = resp
            registrar(log, "INACTIVAR_CREADA", row, "OK", "Cuenta creada por error inactivada", payload, tid)
        except QBOError as e:
            registrar(log, "INACTIVAR_CREADA", row, "ERROR", e.body[:1000], payload, e.intuit_tid)


def ejecutar_restaurar_cambiadas(qbo: QBOClient, filas: List[Dict[str, Any]], idx: Dict[str, Dict[str, Dict[str, Any]]], log: List[Dict[str, Any]]) -> None:
    total = sum(1 for r in filas if debe_ejecutar(r))
    procesadas = 0
    print(f"Restaurando cuentas cambiadas: {total} filas con Ejecutar=Si")
    for row in filas:
        if not debe_ejecutar(row):
            continue
        procesadas += 1
        if procesadas == 1 or procesadas % 5 == 0 or procesadas == total:
            print(f"  RESTAURAR_CAMBIADA {procesadas}/{total}")
        qbid = first_value(row, ["QbId", "QbId actual"])
        if not qbid:
            registrar(log, "RESTAURAR_CAMBIADA", row, "ERROR", "Fila sin QbId")
            continue
        account = idx["by_id"].get(qbid)
        if not account:
            registrar(log, "RESTAURAR_CAMBIADA", row, "ERROR", "QbId no existe en QBO actual")
            continue
        name_obj = first_value(row, ["Name_objetivo_corto", "Nombre objetivo", "Nuevo Name objetivo"])
        acct_obj = first_value(row, ["AcctNum_objetivo_manual", "Numero objetivo", "Número objetivo", "Nuevo Account Number objetivo"])
        parent_fqn = first_value(row, ["Parent_objetivo_FQN", "Parent objetivo", "Parent objetivo FQN"])
        if not name_obj and not acct_obj and not parent_fqn:
            registrar(log, "RESTAURAR_CAMBIADA", row, "ERROR", "No hay nombre, número ni parent objetivo para restaurar")
            continue
        parent_id = buscar_parent_id(row, idx)
        if parent_fqn and not parent_id:
            registrar(log, "RESTAURAR_CAMBIADA", row, "ERROR", f"No se encontró el parent objetivo en QBO: {parent_fqn}")
            continue
        payload = payload_restaurar(account, row, parent_id)
        try:
            resp, tid = qbo.actualizar_cuenta(payload)
            if resp:
                idx["by_id"][qbid] = resp
            registrar(log, "RESTAURAR_CAMBIADA", row, "OK", "Cuenta restaurada y dejada activa", payload, tid)
        except QBOError as e:
            registrar(log, "RESTAURAR_CAMBIADA", row, "ERROR", e.body[:1000], payload, e.intuit_tid)


def style_sheet(ws, table_name: str) -> None:
    max_row = ws.max_row
    max_col = ws.max_column
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    border = Border(bottom=Side(style="thin", color="D9EAF7"))
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2, max_row=max_row, max_col=max_col):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    if max_row >= 2 and max_col >= 1:
        ref = f"A1:{get_column_letter(max_col)}{max_row}"
        try:
            tab = Table(displayName=table_name, ref=ref)
            tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
            ws.add_table(tab)
        except Exception:
            pass
    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        max_len = 8
        for cell in ws[letter]:
            max_len = max(max_len, min(len(trim(cell.value)), 100))
        ws.column_dimensions[letter].width = min(max_len + 2, 70)


def escribir_log(path: Path, rows: List[Dict[str, Any]], plantilla: Path, realm_id: str, env: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws.append(["Resultado reversa QBO REAL"])
    ws.append(["Plantilla", str(plantilla)])
    ws.append(["Realm ID", realm_id])
    ws.append(["Environment", env])
    ws.append(["Generado", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws.append([])
    ws.append(["Estado", "Cantidad"])
    conteo: Dict[str, int] = {}
    for r in rows:
        conteo[trim(r.get("Estado"))] = conteo.get(trim(r.get("Estado")), 0) + 1
    for k, v in sorted(conteo.items()):
        ws.append([k, v])
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 100

    ws2 = wb.create_sheet("Log")
    if rows:
        headers = list(rows[0].keys())
        ws2.append(headers)
        for r in rows:
            ws2.append([r.get(h, "") for h in headers])
        style_sheet(ws2, "tbl_log_reversa_real")
    else:
        ws2.append(["No hubo filas con Ejecutar = Si"])
    wb.save(path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Reversa temporal REAL QBO: inactiva creadas y restaura cambiadas activas.")
    parser.add_argument("--credenciales", help="Ruta al JSON de credenciales QBO")
    parser.add_argument("--plantilla", help="Ruta a la plantilla de reversa")
    args = parser.parse_args()

    cred_path = args.credenciales or seleccionar_archivo("Seleccione credenciales QBO", [("JSON", "*.json")])
    if not cred_path:
        print("No se seleccionaron credenciales.")
        return 1
    plantilla_path_str = args.plantilla or seleccionar_archivo("Seleccione plantilla de reversa", [("Excel", "*.xlsx")])
    if not plantilla_path_str:
        print("No se seleccionó plantilla.")
        return 1
    plantilla_path = Path(plantilla_path_str).resolve()
    if not plantilla_path.exists():
        print(f"No existe plantilla: {plantilla_path}")
        return 1

    creds, creds_path = cargar_credenciales(cred_path)
    qbo = QBOClient(creds, creds_path)

    print("MODO REAL: este script modifica QBO.")
    print("Listando catálogo actual QBO para usar SyncToken vigente...")
    cuentas = qbo.listar_cuentas()
    print(f"Cuentas leídas: {len(cuentas)}")
    idx = indices_cuentas(cuentas)

    sheet_creadas, creadas = leer_hoja(plantilla_path, ["INACTIVAR_CREADAS", "Creadas_inactivar"])
    sheet_cambiadas, cambiadas = leer_hoja(plantilla_path, ["RENOMBRAR_A_TEMP", "Temporales_A_C", "Acciones_Reversa"])

    print(f"Hoja creadas: {sheet_creadas or 'NO ENCONTRADA'} | filas: {len(creadas)}")
    print(f"Hoja cambiadas: {sheet_cambiadas or 'NO ENCONTRADA'} | filas: {len(cambiadas)}")

    log: List[Dict[str, Any]] = []
    ejecutar_inactivar_creadas(qbo, creadas, idx, log)
    ejecutar_restaurar_cambiadas(qbo, cambiadas, idx, log)

    out_path = plantilla_path.parent / f"Resultado_reversa_QBO_REAL_{stamp()}.xlsx"
    escribir_log(out_path, log, plantilla_path, creds["realm_id"], creds["environment"])

    print("\nResultado guardado en:")
    print(out_path)
    print("\nResumen:")
    conteo: Dict[str, int] = {}
    for r in log:
        conteo[trim(r.get("Estado"))] = conteo.get(trim(r.get("Estado")), 0) + 1
    for k, v in sorted(conteo.items()):
        print(f"  {k}: {v}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
