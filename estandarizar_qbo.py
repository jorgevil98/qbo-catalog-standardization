"""
estandarizar_qbo.py
-------------------
Genera plantillas SaasAnt para QBO a partir de:
  1. Plantilla de homologacion V1.2 (con tabla_org y tabla_std llenas).
  2. Export de SaasAnt (Account-*.xlsx) con las cuentas actuales del cliente.

Outputs (en la misma carpeta del export QBO):
  01_Inactivaciones.xlsx
  02_Nivel_1_Update.xlsx     (cuentas existentes a modificar - nivel 1)
  02_Nivel_1_Add.xlsx        (cuentas nuevas a crear - nivel 1)
  03_Nivel_2_Update.xlsx
  03_Nivel_2_Add.xlsx
  ... hasta el nivel maximo detectado

Uso:
  python estandarizar_qbo.py
  (abre selectores de archivo)

  o pasando los archivos como argumentos:
  python estandarizar_qbo.py plantilla.xlsm export_qbo.xlsx
"""

import sys
import os
from pathlib import Path
from openpyxl import load_workbook, Workbook


# ============================================================
# CONFIGURACION
# ============================================================

# Diccionario de mapeo Tipo/Subtipo (espanol) -> Account Type/Subtype (SaasAnt)
# Sacado de tbl_MapeoTiposCuenta de la macro vieja.
# La clave es (tipo, subtipo) ambos en lower-case.
MAPEO_TIPOS = {
    ('efectivo y equivalentes de efectivo', 'efectivo disponible'): ('Bank', 'CashOnHand'),
    ('efectivo y equivalentes de efectivo', 'efectivo y equivalentes de efectivo'): ('Bank', 'CashAndCashEquivalents'),
    ('cuentas por cobrar (c/c)', 'cuentas por cobrar (c/c)'): ('Accounts Receivable', 'AccountsReceivable'),
    ('activos corrientes', 'gastos pagados por anticipado'): ('Other Current Asset', 'PrepaidExpenses'),
    ('activos corrientes', 'otros activos corrientes'): ('Other Current Asset', 'OtherCurrentAssets'),
    ('activos corrientes', 'activos disponibles para venta'): ('Other Current Asset', 'AssetsAvailableForSale'),
    ('activos corrientes', 'inventario'): ('Other Current Asset', 'Inventory'),
    ('anticipos y creditos a impuestos', 'otros activos corrientes'): ('Other Current Asset', 'OtherCurrentAssets'),
    ('activos fijos', 'otros activos fijos'): ('Fixed Asset', 'OtherFixedAssets'),
    ('activos no corrientes', 'licencias'): ('Fixed Asset', 'Licenses'),
    ('activos no corrientes', 'otros activos no corrientes'): ('Fixed Asset', 'OtherFixedAssets'),
    ('cuentas por pagar (c/p)', 'cuentas por pagar (c/p)'): ('Accounts Payable', 'AccountsPayable'),
    ('pasivos corrientes', 'otros pasivos corrientes'): ('Other Current Liability', 'OtherCurrentLiabilities'),
    ('pasivos corrientes', 'otros pasivos no corrientes'): ('Long Term Liability', 'OtherLongTermLiabilities'),
    ('pasivos no corrientes', 'otros pasivos no corrientes'): ('Long Term Liability', 'OtherLongTermLiabilities'),
    ('fondos propios del propietario', 'capital social'): ('Equity', 'ShareCapital'),
    ('fondos propios del propietario', 'contribuciones de socio'): ('Equity', 'ShareCapital'),
    ('fondos propios del propietario', 'ganancia acumulada'): ('Equity', 'RetainedEarnings'),
    ('fondos propios del propietario', 'dividendo desembolsado'): ('Equity', 'DividendDisbursed'),
    ('ingresos', 'ingresos de ventas de productos'): ('Income', 'SalesOfProductIncome'),
    ('costo de las ventas', 'otros costos de las ventas - cds'): ('Cost of Goods Sold', 'OtherCostsOfServiceCos'),
    ('gastos', 'gastos administrativos generales y de oficina'): ('Expense', 'AdministrativeExpenses'),
    ('otros ingresos', 'otros ingresos varios'): ('Other Income', 'Other Miscellaneous Income'),
    ('otros gastos', 'otros gastos'): ('Other Expense', 'Other external services'),
    # Variantes con typo "propertario"
    ('fondos propios del propertario', 'capital social'): ('Equity', 'ShareCapital'),
    ('fondos propios del propertario', 'contribuciones de socio'): ('Equity', 'ShareCapital'),
    ('fondos propios del propertario', 'ganancia acumulada'): ('Equity', 'RetainedEarnings'),
    ('fondos propios del propertario', 'dividendo desembolsado'): ('Equity', 'DividendDisbursed'),
    # Otros
    ('pasivo a largo plazo', 'deuda a largo plazo'): ('Long Term Liability', 'OtherLongTermLiabilities'),
    ('tipo de cuenta de otros pasivos no corrientes', 'otros pasivos corrientes'): ('Long Term Liability', 'OtherLongTermLiabilities'),
    ('banco', 'efectivo y equivalentes de efectivo'): ('Bank', 'CashAndCashEquivalents'),
    ('ingreso', 'ingreso por tasas/servicios'): ('Income', 'SalesOfProductIncome'),
    ('gastos', 'gastos de nominas'): ('Expense', 'AdministrativeExpenses'),
    ('otros gastos', 'perdida o ganancia de cambio'): ('Other Expense', 'Exchange Gain or Loss'),
    ('otros gastos', 'otros gastos varios'): ('Other Expense', 'Other external services'),
    ('tipo de cuenta de otros pasivos no corrientes', 'impuestos sobre servicios y ventas por pagar'): ('Other Current Liability', 'Sales and Service tax payable'),
    ('efectivo y equivalentes de efectivo', 'mercado monetario'): ('Bank', 'Money Market'),
}

# Mapeo de moneda
MAPEO_MONEDA = {
    'CRC': 'Costa Rica Colon',
    'USD': 'United States Dollar',
}

# Headers de los archivos de salida
HEADERS_UPDATE = [
    'S.No', 'QbId', 'Name', 'Account Type', 'Account Subtype',
    'Account Number', 'Parent Account', 'Description',
    'Opening Balance', 'Opening Balance Date', 'Currency Code',
    'Comentarios'
]

HEADERS_ADD = [
    'Name', 'Account Type', 'Account Subtype', 'Account Number',
    'Parent Account', 'Currency Code'
]


# ============================================================
# UTILIDADES
# ============================================================

def normalizar(s):
    """Normaliza un string para comparacion: lower + trim + sin tildes basicas."""
    if s is None:
        return ''
    s = str(s).strip().lower()
    # Reemplazos de tildes mas comunes para que el matching sea tolerante
    repl = {
        'á': 'a', 'é': 'e', 'í': 'i', 'ó': 'o', 'ú': 'u',
        'ñ': 'n', 'ü': 'u',
    }
    for k, v in repl.items():
        s = s.replace(k, v)
    return s


def trim(v):
    """Convierte a string limpio. None -> ''."""
    if v is None:
        return ''
    return str(v).strip()


def traducir_tipos(tipo, subtipo):
    """Traduce (tipo, subtipo) en espanol al formato SaasAnt.
    Si no se encuentra en el diccionario, devuelve los originales."""
    clave = (normalizar(tipo), normalizar(subtipo))
    if clave in MAPEO_TIPOS:
        return MAPEO_TIPOS[clave]
    return (trim(tipo), trim(subtipo))


def traducir_moneda(codigo):
    """Traduce CRC/USD al formato SaasAnt."""
    c = trim(codigo).upper()
    return MAPEO_MONEDA.get(c, trim(codigo))


def calcular_nivel(nombre_nuevo):
    """Cuenta los ':' en Nombre_Nuevo y devuelve el nivel (1 = madre, 2 = hija, etc.)."""
    if not nombre_nuevo:
        return 1
    return nombre_nuevo.count(':') + 1


def obtener_parent_corto(nombre_nuevo):
    """Para A:B:C:D devuelve C (padre directo, nombre corto).
    Para A:B devuelve A.
    Para A devuelve '' (no tiene padre).
    """
    if not nombre_nuevo or ':' not in nombre_nuevo:
        return ''
    partes = nombre_nuevo.rsplit(':', 1)  # divide por el ULTIMO :
    # partes[0] es todo antes del ultimo :, ej "A:B:C"
    # El padre directo es lo que esta despues del penultimo :
    if ':' in partes[0]:
        return partes[0].rsplit(':', 1)[1]
    return partes[0]


def obtener_nombre_corto(nombre_nuevo):
    """Para A:B:C devuelve C (lo que esta despues del ultimo :).
    Para A devuelve A."""
    if not nombre_nuevo:
        return ''
    if ':' not in nombre_nuevo:
        return trim(nombre_nuevo)
    return nombre_nuevo.rsplit(':', 1)[1]


# ============================================================
# LECTURA DE INPUTS
# ============================================================

def leer_tabla_org(path_plantilla):
    """Lee tabla_org de la plantilla V1.2 y devuelve lista de dicts."""
    wb = load_workbook(path_plantilla, data_only=True, read_only=True)
    if 'tabla_org' not in wb.sheetnames:
        raise ValueError("La plantilla no tiene la hoja 'tabla_org'.")

    ws = wb['tabla_org']

    # Buscar fila de encabezados (puede estar en fila 1 o 2)
    headers = None
    fila_inicio = None
    for r in range(1, 5):
        row = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        # El header tiene la palabra "Cuenta_Actual"
        if any(trim(v).lower() == 'cuenta_actual' for v in row):
            headers = [trim(v) for v in row]
            fila_inicio = r + 1
            break

    if headers is None:
        raise ValueError("No se encontro fila de encabezados en tabla_org.")

    # Mapeo header -> indice de columna (0-based)
    col_idx = {h: i for i, h in enumerate(headers) if h}

    requeridos = ['Cuenta_Actual', 'Nombre_Actual', 'Cuenta_Nueva', 'Nombre_Nuevo',
                  'Inactivar', 'Cambiar_Nombre']
    faltan = [r for r in requeridos if r not in col_idx]
    if faltan:
        raise ValueError(f"Faltan columnas en tabla_org: {faltan}")

    filas = []
    for r in range(fila_inicio, ws.max_row + 1):
        row = [ws.cell(row=r, column=c + 1).value for c in range(len(headers))]
        # Saltar filas totalmente vacias
        if not any(v is not None for v in row):
            continue
        d = {h: row[col_idx[h]] if h in col_idx and col_idx[h] < len(row) else None
             for h in col_idx}
        filas.append(d)

    wb.close()
    return filas


def leer_tabla_std(path_plantilla):
    """Lee tabla_std de la plantilla V1.2 y devuelve lista de dicts."""
    wb = load_workbook(path_plantilla, data_only=True, read_only=True)
    if 'tabla_std' not in wb.sheetnames:
        raise ValueError("La plantilla no tiene la hoja 'tabla_std'.")

    ws = wb['tabla_std']

    headers = None
    fila_inicio = None
    for r in range(1, 5):
        row = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        if any(trim(v).lower() == 'cuenta_nueva' for v in row):
            headers = [trim(v) for v in row]
            fila_inicio = r + 1
            break

    if headers is None:
        raise ValueError("No se encontro fila de encabezados en tabla_std.")

    col_idx = {h: i for i, h in enumerate(headers) if h}

    requeridos = ['Cuenta_Nueva', 'Nombre_Nuevo', 'Tipo', 'Moneda']
    faltan = [r for r in requeridos if r not in col_idx]
    if faltan:
        raise ValueError(f"Faltan columnas en tabla_std: {faltan}")

    filas = []
    cuentas_vistas = set()
    for r in range(fila_inicio, ws.max_row + 1):
        row = [ws.cell(row=r, column=c + 1).value for c in range(len(headers))]
        if not any(v is not None for v in row):
            continue
        d = {h: row[col_idx[h]] if h in col_idx and col_idx[h] < len(row) else None
             for h in col_idx}
        # Solo filas que tengan Cuenta_Nueva
        cn = trim(d.get('Cuenta_Nueva'))
        if not cn:
            continue
        if cn in cuentas_vistas:
            continue  # deduplicar por Cuenta_Nueva
        cuentas_vistas.add(cn)
        filas.append(d)

    wb.close()
    return filas


def leer_export_saasant(path_export):
    """Lee el export de SaasAnt y devuelve dict indexado por (cuenta_actual, nombre_actual)
    y por nombre solo, para poder hacer match con tabla_org.
    """
    wb = load_workbook(path_export, data_only=True, read_only=True)
    # SaasAnt usa la primera hoja, generalmente "MySheet1"
    ws = wb[wb.sheetnames[0]]

    headers = [trim(c.value) for c in ws[1]]

    col_idx = {h: i for i, h in enumerate(headers) if h}

    requeridos = ['S.No', 'QbId', 'Name', 'Account Type', 'Account Subtype',
                  'Account Number', 'Parent Account', 'Currency Code']
    faltan = [r for r in requeridos if r not in col_idx]
    if faltan:
        raise ValueError(f"Faltan columnas en export SaasAnt: {faltan}")

    filas = []
    for r in range(2, ws.max_row + 1):
        row = [ws.cell(row=r, column=c + 1).value for c in range(len(headers))]
        if not any(v is not None for v in row):
            continue
        d = {h: row[col_idx[h]] if h in col_idx and col_idx[h] < len(row) else None
             for h in col_idx}
        filas.append(d)

    wb.close()
    return filas


# ============================================================
# PROCESAMIENTO PRINCIPAL
# ============================================================

def construir_plantillas(filas_org, filas_std, filas_qbo):
    """Construye los datos para cada plantilla de salida.

    Devuelve dict con:
      'inactivaciones': [...]   # filas formato Update
      'updates_por_nivel': {1: [...], 2: [...], ...}
      'adds_por_nivel':    {1: [...], 2: [...], ...}
      'pendientes': [...]       # filas ignoradas (caso C)
    """
    resultado = {
        'inactivaciones': [],
        'updates_por_nivel': {},
        'adds_por_nivel': {},
        'pendientes': [],
    }

    # Indexar QBO por (cuenta_actual, nombre_actual) y por nombre solo
    # Account Number original viene como '1-01-01-01-0000' u otra forma
    qbo_por_cuenta = {}
    qbo_por_nombre = {}
    for q in filas_qbo:
        num = trim(q.get('Account Number'))
        nom = trim(q.get('Name'))
        if num:
            qbo_por_cuenta[num] = q
        if nom:
            qbo_por_nombre[nom] = q

    # Set de Cuenta_Nueva ya asignadas en tabla_org (para identificar las "SIN CAMBIOS")
    cuentas_nuevas_asignadas = set()

    # ---------------------------------
    # Pasada 1: recorrer tabla_org
    # ---------------------------------
    contador_inactivar = 1

    for f in filas_org:
        cuenta_actual = trim(f.get('Cuenta_Actual'))
        nombre_actual = trim(f.get('Nombre_Actual'))
        cuenta_nueva = trim(f.get('Cuenta_Nueva'))
        nombre_nuevo = trim(f.get('Nombre_Nuevo'))
        inactivar = trim(f.get('Inactivar')).lower()
        cambiar_nombre = trim(f.get('Cambiar_Nombre')).lower()

        # Buscar la cuenta en el export de QBO
        qbo_row = None
        if cuenta_actual and cuenta_actual in qbo_por_cuenta:
            qbo_row = qbo_por_cuenta[cuenta_actual]
        elif nombre_actual and nombre_actual in qbo_por_nombre:
            qbo_row = qbo_por_nombre[nombre_actual]

        # CASO A: Inactivar=Si
        if inactivar == 'si':
            if qbo_row is None:
                # No existe en QBO, no se puede inactivar (ya no existe o nombre cambio)
                resultado['pendientes'].append({
                    'cuenta_actual': cuenta_actual or '(sin numero)',
                    'nombre_actual': nombre_actual,
                    'motivo': 'Marcada Inactivar=Si pero no se encontro en el export QBO'
                })
                continue
            fila_out = construir_fila_update(
                qbo_row,
                nuevo_account_number=f'A{contador_inactivar}',
                nuevo_name=trim(qbo_row.get('Name')),  # mantiene el name original
                nuevo_parent='',
                comentario='Cuenta inactivada desde homologación',
            )
            resultado['inactivaciones'].append(fila_out)
            contador_inactivar += 1
            continue

        # CASO B: tiene Cuenta_Nueva asignada
        if cuenta_nueva:
            cuentas_nuevas_asignadas.add(cuenta_nueva)
            nivel = calcular_nivel(nombre_nuevo)

            # Buscar tipo/subtipo/moneda en tabla_std (por Cuenta_Nueva)
            std_row = next((s for s in filas_std
                            if trim(s.get('Cuenta_Nueva')) == cuenta_nueva), None)

            if std_row is None:
                # Cuenta_Nueva no encontrada en estandar - skip con warning
                resultado['pendientes'].append({
                    'cuenta_actual': cuenta_actual or '(sin numero)',
                    'nombre_actual': nombre_actual,
                    'motivo': f'Cuenta_Nueva "{cuenta_nueva}" no existe en tabla_std'
                })
                continue

            tipo_std = trim(std_row.get('Tipo'))
            subtipo_std = trim(std_row.get('Subtipo'))
            moneda_std = trim(std_row.get('Moneda'))

            tipo_saa, subtipo_saa = traducir_tipos(tipo_std, subtipo_std)
            currency_saa = traducir_moneda(moneda_std)

            # Determinar Name segun Cambiar_Nombre
            if cambiar_nombre == 'si':
                # Mantener el nombre original (corto - sin path)
                if nombre_actual and ':' in nombre_actual:
                    name_final = nombre_actual.rsplit(':', 1)[1]
                else:
                    name_final = nombre_actual or obtener_nombre_corto(nombre_nuevo)
            else:
                name_final = obtener_nombre_corto(nombre_nuevo)

            parent_corto = obtener_parent_corto(nombre_nuevo)

            if qbo_row is not None:
                # UPDATE: cuenta existente en QBO
                fila_out = construir_fila_update(
                    qbo_row,
                    nuevo_account_number=cuenta_nueva,
                    nuevo_name=name_final,
                    nuevo_parent=parent_corto,
                    nuevo_account_type=tipo_saa,
                    nuevo_subtype=subtipo_saa,
                    nuevo_currency=currency_saa,
                    comentario='',
                )
                resultado['updates_por_nivel'].setdefault(nivel, []).append(fila_out)
            else:
                # ADD: cuenta no existe en QBO (raro pero posible -
                # esta en homologacion pero el export QBO no la tiene)
                fila_out = construir_fila_add(
                    name=name_final,
                    account_type=tipo_saa,
                    subtype=subtipo_saa,
                    account_number=cuenta_nueva,
                    parent=parent_corto,
                    currency=currency_saa,
                )
                resultado['adds_por_nivel'].setdefault(nivel, []).append(fila_out)
            continue

        # CASO C: Inactivar=No y Cuenta_Nueva vacia -> ignorar (cuenta del sistema)
        resultado['pendientes'].append({
            'cuenta_actual': cuenta_actual or '(sin numero)',
            'nombre_actual': nombre_actual,
            'motivo': 'Sin asignar (probablemente cuenta del sistema)'
        })

    # ---------------------------------
    # Pasada 2: recorrer tabla_std para encontrar las cuentas
    # del estandar que NO tienen equivalente en tabla_org
    # (esas son las "SIN CAMBIOS" del Estatus de tabla_hom)
    # ---------------------------------
    for s in filas_std:
        cuenta_nueva = trim(s.get('Cuenta_Nueva'))
        if not cuenta_nueva:
            continue
        if cuenta_nueva in cuentas_nuevas_asignadas:
            continue  # ya fue procesada

        nombre_nuevo = trim(s.get('Nombre_Nuevo'))
        tipo_std = trim(s.get('Tipo'))
        subtipo_std = trim(s.get('Subtipo'))
        moneda_std = trim(s.get('Moneda'))

        tipo_saa, subtipo_saa = traducir_tipos(tipo_std, subtipo_std)
        currency_saa = traducir_moneda(moneda_std)

        nivel = calcular_nivel(nombre_nuevo)
        name_corto = obtener_nombre_corto(nombre_nuevo)
        parent_corto = obtener_parent_corto(nombre_nuevo)

        fila_out = construir_fila_add(
            name=name_corto,
            account_type=tipo_saa,
            subtype=subtipo_saa,
            account_number=cuenta_nueva,
            parent=parent_corto,
            currency=currency_saa,
        )
        resultado['adds_por_nivel'].setdefault(nivel, []).append(fila_out)

    return resultado


def construir_fila_update(qbo_row, nuevo_account_number=None, nuevo_name=None,
                          nuevo_parent=None, nuevo_account_type=None,
                          nuevo_subtype=None, nuevo_currency=None, comentario=''):
    """Construye una fila para archivo Update (12 columnas).
    Si un parametro 'nuevo_*' es None, mantiene el valor original del QBO.
    """
    return {
        'S.No':                 qbo_row.get('S.No'),
        'QbId':                 qbo_row.get('QbId'),
        'Name':                 nuevo_name if nuevo_name is not None else trim(qbo_row.get('Name')),
        'Account Type':         nuevo_account_type if nuevo_account_type is not None else trim(qbo_row.get('Account Type')),
        'Account Subtype':      nuevo_subtype if nuevo_subtype is not None else trim(qbo_row.get('Account Subtype')),
        'Account Number':       nuevo_account_number if nuevo_account_number is not None else trim(qbo_row.get('Account Number')),
        'Parent Account':       nuevo_parent if nuevo_parent is not None else trim(qbo_row.get('Parent Account')),
        'Description':          trim(qbo_row.get('Description')),
        'Opening Balance':      qbo_row.get('Opening Balance') if qbo_row.get('Opening Balance') is not None else 0,
        'Opening Balance Date': qbo_row.get('Opening Balance Date'),
        'Currency Code':        nuevo_currency if nuevo_currency is not None else trim(qbo_row.get('Currency Code')),
        'Comentarios':          comentario,
    }


def construir_fila_add(name, account_type, subtype, account_number, parent, currency):
    """Construye una fila para archivo Add (6 columnas)."""
    return {
        'Name': name,
        'Account Type': account_type,
        'Account Subtype': subtype,
        'Account Number': account_number,
        'Parent Account': parent,
        'Currency Code': currency,
    }


# ============================================================
# ESCRITURA DE OUTPUTS
# ============================================================

def _normalizar_celda(v):
    """Convierte None y strings vacios a None (celda vacia real en Excel)."""
    if v is None:
        return None
    if isinstance(v, str) and v.strip() == '':
        return None
    return v


def escribir_archivo_update(path, filas):
    """Escribe un archivo en formato Update (12 columnas)."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Accounts'
    ws.append(HEADERS_UPDATE)
    for f in filas:
        ws.append([_normalizar_celda(f.get(h)) for h in HEADERS_UPDATE])
    wb.save(path)
    wb.close()


def escribir_archivo_add(path, filas):
    """Escribe un archivo en formato Add (6 columnas)."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Accounts'
    ws.append(HEADERS_ADD)
    for f in filas:
        ws.append([_normalizar_celda(f.get(h)) for h in HEADERS_ADD])
    wb.save(path)
    wb.close()


def generar_outputs(resultado, carpeta_salida):
    """Genera todos los archivos de salida en la carpeta dada."""
    archivos_generados = []

    # 01_Inactivaciones
    if resultado['inactivaciones']:
        path = os.path.join(carpeta_salida, '01_Inactivaciones.xlsx')
        escribir_archivo_update(path, resultado['inactivaciones'])
        archivos_generados.append((path, len(resultado['inactivaciones'])))

    # Niveles
    todos_niveles = set(resultado['updates_por_nivel'].keys()) | set(resultado['adds_por_nivel'].keys())

    for nivel in sorted(todos_niveles):
        prefijo = f'{nivel + 1:02d}'  # 01 es Inactivaciones, niveles empiezan en 02

        ups = resultado['updates_por_nivel'].get(nivel, [])
        if ups:
            path = os.path.join(carpeta_salida, f'{prefijo}_Nivel_{nivel}_Update.xlsx')
            escribir_archivo_update(path, ups)
            archivos_generados.append((path, len(ups)))

        adds = resultado['adds_por_nivel'].get(nivel, [])
        if adds:
            path = os.path.join(carpeta_salida, f'{prefijo}_Nivel_{nivel}_Add.xlsx')
            escribir_archivo_add(path, adds)
            archivos_generados.append((path, len(adds)))

    return archivos_generados


# ============================================================
# UI - SELECTOR DE ARCHIVOS
# ============================================================

def seleccionar_archivo(titulo, filtros):
    """Abre un selector de archivo y devuelve el path. Solo si hay tkinter disponible."""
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


# ============================================================
# MAIN
# ============================================================

def main():
    # Si vienen como argumentos, usarlos. Sino, abrir selector.
    if len(sys.argv) >= 3:
        path_plantilla = sys.argv[1]
        path_export = sys.argv[2]
    else:
        print("Selector 1 de 2: Plantilla de homologación V1.2...")
        path_plantilla = seleccionar_archivo(
            "Selecciona la plantilla de homologación V1.2",
            [("Excel con macros", "*.xlsm"), ("Excel", "*.xlsx"), ("Todos", "*.*")]
        )
        if not path_plantilla:
            print("Operación cancelada.")
            return 1

        print("Selector 2 de 2: Export de SaasAnt (Account-*.xlsx)...")
        path_export = seleccionar_archivo(
            "Selecciona el export de SaasAnt",
            [("Excel", "*.xlsx"), ("Todos", "*.*")]
        )
        if not path_export:
            print("Operación cancelada.")
            return 1

    print()
    print("=" * 70)
    print("  ESTANDARIZADOR QBO  -  Generador de plantillas SaasAnt")
    print("=" * 70)
    print(f"\n  Plantilla : {path_plantilla}")
    print(f"  Export QBO: {path_export}")
    print()

    # Validar que existen
    for p in [path_plantilla, path_export]:
        if not os.path.exists(p):
            print(f"ERROR: archivo no encontrado: {p}")
            return 1

    # Carpeta de salida = carpeta del export QBO
    carpeta_salida = os.path.dirname(os.path.abspath(path_export))

    # Leer inputs
    print("[1/4] Leyendo plantilla de homologación...")
    try:
        filas_org = leer_tabla_org(path_plantilla)
        filas_std = leer_tabla_std(path_plantilla)
    except Exception as e:
        print(f"ERROR al leer plantilla: {e}")
        return 1
    print(f"      tabla_org: {len(filas_org)} filas")
    print(f"      tabla_std: {len(filas_std)} filas")

    print("\n[2/4] Leyendo export de SaasAnt...")
    try:
        filas_qbo = leer_export_saasant(path_export)
    except Exception as e:
        print(f"ERROR al leer export: {e}")
        return 1
    print(f"      export QBO: {len(filas_qbo)} cuentas")

    # Procesar
    print("\n[3/4] Procesando homologación...")
    resultado = construir_plantillas(filas_org, filas_std, filas_qbo)

    print(f"      Inactivaciones    : {len(resultado['inactivaciones'])}")
    todos_niveles = set(resultado['updates_por_nivel'].keys()) | set(resultado['adds_por_nivel'].keys())
    for nivel in sorted(todos_niveles):
        ups = len(resultado['updates_por_nivel'].get(nivel, []))
        adds = len(resultado['adds_por_nivel'].get(nivel, []))
        print(f"      Nivel {nivel}            : {ups} updates, {adds} adds")
    print(f"      Pendientes/skips  : {len(resultado['pendientes'])}")

    # Generar outputs
    print("\n[4/4] Generando archivos de salida...")
    archivos = generar_outputs(resultado, carpeta_salida)

    print()
    print("=" * 70)
    print(f"  Listo. {len(archivos)} archivos generados en:")
    print(f"  {carpeta_salida}")
    print("=" * 70)
    for path, cant in archivos:
        nombre = os.path.basename(path)
        print(f"    {nombre:<40} ({cant} cuentas)")
    print()

    if resultado['pendientes']:
        # Agrupar por motivo
        por_motivo = {}
        for p in resultado['pendientes']:
            motivo = p['motivo']
            por_motivo.setdefault(motivo, []).append(p)

        print(f"  AVISO: {len(resultado['pendientes'])} cuentas pendientes/saltadas:")
        for motivo, items in por_motivo.items():
            print(f"\n    [{motivo}] - {len(items)} cuentas:")
            for p in items[:5]:
                ca = p.get('cuenta_actual') or '(sin numero)'
                na = p.get('nombre_actual') or ''
                print(f"      - {ca:<25} {na}")
            if len(items) > 5:
                print(f"      ... y {len(items) - 5} mas")
        print()

    return 0


if __name__ == '__main__':
    sys.exit(main())
