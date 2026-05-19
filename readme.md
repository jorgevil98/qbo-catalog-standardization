# QBO Catalog Automation Tools

Repositorio con scripts en Python para apoyar procesos de homologación, estandarización, carga y reversión de catálogos de cuentas en QuickBooks Online (QBO).

## Objetivo

Automatizar tareas relacionadas con la actualización de catálogos contables en QBO, incluyendo:

- Lectura de plantillas de homologación.
- Validación previa contra el catálogo real de QBO.
- Creación de cuentas nuevas.
- Actualización de cuentas existentes.
- Preparación de cuentas para inactivación.
- Liberación temporal de números/nombres de cuenta.
- Generación de reportes de validación y errores.
- Procesos de reversa para inactivar cuentas creadas por error y restaurar cuentas modificadas.

## Archivos principales

| Archivo | Descripción |
|---|---|
| `cargar_a_qbo.py` | Script base para carga de catálogo a QBO. |
| `cargar_a_qbo_liberacion_v13.py` | Versión con lógica de liberación, preflight y validaciones de catálogo. |
| `estandarizar_qbo.py` | Funciones auxiliares para lectura, normalización y traducción de datos de la plantilla. |
| `test_conexion_qbo.py` | Script para validar conexión con QBO. |
| `ejecutar_reversa_qbo_real_v4.py` | Script para reversar cambios específicos: inactivar cuentas creadas y restaurar cuentas modificadas. |
| `cargar_a_qbo.bat` | Archivo batch para facilitar ejecución desde Windows. |

## Requisitos

- Python 3.13 o superior.
- Acceso a una compañía de QuickBooks Online.
- Credenciales OAuth2 válidas de Intuit Developer.
- Plantilla Excel de homologación con las hojas requeridas.
- Librerías Python utilizadas por los scripts, principalmente:
  - `openpyxl`
  - `pandas`, si aplica según el script
  - librerías estándar de Python para API, JSON, logging y manejo de archivos.

## Estructura esperada

El proyecto trabaja normalmente con archivos como:

- Plantilla de homologación `.xlsm` o `.xlsx`.
- Archivo JSON de credenciales QBO.
- Reportes generados por los scripts.
- Logs de ejecución.

Por seguridad, las credenciales y archivos generados no deben subirse al repositorio.

## Archivos excluidos

El repositorio debe excluir:

- Carpeta `Credenciales/`
- Archivos `.json`
- Archivos `.xlsx`
- Archivos `.xlsm`
- Archivos `.csv`
- Archivos `.log`
- Carpeta `__pycache__/`
- Archivos `.pyc`
- Archivos `.env`

Esto se controla mediante `.gitignore`.

## Uso general

Ejemplo de ejecución desde Git Bash o PowerShell:

```bash
python cargar_a_qbo_liberacion_v13.py