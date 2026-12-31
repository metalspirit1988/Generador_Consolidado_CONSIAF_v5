# Generador Consolidado CONSIAF v5

Herramienta en Python para procesar archivos de planillas y generar reportes consolidados en Excel a partir de plantillas institucionales (276, CAS, RDR, RO, SCTR-ONP y Terceros).

## Estructura del proyecto

- `app_consolidado.py` — Punto de entrada de la aplicación.
- `modulos/` — Lógica modular de procesamiento (`core_dbf_excel.py`, `modulo_276.py`, `modulo_cas.py`, `modulo_sctronp.py`, `modulo_terceros.py`).
- `plantillas/` — Plantillas base en Excel (`.xlsx` / `.xlsm`) necesarias para generar los consolidados.
- `assets/` — Recursos gráficos de la aplicación.
- `requirements.txt` — Dependencias del entorno principal (`.venv`).
- `requirements-win32.txt` — Dependencias del entorno de 32 bits (`.venv32`).
- `requirements-py37.txt` — Dependencias del entorno Python 3.7 / Windows 7 (`.venv37`).

## Entornos virtuales y requerimientos

| Entorno | Archivo | Uso |
| :--- | :--- | :--- |
| `.venv` | `requirements.txt` | Desarrollo y ejecución principal (64 bits). |
| `.venv32` | `requirements-win32.txt` | Compilación de ejecutables en 32 bits con PyInstaller. |
| `.venv37` | `requirements-py37.txt` | Compatibilidad con Python 3.7 y Windows 7. |

## Instalación rápida (desarrollo)

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
