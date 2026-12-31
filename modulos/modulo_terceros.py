import os
from copy import copy
import openpyxl
from modulos.core_dbf_excel import leer_dbf, poblar_hoja_consiaf


def _filtrar_por_concepto(registros, codcon):
    filtrados = [r for r in registros if str(r.get("CODCON", "")).strip() == codcon]
    filtrados.sort(key=lambda r: str(r.get("CODFINA", "")).zfill(4))
    return filtrados


def procesar_terceros_cas(
    dbf_ro1,
    dbf_ro2,
    dbf_rdr,
    plantilla_ro1,
    plantilla_ro2,
    plantilla_rdr,
    carpeta_salida,
    mes,
    anio
):
    mes_up = mes.strip().upper()
    anio_int = int(anio)
    generados = []

    specs = [
        {
            "dbf": dbf_ro1,
            "plantilla": plantilla_ro1,
            "salida": os.path.join(carpeta_salida, f"TERCEROS POR META RO1 {mes_up} {anio_int}.xlsx"),
            "titulo": f"EJECUCION PARA LA FASE COMPROMISO 1 PARA EL TESORO PUBLICO (TERCEROS) DEL MES DE {mes_up} {anio_int}",
            "filas_total": {"3004": 23, "3005": 21, "3006": 19, "3007": 23},
        },
        {
            "dbf": dbf_ro2,
            "plantilla": plantilla_ro2,
            "salida": os.path.join(carpeta_salida, f"TERCEROS POR META RO2 {mes_up} {anio_int}.xlsx"),
            "titulo": f"EJECUCION PARA LA FASE COMPROMISO 2 PARA EL TESORO PUBLICO (TERCEROS) DEL MES DE {mes_up} {anio_int}",
            "filas_total": {"3004": 33, "3005": 30, "3006": 20, "3007": 33},
        },
        {
            "dbf": dbf_rdr,
            "plantilla": plantilla_rdr,
            "salida": os.path.join(carpeta_salida, f"TERCEROS POR META RDR {mes_up} {anio_int}.xlsx"),
            "titulo": f"EJECUCION PARA LA FASE COMPROMISO PARA EL TESORO PUBLICO (TERCEROS) DEL MES DE {mes_up} {anio_int}",
            "filas_total": {"3004": 16, "3005": 16, "3007": 16},
        },
    ]

    abrev_defecto = {
        "3004": "A/ESSALU",
        "3005": "A/SCTOA",
        "3006": "A/SCTOB",
        "3007": "A/SCTRES",
    }

    for sp in specs:
        if not sp["dbf"] or not os.path.isfile(sp["dbf"]):
            continue
        regs = leer_dbf(sp["dbf"])
        wb = openpyxl.load_workbook(sp["plantilla"])

        # Si RDR llegara a tener registros 3006 en algun mes futuro, clonar hoja 3005
        regs_3006 = _filtrar_por_concepto(regs, "3006")
        if "3006" not in wb.sheetnames and len(regs_3006) > 0 and "3005" in wb.sheetnames:
            ws_nueva = wb.copy_worksheet(wb["3005"])
            ws_nueva.title = "3006"
            ws_nueva["D7"].value = ": 3006 APORTE AL SCTR ONP BAJO RIESGO"
            sp["filas_total"]["3006"] = sp["filas_total"]["3005"]

        for codcon, fila_tot in sp["filas_total"].items():
            if codcon not in wb.sheetnames:
                continue
            sub = _filtrar_por_concepto(regs, codcon)
            abrev = sub[0]["ABREV"] if (sub and sub[0].get("ABREV")) else abrev_defecto[codcon]

            config = {
                "titulo_celda": "A4",
                "titulo_texto": sp["titulo"],
                "fila_inicio": 14,
                "fila_total_plantilla": fila_tot,
                "mapeo": {
                    "A": ("CODFUN", None, True),
                    "B": ("CODPRO", None, True),
                    "C": ("CODSIAF", None, True),
                    "D": ("CODFINA", None, True),
                    "E": ("NNUMTRA", None, True),
                    "F": (None, 0, True),
                    "G": (None, 0, True),
                    "H": (None, 0, True),
                    "I": (None, 0, True),
                    "J": (None, 0, True),
                    "K": (None, 0, True),
                    "L": ("NTOTALI", None, True),
                    "M": ("ABREV", None, True),
                },
                "cols_suma": ["E", "F", "G", "H", "I", "J", "K", "L"],
            }
            poblar_hoja_consiaf(wb[codcon], sub, config)

            # Actualizar etiqueta DESCON en la fila TOTAL (columna M)
            fila_tot_final = 14 + len(sub) + 1
            wb[codcon][f"M{fila_tot_final}"].value = abrev

        wb.save(sp["salida"])
        generados.append(sp["salida"])

    return generados


def procesar_terceros_276(
    dbf_276,
    plantilla_276,
    carpeta_salida,
    mes,
    anio
):
    mes_up = mes.strip().upper()
    anio_int = int(anio)

    regs = leer_dbf(dbf_276)
    wb = openpyxl.load_workbook(plantilla_276)

    hojas_cfg = {
        "3004": {"fila_inicio": 13, "fila_total": 75, "descon": "A/ESSALU"},
        "3005": {"fila_inicio": 13, "fila_total": 72, "descon": "A/SCTOA"},
        "3006": {"fila_inicio": 14, "fila_total": 17, "descon": "A/SCTOB"},
        "3007": {"fila_inicio": 13, "fila_total": 74, "descon": "A/SCTRES"},
    }

    titulo_texto = f"EJECUCION PARA LA FASE COMPROMISO PARA EL TESORO PUBLICO (TERCEROS) DEL MES DE {mes_up} {anio_int}"

    for codcon, hcfg in hojas_cfg.items():
        if codcon not in wb.sheetnames:
            continue
        sub = _filtrar_por_concepto(regs, codcon)
        descon = sub[0]["DESCON"] if (sub and sub[0].get("DESCON")) else hcfg["descon"]

        config = {
            "titulo_celda": "A4",
            "titulo_texto": titulo_texto,
            "fila_inicio": hcfg["fila_inicio"],
            "fila_total_plantilla": hcfg["fila_total"],
            "mapeo": {
                "A": ("CODSIAF", None, True),
                "B": ("CODFINA", None, True),
                "C": ("NNUMTRA", None, True),
                "D": (None, 0, True),
                "E": (None, 0, True),
                "F": (None, 0, True),
                "G": (None, 0, True),
                "H": (None, 0, True),
                "I": ("NTOTALD", None, True),
                "J": ("DESCON", None, True),
            },
            "cols_suma": ["C", "D", "E", "F", "G", "H", "I"],
        }
        poblar_hoja_consiaf(wb[codcon], sub, config)

        fila_tot_final = hcfg["fila_inicio"] + len(sub) + 1
        wb[codcon][f"J{fila_tot_final}"].value = descon

    ruta_salida = os.path.join(carpeta_salida, f"TERCEROS {mes_up} {anio_int}.xlsx")
    wb.save(ruta_salida)
    return ruta_salida
