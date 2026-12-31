import os
import openpyxl
from modulos.core_dbf_excel import leer_dbf, poblar_hoja_consiaf


def procesar_276(
    dbf_276,
    plantilla_276,
    carpeta_salida,
    mes,
    anio
):
    mes_up = mes.strip().upper()
    anio_int = int(anio)

    regs_276 = leer_dbf(dbf_276)

    wb_276 = openpyxl.load_workbook(plantilla_276)
    hoja_objetivo = "a3" if "a3" in wb_276.sheetnames else wb_276.sheetnames[0]

    config_276 = {
        "titulo_celda": "A4",
        "titulo_texto": f"CONSOLIDADO DE EJECUCION DE GASTOS EN LA FASE COMPROMISO MES DE {mes_up}  {anio_int}",
        "fila_inicio": 14,
        "fila_total_plantilla": 76,
        "mapeo": {
            "A": ("CODSIAF", None, True),
            "B": ("CODFINA", None, True),
            "C": ("NNUMTRA", None, True),
            "D": ("CTIPO", None, True),
            "E": ("N211112", None, False),
            "F": ("N211113", None, False),
            "G": ("N211311", None, False),
            "H": ("N211312", None, False),
            "I": ("N211321", None, False),
            "J": ("N211322", None, False),
            "K": ("N211331", None, False),
            "L": ("N211333", None, False),
            "M": ("N211334", None, False),
            "N": ("NTOTALI", None, True),
            "O": ("NDESCUE", None, True),
            "P": ("NLIQUID", None, True),
        },
        "cols_suma": ["C", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P"],
    }

    poblar_hoja_consiaf(wb_276[hoja_objetivo], regs_276, config_276)

    ruta_salida_276 = os.path.join(carpeta_salida, f"CONSOLIDADO CONSIAF {mes_up} {anio_int} 276.xlsx")
    wb_276.save(ruta_salida_276)
    return ruta_salida_276
