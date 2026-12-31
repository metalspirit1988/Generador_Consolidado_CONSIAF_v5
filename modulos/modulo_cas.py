import os
import openpyxl
from modulos.core_dbf_excel import leer_dbf, poblar_hoja_consiaf


def procesar_cas_ro_y_rdr(
    dbf_ro1,
    dbf_ro2,
    dbf_rdr,
    plantilla_ro,
    plantilla_rdr,
    carpeta_salida,
    mes,
    anio
):
    mes_up = mes.strip().upper()
    anio_int = int(anio)

    regs_ro1 = leer_dbf(dbf_ro1)
    regs_ro2 = leer_dbf(dbf_ro2)
    regs_rdr = leer_dbf(dbf_rdr)

    # 1. Consolidado RO (2 hojas: RO1 y RO2)
    wb_ro = openpyxl.load_workbook(plantilla_ro)

    config_ro1 = {
        "titulo_celda": "A3",
        "titulo_texto": f"CONSOLIDADO DE EJECUCION DE GASTOS EN LA FASE COMPROMISO 1 MES DE {mes_up} {anio_int}",
        "fila_inicio": 13,
        "fila_total_plantilla": 22,
        "mapeo": {
            "A": ("CODSIAF", None, True),
            "B": ("CODFINA", None, True),
            "C": ("NNUMTRA", None, True),
            "D": (None, "P", True),
            "G": ("N2111311", None, False),
            "I": ("N211914", None, False),
            "J": ("N214116", None, False),
            "K": ("N211315", None, False),
            "L": ("NTOTALI", None, True),
            "M": ("NDESCUE", None, True),
            "N": ("NLIQUID", None, True),
        },
        "cols_suma": ["C", "G", "I", "J", "K", "L", "M", "N"],
    }
    poblar_hoja_consiaf(wb_ro["RO1"], regs_ro1, config_ro1)

    config_ro2 = {
        "titulo_celda": "A4",
        "titulo_texto": f"CONSOLIDADO DE EJECUCION DE GASTOS EN LA FASE COMPROMISO 2 MES DE {mes_up} {anio_int}",
        "fila_inicio": 14,
        "fila_total_plantilla": 33,
        "mapeo": {
            "A": ("CODSIAF", None, True),
            "B": ("CODFINA", None, True),
            "C": ("NNUMTRA", None, True),
            "D": (None, None, False),
            "G": ("N2111312", None, False),
            "I": ("N211914", None, False),
            "J": ("N214116", None, False),
            "K": ("N211315", None, False),
            "L": ("NTOTALI", None, True),
            "M": ("NDESCUE", None, True),
            "N": ("NLIQUID", None, True),
        },
        "cols_suma": ["C", "G", "I", "J", "K", "L", "M", "N"],
    }
    poblar_hoja_consiaf(wb_ro["RO2"], regs_ro2, config_ro2)

    ruta_salida_ro = os.path.join(carpeta_salida, f"CONSOLIDADO CONSIAF {mes_up} RO {anio_int}.xlsx")
    wb_ro.save(ruta_salida_ro)

    # 2. Consolidado RDR (1 hoja: RDR)
    wb_rdr = openpyxl.load_workbook(plantilla_rdr)
    config_rdr = {
        "titulo_celda": "A4",
        "titulo_texto": f"CONSOLIDADO DE EJECUCION DE GASTOS EN LA FASE COMPROMISO MES DE {mes_up} {anio_int}",
        "fila_inicio": 14,
        "fila_total_plantilla": 16,
        "mapeo": {
            "A": ("CODSIAF", None, True),
            "B": ("CODFINA", None, True),
            "C": ("NNUMTRA", None, True),
            "D": (None, "P", True),
            "F": ("N2111311", None, False),
            "H": ("N211914", None, False),
            "I": ("N214116", None, False),
            "J": ("N211315", None, False),
            "K": ("NTOTALI", None, True),
            "L": ("NDESCUE", None, True),
            "M": ("NLIQUID", None, True),
        },
        "cols_suma": ["C", "F", "H", "I", "J", "K", "L", "M"],
    }
    poblar_hoja_consiaf(wb_rdr["RDR"], regs_rdr, config_rdr)

    ruta_salida_rdr = os.path.join(carpeta_salida, f"CONSOLIDADO CONSIAF {mes_up} {anio_int} RDR.xlsx")
    wb_rdr.save(ruta_salida_rdr)

    return ruta_salida_ro, ruta_salida_rdr
