import struct
import re
from copy import copy
import openpyxl


def leer_dbf(ruta_archivo):
    """Lee un archivo binario dBase/FoxPro (.XLS) y devuelve registros activos ordenados por CODFINA."""
    with open(ruta_archivo, "rb") as f:
        header = f.read(32)
        version, year, month, day, num_records, header_len, record_len = struct.unpack("<BBBBIHH20x", header)

        fields = []
        while True:
            field_desc = f.read(32)
            if not field_desc or field_desc[0] == 0x0D:
                break
            name = field_desc[:11].split(b"\x00")[0].decode("latin1").strip()
            ftype = chr(field_desc[11])
            flen = field_desc[16]
            fdec = field_desc[17]
            fields.append((name, ftype, flen, fdec))

        f.seek(header_len)
        records = []
        for _ in range(num_records):
            rec = f.read(record_len)
            if not rec or rec[0] == 0x1A:
                break
            if rec[0] == 0x2A:
                continue
            row = {}
            pos = 1
            for name, ftype, flen, fdec in fields:
                raw = rec[pos:pos + flen].decode("cp850").strip()
                pos += flen
                if ftype in ("N", "F"):
                    if raw == "":
                        val = 0.0 if fdec > 0 else 0
                    else:
                        val = float(raw) if fdec > 0 else int(float(raw))
                else:
                    val = raw
                row[name] = val
            records.append(row)

    records.sort(key=lambda r: str(r.get("CODFINA", "")).zfill(4))
    return records


def copiar_estilo_celda(origen, destino):
    """Clona fuente, relleno, borde, alineacion y formato numerico de una celda plantilla."""
    if origen.has_style:
        destino.font = copy(origen.font)
        destino.fill = copy(origen.fill)
        destino.border = copy(origen.border)
        destino.alignment = copy(origen.alignment)
        destino.number_format = origen.number_format


def actualizar_formulas_desplazadas(ws, fila_inicio_pie, delta):
    """Desplaza referencias de fila en las formulas del pie de pagina cuando varia la cantidad de metas."""
    if delta == 0:
        return
    patron_celda = re.compile(r"(\$?[A-Z]{1,3})(\$?)(\d+)")

    def reemplazar_ref(match):
        col, signo_dolar, num_fila_str = match.groups()
        num_fila = int(num_fila_str)
        if num_fila >= fila_inicio_pie:
            return f"{col}{signo_dolar}{num_fila + delta}"
        return match.group(0)

    for r in range(fila_inicio_pie, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.startswith("="):
                ws.cell(r, c).value = patron_celda.sub(reemplazar_ref, val)


def poblar_hoja_consiaf(ws, registros, config):
    """Rellena dinamicamente una hoja de consolidado SIAF respetando estilos y desplazando totales."""
    ws[config["titulo_celda"]].value = config["titulo_texto"]

    fila_inicio = config["fila_inicio"]
    fila_total_orig = config["fila_total_plantilla"]
    filas_espacio_actual = fila_total_orig - fila_inicio
    n_reg = len(registros)
    filas_necesarias = n_reg + 1  # registros + 1 fila separadora antes de TOTAL
    delta = filas_necesarias - filas_espacio_actual

    estilos_fila_modelo = {
        c: ws.cell(fila_inicio, c) for c in range(1, ws.max_column + 1)
    }
    alto_fila_modelo = ws.row_dimensions[fila_inicio].height

    # Descombinar rangos inferiores ANTES de insertar/eliminar filas para evitar KeyError en openpyxl
    rangos_inferiores = []
    if delta != 0:
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row >= fila_total_orig:
                rangos_inferiores.append((rng.min_col, rng.min_row + delta, rng.max_col, rng.max_row + delta))
                ws.unmerge_cells(str(rng))

    if delta > 0:
        ws.insert_rows(fila_total_orig, amount=delta)
    elif delta < 0:
        ws.delete_rows(fila_inicio + n_reg, amount=abs(delta))

    if delta != 0:
        for min_c, min_r, max_c, max_r in rangos_inferiores:
            ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

    for idx, reg in enumerate(registros):
        r_actual = fila_inicio + idx
        if alto_fila_modelo:
            ws.row_dimensions[r_actual].height = alto_fila_modelo

        for c in range(1, ws.max_column + 1):
            celda = ws.cell(r_actual, c)
            copiar_estilo_celda(estilos_fila_modelo[c], celda)
            celda.value = None

        for col_letra, regla in config["mapeo"].items():
            campo_dbf, valor_fijo, escribir_cero = regla
            if valor_fijo is not None:
                ws[f"{col_letra}{r_actual}"].value = valor_fijo
            elif campo_dbf is not None:
                val = reg.get(campo_dbf, 0)
                if isinstance(val, (int, float)) and val == 0 and not escribir_cero:
                    ws[f"{col_letra}{r_actual}"].value = None
                else:
                    ws[f"{col_letra}{r_actual}"].value = val

    fila_blanca = fila_inicio + n_reg
    for c in range(1, ws.max_column + 1):
        ws.cell(fila_blanca, c).value = None

    fila_total_nueva = fila_total_orig + delta
    actualizar_formulas_desplazadas(ws, fila_total_nueva, delta)

    fila_fin_datos = fila_inicio + n_reg - 1
    for col_letra in config["cols_suma"]:
        ws[f"{col_letra}{fila_total_nueva}"].value = f"=SUM({col_letra}{fila_inicio}:{col_letra}{fila_fin_datos})"
