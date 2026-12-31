import os
import re
import html
import datetime
import zipfile
import xml.etree.ElementTree as ET
from modulos.core_dbf_excel import leer_dbf


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _parse_fecha_ddmmyyyy(fecha_str):
    fecha_str = str(fecha_str or "").strip()
    if not fecha_str:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.datetime.strptime(fecha_str, fmt).date()
        except ValueError:
            continue
    return None


def validar_registros_sctronp(registros, hoja_parametros_datos=None):
    hoy = datetime.date.today()
    actividades_validas, ubigeos_validos = hoja_parametros_datos or (set(), set())

    conteo_docs = {}
    for reg in registros:
        doc = str(reg.get("DNI", "")).strip()
        conteo_docs[doc] = conteo_docs.get(doc, 0) + 1

    repetidos = 0
    sueldo_cero = 0
    errores_formato = 0
    detalles_error = []
    total_planilla = 0.0

    riesgos_validos = {
        "ALTO RIESGO", "BAJO RIESGO", "GENERAL",
        "ADMINISTRATIVO", "SOCAVÓN", "SOPORTE", "SUPERFICIE"
    }

    for idx, reg in enumerate(registros, start=1):
        fila_excel = 7 + idx
        errores_fila = set()

        ruc = str(reg.get("RUC", "")).strip()
        pat = str(reg.get("PAT", "")).strip()
        mat = str(reg.get("MAT", "")).strip()
        n1 = str(reg.get("N1", "")).strip()
        td = str(reg.get("TD", "")).strip()
        dni = str(reg.get("DNI", "")).strip()
        sexo = str(reg.get("SEXO", "")).strip()
        fec_ing_str = str(reg.get("FECALT", "")).strip()
        fec_nac_str = str(reg.get("FECNAC", "")).strip()
        remun = float(reg.get("REMUNER", 0.0) or 0.0)
        act_r = "ACTIVIDADES DE HOSPITALES"
        cent_r = "ACTIVIDADES DE HOSPITALES"
        tr = str(reg.get("TR", "")).strip()
        dpto = str(reg.get("DPTO", "")).strip()
        prov = str(reg.get("PROV", "")).strip()
        dist = str(reg.get("DIST", "")).strip()

        total_planilla += remun

        if conteo_docs.get(dni, 0) > 1:
            repetidos += 1
            errores_fila.add("I")
            detalles_error.append(f"Fila {fila_excel}: Documento duplicado ({dni})")

        if not dni or dni == "0" or " " in dni:
            errores_formato += 1
            errores_fila.add("I")
        elif td == "DOCUMENTO NACIONAL DE IDENTIDAD":
            if not (dni.isdigit() and 1 <= len(dni) <= 8 and int(dni) > 0):
                errores_formato += 1
                errores_fila.add("I")

        if remun <= 0:
            sueldo_cero += 1
            errores_fila.add("N")
            detalles_error.append(f"Fila {fila_excel}: Remuneracion en 0.00 ({pat} {n1})")

        if not (ruc.isdigit() and 10000000000 <= int(ruc) <= 29999999999):
            errores_formato += 1
            errores_fila.add("C")

        if not pat:
            errores_formato += 1
            errores_fila.add("D")
        if not mat:
            errores_formato += 1
            errores_fila.add("E")
        if not n1:
            errores_formato += 1
            errores_fila.add("F")

        if td not in ("DOCUMENTO NACIONAL DE IDENTIDAD", "CARNET DE EXTRANJERIA"):
            errores_formato += 1
            errores_fila.add("H")
        if sexo not in ("F", "M"):
            errores_formato += 1
            errores_fila.add("J")

        f_ing = _parse_fecha_ddmmyyyy(fec_ing_str)
        if not fec_ing_str or " " in fec_ing_str or f_ing is None or f_ing > hoy:
            errores_formato += 1
            errores_fila.add("K")

        f_nac = _parse_fecha_ddmmyyyy(fec_nac_str)
        if not fec_nac_str or " " in fec_nac_str or f_nac is None:
            errores_formato += 1
            errores_fila.add("M")
        else:
            edad = hoy.year - f_nac.year - ((hoy.month, hoy.day) < (f_nac.month, f_nac.day))
            if edad < 18:
                errores_formato += 1
                errores_fila.add("M")

        if tr not in riesgos_validos:
            errores_formato += 1
            errores_fila.add("Q")

        if actividades_validas:
            if act_r not in actividades_validas:
                errores_formato += 1
                errores_fila.add("O")
            if cent_r not in actividades_validas:
                errores_formato += 1
                errores_fila.add("P")

        if ubigeos_validos:
            if f"{dpto}{prov}{dist}" not in ubigeos_validos:
                errores_formato += 1
                errores_fila.update({"R", "S", "T"})

        reg["_errores_cols"] = errores_fila

    es_conforme = (repetidos == 0 and sueldo_cero == 0 and errores_formato == 0 and len(registros) > 0)
    return {
        "conforme": es_conforme,
        "cantidad": len(registros),
        "total_planilla": round(total_planilla, 2),
        "repetidos": repetidos,
        "sueldo_cero": sueldo_cero,
        "errores_formato": errores_formato,
        "detalles": detalles_error[:15],
        "con_macro": True,
    }


def _extraer_catalogos_xml(zf):
    shared = []
    if "xl/sharedStrings.xml" in zf.namelist():
        ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        for si in ss_root.findall(f"{{{NS_MAIN}}}si"):
            textos = [t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t")]
            shared.append("".join(textos))

    if "xl/worksheets/sheet2.xml" not in zf.namelist():
        return set(), set()

    s2_root = ET.fromstring(zf.read("xl/worksheets/sheet2.xml"))
    actividades = set()
    ubigeos = set()

    for row_el in s2_root.iter(f"{{{NS_MAIN}}}row"):
        r_num = int(row_el.attrib.get("r", 0))
        if r_num < 2:
            continue
        for c_el in row_el.findall(f"{{{NS_MAIN}}}c"):
            ref = c_el.attrib.get("r", "")
            col_letras = "".join(ch for ch in ref if ch.isalpha())
            if col_letras not in ("E", "L"):
                continue
            t_attr = c_el.attrib.get("t", "")
            val_txt = ""
            if t_attr == "s":
                v_el = c_el.find(f"{{{NS_MAIN}}}v")
                if v_el is not None and v_el.text is not None:
                    val_txt = shared[int(v_el.text)].strip()
            elif t_attr == "inlineStr":
                val_txt = "".join(t.text or "" for t in c_el.iter(f"{{{NS_MAIN}}}t")).strip()
            else:
                v_el = c_el.find(f"{{{NS_MAIN}}}v")
                if v_el is not None and v_el.text is not None:
                    val_txt = v_el.text.strip()

            if col_letras == "E" and 2 <= r_num <= 254 and val_txt:
                actividades.add(val_txt)
            elif col_letras == "L" and 2 <= r_num <= 1877 and val_txt:
                ubigeos.add(val_txt)

    return actividades, ubigeos


def _celda_xml_str(col_letra, fila_num, valor, style_idx=None):
    s_attr = f' s="{style_idx}"' if style_idx else ""
    ref = f"{col_letra}{fila_num}"

    if valor is None or valor == "":
        return f'<c r="{ref}"{s_attr}/>'

    if isinstance(valor, (int, float)):
        return f'<c r="{ref}"{s_attr}><v>{valor}</v></c>'

    texto_seguro = html.escape(str(valor), quote=False)
    return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t>{texto_seguro}</t></is></c>'


def _inyectar_registros_en_xlsm(plantilla_xlsm, ruta_salida_xlsm, registros):
    """
    Reemplaza unicamente las filas >= 8 dentro de <sheetData> de sheet1.xml usando
    manipulacion directa de cadenas, conservando intactos todos los namespaces XML,
    el boton VALIDACIÓN y vbaProject.bin sin abrir Excel.
    """
    columnas = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T"]

    with zipfile.ZipFile(plantilla_xlsm, "r") as zin:
        catalogos = _extraer_catalogos_xml(zin)
        resultado_val = validar_registros_sctronp(registros, catalogos)

        sheet1_str = zin.read("xl/worksheets/sheet1.xml").decode("utf-8")

        # Extraer estilos de la fila 8 original (si existe) para mantener formato exacto
        estilos_fila8 = {}
        alto_fila8 = "15"
        m_fila8 = re.search(r'<row\b[^>]*\br="8"[^>]*>(.*?)</row>', sheet1_str, flags=re.DOTALL)
        if m_fila8:
            tag_apertura = m_fila8.group(0).split(">", 1)[0]
            m_ht = re.search(r'\bht="([^"]+)"', tag_apertura)
            if m_ht:
                alto_fila8 = m_ht.group(1)
            for m_celda in re.finditer(r'<c\b([^>]*)>', m_fila8.group(1)):
                attrs = m_celda.group(1)
                m_ref = re.search(r'\br="([A-Z]+)8"', attrs)
                m_s = re.search(r'\bs="(\d+)"', attrs)
                if m_ref and m_s:
                    estilos_fila8[m_ref.group(1)] = m_s.group(1)

        # Conservar unicamente las filas 1 a 7 (encabezados oficiales) dentro de <sheetData>
        m_sd = re.search(r'(<sheetData\b[^>]*>)(.*?)(</sheetData>)', sheet1_str, flags=re.DOTALL)
        if not m_sd:
            raise ValueError("Estructura <sheetData> no encontrada en la plantilla .xlsm")

        filas_encabezado = []
        for m_row in re.finditer(r'<row\b[^>]*\br="(\d+)"[^>]*(?:/>|>.*?</row>)', m_sd.group(2), flags=re.DOTALL):
            if int(m_row.group(1)) <= 7:
                filas_encabezado.append(m_row.group(0))

        # Construir las nuevas filas desde la fila 8 en adelante
        nuevas_filas_xml = []
        for idx, reg in enumerate(registros, start=1):
            fila_num = 7 + idx
            n2_val = str(reg.get("N2", "")).strip()

            valores = {
                "B": idx,
                "C": str(reg.get("RUC", "")).strip(),
                "D": str(reg.get("PAT", "")).strip(),
                "E": str(reg.get("MAT", "")).strip(),
                "F": str(reg.get("N1", "")).strip(),
                "G": n2_val if n2_val else None,
                "H": str(reg.get("TD", "")).strip(),
                "I": str(reg.get("DNI", "")).strip(),
                "J": str(reg.get("SEXO", "")).strip(),
                "K": str(reg.get("FECALT", "")).strip(),
                "L": "P",
                "M": str(reg.get("FECNAC", "")).strip(),
                "N": float(reg.get("REMUNER", 0.0) or 0.0),
                "O": "ACTIVIDADES DE HOSPITALES",
                "P": "ACTIVIDADES DE HOSPITALES",
                "Q": str(reg.get("TR", "")).strip(),
                "R": str(reg.get("DPTO", "")).strip(),
                "S": str(reg.get("PROV", "")).strip(),
                "T": str(reg.get("DIST", "")).strip(),
            }

            celdas_xml = "".join(
                _celda_xml_str(col_l, fila_num, valores[col_l], estilos_fila8.get(col_l))
                for col_l in columnas
            )
            nuevas_filas_xml.append(
                f'<row r="{fila_num}" spans="2:20" ht="{alto_fila8}" customHeight="1">{celdas_xml}</row>'
            )

        nuevo_bloque_sd = (
            m_sd.group(1)
            + "".join(filas_encabezado)
            + "".join(nuevas_filas_xml)
            + m_sd.group(3)
        )
        nuevo_sheet1_str = sheet1_str[:m_sd.start()] + nuevo_bloque_sd + sheet1_str[m_sd.end():]

        # Actualizar etiqueta <dimension ref="A1:T..."/>
        ultima_fila = max(8, 7 + len(registros))
        nuevo_sheet1_str = re.sub(
            r'<dimension\b[^>]*/>',
            f'<dimension ref="A1:T{ultima_fila}"/>',
            nuevo_sheet1_str,
            count=1
        )

        with zipfile.ZipFile(ruta_salida_xlsm, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/worksheets/sheet1.xml":
                    zout.writestr(item, nuevo_sheet1_str.encode("utf-8"))
                else:
                    zout.writestr(item, zin.read(item.filename))

    return resultado_val


def procesar_sctronp(
    dbf_sctronp,
    plantilla_sctronp,
    carpeta_salida,
    regimen_etiqueta,
    mes,
    anio
):
    mes_up = mes.strip().upper()
    anio_int = int(anio)
    regimen_up = regimen_etiqueta.strip().upper()

    registros = leer_dbf(dbf_sctronp)
    prioridad_riesgo = {
        "ALTO RIESGO": 0,
        "BAJO RIESGO": 1,
    }

    registros = leer_dbf(dbf_sctronp)
    registros.sort(key=lambda r: (
        prioridad_riesgo.get(str(r.get("TR", "")).strip().upper(), 2),
        str(r.get("PAT", "")).strip(),
        str(r.get("MAT", "")).strip(),
        str(r.get("N1", "")).strip(),
        str(r.get("N2", "")).strip(),
    ))

    dir_plantillas = os.path.dirname(plantilla_sctronp)
    plantilla_xlsm = os.path.join(dir_plantillas, "PLANTILLA_SCTRONP.xlsm")

    if not os.path.isfile(plantilla_xlsm):
        raise FileNotFoundError(
            f"Falta la plantilla con macro: {plantilla_xlsm}\n"
            "Abre PLANTILLA_SCTRONP.xls en Excel y guardala como PLANTILLA_SCTRONP.xlsm dentro de plantillas/."
        )

    nombre_salida = f"RED DE SALUD JUNÍN {regimen_up} SCTR ONP {mes_up} {anio_int}.xlsm"
    ruta_salida = os.path.join(carpeta_salida, nombre_salida)
    resultado_val = _inyectar_registros_en_xlsm(plantilla_xlsm, ruta_salida, registros)

    return ruta_salida, resultado_val