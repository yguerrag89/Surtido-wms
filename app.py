from __future__ import annotations

import io
import re
import tempfile
import unicodedata
import zipfile
from pathlib import Path
from typing import Iterable, Optional

import fitz  # PyMuPDF
import pandas as pd
import streamlit as st

try:
    from barcode import get_barcode_class
    from barcode.writer import ImageWriter
    BARCODE_AVAILABLE = True
except Exception:
    get_barcode_class = None
    ImageWriter = None
    BARCODE_AVAILABLE = False

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

APP_TITLE = "Planeación e Impresión WMS"
APP_VERSION = "1.0.0-cloud"

DESTINOS_VALIDOS = ["MXRC03", "MXCD05", "MEX1", "MEX2", "MEX3", "MEX6"]
DESTINOS_INVALIDOS_CONOCIDOS = {"MXRC05": "MXCD05"}
CITA_TZ_LABEL = "Shanghái GMT+8"


def clean_text(value) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()

def normalizar(texto) -> str:
    texto = "" if texto is None else str(texto)
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    texto = re.sub(r"\s+", " ", texto).strip().lower()
    return texto

def limpiar_lineas(texto: str) -> list[str]:
    lineas = []
    for linea in texto.splitlines():
        linea = re.sub(r"\s+", " ", linea.strip())
        if linea:
            lineas.append(linea)
    return lineas

def file_bytes(uploaded_file) -> bytes:
    uploaded_file.seek(0)
    return uploaded_file.read()

def unique_join(values: Iterable) -> str:
    out = []
    for v in values:
        s = clean_text(v)
        if not s or s.lower() in {"nan", "none"}:
            continue
        if s not in out:
            out.append(s)
    return ", ".join(out)

def bodega_from_location(value) -> str:
    """Regla operativa confirmada por el usuario.

    - Si contiene 2A -> Bodega A
    - Si contiene 2B -> Bodega B
    - Si contiene MC -> Bodega C
    - Si contiene MD/mD -> Bodega D
    """
    txt = clean_text(value).upper()
    if not txt:
        return "Sin ubicación"
    if "2A" in txt:
        return "Bodega A"
    if "2B" in txt:
        return "Bodega B"
    if "MC" in txt:
        return "Bodega C"
    if "MD" in txt:
        return "Bodega D"
    return "Bodega por clasificar"

def nave_from_bodega(value) -> str:
    b = clean_text(value)
    if b in {"Bodega A", "Bodega C", "Bodega D"}:
        return "Nave A"
    if b == "Bodega B":
        return "Nave B"
    if b in {"", "Sin ubicación"}:
        return "Sin nave"
    return "Nave por clasificar"

def nave_resumen(values) -> str:
    naves = []
    for value in values:
        for raw in clean_text(value).split(","):
            n = raw.strip()
            if n and n not in naves:
                naves.append(n)
    if not naves:
        return "Sin nave"
    if "Nave A" in naves and "Nave B" in naves:
        return "Mixta"
    return ", ".join(naves)

def extract_position(value) -> str:
    txt = clean_text(value)
    return txt if txt else "Sin ubicación"

def es_box_type(valor) -> bool:
    return bool(re.fullmatch(r"[A-Z0-9]+-[A-Z0-9]+", str(valor).strip()))

def es_codigo_caja(valor) -> bool:
    return bool(re.fullmatch(r"[A-Z]{2,5}\d+[A-Z0-9]*U\d{3,4}", str(valor).strip()))

def base_desde_codigo_caja(codigo_caja) -> str:
    return re.sub(r"U\d{3,4}$", "", str(codigo_caja).strip())

def numero_caja_desde_codigo(codigo_caja):
    m = re.search(r"U(\d{3,4})$", str(codigo_caja).strip())
    return int(m.group(1)) if m else None

def compactar_numeros_caja(numeros: Iterable[int]) -> str:
    nums = sorted({int(n) for n in numeros if n is not None})
    if not nums:
        return ""
    segmentos = []
    inicio = anterior = nums[0]
    for num in nums[1:]:
        if num == anterior + 1:
            anterior = num
            continue
        segmentos.append(f"{inicio}-{anterior}" if inicio != anterior else str(inicio))
        inicio = anterior = num
    segmentos.append(f"{inicio}-{anterior}" if inicio != anterior else str(inicio))
    return ", ".join(segmentos)

def resumen_codigos_cajas(codigos) -> str:
    """Resume códigos completos como BASE/1-3, 5 para que surtido sepa qué cajas tomar.

    Ejemplos:
    - MJ260265201U031..U040 -> MJ260265201/31-40
    - MJ260265201U002, U005, U010, U012..U017 -> MJ260265201/2, 5, 10, 12-17
    - Si el pedido tiene varios códigos base, se separan por salto de línea en la misma celda.
    """
    grupos: dict[str, list[int]] = {}
    sin_numero: list[str] = []
    for codigo in codigos:
        codigo_txt = clean_text(codigo)
        if not codigo_txt or codigo_txt.lower() == "nan":
            continue
        base = base_desde_codigo_caja(codigo_txt)
        numero = numero_caja_desde_codigo(codigo_txt)
        if numero is None:
            if base and base not in sin_numero:
                sin_numero.append(base)
            continue
        grupos.setdefault(base, []).append(numero)
    partes = []
    for base in sorted(grupos.keys()):
        rango = compactar_numeros_caja(grupos[base])
        partes.append(f"{base}/{rango}" if rango else base)
    for base in sin_numero:
        if base and base not in partes:
            partes.append(base)
    return "\n".join(partes)

def limpiar_tracking_base(tracking_no) -> str:
    valor = clean_text(tracking_no)
    if valor in {"", "-", "--", "nan"}:
        return ""
    if "/" in valor:
        valor = valor.split("/", 1)[0].strip()
    return valor

def leer_paginas_pdf_bytes(pdf_bytes: bytes) -> list[tuple[int, list[str]]]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    paginas = []
    for page_no, page in enumerate(doc, start=1):
        texto = page.get_text("text")
        paginas.append((page_no, limpiar_lineas(texto)))
    doc.close()
    return paginas

def leer_pdf_desde_bytes(pdf_bytes: bytes) -> str:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    textos = []
    for page in doc:
        textos.append(page.get_text("text"))
    doc.close()
    return "\n".join(textos)

def buscar_obc(lineas: list[str]) -> str:
    for linea in lineas:
        if re.fullmatch(r"OBC[A-Z0-9]+", linea):
            return linea
    texto = "\n".join(lineas)
    m = re.search(r"\b(OBC[A-Z0-9]+)\b", texto)
    return m.group(1) if m else ""

def indice_bloque_etiquetas(lineas: list[str], etiquetas: list[str]) -> int:
    objetivo = [normalizar(x).replace(":", "") for x in etiquetas]
    lineas_norm = [normalizar(x).replace(":", "") for x in lineas]
    n = len(objetivo)
    for i in range(len(lineas_norm) - n + 1):
        if lineas_norm[i:i+n] == objetivo:
            return i
    return -1

def extraer_bloque_simple(lineas, etiquetas, claves) -> dict:
    salida = {k: "" for k in claves}
    i = indice_bloque_etiquetas(lineas, etiquetas)
    if i < 0:
        return salida
    valores = lineas[i + len(etiquetas): i + len(etiquetas) + len(etiquetas)]
    for clave, valor in zip(claves, valores):
        salida[clave] = clean_text(valor)
    return salida

def extraer_bloque_salida_delivery(lineas: list[str]) -> dict:
    etiquetas = [
        "Destination Type:", "FBA Shipment ID:", "FBA Tracking No.:", "Ref. Order No:", "Shipping Service:", "Tracking No:", "Expected Arrival Date:", "Ship to:"
    ]
    # En algunos PDFs aparece con punto antes de dos puntos.
    etiquetas_alt = [
        "Destination Type:", "FBA Shipment ID:", "FBA Tracking No.:", "Ref. Order No.:", "Shipping Service:", "Tracking No.:", "Expected Arrival Date:", "Ship to:"
    ]
    claves = ["destination_type", "fba_shipment_id", "fba_tracking_no", "ref_order_no", "shipping_service", "tracking_no", "expected_arrival"]
    salida = {k: "" for k in claves}
    salida["ship_to"] = ""

    i = indice_bloque_etiquetas(lineas, etiquetas)
    if i < 0:
        i = indice_bloque_etiquetas(lineas, etiquetas_alt)
    if i < 0:
        return salida

    inicio_valores = i + len(etiquetas)
    valores = []
    for j in range(inicio_valores, len(lineas)):
        linea = lineas[j]
        if "Notes:" in linea:
            antes_notes = linea.split("Notes:", 1)[0].strip()
            if antes_notes:
                valores.append(antes_notes)
            break
        if normalizar(linea).replace(":", "") == "notes":
            break
        valores.append(linea)

    for clave, valor in zip(claves, valores[:7]):
        salida[clave] = clean_text(valor)
    salida["ship_to"] = " ".join(valores[7:]).strip()
    return salida

def extraer_filas_delivery(lineas: list[str], packing_list: str, page_no: int) -> list[dict]:
    filas = []
    i = 0
    while i < len(lineas) - 3:
        no_, box_type, custom_box_barcode, qty = lineas[i:i+4]
        if no_.isdigit() and es_box_type(box_type) and es_codigo_caja(custom_box_barcode) and qty.isdigit():
            filas.append({
                "packing_list": packing_list,
                "page_delivery": page_no,
                "no_delivery": int(no_),
                "box_type_delivery": box_type,
                "custom_box_barcode": custom_box_barcode,
                "qty_delivery": int(qty),
            })
            i += 4
        else:
            i += 1
    return filas

def parsear_delivery_list(pdf_bytes: bytes) -> tuple[pd.DataFrame, pd.DataFrame]:
    etiquetas_superior = ["Client:", "Outbound Type:", "Total Box Types:", "Total Picks:", "Print Time:"]
    claves_superior = ["client", "outbound_type", "total_box_types", "total_picks", "print_time"]
    pedidos = {}
    filas = []
    packing_actual = None
    for page_no, lineas in leer_paginas_pdf_bytes(pdf_bytes):
        obc = buscar_obc(lineas)
        if obc:
            packing_actual = obc
            pedidos.setdefault(obc, {"packing_list": obc, "delivery_pages": []})
            pedidos[obc]["delivery_pages"].append(page_no)
            pedidos[obc].update(extraer_bloque_simple(lineas, etiquetas_superior, claves_superior))
            pedidos[obc].update(extraer_bloque_salida_delivery(lineas))
        if packing_actual:
            filas.extend(extraer_filas_delivery(lineas, packing_actual, page_no))
    return pd.DataFrame(pedidos.values()), pd.DataFrame(filas)

def es_label_replace(valor) -> bool:
    valor = normalizar(valor).replace(" ", "")
    return valor in {"", "-", "--", "box", "box+sku", "sku"}

def extraer_filas_picking(lineas: list[str], packing_list: str, page_no: int) -> list[dict]:
    filas = []
    i = 0
    while i < len(lineas) - 4:
        if lineas[i].isdigit() and es_box_type(lineas[i + 1]) and es_codigo_caja(lineas[i + 2]):
            no_ = int(lineas[i])
            box_type = lineas[i + 1]
            custom_box_barcode = lineas[i + 2]
            j = i + 3
            partes_ubicacion = []
            qty = None
            label_replace = ""
            while j < len(lineas):
                if re.fullmatch(r"\d+/\d+", lineas[j]):
                    break
                actual = lineas[j]
                if actual.isdigit():
                    siguiente = lineas[j + 1] if j + 1 < len(lineas) else ""
                    siguiente_2 = lineas[j + 2] if j + 2 < len(lineas) else ""
                    hay_label_despues = es_label_replace(siguiente)
                    hay_nueva_fila_despues = siguiente.isdigit() and es_box_type(siguiente_2)
                    if hay_label_despues:
                        qty = int(actual)
                        label_replace = siguiente
                        j += 2
                        break
                    if hay_nueva_fila_despues:
                        qty = int(actual)
                        label_replace = ""
                        j += 1
                        break
                    if j + 1 >= len(lineas) or re.fullmatch(r"\d+/\d+", siguiente):
                        qty = int(actual)
                        label_replace = ""
                        j += 1
                        break
                partes_ubicacion.append(actual)
                j += 1
            if qty is not None:
                filas.append({
                    "packing_list": packing_list,
                    "page_pick": page_no,
                    "no_pick": no_,
                    "box_type_pick": box_type,
                    "custom_box_barcode": custom_box_barcode,
                    "location": "".join(partes_ubicacion).strip(),
                    "qty_pick": qty,
                    "label_replace": label_replace,
                })
                i = j
                continue
        i += 1
    return filas

def parsear_bulk_picking_list(pdf_bytes: bytes) -> tuple[pd.DataFrame, pd.DataFrame]:
    etiquetas_superior = ["Client:", "Total Box:", "Total Picks:", "Print Time:"]
    claves_superior = ["client_pick", "total_box_pick", "total_picks_pick", "print_time_pick"]
    pedidos = {}
    filas = []
    packing_actual = None
    for page_no, lineas in leer_paginas_pdf_bytes(pdf_bytes):
        obc = buscar_obc(lineas)
        if obc:
            packing_actual = obc
            pedidos.setdefault(obc, {"packing_list": obc, "pick_pages": []})
            pedidos[obc]["pick_pages"].append(page_no)
            pedidos[obc].update(extraer_bloque_simple(lineas, etiquetas_superior, claves_superior))
        if packing_actual:
            filas.extend(extraer_filas_picking(lineas, packing_actual, page_no))
    return pd.DataFrame(pedidos.values()), pd.DataFrame(filas)

def detectar_destino(texto: str) -> str:
    texto_upper = str(texto).upper()
    for destino_invalido in DESTINOS_INVALIDOS_CONOCIDOS:
        if destino_invalido in texto_upper:
            return destino_invalido
    for destino in DESTINOS_VALIDOS:
        if destino in texto_upper:
            return destino
    return ""

def detectar_codigo_envio_base(texto: str, filename: str = "") -> str:
    combinado = f"{filename}\n{texto}"
    patrones = [
        r"Envío[:\s]+(\d+)(?:/\d+)?",
        r"Envio[:\s]+(\d+)(?:/\d+)?",
        r"\d{1,2}\.\d{1,2}-(\d+)-\d+箱",
        r"\b(\d{7,12})/\d+\b",
    ]
    for patron in patrones:
        m = re.search(patron, combinado, flags=re.IGNORECASE)
        if m:
            return m.group(1).strip()
    return ""

def detectar_cantidad_bultos(texto: str, filename: str = ""):
    combinado = f"{filename}\n{texto}"
    patrones = [r"Cantidad de bultos[:\s]+(\d+)", r"(\d+)箱"]
    for patron in patrones:
        m = re.search(patron, combinado, flags=re.IGNORECASE)
        if m:
            return int(m.group(1))
    return None

def detectar_etiquetas_envio(texto: str) -> dict[int, str]:
    etiquetas = {}
    for m in re.finditer(r"\b(\d{7,12})/(\d{1,4})\b", str(texto)):
        base = m.group(1)
        num = int(m.group(2))
        etiquetas[num] = f"{base}/{num}"
    return etiquetas

def tipo_documento_zip(filename: str, texto: str) -> str:
    nombre = str(filename)
    if "箱唛" in nombre or "NO VÁLIDA PARA COLECTA" in texto or "NO VALIDA PARA COLECTA" in texto:
        return "Etiqueta"
    if "送仓单" in nombre or "Autorización de transporte" in texto or "Autorizacion de transporte" in texto:
        return "Autorizacion"
    return "Otro"

def parsear_zip_adjuntos(zip_bytes: bytes) -> pd.DataFrame:
    resumen = {}
    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as z:
        for info in z.infolist():
            if info.is_dir() or not info.filename.lower().endswith(".pdf"):
                continue
            filename = info.filename
            obc_match = re.search(r"\b(OBC[A-Z0-9]+)\b", filename)
            if not obc_match:
                continue
            obc = obc_match.group(1)
            try:
                texto = leer_pdf_desde_bytes(z.read(info))
            except Exception:
                texto = ""
            destino = detectar_destino(texto + "\n" + filename)
            codigo_envio_base = detectar_codigo_envio_base(texto, filename)
            cantidad_bultos = detectar_cantidad_bultos(texto, filename)
            etiquetas = detectar_etiquetas_envio(texto)
            tipo_doc = tipo_documento_zip(filename, texto)
            if obc not in resumen:
                resumen[obc] = {
                    "packing_list": obc,
                    "zip_destino": "",
                    "zip_codigo_envio_base": "",
                    "zip_cantidad_bultos": None,
                    "zip_tiene_etiqueta_pdf": "No",
                    "zip_documentos": [],
                    "zip_etiquetas_por_numero": {},
                }
            if destino and not resumen[obc]["zip_destino"]:
                resumen[obc]["zip_destino"] = destino
            if codigo_envio_base and not resumen[obc]["zip_codigo_envio_base"]:
                resumen[obc]["zip_codigo_envio_base"] = codigo_envio_base
            if cantidad_bultos and not resumen[obc]["zip_cantidad_bultos"]:
                resumen[obc]["zip_cantidad_bultos"] = cantidad_bultos
            if tipo_doc == "Etiqueta":
                resumen[obc]["zip_tiene_etiqueta_pdf"] = "Sí"
            resumen[obc]["zip_documentos"].append(filename)
            for num, etiqueta in etiquetas.items():
                resumen[obc]["zip_etiquetas_por_numero"][num] = etiqueta

    filas = []
    for obc, data in resumen.items():
        etiquetas_txt = "; ".join(f"{k}:{v}" for k, v in sorted(data["zip_etiquetas_por_numero"].items()))
        filas.append({
            "packing_list": obc,
            "zip_destino": data["zip_destino"],
            "zip_codigo_envio_base": data["zip_codigo_envio_base"],
            "zip_cantidad_bultos": data["zip_cantidad_bultos"],
            "zip_tiene_etiqueta_pdf": data["zip_tiene_etiqueta_pdf"],
            "zip_etiquetas_por_numero": etiquetas_txt,
            "zip_documentos": " | ".join(data["zip_documentos"]),
            "_zip_etiquetas_dict": data["zip_etiquetas_por_numero"],
        })
    return pd.DataFrame(filas)

def obtener_codigo_envio_base(ref_order_no, zip_codigo_envio_base) -> str:
    z = clean_text(zip_codigo_envio_base)
    r = clean_text(ref_order_no)
    if z not in {"", "-", "--", "nan"}:
        return z
    if r not in {"", "-", "--", "nan"}:
        if "-" in r:
            return r.split("-", 1)[1].strip()
        return r
    return ""

def separar_fecha_hora_horario(expected_arrival) -> tuple[str, str, str]:
    valor = clean_text(expected_arrival)
    if valor in {"", "-", "--", "nan"}:
        return "", "", ""
    m = re.search(r"(\d{4}-\d{2}-\d{2})(?:\s+(\d{2}):(\d{2})(?::\d{2})?)?", valor)
    if not m:
        return valor, "", ""
    fecha = m.group(1)
    if m.group(2) is None:
        return fecha, "", ""
    hora = f"{m.group(2)}:{m.group(3)}"
    minutos = int(m.group(2)) * 60 + int(m.group(3))
    horario = "Mañana" if minutos <= (12 * 60 + 59) else "Tarde"
    return fecha, hora, horario

def obtener_destino_final(zip_destino, ship_to) -> tuple[str, str]:
    z = clean_text(zip_destino).upper()
    if z in DESTINOS_INVALIDOS_CONOCIDOS:
        return "REVISAR", f"Destino inválido detectado: {z}; validar si debe ser {DESTINOS_INVALIDOS_CONOCIDOS[z]}"
    if z in DESTINOS_VALIDOS:
        return z, "ZIP"
    texto_raw = str(ship_to).upper()
    for destino_invalido, sugerido in DESTINOS_INVALIDOS_CONOCIDOS.items():
        if destino_invalido in texto_raw:
            return "REVISAR", f"Destino inválido detectado: {destino_invalido}; validar si debe ser {sugerido}"
    texto = normalizar(ship_to)
    if "mxrc03" in texto or "danhos cuautitlan" in texto or "cola de caballo" in texto:
        return "MXRC03", "DeliveryList"
    if "mxcd05" in texto or "cpa v" in texto or "arturo montiel" in texto:
        return "MXCD05", "DeliveryList"
    return "REVISAR", "Sin identificar"

def traducir_etiqueta_individual(label_replace) -> str:
    v = normalizar(label_replace).replace(" ", "")
    if v in {"", "-", "--", "nan", "none"}:
        return "-"
    if v == "box":
        return "Etiqueta"
    if v == "box+sku":
        return "Etiqueta+Meli"
    if v == "sku":
        return "Meli"
    return v

def consolidar_etiqueta_resumen(valores) -> str:
    vals = []
    for v in valores:
        if pd.isna(v):
            continue
        x = normalizar(v).replace(" ", "").lower()
        if x in {"", "-", "--", "nan", "none"}:
            continue
        vals.append(x)
    if not vals:
        return "-"
    if any(x in {"etiqueta+meli", "box+sku"} for x in vals):
        return "Etiqueta+Meli"
    if any(x in {"etiqueta", "box"} for x in vals):
        return "Etiqueta"
    if any(x in {"meli", "sku"} for x in vals):
        return "Meli"
    return ", ".join(sorted(set(vals)))

def construir_etiqueta_envio(row) -> str:
    etiqueta = row.get("etiqueta", "-")
    if etiqueta == "-":
        return "-"
    numero_caja = row.get("numero_caja")
    codigo_envio_base = clean_text(row.get("codigo_envio_base"))
    total_cajas = row.get("cantidad_cajas")
    etiquetas_dict = row.get("_zip_etiquetas_dict", {})
    if not isinstance(etiquetas_dict, dict):
        etiquetas_dict = {}
    if numero_caja in etiquetas_dict:
        return etiquetas_dict[numero_caja]
    if not codigo_envio_base:
        return "REVISAR"
    try:
        total_cajas = int(total_cajas)
    except Exception:
        total_cajas = None
    if numero_caja and total_cajas and total_cajas > 1:
        return f"{codigo_envio_base}/{numero_caja}"
    return codigo_envio_base

def crear_plan_desde_fuentes(bulk_pdf_bytes: bytes, delivery_pdf_bytes: bytes, zip_bytes: bytes) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    df_delivery_pedidos, df_delivery_cajas = parsear_delivery_list(delivery_pdf_bytes)
    _, df_pick_cajas = parsear_bulk_picking_list(bulk_pdf_bytes)
    df_zip = parsear_zip_adjuntos(zip_bytes)

    if df_delivery_cajas.empty:
        raise ValueError("No se pudieron extraer cajas del DeliveryList.")
    if df_pick_cajas.empty:
        raise ValueError("No se pudieron extraer cajas del BulkPickingList.")

    df_cajas = df_delivery_cajas.merge(
        df_pick_cajas[["packing_list", "custom_box_barcode", "location", "label_replace", "box_type_pick", "qty_pick"]],
        on=["packing_list", "custom_box_barcode"],
        how="outer",
        indicator=True,
    )

    df = df_cajas.merge(df_delivery_pedidos, on="packing_list", how="left")
    df = df.merge(df_zip, on="packing_list", how="left")
    for col in ["zip_destino", "zip_codigo_envio_base", "zip_cantidad_bultos", "zip_tiene_etiqueta_pdf", "zip_etiquetas_por_numero", "zip_documentos"]:
        if col not in df.columns:
            df[col] = ""
    if "_zip_etiquetas_dict" not in df.columns:
        df["_zip_etiquetas_dict"] = [{} for _ in range(len(df))]

    df["codigo_base_tracking"] = df.get("tracking_no", "").apply(limpiar_tracking_base)
    df["codigo_base_caja"] = df["custom_box_barcode"].apply(base_desde_codigo_caja)
    df["codigo_base"] = df["codigo_base_tracking"]
    df.loc[df["codigo_base"].isna() | (df["codigo_base"].astype(str).str.strip() == ""), "codigo_base"] = df["codigo_base_caja"]
    df["codigo_envio_base"] = df.apply(lambda r: obtener_codigo_envio_base(r.get("ref_order_no", ""), r.get("zip_codigo_envio_base", "")), axis=1)

    fechas = df.get("expected_arrival", pd.Series([""] * len(df))).apply(lambda x: pd.Series(separar_fecha_hora_horario(x)))
    df["fecha_cita"] = fechas[0]
    df["hora_cita"] = fechas[1]
    df["horario"] = fechas[2]
    df["zona_horaria_cita"] = CITA_TZ_LABEL

    destinos = df.apply(lambda r: pd.Series(obtener_destino_final(r.get("zip_destino", ""), r.get("ship_to", ""))), axis=1)
    df["destino"] = destinos[0]
    df["fuente_destino"] = destinos[1]

    df["numero_caja"] = df["custom_box_barcode"].apply(numero_caja_desde_codigo)
    df["etiqueta"] = df.get("label_replace", "").apply(traducir_etiqueta_individual)
    total_por_pedido = df.groupby("packing_list")["custom_box_barcode"].count().to_dict()
    df["cantidad_cajas"] = df["packing_list"].map(total_por_pedido)
    df["etiqueta_envio"] = df.apply(construir_etiqueta_envio, axis=1)
    df["posicion"] = df.get("location", "").apply(extract_position)
    df["bodega"] = df["posicion"].apply(bodega_from_location)
    df["nave"] = df["bodega"].apply(nave_from_bodega)

    df["validacion"] = "OK"
    df.loc[df["_merge"] != "both", "validacion"] = "REVISAR cruce caja"
    df.loc[df["destino"] == "REVISAR", "validacion"] = "REVISAR destino"
    df.loc[(df["etiqueta"] != "-") & (df["etiqueta_envio"] == "REVISAR"), "validacion"] = "REVISAR etiqueta envío"
    df.loc[df["bodega"] == "Bodega por clasificar", "validacion"] = "REVISAR bodega"

    plan_cajas = df[[
        "packing_list", "destino", "fuente_destino", "codigo_base", "codigo_envio_base", "etiqueta_envio",
        "custom_box_barcode", "numero_caja", "cantidad_cajas", "box_type_delivery", "box_type_pick", "bodega", "nave", "posicion",
        "qty_delivery", "qty_pick", "etiqueta", "label_replace", "fecha_cita", "hora_cita", "horario", "zona_horaria_cita", "client", "ref_order_no",
        "tracking_no", "zip_tiene_etiqueta_pdf", "zip_etiquetas_por_numero", "validacion"
    ]].copy()
    plan_cajas = plan_cajas.rename(columns={
        "packing_list": "Packing List", "destino": "Destino", "fuente_destino": "Fuente destino",
        "codigo_base": "Código base", "codigo_envio_base": "Código envío base", "etiqueta_envio": "Etiqueta envío",
        "custom_box_barcode": "Código caja", "numero_caja": "No. caja", "cantidad_cajas": "Total cajas pedido",
        "box_type_delivery": "Box Type Delivery", "box_type_pick": "Box Type Picking", "bodega": "Bodega", "nave": "Nave", "posicion": "Posición",
        "qty_delivery": "QTY Delivery", "qty_pick": "QTY Picking", "etiqueta": "Etiqueta", "label_replace": "Label Replace original",
        "fecha_cita": "Fecha cita Shanghai", "hora_cita": "Hora cita Shanghai", "horario": "Horario cita Shanghai", "zona_horaria_cita": "Zona horaria cita", "client": "Cliente WMS",
        "ref_order_no": "Ref. Order No.", "tracking_no": "Tracking No.", "zip_tiene_etiqueta_pdf": "Tiene PDF etiqueta",
        "zip_etiquetas_por_numero": "Etiquetas detectadas ZIP", "validacion": "Validación",
    })
    plan_cajas = plan_cajas.sort_values(["Destino", "Horario cita Shanghai", "Bodega", "Posición", "Packing List", "No. caja"]).reset_index(drop=True)

    plan_pedidos = plan_cajas.groupby("Packing List").agg(
        Destino=("Destino", "first"),
        Fuente_destino=("Fuente destino", "first"),
        Codigo_base=("Código caja", resumen_codigos_cajas),
        Codigo_envio_base=("Código envío base", "first"),
        Cajas=("Código caja", "count"),
        Fecha_cita=("Fecha cita Shanghai", "first"),
        Hora_cita=("Hora cita Shanghai", "first"),
        Horario=("Horario cita Shanghai", "first"),
        Zona_horaria_cita=("Zona horaria cita", "first"),
        Bodegas=("Bodega", unique_join),
        Nave=("Nave", nave_resumen),
        Posiciones=("Posición", unique_join),
        Etiqueta=("Etiqueta", consolidar_etiqueta_resumen),
        Tiene_PDF_etiqueta=("Tiene PDF etiqueta", "first"),
        Cliente_WMS=("Cliente WMS", "first"),
        Validacion=("Validación", lambda s: "OK" if all(x == "OK" for x in s) else "REVISAR"),
    ).reset_index()
    plan_pedidos = plan_pedidos.sort_values(["Destino", "Horario", "Bodegas", "Packing List"]).reset_index(drop=True)

    auditoria = pd.DataFrame([
        {"Indicador": "Pedidos en DeliveryList", "Valor": len(df_delivery_pedidos)},
        {"Indicador": "Cajas en DeliveryList", "Valor": len(df_delivery_cajas)},
        {"Indicador": "Cajas en BulkPickingList", "Valor": len(df_pick_cajas)},
        {"Indicador": "Pedidos en ZIP", "Valor": len(df_zip)},
        {"Indicador": "Pedidos planificados", "Valor": len(plan_pedidos)},
        {"Indicador": "Cajas planificadas", "Valor": len(plan_cajas)},
        {"Indicador": "Cajas con cruce OK", "Valor": int((df["_merge"] == "both").sum())},
        {"Indicador": "Cajas a revisar", "Valor": int((df["validacion"] != "OK").sum())},
    ])
    return plan_pedidos, plan_cajas, auditoria

def make_plan_dashboard_excel(plan_pedidos: pd.DataFrame, plan_cajas: pd.DataFrame, auditoria: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        plan_pedidos.to_excel(writer, index=False, sheet_name="plan_pedidos")
        plan_cajas.to_excel(writer, index=False, sheet_name="plan_cajas")
        auditoria.to_excel(writer, index=False, sheet_name="auditoria")
        wb = writer.book
        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.sheet_view.showGridLines = False
            header_fill = PatternFill("solid", fgColor="1F4E78")
            header_font = Font(color="FFFFFF", bold=True, size=9)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for col_cells in ws.columns:
                max_len = 0
                col_letter = col_cells[0].column_letter
                for cell in col_cells:
                    valor = "" if cell.value is None else str(cell.value)
                    max_len = max(max_len, len(valor))
                ws.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 40)
    output.seek(0)
    return output.getvalue()

def generar_barcode_png(valor: str, carpeta_barcodes: Path) -> Optional[Path]:
    valor = clean_text(valor)
    if not valor:
        return None
    carpeta_barcodes.mkdir(parents=True, exist_ok=True)
    if not BARCODE_AVAILABLE:
        return None
    Code128 = get_barcode_class("code128")
    barcode_obj = Code128(valor, writer=ImageWriter())
    nombre_archivo = re.sub(r"[^A-Za-z0-9_-]", "_", valor)
    ruta_sin_extension = carpeta_barcodes / nombre_archivo
    ruta_generada = barcode_obj.save(str(ruta_sin_extension), options={"write_text": False, "module_height": 14, "module_width": 0.30, "quiet_zone": 3})
    return Path(ruta_generada)

def make_surtido_print_excel(plan_pedidos: pd.DataFrame) -> bytes:
    df = plan_pedidos.copy()
    df_print = pd.DataFrame({
        "Destino": df["Destino"],
        "Horario cita Shanghai": df["Horario"],
        "Fecha cita Shanghai": df["Fecha_cita"],
        "Código base": df["Codigo_base"],
        "codigo_envio_base": df["Codigo_envio_base"],
        "Cajas": df["Cajas"],
        "Bodegas": df["Bodegas"],
        "Posiciones": df["Posiciones"],
        "Etiqueta": df["Etiqueta"],
        "Packing List": df["Packing List"],
    }).sort_values(["Destino", "Horario cita Shanghai", "Bodegas", "Posiciones", "Packing List"]).reset_index(drop=True)

    with tempfile.TemporaryDirectory(prefix="wms_barcodes_") as tmp_dir:
        temp_barcodes = Path(tmp_dir)
        wb = Workbook()
        ws = wb.active
        ws.title = "Surtido"
        columnas = list(df_print.columns) + ["Código de barras"]
        ws.append(columnas)

        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(color="FFFFFF", bold=True, size=9)
        thin = Side(style="thin", color="D9E2F3")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

        barcode_col = len(columnas)
        barcode_col_letter = get_column_letter(barcode_col)
        for idx, row in df_print.iterrows():
            excel_row = idx + 2
            for col_idx, col_name in enumerate(df_print.columns, start=1):
                cell = ws.cell(excel_row, col_idx)
                cell.value = row[col_name]
                cell.border = border
                cell.font = Font(size=8.5)
                cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
            barcode_path = generar_barcode_png(row["Packing List"], temp_barcodes)
            if barcode_path and barcode_path.exists():
                img = XLImage(str(barcode_path))
                img.width = 210
                img.height = 48
                ws.add_image(img, f"{barcode_col_letter}{excel_row}")
            max_lineas = 1
            for col_name in ["Código base", "Bodegas", "Posiciones"]:
                valor_lineas = str(row.get(col_name, ""))
                max_lineas = max(max_lineas, valor_lineas.count("\n") + 1)
            ws.row_dimensions[excel_row].height = max(48, min(120, 18 * max_lineas + 18))

        anchos = {"A": 10, "B": 10, "C": 12, "D": 34, "E": 18, "F": 7, "G": 16, "H": 34, "I": 14, "J": 18, "K": 31}
        for col, width in anchos.items():
            ws.column_dimensions[col].width = width
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{barcode_col_letter}{len(df_print) + 1}"
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        try:
            ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        except Exception:
            pass
        ws.page_margins = PageMargins(left=0.15, right=0.15, top=0.3, bottom=0.3, header=0.1, footer=0.1)
        ws.print_area = f"A1:{barcode_col_letter}{len(df_print) + 1}"
        ws.print_options.horizontalCentered = True

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return output.getvalue()

def clear_results() -> None:
    for key in [
        "plan_pedidos_generado",
        "plan_cajas_generado",
        "auditoria_plan",
        "plan_bytes",
        "print_bytes",
    ]:
        st.session_state.pop(key, None)


def render_resultados() -> None:
    if "plan_pedidos_generado" not in st.session_state:
        return

    plan_pedidos = st.session_state["plan_pedidos_generado"]
    plan_cajas = st.session_state["plan_cajas_generado"]
    auditoria = st.session_state["auditoria_plan"]

    st.divider()
    st.subheader("Resultado de la planeación")
    c = st.columns(5)
    c[0].metric("Pedidos", len(plan_pedidos))
    c[1].metric("Cajas", len(plan_cajas))
    c[2].metric("Bodegas", plan_cajas["Bodega"].nunique() if "Bodega" in plan_cajas else 0)
    c[3].metric("Destinos", plan_pedidos["Destino"].nunique() if "Destino" in plan_pedidos else 0)
    c[4].metric(
        "Cajas a revisar",
        int((plan_cajas["Validación"] != "OK").sum()) if "Validación" in plan_cajas else 0,
    )

    st.caption(f"Las citas se conservan en {CITA_TZ_LABEL}. Los resultados solo viven en la sesión actual del navegador.")

    cols_visibles = [
        col for col in [
            "Packing List", "Destino", "Fecha_cita", "Hora_cita", "Horario",
            "Cajas", "Bodegas", "Nave", "Posiciones", "Etiqueta", "Validacion",
        ] if col in plan_pedidos.columns
    ]
    st.dataframe(plan_pedidos[cols_visibles], use_container_width=True, hide_index=True)

    with st.expander("Detalle de cajas y auditoría", expanded=False):
        cajas_cols = [
            col for col in [
                "Packing List", "Destino", "Fecha cita Shanghai", "Hora cita Shanghai",
                "Horario cita Shanghai", "Código caja", "Bodega", "Nave", "Posición",
                "Etiqueta", "Validación",
            ] if col in plan_cajas.columns
        ]
        st.markdown("**Detalle de cajas**")
        st.dataframe(plan_cajas[cajas_cols], use_container_width=True, hide_index=True)
        st.markdown("**Auditoría del procesamiento**")
        st.dataframe(auditoria, use_container_width=True, hide_index=True)

    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            "Descargar planificación",
            data=st.session_state["plan_bytes"],
            file_name="plan_dashboard.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col2:
        st.download_button(
            "Descargar hoja de impresión",
            data=st.session_state["print_bytes"],
            file_name="surtido_operativo_imprimir.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="📦", layout="wide")
    st.title(APP_TITLE)
    st.caption(f"Versión {APP_VERSION} · aplicación independiente · sin base de datos")

    with st.sidebar:
        st.subheader("Modo de operación")
        st.success("Sin SQLite / sin histórico")
        st.write("La aplicación procesa los archivos cargados y genera dos Excel descargables.")
        if st.button("Limpiar resultados de esta sesión", use_container_width=True):
            clear_results()
            st.rerun()

    st.info(
        "Carga los tres archivos del proceso. La app no guarda planeaciones, usuarios, snapshots ni archivos en una base de datos."
    )

    col1, col2, col3 = st.columns(3)
    with col1:
        bulk_file = st.file_uploader("1. BulkPickingList PDF", type=["pdf"], key="bulk_pdf")
    with col2:
        delivery_file = st.file_uploader("2. DeliveryList PDF", type=["pdf"], key="delivery_pdf")
    with col3:
        zip_file = st.file_uploader("3. FreightOutboundAttachment ZIP", type=["zip"], key="zip_adjuntos")

    archivos_completos = bool(bulk_file and delivery_file and zip_file)
    if not archivos_completos:
        st.warning("Falta cargar uno o más archivos requeridos.")

    if st.button(
        "Generar planificación y hoja de impresión",
        type="primary",
        disabled=not archivos_completos,
        use_container_width=True,
    ):
        clear_results()
        try:
            with st.spinner("Procesando PDFs, adjuntos y cruces de cajas..."):
                plan_pedidos, plan_cajas, auditoria = crear_plan_desde_fuentes(
                    file_bytes(bulk_file),
                    file_bytes(delivery_file),
                    file_bytes(zip_file),
                )
                plan_bytes = make_plan_dashboard_excel(plan_pedidos, plan_cajas, auditoria)
                print_bytes = make_surtido_print_excel(plan_pedidos)

            st.session_state["plan_pedidos_generado"] = plan_pedidos
            st.session_state["plan_cajas_generado"] = plan_cajas
            st.session_state["auditoria_plan"] = auditoria
            st.session_state["plan_bytes"] = plan_bytes
            st.session_state["print_bytes"] = print_bytes
            st.success("Planeación e imprimible generados correctamente.")
        except Exception as exc:
            st.error("No se pudo completar el procesamiento.")
            st.exception(exc)

    render_resultados()


if __name__ == "__main__":
    main()
