"""Lógica de extracción y comparación (sin Streamlit, para poder probarla aparte)."""
import io
import re

import pandas as pd
import pdfplumber


def normalizar(codigo: str, ignorar_simbolos: bool = False) -> str:
    """Normaliza un código para comparar: sin espacios y en mayúsculas.
    Unifica guiones raros (–, —) a '-'."""
    if codigo is None:
        return ""
    c = str(codigo).strip().upper()
    c = c.replace("–", "-").replace("—", "-").replace("−", "-")
    # Quita TODOS los espacios, también los del medio ("124 623 45-f" -> "12462345-F"),
    # incluidos espacios duros (\xa0), tabs y espacios invisibles de ancho cero.
    c = re.sub(r"[\s​‌‍⁠﻿]+", "", c)
    if c.endswith(".0") and c[:-2].isdigit():  # números leídos como float por Excel
        c = c[:-2]
    if ignorar_simbolos:
        c = re.sub(r"[^A-Z0-9]", "", c)
    return c


def extraer_codigos_boleta(pdf_bytes: bytes) -> tuple[list[dict], dict]:
    """Devuelve (filas, info) de una boleta tipo 'Pedido N°'.

    Usa la posición horizontal de las palabras: todo lo que está a la
    izquierda de la columna 'Descripción' es el código. Las líneas de
    continuación de la descripción (que no tienen nada en esa columna) se ignoran.
    """
    filas: list[dict] = []
    info = {"pedido": "", "cliente": ""}

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        texto_total = ""
        for page in pdf.pages:
            texto_total += (page.extract_text() or "") + "\n"
            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)

            hdr_cod = next((w for w in words if w["text"] == "Código"), None)
            hdr_desc = next((w for w in words if w["text"] == "Descripción"), None)
            hdr_cant = next((w for w in words if w["text"] == "Cantidad"), None)
            if not hdr_cod or not hdr_desc:
                continue

            limite_codigo = hdr_desc["x0"] - 2
            y_inicio = max(hdr_cod["bottom"], (hdr_cant or hdr_cod)["bottom"]) + 12

            # Agrupar palabras por renglón
            renglones: dict[int, list[dict]] = {}
            for w in words:
                if w["top"] < y_inicio:
                    continue
                key = round(w["top"] / 3)
                renglones.setdefault(key, []).append(w)

            for key in sorted(renglones):
                ws = sorted(renglones[key], key=lambda w: w["x0"])
                if any(w["text"].startswith("Total") for w in ws):
                    break
                cod_words = [w for w in ws if w["x1"] <= limite_codigo + 2]
                resto = [w for w in ws if w["x0"] >= limite_codigo]
                if not cod_words:
                    # línea de continuación: se suma a la descripción del renglón anterior
                    if filas and resto:
                        extra = " ".join(
                            w["text"] for w in resto
                            if not (hdr_cant and w["x0"] >= hdr_cant["x0"] - 15)
                        )
                        filas[-1]["Descripción"] = (filas[-1]["Descripción"] + " " + extra).strip()
                    continue
                codigo = "".join(w["text"] for w in cod_words)
                desc_words, cant = [], ""
                for w in resto:
                    if hdr_cant and w["x0"] >= hdr_cant["x0"] - 15:
                        if not cant and re.fullmatch(r"[\d.,]+", w["text"]):
                            cant = w["text"]
                    else:
                        desc_words.append(w["text"])
                filas.append(
                    {"Código": codigo, "Descripción": " ".join(desc_words), "Cantidad": cant}
                )

    m = re.search(r"Nro\.?\s*Pedido:\s*(\S+)", texto_total)
    if m:
        info["pedido"] = m.group(1)
    m = re.search(r"Cliente:\s*(.+)", texto_total)
    if m:
        info["cliente"] = m.group(1).strip()
    return filas, info


def leer_codigos_excel(file_bytes: bytes, nombre: str, columna: int = 0, hoja=0) -> list[str]:
    """Lee la columna indicada (0 = primera) de un Excel/CSV como texto."""
    nombre = nombre.lower()
    if nombre.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes), header=None, dtype=str, sep=None, engine="python")
    else:
        df = pd.read_excel(io.BytesIO(file_bytes), header=None, dtype=str, sheet_name=hoja)
    if columna >= df.shape[1]:
        return []
    return [str(v) for v in df.iloc[:, columna].dropna().tolist() if str(v).strip()]


def hojas_excel(file_bytes: bytes, nombre: str) -> list[str]:
    if nombre.lower().endswith(".csv"):
        return []
    return pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names


def comparar(filas_boleta: list[dict], codigos_excel: list[str], ignorar_simbolos=False) -> pd.DataFrame:
    conjunto = {normalizar(c, ignorar_simbolos) for c in codigos_excel}
    conjunto.discard("")
    df = pd.DataFrame(filas_boleta, columns=["Código", "Descripción", "Cantidad"])
    df["Está en Excel"] = df["Código"].map(lambda c: normalizar(c, ignorar_simbolos) in conjunto)
    return df
