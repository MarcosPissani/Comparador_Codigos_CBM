import io

import pandas as pd
import streamlit as st

from comparador import comparar, extraer_codigos_boleta, hojas_excel, leer_codigos_excel

st.set_page_config(page_title="Comparador de códigos", page_icon="🔎", layout="wide")
st.title("🔎 Comparador de códigos")
st.caption("Subí el Excel una vez y después todas las boletas (PDF) que quieras.")

# ---------- Excel ----------
with st.sidebar:
    st.header("1. Excel de referencia")
    excel = st.file_uploader("Excel o CSV", type=["xlsx", "xlsm", "xls", "csv"])
    hoja, columna = 0, 1
    if excel is not None:
        hojas = hojas_excel(excel.getvalue(), excel.name)
        if len(hojas) > 1:
            hoja = st.selectbox("Hoja", hojas)
    columna = st.number_input("Columna de códigos (1 = A)", min_value=1, value=1, step=1)
    st.header("Opciones")
    ignorar = st.checkbox(
        "Ignorar guiones, puntos y símbolos",
        value=False,
        help="Si está activo, 'FFF103113F--' coincide con 'FFF103113F'.",
    )

if excel is None:
    st.info("👈 Primero subí el Excel con los códigos en la columna A.")
    st.stop()

try:
    codigos_excel = leer_codigos_excel(excel.getvalue(), excel.name, int(columna) - 1, hoja)
except Exception as e:
    st.error(f"No pude leer el Excel: {e}")
    st.stop()

st.sidebar.success(f"{len(codigos_excel)} códigos cargados del Excel")

# ---------- Boletas ----------
st.header("2. Boletas")
boletas = st.file_uploader("Boletas en PDF (podés subir varias)", type=["pdf"], accept_multiple_files=True)
if not boletas:
    st.stop()

todos = []
for b in boletas:
    try:
        filas, info = extraer_codigos_boleta(b.getvalue())
    except Exception as e:
        st.error(f"{b.name}: no se pudo leer ({e})")
        continue
    titulo = f"Pedido {info['pedido']}" if info["pedido"] else b.name
    if not filas:
        st.warning(f"{titulo}: no encontré códigos en la boleta.")
        continue

    df = comparar(filas, codigos_excel, ignorar)
    faltan = int((~df["Está en Excel"]).sum())
    icono = "✅" if faltan == 0 else "❌"

    with st.expander(
        f"{icono} {titulo} — {len(df) - faltan}/{len(df)} encontrados"
        + (f" · {faltan} NO están" if faltan else ""),
        expanded=len(boletas) == 1 or faltan > 0,
    ):
        if info["cliente"]:
            st.caption(f"Cliente: {info['cliente']}")
        if faltan:
            st.error("No están en el Excel: " + ", ".join(df.loc[~df["Está en Excel"], "Código"]))
        else:
            st.success("Todos los códigos de esta boleta están en el Excel.")

        vista = df.copy()
        vista["Está en Excel"] = vista["Está en Excel"].map({True: "✅ Sí", False: "❌ No"})
        st.dataframe(
            vista.style.apply(
                lambda r: ["background-color: #ffd6d6" if "No" in r["Está en Excel"] else ""] * len(r),
                axis=1,
            ),
            hide_index=True,
            use_container_width=True,
        )

    df.insert(0, "Boleta", titulo)
    todos.append(df)

# ---------- Descarga ----------
if todos:
    res = pd.concat(todos, ignore_index=True)
    res["Está en Excel"] = res["Está en Excel"].map({True: "Sí", False: "No"})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        res.to_excel(w, index=False, sheet_name="Resultado")
        res[res["Está en Excel"] == "No"].to_excel(w, index=False, sheet_name="Faltantes")
    st.download_button(
        "⬇️ Descargar resultado (Excel)",
        buf.getvalue(),
        file_name="resultado_comparacion.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
