"""Aplicación educativa trazable. Los datos y fórmulas provienen del Excel fuente."""

from __future__ import annotations

import math
from pathlib import Path

import openpyxl
import streamlit as st


AVISO = (
    "Herramienta educativa. No apta para diseño estructural. "
    "Los valores deben verificarse contra la Norma E.060 vigente."
)


def archivo_fuente() -> Path:
    archivos = sorted(Path(__file__).parent.glob("E060_Acero_*.xlsx"))
    if not archivos:
        raise FileNotFoundError("No se encontró E060_Acero_[MI_NOMBRE].xlsx junto a app.py.")
    return archivos[0]


def cargar_fuente(ruta: Path | None = None) -> dict:
    """Lee el libro sin incorporar parámetros normativos en el programa."""
    ruta = ruta or archivo_fuente()
    libro = openpyxl.load_workbook(ruta, data_only=False)
    entradas = libro["ENTRADAS"]
    parametros = {
        fila[1].value: fila[2].value
        for fila in entradas.iter_rows(min_row=5, max_col=6)
        if fila[1].value
    }
    calculos = libro["CALCULOS"]
    resultados = {
        fila[1].value: {
            "concepto": fila[0].value,
            "formula": fila[2].value,
            "unidad": fila[3].value,
            "capa": fila[4].value,
            "referencia": fila[5].value,
        }
        for fila in calculos.iter_rows(min_row=5, max_col=7)
        if fila[1].value
    }
    barras = libro["BARRAS"]
    opciones = [barras.cell(row, 1).value for row in range(5, barras.max_row + 1)]
    return {"libro": libro, "parametros": parametros, "resultados": resultados, "barras": opciones}


def numero(valor) -> bool:
    return isinstance(valor, (int, float)) and not isinstance(valor, bool)


def calcular(datos: dict, barra: str) -> dict:
    """Aplica las fórmulas de CALCULOS usando exclusivamente parámetros de ENTRADAS."""
    p = datos["parametros"]
    db = p.get("db") if barra == p.get("Ø comercial") else "NO VERIFICADO"
    if not numero(db):
        return {clave: "NO VERIFICADO" for clave in datos["resultados"]} | {
            "db": "NO VERIFICADO", "area": "NO VERIFICADO", "perimetro": "NO VERIFICADO", "D": "NO VERIFICADO"
        }

    valor = {
        "db": db,
        "area": math.pi * db**2 / p["k_area"],
        "perimetro": math.pi * db,
        "ext90": db * p["k90"],
        "ext135": db * p["k135"],
        "ext180": max(db * p["k180"], p["m180"]),
        "D": db * p["kD"],
    }
    valor["ld"] = max(
        p["fy"] * p["ψt"] * p["ψe"] * p["ψs"] / (p["c_ld"] * p["λ"] * math.sqrt(p["f'c"]))
        * db / ((p["cb"] + p["Ktr"]) / db),
        p["ld_min"],
    )
    valor["ldc"] = max(
        p["c_dc1"] * p["fy"] / math.sqrt(p["f'c"]) * db,
        p["c_dc2"] * p["fy"] * db,
        p["ldc_min"],
    )
    valor["ldg"] = max(
        p["c_dg"] * p["λ"] / p["ψe"] * p["fy"] / math.sqrt(p["f'c"]) * db,
        min(p["dg_db"] * db, p["dg_min"]),
    )
    valor["lap_A"] = max(valor["ld"] * p["k_A"], p["lap_min"])
    valor["lap_B"] = max(valor["ld"] * p["k_B"], p["lap_min"])
    base = max(p["k_c_low"] * p["fy"] * db, p["lapc_min"]) if p["fy"] <= p["fy_lim"] else max((p["k_c_high"] * p["fy"] - p["c_c_high"]) * db, p["lapc_min"])
    valor["lap_c"] = base * (p["k_fc_low"] if p["f'c"] < p["fc_lap_lim"] else 1)
    return valor


def color_estado(estado: str) -> str:
    return {"VERIFICADO": "#16803c", "DERIVADO": "#a16207", "NO VERIFICADO": "#b91c1c"}.get(estado, "#475569")


def tarjeta(nombre: str, valor, unidad: str, formula: str, referencia: str, estado: str) -> None:
    texto = "NO VERIFICADO" if valor == "NO VERIFICADO" else f"{valor:,.2f} {unidad}"
    st.markdown(
        f"<div style='border-left:8px solid {color_estado(estado)};padding:0.8rem 1rem;margin:.55rem 0;background:#f8fafc'>"
        f"<b>{nombre}</b><br><span style='font-size:1.35rem;color:{color_estado(estado)}'><b>{texto}</b></span><br>"
        f"<small><b>Fórmula:</b> <code>{formula}</code><br><b>Unidades:</b> {unidad}<br>"
        f"<b>Referencia normativa:</b> {referencia}<br><b>Semáforo:</b> {estado}</small></div>",
        unsafe_allow_html=True,
    )


def interfaz() -> None:
    st.set_page_config(page_title="E060 Acero — Manuel", layout="wide")
    st.markdown("<style>.aviso{position:sticky;top:0;z-index:999;background:#7f1d1d;color:white;padding:12px;font-weight:700;border-radius:6px}</style>", unsafe_allow_html=True)
    st.markdown(f"<div class='aviso'>{AVISO}</div>", unsafe_allow_html=True)
    datos = cargar_fuente()
    st.title("E060 Acero — Manuel")
    tab_calculo, tab_lamina = st.tabs(["Resultados trazables", "Lámina técnica"])
    with tab_calculo:
        izquierda, derecha = st.columns(2)
        with izquierda:
            barra = st.selectbox("Diámetro comercial de barra", datos["barras"])
        with derecha:
            ganchos = [k for k in ("ext90", "ext135", "ext180") if k in datos["resultados"]]
            gancho = st.selectbox("Tipo de gancho", ganchos, format_func=lambda k: datos["resultados"][k]["concepto"])
        valores = calcular(datos, barra)
        estado_dimension = "DERIVADO" if valores["db"] != "NO VERIFICADO" else "NO VERIFICADO"
        barra_sheet = datos["libro"]["BARRAS"]
        tarjeta("Diámetro nominal", valores["db"], "mm", barra_sheet["B5"].value, barra_sheet["E5"].value, estado_dimension)
        tarjeta(datos["resultados"][gancho]["concepto"], valores[gancho], datos["resultados"][gancho]["unidad"], datos["resultados"][gancho]["formula"], datos["resultados"][gancho]["referencia"], estado_dimension)
        for clave in ("D", "ld", "ldc", "ldg", "lap_A", "lap_B", "lap_c"):
            meta = datos["resultados"][clave]
            estado = "DERIVADO" if valores[clave] != "NO VERIFICADO" else "NO VERIFICADO"
            tarjeta(meta["concepto"], valores[clave], meta["unidad"], meta["formula"], meta["referencia"], estado)
    with tab_lamina:
        st.subheader("Lámina técnica — trazabilidad del Excel fuente")
        st.caption("La lámina reproduce las fórmulas, fuentes y estados que alimentan los resultados; no sustituye una verificación de diseño.")
        fuentes = datos["libro"]["FUENTES"]
        filas = list(fuentes.iter_rows(min_row=3, values_only=True))
        st.dataframe(
            [dict(zip(filas[0], fila)) for fila in filas[1:]],
            hide_index=True,
            use_container_width=True,
        )
        st.subheader("Fórmulas de la hoja CALCULOS")
        st.dataframe([
            {"Concepto": meta["concepto"], "Fórmula del Excel": meta["formula"], "Referencia": meta["referencia"]}
            for meta in datos["resultados"].values()
        ], hide_index=True, use_container_width=True)


if __name__ == "__main__":
    interfaz()
