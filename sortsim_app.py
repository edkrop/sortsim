# -*- coding: utf-8 -*-
"""
Nombre del script: sortsim_app.py

Autor: Eduardo Kropnick

Fecha: 2026-05-22

Versión: 1.0

Este script simula la clasificación por estado de uso de billetes utilizando un
juego de umbrales y una lógica de clasificación por estado de uso guardados en
las hojas 'Thresholds' y 'Sorting Logic' de un fichero Excel.

Los datos de los billetes para llevar a cabo la simulación tienen que estar
guardados en uno o varios ficheros CSV que han de tener, como mínimo, las
columnas correspondientes a las propiedades utilizadas en la simulación. 

El script compara, para cada propiedad incluida en la simulación, los valores
de cada billete con los corresondientes umbrales, generando diversas tablas de
análisis de las tasas y causas de no-aptitud. Los resultados de las simulaciones
se pueden descargar en un fichero Excel en el equipo del usuario.

Para lanzar la app, abre un terminal, activa el environment, sitúate en la
carpeta donde está la app y ejecuta:

> streamlit run sortsim_app.py

o:

> python -m streamlit run sortsim_app.py

Para parar la aplicación, en la terminal:

> Ctrl + C
"""

import streamlit as st
import numpy as np
import pandas as pd
import os
from io import BytesIO
from datetime import datetime
from pathlib import Path

# ---------------------------
# Config
# ---------------------------
HOJA_UMBRALES = "Thresholds"
HOJA_LOGICA = "Sorting Logic"
COLUMNA_PROPIEDADES = "Machine_Property"
COLUMNA_DIRECCION = "Unfit_If"

DENOMINACIONES = ["5 ES2", "10 ES2", "20 ES2", "50 ES2", "100 ES2", "200 ES2"]
COLUMNA_DENOM = ['DenomId', 'Denom']
COLUMNA_CALIDAD = ['QualityId','Quality']
CALIDADES_VALIDAS = ['Fit ES2', 'Unfit ES2']

DECIMAL_CSV = "."

# ---------------------------
# Miles ',' - decimales '.'
# ---------------------------
def fmt_int(n: int) -> str:
    # Miles con coma SIEMPRE
    return f"{int(n):,}"

def fmt_pct_from_ratio(ratio: float) -> str:
    # Porcentaje con 2 decimales y punto decimal SIEMPRE
    return f"{float(ratio):.2%}"

# ---------------------------
# Funciones cálculo
# ---------------------------
def safe_div(a, b, ndigits=4):
    return round(a / b, ndigits) if b else 0.0

def safe_pct(a, b, ndigits=2):
    return round(100 * a / b, ndigits) if b else 0.0

def build_results_workbook_bytes(
    deno_col: str,
    samples_sizes_df: pd.DataFrame,
    unfit_rates_df: pd.DataFrame,
    unfit_bn_per_criteria_df: pd.DataFrame,
    unfit_bn_per_property_df: pd.DataFrame,
    unfit_reasons_analysis_df: pd.DataFrame,
    thresholds_df: pd.DataFrame,
    logica_df: pd.DataFrame,
):
    output = BytesIO()
    filename = f"{deno_col}_{datetime.now().strftime('%Y-%m-%d-%H-%M-%S')}.xlsx"
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        samples_sizes_df.to_excel(writer, sheet_name="Samples Sizes", index=False)
        unfit_rates_df.to_excel(writer, sheet_name="Unfit Rates", index=False)
        unfit_bn_per_criteria_df.to_excel(writer, sheet_name="Unfit BN per Criteria", index=False)
        unfit_bn_per_property_df.to_excel(writer, sheet_name="Unfit BN per Property", index=False)
        unfit_reasons_analysis_df.to_excel(writer, sheet_name="Unfit Reasons Analysis", index=False)
        thresholds_df.to_excel(writer, sheet_name="Thresholds", index=False)
        logica_df.to_excel(writer, sheet_name="Sorting Logic", index=False)

    output.seek(0)
    return filename, output.getvalue()

def run_simulation(settings_bytes: bytes, deno: str, csv_files, separador_csv):
    deno_col = deno.replace(" ", "")  # "5ES2", ...

    # --- Leer settings
    thresholds = pd.read_excel(BytesIO(settings_bytes), sheet_name=HOJA_UMBRALES, engine="openpyxl")
    logica_df = pd.read_excel(BytesIO(settings_bytes), sheet_name=HOJA_LOGICA, engine="openpyxl")

    # --- Validaciones mínimas
    required_thr_cols = {COLUMNA_PROPIEDADES, COLUMNA_DIRECCION, deno_col}
    if not required_thr_cols.issubset(set(thresholds.columns)):
        faltan = required_thr_cols - set(thresholds.columns)
        raise ValueError(f"In the sheet '{HOJA_UMBRALES}' the following column(s) are missing: {faltan}")

    if COLUMNA_PROPIEDADES not in logica_df.columns:
        raise ValueError(f"In the sheet '{HOJA_LOGICA}' the following column is missing '{COLUMNA_PROPIEDADES}'")

    # --- Series indexadas por propiedad
    thr_series_all = thresholds.set_index(COLUMNA_PROPIEDADES)[deno_col]
    dir_series_all = thresholds.set_index(COLUMNA_PROPIEDADES)[COLUMNA_DIRECCION].astype(str)

    # --- Propiedades activas (evita placeholders 0 / NaN)
    activa = thr_series_all.notna() & (thr_series_all != 0)
    propiedades = thr_series_all.index[activa].tolist()
    umbrales = thr_series_all.loc[activa].astype(float).to_numpy()
    direccion = dir_series_all.loc[activa].str.upper().to_numpy()

    if len(propiedades) == 0:
        raise ValueError(f"No hay propiedades activas (umbrales != 0 y no nulos) para {deno_col}.")

    # --- Alinear Sorting Logic con el orden de 'propiedades'
    fitness_criteria = logica_df.columns[1:].tolist()
    logica2 = (
        logica_df.set_index(COLUMNA_PROPIEDADES)
                 .reindex(propiedades)
                 .fillna(0)
    )
    m2 = logica2[fitness_criteria].to_numpy(dtype=int)

    # --- Acumuladores globales
    total_valid = 0
    total_unfit = 0

    unfit_bn_per_property = np.zeros(len(propiedades), dtype=int)
    unfit_bn_per_criteria = np.zeros(len(fitness_criteria), dtype=int)
    unfit_reasons_per_bn = []

    # --- Por muestra (en orden de subida)
    sample_names = [Path(f.name).name for f in csv_files]
    sample_sizes = [0] * len(csv_files)
    sample_so = [0] * len(csv_files)
    sample_sd = [0] * len(csv_files)
    sample_do = [0] * len(csv_files)

    # --- Logs
    skipped = []      # (file, reason)
    dropped_nan = []  # (file, dropped_count)

    progress = st.progress(0)
    for i, up in enumerate(csv_files):
        progress.progress(int((i / max(len(csv_files), 1)) * 100))

        data = up.getvalue()
        try:
            df = pd.read_csv(BytesIO(data), sep=separador_csv, decimal=DECIMAL_CSV, low_memory=False)
        except Exception as e:
            skipped.append((up.name, f"Error reading CSV: {e}"))
            continue

        missing = set(propiedades) - set(df.columns)
        if missing:
            skipped.append((up.name, f"Missing properties: {sorted(list(missing))[:10]}{'...' if len(missing) > 10 else ''}"))
            continue

        # Filtrar denominación y calidad si existen.
        col_deno = next((x for x in COLUMNA_DENOM if x in df.columns), None)
        if col_deno != None:
            df = df[df[col_deno] == deno]
        col_cal = next((x for x in COLUMNA_CALIDAD if x in df.columns), None)
        if col_cal != None:
            df = df[df[col_cal].isin(CALIDADES_VALIDAS)]

        # Solo columnas de propiedades        
        df = df[propiedades]

        # EXCLUIR NaN
        before = len(df)
        df = df.dropna(subset=propiedades)
        dropped = before - len(df)
        if dropped > 0:
            dropped_nan.append((up.name, dropped))

        if len(df) == 0:
            skipped.append((up.name, "No valid banknotes remain after filtering by denomination and removing Rejects and NaN"))
            continue

        sample_sizes[i] = int(len(df))
        total_valid += int(len(df))

        vals = df.to_numpy(dtype=float)

        dirA = (direccion == "A")
        m1 = np.zeros_like(vals, dtype=int)
        if dirA.any():
            m1[:, dirA] = (vals[:, dirA] > umbrales[dirA]).astype(int)
        if (~dirA).any():
            m1[:, ~dirA] = (vals[:, ~dirA] < umbrales[~dirA]).astype(int)

        unfit_mask = np.any(m1 == 1, axis=1)
        this_unfit = int(np.sum(unfit_mask))
        total_unfit += this_unfit

        unfit_bn_per_property += np.sum(m1, axis=0).astype(int)

        m3 = np.matmul(m1, m2)
        unfit_bn_per_criteria += np.sum(m3 != 0, axis=0).astype(int)

        idx_nonzero = [np.flatnonzero(row) for row in m3]
        razones = [
            "F" if len(ix) == 0 else " + ".join(np.array(fitness_criteria)[ix])
            for ix in idx_nonzero
        ]
        urpbn = [x for x in razones if x != "F"]
        unfit_reasons_per_bn.extend(urpbn)

        spbn = [
            "Soil only" if x in ("Soil", "Soil + Stains")
            else "Soil + Defects" if x.startswith("Soil + ")
            else "Defects only"
            for x in urpbn
        ]
        sample_so[i] = spbn.count("Soil only")
        sample_sd[i] = spbn.count("Soil + Defects")
        sample_do[i] = spbn.count("Defects only")

    progress.progress(100)

    denom_unfit_for_prev = total_unfit if total_unfit > 0 else 1

    unfit_bn_per_property_df = pd.DataFrame({
        "Fitness property": propiedades,
        "Nr. of unfit banknotes": unfit_bn_per_property.tolist(),
        "Prevalence (unfit ES2 notes)": [round(x / denom_unfit_for_prev, 6) for x in unfit_bn_per_property.tolist()],
        "Prevalence (total ES2 notes)": [round(x / total_valid, 6) for x in unfit_bn_per_property.tolist()] if total_valid else [0.0]*len(propiedades),
    })

    samples_sizes_df = pd.DataFrame({
        "Sample ID": sample_names,
        "Size (Nr. of banknotes)": sample_sizes
    })

    unfit_rates_df = pd.DataFrame({
        "Sample ID": sample_names,
        "Soil only": [safe_div(x, y, 4) for x, y in zip(sample_so, sample_sizes)],
        "Soil and Defect(s)": [safe_div(x, y, 4) for x, y in zip(sample_sd, sample_sizes)],
        "Defect(s) only": [safe_div(x, y, 4) for x, y in zip(sample_do, sample_sizes)],
        "Total unfit": [safe_div(x1 + x2 + x3, y, 4) for x1, x2, x3, y in zip(sample_so, sample_sd, sample_do, sample_sizes)],
    })

    unfit_bn_per_criteria_df = pd.DataFrame({
        "Fitness criteria": fitness_criteria,
        "Nr. of unfit events": unfit_bn_per_criteria.tolist()
    })

    if len(unfit_reasons_per_bn) > 0:
        unfit_reasons_analysis_df = (
            pd.Series(unfit_reasons_per_bn)
              .value_counts()
              .reset_index()
        )
        unfit_reasons_analysis_df.columns = ["Unfit reasons", "Nr. of banknotes"]
    else:
        unfit_reasons_analysis_df = pd.DataFrame(columns=["Unfit reasons", "Nr. of banknotes"])

    filename, excel_bytes = build_results_workbook_bytes(
        deno_col=deno_col,
        samples_sizes_df=samples_sizes_df,
        unfit_rates_df=unfit_rates_df,
        unfit_bn_per_criteria_df=unfit_bn_per_criteria_df,
        unfit_bn_per_property_df=unfit_bn_per_property_df,
        unfit_reasons_analysis_df=unfit_reasons_analysis_df,
        thresholds_df=thresholds,
        logica_df=logica_df
    )

    return {
        "deno_col": deno_col,
        "total_valid": total_valid,
        "total_unfit": total_unfit,
        "unfit_rate_pct": safe_pct(total_unfit, total_valid, 2),
        "unfit_bn_per_property_df": unfit_bn_per_property_df,
        "excel_filename": filename,
        "excel_bytes": excel_bytes,
        "skipped": skipped,
        "dropped_nan": dropped_nan,
        "samples_sizes_df": samples_sizes_df,
    }

def reset_simulation():
    """
    Resetea widgets:
    - vacía settings y CSV cambiando keys (método fiable para file_uploader)
    - limpia resultados
    """
    st.session_state["uploader_ver"] = st.session_state.get("uploader_ver", 0) + 1  # fuerza reset uploaders
    st.session_state["last_result"] = None

# ---------------------------
# Streamlit User Interface
# ---------------------------
st.set_page_config(page_title="Sorting Simulator", layout="wide")
st.title("Sorting Simulator — Python (Streamlit) version")
st.caption("Fitness sorting simulation using a set of thresholds.")

# Estado inicial
if "uploader_ver" not in st.session_state:
    st.session_state["uploader_ver"] = 0
if "last_result" not in st.session_state:
    st.session_state["last_result"] = None
if "deno_select" not in st.session_state:
    st.session_state["deno_select"] = DENOMINACIONES[0]

with st.sidebar:
    st.header("Input data")

    deno = st.selectbox(
        "Select the denomination:",
        DENOMINACIONES,
        index=DENOMINACIONES.index(st.session_state["deno_select"]),
        key="deno_select"
    )

    # Keys dependientes de uploader_ver para poder "vaciar" el widget al resetear 【2-fb7b99】
    settings_key = f"settings_uploader_{st.session_state['uploader_ver']}"
    csv_key = f"csv_uploader_{st.session_state['uploader_ver']}"

    settings = st.file_uploader(
        "Select an Excel settings file:",
        type=["xlsx"],
        accept_multiple_files=False,
        key=settings_key
    )

    csv_files = st.file_uploader(
        "Select the CSV file(s) with the banknotes' data:",
        type=["csv"],
        accept_multiple_files=True,
        key=csv_key
    )
    
    
    use_semicolon = st.checkbox(
        "Use ';' as separator in the CSV files.",
        value=True
    )
    separador_csv = ";" if use_semicolon else ","

    ejecutar = st.button("Run simulation", type="primary", width='stretch')

    reset = st.button("Reset (new simulation)", type="secondary", width='stretch')

    salir = st.button("Exit", type="secondary", width='stretch')

st.markdown("### Simulation's results")

st.caption(f"Current CSV separator: '{separador_csv}'")

# Ejecutar
if ejecutar:
    if settings is None:
        st.error("Upload the Excel settings file.")
        st.stop()
    if not csv_files:
        st.error("Upload at least one CSV file with banknotes' data.")
        st.stop()

    try:
        res = run_simulation(settings.getvalue(), deno, csv_files, separador_csv)
        st.session_state["last_result"] = res
    except Exception as e:
        st.exception(e)
        st.stop()

# Mostrar el último resultado (persistente hasta reset)
res = st.session_state.get("last_result")

if res:
    # Avisos
    if res["dropped_nan"]:
        with st.expander("NaN dropped banknotes (detail):", expanded=False):
            for fname, dcnt in res["dropped_nan"]:
                st.write(f"• {fname}: {fmt_int(dcnt)} NaN dropped banknotes")

    if res["skipped"]:
        with st.expander("Skipped CSV files (detail):", expanded=False):
            for fname, reason in res["skipped"]:
                st.write(f"• {fname}: {reason}")

    # Métricas con separador de miles según locale
    c1, c2, c3 = st.columns(3)
    c1.metric("Valid banknotes:", fmt_int(res["total_valid"]))
    c2.metric("Unfit banknotes:", fmt_int(res["total_unfit"]))
    c3.metric("Unfit rate:", f"{res['unfit_rate_pct']:.2f} %")

    # Tablas formateadas SOLO para visualización
    st.markdown("#### Unfit banknotes per fitness property")
    display_unfit = res["unfit_bn_per_property_df"].copy() # miles
    display_unfit["Nr. of unfit banknotes"] = display_unfit["Nr. of unfit banknotes"].apply(fmt_int) # porcentajes (ratio->%)
    display_unfit["Prevalence (unfit ES2 notes)"] = display_unfit["Prevalence (unfit ES2 notes)"].apply(fmt_pct_from_ratio)
    display_unfit["Prevalence (total ES2 notes)"] = display_unfit["Prevalence (total ES2 notes)"].apply(fmt_pct_from_ratio)
    st.dataframe(display_unfit, width='content', height='content')
    
    st.markdown("#### Samples' sizes (valid banknotes)")
    display_sizes = res["samples_sizes_df"].copy()
    display_sizes["Size (Nr. of banknotes)"] = display_sizes["Size (Nr. of banknotes)"].apply(fmt_int)
    st.dataframe(display_sizes, width='content', height='content')

    # Descarga Excel (datos numéricos originales, no el display_df)
    st.download_button(
        label="Download results in an Excel file",
        data=res["excel_bytes"],
        file_name=res["excel_filename"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width='content'
    )

if salir:
    st.write("Closing...")
    os._exit(0)

if reset:
    reset_simulation()
    st.rerun()
