import os
from pathlib import Path
import re
import unicodedata

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st

# ============================================================
# CONFIGURACIÓN GENERAL
# ============================================================
st.set_page_config(
    page_title="Demografía Cundinamarca 2024",
    page_icon="📊",
    layout="wide"
)

st.markdown("""
<style>
/* Tarjetas visibles en modo claro y modo oscuro */
.interpretacion-card {
    border-left: 7px solid #22C55E;
    padding: 1.3rem 1.5rem;
    background-color: #123524;
    color: #D1FAE5;
    border-radius: 0.7rem;
    margin: 1rem 0 1.4rem 0;
    box-shadow: 0 3px 10px rgba(0,0,0,0.30);
    line-height: 1.75;
    font-size: 1.03rem;
}

.interpretacion-card strong {
    color: #FFFFFF !important;
    font-size: 1.15rem;
    font-weight: 800;
}

.formula-card {
    border-left: 7px solid #10B981;
    padding: 1.3rem 1.5rem;
    background-color: #0F2F24;
    color: #D1FAE5;
    border-radius: 0.7rem;
    margin: 1rem 0 1.4rem 0;
    box-shadow: 0 3px 10px rgba(0,0,0,0.28);
    line-height: 1.7;
}

.formula-card h4 {
    color: #FFFFFF !important;
    margin-bottom: 0.7rem;
    font-size: 1.25rem;
    font-weight: 800;
}

.formula-card p,
.formula-card li {
    color: #D1FAE5 !important;
    font-size: 1.02rem;
}

.tabla-explicacion {
    border-left: 5px solid #16A34A;
    padding: 0.9rem 1rem;
    background-color: #F0FDF4;
    color: #111827;
    border-radius: 0.4rem;
    margin: 0.8rem 0 1.2rem 0;
    line-height: 1.6;
}

.tabla-explicacion strong {
    color: #14532D;
}
</style>
""", unsafe_allow_html=True)

from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent

# ============================
# RUTAS RELATIVAS DEL PROYECTO
# ============================

RUTA_EXCEL_MORTALIDAD = (
    BASE_DIR
    / "Demografia"
    / "Mortalidad"
    / "Taller_Mortalidad_I.xlsx"
)

RUTA_EXCEL_FECUNDIDAD = (
    BASE_DIR
    / "Demografia"
    / "Fecundidad"
    / "Actividad I_Fecundidad_Cundinamarca_Lina_Maria_Galvis_Barragan.xlsx"
)

RUTA_CSV_MIGRACION = (
    BASE_DIR
    / "Demografia"
    / "Migracion"
    / "cundinamarca_poblacion_area_2024_dane.csv"
)

RUTA_IMG_MIG_DN_2018 = (
    BASE_DIR
    / "Demografia"
    / "Migracion"
    / "Migracion_Dpto_Nacimiento_2018.png"
)

RUTA_IMG_MIG_FF_2018 = (
    BASE_DIR
    / "Demografia"
    / "Migracion"
    / "Migracion_fecha_fija_2018.png"
)

RUTA_IMG_MIG_DN_2005 = (
    BASE_DIR
    / "Demografia"
    / "Migracion"
    / "Migracion_Dpto_Nacimiento_2005.png"
)

RUTA_IMG_MIG_FF_2005 = (
    BASE_DIR
    / "Demografia"
    / "Migracion"
    / "Migracion_fecha_fija_2005.png"
)

# ============================================================
# FUNCIONES AUXILIARES
# ============================================================
def normalizar_texto(valor) -> str:
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    texto = re.sub(r"\s+", " ", texto)
    return texto.lower().strip()


def texto_limpio(valor) -> str:
    if pd.isna(valor):
        return ""
    return re.sub(r"\s+", " ", str(valor).strip())


def a_numero(serie):
    return pd.to_numeric(serie, errors="coerce")


def buscar_filas(df: pd.DataFrame, texto: str) -> list[int]:
    objetivo = normalizar_texto(texto)
    filas = []
    for idx, row in df.iterrows():
        valores = [normalizar_texto(v) for v in row.tolist()]
        if any(objetivo in v for v in valores):
            filas.append(idx)
    return filas


def buscar_celda(df: pd.DataFrame, texto: str):
    objetivo = normalizar_texto(texto)
    for r in range(df.shape[0]):
        for c in range(df.shape[1]):
            if objetivo in normalizar_texto(df.iat[r, c]):
                return r, c
    return None, None


def columnas_excel(n: int) -> list[str]:
    nombres = []
    for i in range(n):
        q = i
        nombre = ""
        while True:
            q, rem = divmod(q, 26)
            nombre = chr(65 + rem) + nombre
            if q == 0:
                break
            q -= 1
        nombres.append(nombre)
    return nombres


def formatear_numero(x, decimales=2):
    if pd.isna(x):
        return "N/D"
    return f"{float(x):,.{decimales}f}"


def formatear_entero(x):
    if pd.isna(x):
        return "N/D"
    return f"{int(round(float(x))):,}".replace(",", ".")


def formatear_porcentaje(x):
    if pd.isna(x):
        return "N/D"
    return f"{float(x) * 100:.2f}%"


def resolver_ruta(ruta: Path, nombre_modulo: str) -> str:
    if ruta.exists():
        return str(ruta)

    st.error(
        f"No se encontró el archivo de {nombre_modulo}. "
        f"Verifica que esté en la ruta esperada dentro del proyecto."
    )
    st.code(str(ruta))
    st.stop()


def limpiar_tabla_para_mostrar(df: pd.DataFrame) -> pd.DataFrame:
    salida = df.copy()
    salida = salida.dropna(how="all")
    salida = salida.dropna(axis=1, how="all")
    salida.columns = columnas_excel(salida.shape[1])
    return salida


# ============================================================
# CARGA DEL EXCEL
# ============================================================
@st.cache_data(show_spinner=False)
def cargar_hojas_excel(path: str) -> dict[str, pd.DataFrame]:
    return pd.read_excel(path, sheet_name=None, header=None, engine="openpyxl")


# ============================================================
# PARSEO DE HOJAS
# ============================================================
def parse_tbm(hojas: dict[str, pd.DataFrame]) -> pd.DataFrame:
    raw = hojas.get("TBM_Dpto 2024")
    if raw is None:
        return pd.DataFrame(columns=["Indicador", "Hombres", "Mujeres", "Total"])

    fila_header = None
    for i in range(raw.shape[0]):
        fila = [normalizar_texto(x) for x in raw.iloc[i].tolist()]
        if "hombres" in fila and any("mujeres" in x for x in fila) and "total" in fila:
            fila_header = i
            break

    if fila_header is None:
        return pd.DataFrame(columns=["Indicador", "Hombres", "Mujeres", "Total"])

    datos = raw.iloc[fila_header + 1:fila_header + 4, 0:4].copy()
    datos.columns = ["Indicador", "Hombres", "Mujeres", "Total"]
    datos = datos[datos["Indicador"].notna()]
    for col in ["Hombres", "Mujeres", "Total"]:
        datos[col] = a_numero(datos[col])
    return datos.reset_index(drop=True)


def parse_tem_eys(hojas: dict[str, pd.DataFrame]):
    raw = hojas.get("TEM_Dpto_EyS 2024")
    columnas = [
        "Edad_grupo", "PH", "DH", "mxH", "PM", "DM", "mxM",
        "PT", "DT", "mxT", "mxH_1000", "mxM_1000", "mxT_1000"
    ]
    if raw is None:
        return pd.DataFrame(columns=columnas), pd.DataFrame()

    nacimientos = pd.DataFrame()
    r_nac, c_nac = buscar_celda(raw, "Nacimientos")
    if r_nac is not None:
        try:
            nacimientos = pd.DataFrame({
                "Sexo": ["Hombres", "Mujeres", "Indeterminado", "Total"],
                "Nacimientos": [
                    raw.iat[r_nac + 2, c_nac],
                    raw.iat[r_nac + 2, c_nac + 1],
                    raw.iat[r_nac + 2, c_nac + 2],
                    raw.iat[r_nac + 2, c_nac + 3],
                ]
            })
            nacimientos["Nacimientos"] = a_numero(nacimientos["Nacimientos"])
        except Exception:
            nacimientos = pd.DataFrame()

    inicio = None
    fin = None
    for i in range(raw.shape[0]):
        val = texto_limpio(raw.iat[i, 1]) if raw.shape[1] > 1 else ""
        if val in ["0", "0.0"] or raw.iat[i, 1] == 0:
            inicio = i
            break

    if inicio is None:
        return pd.DataFrame(columns=columnas), nacimientos

    for i in range(inicio, raw.shape[0]):
        if "totales" in normalizar_texto(raw.iat[i, 1]):
            fin = i
            break
    if fin is None:
        fin = raw.shape[0]

    datos = raw.iloc[inicio:fin + 1, 1:14].copy()
    datos.columns = columnas
    for col in columnas[1:]:
        datos[col] = a_numero(datos[col])

    datos["Edad_grupo"] = datos["Edad_grupo"].apply(texto_limpio)
    datos = datos[datos["Edad_grupo"] != ""]
    return datos.reset_index(drop=True), nacimientos


def parse_tem_estandarizada(hojas: dict[str, pd.DataFrame]) -> tuple[pd.DataFrame, dict]:
    raw = hojas.get("TEM_Est_Directa")
    columnas = ["Edad_grupo", "Poblacion_estandar", "TEM_dp_1000", "MD"]
    if raw is None:
        return pd.DataFrame(columns=columnas), {"suma_md": np.nan, "suma_estandar": np.nan, "tme": np.nan}

    inicio = None
    for i in range(raw.shape[0]):
        valor = raw.iat[i, 0]
        if texto_limpio(valor) in ["0", "1", "2-4"] or valor == 0:
            inicio = i
            break
    if inicio is None:
        return pd.DataFrame(columns=columnas), {"suma_md": np.nan, "suma_estandar": np.nan, "tme": np.nan}

    datos = raw.iloc[inicio:, 0:4].copy()
    datos.columns = columnas
    datos = datos[datos["Edad_grupo"].notna()]
    datos["Edad_grupo"] = datos["Edad_grupo"].apply(texto_limpio)

    totales = datos[datos["Edad_grupo"].str.contains("Totales|Total", case=False, na=False)]
    datos = datos[~datos["Edad_grupo"].str.contains("Totales|Total", case=False, na=False)]

    for col in ["Poblacion_estandar", "TEM_dp_1000", "MD"]:
        datos[col] = a_numero(datos[col])

    suma_md = datos["MD"].sum()
    suma_estandar = datos["Poblacion_estandar"].sum()
    tme = (suma_md / suma_estandar) * 1000 if suma_estandar else np.nan

    if not totales.empty:
        total_md = pd.to_numeric(totales["MD"], errors="coerce").dropna()
        total_pop = pd.to_numeric(totales["Poblacion_estandar"], errors="coerce").dropna()
        if not total_md.empty:
            suma_md = float(total_md.iloc[0])
        if not total_pop.empty:
            suma_estandar = float(total_pop.iloc[0])
        if suma_estandar:
            tme = (suma_md / suma_estandar) * 1000

    return datos.reset_index(drop=True), {
        "suma_md": suma_md,
        "suma_estandar": suma_estandar,
        "tme": tme
    }


def extraer_tabla_tmi(raw: pd.DataFrame, ocurrencia_header: int = 0) -> pd.DataFrame:
    headers = []
    for i in range(raw.shape[0]):
        if normalizar_texto(raw.iat[i, 1]) == "edad":
            headers.append(i)
    if len(headers) <= ocurrencia_header:
        return pd.DataFrame(columns=["Edad", "Hombres", "Mujeres", "Indefinido", "Total", "Porcentaje", "Agregado"])

    h = headers[ocurrencia_header]
    datos = raw.iloc[h + 1:, 1:8].copy()
    datos.columns = ["Edad", "Hombres", "Mujeres", "Indefinido", "Total", "Porcentaje", "Agregado"]

    filas = []
    for _, row in datos.iterrows():
        edad = texto_limpio(row["Edad"])
        if edad == "":
            break
        filas.append(row)
        if "total mortalidad nacional" in normalizar_texto(edad):
            break

    salida = pd.DataFrame(filas, columns=datos.columns)
    for col in ["Hombres", "Mujeres", "Indefinido", "Total", "Porcentaje", "Agregado"]:
        salida[col] = a_numero(salida[col])
    salida["Edad"] = salida["Edad"].apply(texto_limpio)
    return salida.reset_index(drop=True)


def parse_tmi(hojas: dict[str, pd.DataFrame]) -> dict:
    raw = hojas.get("TMI_Dpto 2024")
    if raw is None:
        return {
            "detalle": pd.DataFrame(),
            "resumen": pd.DataFrame(),
            "metricas": pd.DataFrame(),
            "texto_excel": ""
        }

    detalle = extraer_tabla_tmi(raw, ocurrencia_header=0)
    resumen = extraer_tabla_tmi(raw, ocurrencia_header=1)

    metricas = []
    contador_tn = 0
    for r in range(raw.shape[0]):
        for c in range(raw.shape[1] - 1):
            etiqueta = normalizar_texto(raw.iat[r, c])
            if etiqueta == "tmi 2024":
                metricas.append({
                    "Indicador": "Tasa de Mortalidad Infantil",
                    "Etiqueta_excel": "TMI 2024",
                    "Valor": pd.to_numeric(raw.iat[r, c + 1], errors="coerce"),
                    "Unidad": "por 1.000 nacidos vivos"
                })
            elif etiqueta == "tn 2024":
                contador_tn += 1
                nombre = "Mortalidad de la niñez - base nacidos vivos" if contador_tn == 1 else "Mortalidad de la niñez - base población 0 a 4 años"
                unidad = "por 1.000 nacidos vivos" if contador_tn == 1 else "por 1.000 niños de 0 a 4 años"
                metricas.append({
                    "Indicador": nombre,
                    "Etiqueta_excel": "TN 2024",
                    "Valor": pd.to_numeric(raw.iat[r, c + 1], errors="coerce"),
                    "Unidad": unidad
                })

    metricas = pd.DataFrame(metricas)

    textos = []
    for r in range(raw.shape[0]):
        for c in range(raw.shape[1]):
            txt = texto_limpio(raw.iat[r, c])
            if len(txt) > 120:
                textos.append(txt)
    texto_excel = textos[0] if textos else ""

    return {
        "detalle": detalle,
        "resumen": resumen,
        "metricas": metricas,
        "texto_excel": texto_excel
    }


def extraer_tabla_causas_desde(raw: pd.DataFrame, fila_inicio: int, col_inicio: int, nombre: str) -> tuple[pd.DataFrame, float | None]:
    filas = []
    total = None
    for i in range(fila_inicio, raw.shape[0]):
        causa = texto_limpio(raw.iat[i, col_inicio]) if col_inicio < raw.shape[1] else ""
        if causa == "":
            if filas:
                break
            continue
        causa_norm = normalizar_texto(causa)
        if causa_norm.startswith("total defunciones"):
            if col_inicio + 1 < raw.shape[1]:
                total = pd.to_numeric(raw.iat[i, col_inicio + 1], errors="coerce")
            break
        if causa_norm.startswith("causas de mortalidad") or causa_norm.startswith("neonatal"):
            if filas:
                break
            continue
        if causa_norm.startswith("principales causas"):
            continue
        if col_inicio + 1 < raw.shape[1]:
            valor_total = pd.to_numeric(raw.iat[i, col_inicio + 1], errors="coerce")
        else:
            valor_total = np.nan
        if pd.isna(valor_total):
            continue
        porcentaje = pd.to_numeric(raw.iat[i, col_inicio + 2], errors="coerce") if col_inicio + 2 < raw.shape[1] else np.nan
        tasa = pd.to_numeric(raw.iat[i, col_inicio + 3], errors="coerce") if col_inicio + 3 < raw.shape[1] else np.nan
        filas.append({
            "Causa": causa,
            "Defunciones": valor_total,
            "Proporcion": porcentaje,
            "TMxCE_1000": tasa,
            "Seccion": nombre
        })
    return pd.DataFrame(filas), total


def parse_mxc(hojas: dict[str, pd.DataFrame]) -> dict:
    raw = hojas.get("MxC_Dpto_2024")
    if raw is None:
        return {"general": pd.DataFrame(), "secciones": {}, "totales": {}}

    secciones = {}
    totales = {}

    # 1. Causas generales: la fila del título también funciona como encabezado.
    r_general, c_general = buscar_celda(raw, "17 principales Causas de Mortalidad")
    if r_general is not None:
        general, total_general = extraer_tabla_causas_desde(raw, r_general + 1, c_general, "17 principales causas")
    else:
        general, total_general = pd.DataFrame(), None
    totales["17 principales causas"] = total_general

    # 2. Secciones por edad o momento del fallecimiento.
    titulos = [
        ("CAUSAS DE MORTALIDAD < 1 año", "Menores de 1 año"),
        ("Neonatal precoz (0 y 6 días)", "Neonatal precoz: 0 a 6 días"),
        ("Neonatal (0 y 29 días)", "Neonatal: 0 a 29 días"),
        ("Postneonatal tardía (30 y 365 días)", "Postneonatal tardía: 30 a 365 días"),
        ("CAUSAS DE MORTALIDAD < 5 años", "Menores de 5 años"),
        ("CAUSAS DE MORTALIDAD 5 y 14 años", "5 a 14 años"),
        ("CAUSAS DE MORTALIDAD 15 y 24 años", "15 a 24 años"),
        ("CAUSAS DE MORTALIDAD 25 y 59 años", "25 a 59 años"),
        ("CAUSAS DE MORTALIDAD > 60 años", "60 años y más"),
    ]

    for titulo_busqueda, nombre in titulos:
        r, c = buscar_celda(raw, titulo_busqueda)
        if r is None:
            continue
        header = None
        for k in range(r, min(r + 8, raw.shape[0])):
            if "principales causas" in normalizar_texto(raw.iat[k, c]):
                header = k
                break
        if header is None:
            continue
        tabla, total = extraer_tabla_causas_desde(raw, header + 1, c, nombre)
        if not tabla.empty:
            secciones[nombre] = tabla
            totales[nombre] = total

    return {"general": general, "secciones": secciones, "totales": totales}


def parse_tabla_vida(hojas: dict[str, pd.DataFrame]) -> pd.DataFrame:
    raw = hojas.get("TablaVida")
    columnas = ["Edad", "N", "Defunciones", "mx", "nqx", "ndx", "lx", "npx", "nLx", "Tx", "ex", "Sx"]
    if raw is None:
        return pd.DataFrame(columns=columnas)

    inicio = None
    for i in range(raw.shape[0]):
        val = raw.iat[i, 1] if raw.shape[1] > 1 else None
        if texto_limpio(val) in ["0", "1", "5"] or val == 0:
            inicio = i
            break
    if inicio is None:
        return pd.DataFrame(columns=columnas)

    datos = raw.iloc[inicio:, 1:13].copy()
    datos.columns = columnas
    datos = datos[datos["Edad"].notna()]
    datos["Edad"] = datos["Edad"].apply(texto_limpio)
    for col in columnas[1:]:
        datos[col] = a_numero(datos[col])
    return datos.reset_index(drop=True)


# ============================================================
# COMPONENTES VISUALES
# ============================================================
def caja_exposicion(titulo: str, texto: str):
    st.markdown(f"""
    <div class="interpretacion-card">
        <strong>Interpretación</strong><br><br>
        {texto}
    </div>
    """, unsafe_allow_html=True)


def bloque_formula(titulo: str, formula_latex: str, explicacion: str, elementos: list[str], interpretacion: str):
    st.markdown(f"""
    <div class="formula-card">
        <h4>{titulo}</h4>
        <p>{explicacion}</p>
    </div>
    """, unsafe_allow_html=True)

    st.latex(formula_latex)

    st.markdown("**Elementos de la fórmula:**")
    for item in elementos:
        st.markdown(f"- {item}")

    st.markdown(f"""
    <div class="interpretacion-card">
        <strong>Interpretación</strong><br><br>
        {interpretacion}
    </div>
    """, unsafe_allow_html=True)


def explicacion_tabla(texto: str):
    st.markdown(f"""
    <div class="tabla-explicacion">
        <strong>Lectura de la tabla</strong><br><br>
        {texto}
    </div>
    """, unsafe_allow_html=True)


def tabla_estilizada(df: pd.DataFrame, columnas_porcentaje=None, columnas_decimales=None):
    if df.empty:
        st.warning("No se encontraron datos para esta tabla.")
        return
    columnas_porcentaje = columnas_porcentaje or []
    columnas_decimales = columnas_decimales or []
    formatos = {}
    for col in columnas_porcentaje:
        if col in df.columns:
            formatos[col] = "{:.2%}"
    for col in columnas_decimales:
        if col in df.columns:
            formatos[col] = "{:.3f}"
    if formatos:
        st.dataframe(df.style.format(formatos), use_container_width=True)
    else:
        st.dataframe(df, use_container_width=True)


def chart_bar(df: pd.DataFrame, x: str, y: str, title: str, horizontal=False, tooltip=None):
    if df.empty:
        st.warning("No hay datos suficientes para graficar.")
        return
    tooltip = tooltip or list(df.columns)
    if horizontal:
        chart = (
            alt.Chart(df)
            .mark_bar()
            .encode(
                y=alt.Y(f"{y}:N", sort="-x", title=y),
                x=alt.X(f"{x}:Q", title=x),
                tooltip=tooltip
            )
            .properties(height=max(360, 28 * len(df)), title=title)
        )
    else:
        chart = (
            alt.Chart(df)
            .mark_bar()
            .encode(
                x=alt.X(f"{x}:N", title=x),
                y=alt.Y(f"{y}:Q", title=y),
                tooltip=tooltip
            )
            .properties(height=380, title=title)
        )
    st.altair_chart(chart, use_container_width=True)


def chart_line(df: pd.DataFrame, x: str, y: str, color: str | None, title: str, tooltip=None):
    if df.empty:
        st.warning("No hay datos suficientes para graficar.")
        return
    tooltip = tooltip or list(df.columns)
    enc = {
        "x": alt.X(f"{x}:N", title=x, sort=None),
        "y": alt.Y(f"{y}:Q", title=y),
        "tooltip": tooltip,
    }
    if color:
        enc["color"] = alt.Color(f"{color}:N", title=color)
    chart = alt.Chart(df).mark_line(point=True).encode(**enc).properties(height=420, title=title)
    st.altair_chart(chart, use_container_width=True)


def interpretacion_causas(df: pd.DataFrame, nombre: str, total: float | None = None):
    if df.empty:
        return "No hay datos suficientes para interpretar esta sección."
    top = df.sort_values("Defunciones", ascending=False).iloc[0]
    top3 = df.sort_values("Defunciones", ascending=False).head(3)
    suma_top3 = top3["Defunciones"].sum()
    if total is None or pd.isna(total) or total == 0:
        total = df["Defunciones"].sum()
    peso_top3 = suma_top3 / total if total else np.nan
    causas_top3 = ", ".join(top3["Causa"].astype(str).tolist())
    return (
        f"En {nombre}, la causa con más defunciones es **{top['Causa']}**, con "
        f"**{formatear_entero(top['Defunciones'])} muertes**. "
        f"Las tres causas principales son: **{causas_top3}** y concentran aproximadamente "
        f"**{formatear_porcentaje(peso_top3)}** de las defunciones de esta sección."
    )




# ============================================================
# PARSEO DE FECUNDIDAD
# ============================================================
def parse_fecundidad(hojas_fec: dict[str, pd.DataFrame]) -> dict:
    raw = hojas_fec.get("Indicadores de Fecundidad")

    if raw is None:
        return {
            "nacimientos": pd.DataFrame(),
            "poblacion_mujeres": pd.DataFrame(),
            "base_fecundidad": pd.DataFrame(),
            "tef": pd.DataFrame(),
            "tef_totales": {},
            "indicadores": pd.DataFrame(),
            "poblacion_estacionaria": pd.DataFrame(),
            "tnr_edad": pd.DataFrame(),
            "tnr_total": np.nan,
        }

    # Nacimientos por edad de la madre y sexo del nacido vivo.
    nac = raw.iloc[2:9, 0:4].copy()
    nac.columns = ["Edad_grupo", "Nacimientos_total", "Varones", "Mujeres"]
    nac["Edad_grupo"] = nac["Edad_grupo"].apply(texto_limpio)
    for col in ["Nacimientos_total", "Varones", "Mujeres"]:
        nac[col] = a_numero(nac[col])

    nac_total = raw.iloc[9, 0:4].copy()

    # Población femenina a mitad de año.
    pob = raw.iloc[2:9, 7:10].copy()
    pob.columns = ["Edad_grupo", "Mujeres_2024", "Marca_clase"]
    pob["Edad_grupo"] = pob["Edad_grupo"].apply(texto_limpio)
    for col in ["Mujeres_2024", "Marca_clase"]:
        pob[col] = a_numero(pob[col])

    base = nac.merge(pob, on="Edad_grupo", how="left")
    total_nacimientos_15_49 = pd.to_numeric(raw.iat[9, 1], errors="coerce")
    total_mujeres_15_49 = pd.to_numeric(raw.iat[9, 8], errors="coerce")
    if pd.notna(total_nacimientos_15_49) and total_nacimientos_15_49 != 0:
        base["Participacion_nacimientos"] = base["Nacimientos_total"] / total_nacimientos_15_49
    else:
        base["Participacion_nacimientos"] = np.nan
    base["Razon_sexo_nacimiento"] = np.where(base["Mujeres"] != 0, base["Varones"] / base["Mujeres"] * 100, np.nan)

    # Tasas específicas.
    tef = raw.iloc[24:31, 0:5].copy()
    tef.columns = ["Edad_grupo", "TEF", "TEF_1000", "TEF_femenina", "TEF_femenina_1000"]
    tef["Edad_grupo"] = tef["Edad_grupo"].apply(texto_limpio)
    for col in ["TEF", "TEF_1000", "TEF_femenina", "TEF_femenina_1000"]:
        tef[col] = a_numero(tef[col])

    tef_totales = {
        "suma_tef": pd.to_numeric(raw.iat[31, 1], errors="coerce"),
        "suma_tef_1000": pd.to_numeric(raw.iat[31, 2], errors="coerce"),
        "suma_tef_femenina": pd.to_numeric(raw.iat[31, 3], errors="coerce"),
        "suma_tef_femenina_1000": pd.to_numeric(raw.iat[31, 4], errors="coerce"),
    }

    # Indicadores sintéticos extraídos del Excel.
    indicadores = pd.DataFrame([
        {
            "Indicador": "Tasa Bruta de Natalidad (TBN)",
            "Valor": pd.to_numeric(raw.iat[17, 2], errors="coerce"),
            "Unidad": "nacimientos por 1.000 habitantes",
        },
        {
            "Indicador": "Tasa General de Fecundidad (TGF)",
            "Valor": pd.to_numeric(raw.iat[20, 1], errors="coerce"),
            "Unidad": "nacimientos por 1.000 mujeres de 15 a 49 años",
        },
        {
            "Indicador": "Índice Sintético de Fecundidad (ISF)",
            "Valor": pd.to_numeric(raw.iat[35, 1], errors="coerce"),
            "Unidad": "hijos por mujer",
        },
        {
            "Indicador": "Edad Media Materna (EMM)",
            "Valor": pd.to_numeric(raw.iat[38, 1], errors="coerce"),
            "Unidad": "años",
        },
        {
            "Indicador": "Tasa Bruta de Reproductividad (TBR)",
            "Valor": pd.to_numeric(raw.iat[43, 1], errors="coerce"),
            "Unidad": "hijas por mujer",
        },
        {
            "Indicador": "Tasa Neta de Reproducción (TNR)",
            "Valor": pd.to_numeric(raw.iat[19, 11], errors="coerce"),
            "Unidad": "hijas sobrevivientes por mujer",
        },
    ])

    # Datos base usados en TBN/TGF.
    indicadores_base = pd.DataFrame([
        {"Concepto": "Población media 2024", "Valor": pd.to_numeric(raw.iat[15, 2], errors="coerce")},
        {"Concepto": "Total nacimientos 2024", "Valor": pd.to_numeric(raw.iat[16, 2], errors="coerce")},
        {"Concepto": "Nacimientos 15-49", "Valor": total_nacimientos_15_49},
        {"Concepto": "Mujeres 15-49", "Valor": total_mujeres_15_49},
    ])

    # Población estacionaria y TNR por edad.
    pest = raw.iloc[12:19, 7:9].copy()
    pest.columns = ["Edad_grupo", "Poblacion_estacionaria"]
    pest["Edad_grupo"] = pest["Edad_grupo"].apply(texto_limpio)
    pest["Poblacion_estacionaria"] = a_numero(pest["Poblacion_estacionaria"])

    tnr = raw.iloc[12:19, 10:12].copy()
    tnr.columns = ["Edad_grupo", "TNR"]
    tnr["Edad_grupo"] = tnr["Edad_grupo"].apply(texto_limpio)
    tnr["TNR"] = a_numero(tnr["TNR"])
    tnr_total = pd.to_numeric(raw.iat[19, 11], errors="coerce")

    return {
        "nacimientos": nac.reset_index(drop=True),
        "poblacion_mujeres": pob.reset_index(drop=True),
        "base_fecundidad": base.reset_index(drop=True),
        "tef": tef.reset_index(drop=True),
        "tef_totales": tef_totales,
        "indicadores": indicadores,
        "indicadores_base": indicadores_base,
        "poblacion_estacionaria": pest.reset_index(drop=True),
        "tnr_edad": tnr.reset_index(drop=True),
        "tnr_total": tnr_total,
    }


def parse_tabla_vida_fecundidad(hojas_fec: dict[str, pd.DataFrame]) -> pd.DataFrame:
    raw = hojas_fec.get("Tabla de Vida")
    columnas = ["Edad", "N", "Defunciones", "mx", "nqx", "ndx", "lx", "npx", "nLx", "Tx", "ex"]
    if raw is None:
        return pd.DataFrame(columns=columnas)

    datos = raw.iloc[3:22, 0:11].copy()
    datos.columns = columnas
    datos = datos[datos["Edad"].notna()]
    datos["Edad"] = datos["Edad"].apply(texto_limpio)
    for col in columnas[1:]:
        datos[col] = a_numero(datos[col])
    return datos.reset_index(drop=True)


def valor_indicador(indicadores: pd.DataFrame, contiene: str):
    if indicadores.empty:
        return np.nan
    filtro = indicadores["Indicador"].astype(str).str.contains(contiene, case=False, na=False)
    if not filtro.any():
        return np.nan
    return indicadores.loc[filtro, "Valor"].iloc[0]


def chart_area_barras(df: pd.DataFrame, x: str, y: str, title: str, tooltip=None):
    if df.empty:
        st.warning("No hay datos suficientes para graficar.")
        return
    tooltip = tooltip or list(df.columns)
    chart = (
        alt.Chart(df)
        .mark_bar()
        .encode(
            x=alt.X(f"{x}:N", title=x, sort=None),
            y=alt.Y(f"{y}:Q", title=y),
            tooltip=tooltip,
        )
        .properties(height=390, title=title)
    )
    st.altair_chart(chart, use_container_width=True)


# ============================================================
# PARSEO DE MIGRACIÓN Y DISTRIBUCIÓN POBLACIONAL
# ============================================================
@st.cache_data(show_spinner=False)
def cargar_migracion(path: str) -> pd.DataFrame:
    df = pd.read_csv(path)

    columnas_requeridas = [
        "DPMP", "AÑO", "Cabecera", "Rural", "Total",
        "Total_2023", "Cambio_2023_2024"
    ]
    faltantes = [col for col in columnas_requeridas if col not in df.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas requeridas en el CSV de migración/distribución: {faltantes}")

    df = df.copy()
    df["Municipio"] = df["DPMP"].astype(str)

    for col in ["Cabecera", "Rural", "Total", "Total_2023", "Cambio_2023_2024"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df["Poblacion_media_2023_2024"] = (df["Total_2023"] + df["Total"]) / 2
    df["Pct_cabecera"] = np.where(df["Total"] != 0, df["Cabecera"] / df["Total"], np.nan)
    df["Pct_rural"] = np.where(df["Total"] != 0, df["Rural"] / df["Total"], np.nan)
    df["Crecimiento_pct_2023_2024"] = np.where(
        df["Total_2023"] != 0,
        df["Cambio_2023_2024"] / df["Total_2023"],
        np.nan
    )
    df["Tasa_cambio_1000"] = np.where(
        df["Poblacion_media_2023_2024"] != 0,
        df["Cambio_2023_2024"] / df["Poblacion_media_2023_2024"] * 1000,
        np.nan
    )

    def clasificar(row):
        if pd.isna(row["Pct_cabecera"]):
            return "Sin clasificar"
        if row["Pct_cabecera"] >= 0.70:
            return "Predominio urbano"
        if row["Pct_rural"] >= 0.50:
            return "Predominio rural"
        return "Mixto"

    if "Clasificacion" not in df.columns:
        df["Clasificacion"] = df.apply(clasificar, axis=1)

    return df.reset_index(drop=True)


def resumen_migracion(df: pd.DataFrame) -> dict:
    if df.empty:
        return {
            "total": np.nan,
            "cabecera": np.nan,
            "rural": np.nan,
            "pct_cabecera": np.nan,
            "pct_rural": np.nan,
            "cambio_total": np.nan,
            "tasa_cambio": np.nan,
        }

    total = df["Total"].sum()
    cabecera = df["Cabecera"].sum()
    rural = df["Rural"].sum()
    total_2023 = df["Total_2023"].sum()
    cambio_total = df["Cambio_2023_2024"].sum()
    poblacion_media = (total + total_2023) / 2

    return {
        "total": total,
        "cabecera": cabecera,
        "rural": rural,
        "pct_cabecera": cabecera / total if total else np.nan,
        "pct_rural": rural / total if total else np.nan,
        "cambio_total": cambio_total,
        "tasa_cambio": cambio_total / poblacion_media * 1000 if poblacion_media else np.nan,
    }


def grafico_barras_horizontales(df: pd.DataFrame, campo_x: str, campo_y: str, titulo: str, tooltip=None):
    if df.empty:
        st.warning("No hay datos suficientes para graficar.")
        return
    tooltip = tooltip or list(df.columns)
    chart = (
        alt.Chart(df)
        .mark_bar()
        .encode(
            y=alt.Y(f"{campo_y}:N", sort="-x", title="Municipio"),
            x=alt.X(f"{campo_x}:Q", title=campo_x),
            tooltip=tooltip,
        )
        .properties(height=max(360, 28 * len(df)), title=titulo)
    )
    st.altair_chart(chart, use_container_width=True)

# ============================================================
# EJECUCIÓN PRINCIPAL
# ============================================================
st.title("📊 Dashboard demográfico de Cundinamarca – 2024")
st.caption("Presentado por: Lina Maria Galvis Barragan")

ruta_excel = resolver_ruta(RUTA_EXCEL_MORTALIDAD, "mortalidad")
ruta_excel_fecundidad = resolver_ruta(RUTA_EXCEL_FECUNDIDAD, "fecundidad")
ruta_csv_migracion = resolver_ruta(RUTA_CSV_MIGRACION, "estructura poblacional")

tab_mortalidad, tab_fecundidad, tab_estructura, tab_migracion = st.tabs([
    "⚰️ Mortalidad",
    "👶 Fecundidad",
    "🏛️ Estructura",
    "🧭 Migración"
])

with tab_mortalidad:
    st.header("⚰️ Mortalidad en Cundinamarca – 2024")

    if ruta_excel is None:
        st.error("No se encontró el archivo Excel de mortalidad. Verifica la ruta configurada o ubica el archivo en la misma carpeta del app.py.")
        st.code(RUTA_EXCEL_MORTALIDAD)
    else:
        try:
            hojas = cargar_hojas_excel(ruta_excel)
        except Exception as e:
            st.error("No fue posible cargar el Excel de mortalidad. Revisa que el archivo no esté abierto, dañado o con una ruta incorrecta.")
            st.exception(e)
            st.stop()

        # Parseo centralizado de mortalidad.
        tbm = parse_tbm(hojas)
        tem_eys, nacimientos = parse_tem_eys(hojas)
        tem_eys_sin_total = tem_eys[~tem_eys["Edad_grupo"].str.contains("Total|Totales", case=False, na=False)].copy() if not tem_eys.empty else pd.DataFrame()
        tem_dir, metricas_tem_dir = parse_tem_estandarizada(hojas)
        tmi_info = parse_tmi(hojas)
        tmi_detalle = tmi_info["detalle"]
        tmi_resumen = tmi_info["resumen"]
        tmi_metricas = tmi_info["metricas"]
        mxc_info = parse_mxc(hojas)
        causas_generales = mxc_info["general"]
        causas_secciones = mxc_info["secciones"]
        totales_causas = mxc_info["totales"]
        tabla_vida = parse_tabla_vida(hojas)

        tabs = st.tabs([
            "🏠 Inicio",
            "📌 TBM",
            "📉 TEM y estandarización",
            "👶 Mortalidad infantil y niñez",
            "🩺 Causas de muerte",
            "📋 Tabla de vida",
        ])
        # ------------------------------------------------------------
        # INICIO
        # ------------------------------------------------------------
        with tabs[0]:
            st.subheader("Resumen general del módulo de mortalidad")
            st.success("Archivo de mortalidad 2024 cargado correctamente.")

            fila_tbm = tbm[tbm["Indicador"].astype(str).str.contains("TBM", case=False, na=False)]
            tbm_total = fila_tbm["Total"].iloc[0] if not fila_tbm.empty else np.nan
            tbm_hombres = fila_tbm["Hombres"].iloc[0] if not fila_tbm.empty else np.nan
            tbm_mujeres = fila_tbm["Mujeres"].iloc[0] if not fila_tbm.empty else np.nan
            tme = metricas_tem_dir.get("tme", np.nan)
            e0 = tabla_vida.loc[tabla_vida["Edad"].astype(str).eq("0"), "ex"].iloc[0] if not tabla_vida.empty and any(tabla_vida["Edad"].astype(str).eq("0")) else np.nan
            tmi_val = tmi_metricas.loc[tmi_metricas["Indicador"].eq("Tasa de Mortalidad Infantil"), "Valor"].iloc[0] if not tmi_metricas.empty and any(tmi_metricas["Indicador"].eq("Tasa de Mortalidad Infantil")) else np.nan

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("TBM total", f"{tbm_total:.2f}" if pd.notna(tbm_total) else "N/D", "por 1.000 hab.")
            c2.metric("TME directa", f"{tme:.2f}" if pd.notna(tme) else "N/D", "por 1.000 hab.")
            c3.metric("TMI", f"{tmi_val:.2f}" if pd.notna(tmi_val) else "N/D", "por 1.000 nacidos vivos")
            c4.metric("Esperanza de vida al nacer", f"{e0:.2f}" if pd.notna(e0) else "N/D", "años")

            caja_exposicion(
                "Cómo explicarlo en exposición",
                f"En 2024, Cundinamarca presenta una mortalidad general de {formatear_numero(tbm_total)} muertes por cada 1.000 habitantes. "
                f"La mortalidad masculina es mayor ({formatear_numero(tbm_hombres)}) que la femenina ({formatear_numero(tbm_mujeres)}), lo que evidencia sobremortalidad masculina. "
                f"La tasa estandarizada es {formatear_numero(tme)}, muy cercana a la TBM, por lo que el ajuste por edad no cambia drásticamente la lectura general del departamento."
            )

            st.markdown("### Hojas incluidas en el archivo")
            st.write(", ".join(hojas.keys()))

            st.markdown("### Estructura del tablero")
            st.markdown("""
            - **TBM:** presenta las defunciones, población y tasa bruta de mortalidad por sexo.
            - **TEM y estandarización:** muestra el comportamiento de la mortalidad por edad y sexo, más la tasa ajustada por estructura etaria.
            - **Mortalidad infantil y niñez:** resume las defunciones en menores de un año, mortalidad neonatal, postneonatal y niñez.
            - **Causas de muerte:** presenta las principales causas generales y por grupos de edad.
            - **Tabla de vida:** muestra supervivencia, defunciones de la tabla y esperanza de vida.
            """)

        # ------------------------------------------------------------
        # TBM
        # ------------------------------------------------------------
        with tabs[1]:
            st.header("📌 Tasa Bruta de Mortalidad por sexo")

            st.markdown("""
            La **Tasa Bruta de Mortalidad (TBM)** indica cuántas personas fallecen durante el año por cada
            1.000 habitantes. Es una medida general: resume el nivel de mortalidad, pero no corrige por edad.
            """)

            bloque_formula(
                titulo="Tasa Bruta de Mortalidad (TBM)",
                formula_latex=r"TBM = \frac{D}{P} \times 1000",
                explicacion=(
                    "La Tasa Bruta de Mortalidad mide la frecuencia general de las defunciones "
                    "en una población durante un año determinado."
                ),
                elementos=[
                    r"$D$: número total de defunciones ocurridas durante el año.",
                    r"$P$: población total o población media del mismo año.",
                    r"$1000$: permite expresar el resultado por cada mil habitantes."
                ],
                interpretacion=(
                    "Este indicador se lee así: por cada 1.000 habitantes de Cundinamarca, "
                    "ocurrió determinado número de muertes durante 2024. Es una medida general, "
                    "por eso no diferencia si la población es joven o envejecida."
                )
            )

            explicacion_tabla(
                "La tabla presenta las defunciones, la población y la TBM separada para hombres, "
                "mujeres y total. Sirve para comparar si la mortalidad es mayor en un sexo que en otro."
            )

            tabla_estilizada(tbm, columnas_decimales=["Hombres", "Mujeres", "Total"])

            fila_tbm = tbm[tbm["Indicador"].astype(str).str.contains("TBM", case=False, na=False)]
            if not fila_tbm.empty:
                fila = fila_tbm.iloc[0]
                c1, c2, c3 = st.columns(3)
                c1.metric("Hombres", f"{fila['Hombres']:.2f}", "por 1.000 hombres")
                c2.metric("Mujeres", f"{fila['Mujeres']:.2f}", "por 1.000 mujeres")
                c3.metric("Total", f"{fila['Total']:.2f}", "por 1.000 habitantes")

                tbm_graf = fila_tbm.melt(id_vars="Indicador", value_vars=["Hombres", "Mujeres", "Total"], var_name="Sexo", value_name="TBM")
                chart_bar(
                    tbm_graf,
                    x="Sexo",
                    y="TBM",
                    title="TBM por sexo – Cundinamarca 2024",
                    tooltip=["Sexo", alt.Tooltip("TBM:Q", format=".2f")]
                )

                caja_exposicion(
                    "Cómo explicarlo en exposición",
                    f"La TBM total fue de **{fila['Total']:.2f} muertes por cada 1.000 habitantes**. "
                    f"En hombres fue de **{fila['Hombres']:.2f}**, mientras que en mujeres fue de **{fila['Mujeres']:.2f}**. "
                    "Esto significa que el riesgo general de muerte fue mayor en hombres, un patrón conocido como sobremortalidad masculina."
                )

        # ------------------------------------------------------------
        # TEM Y ESTANDARIZACIÓN
        # ------------------------------------------------------------
        with tabs[2]:
            st.header("📉 Tasas específicas de mortalidad y estandarización directa")

            sub_tem1, sub_tem2, sub_tem3 = st.tabs([
                "Tasas por edad y sexo",
                "Estandarización directa",
                "Nacimientos registrados"
            ])

            with sub_tem1:
                st.subheader("Tasas específicas por edad y sexo")
                st.markdown("""
                Las tasas específicas muestran el riesgo de morir dentro de cada grupo de edad. Esta lectura es más precisa que la TBM,
                porque la mortalidad no es igual en niños, jóvenes, adultos y personas mayores.
                """)

                bloque_formula(
                    titulo="Tasa Específica de Mortalidad por Edad y Sexo",
                    formula_latex=r"m_x = \frac{D_x}{P_x}",
                    explicacion=(
                        "La tasa específica de mortalidad muestra el riesgo de morir en un grupo de edad específico. "
                        "Es más precisa que la TBM porque la mortalidad no es igual en todas las edades."
                    ),
                    elementos=[
                        r"$m_x$: tasa específica de mortalidad del grupo de edad $x$.",
                        r"$D_x$: defunciones ocurridas en el grupo de edad $x$.",
                        r"$P_x$: población expuesta al riesgo en ese mismo grupo de edad.",
                        r"Cuando se multiplica por 1.000, el resultado se interpreta como muertes por cada mil personas de ese grupo."
                    ],
                    interpretacion=(
                        "Esta fórmula permite observar en qué edades se concentra más el riesgo de morir. "
                        "Normalmente la mortalidad es mayor en el primer año de vida, baja durante la niñez "
                        "y vuelve a aumentar con fuerza en la vejez."
                    )
                )

                explicacion_tabla(
                    "La tabla muestra población, defunciones y tasas específicas para hombres, mujeres y total. "
                    "Las columnas mxH, mxM y mxT son tasas en forma decimal. Las columnas mxH_1000, mxM_1000 y mxT_1000 "
                    "expresan esas mismas tasas por cada 1.000 habitantes, lo que facilita explicarlas en exposición."
                )

                tabla_estilizada(
                    tem_eys,
                    columnas_decimales=["mxH", "mxM", "mxT", "mxH_1000", "mxM_1000", "mxT_1000"]
                )

                # ------------------------------------------------------------
                # PIRÁMIDE POBLACIONAL: HOMBRES Y MUJERES
                # ------------------------------------------------------------
                st.markdown("### Pirámide poblacional por edad y sexo")

                st.markdown("""
                La pirámide poblacional muestra la estructura de Cundinamarca según edad y sexo. En este gráfico,
                los **hombres** se ubican hacia la izquierda y las **mujeres** hacia la derecha. No representa defunciones,
                sino la población expuesta al riesgo de morir en cada grupo de edad.
                """)

                explicacion_tabla(
                    "La pirámide se construye con las columnas PH y PM de la hoja TEM_Dpto_EyS 2024. "
                    "PH corresponde a la población masculina de cada grupo de edad y PM corresponde a la población femenina. "
                    "Esta estructura ayuda a interpretar las tasas de mortalidad, porque una población más envejecida tiende a presentar más defunciones."
                )

                if not tem_eys_sin_total.empty and {"Edad_grupo", "PH", "PM"}.issubset(tem_eys_sin_total.columns):
                    piramide_base = tem_eys_sin_total[["Edad_grupo", "PH", "PM"]].copy()
                    piramide_base = piramide_base.dropna(subset=["Edad_grupo"])
                    piramide_base = piramide_base[
                        ~piramide_base["Edad_grupo"].astype(str).str.contains("Total|Totales", case=False, na=False)
                    ].copy()
                    piramide_base["orden"] = range(len(piramide_base))

                    piramide_long = piramide_base.melt(
                        id_vars=["Edad_grupo", "orden"],
                        value_vars=["PH", "PM"],
                        var_name="Sexo",
                        value_name="Poblacion"
                    )

                    piramide_long["Sexo"] = piramide_long["Sexo"].replace({
                        "PH": "Hombres",
                        "PM": "Mujeres"
                    })

                    piramide_long["Poblacion"] = pd.to_numeric(piramide_long["Poblacion"], errors="coerce")
                    piramide_long["Poblacion_grafico"] = np.where(
                        piramide_long["Sexo"].eq("Hombres"),
                        -piramide_long["Poblacion"],
                        piramide_long["Poblacion"]
                    )

                    piramide = (
                        alt.Chart(piramide_long)
                        .mark_bar()
                        .encode(
                            y=alt.Y(
                                "Edad_grupo:N",
                                sort=alt.EncodingSortField(field="orden", order="descending"),
                                title="Grupo de edad"
                            ),
                            x=alt.X(
                                "Poblacion_grafico:Q",
                                title="Población",
                                axis=alt.Axis(labelExpr="format(abs(datum.value), ',.0f')")
                            ),
                            color=alt.Color(
                                "Sexo:N",
                                title="Sexo",
                                scale=alt.Scale(
                                    domain=["Hombres", "Mujeres"],
                                    range=["#2563EB", "#DB2777"]
                                )
                            ),
                            tooltip=[
                                "Edad_grupo",
                                "Sexo",
                                alt.Tooltip("Poblacion:Q", title="Población", format=",.0f")
                            ]
                        )
                        .properties(
                            height=520,
                            title="Pirámide poblacional de Cundinamarca 2024"
                        )
                    )

                    st.altair_chart(piramide, use_container_width=True)

                    total_hombres_piramide = piramide_base["PH"].sum()
                    total_mujeres_piramide = piramide_base["PM"].sum()
                    total_piramide = total_hombres_piramide + total_mujeres_piramide

                    cph, cpm, cpt = st.columns(3)
                    cph.metric("Población masculina", formatear_entero(total_hombres_piramide))
                    cpm.metric("Población femenina", formatear_entero(total_mujeres_piramide))
                    cpt.metric("Población total", formatear_entero(total_piramide))

                    caja_exposicion(
                        "Interpretación",
                        "La pirámide permite observar cómo se distribuye la población por edades. "
                        "La base representa los grupos más jóvenes y la parte superior los grupos de mayor edad. "
                        "Esta lectura es importante porque las tasas de mortalidad dependen de la edad: los grupos adultos mayores concentran mayor riesgo de morir, "
                        "mientras que los grupos jóvenes suelen presentar niveles de mortalidad más bajos. Además, comparar ambos lados permite ver diferencias entre hombres y mujeres dentro de cada edad."
                    )
                else:
                    st.warning("No se encontraron las columnas PH y PM necesarias para construir la pirámide poblacional.")

                if not tem_eys_sin_total.empty:
                    tem_long = tem_eys_sin_total.melt(
                        id_vars="Edad_grupo",
                        value_vars=["mxH_1000", "mxM_1000", "mxT_1000"],
                        var_name="Serie",
                        value_name="Tasa_por_1000"
                    )
                    tem_long["Serie"] = tem_long["Serie"].replace({
                        "mxH_1000": "Hombres",
                        "mxM_1000": "Mujeres",
                        "mxT_1000": "Total"
                    })
                    chart_line(
                        tem_long,
                        x="Edad_grupo",
                        y="Tasa_por_1000",
                        color="Serie",
                        title="Tasas específicas de mortalidad por edad y sexo – por 1.000 habitantes",
                        tooltip=["Edad_grupo", "Serie", alt.Tooltip("Tasa_por_1000:Q", format=".3f")]
                    )

                    caja_exposicion(
                        "Cómo explicarlo en exposición",
                        "La curva tiene el patrón clásico de mortalidad: es más alta al inicio de la vida, baja en la niñez, "
                        "permanece reducida durante la adolescencia y aumenta de forma progresiva en la adultez y la vejez. "
                        "En la mayoría de edades, la línea masculina está por encima de la femenina, lo que confirma mayor mortalidad en hombres."
                    )

            with sub_tem2:
                st.subheader("Tasa de Mortalidad Estandarizada Directa")
                st.markdown("""
                La estandarización directa permite comparar la mortalidad corrigiendo el efecto de la estructura por edad.
                Se aplica la mortalidad del departamento a una población estándar.
                """)
                bloque_formula(
                    titulo="Tasa de Mortalidad Estandarizada Directa (TME)",
                    formula_latex=r"TME = \frac{\sum MD}{\sum P_{estándar}} \times 1000",
                    explicacion=(
                        "La TME ajusta la mortalidad usando una población estándar. Su objetivo es comparar "
                        "la mortalidad sin que la estructura por edad distorsione el resultado."
                    ),
                    elementos=[
                        r"$MD$: defunciones esperadas al aplicar la tasa específica del departamento a la población estándar.",
                        r"$\sum MD$: suma de las defunciones esperadas en todos los grupos de edad.",
                        r"$P_{estándar}$: población estándar usada para el ajuste.",
                        r"$1000$: expresa el resultado por cada mil habitantes."
                    ],
                    interpretacion=(
                        "La tasa estandarizada responde a esta pregunta: ¿cuál sería la mortalidad de Cundinamarca "
                        "si tuviera la misma estructura por edad de la población estándar? Esto permite hacer una lectura "
                        "más limpia del nivel real de mortalidad."
                    )
                )

                explicacion_tabla(
                    "La tabla presenta, por grupo de edad, la población estándar, la tasa específica observada "
                    "y las defunciones esperadas. La suma de esas defunciones esperadas permite calcular la TME."
                )

                tabla_estilizada(tem_dir, columnas_decimales=["TEM_dp_1000", "MD"])

                c1, c2, c3 = st.columns(3)
                c1.metric("Σ MD", formatear_numero(metricas_tem_dir.get("suma_md"), 2))
                c2.metric("Σ población estándar", formatear_entero(metricas_tem_dir.get("suma_estandar")))
                c3.metric("TME directa", f"{metricas_tem_dir.get('tme'):.2f}" if pd.notna(metricas_tem_dir.get("tme")) else "N/D", "por 1.000 hab.")

                if not tem_dir.empty:
                    chart_line(
                        tem_dir,
                        x="Edad_grupo",
                        y="TEM_dp_1000",
                        color=None,
                        title="Tasas específicas usadas en la estandarización directa",
                        tooltip=["Edad_grupo", alt.Tooltip("TEM_dp_1000:Q", format=".3f")]
                    )

                caja_exposicion(
                    "Cómo explicarlo en exposición",
                    f"La tasa estandarizada directa es **{formatear_numero(metricas_tem_dir.get('tme'))} muertes por cada 1.000 habitantes**. "
                    "Como este valor queda muy cerca de la TBM, se puede decir que la estructura por edad no cambia de forma fuerte la conclusión general: "
                    "Cundinamarca mantiene un nivel de mortalidad bajo a moderado, con mayor concentración del riesgo en edades avanzadas."
                )

            with sub_tem3:
                st.subheader("Nacimientos registrados en la hoja TEM_Dpto_EyS 2024")
                if nacimientos.empty:
                    st.warning("No se encontró la tabla de nacimientos dentro de la hoja.")
                else:
                    tabla_estilizada(nacimientos)
                    chart_bar(
                        nacimientos,
                        x="Sexo",
                        y="Nacimientos",
                        title="Nacimientos por sexo – Cundinamarca 2024",
                        tooltip=["Sexo", "Nacimientos"]
                    )
                    total_nac = nacimientos.loc[nacimientos["Sexo"].eq("Total"), "Nacimientos"].iloc[0] if any(nacimientos["Sexo"].eq("Total")) else nacimientos["Nacimientos"].sum()
                    caja_exposicion(
                        "Cómo explicarlo en exposición",
                        f"El archivo registra **{formatear_entero(total_nac)} nacimientos** en 2024. "
                        "Este dato es importante porque se usa como denominador para calcular indicadores como la mortalidad infantil y la mortalidad de la niñez basada en nacidos vivos."
                    )

        # ------------------------------------------------------------
        # TMI Y NIÑEZ
        # ------------------------------------------------------------
        with tabs[3]:
            st.header("👶 Mortalidad infantil, neonatal, postneonatal y de la niñez")

            sub_tmi1, sub_tmi2, sub_tmi3 = st.tabs([
                "Distribución por edad",
                "Indicadores TMI y niñez",
                "Causas en menores"
            ])

            with sub_tmi1:
                st.subheader("Distribución detallada de la mortalidad de menores de 1 año")

                bloque_formula(
                    titulo="Tasa de Mortalidad Infantil (TMI)",
                    formula_latex=r"TMI = \frac{D_{0}}{NV} \times 1000",
                    explicacion=(
                        "La TMI mide la mortalidad ocurrida antes de cumplir el primer año de vida. "
                        "Es uno de los indicadores más importantes para evaluar las condiciones de salud materna, "
                        "atención al parto y cuidado del recién nacido."
                    ),
                    elementos=[
                        r"$D_0$: defunciones de menores de un año.",
                        r"$NV$: nacidos vivos durante el mismo año.",
                        r"$1000$: expresa el resultado por cada mil nacidos vivos."
                    ],
                    interpretacion=(
                        "Este indicador se interpreta como el número de bebés que mueren antes de cumplir un año "
                        "por cada 1.000 nacidos vivos. Si el valor es bajo, sugiere mejores condiciones de atención "
                        "materno-infantil."
                    )
                )

                explicacion_tabla(
                    "La tabla permite identificar en qué momento se concentran las muertes infantiles: durante la primera hora, "
                    "los primeros días, el primer mes o los meses posteriores. Esto ayuda a diferenciar mortalidad neonatal "
                    "y postneonatal."
                )

                st.markdown("""
                Esta tabla muestra en qué momento ocurre la muerte infantil: antes de la primera hora, durante los primeros días,
                entre el primer y quinto mes, o entre los 6 y 11 meses.
                """)
                tabla_estilizada(tmi_detalle, columnas_porcentaje=["Porcentaje", "Agregado"])

                detalle_graf = tmi_detalle[~tmi_detalle["Edad"].str.contains("Total", case=False, na=False)].copy() if not tmi_detalle.empty else pd.DataFrame()
                if not detalle_graf.empty:
                    chart_bar(
                        detalle_graf,
                        x="Edad",
                        y="Total",
                        title="Defunciones de menores de 1 año por edad al fallecimiento",
                        tooltip=["Edad", "Hombres", "Mujeres", "Total", alt.Tooltip("Porcentaje:Q", format=".2%")]
                    )

                st.subheader("Distribución resumida")
                tabla_estilizada(tmi_resumen, columnas_porcentaje=["Porcentaje", "Agregado"])

                caja_exposicion(
                    "Cómo explicarlo en exposición",
                    "La mayor parte de las defunciones infantiles se concentra en los primeros días y semanas de vida. "
                    "Esto indica que el periodo neonatal es el momento de mayor riesgo, por lo que la atención prenatal, el parto y el cuidado inmediato del recién nacido son claves para reducir la mortalidad infantil."
                )

            with sub_tmi2:
                st.subheader("Indicadores principales")
                tabla_estilizada(tmi_metricas, columnas_decimales=["Valor"])

                if not tmi_metricas.empty:
                    cols = st.columns(len(tmi_metricas))
                    for i, (_, row) in enumerate(tmi_metricas.iterrows()):
                        cols[i].metric(row["Indicador"], f"{row['Valor']:.2f}", row["Unidad"])

                caja_exposicion(
                    "Cómo explicarlo en exposición",
                    "La TMI expresa cuántos menores de un año mueren por cada 1.000 nacidos vivos. "
                    "La mortalidad de la niñez mide el riesgo antes de cumplir cinco años. "
                    "Cuando estos valores se interpretan juntos, permiten evaluar las condiciones de salud materno-infantil y la protección de la primera infancia."
                )

                if tmi_info.get("texto_excel"):
                    st.markdown("### Interpretación registrada en el Excel")
                    st.info(tmi_info["texto_excel"])

            with sub_tmi3:
                st.subheader("Causas de mortalidad en menores")
                menores_tabs = st.tabs([
                    "< 1 año",
                    "Neonatal precoz",
                    "Neonatal 0-29 días",
                    "Postneonatal",
                    "< 5 años"
                ])
                nombres_menores = [
                    "Menores de 1 año",
                    "Neonatal precoz: 0 a 6 días",
                    "Neonatal: 0 a 29 días",
                    "Postneonatal tardía: 30 a 365 días",
                    "Menores de 5 años"
                ]
                for tab, nombre in zip(menores_tabs, nombres_menores):
                    with tab:
                        df_sec = causas_secciones.get(nombre, pd.DataFrame())
                        tabla_estilizada(df_sec, columnas_porcentaje=["Proporcion"], columnas_decimales=["TMxCE_1000"])
                        if not df_sec.empty:
                            chart_bar(
                                df_sec.sort_values("Defunciones", ascending=False),
                                x="Defunciones",
                                y="Causa",
                                title=f"Principales causas – {nombre}",
                                horizontal=True,
                                tooltip=["Causa", "Defunciones", alt.Tooltip("Proporcion:Q", format=".2%")]
                            )
                        st.info(interpretacion_causas(df_sec, nombre, totales_causas.get(nombre)))

        # ------------------------------------------------------------
        # CAUSAS DE MUERTE
        # ------------------------------------------------------------
        with tabs[4]:
            st.header("🩺 Causas principales de muerte")

            sub_c1, sub_c2 = st.tabs(["Causas generales", "Causas por grupos de edad"])

            with sub_c1:
                st.subheader("17 principales causas de mortalidad")

                bloque_formula(
                    titulo="Tasa de Mortalidad por Causa Específica",
                    formula_latex=r"TMxCE = \frac{D_{CE}}{\bar{P}} \times 1000",
                    explicacion=(
                        "Este indicador mide la mortalidad atribuida a una causa específica. Permite identificar "
                        "qué enfermedades o eventos tienen mayor peso dentro del perfil de mortalidad del departamento."
                    ),
                    elementos=[
                        r"$D_{CE}$: defunciones ocurridas por una causa específica.",
                        r"$\bar{P}$: población media del departamento durante el año.",
                        r"$1000$: expresa el resultado por cada mil habitantes."
                    ],
                    interpretacion=(
                        "La mortalidad por causa permite pasar de una lectura general a una lectura epidemiológica. "
                        "Con ella se puede saber si predominan enfermedades crónicas, causas externas, enfermedades transmisibles "
                        "u otros grupos de causas."
                    )
                )

                explicacion_tabla(
                    "La tabla presenta las principales causas de muerte, el número de defunciones, su proporción dentro del total "
                    "y la tasa por causa específica. Las primeras posiciones muestran los problemas de salud con mayor impacto "
                    "en la mortalidad del departamento."
                )

                tabla_estilizada(causas_generales, columnas_porcentaje=["Proporcion"], columnas_decimales=["TMxCE_1000"])

                top10 = causas_generales.sort_values("Defunciones", ascending=False).head(10) if not causas_generales.empty else pd.DataFrame()
                chart_bar(
                    top10,
                    x="Defunciones",
                    y="Causa",
                    title="Top 10 causas de muerte – Cundinamarca 2024",
                    horizontal=True,
                    tooltip=["Causa", "Defunciones", alt.Tooltip("Proporcion:Q", format=".2%"), alt.Tooltip("TMxCE_1000:Q", format=".3f")]
                )

                st.info(interpretacion_causas(causas_generales, "la mortalidad general", totales_causas.get("17 principales causas")))
                caja_exposicion(
                    "Cómo explicarlo en exposición",
                    "La mortalidad general está encabezada por enfermedades isquémicas del corazón. "
                    "Esto muestra que el perfil de mortalidad del departamento está fuertemente asociado a enfermedades crónicas y degenerativas. "
                    "También aparecen causas externas como accidentes de transporte y agresiones, que tienen mayor importancia en edades jóvenes y adultas."
                )

            with sub_c2:
                st.subheader("Causas por grupos de edad")
                grupos = [
                    "5 a 14 años",
                    "15 a 24 años",
                    "25 a 59 años",
                    "60 años y más"
                ]
                grupo_tabs = st.tabs(grupos)
                for tab, nombre in zip(grupo_tabs, grupos):
                    with tab:
                        df_sec = causas_secciones.get(nombre, pd.DataFrame())
                        tabla_estilizada(df_sec, columnas_porcentaje=["Proporcion"], columnas_decimales=["TMxCE_1000"])
                        if not df_sec.empty:
                            chart_bar(
                                df_sec.sort_values("Defunciones", ascending=False).head(12),
                                x="Defunciones",
                                y="Causa",
                                title=f"Causas de mortalidad – {nombre}",
                                horizontal=True,
                                tooltip=["Causa", "Defunciones", alt.Tooltip("Proporcion:Q", format=".2%")]
                            )
                        st.info(interpretacion_causas(df_sec, nombre, totales_causas.get(nombre)))

                        if nombre == "15 a 24 años":
                            caja_exposicion(
                                "Cómo explicarlo en exposición",
                                "En jóvenes, las principales causas se relacionan más con causas externas, como accidentes, homicidios o suicidios. "
                                "Esto permite hablar de mortalidad evitable y de la importancia de la prevención vial, la seguridad y la salud mental."
                            )
                        elif nombre == "60 años y más":
                            caja_exposicion(
                                "Cómo explicarlo en exposición",
                                "En mayores de 60 años predominan las enfermedades crónicas, especialmente cardiovasculares, respiratorias y metabólicas. "
                                "Esto refleja el peso del envejecimiento poblacional en la mortalidad del departamento."
                            )
                        else:
                            caja_exposicion(
                                "Cómo explicarlo en exposición",
                                "Este grupo muestra qué tipo de riesgos predominan en esa etapa de la vida. "
                                "La lectura debe centrarse en la primera causa y en la concentración de las tres causas principales."
                            )

        # ------------------------------------------------------------
        # TABLA DE VIDA
        # ------------------------------------------------------------
        with tabs[5]:
            st.header("📋 Tabla de vida")

            st.markdown("""
            La tabla de vida resume cómo se extinguiría una cohorte hipotética si estuviera expuesta a las tasas de mortalidad observadas.
            Permite analizar supervivencia, defunciones de la tabla y esperanza de vida por edad.
            """)

            bloque_formula(
                titulo="Funciones básicas de la tabla de vida",
                formula_latex=r"e_x = \frac{T_x}{l_x}",
                explicacion=(
                    "La tabla de vida resume cómo se extinguiría una cohorte hipotética de personas si estuviera expuesta "
                    "a las tasas de mortalidad observadas en 2024."
                ),
                elementos=[
                    r"$l_x$: sobrevivientes que llegan con vida a la edad exacta $x$.",
                    r"$d_x$: defunciones de la tabla entre una edad y la siguiente.",
                    r"$L_x$: años-persona vividos dentro del intervalo de edad.",
                    r"$T_x$: años-persona que restan por vivir desde la edad $x$.",
                    r"$e_x$: esperanza de vida restante a la edad $x$."
                ],
                interpretacion=(
                    "La esperanza de vida al nacer indica cuántos años viviría en promedio una persona si durante toda su vida "
                    "enfrentara las condiciones de mortalidad observadas en el año analizado."
                )
            )

            explicacion_tabla(
                "La tabla muestra las funciones demográficas de supervivencia, mortalidad y esperanza de vida. "
                "La columna lx permite observar cuántas personas de una cohorte inicial sobreviven a cada edad, "
                "mientras que ex muestra los años promedio que le restan por vivir a una persona desde esa edad."
            )

            tabla_estilizada(tabla_vida, columnas_decimales=["mx", "nqx", "npx", "ex", "Sx"])

            if not tabla_vida.empty:
                e0 = tabla_vida.loc[tabla_vida["Edad"].eq("0"), "ex"].iloc[0] if any(tabla_vida["Edad"].eq("0")) else np.nan
                l0 = tabla_vida.loc[tabla_vida["Edad"].eq("0"), "lx"].iloc[0] if any(tabla_vida["Edad"].eq("0")) else np.nan
                l65 = tabla_vida.loc[tabla_vida["Edad"].eq("65"), "lx"].iloc[0] if any(tabla_vida["Edad"].eq("65")) else np.nan
                l80 = tabla_vida.loc[tabla_vida["Edad"].eq("80"), "lx"].iloc[0] if any(tabla_vida["Edad"].eq("80")) else np.nan

                c1, c2, c3 = st.columns(3)
                c1.metric("Esperanza de vida al nacer", f"{e0:.2f}" if pd.notna(e0) else "N/D", "años")
                c2.metric("Supervivientes a 65", formatear_entero(l65), "de 100.000 iniciales")
                c3.metric("Supervivientes a 80", formatear_entero(l80), "de 100.000 iniciales")

                chart_line(
                    tabla_vida,
                    x="Edad",
                    y="lx",
                    color=None,
                    title="Función de supervivencia lx",
                    tooltip=["Edad", alt.Tooltip("lx:Q", format=".0f")]
                )
                chart_line(
                    tabla_vida,
                    x="Edad",
                    y="ex",
                    color=None,
                    title="Esperanza de vida restante por edad exacta ex",
                    tooltip=["Edad", alt.Tooltip("ex:Q", format=".2f")]
                )

                caja_exposicion(
                    "Cómo explicarlo en exposición",
                    f"La esperanza de vida al nacer es de **{formatear_numero(e0)} años**. "
                    "La curva de supervivencia se mantiene alta en edades tempranas y medias, y cae con mayor rapidez en edades avanzadas. "
                    "Esto indica que la mayor concentración de la mortalidad ocurre en la vejez, que es el patrón esperado en poblaciones con mortalidad relativamente baja."
                )

with tab_fecundidad:
    st.header("👶 Fecundidad en Cundinamarca – 2024")

    if ruta_excel_fecundidad is None:
        st.error("No se encontró el archivo Excel de fecundidad. Verifica la ruta configurada o ubica el archivo en la misma carpeta del app.py.")
        st.code(RUTA_EXCEL_FECUNDIDAD)
    else:
        try:
            hojas_fec = cargar_hojas_excel(ruta_excel_fecundidad)
            fec = parse_fecundidad(hojas_fec)
            tabla_vida_mujeres = parse_tabla_vida_fecundidad(hojas_fec)
            st.success("Archivo de fecundidad 2024 cargado correctamente.")
        except Exception as e:
            st.error("No fue posible cargar o interpretar el Excel de fecundidad.")
            st.exception(e)
            st.stop()

        nacimientos_fec = fec["nacimientos"]
        poblacion_mujeres_fec = fec["poblacion_mujeres"]
        base_fec = fec["base_fecundidad"]
        tef = fec["tef"]
        indicadores_fec = fec["indicadores"]
        indicadores_base_fec = fec["indicadores_base"]
        pest = fec["poblacion_estacionaria"]
        tnr_edad = fec["tnr_edad"]

        tbn = valor_indicador(indicadores_fec, "Tasa Bruta de Natalidad")
        tgf = valor_indicador(indicadores_fec, "Tasa General")
        isf = valor_indicador(indicadores_fec, "Índice Sintético|Indice Sintetico|ISF")
        emm = valor_indicador(indicadores_fec, "Edad Media")
        tbr = valor_indicador(indicadores_fec, "Tasa Bruta de Reproductividad")
        tnr_total = valor_indicador(indicadores_fec, "Tasa Neta")

        subf1, subf2, subf3, subf4, subf5, subf6 = st.tabs([
            "🏠 Resumen",
            "📘 Fórmulas",
            "📊 Nacimientos y población",
            "📈 TEF por edad",
            "🧮 Indicadores sintéticos",
            "👩 Reproducción y tabla de vida",
        ])

        with subf1:
            st.subheader("Resumen general de fecundidad")

            c1, c2, c3, c4, c5, c6 = st.columns(6)
            c1.metric("TBN", f"{tbn:.3f}" if pd.notna(tbn) else "N/D", "por 1.000 hab.")
            c2.metric("TGF", f"{tgf:.2f}" if pd.notna(tgf) else "N/D", "por 1.000 mujeres")
            c3.metric("ISF", f"{isf:.3f}" if pd.notna(isf) else "N/D", "hijos por mujer")
            c4.metric("EMM", f"{emm:.2f}" if pd.notna(emm) else "N/D", "años")
            c5.metric("TBR", f"{tbr:.3f}" if pd.notna(tbr) else "N/D", "hijas por mujer")
            c6.metric("TNR", f"{tnr_total:.3f}" if pd.notna(tnr_total) else "N/D", "hijas sobrevivientes")

            caja_exposicion(
                "Interpretación",
                f"En 2024, Cundinamarca registra una **Tasa Bruta de Natalidad de {formatear_numero(tbn, 3)} nacimientos por cada 1.000 habitantes**. "
                f"La **Tasa General de Fecundidad es {formatear_numero(tgf, 2)} nacimientos por cada 1.000 mujeres de 15 a 49 años**. "
                f"El **Índice Sintético de Fecundidad es {formatear_numero(isf, 3)} hijos por mujer**, lo que indica un nivel bajo de fecundidad. "
                f"La edad media materna es **{formatear_numero(emm, 2)} años**, por lo que la maternidad se concentra principalmente en la adultez joven."
            )

            st.markdown("### Datos base de cálculo")
            explicacion_tabla(
                "Esta tabla presenta los datos generales que sirven de base para los indicadores: población media, nacimientos totales, "
                "nacimientos de mujeres de 15 a 49 años y población femenina en edad fértil."
            )
            tabla_estilizada(indicadores_base_fec, columnas_decimales=["Valor"])

            st.markdown("### Indicadores principales")
            tabla_estilizada(indicadores_fec, columnas_decimales=["Valor"])

        with subf2:
            st.subheader("Fórmulas y explicación conceptual")

            bloque_formula(
                titulo="Tasa Bruta de Natalidad (TBN)",
                formula_latex=r"TBN = \frac{N}{P} \times 1000",
                explicacion="La TBN mide la frecuencia general de nacimientos dentro de toda la población del departamento.",
                elementos=[
                    r"$N$: total de nacimientos ocurridos durante el año.",
                    r"$P$: población media o población total del departamento.",
                    r"$1000$: permite expresar el resultado por cada mil habitantes.",
                ],
                interpretacion="Se interpreta como el número de nacimientos ocurridos por cada 1.000 habitantes. Es una medida general, pero no considera cuántas mujeres están en edad fértil."
            )

            bloque_formula(
                titulo="Tasa General de Fecundidad (TGF)",
                formula_latex=r"TGF = \frac{N_{15-49}}{M_{15-49}} \times 1000",
                explicacion="La TGF relaciona los nacimientos con las mujeres en edad fértil, por eso es más específica que la TBN.",
                elementos=[
                    r"$N_{15-49}$: nacimientos de madres entre 15 y 49 años.",
                    r"$M_{15-49}$: mujeres de 15 a 49 años.",
                    r"$1000$: expresa el resultado por cada mil mujeres en edad fértil.",
                ],
                interpretacion="Indica cuántos nacimientos se presentan por cada 1.000 mujeres en edad reproductiva. Permite evaluar mejor la intensidad de la fecundidad."
            )

            bloque_formula(
                titulo="Tasa Específica de Fecundidad por Edad (TEF)",
                formula_latex=r"f_x = \frac{N_x}{M_x}",
                explicacion="La TEF mide la fecundidad dentro de cada grupo de edad de la madre.",
                elementos=[
                    r"$f_x$: tasa específica de fecundidad del grupo de edad $x$.",
                    r"$N_x$: nacimientos de madres del grupo de edad $x$.",
                    r"$M_x$: mujeres del grupo de edad $x$.",
                    r"Si se multiplica por 1.000, se interpreta como nacimientos por cada mil mujeres de ese grupo.",
                ],
                interpretacion="Permite identificar las edades donde se concentra la fecundidad. Normalmente los valores más altos se ubican entre los 20 y 34 años."
            )

            bloque_formula(
                titulo="Índice Sintético de Fecundidad (ISF)",
                formula_latex=r"ISF = 5 \sum f_x",
                explicacion="El ISF resume las tasas específicas de fecundidad en un solo indicador.",
                elementos=[
                    r"$f_x$: tasa específica de fecundidad de cada grupo de edad.",
                    r"$5$: amplitud de los grupos quinquenales de edad.",
                    r"$\sum f_x$: suma de las tasas específicas de fecundidad.",
                ],
                interpretacion="Indica cuántos hijos tendría en promedio una mujer si durante toda su vida fértil experimentara las tasas observadas en 2024."
            )

            bloque_formula(
                titulo="Edad Media Materna (EMM)",
                formula_latex=r"EMM = \frac{\sum (x \cdot f_x)}{\sum f_x}",
                explicacion="La EMM muestra la edad promedio a la que ocurre la maternidad, ponderando cada grupo de edad por su fecundidad.",
                elementos=[
                    r"$x$: marca de clase o edad media del grupo.",
                    r"$f_x$: tasa específica de fecundidad del grupo.",
                    r"$\sum f_x$: suma total de las tasas específicas.",
                ],
                interpretacion="Una EMM cercana a la adultez joven indica que la mayoría de los nacimientos se concentran en edades entre 20 y 34 años."
            )

            bloque_formula(
                titulo="Tasa Bruta de Reproductividad y Tasa Neta de Reproducción",
                formula_latex=r"TNR = \sum (f_x \cdot L_x)",
                explicacion="Estos indicadores analizan la capacidad de reemplazo generacional mediante nacimientos femeninos y supervivencia femenina.",
                elementos=[
                    r"$TBR$: hijas nacidas por mujer, sin descontar mortalidad femenina.",
                    r"$TNR$: hijas sobrevivientes por mujer, incorporando la supervivencia femenina.",
                    r"$L_x$: supervivencia o población estacionaria femenina asociada a cada edad.",
                ],
                interpretacion="Si la TNR es menor que 1, cada generación de mujeres no alcanza a reemplazarse completamente bajo las condiciones actuales."
            )

        with subf3:
            st.subheader("Nacimientos y población femenina en edad fértil")

            st.markdown("### Nacimientos por edad de la madre y sexo del nacido vivo")
            explicacion_tabla(
                "La tabla muestra cuántos nacimientos se registraron en cada grupo de edad de la madre y cómo se distribuyen por sexo del nacido vivo. "
                "Esta información permite identificar en qué edades se concentra la maternidad."
            )
            tabla_estilizada(nacimientos_fec, columnas_decimales=["Nacimientos_total", "Varones", "Mujeres"])

            if not nacimientos_fec.empty:
                chart_area_barras(
                    nacimientos_fec,
                    x="Edad_grupo",
                    y="Nacimientos_total",
                    title="Nacimientos por grupo de edad de la madre – Cundinamarca 2024",
                    tooltip=["Edad_grupo", "Nacimientos_total", "Varones", "Mujeres"]
                )

                nac_long = nacimientos_fec.melt(
                    id_vars="Edad_grupo",
                    value_vars=["Varones", "Mujeres"],
                    var_name="Sexo_nacido_vivo",
                    value_name="Nacimientos"
                )
                chart = (
                    alt.Chart(nac_long)
                    .mark_bar()
                    .encode(
                        x=alt.X("Edad_grupo:N", title="Edad de la madre", sort=None),
                        y=alt.Y("Nacimientos:Q", title="Nacimientos"),
                        color=alt.Color("Sexo_nacido_vivo:N", title="Sexo del nacido vivo"),
                        tooltip=["Edad_grupo", "Sexo_nacido_vivo", "Nacimientos"]
                    )
                    .properties(height=390, title="Nacimientos por edad de la madre y sexo del nacido vivo")
                )
                st.altair_chart(chart, use_container_width=True)

            st.markdown("### Población femenina de 15 a 49 años")
            explicacion_tabla(
                "Esta tabla presenta la población femenina expuesta al riesgo reproductivo. Es el denominador usado para calcular las tasas de fecundidad."
            )
            tabla_estilizada(poblacion_mujeres_fec, columnas_decimales=["Mujeres_2024", "Marca_clase"])

            if not poblacion_mujeres_fec.empty:
                chart_area_barras(
                    poblacion_mujeres_fec,
                    x="Edad_grupo",
                    y="Mujeres_2024",
                    title="Mujeres en edad fértil por grupo de edad – Cundinamarca 2024",
                    tooltip=["Edad_grupo", "Mujeres_2024", "Marca_clase"]
                )

            st.markdown("### Base integrada de fecundidad")
            explicacion_tabla(
                "Esta tabla une nacimientos y población femenina. Permite ver simultáneamente el numerador y el denominador de las tasas específicas."
            )
            tabla_estilizada(base_fec, columnas_porcentaje=["Participacion_nacimientos"], columnas_decimales=["Razon_sexo_nacimiento"])

            if not base_fec.empty:
                grupo_max = base_fec.sort_values("Nacimientos_total", ascending=False).iloc[0]
                caja_exposicion(
                    "Interpretación",
                    f"El mayor número de nacimientos se concentra en el grupo **{grupo_max['Edad_grupo']}**, con **{formatear_entero(grupo_max['Nacimientos_total'])} nacimientos**. "
                    "Esto indica que la fecundidad del departamento se concentra principalmente en edades adultas jóvenes, no en edades extremas del periodo reproductivo."
                )

        with subf4:
            st.subheader("Tasas específicas de fecundidad por edad")

            bloque_formula(
                titulo="Tasa Específica de Fecundidad",
                formula_latex=r"TEF_x = \frac{N_x}{M_x} \times 1000",
                explicacion="La TEF muestra la intensidad de la fecundidad en cada grupo de edad de la madre.",
                elementos=[
                    r"$N_x$: nacimientos de madres del grupo de edad $x$.",
                    r"$M_x$: mujeres del grupo de edad $x$.",
                    r"$1000$: expresa el resultado por cada mil mujeres de ese grupo."
                ],
                interpretacion="Sirve para identificar el calendario de la fecundidad: las edades donde la maternidad ocurre con mayor frecuencia."
            )

            explicacion_tabla(
                "La tabla contiene la TEF en forma decimal y la TEF multiplicada por 1.000. Para exposición es más fácil usar TEF*1000, porque se lee como nacimientos por cada mil mujeres."
            )
            tabla_estilizada(tef, columnas_decimales=["TEF", "TEF_1000", "TEF_femenina", "TEF_femenina_1000"])

            if not tef.empty:
                chart_line(
                    tef,
                    x="Edad_grupo",
                    y="TEF_1000",
                    color=None,
                    title="Curva de fecundidad específica por edad – TEF por 1.000 mujeres",
                    tooltip=["Edad_grupo", alt.Tooltip("TEF_1000:Q", format=".3f")]
                )

                tef_long = tef.melt(
                    id_vars="Edad_grupo",
                    value_vars=["TEF_1000", "TEF_femenina_1000"],
                    var_name="Indicador",
                    value_name="Tasa"
                )
                tef_long["Indicador"] = tef_long["Indicador"].replace({
                    "TEF_1000": "TEF total por 1.000",
                    "TEF_femenina_1000": "TEF femenina por 1.000"
                })
                chart_line(
                    tef_long,
                    x="Edad_grupo",
                    y="Tasa",
                    color="Indicador",
                    title="TEF total y TEF femenina por grupo de edad",
                    tooltip=["Edad_grupo", "Indicador", alt.Tooltip("Tasa:Q", format=".3f")]
                )

                edad_pico = tef.sort_values("TEF_1000", ascending=False).iloc[0]
                caja_exposicion(
                    "Interpretación",
                    f"El pico de fecundidad se ubica en el grupo **{edad_pico['Edad_grupo']}**, con **{edad_pico['TEF_1000']:.2f} nacimientos por cada 1.000 mujeres**. "
                    "Después de los 30 años la fecundidad empieza a descender y cae con fuerza desde los 40 años."
                )

        with subf5:
            st.subheader("Indicadores sintéticos de fecundidad")

            tabla_estilizada(indicadores_fec, columnas_decimales=["Valor"])

            c1, c2, c3, c4, c5, c6 = st.columns(6)
            c1.metric("TBN", f"{tbn:.3f}" if pd.notna(tbn) else "N/D")
            c2.metric("TGF", f"{tgf:.2f}" if pd.notna(tgf) else "N/D")
            c3.metric("ISF", f"{isf:.3f}" if pd.notna(isf) else "N/D")
            c4.metric("EMM", f"{emm:.2f}" if pd.notna(emm) else "N/D")
            c5.metric("TBR", f"{tbr:.3f}" if pd.notna(tbr) else "N/D")
            c6.metric("TNR", f"{tnr_total:.3f}" if pd.notna(tnr_total) else "N/D")

            indicadores_graf = indicadores_fec.copy()
            chart_bar(
                indicadores_graf,
                x="Indicador",
                y="Valor",
                title="Indicadores sintéticos de fecundidad – Cundinamarca 2024",
                horizontal=False,
                tooltip=["Indicador", alt.Tooltip("Valor:Q", format=".3f"), "Unidad"]
            )

            caja_exposicion(
                "Interpretación",
                f"El **ISF de {formatear_numero(isf, 3)} hijos por mujer** está por debajo del nivel de reemplazo demográfico aproximado de 2,1 hijos por mujer. "
                f"La **TBR de {formatear_numero(tbr, 3)} hijas por mujer** y la **TNR de {formatear_numero(tnr_total, 3)} hijas sobrevivientes por mujer** también se ubican por debajo de 1. "
                "Esto indica que, bajo estas condiciones de fecundidad y mortalidad femenina, la generación de mujeres no se reemplazaría completamente."
            )

        with subf6:
            st.subheader("Población estacionaria, reproducción y tabla de vida femenina")

            st.markdown("### Población estacionaria femenina")
            explicacion_tabla(
                "La población estacionaria se usa como apoyo para analizar la reproducción neta, incorporando la supervivencia femenina por edad."
            )
            tabla_estilizada(pest, columnas_decimales=["Poblacion_estacionaria"])

            if not pest.empty:
                chart_area_barras(
                    pest,
                    x="Edad_grupo",
                    y="Poblacion_estacionaria",
                    title="Población estacionaria femenina por edad",
                    tooltip=["Edad_grupo", alt.Tooltip("Poblacion_estacionaria:Q", format=".0f")]
                )

            st.markdown("### Tasa Neta de Reproducción por edad")
            explicacion_tabla(
                "La TNR por edad muestra qué grupos aportan más al reemplazo generacional, considerando nacimientos femeninos y supervivencia."
            )
            tabla_estilizada(tnr_edad, columnas_decimales=["TNR"])

            if not tnr_edad.empty:
                chart_line(
                    tnr_edad,
                    x="Edad_grupo",
                    y="TNR",
                    color=None,
                    title="Aporte por edad a la Tasa Neta de Reproducción",
                    tooltip=["Edad_grupo", alt.Tooltip("TNR:Q", format=".4f")]
                )

            caja_exposicion(
                "Interpretación",
                f"La TNR total es **{formatear_numero(tnr_total, 3)}**. Como es menor que 1, indica que cada mujer dejaría menos de una hija sobreviviente en promedio. "
                "En términos demográficos, esto se interpreta como un nivel de reproducción insuficiente para reemplazar completamente a la generación actual."
            )

            st.markdown("### Tabla de vida femenina")
            bloque_formula(
                titulo="Esperanza de vida femenina en la tabla de vida",
                formula_latex=r"e_x = \frac{T_x}{l_x}",
                explicacion="La tabla de vida femenina permite incorporar la supervivencia de las mujeres en el análisis de reproducción.",
                elementos=[
                    r"$l_x$: mujeres sobrevivientes a la edad exacta $x$ dentro de una cohorte hipotética.",
                    r"$T_x$: años-persona que restan por vivir desde la edad $x$.",
                    r"$e_x$: esperanza de vida restante a la edad $x$.",
                ],
                interpretacion="Esta tabla se usa porque la reproducción neta no depende solo de nacimientos, sino también de la supervivencia femenina hasta las edades reproductivas."
            )
            tabla_estilizada(tabla_vida_mujeres, columnas_decimales=["mx", "nqx", "npx", "ex"])

            if not tabla_vida_mujeres.empty:
                ev0 = tabla_vida_mujeres.loc[tabla_vida_mujeres["Edad"].eq("0"), "ex"].iloc[0] if any(tabla_vida_mujeres["Edad"].eq("0")) else np.nan
                c1, c2, c3 = st.columns(3)
                c1.metric("Esperanza de vida femenina al nacer", f"{ev0:.2f}" if pd.notna(ev0) else "N/D", "años")
                c2.metric("lx a los 15 años", formatear_entero(tabla_vida_mujeres.loc[tabla_vida_mujeres["Edad"].eq("15"), "lx"].iloc[0]) if any(tabla_vida_mujeres["Edad"].eq("15")) else "N/D")
                c3.metric("lx a los 49 aprox.", formatear_entero(tabla_vida_mujeres.loc[tabla_vida_mujeres["Edad"].eq("45"), "lx"].iloc[0]) if any(tabla_vida_mujeres["Edad"].eq("45")) else "N/D")

                chart_line(
                    tabla_vida_mujeres,
                    x="Edad",
                    y="lx",
                    color=None,
                    title="Supervivientes femeninas lx",
                    tooltip=["Edad", alt.Tooltip("lx:Q", format=".0f")]
                )
                chart_line(
                    tabla_vida_mujeres,
                    x="Edad",
                    y="ex",
                    color=None,
                    title="Esperanza de vida femenina restante ex",
                    tooltip=["Edad", alt.Tooltip("ex:Q", format=".2f")]
                )



with tab_estructura:
    st.header("🏛️ Estructura poblacional de Cundinamarca – 2024")

    try:
        df_mig = cargar_migracion(ruta_csv_migracion)
        res_mig = resumen_migracion(df_mig)
        st.success("Base de estructura poblacional 2024 cargada correctamente.")
    except Exception as e:
        st.error("No fue posible cargar o interpretar la base de estructura poblacional.")
        st.exception(e)
        st.stop()

    sube1, sube2, sube3, sube4 = st.tabs([
        "👥 Pirámide poblacional",
        "🏙️ Distribución urbana/rural",
        "📊 Municipios urbanos y rurales",
        "📈 Cambio poblacional 2023-2024",
    ])

    with sube1:
        st.subheader("Pirámide poblacional por edad y sexo")

        st.markdown("""
        Esta sección se deja dentro de **Estructura** porque describe cómo se distribuye la población
        de Cundinamarca por edad y sexo. No mide migración directamente; muestra la composición de la población
        expuesta a los fenómenos demográficos.
        """)

        explicacion_tabla(
            "La pirámide se construye con las columnas PH y PM de la hoja TEM_Dpto_EyS 2024. "
            "PH corresponde a la población masculina de cada grupo de edad y PM corresponde a la población femenina. "
            "La base de la pirámide representa los grupos más jóvenes y la parte superior los grupos de mayor edad."
        )

        if "tem_eys_sin_total" in globals() and not tem_eys_sin_total.empty and {"Edad_grupo", "PH", "PM"}.issubset(tem_eys_sin_total.columns):
            piramide_base = tem_eys_sin_total[["Edad_grupo", "PH", "PM"]].copy()
            piramide_base = piramide_base.dropna(subset=["Edad_grupo"])
            piramide_base = piramide_base[
                ~piramide_base["Edad_grupo"].astype(str).str.contains("Total|Totales", case=False, na=False)
            ].copy()
            piramide_base["orden"] = range(len(piramide_base))

            piramide_long = piramide_base.melt(
                id_vars=["Edad_grupo", "orden"],
                value_vars=["PH", "PM"],
                var_name="Sexo",
                value_name="Poblacion"
            )

            piramide_long["Sexo"] = piramide_long["Sexo"].replace({
                "PH": "Hombres",
                "PM": "Mujeres"
            })

            piramide_long["Poblacion"] = pd.to_numeric(piramide_long["Poblacion"], errors="coerce")
            piramide_long["Poblacion_grafico"] = np.where(
                piramide_long["Sexo"].eq("Hombres"),
                -piramide_long["Poblacion"],
                piramide_long["Poblacion"]
            )

            piramide = (
                alt.Chart(piramide_long)
                .mark_bar()
                .encode(
                    y=alt.Y(
                        "Edad_grupo:N",
                        sort=alt.EncodingSortField(field="orden", order="descending"),
                        title="Grupo de edad"
                    ),
                    x=alt.X(
                        "Poblacion_grafico:Q",
                        title="Población",
                        axis=alt.Axis(labelExpr="format(abs(datum.value), ',.0f')")
                    ),
                    color=alt.Color(
                        "Sexo:N",
                        title="Sexo",
                        scale=alt.Scale(
                            domain=["Hombres", "Mujeres"],
                            range=["#2563EB", "#DB2777"]
                        )
                    ),
                    tooltip=[
                        "Edad_grupo",
                        "Sexo",
                        alt.Tooltip("Poblacion:Q", title="Población", format=",.0f")
                    ]
                )
                .properties(
                    height=520,
                    title="Pirámide poblacional de Cundinamarca 2024"
                )
            )

            st.altair_chart(piramide, use_container_width=True)

            total_hombres_piramide = piramide_base["PH"].sum()
            total_mujeres_piramide = piramide_base["PM"].sum()
            total_piramide = total_hombres_piramide + total_mujeres_piramide

            cph, cpm, cpt = st.columns(3)
            cph.metric("Población masculina", formatear_entero(total_hombres_piramide))
            cpm.metric("Población femenina", formatear_entero(total_mujeres_piramide))
            cpt.metric("Población total", formatear_entero(total_piramide))

            caja_exposicion(
                "Interpretación",
                "La pirámide permite observar la estructura de la población por edades. "
                "Esta lectura es importante porque los indicadores de mortalidad, fecundidad y migración se entienden mejor "
                "cuando se conoce la composición por edad y sexo. Los grupos adultos mayores tienden a concentrar mayor mortalidad, "
                "mientras que las edades jóvenes y adultas son claves para interpretar fecundidad y posibles movimientos migratorios."
            )
        else:
            st.warning("No se encontraron las columnas PH y PM necesarias para construir la pirámide poblacional.")

    with sube2:
        st.subheader("Distribución de la población por área: cabecera y rural")

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Población total", formatear_entero(res_mig["total"]))
        c2.metric("Cabecera municipal", formatear_entero(res_mig["cabecera"]), formatear_porcentaje(res_mig["pct_cabecera"]))
        c3.metric("Centros poblados y rural disperso", formatear_entero(res_mig["rural"]), formatear_porcentaje(res_mig["pct_rural"]))
        c4.metric("Municipios", formatear_entero(len(df_mig)))

        distribucion_total = pd.DataFrame({
            "Área": ["Cabecera municipal", "Centros poblados y rural disperso"],
            "Población": [res_mig["cabecera"], res_mig["rural"]],
            "Proporción": [res_mig["pct_cabecera"], res_mig["pct_rural"]],
        })

        st.markdown("### Distribución total departamental")
        explicacion_tabla(
            "La cabecera municipal corresponde al área urbana principal de cada municipio. La categoría rural agrupa centros poblados "
            "y rural disperso. Esta tabla permite ver si la población del departamento se concentra más en áreas urbanas o rurales."
        )
        tabla_estilizada(distribucion_total, columnas_porcentaje=["Proporción"])

        chart_dist = (
            alt.Chart(distribucion_total)
            .mark_bar()
            .encode(
                x=alt.X("Área:N", title="Área"),
                y=alt.Y("Población:Q", title="Población"),
                tooltip=["Área", alt.Tooltip("Población:Q", format=",.0f"), alt.Tooltip("Proporción:Q", format=".2%")]
            )
            .properties(height=390, title="Distribución poblacional urbana/rural de Cundinamarca 2024")
        )
        st.altair_chart(chart_dist, use_container_width=True)

        tabla_area = df_mig[[
            "Municipio", "Cabecera", "Rural", "Total", "Pct_cabecera", "Pct_rural", "Clasificacion"
        ]].sort_values("Total", ascending=False)

        st.markdown("### Tabla municipal por área")
        tabla_estilizada(tabla_area, columnas_porcentaje=["Pct_cabecera", "Pct_rural"])

        caja_exposicion(
            "Interpretación",
            f"En Cundinamarca, la mayor parte de la población se concentra en cabeceras municipales: "
            f"**{formatear_porcentaje(res_mig['pct_cabecera'])}** del total departamental. "
            f"La población rural representa **{formatear_porcentaje(res_mig['pct_rural'])}**. "
            "Esto indica que el departamento tiene una estructura mayoritariamente urbana, aunque conserva municipios con fuerte peso rural."
        )

    with sube3:
        st.subheader("Municipios con mayor peso urbano y rural")

        top_urbanos = df_mig.sort_values("Pct_cabecera", ascending=False).head(10).copy()
        top_rurales = df_mig.sort_values("Pct_rural", ascending=False).head(10).copy()
        top_pob_rural = df_mig.sort_values("Rural", ascending=False).head(10).copy()
        top_total = df_mig.sort_values("Total", ascending=False).head(10).copy()

        colu, colr = st.columns(2)
        with colu:
            st.markdown("### Municipios más urbanos")
            tabla_estilizada(
                top_urbanos[["Municipio", "Cabecera", "Total", "Pct_cabecera"]],
                columnas_porcentaje=["Pct_cabecera"]
            )
        with colr:
            st.markdown("### Municipios más rurales")
            tabla_estilizada(
                top_rurales[["Municipio", "Rural", "Total", "Pct_rural"]],
                columnas_porcentaje=["Pct_rural"]
            )

        grafico_barras_horizontales(
            top_urbanos,
            campo_x="Pct_cabecera",
            campo_y="Municipio",
            titulo="Top 10 municipios con mayor proporción urbana",
            tooltip=["Municipio", alt.Tooltip("Pct_cabecera:Q", format=".2%"), alt.Tooltip("Cabecera:Q", format=",.0f"), alt.Tooltip("Total:Q", format=",.0f")]
        )

        grafico_barras_horizontales(
            top_rurales,
            campo_x="Pct_rural",
            campo_y="Municipio",
            titulo="Top 10 municipios con mayor proporción rural",
            tooltip=["Municipio", alt.Tooltip("Pct_rural:Q", format=".2%"), alt.Tooltip("Rural:Q", format=",.0f"), alt.Tooltip("Total:Q", format=",.0f")]
        )

        st.markdown("### Municipios con mayor población total y rural absoluta")
        col1, col2 = st.columns(2)
        with col1:
            grafico_barras_horizontales(
                top_total,
                campo_x="Total",
                campo_y="Municipio",
                titulo="Top 10 municipios con mayor población total",
                tooltip=["Municipio", alt.Tooltip("Total:Q", format=",.0f"), alt.Tooltip("Pct_cabecera:Q", format=".2%"), alt.Tooltip("Pct_rural:Q", format=".2%")]
            )
        with col2:
            grafico_barras_horizontales(
                top_pob_rural,
                campo_x="Rural",
                campo_y="Municipio",
                titulo="Top 10 municipios con mayor población rural absoluta",
                tooltip=["Municipio", alt.Tooltip("Rural:Q", format=",.0f"), alt.Tooltip("Total:Q", format=",.0f"), alt.Tooltip("Pct_rural:Q", format=".2%")]
            )

        conteo_clasificacion = df_mig["Clasificacion"].value_counts().reset_index()
        conteo_clasificacion.columns = ["Clasificacion", "Municipios"]

        st.markdown("### Clasificación general de municipios")
        tabla_estilizada(conteo_clasificacion)
        chart_bar(
            conteo_clasificacion,
            x="Clasificacion",
            y="Municipios",
            title="Número de municipios según predominio urbano/rural",
            tooltip=["Clasificacion", "Municipios"]
        )

        caja_exposicion(
            "Interpretación",
            "Esta sección permite diferenciar dos lecturas. La primera es relativa: municipios con mayor porcentaje urbano o rural. "
            "La segunda es absoluta: municipios que concentran más población total o más población rural en número de habitantes. "
            "Un municipio puede ser muy rural en porcentaje, pero no necesariamente tener la mayor cantidad absoluta de población rural."
        )

    with sube4:
        st.subheader("Cambio poblacional entre 2023 y 2024")

        st.markdown("""
        Esta sección muestra el cambio poblacional municipal entre 2023 y 2024. Este cambio no se presenta como migración,
        sino como una descripción de la variación del volumen poblacional entre dos años.
        """)

        bloque_formula(
            titulo="Cambio poblacional observado",
            formula_latex=r"\Delta P = P_{2024} - P_{2023}",
            explicacion="Este indicador mide cuánto cambió la población total de un municipio entre 2023 y 2024.",
            elementos=[
                r"$\Delta P$: cambio poblacional observado.",
                r"$P_{2024}$: población proyectada para 2024.",
                r"$P_{2023}$: población proyectada para 2023.",
            ],
            interpretacion=(
                "Si el resultado es positivo, el municipio aumentó su población. Si es negativo, la redujo. "
                "Este cálculo describe el cambio total, pero no separa cuánto corresponde a migración, natalidad o mortalidad."
            )
        )

        tabla_cambio = df_mig[[
            "Municipio", "Total_2023", "Total", "Cambio_2023_2024", "Crecimiento_pct_2023_2024", "Tasa_cambio_1000"
        ]].sort_values("Cambio_2023_2024", ascending=False)

        st.markdown("### Tabla de cambio poblacional")
        tabla_estilizada(tabla_cambio, columnas_porcentaje=["Crecimiento_pct_2023_2024"], columnas_decimales=["Tasa_cambio_1000"])

        c1, c2 = st.columns(2)
        c1.metric("Cambio total departamental", formatear_entero(res_mig["cambio_total"]))
        c2.metric("Tasa de cambio departamental", f"{res_mig['tasa_cambio']:.2f}" if pd.notna(res_mig["tasa_cambio"]) else "N/D", "por 1.000 hab.")

        top_ganan = df_mig.sort_values("Cambio_2023_2024", ascending=False).head(10)
        top_pierden = df_mig.sort_values("Cambio_2023_2024", ascending=True).head(10)

        st.markdown("### Municipios con mayor aumento de población")
        grafico_barras_horizontales(
            top_ganan,
            campo_x="Cambio_2023_2024",
            campo_y="Municipio",
            titulo="Top 10 municipios con mayor aumento poblacional 2023-2024",
            tooltip=["Municipio", alt.Tooltip("Cambio_2023_2024:Q", format=",.0f"), alt.Tooltip("Tasa_cambio_1000:Q", format=".2f")]
        )

        st.markdown("### Municipios con mayor disminución de población")
        grafico_barras_horizontales(
            top_pierden,
            campo_x="Cambio_2023_2024",
            campo_y="Municipio",
            titulo="Top 10 municipios con mayor disminución poblacional 2023-2024",
            tooltip=["Municipio", alt.Tooltip("Cambio_2023_2024:Q", format=",.0f"), alt.Tooltip("Tasa_cambio_1000:Q", format=".2f")]
        )

        caja_exposicion(
            "Interpretación",
            "El cambio poblacional permite identificar municipios que aumentan o reducen su volumen entre 2023 y 2024. "
            "Esta sección se conserva dentro de Estructura porque describe distribución y volumen poblacional, no flujos migratorios de origen-destino."
        )


with tab_migracion:
    st.header("🧭 Migración interna: cuadros departamentales")

    st.markdown("""
    Esta pestaña se centra únicamente en los cuadros de migración solicitados. La lectura se basa en las medidas vistas en clase:
    inmigrantes, emigrantes, migración neta, migración bruta, porcentajes de inmigración y emigración e índice de eficacia migratoria.
    En cada imagen se resalta el departamento de **Cundinamarca**.
    """)

    submig1, submig2 = st.tabs([
        "📘 Fórmulas de lectura",
        "📄 Cuadros de migración"
    ])

    with submig1:
        st.subheader("Fórmulas básicas para leer los cuadros")

        bloque_formula(
            titulo="Inmigrantes y emigrantes",
            formula_latex=r"I_i = N_{\cdot i} - N_{ii} \qquad E_i = N_{i \cdot} - N_{ii}",
            explicacion=(
                "En una matriz de migración, los inmigrantes son quienes residen actualmente en un territorio pero nacieron "
                "o residían antes en otro. Los emigrantes son quienes nacieron o residían antes en el territorio, pero actualmente viven fuera de él."
            ),
            elementos=[
                r"$I_i$: inmigrantes del territorio $i$.",
                r"$E_i$: emigrantes del territorio $i$.",
                r"$N_{ii}$: no migrantes o población ubicada en la diagonal de la matriz.",
                r"$N_{\cdot i}$: población residente actual en el territorio $i$.",
                r"$N_{i \cdot}$: población nacida o residente anterior en el territorio $i$."
            ],
            interpretacion=(
                "Estas columnas permiten saber si Cundinamarca recibe más población de la que expulsa, o si ocurre lo contrario."
            )
        )

        bloque_formula(
            titulo="Migración neta y migración bruta",
            formula_latex=r"MN_i = I_i - E_i \qquad MB_i = I_i + E_i",
            explicacion=(
                "La migración neta muestra el saldo entre llegadas y salidas. La migración bruta muestra el volumen total "
                "de movimientos, sin importar la dirección."
            ),
            elementos=[
                r"$MN_i$: migración neta del territorio $i$.",
                r"$MB_i$: migración bruta del territorio $i$.",
                r"$I_i$: inmigrantes.",
                r"$E_i$: emigrantes."
            ],
            interpretacion=(
                "Si la migración neta es positiva, el territorio gana población por migración. Si es negativa, pierde población. "
                "La migración bruta siempre es positiva porque suma entradas y salidas."
            )
        )

        bloque_formula(
            titulo="Porcentajes de inmigración, emigración y migración neta",
            formula_latex=r"\%I_i = \frac{I_i}{N_{\cdot i}} \qquad \%E_i = \frac{E_i}{N_{i \cdot}} \qquad \%MN_i = \frac{MN_i}{N_{\cdot i}}",
            explicacion=(
                "Estas medidas relativas permiten comparar departamentos de distinto tamaño. No basta mirar valores absolutos, "
                "porque un departamento grande casi siempre tendrá más migrantes en número total."
            ),
            elementos=[
                r"$\%I_i$: proporción o porcentaje de inmigración.",
                r"$\%E_i$: proporción o porcentaje de emigración.",
                r"$\%MN_i$: proporción o porcentaje de migración neta.",
                r"$N_{\cdot i}$: población residente actual.",
                r"$N_{i \cdot}$: población nacida o residente anterior."
            ],
            interpretacion=(
                "Estos porcentajes muestran la intensidad relativa del fenómeno migratorio en cada departamento."
            )
        )

        bloque_formula(
            titulo="Índice de eficacia migratoria",
            formula_latex=r"IEM_i = \frac{MN_i}{MB_i}",
            explicacion=(
                "El índice de eficacia migratoria relaciona el saldo migratorio con el volumen total de movimientos."
            ),
            elementos=[
                r"$IEM_i$: índice de eficacia migratoria.",
                r"$MN_i$: migración neta.",
                r"$MB_i$: migración bruta."
            ],
            interpretacion=(
                "Si el índice es positivo, predominan las entradas. Si es negativo, predominan las salidas. "
                "Si está cerca de cero, hay mucha movilidad pero con saldo equilibrado."
            )
        )

    with submig2:
        st.subheader("Cuadros solicitados")

        cuadros = [
            ("Migración Dpto Nacimiento 2018", RUTA_IMG_MIG_DN_2018),
            ("Migración fecha fija 2018", RUTA_IMG_MIG_FF_2018),
            ("Migración Dpto Nacimiento 2005", RUTA_IMG_MIG_DN_2005),
            ("Migración fecha fija 2005", RUTA_IMG_MIG_FF_2005),
        ]

        for titulo, ruta_img in cuadros:
            st.markdown(f"### {titulo}")

            if ruta_img.exists():
                st.image(str(ruta_img), caption=f"{titulo} – Cundinamarca resaltado", use_container_width=True)
            else:
                st.error(f"No se encontró la imagen: {ruta_img}")
                st.info("Guarda la imagen correspondiente dentro de la carpeta Demografia/Migracion con el nombre indicado.")

            caja_exposicion(
                "Interpretación",
                "En este cuadro se debe leer la fila resaltada de **Cundinamarca**. "
                "La comparación clave es entre inmigrantes y emigrantes: si los inmigrantes son mayores, la migración neta es positiva; "
                "si los emigrantes son mayores, la migración neta es negativa. La migración bruta muestra el volumen total de movilidad, "
                "mientras que el índice de eficacia migratoria resume si el departamento actúa principalmente como receptor o expulsor de población."
            )
