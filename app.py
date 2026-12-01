from __future__ import annotations

import re
import unicodedata
from typing import Any

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots


st.set_page_config(
    page_title="Control de obra | Dashboard ejecutivo",
    page_icon="🏗️",
    layout="wide",
)


# Nombres internos consistentes para los datos demo y los archivos cargados.
COLUMNAS = [
    "Capítulo",
    "Partida",
    "Unidad",
    "Metrado",
    "Presupuesto",
    "Costo Real",
    "Avance Programado %",
    "Avance Real %",
    "Estado",
    "Responsable",
    "Observaciones",
]

ALIAS_COLUMNAS = {
    "capitulo": "Capítulo",
    "chapter": "Capítulo",
    "partida": "Partida",
    "descripcion": "Partida",
    "designacion": "Partida",
    "actividad": "Partida",
    "item description": "Partida",
    "item": "Código",
    "codigo": "Código",
    "unidad": "Unidad",
    "unit": "Unidad",
    "u": "Unidad",
    "metrado": "Metrado",
    "cantidad": "Metrado",
    "cant": "Metrado",
    "qty": "Metrado",
    "quantity": "Metrado",
    "presupuesto": "Presupuesto",
    "total presupuesto": "Presupuesto",
    "presupuesto total": "Presupuesto",
    "monto presupuestado": "Presupuesto",
    "budget": "Presupuesto",
    "total": "Presupuesto",
    "costo real": "Costo Real",
    "costo ejecutado": "Costo Real",
    "gasto real": "Costo Real",
    "gasto": "Costo Real",
    "ejecutado": "Costo Real",
    "actual cost": "Costo Real",
    "avance programado": "Avance Programado %",
    "avance programado %": "Avance Programado %",
    "progreso programado": "Avance Programado %",
    "planned progress": "Avance Programado %",
    "programmed progress": "Avance Programado %",
    "avance real": "Avance Real %",
    "avance real %": "Avance Real %",
    "progreso real": "Avance Real %",
    "actual progress": "Avance Real %",
    "estado": "Estado",
    "status": "Estado",
    "responsable": "Responsable",
    "encargado": "Responsable",
    "responsible": "Responsable",
    "observaciones": "Observaciones",
    "observacion": "Observaciones",
    "comentarios": "Observaciones",
    "observations": "Observaciones",
}


def crear_datos_demo() -> pd.DataFrame:
    """Entrega un conjunto pequeño pero variado para probar el dashboard."""
    return pd.DataFrame(
        [
            ["1. Instalación de faena", "Cierre perimetral provisorio", "m", 120, 3_600_000, 3_420_000, 100, 100, "Completada", "M. Rojas", "Recepción conforme."],
            ["1. Instalación de faena", "Oficinas y bodegas", "m²", 48, 5_800_000, 4_100_000, 100, 72, "En curso", "M. Rojas", "Falta conexión eléctrica definitiva."],
            ["2. Obra gruesa", "Excavación de fundaciones", "m³", 185, 7_400_000, 7_250_000, 100, 98, "En curso", "C. Muñoz", "Pendiente retiro de material en eje C."],
            ["2. Obra gruesa", "Hormigón de fundaciones", "m³", 92, 18_400_000, 14_900_000, 90, 74, "Atrasada", "C. Muñoz", "Revisar disponibilidad de moldajes."],
            ["2. Obra gruesa", "Estructura de acero", "kg", 8200, 32_800_000, 20_600_000, 70, 52, "Crítica", "P. Araya", "Atraso en despacho de perfiles."],
            ["3. Terminaciones", "Tabiquería interior", "m²", 560, 16_800_000, 8_100_000, 55, 42, "En curso", "A. Soto", "Avance según sectorización acordada."],
            ["3. Terminaciones", "Revestimiento de pisos", "m²", 410, 14_350_000, 2_000_000, 30, 12, "Atrasada", "A. Soto", "Esperando entrega de cerámicas."],
            ["3. Terminaciones", "Pintura interior", "m²", 760, 9_120_000, 0, 10, 0, "En curso", "L. Pérez", "Inicio programado para la próxima semana."],
            ["4. Instalaciones", "Red de agua potable", "m", 230, 11_500_000, 9_800_000, 85, 78, "En curso", "J. Díaz", "Prueba de presión parcial aprobada."],
            ["4. Instalaciones", "Canalización eléctrica", "m", 390, 13_650_000, 11_900_000, 95, 92, "En curso", "J. Díaz", "Pendiente certificación de circuito."],
        ],
        columns=COLUMNAS,
    )


def normalizar_texto(valor: Any) -> str:
    texto = "" if pd.isna(valor) else str(valor).strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(caracter for caracter in texto if not unicodedata.combining(caracter))
    return re.sub(r"\s+", " ", texto)


def normalizar_numero(valor: Any) -> float:
    """Convierte números con separadores decimales habituales en Excel."""
    if pd.isna(valor) or valor == "":
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)

    bruto = str(valor).strip()
    if bruto.lower() in {"-", "—", "n/a", "na", "s/i"}:
        return 0.0
    texto = re.sub(r"[^\d,.\-]", "", bruto)
    if not texto:
        raise ValueError(f"Valor numérico no reconocido: {valor!r}")
    if "," in texto and "." in texto:
        decimal = "," if texto.rfind(",") > texto.rfind(".") else "."
        miles = "." if decimal == "," else ","
        texto = texto.replace(miles, "").replace(decimal, ".")
    elif "," in texto:
        partes = texto.split(",")
        texto = "".join(partes) if len(partes[-1]) == 3 and len(partes) > 1 else ".".join(partes)
    elif "." in texto:
        partes = texto.split(".")
        if len(partes) > 1 and len(partes[-1]) == 3:
            texto = "".join(partes)
    try:
        return float(texto)
    except ValueError as error:
        raise ValueError(f"Valor numérico no reconocido: {valor!r}") from error


def buscar_fila_encabezado(datos: pd.DataFrame) -> int:
    """Busca la fila con más encabezados reconocibles, aun con títulos arriba."""
    mejor_fila = -1
    mejor_puntaje = 0
    for indice, fila in datos.head(40).iterrows():
        valores = {normalizar_texto(valor) for valor in fila if not pd.isna(valor)}
        puntaje = sum(valor in ALIAS_COLUMNAS for valor in valores)
        tiene_partida = any(ALIAS_COLUMNAS.get(valor) == "Partida" for valor in valores)
        if puntaje > mejor_puntaje and (tiene_partida or {"item", "designacion"}.issubset(valores)):
            mejor_fila, mejor_puntaje = indice, puntaje
    return mejor_fila


def cargar_excel(archivo: Any) -> pd.DataFrame:
    """Lee la primera hoja, identifica encabezados y adapta nombres de columnas."""
    datos = pd.read_excel(archivo, sheet_name=0, header=None, engine="openpyxl")
    fila_encabezado = buscar_fila_encabezado(datos)
    if fila_encabezado < 0:
        raise ValueError(
            "No se encontró una fila de encabezados reconocible. "
            "Incluye al menos una columna Partida/Descripción."
        )

    encabezados = []
    for indice, valor in enumerate(datos.iloc[fila_encabezado].tolist()):
        nombre = str(valor).strip() if not pd.isna(valor) else ""
        encabezados.append(nombre or f"columna_{indice}")

    tabla = datos.iloc[fila_encabezado + 1 :].copy()
    tabla.columns = encabezados
    tabla = tabla.dropna(how="all")
    renombres = {}
    for nombre in tabla.columns:
        alias = normalizar_texto(nombre)
        if alias in ALIAS_COLUMNAS:
            renombres[nombre] = ALIAS_COLUMNAS[alias]
    tabla = tabla.rename(columns=renombres)

    if "Partida" not in tabla.columns:
        raise ValueError("El Excel debe incluir una columna Partida, Descripción o Designación.")

    if "Código" in tabla.columns:
        codigo = tabla["Código"].fillna("").astype(str).str.strip()
        descripcion = tabla["Partida"].fillna("").astype(str).str.strip()
        tiene_codigo = codigo.ne("") & codigo.ne("nan")
        tabla["Partida"] = (codigo.where(tiene_codigo, "") + " " + descripcion).str.strip()

    # En presupuestos jerárquicos como ITEM / DESIGNACIÓN, el código raíz
    # identifica el capítulo; el texto de las filas raíz se conserva como nombre.
    if "Capítulo" not in tabla.columns and "Código" in tabla.columns:
        capitulo_actual = "Sin capítulo"
        capitulos = []
        for _, fila in tabla.iterrows():
            codigo = str(fila.get("Código", "")).strip()
            descripcion = str(fila.get("Partida", "")).strip()
            codigo_limpio = codigo.split(" ", maxsplit=1)[0]
            if codigo_limpio and "." not in codigo_limpio and codigo_limpio.lower() != "nan":
                capitulo_actual = descripcion or f"Capítulo {codigo_limpio}"
            capitulos.append(capitulo_actual)
        tabla["Capítulo"] = capitulos

    for columna in COLUMNAS:
        if columna not in tabla.columns:
            tabla[columna] = "" if columna in {"Capítulo", "Partida", "Unidad", "Estado", "Responsable", "Observaciones"} else 0

    tabla = tabla[COLUMNAS].copy()
    tabla["Partida"] = tabla["Partida"].fillna("").astype(str).str.strip()
    tabla = tabla[tabla["Partida"].ne("") & tabla["Partida"].str.lower().ne("nan")].copy()
    for columna in ("Metrado", "Presupuesto", "Costo Real", "Avance Programado %", "Avance Real %"):
        tabla[columna] = tabla[columna].map(normalizar_numero)

    # Excel suele guardar porcentajes como fracciones (por ejemplo, 0.42).
    for columna in ("Avance Programado %", "Avance Real %"):
        if not tabla.empty and tabla[columna].max() <= 1:
            tabla[columna] = tabla[columna] * 100

    tabla["Capítulo"] = tabla["Capítulo"].fillna("").astype(str).str.strip().replace("", "Sin capítulo")
    return preparar_estados(tabla.reset_index(drop=True))


def preparar_estados(datos: pd.DataFrame) -> pd.DataFrame:
    """Completa responsables y clasifica el estado con indicadores visuales."""
    datos = datos.copy()
    datos["Unidad"] = datos["Unidad"].fillna("").astype(str).replace("nan", "")
    datos["Responsable"] = datos["Responsable"].fillna("").astype(str).str.strip().replace("", "Sin asignar")
    datos["Observaciones"] = datos["Observaciones"].fillna("").astype(str).str.strip()

    def clasificar(fila: pd.Series) -> str:
        estado = normalizar_texto(fila["Estado"])
        if any(palabra in estado for palabra in ("complet", "terminad", "finaliz", "cerrad")):
            return "🟢 Completada"
        if any(palabra in estado for palabra in ("atras", "retras", "critic", "critica", "critical")):
            return "🔴 Atrasada / crítica"
        if fila["Avance Real %"] >= 100:
            return "🟢 Completada"
        if fila["Avance Programado %"] - fila["Avance Real %"] > 5:
            return "🔴 Atrasada / crítica"
        return "🟡 En curso"

    datos["Estado"] = datos.apply(clasificar, axis=1)
    return datos


def formatear_moneda(valor: float) -> str:
    return f"-${abs(valor):,.0f}" if valor < 0 else f"${valor:,.0f}"


def avance_ponderado(datos: pd.DataFrame, columna: str) -> float:
    if datos.empty:
        return 0.0
    pesos = datos["Metrado"].clip(lower=0)
    if pesos.sum() > 0:
        return float((datos[columna] * pesos).sum() / pesos.sum())
    return float(datos[columna].mean())


def dibujar_detalle(partida: pd.Series, titulo: str = "Ficha técnica de la partida") -> None:
    st.markdown(f"#### {titulo}: {partida['Partida']}")
    st.caption(f"Capítulo: {partida['Capítulo']} · Unidad: {partida['Unidad'] or '—'}")

    avance = float(partida["Avance Real %"])
    metrado_ejecutado = float(partida["Metrado"]) * avance / 100
    met_col, resp_col = st.columns(2)
    met_col.metric(
        "Metrado ejecutado",
        f"{metrado_ejecutado:,.2f} {partida['Unidad']}".strip(),
        help=f"Metrado contratado: {partida['Metrado']:,.2f} {partida['Unidad']}".strip(),
    )
    resp_col.metric("Responsable", partida["Responsable"])

    figura = make_subplots(
        rows=1,
        cols=2,
        subplot_titles=("Avance físico (%)", "Presupuesto y gasto ($)"),
        horizontal_spacing=0.16,
    )
    figura.add_trace(
        go.Bar(
            x=[partida["Avance Programado %"], partida["Avance Real %"]],
            y=["Programado", "Real"],
            orientation="h",
            marker_color=["#8aa2c8", "#168b78"],
            text=[f"{partida['Avance Programado %']:.1f}%", f"{partida['Avance Real %']:.1f}%"],
            textposition="auto",
            showlegend=False,
        ),
        row=1,
        col=1,
    )
    figura.add_trace(
        go.Bar(
            x=[partida["Presupuesto"], partida["Costo Real"]],
            y=["Presupuesto", "Gasto real"],
            orientation="h",
            marker_color=["#8aa2c8", "#d18b45"],
            text=[formatear_moneda(partida["Presupuesto"]), formatear_moneda(partida["Costo Real"])],
            textposition="auto",
            showlegend=False,
        ),
        row=1,
        col=2,
    )
    figura.update_layout(
        height=280,
        margin=dict(l=8, r=8, t=48, b=8),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#35445a"),
        bargap=0.35,
    )
    figura.update_xaxes(title_text="Porcentaje", ticksuffix="%", rangemode="tozero", row=1, col=1)
    figura.update_xaxes(title_text="Monto", tickprefix="$", separatethousands=True, rangemode="tozero", row=1, col=2)
    figura.update_yaxes(autorange="reversed")
    st.plotly_chart(figura, width="stretch", config={"displayModeBar": False})

    st.markdown("**Observaciones técnicas de terreno**")
    st.info(partida["Observaciones"] or "Sin observaciones registradas para esta partida.")


def configuracion_columnas() -> dict[str, Any]:
    return {
        "Metrado": st.column_config.NumberColumn("Metrado", format="%.2f"),
        "Presupuesto": st.column_config.NumberColumn("Presupuesto", format="$ %.0f"),
        "Costo Real": st.column_config.NumberColumn("Costo Real", format="$ %.0f"),
        "Avance Programado %": st.column_config.ProgressColumn(
            "Avance programado", min_value=0, max_value=100, format="%.1f%%"
        ),
        "Avance Real %": st.column_config.ProgressColumn(
            "Avance real", min_value=0, max_value=100, format="%.1f%%"
        ),
        "Estado": st.column_config.TextColumn("Estado", help="Indicador visual de estado de la partida"),
        "Observaciones": st.column_config.TextColumn("Observaciones", width="large"),
    }


def mostrar_tabla_partidas(datos: pd.DataFrame, clave: str) -> None:
    columnas = [
        "Capítulo",
        "Partida",
        "Unidad",
        "Metrado",
        "Presupuesto",
        "Costo Real",
        "Avance Programado %",
        "Avance Real %",
        "Estado",
        "Responsable",
        "Observaciones",
    ]
    visible = datos[columnas].reset_index(drop=True)
    evento = st.dataframe(
        visible,
        hide_index=True,
        width="stretch",
        height=420,
        column_config=configuracion_columnas(),
        on_select="rerun",
        selection_mode="single-row",
        key=clave,
    )
    filas = evento.selection.rows
    if filas:
        dibujar_detalle(visible.iloc[filas[0]])
    else:
        st.caption("Selecciona una fila para consultar su ficha técnica.")


def main() -> None:
    st.markdown(
        """
        <style>
        .block-container {padding-top: 1.7rem; padding-bottom: 2rem;}
        [data-testid="stMetric"] {
            background: linear-gradient(135deg, #ffffff 0%, #f5f8fc 100%);
            border: 1px solid #e5ebf2; padding: 1rem 1.1rem; border-radius: 14px;
        }
        [data-testid="stMetricLabel"] {color: #56657a;}
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.title("🏗️ Control y seguimiento de obra")
    st.caption("Panel ejecutivo de avance físico, presupuesto y alertas de ejecución.")

    with st.sidebar:
        st.header("Datos y filtros")
        archivo = st.file_uploader(
            "Cargar archivo de presupuesto (.xlsx)",
            type=["xlsx"],
            help="Se utilizará la primera hoja. Se reconocen encabezados estándar y presupuestos con ITEM / DESIGNACIÓN.",
        )
        if archivo is None:
            st.caption("Mostrando datos demo. Carga un Excel para ver tu obra.")
            fuente = preparar_estados(crear_datos_demo())
        else:
            try:
                fuente = cargar_excel(archivo)
            except Exception as error:
                st.error(f"No fue posible leer el Excel: {error}")
                st.stop()

        if fuente.empty:
            st.warning("El archivo no contiene partidas con descripción.")
            st.stop()

        capitulos = sorted(fuente["Capítulo"].dropna().unique().tolist())
        estados = sorted(fuente["Estado"].dropna().unique().tolist())
        responsables = sorted(fuente["Responsable"].dropna().unique().tolist())
        filtro_capitulos = st.multiselect("Capítulo", capitulos, default=capitulos)
        filtro_estados = st.multiselect("Estado", estados, default=estados)
        filtro_responsables = st.multiselect("Responsable", responsables, default=responsables)

    filtrados = fuente[
        fuente["Capítulo"].isin(filtro_capitulos)
        & fuente["Estado"].isin(filtro_estados)
        & fuente["Responsable"].isin(filtro_responsables)
    ].copy()

    presupuesto = float(filtrados["Presupuesto"].sum())
    costo_real = float(filtrados["Costo Real"].sum())
    programado = avance_ponderado(filtrados, "Avance Programado %")
    real = avance_ponderado(filtrados, "Avance Real %")
    completadas = int(filtrados["Estado"].str.startswith("🟢").sum())
    criticas = int(filtrados["Estado"].str.startswith("🔴").sum())
    total = len(filtrados)

    kpi1, kpi2, kpi3, kpi4 = st.columns(4)
    kpi1.metric(
        "Presupuesto vs. ejecutado ($)",
        formatear_moneda(costo_real),
        delta=f"{formatear_moneda(costo_real - presupuesto)} vs. presupuesto",
        delta_color="inverse",
        help=f"Presupuesto vigente: {formatear_moneda(presupuesto)}. El gasto ejecutado se compara contra ese monto.",
    )
    kpi2.metric(
        "Avance físico real vs. programado",
        f"{real:.1f}%",
        delta=f"{real - programado:+.1f} pp vs. programa",
        delta_color="normal",
        help=f"Avance ponderado por metrado. Avance programado: {programado:.1f}%.",
    )
    kpi3.metric(
        "Partidas completadas / totales",
        f"{completadas} / {total}",
        delta=f"{(completadas / total * 100) if total else 0:.1f}% completado",
        help="Se considera completada una partida marcada como tal o con avance real igual o superior al 100%.",
    )
    kpi4.metric(
        "Partidas críticas / atrasadas",
        str(criticas),
        delta=f"de {total} partidas",
        delta_color="inverse",
        help="Incluye estados críticos/atrasados y brechas de avance superiores a 5 puntos porcentuales.",
    )

    st.divider()
    st.subheader("Seguimiento de partidas")
    if filtrados.empty:
        st.info("No hay partidas que coincidan con los filtros seleccionados.")
        return

    tab_capitulos, tab_partidas = st.tabs(
        ["Vista agrupada por capítulos", "Vista por partidas"]
    )
    with tab_capitulos:
        agregado = (
            filtrados.groupby("Capítulo", as_index=False)
            .agg(
                Partidas=("Partida", "count"),
                Metrado=("Metrado", "sum"),
                Presupuesto=("Presupuesto", "sum"),
                **{"Costo Real": ("Costo Real", "sum")},
            )
        )
        avance_capitulo = (
            filtrados.groupby("Capítulo")[["Metrado", "Avance Programado %", "Avance Real %"]]
            .apply(
                lambda grupo: pd.Series(
                    {
                        "Avance Programado %": avance_ponderado(grupo, "Avance Programado %"),
                        "Avance Real %": avance_ponderado(grupo, "Avance Real %"),
                    }
                )
            )
            .reset_index()
        )
        agregado = agregado.merge(avance_capitulo, on="Capítulo", how="left")
        estado_capitulo = (
            filtrados.groupby("Capítulo")["Estado"]
            .apply(
                lambda serie: "🔴 Atrasada / crítica"
                if serie.str.startswith("🔴").any()
                else "🟢 Completada"
                if serie.str.startswith("🟢").all()
                else "🟡 En curso"
            )
            .rename("Estado")
            .reset_index()
        )
        agregado = agregado.merge(estado_capitulo, on="Capítulo", how="left")
        evento = st.dataframe(
            agregado,
            hide_index=True,
            width="stretch",
            height=360,
            column_config={
                "Metrado": st.column_config.NumberColumn("Metrado", format="%.2f"),
                "Presupuesto": st.column_config.NumberColumn("Presupuesto", format="$ %.0f"),
                "Costo Real": st.column_config.NumberColumn("Costo Real", format="$ %.0f"),
                "Avance Programado %": st.column_config.ProgressColumn(
                    "Avance programado", min_value=0, max_value=100, format="%.1f%%"
                ),
                "Avance Real %": st.column_config.ProgressColumn(
                    "Avance real", min_value=0, max_value=100, format="%.1f%%"
                ),
                "Estado": st.column_config.TextColumn("Estado"),
            },
            on_select="rerun",
            selection_mode="single-row",
            key="tabla_capitulos",
        )
        filas = evento.selection.rows
        if filas:
            capitulo = agregado.iloc[filas[0]]["Capítulo"]
            partidas_capitulo = filtrados[filtrados["Capítulo"] == capitulo]
            nombres = partidas_capitulo["Partida"].tolist()
            seleccionada = st.selectbox(
                f"Partida de «{capitulo}» para ver detalle",
                nombres,
                key="partida_detalle_capitulo",
            )
            dibujar_detalle(partidas_capitulo[partidas_capitulo["Partida"] == seleccionada].iloc[0])
        else:
            st.caption("Selecciona un capítulo para abrir el detalle de una de sus partidas.")

    with tab_partidas:
        mostrar_tabla_partidas(filtrados, "tabla_partidas")


if __name__ == "__main__":
    main()
