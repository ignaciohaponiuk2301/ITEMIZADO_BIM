from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st


st.set_page_config(
    page_title="Presupuesto y recursos de obra",
    page_icon="🏗️",
    layout="wide",
)

ARCHIVO_PROYECTO = Path(__file__).with_name("ITEMIZADO G1.xlsx")
INTEGRANTES = [
    {
        "nombre": "Leonardo Alvear",
        "cargo": "Administrador de Obra (Profesional Residente, Jornada Completa)",
        "descripcion": (
            "Egresado de la Universidad del Bío-Bío (UBB), con formación en administración "
            "de proyectos, liderazgo operativo y control presupuestario. Coordina las áreas "
            "del proyecto en terreno y actúa como contraparte ante la Gerencia, la Inspección "
            "Técnica de Obra (ITO Municipalidad / SECPLA / SERVIU Biobío) y la comunidad "
            "(Consejo Vecinal y Equipo de Barrio), velando por el cumplimiento de los plazos, "
            "costos y estándares contractuales."
        ),
    },
    {
        "nombre": "Ricardo Barra",
        "cargo": "Encargado de Control de Calidad y Medioambiente",
        "descripcion": (
            "Profesional con formación en la Universidad del Bío-Bío (UBB), especializado "
            "en aseguramiento de la calidad constructiva y gestión ambiental. Supervisa el "
            "cumplimiento de las Especificaciones Técnicas (EETT), la normativa vigente y "
            "los protocolos de ensayo; además, vela por el manejo responsable de residuos, "
            "la mitigación de impactos en el entorno y la revisión de observaciones de la ITO."
        ),
    },
    {
        "nombre": "Sergio Figueroa",
        "cargo": "Jefe de Terreno / Capataz",
        "descripcion": (
            "Profesional formado en la Universidad del Bío-Bío (UBB), con enfoque en "
            "ejecución operativa, productividad y dirección de cuadrillas. Coordina los "
            "frentes de obra gruesa, especialidades (electricidad y gasfitería), terminaciones "
            "y subcontratos, manteniendo el orden y la coordinación diaria de la faena."
        ),
    },
    {
        "nombre": "Ignacio Haponiuk",
        "cargo": "Administrador de Compras y Logística",
        "descripcion": (
            "Egresado de la Universidad del Bío-Bío (UBB), especializado en abastecimiento, "
            "gestión de proveedores y control de bodega. Gestiona cotizaciones, órdenes de "
            "compra y suministro de materiales críticos —como hormigón, acero, áridos y "
            "terminaciones—, buscando optimizar costos y prevenir quiebres de stock."
        ),
    },
    {
        "nombre": "Karla Jérez",
        "cargo": "Encargada de Oficina Técnica (Planificación y Costos)",
        "descripcion": (
            "Profesional de la Universidad del Bío-Bío (UBB), con experiencia en control de "
            "gestión, programación de obras y análisis de costos. Gestiona Carta Gantt, "
            "cubicaciones, estados de pago y desviaciones presupuestarias mediante herramientas "
            "analíticas y tableros de control, apoyando la toma de decisiones de la Administración "
            "de Obra y la Gerencia."
        ),
    },
]


def normalizar(valor: Any) -> str:
    texto = "" if pd.isna(valor) else str(valor).strip().lower()
    reemplazos = str.maketrans("áéíóúüñ", "aeiouun")
    return re.sub(r"\s+", " ", texto.translate(reemplazos))


def numero(valor: Any) -> float:
    if pd.isna(valor) or valor == "":
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = re.sub(r"[^\d,.\-]", "", str(valor).strip())
    if not texto or texto in {"-", ".", ","}:
        return 0.0
    if "," in texto and "." in texto:
        decimal = "," if texto.rfind(",") > texto.rfind(".") else "."
        miles = "." if decimal == "," else ","
        texto = texto.replace(miles, "").replace(decimal, ".")
    elif "," in texto:
        grupos = texto.split(",")
        texto = "".join(grupos) if len(grupos[-1]) == 3 else ".".join(grupos)
    elif "." in texto:
        grupos = texto.split(".")
        if len(grupos) > 1 and len(grupos[-1]) == 3:
            texto = "".join(grupos)
    try:
        return float(texto)
    except ValueError as error:
        raise ValueError(f"No se pudo interpretar el monto {valor!r}.") from error


def fila_encabezado(datos: pd.DataFrame, palabras: set[str]) -> int:
    for indice, fila in datos.head(30).iterrows():
        valores = {normalizar(valor) for valor in fila if not pd.isna(valor)}
        if palabras.issubset(valores):
            return int(indice)
    return -1


def leer_tabla(excel: pd.ExcelFile, hoja: str, encabezados: set[str]) -> pd.DataFrame:
    datos = pd.read_excel(excel, sheet_name=hoja, header=None, engine="openpyxl")
    indice = fila_encabezado(datos, encabezados)
    if indice < 0:
        raise ValueError(f"No se encontró el encabezado esperado en la hoja «{hoja}».")
    nombres = [
        normalizar(valor) if not pd.isna(valor) else f"columna_{col}"
        for col, valor in enumerate(datos.iloc[indice].tolist())
    ]
    tabla = datos.iloc[indice + 1 :].copy()
    tabla.columns = nombres
    return tabla.dropna(how="all").reset_index(drop=True)


def cargar_partidas(excel: pd.ExcelFile) -> tuple[pd.DataFrame, float | None]:
    datos = pd.read_excel(excel, sheet_name="PPTO MODIFICADO", header=None, engine="openpyxl")
    indice = fila_encabezado(datos, {"item", "designacion", "u", "cant", "valor", "total"})
    if indice < 0:
        raise ValueError("No se encontró el detalle de partidas en «PPTO MODIFICADO».")

    columnas = [normalizar(valor) for valor in datos.iloc[indice].tolist()]
    posiciones = {nombre: columnas.index(nombre) for nombre in columnas if nombre}
    cuerpo = datos.iloc[indice + 1 :]

    partida_cols = {
        "codigo": posiciones["item"],
        "partida": posiciones["designacion"],
        "unidad": posiciones["u"],
        "cantidad": posiciones["cant"],
        "precio": posiciones["valor"],
        "total": posiciones["total"],
    }

    registros = []
    capitulo_actual = "Sin capítulo"
    total_presupuesto = None
    for _, fila in cuerpo.iterrows():
        codigo_original = fila.iloc[partida_cols["codigo"]]
        descripcion = fila.iloc[partida_cols["partida"]]
        codigo = "" if pd.isna(codigo_original) else str(codigo_original).strip()
        detalle = "" if pd.isna(descripcion) else str(descripcion).strip()
        if any(normalizar(valor) == "total" for valor in fila if not pd.isna(valor)):
            montos = [
                numero(valor)
                for valor in fila.tolist()
                if isinstance(valor, (int, float)) and not pd.isna(valor)
            ]
            if montos:
                total_presupuesto = max(montos)
        if not detalle:
            continue

        codigo_numerico = re.fullmatch(r"\d+(?:\.\d+)*", codigo)
        if codigo_numerico and "." not in codigo:
            capitulo_actual = detalle

        unidad_valor = fila.iloc[partida_cols["unidad"]]
        unidad = "" if pd.isna(unidad_valor) else str(unidad_valor).strip()
        cantidad = numero(fila.iloc[partida_cols["cantidad"]])
        precio = numero(fila.iloc[partida_cols["precio"]])
        total = numero(fila.iloc[partida_cols["total"]])

        # Los encabezados de capítulos no tienen unidad ni monto, así que no son partidas valorizadas.
        if not codigo_numerico or not unidad or (cantidad <= 0 and total <= 0):
            continue
        registros.append(
            {
                "Código": codigo,
                "Capítulo": capitulo_actual,
                "Partida": detalle,
                "Unidad": unidad,
                "Cantidad": cantidad,
                "Precio unitario ($)": precio,
                "Total partida ($)": total,
            }
        )

    partidas = pd.DataFrame(registros)
    if partidas.empty:
        raise ValueError("La hoja «PPTO MODIFICADO» no contiene partidas valorizadas.")
    return partidas, total_presupuesto


def cargar_materiales(excel: pd.ExcelFile) -> pd.DataFrame:
    tabla = leer_tabla(excel, "MATERIALES", {"item", "unidad", "cantidad"})

    def columna(*candidatos: str) -> str | None:
        return next((nombre for nombre in candidatos if nombre in tabla.columns), None)

    codigo_col = columna("nº (mat-x)", "n (mat-x)", "codigo")
    item_col = columna("item")
    unidad_col = columna("unidad")
    cantidad_col = columna("cantidad")
    total_col = columna("valor con iva", "valor total")
    precio_col = columna("precio unitario")
    fuente_col = next(
        (nombre for nombre in tabla.columns if nombre.startswith("columna_") and tabla[nombre].astype(str).str.contains(r"https?://", regex=True).any()),
        None,
    )

    if not all((item_col, unidad_col, cantidad_col, total_col, precio_col)):
        raise ValueError("La hoja «MATERIALES» no contiene columnas de precios reconocibles.")

    registros = []
    for _, fila in tabla.iterrows():
        item = fila.get(item_col)
        if pd.isna(item) or not str(item).strip():
            continue
        fuente_texto = str(fila.get(fuente_col, "") or "") if fuente_col else ""
        url_match = re.search(r"https?://\S+", fuente_texto)
        fuente = url_match.group(0).rstrip(".,)") if url_match else ""
        proveedor = ""
        if fuente and "cotizad" in normalizar(fuente_texto):
            proveedor = re.sub(r"https?://.*", "", fuente_texto).strip(" ;\"")
        registros.append(
            {
                "Código": fila.get(codigo_col, "") if codigo_col else "",
                "Material": str(item).strip(),
                "Unidad": str(fila[unidad_col]).strip() if not pd.isna(fila[unidad_col]) else "",
                "Cantidad referencia": numero(fila[cantidad_col]),
                "Precio unitario neto ($)": numero(fila[precio_col]),
                "Precio unitario con IVA ($)": numero(fila[total_col]),
                "Proveedor indicado": proveedor or ("Fuente web" if fuente else "No indicada en el Excel"),
                "Cotización / fuente": fuente,
            }
        )
    return pd.DataFrame(registros)


def cargar_mano_obra(excel: pd.ExcelFile) -> pd.DataFrame:
    tabla = leer_tabla(excel, "MANO DE OBRA", {"item", "cantidad", "unidad", "valor"})
    codigo = next((c for c in tabla.columns if "mo-x" in c or c == "codigo"), None)
    item_col = "item"
    cantidad_col = "cantidad"
    unidad_col = "unidad"
    valor_col = "valor"
    observacion_col = next(
        (c for c in tabla.columns if c.startswith("columna_") and tabla[c].notna().any()),
        None,
    )
    registros = []
    for _, fila in tabla.iterrows():
        item = fila.get(item_col)
        if pd.isna(item) or not str(item).strip():
            continue
        registros.append(
            {
                "Código": fila.get(codigo, "") if codigo else "",
                "Cargo / especialidad": str(item).strip(),
                "Cantidad referencia": numero(fila[cantidad_col]),
                "Unidad": str(fila[unidad_col]).strip() if not pd.isna(fila[unidad_col]) else "",
                "Valor unitario ($)": numero(fila[valor_col]),
                "Observación": str(fila.get(observacion_col, "")).strip()
                if observacion_col and not pd.isna(fila.get(observacion_col))
                else "",
            }
        )
    return pd.DataFrame(registros)


def cargar_libro(archivo: Any) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, float | None]:
    excel = pd.ExcelFile(archivo, engine="openpyxl")
    hojas = {normalizar(hoja): hoja for hoja in excel.sheet_names}
    necesarias = ["ppto modificado", "materiales", "mano de obra"]
    faltantes = [nombre for nombre in necesarias if nombre not in hojas]
    if faltantes:
        raise ValueError("Faltan hojas necesarias en el Excel: " + ", ".join(faltantes))
    partidas, total = cargar_partidas(excel)
    materiales = cargar_materiales(excel)
    mano_obra = cargar_mano_obra(excel)
    return partidas, materiales, mano_obra, total


def datos_demo() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, float | None]:
    partidas = pd.DataFrame(
        [
            ["1", "1.1.1", "Permisos y derechos municipales", "GL", 1, 2_925_000, 2_925_000],
            ["1", "1.3.2", "Replanteo, trazado y niveles", "M2", 293.2, 6_127, 1_796_461],
            ["2", "2.1.1", "Hormigón de fundaciones", "M3", 92, 199_000, 18_308_000],
        ],
        columns=["Capítulo", "Código", "Partida", "Unidad", "Cantidad", "Precio unitario ($)", "Total partida ($)"],
    )
    materiales = pd.DataFrame(
        columns=["Código", "Material", "Unidad", "Cantidad referencia", "Precio unitario neto ($)", "Precio unitario con IVA ($)", "Proveedor indicado", "Cotización / fuente"]
    )
    mano_obra = pd.DataFrame(
        columns=["Código", "Cargo / especialidad", "Cantidad referencia", "Unidad", "Valor unitario ($)", "Observación"]
    )
    return partidas, materiales, mano_obra, None


def config_precios(df: pd.DataFrame) -> dict[str, Any]:
    return {
        col: st.column_config.NumberColumn(col, format="$ %.0f")
        for col in df.columns
        if "($)" in col
    }


def main() -> None:
    st.markdown(
        """
        <style>
        .block-container {padding-top: 1.6rem; padding-bottom: 2rem;}
        [data-testid="stMetric"] {
            background: #f5f8fc; border: 1px solid #e5ebf2;
            padding: 1rem 1.1rem; border-radius: 14px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.title("🏗️ Presupuesto y recursos de obra")
    st.caption("Partidas valorizadas, precios de referencia, cotizaciones disponibles y mano de obra.")

    with st.sidebar:
        st.header("Fuente de datos")
        archivo = st.file_uploader(
            "Reemplazar libro Excel (.xlsx)",
            type=["xlsx"],
            help="Se usan las hojas PPTO MODIFICADO, MATERIALES y MANO DE OBRA.",
        )
        if archivo is not None:
            fuente_nombre = archivo.name
            try:
                partidas, materiales, mano_obra, total_libro = cargar_libro(archivo)
            except Exception as error:
                st.error(f"No fue posible leer el Excel: {error}")
                st.stop()
        elif ARCHIVO_PROYECTO.exists():
            fuente_nombre = ARCHIVO_PROYECTO.name
            try:
                partidas, materiales, mano_obra, total_libro = cargar_libro(ARCHIVO_PROYECTO)
            except Exception as error:
                st.error(f"No fue posible leer el libro del proyecto: {error}")
                st.stop()
        else:
            fuente_nombre = "Datos demo ilustrativos"
            partidas, materiales, mano_obra, total_libro = datos_demo()
            st.info("No se encontró el Excel del proyecto junto a app.py. Se muestran datos demo.")

        st.caption(f"Fuente: {fuente_nombre}")
        capitulos = sorted(partidas["Capítulo"].dropna().unique().tolist())
        filtro_capitulo = st.selectbox("Capítulo", ["Todos"] + capitulos)

    filtradas = partidas if filtro_capitulo == "Todos" else partidas[partidas["Capítulo"] == filtro_capitulo]
    suma_partidas = float(partidas["Total partida ($)"].sum())
    presupuesto_total = total_libro if total_libro is not None else suma_partidas
    cantidad_cotizaciones = int(materiales["Cotización / fuente"].astype(bool).sum()) if not materiales.empty else 0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Presupuesto total del libro", f"${presupuesto_total:,.0f}", help="Monto TOTAL indicado en el presupuesto, si está disponible.")
    k2.metric("Total de partidas valorizadas", f"${suma_partidas:,.0f}", help="Suma de los totales de las partidas con unidad y precio.")
    k3.metric("Partidas con precio", f"{len(partidas):,}", help="Cantidad de partidas identificadas en el presupuesto.")
    k4.metric("Materiales con fuente enlazada", f"{cantidad_cotizaciones} / {len(materiales)}", help="Materiales que incluyen un enlace o referencia de cotización en el Excel.")

    presupuesto_capitulos = (
        partidas.groupby("Capítulo", as_index=False)
        .agg(
            Partidas=("Partida", "count"),
            **{"Total partidas ($)": ("Total partida ($)", "sum")},
        )
        .sort_values("Total partidas ($)", ascending=False)
        .reset_index(drop=True)
    )

    st.divider()
    tab_capitulos, tab_partidas, tab_materiales, tab_mano, tab_equipo = st.tabs(
        [
            "Presupuesto por capítulo",
            "Partidas y precios",
            "Cotizaciones de materiales",
            "Mano de obra",
            "Integrantes",
        ]
    )

    with tab_capitulos:
        st.subheader("Presupuesto separado por capítulo")
        st.caption(
            "Subtotales calculados sumando las partidas valorizadas de cada capítulo. "
            "El presupuesto total del libro puede incluir gastos generales, utilidad e IVA."
        )
        st.dataframe(
            presupuesto_capitulos,
            hide_index=True,
            width="stretch",
            column_config={
                "Partidas": st.column_config.NumberColumn("Partidas", format="%d"),
                "Total partidas ($)": st.column_config.NumberColumn(
                    "Total partidas ($)", format="$ %.0f"
                ),
            },
            key="presupuesto_por_capitulo",
        )

    with tab_partidas:
        st.subheader("Partidas de mayor incidencia presupuestaria")
        st.caption("Ordenadas por monto total del presupuesto; los precios corresponden a los valores del Excel.")
        top = filtradas.sort_values("Total partida ($)", ascending=False).head(20)
        st.dataframe(
            top,
            hide_index=True,
            width="stretch",
            height=500,
            column_config=config_precios(top),
            key="partidas_relevantes",
        )
        with st.expander(f"Ver todas las partidas valorizadas ({len(filtradas)})"):
            ordenadas = filtradas.sort_values(["Capítulo", "Código"])
            st.dataframe(
                ordenadas,
                hide_index=True,
                width="stretch",
                height=500,
                column_config=config_precios(ordenadas),
                key="todas_partidas",
            )

    with tab_materiales:
        st.subheader("Materiales y cotizaciones registradas")
        st.caption("Se muestran los importes y fuentes que aparecen en la hoja MATERIALES; la vigencia debe confirmarse con el proveedor.")
        if materiales.empty:
            st.info("No hay cotizaciones de materiales disponibles en la fuente cargada.")
        else:
            st.dataframe(
                materiales,
                hide_index=True,
                width="stretch",
                height=540,
                column_config={
                    **config_precios(materiales),
                    "Cotización / fuente": st.column_config.LinkColumn(
                        "Cotización / fuente",
                        display_text="Abrir fuente",
                        help="Enlace copiado desde el libro Excel.",
                    ),
                },
                key="cotizaciones_materiales",
            )

    with tab_mano:
        st.subheader("Listado de mano de obra")
        st.caption("Cargos, unidad de referencia y valor unitario según la hoja MANO DE OBRA.")
        if mano_obra.empty:
            st.info("La fuente cargada no contiene un listado de mano de obra.")
        else:
            st.dataframe(
                mano_obra,
                hide_index=True,
                width="stretch",
                column_config=config_precios(mano_obra),
                key="listado_mano_obra",
            )

    with tab_equipo:
        st.subheader("Integrantes del grupo y profesionales")
        for inicio in range(0, len(INTEGRANTES), 2):
            columnas = st.columns(2)
            for columna, integrante in zip(columnas, INTEGRANTES[inicio : inicio + 2]):
                with columna:
                    with st.container(border=True):
                        st.markdown(f"### {integrante['nombre']}")
                        st.markdown(f"**{integrante['cargo']}**")
                        st.write(integrante["descripcion"])


if __name__ == "__main__":
    main()
