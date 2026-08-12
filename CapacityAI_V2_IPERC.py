
import io
import re
import html
import unicodedata
from collections import defaultdict

import pandas as pd
import streamlit as st
from openpyxl import load_workbook


# ============================================================
# CAPACITY AI V2 - IPERC
# Logica:
# Puesto de Trabajo / Cargo
#        -> Control Administrativo
#        -> Capacitación / Entrenamiento / Curso
#        -> Curso requerido
#        -> Agrupacion por puesto
# ============================================================

st.set_page_config(
    page_title="Capacity AI",
    page_icon="🎓",
    layout="wide"
)

# ----------------------------
# ESTILO
# ----------------------------
st.markdown("""
<style>
.stApp {
    background: #f5f7fb;
}
.block-container {
    padding-top: 2rem;
}
[data-testid="stSidebar"] {
    background: #111827;
}
[data-testid="stSidebar"] * {
    color: white !important;
}
.card {
    background: white;
    border: 1px solid #e5e7eb;
    border-radius: 14px;
    padding: 18px;
}
</style>
""", unsafe_allow_html=True)


# ============================================================
# TEXTO
# ============================================================

def normalizar_texto(valor):
    if valor is None or pd.isna(valor):
        return ""

    texto = str(valor).replace("\r\n", "\n").replace("\r", "\n").strip()

    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(
        caracter for caracter in texto
        if not unicodedata.combining(caracter)
    )

    texto = texto.upper()
    texto = re.sub(r"[ \t]+", " ", texto)

    return texto.strip()


def normalizar_curso(curso):
    curso = normalizar_texto(curso)

    # Quita marcadores o viñetas al comienzo
    curso = re.sub(r"^[\-\u2022\*\u00b7]+\s*", "", curso)

    # Quita encabezados que puedan repetirse
    curso = re.sub(
        r"^(CAPACITACION|CAPACITACIONES|ENTRENAMIENTO|CURSO)"
        r"\s*(/|Y|E)?\s*(CAPACITACION|ENTRENAMIENTO|CURSO)?"
        r"\s*[:\-]?\s*",
        "",
        curso
    )

    curso = re.sub(r"\s+", " ", curso)
    curso = curso.strip(" .:;-")

    return curso


def clave_curso(curso):
    """
    Clave utilizada para detectar cursos iguales.
    Mantiene el nombre mostrado por separado.
    """
    curso = normalizar_curso(curso)

    # Variantes de acentos ya fueron normalizadas.
    # Abreviaturas frecuentes de este ejemplo.
    curso = curso.replace("EPP", "EQUIPO DE PROTECCION PERSONAL")

    # Frases equivalentes evidentes.
    equivalencias = {
        "CAPACITACION EN PRIMEROS AUXILIOS": "PRIMEROS AUXILIOS",
        "CURSO DE PRIMEROS AUXILIOS": "PRIMEROS AUXILIOS",
        "ENTRENAMIENTO EN PRIMEROS AUXILIOS": "PRIMEROS AUXILIOS",
    }

    return equivalencias.get(curso, curso)


# ============================================================
# PUESTOS
# ============================================================

def extraer_puestos(valor):
    """
    Una celda puede tener varios puestos separados por salto de linea.
    Cada puesto recibe las capacitaciones de esa fila.
    """
    texto = normalizar_texto(valor)

    if not texto:
        return []

    lineas = []

    for linea in texto.split("\n"):
        linea = linea.strip(" -•\t")
        if not linea:
            continue

        # No considerar textos genéricos como puestos.
        if linea in {
            "NAN",
            "PUESTO DE TRABAJO / CARGO",
            "PUESTO",
            "CARGO"
        }:
            continue

        lineas.append(linea)

    # Únicos manteniendo orden
    resultado = []
    vistos = set()

    for puesto in lineas:
        if puesto not in vistos:
            vistos.add(puesto)
            resultado.append(puesto)

    return resultado


# ============================================================
# CONTROL ADMINISTRATIVO
# ============================================================

# Se consideran válidos los tres tipos solicitados.
PATRON_INICIO_CAPACITACION = re.compile(
    r"^\s*"
    r"(?:CAPACITACIONES?|CAPACITACION)"
    r"\s*(?:/|Y|E)\s*"
    r"(?:ENTRENAMIENTOS?|ENTRENAMIENTO)"
    r"\s*:?\s*$"
    r"|^\s*"
    r"(?:ENTRENAMIENTOS?|ENTRENAMIENTO)"
    r"\s*(?:/|Y|E)\s*"
    r"(?:CAPACITACIONES?|CAPACITACION)"
    r"\s*:?\s*$"
    r"|^\s*"
    r"(?:CURSOS?|CURSO)"
    r"\s*:?\s*$"
    r"|^\s*"
    r"(?:CAPACITACIONES?|CAPACITACION)"
    r"\s*:?\s*$"
    r"|^\s*"
    r"(?:ENTRENAMIENTOS?|ENTRENAMIENTO)"
    r"\s*:?\s*$",
    re.IGNORECASE
)

PATRON_REFERENCIA = re.compile(
    r"^\s*(?:REFERENCIA\s+DOCUMENTARIA|REFERENCIAS?\s+DOCUMENTARIAS?)\s*:?\s*$",
    re.IGNORECASE
)


def es_marcador_capacitacion(linea):
    linea = normalizar_texto(linea)
    return bool(PATRON_INICIO_CAPACITACION.match(linea))


def es_referencia(linea):
    linea = normalizar_texto(linea)
    return bool(PATRON_REFERENCIA.match(linea))


def es_otro_bloque(linea):
    """
    Detecta encabezados que indican que ya terminó el bloque
    de capacitación. No corta líneas normales de controles.
    """
    linea = normalizar_texto(linea)

    if not linea:
        return False

    if es_referencia(linea):
        return True

    # Encabezados típicos de otros controles.
    encabezados = [
        "CONTROL DE INGENIERIA",
        "CONTROLES DE INGENIERIA",
        "ELIMINACION",
        "SUSTITUCION",
        "EPP",
        "EPP (ESPECIFICAR)"
    ]

    return linea in encabezados


def extraer_cursos_control_administrativo(valor):
    """
    Extrae únicamente los cursos que aparecen dentro de bloques
    identificados como:
      - Capacitación
      - Entrenamiento
      - Curso
      - Capacitación / Entrenamiento
      - variantes con Y/E

    NO toma automáticamente referencias documentarias.
    """
    texto = normalizar_texto(valor)

    if not texto:
        return []

    lineas = texto.split("\n")
    cursos = []

    capturando = False

    for linea_original in lineas:
        linea = linea_original.strip()

        if not linea:
            continue

        # Inicio de un bloque válido
        if es_marcador_capacitacion(linea):
            capturando = True
            continue

        # Una referencia documentaria termina el bloque.
        if es_referencia(linea):
            capturando = False
            continue

        # Otros encabezados terminan el bloque.
        if es_otro_bloque(linea):
            capturando = False
            continue

        if not capturando:
            continue

        curso = normalizar_curso(linea)

        if not curso:
            continue

        # Evitar que se interpreten referencias o controles como curso.
        if re.match(r"^(YAN[-\s]|ISO\s*\d|ANSI\s*\w|NTP\s*\d)", curso):
            continue

        # Quitar una viñeta o separador si quedó.
        curso = curso.strip(" -•*")

        if len(curso) >= 3:
            cursos.append(curso)

    # Únicos por clave
    resultado = []
    claves = set()

    for curso in cursos:
        clave = clave_curso(curso)

        if clave and clave not in claves:
            claves.add(clave)
            resultado.append(curso)

    return resultado


# ============================================================
# DETECTAR COLUMNAS
# ============================================================

def buscar_columna(columnas, texto_exactamente=None, contiene=None):
    if texto_exactamente:
        for columna in columnas:
            if normalizar_texto(columna) == normalizar_texto(texto_exactamente):
                return columna

    if contiene:
        for columna in columnas:
            c = normalizar_texto(columna)
            if normalizar_texto(contiene) in c:
                return columna

    return None


def encontrar_fila_encabezado(df):
    """
    Busca la fila que contiene exactamente las columnas clave.
    """
    mejor = None
    mejor_puntaje = 0

    for indice in range(min(50, len(df))):
        fila = [
            normalizar_texto(x)
            for x in df.iloc[indice].tolist()
        ]

        puntaje = 0

        if "PUESTO DE TRABAJO / CARGO" in fila:
            puntaje += 5

        if "CONTROL ADMINISTRATIVO" in fila:
            puntaje += 5

        if "PROCESO" in fila:
            puntaje += 1

        if "ACTIVIDAD" in fila:
            puntaje += 1

        if "TAREA" in fila:
            puntaje += 1

        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor = indice

    return mejor


def preparar_dataframe(df, fila_encabezado):
    encabezados = []
    usados = {}

    for i, valor in enumerate(df.iloc[fila_encabezado].tolist()):
        nombre = normalizar_texto(valor)

        if not nombre:
            nombre = f"COLUMNA_{i+1}"

        # Excel puede tener dos columnas con el mismo nombre.
        # Conservamos ambas.
        if nombre in usados:
            usados[nombre] += 1
            nombre = f"{nombre}__{usados[nombre]}"
        else:
            usados[nombre] = 1

        encabezados.append(nombre)

    tabla = df.iloc[fila_encabezado + 1:].copy()
    tabla.columns = encabezados
    tabla = tabla.dropna(how="all")
    return tabla.reset_index(drop=True)


# ============================================================
# ANALISIS DEL IPERC
# ============================================================

def analizar_iperc(archivo):
    archivo.seek(0)

    xls = pd.ExcelFile(archivo)
    resultados = []
    resumen_puesto = defaultdict(lambda: defaultdict(set))

    for hoja in xls.sheet_names:
        archivo.seek(0)
        df = pd.read_excel(
            archivo,
            sheet_name=hoja,
            header=None
        )

        fila = encontrar_fila_encabezado(df)

        if fila is None:
            continue

        tabla = preparar_dataframe(
            df,
            fila
        )

        columnas = list(tabla.columns)

        col_puesto = buscar_columna(
            columnas,
            texto_exactamente="PUESTO DE TRABAJO / CARGO"
        )

        # Como pueden existir dos "CONTROL ADMINISTRATIVO",
        # buscamos el primero: corresponde al Control Actual.
        candidatos_control = [
            c for c in columnas
            if normalizar_texto(c).startswith("CONTROL ADMINISTRATIVO")
        ]

        if not col_puesto or not candidatos_control:
            continue

        col_control = candidatos_control[0]

        col_proceso = buscar_columna(
            columnas,
            contiene="PROCESO"
        )
        col_actividad = buscar_columna(
            columnas,
            contiene="ACTIVIDAD"
        )
        col_tarea = buscar_columna(
            columnas,
            contiene="TAREA"
        )
        col_peligro = buscar_columna(
            columnas,
            contiene="PELIGROS / ASPECTO"
        )
        col_riesgo = buscar_columna(
            columnas,
            contiene="RIESGOS / IMPACTO"
        )

        for numero_fila, (_, fila_datos) in enumerate(tabla.iterrows(), start=1):

            puestos = extraer_puestos(
                fila_datos[col_puesto]
            )

            if not puestos:
                continue

            control = fila_datos[col_control]

            cursos = extraer_cursos_control_administrativo(
                control
            )

            if not cursos:
                continue

            proceso = (
                normalizar_texto(fila_datos[col_proceso])
                if col_proceso else ""
            )

            actividad = (
                normalizar_texto(fila_datos[col_actividad])
                if col_actividad else ""
            )

            tarea = (
                normalizar_texto(fila_datos[col_tarea])
                if col_tarea else ""
            )

            peligro = (
                normalizar_texto(fila_datos[col_peligro])
                if col_peligro else ""
            )

            riesgo = (
                normalizar_texto(fila_datos[col_riesgo])
                if col_riesgo else ""
            )

            for puesto in puestos:
                for curso in cursos:

                    clave = clave_curso(curso)

                    resumen_puesto[puesto][clave].add(curso)

                    resultados.append({
                        "Puesto de Trabajo / Cargo": puesto,
                        "Curso / Capacitación": curso,
                        "Curso agrupado": clave,
                        "Proceso": proceso,
                        "Actividad": actividad,
                        "Tarea": tarea,
                        "Peligro / Aspecto": peligro,
                        "Riesgo / Impacto": riesgo,
                        "Hoja": hoja,
                        "Fila": numero_fila,
                        "Fuente": "Control Administrativo"
                    })

    detalle = pd.DataFrame(resultados)

    if detalle.empty:
        return detalle, pd.DataFrame(), pd.DataFrame()

    # Elimina duplicados de la misma evidencia.
    detalle = detalle.drop_duplicates()

    # --------------------------------------------------------
    # RESUMEN POR PUESTO + CURSO
    # --------------------------------------------------------
    resumen = (
        detalle
        .groupby(
            [
                "Puesto de Trabajo / Cargo",
                "Curso agrupado"
            ]
        )
        .agg(
            Evidencias=("Curso / Capacitación", "count"),
            Variantes=("Curso / Capacitación",
                       lambda x: " | ".join(sorted(set(x)))),
            Procesos=("Proceso",
                      lambda x: " | ".join(sorted(
                          set(v for v in x if v)))),
            Riesgos=("Riesgo / Impacto",
                     lambda x: " | ".join(sorted(
                         set(v for v in x if v))))
        )
        .reset_index()
    )

    resumen = resumen.sort_values(
        [
            "Puesto de Trabajo / Cargo",
            "Curso agrupado"
        ]
    )

    # --------------------------------------------------------
    # RESUMEN GENERAL DE CURSOS
    # --------------------------------------------------------
    general = (
        detalle
        .groupby("Curso agrupado")
        .agg(
            Puestos=(
                "Puesto de Trabajo / Cargo",
                lambda x: len(set(x))
            ),
            Evidencias=("Curso / Capacitación", "count"),
            Variantes=(
                "Curso / Capacitación",
                lambda x: " | ".join(sorted(set(x)))
            )
        )
        .reset_index()
        .rename(
            columns={"Curso agrupado": "Curso / Capacitación"}
        )
        .sort_values(
            ["Puestos", "Evidencias"],
            ascending=[False, False]
        )
    )

    return detalle, resumen, general


# ============================================================
# EXPORTACION
# ============================================================

def crear_excel(detalle, resumen, general):
    salida = io.BytesIO()

    with pd.ExcelWriter(
        salida,
        engine="openpyxl"
    ) as writer:

        resumen.to_excel(
            writer,
            sheet_name="Resumen por puesto",
            index=False
        )

        general.to_excel(
            writer,
            sheet_name="Resumen de cursos",
            index=False
        )

        detalle.to_excel(
            writer,
            sheet_name="Evidencias",
            index=False
        )

    salida.seek(0)
    return salida


# ============================================================
# INTERFAZ
# ============================================================

st.sidebar.title("🎓 Capacity AI")
st.sidebar.caption("Analizador de capacitación por puesto")

menu = st.sidebar.radio(
    "Módulos",
    [
        "🏠 Inicio",
        "📂 Analizar IPERC",
        "👔 Puestos",
        "📚 Cursos",
        "📊 Resumen",
        "📥 Exportar"
    ]
)


if "detalle" not in st.session_state:
    st.session_state.detalle = pd.DataFrame()

if "resumen" not in st.session_state:
    st.session_state.resumen = pd.DataFrame()

if "general" not in st.session_state:
    st.session_state.general = pd.DataFrame()


# ============================================================
# INICIO
# ============================================================

if menu == "🏠 Inicio":

    st.title("🎓 Capacity AI")

    st.subheader(
        "Planificación de capacitación basada en IPERC"
    )

    st.write(
        "El sistema toma el puesto de trabajo/cargo y busca "
        "únicamente las capacitaciones, entrenamientos y cursos "
        "indicados dentro de Control Administrativo."
    )

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Puestos",
        st.session_state.resumen[
            "Puesto de Trabajo / Cargo"
        ].nunique()
        if not st.session_state.resumen.empty
        else 0
    )

    c2.metric(
        "Cursos",
        len(st.session_state.general)
    )

    c3.metric(
        "Necesidades puesto-curso",
        len(st.session_state.resumen)
    )

    st.info(
        "Sube el Excel desde 'Analizar IPERC'. "
        "La aplicación detectará automáticamente las columnas "
        "'Puesto de Trabajo / Cargo' y 'Control Administrativo'."
    )


# ============================================================
# ANALIZAR
# ============================================================

elif menu == "📂 Analizar IPERC":

    st.title("📂 Analizar matriz")

    archivo = st.file_uploader(
        "Sube el Excel de IPERC",
        type=["xlsx", "xls"]
    )

    if archivo:

        st.success(
            f"Archivo cargado: {archivo.name}"
        )

        if st.button(
            "🔍 Analizar matriz",
            type="primary",
            use_container_width=True
        ):

            with st.spinner(
                "Analizando puestos y controles administrativos..."
            ):
                detalle, resumen, general = analizar_iperc(
                    archivo
                )

            st.session_state.detalle = detalle
            st.session_state.resumen = resumen
            st.session_state.general = general

            if detalle.empty:

                st.error(
                    "No se encontraron capacitaciones. "
                    "Revisa que el archivo tenga las columnas "
                    "'Puesto de Trabajo / Cargo' y "
                    "'Control Administrativo'."
                )

            else:

                st.success(
                    f"Análisis terminado: "
                    f"{len(resumen)} necesidades "
                    f"puesto-curso encontradas."
                )

                st.subheader(
                    "📋 Resumen generado"
                )

                st.dataframe(
                    resumen,
                    use_container_width=True,
                    hide_index=True
                )


# ============================================================
# PUESTOS
# ============================================================

elif menu == "👔 Puestos":

    st.title("👔 Puestos y capacitaciones")

    resumen = st.session_state.resumen

    if resumen.empty:
        st.info("Primero analiza una matriz.")
    else:

        puestos = sorted(
            resumen[
                "Puesto de Trabajo / Cargo"
            ].unique()
        )

        puesto = st.selectbox(
            "Selecciona un puesto",
            puestos
        )

        resultado = resumen[
            resumen[
                "Puesto de Trabajo / Cargo"
            ] == puesto
        ].copy()

        st.metric(
            "Capacitaciones requeridas",
            len(resultado)
        )

        st.dataframe(
            resultado[
                [
                    "Curso agrupado",
                    "Evidencias",
                    "Variantes",
                    "Procesos",
                    "Riesgos"
                ]
            ],
            use_container_width=True,
            hide_index=True
        )


# ============================================================
# CURSOS
# ============================================================

elif menu == "📚 Cursos":

    st.title("📚 Cursos agrupados")

    general = st.session_state.general

    if general.empty:
        st.info("Primero analiza una matriz.")
    else:

        st.write(
            "El mismo curso puede aparecer varias veces o con "
            "pequeñas variaciones. Aquí se consolida en un único "
            "nombre de curso."
        )

        st.dataframe(
            general,
            use_container_width=True,
            hide_index=True
        )


# ============================================================
# RESUMEN
# ============================================================

elif menu == "📊 Resumen":

    st.title("📊 Resumen de capacitación")

    resumen = st.session_state.resumen
    general = st.session_state.general

    if resumen.empty:
        st.info("Primero analiza una matriz.")
    else:

        st.subheader(
            "Cursos que se deben llevar"
        )

        st.dataframe(
            general,
            use_container_width=True,
            hide_index=True
        )

        st.subheader(
            "Capacitación por puesto"
        )

        st.dataframe(
            resumen[
                [
                    "Puesto de Trabajo / Cargo",
                    "Curso agrupado",
                    "Evidencias",
                    "Variantes"
                ]
            ],
            use_container_width=True,
            hide_index=True
        )


# ============================================================
# EXPORTAR
# ============================================================

elif menu == "📥 Exportar":

    st.title("📥 Exportar")

    detalle = st.session_state.detalle
    resumen = st.session_state.resumen
    general = st.session_state.general

    if resumen.empty:
        st.info("Primero analiza una matriz.")
    else:

        archivo_excel = crear_excel(
            detalle,
            resumen,
            general
        )

        st.download_button(
            "📥 Descargar resumen de capacitación",
            data=archivo_excel,
            file_name="Capacity_AI_Resumen_Capacitacion.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            use_container_width=True
        )

        st.success(
            "El archivo contiene: Resumen por puesto, "
            "Resumen de cursos y Evidencias."
        )
