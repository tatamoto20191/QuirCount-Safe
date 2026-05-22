import json
import uuid
from io import BytesIO
from pathlib import Path
from datetime import datetime, date

import pandas as pd
import streamlit as st

# =========================================================
# CONFIGURACIÓN GENERAL
# =========================================================
st.set_page_config(
    page_title="QuirCount Safe",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="expanded"
)

APP_VERSION = "1.2 auditada"
DATA_DIR = Path("data")
DATA_FILE = DATA_DIR / "quircount_registros.csv"

ELEMENTOS_BASE = [
    "Instrumental quirúrgico",
    "Gasas",
    "Compresas",
    "Agujas",
    "Hojas de bisturí",
    "Suturas",
    "Torundas",
    "Drenes",
    "Otros insumos"
]

COLUMNAS = [
    "registro_id",
    "fecha_registro_sistema",
    "hora_registro_sistema",
    "identificacion_paciente",
    "nombre_paciente",
    "edad",
    "sexo",
    "diagnostico",
    "procedimiento_quirurgico",
    "fecha_procedimiento",
    "hora_procedimiento",
    "sala_quirurgica",
    "cirujano",
    "instrumentador_quirurgico",
    "circulante",
    "anestesiologo",
    "responsable_conteo_inicial",
    "responsable_verificacion_final",
    "resultado_general",
    "numero_alertas_finales",
    "numero_alertas_antes_cierre",
    "alertas_finales",
    "alertas_antes_cierre",
    "observaciones",
    "detalle_conteos_json"
]

# =========================================================
# ESTILOS VISUALES
# =========================================================
st.markdown(
    """
    <style>
    .main-title {
        font-size: 42px;
        font-weight: 800;
        color: #0B3D91;
        margin-bottom: 0px;
    }
    .subtitle {
        font-size: 18px;
        color: #374151;
        margin-top: 0px;
    }
    .safe-box {
        padding: 16px;
        border-radius: 12px;
        background-color: #ECFDF5;
        border-left: 6px solid #10B981;
        color: #064E3B;
        margin-top: 10px;
    }
    .alert-box {
        padding: 16px;
        border-radius: 12px;
        background-color: #FEF2F2;
        border-left: 6px solid #EF4444;
        color: #7F1D1D;
        margin-top: 10px;
    }
    .info-box {
        padding: 16px;
        border-radius: 12px;
        background-color: #EFF6FF;
        border-left: 6px solid #2563EB;
        color: #1E3A8A;
        margin-top: 10px;
    }
    .warning-box {
        padding: 16px;
        border-radius: 12px;
        background-color: #FFFBEB;
        border-left: 6px solid #F59E0B;
        color: #78350F;
        margin-top: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True
)

# =========================================================
# FUNCIONES DE LIMPIEZA Y DATOS
# =========================================================
def limpiar_texto(valor):
    if valor is None:
        return ""
    texto = str(valor).strip()
    if texto.lower() in ["nan", "none", "nat"]:
        return ""
    return texto


def inicializar_archivo():
    DATA_DIR.mkdir(exist_ok=True)
    if not DATA_FILE.exists():
        pd.DataFrame(columns=COLUMNAS).to_csv(DATA_FILE, index=False, encoding="utf-8-sig")


def cargar_registros():
    inicializar_archivo()

    try:
        df = pd.read_csv(DATA_FILE, dtype=str, encoding="utf-8-sig")
    except (pd.errors.EmptyDataError, FileNotFoundError, UnicodeDecodeError):
        df = pd.DataFrame(columns=COLUMNAS)

    for col in COLUMNAS:
        if col not in df.columns:
            df[col] = ""

    return df[COLUMNAS].fillna("")


def guardar_registro(registro):
    df = cargar_registros()
    nuevo = pd.DataFrame([registro], columns=COLUMNAS)
    df = pd.concat([df, nuevo], ignore_index=True)
    df.to_csv(DATA_FILE, index=False, encoding="utf-8-sig")


def convertir_excel(df_general, df_detalle=None):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_general.to_excel(writer, index=False, sheet_name="Registros")
        if df_detalle is not None and not df_detalle.empty:
            df_detalle.to_excel(writer, index=False, sheet_name="Detalle_elementos")
    return output.getvalue()


def leer_json_seguro(texto):
    texto = limpiar_texto(texto)
    if not texto:
        return {}
    try:
        return json.loads(texto)
    except Exception:
        return {}


def validar_campos_obligatorios(campos):
    faltantes = []
    for nombre, valor in campos.items():
        if limpiar_texto(valor) == "":
            faltantes.append(nombre)
    return faltantes


def hay_algun_conteo(conteos):
    for valores in conteos.values():
        total = (
            int(valores.get("conteo_inicial", 0)) +
            int(valores.get("elementos_adicionales", 0)) +
            int(valores.get("conteo_antes_cierre", 0)) +
            int(valores.get("conteo_final", 0))
        )
        if total > 0:
            return True
    return False


def descripcion_diferencia(diferencia):
    diferencia = int(diferencia)
    if diferencia == 0:
        return "Sin diferencia"
    if diferencia < 0:
        return f"Faltan {abs(diferencia)}"
    return f"Sobran {diferencia}"


# =========================================================
# LÓGICA DEL CONTEO QUIRÚRGICO
# =========================================================
def evaluar_conteos(conteos):
    detalle = {}
    alertas_finales = []
    alertas_antes_cierre = []

    for elemento, valores in conteos.items():
        inicial = int(valores.get("conteo_inicial", 0))
        adicional = int(valores.get("elementos_adicionales", 0))
        antes_cierre = int(valores.get("conteo_antes_cierre", 0))
        final = int(valores.get("conteo_final", 0))

        esperada = inicial + adicional
        diferencia_antes_cierre = antes_cierre - esperada
        diferencia_final = final - esperada

        estado_antes_cierre = "Conteo correcto" if diferencia_antes_cierre == 0 else "Alerta antes del cierre"
        estado_final = "Conteo correcto" if diferencia_final == 0 else "Alerta por diferencia"

        if diferencia_antes_cierre != 0:
            alertas_antes_cierre.append(
                f"{elemento}: cantidad esperada {esperada}, antes del cierre {antes_cierre}, "
                f"{descripcion_diferencia(diferencia_antes_cierre)}."
            )

        if diferencia_final != 0:
            alertas_finales.append(
                f"{elemento}: cantidad esperada {esperada}, conteo final {final}, "
                f"{descripcion_diferencia(diferencia_final)}."
            )

        detalle[elemento] = {
            "conteo_inicial": inicial,
            "elementos_adicionales": adicional,
            "cantidad_esperada": esperada,
            "conteo_antes_cierre": antes_cierre,
            "diferencia_antes_cierre": diferencia_antes_cierre,
            "descripcion_diferencia_antes_cierre": descripcion_diferencia(diferencia_antes_cierre),
            "estado_antes_cierre": estado_antes_cierre,
            "conteo_final": final,
            "diferencia_final": diferencia_final,
            "descripcion_diferencia_final": descripcion_diferencia(diferencia_final),
            "estado_final": estado_final
        }

    resultado_general = "Conteo correcto" if len(alertas_finales) == 0 else "Alerta por diferencia en el conteo"
    return resultado_general, alertas_finales, alertas_antes_cierre, detalle


def tabla_detalle(detalle):
    if not detalle:
        return pd.DataFrame()

    df = pd.DataFrame.from_dict(detalle, orient="index").reset_index()
    df = df.rename(columns={"index": "elemento"})

    columnas_ordenadas = [
        "elemento",
        "conteo_inicial",
        "elementos_adicionales",
        "cantidad_esperada",
        "conteo_antes_cierre",
        "diferencia_antes_cierre",
        "descripcion_diferencia_antes_cierre",
        "estado_antes_cierre",
        "conteo_final",
        "diferencia_final",
        "descripcion_diferencia_final",
        "estado_final"
    ]

    for col in columnas_ordenadas:
        if col not in df.columns:
            df[col] = ""

    return df[columnas_ordenadas]


def expandir_registros(df):
    filas = []

    for _, fila in df.iterrows():
        detalle = leer_json_seguro(fila.get("detalle_conteos_json", ""))

        for elemento, valores in detalle.items():
            base_fila = {
                "registro_id": fila.get("registro_id", ""),
                "fecha_procedimiento": fila.get("fecha_procedimiento", ""),
                "hora_procedimiento": fila.get("hora_procedimiento", ""),
                "nombre_paciente": fila.get("nombre_paciente", ""),
                "identificacion_paciente": fila.get("identificacion_paciente", ""),
                "procedimiento_quirurgico": fila.get("procedimiento_quirurgico", ""),
                "sala_quirurgica": fila.get("sala_quirurgica", ""),
                "instrumentador_quirurgico": fila.get("instrumentador_quirurgico", ""),
                "circulante": fila.get("circulante", ""),
                "resultado_general": fila.get("resultado_general", ""),
                "elemento": elemento
            }
            base_fila.update(valores)
            filas.append(base_fila)

    return pd.DataFrame(filas)


# =========================================================
# INTERFAZ
# =========================================================
def encabezado():
    st.markdown('<p class="main-title">QuirCount Safe</p>', unsafe_allow_html=True)
    st.markdown(
        f'<p class="subtitle">Prototipo digital para registro, seguimiento y trazabilidad del conteo quirúrgico intraoperatorio. Versión {APP_VERSION}.</p>',
        unsafe_allow_html=True
    )


def pagina_inicio():
    encabezado()

    st.markdown(
        """
        <div class="info-box">
        <b>Objetivo del software:</b><br>
        Registrar, consultar y hacer seguimiento al conteo quirúrgico de instrumental, gasas, compresas,
        agujas, hojas de bisturí e insumos utilizados durante un procedimiento quirúrgico, dejando evidencia
        de quién realizó el conteo, cuándo se hizo, en qué sala, en qué paciente, en qué procedimiento y con qué resultado.
        </div>
        """,
        unsafe_allow_html=True
    )

    df = cargar_registros()
    total = len(df)
    alertas = int((df["resultado_general"] == "Alerta por diferencia en el conteo").sum()) if total > 0 else 0

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Momentos del conteo", "4")
    col2.metric("Categorías controladas", len(ELEMENTOS_BASE))
    col3.metric("Registros guardados", total)
    col4.metric("Registros con alerta", alertas)

    st.subheader("Fórmula principal")
    st.code("Cantidad esperada = cantidad inicial + cantidad adicional", language="text")

    st.subheader("Estados que genera el sistema")
    st.success("Conteo correcto: la cantidad final coincide con la cantidad esperada.")
    st.error("Alerta por diferencia: la cantidad final no coincide con la cantidad esperada y se recomienda revisión inmediata.")

    st.markdown(
        """
        <div class="warning-box">
        <b>Advertencia académica y ética:</b><br>
        Este software es un prototipo académico. No reemplaza los protocolos institucionales, la verificación verbal
        del equipo quirúrgico ni el juicio clínico del personal de salud. Para pruebas académicas se recomienda usar
        datos ficticios y no información real de pacientes.
        </div>
        """,
        unsafe_allow_html=True
    )


def pagina_nuevo_registro():
    encabezado()
    st.subheader("Nuevo registro quirúrgico")

    with st.form("formulario_registro", clear_on_submit=False):
        st.markdown("### 1. Datos mínimos del paciente y procedimiento")

        col1, col2, col3 = st.columns(3)

        with col1:
            identificacion = st.text_input("Identificación del paciente *")
            nombre = st.text_input("Nombre del paciente *")
            edad = st.number_input("Edad", min_value=0, max_value=120, value=0, step=1)

        with col2:
            sexo = st.selectbox("Sexo", ["No especificado", "Femenino", "Masculino", "Otro"])
            diagnostico = st.text_input("Diagnóstico")
            procedimiento = st.text_input("Procedimiento quirúrgico *")

        with col3:
            fecha_proc = st.date_input("Fecha del procedimiento", value=date.today())
            hora_proc = st.time_input(
                "Hora del procedimiento",
                value=datetime.now().time().replace(second=0, microsecond=0)
            )
            sala = st.text_input("Sala quirúrgica *")

        st.markdown("### 2. Datos del equipo quirúrgico")

        col4, col5, col6 = st.columns(3)

        with col4:
            cirujano = st.text_input("Cirujano")
            instrumentador = st.text_input("Instrumentador quirúrgico *")

        with col5:
            circulante = st.text_input("Circulante *")
            anestesiologo = st.text_input("Anestesiólogo")

        with col6:
            responsable_inicial = st.text_input("Responsable del conteo inicial *")
            responsable_final = st.text_input("Responsable de la verificación final *")

        st.markdown("### 3. Conteo quirúrgico por elemento")
        st.caption("Diligencie conteo inicial, elementos adicionales abiertos, conteo antes del cierre y conteo final.")

        conteos = {}

        for i, elemento in enumerate(ELEMENTOS_BASE):
            with st.expander(f"{i + 1}. {elemento}", expanded=(i < 3)):
                c1, c2, c3, c4 = st.columns(4)

                inicial = c1.number_input(
                    "Conteo inicial",
                    min_value=0,
                    value=0,
                    step=1,
                    key=f"inicial_{i}"
                )

                adicional = c2.number_input(
                    "Adicional abierto",
                    min_value=0,
                    value=0,
                    step=1,
                    key=f"adicional_{i}"
                )

                antes_cierre = c3.number_input(
                    "Antes del cierre",
                    min_value=0,
                    value=0,
                    step=1,
                    key=f"cierre_{i}"
                )

                final = c4.number_input(
                    "Conteo final",
                    min_value=0,
                    value=0,
                    step=1,
                    key=f"final_{i}"
                )

                conteos[elemento] = {
                    "conteo_inicial": inicial,
                    "elementos_adicionales": adicional,
                    "conteo_antes_cierre": antes_cierre,
                    "conteo_final": final
                }

        observaciones = st.text_area(
            "Observaciones del procedimiento o del conteo",
            placeholder="Ejemplo: Se abrió paquete adicional de gasas. Se verificó conteo con instrumentador y circulante."
        )

        enviado = st.form_submit_button("Guardar registro y evaluar conteo")

    if enviado:
        campos_obligatorios = {
            "Identificación del paciente": identificacion,
            "Nombre del paciente": nombre,
            "Procedimiento quirúrgico": procedimiento,
            "Sala quirúrgica": sala,
            "Instrumentador quirúrgico": instrumentador,
            "Circulante": circulante,
            "Responsable del conteo inicial": responsable_inicial,
            "Responsable de la verificación final": responsable_final
        }

        faltantes = validar_campos_obligatorios(campos_obligatorios)

        if faltantes:
            st.error("Faltan campos obligatorios: " + ", ".join(faltantes))
            return

        if not hay_algun_conteo(conteos):
            st.error("Debe registrar al menos una cantidad en el conteo quirúrgico antes de guardar.")
            return

        resultado_general, alertas_finales, alertas_antes_cierre, detalle = evaluar_conteos(conteos)

        ahora = datetime.now()
        registro_id = f"QC-{ahora.strftime('%Y%m%d-%H%M%S')}-{uuid.uuid4().hex[:6].upper()}"

        registro = {
            "registro_id": registro_id,
            "fecha_registro_sistema": ahora.strftime("%Y-%m-%d"),
            "hora_registro_sistema": ahora.strftime("%H:%M:%S"),
            "identificacion_paciente": limpiar_texto(identificacion),
            "nombre_paciente": limpiar_texto(nombre),
            "edad": str(edad),
            "sexo": limpiar_texto(sexo),
            "diagnostico": limpiar_texto(diagnostico),
            "procedimiento_quirurgico": limpiar_texto(procedimiento),
            "fecha_procedimiento": str(fecha_proc),
            "hora_procedimiento": str(hora_proc),
            "sala_quirurgica": limpiar_texto(sala),
            "cirujano": limpiar_texto(cirujano),
            "instrumentador_quirurgico": limpiar_texto(instrumentador),
            "circulante": limpiar_texto(circulante),
            "anestesiologo": limpiar_texto(anestesiologo),
            "responsable_conteo_inicial": limpiar_texto(responsable_inicial),
            "responsable_verificacion_final": limpiar_texto(responsable_final),
            "resultado_general": resultado_general,
            "numero_alertas_finales": str(len(alertas_finales)),
            "numero_alertas_antes_cierre": str(len(alertas_antes_cierre)),
            "alertas_finales": " | ".join(alertas_finales),
            "alertas_antes_cierre": " | ".join(alertas_antes_cierre),
            "observaciones": limpiar_texto(observaciones),
            "detalle_conteos_json": json.dumps(detalle, ensure_ascii=False)
        }

        guardar_registro(registro)

        if resultado_general == "Conteo correcto":
            st.markdown(
                """
                <div class="safe-box">
                <b>Resultado general:</b> Conteo correcto.<br>
                La cantidad final coincide con la cantidad esperada en todos los elementos registrados.
                </div>
                """,
                unsafe_allow_html=True
            )
        else:
            st.markdown(
                """
                <div class="alert-box">
                <b>Resultado general:</b> Alerta por diferencia en el conteo.<br>
                Se recomienda revisión inmediata antes del cierre definitivo y verificación con el equipo quirúrgico.
                </div>
                """,
                unsafe_allow_html=True
            )

            for alerta in alertas_finales:
                st.error(alerta)

        if alertas_antes_cierre:
            st.warning("También se encontraron diferencias en el conteo antes del cierre:")
            for alerta in alertas_antes_cierre:
                st.warning(alerta)

        st.info(f"Registro guardado con ID: {registro_id}")
        st.dataframe(tabla_detalle(detalle), use_container_width=True)


def pagina_consulta():
    encabezado()
    st.subheader("Consulta de registros")

    df = cargar_registros()

    if df.empty:
        st.info("Aún no hay registros guardados.")
        return

    col1, col2, col3 = st.columns(3)

    with col1:
        filtro_texto = st.text_input("Buscar por paciente, identificación, procedimiento o sala")

    with col2:
        filtro_resultado = st.selectbox(
            "Filtrar por resultado",
            ["Todos", "Conteo correcto", "Alerta por diferencia en el conteo"]
        )

    with col3:
        orden = st.selectbox("Ordenar", ["Más recientes primero", "Más antiguos primero"])

    df_filtrado = df.copy()

    if limpiar_texto(filtro_texto):
        texto = limpiar_texto(filtro_texto).lower()
        columnas_busqueda = [
            "identificacion_paciente",
            "nombre_paciente",
            "procedimiento_quirurgico",
            "sala_quirurgica"
        ]

        mascara = pd.Series(False, index=df_filtrado.index)

        for col in columnas_busqueda:
            mascara = mascara | df_filtrado[col].fillna("").str.lower().str.contains(
                texto,
                na=False,
                regex=False
            )

        df_filtrado = df_filtrado[mascara]

    if filtro_resultado != "Todos":
        df_filtrado = df_filtrado[df_filtrado["resultado_general"] == filtro_resultado]

    if not df_filtrado.empty:
        fecha_hora = pd.to_datetime(
            df_filtrado["fecha_registro_sistema"].fillna("") + " " + df_filtrado["hora_registro_sistema"].fillna(""),
            errors="coerce"
        )

        df_filtrado = df_filtrado.assign(fecha_hora_orden=fecha_hora)
        df_filtrado = df_filtrado.sort_values(
            by="fecha_hora_orden",
            ascending=(orden == "Más antiguos primero")
        ).drop(columns=["fecha_hora_orden"])

    st.write(f"Registros encontrados: **{len(df_filtrado)}**")

    columnas_mostrar = [
        "registro_id",
        "fecha_registro_sistema",
        "hora_registro_sistema",
        "identificacion_paciente",
        "nombre_paciente",
        "procedimiento_quirurgico",
        "sala_quirurgica",
        "instrumentador_quirurgico",
        "circulante",
        "resultado_general",
        "numero_alertas_finales"
    ]

    st.dataframe(df_filtrado[columnas_mostrar], use_container_width=True)

    if df_filtrado.empty:
        return

    st.markdown("### Ver detalle de un registro")

    opciones = df_filtrado["registro_id"].tolist()
    seleccionado = st.selectbox("Seleccione el ID del registro", opciones)

    fila = df_filtrado[df_filtrado["registro_id"] == seleccionado].iloc[0]

    col_a, col_b, col_c = st.columns(3)

    with col_a:
        st.write("**Paciente:**", limpiar_texto(fila["nombre_paciente"]))
        st.write("**Identificación:**", limpiar_texto(fila["identificacion_paciente"]))
        st.write("**Procedimiento:**", limpiar_texto(fila["procedimiento_quirurgico"]))

    with col_b:
        st.write("**Sala:**", limpiar_texto(fila["sala_quirurgica"]))
        st.write("**Fecha procedimiento:**", limpiar_texto(fila["fecha_procedimiento"]))
        st.write("**Hora procedimiento:**", limpiar_texto(fila["hora_procedimiento"]))

    with col_c:
        st.write("**Instrumentador:**", limpiar_texto(fila["instrumentador_quirurgico"]))
        st.write("**Circulante:**", limpiar_texto(fila["circulante"]))
        st.write("**Resultado:**", limpiar_texto(fila["resultado_general"]))

    if limpiar_texto(fila["resultado_general"]) == "Conteo correcto":
        st.success("Conteo correcto: no se reportan diferencias finales.")
    else:
        st.error("Alerta por diferencia en el conteo final.")
        if limpiar_texto(fila["alertas_finales"]):
            st.write(limpiar_texto(fila["alertas_finales"]))

    if limpiar_texto(fila["alertas_antes_cierre"]):
        st.warning("Diferencias reportadas antes del cierre:")
        st.write(limpiar_texto(fila["alertas_antes_cierre"]))

    detalle = leer_json_seguro(fila["detalle_conteos_json"])
    st.dataframe(tabla_detalle(detalle), use_container_width=True)

    st.markdown("### Observaciones")
    obs = limpiar_texto(fila["observaciones"])
    st.write(obs if obs else "Sin observaciones registradas.")


def pagina_exportar():
    encabezado()
    st.subheader("Descarga de evidencia")

    df = cargar_registros()

    if df.empty:
        st.info("No hay registros disponibles para descargar.")
        return

    df_detalle = expandir_registros(df)

    st.write("Puede descargar los registros como evidencia del seguimiento del conteo quirúrgico.")
    st.dataframe(df, use_container_width=True)

    csv = df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")

    st.download_button(
        label="Descargar registros generales en CSV",
        data=csv,
        file_name="quircount_safe_registros.csv",
        mime="text/csv"
    )

    excel = convertir_excel(df, df_detalle)

    st.download_button(
        label="Descargar registros en Excel",
        data=excel,
        file_name="quircount_safe_registros.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    if not df_detalle.empty:
        st.markdown("### Descarga detallada por elemento")
        st.dataframe(df_detalle, use_container_width=True)

        csv_detalle = df_detalle.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")

        st.download_button(
            label="Descargar detalle por elemento en CSV",
            data=csv_detalle,
            file_name="quircount_safe_detalle_elementos.csv",
            mime="text/csv"
        )


def pagina_auditoria():
    encabezado()
    st.subheader("Auditoría interna del prototipo")

    df = cargar_registros()

    st.markdown("### Estado técnico")
    st.write(f"Archivo de datos: `{DATA_FILE}`")
    st.write(f"Columnas esperadas: `{len(COLUMNAS)}`")
    st.write(f"Registros guardados: `{len(df)}`")

    problemas = []

    columnas_faltantes = [col for col in COLUMNAS if col not in df.columns]

    if columnas_faltantes:
        problemas.append("Faltan columnas en el archivo de datos: " + ", ".join(columnas_faltantes))

    if not df.empty:
        ids_duplicados = df["registro_id"][df["registro_id"].duplicated()].tolist()

        if ids_duplicados:
            problemas.append("Existen ID de registro duplicados.")

        json_invalidos = 0

        for texto in df["detalle_conteos_json"]:
            texto_limpio = limpiar_texto(texto)
            if texto_limpio and not leer_json_seguro(texto_limpio):
                json_invalidos += 1

        if json_invalidos > 0:
            problemas.append(f"Hay {json_invalidos} registros con detalle de conteos no legible.")

        registros_sin_resultado = int((df["resultado_general"].fillna("") == "").sum())

        if registros_sin_resultado > 0:
            problemas.append(f"Hay {registros_sin_resultado} registros sin resultado general.")

    if problemas:
        st.error("Se encontraron observaciones:")
        for problema in problemas:
            st.write("- " + problema)
    else:
        st.success("No se detectaron errores estructurales en el archivo de registros.")

    st.markdown("### Recomendaciones de seguridad")
    st.warning(
        "Para uso académico utilice datos ficticios. Para uso real se requeriría base de datos segura, "
        "control de usuarios, permisos, cifrado, copia de seguridad, consentimiento institucional y validación clínica."
    )


# =========================================================
# MENÚ PRINCIPAL
# =========================================================
inicializar_archivo()

st.sidebar.title("Menú")

pagina = st.sidebar.radio(
    "Seleccione una opción",
    [
        "Inicio",
        "Nuevo registro",
        "Consultar registros",
        "Exportar evidencia",
        "Auditoría interna"
    ]
)

st.sidebar.markdown("---")

st.sidebar.info(
    "QuirCount Safe es un prototipo académico para apoyar la trazabilidad del conteo quirúrgico."
)

if pagina == "Inicio":
    pagina_inicio()
elif pagina == "Nuevo registro":
    pagina_nuevo_registro()
elif pagina == "Consultar registros":
    pagina_consulta()
elif pagina == "Exportar evidencia":
    pagina_exportar()
elif pagina == "Auditoría interna":
    pagina_auditoria()
