import io
import re
import unicodedata
import openpyxl
import speech_recognition as sr
import streamlit as st

st.set_page_config(page_title="Buscador de Instrumental", page_icon="🔎", layout="centered")

# Abreviaturas y sinónimos frecuentes en instrumental quirúrgico
EQUIVALENCIAS = {
    "abd": "abdominal",
    "separador": "retractor",
    "retractor": "separador",
    "inox": "inoxidable",
    "quir": "quirurgico",
    "lap": "laparoscopica",
    "hem": "hemostatica",
    "curvas": "curva",
    "rectas": "recta",
    "pinzas": "pinza",
    "tijeras": "tijera",
    "separadores": "separador",
    "retractores": "retractor",
}

PALABRAS_VACIAS = {"de", "del", "la", "las", "el", "los", "un", "una", "para", "con", "en", "y", "x", "por"}


def quitar_tildes(texto):
    nfkd = unicodedata.normalize("NFKD", str(texto))
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def normalizar_codigo(texto):
    """Limpia espacios, barras, guiones y palabras dictadas por voz."""
    t = quitar_tildes(texto).lower()
    for palabra in ["barra", "slash", "diagonal", "entre", "guion"]:
        t = t.replace(palabra, "")
    return re.sub(r"[^a-z0-9]", "", t).upper()


def tokenizar_busqueda(texto):
    """Separa palabras y medidas pegadas (ej. '160x38mm' -> ['160', '38', 'mm'], '27cm' -> ['27', 'cm'])."""
    t = quitar_tildes(texto).lower()
    # Separar 'x' entre números (ej. 160x38 -> 160 38)
    t = re.sub(r"(\d)\s*[xX×]\s*(\d)", r"\1 \2", t)
    # Separar números pegados a unidades (ej. 27cm -> 27 cm, 38mm -> 38 mm)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*(mm|cm|ml|oz|l)\b", r"\1 \2", t)
    # Extraer palabras y números (incluyendo decimales como 14.5)
    tokens = re.findall(r"\d+(?:\.\d+)?|[a-z]+", t)
    return [tok for tok in tokens if tok not in PALABRAS_VACIAS]


def leer_registros(excel_bytes):
    """Lee las hojas de empresas y detecta la celda real del Check en 'Listado completo'."""
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
    registros = []

    for nombre_hoja in wb.sheetnames:
        if nombre_hoja == "Listado completo":
            continue

        ws = wb[nombre_hoja]
        for fila in range(3, ws.max_row + 1):
            item = ws.cell(fila, 2).value
            if item is None or str(item).strip().upper() == "TOTAL":
                continue

            set_nombre = str(ws.cell(fila, 1).value or "").strip()
            cant = ws.cell(fila, 3).value
            codigo = str(ws.cell(fila, 4).value or "").strip()
            desc = str(ws.cell(fila, 5).value or "").replace("\n", " ").strip()
            check_val = ws.cell(fila, 6).value
            obs = str(ws.cell(fila, 7).value or "").strip()

            # Detectar si el Check apunta a 'Listado completo'!F<fila>
            hoja_destino = nombre_hoja
            celda_destino = f"F{fila}"
            if isinstance(check_val, str) and "Listado completo" in check_val:
                match = re.search(r"!(F\d+)", check_val)
                if match:
                    hoja_destino = "Listado completo"
                    celda_destino = match.group(1)

            estado_actual = wb[hoja_destino][celda_destino].value

            # Texto unificado para búsquedas por nombre, medida, marca, set u observación
            texto_completo = f"{nombre_hoja} {set_nombre} {item} {codigo} {desc} {obs}"
            texto_norm = quitar_tildes(texto_completo).lower()
            tokens_registro = set(tokenizar_busqueda(texto_completo))

            registros.append({
                "id": f"{hoja_destino}_{celda_destino}",
                "empresa": nombre_hoja,
                "set": set_nombre,
                "item": str(item).strip(),
                "cant": cant if cant is not None else "-",
                "codigo": codigo,
                "descripcion": desc,
                "observacion": obs,
                "estado": estado_actual,
                "hoja_destino": hoja_destino,
                "celda_destino": celda_destino,
                "cod_limpio": normalizar_codigo(codigo),
                "item_limpio": normalizar_codigo(item),
                "texto_norm": texto_norm,
                "tokens": tokens_registro,
            })

    return registros


def buscar_registros(registros, consulta):
    """
    Busca por:
    1. Código de cotización exacto o parcial (ej: AO 420/22, 42022)
    2. Ítem exacto (ej: B56)
    3. Nombre, medidas, marca (empresa), set u observación con puntaje de relevancia
    """
    cod_buscado = normalizar_codigo(consulta)
    tokens = tokenizar_busqueda(consulta)

    if not cod_buscado and not tokens:
        return [], False

    # 1. Coincidencia exacta por Código de cotización
    exactos_cod = [r for r in registros if cod_buscado and r["cod_limpio"] == cod_buscado]
    if exactos_cod:
        return [(r, 100) for r in exactos_cod], True

    # 2. Coincidencia exacta por Ítem (ej: B01, C01)
    exactos_item = [r for r in registros if cod_buscado and r["item_limpio"] == cod_buscado]
    if exactos_item:
        return [(r, 100) for r in exactos_item], True

    # 3. Coincidencia parcial por Código de cotización (si parece un código sin espacios)
    if len(tokens) <= 2 and len(cod_buscado) >= 4:
        parcial_cod = [r for r in registros if cod_buscado in r["cod_limpio"]]
        if parcial_cod:
            return [(r, 95) for r in parcial_cod], True

    # 4. Búsqueda inteligente por múltiples términos (nombre, medidas, marca, set, obs)
    exactos_texto = []
    aproximados = []

    for r in registros:
        aciertos = 0
        for tok in tokens:
            equiv = EQUIVALENCIAS.get(tok)
            # Para números/medidas exigir token exacto (evita que "38" coincida dentro de "138")
            if tok[0].isdigit():
                coincide = tok in r["tokens"]
            else:
                coincide = (tok in r["texto_norm"]) or (equiv and equiv in r["texto_norm"])

            if coincide:
                aciertos += 1

        if aciertos > 0:
            porcentaje = round((aciertos / len(tokens)) * 100)
            if aciertos == len(tokens):
                exactos_texto.append((r, 100))
            elif porcentaje >= 50:
                aproximados.append((r, porcentaje))

    if exactos_texto:
        return exactos_texto, True

    # Si no hubo coincidencia 100%, devolver los más cercanos ordenados por puntaje
    aproximados.sort(key=lambda x: x[1], reverse=True)
    return aproximados[:15], False


def actualizar_check(excel_bytes, hoja_destino, celda_destino, nuevo_valor):
    """Modifica el Check en memoria sin perder fórmulas ni estilos y devuelve los nuevos bytes."""
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
    wb[hoja_destino][celda_destino].value = nuevo_valor
    salida = io.BytesIO()
    wb.save(salida)
    return salida.getvalue()


def transcribir_audio(audio_file):
    """Convierte el audio WAV del navegador a texto usando Google Speech."""
    recognizer = sr.Recognizer()
    with sr.AudioFile(audio_file) as source:
        audio_data = recognizer.record(source)
    return recognizer.recognize_google(audio_data, language="es-419")


# --- INTERFAZ ---
st.title("🔎 Buscador de Instrumental")

# 1. Subir archivo Excel
archivo_subido = st.file_uploader("Sube tu Excel de instrumental (.xlsx)", type=["xlsx"])

if archivo_subido is not None:
    if st.session_state.get("nombre_archivo") != archivo_subido.name:
        st.session_state["excel_bytes"] = archivo_subido.getvalue()
        st.session_state["nombre_archivo"] = archivo_subido.name
        st.session_state["consulta"] = ""

if "excel_bytes" not in st.session_state:
    st.info("Sube el archivo `LISTADO_INSTRUMENTAL_con_codigos.xlsx` para comenzar.")
    st.stop()

# Cargar registros actuales
registros = leer_registros(st.session_state["excel_bytes"])
marcados = sum(1 for r in registros if r["estado"] == "☑")

# Barra superior con progreso y botón de descarga
col_prog, col_desc = st.columns([2, 1])
with col_prog:
    st.metric("Progreso total", f"{marcados} / {len(registros)} marcados")
with col_desc:
    st.write("")
    st.download_button(
        label="💾 Descargar Excel",
        data=st.session_state["excel_bytes"],
        file_name=f"ACTUALIZADO_{st.session_state['nombre_archivo']}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

# 2. Filtros rápidos (Marca/Empresa, Set y Estado)
with st.expander("⚙️ Filtros (Marca, Set, Estado)", expanded=False):
    f1, f2, f3 = st.columns(3)
    empresas = ["Todas"] + sorted({r["empresa"] for r in registros})
    sets = ["Todos"] + sorted({r["set"] for r in registros if r["set"]})

    filtro_empresa = f1.selectbox("Marca / Empresa", empresas)
    filtro_set = f2.selectbox("Set", sets)
    filtro_estado = f3.selectbox("Estado", ["Todos", "Pendientes (☐)", "Marcados (☑)"])

# Aplicar filtros antes de buscar
registros_filtrados = registros
if filtro_empresa != "Todas":
    registros_filtrados = [r for r in registros_filtrados if r["empresa"] == filtro_empresa]
if filtro_set != "Todos":
    registros_filtrados = [r for r in registros_filtrados if r["set"] == filtro_set]
if filtro_estado == "Pendientes (☐)":
    registros_filtrados = [r for r in registros_filtrados if r["estado"] != "☑"]
elif filtro_estado == "Marcados (☑)":
    registros_filtrados = [r for r in registros_filtrados if r["estado"] == "☑"]

st.divider()

# 3. Entrada por texto y por voz
col_txt, col_voz = st.columns([2, 1])

with col_voz:
    audio = st.audio_input("🎤 Dictar búsqueda")
    if audio is not None:
        audio_id = hash(audio.getvalue())
        if st.session_state.get("ultimo_audio_id") != audio_id:
            st.session_state["ultimo_audio_id"] = audio_id
            try:
                texto_voz = transcribir_audio(audio)
                st.session_state["consulta"] = texto_voz
                st.rerun()
            except sr.UnknownValueError:
                st.warning("No entendí el audio, intenta de nuevo.")
            except sr.RequestError as e:
                st.error(f"Error de conexión con el servicio de voz: {e}")

with col_txt:
    consulta = st.text_input(
        "⌨️ Busca por código, nombre, medida o marca",
        placeholder="Ej: AO 420/22 | kelly 27cm | pinza curvo 14.5 nopa | deaver 38mm",
        value=st.session_state.get("consulta", ""),
    )
    st.session_state["consulta"] = consulta

# 4. Mostrar resultados
hay_filtro_activo = (
    filtro_empresa != "Todas" or filtro_set != "Todos" or filtro_estado != "Todos"
)

if consulta.strip():
    resultados, es_exacto = buscar_registros(registros_filtrados, consulta)

    if not resultados:
        st.error(f"No se encontró ningún registro para **'{consulta}'**.")
    else:
        if not es_exacto:
            st.warning(
                "No hubo coincidencia exacta con todos los términos. "
                "Mostrando los resultados más cercanos:"
            )
        st.subheader(f"Resultados ({len(resultados)})")

        for i, (r, score) in enumerate(resultados):
            es_marcado = r["estado"] == "☑"
            with st.container(border=True):
                c1, c2 = st.columns([3, 1])
                with c1:
                    badge_score = f" · `{score}% coincidencia`" if not es_exacto else ""
                    st.markdown(
                        f"**{r['codigo']}** — `{r['empresa']}` | Ítem: `{r['item']}` | Cant.: `{r['cant']}`{badge_score}"
                    )
                    st.caption(f"Set: {r['set']}")
                    st.write(r["descripcion"])
                    if r["observacion"]:
                        st.info(f"Obs: {r['observacion']}")
                with c2:
                    texto_btn = "☑ Marcado" if es_marcado else "☐ Marcar"
                    tipo_btn = "primary" if not es_marcado else "secondary"
                    if st.button(texto_btn, key=f"btn_{r['id']}_{i}", type=tipo_btn, use_container_width=True):
                        nuevo_estado = "☐" if es_marcado else "☑"
                        st.session_state["excel_bytes"] = actualizar_check(
                            st.session_state["excel_bytes"],
                            r["hoja_destino"],
                            r["celda_destino"],
                            nuevo_estado,
                        )
                        st.rerun()

elif hay_filtro_activo:
    # Si no escribió texto pero seleccionó filtros (ej. solo marca GEOMED), mostrar esa lista
    st.subheader(f"Registros filtrados ({len(registros_filtrados)})")
    for i, r in enumerate(registros_filtrados[:50]):
        es_marcado = r["estado"] == "☑"
        with st.container(border=True):
            c1, c2 = st.columns([3, 1])
            with c1:
                st.markdown(f"**{r['codigo']}** — `{r['empresa']}` | Ítem: `{r['item']}` | Cant.: `{r['cant']}`")
                st.caption(f"Set: {r['set']}")
                st.write(r["descripcion"])
                if r["observacion"]:
                    st.info(f"Obs: {r['observacion']}")
            with c2:
                texto_btn = "☑ Marcado" if es_marcado else "☐ Marcar"
                tipo_btn = "primary" if not es_marcado else "secondary"
                if st.button(texto_btn, key=f"flt_{r['id']}_{i}", type=tipo_btn, use_container_width=True):
                    nuevo_estado = "☐" if es_marcado else "☑"
                    st.session_state["excel_bytes"] = actualizar_check(
                        st.session_state["excel_bytes"],
                        r["hoja_destino"],
                        r["celda_destino"],
                        nuevo_estado,
                    )
                    st.rerun()
    if len(registros_filtrados) > 50:
        st.caption(f"Mostrando los primeros 50 de {len(registros_filtrados)}. Usa el buscador para acotar.")
