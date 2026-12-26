import io
import re
import openpyxl
import speech_recognition as sr
import streamlit as st

st.set_page_config(page_title="Buscador de Instrumental", page_icon="🔎", layout="centered")

def normalizar_codigo(texto):
    """Limpia espacios, barras, guiones y palabras dictadas por voz."""
    t = str(texto).lower()
    for palabra in ["barra", "slash", "diagonal", "entre", "guion", "guión"]:
        t = t.replace(palabra, "")
    return re.sub(r"[^a-z0-9]", "", t).upper()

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

            set_nombre = ws.cell(fila, 1).value
            cant = ws.cell(fila, 3).value
            codigo = ws.cell(fila, 4).value
            desc = ws.cell(fila, 5).value
            check_val = ws.cell(fila, 6).value
            obs = ws.cell(fila, 7).value

            # Detectar si el Check apunta a 'Listado completo'!F<fila>
            hoja_destino = nombre_hoja
            celda_destino = f"F{fila}"
            if isinstance(check_val, str) and "Listado completo" in check_val:
                match = re.search(r"!(F\d+)", check_val)
                if match:
                    hoja_destino = "Listado completo"
                    celda_destino = match.group(1)

            estado_actual = wb[hoja_destino][celda_destino].value

            registros.append({
                "id": f"{hoja_destino}_{celda_destino}",
                "empresa": nombre_hoja,
                "set": set_nombre or "",
                "item": str(item).strip(),
                "cant": cant if cant is not None else "-",
                "codigo": str(codigo).strip() if codigo is not None else "",
                "descripcion": str(desc).replace("\n", " ").strip() if desc else "",
                "observacion": str(obs).strip() if obs else "",
                "estado": estado_actual,
                "hoja_destino": hoja_destino,
                "celda_destino": celda_destino,
                "cod_limpio": normalizar_codigo(codigo or ""),
                "item_limpio": normalizar_codigo(item or ""),
            })

    return registros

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
    # Cargar en sesión solo si es un archivo nuevo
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

st.divider()

# 2. Entrada por texto y por voz
col_txt, col_voz = st.columns([2, 1])

with col_voz:
    audio = st.audio_input("🎤 Dictar código")
    if audio is not None:
        audio_id = hash(audio.getvalue())
        if st.session_state.get("ultimo_audio_id") != audio_id:
            st.session_state["ultimo_audio_id"] = audio_id
            try:
                texto_voz = transcribir_audio(audio)
                st.session_state["consulta"] = texto_voz
                st.success(f"Escuché: **{texto_voz}**")
            except sr.UnknownValueError:
                st.warning("No entendí el audio, intenta de nuevo.")
            except sr.RequestError as e:
                st.error(f"Error de conexión con el servicio de voz: {e}")

with col_txt:
    consulta = st.text_input(
        "⌨️ Escribe el código o ítem (ej: AO 420/22, 42022, B01)",
        value=st.session_state.get("consulta", ""),
    )
    st.session_state["consulta"] = consulta

# 3. Búsqueda y resultados
if consulta.strip():
    cod_buscado = normalizar_codigo(consulta)

    # Prioridad: 1) Código exacto, 2) Código parcial, 3) Ítem exacto
    res = [r for r in registros if r["cod_limpio"] == cod_buscado]
    if not res:
        res = [r for r in registros if cod_buscado in r["cod_limpio"]]
    if not res:
        res = [r for r in registros if r["item_limpio"] == cod_buscado]

    if not res:
        st.error(f"No se encontró ningún registro para **'{consulta}'**.")
    else:
        st.subheader(f"Resultados ({len(res)})")
        for i, r in enumerate(res):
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
                    if st.button(texto_btn, key=f"btn_{r['id']}_{i}", type=tipo_btn, use_container_width=True):
                        nuevo_estado = "☐" if es_marcado else "☑"
                        st.session_state["excel_bytes"] = actualizar_check(
                            st.session_state["excel_bytes"],
                            r["hoja_destino"],
                            r["celda_destino"],
                            nuevo_estado,
                        )
                        st.rerun()
