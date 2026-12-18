import io
import json
import os
import re
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
import streamlit as st

st.set_page_config(
    page_title="Asistente de Informes QIP",
    page_icon="📋",
    layout="wide",
)

PROMPT_EXTRACCION = """
Analiza esta foto de un "REPORTE DE MANTENIMIENTO" manuscrito de una Cabina de Bioseguridad.
Extrae los datos y devuelve UNICAMENTE un objeto JSON válido (sin texto adicional ni bloques markdown):
{
  "fecha": "DD-MM-YYYY o vacío",
  "cliente": "nombre en mayúsculas o vacío",
  "sede": "sede en mayúsculas o vacío",
  "area": "área en mayúsculas o vacío",
  "marca": "marca en mayúsculas o vacío",
  "modelo": "modelo en mayúsculas o vacío",
  "serie": "número de serie o vacío",
  "temp_ambiental": "número con °C o vacío",
  "voltaje_red": "número con VAC o vacío",
  "luz_blanca_lux": "solo número o vacío",
  "luz_uv_lux": "solo número o vacío",
  "inflow_75": [0.0, 0.0, 0.0, 0.0, 0.0],
  "inflow_25": [0.0, 0.0, 0.0, 0.0, 0.0],
  "downflow": [0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0],
  "alertas": ["campos vacíos o poco legibles"]
}
Reglas:
- En "downflow", ordena SIEMPRE del punto 1 al 21 (la fila 2 suele estar escrita de derecha a izquierda: 14, 13, 12, 11, 10, 9, 8).
- Usa punto decimal. Si un campo está vacío o tiene "—", devuélvelo como "".
"""


def redondear_2(valor: float) -> float:
    return float(Decimal(str(valor)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def parsear_numeros(texto: str, cantidad: int) -> list[float]:
    encontrados = re.findall(r"\d+(?:[.,]\d+)?", texto or "")
    valores = [float(x.replace(",", ".")) for x in encontrados[:cantidad]]
    while len(valores) < cantidad:
        valores.append(0.0)
    return valores


def formatear_lista(valores: list[float]) -> str:
    return " ".join(f"{v:.2f}" for v in valores)


def obtener_api_key_por_defecto() -> str:
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return str(st.secrets["GEMINI_API_KEY"])
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "")


def extraer_datos_hoja_ia(api_key: str, modelo: str, imagen_bytes: bytes) -> dict[str, Any]:
    from google import genai
    from google.genai import types
    from PIL import Image

    imagen = Image.open(io.BytesIO(imagen_bytes))
    clave = api_key.strip()
    cliente = genai.Client(vertexai=True, api_key=clave) if clave.startswith("AQ.") else genai.Client(api_key=clave)

    try:
        respuesta = cliente.models.generate_content(
            model=modelo.strip(),
            contents=[PROMPT_EXTRACCION, imagen],
            config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1),
        )
    except Exception:
        cliente_alt = genai.Client(api_key=clave)
        respuesta = cliente_alt.models.generate_content(
            model=modelo.strip(),
            contents=[PROMPT_EXTRACCION, imagen],
            config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1),
        )

    texto = (respuesta.text or "").strip()
    texto = re.sub(r"^```(?:json)?\s*|\s*```$", "", texto, flags=re.DOTALL)
    return json.loads(texto)


def leer_word_cabina(docx_bytes: bytes) -> dict[str, Any]:
    """Precarga automáticamente los datos del Word base para evitar llenar desde cero."""
    doc = docx.Document(io.BytesIO(docx_bytes))
    datos: dict[str, Any] = {
        "fecha": "",
        "codigo_informe": "",
        "cliente": "",
        "sede": "",
        "area": "",
        "equipo": "CABINA DE BIOSEGURIDAD",
        "marca": "",
        "modelo": "",
        "serie": "",
        "temp_ambiental": "",
        "voltaje_red": "",
        "luz_blanca_lux": "",
        "luz_uv_lux": "",
        "inflow_75": [0.0] * 5,
        "inflow_25": [0.0] * 5,
        "downflow": [0.0] * 21,
    }

    for seccion in doc.sections:
        for header in (seccion.header, seccion.first_page_header):
            if not header:
                continue
            for tabla in header.tables:
                for fila in tabla.rows:
                    for celda in fila.cells:
                        txt = celda.text
                        m_fecha = re.search(r"Fecha:\s*([\d/\-]+)", txt)
                        if m_fecha and not datos["fecha"]:
                            datos["fecha"] = m_fecha.group(1).strip()
                        m_cod = re.search(r"\b(\d{3,5}[A-Z]?\s*[–\-]\s*\d{2})\b", txt)
                        if m_cod and not datos["codigo_informe"]:
                            datos["codigo_informe"] = m_cod.group(1).strip()

    if len(doc.tables) > 0:
        for fila in doc.tables[0].rows:
            etiqueta = fila.cells[0].text.strip().rstrip(":").lower()
            valor = fila.cells[1].text.strip()
            if etiqueta == "cliente":
                datos["cliente"] = valor
            elif etiqueta == "sede":
                datos["sede"] = valor
            elif etiqueta in ("área", "area"):
                datos["area"] = valor
            elif etiqueta == "equipo" and valor:
                datos["equipo"] = valor
            elif etiqueta == "marca":
                datos["marca"] = valor
            elif etiqueta == "modelo":
                datos["modelo"] = valor
            elif etiqueta == "serie":
                datos["serie"] = valor

    if len(doc.tables) > 1:
        for fila in doc.tables[1].rows:
            param = fila.cells[0].text.strip().lower()
            valor = fila.cells[1].text.strip()
            if "temperatura" in param:
                datos["temp_ambiental"] = valor
            elif "voltaje" in param:
                datos["voltaje_red"] = valor

    if len(doc.tables) > 3:
        for fila in doc.tables[3].rows:
            if "fluorescente" in fila.cells[0].text.strip().lower():
                txt = fila.cells[1].text
                m_vis = re.search(r"luz visible:\s*([\d.,]+)", txt, re.IGNORECASE)
                m_uv = re.search(r"luz UV:\s*([\d.,]+)", txt, re.IGNORECASE)
                if m_vis:
                    datos["luz_blanca_lux"] = m_vis.group(1)
                if m_uv:
                    datos["luz_uv_lux"] = m_uv.group(1)

    if len(doc.tables) > 6:
        t6 = doc.tables[6]
        if len(t6.rows) >= 3 and len(t6.columns) >= 7:
            datos["inflow_75"] = parsear_numeros(" ".join(t6.rows[1].cells[i].text for i in range(1, 6)), 5)
            datos["inflow_25"] = parsear_numeros(" ".join(t6.rows[2].cells[i].text for i in range(1, 6)), 5)

    if len(doc.tables) > 10:
        t10 = doc.tables[10]
        if len(t10.rows) >= 6 and len(t10.columns) >= 9:
            df = [0.0] * 21
            f1 = parsear_numeros(" ".join(t10.rows[1].cells[i].text for i in range(1, 8)), 7)
            f2 = parsear_numeros(" ".join(t10.rows[3].cells[i].text for i in range(1, 8)), 7)
            f3 = parsear_numeros(" ".join(t10.rows[5].cells[i].text for i in range(1, 8)), 7)
            df[0:7] = f1
            df[7:14] = list(reversed(f2))
            df[14:21] = f3
            datos["downflow"] = df

    return datos


def reemplazar_texto_celda(celda, nuevo_texto: str, font_pt: float | None = None, centrar: bool = False, negrita: bool | None = None) -> None:
    if not celda.paragraphs:
        p0 = celda.add_paragraph()
    else:
        p0 = celda.paragraphs[0]
    if p0.runs:
        run0 = p0.runs[0]
        run0.text = nuevo_texto
        for run in p0.runs[1:]:
            run.text = ""
    else:
        run0 = p0.add_run(nuevo_texto)
    for p in celda.paragraphs[1:]:
        for run in p.runs:
            run.text = ""
    if font_pt is not None:
        run0.font.size = Pt(font_pt)
        if not run0.font.name:
            run0.font.name = "Arial"
    if negrita is not None:
        run0.bold = negrita
    if centrar:
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER


def reemplazar_en_parrafo(parrafo, patron: str, reemplazo: str) -> bool:
    texto_actual = parrafo.text
    nuevo = re.sub(patron, reemplazo, texto_actual)
    if nuevo != texto_actual:
        if parrafo.runs:
            parrafo.runs[0].text = nuevo
            for run in parrafo.runs[1:]:
                run.text = ""
        else:
            parrafo.text = nuevo
        return True
    return False


def actualizar_word_cabina(docx_bytes: bytes, datos: dict[str, Any]) -> bytes:
    """Actualiza el Word base preservando el diseño QIP y forzando fuente 9pt en tablas numéricas."""
    doc = docx.Document(io.BytesIO(docx_bytes))

    inflow_vals = [Decimal(str(x)) for x in (datos["inflow_75"] + datos["inflow_25"]) if float(x) > 0]
    downflow_vals = [Decimal(str(x)) for x in datos["downflow"] if float(x) > 0]

    prom_inflow = redondear_2(float(sum(inflow_vals) / len(inflow_vals))) if inflow_vals else 0.0
    prom_downflow = redondear_2(float(sum(downflow_vals) / len(downflow_vals))) if downflow_vals else 0.0

    cumple_inflow = "SI" if prom_inflow >= 0.51 else "NO"
    cumple_downflow = "SI" if 0.28 <= prom_downflow <= 0.50 else "NO"

    # 1. Encabezado
    for seccion in doc.sections:
        for header in (seccion.header, seccion.first_page_header):
            if not header:
                continue
            for tabla in header.tables:
                for fila in tabla.rows:
                    for celda in fila.cells:
                        for p in celda.paragraphs:
                            if datos.get("fecha"):
                                reemplazar_en_parrafo(p, r"Fecha:\s*[\d/\-]+", f"Fecha: {datos['fecha']}")
                            if datos.get("codigo_informe"):
                                reemplazar_en_parrafo(p, r"\b\d{3,5}[A-Z]?\s*[–\-]\s*\d{2}\b", datos["codigo_informe"])

    # 2. Tabla 0: Datos generales
    if len(doc.tables) > 0:
        mapa_t0 = {
            "cliente": datos.get("cliente", ""),
            "sede": datos.get("sede", ""),
            "área": datos.get("area", ""),
            "area": datos.get("area", ""),
            "equipo": datos.get("equipo", ""),
            "marca": datos.get("marca", ""),
            "modelo": datos.get("modelo", ""),
            "serie": datos.get("serie", ""),
        }
        for fila in doc.tables[0].rows:
            etiqueta = fila.cells[0].text.strip().rstrip(":").lower()
            if etiqueta in mapa_t0 and mapa_t0[etiqueta]:
                reemplazar_texto_celda(fila.cells[1], mapa_t0[etiqueta])

    # 3. Tabla 1: Condiciones de evaluación
    if len(doc.tables) > 1:
        for fila in doc.tables[1].rows:
            param = fila.cells[0].text.strip().lower()
            if "temperatura" in param and datos.get("temp_ambiental"):
                reemplazar_texto_celda(fila.cells[1], datos["temp_ambiental"], font_pt=9.5, centrar=True)
            elif "voltaje" in param and datos.get("voltaje_red"):
                reemplazar_texto_celda(fila.cells[1], datos["voltaje_red"], font_pt=9.5, centrar=True)

    # 4. Tabla 3: Mediciones de luz en fila Fluorescentes
    if len(doc.tables) > 3:
        for fila in doc.tables[3].rows:
            if "fluorescente" in fila.cells[0].text.strip().lower():
                for p in fila.cells[1].paragraphs:
                    if datos.get("luz_blanca_lux"):
                        reemplazar_en_parrafo(
                            p,
                            r"Medición de luz visible:\s*[\d.,]+\s*lux",
                            f"Medición de luz visible: {datos['luz_blanca_lux']} lux",
                        )
                    if datos.get("luz_uv_lux"):
                        reemplazar_en_parrafo(
                            p,
                            r"Medición de luz UV:\s*[\d.,]+\s*lux",
                            f"Medición de luz UV: {datos['luz_uv_lux']} lux",
                        )

    # 5. Tabla 6 y 7: Inflow (forzando 9pt centrado para evitar saltos de línea)
    if len(doc.tables) > 6:
        t6 = doc.tables[6]
        if len(t6.rows) >= 3 and len(t6.columns) >= 7:
            for idx in range(5):
                reemplazar_texto_celda(t6.rows[1].cells[idx + 1], f"{datos['inflow_75'][idx]:.2f}", font_pt=9, centrar=True)
                reemplazar_texto_celda(t6.rows[2].cells[idx + 1], f"{datos['inflow_25'][idx]:.2f}", font_pt=9, centrar=True)
            reemplazar_texto_celda(t6.rows[1].cells[6], f"{prom_inflow:.2f}", font_pt=9, centrar=True)

    if len(doc.tables) > 7:
        t7 = doc.tables[7]
        if len(t7.rows) >= 2 and len(t7.columns) >= 3:
            reemplazar_texto_celda(t7.rows[1].cells[0], f"{prom_inflow:.2f}", font_pt=9.5, centrar=True)
            if not t7.rows[1].cells[1].text.strip():
                reemplazar_texto_celda(t7.rows[1].cells[1], "≥ 0,51 m/s", font_pt=9.5, centrar=True)
            reemplazar_texto_celda(t7.rows[1].cells[2], cumple_inflow, font_pt=9.5, centrar=True, negrita=True)

    # 6. Tabla 10 y 11: Downflow (forzando 9pt y protegiendo encabezados 14..8 y 15..21)
    if len(doc.tables) > 10:
        t10 = doc.tables[10]
        if len(t10.rows) >= 6 and len(t10.columns) >= 9:
            df = datos["downflow"]
            enc_f2 = ["14", "13", "12", "11", "10", "09", "08"]
            enc_f3 = ["15", "16", "17", "18", "19", "20", "21"]
            for c in range(7):
                reemplazar_texto_celda(t10.rows[1].cells[c + 1], f"{df[c]:.2f}", font_pt=9, centrar=True)
                if not t10.rows[2].cells[c + 1].text.strip():
                    reemplazar_texto_celda(t10.rows[2].cells[c + 1], enc_f2[c], font_pt=9, centrar=True, negrita=True)
                if not t10.rows[4].cells[c + 1].text.strip():
                    reemplazar_texto_celda(t10.rows[4].cells[c + 1], enc_f3[c], font_pt=9, centrar=True, negrita=True)
            for c, pt_idx in enumerate(range(13, 6, -1)):
                reemplazar_texto_celda(t10.rows[3].cells[c + 1], f"{df[pt_idx]:.2f}", font_pt=9, centrar=True)
            for c, pt_idx in enumerate(range(14, 21)):
                reemplazar_texto_celda(t10.rows[5].cells[c + 1], f"{df[pt_idx]:.2f}", font_pt=9, centrar=True)
            reemplazar_texto_celda(t10.rows[1].cells[8], f"{prom_downflow:.2f}", font_pt=9, centrar=True)

    if len(doc.tables) > 11:
        t11 = doc.tables[11]
        if len(t11.rows) >= 2 and len(t11.columns) >= 3:
            reemplazar_texto_celda(t11.rows[1].cells[0], f"{prom_downflow:.2f}", font_pt=9.5, centrar=True)
            if not t11.rows[1].cells[1].text.strip():
                reemplazar_texto_celda(t11.rows[1].cells[1], "0,28–0,50 m/s", font_pt=9.5, centrar=True)
            reemplazar_texto_celda(t11.rows[1].cells[2], cumple_downflow, font_pt=9.5, centrar=True, negrita=True)

    # 7. Párrafos de promedios, corrección "14 puntos" -> "21 puntos" y Conclusiones
    promedios_vistos = 0
    for p in doc.paragraphs:
        txt = p.text.strip()
        if txt.startswith("Promedio total:"):
            promedios_vistos += 1
            val = prom_inflow if promedios_vistos == 1 else prom_downflow
            reemplazar_en_parrafo(p, r"Promedio total:\s*[\d.,]+\s*m/s", f"Promedio total: {val:.2f} m/s")
        elif "Número de puntos evaluados: 14 puntos" in txt:
            reemplazar_en_parrafo(p, r"14 puntos", "21 puntos")
        elif "(inflow)" in txt.lower():
            reemplazar_en_parrafo(p, r"[\d.,]+\s*m/s", f"{prom_inflow:.2f} m/s")
        elif "(downflow)" in txt.lower():
            reemplazar_en_parrafo(p, r"[\d.,]+\s*m/s", f"{prom_downflow:.2f} m/s")

    salida = io.BytesIO()
    doc.save(salida)
    return salida.getvalue()


# ==================== INTERFAZ PRINCIPAL ====================
st.title("📋 Asistente de Informes QIP — Cabina de Bioseguridad")
st.caption("Sube el Word base para precargar todo al instante. Opcionalmente, sube la foto de la hoja para verla al costado o leerla con IA.")

with st.sidebar:
    st.header("🤖 Lectura con IA (Opcional)")
    api_key = st.text_input("API Key de Gemini", value=obtener_api_key_por_defecto(), type="password")
    modelo = st.text_input("Modelo", value="gemini-3.5-flash-lite")
    st.caption("Si no usas IA, el formulario funciona 100 % al instante sin esperar.")

col_sub1, col_sub2 = st.columns(2)
with col_sub1:
    word_base = st.file_uploader("1. Word base (.docx) de Cabina de Bioseguridad", type=["docx"])
with col_sub2:
    foto_hoja = st.file_uploader("2. Foto de la hoja manuscrita (opcional)", type=["jpg", "jpeg", "png"])

if not word_base:
    st.info("👆 Sube el Word base (.docx) para cargar los campos automáticamente.")
    st.stop()

archivo_id = f"{word_base.name}_{len(word_base.getvalue())}"
if st.session_state.get("archivo_id") != archivo_id:
    st.session_state["archivo_id"] = archivo_id
    st.session_state["base"] = leer_word_cabina(word_base.getvalue())
    st.session_state["alertas_ia"] = []

# Botón opcional de IA (solo aparece si subió foto y hay API key)
if foto_hoja and api_key:
    if st.button("✨ Autocompletar mediciones desde la foto con IA (opcional)"):
        with st.spinner("Leyendo foto con IA..."):
            try:
                ia = extraer_datos_hoja_ia(api_key, modelo, foto_hoja.getvalue())
                base = st.session_state["base"]
                # Solo sobreescribe con IA los campos variables que sí trajo con contenido
                for k in ("fecha", "temp_ambiental", "voltaje_red", "luz_blanca_lux", "luz_uv_lux"):
                    if ia.get(k):
                        base[k] = str(ia[k])
                if any(float(x) > 0 for x in ia.get("inflow_75", [])):
                    base["inflow_75"] = [float(x) for x in ia["inflow_75"][:5]]
                if any(float(x) > 0 for x in ia.get("inflow_25", [])):
                    base["inflow_25"] = [float(x) for x in ia["inflow_25"][:5]]
                if any(float(x) > 0 for x in ia.get("downflow", [])):
                    base["downflow"] = [float(x) for x in ia["downflow"][:21]]
                st.session_state["base"] = base
                st.session_state["alertas_ia"] = ia.get("alertas", [])
                st.success("Mediciones cargadas desde la foto. Se mantuvieron los datos fijos del equipo del Word base.")
                st.rerun()
            except Exception as e:
                st.error(f"La IA no respondió ({e}). Puedes llenar los campos manualmente aquí abajo.")

d = st.session_state["base"]

if st.session_state.get("alertas_ia"):
    st.warning("Avisos de la foto:\n" + "\n".join(f"- {a}" for a in st.session_state["alertas_ia"]))

if foto_hoja:
    col_foto, col_form = st.columns([1, 1.4])
    with col_foto:
        st.subheader("🖼️ Hoja del técnico")
        st.image(foto_hoja, use_container_width=True)
else:
    col_form = st.container()

with col_form:
    st.subheader("✏️ Datos del informe")

    c1, c2, c3 = st.columns(3)
    with c1:
        fecha = st.text_input("Fecha (DD-MM-YYYY)", value=d["fecha"])
        codigo_informe = st.text_input("Código informe", value=d["codigo_informe"])
        cliente = st.text_input("Cliente", value=d["cliente"])
        sede = st.text_input("Sede", value=d["sede"])
    with c2:
        area = st.text_input("Área", value=d["area"])
        equipo = st.text_input("Equipo", value=d["equipo"])
        marca = st.text_input("Marca", value=d["marca"])
        modelo_eq = st.text_input("Modelo", value=d["modelo"])
    with c3:
        serie = st.text_input("Serie", value=d["serie"])
        temp_amb = st.text_input("Temp. ambiental", value=d["temp_ambiental"])
        voltaje = st.text_input("Voltaje red", value=d["voltaje_red"])
        l1, l2 = st.columns(2)
        luz_blanca = l1.text_input("Luz visible (lux)", value=d["luz_blanca_lux"])
        luz_uv = l2.text_input("Luz UV (lux)", value=d["luz_uv_lux"])

    st.markdown("---")
    st.markdown("### 🌬️ Inflow (5 valores por fila separados por espacio)")
    txt_i75 = st.text_input("75% altura (puntos 1 al 5)", value=formatear_lista(d["inflow_75"]))
    txt_i25 = st.text_input("25% altura (puntos 1 al 5)", value=formatear_lista(d["inflow_25"]))

    inflow_75 = parsear_numeros(txt_i75, 5)
    inflow_25 = parsear_numeros(txt_i25, 5)
    vals_in = [Decimal(str(v)) for v in inflow_75 + inflow_25 if v > 0]
    prom_in = redondear_2(float(sum(vals_in) / len(vals_in))) if vals_in else 0.0

    st.markdown("### ⬇️ Downflow (7 valores por fila tal como aparecen en la hoja)")
    df_base = d["downflow"]
    txt_df1 = st.text_input("Fila 1 (puntos 1 → 7)", value=formatear_lista(df_base[0:7]))
    txt_df2 = st.text_input("Fila 2 (puntos 14 → 8, de izq. a der.)", value=formatear_lista(list(reversed(df_base[7:14]))))
    txt_df3 = st.text_input("Fila 3 (puntos 15 → 21)", value=formatear_lista(df_base[14:21]))

    df_f1 = parsear_numeros(txt_df1, 7)
    df_f2 = parsear_numeros(txt_df2, 7)
    df_f3 = parsear_numeros(txt_df3, 7)
    downflow = df_f1 + list(reversed(df_f2)) + df_f3

    vals_df = [Decimal(str(v)) for v in downflow if v > 0]
    prom_df = redondear_2(float(sum(vals_df) / len(vals_df))) if vals_df else 0.0

    m1, m2 = st.columns(2)
    m1.metric("Promedio Inflow (≥ 0.51 m/s)", f"{prom_in:.2f} m/s", "CUMPLE (SI)" if prom_in >= 0.51 else "NO CUMPLE")
    m2.metric("Promedio Downflow (0.28–0.50 m/s)", f"{prom_df:.2f} m/s", "CUMPLE (SI)" if 0.28 <= prom_df <= 0.50 else "FUERA DE RANGO")

    datos_finales = {
        "fecha": fecha,
        "codigo_informe": codigo_informe,
        "cliente": cliente,
        "sede": sede,
        "area": area,
        "equipo": equipo,
        "marca": marca,
        "modelo": modelo_eq,
        "serie": serie,
        "temp_ambiental": temp_amb,
        "voltaje_red": voltaje,
        "luz_blanca_lux": luz_blanca,
        "luz_uv_lux": luz_uv,
        "inflow_75": inflow_75,
        "inflow_25": inflow_25,
        "downflow": downflow,
    }

    docx_actualizado = actualizar_word_cabina(word_base.getvalue(), datos_finales)
    nombre_salida = f"INFORME_{equipo}_{marca}_{serie or 'NUEVO'}.docx".replace(" ", "_")

    st.download_button(
        label="📄 Descargar Informe Word Actualizado (.docx)",
        data=docx_actualizado,
        file_name=nombre_salida,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True,
    )