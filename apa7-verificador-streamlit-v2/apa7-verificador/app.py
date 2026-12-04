import os, tempfile
import streamlit as st
import streamlit.components.v1 as components
import contenido
from apa7_checker import generar_informe
from docx_writer import generar_docx

st.set_page_config(page_title="Verificador APA 7", page_icon="📚", layout="wide")
st.title("📚 Verificador APA 7.ª edición")
st.caption("Revisa citas y referencias, verifica DOI/URL y contenido de las fuentes, resalta los errores antes de corregirlos y genera un Word corregido.")

def secreto():
    try: return st.secrets.get("ANTHROPIC_API_KEY", "")
    except Exception: return ""

with st.sidebar:
    st.header("Opciones")
    lang = st.radio("Idioma del documento", ["es", "en"], format_func=lambda x: "Español" if x == "es" else "English")
    online = st.checkbox("Verificar DOI, URL y contenido en línea", value=True)
    doble = st.checkbox("Interlineado doble en la lista de referencias", value=True)
    st.subheader("Verificación de contenido con IA (opcional)")
    key = st.text_input("Clave API de Anthropic", type="password", value=secreto(),
                        help="Sin clave solo se usa una heurística que NO confirma el respaldo de la fuente.")
    modelo = st.text_input("Modelo", value=contenido.MODELO)
    st.caption("Si usa IA, las frases de su trabajo que citan fuentes y los resúmenes/páginas de esas fuentes se envían a la API de Anthropic. No se envía el documento completo. La clave no se guarda.")
    st.markdown("**Formato requerido:** título «Referencias» en una línea aparte, una referencia por párrafo. Para conservar portada, encabezados, tablas e imágenes use **.docx**.")

tab_file, tab_text = st.tabs(["📄 Subir documento", "✍️ Pegar texto"])
with tab_file: up = st.file_uploader("Documento académico (.docx, .txt, .md)", type=["docx", "txt", "md"])
with tab_text: pasted = st.text_area("Texto con sección «Referencias»", height=240)

if st.button("Revisar y corregir documento", type="primary"):
    if not up and not pasted.strip():
        st.warning("Suba un archivo o pegue su texto."); st.stop()
    suf = os.path.splitext(up.name)[1] if up else ".txt"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suf) as f:   # copia temporal: el archivo original nunca se modifica
        f.write(up.getvalue() if up else pasted.encode("utf-8")); path = f.name
    barra = st.progress(0.0, "Iniciando…")
    try:
        res = generar_informe(path, lang, not online, key or None, modelo, lambda fr, m: barra.progress(min(fr, 1.0), m))
        datos, avisos = generar_docx(path, res, doble)
        st.session_state["r"] = dict(res=res, docx=datos, avisos=avisos, nombre=(up.name if up else "texto pegado"))
    except Exception as e:
        st.error(f"No se pudo procesar el documento: {e}"); st.stop()
    finally:
        os.unlink(path); barra.empty()

if "r" in st.session_state:
    r = st.session_state["r"]; res, rs = r["res"], r["res"]["resumen"]
    st.success(f"Análisis terminado: {r['nombre']}. El documento original no fue modificado.")
    st.download_button("⬇️ Descargar Word corregido (Documento_Corregido_APA7.docx)", r["docx"], "Documento_Corregido_APA7.docx",
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", use_container_width=True)
    for a in r["avisos"]: st.warning(a)
    c = st.columns(6)
    c[0].metric("Refs. corregidas", len(rs["refs_corregidas"])); c[1].metric("Refs. sin cambios", len(rs["refs_sin_cambios"]))
    c[2].metric("Refs. revisión manual", len(rs["refs_manual"])); c[3].metric("Citas corregidas", len(rs["cit_corregidas"]))
    c[4].metric("Citas sin cambios", rs["cit_sin_cambios"]); c[5].metric("Citas revisión manual", len(rs["cit_manual"]))
    t1, t2 = st.tabs(["📋 Informe completo (errores → correcciones)", "🧾 Resumen de modificaciones"])
    with t1:
        components.html(res["R"].html_doc(), height=900, scrolling=True)
        d1, d2 = st.columns(2)
        d1.download_button("⬇️ Informe HTML", res["R"].html_doc(), "informe_apa7.html", "text/html")
        d2.download_button("⬇️ Informe Markdown", res["R"].markdown(), "informe_apa7.md", "text/markdown")
    with t2:
        st.subheader("Referencias corregidas"); st.dataframe([{"#": i, "Original": o, "Corregida": n} for i, o, n in rs["refs_corregidas"]], use_container_width=True)
        st.subheader("Referencias sin cambios"); st.write([f"{i}. {x[:90]}…" for i, x in rs["refs_sin_cambios"]] or "Ninguna")
        st.subheader("Referencias que requieren revisión manual (marcadas en amarillo en el Word)")
        st.dataframe([{"#": i, "Referencia": o, "Motivo": "; ".join(p)} for i, o, p in rs["refs_manual"]], use_container_width=True)
        st.subheader("Citas en el texto corregidas"); st.dataframe([{"Original": o, "Corregida": n} for o, n in rs["cit_corregidas"]], use_container_width=True)
        st.subheader("Citas que requieren revisión manual"); st.dataframe([{"Cita": o, "Motivo": m} for o, m in rs["cit_manual"]], use_container_width=True)
    st.info("Las referencias pendientes conservan su texto (con solo las correcciones formales seguras) y llevan una marca amarilla «REVISIÓN MANUAL». No se inventó ningún dato bibliográfico.")
