import io
import os
import re
import time

import markdown
import streamlit as st
from docx import Document
from docx.shared import Pt
from dotenv import load_dotenv
from google import genai
from google.genai import types
from pdf2image import convert_from_bytes
from PIL import Image
from xhtml2pdf import pisa

# 1. CONFIGURAZIONE PAGINA (deve essere il primissimo comando Streamlit)
st.set_page_config(
    page_title="CAF AI Doc Translator",
    layout="wide",
    page_icon="⚖️",
)

load_dotenv()

MODEL_NAME = "gemini-3.6-flash"
PAGE_BREAK_MARKER = "===PAGE_BREAK==="

SYSTEM_PROMPT = f"""Sei un traduttore ufficiale e giurato esperto in atti amministrativi, anagrafici e fiscali per CAF e patronati italiani.

OBIETTIVO:
Traduci fedelmente in italiano il contenuto del documento fornito, mantenendo una corrispondenza ESATTA pagina per pagina.

REGOLE TASSATIVE:
1. ZERO TESTO AGGIUNTIVO: Non aggiungere titoli introduttivi, note, commenti, intestazioni (es. "Tipo documento") o conclusioni. Restituisci SOLO la traduzione del testo presente nel documento.
2. CORRISPONDENZA PAGINE 1-A-1:
   - La pagina X della traduzione deve contenere ESCLUSIVAMENTE la traduzione di quanto scritto nella pagina X dell'originale.
   - Se il documento ha più pagine, separa una pagina dalla successiva inserendo su una riga vuota esattamente questo marcatore:
     {PAGE_BREAK_MARKER}
   - Non inserire {PAGE_BREAK_MARKER} prima della prima pagina né dopo l'ultima.
3. DATI ANAGRAFICI E CODICI: Nomi, cognomi, date, numeri di protocollo, codici CNIC/NADRA, passaporti, importi e toponimi devono rimanere identici all'originale.
4. STRUTTURA E TABELLE: Riproduci tabelle ed elenchi con la sintassi Markdown (| col 1 | col 2 |).
5. TIMBRI E FIRME: Segnala timbri o firme leggibili tra parentesi quadre, es. [Timbro: Union Council].
6. MARCATORI DI REVISIONE (obbligatori per il controllo umano):
   - Racchiudi tra [[A:testo]] (Arancione) TUTTI i nomi propri di persona, date, numeri di documento/CNIC/passaporto, codici fiscali, numeri di protocollo e importi numerici da ricontrollare.
   - Racchiudi tra [[R:testo]] (Rosso) qualsiasi parola, cifra o sigla sfocata, ambigua, parzialmente coperta da timbri o di cui non sei sicuro al 100% (es. [[R:illeggibile]] o [[R:1984?]]).
   - Non annidare mai i marcatori tra loro.
"""


# 2. AUTENTICAZIONE
def check_password() -> bool:
    """Restituisce True se l'utente ha inserito la password corretta."""
    def password_entered():
        if st.session_state["pwd_input"] == st.secrets["APP_PASSWORD"]:
            st.session_state["password_correct"] = True
            del st.session_state["pwd_input"]
        else:
            st.session_state["password_correct"] = False

    if st.session_state.get("password_correct", False):
        return True

    st.title("🔒 Accesso Riservato CAF")
    st.text_input("Password", type="password", on_change=password_entered, key="pwd_input")
    if "password_correct" in st.session_state:
        st.error("Password errata.")
    return False


if not check_password():
    st.stop()


# 3. UTILITY IMMAGINI E MARCATORI
def optimize_image(img: Image.Image, max_dim: int = 1600) -> bytes:
    """Ottimizza un oggetto PIL Image riducendone risoluzione e peso."""
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img_copy = img.copy()
    if max(img_copy.size) > max_dim:
        img_copy.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img_copy.save(buf, format="JPEG", quality=85, optimize=True)
    return buf.getvalue()


def strip_review_markers(md_text: str) -> str:
    """Rimuove i marcatori [[A:...]] e [[R:...]] per l'esportazione pulita."""
    return re.sub(r"\[\[[AR]:(.*?)\]\]", r"\1", md_text, flags=re.DOTALL)


def render_highlighted_html(md_text: str) -> str:
    """Converte il Markdown in HTML evidenziando [[A:...]] in arancione e [[R:...]] in rosso."""
    # Sostituisce i marcatori con span HTML prima della conversione Markdown
    highlighted = re.sub(
        r"\[\[R:(.*?)\]\]",
        r'<span style="background-color:#ffcccc; color:#990000; padding:1px 4px; border-radius:3px; font-weight:600; border:1px solid #ff6666;">\1</span>',
        md_text,
        flags=re.DOTALL,
    )
    highlighted = re.sub(
        r"\[\[A:(.*?)\]\]",
        r'<span style="background-color:#ffe5b4; color:#8a4500; padding:1px 4px; border-radius:3px; font-weight:600; border:1px solid #ffb347;">\1</span>',
        highlighted,
        flags=re.DOTALL,
    )
    highlighted = highlighted.replace(
        PAGE_BREAK_MARKER,
        '<hr style="border:2px dashed #3182ce; margin:20px 0;"><div style="text-align:center; color:#3182ce; font-size:0.85em; font-weight:bold;">--- SALTO PAGINA ---</div><hr style="border:2px dashed #3182ce; margin:20px 0;">',
    )
    return markdown.markdown(highlighted, extensions=["tables"])


# 4. ESPORTAZIONE DOCX E PDF (1-a-1 con salti pagina e senza marcatori)
def create_docx_from_markdown(md_text: str) -> io.BytesIO:
    clean_text = strip_review_markers(md_text)
    pages = [p.strip() for p in clean_text.split(PAGE_BREAK_MARKER)]

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)

    def flush_table(t_lines):
        if not t_lines:
            return
        rows = [
            [cell.strip() for cell in r.split("|")[1:-1]]
            for r in t_lines
            if not set(r.strip()).issubset({"-", "|", " ", ":"})
        ]
        if not rows:
            return
        max_cols = max(len(r) for r in rows)
        table = doc.add_table(rows=len(rows), cols=max_cols)
        table.style = "Light Shading Accent 1"
        for r_idx, row in enumerate(rows):
            for c_idx in range(min(len(row), max_cols)):
                table.cell(r_idx, c_idx).text = row[c_idx]

    for p_idx, page_content in enumerate(pages):
        if p_idx > 0:
            doc.add_page_break()

        lines = page_content.split("\n")
        table_lines = []
        in_table = False

        for line in lines:
            stripped = line.strip()
            if stripped.startswith("|") and stripped.endswith("|"):
                in_table = True
                table_lines.append(stripped)
            else:
                if in_table:
                    flush_table(table_lines)
                    table_lines = []
                    in_table = False

                if stripped.startswith("### "):
                    doc.add_heading(stripped[4:], level=3)
                elif stripped.startswith("## "):
                    doc.add_heading(stripped[3:], level=2)
                elif stripped.startswith("# "):
                    doc.add_heading(stripped[2:], level=1)
                elif stripped.startswith("- ") or stripped.startswith("* "):
                    doc.add_paragraph(stripped[2:], style="List Bullet")
                elif stripped:
                    doc.add_paragraph(stripped)

        if in_table:
            flush_table(table_lines)

    docx_io = io.BytesIO()
    doc.save(docx_io)
    docx_io.seek(0)
    return docx_io


def create_pdf_from_markdown(md_text: str) -> io.BytesIO:
    clean_text = strip_review_markers(md_text)
    pages = [p.strip() for p in clean_text.split(PAGE_BREAK_MARKER)]
    html_pages = [markdown.markdown(p, extensions=["tables"]) for p in pages]
    html_content = "<pdf:nextpage />".join(html_pages)

    font_paths = [
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
        "/Library/Fonts/Arial Unicode.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
    ]
    font_path = next((fp for fp in font_paths if os.path.exists(fp)), "")
    font_face_css = (
        f"@font-face {{ font-family: 'UniversalFont'; src: url('{font_path}'); }}"
        if font_path
        else ""
    )

    styled_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <style>
            {font_face_css}
            @page {{ size: a4 portrait; margin: 2cm; }}
            body {{ font-family: 'UniversalFont', Arial, sans-serif; font-size: 10pt; color: #333; line-height: 1.45; }}
            h1 {{ font-size: 15pt; color: #1a365d; border-bottom: 1.5px solid #2b6cb0; padding-bottom: 3px; }}
            h2 {{ font-size: 13pt; color: #1a365d; }}
            table {{ width: 100%; border-collapse: collapse; margin: 8px 0; }}
            th, td {{ border: 1px solid #cbd5e0; padding: 5px 7px; text-align: left; font-size: 9pt; }}
            th {{ background-color: #edf2f7; font-weight: bold; }}
        </style>
    </head>
    <body>
        {html_content}
    </body>
    </html>
    """
    pdf_io = io.BytesIO()
    pisa.CreatePDF(styled_html, dest=pdf_io)
    pdf_io.seek(0)
    return pdf_io


# 5. INTERFACCIA PRINCIPALE
st.title("⚖️ CAF & Patronati - Traduttore Documenti Ufficiali")

api_key = os.getenv("GEMINI_API_KEY") or st.secrets.get("GEMINI_API_KEY", None)
if not api_key:
    st.warning("⚠️ Chiave API non trovata nelle variabili d'ambiente o nei Secrets.")
    api_key = st.text_input("Inserisci GEMINI_API_KEY:", type="password")

if not api_key:
    st.info("👋 Inserisci la tua API Key di Google Gemini per iniziare.")
    st.stop()

client = genai.Client(api_key=api_key)

uploaded_file = st.file_uploader(
    "Trascina qui il documento (PDF, Scansione, PNG, JPG, DOCX)",
    type=["pdf", "png", "jpg", "jpeg", "docx"],
)

if uploaded_file:
    file_bytes = uploaded_file.read()
    file_ext = uploaded_file.name.split(".")[-1].lower()

    col_input, col_action = st.columns([2, 1])
    with col_input:
        st.write(f"📁 **File selezionato:** `{uploaded_file.name}` ({len(file_bytes) / 1024:.1f} KB)")
    with col_action:
        translate_btn = st.button("🚀 Avvia Traduzione", type="primary", use_container_width=True)

    if translate_btn:
        parts = []
        preview_images = []

        with st.spinner("Preparazione e ottimizzazione pagine..."):
            if file_ext == "pdf":
                images = convert_from_bytes(file_bytes, dpi=150)
                total_pages = len(images)
                for idx, img in enumerate(images, start=1):
                    opt_bytes = optimize_image(img, max_dim=1600)
                    preview_images.append(opt_bytes)
                    parts.append(f"--- INIZIO PAGINA {idx} DI {total_pages} ---")
                    parts.append(types.Part.from_bytes(data=opt_bytes, mime_type="image/jpeg"))
                    parts.append(f"--- FINE PAGINA {idx} DI {total_pages} ---")
            elif file_ext in ["png", "jpg", "jpeg"]:
                img = Image.open(io.BytesIO(file_bytes))
                opt_bytes = optimize_image(img, max_dim=1600)
                preview_images.append(opt_bytes)
                parts.append("--- INIZIO PAGINA 1 DI 1 ---")
                parts.append(types.Part.from_bytes(data=opt_bytes, mime_type="image/jpeg"))
                parts.append("--- FINE PAGINA 1 DI 1 ---")
            elif file_ext == "docx":
                doc_temp = Document(io.BytesIO(file_bytes))
                raw_text = "\n".join([p.text for p in doc_temp.paragraphs if p.text.strip()])
                parts.append(raw_text)

            parts.append(
                f"Traduci fedelmente in italiano rispettando il numero esatto di pagine, "
                f"senza aggiungere testo extra, usando {PAGE_BREAK_MARKER} tra una pagina e l'altra "
                f"e applicando i marcatori [[A:...]] e [[R:...]]."
            )

        st.write("🔄 **Elaborazione in corso...**")
        output_container = st.empty()
        full_text = ""
        success = False
        max_retries = 3

        for attempt in range(max_retries):
            try:
                response_stream = client.models.generate_content_stream(
                    model=MODEL_NAME,
                    contents=parts,
                    config=types.GenerateContentConfig(
                        system_instruction=SYSTEM_PROMPT,
                        temperature=0.1,
                    ),
                )
                for chunk in response_stream:
                    if chunk.text:
                        full_text += chunk.text
                        output_container.markdown(full_text + "▌")

                output_container.markdown(full_text)
                success = True
                break
            except Exception as err:
                if "503" in str(err) and attempt < max_retries - 1:
                    st.warning(f"Server occupato. Nuovo tentativo tra {2 * (attempt + 1)} secondi...")
                    time.sleep(2 * (attempt + 1))
                else:
                    st.error(f"Errore durante l'elaborazione: {err}")
                    break

        if success:
            st.session_state["raw_translation"] = full_text
            st.session_state["original_pages"] = preview_images
            st.session_state["source_filename"] = uploaded_file.name.rsplit(".", 1)[0]
            st.success("✅ Traduzione completata!")
            time.sleep(0.5)
            st.rerun()


# 6. REVISIONE AFFIANCATA E DOWNLOAD
if "raw_translation" in st.session_state:
    st.divider()
    st.subheader("✏️ Revisione Affiancata e Validazione")
    st.caption(
        "Legenda controlli: "
        "🟧 **Arancione** `[[A:...]]` = Nomi, date, codici, importi da verificare | "
        "🟥 **Rosso** `[[R:...]]` = Testo incerto, sfocato o illeggibile. "
        "*(I marcatori vengono rimossi automaticamente nei file Word/PDF scaricati.)*"
    )

    col_orig, col_rev = st.columns(2)

    with col_orig:
        st.markdown("#### 📄 Documento Originale")
        orig_pages = st.session_state.get("original_pages", [])
        if orig_pages:
            if len(orig_pages) > 1:
                page_num = st.number_input(
                    "Seleziona pagina originale",
                    min_value=1,
                    max_value=len(orig_pages),
                    value=1,
                    step=1,
                )
                st.image(orig_pages[page_num - 1], caption=f"Pagina {page_num} di {len(orig_pages)}", use_container_width=True)
            else:
                st.image(orig_pages[0], caption="Pagina 1 di 1", use_container_width=True)
        else:
            st.info("Anteprima visiva non disponibile per i file DOCX.")

    with col_rev:
        st.markdown("#### 🇮🇹 Traduzione")
        tab_preview, tab_edit = st.tabs(["👁️ Anteprima Evidenziata", "✏️ Modifica Testo"])

        with tab_edit:
            edited_translation = st.text_area(
                "Modifica la traduzione (lascia o rimuovi i tag [[A:...]] / [[R:...]] come preferisci):",
                value=st.session_state["raw_translation"],
                height=550,
                key="edited_translation_area",
            )
            st.session_state["raw_translation"] = edited_translation

        with tab_preview:
            st.markdown(
                f"""
                <div style="border:1px solid #e2e8f0; border-radius:8px; padding:16px; height:550px; overflow-y:auto; background-color:#ffffff; color:#1a202c;">
                    {render_highlighted_html(st.session_state["raw_translation"])}
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.divider()
    base_name = st.session_state.get("source_filename", "documento")
    final_text = st.session_state["raw_translation"]

    col_docx, col_pdf = st.columns(2)
    with col_docx:
        st.download_button(
            "📥 Scarica Word (.docx) Pulito",
            data=create_docx_from_markdown(final_text),
            file_name=f"TRADOTTO_{base_name}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with col_pdf:
        st.download_button(
            "📄 Scarica PDF Pulito",
            data=create_pdf_from_markdown(final_text),
            file_name=f"TRADOTTO_{base_name}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
