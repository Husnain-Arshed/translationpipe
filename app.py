import base64
import io
import os
import re
import time

import markdown
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.shared import Pt, RGBColor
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
Traduci fedelmente in italiano il contenuto del documento fornito, mantenendo una corrispondenza ESATTA pagina per pagina e una resa grafica pulita e fedele alla struttura dell'originale.

REGOLE TASSATIVE:
1. ZERO TESTO AGGIUNTIVO: Non aggiungere commenti, note personali o frasi introduttive/conclusive. Restituisci SOLO la traduzione del documento.
2. CORRISPONDENZA PAGINE 1-A-1:
   - La pagina X della traduzione deve contenere ESCLUSIVAMENTE la traduzione della pagina X dell'originale.
   - Se il documento ha più pagine, separa una pagina dalla successiva inserendo su una riga vuota esattamente:
     {PAGE_BREAK_MARKER}
   - Non inserire {PAGE_BREAK_MARKER} prima della prima pagina né dopo l'ultima.
3. IMPAGINAZIONE E GERARCHIA VISIVA (stile atto ufficiale tradotto):
   - Riproduci la gerarchia della pagina originale:
     * `#` per l'intestazione principale dell'ente/ministero (verrà centrata).
     * `##` per il titolo dell'atto/certificato (verrà centrato).
     * `###` per i titoli delle singole sezioni interne (verranno allineati a sinistra con evidenziazione sobria).
   - Se il documento ha moduli a campi (es. Nome / Cognome / Data), usa tabelle Markdown pulite (`| Campo | Valore |`) che rispecchiano l'ordine e la disposizione originale.
   - Usa `---` solo se presente un separatore visivo netto nell'originale.
   - Inserisci blocchi di timbri, sigilli o firme leggibili come citazione Markdown su riga dedicata, es.:
     > [Timbro: Union Council] — [Firma illeggibile]
4. DATI ANAGRAFICI E CODICI: Nomi, cognomi, date, numeri di protocollo, codici CNIC/NADRA, passaporti, importi e toponimi devono rimanere identici all'originale.
5. MARCATORI DI REVISIONE CON COORDINATE (obbligatori):
   - Racchiudi tra `[[A:testo|ymin,xmin,ymax,xmax]]` (Arancione) TUTTI i nomi propri di persona, date, numeri di documento/CNIC/passaporto, codici fiscali, numeri di protocollo e importi numerici da ricontrollare.
   - Racchiudi tra `[[R:testo|ymin,xmin,ymax,xmax]]` (Rosso) qualsiasi parola, cifra o sigla sfocata, ambigua, parzialmente coperta da timbri o non sicura al 100% (es. `[[R:1984?|420,150,445,230]]`).
   - Le coordinate `ymin,xmin,ymax,xmax` sono interi da 0 a 1000 riferiti alla posizione esatta del testo nella pagina immagine originale (se il file è solo testo/DOCX, ometti `|ymin,xmin,ymax,xmax`).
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
    """Rimuove i marcatori [[A:...|coords]] e [[R:...|coords]] per l'esportazione pulita."""
    return re.sub(
        r"\[\[[AR]:(.*?)(?:\|\d+,\d+,\d+,\d+)?\]\]",
        r"\1",
        md_text,
        flags=re.DOTALL,
    )


def md_to_interactive_html(md_text: str) -> str:
    """Converte il Markdown della singola pagina in HTML con badge cliccabili collegati alle coordinate."""
    def replace_tag(match, tag_type: str) -> str:
        content = match.group(1)
        coords = match.group(2) or ""
        css_class = "badge-red" if tag_type == "R" else "badge-orange"
        if coords:
            return (
                f'<span class="review-badge {css_class} clickable" '
                f'data-coords="{coords}" title="Clicca per evidenziare sul documento originale">'
                f"{content}</span>"
            )
        return f'<span class="review-badge {css_class}">{content}</span>'

    processed = re.sub(
        r"\[\[R:(.*?)(?:\|(\d+,\d+,\d+,\d+))?\]\]",
        lambda m: replace_tag(m, "R"),
        md_text,
        flags=re.DOTALL,
    )
    processed = re.sub(
        r"\[\[A:(.*?)(?:\|(\d+,\d+,\d+,\d+))?\]\]",
        lambda m: replace_tag(m, "A"),
        processed,
        flags=re.DOTALL,
    )
    return markdown.markdown(processed, extensions=["tables"])


def render_interactive_split_view(img_bytes: bytes | None, page_md: str, page_idx: int, total_pages: int):
    """Renderizza il visualizzatore sincronizzato HTML/JS con highlight istantaneo sull'immagine."""
    translated_html = md_to_interactive_html(page_md)

    if img_bytes:
        b64_img = base64.b64encode(img_bytes).decode("utf-8")
        left_panel = f"""
        <div class="img-wrapper" id="imgWrapper">
            <img src="data:image/jpeg;base64,{b64_img}" id="docImg" alt="Pagina {page_idx}" />
            <div id="rowHighlight" class="row-highlight"></div>
            <div id="boxHighlight" class="box-highlight"></div>
        </div>
        """
    else:
        left_panel = '<div class="empty-msg">Anteprima visiva non disponibile per file DOCX.</div>'

    html_code = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8" />
    <style>
        * {{ box-sizing: border-box; }}
        body {{
            margin: 0;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
            color: #1a202c;
            background: transparent;
        }}
        .split-container {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 16px;
            height: 640px;
        }}
        .panel {{
            border: 1px solid #e2e8f0;
            border-radius: 10px;
            background: #ffffff;
            display: flex;
            flex-direction: column;
            overflow: hidden;
            box-shadow: 0 1px 3px rgba(0,0,0,0.05);
        }}
        .panel-header {{
            background: #f8fafc;
            border-bottom: 1px solid #e2e8f0;
            padding: 10px 14px;
            font-weight: 600;
            font-size: 14px;
            color: #334155;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }}
        .panel-body {{
            padding: 16px;
            overflow-y: auto;
            flex: 1;
        }}
        .img-body {{
            background: #f1f5f9;
            padding: 12px;
            display: flex;
            justify-content: center;
            align-items: flex-start;
        }}
        .img-wrapper {{
            position: relative;
            display: inline-block;
            width: 100%;
            line-height: 0;
        }}
        .img-wrapper img {{
            width: 100%;
            height: auto;
            border-radius: 4px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.12);
        }}
        /* Overlay riga e riquadro */
        .row-highlight {{
            position: absolute;
            left: 0;
            width: 100%;
            background: rgba(255, 215, 0, 0.22);
            border-top: 1px dashed rgba(217, 119, 6, 0.6);
            border-bottom: 1px dashed rgba(217, 119, 6, 0.6);
            pointer-events: none;
            opacity: 0;
            transition: opacity 0.25s ease;
        }}
        .box-highlight {{
            position: absolute;
            border: 3px solid #ef4444;
            background: rgba(239, 68, 68, 0.20);
            border-radius: 4px;
            box-shadow: 0 0 0 3px rgba(239, 68, 68, 0.25);
            pointer-events: none;
            opacity: 0;
            transition: opacity 0.25s ease;
        }}
        .box-highlight.orange-mode {{
            border-color: #f97316;
            background: rgba(249, 115, 22, 0.22);
            box-shadow: 0 0 0 3px rgba(249, 115, 22, 0.25);
        }}
        .active-flash {{
            opacity: 1 !important;
            animation: pulseBox 0.55s ease-in-out 2;
        }}
        @keyframes pulseBox {{
            0% {{ transform: scale(1); }}
            50% {{ transform: scale(1.04); }}
            100% {{ transform: scale(1); }}
        }}

        /* Stile documento tradotto (coerente col PDF) */
        .doc-content {{
            font-size: 14px;
            line-height: 1.55;
        }}
        .doc-content h1 {{
            text-align: center;
            font-size: 17px;
            color: #1b365d;
            text-transform: uppercase;
            border-bottom: 2px solid #1b365d;
            padding-bottom: 4px;
            margin-top: 0;
        }}
        .doc-content h2 {{
            text-align: center;
            font-size: 15px;
            color: #2c5282;
            margin-top: 12px;
        }}
        .doc-content h3 {{
            font-size: 14px;
            color: #1b365d;
            background: #f1f5f9;
            border-left: 3px solid #1b365d;
            padding: 3px 8px;
            margin-top: 12px;
        }}
        .doc-content blockquote {{
            margin: 10px 0;
            padding: 6px 10px;
            background: #f8fafc;
            border: 1px dashed #94a3b8;
            color: #475569;
            font-style: italic;
            font-size: 13px;
        }}
        .doc-content hr {{
            border: 0;
            border-top: 1px solid #cbd5e1;
            margin: 14px 0;
        }}
        .doc-content table {{
            width: 100%;
            border-collapse: collapse;
            margin: 10px 0;
            font-size: 13px;
        }}
        .doc-content th, .doc-content td {{
            border: 1px solid #cbd5e1;
            padding: 6px 8px;
            text-align: left;
            vertical-align: top;
        }}
        .doc-content th {{
            background: #edf2f7;
            font-weight: 600;
            color: #1b365d;
        }}

        /* Badge revisione */
        .review-badge {{
            padding: 1px 5px;
            border-radius: 4px;
            font-weight: 600;
            display: inline-block;
            transition: transform 0.1s ease, box-shadow 0.15s ease;
        }}
        .badge-orange {{
            background-color: #ffedd5;
            color: #9a3412;
            border: 1px solid #fb923c;
        }}
        .badge-red {{
            background-color: #fee2e2;
            color: #991b1b;
            border: 1px solid #f87171;
        }}
        .clickable {{
            cursor: pointer;
        }}
        .clickable:hover {{
            transform: translateY(-1px);
            box-shadow: 0 2px 5px rgba(0,0,0,0.15);
        }}
        .empty-msg {{
            color: #64748b;
            padding: 24px;
            text-align: center;
        }}
    </style>
    </head>
    <body>
        <div class="split-container">
            <div class="panel">
                <div class="panel-header">
                    <span>📄 Documento Originale</span>
                    <span>Pagina {page_idx} di {total_pages}</span>
                </div>
                <div class="panel-body img-body" id="imgScrollContainer">
                    {left_panel}
                </div>
            </div>

            <div class="panel">
                <div class="panel-header">
                    <span>🇮🇹 Traduzione (Pagina {page_idx})</span>
                    <span style="font-size:12px; font-weight:400; color:#64748b;">Clicca sui tag colorati per localizzarli</span>
                </div>
                <div class="panel-body doc-content">
                    {translated_html}
                </div>
            </div>
        </div>

        <script>
            let hideTimer = null;

            document.querySelectorAll('.review-badge.clickable').forEach(badge => {{
                badge.addEventListener('click', () => {{
                    const coordsStr = badge.getAttribute('data-coords');
                    if (!coordsStr) return;

                    const parts = coordsStr.split(',').map(Number);
                    if (parts.length !== 4 || parts.some(isNaN)) return;

                    const [ymin, xmin, ymax, xmax] = parts;
                    const box = document.getElementById('boxHighlight');
                    const row = document.getElementById('rowHighlight');
                    const container = document.getElementById('imgScrollContainer');
                    const img = document.getElementById('docImg');
                    if (!box || !row || !img) return;

                    // Calcolo percentuale (coordinate Gemini 0..1000)
                    const topPct = Math.max(0, (ymin / 10) - 0.4);
                    const leftPct = Math.max(0, (xmin / 10) - 0.5);
                    const heightPct = Math.max(1.8, ((ymax - ymin) / 10) + 0.8);
                    const widthPct = Math.max(2.0, ((xmax - xmin) / 10) + 1.0);

                    row.style.top = topPct + '%';
                    row.style.height = heightPct + '%';

                    box.style.top = topPct + '%';
                    box.style.left = leftPct + '%';
                    box.style.height = heightPct + '%';
                    box.style.width = widthPct + '%';

                    if (badge.classList.contains('badge-orange')) {{
                        box.classList.add('orange-mode');
                    }} else {{
                        box.classList.remove('orange-mode');
                    }}

                    // Reset animazione
                    box.classList.remove('active-flash');
                    row.classList.remove('active-flash');
                    void box.offsetWidth;
                    box.classList.add('active-flash');
                    row.classList.add('active-flash');

                    // Scroll automatico verso la riga sull'immagine
                    const targetY = (ymin / 1000) * img.clientHeight - (container.clientHeight / 3);
                    container.scrollTo({{ top: Math.max(0, targetY), behavior: 'smooth' }});

                    if (hideTimer) clearTimeout(hideTimer);
                    hideTimer = setTimeout(() => {{
                        box.classList.remove('active-flash');
                        row.classList.remove('active-flash');
                    }}, 2200);
                }});
            }});
        </script>
    </body>
    </html>
    """
    components.html(html_code, height=660, scrolling=False)


# 4. ESPORTAZIONE DOCX E PDF (1-a-1 con Auto-Fit per pagina)
def add_formatted_runs(paragraph, text: str):
    """Supporta grassetto (**testo**) e corsivo (*testo*) nei paragrafi Word."""
    tokens = re.split(r"(\*\*.*?\*\*|\*.*?\*)", text)
    for token in tokens:
        if token.startswith("**") and token.endswith("**"):
            run = paragraph.add_run(token[2:-2])
            run.bold = True
        elif token.startswith("*") and token.endswith("*"):
            run = paragraph.add_run(token[1:-1])
            run.italic = True
        elif token:
            paragraph.add_run(token)


def create_docx_from_pages(pages_list: list[str]) -> io.BytesIO:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)
    style.font.color.rgb = RGBColor(0x22, 0x22, 0x22)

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
        table.style = "Light Grid Accent 1"
        for r_idx, row in enumerate(rows):
            for c_idx in range(min(len(row), max_cols)):
                cell = table.cell(r_idx, c_idx)
                cell.text = ""
                add_formatted_runs(cell.paragraphs[0], row[c_idx])

    for p_idx, raw_page in enumerate(pages_list):
        if p_idx > 0:
            doc.add_page_break()

        clean_page = strip_review_markers(raw_page).strip()
        lines = clean_page.split("\n")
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

                if stripped in ("---", "***", "___"):
                    p = doc.add_paragraph("─" * 55)
                    p.runs[0].font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)
                elif stripped.startswith("> "):
                    p = doc.add_paragraph()
                    run = p.add_run(stripped[2:])
                    run.italic = True
                    run.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                elif stripped.startswith("### "):
                    doc.add_heading(stripped[4:], level=3)
                elif stripped.startswith("## "):
                    doc.add_heading(stripped[3:], level=2)
                elif stripped.startswith("# "):
                    doc.add_heading(stripped[2:], level=1)
                elif stripped.startswith("- ") or stripped.startswith("* "):
                    p = doc.add_paragraph(style="List Bullet")
                    add_formatted_runs(p, stripped[2:])
                elif stripped:
                    p = doc.add_paragraph()
                    add_formatted_runs(p, stripped)

        if in_table:
            flush_table(table_lines)

    docx_io = io.BytesIO()
    doc.save(docx_io)
    docx_io.seek(0)
    return docx_io


# Preset di densità dal più arioso al più compatto per garantire il fit 1-a-1
PDF_DENSITY_PRESETS = [
    {"id": "p0", "font": "9.5pt", "lh": "1.38", "pad": "4px 6px",   "h1": "13.5pt", "h2": "11.5pt", "h3": "10pt",  "gap": "6px"},
    {"id": "p1", "font": "8.8pt", "lh": "1.30", "pad": "3px 5px",   "h1": "12.5pt", "h2": "10.8pt", "h3": "9.3pt", "gap": "5px"},
    {"id": "p2", "font": "8.0pt", "lh": "1.22", "pad": "2.5px 4px", "h1": "11.5pt", "h2": "10.0pt", "h3": "8.6pt", "gap": "4px"},
    {"id": "p3", "font": "7.2pt", "lh": "1.15", "pad": "2px 4px",   "h1": "10.5pt", "h2": "9.2pt",  "h3": "8.0pt", "gap": "3px"},
    {"id": "p4", "font": "6.5pt", "lh": "1.08", "pad": "1.5px 3px", "h1": "9.5pt",  "h2": "8.5pt",  "h3": "7.2pt", "gap": "2px"},
]


def _build_pdf_css(font_face_css: str) -> str:
    """Genera il CSS istituzionale + le classi di auto-fit per ogni singola pagina."""
    preset_rules = []
    for p in PDF_DENSITY_PRESETS:
        pid = p["id"]
        preset_rules.append(f"""
        .{pid} {{ font-size: {p["font"]}; line-height: {p["lh"]}; }}
        .{pid} p {{ margin: 0 0 {p["gap"]} 0; }}
        .{pid} h1 {{ font-size: {p["h1"]}; margin: 0 0 {p["gap"]} 0; }}
        .{pid} h2 {{ font-size: {p["h2"]}; margin: {p["gap"]} 0; }}
        .{pid} h3 {{ font-size: {p["h3"]}; margin: {p["gap"]} 0 3px 0; }}
        .{pid} table {{ margin: {p["gap"]} 0; }}
        .{pid} th, .{pid} td {{ padding: {p["pad"]}; font-size: {p["font"]}; }}
        .{pid} blockquote {{ margin: {p["gap"]} 0; padding: {p["pad"]}; }}
        """)

    return f"""
    {font_face_css}
    @page {{
        size: a4 portrait;
        margin: 1.4cm 1.6cm 1.6cm 1.6cm;
        @frame footer_frame {{
            -pdf-frame-content: footer_content;
            left: 1.6cm; width: 17.8cm; bottom: 0.6cm; height: 0.7cm;
        }}
    }}
    body {{
        font-family: 'UniversalFont', Helvetica, Arial, sans-serif;
        color: #1f2937;
    }}
    /* Intestazione ufficiale dell'atto */
    h1 {{
        text-align: center;
        color: #1b365d;
        font-weight: bold;
        text-transform: uppercase;
        letter-spacing: 0.4px;
        border-bottom: 1.5pt solid #1b365d;
        padding-bottom: 4px;
    }}
    h2 {{
        text-align: center;
        color: #2c5282;
        font-weight: bold;
    }}
    /* Sottosezioni interne con barra laterale sobria */
    h3 {{
        text-align: left;
        color: #1b365d;
        background-color: #f1f5f9;
        border-left: 3pt solid #1b365d;
        padding: 3px 7px;
        font-weight: bold;
    }}
    hr {{
        border: 0;
        border-top: 0.75pt solid #cbd5e1;
        margin: 6px 0;
    }}
    /* Tabelle pulite e stampabili */
    table {{
        width: 100%;
        border-collapse: collapse;
    }}
    th, td {{
        border: 0.6pt solid #cbd5e1;
        text-align: left;
        vertical-align: top;
    }}
    th {{
        background-color: #edf2f7;
        color: #1b365d;
        font-weight: bold;
    }}
    /* Blocco dedicato a timbri, sigilli e firme */
    blockquote {{
        background-color: #f8fafc;
        border: 0.75pt dashed #94a3b8;
        color: #475569;
        font-style: italic;
    }}
    ul, ol {{
        margin: 2px 0 6px 0;
        padding-left: 16px;
    }}
    #footer_content {{
        text-align: right;
        font-size: 8pt;
        color: #64748b;
        border-top: 0.5pt solid #e2e8f0;
        padding-top: 3px;
    }}
    {"".join(preset_rules)}
    """


def _count_pdf_pages(html_str: str) -> int:
    """Renderizza in memoria e conta quante pagine PDF genera."""
    buf = io.BytesIO()
    pisa.CreatePDF(html_str, dest=buf)
    pdf_bytes = buf.getvalue()
    return max(1, len(re.findall(rb"/Type\s*/Page\b", pdf_bytes)))


def create_pdf_from_pages(pages_list: list[str]) -> io.BytesIO:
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
    full_css = _build_pdf_css(font_face_css)

    fitted_html_pages = []
    for raw_page in pages_list:
        clean_md = strip_review_markers(raw_page).strip()
        page_body = markdown.markdown(clean_md, extensions=["tables"])

        # Trova il preset più leggibile che fa stare questa pagina in 1 sola facciata A4
        chosen_pid = PDF_DENSITY_PRESETS[-1]["id"]
        for preset in PDF_DENSITY_PRESETS:
            pid = preset["id"]
            test_html = f"""<!DOCTYPE html>
            <html><head><meta charset="utf-8"><style>{full_css}</style></head>
            <body><div class="{pid}">{page_body}</div></body></html>"""
            if _count_pdf_pages(test_html) <= 1:
                chosen_pid = pid
                break

        fitted_html_pages.append(f'<div class="{chosen_pid}">{page_body}</div>')

    combined_body = "<pdf:nextpage />".join(fitted_html_pages)
    final_html = f"""<!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <style>{full_css}</style>
    </head>
    <body>
        <div id="footer_content">
            Pag. <pdf:pagenumber /> / <pdf:pagecount />
        </div>
        {combined_body}
    </body>
    </html>
    """

    pdf_io = io.BytesIO()
    pisa.CreatePDF(final_html, dest=pdf_io)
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
                f"Traduci fedelmente in italiano rispettando il numero esatto di pagine e l'impaginazione originale, "
                f"senza aggiungere testo extra, usando {PAGE_BREAK_MARKER} tra una pagina e l'altra "
                f"e applicando i marcatori [[A:...|ymin,xmin,ymax,xmax]] e [[R:...|ymin,xmin,ymax,xmax]]."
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
            pages_split = [p.strip() for p in full_text.split(PAGE_BREAK_MARKER)]
            st.session_state["pages_translation"] = pages_split
            st.session_state["original_pages"] = preview_images
            st.session_state["source_filename"] = uploaded_file.name.rsplit(".", 1)[0]
            st.session_state["current_page"] = 1
            st.success("✅ Traduzione completata!")
            time.sleep(0.5)
            st.rerun()


# 6. REVISIONE AFFIANCATA SINCRONIZZATA E DOWNLOAD
if "pages_translation" in st.session_state:
    st.divider()
    st.subheader("✏️ Revisione Affiancata e Validazione")
    st.caption(
        "🟧 **Arancione** = Nomi, date, codici, importi da verificare | "
        "🟥 **Rosso** = Testo incerto o sfocato. "
        "**Clicca su un riquadro colorato** per evidenziare la posizione esatta sul documento originale. "
        "*(I marcatori vengono rimossi automaticamente nei file Word/PDF scaricati.)*"
    )

    pages_translation = st.session_state["pages_translation"]
    orig_pages = st.session_state.get("original_pages", [])
    total_pages = max(len(pages_translation), len(orig_pages), 1)

    # Barra di navigazione sincronizzata
    if total_pages > 1:
        nav_prev, nav_sel, nav_next = st.columns([1, 2, 1])
        curr = st.session_state.get("current_page", 1)

        with nav_prev:
            if st.button("⬅️ Pagina precedente", disabled=(curr <= 1), use_container_width=True):
                st.session_state["current_page"] = curr - 1
                st.rerun()
        with nav_sel:
            selected_page = st.selectbox(
                "Pagina corrente",
                options=list(range(1, total_pages + 1)),
                index=curr - 1,
                format_func=lambda x: f"Pagina {x} di {total_pages}",
                label_visibility="collapsed",
            )
            if selected_page != curr:
                st.session_state["current_page"] = selected_page
                st.rerun()
        with nav_next:
            if st.button("Pagina successiva ➡️", disabled=(curr >= total_pages), use_container_width=True):
                st.session_state["current_page"] = curr + 1
                st.rerun()

    curr_idx = st.session_state.get("current_page", 1) - 1
    current_img = orig_pages[curr_idx] if curr_idx < len(orig_pages) else None
    current_md = pages_translation[curr_idx] if curr_idx < len(pages_translation) else ""

    tab_interactive, tab_edit = st.tabs(
        [f"👁️ Confronto Interattivo (Pag. {curr_idx + 1})", f"✏️ Modifica Testo (Pag. {curr_idx + 1})"]
    )

    with tab_interactive:
        render_interactive_split_view(
            img_bytes=current_img,
            page_md=current_md,
            page_idx=curr_idx + 1,
            total_pages=total_pages,
        )

    with tab_edit:
        col_orig_edit, col_text_edit = st.columns(2)
        with col_orig_edit:
            if current_img:
                st.image(current_img, caption=f"Pagina {curr_idx + 1} di {total_pages}", use_container_width=True)
            else:
                st.info("Anteprima visiva non disponibile per file DOCX.")
        with col_text_edit:
            edited_page = st.text_area(
                f"Modifica la traduzione della pagina {curr_idx + 1}:",
                value=current_md,
                height=580,
                key=f"edit_page_{curr_idx}",
            )
            if curr_idx < len(pages_translation):
                st.session_state["pages_translation"][curr_idx] = edited_page
            else:
                st.session_state["pages_translation"].append(edited_page)

    st.divider()
    base_name = st.session_state.get("source_filename", "documento")
    final_pages = st.session_state["pages_translation"]

    col_docx, col_pdf = st.columns(2)
    with col_docx:
        st.download_button(
            "📥 Scarica Word (.docx) Pulito",
            data=create_docx_from_pages(final_pages),
            file_name=f"TRADOTTO_{base_name}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with col_pdf:
        st.download_button(
            "📄 Scarica PDF Pulito",
            data=create_pdf_from_pages(final_pages),
            file_name=f"TRADOTTO_{base_name}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
