import streamlit as st
import pandas as pd
import json
import base64
import tempfile
import os
from datetime import datetime, date, timedelta
from fpdf import FPDF
from PIL import Image
import re
import xml.etree.ElementTree as ET
import zipfile
import io

def pulisci_testo(val):
    return "" if val is None else str(val).strip()

def valida_cap(val):
    s = pulisci_testo(val)
    if not s:
        return True, ""
    if not re.fullmatch(r"\d{5}", s):
        return False, "Il CAP deve contenere esattamente 5 cifre numeriche."
    return True, ""

def valida_piva(val, obbligatoria=False):
    s = re.sub(r"\s+", "", pulisci_testo(val))
    if not s:
        return (False, "La Partita IVA è obbligatoria.") if obbligatoria else (True, "")
    if not re.fullmatch(r"\d{11}", s):
        return False, "La Partita IVA deve contenere esattamente 11 cifre numeriche."
    return True, ""

def valida_cf_o_piva(val, obbligatorio=False):
    s = re.sub(r"\s+", "", pulisci_testo(val)).upper()
    if not s:
        return (False, "Il Codice Fiscale / P.IVA è obbligatorio.") if obbligatorio else (True, "")
    if re.fullmatch(r"[A-Z0-9]{16}", s):
        return True, ""
    if re.fullmatch(r"\d{11}", s):
        return True, ""
    return False, "Inserisci un Codice Fiscale di 16 caratteri alfanumerici oppure una Partita IVA di 11 cifre."

def valida_iban(val, obbligatorio=False):
    s = re.sub(r"[\s\-]+", "", pulisci_testo(val)).upper()
    if not s:
        return (False, "L'IBAN è obbligatorio.") if obbligatorio else (True, "")
    if not re.fullmatch(r"[A-Z]{2}\d{2}[A-Z0-9]{10,30}", s):
        return False, "Formato IBAN non valido (es. IT + 2 cifre di controllo + coordinate)."
    if s.startswith("IT") and len(s) != 27:
        return False, "Un IBAN italiano (IT) deve avere esattamente 27 caratteri."
    riordinato = s[4:] + s[:4]
    numerico = "".join(str(ord(ch) - 55) if ch.isalpha() else ch for ch in riordinato)
    if int(numerico) % 97 != 1:
        return False, "IBAN non valido: cifra di controllo (MOD-97) errata."
    return True, ""

def nome_file_storico_json(ditta_data):
    raw_tit = ditta_data.get("titolare", "")
    if isinstance(raw_tit, (list, tuple)):
        raw_tit = " ".join(str(x) for x in raw_tit if x)
    tit_pulito = pulisci_testo(raw_tit)
    tit_slug = re.sub(r"[^A-Za-z0-9]+", "_", tit_pulito).strip("_")
    parte_tit = f"_{tit_slug}" if tit_slug else ""
    return f"contabilita{parte_tit}_{datetime.now().strftime('%y%m%d_%H%M')}.json"

def valida_sdi(val):
    s = pulisci_testo(val).upper()
    if not s:
        return True, ""
    if not re.fullmatch(r"[A-Z0-9]{7}", s):
        return False, "Il codice SDI deve essere di 7 caratteri alfanumerici (es. 0000000 o JHBM40P)."
    return True, ""

def pick_excel_col(df_cols, row, nomi, default=None):
    for n in nomi:
        if n in df_cols and pd.notna(row.get(n)):
            return row.get(n)
    return default

def render_titolo_intestazione(testo_titolo="Gestione contabile semplice", centrato=False):
    parole = [p.strip() for p in testo_titolo.strip().split() if p.strip()]
    span_parole = "".join(
        f"<span class='parola-titolo'>{p.capitalize()}</span>" for p in parole
    )
    align_style = "text-align:center;" if centrato else ""
    st.markdown(
        f"<div class='titolo-app-mobile' style='{align_style}'>{span_parole}</div>",
        unsafe_allow_html=True
    )

def render_header_brand(ditta_data, logo_width=78, centrato=True):
    logo_b64 = leggi_file_b64(LOGO_APP_CANDIDATES)
    logo_html = (
        f"<img src='data:image/png;base64,{logo_b64}' "
        f"style='width:{logo_width}px; height:auto; border-radius:10px; flex-shrink:0;' />"
        if logo_b64 else ""
    )
    parole = [p.strip() for p in "Gestione Contabile Semplice".split() if p.strip()]
    span_parole = "".join(
        f"<span class='parola-titolo'>{p.capitalize()}</span>" for p in parole
    )
    justify = "center" if centrato else "flex-start"
    sottotitolo = (
        f"{ditta_data.get('denominazione', '')} — {ditta_data.get('titolare', '')} | "
        "Ditta individuale"
    )
    st.markdown(
        f"""
        <div class="brand-header-row" style="display:flex; align-items:center; justify-content:{justify}; gap:12px;">
            {logo_html}
            <div>
                <div class="titolo-app-mobile">{span_parole}</div>
                <div style="font-size:0.85rem; opacity:0.75; margin-top:2px;">{sottotitolo}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

# --- CONFIGURAZIONE PAGINA (SIDEBAR CHIUSA) ---
st.set_page_config(
    page_title="Best Gest - Gestionale Ditta Individuale",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- CSS: NASCONDE SIDEBAR + STILE PULSANTI TUTTI IDENTICI + MOBILE ---
st.markdown("""
    <style>
    [data-testid="stSidebar"] {display: none !important;}
    [data-testid="stSidebarCollapsedControl"] {display: none !important;}
    [data-testid="collapsedControl"] {display: none !important;}

    .main {background-color: #f8f9fa;}
    .stButton>button {
        border-radius: 8px;
        font-weight: 600;
    }

    .titolo-app-mobile {
        font-size: 2.3rem;
        font-weight: 800;
        line-height: 1.15;
        margin: 0;
    }

    /* Contenitore dei pulsanti della Home: larghezza e altezza bloccate */
    [class*="st-key-tile_"] {
        width: 100% !important;
        height: 175px !important;
    }

    [class*="st-key-tile_"] button {
        height: 175px !important;
        min-height: 175px !important;
        max-height: 175px !important;
        width: 100% !important;
        box-sizing: border-box !important;
        overflow: hidden !important;
        border-radius: 16px !important;
        border: none !important;
        color: #ffffff !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
        text-align: center !important;
        padding: 14px 12px !important;
        box-shadow: 0 6px 14px rgba(15, 23, 42, 0.14) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }

    [class*="st-key-tile_"] button:hover {
        transform: translateY(-3px) !important;
        box-shadow: 0 10px 20px rgba(15, 23, 42, 0.22) !important;
    }

    [class*="st-key-tile_"] button [data-testid="stMarkdownContainer"],
    [class*="st-key-tile_"] button [data-testid="stMarkdownContainer"] p {
        margin: 0 !important;
        font-size: 1.45rem !important;
        font-weight: 800 !important;
        line-height: 1.3 !important;
        word-break: normal !important;
        overflow-wrap: normal !important;
    }

    /* Colori distinti per ciascuno degli 8 pulsanti */
    .st-key-tile_1 button { background: linear-gradient(135deg, #1e3a8a, #2563eb) !important; }
    .st-key-tile_2 button { background: linear-gradient(135deg, #0f766e, #14b8a6) !important; }
    .st-key-tile_3 button { background: linear-gradient(135deg, #b45309, #f59e0b) !important; }
    .st-key-tile_4 button { background: linear-gradient(135deg, #5b21b6, #8b5cf6) !important; }
    .st-key-tile_5 button { background: linear-gradient(135deg, #15803d, #22c55e) !important; }
    .st-key-tile_6 button { background: linear-gradient(135deg, #be123c, #f43f5e) !important; }
    .st-key-tile_7 button { background: linear-gradient(135deg, #0369a1, #0ea5e9) !important; }
    .st-key-tile_8 button { background: linear-gradient(135deg, #334155, #64748b) !important; }

    .storico-box {
        background-color: #ffffff;
        padding: 10px;
        border-radius: 14px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 3px 10px rgba(15, 23, 42, 0.05);
        margin-top: 12px;
    }

@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@600;700;800&display=swap');

.titolo-app-mobile {
    font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    font-size: 2.25rem;
    font-weight: 800;
    letter-spacing: -0.02em;
    word-spacing: 0.28em;
    line-height: 1.15;
    margin: 0;
}

.titolo-app-mobile .parola-titolo {
    display: inline-block;
    margin-right: 0.35em;
}

.titolo-app-mobile .parola-titolo:last-child {
    margin-right: 0;
}

@media (max-width: 768px) {
    .titolo-app-mobile {
        display: flex !important;
        flex-direction: column !important;
        align-items: flex-start !important;
        gap: 4px !important;
        word-spacing: normal !important;
        font-size: 2.15rem !important;
        line-height: 1.08 !important;
        font-weight: 800 !important;
        letter-spacing: -0.015em !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
    }

    .titolo-app-mobile .parola-titolo {
        display: block !important;
        margin-right: 0 !important;
        text-transform: capitalize !important;
    }
}
    </style>
""", unsafe_allow_html=True)

# --- HELPER LOGHI SEPARATI: LOGO PROGRAMMA (logo_app.png) VS LOGO DOCUMENTI (logo_azienda.png) ---
LOGO_APP_CANDIDATES = ["logo_app.png", "logo_app.jpg", "logo_app.jpeg"]
LOGO_AZIENDA_CANDIDATES = ["logo_azienda.png", "logo_azienda.jpg", "logo_azienda.jpeg"]

def leggi_file_b64(candidati):
    for nome_file in candidati:
        if os.path.exists(nome_file):
            try:
                with open(nome_file, "rb") as f:
                    return base64.b64encode(f.read()).decode("utf-8")
            except Exception:
                pass
    return ""

def mostra_logo_programma(width=110):
    logo_app_b64 = leggi_file_b64(LOGO_APP_CANDIDATES)
    if logo_app_b64:
        try:
            st.image(base64.b64decode(logo_app_b64), width=width)
            return
        except Exception:
            pass
    for nome_file in LOGO_APP_CANDIDATES:
        if os.path.exists(nome_file):
            st.image(Image.open(nome_file), width=width)
            return

def carica_logo_azienda_locale_b64():
    return leggi_file_b64(LOGO_AZIENDA_CANDIDATES)

def ottieni_logo_azienda_b64(ditta_data):
    logo_salvato = ditta_data.get("logo_b64", "")
    if logo_salvato:
        return logo_salvato
    return carica_logo_azienda_locale_b64()

def mostra_logo_azienda_widget(ditta_data, width=120):
    logo_b64 = ottieni_logo_azienda_b64(ditta_data)
    if logo_b64:
        try:
            st.image(base64.b64decode(logo_b64), width=width)
            return
        except Exception:
            pass
    for nome_file in LOGO_AZIENDA_CANDIDATES:
        if os.path.exists(nome_file):
            st.image(Image.open(nome_file), width=width)
            return

# --- NORMALIZZAZIONE DATABASE STORICO ---
DEFAULT_DITTA = {
    "denominazione": "BLINDA 2000",
    "titolare": "Persi Luigi",
    "indirizzo": "Via di Torre Spaccata 149 A",
    "cap_citta": "00169 - Roma",
    "piva": "10416520582",
    "cf": "PRSLGU72C11H501T",
    "regime": "Regime Ordinario / Semplificato (con IVA)",
    "iban": "IT83Q0760103200001053005003",
    "pec": "",
    "telefono": "tel 06/263011 cell 3924532719 - 388/9339564",
    "logo_b64": ""
}

def normalizza_db(raw_db):
    base = {
        "ditta": dict(DEFAULT_DITTA),
        "clienti": [],
        "fornitori": [],
        "magazzino": [],
        "fatture_attive": [],
        "fatture_passive": [],
        "preventivi": []
    }
    if isinstance(raw_db, dict):
        ditta_in = raw_db.get("ditta")
        if isinstance(ditta_in, dict):
            base["ditta"].update(ditta_in)
        for key in ["clienti", "fornitori", "magazzino", "fatture_attive", "fatture_passive", "preventivi"]:
            val = raw_db.get(key)
            if isinstance(val, list):
                base[key] = val
    if not base["ditta"].get("logo_b64"):
        base["ditta"]["logo_b64"] = carica_logo_azienda_locale_b64()
    return base

def parse_xml_fattura_attiva_bytes(xml_bytes, nome_file=""):
    root = ET.fromstring(xml_bytes)

    def find_first_text(parent, local_names):
        for elem in parent.iter():
            tag_local = elem.tag.split("}")[-1]
            if tag_local in local_names and elem.text and pulisci_testo(elem.text):
                return pulisci_testo(elem.text)
        return ""

    def find_block(parent, local_name):
        for elem in parent.iter():
            if elem.tag.split("}")[-1] == local_name:
                return elem
        return None

    dati_generali = find_block(root, "DatiGeneraliDocumento") or root
    numero = find_first_text(dati_generali, ["Numero"]) or nome_file
    data_raw = find_first_text(dati_generali, ["Data"])
    try:
        data_fmt = datetime.strptime(data_raw, "%Y-%m-%d").strftime("%d/%m/%Y")
        anno_doc = data_raw[:4]
    except Exception:
        data_fmt = data_raw or date.today().strftime("%d/%m/%Y")
        anno_doc = data_fmt[-4:] if len(data_fmt) >= 4 else str(datetime.now().year)

    cessionario = find_block(root, "CessionarioCommittente") or root
    anagrafica_cli = find_block(cessionario, "Anagrafica") or cessionario
    cliente_nome = find_first_text(anagrafica_cli, ["Denominazione"])
    if not cliente_nome:
        cognome = find_first_text(anagrafica_cli, ["Cognome"])
        nome = find_first_text(anagrafica_cli, ["Nome"])
        cliente_nome = f"{cognome} {nome}".strip() or "Cliente XML"

    piva = find_first_text(anagrafica_cli, ["IdCodice"]) or find_first_text(cessionario, ["CodiceFiscale"])
    sede_cli = find_block(cessionario, "Sede") or cessionario
    indirizzo = find_first_text(sede_cli, ["Indirizzo"])
    cap = find_first_text(sede_cli, ["CAP"])
    citta = find_first_text(sede_cli, ["Comune"])

    righe = []
    imp_4 = 0.0
    iva_4 = 0.0
    imp_std = 0.0
    iva_std = 0.0
    aliq_std = 10

    for elem in root.iter():
        if elem.tag.split("}")[-1] == "DettaglioLinee":
            desc = find_first_text(elem, ["Descrizione"]) or "Prestazione / Fornitura da XML"
            qta_txt = find_first_text(elem, ["Quantita"])
            prz_txt = find_first_text(elem, ["PrezzoUnitario"])
            tot_riga_txt = find_first_text(elem, ["PrezzoTotale"])
            iva_txt = find_first_text(elem, ["AliquotaIVA"])

            try:
                qta_val = float(qta_txt.replace(",", ".")) if qta_txt else 1.0
            except Exception:
                qta_val = 1.0
            try:
                prz_val = float(prz_txt.replace(",", ".")) if prz_txt else 0.0
            except Exception:
                prz_val = 0.0
            try:
                tot_riga = float(tot_riga_txt.replace(",", ".")) if tot_riga_txt else round(qta_val * prz_val, 2)
            except Exception:
                tot_riga = 0.0
            try:
                aliq_val = int(round(float(iva_txt.replace(",", ".")))) if iva_txt else 10
            except Exception:
                aliq_val = 10

            righe.append({
                "codice_mag": None,
                "descrizione": desc,
                "qta": qta_val,
                "prezzo": prz_val if prz_val > 0 else tot_riga,
                "iva": aliq_val
            })

            if aliq_val == 4:
                imp_4 += tot_riga
                iva_4 += round(tot_riga * 0.04, 2)
            elif aliq_val > 0:
                aliq_std = aliq_val
                imp_std += tot_riga
                iva_std += round(tot_riga * (aliq_val / 100.0), 2)
            else:
                imp_std += tot_riga

    tot_doc_txt = find_first_text(dati_generali, ["ImportoTotaleDocumento"])
    try:
        totale_doc = float(tot_doc_txt.replace(",", ".")) if tot_doc_txt else round(imp_4 + imp_std + iva_4 + iva_std, 2)
    except Exception:
        totale_doc = round(imp_4 + imp_std + iva_4 + iva_std, 2)

    return {
        "numero": numero,
        "data": data_fmt,
        "anno_rif": anno_doc,
        "scadenza": data_fmt,
        "rif_offerta": "",
        "cliente_nome": cliente_nome,
        "cliente_indirizzo": indirizzo,
        "cliente_cap": cap,
        "cliente_citta": citta,
        "cliente_piva": piva.upper(),
        "cliente_sdi": "0000000",
        "pagamento": "rimessa diretta",
        "intestazione_corpo": "Vi rimettiamo regolare fattura per :",
        "righe": righe,
        "imp_4": round(imp_4, 2),
        "iva_4": round(iva_4, 2),
        "imp_std": round(imp_std, 2),
        "aliq_std": aliq_std,
        "iva_std": round(iva_std, 2),
        "rit_perc": 0.0,
        "rit_imp": 0.0,
        "totale": round(totale_doc, 2),
        "stato": "Incassata",
        "note": f"Import XML ({nome_file})"
    }

# --- INIZIALIZZAZIONE STATO ---
def init_db():
    if "pagina_attiva" not in st.session_state:
        st.session_state.pagina_attiva = "home"
    if "storico_caricato" not in st.session_state:
        st.session_state.storico_caricato = False
    if "db" not in st.session_state:
        st.session_state.db = normalizza_db({})
    else:
        st.session_state.db = normalizza_db(st.session_state.db)

init_db()
db = st.session_state.db

if "conferma_elimina" not in st.session_state:
    st.session_state.conferma_elimina = None

def vai_a(sezione):
    st.session_state.pagina_attiva = sezione
    st.rerun()

def fmt_eur(val):
    if val is None or val == 0:
        return "-"
    return f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_eur_offerta(val):
    v = float(val or 0.0)
    return f"€. {v:.2f}"

FONT_REG_CANDIDATES = ["DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]
FONT_BOLD_CANDIDATES = ["DejaVuSans-Bold.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"]

def trova_font(candidati):
    for p in candidati:
        if p and os.path.exists(p):
            return p
    return None

def prepara_font_pdf(pdf):
    reg_path = trova_font(FONT_REG_CANDIDATES)
    bold_path = trova_font(FONT_BOLD_CANDIDATES)
    if reg_path:
        pdf.add_font("AppFont", "", reg_path)
        pdf.add_font("AppFont", "B", bold_path if bold_path else reg_path)
        pdf.add_font("AppFont", "I", reg_path)
        pdf.add_font("AppFont", "BI", bold_path if bold_path else reg_path)
        return "AppFont", True
    return None, False

def pdf_txt(val, usa_unicode=False):
    if val is None:
        return ""
    s = str(val)
    if usa_unicode:
        return s
    return s.replace("€", "EUR").encode("latin-1", errors="replace").decode("latin-1")

def _inserisci_immagine_b64_pdf(pdf, img_b64, x, y, w, h):
    if not img_b64:
        return False
    try:
        raw_b64 = img_b64.split(",", 1)[1] if "," in img_b64 else img_b64
        img_bytes = base64.b64decode(raw_b64)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp_img:
            tmp_img.write(img_bytes)
            tmp_path = tmp_img.name
        pdf.image(tmp_path, x=x, y=y, w=w, h=h, keep_aspect_ratio=True)
        os.remove(tmp_path)
        return True
    except Exception:
        return False

def aggiungi_o_aggiorna_listino(nuovo_art):
    cod_new = str(nuovo_art.get("codice", "")).strip().lower()
    desc_new = str(nuovo_art.get("descrizione", "")).strip().lower()
    prz_new = float(nuovo_art.get("prezzo_unitario", nuovo_art.get("prezzo_vendita", 0.0)) or 0.0)

    for art in db["magazzino"]:
        cod_es = str(art.get("codice", "")).strip().lower()
        desc_es = str(art.get("descrizione", "")).strip().lower()
        stesso_codice = bool(cod_new and cod_es and cod_new == cod_es)
        stessa_desc = bool(desc_new and desc_es and desc_new == desc_es)

        if stesso_codice or stessa_desc:
            art["prezzo_vendita"] = prz_new
            art["prezzo_unitario"] = prz_new
            if nuovo_art.get("descrizione"):
                art["descrizione"] = str(nuovo_art.get("descrizione", "")).strip()
            if nuovo_art.get("iva") is not None:
                art["iva"] = int(nuovo_art["iva"])
            return "aggiornato"

    voce = {
        "codice": str(nuovo_art.get("codice", "")).strip() or f"LST-{len(db['magazzino'])+1:03d}",
        "descrizione": str(nuovo_art.get("descrizione", "")).strip(),
        "prezzo_vendita": prz_new,
        "prezzo_unitario": prz_new,
        "iva": int(nuovo_art.get("iva", 10) or 10)
    }
    db["magazzino"].append(voce)
    return "inserito"

def pulsante_elimina_sicuro(stato_key, etichetta_avviso, on_conferma, key_prefix):
    if "conferma_elimina" not in st.session_state:
        st.session_state.conferma_elimina = None

    if st.session_state.conferma_elimina == stato_key:
        st.warning(f"⚠️ {etichetta_avviso}")
        c_ok, c_no = st.columns(2)
        if c_ok.button("Conferma", key=f"{key_prefix}_ok", type="primary"):
            st.session_state.conferma_elimina = None
            on_conferma()
            st.rerun()
        if c_no.button("Annulla", key=f"{key_prefix}_no"):
            st.session_state.conferma_elimina = None
            st.rerun()
    else:
        if st.button("🗑️ Elimina", key=f"{key_prefix}_ask"):
            st.session_state.conferma_elimina = stato_key
            st.rerun()

# --- PDF PREVENTIVO / OFFERTA (IMPOSTAZIONE TIPO LETTERA / OFFERTA ALLEGATA) ---
def genera_pdf_preventivo_offerta(doc_data, ditta_data):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    font_fam, usa_uni = prepara_font_pdf(pdf)
    f_serif = font_fam if font_fam else "Times"
    f_sans = font_fam if font_fam else "Helvetica"
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=18)

    x0 = 18
    w_tot = 174
    nero = (20, 20, 20)
    grigio_scuro = (60, 60, 60)
    grigio_linea = (180, 180, 180)

    # 1. Testata: Logo a sinistra | Specializzazioni al centro | Spett. a destra
    y_top = 14
    logo_b64 = ottieni_logo_azienda_b64(ditta_data)
    if logo_b64:
        _inserisci_immagine_b64_pdf(pdf, logo_b64, x=x0, y=y_top, w=36, h=28)

    spec_default = (
        "Lavorazioni metalli\n"
        "Serramenti e avvolgibili in pvc e alluminio\n"
        "Zanzariere di ogni tipo\n"
        "Grate di protezione\n"
        "Specializzati in sostituzione di tutti i tipi di serrature"
    )
    spec_txt = pulisci_testo(doc_data.get("specializzazioni_testo", "")) or spec_default
    pdf.set_font(f_serif, "", 8.5)
    pdf.set_text_color(*grigio_scuro)
    pdf.set_xy(x0 + 40, y_top + 1)
    pdf.multi_cell(74, 4.2, pdf_txt(spec_txt, usa_uni), align="C")

    x_spett = x0 + 116
    w_spett = 58
    pdf.set_text_color(*nero)
    pdf.set_xy(x_spett, y_top + 28)
    pdf.set_font(f_sans, "B", 9.5)
    pdf.cell(w_spett, 4.8, pdf_txt("Spett.", usa_uni), new_x="LMARGIN", new_y="NEXT")

    pdf.set_x(x_spett)
    pdf.set_font(f_sans, "", 9.5)
    pdf.multi_cell(w_spett, 4.6, pdf_txt(doc_data.get("cliente_nome", ""), usa_uni))

    ind_cli = pulisci_testo(doc_data.get("cliente_indirizzo", ""))
    if ind_cli:
        pdf.set_x(x_spett)
        pdf.multi_cell(w_spett, 4.6, pdf_txt(ind_cli, usa_uni))

    citta_cap_cli = " ".join([p for p in [pulisci_testo(doc_data.get("cliente_cap", "")), pulisci_testo(doc_data.get("cliente_citta", ""))] if p])
    if citta_cap_cli:
        pdf.set_x(x_spett)
        pdf.multi_cell(w_spett, 4.6, pdf_txt(citta_cap_cli, usa_uni))

    tel_cli = pulisci_testo(doc_data.get("cliente_telefono", ""))
    if tel_cli:
        pdf.set_x(x_spett)
        pdf.multi_cell(w_spett, 4.6, pdf_txt(tel_cli, usa_uni))

    # 2. Luogo, data e Oggetto: Offerta n. ...
    y_curr = max(pdf.get_y() + 6, 62)
    citta_doc = pulisci_testo(doc_data.get("luogo_data_citta", "")) or re.sub(r"^\d{5}\s*[-–]?\s*", "", pulisci_testo(ditta_data.get("cap_citta", ""))).strip() or "Roma"
    data_doc = pulisci_testo(doc_data.get("data", "")) or date.today().strftime("%d/%m/%Y")
    num_doc = pulisci_testo(doc_data.get("numero", ""))

    pdf.set_xy(x0, y_curr)
    pdf.set_font(f_sans, "", 9.5)
    pdf.set_text_color(*nero)
    pdf.cell(w_tot, 5, pdf_txt(f"{citta_doc},{data_doc}", usa_uni), new_x="LMARGIN", new_y="NEXT")

    ogg_txt = pulisci_testo(doc_data.get("oggetto_offerta", "")) or f"Oggetto: Offerta n. {num_doc}"
    pdf.set_x(x0)
    pdf.set_font(f_sans, "B", 9.5)
    pdf.cell(w_tot, 5.5, pdf_txt(ogg_txt, usa_uni), new_x="LMARGIN", new_y="NEXT")

    # 3. Frase introduttiva
    y_curr = pdf.get_y() + 4
    frase_intro = pulisci_testo(doc_data.get("intestazione_corpo", "")) or (
        "A seguito della Vostra gradita richiesta, si invia la nostra migliore offerta per la fornitura e posa in opera di:"
    )
    pdf.set_xy(x0, y_curr)
    pdf.set_font(f_serif, "", 9.8)
    pdf.multi_cell(w_tot, 5, pdf_txt(frase_intro, usa_uni))

    # 4. Voci di offerta con foto opzionale a sinistra, descrizione al centro e importo a destra
    righe = doc_data.get("righe") or []
    for r in righe:
        y_row = pdf.get_y() + 6
        img_r_b64 = pulisci_testo(r.get("immagine_b64", ""))
        has_img = bool(img_r_b64)
        x_desc = x0 + 34 if has_img else x0
        w_desc_r = w_tot - 34 if has_img else w_tot

        if has_img:
            _inserisci_immagine_b64_pdf(pdf, img_r_b64, x=x0 + 2, y=y_row, w=28, h=20)

        desc_r = pulisci_testo(r.get("descrizione", ""))
        qta_r = float(r.get("qta", 0.0) or 0.0)
        if qta_r > 0 and not desc_r.lower().startswith(("n.", "nr.", "n°")):
            q_str = f"n. {int(qta_r)} " if float(qta_r).is_integer() else f"n. {qta_r:.2f} "
            desc_r = q_str + desc_r

        pdf.set_xy(x_desc, y_row)
        pdf.set_font(f_serif, "", 9.6)
        pdf.multi_cell(w_desc_r, 4.7, pdf_txt(desc_r, usa_uni))

        y_after_desc = pdf.get_y()
        if has_img:
            y_after_desc = max(y_after_desc, y_row + 21)

        molt_r = qta_r if qta_r > 0 else 1.0
        prz_r = float(r.get("prezzo", 0.0) or 0.0)
        imp_riga = round(molt_r * prz_r, 2)
        if imp_riga > 0:
            pdf.set_xy(x0 + w_tot - 45, y_after_desc + 2)
            pdf.set_font(f_serif, "B", 10)
            pdf.cell(45, 5.5, pdf_txt(fmt_eur_offerta(imp_riga), usa_uni), align="R")
            pdf.set_y(y_after_desc + 8)
        else:
            pdf.set_y(y_after_desc + 2)

    # 5. Nota bene e condizioni commerciali
    y_cond = pdf.get_y() + 4
    nota_bene = pulisci_testo(doc_data.get("nota_bene", "")) or (
        "NOTA BENE: tutti i materiali utilizzati per le lavorazioni sono prodotti di alta qualità per rendere l'opera finita a regola d'arte."
    )
    pdf.set_xy(x0, y_cond)
    pdf.set_font(f_serif, "BIU", 9.3)
    pdf.multi_cell(w_tot, 4.8, pdf_txt(nota_bene, usa_uni))

    iva_cond = pulisci_testo(doc_data.get("condizione_iva", "")) or "I prezzi sono da intendersi con IVA esclusa. Trasporto e montaggio inclusi."
    validita_gg = int(doc_data.get("validita_giorni", 10) or 10)
    anticipo_perc = int(doc_data.get("anticipo_perc", 40) or 40)
    note_agg = pulisci_testo(doc_data.get("note", ""))

    righe_cond = [
        iva_cond,
        f"La presente offerta ha validità di {validita_gg}gg a partire dalla data sottoscritta.",
        f"Con il {anticipo_perc}% di anticipo all'accettazione della presente offerta"
    ]
    if note_agg:
        righe_cond.append(note_agg)

    pdf.set_font(f_serif, "", 9.3)
    for rc in righe_cond:
        pdf.set_x(x0)
        pdf.multi_cell(w_tot, 4.6, pdf_txt(rc, usa_uni))

    # 6. Saluti e firma per accettazione
    y_chiusura = pdf.get_y() + 4
    saluti_txt = pulisci_testo(doc_data.get("saluti_testo", "")) or (
        "In attesa di un Vostro riscontro alla presente, l'occasione è gradita per porgere distinti saluti"
    )
    pdf.set_xy(x0, y_chiusura)
    pdf.set_font(f_serif, "B", 9.5)
    pdf.multi_cell(w_tot, 4.8, pdf_txt(saluti_txt, usa_uni))

    y_firma = pdf.get_y() + 4
    pdf.set_xy(x0, y_firma)
    pdf.set_font(f_serif, "", 9.5)
    pdf.cell(85, 5, pdf_txt("Per accettazione", usa_uni))

    firma_dx = pulisci_testo(ditta_data.get("denominazione", "")) or "BLINDA 2000"
    pdf.set_xy(x0 + 85, y_firma)
    pdf.set_font(f_serif, "B", 9.5)
    pdf.cell(w_tot - 85, 5, pdf_txt(firma_dx, usa_uni), align="R")

    # 7. Piè di pagina discreto
    y_foot = 276
    pdf.set_draw_color(*grigio_linea)
    pdf.set_line_width(0.25)
    pdf.line(x0, y_foot, x0 + w_tot, y_foot)
    foot_txt = " | ".join([
        p for p in [
            pulisci_testo(ditta_data.get("denominazione", "")),
            pulisci_testo(ditta_data.get("indirizzo", "")),
            pulisci_testo(ditta_data.get("cap_citta", "")),
            pulisci_testo(ditta_data.get("telefono", ""))
        ] if p
    ])
    pdf.set_xy(x0, y_foot + 1.5)
    pdf.set_font(f_sans, "", 7.5)
    pdf.set_text_color(*grigio_scuro)
    pdf.cell(w_tot, 4, pdf_txt(foot_txt, usa_uni), align="C")

    return bytes(pdf.output())

# --- FUNZIONE GENERAZIONE PDF SU SCHEMA ALLEGATO (USA LOGO AZIENDA) ---
def genera_pdf_documento(tipo_doc, doc_data, ditta_data):
    if tipo_doc != "Fattura":
        return genera_pdf_preventivo_offerta(doc_data, ditta_data)

    pdf = FPDF(orientation="P", unit="mm", format="A4")
    font_fam, usa_uni = prepara_font_pdf(pdf)
    f_serif = font_fam if font_fam else "Times"
    f_sans = font_fam if font_fam else "Helvetica"
    pdf.add_page()
    pdf.set_auto_page_break(auto=False)

    x0 = 15
    y0 = 15
    w_tot = 180

    blu_logo = (25, 65, 120)
    grigio_banda = (135, 138, 142)
    nero = (20, 20, 20)

    # 1. Riquadro superiore: Logo Azienda SX | Spettabile DX
    h_top = 46
    w_sx_top = 68
    w_dx_top = w_tot - w_sx_top

    pdf.set_draw_color(0, 0, 0)
    pdf.set_line_width(0.35)
    pdf.rect(x0, y0, w_sx_top, h_top)
    pdf.rect(x0 + w_sx_top, y0, w_dx_top, h_top)

    logo_b64 = ottieni_logo_azienda_b64(ditta_data)
    if logo_b64:
        try:
            img_bytes = base64.b64decode(logo_b64)
            with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp_img:
                tmp_img.write(img_bytes)
                tmp_path = tmp_img.name
            pdf.image(tmp_path, x=x0 + 6, y=y0 + 3, w=w_sx_top - 12, h=h_top - 6, keep_aspect_ratio=True)
            os.remove(tmp_path)
        except Exception:
            pass
    else:
        pdf.set_xy(x0 + 2, y0 + 14)
        pdf.set_font("Helvetica", "B", 13)
        pdf.set_text_color(*blu_logo)
        pdf.cell(w_sx_top - 4, 7, ditta_data.get("denominazione", "").upper(), align="C", new_x="LMARGIN", new_y="NEXT")
        pdf.set_x(x0 + 2)
        pdf.set_fill_color(45, 95, 155)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Times", "BI", 12)
        pdf.cell(w_sx_top - 4, 8, f"di {ditta_data.get('titolare', '')}", align="C", fill=True)

    x_spett = x0 + w_sx_top + 2
    x_val = x0 + w_sx_top + 48
    pdf.set_text_color(*nero)

    pdf.set_xy(x_spett, y0 + 11)
    pdf.set_font(f_serif, "", 10)
    pdf.cell(44, 5, pdf_txt("Spettabile", usa_uni))
    pdf.set_xy(x_val, y0 + 11)
    pdf.set_font(f_sans, "B", 9.5)
    pdf.cell(62, 5, pdf_txt(doc_data.get("cliente_nome", ""), usa_uni))

    pdf.set_xy(x_spett, y0 + 21)
    pdf.set_font(f_serif, "", 10)
    pdf.cell(44, 5, pdf_txt("via", usa_uni))
    pdf.set_xy(x_val, y0 + 21)
    pdf.set_font(f_serif, "", 10)
    pdf.cell(62, 5, pdf_txt(doc_data.get("cliente_indirizzo", ""), usa_uni))

    pdf.set_xy(x_spett, y0 + 26)
    pdf.cell(44, 5, pdf_txt("cap:", usa_uni))
    pdf.set_xy(x_val, y0 + 26)
    pdf.cell(62, 5, pdf_txt(doc_data.get("cliente_cap", ""), usa_uni))

    pdf.set_xy(x_val, y0 + 31)
    pdf.cell(62, 5, pdf_txt(doc_data.get("cliente_citta", ""), usa_uni))

    pdf.set_xy(x_spett, y0 + 36)
    pdf.cell(44, 5, pdf_txt("cod fiscale", usa_uni))
    pdf.set_xy(x_val, y0 + 36)
    pdf.cell(62, 5, pdf_txt(doc_data.get("cliente_piva", ""), usa_uni))

    pdf.set_xy(x_spett, y0 + 41)
    pdf.cell(44, 5, pdf_txt("sdi", usa_uni))
    pdf.set_xy(x_val, y0 + 41)
    pdf.cell(62, 5, pdf_txt(doc_data.get("cliente_sdi", ""), usa_uni))

    # 2. Riga metadati
    y1 = y0 + h_top
    h_meta = 12
    w_c1 = 55
    w_c2 = 55
    w_c3 = w_tot - w_c1 - w_c2

    pdf.rect(x0, y1, w_c1, h_meta)
    pdf.rect(x0 + w_c1, y1, w_c2, h_meta)
    pdf.rect(x0 + w_c1 + w_c2, y1, w_c3, h_meta)

    pdf.set_font(f_serif, "B", 10)
    pdf.set_xy(x0 + 1.5, y1 + 1)
    pdf.cell(w_c1 - 3, 4.5, pdf_txt("data fattura", usa_uni))
    pdf.set_xy(x0 + w_c1, y1 + 1)
    pdf.cell(w_c2, 4.5, pdf_txt("FATTURA", usa_uni), align="C")
    pdf.set_xy(x0 + w_c1 + w_c2 + 1.5, y1 + 1)
    pdf.cell(w_c3 - 3, 4.5, pdf_txt("RIFERIMENTO OFFERTA", usa_uni))

    pdf.set_font(f_serif, "", 10.5)
    pdf.set_xy(x0, y1 + 6.5)
    pdf.cell(w_c1, 5, pdf_txt(doc_data.get("data", ""), usa_uni), align="C")
    pdf.set_xy(x0 + w_c1, y1 + 6.5)
    pdf.cell(w_c2, 5, pdf_txt(doc_data.get("numero", ""), usa_uni), align="C")
    pdf.set_xy(x0 + w_c1 + w_c2 + 1.5, y1 + 6.5)
    pdf.cell(w_c3 - 3, 5, pdf_txt(doc_data.get("rif_offerta", ""), usa_uni), align="L")

    # 3. Riga regolamento e IBAN
    y2 = y1 + h_meta
    h_pag = 15
    w_pag_sx = 92
    w_pag_dx = w_tot - w_pag_sx

    pdf.rect(x0, y2, w_pag_sx, h_pag)
    pdf.rect(x0 + w_pag_sx, y2, w_pag_dx, h_pag)

    pdf.set_font(f_serif, "B", 10)
    pdf.set_xy(x0 + 1.5, y2 + 1)
    pdf.cell(w_pag_sx - 3, 4.5, pdf_txt("Regolamento", usa_uni))
    pdf.set_font(f_serif, "", 10)
    pdf.set_xy(x0 + 1.5, y2 + 9.5)
    pdf.cell(w_pag_sx - 3, 4.5, pdf_txt(doc_data.get("pagamento", "rimessa diretta"), usa_uni))

    pdf.set_font(f_serif, "B", 9.5)
    pdf.set_xy(x0 + w_pag_sx + 1.5, y2 + 1)
    pdf.cell(w_pag_dx - 3, 4.5, pdf_txt("bonifico intestato a:", usa_uni))
    pdf.set_xy(x0 + w_pag_sx + 1.5, y2 + 5.5)
    pdf.cell(w_pag_dx - 3, 4.5, pdf_txt(ditta_data.get("titolare", ""), usa_uni))
    pdf.set_xy(x0 + w_pag_sx + 1.5, y2 + 10)
    pdf.cell(w_pag_dx - 3, 4.5, pdf_txt(f"IBAN: {ditta_data.get('iban', '')}", usa_uni))

    # 4. Fascia grigia + intestazione tabella q.tà / descrizione
    y3 = y2 + h_pag
    h_banda1 = 4.5
    pdf.set_fill_color(*grigio_banda)
    pdf.rect(x0, y3, w_tot, h_banda1, "DF")

    y4 = y3 + h_banda1
    h_th = 5.5
    w_qta = 12
    w_desc = w_tot - w_qta
    pdf.rect(x0, y4, w_qta, h_th)
    pdf.rect(x0 + w_qta, y4, w_desc, h_th)

    pdf.set_font(f_serif, "", 9.5)
    pdf.set_xy(x0, y4 + 0.5)
    pdf.cell(w_qta, 4.5, pdf_txt("q.tà", usa_uni), align="C")
    pdf.set_xy(x0 + w_qta, y4 + 0.5)
    pdf.cell(w_desc, 4.5, pdf_txt("descrizione", usa_uni), align="C")

    # 5. Corpo centrale descrizione
    y5 = y4 + h_th
    h_body = 104
    pdf.rect(x0, y5, w_qta, h_body)
    pdf.rect(x0 + w_qta, y5, w_desc, h_body)

    pdf.set_font(f_serif, "B", 9.5)
    pdf.set_xy(x0 + w_qta + 1.5, y5 + 4)
    frase_intro = doc_data.get("intestazione_corpo", "Vi rimettiamo regolare fattura per :")
    pdf.cell(w_desc - 3, 5, pdf_txt(frase_intro, usa_uni))

    curr_y = y5 + 16
    pdf.set_font(f_sans, "B", 9)
    for r in doc_data.get("righe", []):
        if curr_y > y5 + h_body - 16:
            break
        qta_val = r.get("qta", 0)
        if qta_val and qta_val > 0:
            pdf.set_xy(x0, curr_y)
            q_str = f"{int(qta_val)}" if float(qta_val).is_integer() else f"{qta_val:.2f}"
            pdf.cell(w_qta, 5, pdf_txt(q_str, usa_uni), align="C")
        pdf.set_xy(x0 + w_qta + 1.5, curr_y)
        pdf.cell(w_desc - 3, 5, pdf_txt(r.get("descrizione", ""), usa_uni))
        curr_y += 5.2

    dicitura_finale = doc_data.get("note", "saldo")
    if dicitura_finale:
        pdf.set_font(f_serif, "B", 9.5)
        pdf.set_xy(x0 + w_qta + 1.5, y5 + 58)
        pdf.cell(w_desc - 3, 5, pdf_txt(dicitura_finale, usa_uni))

    # 6. Fascia grigia inferiore + riepilogo fiscale
    y6 = y5 + h_body
    h_banda2 = 7
    pdf.set_fill_color(*grigio_banda)
    pdf.rect(x0, y6, w_tot, h_banda2, "DF")

    y7 = y6 + h_banda2
    h_tot_hdr = 5.5
    h_tot_body = 16.5
    w_t1 = 48
    w_t2 = 46
    w_t3 = w_tot - w_t1 - w_t2

    pdf.rect(x0, y7, w_t1, h_tot_hdr)
    pdf.rect(x0 + w_t1, y7, w_t2, h_tot_hdr)
    pdf.rect(x0 + w_t1 + w_t2, y7, w_t3, h_tot_hdr)

    pdf.set_font(f_serif, "B", 10)
    pdf.set_xy(x0, y7 + 0.5)
    pdf.cell(w_t1, 4.5, pdf_txt("Imponibile", usa_uni), align="C")
    pdf.set_xy(x0 + w_t1 + 1.5, y7 + 0.5)
    pdf.cell(w_t2 - 3, 4.5, pdf_txt("IVA", usa_uni), align="L")
    pdf.set_xy(x0 + w_t1 + w_t2, y7 + 0.5)
    pdf.cell(w_t3, 4.5, pdf_txt("totale fattura", usa_uni), align="C")

    y8 = y7 + h_tot_hdr
    pdf.rect(x0, y8, w_t1, h_tot_body)
    pdf.rect(x0 + w_t1, y8, w_t2, h_tot_body)
    pdf.rect(x0 + w_t1 + w_t2, y8, w_t3, h_tot_body)

    imp_4 = doc_data.get("imp_4", 0.0)
    iva_4 = doc_data.get("iva_4", 0.0)
    tot_4 = imp_4 + iva_4

    imp_std = doc_data.get("imp_std", 0.0)
    aliq_std = doc_data.get("aliq_std", 10)
    iva_std = doc_data.get("iva_std", 0.0)
    tot_std = imp_std + iva_std

    rit_perc = doc_data.get("rit_perc", 0.0)
    rit_imp = doc_data.get("rit_imp", 0.0)
    totale_finale = doc_data.get("totale", 0.0)

    pdf.set_font(f_serif, "", 9.5)
    pdf.set_xy(x0 + 14, y8 + 0.8)
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni))
    pdf.cell(26, 4.8, pdf_txt(fmt_eur(imp_4), usa_uni), align="R")

    pdf.set_xy(x0 + w_t1 + 1.5, y8 + 0.8)
    pdf.cell(18, 4.8, pdf_txt("iva 4%", usa_uni))
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni))
    pdf.cell(19, 4.8, pdf_txt(fmt_eur(iva_4), usa_uni), align="R")

    pdf.set_xy(x0 + w_t1 + w_t2 + 24, y8 + 0.8)
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni))
    pdf.cell(52, 4.8, pdf_txt(fmt_eur(tot_4), usa_uni), align="R")

    pdf.set_xy(x0 + 14, y8 + 5.8)
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni))
    pdf.cell(26, 4.8, pdf_txt(fmt_eur(imp_std), usa_uni), align="R")

    pdf.set_xy(x0 + w_t1 + 1.5, y8 + 5.8)
    pdf.cell(18, 4.8, pdf_txt(f"iva {aliq_std}%", usa_uni))
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni))
    pdf.cell(19, 4.8, pdf_txt(fmt_eur(iva_std), usa_uni), align="R")

    pdf.set_xy(x0 + w_t1 + w_t2 + 24, y8 + 5.8)
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni))
    pdf.cell(52, 4.8, pdf_txt(fmt_eur(tot_std), usa_uni), align="R")

    pdf.set_xy(x0 + 14, y8 + 10.8)
    pdf.cell(32, 4.8, pdf_txt(f"- RIT {int(rit_perc)}%" if rit_perc > 0 else "", usa_uni))

    pdf.set_xy(x0 + w_t1 + 19.5, y8 + 10.8)
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni) if rit_imp > 0 else "")
    pdf.cell(19, 4.8, pdf_txt(fmt_eur(rit_imp), usa_uni) if rit_imp > 0 else "", align="R")

    pdf.set_font(f_serif, "B", 10)
    pdf.set_xy(x0 + w_t1 + w_t2 + 24, y8 + 10.8)
    pdf.cell(6, 4.8, pdf_txt("€", usa_uni))
    pdf.cell(52, 4.8, pdf_txt(fmt_eur(totale_finale), usa_uni), align="R")

    # 7. Piè di pagina riquadrato
    y9 = y8 + h_tot_body
    h_foot = 23
    w_foot = w_tot
    pdf.rect(x0, y9, w_foot, h_foot)

    pdf.set_font(f_serif, "B", 10)
    pdf.set_xy(x0 + 1.5, y9 + 1)
    pdf.cell(w_foot - 3, 4.5, pdf_txt(ditta_data.get("titolare", ""), usa_uni))

    pdf.set_font(f_serif, "", 9.5)
    pdf.set_xy(x0 + 1.5, y9 + 5.5)
    pdf.cell(w_foot - 3, 4.2, pdf_txt(ditta_data.get("indirizzo", ""), usa_uni))

    pdf.set_xy(x0 + 1.5, y9 + 9.7)
    pdf.cell(w_foot - 3, 4.2, pdf_txt(ditta_data.get("cap_citta", ""), usa_uni))

    pdf.set_xy(x0 + 1.5, y9 + 13.9)
    pdf.cell(w_foot - 3, 4.2, pdf_txt(f"P.IVA {ditta_data.get('piva', '')} cf {ditta_data.get('cf', '')}", usa_uni))

    pdf.set_xy(x0 + 1.5, y9 + 18.1)
    pdf.cell(w_foot - 3, 4.2, pdf_txt(ditta_data.get("telefono", ""), usa_uni))

    return bytes(pdf.output())

def genera_xml_fatturapa(doc_data, ditta_data):
    ns = "http://ivaservizi.agenziaentrate.gov.it/docs/xsd/fatture/v1.2"
    ET.register_namespace("p", ns)
    root = ET.Element(f"{{{ns}}}FatturaElettronica", attrib={"versione": "FPR12"})

    def sub(parent, tag, text=None):
        el = ET.SubElement(parent, f"{{{ns}}}{tag}")
        if text is not None:
            el.text = str(text)
        return el

    piva_ced = re.sub(r"\D", "", pulisci_testo(ditta_data.get("piva", ""))) or "00000000000"
    cf_ced = pulisci_testo(ditta_data.get("cf", "")).upper() or piva_ced
    num_fatt = pulisci_testo(doc_data.get("numero", "1"))
    prog_invio = re.sub(r"[^A-Za-z0-9]", "", num_fatt)[:10] or "00001"

    header = sub(root, "FatturaElettronicaHeader")
    dati_trasm = sub(header, "DatiTrasmissione")
    id_trasm = sub(dati_trasm, "IdTrasmittente")
    sub(id_trasm, "IdPaese", "IT")
    sub(id_trasm, "IdCodice", piva_ced)
    sub(dati_trasm, "ProgressivoInvio", prog_invio)
    sub(dati_trasm, "FormatoTrasmissione", "FPR12")

    sdi_cli = pulisci_testo(doc_data.get("cliente_sdi", "")).upper()
    if not re.fullmatch(r"[A-Z0-9]{7}", sdi_cli):
        sdi_cli = "0000000"
    sub(dati_trasm, "CodiceDestinatario", sdi_cli)

    ced = sub(header, "CedentePrestatore")
    ced_anag = sub(ced, "DatiAnagrafici")
    ced_idf = sub(ced_anag, "IdFiscaleIVA")
    sub(ced_idf, "IdPaese", "IT")
    sub(ced_idf, "IdCodice", piva_ced)
    if cf_ced:
        sub(ced_anag, "CodiceFiscale", cf_ced)
    ced_dati_anag = sub(ced_anag, "Anagrafica")
    denom_ced = pulisci_testo(ditta_data.get("denominazione", ""))
    tit_ced = pulisci_testo(ditta_data.get("titolare", ""))
    if denom_ced:
        sub(ced_dati_anag, "Denominazione", denom_ced)
    elif tit_ced:
        parti = tit_ced.split(" ", 1)
        sub(ced_dati_anag, "Nome", parti[0])
        sub(ced_dati_anag, "Cognome", parti[1] if len(parti) > 1 else parti[0])
    sub(ced_anag, "RegimeFiscale", "RF01" if "Forfettario" not in pulisci_testo(ditta_data.get("regime", "")) else "RF19")

    ced_sede = sub(ced, "Sede")
    cap_citta_raw = pulisci_testo(ditta_data.get("cap_citta", ""))
    m_cap = re.search(r"\b(\d{5})\b", cap_citta_raw)
    cap_ced = m_cap.group(1) if m_cap else "00100"
    citta_ced = re.sub(r"^\d{5}\s*[-–]?\s*", "", cap_citta_raw).strip() or "Roma"
    sub(ced_sede, "Indirizzo", pulisci_testo(ditta_data.get("indirizzo", "")) or "N.D.")
    sub(ced_sede, "CAP", cap_ced)
    sub(ced_sede, "Comune", citta_ced)
    sub(ced_sede, "Nazione", "IT")

    cess = sub(header, "CessionarioCommittente")
    cess_anag = sub(cess, "DatiAnagrafici")
    cf_piva_cli = re.sub(r"\s+", "", pulisci_testo(doc_data.get("cliente_piva", ""))).upper()
    if re.fullmatch(r"\d{11}", cf_piva_cli):
        cess_idf = sub(cess_anag, "IdFiscaleIVA")
        sub(cess_idf, "IdPaese", "IT")
        sub(cess_idf, "IdCodice", cf_piva_cli)
    elif cf_piva_cli:
        sub(cess_anag, "CodiceFiscale", cf_piva_cli)

    cess_dati_anag = sub(cess_anag, "Anagrafica")
    sub(cess_dati_anag, "Denominazione", pulisci_testo(doc_data.get("cliente_nome", "")) or "Cliente")

    cess_sede = sub(cess, "Sede")
    cap_cli = pulisci_testo(doc_data.get("cliente_cap", ""))
    if not re.fullmatch(r"\d{5}", cap_cli):
        cap_cli = "00100"
    sub(cess_sede, "Indirizzo", pulisci_testo(doc_data.get("cliente_indirizzo", "")) or "N.D.")
    sub(cess_sede, "CAP", cap_cli)
    sub(cess_sede, "Comune", pulisci_testo(doc_data.get("cliente_citta", "")) or "Roma")
    sub(cess_sede, "Nazione", "IT")

    body = sub(root, "FatturaElettronicaBody")
    dati_gen = sub(body, "DatiGenerali")
    dati_doc = sub(dati_gen, "DatiGeneraliDocumento")
    sub(dati_doc, "TipoDocumento", "TD01")
    sub(dati_doc, "Divisa", "EUR")

    data_raw = pulisci_testo(doc_data.get("data", ""))
    data_iso = date.today().strftime("%Y-%m-%d")
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            data_iso = datetime.strptime(data_raw[:10], fmt).strftime("%Y-%m-%d")
            break
        except ValueError:
            pass
    sub(dati_doc, "Data", data_iso)
    sub(dati_doc, "Numero", num_fatt)

    rit_imp = float(doc_data.get("rit_imp", 0.0) or 0.0)
    rit_perc = float(doc_data.get("rit_perc", 0.0) or 0.0)
    if rit_imp > 0:
        dati_rit = sub(dati_doc, "DatiRitenuta")
        sub(dati_rit, "TipoRitenuta", "RT01")
        sub(dati_rit, "ImportoRitenuta", f"{rit_imp:.2f}")
        sub(dati_rit, "AliquotaRitenuta", f"{rit_perc:.2f}")
        sub(dati_rit, "CausalePagamento", "A")

    tot_doc = float(doc_data.get("totale", 0.0) or 0.0)
    sub(dati_doc, "ImportoTotaleDocumento", f"{tot_doc:.2f}")

    dati_beni = sub(body, "DatiBeniServizi")
    righe = doc_data.get("righe") or []
    riep_map = {}

    for idx_r, r in enumerate(righe, start=1):
        qta_v = float(r.get("qta", 0.0) or 0.0)
        prz_v = float(r.get("prezzo", 0.0) or 0.0)
        iva_v = float(r.get("iva", 10) or 0.0)
        molt = qta_v if qta_v > 0 else 1.0
        prezzo_tot = round(molt * prz_v, 2)
        prezzo_unit = round(prz_v, 2)

        det = sub(dati_beni, "DettaglioLinee")
        sub(det, "NumeroLinea", str(idx_r))
        sub(det, "Descrizione", pulisci_testo(r.get("descrizione", "")) or "Fornitura / Lavorazione")
        if qta_v > 0:
            sub(det, "Quantita", f"{qta_v:.2f}")
        sub(det, "PrezzoUnitario", f"{prezzo_unit:.2f}")
        sub(det, "PrezzoTotale", f"{prezzo_tot:.2f}")
        sub(det, "AliquotaIVA", f"{iva_v:.2f}")

        riep_map[iva_v] = round(riep_map.get(iva_v, 0.0) + prezzo_tot, 2)

    if not riep_map:
        imp_std = float(doc_data.get("imp_std", 0.0) or 0.0)
        al_std = float(doc_data.get("aliq_std", 10) or 10)
        riep_map[al_std] = round(imp_std, 2)

    for aliq, imp_al in riep_map.items():
        imposta_al = round(imp_al * (aliq / 100.0), 2)
        riep = sub(dati_beni, "DatiRiepilogo")
        sub(riep, "AliquotaIVA", f"{aliq:.2f}")
        sub(riep, "ImponibileImporto", f"{imp_al:.2f}")
        sub(riep, "Imposta", f"{imposta_al:.2f}")
        sub(riep, "EsigibilitaIVA", "I")

    iban_ced = re.sub(r"[\s\-]+", "", pulisci_testo(ditta_data.get("iban", ""))).upper()
    dati_pag = sub(body, "DatiPagamento")
    sub(dati_pag, "CondizioniPagamento", "TP02")
    det_pag = sub(dati_pag, "DettaglioPagamento")
    sub(det_pag, "ModalitaPagamento", "MP05" if iban_ced else "MP01")
    sub(det_pag, "ImportoPagamento", f"{tot_doc:.2f}")
    if iban_ced:
        sub(det_pag, "IBAN", iban_ced)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)

# --- BARRA SUPERIORE NELLE SEZIONI INTERNE ---
if st.session_state.pagina_attiva != "home":
    top_l, top_centro, top_r = st.columns([1, 5, 1], vertical_alignment="center")
    with top_l:
        if st.button("⬅️ Torna alla Home", key="btn_back_home"):
            vai_a("home")

    with top_centro:
        render_header_brand(db["ditta"], logo_width=78, centrato=False)

    with top_r:
        db_top = json.loads(json.dumps(db, default=str))
        db_top.setdefault("ditta", {})["logo_b64"] = ottieni_logo_azienda_b64(db["ditta"])
        json_str_top = json.dumps(db_top, indent=2, default=str)

        st.download_button(
            label="💾 Salva Storico (.json)",
            data=json_str_top,
            file_name=nome_file_storico_json(db["ditta"]),
            mime="application/json",
            key="dl_top_json"
        )
    st.divider()

# ==============================================================================
# SCHERMATA INIZIALE: LOGO PROGRAMMA (logo_app.png) + PULSANTI GRANDI
# ==============================================================================
if st.session_state.pagina_attiva == "home":
    _, col_centro, _ = st.columns([1, 5, 1], vertical_alignment="center")
    with col_centro:
        c_logo, c_tit = st.columns([1, 4], vertical_alignment="center")
        with c_logo:
            mostra_logo_programma(width=95)
        with c_tit:
            render_titolo_intestazione("Gestione Contabile Semplice", centrato=False)
            st.caption(
                f"{db['ditta'].get('denominazione', '')} — {db['ditta'].get('titolare', '')} | "
                "Ditta individuale"
            )

    st.markdown(
        "<hr style='border:none; border-top:1px solid #cbd5e1; margin:12px 0 36px 0;'>",
        unsafe_allow_html=True
    )

    riga1 = st.columns(4, gap="medium")
    with riga1[0]:
        if st.button("🏢\n\nDati Ditta Individuale", key="tile_1"):
            vai_a("ditta")
    with riga1[1]:
        if st.button("👥\n\nAnagrafica Clienti", key="tile_2"):
            vai_a("clienti")
    with riga1[2]:
        if st.button("🏭\n\nAnagrafica Fornitori", key="tile_3"):
            vai_a("fornitori")
    with riga1[3]:
        if st.button("💲\n\nListino Prezzi", key="tile_4"):
            vai_a("magazzino")

    st.write("")

    riga2 = st.columns(4, gap="medium")
    with riga2[0]:
        if st.button("🧾\n\nFatture Vendita", key="tile_5"):
            vai_a("fatture_attive")
    with riga2[1]:
        if st.button("📥\n\nFatture Acquisti", key="tile_6"):
            vai_a("fatture_passive")
    with riga2[2]:
        if st.button("📅\n\nScadenzario", key="tile_7"):
            vai_a("scadenzario")
    with riga2[3]:
        if st.button("📝\n\nPreventivi", key="tile_8"):
            vai_a("preventivi")

    st.write("")

    anni_disponibili = sorted({
        str(datetime.now().year),
        "2030", "2029", "2028", "2027", "2026", "2025", "2024", "2023", "2022", "2021",
    }, reverse=True)

    if "anno_contabilita" not in st.session_state:
        st.session_state.anno_contabilita = str(datetime.now().year)

    _, col_anno, _ = st.columns([2.2, 1.6, 2.2])
    with col_anno:
        anno_scelto = st.selectbox(
            "📅 Anno di contabilità",
            options=anni_disponibili,
            index=anni_disponibili.index(st.session_state.anno_contabilita)
            if st.session_state.anno_contabilita in anni_disponibili else 0,
            key="sel_anno_contabilita_home"
        )
        st.session_state.anno_contabilita = anno_scelto

    st.write("")

    if "msg_storico_caricato" not in st.session_state:
        st.session_state.msg_storico_caricato = ""

    if st.session_state.msg_storico_caricato:
        st.success(st.session_state.msg_storico_caricato)

    with st.expander("📂 Gestione File dello Storico (.json)", expanded=False):
        st.write("Carica un file dello storico salvato in precedenza oppure esporta una copia aggiornata dell'archivio corrente.")

        col_up, col_dl = st.columns([2.2, 1.2], gap="large")
        with col_up:
            uploaded_file = st.file_uploader("Carica file storico (.json)", type=["json"], key="home_uploader")
            if uploaded_file is not None:
                if st.button("✅ Carica e Ripristina Storico", key="btn_carica_storico", type="primary"):
                    try:
                        loaded_data = json.load(uploaded_file)
                        st.session_state.db = normalizza_db(loaded_data)
                        st.session_state.storico_caricato = True
                        st.session_state.msg_storico_caricato = (
                            f"✅ Storico caricato da '{uploaded_file.name}' alle {datetime.now().strftime('%H:%M:%S')}!"
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(f"Errore durante il caricamento del file: {e}")

        with col_dl:
            st.write("")
            st.write("")
            db_export = normalizza_db(json.loads(json.dumps(db, default=str)))
            json_str_home = json.dumps(db_export, indent=2, default=str)
            st.download_button(
                label="⬇️ Scarica Storico Attuale (.json)",
                data=json_str_home,
                file_name=nome_file_storico_json(db["ditta"]),
                mime="application/json",
                key="btn_scarica_storico"
            )

# ==============================================================================
# 1. DATI DITTA INDIVIDUALE (USA LOGO AZIENDA: logo_azienda.png)
# ==============================================================================
elif st.session_state.pagina_attiva == "ditta":
    st.header("🏢 Dati Ditta Individuale & Intestazione Fattura")
    st.info("Questi dati e il logo aziendale popolano automaticamente il riquadro superiore sinistro, l'area IBAN e il riquadro piè di pagina dei documenti PDF.")

    with st.form("form_ditta"):
        col1, col2 = st.columns(2)
        with col1:
            denominazione = st.text_input("Denominazione Ditta*", value=db["ditta"]["denominazione"])
            titolare = st.text_input("Nome e Cognome Titolare*", value=db["ditta"]["titolare"])
            piva = st.text_input("Partita IVA*", value=db["ditta"]["piva"])
            cf = st.text_input("Codice Fiscale*", value=db["ditta"]["cf"])
            regime = st.selectbox(
                "Regime Fiscale",
                ["Regime Ordinario / Semplificato (con IVA)", "Regime Forfettario (L. 190/2014)"],
                index=0 if "Ordinario" in db["ditta"]["regime"] else 1
            )
        with col2:
            indirizzo = st.text_input("Indirizzo (Via/Piazza)", value=db["ditta"]["indirizzo"])
            cap_citta = st.text_input("CAP e Città (es. 00169 - Roma)", value=db["ditta"]["cap_citta"])
            iban = st.text_input("IBAN per bonifici", value=db["ditta"]["iban"])
            telefono = st.text_input("Recapiti Telefonici (es. tel 06/... cell ...)", value=db["ditta"]["telefono"])
            pec = st.text_input("PEC / Email", value=db["ditta"]["pec"])

        st.subheader("🖼️ Logo Aziendale per Documenti (logo_azienda.png)")
        mostra_logo_azienda_widget(db["ditta"], width=120)
        logo_file = st.file_uploader("Carica o sostituisci Logo Azienda per i documenti (PNG o JPG)", type=["png", "jpg", "jpeg"])

        if st.form_submit_button("💾 Salva Dati Ditta", type="primary"):
            logo_b64_val = ottieni_logo_azienda_b64(db["ditta"])
            if logo_file is not None:
                logo_b64_val = base64.b64encode(logo_file.read()).decode("utf-8")

            db["ditta"] = {
                "denominazione": denominazione,
                "titolare": titolare,
                "indirizzo": indirizzo,
                "cap_citta": cap_citta,
                "piva": piva,
                "cf": cf,
                "regime": regime,
                "iban": iban,
                "pec": pec,
                "telefono": telefono,
                "logo_b64": logo_b64_val
            }
            st.session_state.storico_caricato = True
            st.success("Dati della Ditta Individuale e logo aziendale salvati correttamente!")
            st.rerun()

# ==============================================================================
# 2. ANAGRAFICA CLIENTI
# ==============================================================================
elif st.session_state.pagina_attiva == "clienti":
    st.header("👥 Anagrafica Clienti")

    with st.expander("📊 Importa Clienti da file Excel (.xlsx / .xls)", expanded=False):
        st.caption("Colonne supportate: `nome` (o `ragione_sociale`), `indirizzo` (o `via`), `cap`, `citta`, `piva` (o `cf`/`codice_fiscale`), `sdi`, `pagamento`.")
        file_xl_cli = st.file_uploader("Seleziona file Excel Clienti", type=["xlsx", "xls"], key="xl_cli_up")
        if file_xl_cli is not None and st.button("📥 Importa Clienti", key="btn_xl_cli", type="primary"):
            try:
                df_c = pd.read_excel(file_xl_cli)
                df_c.columns = [str(c).strip().lower().replace(" ", "_") for c in df_c.columns]
                imp_ok, scartati = 0, []
                for idx_r, row in df_c.iterrows():
                    nome_r = pulisci_testo(pick_excel_col(df_c.columns, row, ["nome", "ragione_sociale", "spettabile", "cliente"], ""))
                    if not nome_r:
                        scartati.append(f"Riga {idx_r+2}: denominazione mancante")
                        continue
                    cap_r = pulisci_testo(pick_excel_col(df_c.columns, row, ["cap"], ""))
                    cf_r = pulisci_testo(pick_excel_col(df_c.columns, row, ["piva", "cf", "codice_fiscale", "partita_iva"], ""))
                    sdi_r = pulisci_testo(pick_excel_col(df_c.columns, row, ["sdi", "codice_sdi"], "0000000")).upper()

                    ok1, e1 = valida_cap(cap_r)
                    ok2, e2 = valida_cf_o_piva(cf_r, obbligatorio=True)
                    ok3, e3 = valida_sdi(sdi_r)
                    if not (ok1 and ok2 and ok3):
                        motivo = "; ".join([m for ok, m in [(ok1, e1), (ok2, e2), (ok3, e3)] if not ok])
                        scartati.append(f"Riga {idx_r+2} ({nome_r}): {motivo}")
                        continue

                    db["clienti"].append({
                        "id": len(db["clienti"]) + 1,
                        "nome": nome_r,
                        "indirizzo": pulisci_testo(pick_excel_col(df_c.columns, row, ["indirizzo", "via"], "")),
                        "cap": cap_r,
                        "citta": pulisci_testo(pick_excel_col(df_c.columns, row, ["citta", "città", "comune"], "")),
                        "piva": cf_r.upper(),
                        "sdi": sdi_r or "0000000",
                        "pagamento": pulisci_testo(pick_excel_col(df_c.columns, row, ["pagamento", "regolamento"], "rimessa diretta")) or "rimessa diretta",
                        "ritenuta_4": True
                    })
                    imp_ok += 1

                if imp_ok > 0:
                    st.session_state.storico_caricato = True
                st.success(f"Clienti importati: {imp_ok}")
                if scartati:
                    st.warning("Righe non importate per controlli di validità:\n- " + "\n- ".join(scartati))
                if imp_ok > 0:
                    st.rerun()
            except Exception as e:
                st.error(f"Errore lettura Excel clienti: {e}")

    with st.expander("➕ Aggiungi Nuovo Cliente", expanded=False):
        with st.form("form_cliente", clear_on_submit=True):
            c1, c2 = st.columns(2)
            nome = c1.text_input("Spettabile / Ragione Sociale (es. condominio)*")
            indirizzo = c1.text_input("Via e Civico (es. Bruno Rizzieri 40/66)")
            cap = c1.text_input("CAP (es. 00173)")
            citta = c1.text_input("Città (es. Roma)")

            piva = c2.text_input("Codice Fiscale / Partita IVA*")
            sdi = c2.text_input("Codice SDI (es. JHBM40P)", value="0000000")
            pagamento_pref = c2.text_input("Regolamento Default", value="rimessa diretta")
            ritenuta_default = c2.checkbox("Cliente soggetto a Ritenuta d'Acconto 4% (es. Condominio)", value=True)

            if st.form_submit_button("Salva Cliente"):
                if nome:
                    db["clienti"].append({
                        "id": len(db["clienti"]) + 1,
                        "nome": nome,
                        "indirizzo": indirizzo,
                        "cap": cap,
                        "citta": citta,
                        "piva": piva,
                        "sdi": sdi,
                        "pagamento": pagamento_pref,
                        "ritenuta_4": ritenuta_default
                    })
                    st.session_state.storico_caricato = True
                    st.success(f"Cliente '{nome}' aggiunto!")
                    st.rerun()
                else:
                    st.warning("Inserisci almeno la denominazione del cliente.")

    if db["clienti"]:
        st.subheader("Elenco Clienti")
        for idx, cli in enumerate(db["clienti"]):
            with st.container(border=True):
                col_info, col_del = st.columns([5, 1], vertical_alignment="center")
                col_info.write(
                    f"**{cli.get('nome', '')}** | P.IVA/CF: `{cli.get('piva', '')}` | SDI: `{cli.get('sdi', '')}`\n"
                    f"Indirizzo: {cli.get('indirizzo', '')}, {cli.get('cap', '')} {cli.get('citta', '')}"
                )
                with col_del:
                    pulsante_elimina_sicuro(
                        stato_key=f"cli_{idx}_{cli.get('nome', '')}",
                        etichetta_avviso=f"Eliminare il cliente '{cli.get('nome', '')}'?",
                        on_conferma=lambda i=idx: db["clienti"].pop(i),
                        key_prefix=f"del_cli_{idx}"
                    )

# ==============================================================================
# 3. ANAGRAFICA FORNITORI
# ==============================================================================
elif st.session_state.pagina_attiva == "fornitori":
    st.header("🏭 Anagrafica Fornitori")

    with st.expander("📊 Importa Fornitori da file Excel (.xlsx / .xls)", expanded=False):
        st.caption("Colonne supportate: `nome` (o `ragione_sociale`), `piva` (o `cf`/`partita_iva`), `categoria`, `indirizzo`, `iban`, `note`.")
        file_xl_forn = st.file_uploader("Seleziona file Excel Fornitori", type=["xlsx", "xls"], key="xl_forn_up")
        if file_xl_forn is not None and st.button("📥 Importa Fornitori", key="btn_xl_forn", type="primary"):
            try:
                df_f = pd.read_excel(file_xl_forn)
                df_f.columns = [str(c).strip().lower().replace(" ", "_") for c in df_f.columns]
                imp_ok, scartati = 0, []
                for idx_r, row in df_f.iterrows():
                    nome_r = pulisci_testo(pick_excel_col(df_f.columns, row, ["nome", "ragione_sociale", "fornitore"], ""))
                    if not nome_r:
                        scartati.append(f"Riga {idx_r+2}: denominazione mancante")
                        continue
                    cf_r = pulisci_testo(pick_excel_col(df_f.columns, row, ["piva", "cf", "partita_iva", "codice_fiscale"], ""))
                    iban_r = re.sub(r"[\s\-]+", "", pulisci_testo(pick_excel_col(df_f.columns, row, ["iban"], ""))).upper()

                    ok1, e1 = valida_cf_o_piva(cf_r, obbligatorio=True)
                    ok2, e2 = valida_iban(iban_r, obbligatorio=False)
                    if not (ok1 and ok2):
                        motivo = "; ".join([m for ok, m in [(ok1, e1), (ok2, e2)] if not ok])
                        scartati.append(f"Riga {idx_r+2} ({nome_r}): {motivo}")
                        continue

                    db["fornitori"].append({
                        "id": len(db["fornitori"]) + 1,
                        "nome": nome_r,
                        "piva": cf_r.upper(),
                        "categoria": pulisci_testo(pick_excel_col(df_f.columns, row, ["categoria", "spesa"], "Altro")) or "Altro",
                        "indirizzo": pulisci_testo(pick_excel_col(df_f.columns, row, ["indirizzo", "via"], "")),
                        "iban": iban_r,
                        "note": pulisci_testo(pick_excel_col(df_f.columns, row, ["note", "contatti"], ""))
                    })
                    imp_ok += 1

                if imp_ok > 0:
                    st.session_state.storico_caricato = True
                st.success(f"Fornitori importati: {imp_ok}")
                if scartati:
                    st.warning("Righe non importate per controlli di validità:\n- " + "\n- ".join(scartati))
                if imp_ok > 0:
                    st.rerun()
            except Exception as e:
                st.error(f"Errore lettura Excel fornitori: {e}")

    with st.expander("➕ Aggiungi Nuovo Fornitore", expanded=False):
        with st.form("form_fornitore", clear_on_submit=True):
            c1, c2 = st.columns(2)
            nome = c1.text_input("Ragione Sociale Fornitore*")
            piva = c1.text_input("Partita IVA / Codice Fiscale*")
            categoria = c1.selectbox("Categoria Spesa", ["Materiali / Ferramenta / Ricambi", "Servizi / Consulenze", "Utenze / Affitti", "Carburante / Mezzi", "Attrezzature", "Altro"])
            indirizzo = c2.text_input("Indirizzo Completo")
            iban = c2.text_input("IBAN Fornitore")
            note = c2.text_input("Note / Contatti")

            if st.form_submit_button("Salva Fornitore"):
                if nome:
                    db["fornitori"].append({
                        "id": len(db["fornitori"]) + 1,
                        "nome": nome,
                        "piva": piva,
                        "categoria": categoria,
                        "indirizzo": indirizzo,
                        "iban": iban,
                        "note": note
                    })
                    st.session_state.storico_caricato = True
                    st.success(f"Fornitore '{nome}' aggiunto!")
                    st.rerun()
                else:
                    st.warning("Inserisci la Ragione Sociale del fornitore.")

    if db["fornitori"]:
        st.subheader("Elenco Fornitori")
        for idx, forn in enumerate(db["fornitori"]):
            with st.container(border=True):
                col_info, col_del = st.columns([5, 1], vertical_alignment="center")
                col_info.write(
                    f"**{forn.get('nome', '')}** | P.IVA/CF: `{forn.get('piva', '')}` | Categoria: *{forn.get('categoria', '')}*\n"
                    f"Indirizzo: {forn.get('indirizzo', '')} | IBAN: `{forn.get('iban', '')}`"
                )
                with col_del:
                    pulsante_elimina_sicuro(
                        stato_key=f"forn_{idx}_{forn.get('nome', '')}",
                        etichetta_avviso=f"Eliminare il fornitore '{forn.get('nome', '')}'?",
                        on_conferma=lambda i=idx: db["fornitori"].pop(i),
                        key_prefix=f"del_forn_{idx}"
                    )

# ==============================================================================
# 4. LISTINO PREZZI (PREZZI UNITARI PER PREVENTIVI E DOCUMENTI)
# ==============================================================================
elif st.session_state.pagina_attiva == "magazzino":
    st.header("💲 Listino Prezzi")
    st.info("Qui gestisci solo i **prezzi unitari**: quando compili un preventivo, potrai selezionare la voce in linea e moltiplicarla per la quantità scelta.")

    with st.expander("📊 Importa Listino da file Excel (.xlsx / .xls)", expanded=False):
        st.caption(
            "Colonne supportate: `codice`, `descrizione`, `prezzo_unitario` (o `prezzo_vendita`/`prezzo`), `iva`. "
            "Se codice o descrizione esistono già, il prezzo unitario viene aggiornato."
        )
        file_excel = st.file_uploader("Seleziona file Excel Listino", type=["xlsx", "xls"], key="excel_magazzino_up")

        if file_excel is not None and st.button("📥 Importa e Aggiorna Listino", key="btn_import_excel_mag", type="primary"):
            try:
                df_xl = pd.read_excel(file_excel)
                df_xl.columns = [str(c).strip().lower().replace(" ", "_") for c in df_xl.columns]

                def pick_col(row, nomi, default=None):
                    for n in nomi:
                        if n in df_xl.columns and pd.notna(row.get(n)):
                            return row.get(n)
                    return default

                inseriti, aggiornati = 0, 0
                for _, row in df_xl.iterrows():
                    desc_val = str(pick_col(row, ["descrizione", "articolo", "voce", "nome", "prodotto"], "") or "").strip()
                    if not desc_val:
                        continue

                    cod_val = str(pick_col(row, ["codice", "cod", "sku", "id"], "") or "").strip()
                    prz_val = float(pd.to_numeric(pick_col(row, ["prezzo_unitario", "prezzo_vendita", "prezzo", "listino", "importo"], 0.0), errors="coerce") or 0.0)
                    iva_val = int(float(pd.to_numeric(pick_col(row, ["iva", "aliquota_iva"], 10), errors="coerce") or 10))

                    esito = aggiungi_o_aggiorna_listino({
                        "codice": cod_val,
                        "descrizione": desc_val,
                        "prezzo_unitario": prz_val,
                        "iva": iva_val
                    })
                    if esito == "aggiornato":
                        aggiornati += 1
                    else:
                        inseriti += 1

                st.session_state.storico_caricato = True
                st.success(f"Listino aggiornato: {inseriti} nuove voci inserite, {aggiornati} aggiornate.")
                st.rerun()
            except Exception as e:
                st.error(f"Errore durante la lettura del file Excel: {e}")

    with st.expander("➕ Aggiungi Voce al Listino Prezzi", expanded=False):
        with st.form("form_magazzino", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns([1.2, 3.2, 1.4, 1.0])
            codice = c1.text_input("Codice", value=f"LST-{len(db['magazzino'])+1:03d}")
            descrizione = c2.text_input("Descrizione Voce / Lavorazione / Articolo*")
            prezzo_unitario = c3.number_input("Prezzo Unitario (€)", min_value=0.0, value=0.0, step=10.0)
            iva_default = c4.selectbox("IVA %", [10, 22, 4, 0], index=0)

            if st.form_submit_button("Salva nel Listino", type="primary"):
                if pulisci_testo(descrizione):
                    esito = aggiungi_o_aggiorna_listino({
                        "codice": codice,
                        "descrizione": descrizione,
                        "prezzo_unitario": prezzo_unitario,
                        "iva": iva_default
                    })
                    st.session_state.storico_caricato = True
                    if esito == "aggiornato":
                        st.success(f"Voce già presente: prezzo unitario aggiornato per '{descrizione}'!")
                    else:
                        st.success(f"Voce '{descrizione}' aggiunta al listino!")
                    st.rerun()
                else:
                    st.warning("Inserisci una descrizione.")

    if db["magazzino"]:
        st.subheader("Voci del Listino Prezzi")
        for idx, art in enumerate(db["magazzino"]):
            prz_u = float(art.get("prezzo_unitario", art.get("prezzo_vendita", 0.0)) or 0.0)
            with st.container(border=True):
                col_info, col_del = st.columns([5, 1], vertical_alignment="center")
                col_info.write(
                    f"**`{art.get('codice', '')}` — {art.get('descrizione', '')}**\n"
                    f"Prezzo unitario: **€ {prz_u:.2f}** | IVA: `{art.get('iva', 10)}%`"
                )
                with col_del:
                    pulsante_elimina_sicuro(
                        stato_key=f"mag_{idx}_{art.get('codice', '')}",
                        etichetta_avviso=f"Eliminare '{art.get('descrizione', '')}' dal listino?",
                        on_conferma=lambda i=idx: db["magazzino"].pop(i),
                        key_prefix=f"del_mag_{idx}"
                    )

# ==============================================================================
# 5. FATTURAZIONE VENDITA (ATTIVA)
# ==============================================================================
elif st.session_state.pagina_attiva == "fatture_attive":
    st.header("🧾 Fatturazione Vendita (Attiva)")

    tab1, tab2 = st.tabs(["➕ Nuova Fattura di Vendita", "📋 Registro Fatture Emesse & Stampa PDF / XML"])

    with tab1:
        if "righe_fattura_attiva" not in st.session_state:
            st.session_state.righe_fattura_attiva = []

        nuovo_cliente_fatt = st.toggle("🆕 Nuovo cliente (non ancora censito)", value=False, key="toggle_nuovo_cli_fatt")

        col1, col2, col3, col4 = st.columns(4)
        num_fatt = col1.text_input("Numero Fattura", value=f"{len(db['fatture_attive'])+1}/{str(datetime.now().year)[-2:]}")
        data_fatt = col2.date_input("Data Fattura", value=date.today())
        rif_offerta = col3.text_input("Riferimento Offerta", value="")
        scad_fatt = col4.date_input("Scadenza Pagamento", value=date.today() + timedelta(days=30))

        cliente_dati_fa = None
        aggiorna_anag_fa = False

        if nuovo_cliente_fatt:
            st.markdown("**Dati Nuovo Cliente Destinatario**")
            fc1, fc2 = st.columns(2)
            cli_nome_fa = fc1.text_input("Spettabile / Ragione Sociale*", key="fatt_new_nome")
            cli_ind_fa = fc1.text_input("Via e Civico", key="fatt_new_ind")
            cli_cap_fa = fc1.text_input("CAP (5 cifre)", key="fatt_new_cap")
            cli_citta_fa = fc1.text_input("Città", key="fatt_new_citta")

            cli_piva_fa = fc2.text_input("Codice Fiscale / Partita IVA", key="fatt_new_piva")
            cli_sdi_fa = fc2.text_input("Codice SDI (7 caratteri)", value="0000000", key="fatt_new_sdi")
            regolamento = fc2.text_input("Regolamento", value="rimessa diretta", key="fatt_new_pag")
            ritenuta_cli_default = True
            aggiorna_anag_fa = fc2.checkbox("Salva / Aggiorna in Anagrafica Clienti", value=True, key="fatt_new_salva_anag")

            cliente_dati_fa = {
                "nome": pulisci_testo(cli_nome_fa),
                "indirizzo": pulisci_testo(cli_ind_fa),
                "cap": pulisci_testo(cli_cap_fa),
                "citta": pulisci_testo(cli_citta_fa),
                "piva": re.sub(r"\s+", "", pulisci_testo(cli_piva_fa)).upper(),
                "sdi": pulisci_testo(cli_sdi_fa).upper() or "0000000",
                "pagamento": pulisci_testo(regolamento) or "rimessa diretta"
            }
        else:
            if not db["clienti"]:
                st.caption("Nessun cliente in anagrafica: attiva il toggle **Nuovo cliente** qui sopra oppure carica lo storico dalla Home.")
            else:
                c_cli, c_reg = st.columns([2, 1])
                nomi_clienti = [c["nome"] for c in db["clienti"]]
                cliente_scelto_nome = c_cli.selectbox("Spettabile Cliente", nomi_clienti)
                cliente_obj = next(c for c in db["clienti"] if c["nome"] == cliente_scelto_nome)
                regolamento = c_reg.text_input("Regolamento", value=cliente_obj.get("pagamento", "rimessa diretta"))
                ritenuta_cli_default = cliente_obj.get("ritenuta_4", True)

                cliente_dati_fa = {
                    "nome": cliente_obj.get("nome", ""),
                    "indirizzo": cliente_obj.get("indirizzo", ""),
                    "cap": cliente_obj.get("cap", ""),
                    "citta": cliente_obj.get("citta", ""),
                    "piva": cliente_obj.get("piva", ""),
                    "sdi": cliente_obj.get("sdi", "0000000"),
                    "pagamento": pulisci_testo(regolamento) or "rimessa diretta"
                }

        if cliente_dati_fa is not None:
            intestazione_corpo = st.text_input("Intestazione Corpo Descrizione", value="Vi rimettiamo regolare fattura per :")

            st.subheader("Aggiungi Righe Descrizione")
            c_art, c_qta, c_prz, c_iva = st.columns([3, 1, 1.5, 1])

            opzioni_mag = ["Inserimento Libero"] + [f"{m['codice']} - {m['descrizione']}" for m in db["magazzino"]]
            scelta_mag = c_art.selectbox("Voce da Listino Prezzi o Testo Libero", opzioni_mag)

            if scelta_mag != "Inserimento Libero":
                art_obj = next(m for m in db["magazzino"] if f"{m['codice']} - {m['descrizione']}" == scelta_mag)
                desc_riga = st.text_input("Testo riga descrizione", value=art_obj["descrizione"])
                prz_default = float(art_obj.get("prezzo_unitario", art_obj.get("prezzo_vendita", 0.0)) or 0.0)
                iva_default = int(art_obj.get("iva", 10) or 10)
            else:
                desc_riga = st.text_input("Testo riga descrizione (es. sostituzione cerniere del cancello civ 66)")
                prz_default = 0.0
                iva_default = 10

            qta_riga = c_qta.number_input("Q.tà (0 se solo testo)", min_value=0.0, value=0.0, step=1.0)
            prz_riga = c_prz.number_input("Importo Riga (EUR)", min_value=0.0, value=prz_default, step=10.0)
            iva_riga = c_iva.selectbox("Aliquota IVA %", [10, 22, 4, 0], index=[10, 22, 4, 0].index(iva_default))

            if st.button("➕ Aggiungi Riga"):
                if desc_riga:
                    st.session_state.righe_fattura_attiva.append({
                        "codice_mag": scelta_mag.split(" - ")[0] if scelta_mag != "Inserimento Libero" else None,
                        "descrizione": desc_riga,
                        "qta": qta_riga,
                        "prezzo": prz_riga,
                        "iva": iva_riga
                    })
                    st.rerun()

            if st.session_state.righe_fattura_attiva:
                df_righe = pd.DataFrame(st.session_state.righe_fattura_attiva)
                st.dataframe(df_righe[["qta", "descrizione", "prezzo", "iva"]], use_container_width=True, hide_index=True)

                if st.button("🗑️ Svuota Righe"):
                    st.session_state.righe_fattura_attiva = []
                    st.rerun()

                imp_4 = 0.0
                iva_4 = 0.0
                imp_std = 0.0
                iva_std = 0.0
                aliq_std = 10

                for r in st.session_state.righe_fattura_attiva:
                    molt = r["qta"] if r["qta"] > 0 else 1.0
                    val_riga = round(molt * r["prezzo"], 2)
                    if r["iva"] == 4:
                        imp_4 += val_riga
                        iva_4 += round(val_riga * 0.04, 2)
                    elif r["iva"] > 0:
                        aliq_std = r["iva"]
                        imp_std += val_riga
                        iva_std += round(val_riga * (r["iva"] / 100.0), 2)
                    else:
                        imp_std += val_riga

                imponibile_tot = round(imp_4 + imp_std, 2)
                applica_rit = st.checkbox("Applica Ritenuta d'Acconto 4% (- RIT 4%)", value=ritenuta_cli_default)
                rit_perc = 4.0 if applica_rit else 0.0
                rit_imp = round(imponibile_tot * 0.04, 2) if applica_rit else 0.0

                totale_doc = round(imponibile_tot + iva_4 + iva_std - rit_imp, 2)

                st.markdown(f"### Totale Netto Fattura: **€ {totale_doc:.2f}** (Imponibile: € {imponibile_tot:.2f} | IVA: € {iva_4+iva_std:.2f} | -RIT 4%: € {rit_imp:.2f})")

                col_p1, col_p2 = st.columns(2)
                note_fatt = col_p1.text_input("Dicitura finale nel corpo fattura", value="saldo")
                stato_pag = col_p2.selectbox("Stato Pagamento", ["Da Incassare", "Incassata"])

                if st.button("💾 Registra Fattura", type="primary"):
                    if not pulisci_testo(num_fatt):
                        st.error("Inserisci il Numero Fattura.")
                        st.stop()

                    if nuovo_cliente_fatt:
                        if not cliente_dati_fa["nome"]:
                            st.error("Inserisci la denominazione del Nuovo Cliente.")
                            st.stop()
                        ok1, e1 = valida_cap(cliente_dati_fa["cap"])
                        ok2, e2 = valida_cf_o_piva(cliente_dati_fa["piva"], obbligatorio=False)
                        ok3, e3 = valida_sdi(cliente_dati_fa["sdi"])
                        errori_cli = [m for ok, m in [(ok1, e1), (ok2, e2), (ok3, e3)] if not ok]
                        if errori_cli:
                            for err in errori_cli:
                                st.error(err)
                            st.stop()

                        if aggiorna_anag_fa:
                            piva_fa = cliente_dati_fa["piva"]
                            nome_fa = cliente_dati_fa["nome"]
                            cli_match = None
                            for c_item in db["clienti"]:
                                same_piva = bool(piva_fa and re.sub(r"\s+", "", pulisci_testo(c_item.get("piva", ""))).upper() == piva_fa)
                                same_nome = bool(nome_fa and pulisci_testo(c_item.get("nome", "")).lower() == nome_fa.lower())
                                if same_piva or same_nome:
                                    cli_match = c_item
                                    break

                            dati_cli_agg = {
                                "nome": nome_fa or (cli_match.get("nome", "") if cli_match else ""),
                                "indirizzo": cliente_dati_fa["indirizzo"] or (cli_match.get("indirizzo", "") if cli_match else ""),
                                "cap": cliente_dati_fa["cap"] or (cli_match.get("cap", "") if cli_match else ""),
                                "citta": cliente_dati_fa["citta"] or (cli_match.get("citta", "") if cli_match else ""),
                                "piva": piva_fa or (cli_match.get("piva", "") if cli_match else ""),
                                "sdi": cliente_dati_fa["sdi"] or (cli_match.get("sdi", "0000000") if cli_match else "0000000"),
                                "pagamento": cliente_dati_fa["pagamento"] or (cli_match.get("pagamento", "rimessa diretta") if cli_match else "rimessa diretta"),
                                "ritenuta_4": applica_rit
                            }

                            if cli_match is not None:
                                cli_match.update(dati_cli_agg)
                            else:
                                db["clienti"].append({
                                    "id": len(db["clienti"]) + 1,
                                    **dati_cli_agg
                                })

                    nuova_fatt = {
                        "numero": num_fatt,
                        "data": data_fatt.strftime("%d/%m/%Y"),
                        "scadenza": scad_fatt.strftime("%d/%m/%Y"),
                        "rif_offerta": rif_offerta,
                        "cliente_nome": cliente_dati_fa["nome"],
                        "cliente_indirizzo": cliente_dati_fa["indirizzo"],
                        "cliente_cap": cliente_dati_fa["cap"],
                        "cliente_citta": cliente_dati_fa["citta"],
                        "cliente_piva": cliente_dati_fa["piva"],
                        "cliente_sdi": cliente_dati_fa["sdi"],
                        "pagamento": cliente_dati_fa["pagamento"],
                        "intestazione_corpo": intestazione_corpo,
                        "righe": st.session_state.righe_fattura_attiva.copy(),
                        "imp_4": imp_4,
                        "iva_4": iva_4,
                        "imp_std": imp_std,
                        "aliq_std": aliq_std,
                        "iva_std": iva_std,
                        "rit_perc": rit_perc,
                        "rit_imp": rit_imp,
                        "totale": totale_doc,
                        "stato": stato_pag,
                        "note": note_fatt
                    }
                    db["fatture_attive"].append(nuova_fatt)

                    st.session_state.storico_caricato = True
                    st.session_state.righe_fattura_attiva = []
                    st.success(f"Fattura N. {num_fatt} registrata!")
                    st.rerun()

    with tab2:
        if db["fatture_attive"]:
            st.subheader("Elenco Fatture Attive")
            piva_file = re.sub(r"\D", "", pulisci_testo(db["ditta"].get("piva", ""))) or "00000000000"
            for idx, f in enumerate(db["fatture_attive"]):
                with st.container(border=True):
                    c_info, c_pdf, c_xml, c_del = st.columns([3.2, 1.35, 1.25, 0.9], vertical_alignment="center")
                    c_info.write(
                        f"**Fatt. {f.get('numero', '')}** — Cliente: **{f.get('cliente_nome', '')}**\n"
                        f"Data: `{f.get('data', '')}` | Scad.: `{f.get('scadenza', '')}`\n\n"
                        f"Totale: **€ {float(f.get('totale', 0.0)):.2f}** | Stato: `{f.get('stato', '')}`"
                    )
                    pdf_bytes = genera_pdf_documento("Fattura", f, db["ditta"])
                    c_pdf.download_button(
                        label="📄 PDF",
                        data=pdf_bytes,
                        file_name=f"Fattura_{str(f.get('numero', '')).replace('/', '_')}.pdf",
                        mime="application/pdf",
                        key=f"dl_fa_{idx}"
                    )
                    xml_bytes = genera_xml_fatturapa(f, db["ditta"])
                    prog_file = re.sub(r"[^A-Za-z0-9]", "", str(f.get("numero", ""))) or str(idx + 1)
                    c_xml.download_button(
                        label="🧾 XML",
                        data=xml_bytes,
                        file_name=f"IT{piva_file}_{prog_file}.xml",
                        mime="application/xml",
                        key=f"dl_xml_fa_{idx}"
                    )
                    with c_del:
                        univ_fa = f"{idx}_{f.get('numero', '')}_{f.get('data', '')}"
                        pulsante_elimina_sicuro(
                            stato_key=f"fa_{univ_fa}",
                            etichetta_avviso=f"Eliminare la fattura N. {f.get('numero', '')}?",
                            on_conferma=lambda i=idx: db["fatture_attive"].pop(i),
                            key_prefix=f"del_fa_{univ_fa}"
                        )

    st.divider()

    with st.expander("📥 Importa Storico XML / ZIP Fatture Attive", expanded=False):
        anno_attivo = st.session_state.get("anno_contabilita", str(datetime.now().year))
        st.info(f"Anno di contabilità selezionato in Home: **{anno_attivo}**")

        file_xml_att = st.file_uploader(
            "Carica file XML o ZIP storico Fatture Attive",
            type=["xml", "p7m", "zip"],
            accept_multiple_files=True,
            key="upload_xml_fatture_attive"
        )
        filtra_anno_att = st.checkbox(
            f"Importa solo fatture dell'anno {anno_attivo}",
            value=True,
            key="chk_filtro_anno_att"
        )
        aggiorna_cli_xml = st.checkbox(
            "Aggiorna / inserisci clienti mancanti in Anagrafica",
            value=True,
            key="chk_agg_cli_xml_att"
        )

        if file_xml_att and st.button("📥 Importa Storico XML Fatture Attive", type="primary", key="btn_import_xml_att"):
            importate = 0
            saltate_anno = 0
            duplicati = 0

            for up in file_xml_att:
                raw_bytes = up.getvalue()
                pacchetti = []
                if up.name.lower().endswith(".zip"):
                    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                        for member in zf.namelist():
                            if member.lower().endswith((".xml", ".p7m")) and not member.startswith("__MACOSX"):
                                pacchetti.append((member, zf.read(member)))
                else:
                    pacchetti.append((up.name, raw_bytes))

                for nome_doc, xml_data in pacchetti:
                    try:
                        fatt_parsed = parse_xml_fattura_attiva_bytes(xml_data, nome_doc)
                        if filtra_anno_att and str(fatt_parsed.get("anno_rif", "")) != str(anno_attivo):
                            saltate_anno += 1
                            continue

                        gia_presente = any(
                            str(f.get("numero", "")).strip() == str(fatt_parsed["numero"]).strip()
                            and str(f.get("data", "")).strip() == str(fatt_parsed["data"]).strip()
                            for f in db["fatture_attive"]
                        )
                        if gia_presente:
                            duplicati += 1
                            continue

                        db["fatture_attive"].append(fatt_parsed)
                        importate += 1

                        if aggiorna_cli_xml and fatt_parsed.get("cliente_nome"):
                            cli_esistente = next(
                                (c for c in db["clienti"]
                                 if (fatt_parsed.get("cliente_piva") and c.get("piva", "").upper() == fatt_parsed["cliente_piva"])
                                 or c.get("nome", "").lower() == fatt_parsed["cliente_nome"].lower()),
                                None
                            )
                            if cli_esistente is None:
                                db["clienti"].append({
                                    "id": len(db["clienti"]) + 1,
                                    "nome": fatt_parsed["cliente_nome"],
                                    "indirizzo": fatt_parsed["cliente_indirizzo"],
                                    "cap": fatt_parsed["cliente_cap"],
                                    "citta": fatt_parsed["cliente_citta"],
                                    "piva": fatt_parsed["cliente_piva"],
                                    "sdi": fatt_parsed["cliente_sdi"],
                                    "pagamento": fatt_parsed["pagamento"],
                                    "ritenuta_4": False
                                })
                    except Exception as e:
                        st.warning(f"Errore su {nome_doc}: {e}")

            st.session_state.storico_caricato = True
            st.success(
                f"Importate **{importate}** fatture attive | "
                f"Saltate per anno diverso: **{saltate_anno}** | "
                f"Duplicati ignorati: **{duplicati}**"
            )
            st.rerun()

# ==============================================================================
# 6. FATTURAZIONE ACQUISTI (PASSIVA)
# ==============================================================================
elif st.session_state.pagina_attiva == "fatture_passive":
    st.header("📥 Fatturazione Acquisti (Passiva)")

    with st.expander("📄 Importa Fatture Passive da file XML / ZIP (FatturaPA)", expanded=False):
        st.caption("Carica uno o più file `.xml` oppure un archivio `.zip` scaricato dal portale.")
        files_xml_fp = st.file_uploader(
            "Seleziona file XML o ZIP Fatture Passive",
            type=["xml", "zip"],
            accept_multiple_files=True,
            key="xml_fp_up"
        )

        def _strip_ns(tag):
            return tag.split("}", 1)[-1] if "}" in tag else tag

        def _trova_testo(elem, percorso_tag):
            curr = elem
            for t in percorso_tag:
                if curr is None:
                    return ""
                trovato = next((c for c in curr if _strip_ns(c.tag) == t), None)
                curr = trovato
            return pulisci_testo(curr.text) if (curr is not None and curr.text) else ""

        def _parse_data_xml(s_data):
            s = pulisci_testo(s_data)
            if not s:
                return date.today().strftime("%d/%m/%Y")
            for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
                try:
                    return datetime.strptime(s[:10], fmt).strftime("%d/%m/%Y")
                except ValueError:
                    pass
            return s

        def _estrai_fattura_da_xml_bytes(raw_bytes, nome_file=""):
            testo_xml = raw_bytes.decode("utf-8", errors="replace").lstrip("\ufeff").strip()
            root = ET.fromstring(testo_xml.encode("utf-8"))

            cedente = None
            corpi = []
            for el in root.iter():
                nome_tag = _strip_ns(el.tag)
                if nome_tag == "CedentePrestatore" and cedente is None:
                    cedente = el
                elif nome_tag == "FatturaElettronicaBody":
                    corpi.append(el)

            forn_nome = ""
            if cedente is not None:
                forn_nome = (
                    _trova_testo(cedente, ["DatiAnagrafici", "Anagrafica", "Denominazione"])
                    or " ".join([
                        _trova_testo(cedente, ["DatiAnagrafici", "Anagrafica", "Nome"]),
                        _trova_testo(cedente, ["DatiAnagrafici", "Anagrafica", "Cognome"])
                    ]).strip()
                )

            risultati = []
            for body in corpi:
                dati_gen = next((c for c in body if _strip_ns(c.tag) == "DatiGenerali"), None)
                dati_doc = next((c for c in dati_gen if _strip_ns(c.tag) == "DatiGeneraliDocumento"), None) if dati_gen is not None else None

                num_doc = _trova_testo(dati_doc, ["Numero"]) if dati_doc is not None else ""
                data_doc = _parse_data_xml(_trova_testo(dati_doc, ["Data"])) if dati_doc is not None else date.today().strftime("%d/%m/%Y")
                tot_doc_raw = _trova_testo(dati_doc, ["ImportoTotaleDocumento"]) if dati_doc is not None else ""

                scad_doc = (date.today() + timedelta(days=30)).strftime("%d/%m/%Y")
                for el in body.iter():
                    if _strip_ns(el.tag) == "DettaglioPagamento":
                        dt_scad = _trova_testo(el, ["DataScadenzaPagamento"])
                        if dt_scad:
                            scad_doc = _parse_data_xml(dt_scad)
                            break

                descrizioni = []
                for el in body.iter():
                    if _strip_ns(el.tag) == "DettaglioLinee":
                        d_riga = _trova_testo(el, ["Descrizione"])
                        if d_riga:
                            descrizioni.append(d_riga)
                desc_unica = " | ".join(descrizioni[:3]) if descrizioni else (f"Fattura XML {nome_file}" if nome_file else "Fattura XML")
                if len(desc_unica) > 180:
                    desc_unica = desc_unica[:177] + "..."

                imp_tot = 0.0
                iva_tot = 0.0
                trovato_riep = False
                for el in body.iter():
                    if _strip_ns(el.tag) == "DatiRiepilogo":
                        trovato_riep = True
                        imp_s = _trova_testo(el, ["ImponibileImporto"])
                        iva_s = _trova_testo(el, ["Imposta"])
                        try:
                            imp_tot += float(imp_s.replace(",", ".")) if imp_s else 0.0
                        except ValueError:
                            pass
                        try:
                            iva_tot += float(iva_s.replace(",", ".")) if iva_s else 0.0
                        except ValueError:
                            pass

                if not trovato_riep:
                    for el in body.iter():
                        if _strip_ns(el.tag) == "DettaglioLinee":
                            pt_s = _trova_testo(el, ["PrezzoTotale"])
                            al_s = _trova_testo(el, ["AliquotaIVA"])
                            try:
                                pt_v = float(pt_s.replace(",", ".")) if pt_s else 0.0
                                al_v = float(al_s.replace(",", ".")) if al_s else 0.0
                                imp_tot += pt_v
                                iva_tot += round(pt_v * (al_v / 100.0), 2)
                            except ValueError:
                                pass

                try:
                    tot_val = float(tot_doc_raw.replace(",", ".")) if tot_doc_raw else round(imp_tot + iva_tot, 2)
                except ValueError:
                    tot_val = round(imp_tot + iva_tot, 2)

                risultati.append({
                    "numero": num_doc or nome_file or "XML-DOC",
                    "data": data_doc,
                    "scadenza": scad_doc,
                    "fornitore": forn_nome or "Fornitore XML",
                    "descrizione": desc_unica,
                    "imponibile": round(imp_tot, 2),
                    "iva": round(iva_tot, 2),
                    "totale": round(tot_val, 2),
                    "stato": "Da Pagare"
                })
            return risultati

        if files_xml_fp and st.button("📥 Importa XML / ZIP Selezionati", key="btn_xml_fp", type="primary"):
            imp_ok, errori_xml = 0, []
            for up_f in files_xml_fp:
                nome_up = up_f.name
                raw_up = up_f.read()
                try:
                    if nome_up.lower().endswith(".zip"):
                        with zipfile.ZipFile(io.BytesIO(raw_up)) as zf:
                            for member in zf.namelist():
                                if member.lower().endswith(".xml") and not member.startswith("__MACOSX"):
                                    try:
                                        estratti = _estrai_fattura_da_xml_bytes(zf.read(member), member)
                                        for voce_fp in estratti:
                                            db["fatture_passive"].append(voce_fp)
                                            imp_ok += 1
                                    except Exception as e_m:
                                        errori_xml.append(f"{nome_up} -> {member}: {e_m}")
                    else:
                        estratti = _estrai_fattura_da_xml_bytes(raw_up, nome_up)
                        for voce_fp in estratti:
                            db["fatture_passive"].append(voce_fp)
                            imp_ok += 1
                except Exception as e_f:
                    errori_xml.append(f"{nome_up}: {e_f}")

            if imp_ok > 0:
                st.session_state.storico_caricato = True
            st.success(f"Fatture passive importate da XML/ZIP: {imp_ok}")
            if errori_xml:
                st.warning("Alcuni file non sono stati letti:\n- " + "\n- ".join(errori_xml))
            if imp_ok > 0:
                st.rerun()

    with st.expander("➕ Registra Nuova Fattura di Acquisto", expanded=False):
        if not db["fornitori"]:
            st.caption("Nessun fornitore in anagrafica: puoi caricare lo storico dalla Home o aggiungere un fornitore.")
        else:
            with st.form("form_acquisto", clear_on_submit=True):
                c1, c2, c3 = st.columns(3)
                num_doc = c1.text_input("Numero Fattura Fornitore*")
                data_doc = c2.date_input("Data Fattura", value=date.today())
                scad_doc = c3.date_input("Scadenza Pagamento", value=date.today() + timedelta(days=30))

                forn_scelto = st.selectbox("Fornitore", [f["nome"] for f in db["fornitori"]])
                descrizione = st.text_input("Descrizione Acquisto / Fornitura*")

                c4, c5, c6 = st.columns(3)
                imponibile = c4.number_input("Imponibile (EUR)", min_value=0.0, step=10.0)
                iva = c5.number_input("IVA (EUR)", min_value=0.0, step=2.0)
                stato = c6.selectbox("Stato Pagamento", ["Da Pagare", "Pagata"])

                if st.form_submit_button("💾 Registra Fattura Passiva"):
                    if num_doc and descrizione:
                        totale = round(imponibile + iva, 2)
                        db["fatture_passive"].append({
                            "numero": num_doc,
                            "data": data_doc.strftime("%d/%m/%Y"),
                            "scadenza": scad_doc.strftime("%d/%m/%Y"),
                            "fornitore": forn_scelto,
                            "descrizione": descrizione,
                            "imponibile": imponibile,
                            "iva": iva,
                            "totale": totale,
                            "stato": stato
                        })
                        st.session_state.storico_caricato = True
                        st.success("Fattura passiva registrata!")
                        st.rerun()
                    else:
                        st.warning("Compila numero documento e descrizione.")

    if db["fatture_passive"]:
        st.subheader("Registro Fatture Passive")
        for idx, fp in enumerate(db["fatture_passive"]):
            with st.container(border=True):
                col_info, col_del = st.columns([5, 1], vertical_alignment="center")
                col_info.write(
                    f"**Fatt. {fp.get('numero', '')}** — Fornitore: **{fp.get('fornitore', '')}** | {fp.get('descrizione', '')}\n"
                    f"Data: `{fp.get('data', '')}` | Scad.: `{fp.get('scadenza', '')}` | "
                    f"Totale: **€ {float(fp.get('totale', 0.0)):.2f}** | Stato: `{fp.get('stato', '')}`"
                )
                with col_del:
                    pulsante_elimina_sicuro(
                        stato_key=f"fp_{idx}_{fp.get('numero', '')}",
                        etichetta_avviso=f"Eliminare la fattura acquisto N. {fp.get('numero', '')}?",
                        on_conferma=lambda i=idx: db["fatture_passive"].pop(i),
                        key_prefix=f"del_fp_{idx}"
                    )

# ==============================================================================
# 7. SCADENZARIO
# ==============================================================================
elif st.session_state.pagina_attiva == "scadenzario":
    st.header("📅 Scadenzario Incassi e Pagamenti")

    incassi_aperti = [f for f in db["fatture_attive"] if f.get("stato") == "Da Incassare"]
    pagamenti_aperti = [f for f in db["fatture_passive"] if f.get("stato") == "Da Pagare"]

    tot_incassare = sum(float(f.get("totale", 0.0)) for f in incassi_aperti)
    tot_pagare = sum(float(f.get("totale", 0.0)) for f in pagamenti_aperti)
    saldo_previsto = tot_incassare - tot_pagare

    if st.session_state.storico_caricato or db["fatture_attive"] or db["fatture_passive"]:
        m1, m2, m3 = st.columns(3)
        m1.metric("🟢 Crediti da Incassare", f"€ {tot_incassare:.2f}")
        m2.metric("🔴 Debiti da Pagare", f"€ {tot_pagare:.2f}")
        m3.metric("⚖️ Saldo Netto Previsionale", f"€ {saldo_previsto:.2f}")

        st.divider()
        col_sx, col_dx = st.columns(2)

        with col_sx:
            st.subheader("🟢 Scadenze Clienti (Da Incassare)")
            for idx, f in enumerate(db["fatture_attive"]):
                if f.get("stato") == "Da Incassare":
                    with st.container(border=True):
                        st.write(f"**Fatt. {f.get('numero', '')}** - {f.get('cliente_nome', '')}")
                        st.write(f"Scadenza: `{f.get('scadenza', '')}` | Importo: **€ {float(f.get('totale', 0.0)):.2f}**")
                        b1, b2 = st.columns(2)
                        if b1.button("✅ Incassata", key=f"inc_{idx}"):
                            db["fatture_attive"][idx]["stato"] = "Incassata"
                            st.rerun()
                        if b2.button("🗑️ Elimina", key=f"del_sc_inc_{idx}"):
                            st.session_state.conferma_elimina = f"sc_inc_{idx}_{f.get('numero', '')}"
                            st.rerun()
                        if st.session_state.conferma_elimina == f"sc_inc_{idx}_{f.get('numero', '')}":
                            st.warning(f"⚠️ Eliminare la fattura {f.get('numero', '')}?")
                            k1, k2 = st.columns(2)
                            if k1.button("Conferma", key=f"sc_inc_ok_{idx}", type="primary"):
                                st.session_state.conferma_elimina = None
                                db["fatture_attive"].pop(idx)
                                st.rerun()
                            if k2.button("Annulla", key=f"sc_inc_no_{idx}"):
                                st.session_state.conferma_elimina = None
                                st.rerun()

        with col_dx:
            st.subheader("🔴 Scadenze Fornitori (Da Pagare)")
            for idx, f in enumerate(db["fatture_passive"]):
                if f.get("stato") == "Da Pagare":
                    with st.container(border=True):
                        st.write(f"**Fatt. {f.get('numero', '')}** - {f.get('fornitore', '')}")
                        st.write(f"Scadenza: `{f.get('scadenza', '')}` | Importo: **€ {float(f.get('totale', 0.0)):.2f}**")
                        b1, b2 = st.columns(2)
                        if b1.button("✅ Pagata", key=f"pag_{idx}"):
                            db["fatture_passive"][idx]["stato"] = "Pagata"
                            st.rerun()
                        if b2.button("🗑️ Elimina", key=f"del_sc_pag_{idx}"):
                            st.session_state.conferma_elimina = f"sc_pag_{idx}_{f.get('numero', '')}"
                            st.rerun()
                        if st.session_state.conferma_elimina == f"sc_pag_{idx}_{f.get('numero', '')}":
                            st.warning(f"⚠️ Eliminare la fattura {f.get('numero', '')}?")
                            k1, k2 = st.columns(2)
                            if k1.button("Conferma", key=f"sc_pag_ok_{idx}", type="primary"):
                                st.session_state.conferma_elimina = None
                                db["fatture_passive"].pop(idx)
                                st.rerun()
                            if k2.button("Annulla", key=f"sc_pag_no_{idx}"):
                                st.session_state.conferma_elimina = None
                                st.rerun()

# ==============================================================================
# 8. PREVENTIVI (FORM & PDF IN STILE LETTERA / OFFERTA + LISTINO IN LINEA)
# ==============================================================================
elif st.session_state.pagina_attiva == "preventivi":
    st.header("📝 Gestione Preventivi & Conversione in Fattura")

    if st.session_state.get("msg_conversione_prev"):
        st.info(st.session_state.msg_conversione_prev)
        st.session_state.msg_conversione_prev = ""

    SPEC_OFFERTA_DEFAULT = (
        "Lavorazioni metalli\n"
        "Serramenti e avvolgibili in pvc e alluminio\n"
        "Zanzariere di ogni tipo\n"
        "Grate di protezione\n"
        "Specializzati in sostituzione di tutti i tipi di serrature"
    )
    INTRO_OFFERTA_DEFAULT = (
        "A seguito della Vostra gradita richiesta, si invia la nostra migliore offerta per la fornitura e posa in opera di:"
    )
    NOTA_BENE_DEFAULT = (
        "NOTA BENE: tutti i materiali utilizzati per le lavorazioni sono prodotti di alta qualità per rendere l'opera finita a regola d'arte."
    )
    COND_IVA_DEFAULT = "I prezzi sono da intendersi con IVA esclusa. Trasporto e montaggio inclusi."
    SALUTI_OFFERTA_DEFAULT = (
        "In attesa di un Vostro riscontro alla presente, l'occasione è gradita per porgere distinti saluti"
    )

    with st.expander("📊 Importa Preventivi da file Excel (.xlsx / .xls)", expanded=False):
        st.caption("Colonne supportate: `numero` (o `offerta`), `data`, `validita` (o `scadenza`), `cliente_nome` (o `cliente`), `cliente_cap`, `cliente_piva` (o `cf`), `cliente_sdi`, `descrizione`, `imponibile`, `iva`, `totale`, `stato`.")
        file_xl_prev = st.file_uploader("Seleziona file Excel Preventivi", type=["xlsx", "xls"], key="xl_prev_up")
        if file_xl_prev is not None and st.button("📥 Importa Preventivi", key="btn_xl_prev", type="primary"):
            try:
                df_pr = pd.read_excel(file_xl_prev)
                df_pr.columns = [str(c).strip().lower().replace(" ", "_") for c in df_pr.columns]
                imp_ok, scartati = 0, []
                for idx_r, row in df_pr.iterrows():
                    num_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["numero", "offerta", "num_offerta"], ""))
                    cli_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["cliente_nome", "cliente", "destinatario"], ""))
                    if not num_r or not cli_r:
                        scartati.append(f"Riga {idx_r+2}: numero offerta o cliente mancante")
                        continue

                    cap_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["cliente_cap", "cap"], ""))
                    cf_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["cliente_piva", "piva", "cf", "codice_fiscale"], ""))
                    sdi_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["cliente_sdi", "sdi"], "")).upper()

                    ok1, e1 = valida_cap(cap_r)
                    ok2, e2 = valida_cf_o_piva(cf_r, obbligatorio=False)
                    ok3, e3 = valida_sdi(sdi_r)
                    if not (ok1 and ok2 and ok3):
                        motivo = "; ".join([m for ok, m in [(ok1, e1), (ok2, e2), (ok3, e3)] if not ok])
                        scartati.append(f"Riga {idx_r+2} (Offerta {num_r}): {motivo}")
                        continue

                    imp_r = float(pd.to_numeric(pick_excel_col(df_pr.columns, row, ["imponibile"], 0.0), errors="coerce") or 0.0)
                    iva_r = float(pd.to_numeric(pick_excel_col(df_pr.columns, row, ["iva"], 0.0), errors="coerce") or 0.0)
                    tot_raw = pick_excel_col(df_pr.columns, row, ["totale", "importo"], None)
                    tot_r = float(pd.to_numeric(tot_raw, errors="coerce")) if tot_raw is not None else round(imp_r + iva_r, 2)
                    if pd.isna(tot_r) or tot_r < 0:
                        scartati.append(f"Riga {idx_r+2} (Offerta {num_r}): importo non valido")
                        continue

                    desc_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["descrizione", "oggetto"], "Offerta / Preventivo")) or "Offerta / Preventivo"
                    data_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["data", "data_offerta"], date.today().strftime("%d/%m/%Y")))
                    scad_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["validita", "validità", "scadenza"], (date.today() + timedelta(days=15)).strftime("%d/%m/%Y")))
                    stato_r = pulisci_testo(pick_excel_col(df_pr.columns, row, ["stato"], "In Attesa")) or "In Attesa"

                    db["preventivi"].append({
                        "numero": num_r,
                        "data": data_r,
                        "scadenza": scad_r,
                        "rif_offerta": num_r,
                        "oggetto_offerta": f"Oggetto: Offerta n. {num_r}",
                        "luogo_data_citta": "Roma",
                        "specializzazioni_testo": SPEC_OFFERTA_DEFAULT,
                        "cliente_nome": cli_r,
                        "cliente_indirizzo": pulisci_testo(pick_excel_col(df_pr.columns, row, ["cliente_indirizzo", "indirizzo"], "")),
                        "cliente_cap": cap_r,
                        "cliente_citta": pulisci_testo(pick_excel_col(df_pr.columns, row, ["cliente_citta", "citta"], "")),
                        "cliente_telefono": pulisci_testo(pick_excel_col(df_pr.columns, row, ["cliente_telefono", "telefono", "cellulare"], "")),
                        "cliente_piva": cf_r.upper(),
                        "cliente_sdi": sdi_r,
                        "pagamento": pulisci_testo(pick_excel_col(df_pr.columns, row, ["pagamento", "regolamento"], "rimessa diretta")) or "rimessa diretta",
                        "intestazione_corpo": INTRO_OFFERTA_DEFAULT,
                        "righe": [{"codice_mag": None, "descrizione": desc_r, "qta": 1.0, "prezzo": imp_r if imp_r > 0 else tot_r, "iva": 10, "immagine_b64": ""}],
                        "imp_4": 0.0,
                        "iva_4": 0.0,
                        "imp_std": imp_r,
                        "aliq_std": 10,
                        "iva_std": iva_r,
                        "rit_perc": 0.0,
                        "rit_imp": 0.0,
                        "totale": round(tot_r, 2),
                        "stato": stato_r,
                        "nota_bene": NOTA_BENE_DEFAULT,
                        "condizione_iva": COND_IVA_DEFAULT,
                        "validita_giorni": 10,
                        "anticipo_perc": 40,
                        "saluti_testo": SALUTI_OFFERTA_DEFAULT,
                        "note": ""
                    })
                    imp_ok += 1

                if imp_ok > 0:
                    st.session_state.storico_caricato = True
                st.success(f"Preventivi importati: {imp_ok}")
                if scartati:
                    st.warning("Righe non importate per controlli di validità:\n- " + "\n- ".join(scartati))
                if imp_ok > 0:
                    st.rerun()
            except Exception as e:
                st.error(f"Errore lettura Excel preventivi: {e}")

    tab_p1, tab_p2 = st.tabs(["➕ Nuovo Preventivo (Offerta)", "📂 Archivio Preventivi & Conversione"])

    with tab_p1:
        if "righe_preventivo" not in st.session_state:
            st.session_state.righe_preventivo = []

        nuovo_cliente_prev = st.toggle("🆕 Nuovo cliente (non ancora censito)", value=False, key="toggle_nuovo_cli_prev")

        c1, c2, c3, c4 = st.columns(4)
        num_prev = c1.text_input("Numero Offerta", value=f"203/{str(datetime.now().year)[-2:]}" if len(db["preventivi"]) == 0 else f"{len(db['preventivi'])+1}/{str(datetime.now().year)[-2:]}")
        citta_prev = c2.text_input("Città data offerta", value="Roma")
        data_prev = c3.date_input("Data Offerta", value=date.today())
        validita_prev = c4.date_input("Valido fino al", value=date.today() + timedelta(days=10))

        oggetto_prev = st.text_input("Oggetto offerta", value=f"Oggetto: Offerta n. {num_prev}")

        salva_in_anagrafica = False
        cliente_dati = None

        if nuovo_cliente_prev:
            st.markdown("**Spettabile (Nuovo Destinatario)**")
            nc1, nc2 = st.columns(2)
            cli_nome_new = nc1.text_input("Spettabile / Nominativo*", key="prev_new_nome")
            cli_ind_new = nc1.text_input("Via / Indirizzo (es. Via delle Mandragore 22 int. 3)", key="prev_new_ind")
            cli_tel_new = nc1.text_input("Telefono / Cellulare (es. 333/6009081)", key="prev_new_tel")
            cli_cap_new = nc1.text_input("CAP (5 cifre)", key="prev_new_cap")
            cli_citta_new = nc1.text_input("Città", key="prev_new_citta")

            cli_piva_new = nc2.text_input("Codice Fiscale / Partita IVA", key="prev_new_piva")
            cli_sdi_new = nc2.text_input("Codice SDI (7 caratteri)", value="0000000", key="prev_new_sdi")
            cli_pag_new = nc2.text_input("Regolamento", value="rimessa diretta", key="prev_new_pag")
            salva_in_anagrafica = nc2.checkbox("Salva anche in Anagrafica Clienti", value=False, key="prev_new_salva_anag")

            cliente_dati = {
                "nome": pulisci_testo(cli_nome_new),
                "indirizzo": pulisci_testo(cli_ind_new),
                "telefono": pulisci_testo(cli_tel_new),
                "cap": pulisci_testo(cli_cap_new),
                "citta": pulisci_testo(cli_citta_new),
                "piva": re.sub(r"\s+", "", pulisci_testo(cli_piva_new)).upper(),
                "sdi": pulisci_testo(cli_sdi_new).upper() or "0000000",
                "pagamento": pulisci_testo(cli_pag_new) or "rimessa diretta"
            }
        else:
            if not db["clienti"]:
                st.caption("Nessun cliente in anagrafica: attiva il toggle **Nuovo cliente** qui sopra oppure carica lo storico dalla Home.")
            else:
                cc_sel, cc_tel = st.columns([2, 1])
                cliente_prev_nome = cc_sel.selectbox("Spettabile Cliente", [c["nome"] for c in db["clienti"]], key="prev_cli")
                cliente_prev_obj = next(c for c in db["clienti"] if c["nome"] == cliente_prev_nome)
                tel_cli_prev = cc_tel.text_input("Telefono / Cellulare in offerta", value=str(cliente_prev_obj.get("telefono", "")), key="prev_cli_tel")
                cliente_dati = {
                    "nome": cliente_prev_obj.get("nome", ""),
                    "indirizzo": cliente_prev_obj.get("indirizzo", ""),
                    "telefono": pulisci_testo(tel_cli_prev),
                    "cap": cliente_prev_obj.get("cap", ""),
                    "citta": cliente_prev_obj.get("citta", ""),
                    "piva": cliente_prev_obj.get("piva", ""),
                    "sdi": cliente_prev_obj.get("sdi", "0000000"),
                    "pagamento": cliente_prev_obj.get("pagamento", "rimessa diretta")
                }

        if cliente_dati is not None:
            intestazione_offerta = st.text_input("Testo introduttivo offerta", value=INTRO_OFFERTA_DEFAULT)

            with st.expander("🛠️ Intestazione Specializzazioni (centrale in alto)", expanded=False):
                spec_offerta_val = st.text_area("Righe specializzazioni", value=SPEC_OFFERTA_DEFAULT, height=110)

            st.markdown("**Voci di Offerta (listino in linea: prezzo unitario × quantità)**")
            opzioni_listino_prev = ["Inserimento Libero"] + [
                f"{m.get('codice', '')} - {m.get('descrizione', '')} (€ {float(m.get('prezzo_unitario', m.get('prezzo_vendita', 0.0)) or 0.0):.2f}/pz)"
                for m in db["magazzino"]
            ]
            scelta_listino_prev = st.selectbox("💲 Seleziona voce dal Listino Prezzi (in linea)", opzioni_listino_prev, key="sel_listino_prev")

            if scelta_listino_prev != "Inserimento Libero":
                idx_lst = opzioni_listino_prev.index(scelta_listino_prev) - 1
                art_lst = db["magazzino"][idx_lst]
                desc_def_p = str(art_lst.get("descrizione", ""))
                prz_def_p = float(art_lst.get("prezzo_unitario", art_lst.get("prezzo_vendita", 0.0)) or 0.0)
                iva_def_p = int(art_lst.get("iva", 10) or 10)
                cod_mag_p = art_lst.get("codice")
            else:
                desc_def_p = ""
                prz_def_p = 0.0
                iva_def_p = 10
                cod_mag_p = None

            cp1, cp2, cp3 = st.columns([3.5, 1.3, 1.7])
            desc_p = cp1.text_area(
                "Descrizione voce / fornitura e posa in opera",
                value=desc_def_p,
                height=85,
                placeholder="Es. sportello in alluminio a due ante ciechi, mis. b 2.20 x h 1.50..."
            )
            qta_p = cp2.number_input("Quantità", min_value=0.0, value=1.0, step=1.0, key="pqta")
            prz_p = cp2.number_input("Prezzo unitario (€)", min_value=0.0, value=prz_def_p, step=10.0, key="pprz")
            iva_opz_p = [10, 22, 4, 0]
            iva_p = cp2.selectbox("IVA %", iva_opz_p, index=iva_opz_p.index(iva_def_p) if iva_def_p in iva_opz_p else 0, key="piva")
            img_voce_up = cp3.file_uploader("Foto voce (opzionale)", type=["png", "jpg", "jpeg"], key="p_img_up")

            tot_riga_anteprima = round((qta_p if qta_p > 0 else 1.0) * prz_p, 2)
            st.caption(f"Totale riga calcolato: **{fmt_eur_offerta(tot_riga_anteprima)}** ({qta_p:g} × € {prz_p:.2f})")

            if st.button("➕ Aggiungi Voce all'Offerta"):
                if pulisci_testo(desc_p):
                    img_b64_voce = ""
                    if img_voce_up is not None:
                        img_b64_voce = base64.b64encode(img_voce_up.getvalue()).decode("utf-8")
                    st.session_state.righe_preventivo.append({
                        "codice_mag": cod_mag_p,
                        "descrizione": pulisci_testo(desc_p),
                        "qta": qta_p,
                        "prezzo": prz_p,
                        "iva": iva_p,
                        "immagine_b64": img_b64_voce
                    })
                    st.rerun()
                else:
                    st.warning("Inserisci la descrizione della voce di offerta.")

            if st.session_state.righe_preventivo:
                for r_idx, r_v in enumerate(st.session_state.righe_preventivo):
                    with st.container(border=True):
                        rc_img, rc_txt, rc_imp, rc_del = st.columns([1, 4, 1.7, 0.8], vertical_alignment="center")
                        if r_v.get("immagine_b64"):
                            rc_img.image(base64.b64decode(r_v["immagine_b64"]), width=80)
                        else:
                            rc_img.caption("Nessuna foto")
                        q_r = float(r_v.get("qta", 0.0) or 0.0)
                        p_r = float(r_v.get("prezzo", 0.0) or 0.0)
                        rc_txt.write(f"{r_v.get('descrizione', '')}\n\n`Q.tà: {q_r:g}` | `Prezzo unit.: € {p_r:.2f}`")
                        molt_v = q_r if q_r > 0 else 1.0
                        tot_v = round(molt_v * p_r, 2)
                        rc_imp.write(f"**{fmt_eur_offerta(tot_v)}**")
                        if rc_del.button("✖", key=f"rem_rp_{r_idx}"):
                            st.session_state.righe_preventivo.pop(r_idx)
                            st.rerun()

                imp_std_p = round(sum((r["qta"] if r["qta"] > 0 else 1.0) * r["prezzo"] for r in st.session_state.righe_preventivo), 2)
                iva_std_p = round(sum(((r["qta"] if r["qta"] > 0 else 1.0) * r["prezzo"]) * (r["iva"] / 100.0) for r in st.session_state.righe_preventivo), 2)
                tot_p = round(imp_std_p + iva_std_p, 2)

                st.markdown(f"### Totale Imponibile Offerta: **{fmt_eur_offerta(imp_std_p)}** (con IVA stimata: **€ {tot_p:.2f}**)")

                nota_bene_p = st.text_input("Nota bene materiali / posa in opera", value=NOTA_BENE_DEFAULT)
                cond_iva_p = st.text_input("Condizione IVA / trasporto / montaggio", value=COND_IVA_DEFAULT)
                vc1, vc2 = st.columns(2)
                validita_gg_p = vc1.number_input("Validità offerta (giorni)", min_value=1, max_value=365, value=10, step=1)
                anticipo_perc_p = vc2.number_input("Anticipo all'accettazione (%)", min_value=0, max_value=100, value=40, step=5)
                saluti_p = st.text_input("Saluti finali", value=SALUTI_OFFERTA_DEFAULT)
                note_p = st.text_input("Note aggiuntive opzionali", value="")

                if st.button("💾 Salva Preventivo", type="primary"):
                    if not pulisci_testo(num_prev):
                        st.error("Inserisci il Numero Offerta.")
                        st.stop()

                    if nuovo_cliente_prev:
                        if not cliente_dati["nome"]:
                            st.error("Inserisci Spettabile / Nominativo del Nuovo Cliente.")
                            st.stop()
                        ok1, e1 = valida_cap(cliente_dati["cap"])
                        ok2, e2 = valida_cf_o_piva(cliente_dati["piva"], obbligatorio=False)
                        ok3, e3 = valida_sdi(cliente_dati["sdi"])
                        errori_cli = [m for ok, m in [(ok1, e1), (ok2, e2), (ok3, e3)] if not ok]
                        if errori_cli:
                            for err in errori_cli:
                                st.error(err)
                            st.stop()

                        if salva_in_anagrafica:
                            gia_presente = any(
                                str(c.get("nome", "")).strip().lower() == cliente_dati["nome"].lower()
                                for c in db["clienti"]
                            )
                            if not gia_presente:
                                db["clienti"].append({
                                    "id": len(db["clienti"]) + 1,
                                    "nome": cliente_dati["nome"],
                                    "indirizzo": cliente_dati["indirizzo"],
                                    "telefono": cliente_dati["telefono"],
                                    "cap": cliente_dati["cap"],
                                    "citta": cliente_dati["citta"],
                                    "piva": cliente_dati["piva"],
                                    "sdi": cliente_dati["sdi"],
                                    "pagamento": cliente_dati["pagamento"],
                                    "ritenuta_4": True
                                })

                    db["preventivi"].append({
                        "numero": num_prev,
                        "data": data_prev.strftime("%d/%m/%Y"),
                        "scadenza": validita_prev.strftime("%d/%m/%Y"),
                        "rif_offerta": num_prev,
                        "oggetto_offerta": oggetto_prev,
                        "luogo_data_citta": pulisci_testo(citta_prev) or "Roma",
                        "specializzazioni_testo": spec_offerta_val,
                        "cliente_nome": cliente_dati["nome"],
                        "cliente_indirizzo": cliente_dati["indirizzo"],
                        "cliente_telefono": cliente_dati["telefono"],
                        "cliente_cap": cliente_dati["cap"],
                        "cliente_citta": cliente_dati["citta"],
                        "cliente_piva": cliente_dati["piva"],
                        "cliente_sdi": cliente_dati["sdi"],
                        "pagamento": cliente_dati["pagamento"],
                        "intestazione_corpo": intestazione_offerta,
                        "righe": [dict(r) for r in st.session_state.righe_preventivo],
                        "imp_4": 0.0,
                        "iva_4": 0.0,
                        "imp_std": imp_std_p,
                        "aliq_std": 10,
                        "iva_std": iva_std_p,
                        "rit_perc": 0.0,
                        "rit_imp": 0.0,
                        "totale": imp_std_p,
                        "stato": "In Attesa",
                        "nota_bene": nota_bene_p,
                        "condizione_iva": cond_iva_p,
                        "validita_giorni": int(validita_gg_p),
                        "anticipo_perc": int(anticipo_perc_p),
                        "saluti_testo": saluti_p,
                        "note": note_p
                    })
                    st.session_state.storico_caricato = True
                    st.session_state.righe_preventivo = []
                    st.success(f"Offerta {num_prev} salvata!")
                    st.rerun()

    with tab_p2:
        if "prev_in_modifica" not in st.session_state:
            st.session_state.prev_in_modifica = None
        if "righe_edit_prev" not in st.session_state:
            st.session_state.righe_edit_prev = []

        if db["preventivi"]:
            for idx, p in enumerate(db["preventivi"]):
                univ_prev = f"{idx}_{p.get('numero', '')}_{p.get('data', '')}"
                with st.container(border=True):
                    c_info, c_act1, c_act2, c_act3, c_del = st.columns([2.7, 1.15, 1.15, 1.25, 0.9], vertical_alignment="center")
                    c_info.write(f"**Offerta {p.get('numero', '')}** | Spett.: **{p.get('cliente_nome', '')}** | Data: {p.get('data', '')}")
                    c_info.write(f"Importo: **{fmt_eur_offerta(p.get('totale', 0.0))}** | Stato: `{p.get('stato', '')}`")

                    pdf_prev = genera_pdf_documento("Preventivo", p, db["ditta"])
                    c_act1.download_button(
                        label="📄 PDF",
                        data=pdf_prev,
                        file_name=f"Preventivo_{str(p.get('numero', '')).replace('/', '_')}.pdf",
                        mime="application/pdf",
                        key=f"dl_prev_{idx}"
                    )

                    if c_act2.button("✏️ Modifica", key=f"edit_prev_{idx}"):
                        if st.session_state.prev_in_modifica == idx:
                            st.session_state.prev_in_modifica = None
                            st.session_state.righe_edit_prev = []
                        else:
                            st.session_state.prev_in_modifica = idx
                            st.session_state.righe_edit_prev = [
                                dict(r) for r in (p.get("righe") or [])
                            ]
                        st.rerun()

                    if p.get("stato") != "Fatturato":
                        if c_act3.button("🔄 Converti in fattura", key=f"conv_{idx}"):
                            ok1, e1 = valida_cap(p.get("cliente_cap", ""))
                            ok2, e2 = valida_cf_o_piva(p.get("cliente_piva", ""), obbligatorio=False)
                            ok3, e3 = valida_sdi(p.get("cliente_sdi", ""))
                            errori_conv = [m for ok, m in [(ok1, e1), (ok2, e2), (ok3, e3)] if not ok]
                            if errori_conv:
                                for err in errori_conv:
                                    st.error(err)
                                st.stop()

                            nome_cli_p = pulisci_testo(p.get("cliente_nome", ""))
                            piva_cli_p = re.sub(r"\s+", "", pulisci_testo(p.get("cliente_piva", ""))).upper()
                            cli_match = None
                            for c_item in db["clienti"]:
                                same_piva = bool(piva_cli_p and re.sub(r"\s+", "", pulisci_testo(c_item.get("piva", ""))).upper() == piva_cli_p)
                                same_nome = bool(nome_cli_p and pulisci_testo(c_item.get("nome", "")).lower() == nome_cli_p.lower())
                                if same_piva or same_nome:
                                    cli_match = c_item
                                    break

                            dati_cli_agg = {
                                "nome": nome_cli_p or (cli_match.get("nome", "") if cli_match else ""),
                                "indirizzo": pulisci_testo(p.get("cliente_indirizzo", "")) or (cli_match.get("indirizzo", "") if cli_match else ""),
                                "telefono": pulisci_testo(p.get("cliente_telefono", "")) or (cli_match.get("telefono", "") if cli_match else ""),
                                "cap": pulisci_testo(p.get("cliente_cap", "")) or (cli_match.get("cap", "") if cli_match else ""),
                                "citta": pulisci_testo(p.get("cliente_citta", "")) or (cli_match.get("citta", "") if cli_match else ""),
                                "piva": piva_cli_p or (cli_match.get("piva", "") if cli_match else ""),
                                "sdi": pulisci_testo(p.get("cliente_sdi", "")).upper() or (cli_match.get("sdi", "0000000") if cli_match else "0000000"),
                                "pagamento": pulisci_testo(p.get("pagamento", "")) or (cli_match.get("pagamento", "rimessa diretta") if cli_match else "rimessa diretta"),
                            }

                            if cli_match is not None:
                                cli_match.update(dati_cli_agg)
                            elif dati_cli_agg["nome"]:
                                db["clienti"].append({
                                    "id": len(db["clienti"]) + 1,
                                    **dati_cli_agg,
                                    "ritenuta_4": True
                                })

                            nuovo_num_fatt = f"{len(db['fatture_attive'])+1}/{str(datetime.now().year)[-2:]}"
                            nuova_fatt_da_prev = p.copy()
                            nuova_fatt_da_prev["numero"] = nuovo_num_fatt
                            nuova_fatt_da_prev["rif_offerta"] = p.get("numero", "")
                            nuova_fatt_da_prev["data"] = date.today().strftime("%d/%m/%Y")
                            nuova_fatt_da_prev["scadenza"] = (date.today() + timedelta(days=30)).strftime("%d/%m/%Y")
                            nuova_fatt_da_prev["intestazione_corpo"] = "Vi rimettiamo regolare fattura per :"
                            nuova_fatt_da_prev["note"] = "saldo"
                            nuova_fatt_da_prev["stato"] = "Da Incassare"
                            db["fatture_attive"].append(nuova_fatt_da_prev)
                            db["preventivi"][idx]["stato"] = "Fatturato"
                            st.session_state.storico_caricato = True
                            num_prev_conv = p.get("numero", "")
                            st.session_state.msg_conversione_prev = (
                                f"ℹ️ Il preventivo numero {num_prev_conv} è stato convertito nella fattura numero {nuovo_num_fatt}."
                            )
                            st.rerun()

                    with c_del:
                        pulsante_elimina_sicuro(
                            stato_key=f"prev_{univ_prev}",
                            etichetta_avviso=f"Eliminare il preventivo N. {p.get('numero', '')}?",
                            on_conferma=lambda i=idx: db["preventivi"].pop(i),
                            key_prefix=f"del_prev_{univ_prev}"
                        )

                    # --- FORM DI MODIFICA PREVENTIVO SELEZIONATO ---
                    if st.session_state.prev_in_modifica == idx:
                        st.markdown("---")
                        st.markdown(f"#### ✏️ Modifica Offerta {p.get('numero', '')}")

                        em1, em2, em3, em4 = st.columns(4)
                        e_num = em1.text_input("Numero Offerta", value=str(p.get("numero", "")), key=f"ed_p_num_{idx}")
                        e_citta_doc = em2.text_input("Città data offerta", value=str(p.get("luogo_data_citta", "Roma")), key=f"ed_p_lc_{idx}")
                        e_data = em3.text_input("Data Offerta (gg/mm/aaaa)", value=str(p.get("data", "")), key=f"ed_p_data_{idx}")
                        e_scad = em4.text_input("Valido fino al (gg/mm/aaaa)", value=str(p.get("scadenza", "")), key=f"ed_p_scad_{idx}")

                        e_ogg = st.text_input("Oggetto offerta", value=str(p.get("oggetto_offerta", f"Oggetto: Offerta n. {p.get('numero', '')}")), key=f"ed_p_ogg_{idx}")
                        e_intro = st.text_input("Testo introduttivo offerta", value=str(p.get("intestazione_corpo", INTRO_OFFERTA_DEFAULT)), key=f"ed_p_intro_{idx}")

                        ec1, ec2 = st.columns(2)
                        e_cli = ec1.text_input("Spettabile / Nominativo*", value=str(p.get("cliente_nome", "")), key=f"ed_p_cli_{idx}")
                        e_ind = ec1.text_input("Via / Indirizzo", value=str(p.get("cliente_indirizzo", "")), key=f"ed_p_ind_{idx}")
                        e_tel = ec1.text_input("Telefono / Cellulare", value=str(p.get("cliente_telefono", "")), key=f"ed_p_tel_{idx}")
                        e_cap = ec1.text_input("CAP (5 cifre)", value=str(p.get("cliente_cap", "")), key=f"ed_p_cap_{idx}")
                        e_citta = ec1.text_input("Città", value=str(p.get("cliente_citta", "")), key=f"ed_p_citta_{idx}")

                        e_piva = ec2.text_input("Codice Fiscale / P.IVA", value=str(p.get("cliente_piva", "")), key=f"ed_p_piva_{idx}")
                        e_sdi = ec2.text_input("Codice SDI", value=str(p.get("cliente_sdi", "")), key=f"ed_p_sdi_{idx}")
                        e_pag = ec2.text_input("Regolamento", value=str(p.get("pagamento", "rimessa diretta")), key=f"ed_p_pag_{idx}")
                        stati_opz = ["In Attesa", "Accettato", "Rifiutato", "Fatturato"]
                        stato_curr = p.get("stato", "In Attesa")
                        idx_stato = stati_opz.index(stato_curr) if stato_curr in stati_opz else 0
                        e_stato = ec2.selectbox("Stato Preventivo", stati_opz, index=idx_stato, key=f"ed_p_stato_{idx}")

                        st.markdown("**Voci dell'Offerta**")
                        for r_i, r_item in enumerate(st.session_state.righe_edit_prev):
                            er1, er2, er3, er4, er5 = st.columns([3.2, 1.0, 1.4, 1.0, 0.7], vertical_alignment="bottom")
                            desc_v = er1.text_area("Descrizione", value=str(r_item.get("descrizione", "")), height=70, key=f"ed_r_desc_{idx}_{r_i}")
                            qta_v = er2.number_input("Q.tà", min_value=0.0, value=float(r_item.get("qta", 0.0) or 0.0), step=1.0, key=f"ed_r_qta_{idx}_{r_i}")
                            prz_v = er3.number_input("Prezzo unit. (€)", min_value=0.0, value=float(r_item.get("prezzo", 0.0) or 0.0), step=10.0, key=f"ed_r_prz_{idx}_{r_i}")
                            iva_opz = [10, 22, 4, 0]
                            iva_curr = int(r_item.get("iva", 10) or 10)
                            iva_v = er4.selectbox("IVA %", iva_opz, index=iva_opz.index(iva_curr) if iva_curr in iva_opz else 0, key=f"ed_r_iva_{idx}_{r_i}")
                            if er5.button("✖", key=f"ed_r_del_{idx}_{r_i}", help="Rimuovi riga"):
                                st.session_state.righe_edit_prev.pop(r_i)
                                st.rerun()

                            img_v_up = st.file_uploader("Sostituisci foto voce (opzionale)", type=["png", "jpg", "jpeg"], key=f"ed_r_img_{idx}_{r_i}")
                            img_v_b64 = r_item.get("immagine_b64", "")
                            if img_v_up is not None:
                                img_v_b64 = base64.b64encode(img_v_up.getvalue()).decode("utf-8")

                            st.session_state.righe_edit_prev[r_i] = {
                                "codice_mag": r_item.get("codice_mag"),
                                "descrizione": desc_v,
                                "qta": qta_v,
                                "prezzo": prz_v,
                                "iva": iva_v,
                                "immagine_b64": img_v_b64
                            }

                        with st.expander("➕ Aggiungi nuova voce a questa offerta (dal Listino o libera)", expanded=False):
                            opz_lst_ed = ["Inserimento Libero"] + [
                                f"{m.get('codice', '')} - {m.get('descrizione', '')} (€ {float(m.get('prezzo_unitario', m.get('prezzo_vendita', 0.0)) or 0.0):.2f}/pz)"
                                for m in db["magazzino"]
                            ]
                            sel_lst_ed = st.selectbox("💲 Voce da Listino Prezzi", opz_lst_ed, key=f"add_ed_lst_{idx}")
                            if sel_lst_ed != "Inserimento Libero":
                                a_ed = db["magazzino"][opz_lst_ed.index(sel_lst_ed) - 1]
                                d_def_ed = str(a_ed.get("descrizione", ""))
                                p_def_ed = float(a_ed.get("prezzo_unitario", a_ed.get("prezzo_vendita", 0.0)) or 0.0)
                                i_def_ed = int(a_ed.get("iva", 10) or 10)
                            else:
                                d_def_ed = ""
                                p_def_ed = 0.0
                                i_def_ed = 10

                            na1, na2, na3, na4 = st.columns([3, 1, 1.5, 1])
                            nd_desc = na1.text_area("Nuova descrizione voce", value=d_def_ed, height=70, key=f"add_ed_desc_{idx}")
                            nd_qta = na2.number_input("Q.tà", min_value=0.0, value=1.0, step=1.0, key=f"add_ed_qta_{idx}")
                            nd_prz = na3.number_input("Prezzo unit. (€)", min_value=0.0, value=p_def_ed, step=10.0, key=f"add_ed_prz_{idx}")
                            iva_opz_ed = [10, 22, 4, 0]
                            nd_iva = na4.selectbox("IVA %", iva_opz_ed, index=iva_opz_ed.index(i_def_ed) if i_def_ed in iva_opz_ed else 0, key=f"add_ed_iva_{idx}")
                            nd_img = st.file_uploader("Foto nuova voce (opzionale)", type=["png", "jpg", "jpeg"], key=f"add_ed_img_{idx}")
                            if st.button("➕ Inserisci Voce", key=f"btn_add_ed_voce_{idx}"):
                                if pulisci_testo(nd_desc):
                                    nd_img_b64 = base64.b64encode(nd_img.getvalue()).decode("utf-8") if nd_img is not None else ""
                                    st.session_state.righe_edit_prev.append({
                                        "codice_mag": None,
                                        "descrizione": pulisci_testo(nd_desc),
                                        "qta": nd_qta,
                                        "prezzo": nd_prz,
                                        "iva": nd_iva,
                                        "immagine_b64": nd_img_b64
                                    })
                                    st.rerun()
                                else:
                                    st.warning("Inserisci una descrizione per la nuova voce.")

                        imp_4_e = 0.0
                        iva_4_e = 0.0
                        imp_std_e = 0.0
                        iva_std_e = 0.0
                        aliq_std_e = int(p.get("aliq_std", 10) or 10)

                        for r_calc in st.session_state.righe_edit_prev:
                            molt_e = r_calc["qta"] if r_calc["qta"] > 0 else 1.0
                            val_e = round(molt_e * r_calc["prezzo"], 2)
                            if r_calc["iva"] == 4:
                                imp_4_e += val_e
                                iva_4_e += round(val_e * 0.04, 2)
                            elif r_calc["iva"] > 0:
                                aliq_std_e = r_calc["iva"]
                                imp_std_e += val_e
                                iva_std_e += round(val_e * (r_calc["iva"] / 100.0), 2)
                            else:
                                imp_std_e += val_e

                        tot_imp_e = round(imp_4_e + imp_std_e, 2)
                        e_nota_bene = st.text_input("Nota bene", value=str(p.get("nota_bene", NOTA_BENE_DEFAULT)), key=f"ed_p_nb_{idx}")
                        e_cond_iva = st.text_input("Condizione IVA / trasporto / montaggio", value=str(p.get("condizione_iva", COND_IVA_DEFAULT)), key=f"ed_p_civa_{idx}")
                        ev1, ev2 = st.columns(2)
                        e_val_gg = ev1.number_input("Validità (giorni)", min_value=1, max_value=365, value=int(p.get("validita_giorni", 10) or 10), step=1, key=f"ed_p_val_{idx}")
                        e_ant_p = ev2.number_input("Anticipo (%)", min_value=0, max_value=100, value=int(p.get("anticipo_perc", 40) or 40), step=5, key=f"ed_p_ant_{idx}")
                        e_saluti = st.text_input("Saluti finali", value=str(p.get("saluti_testo", SALUTI_OFFERTA_DEFAULT)), key=f"ed_p_sal_{idx}")
                        e_note = st.text_input("Note aggiuntive", value=str(p.get("note", "")), key=f"ed_p_note_{idx}")
                        st.markdown(f"**Nuovo Importo Offerta: {fmt_eur_offerta(tot_imp_e)}**")

                        bs1, bs2 = st.columns([1.4, 1])
                        if bs1.button("💾 Salva Modifiche Preventivo", type="primary", key=f"save_ed_prev_{idx}"):
                            if not pulisci_testo(e_num) or not pulisci_testo(e_cli):
                                st.error("Numero offerta e destinatario sono obbligatori.")
                                st.stop()

                            ok1, e1 = valida_cap(e_cap)
                            ok2, e2 = valida_cf_o_piva(e_piva, obbligatorio=False)
                            ok3, e3 = valida_sdi(e_sdi)
                            errori_ed = [m for ok, m in [(ok1, e1), (ok2, e2), (ok3, e3)] if not ok]
                            if errori_ed:
                                for err in errori_ed:
                                    st.error(err)
                                st.stop()

                            db["preventivi"][idx].update({
                                "numero": pulisci_testo(e_num),
                                "luogo_data_citta": pulisci_testo(e_citta_doc) or "Roma",
                                "data": pulisci_testo(e_data),
                                "scadenza": pulisci_testo(e_scad),
                                "rif_offerta": pulisci_testo(e_num),
                                "oggetto_offerta": pulisci_testo(e_ogg),
                                "intestazione_corpo": pulisci_testo(e_intro),
                                "cliente_nome": pulisci_testo(e_cli),
                                "cliente_indirizzo": pulisci_testo(e_ind),
                                "cliente_telefono": pulisci_testo(e_tel),
                                "cliente_cap": pulisci_testo(e_cap),
                                "cliente_citta": pulisci_testo(e_citta),
                                "cliente_piva": re.sub(r"\s+", "", pulisci_testo(e_piva)).upper(),
                                "cliente_sdi": pulisci_testo(e_sdi).upper(),
                                "pagamento": pulisci_testo(e_pag) or "rimessa diretta",
                                "righe": [dict(r) for r in st.session_state.righe_edit_prev],
                                "imp_4": round(imp_4_e, 2),
                                "iva_4": round(iva_4_e, 2),
                                "imp_std": round(imp_std_e, 2),
                                "aliq_std": aliq_std_e,
                                "iva_std": round(iva_std_e, 2),
                                "totale": tot_imp_e,
                                "stato": e_stato,
                                "nota_bene": e_nota_bene,
                                "condizione_iva": e_cond_iva,
                                "validita_giorni": int(e_val_gg),
                                "anticipo_perc": int(e_ant_p),
                                "saluti_testo": e_saluti,
                                "note": e_note
                            })
                            st.session_state.prev_in_modifica = None
                            st.session_state.righe_edit_prev = []
                            st.session_state.storico_caricato = True
                            st.success(f"Preventivo {p.get('numero', '')} aggiornato!")
                            st.rerun()

                        if bs2.button("Annulla modifica", key=f"cancel_ed_prev_{idx}"):
                            st.session_state.prev_in_modifica = None
                            st.session_state.righe_edit_prev = []
                            st.rerun()
