import io
import re
import hashlib
from typing import Optional, Tuple

import pandas as pd
import streamlit as st
import pdfplumber
from rapidfuzz import process, fuzz

# =========================
# Config
# =========================
st.set_page_config(page_title="ARKY • Migrazione preventivi (MVP)", layout="wide")

UM_TOKENS = {"ac", "mq", "ml", "nr"}
THRESH_OK = 88
THRESH_VALIDATE = 75

# =========================
# Helpers
# =========================
def norm_text(s: str) -> str:
    if s is None:
        return ""
    s = s.lower().strip()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"\b(nb|n\.b\.|compreso|escluso|inclusa|incluso|eventuale|successiva)\b", " ", s)
    s = re.sub(r"[^a-z0-9àèéìòù%/\- ]+", " ", s, flags=re.IGNORECASE)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def make_fingerprint(desc: str, um: str, qta: str) -> str:
    base = f"{norm_text(desc)}|{(um or '').lower()}|{str(qta).strip()}"
    return hashlib.md5(base.encode("utf-8")).hexdigest()


def parse_euro(val: str) -> Optional[float]:
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    s = s.replace("€", "").replace(" ", "").strip()
    s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def is_section_header(desc: str, qta: str, prezzo_unit: Optional[float], totale: Optional[float]) -> bool:
    d = (desc or "").strip()
    if not d:
        return False

    qta_is_zero = str(qta).strip() in {"0", "0.0", "0,0"}
    price_is_zero = (prezzo_unit in (0, 0.0, None)) and (totale in (0, 0.0, None))

    letters = [ch for ch in d if ch.isalpha()]
    upper_ratio = (sum(1 for ch in letters if ch.isupper()) / max(1, len(letters))) if letters else 0
    looks_upper = upper_ratio > 0.75

    keywords = ["LAVORI", "FACCIATE", "TERRAZZO", "BALCONI", "CORTILE", "INTERNI", "ESTERNI", "SICUREZZA", "APPROVVIGIONAMENTO"]
    has_kw = any(k in d.upper() for k in keywords)

    return (qta_is_zero and price_is_zero and (looks_upper or has_kw))

# =========================
# PDF Extraction (template ARKY)
# =========================
def extract_lines_from_pdf(pdf_bytes: bytes) -> pd.DataFrame:
    lines_out = []
    current_section = ""
    riga_counter = 0

    patt_full = re.compile(
        r"^\s*(\d+)\s+(.*?)\s+(ac|mq|ml|nr)\s+([0-9]+(?:[.,][0-9]+)?)\s+€?\s*([0-9\.\,]+)\s+€?\s*([0-9\.\,]+)\s*$",
        re.IGNORECASE
    )
    patt_section = re.compile(r"^[A-Z]\s*-\s*(.+)$")
    patt_totale = re.compile(r"^Totale\s+[A-Z]\b", re.IGNORECASE)

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        raw_lines = []
        for page in pdf.pages:
            txt = page.extract_text() or ""
            for ln in txt.splitlines():
                ln = ln.strip()
                if not ln:
                    continue
                raw_lines.append(ln)

    buffer_num = None
    buffer_desc = ""

    for ln in raw_lines:
        if patt_totale.match(ln):
            continue
        if "Preventivo n." in ln or "Firma per accettazione" in ln:
            continue

        msec = patt_section.match(ln)
        if msec:
            current_section = ln
            continue

        m = patt_full.match(ln)
        if m:
            num = int(m.group(1))
            desc = m.group(2).strip()
            um = m.group(3).lower()
            qta = m.group(4)
            pu = parse_euro(m.group(5))
            tot = parse_euro(m.group(6))

            if buffer_num is not None and buffer_num == num:
                desc = (buffer_desc + " " + desc).strip()
                buffer_num = None
                buffer_desc = ""

            riga_counter += 1
            lines_out.append({
                "Sezione": current_section,
                "Riga": riga_counter,
                "Descrizione vecchia": desc,
                "UM": um,
                "Qta": qta,
                "Prezzo unitario vecchio": pu,
                "Totale vecchio": tot,
                "Fingerprint": make_fingerprint(desc, um, qta),
            })
            continue

        mstart = re.match(r"^\s*(\d+)\s+(.*)$", ln)
        if mstart:
            buffer_num = int(mstart.group(1))
            buffer_desc = mstart.group(2).strip()
            continue

        m_tail = re.match(
            r"^\s*(ac|mq|ml|nr)\s+([0-9]+(?:[.,][0-9]+)?)\s+€?\s*([0-9\.\,]+)\s+€?\s*([0-9\.\,]+)\s*$",
            ln, re.IGNORECASE
        )
        if m_tail and buffer_num is not None:
            um = m_tail.group(1).lower()
            qta = m_tail.group(2)
            pu = parse_euro(m_tail.group(3))
            tot = parse_euro(m_tail.group(4))

            riga_counter += 1
            desc = buffer_desc
            lines_out.append({
                "Sezione": current_section,
                "Riga": riga_counter,
                "Descrizione vecchia": desc,
                "UM": um,
                "Qta": qta,
                "Prezzo unitario vecchio": pu,
                "Totale vecchio": tot,
                "Fingerprint": make_fingerprint(desc, um, qta),
            })
            buffer_num = None
            buffer_desc = ""
            continue

        if buffer_num is not None:
            buffer_desc = (buffer_desc + " " + ln).strip()

    return pd.DataFrame(lines_out)

# =========================
# Listino load
# =========================
def load_listino(xlsx_bytes: bytes) -> pd.DataFrame:
    df = pd.read_excel(io.BytesIO(xlsx_bytes))
    df.columns = [c.strip() for c in df.columns]

    required = ["Nome", "Descrizione vendite", "Prezzo di vendita"]
    for r in required:
        if r not in df.columns:
            raise ValueError(f"Colonna mancante nel listino: {r}")

    df["Descrizione vendite"] = df["Descrizione vendite"].fillna("")
    if "Costo" in df.columns:
        is_header = (
            df["Prezzo di vendita"].fillna(0).astype(float).eq(0)
            & df["Costo"].fillna(0).astype(float).eq(0)
            & df["Nome"].astype(str).str.match(r"^\s*\d+\.\s+")
        )
        df = df.loc[~is_header].copy()

    if "Unità di misura" in df.columns:
        df["UM"] = df["Unità di misura"].astype(str).str.lower().str.strip()
    else:
        df["UM"] = ""

    df["TESTO_MATCH"] = (df["Nome"].astype(str) + " | " + df["Descrizione vendite"].astype(str)).map(norm_text)
    df["LABEL"] = (df["Nome"].astype(str).str.strip() + " — " + df["Descrizione vendite"].astype(str).str.strip()).str.strip()
    df["LABEL_NORM"] = df["LABEL"].map(norm_text)
    return df

# =========================
# Matching logic (improved routing)
# =========================
def propose_match(desc: str, um: str, listino_df: pd.DataFrame) -> Tuple[Optional[int], int]:
    query = norm_text(desc)
    cand = listino_df

    # filtro UM
    if um and um in UM_TOKENS and (cand["UM"].astype(str).str.strip() != "").any():
        cand_um = cand[cand["UM"].astype(str).str.strip().eq(um)]
        if len(cand_um) >= 5:
            cand = cand_um

    def contains_any(s, words):
        return any(w in s for w in words)

    avoid_terms = []
    if contains_any(query, ["progettazione", "planimetria", "capitolato", "interior", "design", "sanatoria", "catast", "pratica", "comune"]):
        avoid_terms = ["muraria", "demol", "intonac", "massetto", "posa", "rasatura", "tinteggi"]

    # routing
    if contains_any(query, ["progettazione", "planimetria", "capitolato", "interior", "design"]):
        cand2 = cand[cand["TESTO_MATCH"].str.contains(r"progett|planim|capitol|interior|design", regex=True, na=False)]
        if len(cand2) >= 3:
            cand = cand2

    if contains_any(query, ["sanatoria", "catast", "pratica", "comune", "istruttoria"]):
        cand2 = cand[cand["TESTO_MATCH"].str.contains(r"pratic|sanator|catast|comune|istrutt", regex=True, na=False)]
        if len(cand2) >= 3:
            cand = cand2

    if contains_any(query, ["sicurezza", "psc", "81/08", "d.lgs", "notifica"]):
        cand2 = cand[cand["TESTO_MATCH"].str.contains(r"sicurezz|psc|81", regex=True, na=False)]
        if len(cand2) >= 3:
            cand = cand2

    if avoid_terms:
        patt = "|".join([re.escape(t) for t in avoid_terms])
        cand3 = cand[~cand["TESTO_MATCH"].str.contains(patt, regex=True, na=False)]
        if len(cand3) >= 10:
            cand = cand3

    if cand.empty:
        return None, 0

    res = process.extractOne(query, cand["TESTO_MATCH"].tolist(), scorer=fuzz.WRatio)
    if not res:
        return None, 0

    _, score, pos = res
    idx = cand.index[pos]
    return int(idx), int(score)

# =========================
# UI
# =========================
st.title("ARKY • Migrazione preventivi (MVP)")

pdf_file = st.file_uploader("Carica PDF preventivo (template ARKY)", type=["pdf"])
xlsx_file = st.file_uploader("Carica Excel listino (product.template)", type=["xlsx"])

if pdf_file and xlsx_file:
    listino = load_listino(xlsx_file.read())
    df_pdf = extract_lines_from_pdf(pdf_file.read())
    st.success(f"Righe estratte dal PDF: {len(df_pdf)}")

    # Costruisci tabella base
    rows = []
    for _, ln in df_pdf.iterrows():
        if is_section_header(ln["Descrizione vecchia"], ln["Qta"], ln["Prezzo unitario vecchio"], ln["Totale vecchio"]):
            rows.append({
                **ln.to_dict(),
                "Seleziona": False,
                "Voce nuovo listino - Nome": "",
                "Voce nuovo listino - Descrizione vendite": "",
                "Prezzo nuovo listino": None,
                "Esito": "Sezione/Intestazione",
                "Proposta nome nuova voce": "",
                "Proposta descrizione vendite": "",
                "Score": 0,
            })
            continue

        idx, score = propose_match(ln["Descrizione vecchia"], ln["UM"], listino)
        if idx is None:
            stato = "Nuova voce"
            nome = ""
            descv = ""
            prezzo_nuovo = None
        else:
            r = listino.loc[idx]
            nome = str(r.get("Nome", ""))
            descv = str(r.get("Descrizione vendite", ""))
            prezzo_nuovo = r.get("Prezzo di vendita", None)

            if score >= THRESH_OK:
                stato = "OK"
            elif score >= THRESH_VALIDATE:
                stato = "Da rivedere"
            else:
                stato = "Nuova voce"

        rows.append({
            **ln.to_dict(),
            "Seleziona": False,
            "Voce nuovo listino - Nome": nome,
            "Voce nuovo listino - Descrizione vendite": descv,
            "Prezzo nuovo listino": prezzo_nuovo,
            "Esito": stato,
            "Proposta nome nuova voce": "",
            "Proposta descrizione vendite": "",
            "Score": score,
        })

    df_base = pd.DataFrame(rows)

    # Stato (reset se cambiano input)
    input_key = hashlib.md5(
        (str(len(df_base)) + "|" + "|".join(df_base["Fingerprint"].astype(str).tolist()) + "|" + str(len(listino))).encode("utf-8")
    ).hexdigest()

    if "input_key" not in st.session_state or st.session_state["input_key"] != input_key:
        st.session_state["input_key"] = input_key
        st.session_state["table"] = df_base.copy()

    table = st.session_state["table"]

    # =========================
    # MATCH MANUALE IN ALTO (SOPRA LA TABELLA)
    # =========================
    st.subheader("Match manuale (multi-riga)")
    st.caption("Spunta le righe nella tabella (colonna Seleziona), poi applica una voce del listino alle selezionate.")

    # Ricerca: risultati filtrati mentre digiti (non case sensitive)
    query = st.text_input(
        "Cerca voce nel listino (filtra mentre digiti)",
        value="",
        key="listino_query",
        help="Mostra solo le voci del listino che contengono il testo digitato (non case sensitive)."
    )
    qn = norm_text(query)

    if qn:
        options = listino[listino["LABEL_NORM"].str.contains(re.escape(qn), na=False)]["LABEL"].tolist()
    else:
        options = listino["LABEL"].tolist()

    options = sorted(list(dict.fromkeys(options)), key=lambda s: s.lower())

    MAX_OPTIONS = 400
    if not qn and len(options) > MAX_OPTIONS:
        options = options[:MAX_OPTIONS]

    label_sel = st.selectbox(
        "Seleziona voce (autocomplete attivo)",
        options=[""] + options,
        key="label_sel_filtered",
    )

    b1, b2 = st.columns([1, 1])
    apply_btn = b1.button("Applica a selezionate", key="apply_multi")
    clear_btn = b2.button("Deseleziona tutte", key="clear_multi")

    if clear_btn:
        table.loc[:, "Seleziona"] = False
        st.session_state["table"] = table
        st.rerun()

    if apply_btn:
        if not label_sel:
            st.warning("Seleziona prima una voce del listino.")
        else:
            mask = table["Seleziona"].eq(True)
            if mask.sum() == 0:
                st.warning("Seleziona almeno una riga nella tabella.")
            else:
                chosen = listino[listino["LABEL"] == label_sel].iloc[0]
                table.loc[mask, "Voce nuovo listino - Nome"] = str(chosen.get("Nome", ""))
                table.loc[mask, "Voce nuovo listino - Descrizione vendite"] = str(chosen.get("Descrizione vendite", ""))
                table.loc[mask, "Prezzo nuovo listino"] = chosen.get("Prezzo di vendita", None)
                table.loc[mask, "Esito"] = "Da rivedere"
                table.loc[mask, "Seleziona"] = False
                st.session_state["table"] = table
                st.rerun()

    st.divider()

    # =========================
    # FILTRI TABELLA (aggiungo "Mostra solo OK")
    # =========================
    st.subheader("Filtri tabella")
    f1, f_ok, f2, f3 = st.columns([2, 2, 2, 6])
    with f1:
        only_to_fix = st.checkbox("Mostra solo Da rivedere / Nuova voce", value=False)
    with f_ok:
        only_ok = st.checkbox("Mostra solo OK", value=False)
    with f2:
        only_sections = st.checkbox("Mostra solo Sezione/Intestazione", value=False)
    with f3:
        search_old = st.text_input("Cerca nel preventivo (descrizione vecchia)", value="")

    table_view = table.copy()

    if only_to_fix:
        table_view = table_view[table_view["Esito"].isin(["Da rivedere", "Nuova voce"])].copy()
    if only_ok:
        table_view = table_view[table_view["Esito"].eq("OK")].copy()
    if only_sections:
        table_view = table_view[table_view["Esito"].eq("Sezione/Intestazione")].copy()

    if search_old.strip():
        q = norm_text(search_old)
        table_view = table_view[table_view["Descrizione vecchia"].map(norm_text).str.contains(re.escape(q), na=False)].copy()

    # =========================
    # TABELLA OPERATORE
    # =========================
    st.subheader("Vista operatore")

    view_cols = [
        "Seleziona",
        "Riga",
        "Descrizione vecchia",
        "UM",
        "Qta",
        "Prezzo unitario vecchio",
        "Voce nuovo listino - Nome",
        "Voce nuovo listino - Descrizione vendite",
        "Prezzo nuovo listino",
        "Esito",
        "Proposta nome nuova voce",
        "Proposta descrizione vendite",
    ]

    edited_view = st.data_editor(
        table_view[view_cols].copy(),
        num_rows="fixed",
        use_container_width=True,
        column_config={
            "Seleziona": st.column_config.CheckboxColumn("Seleziona"),
            "Esito": st.column_config.SelectboxColumn(
                "Esito",
                options=["OK", "Da rivedere", "Nuova voce", "Sezione/Intestazione"],
                required=True,
            ),
            "Prezzo unitario vecchio": st.column_config.NumberColumn(format="%.2f"),
            "Prezzo nuovo listino": st.column_config.NumberColumn(format="%.2f"),
        },
        key="editor",
    )

    # Scrivi le modifiche della vista filtrata nella tabella completa (match su Riga)
    updated = table.copy()
    for _, row in edited_view.iterrows():
        mask = updated["Riga"].eq(row["Riga"])
        for c in view_cols:
            updated.loc[mask, c] = row[c]
    table = updated

    # =========================
    # Automatismo richiesto:
    # se Esito = "Nuova voce" -> pulisci i campi del nuovo listino
    # =========================
    mask_new = table["Esito"].eq("Nuova voce")
    table.loc[mask_new, "Voce nuovo listino - Nome"] = ""
    table.loc[mask_new, "Voce nuovo listino - Descrizione vendite"] = ""
    table.loc[mask_new, "Prezzo nuovo listino"] = None  # consigliato per coerenza

    st.session_state["table"] = table

    # =========================
    # Pulizie automatiche + export
    # =========================
    df_out = table.copy()

    mask_section = df_out["Esito"].eq("Sezione/Intestazione")
    df_out.loc[mask_section, "Voce nuovo listino - Nome"] = ""
    df_out.loc[mask_section, "Voce nuovo listino - Descrizione vendite"] = ""
    df_out.loc[mask_section, "Prezzo nuovo listino"] = None
    df_out.loc[mask_section, "Proposta nome nuova voce"] = ""
    df_out.loc[mask_section, "Proposta descrizione vendite"] = ""

    mask_not_new = df_out["Esito"].ne("Nuova voce")
    df_out.loc[mask_not_new, "Proposta nome nuova voce"] = ""
    df_out.loc[mask_not_new, "Proposta descrizione vendite"] = ""

    export_cols = [c for c in view_cols if c != "Seleziona"]

    # Download 1: output completo
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df_out[export_cols].to_excel(writer, sheet_name="Operatore", index=False)

        tech_cols = export_cols + ["Score", "Fingerprint", "Sezione", "Totale vecchio"]
        for c in tech_cols:
            if c not in df_out.columns:
                df_out[c] = None
        df_out[tech_cols].to_excel(writer, sheet_name="Tecnico", index=False)

        backlog = df_out[df_out["Esito"].eq("Nuova voce")][
            ["Riga", "Descrizione vecchia", "UM", "Qta", "Prezzo unitario vecchio", "Proposta nome nuova voce", "Proposta descrizione vendite"]
        ].copy()
        backlog.to_excel(writer, sheet_name="Backlog_nuove_voci", index=False)

    st.download_button(
        label="⬇️ Scarica Excel output completo",
        data=output.getvalue(),
        file_name="output_migrazione_preventivo.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # Download 2: solo voci da verificare
    to_check = df_out[df_out["Esito"].isin(["Da rivedere", "Nuova voce"])][
        ["Riga", "Descrizione vecchia", "UM", "Qta", "Prezzo unitario vecchio",
         "Voce nuovo listino - Nome", "Voce nuovo listino - Descrizione vendite", "Prezzo nuovo listino",
         "Proposta nome nuova voce", "Proposta descrizione vendite", "Esito"]
    ].copy()

    out_check = io.BytesIO()
    with pd.ExcelWriter(out_check, engine="xlsxwriter") as writer:
        to_check.to_excel(writer, sheet_name="Da_verificare", index=False)

    st.download_button(
        label="⬇️ Scarica Excel SOLO voci da verificare",
        data=out_check.getvalue(),
        file_name="voci_da_verificare.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

else:
    st.info("Carica un PDF e un Excel listino per iniziare.")
