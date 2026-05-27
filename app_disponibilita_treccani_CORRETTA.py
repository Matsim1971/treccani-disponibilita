
import re
from io import BytesIO
from datetime import datetime

import pandas as pd
import pdfplumber
import streamlit as st


st.set_page_config(
    page_title="Disponibilità prodotti Treccani",
    page_icon="📚",
    layout="wide"
)

EXCEL_DB = "database_prodotti_treccani.xlsx"


def clean_text(value):
    if value is None:
        return ""
    text = str(value)
    text = text.replace("\n", " ")
    text = text.replace("\ufffe", "-")
    text = text.replace("ï¿½", "à")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def parse_int(value):
    text = clean_text(value).replace(".", "").replace(",", "")
    numbers = re.findall(r"\d+", text)
    return int(numbers[0]) if numbers else 0


def parse_price(value):
    text = clean_text(value)
    text = text.replace("€", "").replace(" ", "")
    text = text.replace(".", "").replace(",", ".")
    numbers = re.findall(r"\d+(?:\.\d+)?", text)
    return float(numbers[0]) if numbers else 0.0


def extract_products_from_pdf(uploaded_pdf):
    rows = []

    # Il PDF Treccani sembra una tabella, ma tecnicamente ogni riga viene letta
    # come un unico blocco di testo. Per questo usiamo una lettura robusta
    # basata sul pattern finale: prodotto, tiratura, disponibilità, prezzo, data.
    pattern = re.compile(
        r"(?P<before>.*?)\s+"
        r"(?P<prodotto>\S+)\s+"
        r"(?P<tiratura>[\d.]+)\s+"
        r"(?P<disponibilita>[\d.]+)\s+"
        r"€\s*(?P<prezzo>[\d.]+)\s+"
        r"(?P<data>\d{2}/\d{2}/\d{4})"
        r"(?P<after>.*)"
    )

    with pdfplumber.open(uploaded_pdf) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables() or []

            for table in tables:
                for row in table:
                    if not row:
                        continue

                    text = clean_text(" ".join([cell or "" for cell in row]))

                    if not text:
                        continue

                    if "Codice Prodotto" in text or "Descrizione Prodotto" in text:
                        continue

                    match = pattern.search(text)

                    if not match:
                        continue

                    data = match.groupdict()
                    prodotto = clean_text(data["prodotto"])

                    titolo = clean_text(data["before"] + " " + data["after"])

                    # Rimuove il codice prodotto dalla descrizione quando compare duplicato.
                    titolo = re.sub(
                        r"(?<!\w)" + re.escape(prodotto) + r"(?!\w)",
                        " ",
                        titolo
                    )
                    titolo = clean_text(titolo)

                    if titolo.startswith("-"):
                        titolo = clean_text(prodotto + " " + titolo)

                    rows.append({
                        "Codice Prodotto": prodotto,
                        "Titolo": titolo,
                        "Prodotto": prodotto,
                        "Tiratura": parse_int(data["tiratura"]),
                        "Disponibilità": parse_int(data["disponibilita"]),
                        "Prezzo": parse_price(data["prezzo"]),
                        "Data creazione": clean_text(data["data"]),
                    })

    df = pd.DataFrame(rows)

    if df.empty:
        return df

    df = df.drop_duplicates()
    df = df.sort_values(by=["Titolo"], ascending=True).reset_index(drop=True)

    return df


def to_excel_bytes(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Prodotti")
    return output.getvalue()


def format_euro(value):
    try:
        return f"€ {value:,.0f}".replace(",", ".")
    except Exception:
        return value


st.title("📚 Disponibilità prodotti Treccani")
st.caption("Carica il PDF giornaliero, aggiorna il database Excel e cerca rapidamente i prodotti disponibili.")

uploaded_file = st.file_uploader(
    "Carica PDF disponibilità",
    type=["pdf"]
)

if uploaded_file:
    with st.spinner("Sto leggendo il PDF e aggiornando il database..."):
        df = extract_products_from_pdf(uploaded_file)

    if df.empty:
        st.error("Non sono riuscita a estrarre dati dal PDF. Verifica che il file sia nel formato corretto.")
        st.stop()

    df.to_excel(EXCEL_DB, index=False)
    excel_bytes = to_excel_bytes(df)

    st.success(f"Database aggiornato: {len(df)} prodotti caricati.")

    st.download_button(
        label="⬇️ Scarica Excel aggiornato",
        data=excel_bytes,
        file_name=f"database_prodotti_treccani_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

else:
    try:
        df = pd.read_excel(EXCEL_DB)
        st.info(f"Database già presente: {len(df)} prodotti caricati.")
    except FileNotFoundError:
        st.warning("Carica il PDF per creare il primo database.")
        st.stop()


st.divider()

st.subheader("🔎 Cerca prodotto")

col1, col2, col3 = st.columns([2, 1, 1])

with col1:
    search_text = st.text_input(
        "Titolo o parola contenuta nel prodotto",
        placeholder="Esempio: Picasso, Atlante, Vocabolario..."
    )

with col2:
    min_price = st.number_input(
        "Prezzo minimo",
        min_value=0,
        value=0,
        step=100
    )

with col3:
    max_price = st.number_input(
        "Prezzo massimo",
        min_value=0,
        value=0,
        step=100,
        help="Lascia 0 per non impostare un limite massimo"
    )

filtered = df.copy()

if search_text:
    mask = (
        filtered["Titolo"].astype(str).str.contains(search_text, case=False, na=False)
        | filtered["Codice Prodotto"].astype(str).str.contains(search_text, case=False, na=False)
        | filtered["Prodotto"].astype(str).str.contains(search_text, case=False, na=False)
    )
    filtered = filtered[mask]

if min_price > 0:
    filtered = filtered[filtered["Prezzo"] >= min_price]

if max_price > 0:
    filtered = filtered[filtered["Prezzo"] <= max_price]

filtered = filtered.sort_values(by=["Titolo"])

st.write(f"**Risultati trovati:** {len(filtered)}")

display_df = filtered[[
    "Titolo",
    "Prezzo",
    "Disponibilità",
    "Codice Prodotto",
    "Prodotto"
]].copy()

display_df["Prezzo"] = display_df["Prezzo"].apply(format_euro)

st.dataframe(
    display_df,
    use_container_width=True,
    hide_index=True
)

st.caption("Nota: il campo Disponibilità indica gli esemplari disponibili nel PDF caricato.")
