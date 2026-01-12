import pandas as pd
import streamlit as st
from io import BytesIO

st.set_page_config(page_title="Merge Excel (DB + Ricerca)", page_icon="📎")
st.title("Merge Excel: DATABASE + RICERCA (chiave = 1ª colonna del File 2)")

st.write(
    "Regola fissa: **la chiave di aggancio è SOLO la prima colonna del FILE 2 (RICERCA)**. "
    "Le altre colonne del FILE 2 vengono solo affiancate a destra."
)

db_file = st.file_uploader("1️⃣ Carica FILE 1 (DATABASE)", type=["xlsx", "xls", "csv"], key="db")
ric_file = st.file_uploader("2️⃣ Carica FILE 2 (RICERCA)", type=["xlsx", "xls", "csv"], key="ric")

def read_any(file):
    name = file.name.lower()
    if name.endswith((".xlsx", ".xls")):
        return pd.read_excel(file)
    return pd.read_csv(file)

if not (db_file and ric_file):
    st.info("Carica entrambi i file per procedere.")
    st.stop()

db = read_any(db_file)
ric = read_any(ric_file)

# CHIAVE: solo prima colonna del FILE 2 (RICERCA)
key_ric = ric.columns[0]

# Nel DATABASE, per coerenza, usiamo la prima colonna (tipicamente Codice)
key_db = db.columns[0]

st.info(f"Chiave usata: DATABASE[{key_db}]  ↔  RICERCA[{key_ric}] (solo 1ª colonna di File 2)")

# Merge: DATABASE è il principale (mantiene tutte le righe)
output = db.merge(
    ric,
    left_on=key_db,
    right_on=key_ric,
    how="left"
)

# Opzione: se non vuoi la colonna chiave duplicata del File 2, puoi eliminarla
drop_dup = st.checkbox("Rimuovi la colonna chiave duplicata del FILE 2 (consigliato)", value=False)
if drop_dup:
    output = output.drop(columns=[key_ric])

st.success("Output generato!")
st.dataframe(output)

buffer = BytesIO()
with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
    output.to_excel(writer, index=False, sheet_name="OUTPUT")

st.download_button(
    "⬇️ Scarica OUTPUT.xlsx",
    data=buffer.getvalue(),
    file_name="OUTPUT.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
