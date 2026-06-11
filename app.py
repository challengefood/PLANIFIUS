import io
import re
from datetime import date, datetime, timedelta

import pandas as pd
import streamlit as st

try:
    from docx import Document
except Exception:
    Document = None


APP_TITLE = "Planificateur d’activités mensuelles"


# ----------------------------
# Helpers: colonnes et dates
# ----------------------------
COLUMN_SYNONYMS = {
    "activite": "Activité",
    "activité": "Activité",
    "tache": "Activité",
    "tâche": "Activité",
    "tasks": "Activité",
    "activity": "Activité",
    "intitule": "Activité",
    "intitulé": "Activité",

    "description": "Description",
    "details": "Description",
    "détails": "Description",
    "objectif": "Description",

    "date debut": "Date début",
    "date début": "Date début",
    "debut": "Date début",
    "début": "Date début",
    "start": "Date début",
    "start date": "Date début",

    "date limite": "Date limite",
    "echeance": "Date limite",
    "échéance": "Date limite",
    "deadline": "Date limite",
    "fin": "Date limite",
    "date fin": "Date limite",
    "due date": "Date limite",

    "mois": "Mois",
    "month": "Mois",
    "periode": "Mois",
    "période": "Mois",

    "priorite": "Priorité",
    "priorité": "Priorité",
    "priority": "Priorité",
    "urgence": "Priorité",

    "responsable": "Responsable",
    "owner": "Responsable",
    "personne responsable": "Responsable",
    "assigned to": "Responsable",

    "statut": "Statut",
    "status": "Statut",
    "etat": "Statut",
    "état": "Statut",
}

MONTH_NAMES_FR = {
    1: "janvier", 2: "février", 3: "mars", 4: "avril",
    5: "mai", 6: "juin", 7: "juillet", 8: "août",
    9: "septembre", 10: "octobre", 11: "novembre", 12: "décembre",
}


def simplify_text(value: str) -> str:
    value = str(value).strip().lower()
    value = re.sub(r"[_\-]+", " ", value)
    value = re.sub(r"\s+", " ", value)
    return value


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    new_cols = {}
    for col in df.columns:
        key = simplify_text(col)
        new_cols[col] = COLUMN_SYNONYMS.get(key, str(col).strip())
    df = df.rename(columns=new_cols)

    required_cols = [
        "Activité", "Description", "Date début", "Date limite",
        "Mois", "Priorité", "Responsable", "Statut"
    ]
    for col in required_cols:
        if col not in df.columns:
            df[col] = ""

    # Garder les colonnes importantes au début
    ordered_cols = required_cols + [c for c in df.columns if c not in required_cols]
    return df[ordered_cols]


def parse_dates(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in ["Date début", "Date limite", "Jour planifié"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True)
    return df


def read_excel(file) -> pd.DataFrame:
    # Lecture de toutes les feuilles, puis concaténation
    xl = pd.ExcelFile(file)
    frames = []
    for sheet in xl.sheet_names:
        tmp = pd.read_excel(xl, sheet_name=sheet)
        if not tmp.empty:
            tmp["Source feuille"] = sheet
            frames.append(tmp)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def read_csv(file) -> pd.DataFrame:
    content = file.getvalue()
    # Essayer séparateur ; puis ,
    for sep in [";", ",", "\t"]:
        try:
            df = pd.read_csv(io.BytesIO(content), sep=sep)
            if len(df.columns) > 1:
                return df
        except Exception:
            continue
    return pd.read_csv(io.BytesIO(content))


def read_word(file) -> pd.DataFrame:
    if Document is None:
        st.error("Le module python-docx n’est pas installé. Installez les dépendances avec : pip install -r requirements.txt")
        return pd.DataFrame()

    doc = Document(file)
    rows = []

    # 1) Priorité aux tableaux Word
    for table in doc.tables:
        table_rows = []
        for row in table.rows:
            table_rows.append([cell.text.strip() for cell in row.cells])

        if len(table_rows) >= 2:
            headers = table_rows[0]
            data = table_rows[1:]
            rows.extend(pd.DataFrame(data, columns=headers).to_dict("records"))

    if rows:
        return pd.DataFrame(rows)

    # 2) Fallback: paragraphes simples
    # Chaque paragraphe devient une activité, avec tentative de détection de date
    paragraph_rows = []
    date_pattern = r"(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{1,2}\s+[a-zA-Zéûîôàèùç]+\s+\d{4})"
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        found_date = re.search(date_pattern, text, flags=re.IGNORECASE)
        paragraph_rows.append({
            "Activité": text,
            "Description": "",
            "Date limite": found_date.group(1) if found_date else "",
            "Priorité": "",
            "Responsable": "",
            "Statut": "",
        })
    return pd.DataFrame(paragraph_rows)


def read_uploaded_file(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith((".xlsx", ".xls")):
        df = read_excel(uploaded_file)
    elif name.endswith(".csv"):
        df = read_csv(uploaded_file)
    elif name.endswith(".docx"):
        df = read_word(uploaded_file)
    else:
        raise ValueError("Format non supporté. Utilisez .xlsx, .xls, .csv ou .docx")

    df = normalize_columns(df)
    df = parse_dates(df)
    return df


def month_bounds(year: int, month: int):
    start = pd.Timestamp(year=year, month=month, day=1)
    if month == 12:
        end = pd.Timestamp(year=year + 1, month=1, day=1) - pd.Timedelta(days=1)
    else:
        end = pd.Timestamp(year=year, month=month + 1, day=1) - pd.Timedelta(days=1)
    return start, end


def row_in_month(row, start, end, month_name):
    date_debut = row.get("Date début")
    date_limite = row.get("Date limite")
    mois_text = simplify_text(row.get("Mois", ""))

    has_date_debut = pd.notna(date_debut)
    has_date_limite = pd.notna(date_limite)

    # Si une période début-fin existe : chevauchement avec le mois choisi
    if has_date_debut and has_date_limite:
        return date_debut <= end and date_limite >= start

    # Sinon, vérifier une des deux dates
    if has_date_debut and start <= date_debut <= end:
        return True
    if has_date_limite and start <= date_limite <= end:
        return True

    # Sinon, vérifier texte du mois
    if mois_text:
        return month_name.lower() in mois_text or f"{start.month:02d}" in mois_text

    return False


def priority_is_high(value) -> bool:
    value = simplify_text(value)
    high_words = ["urgent", "haute", "élevée", "elevee", "high", "prioritaire", "critique", "tres urgent", "très urgent"]
    return any(word in value for word in high_words)


def compute_urgency(row, selected_start, selected_end) -> str:
    today = pd.Timestamp(date.today())
    deadline = row.get("Date limite")
    priority = row.get("Priorité", "")

    if priority_is_high(priority):
        return "Urgent"

    if pd.notna(deadline):
        if deadline < today:
            return "En retard"
        if today <= deadline <= today + pd.Timedelta(days=7):
            return "Urgent"
        if selected_start <= deadline <= selected_end:
            return "À faire ce mois"

    return "Normal"


def add_planning_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    if "Jour planifié" not in df.columns:
        df["Jour planifié"] = pd.NaT
    if "Responsable planifié" not in df.columns:
        df["Responsable planifié"] = df["Responsable"].fillna("")
    if "Notes de planification" not in df.columns:
        df["Notes de planification"] = ""
    return df


def make_excel_download(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    export_df = df.copy()

    for col in ["Date début", "Date limite", "Jour planifié"]:
        if col in export_df.columns:
            export_df[col] = pd.to_datetime(export_df[col], errors="coerce").dt.date

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False, sheet_name="Planification")

        ws = writer.book["Planification"]
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True)
        for col_cells in ws.columns:
            max_len = 12
            column_letter = col_cells[0].column_letter
            for cell in col_cells:
                try:
                    max_len = max(max_len, len(str(cell.value)) if cell.value is not None else 0)
                except Exception:
                    pass
            ws.column_dimensions[column_letter].width = min(max_len + 2, 42)

    return output.getvalue()


# ----------------------------
# Interface Streamlit
# ----------------------------
st.set_page_config(page_title=APP_TITLE, layout="wide")
st.title("📅 Planificateur d’activités mensuelles")
st.caption("Importez un fichier Excel, CSV ou Word, filtrez par mois, identifiez l’urgence et planifiez jour + responsable.")

with st.sidebar:
    st.header("1. Choisir la période")
    today = date.today()
    year = st.number_input("Année", min_value=2020, max_value=2100, value=today.year, step=1)
    month = st.selectbox(
        "Mois",
        list(MONTH_NAMES_FR.keys()),
        index=today.month - 1,
        format_func=lambda m: MONTH_NAMES_FR[m].capitalize(),
    )

    st.header("2. Options")
    show_all = st.checkbox("Afficher toutes les activités après import", value=False)
    urgent_only = st.checkbox("Afficher seulement les urgences", value=False)

uploaded_file = st.file_uploader(
    "Importer un document d’activités",
    type=["xlsx", "xls", "csv", "docx"],
    help="Le fichier peut contenir les colonnes : Activité, Date début, Date limite, Mois, Priorité, Responsable, Statut."
)

st.info(
    "Format conseillé : une ligne par activité. Colonnes recommandées : "
    "**Activité, Description, Date début, Date limite, Mois, Priorité, Responsable, Statut**."
)

if uploaded_file is None:
    st.subheader("Modèle de données attendu")
    st.dataframe(pd.DataFrame([
        {
            "Activité": "Réunion de lancement",
            "Description": "Préparer les objectifs du mois",
            "Date début": "01/06/2026",
            "Date limite": "05/06/2026",
            "Mois": "juin",
            "Priorité": "Haute",
            "Responsable": "Programme Manager",
            "Statut": "À faire",
        },
        {
            "Activité": "Rapport financier",
            "Description": "Compiler les dépenses et justificatifs",
            "Date début": "10/06/2026",
            "Date limite": "25/06/2026",
            "Mois": "juin",
            "Priorité": "Moyenne",
            "Responsable": "Finance",
            "Statut": "À faire",
        }
    ]), use_container_width=True)
    st.stop()

try:
    df = read_uploaded_file(uploaded_file)
except Exception as exc:
    st.error(f"Impossible de lire le fichier : {exc}")
    st.stop()

if df.empty:
    st.warning("Aucune activité détectée dans le document.")
    st.stop()

selected_start, selected_end = month_bounds(int(year), int(month))
month_name = MONTH_NAMES_FR[int(month)]

df["Urgence calculée"] = df.apply(lambda row: compute_urgency(row, selected_start, selected_end), axis=1)

if show_all:
    filtered = df.copy()
else:
    filtered = df[df.apply(lambda row: row_in_month(row, selected_start, selected_end, month_name), axis=1)].copy()

if urgent_only:
    filtered = filtered[filtered["Urgence calculée"].isin(["Urgent", "En retard"])].copy()

filtered = add_planning_columns(filtered)

st.subheader(f"Activités pour {month_name.capitalize()} {int(year)}")
st.write(f"**{len(filtered)} activité(s)** trouvée(s).")

col1, col2, col3, col4 = st.columns(4)
col1.metric("Total", len(filtered))
col2.metric("Urgentes", int((filtered["Urgence calculée"] == "Urgent").sum()))
col3.metric("En retard", int((filtered["Urgence calculée"] == "En retard").sum()))
col4.metric("À faire ce mois", int((filtered["Urgence calculée"] == "À faire ce mois").sum()))

if filtered.empty:
    st.warning("Aucune activité ne correspond au filtre choisi.")
    st.stop()

# Mise en avant des activités urgentes
urgent_df = filtered[filtered["Urgence calculée"].isin(["Urgent", "En retard"])]
if not urgent_df.empty:
    st.error("Activités urgentes / en retard détectées")
    st.dataframe(
        urgent_df[["Activité", "Date limite", "Priorité", "Responsable", "Urgence calculée"]],
        use_container_width=True
    )

st.subheader("Planification détaillée")
st.caption("Modifiez directement le jour planifié, le responsable planifié, le statut et les notes.")

editable_cols = [
    "Activité", "Description", "Date début", "Date limite", "Priorité",
    "Urgence calculée", "Jour planifié", "Responsable planifié",
    "Statut", "Notes de planification"
]
editable_cols = [c for c in editable_cols if c in filtered.columns]

edited = st.data_editor(
    filtered[editable_cols],
    use_container_width=True,
    num_rows="dynamic",
    column_config={
        "Date début": st.column_config.DateColumn("Date début", format="DD/MM/YYYY"),
        "Date limite": st.column_config.DateColumn("Date limite", format="DD/MM/YYYY"),
        "Jour planifié": st.column_config.DateColumn("Jour planifié", format="DD/MM/YYYY"),
        "Urgence calculée": st.column_config.SelectboxColumn(
            "Urgence calculée",
            options=["En retard", "Urgent", "À faire ce mois", "Normal"]
        ),
        "Statut": st.column_config.SelectboxColumn(
            "Statut",
            options=["À faire", "En cours", "Terminé", "Reporté", "Annulé"]
        ),
    },
)

st.subheader("Exporter")
excel_bytes = make_excel_download(edited)
st.download_button(
    label="⬇️ Télécharger la planification Excel",
    data=excel_bytes,
    file_name=f"planification_{int(year)}_{int(month):02d}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

st.success("Planification prête. Vous pouvez continuer à modifier le tableau puis exporter.")
