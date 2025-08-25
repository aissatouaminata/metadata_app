# metadata_app.py
import streamlit as st
import pandas as pd
import os
from io import BytesIO

# === Metadata kolommen ===
metadata_columns = [
    "Bron","Tabblad","Kolom","Voorgestelde Naam","Afkorting/Acroniem","Beschrijving",
    "Entiteit (app)","Veldnaam (app)","Beheerder","Data eigenaar","Datasteward",
    "Bijgewerkt (frequentie)","Business Rules","Datakwaliteitseisen","Compleetheid",
    "Validatie","Consistentie","Uniekheid","Accuraatheid (elektronisch)",
    "Accuraatheid (fysiek)","Tijdgebonden","Referentiele integriteit",
    "Source applicatie(s)","Golden record location","Default value",
    "Data warehouse veldnaam","Datatype","Data length fixed","Data length",
    "Null allowed/not allowed","Data domain","Update interval","Update process(es)",
    "Transformaties"
]

# === Functie: maak een leeg custom template ===
def create_custom_template():
    # Alleen de kolommen waar gebruiker TBD kan invullen
    tbd_columns = [col for col in metadata_columns if col not in ["Tabblad","Kolom","Datatype","Data length","Data length fixed","Null allowed/not allowed"]]
    df = pd.DataFrame(columns=["Tabblad","Kolom"] + tbd_columns)
    for col in tbd_columns:
        df[col] = "TBD"
    return df

# Functie: DataFrame naar Excel bytes
def df_to_excel_bytes(df):
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False)
    bio.seek(0)
    return bio

st.title("📊 Metadata- & Datakwaliteitsanalyse Tool")

# === Download algemeen custom template bovenaan ===
st.subheader("Je kunt hier het custom metadata template downloaden om het zelf in te vullen")
template_df = create_custom_template()
template_bytes = df_to_excel_bytes(template_df)
st.download_button("📥 Download algemeen custom metadata template", template_bytes, file_name="custom_metadata_template.xlsx")

# 1. Upload Excel dataset
uploaded_file = st.file_uploader("Upload hier je Excel dataset die je graag wil analyseren", type=["xlsx"])

# 2. Upload optioneel custom metadata
uploaded_metadata = st.file_uploader("Optioneel: upload hier het ingevuld custom metadata bestand", type=["xlsx"])

if uploaded_file:
    st.success(f"✅ Bestand '{uploaded_file.name}' geladen!")
    xls = pd.ExcelFile(uploaded_file)
    metadata_entries = []

    # === Stap 1: Ruwe metadata genereren ===
    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name)
        for col in df.columns:
            entry = {
                "Bron": os.path.basename(uploaded_file.name),
                "Tabblad": sheet_name,
                "Kolom": col,
                "Voorgestelde Naam": col.strip().title(),
                "Afkorting/Acroniem": "TBD",
                "Beschrijving": f"TBD – automatisch veld vanuit kolom '{col}'",
                "Entiteit (app)": "TBD",
                "Veldnaam (app)": col.strip(),
                "Beheerder": "TBD",
                "Data eigenaar": "TBD",
                "Datasteward": "TBD",
                "Bijgewerkt (frequentie)": "TBD",
                "Business Rules": "TBD",
                "Datakwaliteitseisen": "TBD",
                "Compleetheid": "TBD",
                "Validatie": "TBD",
                "Consistentie": "TBD",
                "Uniekheid": "TBD",
                "Accuraatheid (elektronisch)": "TBD",
                "Accuraatheid (fysiek)": "TBD",
                "Tijdgebonden": "TBD",
                "Referentiele integriteit": "TBD",
                "Source applicatie(s)": "TBD",
                "Golden record location": "TBD",
                "Default value": "TBD",
                "Data warehouse veldnaam": col.strip().lower().replace(" ","_"),
                "Datatype": str(df[col].dtype),
                "Data length fixed": "Nee",
                "Data length": df[col].astype(str).map(len).max(),
                "Null allowed/not allowed": "Allowed" if df[col].isnull().any() else "Not allowed",
                "Data domain": "TBD",
                "Update interval": "TBD",
                "Update process(es)": "TBD",
                "Transformaties": "TBD"
            }
            metadata_entries.append(entry)

    # Ruwe metadata DataFrame
    raw_metadata_df = pd.DataFrame(metadata_entries, columns=metadata_columns)
    st.subheader("Ruwe metadata resultaten (TBD)")
    st.dataframe(raw_metadata_df)

    # Download ruwe metadata
    raw_output_file = df_to_excel_bytes(raw_metadata_df)
    st.download_button("📥 Download hier je ruwe metadata resultaten", raw_output_file, file_name="metadata_raw_output.xlsx")

    # === Stap 2: Custom metadata invullen ===
    if uploaded_metadata:
        st.info("✅ Custom metadata aanwezig, TBD invullen...")
        custom_df = pd.read_excel(uploaded_metadata)
        custom_metadata_df = raw_metadata_df.copy()
        for col in metadata_columns:
            if col in custom_df.columns:
                custom_metadata_df[col] = custom_metadata_df[col].mask(custom_metadata_df[col]=="TBD", custom_df[col])

        st.subheader("Metadata met custom invulling resultaten")
        st.dataframe(custom_metadata_df)

        # Download custom metadata
        custom_output_file = df_to_excel_bytes(custom_metadata_df)
        st.download_button("📥 Download hier je custom metadata resultaten", custom_output_file, file_name="metadata_custom_output.xlsx")

    # === Stap 3: Optionele datakwaliteitsanalyse ===
    if st.checkbox("Ik wil wel een datakwaliteitsanalyse uitvoeren"):
        quality_report = []
        for sheet_name in xls.sheet_names:
            df = xls.parse(sheet_name)
            for col in df.columns:
                col_data = df[col]
                col_data_numeric = pd.to_numeric(col_data, errors="coerce")
                non_null_numeric = col_data_numeric.dropna()
                non_null = col_data.dropna()

                result = {
                    "Tabblad": sheet_name,
                    "Kolom": col,
                    "Null %": round(col_data.isnull().mean()*100,2),
                    "Uniek aantal waarden": non_null.nunique(),
                    "Outliers gedetecteerd":"n.v.t.",
                    "Gemiddelde":"n.v.t.",
                    "Mediaan":"n.v.t.",
                    "Min":"n.v.t.",
                    "Max":"n.v.t."
                }

                if pd.api.types.is_numeric_dtype(col_data_numeric) and not non_null_numeric.empty:
                    q1 = non_null_numeric.quantile(0.25)
                    q3 = non_null_numeric.quantile(0.75)
                    iqr = q3 - q1
                    outliers = non_null_numeric[(non_null_numeric < q1-1.5*iqr) | (non_null_numeric > q3+1.5*iqr)]
                    result.update({
                        "Outliers gedetecteerd": len(outliers),
                        "Gemiddelde": round(non_null_numeric.mean(),2),
                        "Mediaan": round(non_null_numeric.median(),2),
                        "Min": non_null_numeric.min(),
                        "Max": non_null_numeric.max()
                    })

                quality_report.append(result)

        quality_df = pd.DataFrame(quality_report)
        st.subheader("📊 Datakwaliteitsanalyse")
        st.dataframe(quality_df)
        quality_output_file = df_to_excel_bytes(quality_df)
        st.download_button("📥 Download datakwaliteitsanalyse", quality_output_file, file_name="datakwaliteit_output.xlsx")
