import streamlit as st
import pandas as pd
from io import BytesIO


st.set_page_config(
    page_title="Debiteurenfinanciering Tool",
    layout="wide"
)


# LOGIN
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False

if not st.session_state.logged_in:
    st.title("Login")

    username = st.text_input("Gebruikersnaam")
    password = st.text_input("Wachtwoord", type="password")

    if st.button("Inloggen"):
        if username == "admin" and password == "1234":
            st.session_state.logged_in = True
            st.rerun()
        else:
            st.error("Onjuiste gebruikersnaam of wachtwoord")

    st.stop()


# FUNCTIES
def bereken_model(settings, week_data):
    resultaten = []

    debiteuren_begin = settings["openstaande_debiteuren"]
    kredietopname_begin = settings["start_kredietopname"]

    for index, row in week_data.iterrows():
        week = int(row["Week"])
        facturen = float(row["Facturen"])
        ontvangen = float(row["Ontvangen debiteuren"])

        pandlijst_einde = debiteuren_begin + facturen - ontvangen
        pandlijst_einde = max(0, pandlijst_einde)

        beschikbare_kredietruimte = pandlijst_einde * settings["bevoorschotting"] / 100
        beschikbare_kredietruimte = min(settings["kredietlimiet"], beschikbare_kredietruimte)

        uitkering_aan_klant = beschikbare_kredietruimte - kredietopname_begin
        uitkering_aan_klant = max(0, uitkering_aan_klant)

        kredietopname_einde = kredietopname_begin + uitkering_aan_klant
        kredietopname_einde = min(kredietopname_einde, beschikbare_kredietruimte)

        rentekosten = kredietopname_einde * settings["rente"] / 100 / 52
        bereidstellingskosten = settings["kredietlimiet"] * settings["bereidstellingsprovisie"] / 100 / 52
        verzekeringskosten = settings["verzekerbare_omzet"] * settings["verzekering"] / 100 / 52

        totale_kosten = rentekosten + bereidstellingskosten + verzekeringskosten

        resultaten.append({
            "Week": week,
            "Debiteuren begin": debiteuren_begin,
            "Facturen": facturen,
            "Ontvangen debiteuren": ontvangen,
            "Pandlijst einde": pandlijst_einde,
            "Beschikbare kredietruimte": beschikbare_kredietruimte,
            "Kredietopname begin": kredietopname_begin,
            "Uitkering aan klant": uitkering_aan_klant,
            "Kredietopname einde": kredietopname_einde,
            "Rentekosten": rentekosten,
            "Bereidstellingskosten": bereidstellingskosten,
            "Verzekeringskosten": verzekeringskosten,
            "Totale kosten": totale_kosten
        })

        debiteuren_begin = pandlijst_einde
        kredietopname_begin = kredietopname_einde

    resultaat_df = pd.DataFrame(resultaten)

    samenvatting_df = pd.DataFrame({
        "Omschrijving": [
            "Totale facturen",
            "Totaal ontvangen debiteuren",
            "Totale uitkering aan klant",
            "Totale rentekosten",
            "Totale bereidstellingskosten",
            "Totale verzekeringskosten",
            "Totale kosten",
            "Eindstand pandlijst",
            "Eindstand kredietopname"
        ],
        "Bedrag": [
            resultaat_df["Facturen"].sum(),
            resultaat_df["Ontvangen debiteuren"].sum(),
            resultaat_df["Uitkering aan klant"].sum(),
            resultaat_df["Rentekosten"].sum(),
            resultaat_df["Bereidstellingskosten"].sum(),
            resultaat_df["Verzekeringskosten"].sum(),
            resultaat_df["Totale kosten"].sum(),
            resultaat_df["Pandlijst einde"].iloc[-1],
            resultaat_df["Kredietopname einde"].iloc[-1]
        ]
    })

    return resultaat_df, samenvatting_df


def maak_excel(settings, week_data, resultaat_df, samenvatting_df):
    output = BytesIO()

    instellingen_df = pd.DataFrame({
        "Omschrijving": list(settings.keys()),
        "Waarde": list(settings.values())
    })

    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        instellingen_df.to_excel(writer, sheet_name="Invoer", index=False)
        week_data.to_excel(writer, sheet_name="Weekgegevens", index=False)
        resultaat_df.to_excel(writer, sheet_name="Berekening", index=False)
        samenvatting_df.to_excel(writer, sheet_name="Samenvatting", index=False)

    output.seek(0)
    return output


# APP
st.title("Debiteurenfinanciering Tool")

if st.button("Uitloggen"):
    st.session_state.logged_in = False
    st.rerun()

st.subheader("Invoer stamgegevens")

col1, col2, col3 = st.columns(3)

with col1:
    kredietlimiet = st.number_input("Kredietlimiet", min_value=0.0, value=250000.0, step=10000.0)
    bevoorschotting = st.number_input("Bevoorschotting %", min_value=0.0, max_value=100.0, value=70.0, step=1.0)
    openstaande_debiteuren = st.number_input("Openstaande debiteuren begin", min_value=0.0, value=200000.0, step=10000.0)

with col2:
    start_kredietopname = st.number_input("Kredietopname begin", min_value=0.0, value=0.0, step=10000.0)
    bereidstellingsprovisie = st.number_input("Bereidstellingsprovisie % per jaar", min_value=0.0, value=1.0, step=0.1)
    rente = st.number_input("Rente % per jaar", min_value=0.0, value=8.0, step=0.1)

with col3:
    verzekering = st.number_input("Kredietverzekering % per jaar", min_value=0.0, value=0.5, step=0.1)
    verzekerbare_omzet = st.number_input("Verzekerbare omzet", min_value=0.0, value=1000000.0, step=50000.0)
    aantal_weken = st.number_input("Aantal weken", min_value=1, max_value=52, value=13, step=1)


settings = {
    "kredietlimiet": kredietlimiet,
    "bevoorschotting": bevoorschotting,
    "openstaande_debiteuren": openstaande_debiteuren,
    "start_kredietopname": start_kredietopname,
    "bereidstellingsprovisie": bereidstellingsprovisie,
    "rente": rente,
    "verzekering": verzekering,
    "verzekerbare_omzet": verzekerbare_omzet
}


st.subheader("Weekgegevens")

week_data = pd.DataFrame({
    "Week": list(range(1, int(aantal_weken) + 1)),
    "Facturen": [0.0] * int(aantal_weken),
    "Ontvangen debiteuren": [0.0] * int(aantal_weken)
})

week_data = st.data_editor(
    week_data,
    use_container_width=True,
    hide_index=True
)


resultaat_df, samenvatting_df = bereken_model(settings, week_data)


st.subheader("Berekening per week")
st.dataframe(resultaat_df, use_container_width=True)


st.subheader("Samenvatting")
st.dataframe(samenvatting_df, use_container_width=True)


excel_file = maak_excel(settings, week_data, resultaat_df, samenvatting_df)

st.download_button(
    label="Download Excel",
    data=excel_file,
    file_name="debiteurenfinanciering_tool.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)