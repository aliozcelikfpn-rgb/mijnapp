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


# ---------------------------------------------------------------------------
# REKENMODEL: exacte vertaling van de formules in blad 'Credittool'.
# De celverwijzingen uit de Excel staan in de commentaarregels.
# Lege cellen tellen in de Excel als 0 (behalve in SMALL, die lege cellen
# negeert; dat is hieronder bij kolom O overgenomen).
# ---------------------------------------------------------------------------
AANTAL_WEKEN = 104          # rijen 5 t/m 108
EERSTE_RIJ = 5
FOUT_DEEL_NUL = "#DEEL/0!"

# P3 en Q3 tellen exact deze rijen op (rij 43 en rij 51+ doen niet mee)
RIJEN_P3_Q3 = list(range(5, 43)) + list(range(44, 51))


def _getal(x):
    if x is None or pd.isna(x):
        return 0.0
    return float(x)


def bereken_model(stam, week_df):
    B2 = _getal(stam["B2"])
    B4 = _getal(stam["B4"])
    B10 = _getal(stam["B10"])
    AA3 = _getal(stam["AA3"])
    AC3 = _getal(stam["AC3"])
    AD3 = _getal(stam["AD3"])
    AE3 = _getal(stam["AE3"])

    # Lege cellen in de Excel (niet ingekleurd): E3, U3, B15
    E3 = 0.0
    U3 = 0.0
    B15 = 0.0

    # Bovenste cellen
    C2 = B2
    E2 = B2 * 0.2
    AA2 = AA3 / 36500
    AC2 = AC3 / 36500
    AD2 = AD3 / 36500
    AE2 = AE3 / 36500

    achtergrond = {
        "C2": C2,
        "E2": E2,
        "B6": (B4 / B2) * 365 if B2 != 0 else None,
        "B14": E2 + E3,
        "B12": B2 / B10 if B10 != 0 else None,
    }
    achtergrond["B8"] = achtergrond["B6"] / 7 if achtergrond["B6"] is not None else None

    n = AANTAL_WEKEN
    N = [None if pd.isna(v) else float(v) for v in week_df["N"]]   # leeg blijft leeg
    P = [_getal(v) for v in week_df["P"]]
    Q = [_getal(v) for v in week_df["Q"]]

    # P3, Q3, R3, S3
    P3 = sum(P[r - EERSTE_RIJ] for r in RIJEN_P3_Q3)
    Q3 = sum(Q[r - EERSTE_RIJ] for r in RIJEN_P3_Q3)
    R3 = P3 - Q3
    S3 = R3 if R3 > 0 else 0.0

    # Kolommen zonder onderlinge afhankelijkheid per week
    F = [B2 / 52] * n                                   # F5 = B2/52, F6 = F5, ...
    W = list(P)                                         # W = P
    S = [Q[i] + S3 for i in range(n)]                   # S = Q + $S$3
    R = [P[i] + Q[i] for i in range(n)]                 # R = P + Q

    K, X, cum_q, U, E, L = [], [], [], [], [], []
    k = 0.0
    x = 0.0
    cq = 0.0
    for i in range(n):
        k += P[i]                                       # K = P + vorige K
        x += W[i]                                       # X = SUM($W$5:W)
        cq += Q[i]                                      # SUM($Q$5:Q)
        K.append(k)
        X.append(x)
        cum_q.append(cq)
        u = cq - x + U3                                 # U = SUM(Q) - X + $U$3
        U.append(u)
        e = E2 - u + E3                                 # E = $E$2 - U + $E$3
        E.append(e)
        L.append(k + e)                                 # L = K + E
    J = list(L)                                         # J = L
    V = [u if u < 0 else 0.0 for u in U]                # V = IF(U<0,U,0)

    # Pandlijst G (hangt af van vorige rij) en H, I, M, O
    G, H, I, M, O = [], [], [], [], []
    for i in range(n):
        if i == 0:
            g = F[0] - B15                              # G5 = F5 - $B$15
        else:
            g = F[i - 1] + G[i - 1] - S[i - 1] - B15    # G6 = F5 + G5 - S5 - $B$15
        G.append(g)
        H.append(g if g < 700000 else 700000)           # H = IF(G<700000,G,700000)
        I.append((H[i] if E[i] > 0 else 0.0) + S3)      # I = IF(E>0,H,0) + $S$3
        M.append(min(I[i], J[i]))                       # M = SMALL(I:J,1)
        if N[i] is None:                                # O = SMALL(M:N,1), lege cel wordt genegeerd
            O.append(M[i])
        else:
            O.append(min(M[i], N[i]))

    # T = S + O van de volgende rij (O109 is leeg = 0)
    T = [S[i] + (O[i + 1] if i + 1 < n else 0.0) for i in range(n)]

    # Kosten per week
    Z = [E[i] * AA2 * 7 for i in range(n)]              # Z = E * $AA$2 * 7
    AA = [z if z < Z[0] else Z[0] for z in Z]           # AA = IF(Z<$Z$5,Z,$Z$5)
    AB = [U[i] * AC2 * 7 for i in range(n)]             # AB = U * $AC$2 * 7
    AC = [b if b > 0 else 0.0 for b in AB]              # AC = IF(AB>0,AB,0)
    AD = [B2 * AD2 * 7 for _ in range(n)]               # AD = $B$2 * $AD$2 * 7
    AE = [B2 * AE2 * 7 for _ in range(n)]               # AE = $B$2 * $AE$2 * 7
    AG = [AA[i] + AC[i] + AD[i] for i in range(n)]      # AG = AA + AC + AD

    # Jaaroverzicht (AI:AQ, rij 5 = 1ste jaar, rij 6 = 2de jaar)
    AI = [sum(AA[0:52]), sum(AA[52:104])]
    AJ = [sum(AC[0:52]), sum(AC[52:104])]
    AK = [sum(AD[0:52]), sum(AD[52:104])]
    AL = [sum(AE[0:52]), sum(AE[52:104])]
    AO = [AI[j] + AJ[j] + AK[j] for j in range(2)]      # AO = SUM(AI:AK)
    AP = [(AO[j] / B4) * 100 if B4 != 0 else None for j in range(2)]
    AQ = [(AO[j] / B2) * 100 if B2 != 0 else None for j in range(2)]
    AO8 = (AO[0] + AO[1]) / 2
    AP8 = (AP[0] + AP[1]) / 2 if None not in AP else None
    AQ8 = (AQ[0] + AQ[1]) / 2 if None not in AQ else None

    weken = pd.DataFrame({
        "S": S,
        "T": T,
        "W": W,
    }, index=range(1, n + 1))

    jaren = pd.DataFrame({
        "AI": [AI[0], AI[1], None],
        "AJ": [AJ[0], AJ[1], None],
        "AK": [AK[0], AK[1], None],
        "AL": [AL[0], AL[1], None],
        "AO": [AO[0], AO[1], AO8],
        "AP": [AP[0], AP[1], AP8],
        "AQ": [AQ[0], AQ[1], AQ8],
    }, index=["1ste jaar", "2de jaar", "Gemiddeld"])

    return weken, jaren, achtergrond


def formatteer_getal(v, decimalen=2):
    if v is None or pd.isna(v):
        return ""
    return f"{v:,.{decimalen}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def maak_excel(stam_df, invoer_df, weken_df, jaren_df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        stam_df.to_excel(writer, sheet_name="Stamgegevens", index=False)
        pd.concat([invoer_df, weken_df], axis=1).to_excel(
            writer, sheet_name="Weekgegevens", index_label="Week"
        )
        jaren_df.to_excel(writer, sheet_name="Uitkomsten", index_label="")
    output.seek(0)
    return output


# ---------------------------------------------------------------------------
# APP
# ---------------------------------------------------------------------------
st.title("Debiteurenfinanciering Tool")

if st.button("Uitloggen"):
    st.session_state.logged_in = False
    st.rerun()


# Stamgegevens (blauwe cellen in de Excel): leeg, door jou in te vullen
st.subheader("Invoer stamgegevens")

col1, col2, col3 = st.columns(3)

with col1:
    B2 = st.number_input("Omzet verzekerbaar debiteuren", value=None, step=1.0,
                         format="%.2f", help="Excel-cel B2")
    B4 = st.number_input("Opos verz. Pandl", value=None, step=1.0,
                         format="%.2f", help="Excel-cel B4")
    B10 = st.number_input("Totaal omzet", value=None, step=1.0,
                          format="%.2f", help="Excel-cel B10")

with col2:
    AA3 = st.number_input("Bereidstellingsprov. %", value=None, step=0.1,
                          format="%.3f", help="Excel-cel AA3")
    AC3 = st.number_input("Rente %", value=None, step=0.1,
                          format="%.3f", help="Excel-cel AC3")

with col3:
    AD3 = st.number_input("Factorfee %", value=None, step=0.1,
                          format="%.3f", help="Excel-cel AD3")
    AE3 = st.number_input("Verzekering %", value=None, step=0.1,
                          format="%.3f", help="Excel-cel AE3")

stam = {"B2": B2, "B4": B4, "B10": B10,
        "AA3": AA3, "AC3": AC3, "AD3": AD3, "AE3": AE3}


# Weekgegevens: groene kolommen N, P en Q zijn invoer (leeg)
st.subheader("Weekgegevens")

if "basis_invoer" not in st.session_state:
    st.session_state.basis_invoer = pd.DataFrame(
        {
            "N": [float("nan")] * AANTAL_WEKEN,
            "P": [float("nan")] * AANTAL_WEKEN,
            "Q": [float("nan")] * AANTAL_WEKEN,
        },
        index=pd.RangeIndex(1, AANTAL_WEKEN + 1, name="Week"),
    )

invoer_df = st.data_editor(
    st.session_state.basis_invoer,
    key="weekinvoer",
    num_rows="fixed",
    use_container_width=True,
    height=400,
    column_config={
        "N": st.column_config.NumberColumn("Totaal bedrag ingelezen facturen", format="%.2f"),
        "P": st.column_config.NumberColumn("Debiteuren ontvangen", format="%.2f"),
        "Q": st.column_config.NumberColumn("Kredietopname", format="%.2f"),
    },
)


weken_df, jaren_df, achtergrond = bereken_model(stam, invoer_df)


st.subheader("Uitkomsten per week")
st.dataframe(
    weken_df,
    use_container_width=True,
    height=400,
    column_config={
        "S": st.column_config.NumberColumn("Uit te keren bedrag (laagste bedrag uitkeren)", format="%.2f"),
        "T": st.column_config.NumberColumn("T", format="%.2f"),
        "W": st.column_config.NumberColumn("Debiteuren ontvangen (kolom W)", format="%.2f"),
    },
)


st.subheader("Totalen")

weergave = pd.DataFrame(index=jaren_df.index)
namen = {
    "AI": "Totaal Bereid Prov.",
    "AJ": "Totaal Rente",
    "AK": "Factorfee",
    "AL": "Verzekering",
    "AO": "TOTAAL KOSTEN",
    "AP": "% V/D KREDIETLIMIT",
    "AQ": "% V/D OMZET",
}
for kolom, naam in namen.items():
    weergave[naam] = [
        formatteer_getal(v) if (v is not None and not pd.isna(v)) else
        ("" if kolom in ("AI", "AJ", "AK", "AL") and idx == "Gemiddeld" else FOUT_DEEL_NUL)
        for idx, v in jaren_df[kolom].items()
    ]
st.dataframe(weergave, use_container_width=True)


excel_file = maak_excel(
    pd.DataFrame({
        "Omschrijving": ["Omzet verzekerbaar debiteuren", "Opos verz. Pandl", "Totaal omzet",
                         "Bereidstellingsprov. %", "Rente %", "Factorfee %", "Verzekering %"],
        "Waarde": [B2, B4, B10, AA3, AC3, AD3, AE3],
    }),
    invoer_df.rename(columns={
        "N": "Totaal bedrag ingelezen facturen",
        "P": "Debiteuren ontvangen",
        "Q": "Kredietopname",
    }),
    weken_df.rename(columns={
        "S": "Uit te keren bedrag (laagste bedrag uitkeren)",
        "T": "T",
        "W": "Debiteuren ontvangen (kolom W)",
    }),
    jaren_df.rename(columns=namen),
)

st.download_button(
    label="Download Excel",
    data=excel_file,
    file_name="debiteurenfinanciering_tool.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)