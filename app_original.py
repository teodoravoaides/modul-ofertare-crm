
import streamlit as st
import pandas as pd
from datetime import date, datetime
from pathlib import Path

# ==========================================================
# CONFIGURARE
# ==========================================================

DB_FILE = Path("ofertare_database.xlsx")

SHEETS = {
    "clienti": "Clienti",
    "produse": "Produse",
    "oferte": "Oferte",
    "linii": "Linii_Oferta",
    "comenzi": "Comenzi",
    "notificari": "Notificari_Achizitii",
}

STATUSURI_OFERTA = [
    "Draft",
    "Trimisă",
    "În negociere",
    "Câștigată",
    "Pierdută",
    "Blocată"
]

MONede = ["RON", "EUR", "USD"]

TIP_PRODUS = [
    "Brand",
    "Private Label",
    "Vrac",
    "Trade",
    "Altul"
]


# ==========================================================
# INITIALIZARE BAZĂ DE DATE EXCEL
# ==========================================================

def init_database():
    """
    Creează automat baza de date Excel dacă nu există.
    Excelul funcționează ca o bază de date simplă.
    """
    if DB_FILE.exists():
        return

    clienti = pd.DataFrame([
        {"Client_ID": 1, "Client": "Lidl România", "Canal": "IKA", "Țară": "România"},
        {"Client_ID": 2, "Client": "Kaufland", "Canal": "IKA", "Țară": "România"},
        {"Client_ID": 3, "Client": "Metro", "Canal": "IKA", "Țară": "România"},
        {"Client_ID": 4, "Client": "Mega Image", "Canal": "IKA", "Țară": "România"},
        {"Client_ID": 5, "Client": "Client Export Germania", "Canal": "Export", "Țară": "Germania"},
    ])

    produse = pd.DataFrame([
        {"Produs_ID": 1, "Produs": "Miez de nucă 80% jumătăți", "Categorie": "Nucă", "Gramaj": "500g", "Ambalaj": "Pungă"},
        {"Produs_ID": 2, "Produs": "Miez de nucă sferturi", "Categorie": "Nucă", "Gramaj": "1kg", "Ambalaj": "Pungă"},
        {"Produs_ID": 3, "Produs": "Mix nuci și semințe", "Categorie": "Mix", "Gramaj": "200g", "Ambalaj": "Flowpack"},
        {"Produs_ID": 4, "Produs": "Semințe dovleac", "Categorie": "Semințe", "Gramaj": "250g", "Ambalaj": "Pungă"},
        {"Produs_ID": 5, "Produs": "Baton proteic nucă", "Categorie": "Batoane", "Gramaj": "40g", "Ambalaj": "Flowpack"},
    ])

    oferte = pd.DataFrame(columns=[
        "Oferta_ID",
        "Nr_Oferta",
        "Data_Oferta",
        "Client",
        "Canal",
        "Responsabil",
        "Status",
        "Moneda",
        "Valoare_Oferta",
        "Observatii",
        "Data_Creare"
    ])

    linii = pd.DataFrame(columns=[
        "Linie_ID",
        "Oferta_ID",
        "Produs",
        "Tip_Produs",
        "Gramaj",
        "Ambalaj",
        "Cantitate_Ofertata",
        "Pret_Unitar",
        "Valoare_Linie",
        "Termen_Livrare"
    ])

    comenzi = pd.DataFrame(columns=[
        "Comanda_ID",
        "Oferta_ID",
        "Nr_Oferta",
        "Client",
        "Data_Comanda",
        "Status_Comanda",
        "Cantitate_Totala",
        "Cantitate_Livrata",
        "Cantitate_Ramasa",
        "Valoare_Comanda",
        "Observatii"
    ])

    notificari = pd.DataFrame(columns=[
        "Notificare_ID",
        "Oferta_ID",
        "Nr_Oferta",
        "Departament",
        "Mesaj",
        "Status_Notificare",
        "Data_Notificare"
    ])

    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as writer:
        clienti.to_excel(writer, sheet_name=SHEETS["clienti"], index=False)
        produse.to_excel(writer, sheet_name=SHEETS["produse"], index=False)
        oferte.to_excel(writer, sheet_name=SHEETS["oferte"], index=False)
        linii.to_excel(writer, sheet_name=SHEETS["linii"], index=False)
        comenzi.to_excel(writer, sheet_name=SHEETS["comenzi"], index=False)
        notificari.to_excel(writer, sheet_name=SHEETS["notificari"], index=False)


# ==========================================================
# FUNCȚII DE CITIRE / SALVARE
# ==========================================================

def read_sheet(sheet_name):
    init_database()
    try:
        return pd.read_excel(DB_FILE, sheet_name=sheet_name)
    except Exception:
        return pd.DataFrame()


def save_all_sheets(clienti, produse, oferte, linii, comenzi, notificari):
    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as writer:
        clienti.to_excel(writer, sheet_name=SHEETS["clienti"], index=False)
        produse.to_excel(writer, sheet_name=SHEETS["produse"], index=False)
        oferte.to_excel(writer, sheet_name=SHEETS["oferte"], index=False)
        linii.to_excel(writer, sheet_name=SHEETS["linii"], index=False)
        comenzi.to_excel(writer, sheet_name=SHEETS["comenzi"], index=False)
        notificari.to_excel(writer, sheet_name=SHEETS["notificari"], index=False)


def next_id(df, column_name):
    if df.empty or column_name not in df.columns or df[column_name].dropna().empty:
        return 1
    return int(df[column_name].max()) + 1


def generate_offer_number(oferte):
    year = datetime.now().year
    next_number = len(oferte) + 1
    return f"OF-{year}-{next_number:04d}"


# ==========================================================
# AUTOMATIZARE: OFERTĂ CÂȘTIGATĂ -> COMANDĂ + NOTIFICARE
# ==========================================================

def genereaza_comanda_si_notificari(oferta_id, clienti, produse, oferte, linii, comenzi, notificari):
    """
    Dacă oferta este câștigată, sistemul generează automat:
    1. comandă;
    2. notificare către achiziții;
    3. notificare către producție.
    """

    oferta = oferte[oferte["Oferta_ID"] == oferta_id]

    if oferta.empty:
        return comenzi, notificari

    oferta = oferta.iloc[0]

    # verificăm dacă deja există comandă pentru această ofertă
    if not comenzi.empty and oferta_id in comenzi["Oferta_ID"].values:
        return comenzi, notificari

    linii_oferta = linii[linii["Oferta_ID"] == oferta_id]

    cantitate_totala = linii_oferta["Cantitate_Ofertata"].sum()
    valoare_comanda = linii_oferta["Valoare_Linie"].sum()

    comanda_noua = {
        "Comanda_ID": next_id(comenzi, "Comanda_ID"),
        "Oferta_ID": oferta_id,
        "Nr_Oferta": oferta["Nr_Oferta"],
        "Client": oferta["Client"],
        "Data_Comanda": date.today(),
        "Status_Comanda": "Nouă",
        "Cantitate_Totala": cantitate_totala,
        "Cantitate_Livrata": 0,
        "Cantitate_Ramasa": cantitate_totala,
        "Valoare_Comanda": valoare_comanda,
        "Observatii": "Comandă generată automat din ofertă câștigată."
    }

    comenzi = pd.concat([comenzi, pd.DataFrame([comanda_noua])], ignore_index=True)

    produse_text = ", ".join(linii_oferta["Produs"].astype(str).unique())

    notificare_achizitii = {
        "Notificare_ID": next_id(notificari, "Notificare_ID"),
        "Oferta_ID": oferta_id,
        "Nr_Oferta": oferta["Nr_Oferta"],
        "Departament": "Achiziții",
        "Mesaj": f"Oferta {oferta['Nr_Oferta']} pentru clientul {oferta['Client']} a fost câștigată. Verificați necesarul de materie primă și ambalaje pentru: {produse_text}.",
        "Status_Notificare": "Nouă",
        "Data_Notificare": date.today()
    }

    notificare_productie = {
        "Notificare_ID": next_id(notificari, "Notificare_ID") + 1,
        "Oferta_ID": oferta_id,
        "Nr_Oferta": oferta["Nr_Oferta"],
        "Departament": "Producție",
        "Mesaj": f"Oferta {oferta['Nr_Oferta']} a fost transformată în comandă. Verificați disponibilitatea capacității de producție pentru cantitatea totală de {cantitate_totala}.",
        "Status_Notificare": "Nouă",
        "Data_Notificare": date.today()
    }

    notificari = pd.concat(
        [notificari, pd.DataFrame([notificare_achizitii, notificare_productie])],
        ignore_index=True
    )

    return comenzi, notificari


# ==========================================================
# INTERFAȚĂ STREAMLIT
# ==========================================================

st.set_page_config(
    page_title="Simulator Modul Ofertare",
    layout="wide"
)

init_database()

clienti = read_sheet(SHEETS["clienti"])
produse = read_sheet(SHEETS["produse"])
oferte = read_sheet(SHEETS["oferte"])
linii = read_sheet(SHEETS["linii"])
comenzi = read_sheet(SHEETS["comenzi"])
notificari = read_sheet(SHEETS["notificari"])

st.title("Simulator Modul Ofertare CRM")
st.caption("Excelul este baza de date, iar platforma permite introducerea ofertelor și generarea automată a comenzilor/notificărilor.")

menu = st.sidebar.radio(
    "Meniu",
    [
        "1. Creează ofertă",
        "2. Vizualizează oferte",
        "3. Actualizează status ofertă",
        "4. Comenzi generate",
        "5. Notificări",
        "6. Bază date Excel"
    ]
)


# ==========================================================
# 1. CREEAZĂ OFERTĂ
# ==========================================================

if menu == "1. Creează ofertă":
    st.header("Creează ofertă nouă")

    with st.form("formular_oferta"):
        col1, col2, col3 = st.columns(3)

        with col1:
            nr_oferta = st.text_input("Nr. ofertă", value=generate_offer_number(oferte))
            client_selectat = st.selectbox("Client", clienti["Client"].tolist())
            responsabil = st.text_input("Responsabil", value="Anca")

        client_info = clienti[clienti["Client"] == client_selectat].iloc[0]
        canal = client_info["Canal"]

        with col2:
            data_oferta = st.date_input("Data ofertă", value=date.today())
            moneda = st.selectbox("Monedă", MONede)
            status = st.selectbox("Status ofertă", STATUSURI_OFERTA)

        with col3:
            observatii = st.text_area("Observații ofertă")

        st.subheader("Produs ofertat")

        col4, col5, col6 = st.columns(3)

        with col4:
            produs_selectat = st.selectbox("Produs", produse["Produs"].tolist())
            tip_produs = st.selectbox("Tip produs", TIP_PRODUS)

        produs_info = produse[produse["Produs"] == produs_selectat].iloc[0]

        with col5:
            gramaj = st.text_input("Gramaj", value=str(produs_info["Gramaj"]))
            ambalaj = st.text_input("Ambalaj", value=str(produs_info["Ambalaj"]))

        with col6:
            cantitate = st.number_input("Cantitate ofertată", min_value=0.0, step=100.0)
            pret_unitar = st.number_input("Preț unitar", min_value=0.0, step=0.01)
            termen_livrare = st.date_input("Termen livrare", value=date.today())

        valoare_linie = cantitate * pret_unitar

        st.info(f"Valoare calculată linie: {valoare_linie:,.2f} {moneda}")

        submitted = st.form_submit_button("Salvează oferta în Excel")

    if submitted:
        if not client_selectat or not produs_selectat or cantitate <= 0 or pret_unitar <= 0:
            st.error("Completează clientul, produsul, cantitatea și prețul unitar.")
        else:
            oferta_id = next_id(oferte, "Oferta_ID")
            linie_id = next_id(linii, "Linie_ID")

            oferta_noua = {
                "Oferta_ID": oferta_id,
                "Nr_Oferta": nr_oferta,
                "Data_Oferta": data_oferta,
                "Client": client_selectat,
                "Canal": canal,
                "Responsabil": responsabil,
                "Status": status,
                "Moneda": moneda,
                "Valoare_Oferta": valoare_linie,
                "Observatii": observatii,
                "Data_Creare": datetime.now()
            }

            linie_noua = {
                "Linie_ID": linie_id,
                "Oferta_ID": oferta_id,
                "Produs": produs_selectat,
                "Tip_Produs": tip_produs,
                "Gramaj": gramaj,
                "Ambalaj": ambalaj,
                "Cantitate_Ofertata": cantitate,
                "Pret_Unitar": pret_unitar,
                "Valoare_Linie": valoare_linie,
                "Termen_Livrare": termen_livrare
            }

            oferte = pd.concat([oferte, pd.DataFrame([oferta_noua])], ignore_index=True)
            linii = pd.concat([linii, pd.DataFrame([linie_noua])], ignore_index=True)

            if status == "Câștigată":
                comenzi, notificari = genereaza_comanda_si_notificari(
                    oferta_id, clienti, produse, oferte, linii, comenzi, notificari
                )

            save_all_sheets(clienti, produse, oferte, linii, comenzi, notificari)

            st.success("Oferta a fost salvată în Excel.")
            if status == "Câștigată":
                st.success("Pentru oferta câștigată s-au generat automat comanda și notificările către achiziții/producție.")


# ==========================================================
# 2. VIZUALIZEAZĂ OFERTE
# ==========================================================

elif menu == "2. Vizualizează oferte":
    st.header("Oferte existente")

    if oferte.empty:
        st.warning("Nu există oferte salvate încă.")
    else:
        col1, col2 = st.columns(2)

        with col1:
            status_filtru = st.multiselect(
                "Filtru status",
                options=sorted(oferte["Status"].dropna().unique()),
                default=sorted(oferte["Status"].dropna().unique())
            )

        with col2:
            client_filtru = st.multiselect(
                "Filtru client",
                options=sorted(oferte["Client"].dropna().unique()),
                default=sorted(oferte["Client"].dropna().unique())
            )

        df_filtrat = oferte[
            oferte["Status"].isin(status_filtru) &
            oferte["Client"].isin(client_filtru)
        ]

        st.dataframe(df_filtrat, use_container_width=True)

        st.subheader("Linii ofertă")
        st.dataframe(linii, use_container_width=True)

        st.subheader("Indicatori rapizi")
        k1, k2, k3 = st.columns(3)
        k1.metric("Număr oferte", len(oferte))
        k2.metric("Valoare totală ofertată", f"{oferte['Valoare_Oferta'].sum():,.2f}")
        k3.metric("Oferte câștigate", len(oferte[oferte["Status"] == "Câștigată"]))

        raport = oferte.groupby("Status")["Valoare_Oferta"].sum().reset_index()
        st.bar_chart(raport.set_index("Status"))


# ==========================================================
# 3. ACTUALIZEAZĂ STATUS OFERTĂ
# ==========================================================

elif menu == "3. Actualizează status ofertă":
    st.header("Actualizează status ofertă")

    if oferte.empty:
        st.warning("Nu există oferte de actualizat.")
    else:
        oferta_selectata = st.selectbox(
            "Alege oferta",
            oferte["Nr_Oferta"].tolist()
        )

        oferta_curenta = oferte[oferte["Nr_Oferta"] == oferta_selectata].iloc[0]

        st.write("Status curent:", oferta_curenta["Status"])
        st.write("Client:", oferta_curenta["Client"])
        st.write("Valoare ofertă:", oferta_curenta["Valoare_Oferta"])

        status_nou = st.selectbox(
            "Status nou",
            STATUSURI_OFERTA,
            index=STATUSURI_OFERTA.index(oferta_curenta["Status"]) if oferta_curenta["Status"] in STATUSURI_OFERTA else 0
        )

        if st.button("Actualizează status și rulează automatizările"):
            oferta_id = int(oferta_curenta["Oferta_ID"])

            oferte.loc[oferte["Oferta_ID"] == oferta_id, "Status"] = status_nou

            if status_nou == "Câștigată":
                comenzi, notificari = genereaza_comanda_si_notificari(
                    oferta_id, clienti, produse, oferte, linii, comenzi, notificari
                )

            save_all_sheets(clienti, produse, oferte, linii, comenzi, notificari)

            st.success("Statusul a fost actualizat în Excel.")
            if status_nou == "Câștigată":
                st.success("S-au generat automat comanda și notificările, dacă nu existau deja.")


# ==========================================================
# 4. COMENZI GENERATE
# ==========================================================

elif menu == "4. Comenzi generate":
    st.header("Comenzi generate automat")

    if comenzi.empty:
        st.warning("Nu există comenzi generate.")
    else:
        st.dataframe(comenzi, use_container_width=True)

        st.subheader("Actualizare livrare parțială")

        comanda_selectata = st.selectbox(
            "Alege comanda",
            comenzi["Comanda_ID"].tolist()
        )

        cantitate_livrata_noua = st.number_input(
            "Cantitate livrată acum",
            min_value=0.0,
            step=100.0
        )

        if st.button("Actualizează cantitatea livrată"):
            idx = comenzi[comenzi["Comanda_ID"] == comanda_selectata].index[0]

            cantitate_totala = float(comenzi.loc[idx, "Cantitate_Totala"])
            cantitate_livrata_existenta = float(comenzi.loc[idx, "Cantitate_Livrata"])
            cantitate_livrata_total = cantitate_livrata_existenta + cantitate_livrata_noua
            cantitate_ramasa = max(cantitate_totala - cantitate_livrata_total, 0)

            comenzi.loc[idx, "Cantitate_Livrata"] = cantitate_livrata_total
            comenzi.loc[idx, "Cantitate_Ramasa"] = cantitate_ramasa

            if cantitate_ramasa == 0:
                comenzi.loc[idx, "Status_Comanda"] = "Livrată complet"
            elif cantitate_livrata_total > 0:
                comenzi.loc[idx, "Status_Comanda"] = "Livrată parțial"

            save_all_sheets(clienti, produse, oferte, linii, comenzi, notificari)

            st.success("Cantitatea livrată și cantitatea rămasă au fost actualizate în Excel.")


# ==========================================================
# 5. NOTIFICĂRI
# ==========================================================

elif menu == "5. Notificări":
    st.header("Notificări generate automat")

    if notificari.empty:
        st.warning("Nu există notificări.")
    else:
        st.dataframe(notificari, use_container_width=True)


# ==========================================================
# 6. BAZĂ DATE EXCEL
# ==========================================================

elif menu == "6. Bază date Excel":
    st.header("Descarcă baza de date Excel")

    st.write(f"Fișier folosit ca bază de date: `{DB_FILE}`")

    with open(DB_FILE, "rb") as f:
        st.download_button(
            label="Descarcă Excel baza de date",
            data=f,
            file_name="ofertare_database.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    st.subheader("Foi disponibile")
    st.write(list(SHEETS.values()))
