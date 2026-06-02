import streamlit as st
import pandas as pd
from datetime import date, datetime
from pathlib import Path

DB_FILE = Path("ofertare_database.xlsx")

SHEETS = {
    "clienti": "Clienti",
    "produse": "Produse",
    "oferte": "Oferte",
    "linii": "Linii_Oferta",
    "livrari": "Livrari",
    "validari": "Validari_Interne",
    "comenzi": "Comenzi",
    "notificari": "Notificari",
}

STATUSURI_OFERTA = [
    "Ofertă nouă",
    "În analiză internă",
    "În aprobare",
    "Transmisă către client",
    "În negociere",
    "Câștigată",
    "Blocată",
    "Pierdută",
]

TIP_PRODUS = ["Brand", "Private Label", "Vrac", "Trade"]
MONede = ["RON", "EUR", "USD"]
DEPARTAMENTE = ["Vânzări", "Achiziții", "Producție", "Comercial", "R&D"]

st.set_page_config(page_title="Modul Ofertare CRM", layout="wide")

# CSS simplu pentru aspect de platformă
st.markdown(
    """
    <style>
    .main-title {font-size: 34px; font-weight: 800; margin-bottom: 4px;}
    .subtitle {font-size: 15px; color: #667085; margin-bottom: 20px;}
    .box {padding: 18px; border-radius: 16px; border: 1px solid #e5e7eb; background: #ffffff;}
    .ok {padding: 10px 14px; border-radius: 12px; background: #ecfdf3; color: #027a48; font-weight: 600;}
    .warn {padding: 10px 14px; border-radius: 12px; background: #fffaeb; color: #b54708; font-weight: 600;}
    </style>
    """,
    unsafe_allow_html=True,
)


def init_database():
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
        {"Produs_ID": 1, "Produs": "Miez de nucă 80% jumătăți", "Categorie": "Nucă", "Gramaj": "500g", "Ambalaj": "Pungă", "Cost_Standard": 18.50, "Cantitate_Minima": 500},
        {"Produs_ID": 2, "Produs": "Miez de nucă sferturi", "Categorie": "Nucă", "Gramaj": "1kg", "Ambalaj": "Pungă", "Cost_Standard": 29.70, "Cantitate_Minima": 300},
        {"Produs_ID": 3, "Produs": "Mix nuci și semințe", "Categorie": "Mix", "Gramaj": "200g", "Ambalaj": "Flowpack", "Cost_Standard": 7.20, "Cantitate_Minima": 1000},
        {"Produs_ID": 4, "Produs": "Semințe dovleac", "Categorie": "Semințe", "Gramaj": "250g", "Ambalaj": "Pungă", "Cost_Standard": 5.40, "Cantitate_Minima": 1000},
        {"Produs_ID": 5, "Produs": "Baton proteic nucă", "Categorie": "Batoane", "Gramaj": "40g", "Ambalaj": "Flowpack", "Cost_Standard": 2.10, "Cantitate_Minima": 5000},
    ])

    tables = {
        SHEETS["clienti"]: clienti,
        SHEETS["produse"]: produse,
        SHEETS["oferte"]: pd.DataFrame(columns=[
            "Oferta_ID", "Nr_Oferta", "Data_Oferta", "Client", "Canal", "Responsabil",
            "Tip_Oferta", "Status", "Moneda", "Valoare_Oferta", "Cost_Estimat", "Marja_Estimata",
            "Marja_%", "Forecast_Cantitativ", "Forecast_Valoric", "Analize_Necesare",
            "Tip_Analize", "Conditii_Comerciale", "Observatii", "Data_Creare"
        ]),
        SHEETS["linii"]: pd.DataFrame(columns=[
            "Linie_ID", "Oferta_ID", "Produs", "Tip_Produs", "Gramaj", "Ambalaj",
            "Cantitate_Ofertata", "Pret_Unitar", "Valoare_Linie", "Termen_Livrare"
        ]),
        SHEETS["livrari"]: pd.DataFrame(columns=[
            "Livrare_ID", "Oferta_ID", "Tip_Livrare", "Data_Livrare", "Cantitate_Livrare"
        ]),
        SHEETS["validari"]: pd.DataFrame(columns=[
            "Validare_ID", "Oferta_ID", "Departament", "Status_Validare", "Responsabil", "Comentarii", "Data_Validare"
        ]),
        SHEETS["comenzi"]: pd.DataFrame(columns=[
            "Comanda_ID", "Oferta_ID", "Nr_Oferta", "Client", "Data_Comanda", "Status_Comanda",
            "Cantitate_Ofertata", "Cantitate_Comandata", "Cantitate_Livrata", "Cantitate_Ramasa", "Valoare_Comanda", "Observatii"
        ]),
        SHEETS["notificari"]: pd.DataFrame(columns=[
            "Notificare_ID", "Oferta_ID", "Nr_Oferta", "Departament", "Mesaj", "Status_Notificare", "Data_Notificare"
        ]),
    }

    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as writer:
        for sheet_name, df in tables.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)


def read_sheet(sheet_name: str) -> pd.DataFrame:
    init_database()
    return pd.read_excel(DB_FILE, sheet_name=sheet_name)


def save_sheets(data: dict):
    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as writer:
        for sheet_name, df in data.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)


def load_data():
    return {sheet: read_sheet(sheet) for sheet in SHEETS.values()}


def next_id(df: pd.DataFrame, column_name: str) -> int:
    if df.empty or column_name not in df.columns or df[column_name].dropna().empty:
        return 1
    return int(pd.to_numeric(df[column_name], errors="coerce").max()) + 1


def generate_offer_number(oferte: pd.DataFrame) -> str:
    year = datetime.now().year
    return f"OF-{year}-{len(oferte) + 1:04d}"


def genereaza_comanda_si_notificari(oferta_id: int, data: dict, cantitate_comandata: float | None = None):
    oferte = data[SHEETS["oferte"]]
    linii = data[SHEETS["linii"]]
    comenzi = data[SHEETS["comenzi"]]
    notificari = data[SHEETS["notificari"]]

    oferta_df = oferte[oferte["Oferta_ID"] == oferta_id]
    if oferta_df.empty:
        return data

    if not comenzi.empty and oferta_id in comenzi["Oferta_ID"].values:
        return data

    oferta = oferta_df.iloc[0]
    linii_oferta = linii[linii["Oferta_ID"] == oferta_id]
    cantitate_ofertata = float(linii_oferta["Cantitate_Ofertata"].sum())
    valoare_ofertata = float(linii_oferta["Valoare_Linie"].sum())
    cantitate_comandata = cantitate_ofertata if cantitate_comandata is None else float(cantitate_comandata)
    cantitate_comandata = min(cantitate_comandata, cantitate_ofertata)
    factor = cantitate_comandata / cantitate_ofertata if cantitate_ofertata else 0
    valoare_comanda = valoare_ofertata * factor

    comanda = {
        "Comanda_ID": next_id(comenzi, "Comanda_ID"),
        "Oferta_ID": oferta_id,
        "Nr_Oferta": oferta["Nr_Oferta"],
        "Client": oferta["Client"],
        "Data_Comanda": date.today(),
        "Status_Comanda": "Nouă",
        "Cantitate_Ofertata": cantitate_ofertata,
        "Cantitate_Comandata": cantitate_comandata,
        "Cantitate_Livrata": 0,
        "Cantitate_Ramasa": cantitate_comandata,
        "Valoare_Comanda": valoare_comanda,
        "Observatii": "Comandă generată automat din ofertă câștigată."
    }
    data[SHEETS["comenzi"]] = pd.concat([comenzi, pd.DataFrame([comanda])], ignore_index=True)

    produse_text = ", ".join(linii_oferta["Produs"].astype(str).unique())
    notif_base = next_id(notificari, "Notificare_ID")
    notificari_noi = [
        {
            "Notificare_ID": notif_base,
            "Oferta_ID": oferta_id,
            "Nr_Oferta": oferta["Nr_Oferta"],
            "Departament": "Achiziții",
            "Mesaj": f"Oferta {oferta['Nr_Oferta']} a fost câștigată pentru {oferta['Client']}. Verificați necesarul de materie primă și ambalaje pentru: {produse_text}.",
            "Status_Notificare": "Nouă",
            "Data_Notificare": date.today(),
        },
        {
            "Notificare_ID": notif_base + 1,
            "Oferta_ID": oferta_id,
            "Nr_Oferta": oferta["Nr_Oferta"],
            "Departament": "Producție",
            "Mesaj": f"Oferta {oferta['Nr_Oferta']} a fost transformată în comandă. Verificați planificarea pentru cantitatea comandată de {cantitate_comandata:,.0f}.",
            "Status_Notificare": "Nouă",
            "Data_Notificare": date.today(),
        },
    ]
    data[SHEETS["notificari"]] = pd.concat([notificari, pd.DataFrame(notificari_noi)], ignore_index=True)
    return data


init_database()
data = load_data()
clienti = data[SHEETS["clienti"]]
produse = data[SHEETS["produse"]]
oferte = data[SHEETS["oferte"]]
linii = data[SHEETS["linii"]]

st.markdown('<div class="main-title">Modul Ofertare CRM</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">Platformă demo: introducere ofertă, validare internă, transformare în comandă, notificări și raportare.</div>', unsafe_allow_html=True)

with st.sidebar:
    st.header("Meniu")
    menu = st.radio("Alege secțiunea", [
        "Dashboard",
        "Creează ofertă",
        "Ofertă generată",
        "Validări interne",
        "Actualizează status",
        "Comenzi și livrări",
        "Notificări",
        "Bază date Excel",
    ])

if menu == "Dashboard":
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Oferte", len(oferte))
    c2.metric("Câștigate", len(oferte[oferte["Status"] == "Câștigată"]) if not oferte.empty else 0)
    c3.metric("Valoare ofertată", f"{oferte['Valoare_Oferta'].sum():,.2f}" if not oferte.empty else "0")
    c4.metric("Comenzi", len(data[SHEETS["comenzi"]]))

    if not oferte.empty:
        st.subheader("Oferte pe status")
        raport = oferte.groupby("Status")["Valoare_Oferta"].sum().reset_index()
        st.bar_chart(raport.set_index("Status"))
        st.subheader("Lista ofertelor")
        st.dataframe(oferte, use_container_width=True)
    else:
        st.info("Nu există oferte salvate încă.")

elif menu == "Creează ofertă":
    st.header("Creează ofertă nouă")

    with st.form("formular_oferta"):
        col1, col2, col3 = st.columns(3)
        with col1:
            nr_oferta = st.text_input("Nr. ofertă", value=generate_offer_number(oferte))
            client_selectat = st.selectbox("Client", clienti["Client"].tolist())
            responsabil = st.text_input("Responsabil", value="Anca")
        with col2:
            tip_oferta = st.selectbox("Tip ofertă", TIP_PRODUS)
            data_oferta = st.date_input("Data ofertă", value=date.today())
            status = st.selectbox("Status", STATUSURI_OFERTA, index=0)
        with col3:
            moneda = st.selectbox("Monedă", MONede)
            forecast_cantitativ = st.number_input("Forecast cantitativ", min_value=0.0, step=100.0)
            forecast_valoric = st.number_input("Forecast valoric", min_value=0.0, step=1000.0)

        st.subheader("Produs și condiții comerciale")
        col4, col5, col6 = st.columns(3)
        with col4:
            produs_selectat = st.selectbox("Produs existent", produse["Produs"].tolist())
            tip_produs = st.selectbox("Tip produs", TIP_PRODUS)
        produs_info = produse[produse["Produs"] == produs_selectat].iloc[0]
        with col5:
            gramaj = st.text_input("Gramaj", value=str(produs_info["Gramaj"]))
            ambalaj = st.text_input("Ambalaj", value=str(produs_info["Ambalaj"]))
            cantitate = st.number_input("Cantitate ofertată", min_value=0.0, step=100.0)
        with col6:
            pret_unitar = st.number_input("Preț unitar", min_value=0.0, step=0.01)
            termen_livrare = st.date_input("Termen livrare", value=date.today())
            tip_livrare = st.selectbox("Tip livrare", ["Livrare unică", "Livrări multiple"])

        st.subheader("Analize și observații")
        col7, col8 = st.columns(2)
        with col7:
            analize_necesare = st.selectbox("Analize necesare?", ["Nu", "Da"])
            tip_analize = st.text_input("Tip analize", value="Umiditate, calibru, culoare" if analize_necesare == "Da" else "")
        with col8:
            conditii = st.text_area("Condiții comerciale", value="Preț valabil 30 de zile. Livrare conform disponibilității de producție.")
            observatii = st.text_area("Observații", value="")

        valoare_linie = float(cantitate) * float(pret_unitar)
        cost_estimat = float(cantitate) * float(produs_info["Cost_Standard"])
        marja = valoare_linie - cost_estimat
        marja_pct = (marja / valoare_linie * 100) if valoare_linie else 0

        st.info(f"Valoare ofertă: {valoare_linie:,.2f} {moneda} | Cost estimat: {cost_estimat:,.2f} | Marjă estimată: {marja:,.2f} ({marja_pct:.1f}%)")

        submitted = st.form_submit_button("Salvează oferta și generează fișa")

    if submitted:
        cantitate_minima = float(produs_info["Cantitate_Minima"])
        if cantitate <= 0 or pret_unitar <= 0:
            st.error("Completează cantitatea și prețul unitar.")
        elif cantitate < cantitate_minima:
            st.error(f"Cantitatea este sub limita minimă pentru produs. Minim acceptat: {cantitate_minima:,.0f}.")
        else:
            oferta_id = next_id(oferte, "Oferta_ID")
            canal = clienti[clienti["Client"] == client_selectat].iloc[0]["Canal"]

            oferta = {
                "Oferta_ID": oferta_id,
                "Nr_Oferta": nr_oferta,
                "Data_Oferta": data_oferta,
                "Client": client_selectat,
                "Canal": canal,
                "Responsabil": responsabil,
                "Tip_Oferta": tip_oferta,
                "Status": status,
                "Moneda": moneda,
                "Valoare_Oferta": valoare_linie,
                "Cost_Estimat": cost_estimat,
                "Marja_Estimata": marja,
                "Marja_%": marja_pct,
                "Forecast_Cantitativ": forecast_cantitativ,
                "Forecast_Valoric": forecast_valoric,
                "Analize_Necesare": analize_necesare,
                "Tip_Analize": tip_analize,
                "Conditii_Comerciale": conditii,
                "Observatii": observatii,
                "Data_Creare": datetime.now(),
            }
            linie = {
                "Linie_ID": next_id(linii, "Linie_ID"),
                "Oferta_ID": oferta_id,
                "Produs": produs_selectat,
                "Tip_Produs": tip_produs,
                "Gramaj": gramaj,
                "Ambalaj": ambalaj,
                "Cantitate_Ofertata": cantitate,
                "Pret_Unitar": pret_unitar,
                "Valoare_Linie": valoare_linie,
                "Termen_Livrare": termen_livrare,
            }
            livrare = {
                "Livrare_ID": next_id(data[SHEETS["livrari"]], "Livrare_ID"),
                "Oferta_ID": oferta_id,
                "Tip_Livrare": tip_livrare,
                "Data_Livrare": termen_livrare,
                "Cantitate_Livrare": cantitate,
            }

            data[SHEETS["oferte"]] = pd.concat([oferte, pd.DataFrame([oferta])], ignore_index=True)
            data[SHEETS["linii"]] = pd.concat([linii, pd.DataFrame([linie])], ignore_index=True)
            data[SHEETS["livrari"]] = pd.concat([data[SHEETS["livrari"]], pd.DataFrame([livrare])], ignore_index=True)

            validari_noi = []
            for dep in DEPARTAMENTE:
                status_validare = "Nu se aplică" if dep == "R&D" and analize_necesare == "Nu" else "În așteptare"
                validari_noi.append({
                    "Validare_ID": next_id(data[SHEETS["validari"]], "Validare_ID") + len(validari_noi),
                    "Oferta_ID": oferta_id,
                    "Departament": dep,
                    "Status_Validare": status_validare,
                    "Responsabil": "",
                    "Comentarii": "",
                    "Data_Validare": "",
                })
            data[SHEETS["validari"]] = pd.concat([data[SHEETS["validari"]], pd.DataFrame(validari_noi)], ignore_index=True)

            if status == "Câștigată":
                data = genereaza_comanda_si_notificari(oferta_id, data)

            save_sheets(data)
            st.success("Oferta a fost salvată. Fișa ofertei este disponibilă în meniul «Ofertă generată».")

elif menu == "Ofertă generată":
    st.header("Fișă ofertă generată")
    oferte = data[SHEETS["oferte"]]
    if oferte.empty:
        st.info("Nu există oferte generate.")
    else:
        nr = st.selectbox("Selectează oferta", oferte["Nr_Oferta"].tolist())
        oferta = oferte[oferte["Nr_Oferta"] == nr].iloc[0]
        linie = data[SHEETS["linii"]][data[SHEETS["linii"]]["Oferta_ID"] == oferta["Oferta_ID"]].iloc[0]

        st.markdown("---")
        col1, col2 = st.columns([2, 1])
        with col1:
            st.subheader("Transilvania Nuts - Ofertă comercială")
            st.write(f"**Nr. ofertă:** {oferta['Nr_Oferta']}")
            st.write(f"**Client:** {oferta['Client']} / {oferta['Canal']}")
            st.write(f"**Tip ofertă:** {oferta['Tip_Oferta']}")
            st.write(f"**Status:** {oferta['Status']}")
        with col2:
            st.metric("Valoare ofertă", f"{oferta['Valoare_Oferta']:,.2f} {oferta['Moneda']}")
            st.metric("Marjă estimată", f"{oferta['Marja_%']:.1f}%")

        st.dataframe(pd.DataFrame([linie]), use_container_width=True)
        st.write("**Condiții comerciale:**", oferta["Conditii_Comerciale"])
        st.write("**Observații:**", oferta["Observatii"])

elif menu == "Validări interne":
    st.header("Validări interne pe departamente")
    validari = data[SHEETS["validari"]]
    if validari.empty:
        st.info("Nu există validări generate.")
    else:
        st.dataframe(validari, use_container_width=True)

elif menu == "Actualizează status":
    st.header("Actualizează status ofertă")
    oferte = data[SHEETS["oferte"]]
    if oferte.empty:
        st.info("Nu există oferte.")
    else:
        nr = st.selectbox("Oferta", oferte["Nr_Oferta"].tolist())
        oferta = oferte[oferte["Nr_Oferta"] == nr].iloc[0]
        status_nou = st.selectbox("Status nou", STATUSURI_OFERTA, index=STATUSURI_OFERTA.index(oferta["Status"]) if oferta["Status"] in STATUSURI_OFERTA else 0)
        cantitate_ofertata = float(data[SHEETS["linii"]][data[SHEETS["linii"]]["Oferta_ID"] == oferta["Oferta_ID"]]["Cantitate_Ofertata"].sum())
        cantitate_comandata = st.number_input("Cantitate acceptată/comandată", min_value=0.0, max_value=cantitate_ofertata, value=cantitate_ofertata, step=100.0)
        if st.button("Actualizează"):
            oferta_id = int(oferta["Oferta_ID"])
            data[SHEETS["oferte"]].loc[data[SHEETS["oferte"]]["Oferta_ID"] == oferta_id, "Status"] = status_nou
            if status_nou == "Câștigată":
                data = genereaza_comanda_si_notificari(oferta_id, data, cantitate_comandata)
            save_sheets(data)
            st.success("Status actualizat. Dacă oferta este câștigată, sistemul generează comanda și notificările.")

elif menu == "Comenzi și livrări":
    st.header("Comenzi generate și livrări")
    comenzi = data[SHEETS["comenzi"]]
    if comenzi.empty:
        st.info("Nu există comenzi generate.")
    else:
        st.dataframe(comenzi, use_container_width=True)
        comanda_id = st.selectbox("Alege comanda", comenzi["Comanda_ID"].tolist())
        cantitate_livrata = st.number_input("Cantitate livrată acum", min_value=0.0, step=100.0)
        if st.button("Actualizează livrare"):
            idx = data[SHEETS["comenzi"]][data[SHEETS["comenzi"]]["Comanda_ID"] == comanda_id].index[0]
            livrat_total = float(data[SHEETS["comenzi"]].loc[idx, "Cantitate_Livrata"]) + cantitate_livrata
            comandat = float(data[SHEETS["comenzi"]].loc[idx, "Cantitate_Comandata"])
            ramas = max(comandat - livrat_total, 0)
            data[SHEETS["comenzi"]].loc[idx, "Cantitate_Livrata"] = livrat_total
            data[SHEETS["comenzi"]].loc[idx, "Cantitate_Ramasa"] = ramas
            data[SHEETS["comenzi"]].loc[idx, "Status_Comanda"] = "Livrată complet" if ramas == 0 else "Livrată parțial"
            save_sheets(data)
            st.success("Livrarea a fost actualizată.")

elif menu == "Notificări":
    st.header("Notificări")
    notificari = data[SHEETS["notificari"]]
    if notificari.empty:
        st.info("Nu există notificări.")
    else:
        st.dataframe(notificari, use_container_width=True)

elif menu == "Bază date Excel":
    st.header("Bază date Excel")
    st.write(f"Fișier folosit: `{DB_FILE}`")
    with open(DB_FILE, "rb") as f:
        st.download_button(
            "Descarcă baza de date Excel",
            data=f,
            file_name="ofertare_database.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    st.write("Foi incluse:", list(SHEETS.values()))
