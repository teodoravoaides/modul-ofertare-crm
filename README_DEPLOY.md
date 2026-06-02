# Modul Ofertare CRM - Streamlit

## Rulare locală

```bash
py -m pip install -r requirements.txt
py -m streamlit run app.py
```

## Publicare online pe Streamlit Community Cloud

1. Creează un repository public pe GitHub.
2. Încarcă în repository fișierele: `app.py`, `requirements.txt` și folderul `.streamlit`.
3. Intră pe https://share.streamlit.io.
4. Alege `Deploy an app`.
5. Selectează repository-ul tău.
6. La Main file path scrie: `app.py`.
7. Apasă Deploy.

După publicare vei primi un link de forma:

```text
https://numele-aplicatiei.streamlit.app
```

Acel link poate fi trimis pe WhatsApp și poate fi accesat de alte persoane.

## Observație

Varianta folosește un fișier Excel ca bază de date demonstrativă. Este bună pentru POC/demo. Pentru utilizare reală cu mai mulți utilizatori, este recomandată o bază de date reală, de exemplu PostgreSQL, SQLite pe server, Supabase sau integrare directă cu CRM/ERP.
