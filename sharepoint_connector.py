"""
SharePoint List Connector - Python
Connessione a SharePoint via Microsoft Graph (OAuth 2.0)
"""

import os
from dotenv import load_dotenv
from O365 import Account
from O365.sharepoint import Sharepoint

load_dotenv()

# Prendi le credenziali dal file .env (sono le stesse!)
client_id = os.getenv('CLIENT_ID')
client_secret = os.getenv('CLIENT_SECRET')
tenant_id = os.getenv('TENANT_ID')
site_url = os.getenv('SITE_URL')
list_name = os.getenv('LIST_NAME')

# Autenticazione OAuth2 con le tue credenziali (client credentials flow)
credentials = (client_id, client_secret)
account = Account(credentials, tenant_id=tenant_id, auth_flow_type='credentials')

# Questo autentica l'applicazione (senza un utente interattivo)
if account.authenticate():
    print("✅ Autenticazione OAuth2 riuscita.")

    # Connessione a SharePoint via Graph
    sp = Sharepoint(parent=account)

    # Ottieni il sito e la lista
    # La site_url è tipo: https://itismajo.sharepoint.com/sites/SviluppiBM
    hostname = site_url.replace('https://', '').split('/')[0]  # itismajo.sharepoint.com
    path = '/' + '/'.join(site_url.replace('https://', '').split('/')[1:])  # /sites/SviluppiBM
    site = sp.get_site(hostname, path)
    sp_list = site.get_list_by_name(list_name)

    # Leggi gli elementi della lista (con tutti i campi)
    print(f"📋 Lista: {list_name}")
    items = list(sp_list.get_items(expand_fields=True))
    print(f"📊 Numero di elementi trovati: {len(items)}")

    if items:
        print("\n--- Contenuto della lista ---")
        for item in items:
            # Stampa l'ID e il campo 'Title' (il campo predefinito in SharePoint)
            fields = item.fields or {}
            print(f"ID: {item.object_id} | Titolo: {fields.get('Title', 'N/A')}")
    else:
        print("⚠️ La lista è vuota.")
else:
    print("❌ Autenticazione fallita. Controlla le credenziali nel file .env")
