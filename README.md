# Python → SharePoint List POC

Proof of Concept per connettersi a una lista SharePoint da Python usando Microsoft Graph API con autenticazione app-only (client credentials flow).

## Requisiti

- Python 3.13+
- Un'App Registration in Microsoft Entra ID (Azure AD) con:
  - Permessi API: `Sites.Read.All`, `Sites.FullControl.All` (Application)
  - Consenso amministratore concesso
- Un sito SharePoint con almeno una lista

## Setup

```bash
python -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Configurazione

Crea un file `.env` nella root del progetto (non incluso nel repo):

```env
TENANT_ID=your-tenant-id
CLIENT_ID=your-client-id
CLIENT_SECRET=your-client-secret
SITE_URL=https://[tenant].sharepoint.com/sites/[site-name]
LIST_NAME=your-list-name
```

Usa `.env-example` come riferimento.

## Esecuzione

```bash
python sharepoint_connector.py
```

Esempio di output:
```
✅ Autenticazione OAuth2 riuscita.
📋 Lista: Test_Python_BM
📊 Numero di elementi trovati: 1
--- Contenuto della lista ---
ID: 1 | Titolo: Primo test di connessione
```

## Sicurezza

I seguenti file contenenti segreti sono esclusi da git tramite `.gitignore`:

| File | Contenuto |
|---|---|
| `.env` | Client secret, tenant ID, site URL |
| `entra-id-keys.txt` | Client ID, tenant ID, secret value |
| `o365_token.txt` | Access token JWT (generato a runtime) |
| `venv/` | Virtual environment |

Non committare mai questi file in un repo pubblico.

## Librerie

- [O365](https://github.com/O365/python-o365) — client Microsoft Graph
- [python-dotenv](https://github.com/theskumar/python-dotenv) — gestione variabili d'ambiente

**NON usare** `office365-rest-python-client` (usa l'API legacy `_api/Web` che richiede grant esplicito sul sito anche con permessi tenant-wide).

## Note

- Con Microsoft Graph API i permessi tenant-wide (`Sites.FullControl.All`) funzionano senza autorizzazione sito-specifica.
- L'API REST legacy di SharePoint (`_api/Web`) richiede invece `Grant-PnPEntraIDAppSitePermission` anche con gli stessi permessi.

## Licenza

MIT
