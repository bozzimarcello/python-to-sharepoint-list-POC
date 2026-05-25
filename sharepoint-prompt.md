Devo accedere a una lista SharePoint da Python in un ambiente Microsoft 365 A1 (scuola). Ho già una Proof of Concept funzionante. Ecco la configurazione consolidata:

## Ambiente e credenziali
- Tenant: [tenant].sharepoint.com
- Tenant ID: [tenant-id]
- Client ID: [il_tuo_client_id]
- Client Secret: [il_tuo_client_secret] (salvato in .env)

## Sito e lista
- URL sito: https://[tenant].sharepoint.com/sites/[site-name]
- Nome lista: [nome_lista]

## Configurazione app in Azure (già fatta)
- Permessi API (Application permissions):
  - Sites.FullControl.All (SharePoint - concesso)
  - Sites.Read.All (SharePoint - concesso)
  - User.Read.All (Microsoft Graph - concesso)
- Autenticazione: app-only (client credentials flow)
- Consenso amministratore: già concesso
- NOTA: NON è necessario grant esplicito sul sito. I permessi tenant-wide di Graph
  funzionano senza autorizzazione sito-specifica (a differenza dell'API legacy _api/Web)

## Librerie Python da usare
- O365 (>=2.0.0) - libreria che usa Microsoft Graph (funziona)
- python-dotenv (>=1.0.0) - per le credenziali
- NON usare office365-rest-python-client (usa l'API legacy _api/Web che richiede
  grant esplicito sul sito, anche con Sites.FullControl.All)

## Pattern funzionante (già testato)
```python
from O365 import Account
from O365.sharepoint import Sharepoint

credentials = (client_id, client_secret)
account = Account(credentials, tenant_id=tenant_id, auth_flow_type='credentials')
account.authenticate()

sp = Sharepoint(parent=account)

# La site_url è tipo: https://[tenant].sharepoint.com/sites/[site-name]
hostname = site_url.replace('https://', '').split('/')[0]
path = '/' + '/'.join(site_url.replace('https://', '').split('/')[1:])
site = sp.get_site(hostname, path)
sp_list = site.get_list_by_name(list_name)

items = list(sp_list.get_items(expand_fields=True))
for item in items:
    fields = item.fields or {}
    print(f"ID: {item.object_id} | Titolo: {fields.get('Title', 'N/A')}")
```

## Cosa non fare
- Non usare le pagine appinv.aspx o appregnew.aspx (sono deprecate/disabled)
- Non usare l'API REST _api/Web (legacy) perché richiede grant esplicito
  a livello sito, anche con Sites.FullControl.All tenant-wide
- Non usare autenticazione con username/password

## Differenza chiave: Graph vs API legacy
- Microsoft Graph API (via libreria O365): rispetta i permessi tenant-wide
  (Sites.FullControl.All) senza bisogno di grant sul sito specifico
- SharePoint REST API _api/Web (via office365-rest-python-client): richiede
  Grant-PnPEntraIDAppSitePermission anche se hai Sites.FullControl.All in Azure

## Task richiesto
[Inserisci qui il tuo task specifico, ad esempio:]

- "Leggi tutti gli elementi della lista e mostrali come DataFrame pandas"
- "Aggiungi un nuovo elemento con campo Title = 'Nuovo test'"
- "Aggiorna il campo Title di un elemento esistente"
- "Filtra gli elementi per data"

---

## Come usare questo prompt

1. **Salvalo** in un file di testo (es. `sharepoint-prompt.md`) oppure come snippet in OpenCode

2. **Sostituisci i placeholder**:
   - `[il_tuo_client_id]` con il tuo Client ID
   - `[il_tuo_client_secret]` con "dal file .env" (o lascia come placeholder)
   - `[nome_lista]` con il nome della lista che vuoi interrogare

3. **Aggiungi il task specifico** alla fine, sostituendo `[Inserisci qui il tuo task specifico]`

---

## Esempio di utilizzo con un task specifico

Devo accedere a una lista SharePoint da Python... [tutto il prompt sopra]
Task richiesto

Leggi tutti gli elementi della lista "Verbali_Consiglio" e restituiscili come DataFrame pandas, mostrando le colonne ID, Title, e Created (data di creazione).


---

## Note sul prompt

- Contiene **tutte le informazioni critiche** che hai scoperto (cosa funziona, cosa non funziona)
- Documenta le **librerie esatte** da usare
- Include il **pattern di codice funzionante** come riferimento
- Evita i **vicoli ciechi** che hai già esplorato (appinv.aspx, API legacy)
- Spiega la **differenza Graph vs API legacy** (perché uno funziona e l'altro no)
- È **riutilizzabile** per qualsiasi task futuro su questo ambiente

---

**Conservalo bene – ti farà risparmiare ore di debug la prossima volta!**
