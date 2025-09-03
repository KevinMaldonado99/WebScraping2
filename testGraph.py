
# ID de la organizacion

import os, msal, requests
from dotenv import load_dotenv

load_dotenv()
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

app = msal.ConfidentialClientApplication(
    CLIENT_ID,
    authority=f"https://login.microsoftonline.com/{TENANT_ID}",
    client_credential=CLIENT_SECRET,
)
result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
token = result["access_token"]

headers = {"Authorization": f"Bearer {token}"}

# 1) Traer todos los sites de la org (para confirmar el ID correcto)
url = "https://graph.microsoft.com/v1.0/sites?search=coca"
r = requests.get(url, headers=headers)
print(r.status_code, r.text)

# 2) Intentar con la URL directa
url2 = "https://graph.microsoft.com/v1.0/sites/wellperf.sharepoint.com:/sites/coca"
r2 = requests.get(url2, headers=headers)
print(r2.status_code, r2.text)
