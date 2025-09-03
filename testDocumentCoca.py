#Listar documentos del sitio Coca

import os, msal, requests
from dotenv import load_dotenv

load_dotenv()
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
SITE_NAME = "coca"
SITE_HOST = "wellperf.sharepoint.com"

GRAPH_BASE = "https://graph.microsoft.com/v1.0"

# Token
app = msal.ConfidentialClientApplication(
    CLIENT_ID,
    authority=f"https://login.microsoftonline.com/{TENANT_ID}",
    client_credential=CLIENT_SECRET,
)
token = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])["access_token"]
headers = {"Authorization": f"Bearer {token}"}

# 1) Obtener siteId
url = f"{GRAPH_BASE}/sites/{SITE_HOST}:/sites/{SITE_NAME}"
site = requests.get(url, headers=headers).json()
print("SITE:", site)

# 2) Listar drives de ese site
url = f"{GRAPH_BASE}/sites/{site['id']}/drives"
drives = requests.get(url, headers=headers).json()
for d in drives["value"]:
    print("Drive name:", d["name"])
