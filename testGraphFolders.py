# Carpetas en directorio Coca/Documents

import os
import msal
import requests
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
SITE_NAME = "coca"
SITE_HOST = "wellperf.sharepoint.com"
GRAPH_BASE = "https://graph.microsoft.com/v1.0"

# --------------------------
# 1. Obtener token
# --------------------------
app = msal.ConfidentialClientApplication(
    CLIENT_ID,
    authority=f"https://login.microsoftonline.com/{TENANT_ID}",
    client_credential=CLIENT_SECRET,
)
result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
token = result["access_token"]
headers = {"Authorization": f"Bearer {token}"}

# --------------------------
# 2. Obtener siteId
# --------------------------
url = f"{GRAPH_BASE}/sites/{SITE_HOST}:/sites/{SITE_NAME}"
r = requests.get(url, headers=headers)
site = r.json()
print("SITE:", site)
site_id = site["id"]

# --------------------------
# 3. Obtener drives (bibliotecas de documentos)
# --------------------------
url = f"{GRAPH_BASE}/sites/{site_id}/drives"
r = requests.get(url, headers=headers)
print("\n--- DRIVES DISPONIBLES ---")
for d in r.json()["value"]:
    print("Drive name:", d["name"], "| id:", d["id"])

# --------------------------
# 4. Listar carpetas de nivel 1 en Documents
# --------------------------
drive_id = next(d["id"] for d in r.json()["value"] if d["name"] == "Documents")
url = f"{GRAPH_BASE}/drives/{drive_id}/root/children"
r = requests.get(url, headers=headers)

print("\n--- CARPETAS en Documents ---")
for item in r.json()["value"]:
    tipo = "📂" if "folder" in item else "📄"
    print(tipo, item["name"])
