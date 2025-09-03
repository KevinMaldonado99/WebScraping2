#Confirmar y verificar TOKEN GRAPH Azure ID

import os
import msal
from dotenv import load_dotenv

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

authority_url = f"https://login.microsoftonline.com/{TENANT_ID}"
app = msal.ConfidentialClientApplication(
    CLIENT_ID,
    authority=authority_url,
    client_credential=CLIENT_SECRET
)

result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
print(result)
