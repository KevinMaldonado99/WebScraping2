import os
import logging
import msal
import requests
from dotenv import load_dotenv

load_dotenv()

# --- Variables de entorno ---
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
SITE_NAME = "coca"   # 👈 nombre del sitio en SharePoint
SITE_HOST = "wellperf.sharepoint.com"
DRIVE_DOC = "Documents"               # 👈 biblioteca real
BASE_FOLDER = "Sumario_PetroEcuador"  # 👈 carpeta raíz donde guardarás todo
GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class SharePoint:
    def __init__(self):
        self._access_token = None
        self._site_id = None
        self._drive_id = None

    # -------------------------------
    # Autenticación con MSAL
    # -------------------------------
    def _get_token(self):
        if self._access_token:
            return self._access_token

        app = msal.ConfidentialClientApplication(
            CLIENT_ID,
            authority=f"https://login.microsoftonline.com/{TENANT_ID}",
            client_credential=CLIENT_SECRET,
        )
        result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
        if "access_token" not in result:
            raise RuntimeError(f"Error obteniendo token: {result}")
        self._access_token = result["access_token"]
        return self._access_token

    def _headers(self):
        return {"Authorization": f"Bearer {self._get_token()}"}

    # -------------------------------
    # Resolver Site y Drive una sola vez
    # -------------------------------
    def _resolve_site_and_drive(self):
        if self._site_id and self._drive_id:
            return
        # Obtener siteId
        url = f"{GRAPH_BASE}/sites/{SITE_HOST}:/sites/{SITE_NAME}"
        r = requests.get(url, headers=self._headers())
        if r.status_code != 200:
            raise RuntimeError(f"No se pudo obtener el siteId: {r.status_code} {r.text}")
        self._site_id = r.json()["id"]

        # Obtener driveId
        url = f"{GRAPH_BASE}/sites/{self._site_id}/drives"
        r = requests.get(url, headers=self._headers())
        if r.status_code != 200:
            raise RuntimeError(f"No se pudo obtener el driveId: {r.status_code} {r.text}")
        for d in r.json()["value"]:
            if d["name"] == DRIVE_DOC:
                self._drive_id = d["id"]
                break
        if not self._drive_id:
            raise RuntimeError(f"No se encontró la librería {DRIVE_DOC}")

    # -------------------------------
    # Verificar si existe carpeta
    # -------------------------------
    def folder_exists(self, folder_path: str) -> bool:
        self._resolve_site_and_drive()
        full_path = f"{BASE_FOLDER}/{folder_path}" if folder_path else BASE_FOLDER
        url = f"{GRAPH_BASE}/drives/{self._drive_id}/root:/{full_path}"
        r = requests.get(url, headers=self._headers())
        return r.status_code == 200

    # -------------------------------
    # Crear carpeta
    # -------------------------------

    def create_folder_if_not_exists(self, folder_path: str):
        self._resolve_site_and_drive()
        full_path = f"{BASE_FOLDER}/{folder_path}" if folder_path else BASE_FOLDER

        if self.folder_exists(folder_path):   # 👈 aquí usa folder_path, no full_path
            logging.info(f"📂 Carpeta '{full_path}' ya existe.")
            return

    # -------------------------------
    # Subir archivo
    # -------------------------------
    def upload_file(self, file_path: str, file_name: str, folder_name: str):
        self._resolve_site_and_drive()
        full_path = f"{BASE_FOLDER}/{folder_name}" if folder_name else BASE_FOLDER
        self.create_folder_if_not_exists(full_path)

        url = f"{GRAPH_BASE}/drives/{self._drive_id}/root:/{full_path}/{file_name}:/content"
        with open(file_path, "rb") as f:
            r = requests.put(url, headers=self._headers(), data=f)
        if r.status_code not in (200, 201):
            raise RuntimeError(f"Error subiendo archivo: {r.status_code} {r.text}")
        logging.info(f"✅ Archivo '{file_name}' subido a '{full_path}'.")

    # -------------------------------
    # Eliminar archivo
    # -------------------------------
    def delete_file(self, file_name: str, folder_name: str):
        self._resolve_site_and_drive()
        url = f"{GRAPH_BASE}/drives/{self._drive_id}/root:/{folder_name}/{file_name}"
        r = requests.delete(url, headers=self._headers())
        if r.status_code not in (200, 204):
            raise RuntimeError(f"Error borrando archivo: {r.status_code} {r.text}")
        logging.info(f"🗑 Archivo '{file_name}' eliminado de '{folder_name}'.")
