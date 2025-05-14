from shareplum import Site, Office365
from shareplum.site import Version
from dotenv import load_dotenv
from shareplum.errors import ShareplumRequestError
import time
import os
import logging

load_dotenv()

SHAREPOINT_URL = os.getenv('URL')
SHAREPOINT_SITE = os.getenv('SITE')
SHAREPOINT_DOC = 'Shared Documents/Sumario_PetroEcuador'

class SharePoint:

    def __init__(self, usr: str, password: str):
        self.user = usr
        self.password = password

    def auth(self):
        self.authcookie = Office365(SHAREPOINT_URL, self.user, self.password).GetCookies()
        self.site = Site(SHAREPOINT_SITE, version=Version.v365, authcookie=self.authcookie)
        return self.site

    def connect_folder(self, folder_name):
        self.auth_site = self.auth()
        self.sharepoint_dir = '/'.join([SHAREPOINT_DOC, folder_name])
        self.folder = self.auth_site.Folder(self.sharepoint_dir)
        return self.folder

    def folder_exists(self, folder_name: str) -> bool:
        try:
            self.connect_folder(folder_name)
            return True
        except ShareplumRequestError as e:
            if "File Not Found" in str(e):
                return False
            raise e  # Lanza otros errores que no sean "no encontrado"

    def create_folder_if_not_exists(self, folder_name: str):
        """ Crea una carpeta en SharePoint si no existe, incluyendo padres intermedios """
        retries = 5
        delay = 5
        attempt = 0

        while attempt < retries:
            try:
                if not self.folder_exists(folder_name):
                    self.auth_site = self.auth()

                    # Asegurar padres
                    parts = folder_name.split('/')
                    for i in range(1, len(parts)):
                        parent = '/'.join(parts[:i])
                        if not self.folder_exists(parent):
                            parent_of_parent = os.path.dirname('/'.join([SHAREPOINT_DOC, parent]))
                            base = os.path.basename(parent)
                            parent_folder = self.auth_site.Folder(parent_of_parent)
                            parent_folder.create_subfolder(base)
                            logging.info(f"Carpeta intermedia '{parent}' creada.")

                    # Finalmente crear la carpeta final
                    parent_path = os.path.dirname('/'.join([SHAREPOINT_DOC, folder_name]))
                    folder_to_create = os.path.basename(folder_name)
                    parent_folder = self.auth_site.Folder(parent_path)
                    parent_folder.create_subfolder(folder_to_create)

                    logging.info(f"Carpeta '{folder_name}' creada exitosamente.")
                    return
                else:
                    logging.info(f"Carpeta '{folder_name}' ya existe.")
                    return
            except Exception as e:
                attempt += 1
                logging.error(f"Error creando la carpeta '{folder_name}', intento {attempt} de {retries}. Error: {e}")
                if attempt < retries:
                    logging.info(f"Esperando {delay} segundos antes de intentar nuevamente...")
                    time.sleep(delay)
                else:
                    logging.error(f"No se pudo crear la carpeta '{folder_name}' después de {retries} intentos.")


    def upload_file(self, file_path, file_name, folder_name):
        
        """ Sube un archivo a una carpeta de SharePoint """

        # Asegura que la carpeta existe (incluyendo las intermedias)
        self.create_folder_if_not_exists(folder_name)
        logging.info(f"Carpeta actual {folder_name} verificada/creada.")

        retries = 3
        delay = 5
        

        for attempt in range(retries):
            try:
                self._folder = self.connect_folder(folder_name)
                with open(file_path, mode='rb') as file:
                    self._folder.upload_file(file.read(), file_name)
                logging.info(f"Archivo '{file_name}' subido exitosamente a '{folder_name}'.")
                return
            except Exception as e:
                logging.error(f"Intento {attempt+1}: Error al subir el documento a SharePoint: {e}")
                if attempt < retries - 1:
                    time.sleep(delay)
                else:
                    raise e

    def delete_file(self, file_name, folder_name):
        self._folder = self.connect_folder(folder_name)
        self._folder.delete_file(file_name)
