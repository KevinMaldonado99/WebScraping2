import logging
import requests
import os
import bs4 as bs
from datetime import date, timedelta
from sharepoint import SharePoint
from dotenv import load_dotenv
import time


# Configurar logging
logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")

# Cargar variables del .env
load_dotenv()
WELLPERF_USER = os.getenv('WELLPERF_USER')
PASSWD = os.getenv('PASSWD')

# Crear carpeta 'docs' si no existe
if not os.path.exists('docs'):
    os.makedirs('docs')

def get_today():
    # Simulación para pruebas — cambia esta línea según la fecha que quieres probar
    #return date(2025, 5, 25)  # <--- CAMBIA ESTO PARA PROBAR O USA date.today()
    return date.today()


#def get_petro_link():
    """ Obtiene el link del PDF desde el scraping de la página. """
    link = "https://www.eppetroecuador.ec/?p=3721"
    try:
        data = requests.get(link).content
        soup = bs.BeautifulSoup(data, "html.parser")
        pdf_link = soup.find('a', string='Sumario de Operaciones').get('href')

        logging.info("Se encontró el link de descarga.")
        return pdf_link
    except Exception as e:
        logging.error(f"Error en el scraping: {e}")
        return None


def get_petro_link():
    link = "https://www.eppetroecuador.ec/?p=3721"
    try:
        data = requests.get(link).content
        soup = bs.BeautifulSoup(data, "html.parser")
        pdf_link = soup.find('a', string='Sumario de Operaciones').get('href')
        
        if pdf_link.startswith("http://"):
            pdf_link = pdf_link.replace("http://", "https://")
        
        logging.info(f"Se encontró el link de descarga: {pdf_link}")
        return pdf_link
    except Exception as e:
        logging.error(f"Error en el scraping: {e}")
        return None



def get_summary():
    """Descarga el sumario de operaciones y lo guarda como PDF. """
    link = get_petro_link()
    if link:
        for attempt in range(3):  # Hasta 3 intentos
            try:
                logging.info(f"Link de descarga final: {link}")
                response = requests.get(link, timeout=20)  # 20 segundos máximo de espera
                if response.status_code == 200:
                    with open('docs/sumario.pdf', 'wb') as file:
                        file.write(response.content)
                    logging.info("El PDF ha sido descargado correctamente.")
                    return
                else:
                    logging.warning(f"Intento {attempt+1}: Código de estado HTTP: {response.status_code}")
            except requests.exceptions.RequestException as e:
                logging.warning(f"Intento {attempt+1} de descarga fallido: {e}")
                time.sleep(5)  # Esperar antes de intentar de nuevo

        logging.error("No se pudo descargar el PDF después de 3 intentos.")
    else:
        logging.error("No se pudo obtener el link del PDF.")



def create_next_folders_if_needed(sp):
    today = get_today()

    # Siempre asegurar que el mes actual exista
    current_month_folder = f"{today.year}/{today.month}"
    sp.create_folder_if_not_exists(current_month_folder)
    logging.info(f"Carpeta actual {current_month_folder} verificada/creada.")

    # Si es 25 o más, preparar carpetas futuras
    if today.day >= 25:
        next_month = today.month + 1
        next_year = today.year

        # Avanzar al nuevo año si es diciembre
        if next_month == 13:
            next_month = 1
            next_year += 1

        # Asegurar jerarquía: primero el año, luego el mes
        sp.create_folder_if_not_exists(str(next_year))
        sp.create_folder_if_not_exists(f"{next_year}/{next_month}")
        logging.info(f"Carpeta futura {next_year}/{next_month} creada si no existía.")

        # Si estamos en diciembre, crear también carpeta de enero del siguiente año
        if today.month == 12:
            new_year = today.year + 1
            sp.create_folder_if_not_exists(str(new_year))  # Año
            sp.create_folder_if_not_exists(f"{new_year}/1")  # Enero
            logging.info(f"Carpeta del nuevo año {new_year}/1 creada.")

def upload_to_sharepoint():
    today = get_today()
    yesterday = today - timedelta(days=1)

    file_name = f"{yesterday.day:02d}-{today.day:02d}_Resumen operaciones{today.year}{today.month:02d}.pdf"
    path_to_file = 'docs/sumario.pdf'
    folder_path = f"{today.year}/{today.month}"  # Guardar en el mes actual

    logging.info(f"Subiendo archivo: {file_name} en carpeta: {folder_path}")

    try:
        sp = SharePoint(WELLPERF_USER, PASSWD)
        create_next_folders_if_needed(sp)
        sp.upload_file(path_to_file, file_name, folder_path)
        logging.info(f"Documento '{file_name}' subido exitosamente en '{folder_path}'.")
    except FileNotFoundError:
        logging.error('Archivo no encontrado o credenciales inválidas.', exc_info=True)
    except Exception:
        logging.error('Error al subir el documento a SharePoint.', exc_info=True)


if __name__ == "__main__":
    # Descargar el PDF desde la página
    get_summary()
    
    
    # Subir el PDF a SharePoint
    upload_to_sharepoint()
