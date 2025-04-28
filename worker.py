import main
import logging
import sys

# Configurar logging para consola y archivo
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),  # Mostrar en consola (para Heroku logs)
        logging.FileHandler("logs.txt")     # Guardar en un archivo llamado logs.txt
    ]
)

if __name__ == "__main__":
    logging.info("***************Tarea programada iniciada******************")
    try:
        main.get_summary()
        logging.info("Status: get_summary() ejecutado exitosamente")
        
        main.upload_to_sharepoint()
        logging.info("Status: upload_to_sharepoint() ejecutado exitosamente")
    except Exception as e:
        logging.error(f"Status: Error durante la ejecución: {e}")
