import pytz
from datetime import datetime
import time
import main

timezone = pytz.timezone('America/Guayaquil')

def is_time_to_run(hora: str) -> bool:
    now = datetime.now(timezone)
    current_time = now.strftime("%H:%M")
    return current_time == hora

if __name__ == "__main__":
    while True:
        if is_time_to_run("10:00"):
            main.get_summary()
            main.upload_to_sharepoint()
            time.sleep(60)  # Espera 1 minuto para evitar múltiples ejecuciones
        time.sleep(10)
