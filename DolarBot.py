import os
from dotenv import load_dotenv
from pathlib import Path
from typing import Any

from tasas_bcv_to_xlsx import make_output

import threading
import time, schedule, requests
from datetime import datetime

from slack_bolt import App
from slack_bolt.adapter.socket_mode import SocketModeHandler

load_dotenv()

execution_time = os.getenv("DAILY_UPLOAD_TIME", "07:45")
CHANNEL_ID = os.getenv("SLACK_CHANNEL_ID")
OUTPUT_DIR = os.getenv("OUTPUT_DIR", "rates/")

OUTPUT_PATH = Path(__file__).parent / OUTPUT_DIR
OUTPUT_PATH.mkdir(parents=True, exist_ok=True)


weekdays = {
0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves", 
4: "Viernes", 5: "Sábado", 6: "Domingo"
}

def get_curr_date():
    curr_date = datetime.now()
    currstr_date = curr_date.strftime("%d-%m-%Y")
    weekday_num = curr_date.weekday()
    return {
        "date": curr_date,
        "date_str": currstr_date,
        "wknum": weekday_num
    }


def get_xlsx_title(date_dict: dict[str, Any]) -> str:
    return f'TASAS DEL BCV Y EURO {weekdays[date_dict["wknum"]].upper()} {date_dict["date_str"]}.xlsx'

def get_rates() -> dict[str, Any]:
    dolares = requests.get("https://ve.dolarapi.com/v1/historicos/dolares/oficial", timeout=30)
    euros = requests.get("https://ve.dolarapi.com/v1/historicos/euros/oficial", timeout=30)
    dolares_par = requests.get("https://ve.dolarapi.com/v1/dolares/paralelo", timeout=30)

    dolares.raise_for_status()
    euros.raise_for_status()
    dolares_par.raise_for_status()
    
    return {
        "dolares": dolares.json(), 
        "euros": euros.json(),
        "dolares_par": dolares_par.json()
            }

def generate_xlsx(output_xlsx: str, curr_rates: dict[str, Any]) -> None:
    make_output(
        dolares=curr_rates["dolares"],
        euros=curr_rates["euros"],
        output_xlsx=str(output_xlsx),
        template_xlsx="Template",
        months=6
    )

# Initializes your app with your bot token and socket mode handler
app = App(token=os.getenv("SLACK_BOT_TOKEN"))

def send_xlsx(rates: str, channel_id: str, date_dict: dict[str, Any], curr_rates=None):
    if date_dict["wknum"] > 4:
        print("Es fin de semana, cancelando actualización")
        return
    if not Path(rates).exists():
        print(f"File wasn't found: {rates}")
        return
    
    if curr_rates is not None:
        # Usamos citas (>) para agrupar visualmente las tasas y negritas (*) para resaltar las etiquetas
        curr_rates_msg = (
            f"\n\n> 💵 *Dólar BCV:* Bs. {round(curr_rates['dolares'][-1]['promedio'], 3)}"
            f"\n> 💶 *Euro BCV:* Bs. {round(curr_rates['euros'][-1]['promedio'], 3)}"
            f"\n> 🪙 *USDT:* Bs. {round(curr_rates['dolares_par']['promedio'], 2)}"
        )
    else:
        curr_rates_msg = ""
        
    # Separamos el mensaje en una variable para mayor limpieza
    slack_msg = (
        f"👋 *Buenos días, equipo.*\n\n"
        f"Adjunto la actualización de tasas correspondiente al *{weekdays[date_dict['wknum']]} {date_dict['date_str']}* 📊"
        f"{curr_rates_msg}"
    )
    
    app.client.files_upload_v2(
        channel=channel_id,
        file=rates,
        title=rates,
        initial_comment=slack_msg
    )

def daily_upload(channel_id: str, output_path: Path = OUTPUT_PATH) -> None:
    xlsx_title = get_xlsx_title(get_curr_date())
    final_output = output_path / xlsx_title
    generate_xlsx(output_xlsx=str(final_output), curr_rates=get_rates())
    send_xlsx(rates=xlsx_title, channel_id=channel_id, date_dict=get_curr_date(), curr_rates=get_rates())
    
def today_rates(exe_time: str) -> None:
    try:
        # Intenta procesar el texto con el formato exacto de Hora:Minuto (%H:%M)
        datetime.strptime(exe_time, "%H:%M")
        
        schedule.every().day.at(exe_time).do(
            daily_upload,
            channel_id=CHANNEL_ID)
        print(f"Subida diaria programada a las {exe_time} para el canal {CHANNEL_ID}")
        
    except ValueError:
        # Si falla, lanza un error claro para el usuario
        raise ValueError(f"Formato incorrecto para '{exe_time}'. Debe ser estrictamente HH:MM (ejemplo: '14:30')")
    except Exception as e:
        print(f"Actualización de tasas fallida, detalle: {e}")
        
@app.message("Hola")
def message_hello(message, say):
    # say() sends a message to the channel where the event was triggered
    say(f"Hola <@{message['user']}>!")
    
@app.message("Excelente")
def message_xd(message, say):
    # say() sends a message to the channel where the event was triggered
    say(f"Sí, excelente...")

@app.command("/suma")
def add(ack, respond, command):
    ack()
    
    try:
        a, b = map(float, command['text'].split())
        respond(f"El resultado es {a + b}")
        
    except ValueError:
        respond('Uso correcto: /suma 2 3')
        
    except Exception as e:
        respond(f"Ocurrió un error inesperado: {str(e)}")
        
@app.command("/test")
def test(ack, respond, command, client):
    ack()

    def send_xlsx_file(date_dict: dict[str, Any], curr_rates=None, output_path: Path = OUTPUT_PATH):
        xlsx_title = get_xlsx_title(date_dict=get_curr_date())
        final_output = output_path / xlsx_title
        generate_xlsx(output_xlsx=str(final_output), curr_rates=get_rates())
        file_path = Path(xlsx_title)
        if not file_path.exists():
            respond(f"File wasn't found: {file_path}")
            return
        
        if curr_rates is not None:
            # Usamos citas (>) para agrupar visualmente las tasas y negritas (*) para resaltar las etiquetas
            curr_rates_msg = (
                f"\n\n> 💵 *Dólar BCV:* Bs. {round(curr_rates['dolares'][-1]['promedio'], 3)}"
                f"\n> 💶 *Euro BCV:* Bs. {round(curr_rates['euros'][-1]['promedio'], 3)}"
                f"\n> 🪙 *USDT:* Bs. {round(curr_rates['dolares_par']['promedio'], 2)}"
            )
        else:
            curr_rates_msg = ""
            
        # Separamos el mensaje en una variable para mayor limpieza
        slack_msg = (
            f"👋 *Buenos días, equipo.*\n\n"
            f"Adjunto la actualización de tasas correspondiente al *{weekdays[date_dict['wknum']]} {date_dict['date_str']}* 📊"
            f"{curr_rates_msg}"
        )

        client.files_upload_v2(
            channel=command["channel_id"],
            file=str(file_path),
            title=xlsx_title,
            initial_comment=slack_msg
        )

    test_functions = {
        "sendfile": send_xlsx_file,
    }

    text = command.get("text", "").strip().lower()

    if text in test_functions:
        test_functions[text](date_dict=get_curr_date(),curr_rates=get_rates())
    else:
        respond("Introduzca uno de los argumentos admitidos")

def run_scheduler():
    while True:
        schedule.run_pending()
        time.sleep(1)
        
#@app.event('message')
#def handle_message_event(body, say):
#    say('Qué quisiste decir?')
    
# Start your app
if __name__ == "__main__":
    today_rates(execution_time)
    threading.Thread(target=run_scheduler, daemon=True).start()
    SocketModeHandler(app, os.getenv("SLACK_APP_TOKEN")).start()
