"""Azure Function: revisa el buzon de TI cada 2 minutos (ver asistente.py)."""
import logging

import azure.functions as func

import asistente

app = func.FunctionApp()


# use_monitor mantiene una sola ejecucion a la vez aunque haya varias instancias
@app.timer_trigger(schedule="%HORARIO%", arg_name="timer", run_on_startup=False, use_monitor=True)
def revisar_buzon(timer: func.TimerRequest) -> None:
    resumen = asistente.revisar(asistente.Config.desde_entorno())
    logging.info("Asistente de correo: %s", resumen)
