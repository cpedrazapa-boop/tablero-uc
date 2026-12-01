"""Copia las pestañas publicadas del Google Sheet a data/ (espejo).

Sirve para que el tablero funcione en equipos cuya red bloquea docs.google.com
o raw.githubusercontent.com: todo queda servido desde el mismo github.io.
"""
import datetime as dt
import json
import os
import sys

import requests

BASE = ("https://docs.google.com/spreadsheets/d/e/2PACX-1vQyHRo_zf82GSnK8j-AuqQxKv0-6UndzVnI0JoYxDuE9z"
        "rFyfwXH1n-DKtmdTTpmlgmUYdf6Vw1BSfk/pub?single=true&output=csv&gid=")
PESTANAS = {
    "sheet_calendario.csv": "2125678182",      # Calendarizacion OWD (metas)
    "sheet_5s_calendario.csv": "883540097",    # 5S Calendarizacion
    "sheet_cronograma.csv": "1978186806",      # Cronograma OWD (nombres)
    "sheet_owd_ejecucion.csv": "609044487",    # respaldo OWD
    "sheet_5s_ejecucion.csv": "706461347",     # respaldo 5S
    "sheet_acciones.csv": "573517840",         # respaldo Acciones
}
OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
TZ = dt.timezone(dt.timedelta(hours=-5))


def main():
    os.makedirs(OUT, exist_ok=True)
    pe = os.path.join(OUT, "sheet.json")
    try:
        est = json.load(open(pe, encoding="utf-8"))
    except Exception:
        est = {}
    fallos = 0
    for archivo, gid in PESTANAS.items():
        try:
            r = requests.get(BASE + gid, timeout=60)
            r.raise_for_status()
            txt = r.content.decode("utf-8")
            if txt.lstrip()[:1] == "<" or len(txt.strip()) == 0:
                raise ValueError("la respuesta no es CSV")
            ruta = os.path.join(OUT, archivo)
            viejo = open(ruta, encoding="utf-8").read() if os.path.exists(ruta) else None
            if viejo != txt:
                open(ruta, "w", encoding="utf-8", newline="").write(txt)
                est[archivo] = dt.datetime.now(TZ).isoformat(timespec="seconds")
            print("OK", archivo, len(txt), "bytes", "(sin cambios)" if viejo == txt else "")
        except Exception as e:
            fallos += 1
            print("ERROR", archivo, e)
    json.dump(est, open(pe, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    if fallos == len(PESTANAS):
        sys.exit(1)


if __name__ == "__main__":
    main()
