"""Espejo de los resultados en vivo de FENABA (Meet Manager Real Time Results) en una pestaña de Google Sheets.

Por qué existe (06/12/2026): el certificado SSL de fenaba.org.ar venció y Google Apps Script (UrlFetchApp) se niega a
leer la página aun con validateHttpsCertificates:false. Este script corre en GitHub Actions, baja las páginas públicas
ignorando el certificado y copia el HTML tal cual a la pestaña FENABA_espejo; el script de Apps Script
(fenaba_en_vivo.gs, con fb_espejo activado) lee de ahí en vez de ir a FENABA. Solo lee páginas públicas: no manda nada.

Pestaña FENABA_espejo: archivo | actualizado | parte1 | parte2 | ...  (el HTML se corta en partes de 45.000 caracteres
porque una celda admite 50.000). El texto se decodifica como ISO-8859-1, igual que hacía el .gs.

Uso:
  python espejo.py                 → una pasada (baja todo lo del índice y escribe lo que cambió)
  python espejo.py --hasta 13:15   → repite cada --cada segundos hasta esa hora (Argentina)
Variables de entorno: GOOGLE_SA_JSON (contenido de la clave de la cuenta de servicio) o GOOGLE_SA_FILE (ruta),
FB_URL (carpeta de resultados), FB_PLANILLA (ID de la planilla).
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor

import gspread
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

FB_URL = os.environ.get("FB_URL") or "https://www.fenaba.org.ar/documents/resultados/CAMP-REP-2026-INFMEN/"
FB_PLANILLA = os.environ.get("FB_PLANILLA") or "1Ka1OKXnHPTO8iWlKbepXQ8_dQbzLwQorNTBmmdc9G2s"  # planilla FERINA
HOJA = "FENABA_espejo"
PARTE = 45000
TZ = dt.timezone(dt.timedelta(hours=-3))  # Argentina, sin horario de verano

sesion = requests.Session()
sesion.headers.update({"User-Agent": "Mozilla/5.0 (espejo de resultados)", "Cache-Control": "no-cache"})


def log(*a):
    print(dt.datetime.now(TZ).strftime("%H:%M:%S"), *a, flush=True)


def bajar(nombre):
    """Devuelve el texto de la página o None. verify=False: el certificado de FENABA está vencido (solo lectura pública)."""
    url = FB_URL.rstrip("/") + "/" + nombre
    for intento in range(3):
        try:
            r = sesion.get(url, timeout=30, verify=False)
            if r.status_code == 200:
                return r.content.decode("iso-8859-1")
            if r.status_code == 404:
                return None
        except requests.RequestException as e:
            if intento == 2:
                log("error", nombre, type(e).__name__)
        time.sleep(2)
    return None


def archivos_del_indice(idx):
    nombres = re.findall(r'href="([\w.-]+\.htm)"', idx, flags=re.I)
    vistos, out = set(), []
    for n in nombres:
        if n.lower() not in vistos:
            vistos.add(n.lower())
            out.append(n)
    return out


def abrir_hoja():
    if os.environ.get("GOOGLE_SA_JSON"):
        gc = gspread.service_account_from_dict(json.loads(os.environ["GOOGLE_SA_JSON"]))
    else:
        gc = gspread.service_account(filename=os.environ["GOOGLE_SA_FILE"])
    pl = gc.open_by_key(FB_PLANILLA)
    try:
        return pl.worksheet(HOJA)
    except gspread.WorksheetNotFound:
        h = pl.add_worksheet(HOJA, rows=200, cols=6)
        h.update(range_name="A1:C1", values=[["archivo", "actualizado", "parte1"]])
        return h


class Espejo:
    def __init__(self):
        self.h = abrir_hoja()
        filas = self.h.get_all_values()
        self.fila = {}   # archivo -> n° de fila
        self.texto = {}  # archivo -> html guardado
        for i, r in enumerate(filas[1:], start=2):
            if r and r[0]:
                self.fila[r[0]] = i
                self.texto[r[0]] = "".join(r[2:])
        self.proxima = len(filas) + 1

    def guardar(self, cambios):
        """cambios: dict archivo -> html. Escribe solo esas filas, en un único pedido."""
        if not cambios:
            return
        ahora = dt.datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")
        datos, max_cols = [], self.h.col_count
        for nombre, html in cambios.items():
            if nombre not in self.fila:
                self.fila[nombre] = self.proxima
                self.proxima += 1
            partes = [html[i:i + PARTE] for i in range(0, len(html), PARTE)] or [""]
            fila = [nombre, ahora] + partes
            # borrar partes viejas que sobren
            viejas = max(1, (len(self.texto.get(nombre, "")) + PARTE - 1) // PARTE)
            fila += [""] * max(0, viejas - len(partes))
            max_cols = max(max_cols, len(fila))
            n = self.fila[nombre]
            datos.append({"range": f"A{n}:{gspread.utils.rowcol_to_a1(n, len(fila))}", "values": [fila]})
            self.texto[nombre] = html
        if self.proxima - 1 > self.h.row_count:
            self.h.add_rows(self.proxima - 1 - self.h.row_count + 50)
        if max_cols > self.h.col_count:
            self.h.add_cols(max_cols - self.h.col_count)
        self.h.batch_update(datos, value_input_option="RAW")
        log("escritos", len(cambios), ", ".join(sorted(cambios))[:200])


def pasada(esp, todo):
    """todo=True: baja índice + todas las pruebas. Si no, solo lastevt y, si cambió, todo."""
    cambios = {}
    if not todo:
        last = next((n for n in esp.texto if n.lower().endswith("lastevt.htm")), None)
        if last:
            t = bajar(last)
            if t is None or t == esp.texto.get(last):
                return False
    idx = bajar("evtindex.htm")
    if not idx:
        log("no se pudo leer evtindex.htm")
        return False
    if idx != esp.texto.get("evtindex.htm"):
        cambios["evtindex.htm"] = idx
    nombres = [n for n in archivos_del_indice(idx) if n.lower() != "evtindex.htm"]
    # lastevt primero (FENABA lo actualiza antes que el archivo de la prueba; el .gs ya contempla ese orden)
    nombres.sort(key=lambda n: 0 if n.lower().endswith("lastevt.htm") else 1)
    with ThreadPoolExecutor(max_workers=8) as ex:
        textos = list(ex.map(bajar, nombres))
    for n, t in zip(nombres, textos):
        if t is not None and t != esp.texto.get(n):
            cambios[n] = t
    esp.guardar(cambios)
    return bool(cambios)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hasta", help="HH:MM (Argentina): repetir hasta esa hora")
    ap.add_argument("--cada", type=int, default=45, help="segundos entre pasadas (default 45)")
    ap.add_argument("--todo-cada", type=int, default=600, help="cada cuántos segundos baja todo aunque no cambie lastevt")
    # (07/12/2026, usuario) tandas de EXTENSIÓN por si la jornada se estira: cortan solas tras N minutos sin novedades
    ap.add_argument("--si-activo", type=int, default=0, help="minutos sin cambios en FENABA para cortar antes de --hasta (0 = no)")
    a = ap.parse_args()
    esp = Espejo()
    ultimo_cambio = time.time()
    if pasada(esp, True):
        ultimo_cambio = time.time()
    if not a.hasta:
        return
    hh, mm = map(int, a.hasta.split(":"))
    fin = dt.datetime.now(TZ).replace(hour=hh, minute=mm, second=0, microsecond=0)
    ultimo_todo = time.time()
    while dt.datetime.now(TZ) < fin:
        time.sleep(a.cada)
        todo = time.time() - ultimo_todo >= a.todo_cada
        try:
            if pasada(esp, todo):
                ultimo_cambio = time.time()
        except Exception as e:  # un error de red o de Google no corta la sesión
            log("error en la pasada:", type(e).__name__, str(e)[:200])
            try:
                esp = Espejo()
            except Exception:
                pass
        if todo:
            ultimo_todo = time.time()
        if a.si_activo and time.time() - ultimo_cambio >= a.si_activo * 60:
            log(f"sin novedades en {a.si_activo} min: la jornada terminó")
            break
    log("fin de la sesión")


if __name__ == "__main__":
    sys.exit(main())
