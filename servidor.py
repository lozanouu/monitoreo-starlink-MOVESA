#!/usr/bin/env python3
"""Portal local de consumo de datos Starlink.

Solo usa la biblioteca estándar de Python: no hay que instalar nada.
Consulta la API de Starlink cada cierto tiempo, guarda el histórico en
SQLite y sirve un panel web y una API JSON propia.
"""
import json
import math
import os
import random
import sqlite3
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from datetime import date, datetime, timedelta, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

CARPETA = Path(__file__).resolve().parent

# URLs oficiales de Starlink (se pueden cambiar con variables de entorno para pruebas)
TOKEN_URL = os.environ.get("STARLINK_TOKEN_URL", "https://starlink.com/api/auth/connect/token")
USO_URL = os.environ.get("STARLINK_USO_URL", "https://starlink.com/api/public/v2/data-usage/query")


# ---------------------------------------------------------------- configuración
def cargar_env():
    """Lee configuracion.txt (o .env) sin pisar variables ya definidas."""
    for nombre in ("configuracion.txt", ".env"):
        ruta = CARPETA / nombre
        if not ruta.exists():
            continue
        for linea in ruta.read_text(encoding="utf-8-sig").splitlines():
            linea = linea.strip()
            if not linea or linea.startswith("#") or "=" not in linea:
                continue
            clave, valor = linea.split("=", 1)
            os.environ.setdefault(clave.strip(), valor.strip().strip('"').strip("'"))


cargar_env()
def _valor(nombre):
    v = os.environ.get(nombre, "").strip()
    return "" if v.lower().startswith("pega-aqui") else v  # ignora el texto de ejemplo


CLIENT_ID = _valor("STARLINK_CLIENT_ID")
CLIENT_SECRET = _valor("STARLINK_CLIENT_SECRET")
SITIO = os.environ.get("NOMBRE_SITIO", "Trojes")


def _normalizar_prefijo(texto):
    """'starlink' o '/starlink/' -> '/starlink'. Vacío o '/' -> '' (sin subruta)."""
    texto = texto.strip().strip("/")
    return "/" + texto if texto else ""


# Subruta bajo la que vive el portal. Con el valor por defecto queda en http://servidor:8080/starlink/
PREFIJO = _normalizar_prefijo(os.environ.get("PREFIJO", "/starlink"))
PUERTO = int(os.environ.get("PUERTO", "8080"))
HOST = os.environ.get("HOST", "127.0.0.1")  # 127.0.0.1 = solo esta PC; 0.0.0.0 = toda la red
MINUTOS = max(5, int(os.environ.get("MINUTOS", "30")))
ABRIR_NAVEGADOR = os.environ.get("ABRIR_NAVEGADOR", "1") != "0"
FUENTES_WEB = os.environ.get("FUENTES_WEB", "").lower() in ("1", "si", "sí", "true")  # Roboto desde Google Fonts
DEMO = os.environ.get("DEMO", "").lower() in ("1", "si", "sí", "true") or not (CLIENT_ID and CLIENT_SECRET)

FRECUENCIA_MIN, FRECUENCIA_MAX = 5, 1440
FRECUENCIA = MINUTOS  # minutos entre consultas; se puede cambiar desde el panel (botón Editar)

DB_RUTA = CARPETA / ("datos_demo.db" if DEMO else "datos.db")
DB_LOCK = threading.Lock()


# ---------------------------------------------------------------- base de datos
def conectar():
    con = sqlite3.connect(DB_RUTA, check_same_thread=False)
    con.row_factory = sqlite3.Row
    return con


def iniciar_db():
    with DB_LOCK, conectar() as con:
        con.executescript(
            """
            CREATE TABLE IF NOT EXISTS uso_diario(
                linea TEXT, fecha TEXT, prioridad_gb REAL, optin_gb REAL,
                estandar_gb REAL, nofact_gb REAL, PRIMARY KEY(linea, fecha));
            CREATE TABLE IF NOT EXISTS ciclos(
                linea TEXT, inicio TEXT, fin TEXT, prioridad_gb REAL, estandar_gb REAL,
                nofact_gb REAL, limite_gb REAL, plan TEXT, PRIMARY KEY(linea, inicio));
            CREATE TABLE IF NOT EXISTS estado(clave TEXT PRIMARY KEY, valor TEXT);
            """
        )


def set_estado(clave, valor):
    with DB_LOCK, conectar() as con:
        con.execute("INSERT OR REPLACE INTO estado VALUES(?,?)", (clave, valor))


def get_estado(clave, defecto=None):
    with DB_LOCK, conectar() as con:
        fila = con.execute("SELECT valor FROM estado WHERE clave=?", (clave,)).fetchone()
    return fila["valor"] if fila else defecto


def cargar_frecuencia():
    global FRECUENCIA
    guardada = get_estado("frecuencia_min")
    if guardada and guardada.isdigit() and FRECUENCIA_MIN <= int(guardada) <= FRECUENCIA_MAX:
        FRECUENCIA = int(guardada)


def guardar_frecuencia(minutos):
    global FRECUENCIA
    FRECUENCIA = minutos
    set_estado("frecuencia_min", str(minutos))


# ---------------------------------------------------------------- API de Starlink
class ErrorAPI(Exception):
    pass


_token = {"valor": None, "expira": 0.0}


def pedir(url, datos=None, cabeceras=None):
    req = urllib.request.Request(url, data=datos, headers=cabeceras or {}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=40) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        cuerpo = e.read().decode("utf-8", "replace")[:300]
        raise ErrorAPI(f"HTTP {e.code} en {url.split('?')[0]}: {cuerpo}")
    except urllib.error.URLError as e:
        raise ErrorAPI(f"No se pudo conectar con Starlink: {e.reason}")


def obtener_token():
    if _token["valor"] and time.time() < _token["expira"] - 60:
        return _token["valor"]
    cuerpo = urllib.parse.urlencode(
        {"grant_type": "client_credentials", "client_id": CLIENT_ID, "client_secret": CLIENT_SECRET}
    ).encode()
    j = pedir(TOKEN_URL, cuerpo, {"Content-Type": "application/x-www-form-urlencoded"})
    if "access_token" not in j:
        raise ErrorAPI("Starlink no devolvió un token de acceso.")
    _token["valor"] = j["access_token"]
    _token["expira"] = time.time() + int(j.get("expires_in", 900))
    return _token["valor"]


def consultar_api():
    """Devuelve la lista de líneas de servicio con su consumo por ciclo."""
    token = obtener_token()
    cab = {"Authorization": "Bearer " + token, "Content-Type": "application/json", "Accept": "application/json"}
    cuerpo = json.dumps({"previousBillingCycles": 2, "activeServiceLinesOnly": True}).encode()
    resultados, pagina = [], 0
    while pagina < 20:
        j = pedir(f"{USO_URL}?page={pagina}&limit=50", cuerpo, cab)
        if j.get("isValid") is False:
            raise ErrorAPI("Starlink respondió con errores: " + json.dumps(j.get("errors"))[:300])
        contenido = j.get("content") or {}
        resultados += contenido.get("results") or []
        if contenido.get("isLastPage", True):
            break
        pagina += 1
    return resultados


def guardar_resultados(resultados):
    with DB_LOCK, conectar() as con:
        for r in resultados:
            linea = r.get("serviceLineNumber") or "?"
            plan = r.get("servicePlan") or {}
            limite = plan.get("usageLimitGB") or 0
            nombre = plan.get("overageName") or plan.get("productId") or ""
            for c in r.get("billingCycles") or []:
                inicio = (c.get("startDate") or "")[:10]
                if not inicio:
                    continue
                con.execute(
                    "INSERT OR REPLACE INTO ciclos VALUES(?,?,?,?,?,?,?,?)",
                    (linea, inicio, (c.get("endDate") or "")[:10], c.get("totalPriorityGB") or 0,
                     c.get("totalStandardGB") or 0, c.get("totalNonBillableGB") or 0, limite, nombre),
                )
                for d in c.get("dailyDataUsage") or []:
                    fecha = (d.get("date") or "")[:10]
                    if fecha:
                        con.execute(
                            "INSERT OR REPLACE INTO uso_diario VALUES(?,?,?,?,?,?)",
                            (linea, fecha, d.get("priorityGB") or 0, d.get("optInPriorityGB") or 0,
                             d.get("standardGB") or 0, d.get("nonBillableGB") or 0),
                        )


# ---------------------------------------------------------------- datos de ejemplo
def generar_demo():
    """Datos inventados para probar el panel sin credenciales."""
    rnd = random.Random(42)
    hoy = datetime.now(timezone.utc).date()
    inicio_actual = hoy - timedelta(days=11)
    ciclos = []
    for inicio in (inicio_actual - timedelta(days=60), inicio_actual - timedelta(days=30), inicio_actual):
        fin = inicio + timedelta(days=29)
        diario = []
        d = inicio
        while d <= min(fin, hoy):
            laboral = d.weekday() < 6
            diario.append({
                "date": d.isoformat() + "T00:00:00Z",
                "priorityGB": round(rnd.uniform(18, 40) if laboral else rnd.uniform(3, 9), 2),
                "optInPriorityGB": 0,
                "standardGB": round(rnd.uniform(1, 6), 2),
                "nonBillableGB": round(rnd.uniform(0.1, 0.6), 2),
            })
            d += timedelta(days=1)
        ciclos.append({
            "startDate": inicio.isoformat() + "T00:00:00Z",
            "endDate": fin.isoformat() + "T23:59:59Z",
            "dailyDataUsage": diario,
            "totalPriorityGB": round(sum(x["priorityGB"] for x in diario), 2),
            "totalStandardGB": round(sum(x["standardGB"] for x in diario), 2),
            "totalNonBillableGB": round(sum(x["nonBillableGB"] for x in diario), 2),
        })
    return [{
        "serviceLineNumber": "SL-DEMO-0001",
        "billingCycles": ciclos,
        "servicePlan": {"usageLimitGB": 1000, "overageName": "Plan de ejemplo (DEMO)", "productId": "demo"},
    }]


# ---------------------------------------------------------------- actualización
_hay_trabajo = threading.Event()
_actualizando = threading.Lock()


def actualizar():
    """Consulta (o simula) y guarda. Devuelve (ok, mensaje)."""
    if not _actualizando.acquire(blocking=False):
        return False, "Ya hay una actualización en curso."
    try:
        set_estado("ultimo_intento", datetime.now(timezone.utc).isoformat(timespec="seconds"))
        resultados = generar_demo() if DEMO else consultar_api()
        guardar_resultados(resultados)
        set_estado("ultima_actualizacion", datetime.now(timezone.utc).isoformat(timespec="seconds"))
        set_estado("ultimo_error", "")
        return True, "Datos actualizados."
    except ErrorAPI as e:
        set_estado("ultimo_error", str(e))
        return False, str(e)
    except Exception as e:  # cualquier otro fallo no debe tumbar el servidor
        set_estado("ultimo_error", f"Error inesperado: {e}")
        return False, str(e)
    finally:
        _actualizando.release()


def bucle_colector():
    while True:
        ok, msg = actualizar()
        print(f"[{datetime.now():%H:%M:%S}] {'OK' if ok else 'ERROR'}: {msg}", flush=True)
        _hay_trabajo.clear()
        inicio = time.time()
        while not _hay_trabajo.wait(5):  # revisa cada 5 s por si cambió la frecuencia
            if time.time() - inicio >= FRECUENCIA * 60:
                break


# ---------------------------------------------------------------- consultas para la API propia
def a_fecha(texto):
    return datetime.strptime(texto, "%Y-%m-%d").date()


def resumen():
    with DB_LOCK, conectar() as con:
        fila = con.execute("SELECT MAX(inicio) AS i FROM ciclos").fetchone()
        if not fila or not fila["i"]:
            return {"sin_datos": True}
        inicio = fila["i"]
        c = con.execute(
            "SELECT MAX(fin) AS fin, SUM(prioridad_gb) AS p, SUM(estandar_gb) AS s, SUM(nofact_gb) AS n, "
            "SUM(limite_gb) AS lim, MAX(plan) AS plan FROM ciclos WHERE inicio=?", (inicio,)
        ).fetchone()
    fin = c["fin"] or inicio
    hoy = datetime.now(timezone.utc).date()
    dias_totales = max(1, (a_fecha(fin) - a_fecha(inicio)).days + 1)
    transcurridos = min(dias_totales, max(1, (hoy - a_fecha(inicio)).days + 1))
    prior = c["p"] or 0
    promedio = prior / transcurridos
    return {
        "sin_datos": False,
        "ciclo_inicio": inicio, "ciclo_fin": fin,
        "dias_totales": dias_totales, "dias_transcurridos": transcurridos,
        "prioridad_gb": round(prior, 2), "estandar_gb": round(c["s"] or 0, 2),
        "nofact_gb": round(c["n"] or 0, 2), "limite_gb": round(c["lim"] or 0, 2),
        "porcentaje": round(prior / c["lim"] * 100, 1) if c["lim"] else None,
        "promedio_diario_gb": round(promedio, 2),
        "proyeccion_gb": round(promedio * dias_totales, 2),
        "plan": c["plan"] or "",
    }


def diario(dias):
    with DB_LOCK, conectar() as con:
        filas = con.execute(
            "SELECT fecha, SUM(prioridad_gb) p, SUM(optin_gb) o, SUM(estandar_gb) s, SUM(nofact_gb) n "
            "FROM uso_diario GROUP BY fecha ORDER BY fecha DESC LIMIT ?", (dias,)
        ).fetchall()
    if not filas:
        return []
    por_fecha = {f["fecha"]: f for f in filas}
    d, ultimo = a_fecha(min(por_fecha)), max(a_fecha(max(por_fecha)), datetime.now(timezone.utc).date())
    salida = []
    while d <= ultimo:  # rellena con 0 los días sin consumo
        f = por_fecha.get(d.isoformat())
        salida.append({
            "fecha": d.isoformat(),
            "prioridad_gb": round(f["p"], 2) if f else 0,
            "estandar_gb": round(f["s"], 2) if f else 0,
            "nofact_gb": round(f["n"], 2) if f else 0,
        })
        d += timedelta(days=1)
    return salida


def ciclos():
    with DB_LOCK, conectar() as con:
        filas = con.execute(
            "SELECT inicio, MAX(fin) fin, SUM(prioridad_gb) p, SUM(estandar_gb) s, SUM(nofact_gb) n, SUM(limite_gb) lim "
            "FROM ciclos GROUP BY inicio ORDER BY inicio DESC"
        ).fetchall()
    return [{"inicio": f["inicio"], "fin": f["fin"], "prioridad_gb": round(f["p"], 2),
             "estandar_gb": round(f["s"], 2), "nofact_gb": round(f["n"], 2), "limite_gb": round(f["lim"], 2)}
            for f in filas]


def _minutos_desde(texto):
    if not texto:
        return None
    try:
        t = datetime.fromisoformat(texto)
    except ValueError:
        return None
    return max(0.0, (datetime.now(timezone.utc) - t).total_seconds() / 60)


def estado():
    ultima = get_estado("ultima_actualizacion")
    error = get_estado("ultimo_error", "")
    desde_ok = _minutos_desde(ultima)
    desde_intento = _minutos_desde(get_estado("ultimo_intento"))
    if DEMO:
        nivel = "demo"
    elif error:
        nivel = "error"
    elif desde_ok is None:
        nivel = "esperando"
    elif desde_ok > FRECUENCIA * 2 + 5:
        nivel = "desactualizado"
    else:
        nivel = "ok"
    base = desde_intento if desde_intento is not None else desde_ok
    return {
        "sitio": SITIO, "demo": DEMO, "nivel": nivel,
        "ultima_actualizacion": ultima, "ultimo_error": error, "cada_minutos": FRECUENCIA,
        "frecuencia_min": FRECUENCIA_MIN, "frecuencia_max": FRECUENCIA_MAX,
        "minutos_desde_actualizacion": None if desde_ok is None else round(desde_ok, 1),
        "minutos_hasta_proxima": None if base is None else max(0, math.ceil(FRECUENCIA - base)),
    }


# ---------------------------------------------------------------- servidor web
class Manejador(BaseHTTPRequestHandler):
    server_version = "PortalStarlink/1.0"

    def log_message(self, formato, *args):  # silencia el log por cada petición
        pass

    def responder(self, codigo, cuerpo, tipo="application/json; charset=utf-8"):
        datos = cuerpo if isinstance(cuerpo, bytes) else json.dumps(cuerpo, ensure_ascii=False).encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(datos)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(datos)

    def redirigir(self, destino):
        self.send_response(301)
        self.send_header("Location", destino)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def ruta_interna(self, ruta):
        """Quita la subruta. Devuelve la ruta interna o None si no corresponde (ya respondió)."""
        if not PREFIJO:
            return ruta
        if ruta == PREFIJO or ruta == "/":
            self.redirigir(PREFIJO + "/")
            return None
        if ruta.startswith(PREFIJO + "/"):
            return ruta[len(PREFIJO):]
        self.responder(404, {"error": "No encontrado", "pista": f"El portal está en {PREFIJO}/"})
        return None

    def do_GET(self):
        url = urllib.parse.urlparse(self.path)
        params = urllib.parse.parse_qs(url.query)
        ruta = self.ruta_interna(url.path)
        if ruta is None:
            return
        if ruta in ("/", "/index.html"):
            html = (CARPETA / "index.html").read_text(encoding="utf-8")
            enlace = ('<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Roboto&display=swap">'
                      if FUENTES_WEB else "")
            self.responder(200, html.replace("<!--FUENTES_WEB-->", enlace).encode("utf-8"), "text/html; charset=utf-8")
        elif ruta.startswith("/fuentes/"):
            nombre = ruta[len("/fuentes/"):]
            tipos = {".woff2": "font/woff2", ".woff": "font/woff", ".ttf": "font/ttf", ".otf": "font/otf"}
            archivo = CARPETA / "fuentes" / nombre
            if "/" in nombre or "\\" in nombre or archivo.suffix.lower() not in tipos or not archivo.is_file():
                self.responder(404, {"error": "No encontrado"})
            else:
                self.responder(200, archivo.read_bytes(), tipos[archivo.suffix.lower()])
        elif ruta == "/api/resumen":
            self.responder(200, resumen())
        elif ruta == "/api/diario":
            try:
                dias = min(400, max(1, int(params.get("dias", ["45"])[0])))
            except ValueError:
                dias = 45
            self.responder(200, diario(dias))
        elif ruta == "/api/ciclos":
            self.responder(200, ciclos())
        elif ruta == "/api/estado":
            self.responder(200, estado())
        else:
            self.responder(404, {"error": "No encontrado"})

    def do_POST(self):
        ruta = self.ruta_interna(urllib.parse.urlparse(self.path).path)
        if ruta is None:
            return
        if ruta == "/api/actualizar":
            ok, msg = actualizar()
            self.responder(200 if ok else 502, {"ok": ok, "mensaje": msg})
        elif ruta == "/api/frecuencia":
            try:
                largo = int(self.headers.get("Content-Length") or 0)
                if largo > 1024:
                    raise ValueError
                minutos = json.loads(self.rfile.read(largo) or b"{}").get("minutos")
                if isinstance(minutos, bool) or not isinstance(minutos, int):
                    raise ValueError
            except (ValueError, TypeError, AttributeError):
                self.responder(400, {"ok": False, "mensaje": "Se esperaba un número entero de minutos."})
                return
            if not FRECUENCIA_MIN <= minutos <= FRECUENCIA_MAX:
                self.responder(400, {"ok": False, "mensaje": f"La frecuencia debe estar entre {FRECUENCIA_MIN} y {FRECUENCIA_MAX} minutos."})
                return
            guardar_frecuencia(minutos)
            self.responder(200, {"ok": True, "minutos": minutos})
        else:
            self.responder(404, {"error": "No encontrado"})


def principal():
    iniciar_db()
    cargar_frecuencia()
    threading.Thread(target=bucle_colector, daemon=True).start()
    servidor = ThreadingHTTPServer((HOST, PUERTO), Manejador)
    url = f"http://localhost:{PUERTO}{PREFIJO}/"
    print("=" * 60)
    print(f" Portal de consumo Starlink - {SITIO}")
    print(f" Abre en el navegador: {url}")
    if DEMO:
        print(" *** MODO DEMO: datos inventados (faltan las credenciales en configuracion.txt) ***")
    else:
        print(f" Consultando Starlink cada {FRECUENCIA} minutos (se cambia desde el panel con el botón Editar).")
    print(" Para detenerlo presiona Ctrl+C o cierra esta ventana.")
    print("=" * 60, flush=True)
    if ABRIR_NAVEGADOR:
        threading.Timer(1.5, lambda: webbrowser.open(url)).start()
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        print("\nDetenido.")


if __name__ == "__main__":
    principal()
