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
import calendar
import caidas
import csv
import informe
import io
from datetime import date, datetime, timedelta, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

CARPETA = Path(__file__).resolve().parent

# URLs oficiales de Starlink (se pueden cambiar con variables de entorno para pruebas)
TOKEN_URL = os.environ.get("STARLINK_TOKEN_URL", "https://starlink.com/api/auth/connect/token")
USO_URL = os.environ.get("STARLINK_USO_URL", "https://starlink.com/api/public/v2/data-usage/query")
TELEMETRIA_URL = os.environ.get("STARLINK_TELEMETRIA_URL", "https://starlink.com/api/public/v2/telemetry/stream")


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
try:
    LIMITE_GB = float(os.environ.get("LIMITE_GB", "500"))  # plan de datos prioritarios (GB por periodo)
    if LIMITE_GB <= 0:
        raise ValueError
except ValueError:
    LIMITE_GB = 500.0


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
INFORMES_DIR = CARPETA / ("informes_demo" if DEMO else "informes")  # informes Excel archivados (periodos cerrados)
DIAS_CAIDAS = 200  # cuánto historial de minutos se conserva para las caídas
CONSOLIDADO_PERIODOS = max(1, int(os.environ.get("CONSOLIDADO_PERIODOS", "3")))  # el consolidado (trimestral) se habilita con 3 periodos cerrados (unos 3 meses)
MAX_PERIODOS = 6  # cuántos periodos se muestran y se conservan archivados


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
            CREATE TABLE IF NOT EXISTS caida_min(
                minuto TEXT PRIMARY KEY, n INTEGER, perdida REAL, latencia REAL, silencios INTEGER);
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


def fecha_fin_ciclo(texto, inicio):
    """Fecha de fin del ciclo. Si Starlink manda la medianoche exacta se toma como límite exclusivo (día anterior)."""
    texto = texto or ""
    try:
        dt = datetime.fromisoformat(texto.replace("Z", "+00:00"))
    except ValueError:
        return texto[:10]
    d = dt.date()
    if dt.hour == dt.minute == dt.second == 0 and d > datetime.strptime(inicio, "%Y-%m-%d").date():
        d -= timedelta(days=1)
    return d.isoformat()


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
                    (linea, inicio, fecha_fin_ciclo(c.get("endDate"), inicio), c.get("totalPriorityGB") or 0,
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
def _dia28(d, meses_atras=0):
    """El día 28 del mes de `d` (o de varios meses antes)."""
    m = d.year * 12 + d.month - 1 - meses_atras
    return date(m // 12, m % 12 + 1, 28)


def generar_demo():
    """Datos inventados (ciclos del 28 al 28, plan de 500 GB) para probar el panel sin credenciales."""
    rnd = random.Random(42)
    hoy_ = hoy()
    actual = _dia28(hoy_) if hoy_.day >= 28 else _dia28(hoy_, 1)
    ciclos = []
    for atras in (2, 1, 0):
        inicio = _dia28(actual, atras)
        fin = _dia28(actual, atras - 1) - timedelta(days=1)
        diario = []
        d = inicio
        while d <= min(fin, hoy_):
            laboral = d.weekday() < 6
            diario.append({
                "date": d.isoformat() + "T00:00:00Z",
                "priorityGB": round(rnd.uniform(11, 23) if laboral else rnd.uniform(2, 6), 2),
                "optInPriorityGB": 0,
                "standardGB": round(rnd.uniform(0.5, 3), 2),
                "nonBillableGB": round(rnd.uniform(0.1, 0.5), 2),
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
        "servicePlan": {"usageLimitGB": LIMITE_GB, "overageName": "Plan de ejemplo (DEMO)", "productId": "demo"},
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
        if DEMO:
            llenar_demo_caidas()
        limpiar_minutos()
        set_estado("ultima_actualizacion", datetime.now(timezone.utc).isoformat(timespec="seconds"))
        set_estado("ultimo_error", "")
        try:
            archivar_informes()
        except Exception as e:  # archivar es secundario: nunca debe marcar la consulta como fallida
            print(f"[informes] No se pudo archivar: {e}")
        return True, "Datos actualizados."
    except ErrorAPI as e:
        set_estado("ultimo_error", str(e))
        return False, str(e)
    except Exception as e:  # cualquier otro fallo no debe tumbar el servidor
        set_estado("ultimo_error", f"Error inesperado: {e}")
        return False, str(e)
    finally:
        _actualizando.release()


# ---------------------------------------------------------------- caídas (telemetría)
def registrar_minutos(por_minuto, silencio_en=None):
    """Suma muestras de telemetría a su minuto. `silencio_en`: minuto en el que una consulta salió vacía."""
    with DB_LOCK, conectar() as con:
        sql = ("INSERT INTO caida_min(minuto,n,perdida,latencia,silencios) VALUES(?,?,?,?,?) "
               "ON CONFLICT(minuto) DO UPDATE SET n=n+excluded.n, perdida=perdida+excluded.perdida, "
               "latencia=latencia+excluded.latencia, silencios=silencios+excluded.silencios")
        for minuto, (n, perdida, latencia, _) in por_minuto.items():
            con.execute(sql, (minuto, n, perdida, latencia, 0))
        if silencio_en:
            con.execute(sql, (silencio_en, 0, 0.0, 0.0, 1))


def limpiar_minutos():
    limite = (datetime.now(timezone.utc) - timedelta(days=DIAS_CAIDAS)).strftime(caidas.FMT)
    with DB_LOCK, conectar() as con:
        con.execute("DELETE FROM caida_min WHERE minuto < ?", (limite,))


def llenar_demo_caidas():
    """Modo demo: inventa minutos de telemetría (con caídas ocasionales) hasta este momento."""
    ahora = datetime.now(timezone.utc).replace(tzinfo=None, second=0, microsecond=0)
    with DB_LOCK, conectar() as con:
        ultimo = con.execute("SELECT MAX(minuto) m FROM caida_min").fetchone()["m"]
        desde = caidas.a_dt(ultimo) + timedelta(minutes=1) if ultimo else ahora - timedelta(days=70)
        if desde > ahora:
            return
        filas = caidas.generar_demo(desde, ahora + timedelta(minutes=1))
        con.executemany("INSERT OR REPLACE INTO caida_min VALUES(?,?,?,?,?)", filas)


def bucle_telemetria():
    """Lee la telemetría de la antena sin parar (Starlink solo la guarda 8 horas, por eso hay que ir guardándola)."""
    if DEMO:
        return
    while True:
        inicio = time.time()
        try:
            token = obtener_token()
            cab = {"Authorization": "Bearer " + token, "Content-Type": "application/json", "Accept": "application/json"}
            j = pedir(TELEMETRIA_URL, json.dumps({"batchSize": 1000, "maxLingerMs": 15000}).encode(), cab)
            por_minuto = caidas.parsear_stream(j)
            espero_completo = time.time() - inicio >= 10  # la consulta esperó sus 15 s y no llegó nada
            vacio = caidas.minuto_de(datetime.now(timezone.utc)) if (not por_minuto and espero_completo) else None
            registrar_minutos(por_minuto, vacio)
            set_estado("telemetria_error", "")
            set_estado("telemetria_ultima", datetime.now(timezone.utc).isoformat(timespec="seconds"))
        except ErrorAPI as e:
            msg = str(e)
            if "HTTP 401" in msg:
                _token["valor"] = None  # token vencido: se pide otro en el siguiente intento
            set_estado("telemetria_error", msg)
            time.sleep(300 if "HTTP 403" in msg else 30)
        except Exception as e:
            set_estado("telemetria_error", f"Error inesperado: {e}")
            time.sleep(30)
        time.sleep(max(0.0, 5 - (time.time() - inicio)))  # nunca más de ~12 consultas por minuto


def estado_telemetria():
    if DEMO:
        return {"nivel": "demo", "mensaje": "Datos de ejemplo: las caídas son inventadas."}
    err = get_estado("telemetria_error", "")
    desde = _minutos_desde(get_estado("telemetria_ultima"))
    if "HTTP 403" in err:
        return {"nivel": "sin_permiso", "mensaje": "Falta el permiso Device telemetry (View) en la cuenta de servicio de Starlink.",
                "detalle": err}
    if err:
        return {"nivel": "error", "mensaje": "No se pudo leer la telemetría de la antena. Se reintenta sola.", "detalle": err}
    if desde is None:
        return {"nivel": "esperando", "mensaje": "Esperando los primeros datos de la antena."}
    if desde > 5:
        return {"nivel": "error", "mensaje": "Hace más de 5 minutos que no llegan datos de la antena.", "detalle": ""}
    return {"nivel": "ok", "mensaje": "Leyendo la telemetría de la antena."}


def _a_local(dt_utc):
    return dt_utc.replace(tzinfo=timezone.utc).astimezone().replace(tzinfo=None)


def _local_a_utc(d):
    """Medianoche local de la fecha `d` -> datetime UTC sin zona."""
    return datetime.combine(d, datetime.min.time()).astimezone(timezone.utc).replace(tzinfo=None)


def caidas_periodo(inicio_txt, fin_txt):
    """Caídas de un periodo (28 a 28) en hora local, o None si no hay minutos monitoreados."""
    desde, hasta = _local_a_utc(a_fecha(inicio_txt)), _local_a_utc(a_fecha(fin_txt) + timedelta(days=1))
    ahora = datetime.now(timezone.utc)
    with DB_LOCK, conectar() as con:
        filas = [(f["minuto"], f["n"], f["perdida"], f["silencios"]) for f in con.execute(
            "SELECT minuto,n,perdida,silencios FROM caida_min WHERE minuto >= ? AND minuto < ? ORDER BY minuto",
            (desde.strftime(caidas.FMT), hasta.strftime(caidas.FMT)))]
    eventos, monitoreados = caidas.calcular_eventos(filas, ahora)
    if not monitoreados:
        return None
    transcurrido = max(1, int((min(ahora.replace(tzinfo=None), hasta) - desde).total_seconds() // 60))
    for e in eventos:
        e["inicio"], e["fin"] = _a_local(e["inicio"]), _a_local(e["fin"])
    return {"eventos": eventos, "resumen": caidas.resumir(eventos, monitoreados, transcurrido)}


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
def hoy():
    """Fecha de hoy en la hora local de la PC."""
    return datetime.now().date()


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
            "MAX(plan) AS plan FROM ciclos WHERE inicio=?", (inicio,)
        ).fetchone()
        fin = c["fin"] or inicio
        hoy_ = hoy()
        desde7 = max(a_fecha(inicio), hoy_ - timedelta(days=6))
        u7 = con.execute(
            "SELECT COALESCE(SUM(prioridad_gb), 0) AS t FROM uso_diario WHERE fecha BETWEEN ? AND ?",
            (desde7.isoformat(), hoy_.isoformat()),
        ).fetchone()["t"]
    dias_totales = max(1, (a_fecha(fin) - a_fecha(inicio)).days + 1)
    transcurridos = min(dias_totales, max(1, (hoy_ - a_fecha(inicio)).days + 1))
    prior = c["p"] or 0
    promedio = prior / transcurridos
    # Análisis contra el plan: presupuesto semanal = límite / semanas del periodo
    presupuesto_sem = LIMITE_GB / (dias_totales / 7)
    promedio_sem = promedio * 7
    return {
        "sin_datos": False,
        "ciclo_inicio": inicio, "ciclo_fin": fin,
        "dias_totales": dias_totales, "dias_transcurridos": transcurridos,
        "prioridad_gb": round(prior, 2), "estandar_gb": round(c["s"] or 0, 2),
        "nofact_gb": round(c["n"] or 0, 2), "limite_gb": round(LIMITE_GB, 2),
        "porcentaje": round(prior / LIMITE_GB * 100, 1),
        "promedio_diario_gb": round(promedio, 2),
        "promedio_semanal_gb": round(promedio_sem, 2),
        "presupuesto_semanal_gb": round(presupuesto_sem, 2),
        "porcentaje_semanal": round(promedio_sem / presupuesto_sem * 100, 1),
        "ultimos_7_dias_gb": round(u7, 2),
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
    d, ultimo = a_fecha(min(por_fecha)), max(a_fecha(max(por_fecha)), hoy())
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


def _periodo_cerrado(fin_txt):
    """Un periodo se archiva 2 días después de cerrar, para dar tiempo a que Starlink complete los últimos datos."""
    return hoy() >= a_fecha(fin_txt) + timedelta(days=2)


def _ruta_informe(inicio_txt):
    return INFORMES_DIR / f"informe_{inicio_txt}.xlsx"


def ciclos():
    with DB_LOCK, conectar() as con:
        filas = con.execute(
            "SELECT inicio, MAX(fin) fin, SUM(prioridad_gb) p, SUM(estandar_gb) s, SUM(nofact_gb) n "
            "FROM ciclos GROUP BY inicio ORDER BY inicio DESC LIMIT ?", (MAX_PERIODOS,)
        ).fetchall()
    salida = []
    for f in filas:
        fin = f["fin"] or f["inicio"]
        dias = max(1, (a_fecha(fin) - a_fecha(f["inicio"])).days + 1)
        trans = min(dias, max(1, (hoy() - a_fecha(f["inicio"])).days + 1))
        prom = f["p"] / trans
        salida.append({
            "inicio": f["inicio"], "fin": fin, "dias": dias, "dias_transcurridos": trans,
            "prioridad_gb": round(f["p"], 2), "estandar_gb": round(f["s"], 2), "nofact_gb": round(f["n"], 2),
            "limite_gb": round(LIMITE_GB, 2), "porcentaje": round(f["p"] / LIMITE_GB * 100, 1),
            "promedio_diario_gb": round(prom, 2), "promedio_semanal_gb": round(prom * 7, 2),
            "en_curso": fin >= hoy().isoformat(),
            "archivado": _ruta_informe(f["inicio"]).is_file(),
        })
    return salida


def archivar_informes():
    """Guarda el informe de cada periodo ya cerrado (solo los que tienen datos) y borra los que salen de los últimos 6."""
    INFORMES_DIR.mkdir(exist_ok=True)
    vigentes = set()
    for c in ciclos():
        vigentes.add(_ruta_informe(c["inicio"]).name)
        if not _periodo_cerrado(c["fin"]) or c["archivado"]:
            continue
        datos = datos_informe(c["inicio"])
        if datos is None or not any(f[1] or f[2] or f[3] for f in datos["filas"]):
            continue  # sin consumo registrado no se crea un documento vacío
        ruta = _ruta_informe(c["inicio"])
        tmp = ruta.with_suffix(".tmp")
        tmp.write_bytes(informe.generar_bytes(**datos))
        tmp.replace(ruta)  # se escribe completo o no se escribe: nunca queda un archivo a medias
    for viejo in INFORMES_DIR.glob("informe_*.xlsx"):
        if viejo.name not in vigentes:
            viejo.unlink()


# ---------------------------------------------------------------- CSV y consolidado trimestral (3 meses)
TIPOS_CSV = {"diario": "consumo diario", "caidas": "caidas"}


def csv_bytes(cabecera, filas):
    """CSV universal: comas, comillas solo si hacen falta, saltos CRLF y UTF-8 con BOM (Excel muestra bien las tildes)."""
    buf = io.StringIO(newline="")
    w = csv.writer(buf, lineterminator="\r\n")
    w.writerow(cabecera)
    w.writerows(filas)
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


def _gb(x):
    return f"{x:.2f}"


def filas_csv_diario(filas):
    return [[f[0].isoformat(), _gb(f[1]), _gb(f[2]), _gb(f[3]), _gb(f[1] + f[2] + f[3])] for f in filas]


CAB_DIARIO = ["fecha", "prioritario_gb", "estandar_gb", "no_facturable_gb", "total_gb"]
CAB_CAIDAS = ["inicio", "fin", "duracion_min", "tipo"]


def filas_csv_caidas(eventos):
    return [[e["inicio"].strftime("%Y-%m-%d %H:%M"), e["fin"].strftime("%Y-%m-%d %H:%M"), e["minutos"], e["tipo"]]
            for e in sorted(eventos, key=lambda e: e["inicio"])]


def _sumar_meses(d, k):
    m = d.month - 1 + k
    anio, mes = d.year + m // 12, m % 12 + 1
    return date(anio, mes, min(d.day, calendar.monthrange(anio, mes)[1]))


def periodos_cerrados():
    """Todos los periodos ya cerrados (con la espera de 2 días), del más reciente al más antiguo: [(inicio, fin)]."""
    with DB_LOCK, conectar() as con:
        filas = con.execute("SELECT inicio, MAX(fin) fin FROM ciclos GROUP BY inicio ORDER BY inicio DESC").fetchall()
    return [(f["inicio"], f["fin"] or f["inicio"]) for f in filas if _periodo_cerrado(f["fin"] or f["inicio"])]


def estado_consolidado():
    cerrados = periodos_cerrados()
    n = CONSOLIDADO_PERIODOS
    hechos = min(len(cerrados), n)
    disponible = len(cerrados) >= n
    fecha = None
    if disponible:
        usados = cerrados[:n]
        desde, hasta = usados[-1][0], usados[0][1]
    else:
        desde = hasta = None
        faltan = n - len(cerrados)
        with DB_LOCK, conectar() as con:  # periodo que está corriendo ahora: de ahí se cuenta hacia adelante
            ab = con.execute("SELECT MAX(fin) f FROM ciclos WHERE fin >= ?", (hoy().isoformat(),)).fetchone()["f"]
        base = a_fecha(ab) if ab else (a_fecha(cerrados[0][1]) if cerrados else None)
        if base:
            cierre = _sumar_meses(base, faltan - 1 if ab else faltan)
            fecha = (cierre + timedelta(days=2)).isoformat()  # 2 días de espera para que Starlink complete los últimos datos
    return {"necesarios": n, "cerrados": hechos, "disponible": disponible, "fecha_estimada": fecha, "desde": desde, "hasta": hasta}


def datos_consolidado():
    """Datos de los últimos N periodos cerrados (de más antiguo a más reciente) o None si aún no hay N."""
    cerrados = periodos_cerrados()
    if len(cerrados) < CONSOLIDADO_PERIODOS:
        return None
    periodos = []
    for inicio, _ in reversed(cerrados[:CONSOLIDADO_PERIODOS]):
        d = datos_informe(inicio)
        periodos.append({"inicio": d["inicio"], "fin": d["fin"], "filas": d["filas"], "caidas": d["caidas"]})
    return periodos


def datos_informe(inicio_txt):
    """Reúne lo necesario para el informe del periodo que empieza en `inicio_txt`. None si no existe."""
    with DB_LOCK, conectar() as con:
        c = con.execute("SELECT MAX(fin) AS fin FROM ciclos WHERE inicio=?", (inicio_txt,)).fetchone()
        if not c or c["fin"] is None:
            return None
        fin_txt = c["fin"] or inicio_txt
        uso = {f["fecha"]: (f["p"], f["s"], f["n"]) for f in con.execute(
            "SELECT fecha, SUM(prioridad_gb) p, SUM(estandar_gb) s, SUM(nofact_gb) n FROM uso_diario "
            "WHERE fecha BETWEEN ? AND ? GROUP BY fecha", (inicio_txt, fin_txt))}
        previos = con.execute(
            "SELECT inicio, MAX(fin) fin, SUM(prioridad_gb) p, SUM(estandar_gb) s, SUM(nofact_gb) n FROM ciclos "
            "WHERE inicio < ? GROUP BY inicio ORDER BY inicio DESC LIMIT 2", (inicio_txt,)).fetchall()
    inicio, fin, hoy_ = a_fecha(inicio_txt), a_fecha(fin_txt), hoy()
    ultimo = max(inicio, min(fin, hoy_))
    filas, d = [], inicio
    while d <= ultimo:  # los días sin consumo no vienen de Starlink: se rellenan con 0
        p, e, n = uso.get(d.isoformat(), (0, 0, 0))
        filas.append((d, p or 0, e or 0, n or 0))
        d += timedelta(days=1)
    return {
        "caidas": caidas_periodo(inicio_txt, fin_txt),
        "sitio": SITIO, "inicio": inicio, "fin": fin, "hoy": hoy_, "filas": filas, "limite_gb": LIMITE_GB,
        "previos": [(a_fecha(x["inicio"]), a_fecha(x["fin"] or x["inicio"]), x["p"] or 0, x["s"] or 0, x["n"] or 0) for x in previos],
    }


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

    def responder(self, codigo, cuerpo, tipo="application/json; charset=utf-8", extra=None):
        datos = cuerpo if isinstance(cuerpo, bytes) else json.dumps(cuerpo, ensure_ascii=False).encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(datos)))
        self.send_header("Cache-Control", "no-store")
        for clave, valor in (extra or {}).items():
            self.send_header(clave, valor)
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
        elif ruta == "/ayuda.html":
            archivo = CARPETA / "ayuda.html"
            if archivo.is_file():
                self.responder(200, archivo.read_bytes(), "text/html; charset=utf-8")
            else:
                self.responder(404, {"error": "No encontrado"})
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
        elif ruta == "/api/caidas":
            lista = {c["inicio"]: c for c in ciclos()}
            inicio_txt = params.get("inicio", [next(iter(lista), None)])[0]
            if inicio_txt not in lista:
                self.responder(200, {"estado": estado_telemetria(), "hay_datos": False})
                return
            c = lista[inicio_txt]
            r = caidas_periodo(c["inicio"], c["fin"])
            eventos = sorted((r or {"eventos": []})["eventos"], key=lambda e: e["inicio"], reverse=True)
            self.responder(200, {
                "estado": estado_telemetria(), "hay_datos": r is not None, "inicio": c["inicio"], "fin": c["fin"],
                "resumen": r["resumen"] if r else None, "total_eventos": len(eventos),
                "eventos": [{"inicio": e["inicio"].strftime("%Y-%m-%d %H:%M"), "fin": e["fin"].strftime("%Y-%m-%d %H:%M"),
                             "minutos": e["minutos"], "tipo": e["tipo"], "en_curso": e["en_curso"]} for e in eventos[:30]],
            })
        elif ruta == "/api/csv":
            tipo, inicio_txt = params.get("tipo", [""])[0], params.get("inicio", [""])[0]
            lista = {c["inicio"]: c for c in ciclos()}
            if tipo not in TIPOS_CSV or inicio_txt not in lista:
                self.responder(404, {"error": "No hay datos de ese periodo."})
                return
            c = lista[inicio_txt]
            if tipo == "diario":
                contenido = csv_bytes(CAB_DIARIO, filas_csv_diario(datos_informe(inicio_txt)["filas"]))
            else:
                r = caidas_periodo(c["inicio"], c["fin"])
                if r is None:
                    self.responder(404, {"error": "Ese periodo no tiene caídas medidas: el portal aún no recibía datos de la antena."})
                    return
                contenido = csv_bytes(CAB_CAIDAS, filas_csv_caidas(r["eventos"]))
            nombre = f"Starlink {SITIO} {TIPOS_CSV[tipo]} {c['inicio']} a {c['fin']}.csv"
            self.responder(200, contenido, "text/csv; charset=utf-8", {
                "Content-Disposition": f"attachment; filename=\"datos.csv\"; filename*=UTF-8''{urllib.parse.quote(nombre)}"})
        elif ruta == "/api/consolidado":
            formato = params.get("formato", [""])[0]
            if not formato:
                self.responder(200, estado_consolidado())
                return
            periodos = datos_consolidado()
            if periodos is None:
                self.responder(403, {"error": "El consolidado se habilita cuando se cumplan los periodos necesarios."})
                return
            rango = f"{periodos[0]['inicio']:%Y-%m-%d} a {periodos[-1]['fin']:%Y-%m-%d}"
            try:
                if formato == "xlsx":
                    contenido = informe.generar_consolidado_bytes(sitio=SITIO, limite_gb=LIMITE_GB, periodos=periodos, hoy=hoy())
                    nombre, tipo = f"Consolidado consumo Starlink {SITIO} {rango}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                elif formato == "diario":
                    filas = [[k] + f for k, p in enumerate(periodos, 1) for f in filas_csv_diario(p["filas"])]
                    contenido = csv_bytes(["periodo"] + CAB_DIARIO, filas)
                    nombre, tipo = f"Starlink {SITIO} consumo diario {rango}.csv", "text/csv; charset=utf-8"
                elif formato == "caidas":
                    filas = [[k] + f for k, p in enumerate(periodos, 1) for f in filas_csv_caidas((p["caidas"] or {"eventos": []})["eventos"])]
                    if not any(p["caidas"] for p in periodos):
                        self.responder(404, {"error": "Ninguno de esos periodos tiene caídas medidas."})
                        return
                    contenido = csv_bytes(["periodo"] + CAB_CAIDAS, filas)
                    nombre, tipo = f"Starlink {SITIO} caidas {rango}.csv", "text/csv; charset=utf-8"
                else:
                    self.responder(404, {"error": "Formato no válido."})
                    return
            except Exception as e:
                self.responder(500, {"error": f"No se pudo generar el archivo: {e}"})
                return
            self.responder(200, contenido, tipo, {
                "Content-Disposition": f"attachment; filename=\"archivo\"; filename*=UTF-8''{urllib.parse.quote(nombre)}"})
        elif ruta == "/api/informe":
            inicio_txt = params.get("inicio", [None])[0]
            if inicio_txt is None:  # sin parámetro: el periodo más reciente
                lista = ciclos()
                inicio_txt = lista[0]["inicio"] if lista else None
            lista = {c["inicio"]: c for c in ciclos()}
            if inicio_txt not in lista:  # solo los periodos visibles (máx. 6); también evita rutas raras
                self.responder(404, {"error": "No hay datos de ese periodo todavía."})
                return
            c = lista[inicio_txt]
            try:
                if c["archivado"]:
                    contenido = _ruta_informe(inicio_txt).read_bytes()  # el mismo archivo guardado al cerrar el periodo
                else:
                    contenido = informe.generar_bytes(**datos_informe(inicio_txt))  # en curso: se arma al momento
            except Exception as e:
                self.responder(500, {"error": f"No se pudo generar el informe: {e}"})
                return
            nombre = informe.nombre_archivo(SITIO, a_fecha(c["inicio"]), a_fecha(c["fin"]))
            self.responder(200, contenido, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", {
                "Content-Disposition": f"attachment; filename=\"informe.xlsx\"; filename*=UTF-8''{urllib.parse.quote(nombre)}"})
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
    threading.Thread(target=bucle_telemetria, daemon=True).start()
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
