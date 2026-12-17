"""Lógica de caídas del servicio Starlink (sin base de datos ni red: solo cálculos).

Starlink NO entrega un dato de "caída". Se infiere de la telemetría de la antena, que llega cada 15 segundos:
- Pérdida: el promedio de pings perdidos del minuto es de 90% o más (hay señal de la antena pero no sale a internet).
- Sin señal: la antena dejó de reportar durante casi todo el minuto (apagada, sin internet o sin energía).
Una caída es una racha de minutos seguidos con alguno de esos dos estados, y dura más de 5 minutos (CAIDA_MINIMA_MIN = 6).
"""
import os
import random
from datetime import datetime, timedelta, timezone

UMBRAL_PERDIDA = 0.90      # fracción de pings perdidos del minuto para considerarlo caído
SILENCIOS_MIN = 3          # consultas vacías (de ~15 s) en el minuto para considerarlo "sin señal"
CAIDA_MINIMA_MIN = max(1, int(os.environ.get("CAIDA_MINIMA_MIN", "6")))  # solo cuentan las caídas de más de 5 minutos seguidos
FMT = "%Y-%m-%dT%H:%M"


def minuto_de_ns(ns):
    """Marca de tiempo UTC en nanosegundos -> 'AAAA-MM-DDTHH:MM' (UTC)."""
    return datetime.fromtimestamp(int(ns) / 1e9, tz=timezone.utc).strftime(FMT)


def minuto_de(dt_utc):
    return dt_utc.astimezone(timezone.utc).strftime(FMT)


def a_dt(minuto):
    return datetime.strptime(minuto, FMT)


def parsear_stream(j):
    """Respuesta de /telemetry/stream -> {minuto: [muestras, suma_perdida, suma_latencia, muestras_con_latencia]}.

    Solo se usan las antenas (tipo 'u'). Las columnas se leen por nombre porque su orden cambia entre versiones.
    """
    datos = (j or {}).get("data") or {}
    cols = (datos.get("columnNamesByDeviceType") or {}).get("u") or []
    idx = {c: i for i, c in enumerate(cols)}
    if "UtcTimestampNs" not in idx or "PingDropRateAvg" not in idx:
        return {}
    i_ts, i_drop, i_lat = idx["UtcTimestampNs"], idx["PingDropRateAvg"], idx.get("PingLatencyMsAvg")
    salida = {}
    for fila in datos.get("values") or []:
        try:
            if not fila or fila[0] != "u" or fila[i_ts] is None or fila[i_drop] is None:
                continue
            m = salida.setdefault(minuto_de_ns(fila[i_ts]), [0, 0.0, 0.0, 0])
            m[0] += 1
            m[1] += float(fila[i_drop])
            lat = fila[i_lat] if i_lat is not None and i_lat < len(fila) else None
            if lat is not None:
                m[2] += float(lat)
                m[3] += 1
        except (TypeError, ValueError, IndexError):
            continue  # una fila rara no debe tirar todo el lote
    return salida


def clasificar(n, suma_perdida, silencios):
    """Estado del minuto: 'ok', 'perdida', 'sin_senal' o None (no se sabe: el portal estaba apagado)."""
    if n > 0 and suma_perdida / n >= UMBRAL_PERDIDA:
        return "perdida"
    if n <= 2 and silencios >= SILENCIOS_MIN:
        return "sin_senal"
    if n > 0:
        return "ok"
    return None


def calcular_eventos(filas, ahora_utc, minimo=CAIDA_MINIMA_MIN):
    """filas: [(minuto, n, suma_perdida, silencios)] ordenadas. Devuelve (eventos, minutos_monitoreados).

    Cada evento: {inicio, fin (exclusivo), minutos, tipo, en_curso} con fechas en UTC.
    """
    eventos, monitoreados = [], 0
    racha = []  # [(minuto, estado)] consecutivos y caídos

    def cerrar():
        if len(racha) >= minimo:
            tipos = {e for _, e in racha}
            ini = a_dt(racha[0][0])
            fin = a_dt(racha[-1][0]) + timedelta(minutes=1)
            eventos.append({
                "inicio": ini, "fin": fin, "minutos": len(racha),
                "tipo": tipos.pop() if len(tipos) == 1 else "mixto",
                "en_curso": (ahora_utc.replace(tzinfo=None) - fin) <= timedelta(minutes=3),
            })
        racha.clear()

    previo = None
    for minuto, n, suma, sil in filas:
        est = clasificar(n, suma, sil)
        if est is None:
            cerrar(); previo = None
            continue
        monitoreados += 1
        consecutivo = previo is not None and a_dt(minuto) - a_dt(previo) == timedelta(minutes=1)
        if est == "ok":
            cerrar()
        else:
            if racha and not consecutivo:
                cerrar()
            racha.append((minuto, est))
        previo = minuto
    cerrar()
    return eventos, monitoreados


def resumir(eventos, monitoreados, minutos_periodo):
    caido = sum(e["minutos"] for e in eventos)
    return {
        "cantidad": len(eventos),
        "minutos_caido": caido,
        "mayor_min": max((e["minutos"] for e in eventos), default=0),
        "monitoreados_min": monitoreados,
        "periodo_min": minutos_periodo,
        "disponibilidad": round((1 - caido / monitoreados) * 100, 3) if monitoreados else None,
        "cobertura": round(min(1.0, monitoreados / minutos_periodo) * 100, 1) if minutos_periodo else 0.0,
    }


def generar_demo(desde, hasta, rnd=None):
    """Filas (minuto, n, suma_perdida, suma_latencia, silencios) inventadas entre dos instantes UTC (naive).

    Casi todo es normal y de vez en cuando aparece una caída de entre 2 y ~100 minutos.
    """
    rnd = rnd or random.Random(desde.strftime(FMT))
    filas, t, restante, tipo = [], desde, 0, None
    while t < hasta:
        if restante == 0 and rnd.random() < 1 / 4200:
            restante = rnd.choice([2, 3, 4, 6, 8, 12, 15, 22, 35, 48, 70, 95])
            tipo = rnd.choice(["perdida", "perdida", "sin_senal"])
        if restante > 0:
            restante -= 1
            if tipo == "perdida":
                filas.append((t.strftime(FMT), 4, 4 * rnd.uniform(0.95, 1.0), 4 * 0.0, 0))
            else:
                filas.append((t.strftime(FMT), 0, 0.0, 0.0, 4))
        else:
            filas.append((t.strftime(FMT), 4, 4 * rnd.uniform(0.0, 0.03), 4 * rnd.uniform(34, 52), 0))
        t += timedelta(minutes=1)
    return filas
