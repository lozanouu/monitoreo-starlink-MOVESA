"""Generador del informe de consumo Starlink en Excel (periodo de suscripción 28 a 28).

Usa XlsxWriter, que viene incluido en la carpeta "xlsxwriter" del proyecto: no hay que instalar nada.
Las fórmulas se escriben junto con su resultado ya calculado para que se vean bien incluso en
visores que no recalculan (vista previa del correo o del teléfono).
"""
import io
import re
import socket
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import xlsxwriter

AZUL, VERDE_AZUL, GRIS = "#2563EB", "#0D9488", "#9CA3AF"
NAVY, NAVY2, CLARO, BORDE, AMBAR = "#1F3A5F", "#2F5686", "#F3F4F6", "#D1D5DB", "#FEF3C7"
NUM, FECHA, PCT = "#,##0.0", "dd/mm/yyyy", "0.0%"
DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
_EPOCA = date(1899, 12, 30)


def round(x, n=0):  # redondeo como Excel (mitad hacia arriba), no el de Python
    return float(Decimal(repr(float(x))).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))


def serial(d):
    """Número de serie de Excel para una fecha."""
    return (d - _EPOCA).days


def nombre_archivo(sitio, inicio, fin):
    base = f"Informe consumo Starlink {sitio} {inicio:%Y-%m-%d} a {fin:%Y-%m-%d}"
    return re.sub(r"[^\w .\-]", "", base, flags=re.UNICODE) + ".xlsx"


def generar_bytes(**datos):
    memoria = io.BytesIO()
    crear_informe(memoria, **datos)
    return memoria.getvalue()


def crear_informe(destino, *, sitio, inicio, fin, hoy, filas, limite_gb, previos,
                  empresa="Motos y Vehículos S.A. (MOVESA)", nombre_pc=None, caidas=None):
    """Escribe el informe en `destino` (ruta o BytesIO).

    filas   : lista de (fecha, prioritario, estandar, no_facturable) sin huecos, desde `inicio`.
    previos : periodos anteriores, el más reciente primero (máximo 2): (inicio, fin, prior, estandar, nofact).
    caidas  : None (sin datos de telemetría: no se crea la hoja) o {"eventos": [{inicio, fin, minutos, tipo}], "resumen": {...}}.
    hoy     : fecha de generación (decide si el periodo está cerrado o en curso).
    """
    nombre_pc = nombre_pc or socket.gethostname()
    n = len(filas)
    R0, R1 = 5, 4 + n          # filas de datos en la hoja Diario (numeración de Excel)
    RT = R1 + 1                # fila de totales

    # ---------------- cálculos (para mostrar el resultado de cada fórmula sin recalcular)
    dias_periodo = (fin - inicio).days + 1
    transcurridos = min(dias_periodo, max(1, (hoy - inicio).days + 1))
    tot_p = sum(f[1] for f in filas)
    tot_e = sum(f[2] for f in filas)
    tot_n = sum(f[3] for f in filas)
    tot_t = tot_p + tot_e + tot_n
    prom_dia = tot_p / transcurridos
    prom_sem = prom_dia * 7
    presup_sem = limite_gb / (dias_periodo / 7)
    pico = max(filas, key=lambda f: f[1])
    cerrado = hoy > fin
    prev = previos[0] if previos else None
    prom_prev = None
    var = None
    if prev:
        dias_prev = (prev[1] - prev[0]).days + 1
        prom_prev = prev[2] / dias_prev
        var = prom_dia / prom_prev - 1 if prom_prev else None

    wb = xlsxwriter.Workbook(destino, {"in_memory": True,
                                       "default_format_properties": {"font_name": "Arial", "font_size": 10}})
    wb.set_properties({
        "title": f"Informe de consumo de internet Starlink - {sitio}",
        "subject": f"Periodo del {inicio:%d/%m/%Y} al {fin:%d/%m/%Y}",
        "author": nombre_pc,          # el creador del archivo es el nombre de la computadora que lo genera
        "company": empresa,
    })

    def F(**kw):
        return wb.add_format(kw)

    celda = F(border=1, border_color=BORDE)
    res = wb.add_worksheet("Resumen")
    dia = wb.add_worksheet("Diario")
    cmp_ = wb.add_worksheet("Comparativo")
    cai = wb.add_worksheet("Caídas") if caidas else None
    nt = wb.add_worksheet("Notas")

    # =============================================================== Diario
    dia.merge_range("A1:I1", "Consumo diario de datos (GB)", F(bold=True, font_size=14, font_color="white", bg_color=NAVY, valign="vcenter"))
    dia.set_row(0, 26)
    dia.write("A2", "Cada fila es un día del periodo de suscripción. Los datos vienen de la API de Starlink.", F(italic=True, font_size=9, font_color="#6B7280"))
    enc = F(bold=True, font_color="white", bg_color=NAVY, align="center", valign="vcenter", text_wrap=True, border=1, border_color=BORDE)
    for i, t in enumerate(["Fecha", "Día", "Prioritario (GB)", "Estándar (GB)", "No facturable (GB)", "Total (GB)",
                           "Prioritario acumulado (GB)", "% del límite acumulado", "Límite del plan (GB)"]):
        dia.write(3, i, t, enc)
    dia.set_row(3, 32)
    acum = 0.0
    for k, (d, p, e, nf) in enumerate(filas):
        r = R0 + k
        z = {"bg_color": CLARO} if k % 2 else {}
        base = dict(border=1, border_color=BORDE, **z)
        acum += p
        dia.write_datetime(r - 1, 0, datetime(d.year, d.month, d.day), F(num_format=FECHA, align="left", **base))
        dia.write_formula(r - 1, 1, f'=CHOOSE(WEEKDAY(A{r},2),"Lunes","Martes","Miércoles","Jueves","Viernes","Sábado","Domingo")',
                          F(align="left", **base), DIAS_ES[d.weekday()])
        for col, v in ((2, p), (3, e), (4, nf)):
            dia.write_number(r - 1, col, v, F(num_format=NUM, align="right", **base))
        dia.write_formula(r - 1, 5, f"=C{r}+D{r}+E{r}", F(num_format=NUM, align="right", **base), p + e + nf)
        dia.write_formula(r - 1, 6, f"=SUM($C${R0}:C{r})", F(num_format=NUM, align="right", **base), acum)
        dia.write_formula(r - 1, 7, f"=IF(I{r}>0,G{r}/I{r},0)", F(num_format=PCT, align="right", **base), acum / limite_gb if limite_gb else 0)
        dia.write_formula(r - 1, 8, "=Resumen!$C$11", F(num_format=NUM, align="right", **base), limite_gb)
    tot = dict(bold=True, bg_color="#E5E7EB", border=1, border_color=BORDE)
    dia.write(RT - 1, 0, "Total del periodo", F(align="left", **tot))
    dia.write(RT - 1, 1, "", F(**tot))
    for col, letra, v in ((2, "C", tot_p), (3, "D", tot_e), (4, "E", tot_n), (5, "F", tot_t)):
        dia.write_formula(RT - 1, col, f"=SUM({letra}{R0}:{letra}{R1})", F(num_format=NUM, align="right", **tot), v)
    for col in (6, 7, 8):
        dia.write(RT - 1, col, "", F(**tot))
    dia.conditional_format(f"A{R0}:F{R1}", {"type": "formula", "criteria": f"=$C{R0}=MAX($C${R0}:$C${R1})",
                                           "format": wb.add_format({"bg_color": AMBAR, "bold": True})})
    dia.write(RT + 1, 0, "El día de mayor consumo prioritario se resalta en amarillo.", F(italic=True, font_size=9, font_color="#6B7280"))
    for col, w in zip("ABCDEFGHI", (13, 12, 16, 15, 18, 13, 22, 20, 18)):
        dia.set_column(f"{col}:{col}", w)
    dia.freeze_panes(4, 0)
    dia.autofilter(f"A4:I{R1}")
    dia.set_landscape(); dia.fit_to_pages(1, 0); dia.set_paper(1)

    # =============================================================== Comparativo
    cmp_.merge_range("A1:J1", "Comparativo contra periodos anteriores (28 a 28)", F(bold=True, font_size=14, font_color="white", bg_color=NAVY, valign="vcenter"))
    cmp_.set_row(0, 26)
    cmp_.write("A2", "El periodo actual se calcula con la hoja Diario. Los anteriores salen del historial guardado en el portal.", F(italic=True, font_size=9, font_color="#6B7280"))
    for i, t in enumerate(["Periodo", "Inicio", "Fin", "Días", "Prioritario (GB)", "Estándar (GB)", "No facturable (GB)",
                           "Total (GB)", "Promedio diario prioritario (GB)", "Variación del promedio diario contra el periodo anterior"]):
        cmp_.write(3, i, t, enc)
    cmp_.set_row(3, 56)
    filas_cmp = [("Actual (cerrado)" if cerrado else "Actual (en curso)", inicio, fin, transcurridos, tot_p, tot_e, tot_n, True)]
    for k, p in enumerate(previos):
        filas_cmp.append(("Anterior" if k == 0 else "Hace 2 periodos", p[0], p[1], (p[1] - p[0]).days + 1, p[2], p[3], p[4], False))
    proms = [f[4] / f[3] for f in filas_cmp]
    for k, (et, i0, i1, dd, p, e, nf, actual) in enumerate(filas_cmp):
        r = 5 + k
        z = {"bg_color": "#DBEAFE"} if actual else {}
        b = dict(border=1, border_color=BORDE, **z)
        cmp_.write(r - 1, 0, et, F(align="left", **b))
        if actual:
            cmp_.write_formula(r - 1, 1, "=Resumen!C7", F(num_format=FECHA, align="right", **b), serial(i0))
            cmp_.write_formula(r - 1, 2, "=Resumen!C8", F(num_format=FECHA, align="right", **b), serial(i1))
            cmp_.write_formula(r - 1, 3, "=Resumen!C10", F(num_format="0", align="right", **b), dd)
            cmp_.write_formula(r - 1, 4, f"=Diario!C{RT}", F(num_format=NUM, align="right", **b), p)
            cmp_.write_formula(r - 1, 5, f"=Diario!D{RT}", F(num_format=NUM, align="right", **b), e)
            cmp_.write_formula(r - 1, 6, f"=Diario!E{RT}", F(num_format=NUM, align="right", **b), nf)
        else:
            cmp_.write_datetime(r - 1, 1, datetime(i0.year, i0.month, i0.day), F(num_format=FECHA, align="right", **b))
            cmp_.write_datetime(r - 1, 2, datetime(i1.year, i1.month, i1.day), F(num_format=FECHA, align="right", **b))
            cmp_.write_formula(r - 1, 3, f"=C{r}-B{r}+1", F(num_format="0", align="right", **b), dd)
            cmp_.write_number(r - 1, 4, p, F(num_format=NUM, align="right", **b))
            cmp_.write_number(r - 1, 5, e, F(num_format=NUM, align="right", **b))
            cmp_.write_number(r - 1, 6, nf, F(num_format=NUM, align="right", **b))
        cmp_.write_formula(r - 1, 7, f"=E{r}+F{r}+G{r}", F(num_format=NUM, align="right", **b), p + e + nf)
        cmp_.write_formula(r - 1, 8, f"=E{r}/D{r}", F(num_format=NUM, align="right", **b), proms[k])
        if k + 1 < len(filas_cmp):
            v = proms[k] / proms[k + 1] - 1 if proms[k + 1] else 0
            cmp_.write_formula(r - 1, 9, f"=IF(I{r + 1}>0,I{r}/I{r + 1}-1,0)", F(num_format="+0.0%;-0.0%;0.0%", align="right", **b), v)
        else:
            cmp_.write(r - 1, 9, "Sin periodo previo", F(align="right", **b))
    cmp_.write(4 + len(filas_cmp) + 1, 0, "La variación compara promedios diarios para que un periodo en curso se pueda comparar con uno completo.", F(italic=True, font_size=9, font_color="#6B7280"))
    for col, w in zip("ABCDEFGHIJ", (18, 13, 13, 8, 17, 15, 18, 13, 22, 30)):
        cmp_.set_column(f"{col}:{col}", w)
    cmp_.set_landscape(); cmp_.fit_to_pages(1, 0); cmp_.set_paper(1)

    # =============================================================== Caídas
    cai_res = None
    if cai:
        ev = sorted(caidas["eventos"], key=lambda e: e["inicio"])
        rs = caidas["resumen"]
        E0 = 13
        E1 = max(E0, E0 + len(ev) - 1)
        TIPOS = {"perdida": "Pérdida de conexión", "sin_senal": "Antena sin señal", "mixto": "Mixto"}
        cai.merge_range("A1:F1", "Caídas del servicio", F(bold=True, font_size=14, font_color="white", bg_color=NAVY, valign="vcenter"))
        cai.set_row(0, 26)
        cai.merge_range("A2:F2", "Se infieren de la telemetría de la antena. Una caída dura 2 minutos o más seguidos.",
                        F(italic=True, font_size=9, font_color="#6B7280"))
        cai.write("A3", "Resumen del periodo", F(bold=True, font_size=12, font_color=NAVY))
        lab = F(bold=True, bg_color=CLARO, border=1, border_color=BORDE)
        vv = lambda nf=None, azul=False: F(border=1, border_color=BORDE, align="right", font_color="#0000FF" if azul else "#000000", **({"num_format": nf} if nf else {}))
        for r, t in ((4, "Caídas registradas"), (5, "Tiempo total sin servicio (min)"), (6, "Caída más larga (min)"),
                     (7, "Minutos monitoreados"), (8, "Disponibilidad"), (9, "Minutos del periodo hasta hoy"), (10, "Cobertura del monitoreo")):
            cai.write(f"A{r}", t, lab)
        total_min = sum(e["minutos"] for e in ev)
        disp = (1 - total_min / rs["monitoreados_min"]) if rs["monitoreados_min"] else 0
        cob = min(1, rs["monitoreados_min"] / rs["periodo_min"]) if rs["periodo_min"] else 0
        cai.write_formula("B4", f"=COUNT(A{E0}:A{E1})", vv("0"), len(ev))
        cai.write_formula("B5", f"=SUM(D{E0}:D{E1})", vv("#,##0"), total_min)
        cai.write_formula("B6", f"=MAX(D{E0}:D{E1})", vv("#,##0"), max((e["minutos"] for e in ev), default=0))
        cai.write_number("B7", rs["monitoreados_min"], vv("#,##0", True))
        cai.write_formula("B8", "=IF(B7>0,1-B5/B7,0)", vv("0.00%"), disp)
        cai.write_number("B9", rs["periodo_min"], vv("#,##0", True))
        cai.write_formula("B10", "=IF(B9>0,MIN(1,B7/B9),0)", vv(PCT), cob)
        cai.write_comment("B7", "Minutos en los que el portal estaba encendido y recibió datos de la antena.", {"author": nombre_pc})
        cai.write_comment("B10", "Si es menor a 100% hubo ratos en que el portal estuvo apagado: esos minutos no se pueden medir.", {"author": nombre_pc})
        for i, t in enumerate(["N.º", "Inicio", "Fin", "Duración (min)", "Duración (h:mm)", "Tipo"]):
            cai.write(11, i, t, enc)
        cai.set_row(11, 22)
        if ev:
            for k, e in enumerate(ev):
                r = E0 + k
                z = {"bg_color": CLARO} if k % 2 else {}
                b = dict(border=1, border_color=BORDE, **z)
                cai.write_number(r - 1, 0, k + 1, F(num_format="0", align="center", **b))
                cai.write_datetime(r - 1, 1, e["inicio"], F(num_format="dd/mm/yyyy hh:mm", align="right", **b))
                cai.write_datetime(r - 1, 2, e["fin"], F(num_format="dd/mm/yyyy hh:mm", align="right", **b))
                cai.write_formula(r - 1, 3, f"=ROUND((C{r}-B{r})*1440,0)", F(num_format="#,##0", align="right", **b), e["minutos"])
                cai.write_formula(r - 1, 4, f"=D{r}/1440", F(num_format="[h]:mm", align="right", **b), e["minutos"] / 1440)
                cai.write(r - 1, 5, TIPOS.get(e["tipo"], e["tipo"]) + (" (sigue en curso)" if e.get("en_curso") else ""), F(align="left", **b))
        else:
            cai.merge_range(f"A{E0}:F{E0}", "Sin caídas registradas en el periodo.", F(italic=True, align="center", border=1, border_color=BORDE))
        for col, w in zip("ABCDEF", (34, 20, 20, 15, 16, 34)):
            cai.set_column(f"{col}:{col}", w)
        cai.freeze_panes(12, 0)
        cai.set_landscape(); cai.fit_to_pages(1, 0); cai.set_paper(1)
        cai_res = (len(ev), total_min, disp)

    # =============================================================== Resumen
    res.hide_gridlines(2)
    res.set_column("A:A", 2)
    for col, w in zip("BCDEFGHIJKLMN", (32, 20, 3, 14, 14, 14, 14, 14, 14, 14, 14, 3, 8)):
        res.set_column(f"{col}:{col}", w)
    res.merge_range("B1:L1", "INFORME DE CONSUMO DE INTERNET STARLINK", F(bold=True, font_size=20, font_color="white", bg_color=NAVY, valign="vcenter", indent=1))
    res.set_row(0, 40)
    res.merge_range("B2:L2", f"Sucursal {sitio}  ·  {empresa}  ·  Periodo de suscripción del 28 al 28",
                    F(font_size=11, font_color="white", bg_color=NAVY2, valign="vcenter", indent=1))
    res.set_row(1, 22)
    res.write("B5", "Datos del informe", F(bold=True, font_size=12, font_color=NAVY))
    etq = F(bold=True, bg_color=CLARO, border=1, border_color=BORDE, valign="vcenter")

    def val(nf=None, azul=False, **kw):
        return F(border=1, border_color=BORDE, align="right", valign="vcenter", font_color="#0000FF" if azul else "#000000",
                 **({"num_format": nf} if nf else {}), **kw)

    for r in range(6, 14):
        res.set_row(r - 1, 28)
    for r, t in ((6, "Sitio"), (7, "Fecha de inicio"), (8, "Fecha de fin"), (9, "Días del periodo"), (10, "Días transcurridos"),
                 (11, "Límite prioritario del plan (GB)"), (12, "Informe generado el"), (13, "Estado del periodo")):
        res.write(f"B{r}", t, etq)
    res.write("C6", sitio, val(azul=True))
    res.write_datetime("C7", datetime(inicio.year, inicio.month, inicio.day), val(FECHA, True))
    res.write_datetime("C8", datetime(fin.year, fin.month, fin.day), val(FECHA, True))
    res.write_formula("C9", "=C8-C7+1", val("0"), dias_periodo)
    res.write_formula("C10", "=MIN(C9,MAX(1,C12-C7+1))", val("0"), transcurridos)
    res.write_number("C11", limite_gb, val("#,##0", True))
    res.write_datetime("C12", datetime(hoy.year, hoy.month, hoy.day), val(FECHA, True))
    res.write_formula("C13", '=IF(C12>C8,"Cerrado","En curso")', val(), "Cerrado" if cerrado else "En curso")
    res.write_comment("C11", "Plan de datos prioritarios. Se configura con LIMITE_GB en configuracion.txt.", {"author": nombre_pc})
    res.write("B15", "Azul = dato de entrada. Negro = se calcula solo.", F(italic=True, font_size=8, font_color="#6B7280"))

    res.write("E5", "Resultados del periodo", F(bold=True, font_size=12, font_color=NAVY))
    lado = dict(bg_color=CLARO, left=1, right=1, border_color=BORDE, align="center", valign="vcenter", text_wrap=True)

    def tarjeta(col, r, titulo, formula, valor_cache, nf, nota, nota_cache=None):
        c2 = chr(ord(col) + 1)
        res.merge_range(f"{col}{r}:{c2}{r}", titulo, F(font_size=9, bold=True, font_color="#6B7280", top=1, **lado))
        fv = F(font_size=16, bold=True, font_color=NAVY, num_format=nf, **lado)
        res.merge_range(f"{col}{r + 1}:{c2}{r + 1}", "", fv)
        if formula is None:
            res.write(f"{col}{r + 1}", valor_cache, fv)
        else:
            res.write_formula(f"{col}{r + 1}", formula, fv, valor_cache)
        fn = F(font_size=8, font_color="#6B7280", bottom=1, **lado)
        res.merge_range(f"{col}{r + 2}:{c2}{r + 2}", "", fn)
        if nota.startswith("="):
            res.write_formula(f"{col}{r + 2}", nota, fn, nota_cache)
        else:
            res.write(f"{col}{r + 2}", nota, fn)

    gb = NUM + '" GB"'
    ult = RT - 1
    tarjeta("E", 6, "Consumo prioritario", f"=Diario!C{RT}", tot_p, gb, '="Del límite de "&C11&" GB"', f"Del límite de {limite_gb:g} GB")
    tarjeta("G", 6, "Datos estándar", f"=Diario!D{RT}", tot_e, gb, "Prioridad baja")
    tarjeta("I", 6, "Promedio diario", f"=Diario!C{RT}/C10", prom_dia, gb, "Prioritario por día")
    tarjeta("K", 6, "Día de mayor consumo", f"=INDEX(Diario!A{R0}:A{R1},MATCH(MAX(Diario!C{R0}:C{R1}),Diario!C{R0}:C{R1},0))",
            serial(pico[0]), FECHA, f'=ROUND(MAX(Diario!C{R0}:C{R1}),1)&" GB prioritarios"', f"{round(pico[1], 1):g} GB prioritarios")
    tarjeta("E", 10, "Porcentaje del límite", "=E7/C11", tot_p / limite_gb, PCT, "Prioritario / límite")
    tarjeta("G", 10, "No facturable", f"=Diario!E{RT}", tot_n, gb, "No cuenta para el plan")
    tarjeta("I", 10, "Consumo promedio semanal", "=I7*7", prom_sem, gb, '="Presupuesto semanal: "&ROUND(C11/(C9/7),1)&" GB"',
            f"Presupuesto semanal: {round(presup_sem, 1):g} GB")
    if var is not None:
        tarjeta("K", 10, "Contra periodo anterior", "=Comparativo!J5", var, "+0.0%;-0.0%;0.0%",
                '="Prom. diario anterior: "&ROUND(Comparativo!I6,1)&" GB"', f"Prom. diario anterior: {round(prom_prev, 1):g} GB")
    else:
        tarjeta("K", 10, "Contra periodo anterior", None, "Sin periodo previo", "@", "No hay un periodo guardado para comparar")

    res.write("B17", "Lectura rápida", F(bold=True, font_size=12, font_color=NAVY))
    ancho = F(valign="vcenter", text_wrap=True)
    pct_lim = tot_p / limite_gb
    pct_sem = prom_sem / presup_sem
    lineas = [
        ('="• Se consumieron "&ROUND(E7,1)&" GB de datos prioritarios, "&ROUND(E11*100,1)&"% del límite de "&C11&" GB."',
         f"• Se consumieron {round(tot_p, 1):g} GB de datos prioritarios, {round(pct_lim * 100, 1):g}% del límite de {limite_gb:g} GB."),
        (f'="• El promedio fue de "&ROUND(I7,1)&" GB por día. El mayor consumo en un solo día fue de "&ROUND(MAX(Diario!C{R0}:C{R1}),1)&" GB."',
         f"• El promedio fue de {round(prom_dia, 1):g} GB por día. El mayor consumo en un solo día fue de {round(pico[1], 1):g} GB."),
        ('="• El promedio semanal fue de "&ROUND(I11,1)&" GB frente a un presupuesto semanal de "&ROUND(C11/(C9/7),1)&" GB ("&ROUND(I11/(C11/(C9/7))*100,0)&"%)."',
         f"• El promedio semanal fue de {round(prom_sem, 1):g} GB frente a un presupuesto semanal de {round(presup_sem, 1):g} GB ({round(pct_sem * 100):g}%)."),
    ]
    if var is not None:
        lineas.append(('=IF(K11>=0,"• El promedio diario subió ","• El promedio diario bajó ")&ROUND(ABS(K11)*100,1)&"% frente al periodo anterior."',
                       ("• El promedio diario subió " if var >= 0 else "• El promedio diario bajó ") + f"{round(abs(var) * 100, 1):g}% frente al periodo anterior."))
    else:
        lineas.append((None, "• No hay un periodo anterior guardado para comparar."))
    if cai_res:
        lineas.append(('="• Caídas: "&\'Caídas\'!B4&" ("&\'Caídas\'!B5&" min sin servicio). Disponibilidad medida: "&ROUND(\'Caídas\'!B8*100,2)&"%."',
                       f"• Caídas: {cai_res[0]} ({cai_res[1]} min sin servicio). Disponibilidad medida: {round(cai_res[2] * 100, 2):g}%."))
    if not cerrado:
        proy = prom_dia * dias_periodo
        lineas.append(('="• Proyección a fin del periodo: "&ROUND(I7*C9,1)&" GB ("&ROUND(I7*C9/C11*100,1)&"% del límite)."',
                       f"• Proyección a fin del periodo: {round(proy, 1):g} GB ({round(proy / limite_gb * 100, 1):g}% del límite)."))
    for k, (fo, cache) in enumerate(lineas):
        r = 18 + k
        res.merge_range(f"B{r}:L{r}", "", ancho)
        if fo:
            res.write_formula(f"B{r}", fo, ancho, cache)
        else:
            res.write(f"B{r}", cache, ancho)
    fila_graf = 18 + len(lineas) + 1

    cats = ["Diario", R0 - 1, 0, R1 - 1, 0]
    barras = wb.add_chart({"type": "column", "subtype": "stacked"})
    for col, color in ((2, AZUL), (3, VERDE_AZUL), (4, GRIS)):
        barras.add_series({"name": ["Diario", 3, col], "categories": cats, "values": ["Diario", R0 - 1, col, R1 - 1, col],
                           "fill": {"color": color}, "border": {"color": color}, "gap": 60})
    barras.set_title({"name": "Consumo diario (GB)", "name_font": {"size": 12}})
    barras.set_x_axis({"name": "Fecha", "num_format": "dd/mm", "interval_unit": 3, "num_font": {"rotation": -45, "size": 8}})
    barras.set_y_axis({"name": "GB", "num_format": "#,##0", "major_gridlines": {"visible": True, "line": {"color": "#E5E7EB"}}})
    barras.set_legend({"position": "bottom"})
    barras.set_chartarea({"border": {"color": BORDE}})
    barras.set_size({"width": 660, "height": 320})
    res.insert_chart(f"B{fila_graf}", barras)

    lin = wb.add_chart({"type": "line"})
    lin.add_series({"name": ["Diario", 3, 6], "categories": cats, "values": ["Diario", R0 - 1, 6, R1 - 1, 6],
                    "line": {"color": AZUL, "width": 2.25}})
    lin.add_series({"name": ["Diario", 3, 8], "categories": cats, "values": ["Diario", R0 - 1, 8, R1 - 1, 8],
                    "line": {"color": "#B91C1C", "width": 1.5, "dash_type": "dash"}})
    lin.set_title({"name": "Prioritario acumulado contra el límite (GB)", "name_font": {"size": 12}})
    lin.set_x_axis({"name": "Fecha", "num_format": "dd/mm", "interval_unit": 3, "num_font": {"rotation": -45, "size": 8}})
    lin.set_y_axis({"name": "GB", "num_format": "#,##0", "min": 0, "major_gridlines": {"visible": True, "line": {"color": "#E5E7EB"}}})
    lin.set_legend({"position": "bottom"})
    lin.set_chartarea({"border": {"color": BORDE}})
    lin.set_size({"width": 590, "height": 320})
    res.insert_chart(f"H{fila_graf}", lin)

    res.print_area(f"A1:N{fila_graf + 17}")
    res.set_landscape(); res.set_paper(1); res.fit_to_pages(1, 1)
    res.set_footer("&LSucursal " + sitio.replace("&", "&&") + "&CPágina &P de &N&RGenerado &D")
    res.activate()

    # =============================================================== Notas
    nt.set_column("A:A", 30); nt.set_column("B:B", 95)
    nt.merge_range("A1:B1", "Notas y supuestos", F(bold=True, font_size=14, font_color="white", bg_color=NAVY))
    notas = [
        ("Fuente de los datos", "API de Starlink, consulta de consumo de datos por línea de servicio. El portal guarda cada día para armar el histórico."),
        ("Periodo del informe", "Va de un 28 al 27 inclusive (28 a 28), igual que la suscripción de Starlink, no de mes a mes. Las fechas salen del ciclo de facturación que informa Starlink."),
        ("Datos prioritarios", "Tráfico que cuenta contra el límite del plan. Es el dato principal del informe."),
        ("Datos estándar", "Tráfico de prioridad baja que Starlink separa del prioritario."),
        ("No facturable", "Tráfico que Starlink no cobra ni cuenta para el plan."),
        ("Total general", "Suma de prioritario, estándar y no facturable (columna Total de la hoja Diario)."),
        ("Límite del plan", f"Supuesto: {limite_gb:g} GB de datos prioritarios. Se configura con LIMITE_GB en configuracion.txt y se puede corregir en la hoja Resumen."),
        ("Promedio diario", "Datos prioritarios del periodo divididos entre los días transcurridos. En un periodo cerrado son todos sus días."),
        ("Consumo promedio semanal", "Promedio diario por 7. Se compara con el presupuesto semanal, que es el límite del plan dividido entre las semanas del periodo."),
        ("Contra periodo anterior", "Variación porcentual del promedio diario prioritario frente al periodo inmediato anterior."),
        ("Caídas", "Starlink no informa caídas: se infieren de la telemetría de la antena (una muestra cada 15 s). Un minuto cuenta como caído si se perdió 90% o más de los pings, "
                   "o si la antena casi no reportó. Una caída son 2 minutos o más seguidos. Los minutos con el portal apagado no se pueden medir y bajan la cobertura. Hoja presente solo si hay datos del periodo."),
        ("Colores", "Texto azul = dato de entrada. Texto negro = fórmula. Fondo amarillo = dato destacado."),
        ("Generado por", f"Portal de consumo Starlink desde la computadora {nombre_pc}."),
    ]
    for k, (a, b) in enumerate(notas):
        nt.write(2 + k, 0, a, F(bold=True, valign="top"))
        nt.write(2 + k, 1, b, F(text_wrap=True, valign="top"))
        nt.set_row(2 + k, 30)
    wb.close()
