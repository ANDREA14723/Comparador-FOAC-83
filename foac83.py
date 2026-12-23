# -*- coding: utf-8 -*-
"""Lectura de un FO-AC-83 (Reporte de personal) y trazabilidad mes a mes."""
from __future__ import annotations

import datetime as dt
import io
import re
import unicodedata
from collections import Counter, defaultdict
from difflib import SequenceMatcher

import pandas as pd

# ---------------------------------------------------------------- utilidades


def norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or ""))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s.upper()).strip()


def solo_digitos(x) -> str:
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return re.sub(r"\D", "", str(x or ""))


def a_fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 60000:  # serial de Excel
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))).date()
    s = str(v or "").strip()
    # (?<!\d): sin esto, el texto "2026-05-01" se leía como 26/05/2001
    m = re.search(r"(?<!\d)(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{2,4})", s)
    if m:
        a = int(m.group(3))
        try:
            return dt.date(a + 2000 if a < 100 else a, int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    # falta una barra: "19/012026" o "1901/2026" (caso real de un contrato). Se interpreta y se avisa con fecha_dudosa().
    m = re.fullmatch(r"(\d{1,2})[/\-\.](\d{2})(\d{4})", s) or re.fullmatch(r"(\d{2})(\d{2})[/\-\.](\d{4})", s)
    if m:
        try:
            return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None


def fecha_dudosa(v) -> bool:
    """True si la celda trae un TEXTO que parece fecha pero está mal escrito ("14/072026", "27/074/2026")."""
    if not isinstance(v, str) or len(re.sub(r"\D", "", v)) < 5:
        return False
    bien = (re.search(r"(?<!\d)\d{1,2}[/\-\.]\d{1,2}[/\-\.](\d{4}|\d{2})(?!\d)", v)
            or re.search(r"(?<!\d)\d{4}-\d{1,2}-\d{1,2}(?!\d)", v))
    return not (bien and a_fecha(v))


def a_numero(v):
    if isinstance(v, (int, float)):
        return v
    s = str(v or "").strip()
    if re.fullmatch(r"=\s*[\d\.\s\+\-\*/\(\)]+", s):  # p. ej. "=2026-1994"
        try:
            return eval(s[1:], {"__builtins__": {}})
        except Exception:
            return None
    try:
        return float(s.replace(",", "."))
    except ValueError:
        return None


MESES = ["", "ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]


def etiqueta_periodo(desde, hasta) -> str:
    if not desde and not hasta:
        return "SIN PERIODO"
    desde, hasta = desde or hasta, hasta or desde
    if (desde.year, desde.month) == (hasta.year, hasta.month):
        return f"{MESES[desde.month]}-{desde.year}"
    return f"{MESES[desde.month]}-{MESES[hasta.month]}-{hasta.year}"


SECCIONES = {"NUEVO": "NUEVO", "INGRESO": "NUEVO", "NUEVO INGRESO": "NUEVO", "ANTIGUO": "ANTIGUO", "RETIRO": "RETIRO", "INGRESO - RETIRO": "INGRESO-RETIRO",
             "INGRESO-RETIRO": "INGRESO-RETIRO", "INGRESO RETIRO": "INGRESO-RETIRO", "INACTIVOS": "INACTIVO",
             "INACTIVO": "INACTIVO"}
ACTIVOS = ("NUEVO", "ANTIGUO")


def seccion_de(texto):
    """Sección a la que corresponde un título de la columna A, o None. Acepta plural y guion con o sin espacios:
    INGRESOS, ANTIGUOS, NUEVOS INGRESOS, INGRESOS-RETIROS... Caso real de un contrato, mayo a oct. 2026: "INGRESOS"
    no se reconocía y todo el personal nuevo quedaba SIN SECCION."""
    t = re.sub(r"\s*[-–—/]\s*", " - ", norm(texto)).strip(" :.")
    if t in SECCIONES:
        return SECCIONES[t]
    return SECCIONES.get(" ".join(re.sub(r"S$", "", w) for w in t.split()))


CODIGO = {"NUEVO": "N", "ANTIGUO": "A", "RETIRO": "R", "INGRESO-RETIRO": "IR", "INACTIVO": "I"}

COLUMNAS = {  # texto del encabezado -> campo
    "EMPRESA": "empresa", "TIPO DE CONTRATO": "tipo", "NOMBRE DEL TRABAJADOR": "nombre", "CEDULA": "cedula",
    "NACIONALIDAD": "nacionalidad", "EDAD": "edad", "LOCALIDAD": "localidad", "CARGO": "cargo",
    "FECHA INGRESO": "fecha_ingreso", "FECHA RETIRO": "fecha_retiro",
}


def mismo_cargo(a, b) -> bool:
    """True si es el MISMO cargo aunque esté escrito distinto: sin espacio, guion por barra o un error de digitación.
    Caso real de un contrato, PERSONA F: "RESIDENTEINTERVENTORIA TURNO DIURNO" y "RESIDENTE INTERVENTORIA TURNO DIURNO".
    Si cambia el turno (diurno / nocturno) o el número (tipo 1 / tipo 2) NO es el mismo cargo."""
    la, lb = str(a or "").split(" | "), str(b or "").split(" | ")
    if len(la) != len(lb):
        return False
    if len(la) > 1:
        return all(any(mismo_cargo(x, y) for y in lb) for x in la) and all(any(mismo_cargo(x, y) for x in la) for y in lb)
    ca, cb = (re.sub(r"[^A-Z0-9]", "", norm(x)) for x in (a, b))
    if ca == cb:
        return True
    marca = lambda c: ("DIURN" in c, "NOCTURN" in c, re.findall(r"\d+", c))
    return marca(ca) == marca(cb) and SequenceMatcher(None, ca, cb).ratio() >= 0.93


def varia(valores, campo="") -> bool:
    """True si un dato cambia de verdad entre informes (en el cargo no cuentan los errores de escritura)."""
    vals = [v for v in valores if v not in ("", None)]
    if campo == "Cargo":
        return any(not mismo_cargo(vals[0], v) for v in vals[1:])
    return len({norm(v) for v in vals}) > 1


# ---------------------------------------------------------------- lectura


def _hoja_formato(wb):
    candidatas = []
    for ws in wb.worksheets:
        if "INSTRUC" in norm(ws.title):
            continue
        for r in range(20, min(ws.max_row, 80) + 1):
            for c in range(1, 20):
                if "NOMBRE DEL TRABAJADOR" in norm(ws.cell(r, c).value):
                    candidatas.append((ws, r))
                    break
            else:
                continue
            break
    if not candidatas:
        return None, None
    # preferir la hoja llamada Formato / FOAC83
    candidatas.sort(key=lambda x: 0 if re.search(r"FORMATO|FOAC|FO-AC", norm(x[0].title)) else 1)
    return candidatas[0]


def _valor_derecha(ws, r, c, max_c=80):
    for cc in range(c + 1, max_c):
        v = ws.cell(r, cc).value
        if v not in (None, ""):
            return v
    return None


def leer_foac83(data: bytes, nombre_archivo: str) -> dict:
    import openpyxl
    import warnings

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=False)
        try:
            wb_val = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        except Exception:
            wb_val = None
    ws, fila_enc = _hoja_formato(wb)
    rep = {"archivo": nombre_archivo, "errores": [], "personas": [], "resumen": {}}
    if ws is None:
        rep["errores"].append("No se encontró la hoja del FO-AC-83 (encabezado 'NOMBRE DEL TRABAJADOR').")
        return rep
    wsv = wb_val[ws.title] if wb_val else ws
    rep["hoja"] = ws.title

    # ---- encabezado: periodo y contrato
    desde = hasta = contrato = contratista = interventor = None
    for r in range(1, fila_enc):
        for c in range(1, 80):
            t = norm(ws.cell(r, c).value)
            if t in ("DESDE", "HASTA"):
                v = _valor_derecha(ws, r, c)
                if t == "DESDE" and not desde:
                    desde = a_fecha(v)
                elif t == "HASTA" and not hasta:
                    hasta = a_fecha(v)
                else:
                    continue
                if fecha_dudosa(v) or not a_fecha(v):
                    rep.setdefault("periodo_mal", []).append((t, str(v if v is not None else ""), a_fecha(v)))
            elif t.startswith("CONTRATO NO") and not contrato:
                contrato = str(_valor_derecha(ws, r, c, c + 20) or "").strip()
            elif t.startswith("CONTRATISTA / CONSULTOR") and not contratista:
                contratista = str(_valor_derecha(ws, r, c, c + 20) or "").strip()
            elif t == "INTERVENTOR" and not interventor:
                interventor = str(_valor_derecha(ws, r, c, c + 20) or "").strip()
    rep.update(desde=desde, hasta=hasta, contrato=contrato, contratista=contratista, interventor=interventor,
               periodo=etiqueta_periodo(desde, hasta))
    num = re.search(r"(\d{3,5})\D+(\d{4})", contrato or "")
    rep["contrato_clave"] = f"IDU-{int(num.group(1))}-{num.group(2)}" if num else (contrato or "")

    # ---- columnas
    cols = {}
    for fila in (fila_enc - 1, fila_enc):
        for c in range(1, 60):
            t = norm(ws.cell(fila, c).value)
            for k, campo in COLUMNAS.items():
                if k in t and campo not in cols:
                    cols[campo] = c
            if t.startswith("SEXO"):
                cols["sexo_f"], cols["sexo_m"] = c, c + 1
    if "nombre" not in cols or "cedula" not in cols:
        rep["errores"].append("No se identificaron las columnas de nombre y cédula.")
        return rep
    cols_extra = _columnas_extra(ws, fila_enc)
    rep["columnas_extra"] = sorted(cols_extra)

    # ---- celdas combinadas hacia abajo: una persona con dos cargos ocupa dos filas y el nombre, la cédula, etc. solo
    # están en la primera. Caso real de un contrato, PERSONA L, ago. a nov. 2026: se perdía su segundo cargo.
    arriba = {}
    for rng in ws.merged_cells.ranges:
        if rng.max_row > rng.min_row > fila_enc:
            for rr in range(rng.min_row + 1, rng.max_row + 1):
                for cc in range(rng.min_col, rng.max_col + 1):
                    arriba[rr, cc] = (rng.min_row, rng.min_col)

    def celda(r, c, hoja=None):
        return (hoja or ws).cell(*arriba.get((r, c), (r, c))).value

    # ---- personal
    grupo, seccion = "PRINCIPAL", None
    for r in range(fila_enc + 1, ws.max_row + 1):
        a = norm(ws.cell(r, 1).value)
        b = norm(ws.cell(r, 2).value)
        # Encabezado de sección. Acepta plural ("ANTIGUOS", "RETIROS"): caso real de un contrato, mayo a sept. 2026,
        # donde "ANTIGUOS" no se reconocía y todo el personal antiguo quedaba como NUEVO.
        if seccion_de(a):
            seccion = seccion_de(a)
            continue
        crudo = str(ws.cell(r, 1).value or "").strip()
        if (a and re.search(r"[A-Z]", a) and not crudo.startswith("=") and "ROTATIVO" not in a
                and not a.startswith("TOTAL") and not b.startswith("TOTAL") and not ws.cell(r, cols["nombre"]).value and not solo_digitos(ws.cell(r, cols["cedula"]).value)):
            # rótulo que no es una sección conocida (ej. "VAT" donde debía decir INGRESO - RETIRO)
            rep.setdefault("rotulos_raros", []).append((r, str(ws.cell(r, 1).value).strip()))
            continue
        if "PERSONAL ROTATIVO" in a:
            grupo = "ROTATIVO"
            continue
        if b.startswith("TOTAL") or a.startswith("TOTAL") or norm(ws.cell(r, 4).value).startswith("FIRMA"):
            rep["fila_total"] = r
            break
        # fila que continúa a la persona de arriba: solo cuenta si trae su propio cargo
        combinada = (r, cols["nombre"]) in arriba
        if combinada and not ("cargo" in cols and ws.cell(r, cols["cargo"]).value):
            continue
        nombre = str(celda(r, cols["nombre"]) or "").strip()
        ced = solo_digitos(celda(r, cols["cedula"]))
        if not nombre and not ced:
            continue
        f = str(celda(r, cols["sexo_f"]) or "").strip() if "sexo_f" in cols else ""
        m = str(celda(r, cols["sexo_m"]) or "").strip() if "sexo_m" in cols else ""
        g = lambda k: celda(r, cols[k]) if k in cols else None
        rep["personas"].append({
            "fila": r, "combinada": combinada, "grupo": grupo, "seccion": seccion or "SIN SECCION",
            "cedula": ced, "nombre": re.sub(r"\s+", " ", nombre).upper(),
            "empresa": re.sub(r"\s+", " ", str(g("empresa") or "")).strip().upper(),
            "tipo": str(g("tipo") or "").strip().upper(), "cargo": re.sub(r"\s+", " ", str(g("cargo") or "")).strip(),
            "sexo": "F" if f else ("M" if m else ""), "edad": a_numero(g("edad")),
            "localidad": g("localidad"),
            "fecha_ingreso": a_fecha(g("fecha_ingreso")), "fecha_ingreso_txt": g("fecha_ingreso"),
            "fecha_retiro": a_fecha(g("fecha_retiro")), "fecha_retiro_txt": g("fecha_retiro"),
            **_datos_extra(wsv, r, cols_extra, celda),
        })

    # ---- cuadro resumen: un bloque MUJERES / HOMBRES por mes. Si el informe cubre varios meses (ENERO y FEBRERO) se
    # suman. No se toman los bloques de CONDICIÓN DISCAPACIDAD, que repiten personas ya contadas.
    def n(c, rr):
        v = wsv.cell(rr, c).value
        return v if isinstance(v, (int, float)) else (a_numero(ws.cell(rr, c).value) or 0)
    bloques = []
    for r in range(2, fila_enc):
        if (norm(ws.cell(r, 2).value) == "MUJERES" and norm(ws.cell(r + 1, 2).value) == "HOMBRES"
                and "DISCAPACIDAD" not in norm(ws.cell(r - 1, 2).value)):
            b = {"F_18_28": n(4, r), "F_29": n(5, r), "M_18_28": n(4, r + 1), "M_29": n(5, r + 1)}
            if not bloques or sum(b.values()):
                bloques.append(b)
    if bloques:
        rep["resumen"] = {k: sum(b[k] for b in bloques) for k in bloques[0]}
        rep["resumen"]["total"] = sum(rep["resumen"].values())
    if rep.get("fila_total"):
        rep["total_formato"] = a_numero(wsv.cell(rep["fila_total"], 1).value) or a_numero(ws.cell(rep["fila_total"], 1).value)
    return rep


# ---------------------------------------------------------------- trazabilidad

def _sev(s):
    return {"ALTA": 0, "MEDIA": 1, "BAJA": 2, "INFO": 3}[s]


def _asignar_pid(personas):
    """Identificador de PERSONA dentro de un reporte: la cédula, salvo que la misma cédula aparezca con un
    nombre distinto en el mismo reporte (caso real de un contrato, mar-abr 2026: CEDULA_1 registrada para
    PERSONA A y PERSONA B). Antes se tomaba solo la primera fila de cada
    cédula y la otra persona "desaparecía" del reporte."""
    grupos = defaultdict(list)  # cedula -> [nombre del grupo]
    for p in personas:
        ced = p["cedula"]
        if not ced:
            p["_pid"] = f"_fila{p['fila']}"
            continue
        for k, nom in enumerate(grupos[ced]):
            if _parecido_nombre(nom, p["nombre"]) >= 0.5:
                p["_pid"] = ced if k == 0 else f"{ced}~{k + 1}"
                break
        else:
            grupos[ced].append(p["nombre"])
            k = len(grupos[ced]) - 1
            p["_pid"] = ced if k == 0 else f"{ced}~{k + 1}"


SALIDAS = ("RETIRO", "INGRESO-RETIRO")


def _cambio_contrato(filas):
    """(retiro, ingreso) si la persona se retiró y volvió a entrar en el MISMO reporte (cambio de cargo, contrato o
    empleador): casos reales de un contrato, PERSONA I y PERSONA J en mayo, PERSONA K en agosto de 2026."""
    for a in filas:
        for b in filas:
            if (a is not b and a["seccion"] in SALIDAS and b["seccion"] in ("NUEVO", "INGRESO-RETIRO")
                    and a["fecha_retiro"] and b["fecha_ingreso"] and b["fecha_ingreso"] >= a["fecha_retiro"]):
                return a, b
    return None


def _vigentes(rep) -> dict:
    """Una fila por PERSONA: pid -> su situación al cierre. Si hubo retiro + ingreso en el mismo reporte queda el
    ingreso, y la fila del retiro se guarda en "retiro_mismo_mes"."""
    grupos = defaultdict(list)
    for p in rep["personas"]:
        grupos[p["_pid"]].append(p)
    out = {}
    for pid, filas in grupos.items():
        par = _cambio_contrato(filas)
        if par:
            par[1]["retiro_mismo_mes"] = par[0]
        p = out[pid] = par[1] if par else filas[0]
        p["otros"] = [x for x in filas if x is not p and not (par and x is par[0])]
    return out


def _filas(p) -> list:
    """Todas las filas de la persona en un reporte: la principal y las de sus otros cargos."""
    return [p] + p.get("otros", []) if p else []


def _hilos(hist, orden, reps):
    """Sigue cada CARGO de la persona por separado. Quien tiene dos cargos (o toma un segundo cargo y continúa en el
    primero) se compara cargo contra el mismo cargo. Caso real de un contrato, PERSONA L: sigue como ESPECIALISTA EN
    PAVIMENTOS y desde jul. 2026 también es CARGO 2; la app decía que había cambiado de cargo, de
    vinculación y de radicados. La fila principal es la del cargo más antiguo que siga activo."""
    rep_por = {r["periodo"]: r for r in reps}
    for porper in hist.values():
        ultimo = {}  # hilo -> última fila
        previos = set()
        for per in [x for x in orden if x in porper]:
            p = porper[per]
            filas, libres = _filas(p), dict(ultimo)
            pend = list(filas)
            reglas = (lambda a, b: mismo_cargo(a["cargo"], b["cargo"]) and a["fecha_ingreso"] == b["fecha_ingreso"],
                      lambda a, b: mismo_cargo(a["cargo"], b["cargo"]),
                      lambda a, b: a["fecha_ingreso"] and a["fecha_ingreso"] == b["fecha_ingreso"])
            for regla in reglas:
                for f in list(pend):
                    # si hubo retiro e ingreso en el mismo mes, lo que continúa el cargo anterior es la fila del retiro
                    h = next((h for h, u in libres.items() if regla(f.get("retiro_mismo_mes") or f, u)), None)
                    if h is not None:
                        f["_hilo"] = h
                        libres.pop(h)
                        pend.remove(f)
            for f in pend:  # cambió de cargo (continúa un hilo que quedó libre) o es un cargo adicional
                h = next((h for h in libres if h in previos or len(pend) == len(filas)), None)
                if h is not None:
                    libres.pop(h)
                f["_hilo"] = h if h is not None else len(ultimo)
                ultimo[f["_hilo"]] = f
            for f in filas:
                f["_clave"] = p["_clave"]
                ultimo[f["_hilo"]] = f
            previos = {f["_hilo"] for f in filas}
            pri = min(filas, key=lambda f: (f["seccion"] not in ACTIVOS, f["_hilo"]))
            if pri is not p:
                pri["otros"] = [f for f in filas if f is not pri]
                p["otros"] = []
                porper[per] = pri
                rep_por[per]["_vigentes"][pri["_pid"]] = pri
            activos = [f for f in _filas(pri) if f["seccion"] in ACTIVOS]
            cs = list(dict.fromkeys(f["cargo"] for f in sorted(activos, key=lambda f: f["_hilo"])))
            pri["cargos"] = " | ".join(cs) if len(cs) > 1 else pri["cargo"]


def _cedula_parecida(x, y):
    if len(x) == len(y):
        return sum(1 for i, j in zip(x, y) if i != j) <= 2
    corta, larga = sorted((x, y), key=len)  # un dígito de más o de menos
    return len(larga) - len(corta) == 1 and any(larga[:i] + larga[i + 1:] == corta for i in range(len(larga)))


def trazabilidad(reportes: list[dict]) -> dict:
    reps = sorted([r for r in reportes if r.get("personas")], key=lambda r: (r["desde"] or r["hasta"] or dt.date.min))
    alertas = []

    def alerta(sev, tipo, rep, p, detalle, cedula=None, nombre=None):
        alertas.append({"Severidad": sev, "Tipo de alerta": tipo, "Periodo": rep["periodo"] if rep else "",
                        "Cédula": cedula or (p or {}).get("cedula", ""), "Nombre": nombre or (p or {}).get("nombre", ""),
                        "Empresa": (p or {}).get("empresa", ""), "Sección": (p or {}).get("seccion", ""),
                        "Fila": (p or {}).get("fila", ""), "Archivo": rep["archivo"] if rep else "", "Detalle": detalle})

    # ---- contratos y periodos
    contratos = Counter(r["contrato_clave"] for r in reps)
    if len(contratos) > 1:
        alerta("ALTA", "Archivos de distintos contratos", None, None,
               "Se cargaron reportes de varios contratos: " + ", ".join(f"{k} ({v})" for k, v in contratos.items()))
    for a, b in zip(reps, reps[1:]):
        if a["hasta"] and b["desde"]:
            hueco = (b["desde"] - a["hasta"]).days
            if hueco > 1:
                alerta("MEDIA", "Periodo sin reporte", b, None,
                       f"No hay reporte entre {a['hasta'] + dt.timedelta(1):%d/%m/%Y} y {b['desde'] - dt.timedelta(1):%d/%m/%Y} "
                       f"({hueco - 1} días). Las personas que entraron y salieron en ese lapso no tienen trazabilidad.")
            elif hueco < 1:
                alerta("BAJA", "Periodos traslapados", b, None,
                       f"{a['periodo']} termina el {a['hasta']:%d/%m/%Y} y {b['periodo']} empieza el {b['desde']:%d/%m/%Y}.")

    # ---- validaciones dentro de cada reporte
    for rep in reps:
        _asignar_pid(rep["personas"])
        vig = _vigentes(rep)
        rep["_vigentes"] = vig
        cambian = [p for p in vig.values() if p.get("retiro_mismo_mes")]
        doble = (f" El formato suma dos veces a quien tiene retiro e ingreso en el mismo mes: "
                 f"{', '.join(p['nombre'] for p in cambian)}." if cambian else "")
        for celda, txt, leida in rep.get("periodo_mal", []):
            alerta("ALTA", "Fecha del periodo mal escrita", rep, None,
                   f"La celda {celda} dice «{txt}». " + (f"Se interpretó como {leida:%d/%m/%Y}; corregirla en el formato."
                                                         if leida else "No se pudo leer; corregirla en el formato."))
        sin_sec = [p for p in rep["personas"] if p["seccion"] == "SIN SECCION"]
        if sin_sec:
            alerta("ALTA", "Personas sin sección: no entran en la trazabilidad", rep, None,
                   f"{len(sin_sec)} persona(s) están debajo de un título que la app no reconoce (filas {sin_sec[0]['fila']} a "
                   f"{sin_sec[-1]['fila']}). No se cuentan como nuevas, antiguas ni retiradas.")
        for p in rep["personas"]:
            for k, etq in (("fecha_ingreso", "ingreso"), ("fecha_retiro", "retiro"), ("arl_fecha", "afiliación ARL"),
                           ("apto_ingreso", "examen de ingreso"), ("apto_egreso", "examen de egreso")):
                if fecha_dudosa(p.get(k + "_txt")):
                    alerta("MEDIA", "Fecha mal escrita", rep, p, f"Fecha de {etq}: «{p[k + '_txt']}». "
                           + (f"Se interpretó como {p[k]:%d/%m/%Y}." if p.get(k) else "No se pudo leer."))
        # misma cédula con nombres distintos en el mismo reporte = dos personas con la misma cédula
        por_ced = defaultdict(list)
        for p in rep["personas"]:
            if p["cedula"]:
                por_ced[p["cedula"]].append(p)
        for ced, filas in por_ced.items():
            pids = {p["_pid"] for p in filas}
            if len(pids) > 1:
                desc = "; ".join(f"fila {p['fila']}: {p['nombre']} ({p['seccion']})" for p in filas)
                alerta("ALTA", "Misma cédula para dos personas en el mismo reporte", rep, filas[0],
                       f"La cédula {ced} está registrada para personas distintas ({desc}). "
                       f"Una de las dos está mal digitada: verificar con el documento de identidad.")
        ced_count = Counter(p["_pid"] for p in rep["personas"] if p["cedula"])
        for ced, n in ced_count.items():
            if n > 1:
                filas = [p for p in rep["personas"] if p["_pid"] == ced]
                cargos = {norm(p["cargo"]) for p in filas}
                secs = {p["seccion"] for p in filas}
                desc = (f"Aparece {n} veces (filas {', '.join(str(p['fila']) for p in filas)}): "
                        + " | ".join(f"{p['seccion']} - {p['cargo']}" for p in filas) + ".")
                par = _cambio_contrato(filas)
                if par:
                    a, b = par
                    alerta("MEDIA", "Retiro e ingreso en el mismo mes (cambio de cargo o contrato)", rep, b,
                           f"Fila {a['fila']}: retiro el {a['fecha_retiro']:%d/%m/%Y} como {a['cargo']} ({a['empresa']}). "
                           f"Fila {b['fila']}: ingreso el {b['fecha_ingreso']:%d/%m/%Y} como {b['cargo']} ({b['empresa']}). "
                           f"Verificar documentos del nuevo contrato. Se cuenta como una sola persona.")
                elif len(cargos) == n and len(secs) == 1:
                    alerta("INFO", "Persona con más de un cargo", rep, filas[0],
                           desc + (" La celda del nombre está combinada." if any(p["combinada"] for p in filas) else "")
                           + " Se cuenta una sola vez en la trazabilidad; revisar que el cuadro resumen no la cuente doble.")
                elif secs == {"NUEVO", "ANTIGUO"} and not any(
                        mismo_cargo(x["cargo"], y["cargo"]) for x in filas for y in filas
                        if x["seccion"] == "NUEVO" and y["seccion"] == "ANTIGUO"):
                    sigue = [p for p in filas if p["seccion"] == "ANTIGUO"]
                    entra = [p for p in filas if p["seccion"] == "NUEVO"]
                    txt = lambda p: (f"{p['cargo']} (fila {p['fila']}, {p['tipo']}"
                                     + (f", ingreso {p['fecha_ingreso']:%d/%m/%Y}" if p["fecha_ingreso"] else "") + ")")
                    alerta("INFO", "Persona activa que toma un segundo cargo", rep, entra[0],
                           f"Continúa como {'; '.join(map(txt, sigue))} y además ingresa como {'; '.join(map(txt, entra))}. "
                           f"No es un cambio de cargo. Se cuenta como una sola persona.")
                elif secs == {"ANTIGUO", "RETIRO"} and not any(
                        mismo_cargo(x["cargo"], y["cargo"]) for x in filas for y in filas
                        if x["seccion"] == "ANTIGUO" and y["seccion"] == "RETIRO"):
                    sale = [p for p in filas if p["seccion"] == "RETIRO"]
                    alerta("INFO", "Se retira de un cargo y continúa en otro", rep, sale[0],
                           "Se retira como " + "; ".join(p["cargo"] + (f" ({p['fecha_retiro']:%d/%m/%Y})" if p["fecha_retiro"] else "")
                                                          for p in sale)
                           + " y continúa como " + "; ".join(p["cargo"] for p in filas if p["seccion"] == "ANTIGUO")
                           + ". Se cuenta como una sola persona activa.")
                elif len(secs) > 1:
                    alerta("ALTA", "Misma persona en secciones distintas del mismo reporte", rep, filas[0], desc)
                else:
                    alerta("ALTA", "Cédula repetida en el mismo reporte", rep, filas[0], desc)
        for p in rep["personas"]:
            if not p["cedula"]:
                alerta("MEDIA", "Sin cédula", rep, p, "La fila no tiene número de cédula.")
            if not p["sexo"]:
                alerta("BAJA", "Sin sexo", rep, p, "No tiene marcada la columna F ni M.")
            if p["edad"] is None:
                alerta("BAJA", "Edad no válida", rep, p, f"Edad: {p['fecha_ingreso_txt'] if False else ''}{p['edad']}")
            if p["seccion"] in ("RETIRO", "INGRESO-RETIRO"):
                if not p["fecha_retiro"]:
                    alerta("MEDIA", "Retiro sin fecha de retiro", rep, p,
                           f"Está en {p['seccion']} pero la fecha de retiro es '{p['fecha_retiro_txt']}'.")
                elif rep["desde"] and rep["hasta"] and not (rep["desde"] <= p["fecha_retiro"] <= rep["hasta"]):
                    alerta("MEDIA", "Fecha de retiro fuera del periodo", rep, p,
                           f"Retiro {p['fecha_retiro']:%d/%m/%Y}, periodo {rep['desde']:%d/%m/%Y} a {rep['hasta']:%d/%m/%Y}.")
            if p["seccion"] in ACTIVOS and p["fecha_retiro"]:
                alerta("MEDIA", "Activo con fecha de retiro", rep, p,
                       f"Está en {p['seccion']} pero tiene fecha de retiro {p['fecha_retiro']:%d/%m/%Y}.")
            if p["seccion"] in ("NUEVO", "INGRESO-RETIRO"):
                if not p["fecha_ingreso"]:
                    alerta("BAJA", "Nuevo sin fecha de ingreso válida", rep, p,
                           f"Fecha de ingreso: '{p['fecha_ingreso_txt']}'.")
                elif rep["desde"] and rep["hasta"] and not (rep["desde"] <= p["fecha_ingreso"] <= rep["hasta"]):
                    alerta("BAJA", "Nuevo con fecha de ingreso fuera del periodo", rep, p,
                           f"Ingreso {p['fecha_ingreso']:%d/%m/%Y}, periodo {rep['desde']:%d/%m/%Y} a {rep['hasta']:%d/%m/%Y}.")
            if p["fecha_ingreso"] and p["fecha_retiro"] and p["fecha_retiro"] < p["fecha_ingreso"]:
                alerta("MEDIA", "Retiro anterior al ingreso", rep, p,
                       f"Ingreso {p['fecha_ingreso']:%d/%m/%Y}, retiro {p['fecha_retiro']:%d/%m/%Y}.")
        # cuadro resumen vs lista (total y por sexo / edad)
        if rep["resumen"]:
            def unicos(secs):
                return [p for p in vig.values() if p["seccion"] in secs]
            act = unicos(ACTIVOS)
            todos = unicos(ACTIVOS + ("RETIRO", "INGRESO-RETIRO"))
            tot = rep["resumen"]["total"]
            if tot not in (len(act), len(todos)):
                alerta("MEDIA", "Cuadro resumen no cuadra con la lista", rep, None,
                       f"El cuadro de mujeres/hombres suma {tot:g}; la lista tiene {len(act)} activos "
                       f"(nuevos + antiguos) y {len(todos)} incluyendo retiros."
                       + (doble if tot == len(rep["personas"]) else ""))
            else:
                base = act if tot == len(act) else todos
                def grupo(p):
                    e = p["edad"] if isinstance(p["edad"], (int, float)) else 99
                    return f"{p['sexo'] or '?'}_" + ("18_28" if e <= 28 else "29")
                c = Counter(grupo(p) for p in base)
                etiquetas = {"F_18_28": "Mujeres 18-28", "F_29": "Mujeres 29+", "M_18_28": "Hombres 18-28", "M_29": "Hombres 29+"}
                dif = [f"{etq}: cuadro {rep['resumen'][k]:g}, lista {c.get(k, 0)}" for k, etq in etiquetas.items()
                       if rep["resumen"][k] != c.get(k, 0)]
                if dif:
                    alerta("MEDIA", "Cuadro resumen: total cuadra pero la distribución no", rep, None,
                           f"Total {tot:g} ({'activos' if base is act else 'incluyendo retiros'}), pero: " + "; ".join(dif) + ".")
        for fila_r, txt in rep.get("rotulos_raros", []):
            alerta("MEDIA", "Rótulo de sección no reconocido", rep, None,
                   f"Fila {fila_r}: dice «{txt}» donde va un título de sección (NUEVO, ANTIGUO, RETIRO, INGRESO - RETIRO). "
                   f"Las personas debajo quedan en la sección anterior; corregir el formato.")
        # nombre del archivo que dice un mes distinto al periodo DESDE/HASTA (ej. archivo de SEPTIEMBRE con fechas de agosto)
        meses = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
                 "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}
        en_nombre = [m for k, m in meses.items() if k in norm(rep["archivo"])]
        if en_nombre and rep.get("desde") and rep.get("hasta"):
            meses_periodo = {rep["desde"].month, rep["hasta"].month}
            if not any(m in meses_periodo for m in en_nombre):
                alerta("ALTA", "El archivo dice otro mes que su periodo", rep, None,
                       f"El nombre del archivo indica {', '.join(k for k, m in meses.items() if m in en_nombre and k != 'SETIEMBRE')} "
                       f"pero las celdas DESDE/HASTA dicen {rep['desde']:%d/%m/%Y} a {rep['hasta']:%d/%m/%Y} ({rep['periodo']}). "
                       f"Verificar si es un reporte copiado de otro mes.")
        if rep.get("total_formato") is not None:
            # Se cuentan PERSONAS (cédulas distintas), no filas: quien tiene dos cargos (diurno/nocturno) ocupa dos filas.
            n_filas = len(rep["personas"])
            n_pers = len({p["_pid"] for p in rep["personas"]})
            n_act = sum(1 for p in vig.values() if p["seccion"] in ACTIVOS)
            if rep["total_formato"] not in (n_pers, n_act):
                extra = ((doble or " La celda cuenta filas: suma dos veces a quien tiene dos cargos.")
                         if rep["total_formato"] == n_filas else "")
                alerta("BAJA", "Total del formato distinto a las personas", rep, None,
                       f"La celda TOTAL dice {rep['total_formato']:g} y la lista tiene {n_pers} personas "
                       f"({n_act} activas, {n_filas} filas).{extra}")

    # ---- trazabilidad entre reportes
    # Clave por PERSONA: normalmente la cédula. Si la misma cédula aparece con un nombre totalmente distinto
    # (caso real de un contrato: CEDULA_2 es de PERSONA C en ENE-FEB y de PERSONA D desde MAY),
    # son dos personas: se separan para no mezclar su historia.
    hist = defaultdict(dict)  # clave -> periodo -> persona
    claves_ced = defaultdict(list)  # cedula -> [(clave, nombre)]
    dueno_ced = {}
    for rep in reps:
        ceds_rep = {p["cedula"] for p in rep["personas"]}
        for p in rep["_vigentes"].values():
            ced = p["cedula"]
            if not ced:
                continue
            clave = None
            for k, nom in claves_ced[ced]:
                if _parecido_nombre(nom, p["nombre"]) >= 0.5:
                    clave = k
                    break
            if clave is None and not claves_ced[ced]:
                # Misma persona con la cédula digitada distinto: se deja en UNA sola línea y se avisa. Casos reales
                # de un contrato: PERSONA E CEDULA_3 / CEDULA_4 y PERSONA F CEDULA_5 / CEDULA_6.
                for k, porper in hist.items():
                    u = list(porper.values())[-1]
                    if rep["periodo"] in porper or u["cedula"] in ceds_rep:
                        continue
                    if (_cedula_parecida(ced, u["cedula"]) and _parecido_nombre(u["nombre"], p["nombre"]) >= 0.75
                            and len(set(norm(u["nombre"]).split()) & set(norm(p["nombre"]).split())) >= 2):
                        clave = k
                        claves_ced[ced].append((k, p["nombre"]))
                        break
            if clave is None:
                clave = ced if not claves_ced[ced] else f"{ced}#{len(claves_ced[ced]) + 1}"
                if claves_ced[ced]:
                    k0, nom0 = claves_ced[ced][0]
                    per0 = next(pp for pp in hist[k0])
                    alerta("ALTA", "Misma cédula usada por dos personas", rep, p,
                           f"La cédula {ced} aparece en {per0} a nombre de {nom0} y en {rep['periodo']} a nombre de "
                           f"{p['nombre']}. Una de las dos está mal digitada: verificar con el documento de identidad.")
                claves_ced[ced].append((clave, p["nombre"]))
            p["_clave"] = clave
            hist[clave][rep["periodo"]] = p
    orden = [r["periodo"] for r in reps]
    rep_por = {r["periodo"]: r for r in reps}
    _hilos(hist, orden, reps)
    cedulas = {}  # clave -> {cedula: [periodos]}
    for clave, porper in hist.items():
        usa = defaultdict(list)
        for per in orden:
            if per in porper:
                usa[porper[per]["cedula"]].append(per)
        cedulas[clave] = dict(usa)
        if len(usa) > 1:
            ult = porper[[x for x in orden if x in porper][-1]]
            primera_otra = list(usa.values())[1][0]
            alerta("ALTA", "Cédula distinta para la misma persona", rep_por[primera_otra], porper[primera_otra],
                   f"{ult['nombre']}: " + "; ".join(f"{c} en {', '.join(ps)}" for c, ps in usa.items())
                   + ". Es la misma persona (no es un ingreso): verificar con el documento de identidad y corregir el "
                     "formato que esté mal.")

    for i, rep in enumerate(reps):
        if i == 0:
            continue
        ant = reps[i - 1]
        act_ant = {c: hist[c][ant["periodo"]] for c in hist if ant["periodo"] in hist[c]}
        act_hoy = {c: hist[c][rep["periodo"]] for c in hist if rep["periodo"] in hist[c]}
        for ced, p in act_hoy.items():
            # último estado conocido antes de este reporte
            previos = [(per, hist[ced][per]) for per in orden[:i] if per in hist[ced]]
            if previos:
                per_u, u = previos[-1]
                if u["seccion"] in ("RETIRO", "INGRESO-RETIRO"):
                    fr = u["fecha_retiro"]
                    if p["seccion"] in ("ANTIGUO",):
                        alerta("ALTA", "Retirado que reaparece como ANTIGUO", rep, p,
                               f"Se retiró en {per_u}" + (f" ({fr:%d/%m/%Y})" if fr else "") +
                               f" y en {rep['periodo']} aparece como ANTIGUO sin nuevo ingreso.")
                    elif p["seccion"] in ("NUEVO", "INGRESO-RETIRO"):
                        fi = p["fecha_ingreso"]
                        if fi and fr and fi <= fr:
                            alerta("ALTA", "Retirado que reaparece como INGRESO con fecha anterior al retiro", rep, p,
                                   f"Se retiró en {per_u} ({fr:%d/%m/%Y}) y en {rep['periodo']} aparece como {p['seccion']} "
                                   f"con fecha de ingreso {fi:%d/%m/%Y}, anterior al retiro.")
                        else:
                            alerta("MEDIA", "Reingreso: retirado que vuelve a aparecer como INGRESO", rep, p,
                                   f"Se retiró en {per_u}" + (f" ({fr:%d/%m/%Y})" if fr else "") +
                                   f" y en {rep['periodo']} aparece como {p['seccion']}"
                                   + (f" con ingreso {fi:%d/%m/%Y}" if fi else "") +
                                   ". Verificar si es un reingreso real y que tenga nuevos documentos de ingreso "
                                   "(examen médico, afiliación ARL).")
                    elif p["seccion"] == "RETIRO" and per_u != rep["periodo"]:
                        alerta("MEDIA", "Retiro reportado dos veces", rep, p,
                               f"Ya se había reportado como retirado en {per_u}.")
                elif u["seccion"] in ACTIVOS:
                    if p.get("retiro_mismo_mes"):
                        pass  # su retiro está en este mismo reporte: ya tiene su propia alerta
                    elif p["seccion"] == "NUEVO":
                        alerta("MEDIA", "NUEVO que ya estaba activo", rep, p,
                               f"En {per_u} ya aparecía como {u['seccion']}. Debería estar como ANTIGUO.")
                    elif p["seccion"] == "INGRESO-RETIRO":
                        alerta("MEDIA", "INGRESO-RETIRO de alguien que ya estaba activo", rep, p,
                               f"En {per_u} ya aparecía como {u['seccion']}"
                               + (f" (ingreso {u['fecha_ingreso']:%d/%m/%Y})" if u["fecha_ingreso"] else "") +
                               ". Debería ir en RETIRO.")
                    # (los cambios de fecha de ingreso, empresa, cargo, ARL, radicados, etc. se revisan en _comparar_campos)
                    if per_u != ant["periodo"]:
                        alerta("MEDIA", "No aparece en un reporte intermedio", rep, p,
                               f"Estaba activo en {per_u}, no aparece en {ant['periodo']} y vuelve en {rep['periodo']}.")
            else:
                if p["seccion"] == "ANTIGUO":
                    alerta("MEDIA", "ANTIGUO sin reporte previo", rep, p,
                           "Aparece como ANTIGUO pero no está en ningún reporte anterior (¿faltó reportarlo como NUEVO?).")
                elif p["seccion"] == "RETIRO":
                    alerta("MEDIA", "RETIRO sin reporte previo", rep, p,
                           "Se reporta su retiro pero nunca apareció como activo en los reportes anteriores.")
        # activos del mes anterior que desaparecen sin retiro
        for ced, u in act_ant.items():
            if u["seccion"] in ACTIVOS and ced not in act_hoy:
                alerta("ALTA", "Desaparece sin reportar retiro", rep, u,
                       f"Estaba como {u['seccion']} en {ant['periodo']} y no aparece en {rep['periodo']} "
                       f"(ni en RETIRO).")
        # lo mismo por cada cargo, cuando la persona sigue en el reporte con otro cargo
        for ced in act_ant.keys() & act_hoy.keys():
            antes = {f["_hilo"]: f for f in _filas(act_ant[ced])}
            hoy = {f["_hilo"]: f for f in _filas(act_hoy[ced])}
            for h, u in antes.items():
                if u["seccion"] in ACTIVOS and h not in hoy:
                    alerta("ALTA", "Uno de sus cargos desaparece sin reportar retiro", rep, u,
                           f"En {ant['periodo']} estaba como {u['cargo']} y en {rep['periodo']} ese cargo no aparece (ni en "
                           f"RETIRO), aunque la persona sigue como {act_hoy[ced]['cargo']}.")
                elif (u["seccion"] in SALIDAS and h in hoy and hoy[h]["seccion"] == "ANTIGUO"
                        and act_ant[ced]["seccion"] in ACTIVOS):
                    alerta("ALTA", "Cargo retirado que reaparece como ANTIGUO", rep, hoy[h],
                           f"Se retiró del cargo {u['cargo']} en {ant['periodo']} y en {rep['periodo']} aparece como ANTIGUO.")

    # ---- comparación campo por campo (empleador, vinculación, cargo, ARL, exámenes, radicados)
    extra = _comparar_campos(reps, hist, orden, alerta)

    # ---- matriz de trazabilidad
    # Una fila por CARGO: quien tiene dos cargos sale en dos filas, cada una con su propia continuidad. Caso real
    # de un contrato, PERSONA M: CARGO 1 todo el tiempo y CARGO 2 hasta su retiro
    # en oct. 2025. Antes solo se veía el cargo principal y ese retiro quedaba oculto.
    filas = []
    for ced, porper in hist.items():
        por_hilo = defaultdict(dict)
        for per in orden:
            for f in _filas(porper.get(per)):
                por_hilo[f["_hilo"]].setdefault(per, f)
        for k, (hilo, serie) in enumerate(sorted(por_hilo.items()), 1):
            pers = [per for per in orden if per in serie]
            ult = serie[pers[-1]]
            fila = {"Clave": ced, "Cédula": ult["cedula"], "Nombre": ult["nombre"], "Empresa": ult["empresa"],
                    "Cargo": ult["cargo"], "Cargos": f"{k} de {len(por_hilo)}", "Tipo": ult["tipo"]}
            n_ret = 0
            for per in orden:
                p = serie.get(per)
                fila[per] = (("R→" if p.get("retiro_mismo_mes") else "") + CODIGO.get(p["seccion"], "?")
                             + ("·rot" if p["grupo"] == "ROTATIVO" else "")) if p else ""
                if p:
                    n_ret += (p["seccion"] in SALIDAS) + bool(p.get("retiro_mismo_mes"))
            fila["Primer reporte"] = pers[0]
            fila["Último reporte"] = pers[-1]
            fila["Retiros"] = n_ret
            fila["Estado actual"] = ult["seccion"] if pers[-1] == orden[-1] else "NO APARECE EN EL ÚLTIMO"
            filas.append(fila)
    matriz = pd.DataFrame(filas)

    # ---- movimientos por periodo
    movs = []
    prev_act, prev_set, nom_prev = None, set(), set()
    for rep in reps:
        # PERSONAS, no filas (quien tiene dos cargos ocupa dos filas y se cuenta una vez)
        unicas = rep["_vigentes"]
        cambian = [p for p in unicas.values() if p.get("retiro_mismo_mes")]
        c = Counter(p["seccion"] for p in unicas.values())
        act = c["NUEVO"] + c["ANTIGUO"]
        fila = {"Periodo": rep["periodo"], "Desde": rep["desde"], "Hasta": rep["hasta"], "Archivo": rep["archivo"],
                "Nuevos": c["NUEVO"], "Antiguos": c["ANTIGUO"],
                "Retiros": c["RETIRO"] + len(cambian), "Retiro e ingreso el mismo mes": len(cambian),
                "Ingreso-retiro": c["INGRESO-RETIRO"], "Inactivos": c["INACTIVO"],
                "Rotativos": sum(1 for p in unicas.values() if p["grupo"] == "ROTATIVO"),
                "Activos al cierre (N+A)": act,
                "Personas en el periodo (sin repetir)": act + c["RETIRO"] + c["INGRESO-RETIRO"],
                "Cuadro resumen": rep["resumen"].get("total", ""),
                "Mujeres (lista activos)": sum(1 for p in unicas.values() if p["seccion"] in ACTIVOS and p["sexo"] == "F"),
                "Hombres (lista activos)": sum(1 for p in unicas.values() if p["seccion"] in ACTIVOS and p["sexo"] == "M")}
        if prev_act is not None:
            ced_prev = prev_set
            # sale si estaba activo el mes anterior (por cédula, o por nombre cuando la cédula vino mal digitada)
            salen = sum(1 for p in unicas.values() if (p["seccion"] in SALIDAS or p.get("retiro_mismo_mes"))
                        and (p["cedula"] in ced_prev or norm(p["nombre"]) in nom_prev))
            esperado = prev_act + c["NUEVO"] - salen
            fila["Esperado (activos anterior + nuevos − salidas)"] = esperado
            fila["Diferencia"] = act - esperado
        prev_set = {p["cedula"] for p in rep["personas"] if p["seccion"] in ACTIVOS}
        nom_prev = {norm(p["nombre"]) for p in rep["personas"] if p["seccion"] in ACTIVOS and p["nombre"]}
        prev_act = act
        movs.append(fila)

    # Misma persona con la cédula mal digitada en un mes (caso real de un contrato: PERSONA G CEDULA_7 en junio y
    # CEDULA_8 en julio): "desaparece" + "ANTIGUO sin reporte previo" en el mismo periodo, mismo nombre y cédula
    # casi igual -> una sola alerta clara en vez de dos que hacen pensar en un ingreso nuevo.
    def _ced_parecida(x, y):
        return len(x) == len(y) and sum(1 for i, j in zip(x, y) if i != j) <= 2
    usados = set()
    for i, d in enumerate(alertas):
        if d["Tipo de alerta"] != "Desaparece sin reportar retiro" or i in usados:
            continue
        for j, n in enumerate(alertas):
            sim = _parecido_nombre(d["Nombre"], n["Nombre"]) if j not in usados else 0
            if (n["Tipo de alerta"] in ("ANTIGUO sin reporte previo", "RETIRO sin reporte previo") and n["Periodo"] == d["Periodo"]
                    and ((sim >= 0.75 and _ced_parecida(str(d["Cédula"]), str(n["Cédula"]))) or sim >= 0.99)):
                usados.update({i, j})
                alertas.append({**n, "Severidad": "ALTA", "Tipo de alerta": "Cédula distinta para la misma persona",
                                "Detalle": f"{n['Nombre']}: en el reporte anterior la cédula es {d['Cédula']} y en {n['Periodo']} es "
                                           f"{n['Cédula']}. No es un ingreso: corregir la cédula en el formato que esté mal."})
                break
    alertas = [x for k, x in enumerate(alertas) if k not in usados]

    # Lo mismo cuando no hubo "desaparece" (caso real de un contrato: PERSONA H CEDULA_9 en abril, ingreso-retiro, y
    # CEDULA_10 desde junio): mismo nombre y cédula casi igual -> probable error de digitación.
    ya = [a["Detalle"] for a in alertas if a["Tipo de alerta"] == "Cédula distinta para la misma persona"]
    fichas = [(porper[pers[0]], pers) for porper in hist.values() for pers in [[x for x in orden if x in porper]]]
    for i, (a, pa) in enumerate(fichas):
        for b, pb in fichas[i + 1:]:
            if a["cedula"] == b["cedula"] or set(pa) & set(pb):
                continue
            mismo = set(norm(a["nombre"]).split()) == set(norm(b["nombre"]).split())
            if not (mismo or (_parecido_nombre(a["nombre"], b["nombre"]) >= 0.75 and _ced_parecida(a["cedula"], b["cedula"]))):
                continue
            if any(a["cedula"] in d and b["cedula"] in d for d in ya):
                continue
            alerta("ALTA", "Cédula distinta para la misma persona", rep_por[pb[0]], b,
                   f"{b['nombre']}: en {', '.join(pa)} la cédula es {a['cedula']} y en {', '.join(pb)} es {b['cedula']}. "
                   f"Verificar con el documento de identidad y corregir el formato que esté mal.")

    if not matriz.empty:
        matriz["Alertas"] = [sum(1 for a in alertas if a["Cédula"] in cedulas[f["Clave"]]
                                 and _parecido_nombre(a["Nombre"] or f["Nombre"], f["Nombre"]) >= 0.5)
                             for _, f in matriz.iterrows()]
        matriz = matriz.sort_values(["Alertas", "Nombre", "Clave", "Cargos"], ascending=[False, True, True, True])

    # Observación en la matriz para las filas que son la misma persona con otra cédula (o la misma cédula de otra persona)
    if not matriz.empty:
        obs = []
        for _, f in matriz.iterrows():
            notas = [a["Detalle"] for a in alertas
                     if a["Tipo de alerta"] in ("Cédula distinta para la misma persona", "Misma cédula usada por dos personas")
                     and (str(f["Cédula"]) in a["Detalle"]) and (norm(f["Nombre"]) in norm(a["Detalle"]))]
            obs.append(" | ".join(dict.fromkeys(notas)))
        matriz["Observación"] = obs
    alertas_df = pd.DataFrame(alertas)
    if not alertas_df.empty:
        alertas_df["_o"] = alertas_df["Severidad"].map(_sev)
        alertas_df["_p"] = alertas_df["Periodo"].map({p: i for i, p in enumerate(orden)}).fillna(-1)
        alertas_df = alertas_df.sort_values(["_o", "_p", "Nombre"]).drop(columns=["_o", "_p"])
    # las que quedaron en una sola línea ya se cuentan una vez; solo se restan las que siguen en dos líneas
    n_personas = len(hist) - (sum(1 for a in alertas if a["Tipo de alerta"] == "Cédula distinta para la misma persona")
                                - sum(1 for c in cedulas.values() if len(c) > 1))
    return {**extra, "reportes": reps, "periodos": orden, "matriz": matriz, "alertas": alertas_df, "personas": n_personas,
            "movimientos": pd.DataFrame(movs), "historial": hist, "cedulas": cedulas}


def _parecido_nombre(a: str, b: str) -> float:
    ta, tb = set(norm(a).split()), set(norm(b).split())
    if not ta or not tb:
        return 1.0
    return len(ta & tb) / min(len(ta), len(tb))


# ---------------------------------------------------------------- Excel

def excel_trazabilidad(t: dict) -> bytes:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    colores_cod = {"N": "C6EFCE", "A": "DDEBF7", "R": "F8CBAD", "IR": "FFE699", "I": "D9D9D9", "R→N": "E4DFEC", "R→IR": "E4DFEC", "A+N": "D9EAD3"}
    colores_sev = {"ALTA": "FFC7CE", "MEDIA": "FFEB9C", "BAJA": "DDEBF7", "INFO": "EDEDED"}
    buf = io.BytesIO()
    leyenda = pd.DataFrame({
        "Código": ["N", "A", "R", "IR", "R→N", "I", "·rot", "(vacío)"],
        "Significado": ["NUEVO", "ANTIGUO", "RETIRO", "INGRESO - RETIRO",
                        "Retiro e ingreso en el mismo mes (cambio de cargo o contrato)", "INACTIVO", "Personal rotativo",
                        "No aparece en ese reporte. Quien tiene dos cargos sale en una fila por cargo (columna Cargos)"]})
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        hojas = [("Alertas", t["alertas"]), ("Trazabilidad", t["matriz"].drop(columns=["Clave"], errors="ignore")),
                 ("Cambios entre informes", t.get("cambios", pd.DataFrame())),
                 ("Datos por informe", t.get("datos", pd.DataFrame()).drop(columns=["Clave"], errors="ignore")),
                 ("Empleadores", t.get("empleadores", pd.DataFrame())),
                 ("Vinculación por mes", t.get("vinculacion", pd.DataFrame())),
                 ("Movimientos por mes", t["movimientos"]), ("Leyenda", leyenda)]
        for nombre, df in hojas:
            (df if not df.empty else pd.DataFrame({"Sin datos": []})).to_excel(xw, sheet_name=nombre, index=False)
            ws = xw.sheets[nombre]
            borde = Side(style="thin", color="BFBFBF")
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F4E78")
                c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            for col in ws.iter_cols(min_row=1, max_row=ws.max_row):
                letra = get_column_letter(col[0].column)
                encabezado = str(col[0].value or "")
                ancho = max(len(str(c.value or "")) for c in col[: min(len(col), 300)]) + 2
                ws.column_dimensions[letra].width = max(8, min(60 if encabezado == "Detalle" else 40, ancho))
                for c in col[1:]:
                    c.border = Border(top=borde, bottom=borde, left=borde, right=borde)
                    v = str(c.value or "")
                    if nombre == "Trazabilidad" and encabezado in t["periodos"]:
                        c.alignment = Alignment(horizontal="center")
                        base = v.replace("·rot", "")
                        if base in colores_cod:
                            c.fill = PatternFill("solid", fgColor=colores_cod[base])
                    elif nombre in ("Alertas", "Cambios entre informes") and encabezado == "Severidad" and v in colores_sev:
                        c.fill = PatternFill("solid", fgColor=colores_sev[v])
                        c.font = Font(bold=True)
                    elif nombre == "Movimientos por mes" and encabezado == "Diferencia" and v not in ("", "0"):
                        c.fill = PatternFill("solid", fgColor="FFC7CE")
                    if encabezado == "Detalle":
                        c.alignment = Alignment(wrap_text=True, vertical="top")
            ws.freeze_panes = "C2" if nombre == "Trazabilidad" else "A2"
            ws.auto_filter.ref = ws.dimensions
        # una hoja por cada par de informes seguidos, como el cuadro "Radicados Inf3 vs Inf4"
        per = t["periodos"]
        for i, (pa, pb) in enumerate(zip(per, per[1:])):
            _hoja_par(xw.book, t, pa, pb, posicion=1 + i)
    return buf.getvalue()


RADICADOS = ["hv_ent", "hv_sal", "di_ent", "di_sal"]


def _igual(va, vb, k) -> bool:
    """Compara dos celdas. En radicados, "N/A" = "NA" y "SE PRESENTA EN INFORME SST 8" = "... SST No 8"."""
    if k == "cargo":
        return mismo_cargo(va, vb)
    def clave(v):
        t = norm(v)
        if k not in RADICADOS:
            return t
        if radicado(v):
            return radicado(v)
        if re.fullmatch(r"N\W?\s?A\W?|NO APLICA", t):
            return "NA"
        m = re.match(r"SE PRESENTA EN INFORME\D*(\d*)\s*$", t)
        return f"INFORME {m.group(1)}" if m else t
    return clave(va) == clave(vb)


def comparar_par(t: dict, pa: str, pb: str, ks=None) -> dict:
    """Compara dos informes persona por persona: valor en A, valor en B y ¿Igual? (OK / CAMBIA) por cada campo."""
    ks = ks or RADICADOS
    filas, solo_a, solo_b, pares = [], [], [], []
    for clave, porper in t["historial"].items():
        a, b = porper.get(pa), porper.get(pb)
        if a and not b:
            solo_a.append({"Nombre": a["nombre"], "Cédula": a["cedula"], f"Sección en {pa}": a["seccion"]})
        if b and not a:
            solo_b.append({"Nombre": b["nombre"], "Cédula": b["cedula"], f"Sección en {pb}": b["seccion"]})
        if not (a and b):
            continue
        pares.append((a, b, ""))
        hb = {f["_hilo"]: f for f in _filas(b)}
        ha = {f["_hilo"]: f for f in _filas(a)}
        if a["_hilo"] != b["_hilo"] and b["_hilo"] in ha:
            pares[-1] = (ha[b["_hilo"]], b, "")
        pares += [(ha[h], f, f" (otro cargo: {f['cargo']})") for h, f in hb.items() if f is not b and h in ha and ha[h] is not pares[-1][0]]
    for a, b, nota in pares:
        fila = {"Nombre": b["nombre"] + nota, "Cédula": b["cedula"], f"Estado {pa}": a["seccion"], f"Estado {pb}": b["seccion"]}
        dif, obs = [], []
        for k in ks:
            va, vb = mostrar(a, k), mostrar(b, k)
            igual = _igual(va, vb, k)
            fila[f"{ETIQUETA[k]} · {pa}"] = va
            fila[f"{ETIQUETA[k]} · {pb}"] = vb
            fila[f"¿Igual? {ETIQUETA[k]}"] = "OK" if igual else "CAMBIA"
            if not igual:
                dif.append(ETIQUETA[k])
                if k in RADICADOS and not radicado(va) and radicado(vb):
                    obs.append(f"{ETIQUETA[k]}: en {pa} estaba «{va or 'vacío'}» y en {pb} ya trae radicado")
                elif k in RADICADOS and radicado(va) and radicado(vb):
                    obs.append(f"{ETIQUETA[k]}: cambió el número sin explicación")
        if "di_sal" in ks and "hv_sal" in ks:
            fila[f"¿DI salida = HV salida? ({pb})"] = "SÍ - REVISAR" if b.get("di_sal") and b["di_sal"] == b.get("hv_sal") else "No"
        fila["Diferencias"] = ", ".join(dif)
        fila["Observación"] = "; ".join(obs)
        filas.append(fila)
    df = pd.DataFrame(filas)
    n_cambia = int(sum((df[c] == "CAMBIA").sum() for c in df.columns if c.startswith("¿Igual?"))) if not df.empty else 0
    n_pers = int((df["Diferencias"] != "").sum()) if not df.empty else 0
    col_hv = f"¿DI salida = HV salida? ({pb})"
    n_hv = int((df[col_hv] == "SÍ - REVISAR").sum()) if col_hv in df else 0
    if n_cambia == 0:
        msg = f"✅ No hay diferencias de {'radicados' if ks == RADICADOS else 'datos'} entre {pa} y {pb}."
    else:
        msg = (f"⚠️ {n_cambia} {'radicado(s)' if ks == RADICADOS else 'dato(s)'} cambian entre {pa} y {pb}, "
               f"en {n_pers} persona(s).")
    return {"tabla": df, "solo_a": pd.DataFrame(solo_a), "solo_b": pd.DataFrame(solo_b), "mensaje": msg,
            "personas": sum(1 for x in pares if not x[2]),
            "cambian": n_cambia, "personas_con_cambio": n_pers, "hv_como_di": n_hv}


def _hoja_par(wb, t, pa, pb, posicion):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    r = comparar_par(t, pa, pb)
    df = r["tabla"]
    ws = wb.create_sheet(f"Rad {pa} vs {pb}"[:31], posicion)
    azul, blanco = "1F4E78", "FFFFFF"
    rojo, amarillo, verde = "F8CBAD", "FFE699", "C6EFCE"
    borde = Side(style="thin", color="BFBFBF")
    caja = Border(top=borde, bottom=borde, left=borde, right=borde)
    ws["A1"] = f"Radicados {pa} frente a {pb}"
    ws["A1"].font = Font(bold=True, size=13, color=azul)
    ws["A2"] = "Personas que aparecen en ambos informes. HV = hoja de vida · DI = documentos de ingreso."
    ws["A2"].font = Font(italic=True, size=9, color="595959")
    ws["A3"] = r["mensaje"]
    ws["A3"].font = Font(bold=True, size=12, color="375623" if r["cambian"] == 0 else "C00000")
    if df.empty:
        ws["A5"] = "No hay personas en común entre los dos informes."
        return
    cols = list(df.columns)
    for j, c in enumerate(cols, 1):
        x = ws.cell(row=5, column=j, value=c)
        x.font, x.fill = Font(bold=True, color=blanco), PatternFill("solid", fgColor=azul)
        x.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        x.border = caja
    for i, fila in enumerate(df.itertuples(index=False), 6):
        for j, v in enumerate(fila, 1):
            x = ws.cell(row=i, column=j, value=v)
            x.border = caja
            x.alignment = Alignment(wrap_text=True, vertical="top")
            col = cols[j - 1]
            if v == "CAMBIA":
                x.fill = PatternFill("solid", fgColor=amarillo)
            elif v == "OK" or (col.startswith("¿DI salida") and v == "No"):
                x.fill = PatternFill("solid", fgColor=verde)
            elif v == "SÍ - REVISAR" or (col == "Diferencias" and v):
                x.fill = PatternFill("solid", fgColor=rojo)
    fin = 6 + len(df) + 1
    resumen = [("Personas comparadas", r["personas"]), ("Radicados que cambian (celdas CAMBIA)", r["cambian"]),
               ("Personas con algún cambio", r["personas_con_cambio"]),
               ("Posible radicado de HV registrado como DI", r["hv_como_di"]),
               (f"Solo en {pa} (no comparables)", len(r["solo_a"])), (f"Solo en {pb} (nuevos, no comparables)", len(r["solo_b"]))]
    for k, (etq, v) in enumerate(resumen):
        ws.cell(row=fin + k, column=1, value=etq).font = Font(bold=True)
        ws.cell(row=fin + k, column=2, value=v).font = Font(bold=True)
    for j, c in enumerate(cols, 1):
        ancho = 34 if c in ("Nombre", "Observación") else (11 if c.startswith("¿Igual?") or c.startswith("Estado") else 18)
        ws.column_dimensions[get_column_letter(j)].width = ancho
    ws.row_dimensions[5].height = 48
    ws.freeze_panes = "C6"


# ---------------------------------------------------------------- columnas adicionales (seguridad social, exámenes, radicados)
# Encabezado en dos filas: grupo (ARL, EPS, AFP, FECHA CERTIFICADO DE APTITUD MEDICA, VALORACION INGRESO, HOJA DE VIDA,
# DOCUMENTOS DE INGRESO) en la fila de arriba y subcolumna (NOMBRE, CLASE, FECHA AFILIACION, INGRESO, PERIÓDICO, EGRESO,
# Radicado de entrada / salida) en la fila del encabezado.

def _columnas_extra(ws, fila_enc) -> dict:
    cols, grupo = {}, ""
    for c in range(1, 90):
        g = norm(ws.cell(fila_enc - 1, c).value)
        if g:
            grupo = g
        s = norm(ws.cell(fila_enc, c).value)
        if not grupo:
            continue

        def pon(campo):
            cols.setdefault(campo, c)
        if grupo == "ARL":
            if s.startswith("NOMBRE"):
                pon("arl")
            elif s.startswith("CLASE"):
                pon("arl_clase")
            elif "FECHA" in s:
                pon("arl_fecha")
        elif grupo == "EPS" and s:
            pon("eps")
        elif grupo == "AFP" and s:
            pon("afp")
        elif "APTITUD" in grupo or "CERTIFICADO" in grupo:
            if s.startswith("INGRESO"):
                pon("apto_ingreso")
            elif s.startswith("PERIODICO"):
                pon("apto_periodico")
            elif s.startswith("EGRESO"):
                pon("apto_egreso")
        elif grupo.startswith("VALORACION") and g:
            pon("valoracion")
        elif grupo.startswith("HOJA DE VIDA"):
            if "ENTRADA" in s:
                pon("hv_ent")
            elif "SALIDA" in s:
                pon("hv_sal")
        elif grupo.startswith("DOCUMENTOS DE INGRESO"):
            if "ENTRADA" in s:
                pon("di_ent")
            elif "SALIDA" in s:
                pon("di_sal")
        if grupo.startswith("DOCUMENTOS DE INGRESO") and "di_sal" in cols:
            break
    return cols


def _txt(v) -> str:
    if isinstance(v, (dt.datetime, dt.date)):
        return f"{v:%d/%m/%Y}"
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def radicado(v) -> str:
    """Número de radicado IDU (solo dígitos, 12 o más). Vacío si la celda trae texto como 'En revisión'."""
    d = solo_digitos(v) if not isinstance(v, (dt.datetime, dt.date)) else ""
    return d if len(d) >= 12 else ""


def _datos_extra(wsv, r, cols, celda) -> dict:
    g = lambda k: celda(r, cols[k], wsv) if k in cols else None
    out = {k: _txt(g(k)).upper() for k in ("arl", "arl_clase", "eps", "afp", "valoracion")}
    for k in ("arl_fecha", "apto_ingreso", "apto_periodico", "apto_egreso"):
        out[k] = a_fecha(g(k))
        out[k + "_txt"] = _txt(g(k))
    for k in ("hv_ent", "hv_sal", "di_ent", "di_sal"):
        out[k] = radicado(g(k))
        out[k + "_txt"] = _txt(g(k))
    return out


# ---------------------------------------------------------------- comparación campo por campo

# campo, etiqueta, clase de comparación, severidad cuando cambia
CAMPOS = [
    ("nombre", "Nombre", "texto", "INFO"),
    ("empresa", "Empleador", "empresa", "ALTA"),
    ("tipo", "Tipo de vinculación", "texto", "ALTA"),
    ("cargo", "Cargo", "texto", "MEDIA"),
    ("fecha_ingreso", "Fecha de ingreso", "fecha", "MEDIA"),
    ("arl", "ARL", "texto", "MEDIA"),
    ("arl_clase", "Clase de riesgo ARL", "texto", "MEDIA"),
    ("arl_fecha", "Fecha afiliación ARL", "fecha", "MEDIA"),
    ("eps", "EPS", "texto", "BAJA"),
    ("afp", "AFP", "texto", "BAJA"),
    ("apto_ingreso", "Fecha examen de ingreso", "fecha", "MEDIA"),
    ("valoracion", "Valoración de ingreso", "texto", "BAJA"),
    ("hv_ent", "Radicado HV entrada", "radicado", "ALTA"),
    ("hv_sal", "Radicado HV salida", "radicado", "ALTA"),
    ("di_ent", "Radicado doc. ingreso entrada", "radicado", "ALTA"),
    ("di_sal", "Radicado doc. ingreso salida", "radicado", "ALTA"),
]
ETIQUETA = {k: e for k, e, _, _ in CAMPOS}
GRUPOS_CAMPOS = {
    "Radicados": ["hv_ent", "hv_sal", "di_ent", "di_sal"],
    "Vinculación y empleador": ["empresa", "tipo", "cargo", "fecha_ingreso"],
    "Seguridad social": ["arl", "arl_clase", "arl_fecha", "eps", "afp"],
    "Exámenes": ["apto_ingreso", "valoracion"],
}
NO_DISTINTIVAS = {"CONSORCIO", "SAS", "S.A.S", "SA", "LTDA", "UNION", "TEMPORAL", "DE", "DEL", "LA", "Y", "E", "EN",
                  "CONSERVACION", "TECNICOS", "TECNICO", "INGENIERIA", "CONSTRUCCIONES", "GRUPO", "ADMINISTRACION",
                  "NEGOCIOS", "ESTRUCTURACION", "EP", "BOGOTA", "SERVICIOS", "CONSULTORES", "INTERVENTORES",
                  "INTERVENTORIA", "COLOMBIA", "PROYECTOS", "S", "A"}


def mostrar(p, k) -> str:
    """Valor de un campo tal como se ve en el formato."""
    if not p:
        return ""
    if k in ("hv_ent", "hv_sal", "di_ent", "di_sal"):
        return p.get(k) or p.get(k + "_txt", "")
    if k in ("fecha_ingreso", "arl_fecha", "apto_ingreso", "apto_periodico", "apto_egreso"):
        v = p.get(k)
        return f"{v:%d/%m/%Y}" if v else _txt(p.get(k + "_txt"))
    if k == "cargo":
        return p.get("cargos") or p.get("cargo", "")
    return _txt(p.get(k))


def _clave_comp(p, k, clase):
    v = p.get(k)
    if clase == "fecha":
        return v or norm(p.get(k + "_txt"))
    if clase == "radicado":
        return v or ""
    return norm(v)


def _tipo_ops(tipo):
    t = norm(tipo)
    return "OPS" in t or "PRESTACION" in t or "CONTRATISTA" in t or "INDEPENDIENTE" in t


def _comparar_campos(reps, hist, orden, alerta) -> dict:
    vistos_alerta = set()

    def una_vez(sev, tipo, rep, p, detalle, llave=None):
        # por contrato (fecha de ingreso): si la persona vuelve a ingresar, los documentos nuevos se revisan otra vez
        k = (tipo, p.get("_clave") if p else "", str(p.get("fecha_ingreso")) if p else "", llave or detalle)
        if k in vistos_alerta:
            return
        vistos_alerta.add(k)
        alerta(sev, tipo, rep, p, detalle)

    # ---- 1. Validaciones de cada persona dentro de su reporte (se reporta una sola vez por persona)
    for rep in reps:
        for p in [f for porper in hist.values() for f in _filas(porper.get(rep["periodo"]))]:
            fi = p["fecha_ingreso"]
            if p.get("di_sal") and p["di_sal"] == p.get("hv_sal"):
                una_vez("ALTA", "Radicado de HV registrado como documentos de ingreso", rep, p,
                        f"El radicado de SALIDA de documentos de ingreso ({p['di_sal']}) es el mismo de SALIDA de la hoja de vida. "
                        f"Buscar la respuesta real del IDU a los documentos de ingreso o dejar 'En revisión'.", llave=p["di_sal"])
            if p.get("di_ent") and p["di_ent"] == p.get("hv_ent"):
                una_vez("MEDIA", "Mismo radicado de entrada para HV y documentos de ingreso", rep, p,
                        f"HV y documentos de ingreso tienen la misma entrada ({p['di_ent']}). Verificar si se radicaron juntos.",
                        llave=p["di_ent"])
            if p["seccion"] in ACTIVOS + ("RETIRO", "INGRESO-RETIRO"):
                if not p.get("hv_ent") and "columnas_extra" in rep and "hv_ent" in rep["columnas_extra"]:
                    una_vez("BAJA", "Sin radicado de hoja de vida", rep, p,
                            f"Radicado de entrada de HV: '{p.get('hv_ent_txt', '')}'.", llave="hv")
            if fi and p.get("arl_fecha") and p["arl_fecha"] > fi:
                una_vez("MEDIA", "Afiliación ARL posterior al ingreso", rep, p,
                        f"Ingreso {fi:%d/%m/%Y}, afiliación ARL {p['arl_fecha']:%d/%m/%Y} "
                        f"({(p['arl_fecha'] - fi).days} días sin cobertura reportada).", llave="arl")
            ap = p.get("apto_ingreso")
            if fi and ap:
                if ap > fi:
                    una_vez("MEDIA", "Examen de ingreso posterior al ingreso", rep, p,
                            f"Ingreso {fi:%d/%m/%Y}, examen de ingreso {ap:%d/%m/%Y} ({(ap - fi).days} días después).", llave="ap+")
                elif _tipo_ops(p["tipo"]) and (fi - ap).days > 365 * 3:
                    una_vez("MEDIA", "Examen de ingreso con más de 3 años (OPS)", rep, p,
                            f"Contratista OPS: examen del {ap:%d/%m/%Y}, ingreso {fi:%d/%m/%Y}.", llave="ap-")
                elif not _tipo_ops(p["tipo"]) and (fi - ap).days > 365:
                    una_vez("MEDIA", "Examen de ingreso con más de un año (laboral)", rep, p,
                            f"Vinculación {p['tipo'] or 'sin tipo'}: examen del {ap:%d/%m/%Y}, ingreso {fi:%d/%m/%Y} "
                            f"({(fi - ap).days // 30} meses antes). Pedir examen de ingreso para este cargo.", llave="ap-")
            if fi and p.get("arl_fecha") and _tipo_ops(p["tipo"]) and (fi - p["arl_fecha"]).days > 30:
                una_vez("BAJA", "OPS con afiliación ARL anterior al contrato", rep, p,
                        f"Contratista OPS con ingreso {fi:%d/%m/%Y} y afiliación ARL {p['arl_fecha']:%d/%m/%Y}. "
                        f"Verificar que la afiliación corresponda a este contrato.", llave="arlops")
            if p["seccion"] in ("RETIRO", "INGRESO-RETIRO") and not p.get("apto_egreso"):
                una_vez("BAJA", "Retiro sin fecha de examen de egreso", rep, p,
                        f"Examen de egreso: '{p.get('apto_egreso_txt', '')}'. Verificar la notificación del derecho al examen de egreso.",
                        llave="egr")

    # ---- 2. Cambios de un reporte al siguiente en que aparece la persona
    cambios = []
    hilos = []  # una serie por cada cargo de cada persona
    for porper in hist.values():
        por_hilo = defaultdict(list)
        for per in [x for x in orden if x in porper]:
            for f in _filas(porper[per]):
                por_hilo[f["_hilo"]].append((per, f))
        hilos += sorted(por_hilo.items())
    for hilo, filas_hilo in hilos:
        for k, etq, clase, sev in CAMPOS:
            if hilo and k == "nombre":
                continue
            serie = []
            for per, f in filas_hilo:
                if f.get("retiro_mismo_mes"):  # primero el contrato que termina, luego el nuevo
                    serie.append((per, f["retiro_mismo_mes"]))
                serie.append((per, f))
            for (pa, a), (pb, b) in zip(serie, serie[1:]):
                va, vb = _clave_comp(a, k, clase), _clave_comp(b, k, clase)
                if va == vb or (not va and not vb):
                    continue
                rep_b = next(r for r in reps if r["periodo"] == pb)
                txt_a, txt_b = ((x["cargo"] if k == "cargo" else mostrar(x, k)) or "(vacío)" for x in (a, b))
                s, tipo = sev, f"Cambió: {etq}"
                if clase == "radicado":
                    if va and not vb:
                        s, tipo = "MEDIA", f"Se borró el radicado: {etq}"
                    elif not va and vb:
                        s, tipo = "INFO", f"Radicado actualizado: {etq}"
                elif clase == "empresa" and va and vb and _parecido_nombre(va, vb) >= 0.5:
                    s, tipo = "BAJA", "Empleador escrito distinto"
                elif k == "cargo" and va and vb:
                    if mismo_cargo(va, vb):
                        s, tipo = "BAJA", "Cargo escrito distinto (es el mismo cargo)"
                elif k == "nombre" and _parecido_nombre(va, vb) < 0.5:
                    continue  # otra persona con la misma cédula: ya lo alerta la trazabilidad
                elif clase == "texto" and k != "nombre" and va and vb and _parecido_nombre(va, vb) >= 0.75:
                    s, tipo = "BAJA", f"{etq} escrito distinto"
                if not va or not vb:
                    s = "BAJA" if s in ("ALTA", "MEDIA") and clase != "radicado" else s
                if k != "nombre" and a["seccion"] in SALIDAS and b["seccion"] in ("NUEVO", "INGRESO-RETIRO"):
                    s, tipo = "INFO", f"Nuevo contrato: {etq}"  # reingreso: es normal que cambien los datos
                alerta(s, tipo, rep_b, b, f"{pa}: {txt_a} → {pb}: {txt_b}")
                cambios.append({"Severidad": s, "Cédula": b["cedula"], "Nombre": b["nombre"], "Campo": etq,
                                "Desde informe": pa, "Valor anterior": txt_a, "Hasta informe": pb, "Valor nuevo": txt_b,
                                "Tipo de cambio": tipo})

    # ---- 3. Radicados cruzados: el mismo número como HV de una persona y como documentos de ingreso de otra
    usos = defaultdict(set)
    for clave, porper in hist.items():
        for per, p in [(per, f) for per, x in porper.items() for f in _filas(x)]:
            for k, rol in (("hv_ent", "HV"), ("hv_sal", "HV"), ("di_ent", "DI"), ("di_sal", "DI")):
                if p.get(k):
                    usos[p[k]].add((rol, p["nombre"], per, ETIQUETA[k], p["cedula"]))
    for rad, us in usos.items():
        roles = defaultdict(set)
        for rol, nom, per, etq, ced in us:
            roles[rol].add(ced)
        if roles["HV"] and roles["DI"] - roles["HV"]:
            det = "; ".join(sorted({f"{etq} de {nom} ({per})" for rol, nom, per, etq, ced in us}))
            alerta("ALTA", "Radicado cruzado entre HV y documentos de ingreso", reps[-1], None,
                   f"El radicado {rad} aparece como: {det}. Verificar qué contiene ese radicado.", cedula="", nombre="")

    # ---- 4. Empleador escrito de formas distintas (comparten una palabra distintiva)
    ultimos = {c: porper[[p for p in orden if p in porper][-1]] for c, porper in hist.items()}
    empresas = defaultdict(set)
    for porper in hist.values():
        for p in porper.values():
            if p["empresa"]:
                empresas[norm(p["empresa"])].add(p["nombre"])
    lista = sorted(empresas)
    for i, e1 in enumerate(lista):
        for e2 in lista[i + 1:]:
            t1 = {w for w in re.split(r"[^A-Z0-9]+", e1) if len(w) > 2} - NO_DISTINTIVAS
            t2 = {w for w in re.split(r"[^A-Z0-9]+", e2) if len(w) > 2} - NO_DISTINTIVAS
            com = t1 & t2
            if com:
                alerta("BAJA", "Mismo empleador escrito de dos formas", reps[-1], None,
                       f"«{e1}» ({len(empresas[e1])} personas) y «{e2}» ({len(empresas[e2])} personas) comparten "
                       f"«{', '.join(sorted(com))}». Si es la misma empresa, unificar la razón social.", cedula="", nombre="")

    # ---- 5. Empleadores: vinculación y ARL de sus trabajadores laborales
    emp = defaultdict(lambda: {"Laboral": 0, "OPS": 0, "Otro / sin tipo": 0, "arls": Counter(), "personas": []})
    for c, p in ultimos.items():
        e = emp[p["empresa"] or "(sin empleador)"]
        t = norm(p["tipo"])
        if _tipo_ops(t):
            e["OPS"] += 1
        elif "LABORAL" in t:
            e["Laboral"] += 1
            if p.get("arl"):
                e["arls"][p["arl"]] += 1
        else:
            e["Otro / sin tipo"] += 1
        e["personas"].append(p["nombre"])
    propios = {norm(reps[-1].get("contratista")), norm(reps[-1].get("interventor"))} - {""}
    filas_emp = []
    for nombre_e, e in sorted(emp.items(), key=lambda x: -(x[1]["Laboral"] + x[1]["OPS"] + x[1]["Otro / sin tipo"])):
        if len(e["arls"]) > 1:
            alerta("MEDIA", "Laborales del mismo empleador en ARL distintas", reps[-1], None,
                   f"{nombre_e}: " + ", ".join(f"{a} ({n})" for a, n in e["arls"].items())
                   + ". La ARL de los trabajadores dependientes la escoge el empleador; verificar.", cedula="", nombre="")
        filas_emp.append({"Empleador": nombre_e, "Laboral": e["Laboral"], "OPS": e["OPS"],
                          "Otro / sin tipo": e["Otro / sin tipo"],
                          "Total": e["Laboral"] + e["OPS"] + e["Otro / sin tipo"],
                          "ARL de sus laborales": ", ".join(f"{a} ({n})" for a, n in e["arls"].items()),
                          "Es el contratista / interventor del formato": "SÍ" if norm(nombre_e) in propios else "NO",
                          "Personas": ", ".join(sorted(e["personas"]))})

    # ---- tablas para las pestañas
    datos = []
    for clave, porper in hist.items():
        for per in orden:
            for p in _filas(porper.get(per)):
                fila = {"Clave": clave, "Cédula": p["cedula"], "Periodo": per, "Sección": p["seccion"]}
                for k, etq, _, _ in CAMPOS:
                    fila[etq] = mostrar(p, k)
                fila["Fecha retiro"] = mostrar(p, "fecha_retiro") if p.get("fecha_retiro") else _txt(p.get("fecha_retiro_txt"))
                fila["Examen egreso"] = mostrar(p, "apto_egreso")
                datos.append(fila)
    vinc = []
    for rep in reps:
        unicas = rep["_vigentes"]
        c = Counter("OPS" if _tipo_ops(p["tipo"]) else ("LABORAL" if "LABORAL" in norm(p["tipo"]) else "OTRO / SIN TIPO")
                    for p in unicas.values())
        vinc.append({"Periodo": rep["periodo"], "Laboral": c["LABORAL"], "OPS": c["OPS"],
                     "Otro / sin tipo": c["OTRO / SIN TIPO"], "Total personas": len(unicas)})
    return {"datos": pd.DataFrame(datos), "cambios": pd.DataFrame(cambios), "empleadores": pd.DataFrame(filas_emp),
            "vinculacion": pd.DataFrame(vinc)}
