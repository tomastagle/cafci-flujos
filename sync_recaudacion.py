# -*- coding: utf-8 -*-
"""
sync_recaudacion.py — recaudación tributaria directo de Hacienda (DNIAF), sin el rezago de datos.gob.ar.

datos.gob.ar (distribución 142.3) republica el cuadro mensual de la Dirección Nacional de Investigaciones y Análisis
Fiscal con unas semanas de demora. La DNIAF lo cuelga el primer día hábil del mes siguiente:
  https://www.argentina.gob.ar/economia/ingresospublicos/dniaf/recaudacion
    -> "Último: <mes> <año>"  (PDF de una hoja el día del dato; el Excel llega después)
    -> /economia/ingresospublicos/<año>-recaudacion-del-mes-y-tasas-de-variacion-informacion-de-prensa  (un archivo por mes)
Este script corre DESPUÉS de sync_indec.py y completa en macro/monitor_macro.json las series 142.3 con los meses que
Hacienda ya publicó y datos.gob.ar todavía no cargó. Lee el Excel y, si todavía no está, el PDF (mismo cuadro).
Nada cambia para quien lee el archivo (Argento, ficha macro, Presentador).

Control en cada corrida: cada publicación trae, además del mes, el mes anterior y el mismo mes del año anterior. Esas dos
columnas se comparan contra lo que ya está en el archivo, y se controlan las identidades del cuadro (IVA y Ganancias).
Si no coincide (cambió el formato), no se escribe nada y queda el aviso en meta.recaudacion_directa.fallos.

Uso:  python sync_recaudacion.py            # completa macro/monitor_macro.json
      python sync_recaudacion.py --check    # además imprime lo que hizo
Necesita openpyxl (Excel) y pypdf o pdfplumber (PDF).
"""
from __future__ import annotations
import os, io, re, json, time, argparse, unicodedata, urllib.request
from datetime import datetime, timezone

BASE = os.path.dirname(os.path.abspath(__file__))
ARCH = os.path.join(BASE, "macro", "monitor_macro.json")
HDR = {"User-Agent": "Mozilla/5.0 (monitor-argentina-sync)"}
SITIO = "https://www.argentina.gob.ar"
PORTADA = SITIO + "/economia/ingresospublicos/dniaf/recaudacion"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
DIST = "142.3"
TOL = 1.6          # millones de pesos: el PDF viene sin decimales y hay series que son suma de dos filas
MIN_IGUALES = 0.8  # proporción mínima de datos de control que tienen que coincidir (el resto son revisiones)

# Etiqueta del cuadro (normalizada) -> título de la serie 142.3. Las que empiezan con "_" son insumos de DERIVADAS.
FILAS = [
    (r"^ganancias$", "ganancias"),
    (r"^ganancias dgi", "ganancias_dgi"),
    (r"^ganancias dga", "ganancias_dga"),
    (r"^iva$", "iva"),
    (r"^iva dgi", "iva_dgi"),
    (r"^devoluciones", "devoluciones"),
    (r"^iva dga", "iva_dga"),
    (r"^reintegros", "reintegros"),
    (r"^internos copart", "internos_coparticipados"),
    (r"^otros copart", "otros_coparticipados"),
    (r"^derechos de exportacion", "derechos_exportacion"),
    (r"^derechos de importacion", "derechos_importacion_otros"),
    (r"^combustibles total", "total_combustibles"),
    (r"^bienes personales", "bienes_personales"),
    (r"^creditos y debitos", "creditos_debitos_cta_cte"),
    (r"^impuesto p\.? ?a\.? ?i\.? ?s", "impuesto_pais"),
    (r"^regularizacion de activos", "_regularizacion"),
    (r"^otros impuestos", "_otros_impuestos"),
    (r"^aportes personales", "aportes_personales"),
    (r"^contribuciones patronales", "contribuciones_patronales"),
    (r"^otros ingresos seguridad social", "otros_ingresos_seguridad_social"),
    (r"^otros sipa", "otros_sipa"),
    (r"^sistema seguridad social", "sistema_seguridad_social"),
    (r"^total recursos tributarios", "total_recursos_tributarios"),
]
# datos.gob.ar suma la regularización de activos dentro de "otros impuestos" y repite el total en una segunda serie
DERIVADAS = {
    "otros_impuestos": lambda v: v["_otros_impuestos"] + v.get("_regularizacion", 0.0),
    "total_con_capitalizacion_transitorios": lambda v: v["total_recursos_tributarios"],
}
MINIMAS = ["total_recursos_tributarios", "ganancias", "iva", "iva_dgi", "iva_dga", "derechos_exportacion",
           "creditos_debitos_cta_cte", "sistema_seguridad_social"]

LOG = []
def log(m):
    LOG.append(str(m)); print(m)


def get(url, tries=3):
    for i in range(tries):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=HDR), timeout=60) as r:
                return r.read()
        except Exception:
            if i == tries - 1:
                raise
            time.sleep(3 * (i + 1))


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    s = re.sub(r"\(\s*[\d\-]+\s*\)|#+", " ", s)   # llamadas a notas y signos: (2), (-), ##
    return re.sub(r"\s+", " ", s).strip(" .-")


def _sig(p, n):
    a, m = int(p[:4]), int(p[5:7]) + n
    return "%04d-%02d-01" % (a + (m - 1) // 12, (m - 1) % 12 + 1)


def _num(x):
    """Número del cuadro: float del Excel, o texto '4.537.330', '(10,8)', '83000'. None si no es un número."""
    if isinstance(x, bool) or x is None:
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip()
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()").strip()
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s) or re.fullmatch(r"-?\d+,\d+", s):
        s = s.replace(".", "").replace(",", ".")
    elif not re.fullmatch(r"-?\d+(\.\d+)?", s):
        return None
    v = float(s)
    return -v if neg else v


def links():
    """[(url, 'pdf'|'xlsx', texto del link)] de la portada de la DNIAF y de las páginas anuales de prensa. Excel primero."""
    out, vistos = [], set()
    html = get(PORTADA).decode("utf-8", "ignore")
    pags = [html]
    for path in sorted(set(re.findall(r'href="(?:https://www\.argentina\.gob\.ar)?(/economia/ingresospublicos/\d{4}-recaudacion-del-mes[^"#?]*)"', html)), reverse=True)[:2]:
        try:
            pags.append(get(SITIO + path).decode("utf-8", "ignore"))
        except Exception as e:
            log("pagina %s: fallo (%r)" % (path, e))
    for h in pags:
        for u, txt in re.findall(r'<a[^>]+href="([^"]+\.(?:xlsx|pdf))"[^>]*>(.*?)</a>', h, flags=re.I | re.S):
            u = u if u.startswith("http") else SITIO + u
            t = norm(re.sub(r"<[^>]+>", " ", txt))
            if "/sites/default/files/" not in u or u in vistos:
                continue
            if not (t.startswith("ultimo") or any(t.startswith(m) for m in MESES)):
                continue                                  # el Excel "Año 2026" tiene otro formato (meses en columnas)
            vistos.add(u); out.append((u, u.rsplit(".", 1)[1].lower(), t))
    out.sort(key=lambda x: x[1] != "xlsx")
    return out


def _filas_xlsx(b):
    import openpyxl
    ws = openpyxl.load_workbook(io.BytesIO(b), data_only=True, read_only=True).worksheets[0]
    cab, filas = [], []
    for r in ws.iter_rows(values_only=True):
        r = list(r)
        txt = [c for c in r if isinstance(c, str) and c.strip()]
        if len(cab) < 12 and txt:
            cab.append(" ".join(txt))
        if r and isinstance(r[0], str) and len(r) >= 8 and _num(r[1]) is not None:
            filas.append((r[0], [_num(c) for c in r[1:8]]))
    return " ".join(cab), filas


def _filas_pdf(b):
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(b)) as p:
            txt = "\n".join((pg.extract_text() or "") for pg in p.pages)
    except ImportError:
        import pypdf
        txt = "\n".join((pg.extract_text() or "") for pg in pypdf.PdfReader(io.BytesIO(b)).pages)
    lineas = txt.splitlines()
    filas = []
    for l in lineas:
        tk = l.split()
        if len(tk) < 8:
            continue
        vals = tk[-7:]
        if not all(_num(v) is not None or v in ("***", "-*-") for v in vals) or _num(vals[0]) is None:
            continue
        filas.append((" ".join(tk[:-7]), [_num(v) for v in vals]))
    return " ".join(lineas[:12]), filas


def leer(url, fmt):
    """(periodo 'AAAA-MM-01', {titulo: valor del mes}, {titulo: mes anterior}, {titulo: mismo mes del año anterior})."""
    cab, filas = (_filas_xlsx if fmt == "xlsx" else _filas_pdf)(get(url))
    m = re.search(r"recaudacion tributaria\.? (%s) de (\d{4})" % "|".join(MESES), norm(cab))
    if not m:
        raise RuntimeError("sin encabezado 'RECAUDACION TRIBUTARIA. <MES> DE <AÑO>'")
    periodo = "%s-%02d-01" % (m.group(2), MESES.index(m.group(1)) + 1)
    cols = [{}, {}, {}]                                   # mes, mes anterior, año anterior
    for et, v in filas:
        e = norm(et)
        for rx, t in FILAS:
            if re.search(rx, e) and t not in cols[0]:
                for c, j in zip(cols, (0, 3, 1)):
                    if v[j] is not None:
                        c[t] = v[j]
                break
    for c in cols:
        for t, f in DERIVADAS.items():
            try:
                c[t] = f(c)
            except KeyError:
                pass
    return (periodo,) + tuple({t: x for t, x in c.items() if not t.startswith("_")} for c in cols)


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--check", action="store_true"); ap.parse_args()
    obj = json.load(io.open(ARCH, encoding="utf-8"))
    ser = {s["t"]: s for s in obj.get("series", {}).values() if s.get("dist") == DIST}
    info = {"updatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%MZ"),
            "fuente": "Secretaria de Hacienda, DNIAF: recaudacion del mes (informacion de prensa)", "agregado": [], "validacion": None, "fallos": []}
    try:
        if "total_recursos_tributarios" not in ser:
            raise RuntimeError("monitor_macro.json no trae la distribucion 142.3: no hay contra que controlar")
        ult0 = ult = ser["total_recursos_tributarios"]["d"][-1][0]             # último mes de datos.gob.ar
        ls = links()
        if not ls:
            raise RuntimeError("no encontre archivos de recaudacion en la pagina de la DNIAF")
        # candidatos: el "Último" y los meses del año que vengan después de lo que ya está
        mes_ult = MESES[int(ult[5:7]) - 1]
        cand = [x for x in ls if x[2].startswith("ultimo") or (x[2].split()[0] in MESES and MESES.index(x[2].split()[0]) > MESES.index(mes_ult))]
        leidos = {}
        for u, fmt, t in cand:
            try:
                p, vals, ant, anio = leer(u, fmt)
            except Exception as e:
                log("archivo %s: fallo (%r)" % (u, e)); continue
            if p > ult and p not in leidos:                                   # el Excel va primero: gana sobre el PDF
                leidos[p] = (vals, ant, anio, u, fmt)
        log("Hacienda: %s | datos.gob.ar 142.3 hasta %s" % (", ".join("%s (%s)" % (p, leidos[p][4]) for p in sorted(leidos)) or "nada nuevo", ult))
        val = []
        for i, p in enumerate(sorted(leidos)):
            vals, ant, anio, u, fmt = leidos[p]
            if p != _sig(ult, 1):
                raise RuntimeError("falta un mes entre %s y %s" % (ult, p))
            falt = [t for t in MINIMAS if t not in vals]
            if falt:
                raise RuntimeError("%s: faltan %s (formato distinto)" % (p, ", ".join(falt)))
            # identidades del cuadro, por si una fila quedó corrida
            if abs(vals["ganancias_dgi"] + vals["ganancias_dga"] - vals["ganancias"]) > 3 \
                    or abs(vals["iva_dgi"] - vals.get("devoluciones", 0.0) + vals["iva_dga"] - vals["iva"]) > 3:
                raise RuntimeError("%s: no cierran las identidades del cuadro (Ganancias o IVA)" % p)
            # control: mes anterior y mismo mes del año anterior contra lo que ya está en el archivo
            n = ok = 0; malas = []
            for col, q in ((ant, _sig(p, -1)), (anio, _sig(p, -12))):
                for t, v in col.items():
                    ref = dict(ser[t]["d"]).get(q) if t in ser else None
                    if ref is None:
                        continue
                    n += 1
                    if abs(v - ref) <= TOL:
                        ok += 1
                    else:
                        malas.append("%s %s: Hacienda %.1f, archivo %.1f" % (t, q[:7], v, ref))
            tot_ref = dict(ser["total_recursos_tributarios"]["d"]).get(_sig(p, -1))
            tot_ok = tot_ref is not None and "total_recursos_tributarios" in ant and abs(ant["total_recursos_tributarios"] / tot_ref - 1) < 0.005
            val.append({"periodo": p, "datos": n, "iguales": ok, "distintos": malas[:8], "ok": bool(n >= 30 and ok >= MIN_IGUALES * n and tot_ok)})
            if not val[-1]["ok"]:
                raise RuntimeError("control de %s: %d de %d datos iguales; %s" % (p, ok, n, "; ".join(malas[:6]) or "pocos datos o total distinto"))
            log("control %s: %d de %d datos iguales a los ya cargados%s" % (p, ok, n, (" | revisados: " + "; ".join(malas[:4])) if malas else ""))
            k = 0
            for t, v in vals.items():
                if t in ser and ser[t]["d"] and ser[t]["d"][-1][0] == _sig(p, -1):
                    ser[t]["d"].append([p, round(v, 1)]); k += 1
            info["agregado"].append({"periodo": p, "series": k, "archivo": u, "formato": fmt, "total": vals["total_recursos_tributarios"],
                                     "total_ia_nominal_pct": round((vals["total_recursos_tributarios"] / anio["total_recursos_tributarios"] - 1) * 100, 1)
                                     if anio.get("total_recursos_tributarios") else None})
            log("%s agregado: %d series | total %.0f | %s" % (p, k, vals["total_recursos_tributarios"], u))
            ult = p
        info["validacion"] = val or None
        if info["agregado"]:
            d = obj["meta"].setdefault("distribuciones", {}).setdefault(DIST, {})
            d["ult"] = ult; d["ult_datos_gob_ar"] = ult0
            d["nota"] = (d.get("nota", "") + " | ultimo mes directo de Hacienda").strip(" |")
        else:
            log("sin meses nuevos: datos.gob.ar ya tiene lo que publico Hacienda")
    except Exception as e:
        info["fallos"].append(repr(e)); info["agregado"] = []; log("RECAUDACION DIRECTA: %r" % e)
        obj = json.load(io.open(ARCH, encoding="utf-8"))                       # ante cualquier falla, el archivo queda como estaba
    obj.setdefault("meta", {})["recaudacion_directa"] = info
    obj["meta"].setdefault("log", []).extend("recaudacion_directa: " + l for l in LOG)
    json.dump(obj, io.open(ARCH, "w", encoding="utf-8"), ensure_ascii=False)


if __name__ == "__main__":
    main()
