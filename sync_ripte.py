# -*- coding: utf-8 -*-
"""
sync_ripte.py — RIPTE para el bloque E (salarios) de la solapa "Empleo y Social" del Monitor Argentina.

RIPTE = Remuneración Imponible Promedio de los Trabajadores Estables (Subsecretaría de Seguridad Social): remuneración
promedio sujeta a aportes al SIPA de los trabajadores en relación de dependencia declarados en forma continua durante
los últimos 13 meses, sector privado y sector público con caja transferida. Solo conceptos remunerativos y hasta el
tope imponible. Se publica hasta 45 días después del mes.

Dos fuentes públicas, ninguna carga manual:
  1. Página oficial (argentina.gob.ar/trabajo/seguridadsocial/ripte): tabla con los últimos ~22 meses. Es la que manda:
     tiene el dato el día que sale.
  2. datos.gob.ar, serie 158.1_REPTE_0_0_5: historia desde jul-1994, con dos o tres meses más de rezago.
Control: los meses que están en las dos fuentes tienen que coincidir (tolerancia 0,05%) y la variación mensual que
informa la página tiene que coincidir con la calculada (tolerancia 0,1 pp). Si la página falla, sale solo la historia y
se anota en meta.fallos; si falla la historia y hay un ripte.json anterior, se extiende ese.

Desde el 17-dic-2026 suma dos series de datos.gob.ar, en el mismo archivo:
  smvm: salario mínimo, vital y móvil (57.1, Secretaría de Trabajo). Trae también los meses futuros ya fijados.
  hab:  haber mínimo jubilatorio (58.1, ANSES), sin bonos. La fuente llega con uno o dos meses de rezago; la página
        completa los meses que faltan con la fórmula de movilidad (IPC de dos meses antes) y los marca como estimados.
Si una de las dos falla, se conserva la del ripte.json anterior y se anota en meta.fallos.

Deja macro/ripte.json = {"meta": {...}, "patch": {fetched, ult, src, m: [meses "AAAA-MM" desde 2012-01], v: [$ por mes],
                                                   smvm: {m, v, src}, hab: {m, v, src}}}
"patch" es la constante RIP de la página (data/b_RIP.json con armar_datos.py bloque RIP).

Uso:  python sync_ripte.py [--check]
"""
from __future__ import annotations
import os, io, re, json, time, argparse, urllib.request
from datetime import datetime, timezone

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "macro")
os.makedirs(OUT, exist_ok=True)
HDR = {"User-Agent": "Mozilla/5.0 (monitor-argentina-sync)"}
PAGINA = "https://www.argentina.gob.ar/trabajo/seguridadsocial/ripte"
SERIE = "158.1_REPTE_0_0_5"
EXTRA = {"smvm": ("57.1_SMVMM_0_M_34", "Secretaría de Trabajo, salario mínimo, vital y móvil (datos.gob.ar 57.1)"),
         "hab": ("58.1_MP_0_M_13", "ANSES, haber mínimo jubilatorio sin bonos (datos.gob.ar 58.1)")}
API = "https://apis.datos.gob.ar/series/api/series/?ids=%s&format=json&limit=1000&start=%d"
DESDE = "2012-01"
MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7, "agosto": 8,
         "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}
LOG, FALLOS = [], []


def log(m):
    LOG.append(str(m)); print(m)


def http(url, tries=4):
    for i in range(tries):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=HDR), timeout=90) as r:
                return r.read().decode("utf-8", "replace")
        except Exception:
            if i == tries - 1:
                raise
            time.sleep(3 * (i + 1))


def num(t):
    """'$ 2.075.243,68' -> 2075243.68 ; '2,6%' -> 2.6"""
    t = re.sub(r"[^\d,.\-]", "", t)
    return float(t.replace(".", "").replace(",", "."))


def historia(serie=SERIE):
    d, start = {}, 0
    while True:
        j = json.loads(http(API % (serie, start)))
        rows = j.get("data") or []
        for f, v in rows:
            if v is not None:
                d[f[:7]] = float(v)
        start += len(rows)
        if len(rows) < 1000:
            break
    if len(d) < 300:
        raise ValueError("historia corta: %d meses" % len(d))
    return d


def pagina():
    """Devuelve {mes: (monto, variación mensual informada)} de la tabla de la página oficial."""
    h = http(PAGINA)
    out = {}
    for fila in re.findall(r"<tr[^>]*>([\s\S]*?)</tr>", h):
        c = [re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", x)).strip() for x in re.findall(r"<t[dh][^>]*>([\s\S]*?)</t[dh]>", fila)]
        if len(c) < 3:
            continue
        mm = re.match(r"([A-Za-zñÑ]+)\s*/\s*(\d{4})$", c[0])
        if not mm or mm.group(1).lower() not in MESES or "$" not in c[1]:
            continue
        mes = "%s-%02d" % (mm.group(2), MESES[mm.group(1).lower()])
        try:
            out[mes] = (num(c[1]), num(c[2]) if "%" in c[2] else None)
        except ValueError:
            continue
    if len(out) < 6:
        raise ValueError("tabla de la página: %d filas" % len(out))
    return out


def consecutivos(ms):
    for a, b in zip(ms, ms[1:]):
        ya, ma = int(a[:4]), int(a[5:])
        if b != "%d-%02d" % (ya + (ma == 12), ma % 12 + 1):
            return False
    return True


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--check", action="store_true"); a = ap.parse_args()
    p_out = os.path.join(OUT, "ripte.json")
    prev, pp = {}, {}
    if os.path.exists(p_out):
        try:
            pp = json.load(io.open(p_out, encoding="utf-8"))["patch"]; prev = dict(zip(pp["m"], pp["v"]))
        except Exception:
            prev, pp = {}, {}
    d = {}
    try:
        d = historia(); log("datos.gob.ar %s: %d meses, último %s" % (SERIE, len(d), max(d)))
    except Exception as e:
        log("datos.gob.ar: fallo (%r)" % e); FALLOS.append("historia datos.gob.ar")
        d = dict(prev)
    via = "datos.gob.ar"
    try:
        pg = pagina(); ms = sorted(pg); log("página oficial: %d meses, %s a %s" % (len(pg), ms[0], ms[-1]))
        dif = [(k, d[k], pg[k][0]) for k in ms if k in d and abs(d[k] / pg[k][0] - 1) > 5e-4]
        if dif:
            log("  difieren de datos.gob.ar (manda la página): %s" % dif[:6])
        solap = sum(1 for k in ms if k in d)
        if not solap:
            raise ValueError("la página no solapa con la historia")
        if len(dif) > max(2, solap // 4):
            raise ValueError("demasiadas diferencias con la historia: %d de %d" % (len(dif), solap))
        for k in ms:
            d[k] = pg[k][0]
        malas = []
        for k in ms[1:]:
            ant = "%d-%02d" % (int(k[:4]) - (k[5:] == "01"), (int(k[5:]) - 2) % 12 + 1)
            if pg[k][1] is not None and ant in d and abs((d[k] / d[ant] - 1) * 100 - pg[k][1]) > 0.1:
                malas.append((k, round((d[k] / d[ant] - 1) * 100, 2), pg[k][1]))
        if malas:
            log("  variación mensual informada distinta de la calculada: %s" % malas); FALLOS.append("variación mensual página: %s" % malas[:3])
        via = "página oficial"
    except Exception as e:
        log("página oficial: fallo (%r)" % e); FALLOS.append("página oficial RIPTE")
    ms = sorted(k for k in d if k >= DESDE)
    if len(ms) < 60 or not consecutivos(ms) or min(d[k] for k in ms) <= 0:
        log("serie inválida (corta, con huecos o no positiva): no se escribe"); raise SystemExit(1)
    if prev and max(prev) > ms[-1]:
        log("la serie nueva llega a %s y la anterior a %s: no se escribe" % (ms[-1], max(prev))); raise SystemExit(1)
    hoy = datetime.now(timezone.utc)
    patch = {"fetched": hoy.strftime("%Y-%m-%d"), "ult": ms[-1], "via": via,
             "src": "Subsecretaría de Seguridad Social, RIPTE (página oficial y datos.gob.ar %s)" % SERIE,
             "m": ms, "v": [round(d[k], 2) for k in ms]}
    fechas = {"ripte": ms[-1]}
    for k, (sid, src) in EXTRA.items():
        try:
            e = historia(sid); em = sorted(x for x in e if x >= DESDE)
            if len(em) < 60 or not consecutivos(em) or min(e[x] for x in em) <= 0:
                raise ValueError("serie corta, con huecos o no positiva")
            if pp.get(k) and pp[k]["m"][-1] > em[-1]:
                raise ValueError("llega a %s y la anterior a %s" % (em[-1], pp[k]["m"][-1]))
            patch[k] = {"m": em, "v": [round(e[x], 2) for x in em], "src": src}
            log("datos.gob.ar %s (%s): %d meses, último %s" % (sid, k, len(em), em[-1]))
        except Exception as ex:
            log("%s: fallo (%r)" % (k, ex)); FALLOS.append("%s datos.gob.ar" % k)
            if pp.get(k):
                patch[k] = pp[k]
        if k in patch:
            fechas[k] = patch[k]["m"][-1]
    obj = {"meta": {"updatedAt": hoy.strftime("%Y-%m-%dT%H:%MZ"), "by": "sync_ripte.py", "fecha": fechas, "via": via,
                    "fallos": FALLOS, "log": LOG}, "patch": patch}
    json.dump(obj, io.open(p_out, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    log("ripte.json -> %s | %d meses | fallos: %s" % (p_out, len(ms), FALLOS or "ninguno"))
    if a.check:
        for k in ms[-4:]:
            i = ms.index(k)
            print("  %s  $ %12.2f  m/m %+5.1f%%  i.a. %+5.1f%%" % (k, d[k], (d[k] / d[ms[i - 1]] - 1) * 100, (d[k] / d[ms[i - 12]] - 1) * 100))
        for k in EXTRA:
            if k in patch:
                print("  %s: %s" % (k, "  ".join("%s %.0f" % x for x in list(zip(patch[k]["m"], patch[k]["v"]))[-4:])))


if __name__ == "__main__":
    main()
