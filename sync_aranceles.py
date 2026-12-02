# -*- coding: utf-8 -*-
"""
sync_aranceles.py — por qué se mueve la recaudación de aranceles (derechos de importación) y de IVA aduanero.

Deja macro/aranceles.json, que Argento copia en bloques/FIS (clave comex) del Monitor Argentina y que lee el Presentador:

  1. Descomposición de la variación real interanual (acumulado del año y último mes) en tres efectos que se componen:
        recaudación real = importaciones en dólares  x  tipo de cambio real  x  tasa efectiva
     - importaciones en dólares: ICA del INDEC (76.3 de monitor_macro.json, CIF);
     - tipo de cambio real: A3500 promedio del mes (BCRA, id 5) sobre IPC nacional (148.3 + meta.ipc_provisorio);
     - tasa efectiva: recaudación (142.3: derechos_importacion_otros e iva_dga) sobre importaciones en pesos.
     Llega hasta el último mes con ICA. También guarda la tasa efectiva mes a mes.
  2. Apertura de la variación de la tasa efectiva de aranceles (acumulado del año contra igual período del anterior):
     - composición: importaciones por posición NCM y país de origen (comex.indec.gob.ar, archivos mensuales) valuadas al arancel
       NMF de 2023 por subpartida (macro/arancel_nmf_2023.json, Banco Mundial WITS / TRAINS), con cero para los orígenes con
       preferencia (Mercosur, Chile, CAN);
     - rebajas de alícuota: importaciones extrazona del año x (alícuota del mismo mes del año anterior − alícuota vigente),
       norma por norma. La lista es de CARGA MANUAL: macro/aranceles_medidas.json (armada para un año contra el anterior);
     - resto: lo que falta para llegar a la variación observada (híbridos y eléctricos a 0% con cupo, créditos del impuesto
       PAIS contra aranceles, acuerdo Mercosur-UE, otros regímenes). No se cuantifica.
     Si el INDEC no responde o la lista de medidas es de otro año, se conserva la apertura anterior (marcada con su período).

Uso:  python sync_aranceles.py [--check]      (después de sync_ica.py, sync_recaudacion.py y sync_ipc_prov.py)
"""
from __future__ import annotations
import os, io, re, csv, json, zipfile, argparse, collections, urllib.request
from datetime import datetime, timezone

BASE = os.path.dirname(os.path.abspath(__file__))
MACRO = os.path.join(BASE, "macro")
SAL = os.path.join(MACRO, "aranceles.json")
URL_IMPO = "https://comex.indec.gob.ar/files/zips/imports_%d_M.zip"
URL_BCRA = "https://api.bcra.gob.ar/estadisticas/v4.0/monetarias/5?desde=%s&hasta=%s&limit=3000&offset=%d"
UA = {"User-Agent": "Mozilla/5.0"}


def _json(nombre):
    return json.load(io.open(os.path.join(MACRO, nombre), encoding="utf-8"))


def _get(url, timeout=240):
    import ssl
    for ctx in (ssl.create_default_context(), ssl._create_unverified_context()):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=timeout, context=ctx) as r:
                return r.read()
        except urllib.error.URLError as e:
            if isinstance(getattr(e, "reason", None), ssl.SSLError):
                continue
            raise
    raise RuntimeError("no pude bajar " + url)


def _mas(m, k):
    a, n = int(m[:4]), int(m[5:7]) + k
    return "%04d-%02d" % (a + (n - 1) // 12, (n - 1) % 12 + 1)


def _serie(mm, dist, t):
    for s in mm["series"].values():
        if s.get("dist") == dist and s.get("t") == t:
            return {f[:7]: v for f, v in s["d"] if v is not None}
    raise KeyError("%s / %s" % (dist, t))


def _a3500(desde, hasta):
    out, off = [], 0
    while True:
        r = json.loads(_get(URL_BCRA % (desde, hasta, off), 60).decode("utf-8"))
        det = r["results"][0]["detalle"] if r.get("results") else []
        out += [(d["fecha"], d["valor"]) for d in det]
        if len(det) < 3000:
            break
        off += 3000
    g = collections.defaultdict(list)
    for f, v in out:
        g[f[:7]].append(v)
    return {m: sum(v) / len(v) for m, v in g.items()}


def _impo(anio):
    z = zipfile.ZipFile(io.BytesIO(_get(URL_IMPO % anio)))
    nom = next(x for x in z.namelist() if x.lower().startswith("impom") and x.lower().endswith(".csv"))
    r = csv.reader(io.StringIO(z.read(nom).decode("latin-1")), delimiter=";")
    next(r)
    return [(int(a[1]), a[2].strip(), a[3].strip(), float(a[8].replace(",", "."))) for a in r if len(a) >= 9]


def apertura(anio, n_max):
    cfg = _json("aranceles_medidas.json")
    if cfg["anio"] != anio:
        raise RuntimeError("aranceles_medidas.json está armado para %d contra %d: hay que rehacer los deltas" % (cfg["anio"], cfg["anio_base"]))
    t6 = _json("arancel_nmf_2023.json")["arancel"]
    g4, g2 = collections.defaultdict(list), collections.defaultdict(list)
    for p, v in t6.items():
        g4[p[:4]].append(v); g2[p[:2]].append(v)
    t4 = {k: sum(v) / len(v) for k, v in g4.items()}
    t2 = {k: sum(v) / len(v) for k, v in g2.items()}
    tau = lambda k: t6.get(k[:6], t4.get(k[:4], t2.get(k[:2], 0.0)))
    Z = set(cfg["origenes_sin_arancel"])
    r1, r0 = _impo(anio), _impo(anio - 1)
    n = min(n_max, max(m for m, _, _, _ in r1))
    r1 = [r for r in r1 if r[0] <= n]; r0 = [r for r in r0 if r[0] <= n]
    T1, T0 = sum(r[3] for r in r1), sum(r[3] for r in r0)
    teo = lambda rr, T: sum(c * tau(k) for _, k, po, c in rr if po not in Z) / T
    med = collections.OrderedDict()
    for m in cfg["medidas"]:
        ok = lambda k, m=m: any(k.startswith(p) for p in m["ncm"]) and not any(k.startswith(p) for p in m["excluye"])
        c = sum(cif * m["delta"][mes - 1] / 100.0 for mes, k, po, cif in r1 if po not in Z and ok(k))
        med[m["nombre"]] = med.get(m["nombre"], 0.0) + c
    tot = sum(med.values())
    ev = lambda rr: round(sum(c for _, k, po, c in rr if po not in Z and k[:6] in cfg["ev_ncm"]) / 1e6, 1)
    ez = lambda rr, T: round(100.0 * sum(c for _, _, po, c in rr if po not in Z) / T, 2)
    t1, t0 = teo(r1, T1), teo(r0, T0)
    return {"anio": anio, "n": n, "cif_usd_mm": [round(T0 / 1e6, 1), round(T1 / 1e6, 1)], "tasa_teorica": [round(t0, 4), round(t1, 4)],
            "comp_pp": round(t1 - t0, 4), "extrazona_pct": [ez(r0, T0), ez(r1, T1)],
            "medidas": [[k, round(v / 1e6, 2), round(100.0 * v / T1, 4)] for k, v in sorted(med.items(), key=lambda kv: -kv[1])],
            "reb_usd": round(tot / 1e6, 1), "reb_pp": round(100.0 * tot / T1, 4), "ev_usd_mm": [ev(r0), ev(r1)],
            "relevado": cfg["relevado"]}


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--check", action="store_true"); a = ap.parse_args()
    mmj = _json("monitor_macro.json")
    rec = {"dim": _serie(mmj, "142.3", "derechos_importacion_otros"), "iva": _serie(mmj, "142.3", "iva_dga")}
    impo = _serie(mmj, "76.3", "ica_total_general")
    ipc = _serie(mmj, "148.3", "ipc_nivel_general_nacional")
    for e in ((mmj.get("meta") or {}).get("ipc_provisorio") or {}).get("meses") or []:
        q = e["periodo"][:7]
        if q not in ipc and _mas(q, -1) in ipc and e.get("mm_pct") is not None:
            ipc[q] = ipc[_mas(q, -1)] * (1 + e["mm_pct"] / 100.0)
    ult = max(m for m in impo if all(m in d for d in (rec["dim"], rec["iva"], ipc)))
    anio, n = int(ult[:4]), int(ult[5:7])
    tc = _a3500("%d-01-01" % (anio - 4), "%d-12-31" % anio)
    if ult not in tc:
        raise RuntimeError("sin A3500 de %s" % ult)

    def efectos(d, ms1):
        ms0 = [_mas(m, -12) for m in ms1]
        if not all(m in d and m in impo and m in tc and m in ipc for m in ms1 + ms0):
            return None
        real = lambda ms: sum(d[m] / ipc[m] for m in ms)
        usd = lambda ms: sum(impo[m] for m in ms)
        base = lambda ms: sum(impo[m] * tc[m] / ipc[m] for m in ms)
        te = lambda ms: 100.0 * sum(d[m] for m in ms) / sum(impo[m] * tc[m] for m in ms)
        r, q, b = real(ms1) / real(ms0), usd(ms1) / usd(ms0), base(ms1) / base(ms0)
        return {"tot": round(100 * (r - 1), 2), "q": round(100 * (q - 1), 2), "tcr": round(100 * (b / q - 1), 2),
                "tasa": round(100 * (r / b - 1), 2), "te0": round(te(ms0), 3), "te1": round(te(ms1), 3)}

    ytd = ["%04d-%02d" % (anio, i) for i in range(1, n + 1)]
    out = {"generado": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%MZ"), "periodo": ult, "anio": anio, "n": n,
           "acum": {k: efectos(d, ytd) for k, d in rec.items()}, "mes": {k: efectos(d, [ult]) for k, d in rec.items()}}
    ms = [m for m in sorted(impo) if m <= ult and all(m in d for d in (rec["dim"], rec["iva"], tc))][-36:]
    te_m = lambda d: [round(100.0 * d[m] / (impo[m] * tc[m]), 3) for m in ms]
    te_12 = lambda d: [round(100.0 * sum(d[_mas(m, -j)] for j in range(12)) / sum(impo[_mas(m, -j)] * tc[_mas(m, -j)] for j in range(12)), 3)
                       if all(_mas(m, -j) in d and _mas(m, -j) in impo and _mas(m, -j) in tc for j in range(12)) else None for m in ms]
    out["serie"] = {"meses": ms, "te_dim": te_m(rec["dim"]), "te_iva": te_m(rec["iva"]), "te_dim_12m": te_12(rec["dim"]), "te_iva_12m": te_12(rec["iva"])}
    prev = {}
    try:
        prev = json.load(io.open(SAL, encoding="utf-8"))
    except Exception:
        pass
    try:
        ar = apertura(anio, n)
        dte = out["acum"]["dim"]["te1"] - out["acum"]["dim"]["te0"] if ar["n"] == n else None
        if dte is not None:
            ar["dte"] = round(dte, 4)
            ar["resto_pp"] = round(dte + ar["reb_pp"] - ar["comp_pp"], 4)
        else:               # el INDEC todavía no cargó el mes en la base por posición: la apertura queda con su propio período
            print("aranceles: la base por posición llega a %02d y el ICA a %02d; la apertura queda sin total hasta que se alineen" % (ar["n"], n))
        out["aran"] = ar
    except Exception as e:
        print("aranceles: sin apertura nueva (%r); conservo la anterior" % (e,))
        if prev.get("aran"):
            out["aran"] = prev["aran"]
    out["fuentes"] = "ARCA (DNIAF), INDEC (ICA y base de comercio exterior por posición), BCRA (A3500), Banco Mundial (WITS, arancel NMF 2023) y Boletín Oficial."
    if a.check:
        A = out["acum"]["dim"]
        comp = (1 + A["q"] / 100) * (1 + A["tcr"] / 100) * (1 + A["tasa"] / 100) - 1
        assert abs(100 * comp - A["tot"]) < 0.05, "los tres efectos no componen el total"
        assert 2 < A["te1"] < 15 and 10 < out["acum"]["iva"]["te1"] < 30, "tasa efectiva fuera de rango"
    json.dump(out, io.open(SAL, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print("aranceles: %s | aranceles %+.1f%% real (q %+.1f, tcr %+.1f, tasa %+.1f) | rebajas %s pp" % (
        ult, out["acum"]["dim"]["tot"], out["acum"]["dim"]["q"], out["acum"]["dim"]["tcr"], out["acum"]["dim"]["tasa"],
        (out.get("aran") or {}).get("reb_pp")))


if __name__ == "__main__":
    main()
