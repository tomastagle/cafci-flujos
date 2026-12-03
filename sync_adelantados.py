# -*- coding: utf-8 -*-
"""
sync_adelantados.py — cuadro de indicadores adelantados de actividad: variación interanual mes a mes de cada indicador.

Deja macro/adelantados.json, que leen el Presentador (lámina "actividad_indicadores") y el Monitor Argentina:

  {"meta": {...}, "grupos": ["Actividad", ...],
   "filas": [{"id", "grupo", "n", "sub", "fuente", "url": link a la fuente, "cab": bool, "real": bool, "ult": "AAAA-MM",
              "v": {"AAAA-MM": variación interanual en %}, "prov": [meses deflactados con IPC provisorio]}]}

Qué entra y de dónde sale (todo público y automático; nada depende de una carga manual):
  - De los JSON que ya arma este repo (macro/indec_api, monitor_macro, monitor_mon): EMAE y sectores, IPI, ISAC, salarios, gasto
    del SPN base caja, ICA, recaudación y préstamos en pesos.
  - DNRPA: inscripciones iniciales de automotores y de motovehículos (total país, por mes).
  - Comex Stat (Ministerio de Desarrollo, Industria y Comercio de Brasil): exportaciones e importaciones de Brasil con Argentina.
  - datos.gob.ar: ventas a precios constantes en supermercados, mayoristas y centros de compras del INDEC (455.1, 456.1, 458.1),
    despachos de cemento al mercado interno (38.3), demanda eléctrica de CAMMESA (367.3) y confianza del consumidor de la UTDT
    (380.3).
  - BCRA: circulante en poder del público (id 17) para el M2 privado.
Las series en pesos se deflactan por el IPC nacional; los meses sin IPC oficial usan meta.ipc_provisorio y quedan en "prov".
Solo meses calendario cerrados. Una fuente que falla deja su fila afuera y queda anotada en meta.fallos: no frena a las demás.

No entran (sin fuente automática): ventas minoristas pymes (CAME), escrituras (Colegios de Escribanos), ventas de maquinaria
agrícola (INDEC, informe trimestral) e indicadores de consultoras privadas.

Uso:  python sync_adelantados.py [--check]      (después de sync_ipc_prov.py; solo biblioteca estándar)
"""
from __future__ import annotations
import os, io, re, ssl, json, argparse, urllib.request, urllib.parse
from datetime import datetime, timezone, date

BASE = os.path.dirname(os.path.abspath(__file__))
MACRO = os.path.join(BASE, "macro")
SALIDA = os.path.join(MACRO, "adelantados.json")
REPO = "https://raw.githubusercontent.com/tomastagle/cafci-flujos/main/macro/%s.json"
DESDE = "2023-01"                     # primer mes que se baja (la variación interanual arranca doce meses después)
GRUPOS = ["Actividad", "Consumo privado", "Gasto público", "Inversión", "Sector externo", "Recaudación", "Monetario"]
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
# Link a la fuente de cada fila (campo "url"): la serie exacta en el explorador de datos.gob.ar cuando el dato sale de ahí,
# y la página del organismo en el resto. El último mes de fiscal, recaudación e ICA llega directo de Hacienda y del INDEC,
# así que el explorador puede mostrarlo unos días después.
_DG = "https://datos.gob.ar/series/api/series/?ids="
_INDEC = "https://www.indec.gob.ar/indec/web/Nivel4-Tema-"
_BCRA = "https://www.bcra.gob.ar/PublicacionesEstadisticas/Principales_variables.asp"
_DNRPA = "https://www.dnrpa.gov.ar/portal_dnrpa/estadisticas/rrss_tramites/tram_prov.php?origen=portal_dnrpa&tipo_consulta=inscripciones"
_BRASIL = "https://comexstat.mdic.gov.br/pt/geral"
URLS = {"emae": _INDEC + "3-9-48", "emae_A": _INDEC + "3-9-48", "emae_C": _INDEC + "3-9-48", "emae_G": _INDEC + "3-9-48",
        "ipi": _INDEC + "3-6-14", "salarios": _INDEC + "4-31-61",
        "isac": _DG + "33.2_ISAC_NIVELRAL_0_M_18_63", "cemento": _DG + "38.3_CEM_1994_M_7",
        "demanda_elec": _DG + "367.3_DEMANDA_TOTAL__13", "demanda_res": _DG + "367.3_DEMANDA_REIAL__19",
        "super": _DG + "455.1_VENTAS_PRENAL_0_M_34_10", "mayoristas": _DG + "456.1_VENTAS_PRENAL_0_M_34_85",
        "shoppings": _DG + "458.1_VENTAS_TOTNAL_0_M_42_19", "icc": _DG + "380.3_ICC_NACIONNAL_0_T_12",
        "autos": _DNRPA, "motos": _DNRPA, "brasil_expo": _BRASIL, "brasil_impo": _BRASIL,
        "gasto": _DG + "379.9_ING_ANTES_017__26_83,379.9_SUPERAVIT_017__23_94", "prestaciones": _DG + "379.9_GTOS_CORR_017__35_92",
        "transf_priv": _DG + "379.9_GTOS_CORR_017_3_0_M_50_79", "gasto_capital": _DG + "379.9_GTOS_CAP_2017__13_60",
        "impo_bk": _DG + "74.3_IIBCA_0_M_32", "impo_piezas": _DG + "74.3_IIPABC_0_M_50",
        "expo": _DG + "74.3_IET_0_M_16", "impo": _DG + "74.3_IIT_0_M_25",
        "rec_total": _DG + "142.3_TOTAL_2001_M_26", "rec_iva": _DG + "142.3_IVA_2001_M_3", "rec_cred_deb": _DG + "142.3_CREDI_2001_M_24",
        "rec_ganancias": _DG + "142.3_GANAN_2001_M_9", "rec_dex": _DG + "142.3_DEREC_2001_M_20", "rec_seg_soc": _DG + "142.3_SISTE_2001_M_24",
        "credito": _BCRA, "m2_priv": _BCRA}
_NV = ssl._create_unverified_context()
FALLOS = []


# ------------------------------------------------------------------ utilidades
def _req(url, data=None, hdr=None, crudo=False, timeout=60):
    h = {"User-Agent": "Mozilla/5.0"}
    h.update(hdr or {})
    for ctx in (None, _NV):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, data=data, headers=h), timeout=timeout, context=ctx) as r:
                b = r.read()
                return b if crudo else b.decode("utf-8", "replace")
        except (ssl.SSLError, urllib.error.URLError) as e:
            if ctx is None and (isinstance(e, ssl.SSLError) or isinstance(getattr(e, "reason", None), ssl.SSLError)):
                continue
            raise


def _macro(nombre):
    f = os.path.join(MACRO, nombre + ".json")
    if os.path.exists(f):
        return json.load(io.open(f, encoding="utf-8"))
    return json.loads(_req(REPO % nombre))


def _mas(m, k):
    a, mo = int(m[:4]), int(m[5:7]) + k
    return "%04d-%02d" % (a + (mo - 1) // 12, (mo - 1) % 12 + 1)


def _ia(d, defl=None):
    """{mes: nivel} -> {mes: variación interanual %}; en términos reales si se pasa el deflactor."""
    out = {}
    for m, v in d.items():
        m0 = _mas(m, -12)
        if m0 not in d or not d[m0] or v is None:
            continue
        r = v / d[m0]
        if defl is not None:
            if m not in defl or m0 not in defl:
                continue
            r *= defl[m0] / defl[m]
        out[m] = round(100.0 * (r - 1), 2)
    return out


def _d(s, tope):
    return {f[:7]: v for f, v in s["d"] if v is not None and DESDE <= f[:7] <= tope}


def _datos_gob(sid, tope):
    j = json.loads(_req("https://apis.datos.gob.ar/series/api/series/?ids=%s&start_date=%s-01&limit=1000&format=json" % (sid, DESDE)))
    return {f[:7]: v for f, v in j["data"] if v is not None and f[:7] <= tope}


# ------------------------------------------------------------------ fuentes directas
def _dnrpa(tipo, tope):
    """DNRPA: inscripciones iniciales por mes, total país. tipo 'A' automotores, 'M' motovehículos."""
    d = {}
    for anio in range(int(DESDE[:4]), int(tope[:4]) + 1):
        cuerpo = urllib.parse.urlencode({"anio": str(anio), "codigo_tipo": tipo, "operacion": "1", "origen": "portal_dnrpa",
                                         "tipo_consulta": "inscripciones", "boton": "Aceptar"}).encode()
        h = _req("https://www.dnrpa.gov.ar/portal_dnrpa/estadisticas/rrss_tramites/tram_prov.php", cuerpo)
        t = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", h))
        i = t.rfind("TOTAL ")
        nums = re.findall(r"\d[\d.]*", t[i + 6:i + 400])[:13] if i >= 0 else []
        if len(nums) < 13:
            raise ValueError("DNRPA %s %d: no encuentro la fila TOTAL" % (tipo, anio))
        vals = [int(x.replace(".", "")) for x in nums]
        if sum(vals[:12]) != vals[12]:
            raise ValueError("DNRPA %s %d: los meses no suman el total" % (tipo, anio))
        for k, v in enumerate(vals[:12]):
            m = "%04d-%02d" % (anio, k + 1)
            if v > 0 and m <= tope:
                d[m] = v
    return d


def _brasil(flujo, tope):
    """Comex Stat: comercio de Brasil con Argentina, FOB en dólares por mes. flujo 'export' o 'import' (visto desde Brasil)."""
    d = {}
    for anio in range(int(DESDE[:4]), int(tope[:4]) + 1):      # de a un año: con un rango de varios años la API recorta los meses
        hasta = tope if anio == int(tope[:4]) else "%d-12" % anio
        cuerpo = json.dumps({"flow": flujo, "monthDetail": True, "period": {"from": "%d-01" % anio, "to": hasta},
                             "filters": [{"filter": "country", "values": ["063"]}], "details": ["country"], "metrics": ["metricFOB"]}).encode()
        j = json.loads(_req("https://api-comexstat.mdic.gov.br/general", cuerpo, {"Content-Type": "application/json"}))
        d.update({"%s-%s" % (x["year"], x["monthNumber"]): float(x["metricFOB"]) for x in j["data"]["list"]})
    if len(d) < 13:
        raise ValueError("Comex Stat %s: %d meses" % (flujo, len(d)))
    return d


def _bcra_mensual(idv, tope):
    """Promedio mensual de una serie diaria del BCRA."""
    acum = {}
    j = json.loads(_req("https://api.bcra.gob.ar/estadisticas/v4.0/monetarias/%d?desde=%s-01&hasta=%s&limit=3000"
                        % (idv, DESDE, date.today().isoformat())))
    for x in j["results"][0]["detalle"]:
        acum.setdefault(x["fecha"][:7], []).append(x["valor"])
    return {m: sum(v) / len(v) for m, v in acum.items() if m <= tope}


# ------------------------------------------------------------------ armado
def build(hoy=None):
    hoy = hoy or date.today()
    tope = _mas(hoy.strftime("%Y-%m"), -1)                  # último mes calendario cerrado
    filas = []
    api = _macro("indec_api")["series"]
    mmj = _macro("monitor_macro")
    mm = mmj["series"]

    def por_t(dist):
        return {s["t"]: _d(s, tope) for s in mm.values() if s.get("dist") == dist}

    # IPC nacional, extendido con el provisorio
    ipc = _d(api["ipc|Nacional|0|Indice"], tope)
    prov = set()
    for x in (mmj.get("meta", {}).get("ipc_provisorio") or {}).get("meses", []):
        m, m0 = x["periodo"], _mas(x["periodo"], -1)
        if m not in ipc and m0 in ipc and m <= tope:
            ipc[m] = ipc[m0] * (1 + x["mm_pct"] / 100.0)
            if x.get("provisorio", True):
                prov.add(m)

    def fila(fid, grupo, nombre, sub, fuente, serie, real=False, cab=False):
        """serie: {mes: nivel} o una función que lo devuelve (para que una fuente caída no frene al resto)."""
        try:
            d = serie() if callable(serie) else serie
            v = _ia(d, ipc if real else None)
            if not v:
                raise ValueError("sin variación interanual")
            filas.append({"id": fid, "grupo": grupo, "n": nombre, "sub": sub, "fuente": fuente, "cab": cab, "real": real, "url": URLS.get(fid),
                          "ult": max(v), "v": dict(sorted(v.items())), "prov": sorted(m for m in v if real and m in prov)})
        except Exception as e:
            FALLOS.append("%s: %r" % (fid, e))
            print("adelantados: sin %s (%r)" % (fid, e))

    G = "Actividad"
    fila("emae", G, "Actividad", "EMAE", "INDEC", _d(api["emae|0|Índice serie original"], tope), cab=True)
    fila("ipi", G, "Industria", "IPI manufacturero", "INDEC", _d(api["ipi|D|Serie original|Índice"], tope))
    fila("isac", G, "Construcción", "ISAC", "INDEC", lambda: por_t("33.2")["isac_nivel_general"])
    fila("cemento", G, "Despachos de cemento", "mercado interno, toneladas", "AFCP", lambda: _datos_gob("38.3_CEM_1994_M_7", tope))
    for letra, nom, sub in (("A", "Agro", "EMAE"), ("C", "Petróleo y minería", "EMAE"), ("G", "Comercio", "EMAE")):
        fila("emae_" + letra, G, nom, sub, "INDEC", lambda letra=letra: _d(api["emae_sec|%s|idx" % letra], tope))
    fila("demanda_elec", G, "Demanda eléctrica total", "GWh", "CAMMESA", lambda: _datos_gob("367.3_DEMANDA_TOTAL__13", tope))

    G = "Consumo privado"
    fila("super", G, "Ventas en supermercados", "precios constantes", "INDEC", lambda: _datos_gob("455.1_VENTAS_PRENAL_0_M_34_10", tope), cab=True)
    fila("mayoristas", G, "Ventas en mayoristas", "precios constantes", "INDEC", lambda: _datos_gob("456.1_VENTAS_PRENAL_0_M_34_85", tope))
    fila("shoppings", G, "Ventas en centros de compras", "precios constantes", "INDEC", lambda: _datos_gob("458.1_VENTAS_TOTNAL_0_M_42_19", tope))
    fila("autos", G, "Patentamiento de autos", "unidades", "DNRPA", lambda: _dnrpa("A", tope))
    fila("motos", G, "Patentamiento de motos", "unidades", "DNRPA", lambda: _dnrpa("M", tope))
    fila("demanda_res", G, "Demanda eléctrica residencial", "GWh", "CAMMESA", lambda: _datos_gob("367.3_DEMANDA_REIAL__19", tope))
    fila("icc", G, "Confianza del consumidor", "índice nacional", "UTDT", lambda: _datos_gob("380.3_ICC_NACIONNAL_0_T_12", tope))
    fila("salarios", G, "Salarios registrados", "real", "INDEC", lambda: _d(api["salarios|100|Indice"], tope), real=True)

    G = "Gasto público"
    fis = por_t("379.9")

    def gasto_primario():
        ing, prim = fis["ing_antes_figurativos_2017"], fis["superavit_primario_2017"]
        return {m: ing[m] - prim[m] for m in ing if m in prim}

    fila("gasto", G, "Gasto primario", "real", "Hacienda", gasto_primario, real=True, cab=True)
    fila("prestaciones", G, "Prestaciones sociales", "real", "Hacienda", lambda: fis["gtos_corr_prestaciones_seg_soc_2017"], real=True)
    fila("transf_priv", G, "Transferencias al sector privado", "real, incluye subsidios", "Hacienda",
         lambda: fis["gtos_corr_transf_corr_sec_priv_total_sec_priv_2017"], real=True)
    fila("gasto_capital", G, "Gasto de capital", "real", "Hacienda", lambda: fis["gtos_cap_2017"], real=True)

    G = "Inversión"
    ica = por_t("74.3")
    fila("impo_bk", G, "Importaciones de bienes de capital", "dólares", "INDEC", lambda: ica["ica_importaciones_bienes_capital"], cab=True)
    fila("impo_piezas", G, "Importaciones de piezas y accesorios", "dólares", "INDEC",
         lambda: ica["ica_importaciones_piezas_accesorios_bienes_capital"])

    G = "Sector externo"
    fila("expo", G, "Exportaciones", "dólares", "INDEC", lambda: ica["ica_expo_totales"], cab=True)
    fila("impo", G, "Importaciones", "dólares", "INDEC", lambda: ica["ica_importaciones_totales"], cab=True)
    fila("brasil_expo", G, "Ventas de Brasil a Argentina", "dólares", "Comex Stat", lambda: _brasil("export", tope))
    fila("brasil_impo", G, "Compras de Brasil a Argentina", "dólares", "Comex Stat", lambda: _brasil("import", tope))

    G = "Recaudación"
    rec = por_t("142.3")
    for fid, nom, t, cab in (("rec_total", "Recaudación total", "total_recursos_tributarios", True), ("rec_iva", "IVA", "iva", False),
                             ("rec_cred_deb", "Créditos y débitos", "creditos_debitos_cta_cte", False),
                             ("rec_ganancias", "Ganancias", "ganancias", False),
                             ("rec_dex", "Derechos de exportación", "derechos_exportacion", False),
                             ("rec_seg_soc", "Seguridad social", "sistema_seguridad_social", False)):
        fila(fid, G, nom, "real", "ARCA", lambda t=t: rec[t], real=True, cab=cab)

    G = "Monetario"
    mon = {}
    try:
        p = _macro("monitor_mon")["patch"]
        mon = {k: {m: v for m, v in zip(p["months"], s) if v is not None and DESDE <= m <= tope} for k, s in p["M"].items()}
    except Exception as e:
        FALLOS.append("monitor_mon: %r" % e)
    fila("credito", G, "Crédito al sector privado", "pesos, real", "BCRA", lambda: mon["117"], real=True, cab=True)

    def m2_privado():
        circ = _bcra_mensual(17, tope)
        return {m: circ[m] + mon["94"][m] + mon["95"][m] for m in circ if m in mon["94"] and m in mon["95"]}

    fila("m2_priv", G, "M2 privado", "real", "BCRA", m2_privado, real=True, cab=True)

    return {"meta": {"updatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%MZ"), "by": "sync_adelantados.py", "tope": tope,
                     "unidad": "variación interanual en %", "ipc_provisorio": sorted(prov), "fallos": FALLOS,
                     "nota": "Series en pesos deflactadas por IPC nacional. Solo meses calendario cerrados."},
            "grupos": GRUPOS, "filas": filas}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true", help="muestra el último dato de cada fila")
    a = ap.parse_args()
    out = build()
    os.makedirs(MACRO, exist_ok=True)
    with io.open(SALIDA, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print("adelantados: %d filas -> %s | fallos: %d" % (len(out["filas"]), SALIDA, len(FALLOS)))
    if a.check:
        for r in out["filas"]:
            ms = sorted(r["v"])[-4:]
            print("  %-16s %-38s %s  %s%s" % (r["grupo"][:16], r["n"][:38], r["ult"], "  ".join("%+6.1f" % r["v"][m] for m in ms),
                                              "  (prov: %s)" % ",".join(r["prov"]) if r["prov"] else ""))


if __name__ == "__main__":
    main()
