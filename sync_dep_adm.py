# -*- coding: utf-8 -*-
"""
sync_dep_adm.py — depósitos en pesos de la administración central en las entidades financieras (caja en bancos).

Deja macro/dep_adm_central.json, que Argento pasa a data/b_CAJA.json del Monitor Argentina (solapa Fiscal, bloque
"Depósitos de la administración central"):

  patch = {fetched, ult, ipc_ult, m:[meses desde 2003-01], nom:[saldo a fin de mes, millones de pesos], ipc:[índice], metodo}

  - nom: API del BCRA v4, serie 210 ("Depósitos de la administración central", cuadro "Préstamos y depósitos del sector
    público no financiero, desagregación por tipo de titular", archivo perser_pub.xls del Boletín Estadístico). Mensual, fin de
    mes, unos dos meses de rezago. Ojo: la API la rotula "en miles de ARS" pero viene en MILLONES (el Excel está en miles).
  - ipc: IPC nacional del INDEC (macro/indec_api.json y, si falta, 148.3 de macro/monitor_macro.json; dic-16 = 100) desde ene-17; hacia atrás se encadena la
    inflación mensual que publica el BCRA (serie 27). Entre 2007 y 2015 esa serie es el IPC oficial de la época, que
    subestima la inflación: los valores reales anteriores a 2016 quedan subestimados. Si el saldo llega a un mes sin IPC, se
    repite el último índice (ipc_ult dice hasta dónde hay IPC).

La página calcula todo lo demás (stock real, promedios, percentil, flujo contra el resultado primario de la solapa).
No incluye la cuenta del Tesoro en el BCRA ni las licitaciones (decisión de Tomás, 10-dic-2026).

Uso:  python sync_dep_adm.py [--check]      (después de sync_indec_api.py: necesita el IPC)
Si ningún archivo trae el IPC o el BCRA no responde, no escribe nada y conserva el archivo anterior.
"""
from __future__ import annotations
import os, io, sys, ssl, json, argparse, urllib.request
from datetime import date, datetime, timezone

BASE = os.path.dirname(os.path.abspath(__file__))
MACRO = os.path.join(BASE, "macro")
SAL = os.path.join(MACRO, "dep_adm_central.json")
URL_BCRA = "https://api.bcra.gob.ar/estadisticas/v4.0/monetarias/%d?desde=1990-01-01&hasta=%s&limit=3000&offset=%d"
URL_REPO = "https://raw.githubusercontent.com/tomastagle/cafci-flujos/main/macro/%s.json"
IPC_API = "ipc|Nacional|0|Indice"
IPC_ID = "148.3_INIVELNAL_DICI_M_26"
DESDE = "2003-01"
UA = {"User-Agent": "Mozilla/5.0"}


def _get(url, timeout=90):
    err = None
    for ctx in (ssl.create_default_context(), ssl._create_unverified_context()):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=timeout, context=ctx) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception as e:
            err = e
    raise err


def bcra(idv):
    """{aaaa-mm: valor} de una serie mensual del BCRA (pagina de a 3000)."""
    out, off = {}, 0
    while True:
        res = _get(URL_BCRA % (idv, date.today().isoformat(), off)).get("results") or []
        det = res[0]["detalle"] if res else []
        for r in det:
            if r.get("valor") is not None:
                out[r["fecha"][:7]] = r["valor"]
        if len(det) < 3000:
            return out
        off += 3000


def ipc_indec():
    """IPC nacional {aaaa-mm: índice}. Primero la API del INDEC (macro/indec_api.json), después datos.gob.ar
    (macro/monitor_macro.json); de cada una, el archivo del repo de datos, el publicado y la copia del Presentador en la PC."""
    cache = os.path.join(BASE, "..", "presentador", "data", "cache")
    sacar = {"indec_api": lambda s: s.get(IPC_API, {}).get("d") or [], "monitor_macro": lambda s: s.get(IPC_ID, {}).get("d") or []}
    for nombre in ("indec_api", "monitor_macro"):
        fuentes = [lambda: json.load(io.open(os.path.join(MACRO, nombre + ".json"), encoding="utf-8")),
                   lambda: _get(URL_REPO % nombre),
                   lambda: json.load(io.open(os.path.join(cache, nombre + ".json"), encoding="utf-8"))]
        for f in fuentes:
            try:
                out = {x[0][:7]: x[1] for x in sacar[nombre](f().get("series") or {}) if x[1] is not None}
                if len(out) > 60:
                    return out
            except Exception:
                pass
    return {}


def prev(m):
    y, mo = int(m[:4]), int(m[5:]) - 1
    return "%04d-%02d" % ((y - 1, 12) if mo < 1 else (y, mo))


def sig(m):
    y, mo = int(m[:4]), int(m[5:]) + 1
    return "%04d-%02d" % ((y + 1, 1) if mo > 12 else (y, mo))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true", help="imprime el control de los últimos datos")
    a = ap.parse_args()

    ipc = ipc_indec()
    if not ipc:
        sys.exit("ni indec_api.json ni monitor_macro.json traen el IPC nacional: no se escribe (queda el archivo anterior)")
    dep, inf = bcra(210), bcra(27)
    if len(dep) < 200 or DESDE not in dep:
        sys.exit("la serie 210 del BCRA llegó incompleta (%d meses): no se escribe" % len(dep))

    ipc_ult = max(ipc)
    k = min(ipc)                                   # hacia atrás con la inflación mensual del BCRA
    while k > DESDE:
        if k not in inf:
            sys.exit("falta la inflación mensual del BCRA (serie 27) de %s: no se escribe" % k)
        ipc[prev(k)] = ipc[k] / (1 + inf[k] / 100.0)
        k = prev(k)

    ult = max(dep)
    meses, k = [], DESDE
    while k <= ult:
        meses.append(k)
        k = sig(k)
    falt = [k for k in meses if k not in dep]
    if falt:
        print("AVISO: meses sin saldo en la serie 210:", ", ".join(falt))
    nom = [dep.get(k) for k in meses]
    idx = [round(ipc[k] if k in ipc else ipc[ipc_ult], 6) for k in meses]
    if ult > ipc_ult:
        print("AVISO: el saldo llega a %s y el IPC a %s; se repite el último índice" % (ult, ipc_ult))

    patch = {
        "fetched": date.today().isoformat(), "ult": ult, "ipc_ult": min(ipc_ult, ult), "m": meses, "nom": nom, "ipc": idx,
        "metodo": {
            "src": "BCRA, préstamos y depósitos del sector público no financiero por tipo de titular (serie 210 de la API); "
                   "IPC nacional del INDEC y, antes de 2017, inflación mensual publicada por el BCRA (serie 27)",
            "aviso": "Entre 2007 y 2015 el deflactor es el IPC oficial de la época, que subestima la inflación: los valores "
                     "reales anteriores a 2016 quedan subestimados. La comparación limpia es de 2016 en adelante.",
        },
    }
    out = {"updatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%MZ"), "by": "sync_dep_adm.py", "patch": patch}
    os.makedirs(MACRO, exist_ok=True)
    json.dump(out, io.open(SAL, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print("ok", SAL, "| meses", len(meses), "| último saldo", ult, "| IPC hasta", ipc_ult)
    if a.check:
        q = idx[-1]
        for k, v, i in list(zip(meses, nom, idx))[-4:]:
            print("  %s  nominal %.2f billones  real %.2f billones de %s" % (k, v / 1e6, v * q / i / 1e6, ult))


if __name__ == "__main__":
    main()
