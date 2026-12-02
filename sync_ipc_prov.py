# -*- coding: utf-8 -*-
"""
sync_ipc_prov.py — IPC provisorio para deflactar los meses que todavía no tienen IPC oficial.

La recaudación sale el día 1 y el IPC de ese mes recién a mediados del mes siguiente: durante dos semanas no hay con qué
deflactar el dato nuevo. Este script deja en macro/monitor_macro.json el bloque meta.ipc_provisorio con la variación
mensual a usar en cada mes que le falta al índice (148.3, nivel general nacional), hasta el último mes calendario cerrado:

  1. INDEC  : si la API del INDEC ya trae el mes (indec_api.json) y datos.gob.ar todavía no cargó el índice. No es provisorio.
  2. supuesto: lo que diga macro/ipc_supuesto.json  ->  {"supuestos": {"2026-11": 1.8}}   (lo define Tomás; opcional)
  3. REM    : la mediana del REM para ese mes (rem.json). Así nada depende de una carga manual.

Quien deflacta (ficha macro, Presentador, Argento) extiende su índice con estos meses y avisa que el IPC es provisorio.
Cuando el índice oficial trae el mes, el mes sale solo de este bloque.

Uso:  python sync_ipc_prov.py [--check]        (corre al final del workflow: después de sync_indec_api.py y sync_rem.py)
"""
from __future__ import annotations
import os, io, json, argparse
from datetime import datetime, timezone

BASE = os.path.dirname(os.path.abspath(__file__))
MACRO = os.path.join(BASE, "macro")
ARCH = os.path.join(MACRO, "monitor_macro.json")


def _sig(p, n=1):
    a, m = int(p[:4]), int(p[5:7]) + n
    return "%04d-%02d" % (a + (m - 1) // 12, (m - 1) % 12 + 1)


def _json(nombre):
    f = os.path.join(MACRO, nombre)
    try:
        return json.load(io.open(f, encoding="utf-8")) if os.path.exists(f) else {}
    except Exception as e:
        print("ipc_provisorio: no pude leer %s (%r)" % (nombre, e)); return {}


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--check", action="store_true"); ap.add_argument("--hoy"); a = ap.parse_args()
    obj = json.load(io.open(ARCH, encoding="utf-8"))
    idx = next((s for s in obj["series"].values() if s.get("dist") == "148.3" and s.get("t") == "ipc_nivel_general_nacional"), None)
    info = {"updatedAt": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%MZ"), "ult_indice": None, "meses": [], "fallos": []}
    try:
        if not idx or not idx["d"]:
            raise RuntimeError("monitor_macro.json no trae el indice de IPC (148.3 nivel general nacional)")
        ult = idx["d"][-1][0][:7]
        info["ult_indice"] = ult
        hoy = a.hoy or datetime.now(timezone.utc).strftime("%Y-%m-%d")
        tope = _sig(hoy[:7], -1)                                               # último mes calendario cerrado
        api = {f[:7]: v for f, v in ((_json("indec_api.json").get("series") or {}).get("ipc|Nacional|0|v_m") or {}).get("d", []) if v is not None}
        sup = {k[:7]: float(v) for k, v in (_json("ipc_supuesto.json").get("supuestos") or {}).items() if v is not None}
        rem = {f[:7]: v for f, v in (((_json("rem.json").get("medianas") or {}).get("ipc") or {}).get("serie") or []) if v is not None}
        m = _sig(ult)
        while m <= tope:
            if m in api:
                e = {"periodo": m, "mm_pct": api[m], "origen": "INDEC", "provisorio": False}
            elif m in sup:
                e = {"periodo": m, "mm_pct": sup[m], "origen": "supuesto", "provisorio": True}
            elif m in rem:
                e = {"periodo": m, "mm_pct": round(float(rem[m]), 2), "origen": "REM", "provisorio": True}
            else:
                info["fallos"].append("sin supuesto ni mediana del REM para %s" % m); break
            info["meses"].append(e); m = _sig(m)
        viejos = sorted(k for k in sup if k <= ult)
        if viejos:
            info["supuestos_vencidos"] = viejos                                # ya tienen IPC oficial: se pueden borrar del archivo
    except Exception as e:
        info["fallos"].append(repr(e)); info["meses"] = []
    obj.setdefault("meta", {})["ipc_provisorio"] = info
    json.dump(obj, io.open(ARCH, "w", encoding="utf-8"), ensure_ascii=False)
    print("ipc_provisorio: indice hasta %s | %s%s" % (info["ult_indice"], ", ".join("%s %.2f%% (%s)" % (x["periodo"], x["mm_pct"], x["origen"]) for x in info["meses"]) or "sin meses por completar",
                                                  (" | " + "; ".join(info["fallos"])) if info["fallos"] else ""))


if __name__ == "__main__":
    main()
