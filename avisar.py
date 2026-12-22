"""Convierte alertas.json en Issues de GitHub: GitHub envía el correo a quienes siguen el repositorio.

- Un Issue por mes con las alertas. Si las alertas cambian, se actualiza y se comenta (nuevo correo).
- Con --recordatorio (día 10 de cada mes): avisa si faltan datos del mes anterior.
"""
import json, os, subprocess, sys
from datetime import datetime, timezone, timedelta
from pathlib import Path
from actualizar import AQUI, ICONO, MESES, n, pct


def gh(*args):
    return subprocess.run(["gh", *args], check=True, capture_output=True, text=True).stdout


def lista(faltan):
    por = {}
    for f in faltan:
        por.setdefault(f["emisora"], []).append(f["kpi"])
    return "\n".join(f"- **{e}:** {', '.join(k)}" for e, k in por.items())


def texto_alertas(d, mes):
    t = [f"Resultados de {mes} 2027 por debajo de la meta del mes.", ""]
    if d["alertas"]:
        t += ["| Nivel | Emisora | KPI | Real | Meta | % cumpl. | vs 2026 | Meses seguidos |", "|---|---|---|--:|--:|--:|--:|--:|"]
        t += [f"| {ICONO[a['nivel']]} {a['nivel']} | {a['emisora']} | {a['kpi']} | {n(a['real'])} | {n(a['meta'])} | "
              f"{pct(a['cump'])} | {pct(a['vs26'], True)} | {a['seguidos']} |" for a in d["alertas"]]
    else:
        t[0] = f"Todos los KPI reportados de {mes} 2027 cumplen la meta."
    if d["faltantes"]:
        t += ["", f"**Sin dato de {mes}:**", "", lista(d["faltantes"])]
    return "\n".join(t)


def publicar(titulo, cuerpo, abrir=True):
    """Crea el Issue o actualiza el existente; comenta solo si el contenido cambió."""
    todos = json.loads(gh("issue", "list", "--state", "all", "--limit", "500", "--json", "number,title,body,state"))
    previo = next((i for i in todos if i["title"] == titulo), None)
    if previo is None:
        if abrir:
            quien = os.environ.get("AVISAR_A", "").replace(" ", "")
            gh("issue", "create", "--title", titulo, "--body", cuerpo, *(["--assignee", quien] if quien else []))
        return todos
    num = str(previo["number"])
    if previo["body"].replace("\r\n", "\n").strip() != cuerpo.strip():
        gh("issue", "edit", num, "--body", cuerpo)
        gh("issue", "comment", num, "--body", "Los datos cambiaron. Situación actual:\n\n" + cuerpo)
    if abrir and previo["state"] == "CLOSED" and previo["body"].replace("\r\n", "\n").strip() != cuerpo.strip():
        gh("issue", "reopen", num)
    if not abrir and previo["state"] == "OPEN":
        gh("issue", "close", num)
    return todos


def main():
    d = json.loads((Path(AQUI) / "alertas.json").read_text("utf-8"))
    if "--recordatorio" in sys.argv:
        hoy = datetime.now(timezone(timedelta(hours=-5)))
        anio, mes = (hoy.year, hoy.month - 2) if hoy.month > 1 else (hoy.year - 1, 11)
        if anio == 2027 and (faltan := d["faltantes_por_mes"][str(mes)]):
            publicar(f"Faltan datos de audiencia: {MESES[mes]} 2027",
                     f"Aún no se han cargado estos datos de {MESES[mes]} 2027 en el Excel:\n\n{lista(faltan)}")
        return
    if d["corte"] is None:
        print("Sin datos reales: no hay alertas.")
        return
    mes = MESES[d["corte"]]
    titulo = f"Alertas de audiencia: {mes} 2027"
    todos = publicar(titulo, texto_alertas(d, mes), abrir=bool(d["alertas"]))
    for i in todos:  # cierra lo que ya quedó atrás
        viejo = i["title"].startswith("Alertas de audiencia: ") and i["title"] != titulo
        completo = any(i["title"] == f"Faltan datos de audiencia: {MESES[int(k)]} 2027" and not v
                       for k, v in d["faltantes_por_mes"].items())
        if i["state"] == "OPEN" and (viejo or completo):
            gh("issue", "close", str(i["number"]))


if __name__ == "__main__":
    main()
