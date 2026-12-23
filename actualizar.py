"""Lee Control_Audiencias_2027.xlsx y genera index.html, el cuadro del README y alertas.json."""
import json, os, re, sys
from datetime import datetime, timezone, timedelta
from pathlib import Path
from openpyxl import load_workbook

AQUI = Path(__file__).parent
MESES = "Ene Feb Mar Abr May Jun Jul Ago Sep Oct Nov Dic".split()
ICONO = {"Cumple": "🟢", "En riesgo": "🟡", "Crítico": "🔴", "Sin dato": "⚪"}


REDES = ["Video Facebook", "Video Instagram", "Video X", "Video TikTok"]  # componen «Video en redes»
TOTAL_REDES = "Video en redes"


def hoja_mensual(libro, nombre):
    """{(emisora, kpi): [12 valores o None]}. Falla con un mensaje claro si hay texto en un mes."""
    datos = {}
    for fila in libro[nombre].iter_rows(min_row=5, min_col=2, max_col=15):
        emisora, kpi = fila[0].value, fila[1].value
        if not emisora or not kpi:
            continue
        valores = []
        for celda in fila[2:]:
            v = celda.value
            if v is None or v == "":
                valores.append(None)
            elif isinstance(v, (int, float)) and not isinstance(v, bool) and v >= 0:
                valores.append(v or None)  # 0 = sin dato
            else:
                sys.exit(f"Error en «{nombre}», celda {celda.coordinate} ({emisora}, {kpi}): "
                         f"«{v}» no es un número válido. Corríjalo y vuelva a subir el Excel.")
        datos[(emisora.strip(), kpi.strip())] = valores
    return datos


def promedio(vs):
    vs = [v for v in vs if v]
    return sum(vs) / len(vs) if vs else None


def razon(a, b):
    return a / b if a and b else None


def estado(cump, verde, critico):
    if cump is None:
        return "Sin dato"
    return "Cumple" if cump >= verde else "En riesgo" if cump >= critico else "Crítico"


def leer(ruta):
    libro = load_workbook(ruta, data_only=True)
    par = {}
    for f in libro["Parámetros"].iter_rows(min_row=5, max_row=20, min_col=2, max_col=6, values_only=True):
        if f[0] and f[1]:
            par[f[0].strip()] = {"medicion": f[1], "verde": f[2], "critico": f[3], "fuente": f[4]}
    metas, base, real = (hoja_mensual(libro, h) for h in ("Metas 2027", "Base 2026", "Real 2027"))
    desconocidas = set(real) - set(metas)
    if desconocidas:
        sys.exit(f"Error: en «Real 2027» hay emisoras o KPI que no están en «Metas 2027»: {sorted(desconocidas)}")

    # El total de redes se suma aquí, y solo si están todas las redes que tienen meta ese mes
    for emisora, kpi in metas:
        if kpi == TOTAL_REDES:
            r = [real.get((emisora, x), [None] * 12) for x in REDES]
            m = [metas.get((emisora, x), [None] * 12) for x in REDES]
            real[(emisora, kpi)] = [
                None if any(m[j][i] and not r[j][i] for j in range(4)) else sum(x[i] or 0 for x in r) or None
                for i in range(12)]
            # 2026: suma de las redes; X no tiene histórico, las otras tres son obligatorias
            b = [base.get((emisora, x), [None] * 12) for x in REDES]
            base[(emisora, kpi)] = [
                None if any(not b[j][i] for j in (0, 1, 3)) else sum(x[i] or 0 for x in b) for i in range(12)]

    filas = []
    for clave, meta in metas.items():
        emisora, kpi = clave
        p, b, r = par[kpi], base.get(clave, [None] * 12), real.get(clave, [None] * 12)
        cierre = p["medicion"] == "Cierre"
        con_dato = [i for i in range(12) if r[i] and meta[i]]
        a_fecha = con_dato[-1:] if cierre else con_dato
        ind26 = b[11] if cierre else promedio(b)
        meta27 = meta[11] if cierre else promedio(meta)
        real_f = promedio([r[i] for i in a_fecha])
        meta_f = promedio([meta[i] for i in a_fecha])
        base_f = promedio([b[i] for i in a_fecha])
        cump = razon(real_f, meta_f)
        filas.append({
            "emisora": emisora, "kpi": kpi, "red": kpi.replace("Video ", "") if kpi in REDES else None, **p, "ind26": ind26, "meta27": meta27,
            "crec": meta27 / ind26 - 1 if ind26 and meta27 else None,
            "real": real_f, "meta_fecha": meta_f, "base_fecha": base_f, "cump": cump,
            "estado": estado(cump, p["verde"], p["critico"]),
            "m26": b, "mmeta": meta, "mreal": r,
            "mestado": [estado(razon(r[i], meta[i]), p["verde"], p["critico"]) for i in range(12)],
        })
    corte = max((i for f in filas for i in range(12) if f["mreal"][i]), default=None)
    return filas, corte


def alertas(filas, i):
    """Alertas del mes i: por debajo de la meta, de más a menos grave."""
    out = []
    for f in filas:
        if f["kpi"] == TOTAL_REDES:  # ya se avisa por cada red
            continue
        if f["mestado"][i] not in ("En riesgo", "Crítico"):
            continue
        real, meta, b = f["mreal"][i], f["mmeta"][i], f["m26"][i]
        seguidos = 1
        while i - seguidos >= 0 and f["mestado"][i - seguidos] in ("En riesgo", "Crítico"):
            seguidos += 1
        out.append({"emisora": f["emisora"], "kpi": f["kpi"], "nivel": f["mestado"][i], "real": real, "meta": meta,
                    "cump": real / meta, "vs26": real / b - 1 if b else None, "seguidos": seguidos})
    return sorted(out, key=lambda a: (a["nivel"] != "Crítico", a["cump"]))


def faltantes(filas, i):
    return [{"emisora": f["emisora"], "kpi": f["kpi"]} for f in filas
            if not f["mreal"][i] and f["mmeta"][i] and f["kpi"] != TOTAL_REDES]


def n(v):
    return "–" if v is None else f"{v:,.0f}".replace(",", ".")


def pct(v, signo=False):
    return "–" if v is None else (f"{v * 100:+.1f}%" if signo else f"{v * 100:.1f}%").replace(".", ",")


def cuadro_readme(filas, corte):
    t = [f"**Corte:** {MESES[corte]} 2027" if corte is not None else "**Corte:** aún no hay datos reales de 2027.", ""]
    for e in dict.fromkeys(f["emisora"] for f in filas):
        t += [f"### {e}", "", "| KPI | Indicador 2026 | Meta 2027 | % crec. | Real 2027 | % cumpl. | Estado |",
              "|---|--:|--:|--:|--:|--:|---|"]
        t += [f"| {'↳ ' + f['red'] if f['red'] else f['kpi']} | {n(f['ind26'])} | {n(f['meta27'])} | {pct(f['crec'], True)} | {n(f['real'])} | "
              f"{pct(f['cump'])} | {ICONO[f['estado']]} {f['estado']} |" for f in filas if f["emisora"] == e] + [""]
    return "\n".join(t)


def main():
    filas, corte = leer(AQUI / "Control_Audiencias_2027.xlsx")
    al = alertas(filas, corte) if corte is not None else []
    fa = faltantes(filas, corte) if corte is not None else []
    repo = os.environ.get("GITHUB_REPOSITORY")
    ahora = datetime.now(timezone(timedelta(hours=-5)))  # hora de Colombia
    datos = {"meses": MESES, "corte": corte, "filas": filas, "alertas": al, "faltantes": fa,
             "actualizado": ahora.strftime("%d/%m/%Y %H:%M"), "repo": f"https://github.com/{repo}" if repo else None}
    js = json.dumps(datos, ensure_ascii=False).replace("<", "\\u003c")
    (AQUI / "index.html").write_text((AQUI / "plantilla.html").read_text("utf-8").replace("/*DATOS*/null", js), "utf-8")
    leeme = AQUI / "README.md"
    leeme.write_text(re.sub(r"(<!-- TABLERO -->).*?(<!-- /TABLERO -->)",
                            lambda m: f"{m[1]}\n{cuadro_readme(filas, corte)}\n{m[2]}",
                            leeme.read_text("utf-8"), flags=re.S), "utf-8")
    por_mes = {str(i): faltantes(filas, i) for i in range(12)}
    (AQUI / "alertas.json").write_text(json.dumps(
        {"corte": corte, "alertas": al, "faltantes": fa, "faltantes_por_mes": por_mes}, ensure_ascii=False, indent=1), "utf-8")
    print(f"{len(filas)} objetivos, corte {MESES[corte] if corte is not None else 'sin datos'}, "
          f"{len(al)} alertas, {len(fa)} datos faltantes")


if __name__ == "__main__":
    main()
