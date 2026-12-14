"""
build_queue.py - Genera la cola de correos de seguimiento de contratos pendientes.

Que hace:
  Lee un CSV de contratos aprobados a los que les falta documentacion firmada,
  clasifica cada caso segun lo que falta, agrupa por solicitante y reparte los
  casos en tandas de N por dia laborable. El resultado es un Excel con:
    - Envios   : una fila por correo (Para, Asunto, CuerpoHTML, Aprobado, Enviado, EnviarDesde)
                 lista para que Power Automate la lea y envie.
    - Gestor   : casos que no necesitan correo porque los cierra el propio gestor.
    - Detalle  : todos los casos con su situacion y destino.

Nada se envia desde aqui: una persona revisa la hoja Envios y marca Aprobado = "Si".

Uso:
  python build_queue.py sample-data/pending_contracts_sample.csv cola_envios.xlsx
  python build_queue.py entrada.csv salida.xlsx --por-correo 3 --inicio 2026-11-10 --firma "Marcel"

Autor: Marcel Dias · github.com/madipit
"""
import argparse
import csv
import datetime as dt
import html
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

COLUMNAS = ["case_id", "contract_name", "requester_name", "requester_email",
            "doc_id", "doc_type", "signed_by_client", "signed_by_company", "doc_url", "case_url"]

# Situacion -> texto de "que falta" que ve el solicitante
QUE_FALTA = {
    "SIN_DOC": "No hay documento asociado: sube el contrato firmado por ambas partes.",
    "SOLO_CLIENTE": "Falta la firma de la empresa: lanza la firma o marca el check si ya esta firmado.",
    "SOLO_EMPRESA": "Falta la firma del cliente: confirma la firma y marca el check.",
    "SIN_FIRMAS": "Sin firmas registradas: sube el contrato firmado y marca los dos checks.",
}
# Situaciones que cierra el propio gestor (no generan correo)
PARA_GESTOR = {
    "COMPLETO": "Documento completo: descargar el PDF firmado y cargarlo en la herramienta de aprobacion.",
    "SIN_CHECKS_POR_DISENO": "Tipo de documento sin checks: revisar el PDF y cargarlo.",
}


def si(v):
    return str(v).strip().lower() in {"true", "1", "si", "sí", "yes", "x"}


def situacion(r):
    if not r["doc_id"].strip():
        return "SIN_DOC"
    cli, emp = si(r["signed_by_client"]), si(r["signed_by_company"])
    if cli and emp:
        return "COMPLETO"
    if r["doc_type"].strip().lower().startswith("other"):
        return "SIN_CHECKS_POR_DISENO"
    if cli:
        return "SOLO_CLIENTE"
    if emp:
        return "SOLO_EMPRESA"
    return "SIN_FIRMAS"


def dia_laborable(inicio, k):
    """Devuelve el k-esimo dia laborable despues de inicio (k=0 -> inicio)."""
    d, n = inicio, 0
    while d.weekday() >= 5:          # si la fecha de inicio cae en fin de semana, empieza el lunes
        d += dt.timedelta(days=1)
    while n < k:
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            n += 1
    return d


def tabla_html(casos):
    td = 'style="border:1px solid #999;padding:4px;vertical-align:top"'
    th = 'style="border:1px solid #999;padding:4px;background:#1F4E78;color:#fff;text-align:left"'
    filas = ""
    for c in casos:
        doc = f'<a href="{html.escape(c["doc_url"])}">Abrir documento</a>' if c["doc_url"] else "—"
        caso = f'<a href="{html.escape(c["case_url"])}">Abrir caso</a>' if c["case_url"] else "—"
        filas += (f"<tr><td {td}>{html.escape(c['case_id'])}</td><td {td}>{html.escape(c['contract_name'])}</td>"
                  f"<td {td}>{QUE_FALTA[c['sit']]}</td><td {td}>{doc}</td><td {td}>{caso}</td></tr>")
    return ('<table style="border-collapse:collapse;font-family:Calibri,Arial;font-size:13px">'
            f"<tr><th {th}>Caso</th><th {th}>Contrato</th><th {th}>Que falta</th><th {th}>Documento</th><th {th}>Caso</th></tr>"
            + filas + "</table>")


def cuerpo(nombre, tanda, k, n_tandas, total, por_correo, firma):
    saludo = f"Hola {nombre.split()[0].title()}:" if nombre else "Hola:"
    if n_tandas == 1:
        intro = f"Estoy regularizando contratos aprobados que todavia no tienen la documentacion firmada completa. Figuras como solicitante en {total}."
    elif k == 0:
        intro = (f"Estoy regularizando contratos aprobados que todavia no tienen la documentacion firmada completa. Figuras como solicitante en {total}; "
                 f"para no saturarte te los envio de {por_correo} en {por_correo}, una tanda por dia laborable ({n_tandas} en total). Esta es la 1/{n_tandas}.")
    else:
        intro = f"Sigo con los contratos pendientes en los que figuras como solicitante. Tanda {k + 1}/{n_tandas}."
    partes = [saludo, "", intro, "En cada fila indico que falta, con el enlace al documento y al caso.", "",
              tabla_html(tanda), "",
              "Si alguna cuenta ya no la llevas tu, dime quien la lleva ahora y se la paso.",
              "Cuando los tengas, responde a este correo con los casos regularizados.", "", "Gracias,", firma]
    return "<br>".join(partes)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("entrada")
    ap.add_argument("salida")
    ap.add_argument("--por-correo", type=int, default=2, help="casos por correo (por defecto 2)")
    ap.add_argument("--inicio", default=dt.date.today().isoformat(), help="fecha de la primera tanda (AAAA-MM-DD)")
    ap.add_argument("--firma", default="Marcel")
    a = ap.parse_args()

    with open(a.entrada, encoding="utf-8-sig", newline="") as f:
        filas = list(csv.DictReader(f))
    faltan = [c for c in COLUMNAS if filas and c not in filas[0]]
    if not filas or faltan:
        raise SystemExit("CSV incompatible. Faltan columnas: " + ", ".join(faltan or COLUMNAS))

    for r in filas:
        r["sit"] = situacion(r)
    gestor = [r for r in filas if r["sit"] in PARA_GESTOR]
    solicitante = [r for r in filas if r["sit"] in QUE_FALTA]

    grupos = defaultdict(list)
    for r in solicitante:
        grupos[(r["requester_name"].strip(), r["requester_email"].strip())].append(r)

    inicio = dt.date.fromisoformat(a.inicio)
    envios, destino = [], {}
    for (nombre, mail), casos in sorted(grupos.items(), key=lambda x: -len(x[1])):
        tandas = [casos[i:i + a.por_correo] for i in range(0, len(casos), a.por_correo)]
        for k, tanda in enumerate(tandas):
            rid = len(envios) + 1
            asunto = (f"Contratos pendientes de documentacion firmada – {len(tanda)} caso{'s' if len(tanda) > 1 else ''}"
                      + (f" ({k + 1}/{len(tandas)})" if len(tandas) > 1 else ""))
            envios.append([rid, nombre, mail, asunto,
                           cuerpo(nombre, tanda, k, len(tandas), len(casos), a.por_correo, a.firma),
                           "", "", dia_laborable(inicio, k).isoformat(), len(tanda)])
            for c in tanda:
                destino[c["case_id"]] = rid

    wb = Workbook()
    ws = wb.active
    ws.title = "Envios"
    ws.append(["ID", "Responsable", "Para", "Asunto", "CuerpoHTML", "Aprobado", "Enviado", "EnviarDesde", "Casos"])
    for e in envios:
        ws.append(e)
    g = wb.create_sheet("Gestor")
    g.append(["Caso", "Contrato", "Situacion", "Que hacer", "Documento", "Hecho"])
    for r in gestor:
        g.append([r["case_id"], r["contract_name"], r["sit"], PARA_GESTOR[r["sit"]], r["doc_url"], ""])
    d = wb.create_sheet("Detalle")
    d.append(["Caso", "Contrato", "Solicitante", "Situacion", "Destino", "ID envio"])
    for r in filas:
        d.append([r["case_id"], r["contract_name"], r["requester_name"], r["sit"],
                  "Gestor" if r["sit"] in PARA_GESTOR else "Correo", destino.get(r["case_id"], "")])

    anchos = {"Envios": [5, 24, 30, 50, 60, 10, 12, 12, 7], "Gestor": [10, 40, 22, 60, 30, 8], "Detalle": [10, 40, 24, 22, 10, 9]}
    for hoja in wb:
        for c in hoja[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions
        for i, w in enumerate(anchos[hoja.title], 1):
            hoja.column_dimensions[get_column_letter(i)].width = w
    wb.save(a.salida)

    print(f"Casos: {len(filas)} | correos: {len(envios)} a {len(grupos)} solicitantes | gestor: {len(gestor)}")
    cuenta = defaultdict(int)
    for r in filas:
        cuenta[r["sit"]] += 1
    print("Situaciones:", dict(sorted(cuenta.items())))


if __name__ == "__main__":
    main()
