#!/usr/bin/env python3
"""Genera el Excel del reporte diario y el LOTE_REPORTE_*.json para Power Automate.

Uso:
    python3 generar_reporte.py actividades.json destinatarios.json [carpeta_salida]

actividades.json:
{
  "fecha": "2026-11-22",
  "actividades": [
    {"actividad": "Carga de VCC", "detalle": "Cargadas hasta el 20/11/2026",
     "avance": 0.9, "pendientes": "10 VCC pendientes"}
  ]
}
"avance" va de 0 a 1 (0.9 = 90 %). Usa null si no hay porcentaje.
Opcional: "tiempo_perdido": [{"actividad", "solicitado_por", "detalle"}] agrega el
apartado INDICADOR DE TIEMPO PERDIDO debajo de la tabla. "tiempo_perdido_titulo" y
"tiempo_perdido_col3" cambian el título del apartado y el encabezado de la 3.ª columna.

Modo por horas: en lugar de "actividades" usa
"bloques": [{"inicio": "06:50", "fin": "07:15", "pausa": false,
             "actividades": [{"actividad": "Charla de seguridad", "cantidad": "40"}]}]
("pausa": true para el almuerzo, que no suma al total) y
"tiempo_perdido": [{"concepto": "SSHH", "minutos": 30}]
("tiempo_perdido_titulo": "" quita la fila de título y deja solo la tabla).

destinatarios.json: ver destinatarios.ejemplo.json.
"""
import base64, html, json, sys, uuid
from datetime import date
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import DataBarRule, CellIsRule

F = "Arial"
AZUL, AZUL2, CELESTE = "1F4E78", "2E75B6", "DDEBF7"
COLOR_ESTADO = {"Pendiente": "F8CBAD", "En proceso": "FFE699", "Completado": "C6EFCE"}
HDR = ["N°", "Actividad", "Detalle / Situación", "Avance (%)", "Estado", "Pendientes / Próximos pasos"]


def estado(av):
    if av is None:
        return "En proceso"
    if av >= 1:
        return "Completado"
    return "Pendiente" if av == 0 else "En proceso"


def fecha_txt(f):
    return f.strftime("%d/%m/%Y")


def crear_excel(fecha, acts, ruta, tiempo_perdido=None, tp_titulo="INDICADOR DE TIEMPO PERDIDO", tp_col3="Solicitado por"):
    wb = Workbook(); ws = wb.active; ws.title = f"Reporte {fecha.strftime('%d-%m-%Y')}"
    thin = Side(style="thin", color="808080"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.merge_cells("A1:F1"); ws["A1"] = "REPORTE DIARIO DE ACTIVIDADES"
    ws["A1"].font = Font(name=F, size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=AZUL)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center"); ws.row_dimensions[1].height = 26
    ws["A2"] = "Fecha:"; ws["A2"].font = Font(name=F, bold=True)
    ws["B2"] = fecha; ws["B2"].number_format = "dd/mm/yyyy"; ws["B2"].font = Font(name=F)
    ws["B2"].alignment = Alignment(horizontal="left")
    for i, h in enumerate(HDR, 1):
        c = ws.cell(4, i, h); c.font = Font(name=F, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=AZUL2); c.border = B
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r0 = 5
    for n, a in enumerate(acts):
        r = r0 + n
        vals = [n + 1, a["actividad"], a.get("detalle", ""), a.get("avance"),
                f'=IF(D{r}="","En proceso",IF(D{r}>=1,"Completado",IF(D{r}=0,"Pendiente","En proceso")))',
                a.get("pendientes", "")]
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v); c.font = Font(name=F, size=10); c.border = B
            c.alignment = Alignment(vertical="center", wrap_text=True,
                                    horizontal="center" if i in (1, 4, 5) else "left")
        ws.cell(r, 4).number_format = "0%"
    last = r0 + len(acts) - 1; t = last + 1
    ws.merge_cells(f"A{t}:C{t}"); ws[f"A{t}"] = "AVANCE PROMEDIO"
    ws[f"D{t}"] = f'=IFERROR(AVERAGE(D{r0}:D{last}),"")'; ws[f"D{t}"].number_format = "0%"
    ws.merge_cells(f"E{t}:F{t}")
    ws[f"E{t}"] = (f'=COUNTIF(E{r0}:E{last},"Pendiente")&" pendientes / "&'
                   f'COUNTIF(E{r0}:E{last},"En proceso")&" en proceso / "&'
                   f'COUNTIF(E{r0}:E{last},"Completado")&" completadas"')
    for i in range(1, 7):
        c = ws.cell(t, i); c.font = Font(name=F, bold=True, size=10)
        c.fill = PatternFill("solid", fgColor=CELESTE); c.border = B
        c.alignment = Alignment(horizontal="center" if i >= 4 else "right", vertical="center")
    rng = f"D{r0}:D{last}"
    ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0, end_type="num",
                                                   end_value=1, color="63BE7B"))
    for k, col in COLOR_ESTADO.items():
        ws.conditional_formatting.add(f"E{r0}:E{last}", CellIsRule(
            operator="equal", formula=[f'"{k}"'], fill=PatternFill("solid", fgColor=col)))
    for col, w in zip("ABCDEF", [5, 42, 34, 12, 14, 48]):
        ws.column_dimensions[col].width = w
    if tiempo_perdido:
        r = t + 2
        ws.merge_cells(f"A{r}:F{r}"); c = ws[f"A{r}"]; c.value = tp_titulo
        c.font = Font(name=F, size=12, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center"); ws.row_dimensions[r].height = 22
        r += 1
        for col, h in zip("ABCD", ["N°", "Actividad", tp_col3, "Detalle / Motivo"]):
            c = ws[f"{col}{r}"]; c.value = h
        ws.merge_cells(f"D{r}:F{r}")
        for i in range(1, 7):
            c = ws.cell(r, i); c.font = Font(name=F, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=AZUL2); c.border = B
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for n, x in enumerate(tiempo_perdido, 1):
            r += 1
            vals = [n, x["actividad"], x.get("solicitado_por", ""), x.get("detalle", "")]
            for i, v in enumerate(vals, 1):
                ws.cell(r, i, v)
            ws.merge_cells(f"D{r}:F{r}")
            for i in range(1, 7):
                c = ws.cell(r, i); c.font = Font(name=F, size=10); c.border = B
                c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center" if i == 1 else "left")
            ws.row_dimensions[r].height = 45
    ws.freeze_panes = "A5"
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(ruta)


def crear_html(fecha, acts, cfg, tiempo_perdido=None, tp_titulo="INDICADOR DE TIEMPO PERDIDO", tp_col3="Solicitado por"):
    """Replica el modelo del correo enviado el 22/11/2026 (tabla pegada desde Excel)."""
    e = lambda x: html.escape(str(x if x is not None else ""))
    W = ["54.0pt", "288.9pt", "234.25pt", "82.7pt", "96.7pt", "319.9pt"]
    pad = "padding:0cm 3.5pt 0cm 3.5pt"
    bd = "border:solid gray 1.0pt"
    P = lambda txt, al="", b=False: (f'<p class="MsoNormal"{f" style={chr(34)}text-align:{al}{chr(34)}" if al else ""}>'
                                     f'{"<b>" if b else ""}{txt}{"</b>" if b else ""}</p>')

    def celda(i, txt, al="", b=False, bg="", h="20.6pt", first_row=False, span=1, w=None):
        borde = bd if first_row or i == 0 else f"{bd};border-left:none"
        if not first_row:
            borde += ";border-top:none"
        fondo = f";background:{bg}" if bg else ""
        cs = f' colspan="{span}"' if span > 1 else ""
        return (f'<td{cs} style="width:{w or W[i]};{borde}{fondo};{pad};height:{h}">{P(txt, al, b)}</td>')

    menciones = "/ ".join(
        f'<a id="OWAAM{uuid.uuid4().hex.upper()}" href="mailto:{e(x["correo"])}">@{e(x["alias"])}</a>'
        for x in cfg["para"] if x.get("alias"))
    saludo = f'<p>{e(cfg.get("saludo_inicio", "Estimados"))} {menciones}</p>'
    intro = f"<p>Adjunto mi reporte del día {fecha_txt(fecha)}<br /><br /></p>"

    filas = []
    filas.append(f'<tr style="height:37.15pt"><td colspan="6" style="width:1076.6pt;background:#1F4E78;{pad};height:37.15pt">'
                 f'<p class="MsoNormal" style="text-align:center"><b><span style="color:white;font-size:14pt">REPORTE DIARIO DE ACTIVIDADES</span></b></p></td></tr>')
    vacio = lambda i: f'<td style="width:{W[i]};{pad};height:20.6pt"></td>'
    filas.append(f'<tr style="height:20.6pt"><td style="width:{W[0]};{pad};height:20.6pt">{P("Fecha:", b=True)}</td>'
                 f'<td style="width:{W[1]};{pad};height:20.6pt">{P(fecha_txt(fecha))}</td>' + "".join(vacio(i) for i in range(2, 6)) + "</tr>")
    filas.append('<tr style="height:20.6pt">' + "".join(vacio(i) for i in range(6)) + "</tr>")
    hdr = "".join(celda(i, h, "center", True, "#2E75B6", "39.5pt", first_row=True) for i, h in enumerate(HDR))
    filas.append(f'<tr style="height:39.5pt">{hdr}</tr>')
    con_av = []
    for n, a in enumerate(acts, 1):
        av = a.get("avance")
        if av is not None:
            con_av.append(av)
        h = "37.75pt" if len(a["actividad"]) > 45 or len(a.get("pendientes") or "") > 60 else "20.6pt"
        vals = [(str(n), "center"), (e(a["actividad"]), ""), (e(a.get("detalle")), ""),
                ("—" if av is None else f"{round(av * 100)}%", "center"), (estado(av), "center"),
                (e(a.get("pendientes")), "")]
        filas.append(f'<tr style="height:{h}">' + "".join(celda(i, t, al, h=h) for i, (t, al) in enumerate(vals)) + "</tr>")
    prom = f"{round(sum(con_av) / len(con_av) * 100)}%" if con_av else "—"
    cnt = {k: sum(estado(a.get("avance")) == k for a in acts) for k in ("Pendiente", "En proceso", "Completado")}
    etq = {"Pendiente": ("pendiente", "pendientes"), "En proceso": ("en proceso", "en proceso"),
           "Completado": ("completada", "completadas")}
    partes = [f"{cnt[k]} {v[cnt[k] != 1]}" for k, v in etq.items() if cnt[k]]
    filas.append('<tr style="height:20.6pt">'
                 + celda(0, "AVANCE PROMEDIO", "right", True, "#DDEBF7", span=3, w="577.2pt")
                 + celda(3, prom, "center", True, "#DDEBF7")
                 + celda(4, " / ".join(partes), "center", True, "#DDEBF7", span=2, w="416.65pt")
                 + "</tr>")
    tabla = ('<table class="MsoNormalTable" style="width:1076.6pt;border-collapse:collapse"><tbody>'
             + "".join(filas) + "</tbody></table>")
    if tiempo_perdido:
        tw = ["54.0pt", "288.9pt", "234.25pt", "499.3pt"]
        tf = [f'<tr style="height:24pt"><td colspan="4" style="width:1076.6pt;background:#1F4E78;{pad};height:24pt">'
              f'<p class="MsoNormal" style="text-align:center"><b><span style="color:white;font-size:12pt">{e(tp_titulo)}</span></b></p></td></tr>']
        tf.append('<tr style="height:30pt">' + "".join(
            celda(min(i, 5), h, "center", True, "#2E75B6", "30pt", first_row=True, w=tw[i], span=1)
            for i, h in enumerate(["N°", "Actividad", e(tp_col3), "Detalle / Motivo"])) + "</tr>")
        for n, x in enumerate(tiempo_perdido, 1):
            v = [(str(n), "center"), (e(x["actividad"]), ""), (e(x.get("solicitado_por")), ""), (e(x.get("detalle")), "")]
            tf.append('<tr style="height:37.75pt">' + "".join(
                celda(i, t, al, h="37.75pt", w=tw[i]) for i, (t, al) in enumerate(v)) + "</tr>")
        tabla += ('<p class="MsoNormal"><br /></p><table class="MsoNormalTable" style="width:1076.6pt;border-collapse:collapse"><tbody>'
                  + "".join(tf) + "</tbody></table>")
    cierre = f'<p class="MsoNormal"><br /><br /></p><p class="MsoNormal">{e(cfg.get("despedida", "Saludos;"))}</p>'
    return f'<div class="WordSection1">{saludo}{intro}{tabla}{cierre}</div>'


# ---------- Modo por horas ("bloques") ----------
HDR_H = ["Horario", "Duración", "N°", "Actividad", "Cantidad"]


def _min(t):
    h, m = map(int, t.split(":")); return h * 60 + m


def _hm(m):
    return f"{m // 60} h {m % 60:02d} min" if m >= 60 else f"{m} min"


def _es_pausa(b):
    return b.get("pausa", False)


def crear_excel_horario(fecha, bloques, ruta, tperd, tp_titulo):
    wb = Workbook(); ws = wb.active; ws.title = f"Reporte {fecha.strftime('%d-%m-%Y')}"
    thin = Side(style="thin", color="808080"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.merge_cells("A1:E1"); ws["A1"] = "REPORTE DIARIO DE ACTIVIDADES"
    ws["A1"].font = Font(name=F, size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=AZUL)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center"); ws.row_dimensions[1].height = 26
    ws["A2"] = "Fecha:"; ws["A2"].font = Font(name=F, bold=True)
    ws["B2"] = fecha; ws["B2"].number_format = "dd/mm/yyyy"; ws["B2"].font = Font(name=F)
    ws["B2"].alignment = Alignment(horizontal="left")

    def hdr(r, vals):
        for i, h in enumerate(vals, 1):
            c = ws.cell(r, i, h); c.font = Font(name=F, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=AZUL2); c.border = B
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def fmt(r, cols=5, gris=False, bold=False, fill=None):
        for i in range(1, cols + 1):
            c = ws.cell(r, i); c.font = Font(name=F, size=10, bold=bold, italic=gris and not bold,
                                             color="595959" if gris else "000000")
            c.border = B
            if fill: c.fill = PatternFill("solid", fgColor=fill)
            c.alignment = Alignment(vertical="center", wrap_text=True,
                                    horizontal="left" if i in (4, 5) and not bold else "center")

    hdr(4, HDR_H)
    r = 5; n = 0
    for b in bloques:
        acts = b["actividades"]; r1 = r
        for a in acts:
            pausa = _es_pausa(b)
            if not pausa: n += 1
            ws.cell(r, 3, None if pausa else n); ws.cell(r, 4, a["actividad"]); ws.cell(r, 5, a.get("cantidad") or "—")
            fmt(r, gris=pausa, fill="F2F2F2" if pausa else None); r += 1
        ws.cell(r1, 1, f'{b["inicio"]} – {b["fin"]}')
        ws.cell(r1, 2, _min(b["fin"]) - _min(b["inicio"])); ws.cell(r1, 2).number_format = '0" min"'
        if len(acts) > 1:
            ws.merge_cells(start_row=r1, end_row=r - 1, start_column=1, end_column=1)
            ws.merge_cells(start_row=r1, end_row=r - 1, start_column=2, end_column=2)
    last = r - 1; t = r
    ws.merge_cells(f"A{t}:B{t}"); ws[f"A{t}"] = f'=SUMIF(D5:D{last},"<>Almuerzo",B5:B{last})'
    ws[f"A{t}"].number_format = '0" min"'
    ws.merge_cells(f"C{t}:D{t}"); ws[f"C{t}"] = "TIEMPO TOTAL DE ACTIVIDADES (sin almuerzo)"
    ws[f"E{t}"] = f'=INT(A{t}/60)&" h "&TEXT(MOD(A{t},60),"00")&" min"'
    fmt(t, bold=True, fill=CELESTE)
    for col, w in zip("ABCDE", [16, 11, 6, 70, 18]):
        ws.column_dimensions[col].width = w
    if tperd:
        r = t + 1
        if tp_titulo:
            r += 1
            ws.merge_cells(f"A{r}:E{r}"); c = ws[f"A{r}"]; c.value = tp_titulo
            c.font = Font(name=F, size=12, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=AZUL)
            c.alignment = Alignment(horizontal="center", vertical="center"); ws.row_dimensions[r].height = 22
        r += 1; hdr(r, ["N°", "", "", "Concepto", "Tiempo"]); ws.merge_cells(f"A{r}:C{r}"); ws[f"A{r}"] = "N°"
        r_ini = r + 1
        for k, x in enumerate(tperd, 1):
            r += 1; ws.merge_cells(f"A{r}:C{r}")
            ws.cell(r, 1, k); ws.cell(r, 4, x["concepto"]); ws.cell(r, 5, x["minutos"])
            fmt(r); ws.cell(r, 5).number_format = '0" min"'; ws.cell(r, 5).alignment = Alignment(horizontal="center", vertical="center")
        r += 1; ws.merge_cells(f"A{r}:C{r}")
        ws.cell(r, 4, "TOTAL TIEMPO PERDIDO"); ws.cell(r, 5, f"=SUM(E{r_ini}:E{r - 1})")
        fmt(r, bold=True, fill=CELESTE); ws.cell(r, 5).number_format = '0" min"'
        ws.cell(r, 4).alignment = Alignment(horizontal="right", vertical="center")
    ws.freeze_panes = "A5"
    ws.page_setup.orientation = "portrait"; ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(ruta)


def crear_html_horario(fecha, bloques, cfg, tperd, tp_titulo):
    e = lambda x: html.escape(str(x if x is not None else ""))
    W = ["90pt", "65pt", "40pt", "470pt", "135pt"]; TOT = "800pt"
    pad = "padding:0cm 3.5pt 0cm 3.5pt"; bd = "border:solid gray 1.0pt"
    P = lambda txt, al="", b=False, gris=False: (
        f'<p class="MsoNormal"{f" style={chr(34)}text-align:{al}{chr(34)}" if al else ""}>'
        f'{"<b>" if b else ""}{"<i><span style=" + chr(34) + "color:#595959" + chr(34) + ">" if gris else ""}{txt}'
        f'{"</span></i>" if gris else ""}{"</b>" if b else ""}</p>')

    def td(w, txt, al="", b=False, bg="", h="20.6pt", rs=1, cs=1, gris=False):
        att = (f' rowspan="{rs}"' if rs > 1 else "") + (f' colspan="{cs}"' if cs > 1 else "")
        fondo = f";background:{bg}" if bg else ""
        return f'<td{att} style="width:{w};{bd}{fondo};{pad};height:{h}">{P(txt, al, b, gris)}</td>'

    menciones = "/ ".join(
        f'<a id="OWAAM{uuid.uuid4().hex.upper()}" href="mailto:{e(x["correo"])}">@{e(x["alias"])}</a>'
        for x in cfg["para"] if x.get("alias"))
    saludo = f'<p>{e(cfg.get("saludo_inicio", "Estimados"))} {menciones}</p>'
    intro = f"<p>Adjunto mi reporte del día {fecha_txt(fecha)}<br /><br /></p>"
    titulo = lambda txt, cs, w, size="14pt", h="37.15pt": (
        f'<tr style="height:{h}"><td colspan="{cs}" style="width:{w};background:#1F4E78;{pad};height:{h}">'
        f'<p class="MsoNormal" style="text-align:center"><b><span style="color:white;font-size:{size}">{txt}</span></b></p></td></tr>')
    f = [titulo("REPORTE DIARIO DE ACTIVIDADES", 5, TOT)]
    f.append(f'<tr style="height:20.6pt"><td colspan="2" style="{pad}">{P("Fecha:", b=True)}</td>'
             f'<td colspan="3" style="{pad}">{P(fecha_txt(fecha))}</td></tr>')
    f.append('<tr style="height:12pt"><td colspan="5"></td></tr>')
    f.append('<tr style="height:30pt">' + "".join(td(W[i], h, "center", True, "#2E75B6", "30pt") for i, h in enumerate(HDR_H)) + "</tr>")
    n = 0; total = 0
    for b in bloques:
        acts = b["actividades"]; dur = _min(b["fin"]) - _min(b["inicio"]); pausa = _es_pausa(b)
        if not pausa: total += dur
        for j, a in enumerate(acts):
            fila = ""
            if j == 0:
                fila += td(W[0], f'{e(b["inicio"])} – {e(b["fin"])}', "center", rs=len(acts), gris=pausa, bg="#F2F2F2" if pausa else "")
                fila += td(W[1], f"{dur} min", "center", rs=len(acts), gris=pausa, bg="#F2F2F2" if pausa else "")
            if not pausa: n += 1
            bg = "#F2F2F2" if pausa else ""
            fila += td(W[2], "" if pausa else str(n), "center", gris=pausa, bg=bg)
            fila += td(W[3], e(a["actividad"]), gris=pausa, bg=bg)
            fila += td(W[4], e(a.get("cantidad") or "—"), "center", gris=pausa, bg=bg)
            f.append(f'<tr style="height:20.6pt">{fila}</tr>')
    f.append('<tr style="height:20.6pt">' + td("155pt", f"{total} min", "center", True, "#DDEBF7", cs=2)
             + td("510pt", "TIEMPO TOTAL DE ACTIVIDADES (sin almuerzo)", "center", True, "#DDEBF7", cs=2)
             + td(W[4], _hm(total), "center", True, "#DDEBF7") + "</tr>")
    tabla = f'<table class="MsoNormalTable" style="width:{TOT};border-collapse:collapse"><tbody>{"".join(f)}</tbody></table>'
    if tperd:
        tw = ["40pt", "330pt", "110pt"]; tt = "480pt"
        g = [titulo(e(tp_titulo), 3, tt, "12pt", "24pt")] if tp_titulo else []
        g.append('<tr style="height:24pt">' + "".join(td(tw[i], h, "center", True, "#2E75B6", "24pt")
                                                     for i, h in enumerate(["N°", "Concepto", "Tiempo"])) + "</tr>")
        for k, x in enumerate(tperd, 1):
            g.append('<tr style="height:20.6pt">' + td(tw[0], str(k), "center") + td(tw[1], e(x["concepto"]))
                     + td(tw[2], f'{x["minutos"]} min', "center") + "</tr>")
        s = sum(x["minutos"] for x in tperd)
        g.append('<tr style="height:20.6pt">' + td("370pt", "TOTAL TIEMPO PERDIDO", "right", True, "#DDEBF7", cs=2)
                 + td(tw[2], f"{s} min ({_hm(s)})" if s >= 60 else f"{s} min", "center", True, "#DDEBF7") + "</tr>")
        tabla += (f'<p class="MsoNormal"><br /></p><table class="MsoNormalTable" style="width:{tt};border-collapse:collapse">'
                  f'<tbody>{"".join(g)}</tbody></table>')
    cierre = f'<p class="MsoNormal"><br /><br /></p><p class="MsoNormal">{e(cfg.get("despedida", "Saludos;"))}</p>'
    return f'<div class="WordSection1">{saludo}{intro}{tabla}{cierre}</div>'


def main():
    acts_p, dest_p = Path(sys.argv[1]), Path(sys.argv[2])
    out = Path(sys.argv[3]) if len(sys.argv) > 3 else Path(".")
    out.mkdir(parents=True, exist_ok=True)
    data = json.loads(acts_p.read_text(encoding="utf-8"))
    cfg = json.loads(dest_p.read_text(encoding="utf-8"))
    fecha = date.fromisoformat(data["fecha"]); acts = data.get("actividades", [])
    tp = (data.get("tiempo_perdido_titulo", "INDICADOR DE TIEMPO PERDIDO"), data.get("tiempo_perdido_col3", "Solicitado por"))
    xlsx = out / f"Reporte_Diario_{fecha.isoformat()}.xlsx"
    if "bloques" in data:
        crear_excel_horario(fecha, data["bloques"], xlsx, data.get("tiempo_perdido"), tp[0])
        cuerpo = crear_html_horario(fecha, data["bloques"], cfg, data.get("tiempo_perdido"), tp[0])
    else:
        crear_excel(fecha, acts, xlsx, data.get("tiempo_perdido"), *tp)
        cuerpo = crear_html(fecha, acts, cfg, data.get("tiempo_perdido"), *tp)
    asunto = cfg.get("asunto", "Reporte diario de actividades – {fecha}").format(fecha=fecha_txt(fecha))
    rec = lambda lst: [{"emailAddress": {"address": x["correo"], "name": x.get("nombre", "")}} for x in lst]
    lote = {
        "tipo": "REPORTE_DIARIO",
        "fecha": fecha.isoformat(),
        "archivo_excel": xlsx.name,
        "mensaje": {
            "subject": asunto,
            "importance": "normal",
            "body": {"contentType": "HTML", "content": cuerpo},
            "toRecipients": rec(cfg["para"]),
            "ccRecipients": rec(cfg.get("cc", [])),
            "attachments": [{
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": xlsx.name,
                "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                "contentBytes": base64.b64encode(xlsx.read_bytes()).decode(),
            }],
        },
    }
    lp = out / f"LOTE_REPORTE_{fecha.strftime('%Y%m%d')}.json"
    lp.write_text(json.dumps(lote, ensure_ascii=False), encoding="utf-8")
    print(f"EXCEL {xlsx}\nLOTE {lp}")


if __name__ == "__main__":
    main()
