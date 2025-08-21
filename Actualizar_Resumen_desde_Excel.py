#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# Genera 'Resumen_Evaluacion_Idea_Negocio.pptx' a partir de 'Plantilla_Evaluacion_Idea_Negocio.xlsx'
from datetime import date, timedelta
from openpyxl import load_workbook
from pptx import Presentation

excel_path = "Plantilla_Evaluacion_Idea_Negocio.xlsx"
pptx_path = "Resumen_Evaluacion_Idea_Negocio.pptx"

wb2 = load_workbook(excel_path, data_only=True)

def read_cell(sheet, etiqueta):
    ws = wb2[sheet]
    for row in ws.iter_rows(min_row=1, max_col=2):
        if row[0].value == etiqueta:
            return row[1].value
    return ""

idea = read_cell("Resumen", "Nombre de la idea") or "Idea de Negocio"
frase = read_cell("Resumen", "Propuesta en una frase") or "Propuesta de valor en una frase"
inicio = read_cell("Resumen", "Fecha inicio (AAAA-MM-DD)") or str(date.today())
fin = read_cell("Resumen", "Fecha fin (AAAA-MM-DD)") or str(date.today() + timedelta(days=4))
icp = read_cell("Resumen", "Perfil de cliente ideal (ICP)") or "ICP"
whynow = read_cell("Resumen", "¿Por qué ahora?") or "Motivo de oportunidad"

ue = wb2["Economía Unitaria"]
def get_val(ws, etiqueta):
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=2):
        if str(row[0].value).strip() == etiqueta:
            return row[1].value
    return None

precio = get_val(ue, "Precio por unidad/usuario (€)") or 0
cogs = get_val(ue, "COGS por unidad (€)") or 0
margen_eur = get_val(ue, "Margen Bruto (€)") or (precio - cogs if (precio and cogs) else 0)
try:
    margen_pct = float(get_val(ue, "Margen Bruto %")) if get_val(ue, "Margen Bruto %") is not None else 0.0
except Exception:
    margen_pct = 0.0
cac = get_val(ue, "CAC estimado (€)") or 0
payback = get_val(ue, "Payback (meses)") or 0
ltv = get_val(ue, "LTV (€)") or 0
ltv_cac = get_val(ue, "LTV/CAC") or 0

sc = wb2["Puntuación"]
total = sc[f"D{2 + 11 + 1}"].value or 0
decision = sc["F2"].value or "TBD"

comp_ws = wb2["Competidores"]
competidores = []
for r in range(2, comp_ws.max_row + 1):
    nombre = comp_ws[f"A{r}"].value
    precio_c = comp_ws[f"D{r}"].value
    if nombre:
        competidores.append((nombre, precio_c))
    if len(competidores) >= 3:
        break

risk_ws = wb2["Riesgos"]
riesgos = []
for r in range(2, min(12, risk_ws.max_row + 1)):
    riesgo = risk_ws[f"B{r}"].value
    if riesgo:
        riesgos.append(riesgo)
    if len(riesgos) >= 3:
        break

val_ws = wb2["Validación"]
validacion = {
    "Tipo": val_ws["A2"].value or "",
    "CTR %": val_ws["C2"].value or 0,
    "Lead %": val_ws["E2"].value or 0,
    "Reserva %": val_ws["G2"].value or 0,
    "LOIs": val_ws["H2"].value or 0,
    "Estado": val_ws["E16"].value or "TBD"
}

prs = Presentation()
title = prs.slides.add_slide(prs.slide_layouts[0])
title.shapes.title.text = idea
title.placeholders[1].text = f"{frase}\nSemana: {inicio} → {fin}"

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Problema e ICP"
tf = s.shapes.placeholders[1].text_frame
tf.text = f"ICP: {icp}"
p = tf.add_paragraph(); p.text = f"¿Por qué ahora?: {whynow}"; p.level = 0
if riesgos:
    p = tf.add_paragraph(); p.text = "Principales riesgos:"; p.level = 0
    for r in riesgos:
        pp = tf.add_paragraph(); pp.text = f"• {r}"; pp.level = 1

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Mercado y Competencia"
tf = s.shapes.placeholders[1].text_frame
if competidores:
    tf.text = "Top competidores / alternativas:"
    for n, pr in competidores:
        p = tf.add_paragraph(); p.text = f"• {n} — Precio: {pr if pr is not None else 'N/D'}"; p.level = 1
else:
    tf.text = "Añade competidores en 'Competidores'."

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Economía Unitaria (Titulares)"
tf = s.shapes.placeholders[1].text_frame
tf.text = f"Precio: €{precio} | COGS: €{cogs}"
p = tf.add_paragraph(); p.text = f"Margen Bruto: €{margen_eur}  ({round(margen_pct*100,1) if margen_pct else 0}%)"; p.level = 0
p = tf.add_paragraph(); p.text = f"CAC: €{cac} | Payback: {payback} meses"; p.level = 0
p = tf.add_paragraph(); p.text = f"LTV: €{ltv} | LTV/CAC: {ltv_cac}"; p.level = 0

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Validación"
tf = s.shapes.placeholders[1].text_frame
tf.text = f"Test: {validacion['Tipo']}"
p = tf.add_paragraph(); p.text = f"CTR: {validacion['CTR %']} | Lead: {validacion['Lead %']}"; p.level = 0
p = tf.add_paragraph(); p.text = f"Reserva: {validacion['Reserva %']} | LOIs: {validacion['LOIs']}"; p.level = 0
p = tf.add_paragraph(); p.text = f"Estado vs umbrales: {validacion['Estado']}"; p.level = 0

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Scorecard y Decisión"
tf = s.shapes.placeholders[1].text_frame
tf.text = f"Puntuación ponderada total: {total}"
p = tf.add_paragraph(); p.text = f"Decisión: {decision}"; p.level = 0
p = tf.add_paragraph(); p.text = "Rellena la hoja 'Puntuación' para actualizar."; p.level = 0

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Hoja de Ruta (90 días)"
tf = s.shapes.placeholders[1].text_frame
road = wb2["Hoja de Ruta"]
has_any = False
for r in range(2, road.max_row + 1):
    nom = road[f"A{r}"].value or f"Hito {r-1}"
    fechas = road[f"B{r}"].value or ""
    met = road[f"C{r}"].value or ""
    if nom or fechas or met:
        has_any = True
        p = tf.add_paragraph(); p.text = f"• {nom} — {fechas} — Objetivo: {met}"; p.level = 0
if not has_any:
    tf.text = "Añade hitos en 'Hoja de Ruta'."

prs.save(pptx_path)
print("Presentación actualizada en", pptx_path)
