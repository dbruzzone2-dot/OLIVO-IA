#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Rellena el FORMATO OFICIAL (plantilla .docx) con los datos de cada usuario,
ajustandose perfectamente a su estructura. Deja en blanco toda la parte
financiera (Proyecto de inversion, Detalle de plan de gastos, Valor bruto total
y Resumen financiamiento) y mantiene la Carta Gantt del formato."""
import json, os, shutil, glob, sys
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

PLANTILLA = "/root/.claude/uploads/ce5b7c6f-8410-4163-aac6-806972c83007/d8732fb9-Formato_oficial__Proyecto_inversion_.docx"

SALIDA = {
 "bruno": "BRUNO BARAQUI RISSI", "maria_rojas": "MARIA ROJAS MIRANDA",
 "maria_rodriguez": "MARIA RODRIGUEZ AROSTICA", "pedro_campillay": "PEDRO CAMPILLAY",
 "daniza_olivares": "DANIZA OLIVARES", "rene_espinoza": "RENE ESPINOZA",
 "nancy_herrera": "NANY HERRERA VILLALOBOS", "raul_villalobos": "RAUL VILLALOBOS",
 "ines_villegas": "INES VILLEGAS", "catalina_herrera": "CATALINA HERRERA MARAMBIO",
 "nicolas_bordones": "NICOLAS BORDONES", "wilson_rojas": "WILSON ROJAS CAMPILLAY",
 "juana_campillay": "JUANA CAMPILLAY", "salvador_pena": "SALVADOR PEÑA",
 "jorge_campillay": "JORGE CAMPILLAY", "leonor_rojas": "LEONOR ROJAS MIRANDA",
 "gubier_cayo": "GUBIER CAYO", "leonel_huanchicay": "LEONEL HUANCHICAY",
 "nilda_herrera": "NILDA HERRERA VILLALOBOS",
}


def uniq(row):
    seen, out = [], []
    for c in row.cells:
        if c._tc not in seen:
            seen.append(c._tc); out.append(c)
    return out


def set_cell(cell, text, bold=False, center=False, size=9):
    cell.text = ""
    p = cell.paragraphs[0]
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    parts = str(text).split("\n")
    for i, part in enumerate(parts):
        if i > 0:
            p.add_run().add_break()
        r = p.add_run(part)
        r.bold = bold
        r.font.size = Pt(size)


def set_par(p, text):
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.add_run(text)


def si(v):
    return str(v).strip().lower().startswith("s")


def fill(data, out_path):
    doc = Document(PLANTILLA)

    # ----------------- PORTADA (parrafos) -----------------
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "Nombre Proyecto":
            set_par(p, data.get("nombre_proyecto", ""))
        elif t.startswith("NOMBRE USUARIO"):
            set_par(p, "NOMBRE USUARIO: " + data.get("nombre", ""))
        elif t.startswith("RUT :") or t.startswith("RUT:"):
            set_par(p, "RUT: " + data.get("rut", ""))
        elif t.startswith("Asesor Técnico"):
            set_par(p, "Asesor Técnico de Terreno y Responsable Técnico de Formulación: " + data.get("asesor", ""))
        elif t.startswith("Fono contacto"):
            set_par(p, "Fono contacto: " + data.get("asesor_fono", "") + "          Mail: " + data.get("asesor_mail", ""))
        elif t.startswith("FECHA DE PRESENTACIÓN"):
            set_par(p, "FECHA DE PRESENTACIÓN:      /        / 2026")

    T = doc.tables

    # ----------------- TABLA 1: Justificacion -----------------
    t1 = T[1]
    R = [uniq(r) for r in t1.rows]
    set_cell(R[0][1], data.get("nombre_proyecto", ""))
    set_cell(R[1][1], data.get("nombre", ""))
    # RUT + Joven + Edad
    set_cell(R[2][1], data.get("rut", ""))
    if si(data.get("joven", "No")):
        set_cell(R[2][4], "X", bold=True, center=True)
    else:
        set_cell(R[3][4], "X", bold=True, center=True)
    set_cell(R[2][5], "Edad: " + str(data.get("edad", "")))
    # Genero + Etnia + Cual
    set_cell(R[4][1], data.get("genero", ""))
    if si(data.get("etnia", "No")):
        set_cell(R[4][4], "X", bold=True, center=True)
        set_cell(R[4][5], "Cuál: " + data.get("etnia_cual", ""))
    else:
        set_cell(R[5][4], "X", bold=True, center=True)
    # Representante grupo
    set_cell(R[6][1], data.get("rep_grupo", "-"))
    set_cell(R[6][3], data.get("rep_grupo_rut", "-"))
    # Fono + Categoria
    set_cell(R[7][1], data.get("fono", ""))
    set_cell(R[7][3], data.get("categoria_usuario", ""))
    # Comuna + Rubro principal
    set_cell(R[8][1], data.get("comuna_sector", ""))
    set_cell(R[8][3], data.get("rubro_principal", ""))
    # Rol + Rubro secundario
    set_cell(R[9][1], data.get("rol", ""))
    set_cell(R[9][3], data.get("rubro_secundario", "-"))
    # Superficie
    set_cell(R[10][1], data.get("superficie_predio", ""))
    set_cell(R[10][3], data.get("superficie_beneficiada", ""))
    # Tenencia + Derechos agua (X bajo SI / NO en fila r12)
    set_cell(R[11][1], data.get("tenencia", ""))
    if si(data.get("derechos_agua", "SÍ")):
        set_cell(R[12][3], "X", bold=True, center=True)
    else:
        set_cell(R[12][4], "X", bold=True, center=True)
    # Hectareas nuevo riego / equivalentes
    set_cell(R[13][1], data.get("ha_nuevo_riego", "-"))
    set_cell(R[13][3], data.get("ha_equiv_riego", "-"))
    # Seguridad de riego (X bajo SI/NO en r15) + volumen (r14 u4)
    seg = data.get("seguridad_riego", "No informado")
    if si(seg):
        set_cell(R[15][1], "X", bold=True, center=True)
    elif str(seg).strip().lower().startswith("no") and "informado" not in str(seg).lower():
        set_cell(R[15][2], "X", bold=True, center=True)
    set_cell(R[14][4], data.get("volumen_m3", "-"))
    # Asesoria actual + ERNC (X bajo SI/NO en r17)
    set_cell(R[16][1], data.get("asesoria_actual", ""))
    ernc = data.get("ernc", "No informado")
    if si(ernc):
        set_cell(R[17][3], "X", bold=True, center=True)
    elif str(ernc).strip().lower().startswith("no") and "informado" not in str(ernc).lower():
        set_cell(R[17][4], "X", bold=True, center=True)
    # Practicas agroecologicas (fila r19: bajo SI/NO, Ocasional, Permanente)
    ag = str(data.get("agroecol_desarrollo", "")).lower()
    set_cell(R[19][1], "Sí" if si(ag) else "No")
    if "ocasional" in ag:
        set_cell(R[19][2], "X", bold=True, center=True)
    if "permanente" in ag:
        set_cell(R[19][3], "X", bold=True, center=True)
    # Productor organico (r19 u5 bajo SI/NO)
    set_cell(R[19][5], "Sí" if si(data.get("organico", "No")) else "No")
    # Practicas que desarrolla
    set_cell(R[20][1], data.get("agroecol_practicas", ""))
    # Ejes estrategicos (X en celda checkbox previa a cada eje)
    ejes = data.get("ejes_estrategicos", [])
    if "Agricultura sostenible y resiliente" in ejes:
        set_cell(R[22][0], "X", bold=True, center=True)
    if "Transformación participativa y asociativa" in ejes:
        set_cell(R[22][2], "X", bold=True, center=True)
    if "Mercados inclusivos" in ejes:
        set_cell(R[23][0], "X", bold=True, center=True)
    if "Fortalecimiento y modernización de INDAP" in ejes:
        set_cell(R[23][2], "X", bold=True, center=True)
    # Indicador (r25)
    set_cell(R[25][0], data.get("indicador", ""), size=10)

    # ----------------- TABLA 2: Resumen del proyecto -----------------
    t2 = T[2]
    # justificacion SIN el parrafo financiero ("El plan de inversion...")
    just = data.get("justificacion", "").split("\n\nEl plan de inversión propuesto contempla")[0].strip()
    set_cell(uniq(t2.rows[1])[0], just, size=10)
    # r2 "Valor bruto total" -> SE DEJA EN BLANCO

    # ----------------- TABLA 4: Labores agroecologicas -----------------
    t4 = T[4]
    labs = data.get("labores_agroecologicas", [])
    for i, lab in enumerate(labs[:3], start=1):
        if i < len(t4.rows):
            set_cell(t4.rows[i].cells[0], lab.get("labor", ""))
            set_cell(t4.rows[i].cells[1], lab.get("verificador", ""))

    # ----------------- TABLA 6: Informe tecnico -----------------
    t6 = T[6]
    set_cell(uniq(t6.rows[1])[0], data.get("antecedentes_tecnicos", ""), size=10)
    set_cell(uniq(t6.rows[3])[0], data.get("antecedentes_legales", ""), size=10)
    set_cell(uniq(t6.rows[5])[0], data.get("otros", "No informado"), size=10)
    set_cell(uniq(t6.rows[6])[1], data.get("localizacion_gps", "No informado"))

    # TABLA 3 (Proyecto de inversion), TABLA 9 (Carta Gantt),
    # TABLA 10 (Detalle de gastos) y TABLA 11 (Financiamiento): SE DEJAN COMO EL FORMATO.

    doc.save(out_path)
    print("OK ->", out_path)


if __name__ == "__main__":
    keys = sys.argv[1:] if len(sys.argv) > 1 else list(SALIDA.keys())
    for key in keys:
        with open(f"data/{key}.json", encoding="utf-8") as f:
            data = json.load(f)
        fill(data, f"out/Proyecto Inversion - {SALIDA[key]}.docx")
