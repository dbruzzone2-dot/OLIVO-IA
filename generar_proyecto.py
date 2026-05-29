#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador de "Proyecto de Inversión" (ANEXO N°2) INDAP - Programa AFCI.
Reproduce EXACTAMENTE la estructura, orden de secciones y tablas del
"Formato oficial Proyecto inversion .docx", completando los campos a partir
de la informacion estructurada de cada usuario (extraida de su Plan de Accion).

Uso:  python3 generar_proyecto.py <ruta_json> <ruta_salida_docx>
"""
import json
import sys

import os

from docx import Document
from docx.shared import Pt, RGBColor, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

MEDIA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "formato", "media")


def add_logos(doc):
    """Inserta los logos del formato oficial en el encabezado:
    primera página -> Gobierno Regional de Atacama, USACH e INDAP;
    páginas siguientes -> Programa TAS e INDAP."""
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True

    def logo_row(container, imgs):
        # tabla sin bordes con un logo por celda, centrados
        t = container.add_table(rows=1, cols=len(imgs), width=Inches(6.5))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = True
        for cell, (path, w) in zip(t.rows[0].cells, imgs):
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if os.path.exists(path):
                p.add_run().add_picture(path, width=w)

    # encabezado primera página (portada)
    fh = sec.first_page_header
    fh.is_linked_to_previous = False
    logo_row(fh, [
        (os.path.join(MEDIA, "image3.png"), Cm(4.4)),   # Gobierno Regional de Atacama
        (os.path.join(MEDIA, "image1.png"), Cm(3.8)),   # USACH
        (os.path.join(MEDIA, "image2.png"), Cm(2.1)),   # INDAP - Min. Agricultura
    ])

    # encabezado páginas siguientes
    dh = sec.header
    dh.is_linked_to_previous = False
    logo_row(dh, [
        (os.path.join(MEDIA, "image4.png"), Cm(2.0)),   # Programa TAS
        (os.path.join(MEDIA, "image5.jpg"), Cm(3.4)),   # INDAP
    ])

# ---------------------------------------------------------------- helpers ----

AZUL = RGBColor(0x1F, 0x37, 0x64)
GRIS_ENC = "D9E1F2"


def set_cell_bg(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hexcolor)
    tcPr.append(shd)


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    th = OxmlElement('w:tblHeader')
    th.set(qn('w:val'), 'true')
    trPr.append(th)


def cell_text(cell, text, bold=False, size=9, align='left', color=None, bg=None):
    cell.text = ""
    p = cell.paragraphs[0]
    if align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'right':
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    parts = str(text).split("\n")
    for i, part in enumerate(parts):
        if i > 0:
            p.add_run().add_break()
        r = p.add_run(part)
        r.bold = bold
        r.font.size = Pt(size)
        if color is not None:
            r.font.color.rgb = color
    if bg:
        set_cell_bg(cell, bg)


def add_title(doc, text, size=14, color=AZUL, space_before=10, space_after=6, align='center'):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == 'center' else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = color
    return p


def add_par(doc, text, size=10, bold=False, align='left', space_after=4):
    p = doc.add_paragraph()
    if align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    return p


def styled_table(doc, rows, cols):
    t = doc.add_table(rows=rows, cols=cols)
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    return t


def g(d, key, default="No informado"):
    v = d.get(key)
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return default
    return v


def fmt(n):
    """Formato de moneda chileno: separador de miles con punto."""
    return "{:,.0f}".format(round(n)).replace(",", ".")


def compute_items(data):
    """Procesa data['plan_gastos'] -> lista de items con neto, iva, bruto.
    Cada item de entrada: {tipo, detalle, cantidad, unidad, bruto_unitario}.
    IVA chileno = 19%. bruto_total = cantidad * bruto_unitario."""
    items = []
    for it in data.get('plan_gastos', []):
        cant = it.get('cantidad', 1)
        bu = it.get('bruto_unitario', 0)
        bruto = round(cant * bu)
        neto = round(bruto / 1.19)
        iva = bruto - neto
        items.append({
            "tipo": it.get('tipo', ''),
            "detalle": it.get('detalle', ''),
            "cantidad": cant,
            "unidad": it.get('unidad', 'unidad'),
            "bruto_unitario": bu,
            "neto": neto,
            "iva": iva,
            "bruto": bruto,
        })
    return items


# ---------------------------------------------------------------- builder ----

def build(data, out_path):
    doc = Document()
    # margenes y fuente base
    st = doc.styles['Normal']
    st.font.name = 'Calibri'
    st.font.size = Pt(10)

    # logos institucionales del formato oficial (encabezados)
    add_logos(doc)

    # ---- procesamiento financiero del plan de inversion ----
    items = compute_items(data)
    total_bruto = sum(it['bruto'] for it in items)
    valor_total_txt = ("$ " + fmt(total_bruto)) if items else g(
        data, 'valor_bruto_total', "$ ____________  (a completar por el formulador)")

    # ============================== PORTADA ==============================
    add_title(doc, "PROYECTO DE INVERSIÓN", size=20, space_before=40, space_after=10)
    p = add_par(doc,
                "PROGRAMA TRANSFERENCIA TECNOLÓGICA E INVERSIÓN PRODUCTIVA "
                "PARA LA AGRICULTURA FAMILIAR CAMPESINA E INDÍGENA",
                size=12, bold=True, align='center', space_after=30)
    p.runs[0].font.color.rgb = AZUL

    add_par(doc, "Nombre Proyecto: " + g(data, 'nombre_proyecto'), size=13, bold=True, align='center', space_after=24)

    add_par(doc, "NOMBRE USUARIO: " + g(data, 'nombre'), size=12, bold=True, align='center', space_after=6)
    add_par(doc, "RUT: " + g(data, 'rut'), size=12, bold=True, align='center', space_after=18)

    add_par(doc, "Asesor Técnico de Terreno y Responsable Técnico de Formulación: "
                 + g(data, 'asesor'), size=11, align='center', space_after=4)
    add_par(doc, "Fono contacto: " + g(data, 'asesor_fono') + "    Mail: " + g(data, 'asesor_mail'),
            size=11, align='center', space_after=18)

    add_par(doc, "FECHA DE PRESENTACIÓN: " + g(data, 'fecha_presentacion', "____ / ____ / 2026"),
            size=11, bold=True, align='center', space_after=20)

    # recuadro foto usuario
    tfoto = styled_table(doc, 1, 1)
    tfoto.columns[0].width = Pt(220)
    cell_text(tfoto.rows[0].cells[0], "FOTO USUARIO\n(opcional)", align='center', size=10, color=RGBColor(0x80,0x80,0x80))
    tfoto.rows[0].cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_page_break()

    # ============== JUSTIFICACIÓN DE LA INVERSIÓN PRODUCTIVA ==============
    add_title(doc,
              "PROGRAMA TRANSFERENCIA TECNOLÓGICA E INVERSIÓN PRODUCTIVA "
              "PARA LA AGRICULTURA FAMILIAR CAMPESINA E INDÍGENA",
              size=11, space_before=6, space_after=8)
    add_title(doc, "Justificación de la inversión productiva", size=14, align='left')

    tj = styled_table(doc, 0, 4)

    def jrow(label1, val1, label2="", val2="", bold_label=True):
        row = tj.add_row().cells
        cell_text(row[0], label1, bold=bold_label, size=9, bg=GRIS_ENC)
        cell_text(row[1], val1, size=9)
        cell_text(row[2], label2, bold=bold_label, size=9, bg=GRIS_ENC if label2 else None)
        cell_text(row[3], val2, size=9)

    jrow("Nombre del Proyecto", g(data, 'nombre_proyecto'), "", "")
    jrow("Nombre Postulante", g(data, 'nombre'), "", "")
    jrow("RUT", g(data, 'rut'), "Usuario/a Joven", g(data, 'joven'))
    jrow("Edad", g(data, 'edad'), "Género", g(data, 'genero'))
    jrow("¿Pertenece a alguna etnia?", g(data, 'etnia'), "Cuál", g(data, 'etnia_cual', "-"))
    jrow("Nombre Representante Grupo", g(data, 'rep_grupo', "-"), "RUT Representante Grupo", g(data, 'rep_grupo_rut', "-"))
    jrow("Fono contacto usuario", g(data, 'fono'), "Categoría Usuario", g(data, 'categoria_usuario'))
    jrow("Comuna / Sector", g(data, 'comuna_sector'), "Rubro principal", g(data, 'rubro_principal'))
    jrow("Rol/es predio/s", g(data, 'rol'), "Rubro Secundario", g(data, 'rubro_secundario', "-"))
    jrow("Superficie del predio", g(data, 'superficie_predio'), "Superficie beneficiada", g(data, 'superficie_beneficiada'))
    jrow("Tipo de Tenencia", g(data, 'tenencia'), "Derechos de Agua", g(data, 'derechos_agua'))
    jrow("Hectáreas de nuevo riego beneficiadas (si corresponde)", g(data, 'ha_nuevo_riego', "-"),
         "Hectáreas equivalentes de riego (si corresponde)", g(data, 'ha_equiv_riego', "-"))
    jrow("¿Proyecto contribuye en seguridad de riego al almacenar agua?", g(data, 'seguridad_riego', "No"),
         "Volumen almacenado en m³", g(data, 'volumen_m3', "-"))
    jrow("Asesoría actual recibida", g(data, 'asesoria_actual'),
         "Proyecto incorpora energías renovables (ERNC)", g(data, 'ernc', "No"))
    jrow("Desarrollo prácticas agroecológicas", g(data, 'agroecol_desarrollo'),
         "Productor es orgánico", g(data, 'organico', "No"))
    jrow("Prácticas agroecológicas que desarrolla", g(data, 'agroecol_practicas'), "", "")

    # ejes estrategicos
    rowe = tj.add_row().cells
    cell_text(rowe[0], "Seleccione el o los ejes estratégicos de INDAP que este proyecto se vincula",
              bold=True, size=9, bg=GRIS_ENC)
    a = rowe[0].merge(rowe[1]).merge(rowe[2]).merge(rowe[3])
    ejes = data.get('ejes_estrategicos', [])
    def chk(nombre):
        return ("☒ " if nombre in ejes else "☐ ") + nombre
    rowe2 = tj.add_row().cells
    cell_text(rowe2[0].merge(rowe2[1]),
              chk("Agricultura sostenible y resiliente") + "\n" + chk("Mercados inclusivos"), size=9)
    cell_text(rowe2[2].merge(rowe2[3]),
              chk("Transformación participativa y asociativa") + "\n" + chk("Fortalecimiento y modernización de INDAP"), size=9)

    rowi = tj.add_row().cells
    mi = rowi[0].merge(rowi[1]).merge(rowi[2]).merge(rowi[3])
    cell_text(mi, "Indicador que se aborda con la inversión productiva", bold=True, size=9, bg=GRIS_ENC)
    rowi_v = tj.add_row().cells
    miv = rowi_v[0].merge(rowi_v[1]).merge(rowi_v[2]).merge(rowi_v[3])
    cell_text(miv, g(data, 'indicador'), size=9)

    # ===================== RESUMEN DEL PROYECTO ==========================
    add_title(doc, "Resumen del proyecto", size=13, align='left')
    tr = styled_table(doc, 0, 1)
    h = tr.add_row().cells[0]
    cell_text(h, "Justificación del Proyecto de inversión (situación actual, problemas detectados, "
                 "solución(es) propuesta(s), descripción del proyecto)", bold=True, size=9, bg=GRIS_ENC)
    c = tr.add_row().cells[0]
    cell_text(c, g(data, 'justificacion'), size=10)
    h2 = tr.add_row().cells[0]
    cell_text(h2, "Valor bruto total del Proyecto ($)", bold=True, size=9, bg=GRIS_ENC)
    cell_text(tr.add_row().cells[0], valor_total_txt, bold=True, size=10)

    # ===================== PROYECTO DE INVERSIÓN =========================
    add_title(doc, "Proyecto de inversión", size=13, align='left')
    ti = styled_table(doc, 1, 5)
    hdr = ti.rows[0].cells
    for i, t in enumerate(["Tipo de Inversión", "Descripción de la inversión", "Cantidad", "Unidad", "Valor bruto ($)"]):
        cell_text(hdr[i], t, bold=True, size=9, align='center', bg=GRIS_ENC)
    set_repeat_header(ti.rows[0])
    tipos = ["Maquinaria", "Infraestructura", "Equipamiento",
             "Insumos - Material vegetal o animal", "Mano de obra/Flete",
             "Aporte pecuniario", "Aporte no pecuniario"]
    for tp in tipos:
        tp_items = [it for it in items if it['tipo'] == tp]
        if tp_items:
            for it in tp_items:
                r = ti.add_row().cells
                cell_text(r[0], tp, bold=True, size=9, bg=GRIS_ENC)
                cell_text(r[1], it['detalle'], size=9)
                cell_text(r[2], str(it['cantidad']), size=9, align='center')
                cell_text(r[3], it['unidad'], size=9, align='center')
                cell_text(r[4], "$ " + fmt(it['bruto']), size=9, align='right')
        else:
            r = ti.add_row().cells
            cell_text(r[0], tp, bold=True, size=9, bg=GRIS_ENC)
            for i in range(1, 5):
                cell_text(r[i], "", size=9)
    # fila total
    rtot = ti.add_row().cells
    cell_text(rtot[0].merge(rtot[1]).merge(rtot[2]).merge(rtot[3]), "VALOR BRUTO TOTAL ($)",
              bold=True, size=9, align='right', bg=GRIS_ENC)
    cell_text(rtot[4], ("$ " + fmt(total_bruto)) if items else "", bold=True, size=9, align='right', bg=GRIS_ENC)

    # ============== PROPUESTA DE LABORES AGROECOLÓGICAS ==================
    add_title(doc, "Propuesta de labores agroecológicas", size=13, align='left')
    ta = styled_table(doc, 1, 2)
    cell_text(ta.rows[0].cells[0], "Propuesta de labores agroecológicas potenciales", bold=True, size=9, align='center', bg=GRIS_ENC)
    cell_text(ta.rows[0].cells[1], "Medio de verificación", bold=True, size=9, align='center', bg=GRIS_ENC)
    for lab in data.get('labores_agroecologicas', []):
        r = ta.add_row().cells
        cell_text(r[0], lab.get('labor', ''), size=9)
        cell_text(r[1], lab.get('verificador', ''), size=9)

    # fotos situacion actual
    tf = styled_table(doc, 2, 1)
    cell_text(tf.rows[0].cells[0], "Fotos de la situación actual (mínimo 1 – máximo 5)", bold=True, size=9, align='center', bg=GRIS_ENC)
    cell_text(tf.rows[1].cells[0], "[Insertar fotografías]", size=9, align='center', color=RGBColor(0x80,0x80,0x80))

    # ========================= INFORME TÉCNICO ===========================
    add_title(doc, "Informe técnico", size=14, align='left')
    tt = styled_table(doc, 0, 1)
    def secrow(label, value):
        cell_text(tt.add_row().cells[0], label, bold=True, size=10, bg=GRIS_ENC)
        cell_text(tt.add_row().cells[0], value, size=10)
    secrow("Antecedentes Técnicos\n(Descripción del sitio productivo, producción que se está llevando a cabo, "
           "entre otras que se pueda evidenciar la problemática a abordar).",
           g(data, 'antecedentes_tecnicos'))
    secrow("Antecedentes Legales\n(Describir tipo de tenencia de las tierras y de las aguas, indicando superficie "
           "total (ha), sector, caudal de agua usada, canal/origen del agua, localización del pozo).",
           g(data, 'antecedentes_legales'))
    secrow("Otros", g(data, 'otros', "No informado"))
    secrow("Localización GPS (ej. 34°27'14.2\"S 71°04'25.6\"W)", g(data, 'localizacion_gps'))

    # planos / croquis
    tc = styled_table(doc, 2, 1)
    cell_text(tc.rows[0].cells[0], "Planos y/o Croquis de Inversión (infraestructura / construcciones)",
              bold=True, size=9, align='center', bg=GRIS_ENC)
    cell_text(tc.rows[1].cells[0], "[Insertar planos o croquis según corresponda]", size=9, align='center',
              color=RGBColor(0x80,0x80,0x80))

    # =========================== CARTA GANTT =============================
    add_title(doc, "Carta Gantt", size=13, align='left')
    add_par(doc, "Plazo máximo de ejecución: octubre 2026", size=10, bold=True)
    tg = styled_table(doc, 2, 8)
    # encabezado
    hc = tg.rows[0].cells
    cell_text(hc[0], "Actividad", bold=True, size=9, align='center', bg=GRIS_ENC)
    cell_text(hc[1], "Mes inicio", bold=True, size=9, align='center', bg=GRIS_ENC)
    cell_text(hc[2], "Mes término", bold=True, size=9, align='center', bg=GRIS_ENC)
    mcell = hc[3].merge(hc[4]).merge(hc[5]).merge(hc[6]).merge(hc[7])
    cell_text(mcell, "Meses", bold=True, size=9, align='center', bg=GRIS_ENC)
    hc2 = tg.rows[1].cells
    cell_text(hc2[0], "", size=9, bg=GRIS_ENC)
    cell_text(hc2[1], "", size=9, bg=GRIS_ENC)
    cell_text(hc2[2], "", size=9, bg=GRIS_ENC)
    for i, m in enumerate(["1", "2", "3", "4", "5"]):
        cell_text(hc2[3 + i], m, bold=True, size=9, align='center', bg=GRIS_ENC)
    gantt = [
        ("Presentación proyecto", "Mes 1", "Mes 1", ["X", "", "", "", ""]),
        ("Aprobación del proyecto", "Mes 1", "Mes 1", ["X", "", "", "", ""]),
        ("Compra de materiales", "Mes 2", "Mes 3", ["", "X", "X", "", ""]),
        ("Ejecución del proyecto (máx oct. 2026)", "Mes 3", "Mes 4", ["", "", "X", "X", ""]),
        ("Rendición y entrega de declaración jurada de ejecución proyecto", "Mes 5", "Mes 5", ["", "", "", "", "X"]),
    ]
    for act, ini, fin, marks in gantt:
        r = tg.add_row().cells
        cell_text(r[0], act, size=9)
        cell_text(r[1], ini, size=9, align='center')
        cell_text(r[2], fin, size=9, align='center')
        for i, mk in enumerate(marks):
            cell_text(r[3 + i], mk, size=9, align='center')

    # ====================== DETALLE PLAN DE GASTOS =======================
    # Seccion 11: formato tal cual para completar.
    add_title(doc, "Detalle de plan de gastos", size=13, align='left')
    tp = styled_table(doc, 1, 7)
    cab = ["Detalle (1)", "Unidad medida", "Cantidad", "Valor Unitario ($)",
           "Total Neto ($)", "IVA ($)", "Total Bruto ($)"]
    for i, t in enumerate(cab):
        cell_text(tp.rows[0].cells[i], t, bold=True, size=9, align='center', bg=GRIS_ENC)
    set_repeat_header(tp.rows[0])
    if items:
        for it in items:
            r = tp.add_row().cells
            cell_text(r[0], it['detalle'], size=9)
            cell_text(r[1], it['unidad'], size=9, align='center')
            cell_text(r[2], str(it['cantidad']), size=9, align='center')
            cell_text(r[3], "$ " + fmt(it['bruto_unitario']), size=9, align='right')
            cell_text(r[4], "$ " + fmt(it['neto']), size=9, align='right')
            cell_text(r[5], "$ " + fmt(it['iva']), size=9, align='right')
            cell_text(r[6], "$ " + fmt(it['bruto']), size=9, align='right')
        tot_neto = sum(it['neto'] for it in items)
        tot_iva = sum(it['iva'] for it in items)
        rt = tp.add_row().cells
        cell_text(rt[0], "TOTAL PROYECTO", bold=True, size=9, bg=GRIS_ENC)
        cell_text(rt[1], "", size=9, bg=GRIS_ENC)
        cell_text(rt[2], "", size=9, bg=GRIS_ENC)
        cell_text(rt[3], "", size=9, bg=GRIS_ENC)
        cell_text(rt[4], "$ " + fmt(tot_neto), bold=True, size=9, align='right', bg=GRIS_ENC)
        cell_text(rt[5], "$ " + fmt(tot_iva), bold=True, size=9, align='right', bg=GRIS_ENC)
        cell_text(rt[6], "$ " + fmt(total_bruto), bold=True, size=9, align='right', bg=GRIS_ENC)
    else:
        for _ in range(6):
            r = tp.add_row().cells
            for i in range(7):
                cell_text(r[i], "", size=9)
        rt = tp.add_row().cells
        cell_text(rt[0], "TOTAL PROYECTO", bold=True, size=9, bg=GRIS_ENC)
        for i in range(1, 7):
            cell_text(rt[i], "", size=9, bg=GRIS_ENC)

    # ====================== RESUMEN FINANCIAMIENTO =======================
    add_title(doc, "Resumen financiamiento del proyecto", size=13, align='left')
    tfin = styled_table(doc, 0, 3)
    def frow(a, b, c, bold=False, bg=None):
        r = tfin.add_row().cells
        cell_text(r[0], a, bold=bold, size=9, bg=bg)
        cell_text(r[1], b, bold=bold, size=9, bg=bg)
        cell_text(r[2], c, bold=bold, size=9, bg=bg)
    # incentivo AFCI: hasta el 100% con tope de $5.000.000
    incentivo = min(total_bruto, 5000000) if items else 0
    aporte_propio = max(total_bruto - 5000000, 0) if items else 0
    monto_txt = ("$ " + fmt(total_bruto)) if items else "____________"
    frow("Valor bruto total de la inversión productiva ($)", "Incentivo programa AFCI", "Aporte propio", bold=True, bg=GRIS_ENC)
    frow(monto_txt, ("$ " + fmt(incentivo)) if items else "", ("$ " + fmt(aporte_propio)) if items else "")
    frow("Aplica si el valor bruto total de la inversión es superior a $5.000.000",
         "Hasta el 100% del valor bruto total de la inversión con tope de $5.000.000", "", bg=GRIS_ENC)
    frow("Recursos propios ($)", "Crédito INDAP ($)", "", bold=True, bg=GRIS_ENC)
    frow("$ " + fmt(aporte_propio) if items else "0", "0",
         "Aporte en dinero (incluye otras fuentes de financiamiento, no INDAP); en caso de solicitar crédito, indicar monto")
    add_par(doc, "Deben ser coherentes con la(s) cotización(es) presentada(s).", size=9)

    doc.save(out_path)
    print("OK ->", out_path)


if __name__ == "__main__":
    with open(sys.argv[1], encoding="utf-8") as f:
        data = json.load(f)
    build(data, sys.argv[2])
