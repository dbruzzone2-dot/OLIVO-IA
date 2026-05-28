#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Inyecta el plan de inversion (plan_gastos) en cada JSON de usuario,
ajustado al tope AFCI de $5.000.000, y regenera los .docx.
Valores brutos referenciales de mercado (deben respaldarse con cotizaciones)."""
import json
import subprocess
import os

U = "unidad"
G = "global"
S = "servicio"

# (tipo, detalle, cantidad, unidad, bruto_unitario) -> suma = 5.000.000
PLANES = {
 "bruno": [
   ("Maquinaria", "Mini tractor 18 HP con implementos para labores agrícolas", 1, U, 3500000),
   ("Infraestructura", "Bodega de maquinarias y herramientas", 1, G, 1350000),
   ("Mano de obra/Flete", "Flete y traslado de equipos", 1, S, 150000),
 ],
 "maria_rojas": [
   ("Maquinaria", "Motocultor equipado", 1, U, 1600000),
   ("Infraestructura", "Galpón con mini packing para postcosecha", 1, G, 2000000),
   ("Equipamiento", "Sistema de riego presurizado móvil", 1, U, 1250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "maria_rodriguez": [
   ("Maquinaria", "Motocultor 7 HP para preparación de suelo", 1, U, 1500000),
   ("Infraestructura", "Container bodega para almacenamiento de cosecha", 1, G, 2200000),
   ("Equipamiento", "Sistema de riego presurizado solar", 1, U, 1150000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "pedro_campillay": [
   ("Infraestructura", "Container bodega para frutas y herramientas", 1, G, 2300000),
   ("Equipamiento", "Sistema de riego presurizado móvil con energía solar", 1, U, 2000000),
   ("Insumos - Material vegetal o animal", "Plantación de frutales (plantas e insumos)", 1, G, 550000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "daniza_olivares": [
   ("Maquinaria", "Chipeadora para manejo de residuos de poda", 1, U, 1700000),
   ("Equipamiento", "Motopulverizadora para manejo sanitario", 1, U, 800000),
   ("Equipamiento", "Sistema de riego tecnificado", 1, U, 2350000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "rene_espinoza": [
   ("Maquinaria", "Motocultivador para labores agrícolas", 1, U, 1600000),
   ("Infraestructura", "Bodega agrícola para almacenamiento", 1, G, 2400000),
   ("Insumos - Material vegetal o animal", "Plantación de carozos (plantas e insumos)", 1, G, 850000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "nancy_herrera": [
   ("Equipamiento", "Tecnificación de riego presurizado", 1, U, 1800000),
   ("Infraestructura", "Infraestructura de postcosecha (selección y almacenamiento)", 1, G, 1500000),
   ("Equipamiento", "Equipamiento para poda y cosecha", 1, U, 600000),
   ("Equipamiento", "Implementación agroindustrial básica (aceite de oliva)", 1, U, 700000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (fertilizantes e insumos)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "raul_villalobos": [
   ("Equipamiento", "Tecnificación de riego presurizado", 1, U, 1800000),
   ("Infraestructura", "Infraestructura de postcosecha (selección y almacenamiento)", 1, G, 1500000),
   ("Equipamiento", "Equipamiento para poda y cosecha", 1, U, 600000),
   ("Equipamiento", "Implementación agroindustrial básica (aceite de oliva)", 1, U, 700000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (fertilizantes e insumos)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "ines_villegas": [
   ("Maquinaria", "Motocultor para labores agrícolas", 1, U, 1600000),
   ("Infraestructura", "Galpón para minipacking", 1, G, 2000000),
   ("Infraestructura", "Estanque acumulador de agua", 1, G, 1250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "catalina_herrera": [
   ("Infraestructura", "Mejoramiento y terminación de sala de proceso (cumplimiento sanitario)", 1, G, 2800000),
   ("Equipamiento", "Equipamiento y utensilios de sala de proceso (cocina industrial, ollas, envasadora)", 1, G, 2050000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "nicolas_bordones": [
   ("Maquinaria", "Maquinaria agrícola para corte y manejo (segadora)", 1, U, 1800000),
   ("Infraestructura", "Bodega de almacenamiento predial", 1, G, 1700000),
   ("Equipamiento", "Tecnificación de riego", 1, U, 1100000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (semillas, fertilizantes e insumos)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "wilson_rojas": [
   ("Equipamiento", "Cámara frigorífica para conservación de quesos", 1, U, 2500000),
   ("Infraestructura", "Galpón ganadero para manejo y resguardo animal", 1, G, 1500000),
   ("Infraestructura", "Bodega de forraje", 1, G, 850000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "juana_campillay": [
   ("Maquinaria", "Motocultor equipado", 1, U, 1600000),
   ("Infraestructura", "Mini packing y bodega para acopio y postcosecha", 1, G, 1500000),
   ("Equipamiento", "Sistema de riego presurizado móvil", 1, U, 1300000),
   ("Equipamiento", "Herramientas agrícolas", 1, G, 200000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (insumos y fertilización)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "salvador_pena": [
   ("Infraestructura", "Construcción de bodega para insumos y herramientas", 1, G, 1600000),
   ("Infraestructura", "Implementación de sala de proceso (valor agregado)", 1, G, 1800000),
   ("Equipamiento", "Sistema de riego con energía solar", 1, U, 1450000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "jorge_campillay": [
   ("Maquinaria", "Motocultor equipado", 1, U, 1500000),
   ("Infraestructura", "Galpón con mini packing para postcosecha de nuez", 1, G, 1700000),
   ("Equipamiento", "Sistema de riego tecnificado por goteo", 1, U, 1400000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (insumos y fertilización)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "leonor_rojas": [
   ("Maquinaria", "Motocultor equipado", 1, U, 1600000),
   ("Infraestructura", "Mini packing y bodega para manejo y acopio", 1, G, 1600000),
   ("Equipamiento", "Sistema de riego tecnificado presurizado", 1, U, 1400000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (insumos agrícolas)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "gubier_cayo": [
   ("Insumos - Material vegetal o animal", "Reproductor bovino de raza (mejoramiento genético)", 1, U, 2000000),
   ("Maquinaria", "Implementos para forraje (segadora, rastrillo y arado cincel)", 1, U, 1700000),
   ("Infraestructura", "Bodega de almacenamiento de forraje", 1, G, 1000000),
   ("Equipamiento", "Equipamiento sanitario animal", 1, G, 150000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "leonel_huanchicay": [
   ("Maquinaria", "Motocultor equipado", 1, U, 1500000),
   ("Infraestructura", "Galpón con mini packing para postcosecha de nuez", 1, G, 1700000),
   ("Equipamiento", "Sistema de riego presurizado tecnificado", 1, U, 1400000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (insumos y fertilización)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
 "nilda_herrera": [
   ("Equipamiento", "Tecnificación de riego presurizado", 1, U, 1800000),
   ("Infraestructura", "Infraestructura de postcosecha (selección y almacenamiento)", 1, G, 1500000),
   ("Equipamiento", "Equipamiento para poda y cosecha", 1, U, 600000),
   ("Equipamiento", "Implementación agroindustrial básica (aceite de oliva)", 1, U, 700000),
   ("Insumos - Material vegetal o animal", "Capital de trabajo (fertilizantes e insumos)", 1, G, 250000),
   ("Mano de obra/Flete", "Flete y traslado", 1, S, 150000),
 ],
}

# nombre de salida por key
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


def fmt(n):
    return "{:,.0f}".format(round(n)).replace(",", ".")


for key, plan in PLANES.items():
    path = f"data/{key}.json"
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    plan_gastos = [{"tipo": t, "detalle": d, "cantidad": c, "unidad": u, "bruto_unitario": b}
                   for (t, d, c, u, b) in plan]
    data["plan_gastos"] = plan_gastos
    total = sum(c * b for (_, _, c, _, b) in plan)
    assert total == 5000000, f"{key} suma {total} != 5.000.000"
    # nota de cierre en la justificacion (coherencia con cotizaciones)
    detalle_items = "; ".join(f"{d} (${fmt(c*b)})" for (t, d, c, u, b) in plan)
    nota = (f"\n\nEl plan de inversión propuesto contempla: {detalle_items}, "
            f"alcanzando un valor bruto total de ${fmt(total)}, equivalente al incentivo "
            f"del Programa AFCI con tope de $5.000.000 (aporte propio $0). Los valores "
            f"señalados son referenciales de mercado y deberán respaldarse con las "
            f"cotizaciones correspondientes.")
    if "El plan de inversión propuesto contempla" not in data["justificacion"]:
        data["justificacion"] = data["justificacion"] + nota
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    out = f"out/Proyecto Inversion - {SALIDA[key]}.docx"
    subprocess.run(["python3", "generar_proyecto.py", path, out], check=True)

print("LISTO:", len(PLANES), "proyectos regenerados")
