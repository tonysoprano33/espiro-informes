import json
import os
import re
import sys
import customtkinter as ctk
from tkinter import messagebox, filedialog
from datetime import datetime
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Intento de importar pandas
try:
    import pandas as pd
except ImportError:
    messagebox.showerror("Error Crítico", "Falta la librería pandas.\nEjecuta: pip install pandas openpyxl xlsxwriter")
    sys.exit()

# ==========================================
#              CONFIGURACIÓN VISUAL (MÁXIMA LEGIBILIDAD)
# ==========================================
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

# Paleta UI (solo apariencia; no modifica documentos ni lógica de negocio)
UI_BG = "#eef2f6"
UI_CARD = "#ffffff"
UI_CARD_BORDER = "#d8e0ea"
UI_HEADER_BG = "#0b2d42"
UI_HEADER_ACCENT = "#0d9488"
UI_SECTION_BAR = "#f1f5f9"
UI_TEXT = "#0f172a"
UI_TEXT_MUTED = "#475569"
UI_PRIMARY = "#1565c0"
UI_PRIMARY_HOVER = "#0d47a1"
UI_SUCCESS = "#2e7d32"
UI_SUCCESS_HOVER = "#1b5e20"
UI_NEUTRAL = "#546e7a"
UI_NEUTRAL_HOVER = "#37474f"
UI_MUTUAL = "#6a1b9a"
UI_MUTUAL_HOVER = "#4a148c"
UI_RADIUS = 14
UI_RADIUS_SM = 10
UI_ENTRY_BORDER = "#90caf9"
UI_CAMINATA_BORDER = "#81c784"
UI_CAMINATA_BG = "#f1f8f4"

APP_TITLE = "Centro Respiratorio Integral - Generador de Informes"
APP_EXECUTABLE_NAME = "GeneradorInformesRespiratorios"
OUTPUT_FOLDER_NAME = "Informes"
DEFAULT_DOCTOR = "DR. GUSTAVO PIGUILLEM"
PATRON_VALUES = ["Normal", "Obstructivo", "Restrictivo", "Mixto"]
GRADO_VALUES = ["leve", "moderado", "moderadamente severa", "severo"]
BORG_OPTIONS = [
    "0 - Nada en absoluto",
    "1 - Muy muy debil",
    "2 - Debil",
    "3 - Moderado",
    "4 - Algo fuerte",
    "5 - Fuerte",
    "6 - Fuerte",
    "7 - Muy fuerte",
    "8 - Muy muy fuerte",
    "9 - Casi maximo",
    "10 - Maximo",
]
REQUIRED_EXCEL_COLUMNS = ["Nombre", "DNI", "SO2", "FC"]
INVALID_BORDER_COLOR = "#d32f2f"


def obtener_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def obtener_directorio_preferencias():
    base = os.getenv("APPDATA") or obtener_base_dir()
    carpeta = os.path.join(base, "CentroRespiratorioIntegral")
    os.makedirs(carpeta, exist_ok=True)
    return carpeta


def obtener_config_path():
    return os.path.join(obtener_directorio_preferencias(), "preferences.json")


def cargar_preferencias():
    try:
        with open(obtener_config_path(), "r", encoding="utf-8") as archivo:
            data = json.load(archivo)
            return data if isinstance(data, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def guardar_preferencias(preferencias):
    try:
        with open(obtener_config_path(), "w", encoding="utf-8") as archivo:
            json.dump(preferencias, archivo, ensure_ascii=False, indent=2)
    except OSError:
        pass


def parsear_fecha(texto):
    return datetime.strptime(texto.strip(), "%d/%m/%Y")


def obtener_nombre_carpeta_fecha(fecha_impresion):
    try:
        return parsear_fecha(fecha_impresion).strftime("%Y-%m-%d")
    except ValueError:
        return datetime.now().strftime("%Y-%m-%d")


def obtener_carpeta_destino(fecha_impresion):
    carpeta = os.path.join(obtener_base_dir(), OUTPUT_FOLDER_NAME, obtener_nombre_carpeta_fecha(fecha_impresion))
    os.makedirs(carpeta, exist_ok=True)
    return carpeta


def sanitizar_nombre_archivo(texto):
    limpio = re.sub(r'[<>:"/\\|?*]+', ' ', str(texto))
    limpio = re.sub(r'\s+', ' ', limpio).strip()
    return (limpio or "SIN_NOMBRE").replace(" ", "_")


def limpiar_entero(valor, default="0"):
    digits = re.sub(r'\D', '', str(valor))
    return digits or default


def formatear_dni(dni_raw):
    dni_raw = re.sub(r'\D', '', str(dni_raw))
    if len(dni_raw) == 0:
        return "0"
    if len(dni_raw) <= 3:
        return dni_raw
    if len(dni_raw) <= 6:
        return f"{dni_raw[:-3]}.{dni_raw[-3:]}"
    return f"{dni_raw[:-6]}.{dni_raw[-6:-3]}.{dni_raw[-3:]}"


def normalizar_medico(nombre):
    limpio = re.sub(r'\s+', ' ', str(nombre).strip().upper())
    if not limpio:
        return DEFAULT_DOCTOR
    limpio = re.sub(r'^DR\.?\s*', '', limpio)
    return f"DR. {limpio}"


def normalizar_patron(valor):
    texto = str(valor).strip().lower()
    mapping = {
        "normal": "Normal",
        "obstructivo": "Obstructivo",
        "restrictivo": "Restrictivo",
        "mixto": "Mixto",
    }
    return mapping.get(texto, "Normal")


def bool_desde_excel(valor, default=False):
    texto = str(valor).strip().upper()
    if not texto:
        return default
    return texto in ("SI", "S", "YES", "Y", "TRUE", "1")


def construir_informe_espirometria(patron, grado_obst, grado_rest):
    if patron == "Normal":
        return "El paciente presenta resultados normales."
    if patron == "Obstructivo":
        return f"El paciente presenta déficit respiratorio (obstrucción {grado_obst}) a las pequeñas vías respiratorias aéreas."
    if patron == "Restrictivo":
        return f"El paciente presenta déficit respiratorio (restricción {grado_rest}) a las vías respiratorias aéreas."
    return f"El paciente presenta déficit respiratorio (restricción {grado_rest} - obstrucción {grado_obst}) a las vías respiratorias aéreas."


def crear_plantilla_excel(destino):
    ejemplos = [
        {
            "Nombre": "JUAN PEREZ",
            "DNI": "12345678",
            "Deriva": "DR. GUSTAVO PIGUILLEM",
            "SO2": 98,
            "FC": 82,
            "Patron": "Normal",
            "Grado_Obst": "",
            "Grado_Rest": "",
            "Mutual": "NO",
            "Caminata": "SI",
            "SO2_Max": 96,
            "FC_Max": 118,
            "Distancia": 200,
            "Concluida": "SI",
            "Detuvo": "NO",
            "Sintomas": "NO",
            "Borg_Final": "2 - Debil",
        },
        {
            "Nombre": "MARIA GOMEZ",
            "DNI": "27888999",
            "Deriva": "DR. LOPEZ",
            "SO2": 94,
            "FC": 88,
            "Patron": "Obstructivo",
            "Grado_Obst": "moderado",
            "Grado_Rest": "",
            "Mutual": "SI",
            "Caminata": "SI",
            "SO2_Max": 90,
            "FC_Max": 124,
            "Distancia": 100,
            "Concluida": "SI",
            "Detuvo": "NO",
            "Sintomas": "SI",
            "Borg_Final": "5 - Fuerte",
        },
    ]
    guia = [
        {"Columna": "Nombre", "Descripcion": "Obligatoria. Nombre completo del paciente."},
        {"Columna": "DNI", "Descripcion": "Obligatoria. Puede venir con o sin puntos."},
        {"Columna": "Deriva", "Descripcion": "Opcional. Si queda vacia se usa el doctor por defecto."},
        {"Columna": "SO2", "Descripcion": "Obligatoria. Saturacion en reposo (0 a 100)."},
        {"Columna": "FC", "Descripcion": "Obligatoria. Frecuencia cardiaca en reposo."},
        {"Columna": "Patron", "Descripcion": "Normal, Obstructivo, Restrictivo o Mixto."},
        {"Columna": "Grado_Obst", "Descripcion": "leve, moderado, moderadamente severa o severo."},
        {"Columna": "Grado_Rest", "Descripcion": "leve, moderado, moderadamente severa o severo."},
        {"Columna": "Mutual", "Descripcion": "SI/NO. Solo genera mutual si Caminata = SI."},
        {"Columna": "Caminata", "Descripcion": "SI/NO para incluir la prueba de caminata."},
        {"Columna": "SO2_Max", "Descripcion": "Opcional si Caminata = SI."},
        {"Columna": "FC_Max", "Descripcion": "Opcional si Caminata = SI."},
        {"Columna": "Distancia", "Descripcion": "100 o 200."},
        {"Columna": "Concluida", "Descripcion": "SI/NO."},
        {"Columna": "Detuvo", "Descripcion": "SI/NO."},
        {"Columna": "Sintomas", "Descripcion": "SI/NO."},
        {"Columna": "Borg_Final", "Descripcion": "Numero 0-10 o texto tipo '3 - Moderado'."},
    ]
    df_carga = pd.DataFrame(ejemplos)
    df_guia = pd.DataFrame(guia)
    with pd.ExcelWriter(destino, engine="openpyxl") as writer:
        df_carga.to_excel(writer, sheet_name="Carga", index=False)
        df_guia.to_excel(writer, sheet_name="Guia", index=False)


def formatear_resultado_generacion(resultado):
    archivos = resultado.get("archivos", [])
    if not archivos:
        return "No se generaron archivos."
    if len(archivos) == 1:
        return os.path.basename(archivos[0])
    lineas = [f"Se generaron {len(archivos)} informes:"]
    lineas.extend(f"- {os.path.basename(archivo)}" for archivo in archivos)
    return "\n".join(lineas)

# ==========================================
#              UTILIDADES WORD
# ==========================================
def agregar_borde_parrafo(paragraph):
    p = paragraph._element
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    for border_name in ['top', 'left', 'bottom', 'right']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '12')
        border.set(qn('w:space'), '8')
        border.set(qn('w:color'), '4A90E2')
        pBdr.append(border)
    pPr.append(pBdr)

def interpolar_valores(minimo, maximo, cantidad=7):
    try:
        minimo = int(minimo)
        maximo = int(maximo)
    except Exception:
        minimo = int(minimo or 0)
        maximo = int(maximo or 0)
    if cantidad <= 2:
        return [minimo, maximo]
    paso = (maximo - minimo) / (cantidad - 1)
    return [round(minimo + (paso * i)) for i in range(cantidad)]

def crear_encabezado(doc):
    header_box = doc.add_paragraph()
    header_box.alignment = WD_ALIGN_PARAGRAPH.CENTER
    agregar_borde_parrafo(header_box)
    header_box.paragraph_format.space_before = Pt(6)
    header_box.paragraph_format.space_after = Pt(6)
    run1 = header_box.add_run("CENTRO RESPIRATORIO INTEGRAL\n")
    run1.bold = True
    run1.font.size = Pt(14)
    run1.font.color.rgb = RGBColor(40, 60, 90)
    run2 = header_box.add_run("MARCONI 147 – TEL: 02657-705270\n")
    run2.font.size = Pt(11)
    run2.font.color.rgb = RGBColor(30, 30, 30)
    run3 = header_box.add_run("VILLA MERCEDES (SAN LUIS)")
    run3.font.size = Pt(11)
    run3.font.color.rgb = RGBColor(30, 30, 30)

def agregar_fecha(doc, fecha_texto):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run(fecha_texto)
    run.bold = True
    run.font.size = Pt(12)

def agregar_datos_paciente(doc, nombre, dni, deriva):
    p = doc.add_paragraph()
    label = p.add_run("PACIENTE: ")
    label.bold = True
    label.underline = True
    label.font.size = Pt(12)
    label.font.color.rgb = RGBColor(40, 60, 90)
    p.add_run(nombre).font.size = Pt(12)

    p = doc.add_paragraph()
    label = p.add_run("DNI: ")
    label.bold = True
    label.underline = True
    label.font.size = Pt(12)
    label.font.color.rgb = RGBColor(40, 60, 90)
    p.add_run(dni).font.size = Pt(12)

    p = doc.add_paragraph()
    label = p.add_run("DERIVA: ")
    label.bold = True
    label.underline = True
    label.font.size = Pt(12)
    label.font.color.rgb = RGBColor(40, 60, 90)
    p.add_run(deriva).font.size = Pt(12)

def agregar_firma(doc, as_footer=False):
    signature_text = "DR. PIGUILLEM GUSTAVO GABRIEL\nMAT. 2083\nESP. EN VÍAS RESPIRATORIAS"
    if as_footer:
        sec = doc.sections[-1]
        footer = sec.footer
        for p in footer.paragraphs:
            p.clear()
        p = footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(signature_text)
        r.font.size = Pt(9)
    else:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(signature_text)
        r.font.size = Pt(9)

def agregar_salto_pagina(doc):
    doc.add_page_break()

def agregar_seccion_espirometria(doc, so2, fc, informe, es_normal, broncodilatador_positivo=False):
    # Título de sección con mayor tamaño
    t = doc.add_paragraph()
    t.paragraph_format.space_before = Pt(12)
    t.paragraph_format.space_after = Pt(12)
    run = t.add_run("Resultado Espirometría Computarizada:")
    run.bold = True
    run.underline = True
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor(40, 60, 90)

    # Informe principal con texto grande para mejor legibilidad
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(10)
    r = p.add_run(informe)
    r.font.size = Pt(14)
    r.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.3

    # Agregar información de broncodilatador si aplica
    if broncodilatador_positivo:
        doc.add_paragraph()
        bronco_p = doc.add_paragraph()
        bronco_p.paragraph_format.space_before = Pt(8)
        bronco_p.paragraph_format.space_after = Pt(8)
        bronco_run = bronco_p.add_run("Test de Broncodilatador: POSITIVO")
        bronco_run.font.size = Pt(14)
        bronco_run.bold = True
        bronco_run.font.color.rgb = RGBColor(200, 50, 50)

    doc.add_paragraph()

    # Valores SO2 y FC destacados
    val = doc.add_paragraph()
    val.paragraph_format.space_before = Pt(10)
    val.paragraph_format.space_after = Pt(10)
    val_run = val.add_run(f"SO2: {so2}%    FC: {fc}%")
    val_run.bold = True
    val_run.font.size = Pt(14)

    if not es_normal:
        doc.add_paragraph()
        rec = doc.add_paragraph()
        rec.paragraph_format.space_before = Pt(8)
        rec.paragraph_format.space_after = Pt(8)
        rec_run = rec.add_run("Por antecedentes clínicos del paciente, sugiero control.")
        rec_run.italic = True
        rec_run.font.size = Pt(13)
        rec_run.bold = True

def agregar_seccion_capacidad_vital(doc, patron, grado_obst, grado_rest):
    doc.add_paragraph()

    t = doc.add_paragraph()
    run = t.add_run("Capacidad Vital Lenta:")
    run.bold = True
    run.underline = True
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor(40, 60, 90)

    if patron == "Normal":
        resultado_cvl = "Normal"
    elif patron == "Obstructivo":
        if grado_obst == "leve":
            resultado_cvl = "Levemente disminuida"
        elif grado_obst == "moderado":
            resultado_cvl = "Moderadamente disminuida"
        elif grado_obst == "moderadamente severa":
            resultado_cvl = "Moderadamente a severamente disminuida"
        else:
            resultado_cvl = "Severamente disminuida"
    elif patron == "Restrictivo":
        if grado_rest == "leve":
            resultado_cvl = "Levemente reducida"
        elif grado_rest == "moderado":
            resultado_cvl = "Moderadamente reducida"
        elif grado_rest == "moderadamente severa":
            resultado_cvl = "Moderadamente a severamente reducida"
        else:
            resultado_cvl = "Severamente reducida"
    else:
        resultado_cvl = "Reducida (patrón mixto)"

    p = doc.add_paragraph()
    r = p.add_run(resultado_cvl)
    r.font.size = Pt(11)
    r.bold = True

def agregar_seccion_caminata(doc, so2_vals, fc_vals, distancia, concluida, detuvo, sintomas, borg_vals):
    titulo = doc.add_paragraph()
    run = titulo.add_run("PRUEBA DE LOS 6 Y 12 MINUTOS")
    run.bold = True
    run.underline = True
    run.font.size = Pt(12)

    desc = doc.add_paragraph()
    desc_run = desc.add_run(
        "Se realizó test de la marcha con monitoreo continuo; en reposo, durante la marcha (6 min.) "
        "y en la recuperación (2 min.). Los parámetros registrados fueron: "
        "Saturación de O2, frecuencia de pulso, esfuerzo percibido por medio de escala de Borg "
        "y la distancia recorrida a la finalización."
    )
    desc_run.font.size = Pt(10)
    desc.paragraph_format.space_after = Pt(6)
    desc.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    com = doc.add_paragraph("COMENTARIOS:")
    if com.runs:
        com.runs[0].bold = True
        com.runs[0].underline = True
        com.runs[0].font.size = Pt(10)

    preguntas = [
        f"Distancia recorrida: {distancia} mts.",
        f"Realizó correctamente la marcha: {'Sí' if concluida else 'No'}.",
        f"Se detuvo durante la marcha: {'Sí' if detuvo else 'No'}.",
        f"Presentó algún síntoma al final de la marcha: {'Sí' if sintomas else 'No'}."
    ]
    for q in preguntas:
        p = doc.add_paragraph(q)
        p.paragraph_format.left_indent = Inches(0.3)
        if p.runs:
            p.runs[0].font.size = Pt(10)

    tabla = doc.add_table(rows=8, cols=4)
    tabla.style = 'Table Grid'
    hdr = ['MINUTOS', 'SO2', 'FC', 'ESC.BORG']
    for i, h in enumerate(hdr):
        cell = tabla.rows[0].cells[i]
        cell.text = h
        for para in cell.paragraphs:
            for run in para.runs:
                run.bold = True
                run.font.size = Pt(10)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i in range(7):
        tabla.rows[i+1].cells[0].text = str(i)
        tabla.rows[i+1].cells[1].text = str(so2_vals[i])
        tabla.rows[i+1].cells[2].text = str(fc_vals[i])
        tabla.rows[i+1].cells[3].text = str(borg_vals[i])
        for j in range(4):
            for para in tabla.rows[i+1].cells[j].paragraphs:
                for run in para.runs:
                    run.font.size = Pt(10)
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    res = doc.add_paragraph()
    run = res.add_run("PRUEBA DE LOS 6 Y 12 MINUTOS: ")
    run.bold = True
    run.underline = True
    run.font.size = Pt(11)
    res.add_run("PRUEBA NORMAL").font.size = Pt(11)

def crear_informe_mutual(nombre, dni, fecha, deriva, so2, fc, so2_vals, fc_vals, borg_vals, distancia,
                          concluida, detuvo, sintomas, informe_espiro, patron, grado_obst, grado_rest):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.9)
        section.right_margin = Inches(0.9)

    header_box = doc.add_paragraph()
    header_box.alignment = WD_ALIGN_PARAGRAPH.CENTER
    agregar_borde_parrafo(header_box)
    header_box.paragraph_format.space_before = Pt(4)
    header_box.paragraph_format.space_after = Pt(4)
    run1 = header_box.add_run("CENTRO RESPIRATORIO INTEGRAL\n")
    run1.bold = True
    run1.font.size = Pt(13)
    run1.font.color.rgb = RGBColor(40, 60, 90)
    run2 = header_box.add_run("MARCONI 147 – TEL: 02657-705270\n")
    run2.font.size = Pt(10)
    run2.font.color.rgb = RGBColor(30, 30, 30)
    run3 = header_box.add_run("VILLA MERCEDES (SAN LUIS)")
    run3.font.size = Pt(10)
    run3.font.color.rgb = RGBColor(30, 30, 30)

    p_fecha = doc.add_paragraph()
    p_fecha.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_fecha.paragraph_format.space_before = Pt(4)
    p_fecha.paragraph_format.space_after = Pt(6)
    run_fecha = p_fecha.add_run(fecha)
    run_fecha.bold = True
    run_fecha.font.size = Pt(11)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    label = p.add_run("PACIENTE: ")
    label.bold = True
    label.underline = True
    label.font.size = Pt(11)
    label.font.color.rgb = RGBColor(40, 60, 90)
    p.add_run(nombre).font.size = Pt(11)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    label = p.add_run("DNI: ")
    label.bold = True
    label.underline = True
    label.font.size = Pt(11)
    label.font.color.rgb = RGBColor(40, 60, 90)
    p.add_run(dni).font.size = Pt(11)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    label = p.add_run("DERIVA: ")
    label.bold = True
    label.underline = True
    label.font.size = Pt(11)
    label.font.color.rgb = RGBColor(40, 60, 90)
    p.add_run(deriva).font.size = Pt(11)

    titulo = doc.add_paragraph()
    titulo.paragraph_format.space_before = Pt(6)
    titulo.paragraph_format.space_after = Pt(4)
    run_titulo = titulo.add_run("PRUEBA DE LOS 6 Y 12 MINUTOS")
    run_titulo.bold = True
    run_titulo.underline = True
    run_titulo.font.size = Pt(12)

    desc = doc.add_paragraph()
    desc.paragraph_format.space_before = Pt(2)
    desc.paragraph_format.space_after = Pt(6)
    desc_run = desc.add_run(
        "Se realizó test de la marcha con monitoreo continuo; en reposo, durante la marcha (6 min.) "
        "y en la recuperación (2 min.). Los parámetros registrados fueron: Saturación de O2, frecuencia de pulso, "
        "esfuerzo percibido por medio de escala de Borg y la distancia recorrida a la finalización."
    )
    desc_run.font.size = Pt(10)
    desc.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    com = doc.add_paragraph("COMENTARIOS:")
    com.paragraph_format.space_before = Pt(4)
    com.paragraph_format.space_after = Pt(2)
    if com.runs:
        com.runs[0].bold = True
        com.runs[0].underline = True
        com.runs[0].font.size = Pt(10)

    preguntas = [
        f"Distancia recorrida: {distancia} mts.",
        f"Realizó correctamente la marcha: {'Sí' if concluida else 'No'}.",
        f"Se detuvo durante la marcha: {'Sí' if detuvo else 'No'}.",
        f"Presentó algún síntoma al final de la marcha: {'Sí' if sintomas else 'No'}."
    ]
    for q in preguntas:
        p = doc.add_paragraph(q)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.left_indent = Inches(0.25)
        if p.runs:
            p.runs[0].font.size = Pt(10)

    tabla = doc.add_table(rows=8, cols=4)
    tabla.style = 'Table Grid'
    hdr = ['MINUTOS', 'SO2', 'FC', 'ESC.BORG']
    for i, h in enumerate(hdr):
        cell = tabla.rows[0].cells[i]
        cell.text = h
        for para in cell.paragraphs:
            for run in para.runs:
                run.bold = True
                run.font.size = Pt(10)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i in range(7):
        tabla.rows[i+1].cells[0].text = str(i)
        tabla.rows[i+1].cells[1].text = str(so2_vals[i])
        tabla.rows[i+1].cells[2].text = str(fc_vals[i])
        tabla.rows[i+1].cells[3].text = str(borg_vals[i])
        for j in range(4):
            for para in tabla.rows[i+1].cells[j].paragraphs:
                for run in para.runs:
                    run.font.size = Pt(10)
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_so2_fc = doc.add_paragraph()
    p_so2_fc.paragraph_format.space_before = Pt(6)
    p_so2_fc.paragraph_format.space_after = Pt(6)
    run_so2_fc = p_so2_fc.add_run(f"SO2: {so2}%    FC: {fc}")
    run_so2_fc.bold = True
    run_so2_fc.font.size = Pt(11)

    res = doc.add_paragraph()
    res.paragraph_format.space_before = Pt(4)
    res.paragraph_format.space_after = Pt(6)
    run = res.add_run("PRUEBA DE LOS 6 Y 12 MINUTOS: ")
    run.bold = True
    run.underline = True
    run.font.size = Pt(11)
    res.add_run("PRUEBA NORMAL").font.size = Pt(11)

    esp_titulo = doc.add_paragraph()
    esp_titulo.paragraph_format.space_before = Pt(6)
    esp_titulo.paragraph_format.space_after = Pt(4)
    esp_run = esp_titulo.add_run("Resultado Espirometría Computarizada:")
    esp_run.bold = True
    esp_run.underline = True
    esp_run.font.size = Pt(11)
    esp_run.font.color.rgb = RGBColor(40, 60, 90)

    esp_result = doc.add_paragraph()
    esp_result.paragraph_format.space_before = Pt(2)
    esp_result.paragraph_format.space_after = Pt(6)
    esp_result_run = esp_result.add_run(informe_espiro)
    esp_result_run.font.size = Pt(11)

    cvl_titulo = doc.add_paragraph()
    cvl_titulo.paragraph_format.space_before = Pt(4)
    cvl_titulo.paragraph_format.space_after = Pt(2)
    run_cvl = cvl_titulo.add_run("Capacidad Vital Lenta:")
    run_cvl.bold = True
    run_cvl.underline = True
    run_cvl.font.size = Pt(11)
    run_cvl.font.color.rgb = RGBColor(40, 60, 90)

    if patron == "Normal":
        resultado_cvl = "Normal"
    elif patron == "Obstructivo":
        if grado_obst == "leve":
            resultado_cvl = "Levemente disminuida"
        elif grado_obst == "moderado":
            resultado_cvl = "Moderadamente disminuida"
        elif grado_obst == "moderadamente severa":
            resultado_cvl = "Moderadamente a severamente disminuida"
        else:
            resultado_cvl = "Severamente disminuida"
    elif patron == "Restrictivo":
        if grado_rest == "leve":
            resultado_cvl = "Levemente reducida"
        elif grado_rest == "moderado":
            resultado_cvl = "Moderadamente reducida"
        elif grado_rest == "moderadamente severa":
            resultado_cvl = "Moderadamente a severamente reducida"
        else:
            resultado_cvl = "Severamente reducida"
    else:
        resultado_cvl = "Reducida (patrón mixto)"

    p_cvl = doc.add_paragraph()
    p_cvl.paragraph_format.space_before = Pt(2)
    p_cvl.paragraph_format.space_after = Pt(4)
    r = p_cvl.add_run(resultado_cvl)
    r.font.size = Pt(11)
    r.bold = True

    agregar_firma(doc, as_footer=True)

    return doc


def generar_documentos(datos):
    try:
        nombre = str(datos.get('nombre', '')).strip().upper()
        if not nombre:
            return False, "Falta el nombre del paciente."

        dni = formatear_dni(datos.get('dni_raw', ''))
        deriva = normalizar_medico(datos.get('deriva', ''))
        so2 = limpiar_entero(datos.get('so2', '0'))
        fc = limpiar_entero(datos.get('fc', '0'))

        patron = normalizar_patron(datos.get('patron', 'Normal'))
        es_normal = patron == "Normal"
        grado_obst = str(datos.get('grado_obst', 'leve')).strip().lower() or "leve"
        grado_rest = str(datos.get('grado_rest', 'leve')).strip().lower() or "leve"
        informe = construir_informe_espirometria(patron, grado_obst, grado_rest)

        fecha_impresion = datos.get('fecha_impresion', datetime.now().strftime("%d/%m/%Y"))
        carpeta = obtener_carpeta_destino(fecha_impresion)
        archivos_generados = []
        advertencias = []

        doc_normal = Document()
        for section in doc_normal.sections:
            section.top_margin = Inches(0.8)
            section.bottom_margin = Inches(0.6)
            section.left_margin = Inches(1.2)
            section.right_margin = Inches(1.2)

        crear_encabezado(doc_normal)
        agregar_fecha(doc_normal, fecha_impresion)
        agregar_datos_paciente(doc_normal, nombre, dni, deriva)
        agregar_seccion_espirometria(doc_normal, so2, fc, informe, es_normal)

        incluir_caminata = bool(datos.get('incluir_caminata', False))
        incluir_mutual = bool(datos.get('incluir_mutual', False))

        so2_vals = []
        fc_vals = []
        borg_vals = []
        distancia = datos.get('distancia', '200')
        concluida = bool(datos.get('concluida', True))
        detuvo = bool(datos.get('detuvo', False))
        sintomas = bool(datos.get('sintomas', False))

        if incluir_caminata:
            try:
                so2_reposo = int(so2)
                so2_regreso = int(limpiar_entero(datos.get('so2_max', '100'), "100"))
                fc_reposo = int(fc)
                fc_maximo = int(limpiar_entero(datos.get('fc_max', '120'), "120"))
                borg_final = int(datos.get('borg_final', 0))
            except ValueError:
                so2_reposo = so2_regreso = 90
                fc_reposo = fc_maximo = 60
                borg_final = 0

            so2_vals = interpolar_valores(so2_reposo, so2_regreso, 7)
            fc_vals = interpolar_valores(fc_reposo, fc_maximo, 7)
            borg_vals = interpolar_valores(0, borg_final, 7) if borg_final > 0 else [0] * 7

            agregar_salto_pagina(doc_normal)
            crear_encabezado(doc_normal)
            agregar_fecha(doc_normal, fecha_impresion)
            agregar_datos_paciente(doc_normal, nombre, dni, deriva)
            agregar_seccion_caminata(doc_normal, so2_vals, fc_vals, distancia, concluida, detuvo, sintomas, borg_vals)
            agregar_firma(doc_normal, as_footer=True)
        else:
            agregar_firma(doc_normal, as_footer=True)

        nombre_archivo_seguro = sanitizar_nombre_archivo(nombre)
        fecha_archivo = fecha_impresion.replace('/', '-')
        tipo = "Completo" if incluir_caminata else "Espirometria"
        archivo_normal = f"Informe_{tipo}_{nombre_archivo_seguro}_{fecha_archivo}.docx"
        ruta_normal = os.path.join(carpeta, archivo_normal)
        doc_normal.save(ruta_normal)
        archivos_generados.append(ruta_normal)

        if incluir_mutual and incluir_caminata:
            doc_mutual = crear_informe_mutual(
                nombre, dni, fecha_impresion, deriva, so2, fc,
                so2_vals, fc_vals, borg_vals, distancia,
                concluida, detuvo, sintomas, informe,
                patron, grado_obst, grado_rest
            )

            archivo_mutual = f"MUTUAL_Informe_{nombre_archivo_seguro}_{fecha_archivo}.docx"
            ruta_mutual = os.path.join(carpeta, archivo_mutual)
            doc_mutual.save(ruta_mutual)
            archivos_generados.append(ruta_mutual)
        elif incluir_mutual and not incluir_caminata:
            advertencias.append("La opcion Mutual esta marcada, pero ese formato solo se genera cuando tambien se incluye la caminata.")

        return True, {
            "carpeta": carpeta,
            "archivos": archivos_generados,
            "advertencias": advertencias,
        }
    except Exception as error:
        return False, str(error)


# ==========================================
#              INTERFAZ GRÁFICA (GUI)
# ==========================================
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.preferences = cargar_preferencias()
        self.default_entry_borders = {}
        self.status_var = ctk.StringVar(value="Listo para generar informes.")
        self.output_path_var = ctk.StringVar(value="")
        self.summary_var = ctk.StringVar(value="")

        self.title(APP_TITLE)
        try:
            self.state('zoomed')
        except Exception:
            self.geometry("1360x900")
        self.resizable(True, True)
        self.minsize(1080, 720)

        self.configure(fg_color=UI_BG)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        main_frame = ctk.CTkScrollableFrame(self, fg_color=UI_BG)
        main_frame.grid(row=0, column=0, sticky="nsew", padx=24, pady=16)

        status_bar = ctk.CTkFrame(self, fg_color=UI_HEADER_BG, corner_radius=0, height=36)
        status_bar.grid(row=1, column=0, sticky="ew")
        status_bar.grid_propagate(False)
        ctk.CTkLabel(
            status_bar,
            textvariable=self.status_var,
            font=ctk.CTkFont(size=12),
            text_color="#cbd5e1",
            anchor="w",
        ).pack(side="left", padx=18, pady=8)

        # Encabezado de aplicación
        title_frame = ctk.CTkFrame(main_frame, fg_color=UI_HEADER_BG, corner_radius=UI_RADIUS)
        title_frame.pack(pady=(0, 16), fill="x")
        ctk.CTkFrame(title_frame, fg_color=UI_HEADER_ACCENT, height=4, corner_radius=0).pack(fill="x")

        title_inner = ctk.CTkFrame(title_frame, fg_color="transparent")
        title_inner.pack(fill="x", padx=28, pady=(22, 24))

        title_label = ctk.CTkLabel(
            title_inner,
            text="Generador de informes respiratorios",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#f8fafc",
        )
        title_label.pack(anchor="w")

        subtitle_label = ctk.CTkLabel(
            title_inner,
            text="Centro Respiratorio Integral  ·  Villa Mercedes, San Luis",
            font=ctk.CTkFont(size=14),
            text_color="#94a3b8",
        )
        subtitle_label.pack(anchor="w", pady=(6, 0))

        helper_label = ctk.CTkLabel(
            title_inner,
            text="Informes en Word: carga manual o procesamiento por lotes desde Excel. Los archivos se organizan por fecha.",
            font=ctk.CTkFont(size=13),
            text_color="#64748b",
            wraplength=900,
            justify="left",
        )
        helper_label.pack(anchor="w", pady=(12, 0))

        quick_frame = ctk.CTkFrame(
            main_frame,
            fg_color=UI_CARD,
            corner_radius=UI_RADIUS,
            border_width=1,
            border_color=UI_CARD_BORDER,
        )
        quick_frame.pack(fill="x", padx=4, pady=(0, 14))
        quick_frame.grid_columnconfigure(0, weight=1)

        quick_title = ctk.CTkLabel(
            quick_frame,
            text="Salida y acciones",
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color=UI_TEXT,
        )
        quick_title.grid(row=0, column=0, sticky="w", padx=20, pady=(18, 4))

        quick_output = ctk.CTkLabel(
            quick_frame,
            textvariable=self.output_path_var,
            font=ctk.CTkFont(size=13),
            text_color=UI_TEXT_MUTED,
            justify="left",
            wraplength=720,
        )
        quick_output.grid(row=1, column=0, sticky="w", padx=20)

        quick_summary = ctk.CTkLabel(
            quick_frame,
            textvariable=self.summary_var,
            font=ctk.CTkFont(size=12),
            text_color=UI_TEXT_MUTED,
            justify="left",
            wraplength=720,
        )
        quick_summary.grid(row=2, column=0, sticky="w", padx=20, pady=(4, 18))

        self.open_output_button = ctk.CTkButton(
            quick_frame,
            text="Abrir carpeta de informes",
            width=168,
            height=40,
            command=self.abrir_carpeta_salida,
            fg_color=UI_HEADER_BG,
            hover_color="#061a28",
            corner_radius=UI_RADIUS_SM,
        )
        self.open_output_button.grid(row=0, column=1, rowspan=3, padx=(12, 0), pady=16)

        self.template_button = ctk.CTkButton(
            quick_frame,
            text="Descargar plantilla Excel",
            width=168,
            height=40,
            command=self.exportar_plantilla_excel,
            fg_color=UI_SUCCESS,
            hover_color=UI_SUCCESS_HOVER,
            corner_radius=UI_RADIUS_SM,
        )
        self.template_button.grid(row=0, column=2, rowspan=3, padx=(10, 0), pady=16)

        self.clear_button = ctk.CTkButton(
            quick_frame,
            text="Limpiar formulario",
            width=168,
            height=40,
            command=self.limpiar_formulario,
            fg_color=UI_NEUTRAL,
            hover_color=UI_NEUTRAL_HOVER,
            corner_radius=UI_RADIUS_SM,
        )
        self.clear_button.grid(row=0, column=3, rowspan=3, padx=(10, 20), pady=16)

        # Formulario principal
        input_frame = ctk.CTkFrame(
            main_frame,
            fg_color=UI_CARD,
            corner_radius=UI_RADIUS,
            border_width=1,
            border_color=UI_CARD_BORDER,
        )
        # Sin expand=True: dentro de CTkScrollableFrame rompe el área de scroll.
        input_frame.pack(padx=20, pady=10, fill="x")
        input_frame.columnconfigure(1, weight=1)

        row = 0

        # ==================== SECCIÓN FECHA ====================
        self._add_section_header(input_frame, "Fecha del informe", row)
        row += 1

        self.frame_fecha_opts = ctk.CTkFrame(input_frame, fg_color="transparent")
        self.frame_fecha_opts.grid(row=row, column=0, columnspan=2, sticky="w", pady=10, padx=30)

        self.tipo_fecha_var = ctk.StringVar(value="actual")

        self.radio_actual = ctk.CTkRadioButton(
            self.frame_fecha_opts,
            text="Fecha Actual (Hoy)",
            variable=self.tipo_fecha_var,
            value="actual",
            command=self.toggle_fecha_manual,
            font=ctk.CTkFont(size=14),
            fg_color=UI_PRIMARY,
            hover_color=UI_PRIMARY_HOVER,
            text_color=UI_TEXT,
        )
        self.radio_actual.pack(side="left", padx=(0, 30))

        self.radio_manual = ctk.CTkRadioButton(
            self.frame_fecha_opts,
            text="Otra fecha",
            variable=self.tipo_fecha_var,
            value="manual",
            command=self.toggle_fecha_manual,
            font=ctk.CTkFont(size=14),
            fg_color=UI_PRIMARY,
            hover_color=UI_PRIMARY_HOVER,
            text_color=UI_TEXT,
        )
        self.radio_manual.pack(side="left")

        self.entry_fecha_manual = ctk.CTkEntry(
            self.frame_fecha_opts,
            width=150,
            placeholder_text="DD/MM/AAAA",
            font=ctk.CTkFont(size=14),
            height=35,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_ENTRY_BORDER,
        )
        row += 1

        self._add_separator(input_frame, row)
        row += 1

        # ==================== DATOS DEL PACIENTE ====================
        self._add_section_header(input_frame, "Datos del paciente", row)
        row += 1

        self._add_label(input_frame, "Nombre completo:", row)
        self.nombre = ctk.CTkEntry(
            input_frame,
            width=500,
            font=ctk.CTkFont(size=14),
            placeholder_text="Ingrese el nombre completo del paciente",
            height=40,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_ENTRY_BORDER,
        )
        self.nombre.grid(row=row, column=1, pady=10, padx=30, sticky="ew")
        row += 1

        self._add_label(input_frame, "DNI (sin puntos):", row)
        self.dni = ctk.CTkEntry(
            input_frame,
            width=250,
            font=ctk.CTkFont(size=14),
            placeholder_text="Ej: 12345678",
            height=40,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_ENTRY_BORDER,
        )
        self.dni.grid(row=row, column=1, pady=10, padx=30, sticky="w")
        row += 1

        self._add_label(input_frame, "Derivado por:", row)
        self.deriva_var = ctk.StringVar(value="DR. GUSTAVO PIGUILLEM")

        radio_frame = ctk.CTkFrame(input_frame, fg_color="transparent")
        radio_frame.grid(row=row, column=1, sticky="w", pady=10, padx=30)

        default_radio = ctk.CTkRadioButton(
            radio_frame,
            text="Dr. Piguillem (por defecto)",
            variable=self.deriva_var,
            value="DR. GUSTAVO PIGUILLEM",
            command=self.toggle_otro_doctor,
            font=ctk.CTkFont(size=14),
            fg_color=UI_PRIMARY,
            hover_color=UI_PRIMARY_HOVER,
            text_color=UI_TEXT,
        )
        default_radio.pack(side="left", padx=(0, 20))

        other_radio = ctk.CTkRadioButton(
            radio_frame,
            text="Otro médico",
            variable=self.deriva_var,
            value="otro",
            font=ctk.CTkFont(size=14),
            command=self.toggle_otro_doctor,
            fg_color=UI_PRIMARY,
            hover_color=UI_PRIMARY_HOVER,
            text_color=UI_TEXT,
        )
        other_radio.pack(side="left")
        row += 1

        self.otro_doctor = ctk.CTkEntry(
            input_frame,
            width=400,
            font=ctk.CTkFont(size=14),
            placeholder_text="Ingrese el nombre del médico derivante",
            height=40,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_ENTRY_BORDER,
        )
        self.otro_doctor.grid(row=row, column=1, padx=30, pady=5, sticky="w")
        self.otro_doctor.grid_remove()
        row += 1

        # ==================== MUTUAL ====================
        self._add_label(input_frame, "Mutual (opcional):", row)

        self.incluir_mutual = ctk.BooleanVar(value=False)

        ctk.CTkCheckBox(
            input_frame,
            text="Generar informe para Mutual",
            variable=self.incluir_mutual,
            font=ctk.CTkFont(size=14),
            checkbox_width=22,
            checkbox_height=22,
            fg_color=UI_MUTUAL,
            hover_color=UI_MUTUAL_HOVER,
            text_color=UI_TEXT,
        ).grid(row=row, column=1, sticky="w", pady=10, padx=30)
        row += 1

        self._add_separator(input_frame, row)
        row += 1

        # ==================== DATOS ESPIROMETRÍA ====================
        self._add_section_header(input_frame, "Espirometría", row)
        row += 1

        so2_fc_frame = ctk.CTkFrame(input_frame, fg_color="#e8f2fc", corner_radius=UI_RADIUS_SM, border_width=1, border_color="#bfdbfe")
        so2_fc_frame.grid(row=row, column=0, columnspan=2, pady=15, padx=30, sticky="ew")
        so2_fc_frame.columnconfigure((0,2), weight=1)

        ctk.CTkLabel(
            so2_fc_frame,
            text="SO2 en reposo (%):",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=UI_TEXT,
        ).grid(row=0, column=0, sticky="e", padx=15, pady=15)

        self.so2 = ctk.CTkEntry(
            so2_fc_frame,
            width=100,
            font=ctk.CTkFont(size=14),
            placeholder_text="Ej: 98",
            height=40,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_ENTRY_BORDER,
            fg_color=UI_CARD,
        )
        self.so2.grid(row=0, column=1, padx=15, pady=15)

        ctk.CTkLabel(
            so2_fc_frame,
            text="FC en reposo:",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=UI_TEXT,
        ).grid(row=0, column=2, sticky="e", padx=15, pady=15)

        self.fc = ctk.CTkEntry(
            so2_fc_frame,
            width=100,
            font=ctk.CTkFont(size=14),
            placeholder_text="Ej: 80",
            height=40,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_ENTRY_BORDER,
            fg_color=UI_CARD,
        )
        self.fc.grid(row=0, column=3, padx=15, pady=15)
        row += 1

        self._add_label(input_frame, "Patrón respiratorio:", row)
        self.patron_var = ctk.StringVar(value="Normal")
        self.patron = ctk.CTkOptionMenu(
            input_frame,
            values=["Normal", "Obstructivo", "Restrictivo", "Mixto"],
            variable=self.patron_var,
            command=self.mostrar_grados,
            width=250,
            font=ctk.CTkFont(size=14),
            height=40,
            corner_radius=UI_RADIUS_SM,
            fg_color=UI_PRIMARY,
            button_color=UI_PRIMARY_HOVER,
            button_hover_color="#0a3d91",
        )
        self.patron.grid(row=row, column=1, pady=15, padx=30, sticky="w")
        row += 1

        self.frame_grados = ctk.CTkFrame(input_frame, fg_color=UI_SECTION_BAR, corner_radius=UI_RADIUS_SM, border_width=1, border_color=UI_CARD_BORDER)
        self.frame_grados.grid(row=row, column=1, sticky="w", pady=10, padx=30)
        self.frame_grados.grid_remove()
        self.grado_obst_var = ctk.StringVar(value="leve")
        self.grado_rest_var = ctk.StringVar(value="leve")
        row += 1

        # Checkbox Broncodilatador Positivo
        self.broncodilatador_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            input_frame,
            text="Broncodilatador positivo",
            variable=self.broncodilatador_var,
            font=ctk.CTkFont(size=14),
            checkbox_width=22,
            checkbox_height=22,
            fg_color=UI_PRIMARY,
            hover_color=UI_PRIMARY_HOVER,
            text_color=UI_TEXT,
        ).grid(row=row, column=1, sticky="w", pady=10, padx=30)
        row += 1

        self._add_separator(input_frame, row)
        row += 1

        # ==================== PRUEBA DE CAMINATA ====================
        self._add_section_header(input_frame, "Prueba de caminata", row)
        row += 1

        self.incluir_caminata = ctk.BooleanVar(value=True)
        caminata_check = ctk.CTkCheckBox(
            input_frame,
            text="Incluir prueba de caminata de 6 minutos",
            variable=self.incluir_caminata,
            command=self.toggle_caminata,
            font=ctk.CTkFont(size=15, weight="bold"),
            checkbox_width=25,
            checkbox_height=25,
            corner_radius=6,
            fg_color=UI_PRIMARY,
            hover_color=UI_PRIMARY_HOVER,
            text_color=UI_TEXT,
        )
        caminata_check.grid(row=row, column=0, columnspan=2, pady=15, padx=30, sticky="w")
        row += 1

        self.frame_caminata = ctk.CTkFrame(
            input_frame,
            fg_color=UI_CAMINATA_BG,
            corner_radius=UI_RADIUS_SM,
            border_width=1,
            border_color=UI_CAMINATA_BORDER,
        )
        self.frame_caminata.grid(row=row, column=0, columnspan=2, pady=10, padx=30, sticky="ew")
        self.frame_caminata.columnconfigure((1,3), weight=1)

        ctk.CTkLabel(
            self.frame_caminata,
            text="SO2 al regresar (%):",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=UI_TEXT,
        ).grid(row=0, column=0, padx=15, pady=12, sticky="e")

        self.so2_max = ctk.CTkEntry(
            self.frame_caminata,
            width=100,
            font=ctk.CTkFont(size=14),
            placeholder_text="Ej: 100",
            height=38,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_CAMINATA_BORDER,
            fg_color=UI_CARD,
        )
        self.so2_max.grid(row=0, column=1, padx=15, pady=12, sticky="w")

        ctk.CTkLabel(
            self.frame_caminata,
            text="FC máxima:",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=UI_TEXT,
        ).grid(row=0, column=2, padx=15, pady=12, sticky="e")

        self.fc_max = ctk.CTkEntry(
            self.frame_caminata,
            width=100,
            font=ctk.CTkFont(size=14),
            placeholder_text="Ej: 120",
            height=38,
            corner_radius=UI_RADIUS_SM,
            border_color=UI_CAMINATA_BORDER,
            fg_color=UI_CARD,
        )
        self.fc_max.grid(row=0, column=3, padx=15, pady=12, sticky="w")

        ctk.CTkLabel(
            self.frame_caminata,
            text="Distancia recorrida:",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=UI_TEXT,
        ).grid(row=1, column=0, padx=15, pady=12, sticky="e")

        self.distancia_var = ctk.StringVar(value="200")
        distancia_frame = ctk.CTkFrame(self.frame_caminata, fg_color="transparent")
        distancia_frame.grid(row=1, column=1, columnspan=3, padx=15, pady=12, sticky="w")

        ctk.CTkRadioButton(
            distancia_frame,
            text="100 metros",
            variable=self.distancia_var,
            value="100",
            font=ctk.CTkFont(size=13),
            fg_color=UI_SUCCESS,
            hover_color=UI_SUCCESS_HOVER,
            text_color=UI_TEXT,
        ).pack(side="left", padx=(0, 15))

        ctk.CTkRadioButton(
            distancia_frame,
            text="200 metros",
            variable=self.distancia_var,
            value="200",
            font=ctk.CTkFont(size=13),
            fg_color=UI_SUCCESS,
            hover_color=UI_SUCCESS_HOVER,
            text_color=UI_TEXT,
        ).pack(side="left")

        checks_frame = ctk.CTkFrame(self.frame_caminata, fg_color="transparent")
        checks_frame.grid(row=2, column=0, columnspan=4, padx=15, pady=12, sticky="w")

        self.concluida_var = ctk.BooleanVar(value=True)
        self.detuvo_var = ctk.BooleanVar(value=False)
        self.sintomas_var = ctk.BooleanVar(value=False)

        ctk.CTkCheckBox(
            checks_frame,
            text="Concluyó la marcha correctamente",
            variable=self.concluida_var,
            font=ctk.CTkFont(size=13),
            checkbox_width=22,
            checkbox_height=22,
            fg_color=UI_SUCCESS,
            hover_color=UI_SUCCESS_HOVER,
            text_color=UI_TEXT,
        ).pack(side="left", padx=(0, 20))

        ctk.CTkCheckBox(
            checks_frame,
            text="Se detuvo durante la marcha",
            variable=self.detuvo_var,
            font=ctk.CTkFont(size=13),
            checkbox_width=22,
            checkbox_height=22,
            fg_color=UI_SUCCESS,
            hover_color=UI_SUCCESS_HOVER,
            text_color=UI_TEXT,
        ).pack(side="left", padx=(0, 20))

        ctk.CTkCheckBox(
            checks_frame,
            text="Presentó síntomas",
            variable=self.sintomas_var,
            font=ctk.CTkFont(size=13),
            checkbox_width=22,
            checkbox_height=22,
            fg_color=UI_SUCCESS,
            hover_color=UI_SUCCESS_HOVER,
            text_color=UI_TEXT,
        ).pack(side="left")

        ctk.CTkLabel(
            self.frame_caminata,
            text="Escala Borg final (esfuerzo percibido):",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=UI_TEXT,
        ).grid(row=3, column=0, padx=15, pady=12, sticky="e")

        self.borg_final_var = ctk.StringVar(value="0 - Nada en absoluto")
        borg_options = [
            "0 - Nada en absoluto",
            "1 - Muy muy débil",
            "2 - Débil",
            "3 - Moderado",
            "4 - Algo fuerte",
            "5 - Fuerte",
            "6 - Fuerte",
            "7 - Muy fuerte",
            "8 - Muy muy fuerte",
            "9 - Casi máximo",
            "10 - Máximo"
        ]
        self.borg_final = ctk.CTkOptionMenu(
            self.frame_caminata,
            values=borg_options,
            variable=self.borg_final_var,
            width=280,
            font=ctk.CTkFont(size=13),
            fg_color=UI_SUCCESS,
            button_color=UI_SUCCESS_HOVER,
            button_hover_color="#14532d",
        )
        self.borg_final.grid(row=3, column=1, columnspan=3, padx=15, pady=12, sticky="w")

        row += 1

        # ==================== BOTONES ====================
        button_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        button_frame.pack(pady=(28, 36), padx=4, fill="x")

        generate_button = ctk.CTkButton(
            button_frame,
            text="Generar informe",
            height=52,
            font=ctk.CTkFont(size=17, weight="bold"),
            command=self.generar_informe_manual,
            corner_radius=UI_RADIUS_SM,
            fg_color=UI_PRIMARY,
            hover_color=UI_PRIMARY_HOVER,
        )
        generate_button.pack(side="left", fill="x", expand=True, padx=(0, 12))

        excel_button = ctk.CTkButton(
            button_frame,
            text="Cargar desde Excel (lote)",
            height=52,
            font=ctk.CTkFont(size=17, weight="bold"),
            fg_color=UI_SUCCESS,
            hover_color=UI_SUCCESS_HOVER,
            command=self.cargar_excel,
            corner_radius=UI_RADIUS_SM,
        )
        excel_button.pack(side="right", fill="x", expand=True, padx=(12, 0))

        # Validaciones
        self.dni.bind("<KeyRelease>", self.validate_dni)
        self.so2.bind("<KeyRelease>", self.validate_numeric)
        self.fc.bind("<KeyRelease>", self.validate_numeric)
        self.so2_max.bind("<KeyRelease>", self.validate_numeric)
        self.fc_max.bind("<KeyRelease>", self.validate_numeric)

    # ==================== MÉTODOS AUXILIARES UI ====================
    def _add_section_header(self, parent, text, row):
        header_frame = ctk.CTkFrame(parent, fg_color="#1e3a5f", corner_radius=8, height=45)
        header_frame.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(18, 10), padx=20)
        label = ctk.CTkLabel(
            header_frame,
            text=text,
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color="white",
        )
        label.pack(pady=10, padx=20, anchor="w")

    def _add_separator(self, parent, row):
        sep = ctk.CTkFrame(parent, height=2, fg_color="#d0e1f5", corner_radius=1)
        sep.grid(row=row, column=0, columnspan=2, sticky="ew", pady=15, padx=40)

    def _add_label(self, parent, text, row):
        label = ctk.CTkLabel(
            parent,
            text=text,
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="#0a2540",
        )
        label.grid(row=row, column=0, sticky="w", pady=10, padx=30)

    # ==================== FUNCIONES GUI ====================
    def toggle_fecha_manual(self):
        if self.tipo_fecha_var.get() == "manual":
            self.entry_fecha_manual.pack(side="left", padx=15)
        else:
            self.entry_fecha_manual.pack_forget()

    def toggle_otro_doctor(self):
        if self.deriva_var.get() == "otro":
            self.otro_doctor.grid()
        else:
            self.otro_doctor.grid_remove()

    def toggle_caminata(self):
        if self.incluir_caminata.get():
            self.frame_caminata.grid()
        else:
            self.frame_caminata.grid_remove()

    def mostrar_grados(self, value=None):
        patron = self.patron_var.get()
        for widget in self.frame_grados.winfo_children():
            widget.destroy()

        grados = ["leve", "moderado", "moderadamente severa", "severo"]
        om_kw = {
            "font": ctk.CTkFont(size=14),
            "fg_color": UI_PRIMARY,
            "button_color": UI_PRIMARY_HOVER,
            "button_hover_color": "#0a3d91",
            "corner_radius": UI_RADIUS_SM,
        }

        if patron == "Obstructivo":
            label = ctk.CTkLabel(
                self.frame_grados,
                text="Grado obstructivo:",
                font=ctk.CTkFont(size=14, weight="bold"),
                text_color=UI_TEXT,
            )
            label.grid(row=0, column=0, sticky="w", padx=15, pady=10)
            self.grado_obst = ctk.CTkOptionMenu(
                self.frame_grados, values=grados, variable=self.grado_obst_var, width=180, **om_kw
            )
            self.grado_obst.grid(row=0, column=1, padx=15, pady=10)
            self.frame_grados.grid()

        elif patron == "Restrictivo":
            label = ctk.CTkLabel(
                self.frame_grados,
                text="Grado restrictivo:",
                font=ctk.CTkFont(size=14, weight="bold"),
                text_color=UI_TEXT,
            )
            label.grid(row=0, column=0, sticky="w", padx=15, pady=10)
            self.grado_rest = ctk.CTkOptionMenu(
                self.frame_grados, values=grados, variable=self.grado_rest_var, width=180, **om_kw
            )
            self.grado_rest.grid(row=0, column=1, padx=15, pady=10)
            self.frame_grados.grid()

        elif patron == "Mixto":
            obst_label = ctk.CTkLabel(
                self.frame_grados,
                text="Obstructivo:",
                font=ctk.CTkFont(size=14, weight="bold"),
                text_color=UI_TEXT,
            )
            obst_label.grid(row=0, column=0, padx=15, pady=10)
            self.grado_obst = ctk.CTkOptionMenu(
                self.frame_grados, values=grados, variable=self.grado_obst_var, width=170, **om_kw
            )
            self.grado_obst.grid(row=0, column=1, padx=15, pady=10)

            rest_label = ctk.CTkLabel(
                self.frame_grados,
                text="Restrictivo:",
                font=ctk.CTkFont(size=14, weight="bold"),
                text_color=UI_TEXT,
            )
            rest_label.grid(row=0, column=2, padx=15, pady=10)
            self.grado_rest = ctk.CTkOptionMenu(
                self.frame_grados, values=grados, variable=self.grado_rest_var, width=170, **om_kw
            )
            self.grado_rest.grid(row=0, column=3, padx=15, pady=10)
            self.frame_grados.grid()
        else:
            self.frame_grados.grid_remove()

    def validate_dni(self, event=None):
        dni_raw = re.sub(r'\D', '', self.dni.get())
        self.dni.delete(0, "end")
        self.dni.insert(0, dni_raw)

    def validate_numeric(self, event=None):
        widget = self.focus_get()
        if widget and isinstance(widget, ctk.CTkEntry):
            value = widget.get()
            if value and not value.isdigit():
                widget.delete(0, "end")
                widget.insert(0, re.sub(r'\D', '', value))

    def obtener_fecha_seleccionada(self):
        if self.tipo_fecha_var.get() == "actual":
            return True, datetime.now().strftime("%d/%m/%Y")
        else:
            fecha_input = self.entry_fecha_manual.get().strip()
            if not re.match(r'^\d{1,2}/\d{1,2}/\d{4}$', fecha_input):
                return False, "Formato de fecha inválido. Use DD/MM/AAAA (Ej: 25/05/2023)"
            return True, fecha_input

    # ==================== ACCIONES RÁPIDAS ====================
    def abrir_carpeta_salida(self):
        self.status_var.set("Abriendo carpeta de informes…")
        ok_fecha, val_fecha = self.obtener_fecha_seleccionada()
        if not ok_fecha:
            val_fecha = datetime.now().strftime("%d/%m/%Y")
        try:
            dia, mes, anio = val_fecha.split('/')
            nombre_carpeta = f"{anio}-{mes}-{dia}"
        except Exception:
            nombre_carpeta = datetime.now().strftime("%Y-%m-%d")

        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))

        carpeta = os.path.join(base_dir, "Informes", nombre_carpeta)
        os.makedirs(carpeta, exist_ok=True)

        try:
            os.startfile(carpeta)
            self.status_var.set(f"Carpeta: {carpeta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir la carpeta:\n{e}")
            self.status_var.set("No se pudo abrir la carpeta.")

    def exportar_plantilla_excel(self):
        destino = filedialog.asksaveasfilename(
            title="Guardar plantilla Excel",
            defaultextension=".xlsx",
            filetypes=[("Archivos Excel", "*.xlsx")],
            initialfile="Plantilla_Carga_Informes.xlsx"
        )
        if not destino:
            return
        try:
            crear_plantilla_excel(destino)
            self.status_var.set("Plantilla Excel guardada correctamente.")
            messagebox.showinfo("✅ Plantilla creada", f"Plantilla guardada en:\n{destino}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo crear la plantilla:\n{e}")
            self.status_var.set("Error al crear la plantilla Excel.")

    def limpiar_formulario(self):
        self.nombre.delete(0, "end")
        self.dni.delete(0, "end")
        self.so2.delete(0, "end")
        self.fc.delete(0, "end")
        self.so2_max.delete(0, "end")
        self.fc_max.delete(0, "end")
        self.patron_var.set("Normal")
        self.grado_obst_var.set("leve")
        self.grado_rest_var.set("leve")
        self.distancia_var.set("200")
        self.concluida_var.set(True)
        self.detuvo_var.set(False)
        self.sintomas_var.set(False)
        self.borg_final_var.set("0 - Nada en absoluto")
        self.incluir_caminata.set(True)
        self.incluir_mutual.set(False)
        self.broncodilatador_var.set(False)
        self.tipo_fecha_var.set("actual")
        self.deriva_var.set("DR. GUSTAVO PIGUILLEM")
        self.otro_doctor.grid_remove()
        self.frame_caminata.grid()
        self.frame_grados.grid_remove()
        self.mostrar_grados()
        self.output_path_var.set("")
        self.summary_var.set("")
        self.status_var.set("Formulario reiniciado. Listo para generar informes.")

    # ==================== GENERADORES ====================
    def generar_informe_manual(self):
        self.status_var.set("Generando informe…")
        ok_fecha, val_fecha = self.obtener_fecha_seleccionada()
        if not ok_fecha:
            messagebox.showerror("Error de Fecha", val_fecha)
            self.status_var.set("Corrija la fecha del informe.")
            return

        datos = {}
        datos['nombre'] = self.nombre.get().strip().upper()

        if self.deriva_var.get() == "otro":
            doctor = self.otro_doctor.get().strip().upper()
            datos['deriva'] = f"DR. {doctor}" if doctor else "DR. GUSTAVO PIGUILLEM"
        else:
            datos['deriva'] = self.deriva_var.get()

        datos['dni_raw'] = re.sub(r'\D', '', self.dni.get())
        datos['so2'] = self.so2.get().strip()
        datos['fc'] = self.fc.get().strip()
        datos['patron'] = self.patron_var.get()
        datos['grado_obst'] = self.grado_obst_var.get()
        datos['grado_rest'] = self.grado_rest_var.get()
        datos['broncodilatador_positivo'] = self.broncodilatador_var.get()
        datos['incluir_caminata'] = self.incluir_caminata.get()
        datos['incluir_mutual'] = self.incluir_mutual.get()

        if datos['incluir_caminata']:
            datos['so2_max'] = self.so2_max.get()
            datos['fc_max'] = self.fc_max.get()
            datos['distancia'] = self.distancia_var.get()
            datos['concluida'] = self.concluida_var.get()
            datos['detuvo'] = self.detuvo_var.get()
            datos['sintomas'] = self.sintomas_var.get()
            borg_str = self.borg_final_var.get()
            datos['borg_final'] = int(borg_str.split(' - ')[0])

        datos['fecha_impresion'] = val_fecha

        exito, mensaje = self.crear_documento_logica(datos)

        if exito:
            carpeta = os.path.dirname(mensaje.split('\n')[0] if isinstance(mensaje, str) and '\n' in mensaje else mensaje) if isinstance(mensaje, str) else ""
            try:
                if carpeta:
                    os.startfile(carpeta)
            except Exception:
                pass
            self.status_var.set("Informe generado correctamente.")
            messagebox.showinfo("✅ ¡ÉXITO!", f"Informes generados correctamente:\n\n{mensaje}")
        else:
            self.status_var.set("Error al generar el informe.")
            messagebox.showerror("❌ Error", mensaje)

    def cargar_excel(self):
        self.status_var.set("Procesando archivo Excel…")
        ok_fecha, val_fecha = self.obtener_fecha_seleccionada()
        if not ok_fecha:
            messagebox.showerror("Error de Fecha", val_fecha)
            self.status_var.set("Corrija la fecha del informe.")
            return

        filename = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xls")]
        )
        if not filename:
            return

        try:
            df = pd.read_excel(filename)
            df = df.fillna('')
            count_ok = count_err = 0

            for index, row in df.iterrows():
                datos = {}
                datos['nombre'] = str(row.get('Nombre', '')).strip().upper()
                datos['dni_raw'] = str(row.get('DNI', '')).strip()
                doctor_excel = str(row.get('Deriva', '')).strip().upper()
                datos['deriva'] = "DR. GUSTAVO PIGUILLEM" if not doctor_excel or "PIGUILLEM" in doctor_excel else (f"DR. {doctor_excel}" if not doctor_excel.startswith("DR.") else doctor_excel)

                datos['so2'] = str(row.get('SO2', '0')).split('.')[0]
                datos['fc'] = str(row.get('FC', '0')).split('.')[0]
                datos['patron'] = str(row.get('Patron', 'Normal')).capitalize()
                datos['grado_obst'] = str(row.get('Grado_Obst', 'leve')).lower()
                datos['grado_rest'] = str(row.get('Grado_Rest', 'leve')).lower()

                mutual_val = str(row.get('Mutual', 'NO')).upper()
                datos['incluir_mutual'] = mutual_val in ('SI', 'S', 'YES')

                incluir = str(row.get('Caminata', 'NO')).upper()
                datos['incluir_caminata'] = incluir in ('SI', 'S', 'YES')

                if datos['incluir_caminata']:
                    datos['so2_max'] = str(row.get('SO2_Max', '100')).split('.')[0]
                    datos['fc_max'] = str(row.get('FC_Max', '120')).split('.')[0]
                    datos['distancia'] = str(row.get('Distancia', '200'))
                    datos['concluida'] = str(row.get('Concluida', 'SI')).upper() in ('SI', 'S')
                    datos['detuvo'] = str(row.get('Detuvo', 'NO')).upper() in ('SI', 'S')
                    datos['sintomas'] = str(row.get('Sintomas', 'NO')).upper() in ('SI', 'S')
                    borg_excel = str(row.get('Borg_Final', '0 - Nada en absoluto')).strip()
                    try:
                        datos['borg_final'] = int(borg_excel.split(' - ')[0] if ' - ' in borg_excel else borg_excel)
                    except Exception:
                        datos['borg_final'] = 0

                datos['fecha_impresion'] = val_fecha
                exito, msg = self.crear_documento_logica(datos)
                if exito:
                    count_ok += 1
                else:
                    count_err += 1

            self.status_var.set(
                f"Lote finalizado: {count_ok} informes generados, {count_err} errores."
            )
            messagebox.showinfo("📊 Proceso por Lotes", f"Proceso finalizado.\n\n✅ Generados correctamente: {count_ok}\n❌ Errores: {count_err}")

            if count_ok > 0:
                base_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
                d, m, y = val_fecha.split('/')
                carpeta = os.path.join(base_dir, "Informes", f"{y}-{m}-{d}")
                try:
                    os.startfile(carpeta)
                except Exception:
                    pass
        except Exception as e:
            self.status_var.set("Error al leer el archivo Excel.")
            messagebox.showerror("Error Excel", f"No se pudo procesar el archivo:\n{str(e)}")

    def crear_documento_logica(self, datos):
        try:
            nombre = datos.get('nombre', '')
            if not nombre:
                return False, "Falta nombre"

            dni_raw = re.sub(r'\D', '', str(datos.get('dni_raw', '')))
            if len(dni_raw) == 0:
                dni = "0"
            elif len(dni_raw) <= 3:
                dni = dni_raw
            elif len(dni_raw) <= 6:
                dni = f"{dni_raw[:-3]}.{dni_raw[-3:]}"
            else:
                dni = f"{dni_raw[:-6]}.{dni_raw[-6:-3]}.{dni_raw[-3:]}"

            deriva = datos.get('deriva', '')
            so2 = re.sub(r'\D', '', str(datos.get('so2', '0'))) or "0"
            fc = re.sub(r'\D', '', str(datos.get('fc', '0'))) or "0"

            patron = datos.get('patron', 'Normal')
            es_normal = (patron == "Normal")
            grado_obst = datos.get('grado_obst', 'leve')
            grado_rest = datos.get('grado_rest', 'leve')
            broncodilatador_positivo = datos.get('broncodilatador_positivo', False)

            if es_normal:
                informe = "El paciente presenta resultados normales."
            elif patron == "Obstructivo":
                informe = f"El paciente presenta déficit respiratorio (obstrucción {grado_obst}) a las pequeñas vías respiratorias aéreas."
            elif patron == "Restrictivo":
                informe = f"El paciente presenta déficit respiratorio (restricción {grado_rest}) a las vías respiratorias aéreas."
            else:
                informe = f"El paciente presenta déficit respiratorio (restricción {grado_rest} - obstrucción {grado_obst}) a las vías respiratorias aéreas."

            fecha_impresion = datos.get('fecha_impresion', datetime.now().strftime("%d/%m/%Y"))
            try:
                dia, mes, anio = fecha_impresion.split('/')
                nombre_carpeta = f"{anio}-{mes}-{dia}"
            except Exception:
                nombre_carpeta = datetime.now().strftime("%Y-%m-%d")

            incluir_caminata = datos.get('incluir_caminata', False)
            incluir_mutual = datos.get('incluir_mutual', False)

            if getattr(sys, 'frozen', False):
                base_dir = os.path.dirname(sys.executable)
            else:
                base_dir = os.path.dirname(os.path.abspath(__file__))

            carpeta = os.path.join(base_dir, "Informes", nombre_carpeta)
            os.makedirs(carpeta, exist_ok=True)

            archivos_generados = []

            doc_normal = Document()
            for section in doc_normal.sections:
                section.top_margin = Inches(0.8)
                section.bottom_margin = Inches(0.6)
                section.left_margin = Inches(1.2)
                section.right_margin = Inches(1.2)

            crear_encabezado(doc_normal)
            agregar_fecha(doc_normal, fecha_impresion)
            agregar_datos_paciente(doc_normal, nombre, dni, deriva)
            agregar_seccion_espirometria(doc_normal, so2, fc, informe, es_normal, broncodilatador_positivo)

            so2_vals = []
            fc_vals = []
            borg_vals = []
            distancia = datos.get('distancia', '200')
            concluida = datos.get('concluida', True)
            detuvo = datos.get('detuvo', False)
            sintomas = datos.get('sintomas', False)

            if incluir_caminata:
                try:
                    so2_reposo = int(so2)
                    so2_regreso = int(datos.get('so2_max') or 100)
                    fc_reposo = int(fc)
                    fc_maximo = int(datos.get('fc_max') or 120)
                    borg_final = int(datos.get('borg_final', 0))
                except ValueError:
                    so2_reposo = so2_regreso = 90
                    fc_reposo = fc_maximo = 60
                    borg_final = 0

                so2_vals = interpolar_valores(so2_reposo, so2_regreso, 7)
                fc_vals = interpolar_valores(fc_reposo, fc_maximo, 7)
                borg_vals = interpolar_valores(0, borg_final, 7) if borg_final > 0 else [0, 0, 0, 0, 0, 0, 1]

                agregar_salto_pagina(doc_normal)
                crear_encabezado(doc_normal)
                agregar_fecha(doc_normal, fecha_impresion)
                agregar_datos_paciente(doc_normal, nombre, dni, deriva)
                agregar_seccion_caminata(doc_normal, so2_vals, fc_vals, distancia, concluida, detuvo, sintomas, borg_vals)
                agregar_firma(doc_normal, as_footer=True)
            else:
                agregar_firma(doc_normal, as_footer=True)

            tipo = "Completo" if incluir_caminata else "Espirometria"
            archivo_normal = f"Informe_{tipo}_{nombre.replace(' ', '_')}_{fecha_impresion.replace('/', '-')}.docx"
            ruta_normal = os.path.join(carpeta, archivo_normal)
            doc_normal.save(ruta_normal)
            archivos_generados.append(ruta_normal)

            if incluir_mutual and incluir_caminata:
                doc_mutual = crear_informe_mutual(
                    nombre, dni, fecha_impresion, deriva, so2, fc,
                    so2_vals, fc_vals, borg_vals, distancia,
                    concluida, detuvo, sintomas, informe,
                    patron, grado_obst, grado_rest
                )

                archivo_mutual = f"MUTUAL_Informe_{nombre.replace(' ', '_')}_{fecha_impresion.replace('/', '-')}.docx"
                ruta_mutual = os.path.join(carpeta, archivo_mutual)
                doc_mutual.save(ruta_mutual)
                archivos_generados.append(ruta_mutual)

            if len(archivos_generados) == 1:
                return True, archivos_generados[0]
            else:
                resumen = f"Se generaron {len(archivos_generados)} informes:\n"
                for arch in archivos_generados:
                    resumen += f"• {os.path.basename(arch)}\n"
                return True, resumen

        except Exception as e:
            return False, str(e)


if __name__ == "__main__":
    app = App()
    app.mainloop()