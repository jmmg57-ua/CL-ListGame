from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import os

doc = Document()

# ── Estilos base ──
style = doc.styles['Normal']
font = style.font
font.name = 'Calibri'
font.size = Pt(11)
font.color.rgb = RGBColor(0x33, 0x33, 0x33)

# Helper: heading con color
def add_heading_colored(text, level=1, color=RGBColor(0x0B, 0x2A, 0x4A)):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = color
    return h

def add_bold_line(text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(11)
    return p

def add_code_block(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = 'Consolas'
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)
    # Fondo gris claro simulado con shading
    shading = run._element.get_or_add_rPr()
    shd = shading.makeelement(qn('w:shd'), {
        qn('w:val'): 'clear',
        qn('w:color'): 'auto',
        qn('w:fill'): 'F0F0F0'
    })
    shading.append(shd)
    return p

def add_tip(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    run = p.add_run('💡 ')
    run.font.size = Pt(11)
    run2 = p.add_run(text)
    run2.font.size = Pt(11)
    run2.font.italic = True
    run2.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    return p

def add_warning(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    run = p.add_run('⚠️ ')
    run.font.size = Pt(11)
    run2 = p.add_run(text)
    run2.font.size = Pt(11)
    run2.font.color.rgb = RGBColor(0xCC, 0x66, 0x00)
    return p

# ═══════════════════════════════════════════
# PORTADA
# ═══════════════════════════════════════════
doc.add_paragraph()  # espacio
title = doc.add_heading('Guía de Despliegue', level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
for run in title.runs:
    run.font.color.rgb = RGBColor(0x0B, 0x2A, 0x4A)
    run.font.size = Pt(28)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('Proyectos interactivos para stands y eventos')
run.font.size = Pt(14)
run.font.color.rgb = RGBColor(0x00, 0xB4, 0xD8)
run.font.italic = True

doc.add_paragraph()  # espacio

projects_line = doc.add_paragraph()
projects_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = projects_line.add_run('Wordle en Español  ·  Ruleta de Premios')
run.font.size = Pt(13)
run.font.bold = True
run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

doc.add_paragraph()
date_line = doc.add_paragraph()
date_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = date_line.add_run('Cloud Levante & IONOS — Marzo 2026')
run.font.size = Pt(11)
run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

doc.add_page_break()

# ═══════════════════════════════════════════
# ANTES DE EMPEZAR
# ═══════════════════════════════════════════
add_heading_colored('Antes de empezar', level=1)

doc.add_paragraph(
    'Lo único que necesitas tener instalado es Node.js. Si no lo tienes, '
    'bájatelo de la web oficial:'
)

p = doc.add_paragraph()
run = p.add_run('👉 https://nodejs.org')
run.font.color.rgb = RGBColor(0x00, 0x7A, 0xCC)
run.bold = True

doc.add_paragraph(
    'Elige siempre la versión LTS (la de la izquierda), que es la estable '
    'y la que no da problemas. Instálalo con todo por defecto, siguiente-siguiente-fin.'
)

add_tip(
    'Para comprobar que se ha instalado bien, abre una terminal (cmd en Windows, '
    'Terminal en Mac) y escribe: node --version. Si te sale un número de versión, todo correcto.'
)

doc.add_paragraph()

# ═══════════════════════════════════════════
# PASO 1: BAJARSE EL CÓDIGO
# ═══════════════════════════════════════════
add_heading_colored('Paso 1 — Bajarse el código', level=1)

doc.add_paragraph('Tienes dos proyectos que descargar. Aquí van los enlaces de cada repo:')

doc.add_paragraph()
add_bold_line('🎯 Wordle en Español')
p = doc.add_paragraph()
run = p.add_run('https://github.com/jmmg57-ua/WordleEspa-ol')
run.font.color.rgb = RGBColor(0x00, 0x7A, 0xCC)

doc.add_paragraph()
add_bold_line('🎰 Ruleta de Premios')
p = doc.add_paragraph()
run = p.add_run('https://github.com/jmmg57-ua/RuletaPremios')
run.font.color.rgb = RGBColor(0x00, 0x7A, 0xCC)

doc.add_paragraph()
doc.add_paragraph('Para descargar cada uno, tienes dos opciones:')

doc.add_paragraph()
add_bold_line('Opción A — Con Git (si lo tienes instalado):')
doc.add_paragraph('Abre la terminal en la carpeta donde quieras guardar el proyecto y ejecuta:')
add_code_block('git clone https://github.com/jmmg57-ua/WordleEspa-ol.git')
add_code_block('git clone https://github.com/jmmg57-ua/RuletaPremios.git')

doc.add_paragraph()
add_bold_line('Opción B — Sin Git (la fácil):')
doc.add_paragraph(
    'Entra al enlace del repo en tu navegador, dale al botón verde de "Code" '
    'y luego a "Download ZIP". Descomprime la carpeta donde quieras (el escritorio, por ejemplo).'
)

doc.add_paragraph()

# ═══════════════════════════════════════════
# PASO 2: WORDLE
# ═══════════════════════════════════════════
add_heading_colored('Paso 2 — Levantar el Wordle en Español', level=1)

doc.add_paragraph(
    'Este proyecto es un clon del Wordle adaptado al español, con miles de palabras '
    'y un modo especial de ciberseguridad. Usa React + TypeScript + Tailwind CSS.'
)

doc.add_paragraph()
doc.add_paragraph('Abre una terminal dentro de la carpeta del proyecto (WordleEspa-ol) y ejecuta:')

doc.add_paragraph()
add_bold_line('1. Instalar las dependencias:')
add_code_block('npm install')

doc.add_paragraph()
add_bold_line('2. Arrancar el servidor:')
add_code_block('npm start')

doc.add_paragraph()
doc.add_paragraph(
    'Se te abrirá automáticamente en el navegador. Si no se abre solo, '
    'entra a http://localhost:3000 manualmente.'
)

add_tip(
    'Este es el proyecto "normal", no tiene ninguna historia rara con versiones. '
    'El típico npm install + npm start de toda la vida.'
)

doc.add_paragraph()

# ═══════════════════════════════════════════
# PASO 3: RULETA
# ═══════════════════════════════════════════
add_heading_colored('Paso 3 — Levantar la Ruleta de Premios', level=1)

doc.add_paragraph(
    'Este proyecto es una ruleta interactiva de premios personalizable, '
    'hecha con React 19 + Vite. Aquí hay un pequeño matiz con la instalación.'
)

doc.add_paragraph()
add_warning(
    'Este proyecto usa React 19 y algunas dependencias todavía no son '
    'compatibles al 100%. Por eso el comando de instalación lleva una flag especial.'
)

doc.add_paragraph()
doc.add_paragraph('Abre una terminal dentro de la carpeta del proyecto (RuletaPremios) y ejecuta:')

doc.add_paragraph()
add_bold_line('1. Instalar las dependencias (con el parche de compatibilidad):')
add_code_block('npm install --legacy-peer-deps')

doc.add_paragraph()
add_bold_line('2. Arrancar el servidor (usa Vite, así que el comando es diferente):')
add_code_block('npm run dev')

doc.add_paragraph()
doc.add_paragraph(
    'Vite te mostrará la URL en la terminal (normalmente http://localhost:5173). '
    'Haz Ctrl+clic en el enlace o cópialo en el navegador.'
)

add_tip(
    'Si npm install te da error o se queda colgado, borra la carpeta node_modules '
    'que se haya creado y vuelve a ejecutar el comando del paso 1.'
)

doc.add_paragraph()

# ═══════════════════════════════════════════
# RESUMEN RÁPIDO
# ═══════════════════════════════════════════
add_heading_colored('Resumen rápido', level=1)

doc.add_paragraph(
    'Para que lo tengas a mano, aquí va la chuleta con los comandos de cada proyecto:'
)

# Tabla resumen
table = doc.add_table(rows=4, cols=3)
table.style = 'Light Grid Accent 1'
table.alignment = WD_TABLE_ALIGNMENT.CENTER

headers = ['', 'Wordle en Español', 'Ruleta de Premios']
for i, text in enumerate(headers):
    cell = table.rows[0].cells[i]
    cell.text = text
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.bold = True
            run.font.size = Pt(10)

data = [
    ['Stack',        'React + TypeScript',    'React 19 + Vite'],
    ['Instalar',     'npm install',           'npm install --legacy-peer-deps'],
    ['Arrancar',     'npm start',             'npm run dev'],
]

for row_idx, row_data in enumerate(data):
    for col_idx, text in enumerate(row_data):
        cell = table.rows[row_idx + 1].cells[col_idx]
        cell.text = text
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(10)
                if col_idx == 0:
                    run.bold = True

doc.add_paragraph()

# ═══════════════════════════════════════════
# SOLUCIÓN DE PROBLEMAS
# ═══════════════════════════════════════════
add_heading_colored('Si algo falla...', level=1)

doc.add_paragraph()
add_bold_line('❌ "npm: command not found"')
doc.add_paragraph(
    'No tienes Node.js instalado (o no se ha añadido al PATH). Vuelve al principio '
    'de esta guía e instálalo desde nodejs.org.'
)

doc.add_paragraph()
add_bold_line('❌ Error raro al hacer npm install en la Ruleta')
doc.add_paragraph(
    'Asegúrate de que estás usando el comando con la flag --legacy-peer-deps. '
    'Si ya la usaste y sigue fallando, borra la carpeta node_modules y el archivo '
    'package-lock.json, y vuelve a intentarlo:'
)
add_code_block('rm -rf node_modules package-lock.json')
add_code_block('npm install --legacy-peer-deps')
add_tip('En Windows, en vez de rm -rf, borra las carpetas manualmente o usa: rmdir /s /q node_modules')

doc.add_paragraph()
add_bold_line('❌ "El puerto ya está en uso"')
doc.add_paragraph(
    'Si tienes los dos proyectos corriendo a la vez, no hay problema: '
    'cada uno usa un puerto diferente (3000 el Wordle, 5173 la Ruleta). '
    'Pero si ya tienes algo ocupando ese puerto, cierra la otra terminal o cambia el puerto.'
)

doc.add_paragraph()
add_bold_line('❌ La página se queda en blanco')
doc.add_paragraph(
    'Abre la consola del navegador (F12 > pestaña "Console") y mira qué error sale. '
    'Lo más probable es que no se hayan instalado bien las dependencias. Vuelve a hacer npm install.'
)

doc.add_paragraph()

# ═══════════════════════════════════════════
# GUARDAR
# ═══════════════════════════════════════════
output_path = os.path.join(os.path.dirname(__file__), 'Guia_Despliegue_Proyectos.docx')
doc.save(output_path)
print(f'Documento guardado en: {output_path}')
