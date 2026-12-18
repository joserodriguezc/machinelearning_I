"""Genera el informe de la Fase 1 (MCDI504_S1_1_GRUPO10) sobre la plantilla institucional.

Lee las tablas y figuras que exporta ``notebooks/F1_Definicion.ipynb`` (``data/processed`` y ``figuras``),
verifica que las cifras citadas coincidan con ``resumen_ejecucion.json`` y construye el DOCX con
python-docx. Con ``--pdf`` abre el documento en Microsoft Word (Windows) para actualizar el índice
y exportarlo a PDF.

Uso (desde la raíz del repositorio, después de ejecutar el notebook)::

    uv run python sumativa1/scripts/generar_informe.py --pdf
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import subprocess
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = Path(__file__).resolve().parents[1]
PLANTILLA = BASE / "docs" / "f1_s01_evaluacion_entregable.docx"
TABLAS = BASE / "data" / "processed"
FIGURAS = BASE / "figuras"
SALIDA = BASE / "informe" / "MCDI504_S1_1_GRUPO10.docx"
REPO_URL = "https://github.com/joserodriguezc/machinelearning_I"

AZUL_TITULO = RGBColor(0x19, 0x20, 0x2E)   # color de los títulos de la plantilla
GRIS = "F2F2F2"

# --------------------------------------------------------------------------- verificación de cifras
RESUMEN = json.loads((TABLAS / "resumen_ejecucion.json").read_text(encoding="utf-8"))
C = RESUMEN["cifras"]
assert RESUMEN["comprobaciones_ok"] == RESUMEN["comprobaciones_total"], "El notebook tiene comprobaciones fallidas."
ESPERADO = {
    "n_filas": 10000, "n_fallas": 339, "n_sin_falla": 9661, "tasa_falla": 0.0339, "razon_desbalance": 28.5,
    "fallas_sin_modo": 9, "rnf_sin_falla": 18, "multimodo": 24, "concordancia_HDF": 1.0,
    "concordancia_PWF": 1.0, "concordancia_OSF": 1.0, "autocorr_aire": 0.9994, "autocorr_desgaste": 0.9306,
    "n_train": 8000, "n_test": 2000, "fallas_test": 68, "base_exactitud": 0.966, "base_pr_auc": 0.034,
    "ventana_hdf": 114, "ventana_fallas": 0.4484, "falsas_alarmas": 387, "fallas_omitidas": 267,
    "fallas_no_atipicas": 0.7876,
}
for k, v in ESPERADO.items():
    assert C[k] == v, f"La cifra {k} del informe ({v}) no coincide con el notebook ({C[k]})."
assert C["modos"] == {"TWF": 46, "HDF": 115, "PWF": 95, "OSF": 98, "RNF": 19}
assert C["tasa_max_tramo"]["Rotational speed"] == 16.5 and C["tasa_max_tramo"]["Torque"] == 18.5
N_TABLAS_NB, N_FIGURAS_NB = len(RESUMEN["tablas"]), len(RESUMEN["figuras"])
N_COMPROBACIONES = RESUMEN["comprobaciones_total"]


def leer(num: str) -> pd.DataFrame:
    return pd.read_csv(TABLAS / f"tabla_{num.replace('.', '_')}.csv", dtype=str, keep_default_na=False)


# --------------------------------------------------------------------------- documento y estilos
doc = Document(PLANTILLA)

normal = doc.styles["Normal"]
normal.font.name = "Arial"
normal.font.size = Pt(11)
normal.paragraph_format.line_spacing = 1.15
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")


def estilo_titulo(nombre, tam, nivel, antes, despues):
    try:
        st = doc.styles[nombre]
    except KeyError:
        st = doc.styles.add_style(nombre, WD_STYLE_TYPE.PARAGRAPH)
    st.base_style = doc.styles["Normal"]
    st.font.name, st.font.size, st.font.bold = "Arial", Pt(tam), True
    st.font.color.rgb = AZUL_TITULO
    pf = st.paragraph_format
    pf.space_before, pf.space_after, pf.keep_with_next = Pt(antes), Pt(despues), True
    pf.line_spacing = 1.0
    ppr = st.element.get_or_add_pPr()
    lvl = OxmlElement("w:outlineLvl")
    lvl.set(qn("w:val"), str(nivel))
    ppr.append(lvl)
    return st


estilo_titulo("Heading 1", 14, 0, 18, 8)
estilo_titulo("Heading 2", 11.5, 1, 12, 4)

# --------------------------------------------------------------------------- portada (plantilla)
pars = doc.paragraphs


def completar(p, valor):
    r = p.add_run(" " + valor)
    r.bold = False


completar(pars[24], "José Ignacio Rodríguez Cisternas, Sebastián Eduardo Rojas Araya y Yerko Gallardo Miranda (Grupo 10)")
completar(pars[26], "MCDI504 Machine Learning I")
completar(pars[28], "17 de diciembre de 2026")
# Líneas adicionales con el mismo formato que «Curso:» (docente y repositorio).
from docx.text.paragraph import Paragraph

for etiqueta, valor in [("Repositorio:", REPO_URL), ("Docente:", "David Ruete")]:
    nuevo = copy.deepcopy(pars[26]._p)
    pars[26]._p.addnext(nuevo)
    p = Paragraph(nuevo, pars[26]._parent)
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    p.runs[0].text = etiqueta
    completar(p, valor)
# La plantilla limita estos campos a una columna angosta (sangría derecha de 14 cm): se libera el ancho
# para que la portada quepa en una página, y se eliminan los párrafos vacíos entre los campos.
for p in list(doc.paragraphs):
    if p._p.xpath("./w:pPr/w:sectPr"):
        break
    if p.text.startswith(("Nombre integrante", "Curso:", "Docente:", "Repositorio:", "Fecha:")):
        p.paragraph_format.right_indent = Cm(0)
        p.paragraph_format.space_after = Pt(6)
for i in (27, 25):
    if not pars[i].text.strip():
        pars[i]._p.getparent().remove(pars[i]._p)

# El número de página de la plantilla está en un cuadro de texto de 13 pt que corta los números de dos
# cifras: se ensancha hacia la izquierda y se alinea a la derecha.
for parte in doc.part.package.parts:
    if "header" not in str(parte.partname):
        continue
    raiz = parte.element if hasattr(parte, "element") else None
    if raiz is None:
        continue
    for el in raiz.iter():
        if el.get("cx") == "166370":
            el.set("cx", "300000")
        if el.tag == qn("wp:posOffset") and el.text == "7117058":
            el.text = "6983428"
        estilo = el.get("style")
        if estilo and "margin-left:560.4pt" in estilo:
            el.set("style", estilo.replace("margin-left:560.4pt", "margin-left:549.9pt").replace("width:13.1pt", "width:23.6pt"))
    for txbx in raiz.iter(qn("w:txbxContent")):
        for pp in txbx.iter(qn("w:pPr")):
            for ind in pp.findall(qn("w:ind")):
                pp.remove(ind)
            if pp.find(qn("w:jc")) is None:
                jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "right")
                rpr = pp.find(qn("w:rPr"))
                rpr.addprevious(jc) if rpr is not None else pp.append(jc)

# Se retira la lista de «APARTADOS» de la plantilla (todo lo que sigue al salto de sección de la portada).
cuerpo = doc.element.body
inicio = next(i for i, p in enumerate(doc.paragraphs) if p._p.xpath("./w:pPr/w:sectPr"))
for p in doc.paragraphs[inicio + 1:]:
    cuerpo.remove(p._p)

# --------------------------------------------------------------------------- utilidades de contenido
CONT = {"tabla": 0, "figura": 0}
CLAVES: dict[str, str] = {}


# Extranjerismos que van en cursiva y nombres de clases de scikit-learn que van como código, aunque el texto
# venga de las tablas del notebook sin marcas.
_EXTRANJERISMOS = re.compile(r"(?<![\w-])(recall|Recall|accuracy|clustering|Target|Regression|commits?|Commit)(?![\w-])")
_CLASES = re.compile(r"(?<![\w`])(Pipeline|StratifiedKFold|ColumnTransformer)(?![\w`])")


def _marcar(texto):
    partes = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)", texto)
    for i, parte in enumerate(partes):
        if parte and not parte.startswith(("*", "`")):
            parte = _EXTRANJERISMOS.sub(r"*\1*", parte)
            partes[i] = _CLASES.sub(r"`\1`", parte)
    return "".join(partes)


def _runs(p, texto, tam=None, color=None, marcar=True):
    # Interpreta **negrita**, *cursiva* y `código` en el texto.
    if marcar:
        texto = _marcar(texto)
    for parte in re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)", texto):
        if not parte:
            continue
        if parte.startswith("**"):
            r = p.add_run(parte[2:-2]); r.bold = True
        elif parte.startswith("*"):
            r = p.add_run(parte[1:-1]); r.italic = True
        elif parte.startswith("`"):
            r = p.add_run(parte[1:-1]); r.font.name = "Consolas"; r.font.size = Pt(9.5)
        else:
            r = p.add_run(parte)
        if tam:
            r.font.size = Pt(tam)
        if color:
            r.font.color.rgb = color
    return p


def h1(texto, salto=False):
    p = doc.add_paragraph(texto, style="Heading 1")
    p.paragraph_format.page_break_before = salto
    return p


def h2(texto):
    return doc.add_paragraph(texto, style="Heading 2")


def par(texto, despues=6, sangria=None, alinear=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(despues)
    p.alignment = alinear
    if sangria is not None:
        p.paragraph_format.left_indent = Cm(sangria)
    return _runs(p, texto)


def viñetas(items, numeradas=False):
    for i, it in enumerate(items, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.9)
        p.paragraph_format.first_line_indent = Cm(-0.5)
        p.paragraph_format.space_after = Pt(3)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _runs(p, (f"{i}.\t" if numeradas else "•\t") + it)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(0.9))


def _borde(celda, lados):
    tcpr = celda._tc.get_or_add_tcPr()
    bordes = OxmlElement("w:tcBorders")
    for lado, val in lados.items():
        b = OxmlElement(f"w:{lado}")
        b.set(qn("w:val"), val)
        b.set(qn("w:sz"), "8" if val != "nil" else "0")
        b.set(qn("w:color"), "7F7F7F")
        bordes.append(b)
    tcpr.append(bordes)


def _sombra(celda, color):
    tcpr = celda._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), color)
    tcpr.append(shd)


def rotulo(tipo, titulo, prefijo="", clave=None):
    # Rótulo APA 7: número en negrita y título en cursiva, sobre la tabla o figura.
    if prefijo:
        num = prefijo
    else:
        CONT[tipo] += 1
        num = str(CONT[tipo])
    if clave:
        CLAVES[("T:" if tipo == "tabla" else "F:") + clave] = num
    p = doc.add_paragraph()
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(8), Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(f"{'Tabla' if tipo == 'tabla' else 'Figura'} {num}"); r.bold = True
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after, p2.paragraph_format.keep_with_next = Pt(4), True
    r = p2.add_run(titulo); r.italic = True
    return num


def nota(texto):
    p = doc.add_paragraph()
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(3), Pt(8)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run("Nota. "); r.italic = True; r.font.size = Pt(9.5)
    _runs(p, texto, tam=9.5)


_NUM = re.compile(r"-?\d+\.\d+")


def _num_es(m: re.Match) -> str:
    # Redondea a 4 decimales como máximo y usa coma decimal (convención en español).
    txt = m.group(0)
    dec = min(len(txt.split(".")[1]), 4)
    v = round(float(txt), dec)
    s = f"{0.0 if v == 0 else v:.{dec}f}"
    if len(txt.split(".")[1]) > 4:          # artefacto de coma flotante: se quitan los ceros sobrantes
        s = s.rstrip("0").rstrip(".") if "." in s else s
        s = s if "." in s else s + ".0"
    return s.replace(".", ",")


def celda_es(v: str) -> str:
    # Solo convierte celdas que son un número o un rango numérico, o una razón «28.5:1»; así no se tocan
    # versiones (3.14.4) ni referencias a tablas del notebook («Tabla 5.4»).
    s = str(v)
    if re.fullmatch(r"-?\d+\.\d+|-?\d+(\.\d+)? – -?\d+(\.\d+)?", s):
        return _NUM.sub(_num_es, s)
    return re.sub(r"\b(\d+)\.(\d+):1\b", r"\1,\2:1", s)


def tabla(df: pd.DataFrame, titulo, fuente, anchos=None, prefijo="", tam=9.5, clave=None):
    num = rotulo("tabla", titulo, prefijo, clave)
    t = doc.add_table(rows=1, cols=len(df.columns))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for j, col in enumerate(df.columns):
        c = t.rows[0].cells[j]
        c.text = ""
        _runs(c.paragraphs[0], f"**{col}**", tam=tam)
        _sombra(c, GRIS)
    for _, fila in df.iterrows():
        celdas = t.add_row().cells
        for j, v in enumerate(fila):
            celdas[j].text = ""
            _runs(celdas[j].paragraphs[0], celda_es(v), tam=tam)
    n = len(t.rows)
    for i, row in enumerate(t.rows):
        trpr = row._tr.get_or_add_trPr()
        if i == 0:
            h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trpr.append(h)
        cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); trpr.append(cs)
        for c in row.cells:
            _borde(c, {"left": "nil", "right": "nil", "top": "single" if i <= 1 else "nil",
                       "bottom": "single" if i in (0, n - 1) else "dotted"})
            for p in c.paragraphs:
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.line_spacing = 1.0
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                # La última fila queda unida a la nota, para que la nota no quede sola en otra página.
                p.paragraph_format.keep_with_next = i == n - 1
    if anchos:
        for row in t.rows:
            for j, a in enumerate(anchos):
                row.cells[j].width = Cm(a)
    nota(fuente)
    return num


def figura(nombre, titulo, fuente, ancho=16.5, prefijo="", clave=None):
    num = rotulo("figura", titulo, prefijo, clave)
    doc.add_picture(str(FIGURAS / nombre), width=Cm(ancho))
    pic = doc.paragraphs[-1]
    pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic.paragraph_format.keep_with_next = True
    nota(fuente)
    return num


def codigo(lineas):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]
    _sombra(c, "F5F5F5")
    _borde(c, {"left": "single", "right": "single", "top": "single", "bottom": "single"})
    c.text = ""
    p = c.paragraphs[0]
    p.paragraph_format.line_spacing = 1.0
    for i, ln in enumerate(lineas):
        r = p.add_run(ln)
        r.font.name, r.font.size = "Consolas", Pt(8.5)
        if i < len(lineas) - 1:
            r.add_break()
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def indice():
    p = doc.add_paragraph()
    r = p.add_run()
    for tipo, texto in [("begin", None), (None, 'TOC \\o "1-2" \\h \\z \\u'), ("separate", None),
                        (None, "Actualice el índice (F9) para ver la numeración de páginas."), ("end", None)]:
        if tipo:
            f = OxmlElement("w:fldChar"); f.set(qn("w:fldCharType"), tipo); r._r.append(f)
        elif "TOC" in texto:
            it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = texto; r._r.append(it)
        else:
            tx = OxmlElement("w:t"); tx.text = texto; r._r.append(tx)


def ref(texto):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-1.27)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _runs(p, texto, marcar=False)


NB = "notebook `F1_Definicion.ipynb`"

# =========================================================================== I. PORTADA E ÍNDICE
h1("I. Portada e índice")
par("La portada identifica la asignatura, el equipo, el docente, la fecha y el repositorio del proyecto. El índice "
    "numera los apartados II a XI y sus subapartados, en el mismo orden que exige la pauta de la evaluación.")
indice()

# =========================================================================== II. INTRODUCCIÓN
h1("II. Introducción y contextualización", salto=True)
h2("2.1 Contexto del caso")
par("En la manufactura, una detención no planificada de una máquina herramienta interrumpe la línea, daña piezas y "
    "herramientas y obliga a reparaciones urgentes. Las estrategias tradicionales son el mantenimiento **correctivo**, que "
    "repara cuando la falla ya ocurrió, y el **preventivo**, que interviene a intervalos fijos aunque la máquina esté sana. "
    "El **mantenimiento predictivo** propone usar las condiciones de operación registradas por sensores para anticipar "
    "cuándo un proceso tiene riesgo de fallar e intervenir solo entonces (Matzka, 2020a). Este tipo de problema es un caso "
    "típico de *Machine Learning*: en lugar de programar reglas a mano, se construye un modelo que aprende patrones a partir "
    "de datos históricos y los generaliza a observaciones nuevas (Ruete, 2026a).")
h2("2.2 Situación que origina el análisis")
par("El proyecto trabaja con el conjunto **AI4I 2020 Predictive Maintenance** del repositorio de UCI (Matzka, 2020b), "
    "obtenido con la biblioteca oficial `ucimlrepo` (Truong, 2024). Registra **10.000 procesos de fresado**; cada uno "
    "incluye la calidad del producto (`Type`: L, M o H), las temperaturas del aire y del proceso, la velocidad de rotación, "
    "el torque y el desgaste acumulado de la herramienta, además de una **etiqueta observada** (`Machine failure`) que "
    "indica si el proceso terminó en falla. Como los datos reales de mantenimiento rara vez se publican, el conjunto es "
    "sintético, pero fue diseñado para reproducir el comportamiento de datos industriales (Matzka, 2020a).")
par("La situación que motiva el análisis es doble. Por una parte, las fallas son **infrecuentes**: 339 de 10.000 procesos "
    "(3,39 %; [[F:waffle]]). Por otra, se deben a **cinco mecanismos distintos** (desgaste, disipación de calor, potencia, "
    "sobreesfuerzo y fallas aleatorias), registrados como indicadores separados. Esto obliga a decidir con cuidado qué "
    "información puede usarse para anticipar la falla y cómo medir el éxito.")
h2("2.3 Objetivo analítico del proyecto")
par("El objetivo analítico es **anticipar si un proceso terminará en falla a partir de sus condiciones de operación**, "
    "usando solo información disponible antes del resultado, para apoyar la decisión de intervenir la máquina. En esta Fase 1 "
    "no se entrena ningún modelo: se define el problema, se caracterizan los datos y se justifica el enfoque de aprendizaje "
    "que orientará las fases 2 a 4 (F2–F4).")
h2("2.4 Relación entre problema, tipo de datos y objetivo")
par("La [[T:relacion]] muestra cómo cada elemento condiciona al siguiente. La existencia de una etiqueta binaria observada es la "
    "condición que, junto con el objetivo predictivo, determina el tipo de aprendizaje (apartado IV).")
tabla(pd.DataFrame([
    ["Problema", "Detenciones no planificadas; fallas raras (3,39 %) con cinco mecanismos.",
     "Hay que priorizar la detección de la clase minoritaria."],
    ["Tipo de datos", "Tabla de 10.000 procesos: 6 predictores (5 numéricos y 1 ordinal) y una etiqueta binaria; sin faltantes.",
     "Datos estructurados y etiquetados: aptos para aprender una función X → y."],
    ["Objetivo", "Anticipar la falla de cada proceso con información previa al resultado.",
     "Predicción de una categoría: clasificación supervisada."],
], columns=["Elemento", "Situación en AI4I 2020", "Implicancia metodológica"]),
    "Relación entre el problema, el tipo de datos y el objetivo analítico",
    f"Elaboración propia a partir del {NB}, §2 y §4.", anchos=[3, 7.2, 6.3], clave="relacion")

# =========================================================================== III. PROBLEMÁTICA Y OBJETIVOS
h1("III. Definición de la problemática y objetivos del proyecto")
h2("3.1 Formulación del problema")
par("Se necesita un criterio, aprendido a partir de los datos, que separe los procesos con riesgo de falla de los procesos "
    "normales usando **solo variables conocidas antes de que ocurra la falla**. El problema tiene tres dificultades técnicas "
    "verificadas en el notebook: el fuerte desbalance de clases (28,5 procesos sin falla por cada falla), la presencia de "
    "variables que se registran junto con la falla (los cinco modos, que provocarían fuga de información si se usaran como "
    "predictores) y una relación no lineal entre las condiciones de operación y la falla (apartado IV).")
h2("3.2 Pregunta analítica")
par("*¿En qué medida las condiciones de operación de un proceso (tipo de producto, temperaturas del aire y del proceso, "
    "velocidad de rotación, torque y desgaste de la herramienta) permiten anticipar si ese proceso terminará en una falla "
    "de la máquina?*")
h2("3.3 Objetivo general")
par("Definir y fundamentar un enfoque de aprendizaje automático para anticipar fallas de máquina en el conjunto AI4I 2020, "
    "articulado con las etapas del proceso de descubrimiento de conocimiento en bases de datos (*Knowledge Discovery in "
    "Databases*, KDD), que sirva de base para el modelamiento y la evaluación en las fases F2–F4.")
h2("3.4 Objetivos específicos")
tabla(pd.DataFrame([
    ["OE1", "Caracterizar la estructura, los tipos de datos y la calidad del conjunto.", "Selección y preprocesamiento", "§4"],
    ["OE2", "Identificar la variable objetivo, su distribución y las variables que provocarían fuga de información.", "Selección y preprocesamiento", "§5"],
    ["OE3", "Clasificar el tipo de aprendizaje según la naturaleza de los datos y el objetivo.", "Minería (definición)", "§6"],
    ["OE4", "Comparar el enfoque elegido con alternativas no supervisadas, por refuerzo y de regresión, y justificar el descarte.", "Minería (definición)", "§7"],
    ["OE5", "Implementar el código base del flujo (variables, preprocesamiento declarado, partición estratificada y métricas) sin entrenar modelos.", "Transformación e interpretación", "§8"],
], columns=["Id", "Objetivo específico", "Etapa KDD", "Notebook"]),
    "Objetivos específicos, etapa KDD que abordan y sección del notebook donde se cumplen",
    f"Elaboración propia. La columna «Notebook» remite a las secciones del {NB}.", anchos=[1.3, 9.2, 3.8, 2.2], clave="objetivos")
h2("3.5 Tipo de datos considerados")
par("Los datos son **tabulares y estructurados**: una fila por proceso y 14 columnas, sin valores faltantes ni filas "
    "duplicadas. Se distinguen cuatro grupos de variables según su rol en el problema (diccionario completo en el Anexo A, "
    "Tabla A2):")
viñetas([
    "**Predictores (6):** `Type` (categórica ordinal: L 6.000, M 2.997 y H 1.003 procesos), temperatura del aire y del proceso [K] "
    "(continuas), velocidad de rotación [rpm] y desgaste de la herramienta [min] (discretas) y torque [Nm] (continua).",
    "**Objetivo (1):** `Machine failure`, binaria (0/1).",
    "**Modos de falla (5):** TWF, HDF, PWF, OSF y RNF, binarios. Se registran con la falla y la determinan, por lo que se "
    "excluyen como predictores y se reservan para la interpretación.",
    "**Identificadores (2):** `UID` (correlativo, 1 a 10.000) y `Product ID` (único en cada fila); se excluyen.",
])
h2("3.6 Alcance del análisis")
viñetas([
    "**Incluye:** definición del problema, verificación de los datos (huella SHA-256), exploración inicial orientada a la "
    "decisión metodológica, clasificación del tipo de aprendizaje, comparación de enfoques y código base del flujo.",
    "**Excluye en F1:** entrenamiento y ajuste de modelos, ingeniería de variables definitiva, tratamiento del desbalance y "
    "evaluación de desempeño, que se abordan en F2–F4 (apartado IX).",
    "**Supuesto principal:** el conjunto es sintético; las conclusiones son metodológicas y no se generalizan a una planta "
    "real sin validarlas con datos propios.",
])
h2("3.7 Relación entre el problema definido y el proceso KDD")
par("La metodología KDD organiza el trabajo como una secuencia de etapas (selección, preprocesamiento, transformación, "
    "minería de datos e interpretación) que transforma datos en conocimiento útil (Fayyad et al., 1996; Ruete, 2026b). "
    "El problema definido recorre esas etapas: la **selección** fija la fuente y separa predictores, objetivo, "
    "identificadores y modos de falla; el **preprocesamiento** verifica la calidad y la coherencia de las etiquetas; la "
    "**transformación** prepara la codificación, el escalamiento y las variables derivadas; la **minería** corresponde al "
    "aprendizaje supervisado que se entrenará en F3; y la **interpretación** evalúa el resultado con métricas adecuadas "
    "al desbalance y lo explica mediante los modos de falla. El apartado V detalla la función del modelo en cada etapa.")

# =========================================================================== IV. TIPO DE APRENDIZAJE
h1("IV. Clasificación del tipo de aprendizaje")
h2("4.1 Tipo de aprendizaje seleccionado")
par("Se selecciona el **aprendizaje supervisado**, en su forma de **clasificación binaria con clases desbalanceadas**. "
    "En el aprendizaje supervisado el modelo se entrena con datos que incluyen una variable objetivo o etiqueta, que "
    "representa el resultado correcto que debe aprender a predecir; cuando esa salida es una categoría, el problema es de "
    "clasificación (Ruete, 2026a; scikit-learn developers, s. f.-a). La [[F:arbol]] resume el razonamiento como un árbol de "
    "decisión y la [[T:criterios]] lo respalda con evidencia calculada sobre los datos.")
h2("4.2 Tipo de variable objetivo")
par("La variable objetivo es `Machine failure`, **binaria** (0 = sin falla, 1 = falla) y observada en los 10.000 procesos. "
    "Su distribución es muy desbalanceada: 9.661 procesos sin falla (96,61 %) y 339 con falla (3,39 %), es decir, 28,5 "
    "procesos sin falla por cada falla ([[F:waffle]]). El desbalance no cambia el tipo de aprendizaje, pero sí la forma de "
    "evaluarlo: una regla que nunca predice falla alcanzaría 96,6 % de exactitud sin detectar ninguna (apartado VI).")
figura("fig_5_1.png", "Distribución de la variable objetivo Machine failure",
       f"Cada cuadro representa 10 procesos. Elaboración propia con el {NB}, Figura 5.1 y Tabla 5.1.", ancho=14.5, clave="waffle")
h2("4.3 Tipo de datos")
par("Los datos son tabulares, con seis predictores medidos durante la operación. Tres hallazgos de la exploración "
    "condicionan la decisión:")
viñetas([
    "**Los modos de falla son fuga de información.** Las reglas físicas publicadas en la ficha del conjunto, recalculadas "
    "con los predictores, reproducen el 100 % de las etiquetas HDF, PWF y OSF ([[T:reglas]]). Los modos son consecuencias de la "
    "falla y no pueden usarse para predecirla (Kaufman et al., 2012). Además, hay 9 fallas sin ningún modo y 18 fallas "
    "aleatorias (RNF) que no activan la etiqueta (Anexo B), lo que introduce ruido irreducible.",
    "**La señal existe, pero no es lineal.** La tasa de falla llega a 16,5 % en el decil más bajo de velocidad y a 18,5 % "
    "en el más alto de torque, mientras que en los tramos centrales baja de 1 % ([[F:deciles]]). Esta forma de U explica por qué "
    "las correlaciones de rango con la falla son bajas (|ρ| ≤ 0,17; Anexo C).",
    "**Los registros tienen orden temporal, pero no historial por máquina.** Las temperaturas siguen una caminata aleatoria "
    "a lo largo de `UID` (autocorrelación de 0,9994) y `Product ID` es único en cada fila: no hay una unidad que se pueda "
    "seguir hasta su falla (Anexo C, Figura C4).",
])
tabla(pd.DataFrame([
    ["HDF · disipación de calor", "ΔT < 8,6 K y velocidad < 1.380 rpm", "115", "100 %"],
    ["PWF · potencia", "Potencia τ·ω < 3.500 W o > 9.000 W", "95", "100 %"],
    ["OSF · sobreesfuerzo", "Desgaste × torque > 11.000 / 12.000 / 13.000 min·Nm (L / M / H)", "98", "100 %"],
], columns=["Modo", "Regla de la ficha UCI", "Casos", "Concordancia"]),
    "Las reglas físicas sobre los predictores reproducen exactamente tres modos de falla",
    f"ΔT = temperatura del proceso − temperatura del aire; ω en rad/s. Elaboración propia con el {NB}, Tabla 5.4.",
    anchos=[4.2, 7.8, 1.8, 2.7], clave="reglas")
figura("fig_5_4.png", "Tasa de falla por decil de cada predictor y por tipo de producto",
       f"Cada punto es la tasa de falla de un decil (eje x: mediana del decil); las barras verticales son intervalos de "
       f"confianza de Wilson al 95 %, y la línea discontinua es la tasa global (3,39 %). Elaboración propia con el {NB}, Figura 5.4.", clave="deciles")
h2("4.4 Relación entre datos, objetivo y tipo de aprendizaje")
par("Cada criterio de la [[T:criterios]] se evalúa en código sobre el conjunto. La combinación de una **salida observada**, "
    "**categórica** y de **dos clases** con un **objetivo predictivo** define un problema de clasificación binaria "
    "supervisada. No hay acciones, entorno ni recompensas registradas, por lo que no corresponde el aprendizaje por refuerzo, "
    "que exige un agente que interactúa con un entorno y aprende de recompensas en decisiones secuenciales (Ruete, 2026a; "
    "Sutton y Barto, 2018). Tampoco corresponde el no supervisado como enfoque principal, porque la etiqueta existe y es "
    "justamente lo que se quiere predecir.")
t61 = leer("6.1")
t61["Evidencia en los datos"] = t61["Evidencia en los datos"].str.replace("`", "")
tabla(t61, "Criterios de clasificación del tipo de aprendizaje evaluados sobre el conjunto",
      f"Elaboración propia con el {NB}, Tabla 6.1. Los criterios siguen las definiciones de Ruete (2026a).",
      anchos=[4.2, 5.0, 1.6, 5.7], tam=9, clave="criterios")
figura("fig_6_1.png", "Árbol de decisión para clasificar el tipo de aprendizaje",
       f"El camino en naranja es el que siguen los datos de AI4I 2020; cada flecha indica la evidencia que lo respalda. "
       f"Elaboración propia con el {NB}, Figura 6.1, a partir de las definiciones de Ruete (2026a).", ancho=15.5, clave="arbol")

# =========================================================================== V. ML Y KDD
h1("V. Relación entre Machine Learning y metodología KDD")
par("El *Machine Learning* forma parte del proceso KDD, específicamente de la etapa de minería de datos: KDD describe el "
    "proceso completo y el aprendizaje automático aporta las herramientas que descubren patrones en los datos (Ruete, 2026b). "
    "Sin embargo, el modelo condiciona todas las etapas, no solo aquella en que se entrena. La [[F:kdd]] presenta el flujo "
    "del proyecto con una descripción breve de cada etapa (ID1.2), y los subapartados siguientes explican la función del "
    "modelo en cada una.")
figura("fig_3_1.png", "Flujo KDD del proyecto con la etapa de aprendizaje automático destacada",
       f"Adaptado de Fayyad et al. (1996) y Ruete (2026b). La flecha discontinua indica que el proceso es iterativo. "
       f"Elaboración propia con el {NB}, Figura 3.1.", clave="kdd")
h2("5.1 Función del modelo en la selección")
par("Un modelo supervisado exige separar las entradas (X) de la salida (y) y usar solo información disponible antes del "
    "resultado. Por eso la selección no se limita a elegir la fuente (UCI, id = 601): también excluye los identificadores, "
    "que no generalizan a procesos nuevos, y los cinco modos de falla, que provocarían fuga ([[T:reglas]]). El resultado son 6 "
    "predictores y 1 objetivo (notebook, Tabla 8.1).")
h2("5.2 Función del modelo en el preprocesamiento")
par("El modelo necesita datos completos, válidos y con etiquetas coherentes. El preprocesamiento verificó la huella "
    "SHA-256 de la copia congelada, la ausencia de faltantes y duplicados, rangos físicos plausibles y las incoherencias "
    "entre los modos y la etiqueta (Anexo B). El desbalance (3,39 %) obliga además a estratificar toda partición de los "
    "datos para que cada subconjunto conserve la proporción de fallas.")
h2("5.3 Función del modelo en la transformación")
par("El modelo requiere entradas numéricas en escalas comparables y variables que representen el mecanismo de la falla. "
    "Se declaró una codificación ordinal de `Type` (L < M < H) y la estandarización de las variables numéricas dentro de un "
    "`Pipeline` que se ajusta solo con los datos de entrenamiento, para evitar fuga (scikit-learn developers, s. f.-b). La "
    "[[F:derivadas]] muestra que, en las variables derivadas, cada modo de falla queda separado por un umbral simple; por eso F2 "
    "construirá la diferencia de temperaturas, la potencia y el producto desgaste × torque.")
figura("fig_5_6.png", "Separación de los modos de falla en el espacio de las variables derivadas",
       f"Naranja: procesos con el modo indicado; azul: resto. a) ΔT frente a velocidad; b) potencia; c) desgaste × torque "
       f"relativo al umbral de cada tipo de producto. Elaboración propia con el {NB}, Figura 5.6.", clave="derivadas")
h2("5.4 Función del modelo en el modelamiento")
par("En la etapa de minería, el modelo aprende la función que asigna a cada proceso una probabilidad de falla. Como la "
    "relación es no lineal y depende de interacciones ([[F:deciles]] y [[F:derivadas]]), en F3 se compararán modelos lineales con variables "
    "derivadas y modelos basados en árboles. El entrenamiento usará validación cruzada estratificada de 5 pliegues "
    "(scikit-learn developers, s. f.-c), y se contrastará con una partición ordenada por `UID`, porque 114 de los 115 casos "
    "HDF se concentran entre los UID 3.601 y 5.200 (Anexo C).")
h2("5.5 Función del modelo en la interpretación")
par("Las salidas del modelo se evaluarán frente a una línea base explícita con métricas adecuadas al desbalance: el área "
    "bajo la curva precisión-exhaustividad (PR-AUC), más informativa que la curva ROC cuando la clase positiva es rara "
    "(Saito y Rehmsmeier, 2015), y el *recall* de fallas, porque una falla no detectada cuesta más que una inspección "
    "innecesaria. Los errores se explicarán con los modos de falla, que vuelven al análisis en esta etapa como información "
    "interpretativa. La [[T:funcion]] resume la función del modelo en cada etapa.")
t91 = leer("9.1")
tabla(t91, "Función del modelo supervisado en cada etapa del proceso KDD",
      f"Las tablas y figuras citadas pertenecen al {NB}, Tabla 9.1.", anchos=[3.2, 9.3, 4.0], clave="funcion")

# =========================================================================== VI. NOTEBOOK
h1("VI. Notebook F1_Definicion.ipynb")
par(f"El notebook `sumativa1/notebooks/F1_Definicion.ipynb` formaliza en código la definición del problema. Su nombre se "
    f"escribió sin tilde por la convención de nombres de archivo del repositorio (decisión registrada en el apartado VIII). "
    f"Se ejecuta de principio a fin sin errores, produce {N_TABLAS_NB} tablas y {N_FIGURAS_NB} figuras numeradas por sección "
    f"y termina con {N_COMPROBACIONES} comprobaciones automáticas que detienen la ejecución si alguna cifra citada en este "
    f"informe deja de coincidir con los datos.")
h2("6.1 Definición del problema y objetivos")
par("Las secciones 1 y 2 del notebook identifican el proyecto, registran las versiones del entorno (Python 3.14, gestionado "
    "con uv) y presentan el contexto, la formulación del problema, la pregunta analítica, el objetivo general, los objetivos "
    "específicos ([[T:objetivos]]) y el alcance, con los mismos textos de los apartados II y III de este informe.")
h2("6.2 Estructura del flujo")
par("La estructura del notebook sigue las etapas del proceso KDD, de modo que cada sección produce la evidencia de una "
    "decisión del informe ([[T:estructura]]).")
tabla(pd.DataFrame([
    ["1–2", "Entorno, problema y objetivos", "—", "II, III"],
    ["3", "Diagrama KDD y etapas del proyecto", "Todas", "III.7, V"],
    ["4", "Carga verificada (SHA-256), diccionario y calidad", "Selección y preprocesamiento", "III.5, Anexo A"],
    ["5", "Objetivo, modos de falla y fuga, señal y orden temporal", "Preprocesamiento y transformación", "IV, Anexos B y C"],
    ["6", "Criterios y árbol de decisión del tipo de aprendizaje", "Minería (definición)", "IV"],
    ["7", "Síntesis de los tres tipos y comparación de enfoques", "Minería (definición)", "VII"],
    ["8", "Código base: X/y, Pipeline, partición estratificada y línea base", "Transformación, minería e interpretación", "VI, Anexo D"],
    ["9", "Función del modelo en cada etapa", "Todas", "V"],
    ["10", "Registro de decisiones, cambios y correspondencia", "—", "VIII"],
    ["11", "Síntesis, proyección, comprobaciones y referencias", "Interpretación", "IX, Anexo E"],
], columns=["Sección", "Contenido", "Etapa KDD", "Apartado del informe"]),
    "Estructura del notebook y su correspondencia con el proceso KDD y con el informe",
    f"Elaboración propia a partir del {NB}.", anchos=[1.8, 7.0, 4.4, 3.3], clave="estructura")
h2("6.3 Código base")
par("La sección 8 implementa el flujo supervisado **sin entrenar modelos**. El fragmento siguiente resume sus tres "
    "piezas: la selección de variables con exclusión explícita de la fuga, el preprocesamiento declarado en un `Pipeline` y "
    "la partición estratificada con semilla fija.")
codigo([
    'EXCLUIDAS = IDENTIFICADORES + MODOS                 # UID, Product ID, TWF, HDF, PWF, OSF, RNF',
    'X, y = df[["Type"] + NUMERICAS], df["Machine failure"]',
    '',
    'def construir_pipeline(estimador, codificacion="ordinal"):',
    '    prep = ColumnTransformer([("tipo", OrdinalEncoder(categories=[["L", "M", "H"]]), ["Type"]),',
    '                              ("num", StandardScaler(), NUMERICAS)])',
    '    return Pipeline([("preprocesamiento", prep), ("modelo", estimador)])   # estimador: F3',
    '',
    'X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.20, stratify=y, random_state=42)',
    'cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)',
])
par("La partición conserva la tasa de falla en todos los subconjuntos: 271 fallas en los 8.000 procesos de entrenamiento, "
    "68 en los 2.000 de prueba y entre 54 y 55 en cada pliegue de validación (Anexo D, Tabla D1). La [[T:base]] fija la línea "
    "base que cualquier modelo de F3 deberá superar.")
t84 = leer("8.4")
tabla(t84, "Línea base analítica de una regla constante «sin falla» sobre el conjunto de prueba",
      f"La regla constante no es un modelo entrenado: es la referencia mínima. Su PR-AUC coincide con la prevalencia. "
      f"Elaboración propia con el {NB}, Tabla 8.4.", anchos=[4.5, 4.2, 7.8], clave="base")
h2("6.4 Correspondencia con el enfoque")
par("El código materializa cada decisión del enfoque supervisado: la etiqueta se define como `y`, los modos de falla quedan "
    "fuera de `X` por fuga (con un `assert` que lo comprueba), la estratificación responde al desbalance, el `Pipeline` "
    "evita ajustar el escalamiento con datos de prueba y las métricas previstas privilegian la detección de fallas. La "
    "reproducibilidad está garantizada por la copia congelada de los datos con huella SHA-256, el entorno fijado en "
    "`uv.lock` y las comprobaciones finales (Anexo E).")

# =========================================================================== VII. COMPARACIÓN
h1("VII. Comparación de enfoques")
h2("7.1 Síntesis de los tres tipos de aprendizaje")
par("La [[T:sintesis]] compara los tres tipos de aprendizaje con una definición operativa, un ejemplo típico y el dato o señal "
    "asociado (ID1.3). Amplía la comparación del material del curso (Ruete, 2026a, Tabla 3) con una columna que evalúa su "
    "aplicabilidad a AI4I 2020.")
t71 = leer("7.1")
t71["¿Aplicable a AI4I 2020?"] = t71["¿Aplicable a AI4I 2020?"].str.replace("`", "")
tabla(t71, "Síntesis de los tres tipos de aprendizaje",
      f"Elaboración propia a partir de Ruete (2026a), Sutton y Barto (2018) y el {NB}, Tabla 7.1.",
      anchos=[2.3, 4.4, 3.6, 3.3, 2.9], tam=9, clave="sintesis")
h2("7.2 Enfoques alternativos y comparación")
par("Se compararon cinco alternativas con el enfoque seleccionado usando cuatro criterios: si usan la etiqueta "
    "disponible, si responden a la pregunta analítica, si su resultado puede evaluarse con estos datos y su "
    "interpretabilidad ([[T:comparacion]]).")
t73 = leer("7.3").rename(columns={"Usa la etiqueta disponible": "¿Usa la etiqueta?", "Interpretabilidad": "Facilidad de interpretación"})
tabla(t73, "Comparación del enfoque seleccionado con las alternativas",
      f"Elaboración propia con el {NB}, Tabla 7.3.", anchos=[3.0, 1.9, 3.0, 3.0, 2.7, 2.9], tam=8.5, clave="comparacion")
h2("7.3 Relación con los datos y el objetivo")
par("El enfoque no supervisado de detección de anomalías supone que la clase de interés es rara **y** distinta del resto "
    "(Chandola et al., 2009). La evidencia muestra que en AI4I 2020 eso no se cumple: si las fallas se buscaran como valores "
    "atípicos (regla de 1,5 veces el rango intercuartílico), se detectarían solo 72 de las 339 fallas (21,2 %) y se "
    "generarían 387 falsas alarmas, de modo que apenas el 15,7 % de las alarmas serían fallas reales ([[F:atipicos]]). El 78,76 % "
    "de las fallas ocurre con todas las variables dentro de su rango típico: lo que las caracteriza son **combinaciones** "
    "de condiciones ([[F:derivadas]]), y esa información solo se puede aprender desde la etiqueta.")
figura("fig_7_1.png", "Fallas frente a procesos atípicos según la regla de 1,5 × rango intercuartílico",
       f"La regla se aplica de forma descriptiva, sin ajustar ningún modelo. Elaboración propia con el {NB}, Figura 7.1 y Tabla 7.2.",
       ancho=12.5, clave="atipicos")
h2("7.4 Justificación del descarte")
viñetas([
    "**No supervisado (detección de anomalías o agrupamiento).** Desperdicia la etiqueta observada, que es la información más "
    "valiosa del conjunto, y optimiza un criterio (rareza o similitud) que no coincide con el objetivo ([[F:atipicos]]). Se "
    "conserva como herramienta exploratoria y como alternativa si en una planta real no hubiera etiquetas.",
    "**Por refuerzo.** Decidir cuándo intervenir es un problema secuencial, pero el conjunto no registra acciones, costos ni "
    "recompensas, y no existe un entorno con el cual interactuar (Sutton y Barto, 2018). Formularlo así exigiría construir "
    "un simulador de la planta, lo que excede los datos disponibles.",
    "**Regresión de vida útil remanente.** Aunque el desgaste se acumula de un proceso al siguiente (autocorrelación de "
    "0,93), el conjunto no identifica la máquina ni la herramienta y no registra una vida útil remanente: no hay una salida "
    "continua que aprender.",
    "**Clasificación multietiqueta de los modos.** Es compatible con el enfoque elegido y aporta interpretación, pero con "
    "entre 19 y 115 casos por modo no es confiable como objetivo principal; se reserva para analizar los errores del "
    "clasificador en F4.",
])

# =========================================================================== VIII. DOCUMENTACIÓN
h1("VIII. Documentación del proceso")
h2("8.1 Decisiones técnicas")
par("La [[T:decisiones]] registra las decisiones técnicas de la fase, el motivo de cada una, la evidencia que la respalda y el "
    "lugar donde se implementa. Todas se derivan de resultados del notebook, no de supuestos previos.")
t101 = leer("10.1")
tabla(t101, "Registro de decisiones técnicas de la Fase 1",
      f"Las referencias a tablas y figuras corresponden al {NB}, Tabla 10.1.", anchos=[1.0, 5.0, 4.2, 2.6, 3.7], tam=8.5, clave="decisiones")
h2("8.2 Cambios realizados")
par("Durante la fase, la evidencia obligó a modificar cinco planteamientos iniciales ([[T:cambios]]). El cambio más importante "
    "fue dejar de tratar los modos de falla como objetivos o predictores, como sugiere su rol publicado en UCI, tras "
    "comprobar que las reglas físicas los reproducen exactamente.")
t102 = leer("10.2")
tabla(t102, "Cambios realizados durante la Fase 1 y su motivo",
      f"Elaboración propia con el {NB}, Tabla 10.2.", anchos=[1.0, 6.5, 6.2, 2.8], tam=9, clave="cambios")
h2("8.3 Relación entre las decisiones y el enfoque")
par("Las decisiones forman una cadena coherente con el enfoque supervisado. La existencia de la etiqueta (D3) define el "
    "tipo de aprendizaje (D6), y la verificación de la fuga (D4) determina qué variables pueden formar `X`. El desbalance "
    "([[F:waffle]]) explica la estratificación (D8) y el cambio de métricas (D10). El orden temporal y la concentración de los "
    "casos HDF motivan la validación ordenada (D9), y la falta de etiqueta de vida útil justifica descartar la regresión "
    "(D7). Las decisiones de reproducibilidad (D1, D2 y D11) aseguran que el mismo flujo pueda reejecutarse en F2–F4 "
    "con resultados idénticos.")
h2("8.4 Correspondencia entre informe, notebook y repositorio")
par(f"El repositorio {REPO_URL} integra los tres componentes en la carpeta `sumativa1/`. El trabajo de la fase se "
    "desarrolló en la rama `feat/sumativa1`, con un *commit* por bloque de trabajo, y se integra a `main` mediante una "
    "solicitud de fusión (*pull request*). La [[T:correspondencia]] vincula cada apartado del informe con su sección del notebook y "
    "su artefacto en el repositorio, y la [[T:historial]] resume el historial de cambios.")
t103 = leer("10.3")
tabla(t103, "Correspondencia entre los apartados del informe, el notebook y el repositorio",
      f"Las rutas son relativas a la carpeta `sumativa1/` del repositorio. Elaboración propia con el {NB}, Tabla 10.3.",
      anchos=[4.6, 4.8, 7.1], tam=9, clave="correspondencia")
# Commits sin merges; el último registro es el commit que incorpora esta versión del informe (se agrega si aún no
# existe, para que la tabla coincida con el historial una vez hecho el commit).
COMMIT_FINAL = ("2026-12-17", "docs(sumativa1): cursiva en extranjerismos y nombres de clases en el informe")
log = subprocess.run(["git", "log", "--reverse", "--no-merges", "--format=%ad|%s", "--date=short"], cwd=BASE.parent,
                     capture_output=True, text=True, encoding="utf-8").stdout
filas = [l.split("|", 1) for l in log.strip().splitlines() if "|" in l]
if not filas or filas[-1][1] != COMMIT_FINAL[1]:
    filas.append(list(COMMIT_FINAL))
tabla(pd.DataFrame(filas, columns=["Fecha", "Commit (mensaje)"]),
      "Historial de cambios del repositorio durante la Fase 1",
      "El último registro corresponde al commit que incorpora esta versión del informe. La rama `feat/sumativa1` se integró "
      "a `main` mediante la solicitud de fusión #1. Fuente: historial de Git del repositorio.",
      anchos=[2.6, 13.9], tam=9, clave="historial")

# =========================================================================== IX. CONCLUSIONES
h1("IX. Conclusiones")
h2("9.1 Síntesis de decisiones")
par("La Fase 1 transformó una situación industrial, la necesidad de anticipar fallas de máquina, en un problema de "
    "ciencia de datos bien delimitado. El conjunto AI4I 2020 contiene 10.000 procesos tabulares, sin faltantes, con una "
    "etiqueta binaria observada y fuertemente desbalanceada (3,39 % de fallas). Estas características, junto con un "
    "objetivo predictivo, definen un problema de **aprendizaje supervisado de clasificación binaria**. Las alternativas no "
    "supervisada, por refuerzo y de regresión se descartaron con evidencia: las fallas no son simples anomalías, no hay "
    "acciones ni recompensas registradas y no existe una etiqueta de vida útil. Los cinco modos de falla se excluyeron "
    "como predictores porque son fuga de información, y se reservaron para la interpretación.")
h2("9.2 Relación con el proceso KDD")
par("Las decisiones cubren las cinco etapas del proceso KDD: la selección separó predictores, objetivo, identificadores "
    "y modos; el preprocesamiento verificó la calidad, la coherencia de las etiquetas y la huella de los datos; la "
    "transformación quedó declarada en un `Pipeline` sin fuga y orientada por las variables derivadas; la minería quedó "
    "definida como clasificación supervisada con validación estratificada; y la interpretación quedó anclada a una línea "
    "base y a métricas adecuadas al desbalance. Así, el *Machine Learning* opera como la etapa de minería dentro de un "
    "proceso más amplio, tal como lo plantean Fayyad et al. (1996) y Ruete (2026b).")
h2("9.3 Proyección del enfoque")
t111 = leer("11.1")
tabla(t111, "Proyección del enfoque supervisado en las fases F2–F4",
      f"Elaboración propia con el {NB}, Tabla 11.1.", anchos=[1.2, 3.4, 8.6, 3.3], tam=9, clave="proyeccion")
par("El principal riesgo para las fases siguientes es sobrestimar el desempeño: por el desbalance, por la tentación de "
    "usar los modos de falla y por el orden temporal de los registros. El diseño de esta fase mitiga los tres riesgos "
    "mediante métricas basadas en la clase positiva, la exclusión explícita de la fuga y la validación ordenada prevista "
    "para F3.")

# =========================================================================== X. REFERENCIAS
h1("X. Uso de fuentes, citación y referencias")
par("El informe se apoya en tres tipos de fuentes, citadas en el texto según las normas APA (7.ª edición): **material "
    "docente** del curso (Ruete, 2026a, 2026b), que define los tipos de aprendizaje y las etapas de KDD; **documentación "
    "técnica oficial** (la ficha del conjunto en el repositorio de UCI, la biblioteca `ucimlrepo` y la documentación de "
    "scikit-learn), que respalda la obtención de los datos, el `Pipeline` y la validación; y **literatura académica** "
    "(Chandola et al., 2009; Fayyad et al., 1996; Kaufman et al., 2012; Matzka, 2020a; Saito y Rehmsmeier, 2015; Sutton y "
    "Barto, 2018), que fundamenta KDD, la fuga de información, la detección de anomalías, el aprendizaje por refuerzo y "
    "la elección de métricas.")
h2("Referencias")
for r in [
    "Chandola, V., Banerjee, A., & Kumar, V. (2009). Anomaly detection: A survey. *ACM Computing Surveys, 41*(3), Artículo 15. https://doi.org/10.1145/1541880.1541882",
    "Fayyad, U., Piatetsky-Shapiro, G., & Smyth, P. (1996). From data mining to knowledge discovery in databases. *AI Magazine, 17*(3), 37–54. https://doi.org/10.1609/aimag.v17i3.1230",
    "Kaufman, S., Rosset, S., Perlich, C., & Stitelman, O. (2012). Leakage in data mining: Formulation, detection, and avoidance. *ACM Transactions on Knowledge Discovery from Data, 6*(4), Artículo 15. https://doi.org/10.1145/2382577.2382579",
    "Matzka, S. (2020a). Explainable artificial intelligence for predictive maintenance applications. En *2020 Third International Conference on Artificial Intelligence for Industries (AI4I)* (pp. 69–74). IEEE. https://doi.org/10.1109/AI4I49448.2020.00023",
    "Matzka, S. (2020b). *AI4I 2020 predictive maintenance dataset* [Conjunto de datos]. UCI Machine Learning Repository. https://doi.org/10.24432/C5HS5C",
    "Ruete, D. (2026a). *Introducción al Machine Learning* [Apunte]. Universidad Andrés Bello.",
    "Ruete, D. (2026b). *Relación entre ML y metodología KDD* [Apunte]. Universidad Andrés Bello.",
    "Saito, T., & Rehmsmeier, M. (2015). The precision-recall plot is more informative than the ROC plot when evaluating binary classifiers on imbalanced datasets. *PLOS ONE, 10*(3), Artículo e0118432. https://doi.org/10.1371/journal.pone.0118432",
    "scikit-learn developers. (s. f.-a). *Supervised learning*. scikit-learn. Recuperado el 15 de diciembre de 2026, de https://scikit-learn.org/stable/supervised_learning.html",
    "scikit-learn developers. (s. f.-b). *Pipelines and composite estimators*. scikit-learn. Recuperado el 15 de diciembre de 2026, de https://scikit-learn.org/stable/modules/compose.html",
    "scikit-learn developers. (s. f.-c). *Cross-validation: Evaluating estimator performance*. scikit-learn. Recuperado el 15 de diciembre de 2026, de https://scikit-learn.org/stable/modules/cross_validation.html",
    "Sutton, R. S., & Barto, A. G. (2018). *Reinforcement learning: An introduction* (2.ª ed.). MIT Press.",
    "Truong, P. (2024). *ucimlrepo* (Versión 0.0.7) [Software]. UC Irvine Machine Learning Repository. https://github.com/uci-ml-repo/ucimlrepo",
]:
    ref(r)

# =========================================================================== XI. ANEXOS
h1("XI. Anexos", salto=True)
par("Los anexos reúnen la evidencia complementaria generada por el notebook. Cada tabla y figura se exporta "
    "automáticamente a `sumativa1/data/processed/` y `sumativa1/figuras/`, y la [[T:anexos]] indica qué apartado del informe "
    "remite a cada anexo.")
tabla(pd.DataFrame([
    ["A. Datos", "Procedencia y diccionario de variables", "III.5, V.1", "Tablas 4.1 y 4.2"],
    ["B. Objetivo y modos de falla", "Combinaciones de modos e incoherencias con la etiqueta", "IV.3, V.2", "Tabla 5.3; Figura 5.2"],
    ["C. Señal y estructura", "Medianas por clase, distribuciones, torque × velocidad, correlaciones, orden temporal", "IV.3, V.4", "Tablas 5.5–5.7; Figuras 5.3, 5.5, 5.7 y 5.8"],
    ["D. Código base", "Partición estratificada y matriz transformada", "VI.3", "Tablas 8.2 y 8.3"],
    ["E. Reproducibilidad", "Entorno y comprobaciones automáticas", "VI, VIII", "Tablas 1.1 y 11.2"],
], columns=["Anexo", "Contenido", "Apartado que lo cita", "Origen en el notebook"]),
    "Correspondencia entre los anexos, el informe y el notebook", "Elaboración propia.", anchos=[3.4, 5.9, 2.9, 4.3], tam=9, clave="anexos")

h2("Anexo A. Datos: procedencia y diccionario de variables")
t41 = leer("4.1")
tabla(t41, "Procedencia y verificación de la copia congelada del conjunto",
      f"Elaboración propia con el {NB}, Tabla 4.1.", anchos=[4.5, 12.0], prefijo="A1", tam=9)
t42 = leer("4.2").drop(columns=["Rol UCI"])
tabla(t42, "Diccionario de variables y rol en el proyecto",
      f"Elaboración propia con el {NB}, Tabla 4.2, a partir de la ficha UCI (Matzka, 2020b).",
      anchos=[2.6, 1.6, 2.3, 2.6, 3.4, 4.0], prefijo="A2", tam=8)

h2("Anexo B. Variable objetivo y modos de falla")
figura("fig_5_2.png", "Combinaciones de modos de falla y su relación con la etiqueta",
       f"Barras: procesos con cada combinación de modos (naranja, con falla; azul, sin falla); puntos: modos activos. "
       f"Elaboración propia con el {NB}, Figura 5.2.", prefijo="B1")
tabla(leer("5.3"), "Incoherencias entre los modos de falla y la etiqueta agregada",
      f"Elaboración propia con el {NB}, Tabla 5.3.", anchos=[10.0, 3.0], prefijo="B1")
tabla(leer("5.2"), "Frecuencia de los modos de falla",
      f"Un proceso puede tener más de un modo activo. Elaboración propia con el {NB}, Tabla 5.2.",
      anchos=[1.6, 4.6, 2.0, 4.5, 3.0], prefijo="B2", tam=9)

h2("Anexo C. Señal de los predictores y estructura de los registros")
tabla(leer("5.5"), "Mediana de cada predictor numérico según la ocurrencia de falla",
      f"Elaboración propia con el {NB}, Tabla 5.5.", anchos=[3.8, 1.6, 3.4, 3.4, 3.3], prefijo="C1", tam=9)
tabla(leer("5.6"), "Tasa de falla según el tipo (calidad) de producto",
      f"Elaboración propia con el {NB}, Tabla 5.6.", anchos=[2.0, 3.0, 3.0, 3.5], prefijo="C2", tam=9)
figura("fig_5_3.png", "Distribución de cada predictor según la clase",
       f"Densidades normalizadas para comparar clases de distinto tamaño; las líneas punteadas son las medianas. "
       f"Elaboración propia con el {NB}, Figura 5.3.", prefijo="C1")
figura("fig_5_5.png", "Torque frente a velocidad de rotación según la ocurrencia de falla",
       f"Las curvas discontinuas marcan la potencia de 3.500 W y 9.000 W. Elaboración propia con el {NB}, Figura 5.5.",
       ancho=13.5, prefijo="C2")
figura("fig_5_7.png", "Correlaciones de Spearman entre los predictores numéricos y la falla",
       f"Elaboración propia con el {NB}, Figura 5.7.", ancho=10.5, prefijo="C3")
figura("fig_5_8.png", "Orden temporal de los registros y tasa de falla móvil",
       f"Ventana móvil centrada de 500 procesos. Entre los UID 3.601 y 5.200 (16 % de los registros) se concentran el "
       f"44,8 % de las fallas y 114 de los 115 casos HDF. Elaboración propia con el {NB}, Figura 5.8.", prefijo="C4")
tabla(leer("5.7"), "Autocorrelación de cada predictor según el orden de UID",
      f"Elaboración propia con el {NB}, Tabla 5.7.", anchos=[5.0, 6.0], prefijo="C3", tam=9)

h2("Anexo D. Código base: partición y preprocesamiento")
tabla(leer("8.2"), "Partición estratificada: la tasa de falla se conserva en todos los subconjuntos",
      f"Elaboración propia con el {NB}, Tabla 8.2.", anchos=[5.0, 3.0, 3.0, 3.0], prefijo="D1", tam=9)
tabla(leer("8.3"), "Matriz transformada: estadísticos ajustados solo con entrenamiento y aplicados a prueba",
      f"Elaboración propia con el {NB}, Tabla 8.3.", anchos=[4.5, 3.8, 4.4, 3.8], prefijo="D2", tam=9)

h2("Anexo E. Reproducibilidad")
tabla(leer("1.1"), "Versiones del entorno de ejecución",
      f"Versiones fijadas en `uv.lock`. Elaboración propia con el {NB}, Tabla 1.1.", anchos=[5.0, 4.0], prefijo="E1", tam=9)
t112 = leer("11.2")
t112 = t112[~t112["Cifra"].isin(["tasa_max_tramo", "tasas_bajo_1pct_centro", "modos"])]
tabla(t112, "Comprobación automática de las cifras citadas en el informe",
      f"Se muestran las comprobaciones escalares; el notebook verifica además las tasas por decil y la frecuencia de los "
      f"modos ({N_COMPROBACIONES} en total, todas correctas). Elaboración propia con el {NB}, Tabla 11.2.",
      anchos=[5.0, 4.5, 4.5, 2.5], prefijo="E2", tam=8.5)

def resolver_referencias():
    # Reemplaza [[T:clave]] y [[F:clave]] por «Tabla n» / «Figura n» según el orden real de inserción.
    patron = re.compile(r"\[\[([TF]):(\w+)\]\]")

    def sub(m):
        clave = f"{m.group(1)}:{m.group(2)}"
        assert clave in CLAVES, f"Referencia sin destino: {clave}"
        return ("Tabla " if m.group(1) == "T" else "Figura ") + CLAVES[clave]

    parrafos = list(doc.paragraphs) + [p for t in doc.tables for row in t.rows for c in row.cells for p in c.paragraphs]
    for p in parrafos:
        for r in p.runs:
            if patron.search(r.text):
                r.text = patron.sub(sub, r.text)
    restantes = [p.text for p in parrafos if patron.search(p.text)]
    assert not restantes, f"Referencias sin resolver: {restantes[:3]}"


resolver_referencias()
SALIDA.parent.mkdir(parents=True, exist_ok=True)
doc.core_properties.title = "MCDI504 · Avance del proyecto Fase 1 · Grupo 10"
doc.core_properties.author = "Grupo 10"
doc.save(SALIDA)
print(f"DOCX: {SALIDA} · {CONT['tabla']} tablas y {CONT['figura']} figuras en el cuerpo")


def exportar_pdf(docx: Path) -> Path:
    """Actualiza los campos (índice) y exporta a PDF con Microsoft Word (Windows)."""
    pdf = docx.with_suffix(".pdf")
    ps = f"""
$w = New-Object -ComObject Word.Application; $w.Visible = $false
try {{
  $d = $w.Documents.Open('{docx}')
  $d.TablesOfContents | ForEach-Object {{ $_.Update() }}
  $d.Fields.Update() | Out-Null
  $d.TablesOfContents | ForEach-Object {{ $_.Update() }}
  $d.Save()
  $d.ExportAsFixedFormat('{pdf}', 17)
  Write-Output ("Paginas: " + $d.ComputeStatistics(2))
  $d.Close()
}} finally {{ $w.Quit() }}
"""
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True)
    print(r.stdout.strip(), r.stderr.strip())
    return pdf


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", action="store_true", help="actualiza el índice y exporta a PDF con Word")
    if ap.parse_args().pdf:
        print(f"PDF: {exportar_pdf(SALIDA)}")
