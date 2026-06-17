"""
Generador de documento DOCX unico - SA + DE + AU
Contratos SAT 2025
Estructura: Portada general → Indice global → [SA] → [DE] → [AU]
"""

import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT_DIR  = os.path.join(os.path.dirname(__file__), '..', 'documentos')
OUT_FILE = os.path.join(OUT_DIR, 'Evaluacion_Unidad1_Contratos_SAT.docx')
os.makedirs(OUT_DIR, exist_ok=True)

# ─── Paleta ───────────────────────────────────────────────────────
AZUL_OSCURO = RGBColor(0x1a, 0x3a, 0x5c)
AZUL_MEDIO  = RGBColor(0x2e, 0x6d, 0xa4)
BLANCO      = RGBColor(0xFF, 0xFF, 0xFF)
GRIS_OSCURO = RGBColor(0x44, 0x44, 0x44)
VERDE       = RGBColor(0x1e, 0x84, 0x49)


# ════════════════════════════════════════════════════════════════════
# UTILIDADES
# ════════════════════════════════════════════════════════════════════

def set_cell_bg(cell, hex_color: str):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)


def pb(doc):
    doc.add_page_break()


def heading(doc, text, level=1, color=None, size=None):
    style_map = {1: 'Heading 1', 2: 'Heading 2', 3: 'Heading 3'}
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after  = Pt(6)
    try:
        p.style = doc.styles[style_map.get(level, 'Heading 1')]
    except Exception:
        pass
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size or (16 if level == 1 else 13 if level == 2 else 11))
    run.font.color.rgb = color or (AZUL_OSCURO if level <= 2 else AZUL_MEDIO)
    return p


def body(doc, text, bold=False, italic=False, size=11, color=None, indent=0):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(indent)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    return p


def bullet(doc, text, size=10.5):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.font.size = Pt(size)
    return p


def code_block(doc, code_text):
    for line in code_text.strip().split('\n'):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(0)
        p.paragraph_format.left_indent  = Cm(0.5)
        run = p.add_run(line if line else ' ')
        run.font.name = 'Courier New'
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0x1e, 0x1e, 0x2e)
        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), 'EEF1F4')
        pPr.append(shd)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)


def data_table(doc, headers, rows, col_widths=None, hdr_bg='1A3A5C'):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = h
        run = hdr_cells[i].paragraphs[0].runs[0]
        run.bold = True
        run.font.color.rgb = BLANCO
        run.font.size = Pt(9)
        hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_bg(hdr_cells[i], hdr_bg)
    for ri, row_data in enumerate(rows):
        cells = table.rows[ri + 1].cells
        bg = 'F5F7FA' if ri % 2 == 0 else 'FFFFFF'
        for ci, val in enumerate(row_data):
            cells[ci].text = str(val)
            cells[ci].paragraphs[0].runs[0].font.size = Pt(9)
            set_cell_bg(cells[ci], bg)
    if col_widths:
        for ri in range(len(table.rows)):
            for ci, w in enumerate(col_widths):
                table.rows[ri].cells[ci].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)
    return table


def before_after_table(doc, antes_text, despues_text):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = 'Table Grid'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ca = tbl.rows[0].cells[0]
    cd = tbl.rows[0].cells[1]
    ca.width = Cm(8.5)
    cd.width = Cm(8.5)
    set_cell_bg(ca, 'FEF9E7')
    set_cell_bg(cd, 'EAFAF1')
    pa = ca.add_paragraph()
    r1 = pa.add_run('ANTES\n')
    r1.bold = True; r1.font.size = Pt(9); r1.font.color.rgb = RGBColor(0x7d, 0x66, 0x08)
    r2 = pa.add_run(antes_text)
    r2.font.size = Pt(8.5); r2.font.name = 'Courier New'
    pd_ = cd.add_paragraph()
    r3 = pd_.add_run('DESPUÉS\n')
    r3.bold = True; r3.font.size = Pt(9); r3.font.color.rgb = RGBColor(0x1a, 0x5e, 0x37)
    r4 = pd_.add_run(despues_text)
    r4.font.size = Pt(8.5); r4.font.name = 'Courier New'
    doc.add_paragraph().paragraph_format.space_after = Pt(6)


def insert_toc(doc):
    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)
    note = doc.add_paragraph()
    r = note.add_run('(Abre en Word → Ctrl+A → F9 → "Actualizar toda la tabla")')
    r.font.size = Pt(8); r.font.color.rgb = RGBColor(0x88, 0x88, 0x88); r.italic = True


# ════════════════════════════════════════════════════════════════════
# PORTADA GENERAL
# ════════════════════════════════════════════════════════════════════

def add_portada_general(doc):
    # Banda superior
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]
    set_cell_bg(c, '1A3A5C')
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    p.paragraph_format.space_after  = Pt(20)
    run = p.add_run('TECNOLÓGICO NACIONAL DE MÉXICO')
    run.bold = True; run.font.size = Pt(16); run.font.color.rgb = BLANCO

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(2)
    r2 = p2.add_run('Extracción de Conocimiento en Bases de Datos')
    r2.bold = True; r2.font.size = Pt(13); r2.font.color.rgb = AZUL_OSCURO

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_after = Pt(40)
    r3 = p3.add_run('Unidad I: Preprocesamiento y Almacenamiento de Datos')
    r3.font.size = Pt(11); r3.font.color.rgb = GRIS_OSCURO

    # Línea decorativa
    t2 = doc.add_table(rows=1, cols=1)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    c2 = t2.rows[0].cells[0]
    set_cell_bg(c2, '2E6DA4')
    c2.paragraphs[0].paragraph_format.space_before = Pt(5)
    c2.paragraphs[0].paragraph_format.space_after  = Pt(5)

    doc.add_paragraph().paragraph_format.space_after = Pt(24)

    # Título principal
    p4 = doc.add_paragraph()
    p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p4.paragraph_format.space_after = Pt(8)
    r4 = p4.add_run('Evaluación – Unidad I')
    r4.bold = True; r4.font.size = Pt(26); r4.font.color.rgb = AZUL_OSCURO

    p5 = doc.add_paragraph()
    p5.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p5.paragraph_format.space_after = Pt(6)
    r5 = p5.add_run('Preprocesamiento y Almacenamiento de Datos')
    r5.bold = True; r5.font.size = Pt(16); r5.font.color.rgb = AZUL_MEDIO

    p6 = doc.add_paragraph()
    p6.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p6.paragraph_format.space_after = Pt(40)
    r6 = p6.add_run('Caso de estudio: Contratos del SAT 2025')
    r6.font.size = Pt(12); r6.font.color.rgb = GRIS_OSCURO; r6.italic = True

    # Evidencias incluidas
    t3 = doc.add_table(rows=3, cols=2)
    t3.style = 'Table Grid'
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    evidencias = [
        ('SA – Saber',      'Arquitectura del Data Warehouse',           '1A3A5C'),
        ('DE – Desempeño',  'Reporte de Limpieza Paso a Paso',           '154360'),
        ('AU – Autónomo',   'Selección de Características Avanzada',     '1A5276'),
    ]
    for i, (sig, desc, color) in enumerate(evidencias):
        c_sig  = t3.rows[i].cells[0]
        c_desc = t3.rows[i].cells[1]
        c_sig.width  = Cm(4)
        c_desc.width = Cm(13)
        set_cell_bg(c_sig,  color)
        set_cell_bg(c_desc, 'EEF7FF' if i % 2 == 0 else 'FFFFFF')
        ps = c_sig.paragraphs[0]
        ps.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rs = ps.add_run(sig)
        rs.bold = True; rs.font.size = Pt(10); rs.font.color.rgb = BLANCO
        pd_ = c_desc.paragraphs[0]
        rd = pd_.add_run(desc)
        rd.font.size = Pt(10)

    doc.add_paragraph().paragraph_format.space_after = Pt(30)

    # Tabla de integrantes del equipo
    integrantes = [
        'Rubén Mendoza Dorantes',
        'Jonathan Isaías Aguilar Cortés',
        'Ángel Fabián Gutiérrez Gómez',
        'Diego García Martínez',
        'David Eduardo Quiroz Rivera',
    ]
    todas = (
        [('Integrantes', integrantes[0])] +
        [('', nombre) for nombre in integrantes[1:]] +
        [('Grupo',   '—'),
         ('Docente', '—'),
         ('Fecha',   '17 de junio de 2026')]
    )
    t4 = doc.add_table(rows=len(todas), cols=2)
    t4.style = 'Table Grid'
    t4.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (et, val) in enumerate(todas):
        ce = t4.rows[i].cells[0]
        cv = t4.rows[i].cells[1]
        ce.width = Cm(4); cv.width = Cm(13)
        set_cell_bg(ce, '1A3A5C')
        set_cell_bg(cv, 'EEF7FF' if i % 2 == 0 else 'FFFFFF')
        pe = ce.paragraphs[0]
        pe.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        re = pe.add_run(et)
        re.bold = True; re.font.size = Pt(10); re.font.color.rgb = BLANCO
        pv = cv.paragraphs[0]
        rv = pv.add_run(val)
        rv.font.size = Pt(10)

    doc.add_paragraph().paragraph_format.space_after = Pt(20)

    # Banda inferior
    t5 = doc.add_table(rows=1, cols=1)
    t5.alignment = WD_TABLE_ALIGNMENT.CENTER
    cf = t5.rows[0].cells[0]
    set_cell_bg(cf, '1A3A5C')
    pf = cf.paragraphs[0]
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.paragraph_format.space_before = Pt(8)
    pf.paragraph_format.space_after  = Pt(8)
    rf = pf.add_run('Período Enero – Diciembre 2025')
    rf.font.size = Pt(9); rf.font.color.rgb = BLANCO

    pb(doc)


# ════════════════════════════════════════════════════════════════════
# SEPARADOR DE EVIDENCIA (portada de sección)
# ════════════════════════════════════════════════════════════════════

def add_seccion_header(doc, sigla, titulo, subtitulo, hex_color):
    # Banda de color ocupando toda la página visualmente
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]
    set_cell_bg(c, hex_color)
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(80)
    p.paragraph_format.space_after  = Pt(10)
    r1 = p.add_run(sigla + '\n')
    r1.bold = True; r1.font.size = Pt(36); r1.font.color.rgb = BLANCO
    r2 = p.add_run(titulo + '\n')
    r2.bold = True; r2.font.size = Pt(18); r2.font.color.rgb = BLANCO
    r3 = p.add_run(subtitulo)
    r3.font.size = Pt(12); r3.font.color.rgb = RGBColor(0xAE, 0xD6, 0xF1)
    r3.italic = True

    sp = c.add_paragraph()
    sp.paragraph_format.space_before = Pt(80)
    sp.paragraph_format.space_after  = Pt(0)

    pb(doc)


# ════════════════════════════════════════════════════════════════════
# CONTENIDO SA
# ════════════════════════════════════════════════════════════════════

def contenido_SA(doc):
    heading(doc, '1. Esquema del Data Warehouse – Star Schema', level=1)
    body(doc, 'Se adoptó el Esquema en Estrella (Star Schema) por su simplicidad de consulta, rendimiento elevado en agregaciones analíticas y compatibilidad con herramientas de BI (Power BI, Tableau). El modelo separa los hechos cuantitativos de las dimensiones descriptivas.')

    heading(doc, '1.1 Justificación del modelo multidimensional', level=2)
    bullet(doc, 'Las consultas analíticas son planas: ¿cuánto gastó el SAT por proveedor? ¿por mes? ¿por tipo de procedimiento?')
    bullet(doc, 'El Snowflake Schema no aporta ventajas porque las dimensiones no tienen sub-jerarquías complejas.')
    bullet(doc, 'La granularidad de la tabla de hechos es: 1 fila = 1 contrato.')

    heading(doc, '1.2 Tabla de Hechos: FACT_CONTRATOS', level=2)
    data_table(doc,
        headers=['Columna', 'Tipo', 'Descripción'],
        rows=[
            ('contrato_key',      'INT FK',        'Clave foránea → DIM_CONTRATO'),
            ('proveedor_key',     'INT FK',        'Clave foránea → DIM_PROVEEDOR'),
            ('procedimiento_key', 'INT FK',        'Clave foránea → DIM_PROCEDIMIENTO'),
            ('tiempo_inicio_key', 'INT FK',        'Clave foránea → DIM_TIEMPO (inicio)'),
            ('tiempo_fin_key',    'INT FK',        'Clave foránea → DIM_TIEMPO (fin)'),
            ('monto_contrato',    'NUMERIC(18,4)', 'Importe en MXN sin IVA  [MEDIDA]'),
            ('duracion_meses',    'NUMERIC(8,6)',  'Duración del contrato en meses  [MEDIDA]'),
            ('monto_por_mes',     'NUMERIC(18,4)', 'Columna calculada: monto / duración  [MEDIDA]'),
        ],
        col_widths=[4.5, 3.5, 9])

    heading(doc, '1.3 Tablas de Dimensiones', level=2)
    data_table(doc,
        headers=['Dimensión', 'Clave PK', 'Atributos principales'],
        rows=[
            ('DIM_TIEMPO',        'tiempo_key',        'fecha, año, mes, nombre_mes, trimestre, semestre'),
            ('DIM_PROVEEDOR',     'proveedor_key',      'nombre_proveedor, tipo_persona'),
            ('DIM_PROCEDIMIENTO', 'procedimiento_key',  'descripcion_completa, categoria_simplificada'),
            ('DIM_CONTRATO',      'contrato_key',       'numero_contrato, nombre_proyecto, region_sat'),
        ],
        col_widths=[4, 4, 9])

    pb(doc)
    heading(doc, '2. Tipos y Fuentes de Datos', level=1)

    heading(doc, '2.1 Fuente de origen', level=2)
    data_table(doc,
        headers=['Atributo', 'Valor'],
        rows=[
            ('Nombre del dataset',  '8a3f1525-45a6-4921-9153-9fbc99cf69ac.csv'),
            ('Tipo de fuente',      'Estructurada – archivo CSV (Comma Separated Values)'),
            ('Origen probable',     'Portal de transparencia del SAT – México (API REST / descarga directa)'),
            ('Volumen',             '326 registros × 11 columnas (datos crudos)'),
            ('Codificación',        'UTF-8'),
            ('Período cubierto',    'Enero 2025 – Diciembre 2025'),
        ],
        col_widths=[5, 12])

    heading(doc, '2.2 Inventario de variables y tipos de datos', level=2)
    data_table(doc,
        headers=['Columna', 'Tipo Nativo', 'Tipo Analítico', 'Descripción'],
        rows=[
            ('_id',                           'INTEGER',  'Discreto',             'Identificador de BD origen (eliminado en preprocesamiento)'),
            ('no',                            'INTEGER',  'Discreto',             'Número secuencial de contrato en el dataset'),
            ('nombre_proyecto',               'VARCHAR',  'Nominal (texto libre)', 'Descripción del proyecto o servicio contratado'),
            ('tipo_procedimiento',            'VARCHAR',  'Nominal (categórico)',  'Modalidad legal de adjudicación del contrato'),
            ('contrato',                      'VARCHAR',  'Nominal (ID)',          'Número de contrato con formato codificado área-tipo-año'),
            ('inicio_vigencia',               'DATETIME', 'Continuo (temporal)',  'Fecha de inicio de vigencia del contrato'),
            ('fin_vigencia',                  'DATETIME', 'Continuo (temporal)',  'Fecha de término de vigencia del contrato'),
            ('duracion_meses',                'FLOAT',    'Continuo',             'Duración expresada en meses (valor calculado)'),
            ('monto_contrato_moneda_sin_iva', 'FLOAT',    'Continuo',             'Importe total del contrato en MXN sin IVA'),
            ('moneda',                        'VARCHAR',  'Nominal (constante)',  'Divisa del monto — varianza cero; eliminado en limpieza'),
            ('proveedor',                     'VARCHAR',  'Nominal (texto)',       'Nombre legal de la empresa o persona proveedora'),
        ],
        col_widths=[4.5, 2.8, 3.8, 6.5])

    pb(doc)
    heading(doc, '3. Técnicas de Limpieza de Datos', level=1)
    data_table(doc,
        headers=['Problema detectado', 'Técnica aplicada', 'Registros'],
        rows=[
            ('Columna _id redundante con no',
             'Eliminación de columna', '1 columna'),
            ('Valor textual "sin dato" en proveedor',
             'Conversión a NaN → imputación con valor centinela', '1 registro'),
            ('Formatos inconsistentes en contrato (espacios, guiones, año completo)',
             'Normalización con expresiones regulares (regex)', '10 registros'),
            ('Número de contrato duplicado en mismo campo',
             'Split por coma y retención del primer token', '2 registros'),
            ('Variaciones de puntuación en nombres de proveedores',
             'Normalización regex + conversión a mayúsculas', '21 registros'),
            ('Tildes faltantes en tipo_procedimiento',
             'Sustitución de cadena (str.replace)', '3 registros'),
            ('Errores ortográficos en nombre_proyecto',
             'Diccionario de correcciones', '19 registros'),
            ('Columna moneda con varianza cero (100% MXN)',
             'Eliminación de columna (Variance Threshold)', '1 columna'),
            ('Registros duplicados exactos',
             'Deduplicación por llave compuesta', '0 encontrados'),
        ],
        col_widths=[6, 7, 4])

    pb(doc)
    heading(doc, '4. Parámetros de Configuración del Data Warehouse', level=1)

    heading(doc, '4.1 Infraestructura seleccionada', level=2)
    data_table(doc,
        headers=['Componente', 'Detalle'],
        rows=[
            ('Motor de base de datos',  'PostgreSQL 16 (instalado localmente vía XAMPP)'),
            ('Alternativa cloud',        'Google BigQuery (capa analítica)'),
            ('Capa de scripts ETL',      'Python 3.13 + pandas 2.x + SQLAlchemy'),
        ],
        col_widths=[5, 12])

    heading(doc, '4.2 Parámetros de conexión PostgreSQL', level=2)
    data_table(doc,
        headers=['Parámetro', 'Valor'],
        rows=[
            ('Host',            'localhost'),
            ('Puerto',          '5432'),
            ('Base de datos',   'dw_contratos_sat'),
            ('Usuario',         'dw_admin'),
            ('Esquema',         'star_schema'),
            ('Codificación',    'UTF-8'),
            ('Zona horaria',    'America/Mexico_City'),
            ('max_connections', '100'),
            ('shared_buffers',  '256MB'),
            ('work_mem',        '16MB'),
        ],
        col_widths=[5, 12])

    heading(doc, '4.3 DDL del Esquema Estrella (PostgreSQL)', level=2)
    code_block(doc, """-- Dimensión Tiempo
CREATE TABLE dim_tiempo (
    tiempo_key  SERIAL PRIMARY KEY,
    fecha       DATE       NOT NULL,
    anio        SMALLINT   NOT NULL,
    mes         SMALLINT   NOT NULL,
    nombre_mes  VARCHAR(15) NOT NULL,
    trimestre   SMALLINT   NOT NULL,
    semestre    SMALLINT   NOT NULL
);

-- Dimensión Proveedor
CREATE TABLE dim_proveedor (
    proveedor_key  SERIAL PRIMARY KEY,
    nombre         VARCHAR(300) NOT NULL,
    tipo_persona   VARCHAR(50)
);
CREATE INDEX idx_prov_nombre ON dim_proveedor (nombre);

-- Dimensión Contrato
CREATE TABLE dim_contrato (
    contrato_key    SERIAL PRIMARY KEY,
    numero_contrato VARCHAR(80) NOT NULL UNIQUE,
    nombre_proyecto TEXT        NOT NULL,
    region_sat      VARCHAR(30)
);
CREATE INDEX idx_contrato_num ON dim_contrato (numero_contrato);

-- Tabla de Hechos (particionada por semestre)
CREATE TABLE fact_contratos (
    contrato_key      INT REFERENCES dim_contrato(contrato_key),
    proveedor_key     INT REFERENCES dim_proveedor(proveedor_key),
    procedimiento_key INT REFERENCES dim_procedimiento(procedimiento_key),
    tiempo_inicio_key INT REFERENCES dim_tiempo(tiempo_key),
    tiempo_fin_key    INT REFERENCES dim_tiempo(tiempo_key),
    monto_contrato    NUMERIC(18,4) NOT NULL,
    duracion_meses    NUMERIC(8,6)  NOT NULL,
    monto_por_mes     NUMERIC(18,4) GENERATED ALWAYS AS (
        CASE WHEN duracion_meses > 0
             THEN monto_contrato / duracion_meses ELSE 0 END) STORED,
    PRIMARY KEY (contrato_key, proveedor_key, tiempo_inicio_key)
) PARTITION BY RANGE (tiempo_inicio_key);

CREATE TABLE fact_contratos_2025_s1 PARTITION OF fact_contratos
    FOR VALUES FROM (1)   TO (183);
CREATE TABLE fact_contratos_2025_s2 PARTITION OF fact_contratos
    FOR VALUES FROM (183) TO (366);""")

    heading(doc, '4.4 Estrategias de optimización', level=2)
    data_table(doc,
        headers=['Estrategia', 'Implementación', 'Beneficio'],
        rows=[
            ('Particionado por tiempo',     'PARTITION BY RANGE en semestres',              'Reduce I/O en consultas por período'),
            ('Índices en claves naturales', 'idx_prov_nombre, idx_contrato_num',            'Lookups O(log n) en joins'),
            ('Columna calculada',           'monto_por_mes GENERATED ALWAYS AS STORED',     'Evita recálculo en cada consulta'),
            ('Tipos estrictos',             'NUMERIC(18,4) para montos financieros',         'Previene errores de punto flotante'),
            ('ETL incremental',             'Upsert por numero_contrato vía SQLAlchemy',    'Re-ingestas sin duplicar registros'),
        ],
        col_widths=[4.5, 6, 6.5])


# ════════════════════════════════════════════════════════════════════
# CONTENIDO DE
# ════════════════════════════════════════════════════════════════════

def contenido_DE(doc):
    heading(doc, '1. Introducción', level=1)
    body(doc, 'El presente reporte documenta de forma cronológica y reproducible el proceso de limpieza aplicado al dataset de contratos del SAT 2025. Cada paso incluye el código Python ejecutado, el estado antes y después de la transformación, y la cantidad de registros afectados.')

    heading(doc, '1.1 Entorno de desarrollo', level=2)
    data_table(doc,
        headers=['Componente', 'Versión / Detalle'],
        rows=[
            ('Lenguaje',              'Python 3.13.5'),
            ('Biblioteca principal',  'pandas 2.x'),
            ('Módulo regex',          're (biblioteca estándar)'),
            ('Script',                'scripts/limpieza_datos.py'),
            ('Dataset entrada',       'dataset/8a3f1525-...csv  (326 × 11)'),
            ('Dataset salida',        'data/dataset_clean.csv  (326 × 12)'),
            ('Log de transformación', 'data/log_transformacion.json'),
        ],
        col_widths=[5, 12])

    heading(doc, '1.2 Resumen ejecutivo', level=2)
    data_table(doc,
        headers=['Métrica', 'Valor'],
        rows=[
            ('Registros originales',            '326'),
            ('Registros en dataset limpio',     '326'),
            ('Columnas originales',             '11'),
            ('Columnas en dataset limpio',      '12  (se añaden 3 derivadas, se eliminan 2)'),
            ('Pasos de limpieza ejecutados',    '10'),
            ('Valores corregidos',              '56'),
            ('Duplicados eliminados',           '0  (sin duplicados exactos)'),
            ('Nulos residuales',                '0  (imputados con valor centinela)'),
        ],
        col_widths=[8, 9])

    # --- Pasos ---
    pasos = [
        (0, 'Carga del Dataset Original', '326 registros',
         'Carga e inspección inicial con pd.read_csv(). Las fechas se leen como object y la columna proveedor oculta un nulo como string "sin dato".',
         """import pandas as pd\nimport numpy as np\n\ndf_raw = pd.read_csv('dataset/8a3f1525...csv', encoding='utf-8')\nprint(df_raw.shape)       # (326, 11)\nprint(df_raw.isnull().sum())""",
         'Shape: (326, 11)\nFechas tipadas como object\n0 nulos aparentes (falso negativo)',
         'Dataset cargado en memoria\n11 columnas detectadas'),

        (1, 'Eliminación de Columna Redundante (_id)', '1 columna eliminada',
         '_id es el identificador de la BD origen; no es el número secuencial propio. En 324/326 filas son idénticos.',
         """ids_distintos = (df['_id'] != df['no']).sum()  # → 2\ndf.drop(columns=['_id'], inplace=True)""",
         'Columnas: _id, no, nombre_proyecto, ...  (11 total)',
         'Columnas: no, nombre_proyecto, ...  (10 total)'),

        (2, 'Detección e Imputación de Valores Faltantes', '1 registro (fila 121)',
         'El registro #121 tiene proveedor = "sin dato" — string literal que no detecta isnull(). Se convierte a NaN y se imputa con valor centinela.',
         """mask = df['proveedor'].str.strip().str.lower() == 'sin dato'\ndf.loc[mask, 'proveedor'] = np.nan\ndf['proveedor'] = df['proveedor'].fillna('PROVEEDOR DESCONOCIDO')""",
         'Fila 121 → proveedor: "sin dato"\nisnull() reportaba 0 nulos (falso negativo)',
         'Fila 121 → proveedor: "PROVEEDOR DESCONOCIDO"\nNulos reales: 0'),

        (3, 'Corrección de Formatos en Campo contrato', '10 registros',
         'Se detectaron 4 variantes de formato inválido. El formato canónico es PREFIJO-NÚMERO/YY.',
         """# Número duplicado ("XX/25,XX/25")\ndf.loc[mask_dup, 'contrato'] = df.loc[mask_dup, 'contrato'].str.split(',').str[0]\n\n# Espacio incorrecto: "PE-009 25" → "PE-009/25"\ndf['contrato'] = df['contrato'].str.replace(r'\\s(\\d{2})$', r'/\\1', regex=True)\n\n# Guion final: "PE-020-25" → "PE-020/25"\ndf['contrato'] = df['contrato'].str.replace(r'-(\\d{2})$', r'/\\1', regex=True)\n\n# Año completo: "PE-002/2025" → "PE-002/25"\ndf['contrato'] = df['contrato'].str.replace(r'/20(\\d{2})$', r'/\\1', regex=True)""",
         'CA-390-AD-N-A-PE-009 25\nCS-380-AD-N-A-PE-019-25\nCS-331-CM-N-A-PE-002/2025\nCS-300-LP-N-A-PE-003/25,CS-300-LP-N-A-PE-003/25',
         'CA-390-AD-N-A-PE-009/25\nCS-380-AD-N-A-PE-019/25\nCS-331-CM-N-A-PE-002/25\nCS-300-LP-N-A-PE-003/25'),

        (4, 'Normalización de Nombres de Proveedores', '21 registros',
         'El mismo proveedor aparecía con distintas grafías de su razón social. Se estandarizó eliminando puntuación y convirtiendo a mayúsculas.',
         """reemplazos = {\n    r'S\\.A\\.\\s*DE\\s*C\\.V\\.': 'SA DE CV',\n    r'S\\.\\s*DE\\s*R\\.L\\.\\s*DE\\s*C\\.V\\.': 'S DE RL DE CV',\n    r'A\\.C\\.': 'AC',\n    r',\\s+': ' ',\n}\nfor patron, reemplazo in reemplazos.items():\n    df['proveedor'] = df['proveedor'].str.replace(patron, reemplazo, regex=True)\ndf['proveedor'] = df['proveedor'].str.upper().str.strip()""",
         '"COMERCIALIZADORA ELECTROPURA, S. DE R.L. DE C.V."\n"ESPECIALIDADES COMERCIALES REYES, S.A. DE C.V."',
         '"COMERCIALIZADORA ELECTROPURA S DE RL DE CV"\n"ESPECIALIDADES COMERCIALES REYES SA DE CV"'),

        (5, 'Normalización de tipo_procedimiento y Categorización', '3 correcciones + 326 categorizaciones',
         'Se corrigieron tildes faltantes. Se creó tipo_procedimiento_cat con 4 categorías simplificadas.',
         """df['tipo_procedimiento'] = df['tipo_procedimiento'].str.replace(\n    'Adjudicacion ', 'Adjudicación ', regex=False)\n\nmapeo = {\n    'Licitación Pública': 'Licitación Pública',\n    'Adjudicación Directa': 'Adjudicación Directa',\n    'Invitación a Cuando Menos': 'Invitación Restringida',\n    'Entre Entes Públicos': 'Entre Entes Públicos',\n}\ndf['tipo_procedimiento_cat'] = df['tipo_procedimiento'].apply(categorizar)""",
         '"Adjudicacion Directa" (sin tilde)',
         'Adjudicación Directa:   184 (56.4%)\nLicitación Pública:      84 (25.8%)\nInvitación Restringida:  51 (15.6%)\nEntre Entes Públicos:     7  (2.1%)'),

        (6, 'Parsing y Validación de Fechas', '326 registros',
         'Las fechas estaban tipadas como object. Se convierten a datetime64 y se derivan columnas temporales. Se valida coherencia (inicio < fin) sin anomalías.',
         """for col in ['inicio_vigencia', 'fin_vigencia']:\n    df[col] = pd.to_datetime(df[col], errors='coerce')\n\ndf['anio_inicio'] = df['inicio_vigencia'].dt.year\ndf['mes_inicio']  = df['inicio_vigencia'].dt.month\n\nanomalias = (df['inicio_vigencia'] >= df['fin_vigencia']).sum()  # → 0""",
         'inicio_vigencia: "2025-01-01T00:00:00"  (dtype: object)',
         'inicio_vigencia: 2025-01-01  (dtype: datetime64[ns])\nanio_inicio: 2025 | mes_inicio: 1..12'),

        (7, 'Detección y Eliminación de Duplicados', '0 duplicados encontrados',
         'Se verificó la unicidad usando la llave compuesta (contrato, proveedor, monto). Sin duplicados exactos.',
         """n_dup = df.duplicated(\n    subset=['contrato', 'proveedor', 'monto_contrato_moneda_sin_iva']\n).sum()  # → 0""",
         'Posible presencia de duplicados por re-ingestas',
         '326 registros únicos confirmados\nSin duplicados exactos'),

        (8, 'Eliminación de Columna moneda (Varianza Cero)', '1 columna eliminada',
         'La columna moneda contiene únicamente "MXN" en los 326 registros. Varianza = 0; no discrimina.',
         """n_distintos = df['moneda'].nunique()  # → 1\ndf.drop(columns=['moneda'], inplace=True)""",
         'moneda: MXN  (326/326 = 100%)\nVarianza = 0',
         'Columna eliminada\nReducción de ruido dimensional'),

        (9, 'Corrección Ortográfica en nombre_proyecto', '19 registros',
         'Se corrigieron 7 errores ortográficos recurrentes detectados en revisión manual.',
         """typos = {\n    'Regoion': 'Región',\n    'Inmubles': 'Inmuebles',\n    'Aquisición': 'Adquisición',\n    'Desconcetradas': 'Desconcentradas',\n    'Tributaría': 'Tributaria',\n}\nfor typo, correcto in typos.items():\n    df['nombre_proyecto'] = df['nombre_proyecto'].str.replace(typo, correcto, regex=False)""",
         '"Regoion Noreste"\n"Inmubles Administrados"\n"Aquisición de Mobiliario"',
         '"Región Noreste"\n"Inmuebles Administrados"\n"Adquisición de Mobiliario"'),
    ]

    for num, titulo, afect, desc, codigo, antes, despues in pasos:
        pb(doc)
        heading(doc, f'Paso {num}: {titulo}', level=1)
        body(doc, f'Registros afectados: {afect}', bold=True, color=AZUL_MEDIO)
        body(doc, desc)
        heading(doc, 'Código ejecutado', level=2)
        code_block(doc, codigo)
        heading(doc, 'Evidencia: Antes y Después', level=2)
        before_after_table(doc, antes, despues)

    pb(doc)
    heading(doc, '11. Archivos Generados', level=1)
    data_table(doc,
        headers=['Archivo', 'Descripción', 'Filas', 'Cols'],
        rows=[
            ('data/dataset_clean.csv',       'Dataset limpio y preprocesado',                '326', '12'),
            ('data/log_transformacion.json', 'Log completo con timestamps de cada paso',     '—',   'JSON'),
            ('scripts/limpieza_datos.py',    'Script Python reproducible del pipeline',      '—',   '—'),
        ],
        col_widths=[6, 8, 2, 1.5])


# ════════════════════════════════════════════════════════════════════
# CONTENIDO AU
# ════════════════════════════════════════════════════════════════════

def contenido_AU(doc):
    heading(doc, '1. Introducción y Contexto', level=1)
    body(doc, 'La selección de características (Feature Selection) identifica y retiene únicamente las variables con mayor poder informativo, descartando las redundantes, constantes o estadísticamente no relacionadas con la variable objetivo.')
    body(doc, 'Variable objetivo (target): monto_contrato_moneda_sin_iva. Dataset de entrada: dataset_clean.csv con 326 registros y 12 columnas.')

    heading(doc, '1.1 Métodos implementados', level=2)
    bullet(doc, 'Umbral de Varianza (Variance Threshold) — método de filtrado.')
    bullet(doc, 'Correlación de Pearson — método de filtrado para variables numéricas.')
    bullet(doc, 'Prueba Chi-Cuadrado (χ²) — método de filtrado para variables categóricas.')
    bullet(doc, 'Random Forest – Importancia de Variables — método embebido (embedded).')

    heading(doc, '1.2 Variables disponibles', level=2)
    data_table(doc,
        headers=['Variable', 'Tipo', 'Rol'],
        rows=[
            ('no',                              'Numérica discreta',   'Feature candidata'),
            ('tipo_procedimiento_cat',          'Categórica nominal',  'Feature candidata'),
            ('duracion_meses',                  'Numérica continua',   'Feature candidata'),
            ('anio_inicio',                     'Numérica discreta',   'Feature candidata (evaluada)'),
            ('mes_inicio',                      'Numérica discreta',   'Feature candidata'),
            ('monto_contrato_moneda_sin_iva',   'Numérica continua',   'TARGET'),
            ('nombre_proyecto / contrato',      'Texto / ID',          'Excluidas del análisis estadístico'),
            ('proveedor',                       'Texto nominal',       'Excluida (alta cardinalidad)'),
        ],
        col_widths=[5.5, 3.5, 8])

    pb(doc)
    heading(doc, '2. Método 1: Umbral de Varianza', level=1)
    body(doc, 'Fundamento: una variable con varianza ≈ 0 proporciona la misma información en todos los registros y no discrimina entre ellos. Se aplica VarianceThreshold con umbral = 1.0.')
    heading(doc, '2.1 Código', level=2)
    code_block(doc, """from sklearn.feature_selection import VarianceThreshold

numericas = ['duracion_meses', 'monto_contrato_moneda_sin_iva',
             'anio_inicio', 'mes_inicio', 'no']
varianzas = df[numericas].var()
UMBRAL_VAR = 1.0
seleccionadas = varianzas[varianzas >= UMBRAL_VAR].index.tolist()""")
    heading(doc, '2.2 Resultados', level=2)
    data_table(doc,
        headers=['Variable', 'Varianza', '≥ 1.0', 'Decisión'],
        rows=[
            ('monto_contrato_moneda_sin_iva', '97,155,626,547,844.78', '✓', 'CONSERVAR'),
            ('no',                            '8,885.50',              '✓', 'CONSERVAR'),
            ('duracion_meses',                '14.99',                 '✓', 'CONSERVAR'),
            ('mes_inicio',                    '6.31',                  '✓', 'CONSERVAR'),
            ('anio_inicio',                   '0.0000',                '✗', 'DESCARTAR'),
        ],
        col_widths=[6.5, 4.5, 2, 4])
    body(doc, 'Conclusión: anio_inicio se descarta — todos los contratos son del año 2025, varianza efectivamente cero.', italic=True)

    pb(doc)
    heading(doc, '3. Método 2: Correlación de Pearson', level=1)
    body(doc, 'El coeficiente r mide la relación lineal entre dos variables continuas (rango −1 a +1). Se calcula el p-value con α = 0.05 para validar significancia estadística.')
    heading(doc, '3.1 Código', level=2)
    code_block(doc, """from scipy import stats

for col in features_numericas:
    r, p = stats.pearsonr(df[col], df[TARGET])
    print(f"{col}: r={r:.4f}, p={p:.4f}")

corr_matrix = df[numericas].corr(method='pearson')
# Heatmap guardado en: data/plots/heatmap_pearson.png""")
    heading(doc, '3.2 Resultados de significancia', level=2)
    data_table(doc,
        headers=['Variable', 'r (Pearson)', 'p-value', 'Significativa (α=0.05)', 'Decisión'],
        rows=[
            ('duracion_meses', '+0.1572', '0.0044', 'Sí',  'CONSERVAR'),
            ('no',             '−0.1241', '0.0250', 'Sí',  'CONSERVAR'),
            ('mes_inicio',     '−0.1009', '0.0688', 'No',  'Marginal'),
            ('anio_inicio',    'NaN',     'NaN',    'No',  'DESCARTAR'),
        ],
        col_widths=[4, 2.5, 2.5, 3.5, 5])
    body(doc, 'Multicolinealidad: no y mes_inicio tienen r = 0.9295 entre sí. Se conserva mes_inicio por mayor semántica de negocio.', italic=True)
    body(doc, 'Gráfica del heatmap: data/plots/heatmap_pearson.png', italic=True, color=AZUL_MEDIO)

    pb(doc)
    heading(doc, '4. Método 3: Prueba Chi-Cuadrado (χ²)', level=1)
    body(doc, 'Evalúa asociación estadística entre variables categóricas y el target. Se discretiza el monto en 4 cuartiles (Q1–Q4) para construir la tabla de contingencia. H₀: las variables son independientes.')
    heading(doc, '4.1 Código', level=2)
    code_block(doc, """from scipy.stats import chi2_contingency

df['monto_cuartil'] = pd.qcut(df[TARGET], q=4, labels=['Q1','Q2','Q3','Q4'])

for col in ['tipo_procedimiento_cat', 'mes_inicio', 'anio_inicio']:
    tabla = pd.crosstab(df[col], df['monto_cuartil'])
    chi2, p, dof, _ = chi2_contingency(tabla)
    print(f"{col}: chi2={chi2:.2f}, p={p:.4f}, gl={dof}")""")
    heading(doc, '4.2 Resultados', level=2)
    data_table(doc,
        headers=['Variable', 'χ² estadístico', 'p-value', 'Grados libertad', 'Decisión'],
        rows=[
            ('tipo_procedimiento_cat', '163.24', '0.0000', '9',  'CONSERVAR – Asociación muy fuerte'),
            ('mes_inicio',             '92.18',  '0.0000', '27', 'CONSERVAR – Asociación significativa'),
            ('anio_inicio',            '0.00',   '1.0000', '0',  'DESCARTAR – Sin variación'),
        ],
        col_widths=[5, 3, 2.5, 2.5, 5])
    heading(doc, '4.3 Monto promedio por tipo de procedimiento', level=2)
    data_table(doc,
        headers=['Tipo de procedimiento', 'Monto promedio (MXN)', 'Contratos'],
        rows=[
            ('Entre Entes Públicos',   '$12,419,946.17',  '7'),
            ('Licitación Pública',     '$8,073,412.45',   '84'),
            ('Invitación Restringida', '$2,641,309.40',   '51'),
            ('Adjudicación Directa',   '$261,428.78',     '184'),
        ],
        col_widths=[7, 5, 5])
    body(doc, 'Gráfica: data/plots/chi2_categorias.png', italic=True, color=AZUL_MEDIO)

    pb(doc)
    heading(doc, '5. Método 4: Importancia por Random Forest', level=1)
    body(doc, 'Bosque aleatorio de árboles de decisión. El ranking de importancia se basa en la reducción de MSE al dividir en cada variable. Método embebido: considera interacciones no lineales.')
    heading(doc, '5.1 Código', level=2)
    code_block(doc, """from sklearn.ensemble import RandomForestRegressor
from sklearn.preprocessing import LabelEncoder

le = LabelEncoder()
df_rf['tipo_proc_enc'] = le.fit_transform(df['tipo_procedimiento_cat'])

X = df_rf[['no', 'duracion_meses', 'anio_inicio', 'mes_inicio', 'tipo_proc_enc']]
y = df_rf['monto_contrato_moneda_sin_iva']

rf = RandomForestRegressor(n_estimators=200, random_state=42, max_depth=8)
rf.fit(X, y)
importancias = pd.Series(rf.feature_importances_, index=X.columns)
# Gráfica guardada en: data/plots/rf_importancia.png""")
    heading(doc, '5.2 Ranking de importancia (umbral = 5%)', level=2)
    data_table(doc,
        headers=['Variable', 'Importancia', '%', 'Supera 5%', 'Decisión RF'],
        rows=[
            ('no',             '0.7805', '78.1%', '✓', 'Seleccionada'),
            ('duracion_meses', '0.1145', '11.5%', '✓', 'Seleccionada'),
            ('tipo_proc_enc',  '0.0591', '5.9%',  '✓', 'Seleccionada'),
            ('mes_inicio',     '0.0458', '4.6%',  '✗', 'Marginal'),
            ('anio_inicio',    '0.0000', '0.0%',  '✗', 'Descartada'),
        ],
        col_widths=[4.5, 2.5, 2, 2.5, 5.5])
    body(doc, 'Gráfica: data/plots/rf_importancia.png', italic=True, color=AZUL_MEDIO)

    pb(doc)
    heading(doc, '6. Decisión Final y Justificación', level=1)

    heading(doc, '6.1 Columnas conservadas en dataset_final_features.csv', level=2)
    data_table(doc,
        headers=['Variable', 'Justificación'],
        rows=[
            ('no',                           'Proxy temporal; RF 78%; Pearson significativo (p=0.025)'),
            ('nombre_proyecto',              'Texto descriptivo; útil para NLP futuro'),
            ('tipo_procedimiento_cat',       'χ²=163.24 (p≈0); predictor categórico más relevante'),
            ('contrato',                     'Identificador único; necesario para trazabilidad'),
            ('inicio_vigencia / fin_vigencia', 'Fechas absolutas para análisis temporales'),
            ('duracion_meses',               'Pearson r=0.157 (p=0.004); RF 11.45%'),
            ('mes_inicio',                   'χ²=92.18 (p≈0); captura estacionalidad del gasto'),
            ('monto_contrato_moneda_sin_iva','Variable objetivo (target)'),
            ('proveedor',                    'Necesaria para análisis de concentración'),
        ],
        col_widths=[5, 12])

    heading(doc, '6.2 Columnas descartadas', level=2)
    data_table(doc,
        headers=['Variable', 'Razón', 'Métodos que lo confirman'],
        rows=[
            ('anio_inicio',       'Varianza=0; χ²=0, p=1.0; RF=0.0%',     'Varianza + Pearson + Chi² + RF'),
            ('tipo_procedimiento','Reemplazada por tipo_procedimiento_cat', 'Rediseño semántico'),
            ('monto_cuartil',     'Variable auxiliar de la prueba Chi²',    'Variable instrumental'),
        ],
        col_widths=[4, 8, 5])

    heading(doc, '6.3 Resumen comparativo', level=2)
    data_table(doc,
        headers=['Variable', 'Varianza', 'Pearson', 'Chi²', 'RF >5%', 'Decisión'],
        rows=[
            ('duracion_meses',        '14.99 ✓', 'Sí p=0.004', '—',        'Sí 11.5%', 'CONSERVAR'),
            ('mes_inicio',            '6.31 ✓',  'No p=0.069', 'Sí p≈0',   'Marginal',  'CONSERVAR'),
            ('no',                    '8885 ✓',  'Sí p=0.025', '—',        'Sí 78%',    'CONSERVAR'),
            ('tipo_procedimiento_cat','—',        '—',          'Sí p≈0',   'Sí 5.9%',   'CONSERVAR'),
            ('anio_inicio',           '0.00 ✗',  'NaN',        'No p=1.0', 'No 0.0%',   'DESCARTAR'),
        ],
        col_widths=[4.5, 2.5, 3, 3, 2.5, 3])

    pb(doc)
    heading(doc, '7. Archivos Generados', level=1)
    data_table(doc,
        headers=['Archivo', 'Descripción', 'Filas', 'Cols'],
        rows=[
            ('data/dataset_final_features.csv',   'Dataset con características optimizadas', '326', '10'),
            ('data/plots/heatmap_pearson.png',     'Heatmap de correlación de Pearson',       '—',   'PNG'),
            ('data/plots/chi2_categorias.png',     'Gráfica Chi-Cuadrado por categorías',     '—',   'PNG'),
            ('data/plots/rf_importancia.png',      'Ranking de importancia Random Forest',    '—',   'PNG'),
            ('data/resultados_seleccion.json',     'Resultados numéricos de los 4 métodos',   '—',   'JSON'),
            ('scripts/seleccion_caracteristicas.py','Script Python reproducible',             '—',   '—'),
        ],
        col_widths=[6.5, 7, 2, 1.5])


# ════════════════════════════════════════════════════════════════════
# MAIN: construye el documento único
# ════════════════════════════════════════════════════════════════════

def generar_documento():
    doc = Document()

    # Márgenes
    for section in doc.sections:
        section.top_margin    = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin   = Cm(3.0)
        section.right_margin  = Cm(2.5)

    doc.styles['Normal'].font.name = 'Calibri'
    doc.styles['Normal'].font.size = Pt(11)

    # ── Portada general ─────────────────────────────────────────
    print('  [1/7] Portada general...')
    add_portada_general(doc)

    # ── Índice global ───────────────────────────────────────────
    print('  [2/7] Índice de contenido...')
    heading(doc, 'Índice de Contenido', level=1, color=AZUL_OSCURO)
    insert_toc(doc)
    pb(doc)

    # ── Sección SA ──────────────────────────────────────────────
    print('  [3/7] Sección SA - Arquitectura DW...')
    add_seccion_header(doc,
        sigla='SA – Saber',
        titulo='Documento de Arquitectura y Repositorio Preprocesado',
        subtitulo='Esquema Data Warehouse · Tipos de datos · Técnicas de limpieza · Configuración PostgreSQL',
        hex_color='1A3A5C')
    contenido_SA(doc)
    pb(doc)

    # ── Sección DE ──────────────────────────────────────────────
    print('  [4/7] Sección DE - Reporte de Limpieza...')
    add_seccion_header(doc,
        sigla='DE – Desempeño',
        titulo='Reporte del Proceso de Limpieza Paso a Paso',
        subtitulo='10 pasos · Código Python · Evidencia antes y después · Archivos generados',
        hex_color='154360')
    contenido_DE(doc)
    pb(doc)

    # ── Sección AU ──────────────────────────────────────────────
    print('  [5/7] Sección AU - Selección de Características...')
    add_seccion_header(doc,
        sigla='AU – Autónomo',
        titulo='Selección de Características Avanzada',
        subtitulo='Varianza · Pearson · Chi-Cuadrado · Random Forest · Decisión final justificada',
        hex_color='1A5276')
    contenido_AU(doc)

    # ── Guardar ─────────────────────────────────────────────────
    print(f'  [6/7] Guardando documento...')
    doc.save(OUT_FILE)
    print(f'  [7/7] ¡Listo!')
    print(f'\n  Archivo generado: {OUT_FILE}')


if __name__ == '__main__':
    print('\n========================================')
    print('  GENERANDO DOCUMENTO ÚNICO DOCX')
    print('========================================\n')
    generar_documento()
    print('\n  Abre el archivo en Word y presiona')
    print('  Ctrl+A → F9 → "Actualizar toda la tabla"')
    print('  para actualizar el índice con números de página.\n')
