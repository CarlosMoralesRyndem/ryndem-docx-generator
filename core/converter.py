#!/usr/bin/env python3
"""
md_to_docx.py — Convierte borrador .md al formato oficial .docx de Ryndem

Uso:
  python3 md_to_docx.py <borrador.md> <plantilla.docx> <salida.docx> "<subtitulo>"

Ejemplo:
  python3 md_to_docx.py REF-PQF2-ETL-001_limpio.md "Plantilla REF.docx" salida.docx "Inventario de Jobs SSIS y SQL Agent"
"""

import atexit
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


# ─── Utilidades XML ────────────────────────────────────────────────────────────

def get_text_el(el):
    return ''.join(r.text or '' for r in el.findall(f'.//{{{NS}}}t'))


# ─── Portada ───────────────────────────────────────────────────────────────────

def set_subtitle(doc, subtitle_text):
    """Reemplaza 'Colocar nombre aquí' en el párrafo Subtitle de la portada."""
    for child in doc.element.body:
        if child.tag.split('}')[-1] != 'p':
            continue
        text = get_text_el(child)
        if 'Colocar' not in text:
            continue
        runs = child.findall(f'.//{{{NS}}}r')
        if runs:
            # Limpiar todos los <w:t> del primer run y poner el texto nuevo
            for t_el in runs[0].findall(f'{{{NS}}}t'):
                runs[0].remove(t_el)
            t_new = OxmlElement('w:t')
            t_new.text = subtitle_text
            t_new.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            runs[0].append(t_new)
            # Eliminar runs extra
            for r in runs[1:]:
                child.remove(r)
        else:
            r = OxmlElement('w:r')
            t = OxmlElement('w:t')
            t.text = subtitle_text
            r.append(t)
            child.append(r)
        break


def fill_portada_table(doc, fecha, autor):
    """Rellena FECHA y AUTOR en la tabla de portada (tabla 0)."""
    tbl = doc.tables[0]
    for row in tbl.rows:
        key = row.cells[0].text.strip()
        val = None
        if key == 'FECHA':
            val = fecha
        elif key == 'AUTOR':
            val = autor
        if val is None:
            continue
        cell = row.cells[1]
        # Limpiar runs existentes y poner el valor
        for p in cell.paragraphs:
            for run in p.runs:
                run.text = ''
            if p.runs:
                p.runs[0].text = val
            else:
                p.add_run(val)
            break


# ─── Listas con viñetas/numeración reales ──────────────────────────────────────

# abstractNumId ya definidos en el numbering.xml de la plantilla Ryndem (9 niveles cada uno)
ABSTRACT_NUM_ID_BULLET = 2   # ●, ○, ■ por nivel
ABSTRACT_NUM_ID_NUMBER = 1   # decimal, lowerLetter, lowerRoman por nivel

# Primer numId libre para instancias nuevas — la plantilla ya usa 1-9
FIRST_DYNAMIC_NUM_ID = 100


def allocate_num_id(doc, abstract_num_id, num_state):
    """Crea una instancia <w:num> nueva que referencia el mismo abstractNumId
    (mismo formato/símbolos), pero con su propio contador independiente — así
    cada lista numerada separada por el documento reinicia en 1 en vez de
    seguir contando donde se quedó la lista anterior (todas compartían numId=1)."""
    new_id = num_state['next_id']
    num_state['next_id'] += 1
    numbering_elm = doc.part.numbering_part.element
    num_el = OxmlElement('w:num')
    num_el.set(qn('w:numId'), str(new_id))
    abstract_ref = OxmlElement('w:abstractNumId')
    abstract_ref.set(qn('w:val'), str(abstract_num_id))
    num_el.append(abstract_ref)
    numbering_elm.append(num_el)
    return new_id


def get_list_num_id(doc, list_type, num_state, occurrence_ids):
    """Devuelve el numId a usar para el bloque de lista actual — lo reutiliza si
    ya se asignó uno para este tipo (bullet/number) dentro del mismo bloque
    contiguo de lista (occurrence_ids), o crea uno nuevo si es el primero."""
    if list_type not in occurrence_ids:
        abstract_id = ABSTRACT_NUM_ID_BULLET if list_type == 'bullet' else ABSTRACT_NUM_ID_NUMBER
        occurrence_ids[list_type] = allocate_num_id(doc, abstract_id, num_state)
    return occurrence_ids[list_type]


def apply_list_numbering(paragraph, num_id, ilvl):
    """Asigna numPr (numId + ilvl) al párrafo para que Word lo trate como lista real,
    en vez de insertar el símbolo como texto plano."""
    pPr = paragraph._p.get_or_add_pPr()
    numPr = OxmlElement('w:numPr')
    ilvl_el = OxmlElement('w:ilvl')
    ilvl_el.set(qn('w:val'), str(ilvl))
    numId_el = OxmlElement('w:numId')
    numId_el.set(qn('w:val'), str(num_id))
    numPr.append(ilvl_el)
    numPr.append(numId_el)
    pPr.append(numPr)


def list_level(stack, indent):
    """Calcula el nivel de anidamiento (ilvl) a partir de una pila de indentaciones
    vistas hasta ahora en la lista actual — tolera anchos de indentación inconsistentes
    (2, 3 o 4 espacios) en vez de asumir un ancho fijo por nivel."""
    while stack and indent < stack[-1]:
        stack.pop()
    if not stack or indent > stack[-1]:
        stack.append(indent)
    return len(stack) - 1


# ─── Callouts / admonitions estilo Obsidian (> [!tipo] Título) ─────────────────

CALLOUT_STYLES = {
    'note':      {'color': '1F6FEB', 'fill': 'E8F1FF', 'icon': 'ℹ'},
    'info':      {'color': '1F6FEB', 'fill': 'E8F1FF', 'icon': 'ℹ'},
    'warning':   {'color': 'C27A00', 'fill': 'FFF1DA', 'icon': '⚠'},
    'success':   {'color': '1A7F37', 'fill': 'E4F5E9', 'icon': '✓'},
    'tip':       {'color': '0E8074', 'fill': 'DFF5F2', 'icon': '✦'},
    'important': {'color': '8250DF', 'fill': 'F3EDFF', 'icon': '!'},
    'question':  {'color': 'D97706', 'fill': 'FFF4E5', 'icon': '?'},
    'danger':    {'color': 'CF222E', 'fill': 'FFEBE9', 'icon': '✗'},
    'bug':       {'color': 'CF222E', 'fill': 'FFEBE9', 'icon': '✗'},
    'example':   {'color': '6639BA', 'fill': 'F1ECFA', 'icon': '≡'},
    'quote':     {'color': '57606A', 'fill': 'F6F8FA', 'icon': '❝'},
}


def apply_callout_box(paragraph, callout_type, first_line=False):
    """Aplica borde izquierdo de color + relleno tenue al párrafo, para que las
    líneas de un mismo callout (título + cuerpo) se vean como una sola caja
    continua al apilarse sin espacio entre ellas."""
    style = CALLOUT_STYLES[callout_type]
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '24')
    left.set(qn('w:space'), '6')
    left.set(qn('w:color'), style['color'])
    pBdr.append(left)
    pPr.append(pBdr)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), style['fill'])
    pPr.append(shd)
    paragraph.paragraph_format.left_indent = Inches(0.18)
    # Espaciado cero entre título/cuerpo del mismo callout para que el borde
    # y el relleno se vean continuos; el callout completo sí separa del resto.
    paragraph.paragraph_format.space_before = Pt(0) if not first_line else Pt(6)
    paragraph.paragraph_format.space_after = Pt(0)


def add_callout_title(doc, callout_type, title):
    style = CALLOUT_STYLES[callout_type]
    p = doc.add_paragraph(style='normal')
    p.add_run(f"{style['icon']} ")
    if title:
        # Procesar markdown inline del título (`código`, **negritas**, etc.)
        add_inline_runs(p, title)
    for run in p.runs:
        run.bold = True
        run.font.color.rgb = RGBColor.from_string(style['color'])
    apply_callout_box(p, callout_type, first_line=True)
    return p


def add_callout_body(doc, callout_type, text):
    p = doc.add_paragraph(style='normal')
    add_inline_runs(p, text)
    apply_callout_box(p, callout_type, first_line=False)
    # último párrafo del callout necesita separación del contenido siguiente
    p.paragraph_format.space_after = Pt(6)
    return p


# ─── Tabla de contenido ────────────────────────────────────────────────────────

def add_toc(doc):
    """Inserta una página de Tabla de Contenido con campo TOC automático."""
    doc.add_paragraph('Contenido', style='Subtitle')

    p = doc.add_paragraph()
    run = p.add_run()
    # Campo TOC de Word: se actualiza al abrir en Word/Drive
    fld_char_begin = OxmlElement('w:fldChar')
    fld_char_begin.set(qn('w:fldCharType'), 'begin')
    fld_char_begin.set(qn('w:dirty'), 'true')

    instr_text = OxmlElement('w:instrText')
    instr_text.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    instr_text.text = ' TOC \\o "1-3" \\h \\z \\u '

    fld_char_sep = OxmlElement('w:fldChar')
    fld_char_sep.set(qn('w:fldCharType'), 'separate')

    fld_char_end = OxmlElement('w:fldChar')
    fld_char_end.set(qn('w:fldCharType'), 'end')

    run._r.append(fld_char_begin)
    run._r.append(instr_text)
    run._r.append(fld_char_sep)
    run._r.append(fld_char_end)

    # Salto de página al final del TOC
    p_break = doc.add_paragraph()
    run_break = p_break.add_run()
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    run_break._r.append(br)


# ─── Eliminar contenido del template (instrucciones + placeholders) ────────────

def delete_after_portada_table(doc):
    """Elimina todos los elementos del body después de la tabla de portada."""
    body = doc.element.body
    children = list(body)
    portada_idx = None
    for i, child in enumerate(children):
        if child.tag.split('}')[-1] == 'tbl':
            tds = child.findall(f'.//{{{NS}}}tc')
            if tds and 'FORMATO' in get_text_el(tds[0]):
                portada_idx = i
                break
    if portada_idx is None:
        raise RuntimeError("No se encontró la tabla de portada en el template.")
    for child in children[portada_idx + 1:]:
        if child.tag.split('}')[-1] != 'sectPr':
            body.remove(child)


# ─── Formato inline ────────────────────────────────────────────────────────────

def add_inline_runs(paragraph, text):
    """Parsea **bold**, *italic* y `code` y agrega runs al párrafo.

    Negrita/itálica no consumen backticks: un `code span` anidado dentro de
    *itálica* rompe el span de itálica en vez de tragarse los backticks como
    texto literal (bug previo: dejaba un ` suelto pegado a la palabra). El
    último alternativo del patrón (un asterisco o backtick suelto) evita que
    quede sin pareja y se pierda silenciosamente — se emite tal cual como
    texto plano.
    """
    pattern = r'(\*\*[^*`]+\*\*|\*[^*`]+\*|`[^`]+`|[^*`]+|[*`])'
    for match in re.finditer(pattern, text):
        seg = match.group(0)
        if seg.startswith('**') and seg.endswith('**') and len(seg) > 4:
            run = paragraph.add_run(seg[2:-2])
            run.bold = True
        elif seg.startswith('*') and seg.endswith('*') and len(seg) > 2:
            run = paragraph.add_run(seg[1:-1])
            run.italic = True
        elif seg.startswith('`') and seg.endswith('`') and len(seg) > 2:
            run = paragraph.add_run(seg[1:-1])
            run.font.name = 'Roboto Mono'
            run.font.size = Pt(9)
        elif seg:
            paragraph.add_run(seg)


def add_paragraph(doc, text, style_name, indent=None):
    p = doc.add_paragraph(style=style_name)
    if indent:
        p.paragraph_format.left_indent = indent
    add_inline_runs(p, text)
    return p


# ─── Bloques de código ─────────────────────────────────────────────────────────

# Acento visual por lenguaje: (fondo, borde izquierdo). No es syntax highlighting
# real (tokenizar por lenguaje implicaría sumar una dependencia tipo pygments) —
# es una señal ligera para distinguir de un vistazo el tipo de bloque sin salir
# del texto monoespaciado plano que ya usa el resto del documento.
LANG_ACCENTS = {
    'csharp':     ('E8F0FE', '4A86E8'),  # azul — C#/.NET
    'cs':         ('E8F0FE', '4A86E8'),
    'json':       ('E9F7EF', '27AE60'),  # verde
    'sql':        ('FDF2E3', 'E67E22'),  # naranja
    'bash':       ('EFEFEF', '555555'),  # gris oscuro — shell
    'sh':         ('EFEFEF', '555555'),
    'shell':      ('EFEFEF', '555555'),
    'powershell': ('EFEFEF', '555555'),
    'ps1':        ('EFEFEF', '555555'),
    'yaml':       ('FBEEF9', '8E44AD'),  # morado
    'yml':        ('FBEEF9', '8E44AD'),
    'xml':        ('FDECEA', 'C0392B'),  # rojo
    'html':       ('FDECEA', 'C0392B'),
    'mermaid':    ('E8F0FE', '4A86E8'),  # azul, igual que csharp (referencia de diagrama)
}
DEFAULT_ACCENT = ('F2F2F2', None)  # gris claro sin borde — comportamiento previo


def add_code_block(doc, code_lines, lang=None):
    code_text = '\n'.join(code_lines)
    p = doc.add_paragraph(style='normal')
    run = p.add_run(code_text)
    run.font.name = 'Roboto Mono'
    run.font.size = Pt(8)

    fill, border_color = LANG_ACCENTS.get((lang or '').lower(), DEFAULT_ACCENT)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    pPr.append(shd)

    if border_color:
        pBdr = OxmlElement('w:pBdr')
        left = OxmlElement('w:left')
        left.set(qn('w:val'), 'single')
        left.set(qn('w:sz'), '18')
        left.set(qn('w:space'), '4')
        left.set(qn('w:color'), border_color)
        pBdr.append(left)
        pPr.append(pBdr)

    return p


# ─── Diagramas Mermaid → PNG (opcional, requiere mermaid-cli) ──────────────────
#
# Si `mmdc` (@mermaid-js/mermaid-cli) está disponible, cada bloque ```mermaid```
# se renderiza a PNG y se inserta como imagen, seguido del código como
# referencia. Si no está disponible (o falla la renderización de un diagrama
# puntual), se degrada silenciosamente al placeholder de texto de siempre —
# nunca bloquea la generación del documento por esta característica opcional.
#
# Resolución del binario: `MERMAID_CLI_PATH` (env var) > `mmdc` en PATH.
# Instalación local recomendada (evita el mmdc del sistema/npm de Windows en WSL):
#   npm install --prefix ~/.local/mermaid-tools @mermaid-js/mermaid-cli
#   export PATH="$HOME/.local/mermaid-tools/node_modules/.bin:$PATH"

_mermaid_cli_warned = {'done': False}
_mermaid_tmp_dir = [None]
_mermaid_render_counter = {'n': 0}


def _resolve_mermaid_cli():
    """Ubica el binario mmdc. Devuelve la ruta o None si no está disponible
    (avisa una sola vez por proceso, no una vez por diagrama)."""
    env_path = os.environ.get('MERMAID_CLI_PATH')
    if env_path and Path(env_path).exists():
        return env_path
    found = shutil.which('mmdc')
    if found:
        return found
    if not _mermaid_cli_warned['done']:
        print('⚠ mermaid-cli (mmdc) no encontrado — los diagramas Mermaid se '
              'insertan como placeholder de texto. Ver README.md, sección '
              '"Diagramas Mermaid", para instalarlo.')
        _mermaid_cli_warned['done'] = True
    return None


def _get_mermaid_tmp_dir():
    """Directorio temporal compartido para los .mmd/.png de esta ejecución —
    se limpia solo al terminar el proceso (atexit), no hay que gestionarlo
    desde build_docx."""
    if _mermaid_tmp_dir[0] is None:
        _mermaid_tmp_dir[0] = tempfile.mkdtemp(prefix='generar_docx_mermaid_')
        atexit.register(shutil.rmtree, _mermaid_tmp_dir[0], ignore_errors=True)
    return _mermaid_tmp_dir[0]


def _render_mermaid_png(code_lines, mmdc_path):
    """Renderiza un bloque mermaid a PNG vía mmdc. Devuelve la ruta al PNG,
    o None si falla (sintaxis inválida, timeout, crash del browser, etc.) —
    el llamador debe degradar al placeholder de texto en ese caso."""
    tmp_dir = _get_mermaid_tmp_dir()
    _mermaid_render_counter['n'] += 1
    n = _mermaid_render_counter['n']
    mmd_path = os.path.join(tmp_dir, f'diagram_{n:03d}.mmd')
    png_path = os.path.join(tmp_dir, f'diagram_{n:03d}.png')
    with open(mmd_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(code_lines) + '\n')
    try:
        result = subprocess.run(
            [mmdc_path, '-i', mmd_path, '-o', png_path, '-b', 'white', '-s', '2'],
            capture_output=True, text=True, timeout=60,
        )
        if result.returncode == 0 and os.path.exists(png_path):
            return png_path
        print(f'⚠ No se pudo renderizar el diagrama Mermaid #{n} (mmdc exit '
              f'{result.returncode}) — se deja el placeholder de texto.')
    except subprocess.TimeoutExpired:
        print(f'⚠ Render del diagrama Mermaid #{n} superó 60s — se deja el placeholder de texto.')
    except Exception as e:
        print(f'⚠ Error renderizando el diagrama Mermaid #{n} ({e}) — se deja el placeholder de texto.')
    return None


def add_mermaid_placeholder(doc, code_lines):
    mmdc_path = _resolve_mermaid_cli()
    png_path = _render_mermaid_png(code_lines, mmdc_path) if mmdc_path else None
    if png_path:
        max_width_in = _text_width_twips(doc) / 1440
        doc.add_picture(png_path, width=Inches(max_width_in))
    else:
        p = doc.add_paragraph(style='normal')
        run = p.add_run('[DIAGRAMA — Renderizar en mermaid.live → descargar PNG → Insertar > Imagen en GDocs]')
        run.italic = True
        run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    # Código mermaid como referencia, colapsado
    add_code_block(doc, code_lines, lang='mermaid')


# ─── Tablas markdown → docx ────────────────────────────────────────────────────

def _text_width_twips(doc):
    """Ancho del área de texto en twips, leído de la sección del template."""
    s = doc.sections[0]
    emu = s.page_width - s.left_margin - s.right_margin
    return max(int(emu / 635), 5040)  # mínimo 5040 twips como fallback


def _replace_or_append(parent, tag, new_el):
    """Elimina el elemento existente con ese tag y agrega el nuevo."""
    for old in parent.findall(qn(tag)):
        parent.remove(old)
    parent.append(new_el)


def _setup_table_props(tbl, num_cols, total_w_twips):
    """Aplica ancho fijo, layout fixed, bordes, padding y tblGrid."""
    col_w = total_w_twips // num_cols
    tbl_element = tbl._tbl

    tbl_pr = tbl_element.find(qn('w:tblPr'))
    if tbl_pr is None:
        tbl_pr = OxmlElement('w:tblPr')
        tbl_element.insert(0, tbl_pr)

    # Ancho total fijo — reemplaza el tblW que ya pone doc.add_table()
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), str(total_w_twips))
    tblW.set(qn('w:type'), 'dxa')
    _replace_or_append(tbl_pr, 'w:tblW', tblW)

    # Layout fijo → respeta los anchos de columna definidos
    tblLayout = OxmlElement('w:tblLayout')
    tblLayout.set(qn('w:type'), 'fixed')
    _replace_or_append(tbl_pr, 'w:tblLayout', tblLayout)

    # Bordes
    tbl_borders = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        border = OxmlElement(f'w:{side}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tbl_borders.append(border)
    _replace_or_append(tbl_pr, 'w:tblBorders', tbl_borders)

    # Padding interno de celdas
    tbl_cell_mar = OxmlElement('w:tblCellMar')
    for side, val in (('top', '60'), ('left', '108'), ('bottom', '60'), ('right', '108')):
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), val)
        m.set(qn('w:type'), 'dxa')
        tbl_cell_mar.append(m)
    _replace_or_append(tbl_pr, 'w:tblCellMar', tbl_cell_mar)

    # Reemplazar tblLook del template (que tenía firstRow=1) por uno limpio
    tbl_look = OxmlElement('w:tblLook')
    tbl_look.set(qn('w:val'), '0000')
    tbl_look.set(qn('w:firstRow'), '0')
    tbl_look.set(qn('w:lastRow'), '0')
    tbl_look.set(qn('w:firstColumn'), '0')
    tbl_look.set(qn('w:lastColumn'), '0')
    tbl_look.set(qn('w:noHBand'), '1')
    tbl_look.set(qn('w:noVBand'), '1')
    _replace_or_append(tbl_pr, 'w:tblLook', tbl_look)

    # tblGrid: eliminar el que crea doc.add_table() para evitar duplicado
    existing_grid = tbl_element.find(qn('w:tblGrid'))
    if existing_grid is not None:
        tbl_element.remove(existing_grid)
    tbl_grid = OxmlElement('w:tblGrid')
    for _ in range(num_cols):
        gc = OxmlElement('w:gridCol')
        gc.set(qn('w:w'), str(col_w))
        tbl_grid.append(gc)
    pr_idx = list(tbl_element).index(tbl_pr)
    tbl_element.insert(pr_idx + 1, tbl_grid)

    return col_w


def _set_cell_width(cell, col_w):
    """Fija el ancho de una celda individual."""
    tc_pr = cell._tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(col_w))
    tcW.set(qn('w:type'), 'dxa')
    tc_pr.insert(0, tcW)


def _reset_para_style(p):
    """Quita el pStyle explícito del párrafo para que no herede Headings del template."""
    pPr = p._p.find(qn('w:pPr'))
    if pPr is not None:
        for ps in pPr.findall(qn('w:pStyle')):
            pPr.remove(ps)


_PIPE_ESCAPE_PLACEHOLDER = '\x00PIPE\x00'  # protege "\|" (pipe literal en celda) del split de columnas


def add_md_table(doc, table_lines):
    rows = []
    for line in table_lines:
        if re.match(r'^\s*\|[-:| ]+\|\s*$', line):
            continue  # línea separadora
        # `\|` dentro de una celda (ej. `"COMPLETADO" \| "CANCELADO"`) es un pipe
        # literal, no un separador de columna — protegerlo antes del split.
        safe_line = line.replace('\\|', _PIPE_ESCAPE_PLACEHOLDER)
        cells = [c.strip().replace(_PIPE_ESCAPE_PLACEHOLDER, '|')
                 for c in safe_line.strip().strip('|').split('|')]
        rows.append(cells)
    if not rows:
        return

    max_cols = max(len(r) for r in rows)
    rows = [r + [''] * (max_cols - len(r)) for r in rows]

    tbl = doc.add_table(rows=len(rows), cols=max_cols)
    tbl.style = 'TableNormal'

    total_w = _text_width_twips(doc)
    col_w = _setup_table_props(tbl, max_cols, total_w)

    for i, row_data in enumerate(rows):
        row = tbl.rows[i]
        for j, cell_text in enumerate(row_data):
            cell = row.cells[j]
            _set_cell_width(cell, col_w)
            p = cell.paragraphs[0]
            p.clear()
            _reset_para_style(p)
            if i == 0:
                run = p.add_run(cell_text)
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                tc_pr = cell._tc.get_or_add_tcPr()
                shd = OxmlElement('w:shd')
                shd.set(qn('w:val'), 'clear')
                shd.set(qn('w:color'), 'auto')
                shd.set(qn('w:fill'), '4D4E4F')
                tc_pr.append(shd)
            else:
                add_inline_runs(p, cell_text)


# ─── Control de versiones ──────────────────────────────────────────────────────

def add_version_table(doc, fecha, autor):
    doc.add_paragraph('Control de versiones', style='Heading 1')
    tbl = doc.add_table(rows=4, cols=6)
    tbl.style = 'TableNormal'

    total_w = _text_width_twips(doc)
    col_w = _setup_table_props(tbl, 6, total_w)

    headers = ['Versión', 'Fecha', 'Autor', 'Tipo de Cambio', 'Descripción del cambio', 'Aprobó']
    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        _set_cell_width(cell, col_w)
        p = cell.paragraphs[0]
        p.clear()
        _reset_para_style(p)
        run = p.add_run(h)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        tc_pr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), '4D4E4F')
        tc_pr.append(shd)
    values = ['1.0', fecha, autor, 'Creación', 'Creación del documento.', 'Valdemar Farina Sánchez']
    for j, val in enumerate(values):
        cell = tbl.rows[1].cells[j]
        _set_cell_width(cell, col_w)
        p = cell.paragraphs[0]
        p.clear()
        _reset_para_style(p)
        p.add_run(val)
    # Fijar también las filas vacías restantes
    for i in range(2, 4):
        for j in range(6):
            cell = tbl.rows[i].cells[j]
            _set_cell_width(cell, col_w)
            p = cell.paragraphs[0]
            p.clear()
            _reset_para_style(p)


# ─── Parser principal ──────────────────────────────────────────────────────────

def parse_md_content(md_path):
    """Lee el .md y retorna (metadata_dict, content_lines_desde_primer_##)."""
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    lines = [l.rstrip('\n') for l in lines]

    # Extraer metadatos de la tabla de portada
    meta = {}
    for line in lines:
        m = re.match(r'\|\s*\*\*(\w+)\*\*\s*\|\s*([^|]+)\s*\|', line)
        if m:
            meta[m.group(1)] = m.group(2).strip()

    # Encontrar primer ## (inicio del contenido real)
    content_start = 0
    for i, line in enumerate(lines):
        if re.match(r'^## ', line):
            content_start = i
            break

    return meta, lines[content_start:]


# Títulos de portada por tipo de documento
TITLES = {
    'REF': 'Reglas de negocio y especificación funcional',
    'TSG': 'Guía de resolución operativa',
}


def set_title(doc, tipo):
    """Actualiza el párrafo Title de la portada según el tipo REF/TSG."""
    title_text = TITLES.get((tipo or '').upper())
    if not title_text:
        return
    # Buscar el último párrafo con estilo Title que tenga texto (el de portada)
    for child in reversed(list(doc.element.body)):
        if child.tag.split('}')[-1] != 'p':
            continue
        text = get_text_el(child)
        if not text.strip():
            continue
        # Verificar que tiene estilo Title
        pStyle = child.find(f'.//{{{NS}}}pStyle')
        if pStyle is not None and 'Title' in (pStyle.get(qn('w:val')) or ''):
            runs = child.findall(f'.//{{{NS}}}r')
            if runs:
                for t_el in runs[0].findall(f'{{{NS}}}t'):
                    runs[0].remove(t_el)
                t_new = OxmlElement('w:t')
                t_new.text = title_text
                t_new.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                runs[0].append(t_new)
                for r in runs[1:]:
                    child.remove(r)
            break


def should_skip_line(line):
    """Líneas a ignorar: instrucciones al autor, referencias de archivo, separadores."""
    if 'Instrucción para el autor' in line:
        return True
    if re.match(r'^>\s*\*\*Archivo:\*\*', line):
        return True
    if re.match(r'^---+\s*$', line):
        return True
    return False


def build_docx(md_path, template_path, output_path, subtitle=None, tipo=None):
    doc = Document(template_path)

    # Subtitle: si no se pasa, se deriva del nombre del archivo .md (sin extensión)
    if not subtitle:
        subtitle = Path(md_path).stem

    # 1. Parsear .md
    meta, content_lines = parse_md_content(md_path)
    from datetime import date as _date
    fecha = meta.get('FECHA', '') or _date.today().strftime('%d/%m/%Y')
    autor = meta.get('AUTOR', '') or 'Autor'

    # 2. Preparar template: portada intacta, borrar el resto
    set_title(doc, tipo)
    set_subtitle(doc, subtitle)
    fill_portada_table(doc, fecha, autor)
    delete_after_portada_table(doc)

    # 3. Página de tabla de contenido
    add_toc(doc)

    # 4. Agregar contenido del .md
    i = 0
    skip_version_section = False
    list_stack = []  # pila de indentaciones para detectar nivel de anidamiento de listas
    num_state = {'next_id': FIRST_DYNAMIC_NUM_ID}
    occurrence_num_ids = {}  # numId asignado a este bloque contiguo de lista (bullet/number)

    def reset_list_context():
        """Boundary fuerte (encabezado/tabla/código): rompe la lista por completo."""
        list_stack.clear()
        occurrence_num_ids.clear()

    def reset_indent_context():
        """Boundary débil (blockquote/callout/párrafo suelto entre items de lista):
        solo limpia la pila de indentación — el numId de una lista numerada NO se
        pierde aquí. Un párrafo explicativo entre el paso 15 y el 16 de un mismo
        flujo no debe reiniciar la numeración (el propio texto sigue en '16.'), pero
        si el texto vuelve a arrancar en '1.' más abajo, el chequeo de dígito en el
        bloque de listas numeradas fuerza igual un numId nuevo — ver detección."""
        list_stack.clear()

    while i < len(content_lines):
        line = content_lines[i]

        # Saltar líneas vacías (no rompe una lista en curso — permite items separados
        # por línea en blanco sin perder el nivel de anidamiento)
        if not line.strip():
            i += 1
            continue

        # Saltar líneas de instrucciones o metadatos
        if should_skip_line(line):
            i += 1
            continue

        # Omitir la sección "## Control de versiones" del .md
        # (la generamos desde el template al final)
        if re.match(r'^## Control de versiones', line):
            skip_version_section = True
            i += 1
            continue
        if skip_version_section:
            i += 1
            continue

        # Encabezados
        if re.match(r'^#### ', line):
            reset_list_context()
            add_paragraph(doc, line[5:].strip(), 'Heading 3')
            i += 1
            continue
        if re.match(r'^### ', line):
            reset_list_context()
            add_paragraph(doc, line[4:].strip(), 'Heading 2')
            i += 1
            continue
        if re.match(r'^## ', line):
            reset_list_context()
            add_paragraph(doc, line[3:].strip(), 'Heading 1')
            i += 1
            continue
        if re.match(r'^# ', line):
            i += 1  # título principal ya está en portada
            continue

        # Bloques de código
        if line.startswith('```'):
            reset_list_context()
            lang = line[3:].strip().lower()
            code_lines = []
            i += 1
            while i < len(content_lines) and not content_lines[i].startswith('```'):
                code_lines.append(content_lines[i])
                i += 1
            i += 1  # cerrar ```
            if lang == 'mermaid':
                add_mermaid_placeholder(doc, code_lines)
            else:
                add_code_block(doc, code_lines, lang=lang)
            continue

        # Tablas
        if line.startswith('|'):
            reset_list_context()
            table_lines = []
            while i < len(content_lines) and content_lines[i].startswith('|'):
                table_lines.append(content_lines[i])
                i += 1
            add_md_table(doc, table_lines)
            continue

        # Callouts estilo Obsidian: > [!tipo] Título — tipos definidos en CALLOUT_STYLES
        m_callout = re.match(
            r'^> \[!(' + '|'.join(CALLOUT_STYLES) + r')\]\s*(.*)$', line, re.IGNORECASE)
        if m_callout:
            reset_indent_context()
            callout_type, title = m_callout.group(1).lower(), m_callout.group(2).strip()
            add_callout_title(doc, callout_type, title)
            i += 1
            body_lines = []
            # Tolera tanto "> texto" como ">" pelado (separador de párrafo dentro
            # del callout) — un editor puede recortar el espacio final de una línea
            # en blanco y no debe cortar el cuerpo del callout a la mitad.
            while i < len(content_lines) and re.match(r'^>( |$)', content_lines[i]) and not re.match(r'^> \[!', content_lines[i]):
                text = content_lines[i][1:].strip()
                if text:
                    body_lines.append(text)
                i += 1
            for j, body_text in enumerate(body_lines):
                p = add_callout_body(doc, callout_type, body_text)
                if j < len(body_lines) - 1:
                    p.paragraph_format.space_after = Pt(0)
            continue

        # Blockquotes normales (no instrucciones)
        if line.startswith('> '):
            reset_indent_context()
            text = line[2:].strip()
            if text and not should_skip_line(line):
                p = doc.add_paragraph(style='normal')
                p.paragraph_format.left_indent = Inches(0.3)
                add_inline_runs(p, text)
                for run in p.runs:
                    if not run.bold and run.font.name != 'Roboto Mono':
                        run.italic = True
            i += 1
            continue

        # Listas con viñetas — soporta anidamiento por indentación (numPr real, no texto)
        m_bullet = re.match(r'^(\s*)[\-\*] (.*)$', line)
        if m_bullet:
            indent, text = len(m_bullet.group(1)), m_bullet.group(2).strip()
            ilvl = list_level(list_stack, indent)
            num_id = get_list_num_id(doc, 'bullet', num_state, occurrence_num_ids)
            p = doc.add_paragraph(style='normal')
            add_inline_runs(p, text)
            apply_list_numbering(p, num_id, ilvl)
            i += 1
            continue

        # Listas numeradas — cada bloque contiguo obtiene su propio numId, así
        # reinicia en 1 en vez de seguir contando desde la última lista numerada
        # del documento. Además: si el propio .md reinicia explícitamente en "1."
        # a nivel top (ilvl 0) — dos listas cortas seguidas sin encabezado entre
        # ellas, ej. "Cierre:" / "Eliminación:" — se fuerza un numId nuevo aunque
        # el contexto no se haya limpiado por un boundary débil (blockquote/
        # párrafo suelto), porque el número escrito es la señal más confiable de
        # que es una lista distinta, no una continuación.
        m_number = re.match(r'^(\s*)(\d+)\. (.*)$', line)
        if m_number:
            indent, digit, text = len(m_number.group(1)), int(m_number.group(2)), m_number.group(3).strip()
            ilvl = list_level(list_stack, indent)
            if ilvl == 0 and digit == 1 and 'number' in occurrence_num_ids:
                del occurrence_num_ids['number']
            num_id = get_list_num_id(doc, 'number', num_state, occurrence_num_ids)
            p = doc.add_paragraph(style='normal')
            add_inline_runs(p, text)
            apply_list_numbering(p, num_id, ilvl)
            i += 1
            continue

        # Párrafo normal — detectar "Estatus del manual" para marcar dropdown manual
        if line.strip().startswith('**Estatus del manual:**'):
            reset_list_context()
            status_val = re.sub(r'\*\*Estatus del manual:\*\*\s*`?', '', line).strip().strip('`')
            p = doc.add_paragraph(style='Heading 3')
            p.add_run('Estatus del manual: ').bold = True
            run_val = p.add_run(status_val)
            run_val.bold = False
            run_note = p.add_run('  ⚠ Convertir a menú desplegable en GDocs')
            run_note.italic = True
            run_note.font.color.rgb = RGBColor(0x99, 0x99, 0x99)
            run_note.font.size = Pt(8)
            i += 1
            continue

        reset_indent_context()
        add_paragraph(doc, line, 'normal')
        i += 1

    # 4. Tabla de control de versiones al final
    add_version_table(doc, fecha, autor)

    doc.save(output_path)
    print(f"✓ Documento generado: {output_path}")


# ─── Entry point ───────────────────────────────────────────────────────────────

if __name__ == '__main__':
    import argparse as _ap
    _p = _ap.ArgumentParser(description='Convierte .md a .docx formato Ryndem')
    _p.add_argument('md',       help='Archivo .md de entrada')
    _p.add_argument('template', help='Plantilla .docx')
    _p.add_argument('output',   help='Archivo .docx de salida')
    _p.add_argument('subtitle', nargs='?', default=None, help='Subtítulo de portada')
    _p.add_argument('--tipo',   default=None, help='Tipo: REF o TSG (detecta título de portada)')
    _args = _p.parse_args()
    build_docx(
        md_path=_args.md,
        template_path=_args.template,
        output_path=_args.output,
        subtitle=_args.subtitle,
        tipo=_args.tipo,
    )
