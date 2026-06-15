#!/usr/bin/env python3
"""
convertir.py — CLI interactivo para convertir .md → .docx con plantilla Ryndem

Uso:
  python convertir.py                   # modo interactivo con menú
  python convertir.py archivo.md        # convierte directamente (pregunta resto)
"""

import re
import sys
from datetime import date
from pathlib import Path

SCRIPT_DIR = Path(__file__).parent
sys.path.insert(0, str(SCRIPT_DIR))

from core.converter import build_docx
from core.validator import analizar_md, detectar_tipo

TIPOS = {
    'REF': 'Reglas de negocio y especificación funcional',
    'TSG': 'Guía de resolución operativa',
}

LINE = '─' * 56


def cls():
    print('\n' + LINE)


def encontrar_plantilla():
    tpl_dir = SCRIPT_DIR / 'Plantillas en Drive'
    direct = tpl_dir / 'Plantilla_Ryndem.docx'
    if direct.exists():
        return direct
    matches = list(tpl_dir.glob('*.docx'))
    return matches[0] if matches else None


def pedir_ruta():
    while True:
        raw = input('\n  Ruta del archivo .md\n  > ').strip().strip('"').strip("'")
        if not raw:
            continue
        # Compatibilidad con rutas Windows pegadas desde el explorador
        p = Path(raw)
        if not p.exists():
            print(f'  ✗ No se encontró: {p}')
            continue
        if p.suffix.lower() != '.md':
            print(f'  ✗ El archivo no es .md: {p.name}')
            continue
        return p


def seleccionar_tipo(detectado):
    print()
    for i, (key, desc) in enumerate(TIPOS.items(), 1):
        marca = ' ← detectado' if key == detectado else ''
        print(f'  [{i}] {key} — {desc}{marca}')

    default = list(TIPOS.keys()).index(detectado) + 1 if detectado in TIPOS else 1
    while True:
        raw = input(f'\n  Tipo de documento [{default}]: ').strip()
        if not raw:
            return list(TIPOS.keys())[default - 1]
        if raw in ('1', '2'):
            return list(TIPOS.keys())[int(raw) - 1]
        if raw.upper() in TIPOS:
            return raw.upper()
        print('  Ingresa 1 o 2')


def pedir_meta(r):
    meta = r['meta_encontrada']
    hoy  = date.today().strftime('%d/%m/%Y')

    h1 = re.search(r'^# (.+)$', r['texto_original'], re.MULTILINE)
    subtitle_default = h1.group(1).strip() if h1 else r['filepath'].stem

    print()
    def ask(label, default=''):
        hint = f' [{default}]' if default else ''
        val = input(f'  {label}{hint}: ').strip()
        return val if val else default

    subtitle  = ask('Subtítulo (portada)', subtitle_default)
    fecha_raw = meta.get('FECHA', '')
    if fecha_raw in ('DD/MM/AAAA', '', 'Fecha'):
        fecha_raw = ''
    fecha    = ask('FECHA (DD/MM/AAAA)', fecha_raw or hoy)
    autor    = ask('AUTOR', meta.get('AUTOR', '') or '')
    proyecto = ask('PROYECTO', meta.get('PROYECTO', '') or '')
    version  = ask('VERSIÓN', meta.get('VERSIÓN', '1.0') or '1.0')
    revisor  = ask('REVISOR'  , meta.get('REVISOR', '') or '')

    return dict(subtitle=subtitle, fecha=fecha, autor=autor,
                proyecto=proyecto, version=version, revisor=revisor)


def convertir(md_path: Path, template: Path):
    cls()
    print(f'  Archivo : {md_path.name}')

    r = analizar_md(md_path)

    # Advertencias
    warns = []
    if not r['tiene_encabezados']:
        warns.append('Sin secciones ## — el documento no tiene encabezados')
    if not r['tiene_fecha']:
        warns.append('FECHA no detectada en el archivo')
    if not r['tiene_autor']:
        warns.append('AUTOR no detectado en el archivo')
    if r['secciones_faltantes']:
        warns.append(f"Secciones faltantes: {', '.join(r['secciones_faltantes'])}")
    if warns:
        print()
        for w in warns:
            print(f'  ⚠  {w}')

    # Tipo
    tipo_detectado = r['tipo']
    if tipo_detectado:
        print(f'\n  Tipo detectado: {tipo_detectado}')
        resp = input('  ¿Cambiar tipo? [s/N]: ').strip().lower()
        if resp in ('s', 'si', 'sí', 'y'):
            tipo = seleccionar_tipo(tipo_detectado)
        else:
            tipo = tipo_detectado
    else:
        print('\n  Tipo no detectado — selecciona:')
        tipo = seleccionar_tipo(None)

    # Metadatos
    print(LINE)
    print('  Metadatos  (Enter para aceptar el valor entre [ ])')
    meta = pedir_meta(r)

    # Destino
    output_path = md_path.with_suffix('.docx')

    # Resumen antes de generar
    cls()
    print('  Resumen de la conversión')
    print(LINE)
    print(f'  Entrada  : {md_path.name}')
    print(f'  Salida   : {output_path.name}')
    print(f'  Tipo     : {tipo} — {TIPOS.get(tipo, "")}')
    print(f'  Subtítulo: {meta["subtitle"]}')
    print(f'  Fecha    : {meta["fecha"]}')
    print(f'  Autor    : {meta["autor"]}')
    if meta["proyecto"]:
        print(f'  Proyecto : {meta["proyecto"]}')
    if meta["revisor"]:
        print(f'  Revisor  : {meta["revisor"]}')
    print(LINE)
    resp = input('  ¿Generar documento? [S/n]: ').strip().lower()
    if resp in ('n', 'no'):
        print('  Cancelado.')
        return

    # Inyectar metadatos en el contenido temporal
    import tempfile
    nueva_tabla = (
        '| Campo | Valor |\n|---|---|\n'
        f'| **PROYECTO** | {meta["proyecto"]} |\n'
        f'| **VERSIÓN**  | {meta["version"]} |\n'
        f'| **FECHA**    | {meta["fecha"]} |\n'
        f'| **AUTOR**    | {meta["autor"]} |\n'
        f'| **REVISOR**  | {meta["revisor"]} |\n'
    )
    texto = r['texto_original']
    tabla_re = r'\| Campo \| Valor \|.*?(?:\n\|[^\n]+)*'
    if re.search(tabla_re, texto, re.DOTALL):
        texto = re.sub(tabla_re, nueva_tabla.strip(), texto, count=1, flags=re.DOTALL)
    else:
        h1 = re.search(r'^# .+$', texto, re.MULTILINE)
        if h1:
            texto = texto[:h1.end()] + '\n\n' + nueva_tabla + texto[h1.end():]
        else:
            texto = nueva_tabla + '\n\n' + texto

    with tempfile.NamedTemporaryFile(mode='w', suffix='.md', encoding='utf-8', delete=False) as f:
        f.write(texto)
        tmp = Path(f.name)

    print()
    print(f'  Generando ...')
    try:
        build_docx(
            md_path=str(tmp),
            template_path=str(template),
            output_path=str(output_path),
            subtitle=meta['subtitle'],
            tipo=tipo,
        )
        print(f'  ✓ Guardado en: {output_path}')
    except Exception as e:
        print(f'  ✗ Error: {e}')
    finally:
        tmp.unlink(missing_ok=True)


def main():
    print()
    print(LINE)
    print('  generar-docx — Conversor CLI')
    print(LINE)

    template = encontrar_plantilla()
    if not template:
        print('  ✗ No se encontró plantilla en "Plantillas en Drive/"')
        input('\n  Enter para salir...')
        sys.exit(1)
    print(f'  Plantilla : {template.name}')

    # Ruta pasada como argumento
    if len(sys.argv) > 1:
        md_path = Path(sys.argv[1].strip('"').strip("'"))
        if not md_path.exists() or md_path.suffix.lower() != '.md':
            print(f'  ✗ Archivo no válido: {md_path}')
            sys.exit(1)
        convertir(md_path, template)
        input('\n  Enter para salir...')
        return

    # Loop interactivo
    while True:
        md_path = pedir_ruta()
        convertir(md_path, template)

        cls()
        resp = input('  ¿Convertir otro archivo? [s/N]: ').strip().lower()
        if resp not in ('s', 'si', 'sí', 'y'):
            break

    print()
    input('  Enter para cerrar...')


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('\n\n  Cancelado.')
    except EOFError:
        pass
