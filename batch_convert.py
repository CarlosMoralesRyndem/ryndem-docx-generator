#!/usr/bin/env python3
"""
batch_convert.py — Conversión masiva de borradores .md → .docx formato Ryndem

Modo plano (recomendado): escanea cualquier carpeta con archivos .md y detecta
el tipo REF/TSG desde el nombre del archivo.

Uso — modo plano:
  python batch_convert.py --input ./mis-docs
  python batch_convert.py --input ./mis-docs --output ./salida
  python batch_convert.py --input ./mis-docs --tipo REF
  python batch_convert.py --input ./mis-docs --list

Uso — modo estructurado (compatibilidad):
  python batch_convert.py                    # Convierte todos desde MD_Borradores/
  python batch_convert.py --area VDIG        # Solo un área
  python batch_convert.py --id REF-VDIG-COT-001
  python batch_convert.py --tipo TSG

Detección automática de tipo por nombre de archivo:
  REF-XXXX-001.md  →  plantilla REF
  TSG-XXXX-002.md  →  plantilla TSG
"""

import sys
import argparse
from pathlib import Path

# ─── Configuración ─────────────────────────────────────────────────────────────

# Carpeta base del proyecto (donde vive este script)
BASE = Path(__file__).parent

# Carpetas de entrada y salida
INPUT_DIR  = BASE / 'MD_Borradores'
OUTPUT_DIR = BASE / 'Borradores_GDrive'
TEMPLATES_DIR = BASE / 'Plantillas en Drive'

# Plantilla única para todos los tipos de documento
TEMPLATE = next(
    (TEMPLATES_DIR / 'Plantilla_Ryndem.docx',).__iter__(),
    next(TEMPLATES_DIR.glob('*.docx'), None)
) if (TEMPLATES_DIR / 'Plantilla_Ryndem.docx').exists() else next(TEMPLATES_DIR.glob('*.docx'), None)

# Tipos convertibles (ART no se convierte — su entregable es .sql)
TIPOS_CONVERTIBLES = {'REF', 'TSG'}


# ─── Descubrimiento de documentos ──────────────────────────────────────────────

def discover_docs(area_filter=None, tipo_filter=None, id_filter=None):
    """Devuelve lista de dicts con info de cada documento a convertir."""
    docs = []

    if not INPUT_DIR.exists():
        print(f"❌ No se encontró la carpeta de borradores: {INPUT_DIR}")
        return docs

    for area_dir in sorted(INPUT_DIR.iterdir()):
        if not area_dir.is_dir():
            continue
        area = area_dir.name
        if area_filter and area.upper() != area_filter.upper():
            continue

        for tipo_dir in sorted(area_dir.iterdir()):
            if not tipo_dir.is_dir():
                continue
            tipo = tipo_dir.name.upper()
            if tipo not in TIPOS_CONVERTIBLES:
                continue
            if tipo_filter and tipo != tipo_filter.upper():
                continue

            template = TEMPLATE
            if not template or not template.exists():
                print(f"⚠  Plantilla no encontrada en '{TEMPLATES_DIR}' — omitiendo {area}/{tipo}/")
                continue

            for md_file in sorted(tipo_dir.glob('*.md')):
                name = md_file.stem
                if id_filter and not name.startswith(id_filter):
                    continue
                out_path = OUTPUT_DIR / area / tipo / f'{name}.docx'
                docs.append({
                    'area':     area,
                    'tipo':     tipo,
                    'name':     name,
                    'md_path':  md_file,
                    'template': template,
                    'out_path': out_path,
                })

    return docs


# ─── Conversión ────────────────────────────────────────────────────────────────

def convert_doc(doc):
    """Convierte un doc. Retorna (True, '') o (False, mensaje_error)."""
    import subprocess

    doc['out_path'].parent.mkdir(parents=True, exist_ok=True)

    script = BASE / 'core' / 'converter.py'
    result = subprocess.run(
        [sys.executable, str(script), str(doc['md_path']), str(doc['template']), str(doc['out_path']),
         '--tipo', doc['tipo']],
        capture_output=True, text=True
    )
    if result.returncode == 0:
        return True, ''
    else:
        return False, result.stderr.strip() or result.stdout.strip()


# ─── Descubrimiento plano (cualquier carpeta) ─────────────────────────────────

def discover_docs_flat(input_dir, output_dir, tipo_filter=None, id_filter=None):
    """Descubre .md en cualquier carpeta (modo plano), detecta tipo por nombre de archivo."""
    docs = []

    if not input_dir.exists():
        print(f"❌ Carpeta de entrada no encontrada: {input_dir}")
        return docs

    for md_file in sorted(input_dir.glob('*.md')):
        name = md_file.stem
        tipo = None
        for t in TIPOS_CONVERTIBLES:
            if name.upper().startswith(t + '-') or name.upper().startswith(t + '_'):
                tipo = t
                break

        if tipo is None:
            print(f"⚠  {name}.md: tipo no reconocible en el nombre (REF-/TSG-) — omitiendo.")
            continue
        if tipo_filter and tipo != tipo_filter.upper():
            continue
        if id_filter and not name.startswith(id_filter):
            continue

        template = TEMPLATE
        if not template or not template.exists():
            print(f"⚠  Plantilla no encontrada en '{TEMPLATES_DIR}' — omitiendo {name}.md")
            continue

        docs.append({
            'area':     None,
            'tipo':     tipo,
            'name':     name,
            'md_path':  md_file,
            'template': template,
            'out_path': output_dir / f'{name}.docx',
        })

    return docs


# ─── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description='Conversión masiva .md → .docx')
    parser.add_argument('--input',  help='Carpeta con archivos .md a convertir (modo plano)')
    parser.add_argument('--output', help='Carpeta de salida para los .docx generados')
    parser.add_argument('--area',   help='[Modo estructurado] Filtrar por área (ej. VDIG)')
    parser.add_argument('--tipo',   help='Filtrar por tipo: REF o TSG')
    parser.add_argument('--id',     help='Filtrar por ID (ej. REF-VDIG-COT-001)')
    parser.add_argument('--list',   action='store_true', help='Solo listar docs sin convertir')
    args = parser.parse_args()

    # Directorio de salida: --output > default Borradores_GDrive
    output_dir = Path(args.output) if args.output else OUTPUT_DIR

    # Verificar plantilla disponible
    if TEMPLATE and TEMPLATE.exists():
        print(f"✓ Plantilla: {TEMPLATE.name}")
    else:
        print(f"✗ Plantilla NO ENCONTRADA en '{TEMPLATES_DIR}'")
        sys.exit(1)

    print()

    # Descubrir documentos
    if args.input:
        input_dir = Path(args.input)
        print(f"[Modo plano] Carpeta de entrada: {input_dir}")
        docs = discover_docs_flat(
            input_dir=input_dir,
            output_dir=output_dir,
            tipo_filter=args.tipo,
            id_filter=args.id,
        )
    else:
        docs = discover_docs(
            area_filter=args.area,
            tipo_filter=args.tipo,
            id_filter=args.id,
        )
        # Actualizar out_path si se especificó --output
        if args.output:
            for d in docs:
                d['out_path'] = output_dir / d['area'] / d['tipo'] / f"{d['name']}.docx"

    if not docs:
        print("No se encontraron documentos con los filtros indicados.")
        return

    print(f"Documentos encontrados: {len(docs)}\n")

    if args.list:
        for d in docs:
            print(f"  [{d['tipo']}] {d['area']}/{d['tipo']}/{d['name']}.md")
        return

    # Convertir
    ok = 0
    errors = []

    for d in docs:
        success, err = convert_doc(d)
        if success:
            print(f"  ✅ {d['name']}")
            ok += 1
        else:
            print(f"  ❌ {d['name']}")
            if err:
                print(f"     {err}")
            errors.append(d['name'])

    # Resumen
    print(f"\n{'─'*60}")
    print(f"Resultado: {ok}/{len(docs)} generados exitosamente")
    if errors:
        print(f"\nErrores ({len(errors)}):")
        for e in errors:
            print(f"  - {e}")
    else:
        print("Sin errores.")
    print(f"\nArchivos en: {output_dir}")


if __name__ == '__main__':
    main()
