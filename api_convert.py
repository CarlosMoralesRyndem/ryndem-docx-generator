#!/usr/bin/env python3
"""
api_convert.py — Wrapper no-interactivo para MoralesForge
Recibe JSON por stdin, genera el .docx y confirma la ruta de salida.

JSON de entrada:
{
  "content":    "# Titulo\n...",
  "tipo":       "REF",
  "subtitle":   "Nombre del documento",
  "proyecto":   "NombreProyecto",
  "autor":      "Nombre Apellido",
  "revisor":    "Nombre Apellido",
  "version":    "1.0",
  "fecha":      "15/06/2026",
  "output_path": "C:/Users/.../tmp/salida.docx"
}
"""

import json
import re
import sys
import tempfile
from pathlib import Path

# Forzar UTF-8 en stdin/stdout/stderr para evitar errores cp1252 en Windows
if hasattr(sys.stdin, 'reconfigure'):
    sys.stdin.reconfigure(encoding='utf-8')
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

BASE = Path(__file__).parent
sys.path.insert(0, str(BASE))

from core.converter import build_docx

TEMPLATE = BASE / 'Plantillas en Drive' / 'Plantilla_Ryndem.docx'


def inject_metadata(content: str, data: dict) -> str:
    nueva_tabla = (
        '| Campo | Valor |\n|---|---|\n'
        f'| **PROYECTO** | {data.get("proyecto", "")} |\n'
        f'| **VERSIÓN**  | {data.get("version", "1.0")} |\n'
        f'| **FECHA**    | {data.get("fecha", "")} |\n'
        f'| **AUTOR**    | {data.get("autor", "")} |\n'
        f'| **REVISOR**  | {data.get("revisor", "")} |\n'
    )
    tabla_re = r'\| Campo \| Valor \|.*?(?:\n\|[^\n]+)*'
    if re.search(tabla_re, content, re.DOTALL):
        return re.sub(tabla_re, nueva_tabla.strip(), content, count=1, flags=re.DOTALL)
    h1 = re.search(r'^# .+$', content, re.MULTILINE)
    if h1:
        return content[:h1.end()] + '\n\n' + nueva_tabla + content[h1.end():]
    return nueva_tabla + '\n\n' + content


def main():
    try:
        data = json.load(sys.stdin)
    except json.JSONDecodeError as e:
        print(f'ERROR: JSON invalido — {e}', file=sys.stderr)
        sys.exit(1)

    if not TEMPLATE.exists():
        print(f'ERROR: Plantilla no encontrada en {TEMPLATE}', file=sys.stderr)
        sys.exit(1)

    output_path = data.get('output_path', '').strip()
    if not output_path:
        print('ERROR: output_path requerido', file=sys.stderr)
        sys.exit(1)

    raw = data.get('content', '')
    # Elimina surrogates invalidos que JSON puede introducir con ciertos caracteres especiales
    raw = raw.encode('utf-8', errors='replace').decode('utf-8')
    content = inject_metadata(raw, data)

    with tempfile.NamedTemporaryFile(
        mode='w', suffix='.md', encoding='utf-8', delete=False
    ) as f:
        f.write(content)
        tmp = Path(f.name)

    try:
        build_docx(
            md_path=str(tmp),
            template_path=str(TEMPLATE),
            output_path=output_path,
            subtitle=data.get('subtitle', ''),
            tipo=data.get('tipo', 'REF'),
        )
        print(f'OK:{output_path}')
    except Exception as e:
        print(f'ERROR: {e}', file=sys.stderr)
        sys.exit(1)
    finally:
        tmp.unlink(missing_ok=True)


if __name__ == '__main__':
    main()
