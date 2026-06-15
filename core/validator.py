#!/usr/bin/env python3
"""
preparar_md.py — Valida y prepara borradores .md para conversión a .docx

Verifica que cada .md tenga la estructura mínima requerida por md_to_docx.py:
  - Tabla de metadatos con FECHA y AUTOR
  - Secciones obligatorias según el tipo (REF o TSG)

Si falta algo, puede agregarlo automáticamente o guiar al usuario.

Uso:
  python3 preparar_md.py archivo.md              # Valida y pregunta si corregir
  python3 preparar_md.py archivo.md --fix        # Corrige sin preguntar
  python3 preparar_md.py archivo.md --check      # Solo valida, sin modificar
  python3 preparar_md.py --batch MD_Borradores/  # Valida todos los .md de una carpeta
  python3 preparar_md.py --batch MD_Borradores/ --fix  # Corrige todos
"""

import re
import sys
import argparse
from pathlib import Path
from datetime import date

# ─── Secciones esperadas por tipo ──────────────────────────────────────────────

SECCIONES_REF = [
    'Control del documento',
    'Descripción y objetivo del módulo',
    'Lógica y reglas de negocio',
    'Excepciones y casos atípicos',
    'Control de versiones',
]

SECCIONES_TSG = [
    'Control del documento',
    'Contexto de ejecución',
    'Síntomas y detección',
    'Diagnóstico y validación',
    'Procedimiento de resolución',
    'Criterios de éxito',
    'Plan de contingencia y rollback',
    'Control de versiones',
]

SECCIONES_POR_TIPO = {
    'REF': SECCIONES_REF,
    'TSG': SECCIONES_TSG,
}

# Campos de la tabla de metadatos
CAMPOS_META = ['PROYECTO', 'VERSIÓN', 'FECHA', 'AUTOR', 'REVISOR']


# ─── Detección de tipo ─────────────────────────────────────────────────────────

def detectar_tipo(filepath: Path) -> str | None:
    """Detecta REF, TSG o ART desde el nombre del archivo."""
    name = filepath.stem.upper()
    for t in ('REF', 'TSG', 'ART'):
        if name.startswith(t + '-') or name.startswith(t + '_'):
            return t
    # Intentar desde el contenido
    try:
        text = filepath.read_text(encoding='utf-8')
        if 'Guía de resolución operativa' in text or 'Síntomas y detección' in text:
            return 'TSG'
        if 'Reglas de negocio' in text or 'Lógica y reglas de negocio' in text:
            return 'REF'
    except Exception:
        pass
    return None


# ─── Análisis del .md ──────────────────────────────────────────────────────────

def analizar_md(filepath: Path) -> dict:
    """
    Analiza el .md y devuelve un reporte con:
      - tipo detectado
      - metadatos encontrados
      - campos faltantes en la tabla de metadatos
      - secciones encontradas y faltantes
      - si tiene encabezados ## válidos
    """
    text = filepath.read_text(encoding='utf-8')
    lines = text.splitlines()

    tipo = detectar_tipo(filepath)

    # Metadatos encontrados en tabla markdown
    meta_encontrada = {}
    for line in lines:
        m = re.match(r'\|\s*\*\*(\w+)\*\*\s*\|\s*([^|]+)\s*\|', line)
        if m:
            meta_encontrada[m.group(1)] = m.group(2).strip()

    campos_faltantes = [c for c in CAMPOS_META if c not in meta_encontrada]
    meta_incompleta = bool(campos_faltantes)

    # Datos críticos
    tiene_fecha = 'FECHA' in meta_encontrada and meta_encontrada['FECHA'] not in ('DD/MM/AAAA', '', 'Fecha')
    tiene_autor = 'AUTOR' in meta_encontrada and meta_encontrada['AUTOR'] not in ('Nombre Apellido Apellido', '', 'Autor')

    # Secciones ## encontradas
    secciones_encontradas = []
    for line in lines:
        m = re.match(r'^##\s+(.+)', line)
        if m:
            secciones_encontradas.append(m.group(1).strip())

    tiene_encabezados = len(secciones_encontradas) > 0

    # Secciones faltantes según tipo
    secciones_faltantes = []
    if tipo in SECCIONES_POR_TIPO:
        esperadas = SECCIONES_POR_TIPO[tipo]
        secciones_faltantes = [
            s for s in esperadas
            if not any(s.lower() in enc.lower() for enc in secciones_encontradas)
        ]

    return {
        'filepath':            filepath,
        'tipo':                tipo,
        'meta_encontrada':     meta_encontrada,
        'campos_faltantes':    campos_faltantes,
        'meta_incompleta':     meta_incompleta,
        'tiene_fecha':         tiene_fecha,
        'tiene_autor':         tiene_autor,
        'secciones_encontradas': secciones_encontradas,
        'secciones_faltantes': secciones_faltantes,
        'tiene_encabezados':   tiene_encabezados,
        'texto_original':      text,
    }


# ─── Reporte de validación ─────────────────────────────────────────────────────

def imprimir_reporte(r: dict, verbose=True) -> bool:
    """Imprime el reporte y retorna True si el doc está listo para convertir."""
    fp = r['filepath']
    ok = True

    issues = []

    if r['tipo'] is None:
        issues.append('⚠  Tipo no detectado (nombre debe comenzar con REF- o TSG-)')
    elif r['tipo'] == 'ART':
        print(f"⏭  {fp.name} — ART omitido (entregable es .sql)")
        return True

    if not r['tiene_encabezados']:
        issues.append('❌ Sin secciones ## — el documento no tiene encabezados de sección')
        ok = False

    if not r['tiene_fecha']:
        issues.append(f"❌ FECHA faltante o placeholder — tabla de metadatos sin fecha real")
        ok = False

    if not r['tiene_autor']:
        issues.append(f"❌ AUTOR faltante o placeholder — tabla de metadatos sin autor real")
        ok = False

    if r['secciones_faltantes']:
        for s in r['secciones_faltantes']:
            issues.append(f"⚠  Sección faltante: '## {s}'")

    if not issues:
        print(f"✅ {fp.name}" + (f" [{r['tipo']}]" if r['tipo'] else ''))
    else:
        estado = '❌' if not ok else '⚠ '
        print(f"{estado} {fp.name}" + (f" [{r['tipo']}]" if r['tipo'] else ''))
        if verbose:
            for issue in issues:
                print(f"   {issue}")

    return ok


# ─── Corrección del .md ────────────────────────────────────────────────────────

def pedir_dato(campo: str, actual: str = '') -> str:
    """Pide un dato al usuario por stdin."""
    if actual and actual not in ('DD/MM/AAAA', 'Nombre Apellido Apellido', ''):
        return actual
    valor = input(f"  → {campo}: ").strip()
    return valor or actual


def construir_tabla_meta(proyecto, version, fecha, autor, revisor) -> str:
    return (
        f"| Campo | Valor |\n"
        f"|---|---|\n"
        f"| **PROYECTO** | {proyecto} |\n"
        f"| **REFERENCIA** | N/A |\n"
        f"| **VERSIÓN** | {version} |\n"
        f"| **FECHA** | {fecha} |\n"
        f"| **AUTOR** | {autor} |\n"
        f"| **REVISOR** | {revisor} |\n"
    )


def agregar_secciones_faltantes(texto: str, secciones_faltantes: list, tipo: str) -> str:
    """Agrega al final del texto las secciones faltantes como placeholders."""
    if not secciones_faltantes:
        return texto

    addon = '\n\n---\n'
    for seccion in secciones_faltantes:
        addon += f'\n## {seccion}\n\n'
        if tipo == 'REF':
            addon += '_[Completar esta sección]_\n'
        else:  # TSG
            addon += '_[Completar esta sección]_\n'

    return texto.rstrip() + addon


def corregir_md(r: dict, interactivo: bool = True) -> str:
    """
    Corrige el .md:
    1. Agrega/actualiza la tabla de metadatos si falta FECHA o AUTOR
    2. Agrega secciones faltantes como placeholders
    Retorna el texto corregido.
    """
    texto = r['texto_original']
    meta  = r['meta_encontrada']

    hoy = date.today().strftime('%d/%m/%Y')

    # ── Resolver metadatos ──
    if not r['tiene_fecha'] or not r['tiene_autor']:
        print(f"\n  📋 Completar metadatos para: {r['filepath'].name}")

        proyecto = meta.get('PROYECTO', 'PI-DES-XX')
        version  = meta.get('VERSIÓN',  '1.0')
        revisor  = meta.get('REVISOR',  '')

        if interactivo:
            fecha  = pedir_dato('FECHA (DD/MM/AAAA)', meta.get('FECHA', hoy))
            autor  = pedir_dato('AUTOR (Nombre completo)', meta.get('AUTOR', ''))
            if not revisor:
                revisor = pedir_dato('REVISOR (Nombre completo)', '')
        else:
            fecha  = meta.get('FECHA',  hoy) if meta.get('FECHA', '') not in ('DD/MM/AAAA', '') else hoy
            autor  = meta.get('AUTOR',  'Pendiente')
            revisor = revisor or 'Pendiente'

        nueva_tabla = construir_tabla_meta(proyecto, version, fecha, autor, revisor)

        # Reemplazar tabla existente o insertar después del primer # título
        tabla_regex = r'(\| Campo \| Valor \|.*?(?:\n\|[^\n]+)*)'
        if re.search(tabla_regex, texto, re.DOTALL):
            texto = re.sub(tabla_regex, nueva_tabla.strip(), texto, count=1, flags=re.DOTALL)
        else:
            # Insertar después del primer encabezado H1
            h1_match = re.search(r'^# .+$', texto, re.MULTILINE)
            if h1_match:
                pos = h1_match.end()
                texto = texto[:pos] + '\n\n' + nueva_tabla + texto[pos:]
            else:
                texto = nueva_tabla + '\n\n' + texto

    # ── Agregar secciones faltantes ──
    if r['secciones_faltantes']:
        texto = agregar_secciones_faltantes(texto, r['secciones_faltantes'], r['tipo'] or 'REF')

    return texto


# ─── Procesamiento ─────────────────────────────────────────────────────────────

def procesar_archivo(filepath: Path, fix: bool, check_only: bool, verbose: bool = True) -> bool:
    """Analiza, reporta y opcionalmente corrige un .md. Retorna True si está listo."""
    r = analizar_md(filepath)

    # ART: omitir silenciosamente
    if r['tipo'] == 'ART':
        return True

    listo = imprimir_reporte(r, verbose=verbose)

    if check_only or listo:
        return listo

    # ── Preguntar si corregir ──
    if fix:
        confirmar = True
    else:
        resp = input(f"\n  ¿Corregir automáticamente? [s/N]: ").strip().lower()
        confirmar = resp in ('s', 'si', 'sí', 'y', 'yes')

    if not confirmar:
        return False

    interactivo = not fix
    texto_corregido = corregir_md(r, interactivo=interactivo)

    # Guardar (backup opcional)
    backup = filepath.with_suffix('.md.bak')
    backup.write_text(r['texto_original'], encoding='utf-8')
    filepath.write_text(texto_corregido, encoding='utf-8')
    print(f"  💾 Guardado. Backup en: {backup.name}")

    return True


# ─── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description='Valida y prepara .md para conversión a .docx')
    parser.add_argument('archivo', nargs='?', help='Archivo .md a procesar')
    parser.add_argument('--fix',   action='store_true', help='Corregir sin preguntar (usa defaults)')
    parser.add_argument('--check', action='store_true', help='Solo validar, sin modificar')
    parser.add_argument('--batch', metavar='CARPETA', help='Procesar todos los .md en una carpeta')
    args = parser.parse_args()

    if not args.archivo and not args.batch:
        parser.print_help()
        sys.exit(1)

    archivos = []

    if args.batch:
        carpeta = Path(args.batch)
        if not carpeta.exists():
            print(f"❌ Carpeta no encontrada: {carpeta}")
            sys.exit(1)
        archivos = sorted(carpeta.rglob('*.md'))
        if not archivos:
            print(f"No se encontraron .md en: {carpeta}")
            sys.exit(0)
        print(f"Archivos encontrados: {len(archivos)}\n")
    else:
        fp = Path(args.archivo)
        if not fp.exists():
            print(f"❌ Archivo no encontrado: {fp}")
            sys.exit(1)
        archivos = [fp]

    total = listos = corregidos = omitidos = 0

    for fp in archivos:
        if fp.suffix != '.md' or fp.suffix == '.bak':
            continue
        total += 1
        r = analizar_md(fp)

        if r['tipo'] == 'ART':
            omitidos += 1
            continue

        listo_antes = imprimir_reporte(r, verbose=True)

        if listo_antes:
            listos += 1
            continue

        if args.check:
            continue

        # Corregir
        if args.fix:
            confirmar = True
        elif len(archivos) == 1:
            resp = input(f"\n  ¿Corregir automáticamente? [s/N]: ").strip().lower()
            confirmar = resp in ('s', 'si', 'sí', 'y', 'yes')
        else:
            resp = input(f"\n  ¿Corregir '{fp.name}'? [s/N/todos]: ").strip().lower()
            if resp == 'todos':
                args.fix = True
                confirmar = True
            else:
                confirmar = resp in ('s', 'si', 'sí', 'y', 'yes')

        if confirmar:
            texto_corregido = corregir_md(r, interactivo=not args.fix)
            backup = fp.with_suffix('.md.bak')
            backup.write_text(r['texto_original'], encoding='utf-8')
            fp.write_text(texto_corregido, encoding='utf-8')
            print(f"  💾 Guardado. Backup: {backup.name}")
            corregidos += 1
        print()

    # Resumen (solo en batch)
    if len(archivos) > 1:
        print(f"{'─'*60}")
        print(f"Total:     {total}")
        print(f"✅ Listos:  {listos}")
        if corregidos:
            print(f"🔧 Corregidos: {corregidos}")
        if omitidos:
            print(f"⏭  ART omitidos: {omitidos}")
        pendientes = total - listos - corregidos - omitidos
        if pendientes > 0:
            print(f"⚠  Pendientes de revisión: {pendientes}")


if __name__ == '__main__':
    main()
