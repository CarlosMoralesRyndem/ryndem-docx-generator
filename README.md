# generar-docx — Conversor de Markdown a DOCX Ryndem

Convierte borradores `.md` al formato oficial `.docx` de Ryndem desde la terminal.

| Tipo | Descripción |
|------|-------------|
| **REF** | Reglas de Negocio y Especificación Funcional |
| **TSG** | Guía de Resolución de Incidentes (Troubleshooting) |

---

## Contenido

| Archivo | Rol |
|---------|-----|
| `menu.ps1` | Menú interactivo principal — entrada recomendada en Windows |
| `convertir.bat` | Lanzador alternativo (retrocompatibilidad) |
| `convertir.py` | CLI interactivo de conversión individual |
| `batch_convert.py` | Conversión masiva de una carpeta completa |
| `core/converter.py` | Motor de conversión MD → DOCX |
| `core/validator.py` | Validador: detecta campos y secciones faltantes |
| `Plantillas en Drive/*.docx` | Plantillas oficiales REF y TSG |

---

## Requisitos

- **Python 3.8+**
- **python-docx**
- **PowerShell 7+** — requerido para `menu.ps1` (no es Windows PowerShell 5.1)

```bash
pip install python-docx
```

> **Nota:** Windows incluye por defecto *Windows PowerShell 5.1* (ícono azul), que **no es compatible**.
> Se requiere *PowerShell 7* (ícono negro). Si no lo tienes instalado:
> - **Microsoft Store** → busca "PowerShell"
> - O descarga el instalador desde **https://aka.ms/powershell**
>
> El script detecta la versión automáticamente y muestra instrucciones si no se cumple el requisito.

---

## Uso

### Opción A — Menu interactivo (recomendado)

Abre **PowerShell 7** (no Windows PowerShell) en la carpeta del proyecto y ejecuta:

```powershell
.\menu.ps1
```

Si es la primera vez y PowerShell bloquea la ejecución:

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

El menú ofrece las siguientes opciones navegables con las flechas del teclado:

```
  [>]  Convertir un archivo .md      — abre dialogo de seleccion de archivo
  [*]  Conversion masiva  (batch)    — abre dialogo de seleccion de carpeta
  [=]  Ver plantillas disponibles    — lista los .docx en Plantillas en Drive/
  [?]  Verificar entorno             — chequea Python, python-docx y plantillas
  [x]  Salir
```

**Controles:** `Arriba/Abajo` para navegar, `Enter` para seleccionar, `Esc` o `Q` para salir.

### Opción B — Terminal directa

```bash
# Modo interactivo (pide la ruta y los datos)
python convertir.py

# Pasando el archivo directo
python convertir.py "C:\ruta\al\archivo.md"
```

**Flujo interactivo:**
1. Pega la ruta del `.md` (acepta rutas con comillas del Explorador)
2. Detecta el tipo automáticamente (REF/TSG); muestra menú si no lo encuentra
3. Completa los metadatos — todos opcionales, Enter acepta el valor sugerido
4. Genera el `.docx` en la misma carpeta que el `.md`
5. Pregunta si quieres convertir otro archivo

### Opción C — Conversión masiva

```bash
python batch_convert.py --input "C:\ruta\a\carpeta-con-mds"
python batch_convert.py --input ./mis-docs --tipo REF
python batch_convert.py --input ./mis-docs --list   # solo listar sin convertir
```

---

## Estructura mínima del `.md`

```markdown
# Título del documento

| Campo | Valor |
|---|---|
| **PROYECTO** | NombreProyecto |
| **VERSIÓN** | 1.0 |
| **FECHA** | 02/06/2026 |
| **AUTOR** | Nombre Apellido |
| **REVISOR** | Nombre Apellido |

## Sección 1
...
```

Los metadatos son opcionales — si no están en el archivo se pueden ingresar en el CLI.

---

## Ajustes en Google Docs (después de subir a Drive)

| Ajuste | Cómo |
|--------|------|
| Actualizar tabla de contenido | Clic derecho → "Actualizar campo" |
| Menú desplegable "Estatus" | Buscar el placeholder → `Insertar > Desplegable` |
| Diagramas Mermaid | [mermaid.live](https://mermaid.live) → descargar PNG → insertar imagen |

---

## Solución de problemas

| Problema | Solución |
|----------|----------|
| `No module named 'docx'` | `pip install python-docx` |
| Plantilla no encontrada | Verificar que los `.docx` estén en `Plantillas en Drive/` |
| PowerShell bloquea el script | `Set-ExecutionPolicy RemoteSigned -Scope CurrentUser` |
| Error de parser al ejecutar `menu.ps1` | Estás usando Windows PowerShell 5.1 — instala PowerShell 7 desde https://aka.ms/powershell |
| No sé qué versión tengo | Ejecuta `$PSVersionTable.PSVersion` en la terminal — debe ser 7.x o mayor |
| Portada con formato incorrecto | La plantilla debe tener estilo `Subtitle` con texto "Colocar" y tabla con celdas `FECHA`/`AUTOR` |
