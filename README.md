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
- **mermaid-cli (`mmdc`)** — opcional, ver [Diagramas Mermaid](#diagramas-mermaid-opcional)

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

## Diagramas Mermaid (opcional)

Si el conversor encuentra `mmdc` (mermaid-cli) disponible, cada bloque ` ```mermaid ` del `.md` se renderiza a PNG y se inserta como imagen en el `.docx`, seguido del código como referencia (no lo reemplaza). Si `mmdc` no está disponible, o falla al renderizar un diagrama puntual, el conversor **degrada solo — nunca rompe la generación**: deja el placeholder de texto de siempre (*"Renderizar en mermaid.live..."*) para ese diagrama y sigue con el resto del documento. Avisa una sola vez por ejecución en consola cuando esto pasa, no una vez por diagrama.

**Instalación (WSL/Linux):**

```bash
# Node.js nativo — evita instalar via el npm de Windows si estás en WSL
# (mmdc necesita Puppeteer + Chromium, que no arrancan bien cruzando WSL/Windows)
curl -sL -o node.tar.xz https://nodejs.org/dist/v20.20.2/node-v20.20.2-linux-x64.tar.xz
mkdir -p ~/.local && tar xf node.tar.xz -C ~/.local && rm node.tar.xz
export PATH="$HOME/.local/node-v20.20.2-linux-x64/bin:$PATH"   # agregar a ~/.zshrc o ~/.bashrc

# mermaid-cli, instalación local persistente (no usar npx efímero — vuelve a
# descargar Puppeteer/Chromium cada vez)
npm install --prefix ~/.local/mermaid-tools @mermaid-js/mermaid-cli
export PATH="$HOME/.local/mermaid-tools/node_modules/.bin:$PATH"

# Librerías de sistema que Chrome headless necesita en una instalación WSL mínima
sudo apt-get install -y libnspr4 libnss3 libasound2t64

mmdc --version   # debe imprimir la versión sin error
```

Si no quieres agregarlo al `PATH`, apunta directo con la variable de entorno `MERMAID_CLI_PATH=/ruta/a/mmdc`.

---

## Ajustes en Google Docs (después de subir a Drive)

| Ajuste | Cómo |
|--------|------|
| Actualizar tabla de contenido | Clic derecho → "Actualizar campo" |
| Menú desplegable "Estatus" | Buscar el placeholder → `Insertar > Desplegable` |
| Diagramas Mermaid | Se insertan automático si `mmdc` está instalado (ver arriba). Si el `.docx` trae el placeholder de texto (`mmdc` no disponible o el diagrama falló), renderizar manual en [mermaid.live](https://mermaid.live) → descargar PNG → insertar imagen |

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
| Diagramas Mermaid salen como texto en vez de imagen | `mmdc` no está en el `PATH` (ni en `MERMAID_CLI_PATH`) — revisar consola, el conversor avisa `⚠ mermaid-cli (mmdc) no encontrado` al arrancar. Ver [Diagramas Mermaid](#diagramas-mermaid-opcional) |
| `error while loading shared libraries: libnspr4.so` / `libnss3.so` / `libasound.so.2` al renderizar Mermaid | Faltan libs de sistema para Chrome headless en WSL — `sudo apt-get install -y libnspr4 libnss3 libasound2t64` |
| `npx` de mermaid-cli falla con error de módulos ESM (`puppeteer-core`) en WSL | El `npx`/`npm` en `PATH` está resolviendo al Node de Windows (`/mnt/c/Program Files/nodejs`), no al de WSL — instalar Node nativo de WSL y anteponerlo en el `PATH` (ver [Diagramas Mermaid](#diagramas-mermaid-opcional)) |

---

## Cómo contribuir / sugerir cambios

La rama `main` está protegida: nadie puede subir cambios directo, todo pasa por **Pull Request**.

1. Clona el repo (o crea una rama si ya tienes acceso de escritura):
   ```bash
   git clone https://github.com/CarlosMoralesRyndem/ryndem-docx-generator.git
   cd ryndem-docx-generator
   git checkout -b nombre-de-tu-cambio
   ```
2. Haz tus ajustes y confirma los cambios:
   ```bash
   git add .
   git commit -m "Describe brevemente el cambio"
   git push origin nombre-de-tu-cambio
   ```
3. Abre el Pull Request hacia `main`:
   ```bash
   gh pr create --base main --title "Título del cambio" --body "Descripción de qué y por qué"
   ```
   O desde la web: entra al repo → **Pull requests** → **New pull request**.
4. El PR necesita al menos **1 aprobación** antes de poder mergearse. Todos los cambios a `main` quedan sujetos a revisión.

Si no tienes acceso de escritura al repo, haz un **fork**, trabaja ahí, y abre el Pull Request desde tu fork hacia `CarlosMoralesRyndem/ryndem-docx-generator:main`.
