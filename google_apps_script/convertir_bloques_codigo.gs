/**
 * convertir_bloques_codigo.gs — Script independiente
 *
 * Detecta párrafos con fuente Roboto Mono (generados por el conversor md→docx)
 * y les aplica estilo de bloque de código: fondo gris, Courier New, padding.
 *
 * SETUP:
 *   1. Ve a script.google.com → Nuevo proyecto
 *   2. Pega este archivo completo
 *   3. Servicios → busca "Google Docs API" → Agregar
 *   4. Guarda (Ctrl+S)
 *
 * USO:
 *   Selecciona "convertirPorLink" en el dropdown → ▶ Ejecutar
 *   Pega el link del documento cuando lo pida
 */


// ── Pega aquí el link antes de ejecutar ─────────────────────────────────────

const URL_DOCUMENTO = ''; // <-- pega el link de Google Docs aquí

// ────────────────────────────────────────────────────────────────────────────

function convertirPorLink() {
  const url = URL_DOCUMENTO.trim();

  if (!url) {
    Logger.log('ERROR: Pega el link del documento en la variable URL_DOCUMENTO.');
    return;
  }

  const match = url.match(/\/d\/([a-zA-Z0-9_-]{25,})/);
  if (!match) {
    Logger.log('ERROR: Link no válido — copia el link completo desde la barra del navegador.');
    return;
  }

  procesarDocumento(match[1]);
}


// ── Conversión ───────────────────────────────────────────────────────────────

function procesarDocumento(docId) {
  const docData = Docs.Documents.get(docId);
  const content = docData.body.content;

  const requests  = [];
  let grupoStart  = null;
  let grupoEnd    = null;
  let totalGrupos = 0;

  const FUENTES_CODIGO = ['Roboto Mono', 'Courier New', 'Courier', 'Consolas'];

  const flushGrupo = () => {
    if (grupoStart === null) return;

    requests.push({
      updateParagraphStyle: {
        range: { startIndex: grupoStart, endIndex: grupoEnd },
        paragraphStyle: {
          shading: {
            backgroundColor: {
              color: { rgbColor: { red: 0.949, green: 0.949, blue: 0.949 } }
            }
          },
          spaceAbove:  { magnitude: 6,  unit: 'PT' },
          spaceBelow:  { magnitude: 6,  unit: 'PT' },
          indentStart: { magnitude: 18, unit: 'PT' },
          indentEnd:   { magnitude: 18, unit: 'PT' },
        },
        fields: 'shading,spaceAbove,spaceBelow,indentStart,indentEnd'
      }
    });

    requests.push({
      updateTextStyle: {
        range: { startIndex: grupoStart, endIndex: grupoEnd },
        textStyle: {
          weightedFontFamily: { fontFamily: 'Courier New' },
          fontSize: { magnitude: 9, unit: 'PT' },
        },
        fields: 'weightedFontFamily,fontSize'
      }
    });

    totalGrupos++;
    grupoStart = null;
    grupoEnd   = null;
  };

  for (const element of content) {
    if (!element.paragraph) {
      flushGrupo();
      continue;
    }

    if (esPárrafoCodigo(element.paragraph, FUENTES_CODIGO)) {
      if (grupoStart === null) grupoStart = element.startIndex;
      grupoEnd = element.endIndex;
    } else {
      flushGrupo();
    }
  }
  flushGrupo();

  if (!requests.length) {
    Logger.log('No se encontraron bloques de código. Fuentes buscadas: ' + FUENTES_CODIGO.join(', '));
    return;
  }

  Docs.Documents.batchUpdate({ requests }, docId);
  Logger.log(`✓ ${totalGrupos} bloque(s) convertido(s) en: ${docData.title}`);
}


// ── Helper ───────────────────────────────────────────────────────────────────

function esPárrafoCodigo(paragraph, fuentesCodigo) {
  if (!paragraph.elements) return false;

  const textoTotal = paragraph.elements
    .map(el => (el.textRun && el.textRun.content) || '')
    .join('')
    .trim();

  if (!textoTotal) return false;

  return paragraph.elements.some(el => {
    if (!el.textRun || !el.textRun.textStyle) return false;
    const familia = el.textRun.textStyle.weightedFontFamily &&
                    el.textRun.textStyle.weightedFontFamily.fontFamily;
    return familia && fuentesCodigo.some(f => familia.includes(f));
  });
}
