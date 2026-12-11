import JSZip from 'jszip';
import { DocParagraph, DocRunStyle, DocSegment, ParsedDocument } from '../../types';
import {
  childElements,
  findDirectChild,
  getElementsByLocalName,
  getLocalName,
  getWAttr,
  parseXml,
} from './xmlDom';

export interface ParagraphTextLeaf {
  kind: 't' | 'special';
  text: string;
  charStart: number;
  charEnd: number;
  textEl: Element | null;
  nodeEl: Element;
  runEl: Element;
  style: DocRunStyle;
}

const SKIP_CONTAINER_ELEMENTS = new Set([
  'pPr',
  'rPr',
  'del',
  'moveFrom',
  'instrText',
  'fldChar',
  'commentReference',
  'proofErr',
  'bookmarkStart',
  'bookmarkEnd',
  'commentRangeStart',
  'commentRangeEnd',
  'drawing',
  'pict',
  'object',
  'rubyPr',
  'delText',
  'Fallback',
  'txbxContent',
  'oMath',
  'oMathPara',
  'p',
]);

function isToggleOn(rPr: Element, tagName: string): boolean {
  const el = findDirectChild(rPr, tagName);
  if (!el) return false;
  const val = getWAttr(el, 'val');
  if (val === null) return true;
  const lower = val.toLowerCase();
  return lower !== '0' && lower !== 'false' && lower !== 'off';
}

export function extractRunStyle(runEl: Element): DocRunStyle {
  const rPr = findDirectChild(runEl, 'rPr');
  if (!rPr) {
    return { bold: false, italic: false, underline: false };
  }
  const bold = isToggleOn(rPr, 'b');
  const italic = isToggleOn(rPr, 'i');
  const uEl = findDirectChild(rPr, 'u');
  const uVal = uEl ? (getWAttr(uEl, 'val') ?? 'single').toLowerCase() : 'none';
  const underline = Boolean(uEl && uVal !== 'none' && uVal !== '0' && uVal !== 'false');
  return { bold, italic, underline };
}

/**
 * Traverses a `<w:p>` element and returns an ordered list of text leaves
 * with exact character offsets matching `collectParagraphLeaves(...).map(l => l.text).join('')`.
 * Shared identically by both `docxParser` and `docxExporter` to guarantee 1:1 offset fidelity.
 */
export function collectParagraphLeaves(pEl: Element): ParagraphTextLeaf[] {
  const leaves: ParagraphTextLeaf[] = [];
  let cursor = 0;

  function walkRun(runEl: Element): void {
    const style = extractRunStyle(runEl);
    for (const child of childElements(runEl)) {
      const name = getLocalName(child);
      if (name === 't') {
        const text = child.textContent ?? '';
        if (text.length > 0) {
          leaves.push({
            kind: 't',
            text,
            charStart: cursor,
            charEnd: cursor + text.length,
            textEl: child,
            nodeEl: child,
            runEl,
            style,
          });
          cursor += text.length;
        }
      } else if (name === 'tab') {
        leaves.push({
          kind: 'special',
          text: '\t',
          charStart: cursor,
          charEnd: cursor + 1,
          textEl: null,
          nodeEl: child,
          runEl,
          style,
        });
        cursor += 1;
      } else if (name === 'br' || name === 'cr') {
        leaves.push({
          kind: 'special',
          text: '\n',
          charStart: cursor,
          charEnd: cursor + 1,
          textEl: null,
          nodeEl: child,
          runEl,
          style,
        });
        cursor += 1;
      } else if (name === 'noBreakHyphen') {
        leaves.push({
          kind: 'special',
          text: '-',
          charStart: cursor,
          charEnd: cursor + 1,
          textEl: null,
          nodeEl: child,
          runEl,
          style,
        });
        cursor += 1;
      }
    }
  }

  function walkContainer(node: Element): void {
    for (const child of childElements(node)) {
      const name = getLocalName(child);
      if (SKIP_CONTAINER_ELEMENTS.has(name)) continue;
      if (name === 'r') {
        walkRun(child);
      } else {
        walkContainer(child);
      }
    }
  }

  walkContainer(pEl);
  return leaves;
}

function parseHeadingLevel(pEl: Element): DocParagraph['headingLevel'] {
  const pPr = findDirectChild(pEl, 'pPr');
  if (!pPr) return 0;
  const pStyle = findDirectChild(pPr, 'pStyle');
  const val = pStyle ? getWAttr(pStyle, 'val') : null;
  if (!val) return 0;

  const normalized = val.trim().toLowerCase();
  if (normalized === 'title' || normalized === 'ttulo' || normalized === 'titulo') {
    return 1;
  }
  if (normalized === 'subtitle' || normalized === 'subtitulo' || normalized === 'subttulo') {
    return 2;
  }
  const match = normalized.match(/^(?:heading|ttulo|titulo|encabezado|nivel)\s*([1-6])$/);
  if (match) {
    return Number(match[1]) as DocParagraph['headingLevel'];
  }
  if (/^[1-6]$/.test(normalized)) {
    return Number(normalized) as DocParagraph['headingLevel'];
  }
  return 0;
}

function parseAlignment(pEl: Element): DocParagraph['alignment'] {
  const pPr = findDirectChild(pEl, 'pPr');
  if (!pPr) return 'left';
  const jc = findDirectChild(pPr, 'jc');
  const val = jc ? getWAttr(jc, 'val')?.toLowerCase() : null;
  if (val === 'center') return 'center';
  if (val === 'right' || val === 'end') return 'right';
  if (val === 'both' || val === 'distribute') return 'justify';
  return 'left';
}

function mergeAdjacentSegments(leaves: ParagraphTextLeaf[]): DocSegment[] {
  const segments: DocSegment[] = [];
  for (const leaf of leaves) {
    const prev = segments[segments.length - 1];
    if (
      prev &&
      prev.style.bold === leaf.style.bold &&
      prev.style.italic === leaf.style.italic &&
      prev.style.underline === leaf.style.underline
    ) {
      prev.text += leaf.text;
      prev.charEnd = leaf.charEnd;
    } else {
      segments.push({
        text: leaf.text,
        charStart: leaf.charStart,
        charEnd: leaf.charEnd,
        style: { ...leaf.style },
      });
    }
  }
  return segments;
}

export async function parseDocxBytes(
  fileName: string,
  bytes: Uint8Array
): Promise<ParsedDocument> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    throw new Error('No se pudo abrir el archivo. Asegúrate de que es un .docx válido.');
  }

  const documentFile = zip.file('word/document.xml');
  if (!documentFile) {
    throw new Error(
      'El archivo no contiene word/document.xml. Verifica que sea un documento de Microsoft Word (.docx).'
    );
  }

  const documentXml = await documentFile.async('string');
  const xmlDoc = parseXml(documentXml);
  const pElements = getElementsByLocalName(xmlDoc, 'p');

  const paragraphs: DocParagraph[] = [];
  let totalWords = 0;

  for (let xmlIdx = 0; xmlIdx < pElements.length; xmlIdx++) {
    const pEl = pElements[xmlIdx];
    const leaves = collectParagraphLeaves(pEl);
    const text = leaves.map((l) => l.text).join('');
    const segments = mergeAdjacentSegments(leaves);

    const wordsInPara = text.match(/\p{L}+(?:['’-]\p{L}+)*/gu);
    if (wordsInPara) {
      totalWords += wordsInPara.length;
    }

    paragraphs.push({
      index: paragraphs.length,
      xmlParagraphIndex: xmlIdx,
      text,
      headingLevel: parseHeadingLevel(pEl),
      alignment: parseAlignment(pEl),
      segments,
    });
  }

  return {
    fileName,
    rawBytes: bytes,
    paragraphs,
    totalWords,
  };
}
