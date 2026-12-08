import JSZip from 'jszip';
import { ParsedDocument, WordEditRequest } from '../../types';
import { collectParagraphLeaves, parseDocxBytes } from './docxParser';
import {
  childElements,
  getElementsByLocalName,
  getLocalName,
  parseXml,
  serializeXml,
  setTextContentPreservingSpaces,
} from './xmlDom';

function removeRunIfEmpty(runEl: Element): void {
  const nonRPrChildren = childElements(runEl).filter((el) => getLocalName(el) !== 'rPr');
  const hasContent = nonRPrChildren.some((el) => {
    const name = getLocalName(el);
    if (name === 't') {
      return (el.textContent ?? '').length > 0;
    }
    return true;
  });

  if (!hasContent && runEl.parentNode) {
    runEl.parentNode.removeChild(runEl);
  }
}

/**
 * Replaces a word span `[charStart, charEnd)` inside `word/document.xml` directly,
 * preserving surrounding `<w:rPr>` formatting (bold, italic, fonts, sizes, colors)
 * including when the word is split across multiple `<w:r>` runs.
 */
export async function applyWordEditToDocx(
  parsedDoc: ParsedDocument,
  edit: WordEditRequest
): Promise<ParsedDocument> {
  const paraMeta = parsedDoc.paragraphs[edit.paragraphIndex];
  if (!paraMeta) {
    throw new Error('No se encontró el párrafo a editar en el documento.');
  }

  const zip = await JSZip.loadAsync(parsedDoc.rawBytes);
  const documentFile = zip.file('word/document.xml');
  if (!documentFile) {
    throw new Error('No se encontró word/document.xml al editar el documento.');
  }

  const xmlDoc = parseXml(await documentFile.async('string'));
  const pElements = getElementsByLocalName(xmlDoc, 'p');
  const pEl = pElements[paraMeta.xmlParagraphIndex];
  if (!pEl) {
    throw new Error('No se encontró el nodo XML del párrafo a editar.');
  }

  const leaves = collectParagraphLeaves(pEl);
  const overlapping = leaves.filter(
    (l) => l.kind === 't' && l.textEl && l.charEnd > edit.charStart && l.charStart < edit.charEnd
  );

  if (overlapping.length === 0) {
    return parsedDoc;
  }

  if (overlapping.length === 1) {
    const leaf = overlapping[0];
    const localStart = Math.max(0, edit.charStart - leaf.charStart);
    const localEnd = Math.min(leaf.text.length, edit.charEnd - leaf.charStart);
    const nextText =
      leaf.text.slice(0, localStart) + edit.replacement + leaf.text.slice(localEnd);

    if (nextText.length === 0 && leaf.textEl!.parentNode) {
      leaf.textEl!.parentNode.removeChild(leaf.textEl!);
      removeRunIfEmpty(leaf.runEl);
    } else {
      setTextContentPreservingSpaces(leaf.textEl!, nextText);
    }
  } else {
    // Word spans multiple <w:t> / <w:r> nodes: place the replacement into the first
    // overlapping run (preserving its <w:rPr>) and trim/clean the remaining slices.
    for (let i = 0; i < overlapping.length; i++) {
      const leaf = overlapping[i];
      const textEl = leaf.textEl!;
      const localStart = Math.max(0, edit.charStart - leaf.charStart);
      const localEnd = Math.min(leaf.text.length, edit.charEnd - leaf.charStart);

      if (i === 0) {
        const beforeText = leaf.text.slice(0, localStart);
        const nextText = beforeText + edit.replacement;
        if (nextText.length === 0 && textEl.parentNode) {
          textEl.parentNode.removeChild(textEl);
          removeRunIfEmpty(leaf.runEl);
        } else {
          setTextContentPreservingSpaces(textEl, nextText);
        }
      } else if (i === overlapping.length - 1) {
        const afterText = leaf.text.slice(localEnd);
        if (afterText.length === 0 && textEl.parentNode) {
          textEl.parentNode.removeChild(textEl);
          removeRunIfEmpty(leaf.runEl);
        } else {
          setTextContentPreservingSpaces(textEl, afterText);
        }
      } else {
        if (textEl.parentNode) {
          textEl.parentNode.removeChild(textEl);
          removeRunIfEmpty(leaf.runEl);
        }
      }
    }
  }

  zip.file('word/document.xml', serializeXml(xmlDoc));
  const nextBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return await parseDocxBytes(parsedDoc.fileName, nextBytes);
}
