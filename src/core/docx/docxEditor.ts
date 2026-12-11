import JSZip from 'jszip';
import {
  ParagraphTextEditRequest,
  ParsedDocument,
  WordEditRequest,
} from '../../types';
import {
  collectParagraphLeaves,
  ParagraphTextLeaf,
  parseDocxBytes,
} from './docxParser';
import { computeTextPatches, TextPatch } from './textDiff';
import {
  childElements,
  createWElement,
  findDirectChild,
  getElementsByLocalName,
  getLocalName,
  getWAttr,
  isElement,
  parseXml,
  serializeXml,
  setTextContentPreservingSpaces,
} from './xmlDom';

const CLOSING_PUNCT_REGEX = /^[,.;:!?…)\]}»”’]$/;
const OPENING_PUNCT_REGEX = /^[(\[{«“‘¡¿]$/;

function isHorizontalSpace(ch: string | undefined): boolean {
  return ch === ' ' || ch === '\u00A0';
}

/**
 * Computes the character span `[start, end)` to remove when deleting a word at
 * `[charStart, charEnd)` so double spaces and orphan spaces adjacent to punctuation
 * are cleaned up automatically.
 */
export function computeSmartWordDeletionSpan(
  text: string,
  charStart: number,
  charEnd: number
): { start: number; end: number } {
  const safeStart = Math.max(0, Math.min(charStart, text.length));
  const safeEnd = Math.max(safeStart, Math.min(charEnd, text.length));

  let wsStart = safeStart;
  while (wsStart > 0 && isHorizontalSpace(text[wsStart - 1])) {
    wsStart--;
  }

  let wsEnd = safeEnd;
  while (wsEnd < text.length && isHorizontalSpace(text[wsEnd])) {
    wsEnd++;
  }

  const charBefore = wsStart > 0 ? text[wsStart - 1] : '';
  const charAfter = wsEnd < text.length ? text[wsEnd] : '';

  if (wsStart === 0 || charBefore === '\n' || charBefore === '\t') {
    return { start: wsStart, end: wsEnd };
  }
  if (wsEnd === text.length || charAfter === '\n' || charAfter === '\t') {
    return { start: wsStart, end: wsEnd };
  }
  if (CLOSING_PUNCT_REGEX.test(charAfter)) {
    return { start: wsStart, end: wsEnd };
  }
  if (OPENING_PUNCT_REGEX.test(charBefore)) {
    return { start: wsStart, end: wsEnd };
  }
  if (wsStart < safeStart) {
    // Keep one space before the deleted word (preserving its run formatting)
    return { start: wsStart + 1, end: wsEnd };
  }
  if (wsEnd > safeEnd) {
    return { start: wsStart, end: wsEnd - 1 };
  }
  return { start: safeStart, end: safeEnd };
}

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

function copyAttributes(source: Element, target: Element): void {
  if (!source.attributes) return;
  for (let i = 0; i < source.attributes.length; i++) {
    const attr = source.attributes[i];
    if (!attr || attr.name === 'xmlns' || attr.name.startsWith('xmlns:')) continue;
    if (attr.namespaceURI) {
      target.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
    } else {
      target.setAttribute(attr.name, attr.value);
    }
  }
}

function insertPureTextAtOffset(
  xmlDoc: Document,
  pEl: Element,
  leaves: ParagraphTextLeaf[],
  offset: number,
  text: string
): void {
  if (text.length === 0) return;

  const textLeaves = leaves.filter((l) => l.kind === 't' && l.textEl);
  let targetLeaf = textLeaves.find((l) => l.charStart < offset && offset <= l.charEnd);
  if (!targetLeaf && offset === 0) {
    targetLeaf = textLeaves[0];
  }
  if (!targetLeaf) {
    // Prefer the closest preceding <w:t> leaf so typing inherits prior run styling
    for (let i = textLeaves.length - 1; i >= 0; i--) {
      if (textLeaves[i].charEnd <= offset) {
        targetLeaf = textLeaves[i];
        break;
      }
    }
  }
  if (!targetLeaf && textLeaves.length > 0) {
    targetLeaf = textLeaves[0];
  }

  if (targetLeaf && targetLeaf.textEl) {
    const localPos = Math.max(0, Math.min(targetLeaf.text.length, offset - targetLeaf.charStart));
    const nextText =
      targetLeaf.text.slice(0, localPos) + text + targetLeaf.text.slice(localPos);
    setTextContentPreservingSpaces(targetLeaf.textEl, nextText);
    return;
  }

  // Empty paragraph (or paragraph without <w:t>): create a fresh <w:r><w:t> right after <w:pPr>
  const newRun = createWElement(xmlDoc, 'r');
  const tEl = createWElement(xmlDoc, 't');
  setTextContentPreservingSpaces(tEl, text);
  newRun.appendChild(tEl);

  const pPr = findDirectChild(pEl, 'pPr');
  if (pPr && pPr.nextSibling) {
    pEl.insertBefore(newRun, pPr.nextSibling);
  } else {
    pEl.appendChild(newRun);
  }
}

function applyPatchToParagraphElement(
  xmlDoc: Document,
  pEl: Element,
  patch: TextPatch
): void {
  const leaves = collectParagraphLeaves(pEl);

  if (patch.start === patch.end) {
    insertPureTextAtOffset(xmlDoc, pEl, leaves, patch.start, patch.replacement);
    return;
  }

  const overlapping = leaves.filter(
    (l) => l.charEnd > patch.start && l.charStart < patch.end
  );
  if (overlapping.length === 0) {
    if (patch.replacement.length > 0) {
      insertPureTextAtOffset(xmlDoc, pEl, leaves, patch.start, patch.replacement);
    }
    return;
  }

  const overlappingTextLeaves = overlapping.filter((l) => l.kind === 't' && l.textEl);
  const overlappingSpecialLeaves = overlapping.filter((l) => l.kind === 'special');

  for (const special of overlappingSpecialLeaves) {
    if (special.nodeEl.parentNode) {
      special.nodeEl.parentNode.removeChild(special.nodeEl);
      removeRunIfEmpty(special.runEl);
    }
  }

  if (overlappingTextLeaves.length === 0) {
    if (patch.replacement.length > 0) {
      insertPureTextAtOffset(
        xmlDoc,
        pEl,
        collectParagraphLeaves(pEl),
        patch.start,
        patch.replacement
      );
    }
    return;
  }

  if (overlappingTextLeaves.length === 1) {
    const leaf = overlappingTextLeaves[0];
    const localStart = Math.max(0, patch.start - leaf.charStart);
    const localEnd = Math.min(leaf.text.length, patch.end - leaf.charStart);
    const nextText =
      leaf.text.slice(0, localStart) + patch.replacement + leaf.text.slice(localEnd);

    if (nextText.length === 0 && leaf.textEl!.parentNode) {
      leaf.textEl!.parentNode.removeChild(leaf.textEl!);
      removeRunIfEmpty(leaf.runEl);
    } else {
      setTextContentPreservingSpaces(leaf.textEl!, nextText);
    }
    return;
  }

  for (let i = 0; i < overlappingTextLeaves.length; i++) {
    const leaf = overlappingTextLeaves[i];
    const textEl = leaf.textEl!;
    const localStart = Math.max(0, patch.start - leaf.charStart);
    const localEnd = Math.min(leaf.text.length, patch.end - leaf.charStart);

    if (i === 0) {
      const beforeText = leaf.text.slice(0, localStart);
      const nextText = beforeText + patch.replacement;
      if (nextText.length === 0 && textEl.parentNode) {
        textEl.parentNode.removeChild(textEl);
        removeRunIfEmpty(leaf.runEl);
      } else {
        setTextContentPreservingSpaces(textEl, nextText);
      }
    } else if (i === overlappingTextLeaves.length - 1) {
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

function applyTextDiffToParagraphElement(
  xmlDoc: Document,
  pEl: Element,
  oldText: string,
  newText: string
): boolean {
  const patches = computeTextPatches(oldText, newText);
  if (patches.length === 0) return false;
  // Apply right-to-left so earlier offsets stay valid for every patch
  for (let i = patches.length - 1; i >= 0; i--) {
    applyPatchToParagraphElement(xmlDoc, pEl, patches[i]);
  }
  return true;
}

/**
 * Replaces or deletes a word span `[charStart, charEnd)` inside `word/document.xml` directly,
 * preserving surrounding `<w:rPr>` formatting (bold, italic, fonts, sizes, colors)
 * including when the word is split across multiple `<w:r>` runs.
 * When `replacement === ''` (and `cleanupSpacing !== false`), cleans up double spaces
 * and orphan spaces near punctuation automatically.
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

  const shouldCleanSpacing = edit.replacement === '' && edit.cleanupSpacing !== false;
  const span = shouldCleanSpacing
    ? computeSmartWordDeletionSpan(paraMeta.text, edit.charStart, edit.charEnd)
    : { start: edit.charStart, end: edit.charEnd };

  applyPatchToParagraphElement(xmlDoc, pEl, {
    start: span.start,
    end: span.end,
    replacement: edit.replacement,
  });

  zip.file('word/document.xml', serializeXml(xmlDoc));
  const nextBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return await parseDocxBytes(parsedDoc.fileName, nextBytes);
}

/**
 * Applies a direct text edit on a single paragraph using minimal token/character diff patches
 * so untouched `<w:r>` runs preserve 100% of their original formatting.
 */
export async function applyParagraphTextEditToDocx(
  parsedDoc: ParsedDocument,
  edit: ParagraphTextEditRequest
): Promise<ParsedDocument> {
  return await applyMultipleParagraphEditsToDocx(parsedDoc, [edit]);
}

/**
 * Applies minimal diff patches across one or more paragraphs in a single `.docx` write cycle.
 */
export async function applyMultipleParagraphEditsToDocx(
  parsedDoc: ParsedDocument,
  edits: ParagraphTextEditRequest[]
): Promise<ParsedDocument> {
  const effectiveEdits = edits.filter((e) => {
    const para = parsedDoc.paragraphs[e.paragraphIndex];
    return para && para.text !== e.newText;
  });
  if (effectiveEdits.length === 0) {
    return parsedDoc;
  }

  const zip = await JSZip.loadAsync(parsedDoc.rawBytes);
  const documentFile = zip.file('word/document.xml');
  if (!documentFile) {
    throw new Error('No se encontró word/document.xml al guardar los cambios.');
  }

  const xmlDoc = parseXml(await documentFile.async('string'));
  const pElements = getElementsByLocalName(xmlDoc, 'p');
  let changed = false;

  for (const edit of effectiveEdits) {
    const paraMeta = parsedDoc.paragraphs[edit.paragraphIndex];
    if (!paraMeta) continue;
    const pEl = pElements[paraMeta.xmlParagraphIndex];
    if (!pEl) continue;

    const currentText = collectParagraphLeaves(pEl)
      .map((l) => l.text)
      .join('');
    if (applyTextDiffToParagraphElement(xmlDoc, pEl, currentText, edit.newText)) {
      changed = true;
    }
  }

  if (!changed) {
    return parsedDoc;
  }

  zip.file('word/document.xml', serializeXml(xmlDoc));
  const nextBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return await parseDocxBytes(parsedDoc.fileName, nextBytes);
}

function splitRunAtLeafOffset(
  xmlDoc: Document,
  leaf: ParagraphTextLeaf,
  localOffset: number
): void {
  const runEl = leaf.runEl;
  const textEl = leaf.textEl;
  const parent = runEl.parentNode;
  if (!textEl || !parent) return;

  const beforeText = leaf.text.slice(0, localOffset);
  const afterText = leaf.text.slice(localOffset);
  if (!beforeText || !afterText) return;

  const rPrTemplate = findDirectChild(runEl, 'rPr');
  const makeRunShell = (): Element => {
    const r = createWElement(xmlDoc, 'r');
    copyAttributes(runEl, r);
    if (rPrTemplate) {
      r.appendChild(rPrTemplate.cloneNode(true));
    }
    return r;
  };

  const runChildren = childElements(runEl).filter((el) => getLocalName(el) !== 'rPr');
  const beforeChildren: Element[] = [];
  const afterChildren: Element[] = [];
  let seenTextEl = false;
  for (const ch of runChildren) {
    if (ch === textEl) {
      seenTextEl = true;
    } else if (!seenTextEl) {
      beforeChildren.push(ch);
    } else {
      afterChildren.push(ch);
    }
  }

  const beforeRun = makeRunShell();
  for (const ch of beforeChildren) beforeRun.appendChild(ch.cloneNode(true));
  const beforeT = createWElement(xmlDoc, 't');
  setTextContentPreservingSpaces(beforeT, beforeText);
  beforeRun.appendChild(beforeT);

  const afterRun = makeRunShell();
  const afterT = createWElement(xmlDoc, 't');
  setTextContentPreservingSpaces(afterT, afterText);
  afterRun.appendChild(afterT);
  for (const ch of afterChildren) afterRun.appendChild(ch.cloneNode(true));

  parent.insertBefore(beforeRun, runEl);
  parent.insertBefore(afterRun, runEl);
  parent.removeChild(runEl);
}

function createClonedParagraphWithPPr(
  xmlDoc: Document,
  sourcePEl: Element,
  options: { moveSectPrToNew: boolean; stripHeadingStyle: boolean }
): Element {
  const newPEl = createWElement(xmlDoc, 'p');
  const sourcePPr = findDirectChild(sourcePEl, 'pPr');
  if (!sourcePPr) {
    return newPEl;
  }

  const clonedPPr = sourcePPr.cloneNode(true) as Element;
  if (options.stripHeadingStyle) {
    const pStyle = findDirectChild(clonedPPr, 'pStyle');
    if (pStyle && pStyle.parentNode) {
      pStyle.parentNode.removeChild(pStyle);
    }
  }

  const sourceSectPr = findDirectChild(sourcePPr, 'sectPr');
  const clonedSectPr = findDirectChild(clonedPPr, 'sectPr');
  if (options.moveSectPrToNew) {
    if (sourceSectPr && sourceSectPr.parentNode) {
      sourceSectPr.parentNode.removeChild(sourceSectPr);
    }
  } else if (clonedSectPr && clonedSectPr.parentNode) {
    clonedSectPr.parentNode.removeChild(clonedSectPr);
  }

  if (childElements(clonedPPr).length > 0) {
    newPEl.appendChild(clonedPPr);
  }
  return newPEl;
}

function findDirectChildUnderParagraph(pEl: Element, node: Element): Element | null {
  let curr: Node | null = node;
  while (curr && curr.parentNode !== pEl) {
    curr = curr.parentNode;
  }
  return curr && isElement(curr) ? curr : null;
}

/**
 * Splits a `<w:p>` element at `splitOffset` into two paragraphs inside `word/document.xml`,
 * optionally committing `pendingNewText` first in the same atomic transaction.
 */
export async function splitParagraphInDocx(
  parsedDoc: ParsedDocument,
  paragraphIndex: number,
  splitOffset: number,
  pendingNewText?: string
): Promise<ParsedDocument> {
  const paraMeta = parsedDoc.paragraphs[paragraphIndex];
  if (!paraMeta) {
    throw new Error('No se encontró el párrafo que se desea dividir.');
  }

  const zip = await JSZip.loadAsync(parsedDoc.rawBytes);
  const documentFile = zip.file('word/document.xml');
  if (!documentFile) {
    throw new Error('No se encontró word/document.xml al dividir el párrafo.');
  }

  const xmlDoc = parseXml(await documentFile.async('string'));
  const pElements = getElementsByLocalName(xmlDoc, 'p');
  const pEl = pElements[paraMeta.xmlParagraphIndex];
  if (!pEl || !pEl.parentNode) {
    throw new Error('No se encontró el nodo XML del párrafo a dividir.');
  }

  if (pendingNewText !== undefined) {
    const currentText = collectParagraphLeaves(pEl)
      .map((l) => l.text)
      .join('');
    applyTextDiffToParagraphElement(xmlDoc, pEl, currentText, pendingNewText);
  }

  const leavesBeforeSplit = collectParagraphLeaves(pEl);
  const fullText = leavesBeforeSplit.map((l) => l.text).join('');
  const safeOffset = Math.max(0, Math.min(splitOffset, fullText.length));

  if (safeOffset === 0) {
    const leadingEmptyP = createClonedParagraphWithPPr(xmlDoc, pEl, {
      moveSectPrToNew: false,
      stripHeadingStyle: false,
    });
    pEl.parentNode.insertBefore(leadingEmptyP, pEl);
  } else if (safeOffset === fullText.length) {
    const trailingEmptyP = createClonedParagraphWithPPr(xmlDoc, pEl, {
      moveSectPrToNew: true,
      stripHeadingStyle: paraMeta.headingLevel > 0,
    });
    pEl.parentNode.insertBefore(trailingEmptyP, pEl.nextSibling);
  } else {
    const midLeaf = leavesBeforeSplit.find(
      (l) => l.kind === 't' && l.textEl && l.charStart < safeOffset && safeOffset < l.charEnd
    );
    if (midLeaf) {
      splitRunAtLeafOffset(xmlDoc, midLeaf, safeOffset - midLeaf.charStart);
    }

    const leavesAfterRunSplit = collectParagraphLeaves(pEl);
    const firstRightLeaf = leavesAfterRunSplit.find((l) => l.charStart >= safeOffset);
    const newPEl = createClonedParagraphWithPPr(xmlDoc, pEl, {
      moveSectPrToNew: true,
      stripHeadingStyle: false,
    });

    if (firstRightLeaf) {
      const splitDirectChild = findDirectChildUnderParagraph(pEl, firstRightLeaf.runEl);
      if (splitDirectChild) {
        let firstNodeToMove: Node = splitDirectChild;

        // If the first right leaf sits inside a wrapper container (e.g. <w:hyperlink> or <w:ins>)
        // that also contains earlier content, split the wrapper at `firstRightLeaf.runEl`.
        if (getLocalName(splitDirectChild) !== 'r') {
          const splitSubNode = (() => {
            let cur: Node | null = firstRightLeaf.runEl;
            while (cur && cur.parentNode !== splitDirectChild) {
              cur = cur.parentNode;
            }
            return cur;
          })();
          if (splitSubNode && splitSubNode.previousSibling) {
            const clonedWrapper = splitDirectChild.cloneNode(false) as Element;
            let cursor: Node | null = splitSubNode;
            while (cursor) {
              const next: Node | null = cursor.nextSibling;
              clonedWrapper.appendChild(cursor);
              cursor = next;
            }
            pEl.insertBefore(clonedWrapper, splitDirectChild.nextSibling);
            firstNodeToMove = clonedWrapper;
          }
        }

        // Keep an immediately preceding <w:commentRangeStart> attached to its run if it starts at the moved node
        const prevSib = firstNodeToMove.previousSibling;
        if (prevSib && isElement(prevSib) && getLocalName(prevSib) === 'commentRangeStart') {
          const commentId = getWAttr(prevSib, 'id');
          if (commentId !== null) {
            let hasEndInMovedTail = false;
            let scan: Node | null = firstNodeToMove;
            while (scan) {
              if (
                isElement(scan) &&
                getLocalName(scan) === 'commentRangeEnd' &&
                getWAttr(scan, 'id') === commentId
              ) {
                hasEndInMovedTail = true;
                break;
              }
              scan = scan.nextSibling;
            }
            if (hasEndInMovedTail) {
              firstNodeToMove = prevSib;
            }
          }
        }

        let moveCursor: Node | null = firstNodeToMove;
        while (moveCursor) {
          const next: Node | null = moveCursor.nextSibling;
          newPEl.appendChild(moveCursor);
          moveCursor = next;
        }
      }
    }

    pEl.parentNode.insertBefore(newPEl, pEl.nextSibling);
  }

  zip.file('word/document.xml', serializeXml(xmlDoc));
  const nextBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return await parseDocxBytes(parsedDoc.fileName, nextBytes);
}

/**
 * Merges `paragraphIndex` into `paragraphIndex - 1` (like pressing Backspace at offset 0),
 * preserving runs, formatting, and `<w:sectPr>` while refusing to cross table cell boundaries.
 */
export async function mergeParagraphWithPreviousInDocx(
  parsedDoc: ParsedDocument,
  paragraphIndex: number,
  pendingCurrentText?: string,
  pendingPrevText?: string
): Promise<{ doc: ParsedDocument; mergedOffset: number; merged: boolean }> {
  if (paragraphIndex <= 0) {
    return { doc: parsedDoc, mergedOffset: 0, merged: false };
  }

  const prevMeta = parsedDoc.paragraphs[paragraphIndex - 1];
  const currMeta = parsedDoc.paragraphs[paragraphIndex];
  if (!prevMeta || !currMeta) {
    return { doc: parsedDoc, mergedOffset: 0, merged: false };
  }

  const zip = await JSZip.loadAsync(parsedDoc.rawBytes);
  const documentFile = zip.file('word/document.xml');
  if (!documentFile) {
    throw new Error('No se encontró word/document.xml al unir párrafos.');
  }

  const xmlDoc = parseXml(await documentFile.async('string'));
  const pElements = getElementsByLocalName(xmlDoc, 'p');
  const prevPEl = pElements[prevMeta.xmlParagraphIndex];
  const currPEl = pElements[currMeta.xmlParagraphIndex];

  if (!prevPEl || !currPEl || prevPEl.parentNode !== currPEl.parentNode) {
    return { doc: parsedDoc, mergedOffset: 0, merged: false };
  }

  if (pendingPrevText !== undefined) {
    const prevActual = collectParagraphLeaves(prevPEl)
      .map((l) => l.text)
      .join('');
    applyTextDiffToParagraphElement(xmlDoc, prevPEl, prevActual, pendingPrevText);
  }
  if (pendingCurrentText !== undefined) {
    const currActual = collectParagraphLeaves(currPEl)
      .map((l) => l.text)
      .join('');
    applyTextDiffToParagraphElement(xmlDoc, currPEl, currActual, pendingCurrentText);
  }

  const mergedOffset = collectParagraphLeaves(prevPEl)
    .map((l) => l.text)
    .join('').length;

  // Preserve trailing <w:sectPr> if currPEl held it
  const currPPr = findDirectChild(currPEl, 'pPr');
  const currSectPr = currPPr ? findDirectChild(currPPr, 'sectPr') : null;
  if (currSectPr) {
    let prevPPr = findDirectChild(prevPEl, 'pPr');
    if (!prevPPr) {
      prevPPr = createWElement(xmlDoc, 'pPr');
      prevPEl.insertBefore(prevPPr, prevPEl.firstChild);
    }
    prevPPr.appendChild(currSectPr);
  }

  const toMove: Node[] = [];
  for (let i = 0; i < currPEl.childNodes.length; i++) {
    const ch = currPEl.childNodes[i];
    if (isElement(ch) && getLocalName(ch) === 'pPr') continue;
    toMove.push(ch);
  }
  for (const node of toMove) {
    prevPEl.appendChild(node);
  }

  if (currPEl.parentNode) {
    currPEl.parentNode.removeChild(currPEl);
  }

  zip.file('word/document.xml', serializeXml(xmlDoc));
  const nextBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const nextDoc = await parseDocxBytes(parsedDoc.fileName, nextBytes);
  return { doc: nextDoc, mergedOffset, merged: true };
}
