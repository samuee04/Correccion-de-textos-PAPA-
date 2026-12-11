import JSZip from 'jszip';
import {
  ExportOptions,
  Occurrence,
  PALETTE,
  ParsedDocument,
  RepetitionGroup,
} from '../../types';
import { collectParagraphLeaves, ParagraphTextLeaf } from './docxParser';
import {
  childElements,
  COMMENTS_CONTENT_TYPE,
  COMMENTS_REL_TYPE,
  createWElement,
  CT_NS,
  findDirectChild,
  findDirectChildren,
  getElementsByLocalName,
  getLocalName,
  getWAttr,
  parseXml,
  RELS_NS,
  serializeXml,
  setTextContentPreservingSpaces,
  setWAttr,
  W_NS,
} from './xmlDom';

/**
 * Exact OOXML CT_RPr element order so Word opens modified files without repair prompts.
 */
const RPR_ORDER = [
  'rStyle',
  'rFonts',
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'color',
  'spacing',
  'w',
  'kern',
  'position',
  'sz',
  'szCs',
  'highlight',
  'u',
  'effect',
  'bdr',
  'shd',
  'fitText',
  'vertAlign',
  'rtl',
  'cs',
  'em',
  'lang',
  'eastAsianLayout',
  'specVanish',
  'oMath',
  'rPrChange',
];

function insertInRPrOrder(rPr: Element, newChild: Element): void {
  const newName = getLocalName(newChild);
  const targetIdx = RPR_ORDER.indexOf(newName);
  if (targetIdx === -1) {
    rPr.appendChild(newChild);
    return;
  }

  for (const existing of childElements(rPr)) {
    const rawIdx = RPR_ORDER.indexOf(getLocalName(existing));
    // Extension elements (e.g. w14:ligatures) sit after standard CT_RPr children
    const existingIdx = rawIdx === -1 ? Number.POSITIVE_INFINITY : rawIdx;
    if (existingIdx > targetIdx) {
      rPr.insertBefore(newChild, existing);
      return;
    }
  }
  rPr.appendChild(newChild);
}

function applyHighlightToRun(
  doc: Document,
  runEl: Element,
  colorIndex: number,
  options: ExportOptions
): void {
  if (!options.includeHighlights) return;
  const paletteColor = PALETTE[colorIndex % PALETTE.length];

  let rPr = findDirectChild(runEl, 'rPr');
  if (!rPr) {
    rPr = createWElement(doc, 'rPr');
    runEl.insertBefore(rPr, runEl.firstChild);
  }

  // Always strip both prior <w:highlight> and <w:shd> because OOXML §17.3.2.15
  // specifies that <w:highlight> (even w:val="none") supersedes <w:shd>.
  for (const prevHighlight of findDirectChildren(rPr, 'highlight')) {
    rPr.removeChild(prevHighlight);
  }
  for (const prevShd of findDirectChildren(rPr, 'shd')) {
    rPr.removeChild(prevShd);
  }

  if (options.highlightStyle === 'highlight') {
    const hl = createWElement(doc, 'highlight');
    setWAttr(hl, 'val', paletteColor.wordHighlight);
    insertInRPrOrder(rPr, hl);
  } else {
    const shd = createWElement(doc, 'shd');
    setWAttr(shd, 'val', 'clear');
    setWAttr(shd, 'color', 'auto');
    setWAttr(shd, 'fill', paletteColor.wordShdFill);
    insertInRPrOrder(rPr, shd);

    // Reinforce visibility with a group-colored underline so even the comment-anchored
    // occurrence remains unmistakably color-coded when Word renders comment tints.
    const existingUnderline = findDirectChild(rPr, 'u');
    if (existingUnderline) {
      setWAttr(existingUnderline, 'color', paletteColor.wordUnderlineColor);
    } else {
      const uEl = createWElement(doc, 'u');
      setWAttr(uEl, 'val', 'thick');
      setWAttr(uEl, 'color', paletteColor.wordUnderlineColor);
      insertInRPrOrder(rPr, uEl);
    }
  }
}

function createGroupSuperscriptRun(
  doc: Document,
  sourceRun: Element,
  groupOrder: number,
  colorIndex: number
): Element {
  const paletteColor = PALETTE[colorIndex % PALETTE.length];
  const supRun = createWElement(doc, 'r');
  copyElementAttributes(sourceRun, supRun);

  const supRPr = createWElement(doc, 'rPr');
  const sourceRPr = findDirectChild(sourceRun, 'rPr');
  if (sourceRPr) {
    const sourceFonts = findDirectChild(sourceRPr, 'rFonts');
    if (sourceFonts) {
      supRPr.appendChild(sourceFonts.cloneNode(true));
    }
  }

  const colorEl = createWElement(doc, 'color');
  setWAttr(colorEl, 'val', paletteColor.wordUnderlineColor);
  insertInRPrOrder(supRPr, colorEl);

  const vertAlignEl = createWElement(doc, 'vertAlign');
  setWAttr(vertAlignEl, 'val', 'superscript');
  insertInRPrOrder(supRPr, vertAlignEl);

  supRun.appendChild(supRPr);

  const tEl = createWElement(doc, 't');
  tEl.textContent = String(groupOrder);
  supRun.appendChild(tEl);
  return supRun;
}

function copyElementAttributes(source: Element, target: Element): void {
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

function cloneRunWithSingleText(doc: Document, sourceRun: Element, text: string): Element {
  const newRun = createWElement(doc, 'r');
  copyElementAttributes(sourceRun, newRun);
  const sourceRPr = findDirectChild(sourceRun, 'rPr');
  if (sourceRPr) {
    newRun.appendChild(sourceRPr.cloneNode(true));
  }
  const tEl = createWElement(doc, 't');
  setTextContentPreservingSpaces(tEl, text);
  newRun.appendChild(tEl);
  return newRun;
}

/**
 * Splits a `<w:t>` leaf's parent `<w:r>` so the `[localStart, localEnd)` slice
 * sits in its own `<w:r>` node(s), preserving `<w:rPr>` and surrounding siblings.
 * Returns the newly created (or isolated) target `<w:r>` element.
 */
function isolateLeafSliceInRun(
  doc: Document,
  leaf: ParagraphTextLeaf,
  localStart: number,
  localEnd: number
): Element {
  const runEl = leaf.runEl;
  const textEl = leaf.textEl;
  const parent = runEl.parentNode;
  if (!textEl || !parent) {
    return runEl;
  }

  const fullText = leaf.text;
  const beforeText = fullText.slice(0, localStart);
  const targetText = fullText.slice(localStart, localEnd);
  const afterText = fullText.slice(localEnd);

  // Check if runEl has any non-rPr children other than this single textEl
  const runChildren = childElements(runEl).filter((el) => getLocalName(el) !== 'rPr');
  const isSimpleSingleTextRun = runChildren.length === 1 && runChildren[0] === textEl;

  if (isSimpleSingleTextRun) {
    if (!beforeText && !afterText) {
      return runEl;
    }

    const fragmentRuns: Element[] = [];
    if (beforeText) {
      fragmentRuns.push(cloneRunWithSingleText(doc, runEl, beforeText));
    }
    const targetRun = cloneRunWithSingleText(doc, runEl, targetText);
    fragmentRuns.push(targetRun);
    if (afterText) {
      fragmentRuns.push(cloneRunWithSingleText(doc, runEl, afterText));
    }

    for (const r of fragmentRuns) {
      parent.insertBefore(r, runEl);
    }
    parent.removeChild(runEl);
    return targetRun;
  }

  // Complex run (e.g. contains <w:br/> or multiple <w:t> inside the same <w:r>):
  // Split the run children cleanly into beforeRun / targetRun / afterRun around textEl
  const beforeChildren: Element[] = [];
  const afterChildren: Element[] = [];
  let seenTextEl = false;
  for (const child of runChildren) {
    if (child === textEl) {
      seenTextEl = true;
    } else if (!seenTextEl) {
      beforeChildren.push(child);
    } else {
      afterChildren.push(child);
    }
  }

  const rPrTemplate = findDirectChild(runEl, 'rPr');
  const makeRunShell = (): Element => {
    const r = createWElement(doc, 'r');
    copyElementAttributes(runEl, r);
    if (rPrTemplate) r.appendChild(rPrTemplate.cloneNode(true));
    return r;
  };

  if (beforeChildren.length > 0 || beforeText) {
    const beforeRun = makeRunShell();
    for (const ch of beforeChildren) beforeRun.appendChild(ch.cloneNode(true));
    if (beforeText) {
      const t = createWElement(doc, 't');
      setTextContentPreservingSpaces(t, beforeText);
      beforeRun.appendChild(t);
    }
    parent.insertBefore(beforeRun, runEl);
  }

  const targetRun = cloneRunWithSingleText(doc, runEl, targetText);
  parent.insertBefore(targetRun, runEl);

  if (afterText || afterChildren.length > 0) {
    const afterRun = makeRunShell();
    if (afterText) {
      const t = createWElement(doc, 't');
      setTextContentPreservingSpaces(t, afterText);
      afterRun.appendChild(t);
    }
    for (const ch of afterChildren) afterRun.appendChild(ch.cloneNode(true));
    parent.insertBefore(afterRun, runEl);
  }

  parent.removeChild(runEl);
  return targetRun;
}

interface PendingComment {
  id: number;
  author: string;
  initials: string;
  text: string;
}

function buildCommentAuthor(group: RepetitionGroup): string {
  const count = group.occurrences.length;
  if (group.matchKind === 'root') {
    return `«${group.key}-» (×${count})`;
  }
  return `«${group.displayLabel}» (×${count})`;
}

function buildCommentInitials(groupOrder: number): string {
  return `G${groupOrder}`;
}

function computeWordPositionInParagraph(paragraphText: string, charStart: number): number {
  const prefix = paragraphText.slice(0, charStart);
  const priorWords = prefix.match(/\p{L}+(?:['’-]\p{L}+)*/gu);
  return (priorWords ? priorWords.length : 0) + 1;
}

function buildCommentText(group: RepetitionGroup, parsedDoc: ParsedDocument): string {
  return group.occurrences
    .map((occ) => {
      const paraText = parsedDoc.paragraphs[occ.paragraphIndex]?.text ?? '';
      const wordPos = computeWordPositionInParagraph(paraText, occ.charStart);
      return `${occ.surface} (Párrafo ${occ.paragraphIndex + 1}, pal. ${wordPos})`;
    })
    .join(' · ');
}

function ensureCommentsDocument(
  existingXml: string | null
): { doc: Document; root: Element; nextId: number } {
  if (existingXml) {
    const doc = parseXml(existingXml);
    const root = doc.documentElement;
    const existingComments = getElementsByLocalName(doc, 'comment');
    let maxId = -1;
    for (const c of existingComments) {
      const idStr = getWAttr(c, 'id');
      if (idStr !== null) {
        const parsed = Number(idStr);
        if (Number.isFinite(parsed) && parsed > maxId) {
          maxId = parsed;
        }
      }
    }
    return { doc, root, nextId: maxId + 1 };
  }

  const skeleton =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:comments xmlns:w="${W_NS}"></w:comments>`;
  const doc = parseXml(skeleton);
  return { doc, root: doc.documentElement, nextId: 0 };
}

function appendCommentNode(doc: Document, root: Element, comment: PendingComment): void {
  const commentEl = createWElement(doc, 'comment');
  setWAttr(commentEl, 'id', String(comment.id));
  setWAttr(commentEl, 'author', comment.author);
  setWAttr(commentEl, 'initials', comment.initials);
  setWAttr(commentEl, 'date', new Date().toISOString().replace(/\.\d{3}Z$/, 'Z'));

  const lines = comment.text.split('\n');
  for (const line of lines) {
    const pEl = createWElement(doc, 'p');
    const rEl = createWElement(doc, 'r');
    const tEl = createWElement(doc, 't');
    setTextContentPreservingSpaces(tEl, line);
    rEl.appendChild(tEl);
    pEl.appendChild(rEl);
    commentEl.appendChild(pEl);
  }
  root.appendChild(commentEl);
}

async function ensureContentTypesForComments(zip: JSZip): Promise<void> {
  const file = zip.file('[Content_Types].xml');
  if (!file) return;
  const xml = await file.async('string');
  const doc = parseXml(xml);
  const root = doc.documentElement;
  const overrides = childElements(root).filter((el) => getLocalName(el) === 'Override');
  const hasComments = overrides.some(
    (el) => el.getAttribute('PartName') === '/word/comments.xml'
  );
  if (!hasComments) {
    const override = doc.createElementNS(CT_NS, 'Override');
    override.setAttribute('PartName', '/word/comments.xml');
    override.setAttribute('ContentType', COMMENTS_CONTENT_TYPE);
    root.appendChild(override);
    zip.file('[Content_Types].xml', serializeXml(doc));
  }
}

async function ensureRelsForComments(zip: JSZip): Promise<void> {
  const relsPath = 'word/_rels/document.xml.rels';
  const file = zip.file(relsPath);
  let doc: Document;
  if (file) {
    doc = parseXml(await file.async('string'));
  } else {
    doc = parseXml(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="${RELS_NS}"></Relationships>`
    );
  }
  const root = doc.documentElement;
  const rels = childElements(root).filter((el) => getLocalName(el) === 'Relationship');
  const alreadyHas = rels.some((el) => el.getAttribute('Type') === COMMENTS_REL_TYPE);
  if (alreadyHas) return;

  const usedIds = new Set(rels.map((el) => el.getAttribute('Id') ?? ''));
  let n = 1;
  while (usedIds.has(`rId${n}`)) n++;

  const rel = doc.createElementNS(RELS_NS, 'Relationship');
  rel.setAttribute('Id', `rId${n}`);
  rel.setAttribute('Type', COMMENTS_REL_TYPE);
  rel.setAttribute('Target', 'comments.xml');
  root.appendChild(rel);
  zip.file(relsPath, serializeXml(doc));
}

export async function exportAnnotatedDocx(
  parsedDoc: ParsedDocument,
  activeGroups: RepetitionGroup[],
  options: ExportOptions
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(parsedDoc.rawBytes);
  const documentFile = zip.file('word/document.xml');
  if (!documentFile) {
    throw new Error('No se encontró word/document.xml al exportar.');
  }

  const xmlDoc = parseXml(await documentFile.async('string'));
  const pElements = getElementsByLocalName(xmlDoc, 'p');

  const groupMap = new Map<string, RepetitionGroup>();
  const groupOrderMap = new Map<string, number>();
  const lastOccurrenceIdByGroup = new Map<string, string>();
  activeGroups.forEach((g, idx) => {
    groupMap.set(g.id, g);
    groupOrderMap.set(g.id, idx + 1);
    if (g.occurrences.length > 0) {
      const sortedInDocOrder = [...g.occurrences].sort((a, b) =>
        a.paragraphIndex !== b.paragraphIndex
          ? a.paragraphIndex - b.paragraphIndex
          : a.charStart - b.charStart
      );
      lastOccurrenceIdByGroup.set(
        g.id,
        sortedInDocOrder[sortedInDocOrder.length - 1].id
      );
    }
  });

  // Group occurrences by xmlParagraphIndex
  const occsByXmlPara = new Map<number, Occurrence[]>();
  for (const group of activeGroups) {
    for (const occ of group.occurrences) {
      const paraMeta = parsedDoc.paragraphs[occ.paragraphIndex];
      if (!paraMeta) continue;
      let list = occsByXmlPara.get(paraMeta.xmlParagraphIndex);
      if (!list) {
        list = [];
        occsByXmlPara.set(paraMeta.xmlParagraphIndex, list);
      }
      list.push(occ);
    }
  }

  const existingCommentsXml = zip.file('word/comments.xml')
    ? await zip.file('word/comments.xml')!.async('string')
    : null;
  const commentsState = ensureCommentsDocument(existingCommentsXml);
  const pendingComments: PendingComment[] = [];

  for (const [xmlParaIdx, occs] of occsByXmlPara.entries()) {
    const pEl = pElements[xmlParaIdx];
    if (!pEl) continue;

    // Sort descending by charStart so splitting later occurrences never shifts earlier offsets
    const sortedOccs = [...occs].sort((a, b) => b.charStart - a.charStart);

    for (const occ of sortedOccs) {
      const group = groupMap.get(occ.groupId);
      if (!group) continue;

      const targetRuns: Element[] = [];
      let cursorEnd = occ.charEnd;
      // Process overlapping leaves right-to-left using fresh DOM leaves per slice
      // so words crossing multiple <w:r> or multiple <w:t> inside one <w:r> never use stale nodes.
      while (cursorEnd > occ.charStart) {
        const currentLeaves = collectParagraphLeaves(pEl);
        const leaf = [...currentLeaves]
          .reverse()
          .find((l) => l.charEnd > occ.charStart && l.charStart < cursorEnd);
        if (!leaf) break;

        const sliceStart = Math.max(occ.charStart, leaf.charStart);
        const sliceEnd = Math.min(cursorEnd, leaf.charEnd);

        if (leaf.kind !== 't' || !leaf.textEl) {
          targetRuns.unshift(leaf.runEl);
        } else {
          const localStart = sliceStart - leaf.charStart;
          const localEnd = sliceEnd - leaf.charStart;
          const isolatedRun = isolateLeafSliceInRun(xmlDoc, leaf, localStart, localEnd);
          applyHighlightToRun(xmlDoc, isolatedRun, group.colorIndex, options);
          targetRuns.unshift(isolatedRun);
        }
        cursorEnd = sliceStart;
      }

      if (targetRuns.length > 0) {
        const firstRun = targetRuns[0];
        const lastRun = targetRuns[targetRuns.length - 1];
        const firstParent = firstRun.parentNode;
        const lastParent = lastRun.parentNode;
        const groupOrder = groupOrderMap.get(group.id) ?? 1;
        const isLastOccurrenceOfGroup = lastOccurrenceIdByGroup.get(group.id) === occ.id;

        if (firstParent && lastParent) {
          const afterLast = lastRun.nextSibling;

          if (options.includeComments && isLastOccurrenceOfGroup) {
            const commentId = commentsState.nextId++;
            // Wrap strictly the last occurrence's runs so reviewing top-to-bottom and deleting
            // earlier occurrences keeps the comment intact on the final occurrence
            const rangeStart = createWElement(xmlDoc, 'commentRangeStart');
            setWAttr(rangeStart, 'id', String(commentId));
            firstParent.insertBefore(rangeStart, firstRun);

            const rangeEnd = createWElement(xmlDoc, 'commentRangeEnd');
            setWAttr(rangeEnd, 'id', String(commentId));

            const refRun = createWElement(xmlDoc, 'r');
            const refRPr = createWElement(xmlDoc, 'rPr');
            const refStyle = createWElement(xmlDoc, 'rStyle');
            setWAttr(refStyle, 'val', 'CommentReference');
            refRPr.appendChild(refStyle);
            refRun.appendChild(refRPr);
            const refEl = createWElement(xmlDoc, 'commentReference');
            setWAttr(refEl, 'id', String(commentId));
            refRun.appendChild(refEl);

            lastParent.insertBefore(rangeEnd, afterLast);
            lastParent.insertBefore(refRun, afterLast);

            pendingComments.push({
              id: commentId,
              author: buildCommentAuthor(group),
              initials: buildCommentInitials(groupOrder),
              text: buildCommentText(group, parsedDoc),
            });
          }

          if (options.includeGroupSuperscripts) {
            const supRun = createGroupSuperscriptRun(
              xmlDoc,
              lastRun,
              groupOrder,
              group.colorIndex
            );
            lastParent.insertBefore(supRun, afterLast);
          }
        }
      }
    }
  }

  zip.file('word/document.xml', serializeXml(xmlDoc));

  if (options.includeComments && pendingComments.length > 0) {
    // Append comments sorted by numeric ID for clean readability inside comments.xml
    pendingComments.sort((a, b) => a.id - b.id);
    for (const c of pendingComments) {
      appendCommentNode(commentsState.doc, commentsState.root, c);
    }
    zip.file('word/comments.xml', serializeXml(commentsState.doc));
    await ensureContentTypesForComments(zip);
    await ensureRelsForComments(zip);
  }

  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export function buildRevisedFileName(originalName: string): string {
  if (/\.docx$/i.test(originalName)) {
    return originalName.replace(/\.docx$/i, '_revisado.docx');
  }
  return `${originalName}_revisado.docx`;
}

export function downloadUint8ArrayAsFile(
  bytes: Uint8Array,
  fileName: string,
  mimeType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy.buffer], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
