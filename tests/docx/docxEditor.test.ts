import JSZip from 'jszip';
import { DOMParser as NodeDOMParser, XMLSerializer as NodeXMLSerializer } from '@xmldom/xmldom';
import { beforeAll, describe, expect, it } from 'vitest';
import {
  applyMultipleParagraphEditsToDocx,
  applyParagraphTextEditToDocx,
  applyWordEditToDocx,
  computeSmartWordDeletionSpan,
  mergeParagraphWithPreviousInDocx,
  splitParagraphInDocx,
} from '../../src/core/docx/docxEditor';
import { parseDocxBytes } from '../../src/core/docx/docxParser';
import {
  computeTextPatches,
  projectOccurrencesForLiveText,
  projectSegmentsToEditedText,
} from '../../src/core/docx/textDiff';
import {
  childElements,
  findDirectChild,
  findDirectChildren,
  getElementsByLocalName,
  getLocalName,
  getWAttr,
  parseXml,
  setXmlDomAdapter,
} from '../../src/core/docx/xmlDom';

beforeAll(() => {
  setXmlDomAdapter({
    DOMParser: NodeDOMParser as unknown as typeof DOMParser,
    XMLSerializer: NodeXMLSerializer as unknown as typeof XMLSerializer,
  });
});

async function makeSimpleDocx(bodyXml: string): Promise<Uint8Array> {
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>
    ${bodyXml}
  </w:body>
</w:document>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/document.xml', docXml);
  return await zip.generateAsync({ type: 'uint8array' });
}

describe('computeSmartWordDeletionSpan & applyWordEditToDocx smart deletion', () => {
  it('collapses double spaces and removes orphan spaces near punctuation and edges', () => {
    const deleteAt = (text: string, word: string): string => {
      const idx = text.indexOf(word);
      const span = computeSmartWordDeletionSpan(text, idx, idx + word.length);
      return text.slice(0, span.start) + text.slice(span.end);
    };

    expect(deleteAt('Ayer fui al parque.', 'fui')).toBe('Ayer al parque.');
    expect(deleteAt('Volví a casa, cansado.', 'casa')).toBe('Volví a, cansado.');
    expect(deleteAt('Siempre iba solo.', 'solo')).toBe('Siempre iba.');
    expect(deleteAt('Ayer fui al parque.', 'Ayer')).toBe('fui al parque.');
    expect(deleteAt('Ayer fui', 'fui')).toBe('Ayer');
    expect(deleteAt('Dijo «casa grande».', 'casa')).toBe('Dijo «grande».');
    expect(deleteAt('¿Qué pasa?', 'Qué')).toBe('¿pasa?');
  });

  it('deletes a formatted word from .docx cleanly without breaking adjacent run formatting', async () => {
    const bytes = await makeSimpleDocx(`
      <w:p>
        <w:r><w:t xml:space="preserve">Ayer </w:t></w:r>
        <w:r><w:rPr><w:b/></w:rPr><w:t>fui</w:t></w:r>
        <w:r><w:t xml:space="preserve"> al </w:t></w:r>
        <w:r><w:rPr><w:i/></w:rPr><w:t>parque</w:t></w:r>
        <w:r><w:t>.</w:t></w:r>
      </w:p>
    `);

    const doc = await parseDocxBytes('test.docx', bytes);
    const idx = doc.paragraphs[0].text.indexOf('fui');
    const updated = await applyWordEditToDocx(doc, {
      paragraphIndex: 0,
      charStart: idx,
      charEnd: idx + 3,
      replacement: '',
      cleanupSpacing: true,
    });

    expect(updated.paragraphs[0].text).toBe('Ayer al parque.');
    const italicSeg = updated.paragraphs[0].segments.find((s) => s.text === 'parque');
    expect(italicSeg?.style.italic).toBe(true);
  });
});

describe('textDiff & direct paragraph editing in .docx', () => {
  it('computes disjoint minimal patches for multiple edits and projects styles accurately', () => {
    const oldText = 'En la vieja casa escribió una carta bonita.';
    const newText = 'En la enorme casa redactó una carta.';
    const patches = computeTextPatches(oldText, newText);

    expect(patches.length).toBeGreaterThanOrEqual(2);
    expect(patches.map((p) => p.replacement)).toContain('enorme');
    expect(patches.some((p) => p.replacement.startsWith('redact'))).toBe(true);
    // Applying patches right-to-left reconstructs newText exactly
    let reconstructed = oldText;
    for (let i = patches.length - 1; i >= 0; i--) {
      const p = patches[i];
      reconstructed =
        reconstructed.slice(0, p.start) + p.replacement + reconstructed.slice(p.end);
    }
    expect(reconstructed).toBe(newText);

    const projected = projectSegmentsToEditedText(
      [
        { text: 'En la vieja ', charStart: 0, charEnd: 12, style: { bold: false, italic: false, underline: false } },
        { text: 'casa', charStart: 12, charEnd: 16, style: { bold: true, italic: false, underline: false } },
        { text: ' escribió una carta bonita.', charStart: 16, charEnd: 43, style: { bold: false, italic: false, underline: false } },
      ],
      oldText,
      newText
    );
    expect(projected.map((s) => s.text).join('')).toBe(newText);
    const boldCasa = projected.find((s) => s.text === 'casa');
    expect(boldCasa?.style.bold).toBe(true);
  });

  it('shifts subsequent occurrences and drops touched occurrences during live typing', () => {
    const analyzedText = 'Prefiero ir sin prisas y contemplar la luz sobre el agua.';
    const occs = [
      {
        id: 'occ-ir',
        paragraphIndex: 0,
        charStart: analyzedText.indexOf('ir'),
        charEnd: analyzedText.indexOf('ir') + 2,
        surface: 'ir',
        normalized: 'ir',
        lemma: 'ir',
        root: 'ir',
        wordIndex: 1,
        sentenceIndex: 0,
        groupId: 'g-ir',
      },
      {
        id: 'occ-contemplar',
        paragraphIndex: 0,
        charStart: analyzedText.indexOf('contemplar'),
        charEnd: analyzedText.indexOf('contemplar') + 'contemplar'.length,
        surface: 'contemplar',
        normalized: 'contemplar',
        lemma: 'contemplar',
        root: 'contempl',
        wordIndex: 5,
        sentenceIndex: 0,
        groupId: 'g-contemplar',
      },
      {
        id: 'occ-la',
        paragraphIndex: 0,
        charStart: analyzedText.indexOf('la '),
        charEnd: analyzedText.indexOf('la ') + 2,
        surface: 'la',
        normalized: 'la',
        lemma: 'el',
        root: 'la',
        wordIndex: 6,
        sentenceIndex: 0,
        groupId: 'g-la',
      },
    ];

    // User types "contemplación " inside/before "contemplar"
    const liveText = 'Prefiero ir sin prisas y contemplación ontemplar la luz sobre el agua.';
    const projected = projectOccurrencesForLiveText(occs, analyzedText, liveText);

    // "ir" before the edit stays untouched
    const ir = projected.find((o) => o.id === 'occ-ir');
    expect(ir?.charStart).toBe(analyzedText.indexOf('ir'));
    expect(ir?.charEnd).toBe(analyzedText.indexOf('ir') + 2);

    // "contemplar" was edited -> dropped cleanly until NLP re-analyzes
    expect(projected.find((o) => o.id === 'occ-contemplar')).toBeUndefined();

    // "la" after the edit shifts accurately to match "la" in liveText
    const la = projected.find((o) => o.id === 'occ-la')!;
    expect(la).toBeDefined();
    expect(liveText.slice(la.charStart, la.charEnd)).toBe('la');
  });

  it('normalizes typed non-breaking spaces without touching untouched NBSPs elsewhere', () => {
    const oldText = 'Hola\u00A0mundo hoy.';
    const newText = 'Hola\u00A0mundo\u00A0nuevo hoy.';
    const patches = computeTextPatches(oldText, newText);
    expect(patches).toEqual([{ start: 10, end: 10, replacement: ' nuevo' }]);
  });

  it('applies multiple disjoint edits in one paragraph while preserving untouched formatted runs', async () => {
    const bytes = await makeSimpleDocx(`
      <w:p>
        <w:r w:rsidR="00112233">
          <w:rPr><w:rFonts w:ascii="Palatino" w:hAnsi="Palatino"/><w14:ligatures w14:val="standard"/></w:rPr>
          <w:t xml:space="preserve">En la vieja </w:t>
        </w:r>
        <w:r w:rsidR="00445566">
          <w:rPr><w:b/><w:i/></w:rPr>
          <w:t>ca</w:t><w:t>sa</w:t>
        </w:r>
        <w:r w:rsidR="00778899">
          <w:rPr><w:sz w:val="24"/></w:rPr>
          <w:t xml:space="preserve"> escribió algo.</w:t>
        </w:r>
      </w:p>
    `);

    const doc = await parseDocxBytes('edit.docx', bytes);
    const updated = await applyParagraphTextEditToDocx(doc, {
      paragraphIndex: 0,
      newText: 'En la gran casa redactó algo.',
    });

    expect(updated.paragraphs[0].text).toBe('En la gran casa redactó algo.');
    const casaSeg = updated.paragraphs[0].segments.find((s) => s.text === 'casa');
    expect(casaSeg?.style.bold).toBe(true);
    expect(casaSeg?.style.italic).toBe(true);

    const zip = await JSZip.loadAsync(updated.rawBytes);
    const dom = parseXml(await zip.file('word/document.xml')!.async('string'));
    const runs = getElementsByLocalName(dom, 'r');
    const firstRun = runs[0];
    expect(getWAttr(firstRun, 'rsidR')).toBe('00112233');
    const firstRPr = findDirectChild(firstRun, 'rPr')!;
    expect(childElements(firstRPr).map(getLocalName)).toContain('ligatures');
  });

  it('commits edits across multiple paragraphs in one write cycle', async () => {
    const bytes = await makeSimpleDocx(`
      <w:p><w:r><w:t>Primer párrafo.</w:t></w:r></w:p>
      <w:p><w:r><w:t>Segundo párrafo.</w:t></w:r></w:p>
    `);
    const doc = await parseDocxBytes('multi.docx', bytes);
    const updated = await applyMultipleParagraphEditsToDocx(doc, [
      { paragraphIndex: 0, newText: 'Primer párrafo editado.' },
      { paragraphIndex: 1, newText: 'Segundo párrafo editado.' },
    ]);
    expect(updated.paragraphs.map((p) => p.text)).toEqual([
      'Primer párrafo editado.',
      'Segundo párrafo editado.',
    ]);
  });
});

describe('paragraph splitting and merging in .docx', () => {
  it('splits a paragraph mid-run preserving formatting, styles, and sectPr on the second half', async () => {
    const bytes = await makeSimpleDocx(`
      <w:p>
        <w:pPr>
          <w:jc w:val="both"/>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
        </w:pPr>
        <w:r><w:t xml:space="preserve">Primero </w:t></w:r>
        <w:r><w:rPr><w:b/></w:rPr><w:t>fuerte</w:t></w:r>
        <w:r><w:t xml:space="preserve"> segundo.</w:t></w:r>
      </w:p>
    `);

    const doc = await parseDocxBytes('split.docx', bytes);
    // Split right in the middle of bold "fuerte" ("fuer|te")
    const splitOffset = 'Primero fuer'.length;
    const splitDoc = await splitParagraphInDocx(doc, 0, splitOffset);

    expect(splitDoc.paragraphs).toHaveLength(2);
    expect(splitDoc.paragraphs[0].text).toBe('Primero fuer');
    expect(splitDoc.paragraphs[1].text).toBe('te segundo.');
    expect(splitDoc.paragraphs[0].alignment).toBe('justify');
    expect(splitDoc.paragraphs[1].alignment).toBe('justify');

    expect(splitDoc.paragraphs[0].segments.find((s) => s.text === 'fuer')?.style.bold).toBe(true);
    expect(splitDoc.paragraphs[1].segments.find((s) => s.text === 'te')?.style.bold).toBe(true);

    const zip = await JSZip.loadAsync(splitDoc.rawBytes);
    const dom = parseXml(await zip.file('word/document.xml')!.async('string'));
    const pEls = getElementsByLocalName(dom, 'p');
    expect(pEls).toHaveLength(2);
    expect(findDirectChild(findDirectChild(pEls[0], 'pPr')!, 'sectPr')).toBeNull();
    expect(findDirectChild(findDirectChild(pEls[1], 'pPr')!, 'sectPr')).not.toBeNull();
  });

  it('splits at end of Heading1 producing a Normal trailing paragraph', async () => {
    const bytes = await makeSimpleDocx(`
      <w:p>
        <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
        <w:r><w:t>Título</w:t></w:r>
      </w:p>
    `);
    const doc = await parseDocxBytes('heading.docx', bytes);
    const splitDoc = await splitParagraphInDocx(doc, 0, 'Título'.length);

    expect(splitDoc.paragraphs).toHaveLength(2);
    expect(splitDoc.paragraphs[0].headingLevel).toBe(1);
    expect(splitDoc.paragraphs[1].headingLevel).toBe(0);
    expect(splitDoc.paragraphs[1].text).toBe('');
  });

  it('merges consecutive paragraphs preserving runs and refuses to merge across table cell boundaries', async () => {
    const bytes = await makeSimpleDocx(`
      <w:p><w:r><w:t>Inicio </w:t></w:r></w:p>
      <w:p>
        <w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>
        <w:r><w:rPr><w:i/></w:rPr><w:t>final</w:t></w:r>
      </w:p>
      <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Celda</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    `);

    const doc = await parseDocxBytes('merge.docx', bytes);
    const mergedRes = await mergeParagraphWithPreviousInDocx(doc, 1);
    expect(mergedRes.merged).toBe(true);
    expect(mergedRes.mergedOffset).toBe('Inicio '.length);
    expect(mergedRes.doc.paragraphs).toHaveLength(2);
    expect(mergedRes.doc.paragraphs[0].text).toBe('Inicio final');
    expect(mergedRes.doc.paragraphs[0].segments.find((s) => s.text === 'final')?.style.italic).toBe(
      true
    );

    const zip = await JSZip.loadAsync(mergedRes.doc.rawBytes);
    const dom = parseXml(await zip.file('word/document.xml')!.async('string'));
    const bodyP = findDirectChildren(getElementsByLocalName(dom, 'body')[0], 'p')[0];
    expect(findDirectChild(findDirectChild(bodyP, 'pPr')!, 'sectPr')).not.toBeNull();

    // Paragraph 1 is now inside <w:tc>, merging it with body paragraph 0 must be blocked
    const blockedRes = await mergeParagraphWithPreviousInDocx(mergedRes.doc, 1);
    expect(blockedRes.merged).toBe(false);
    expect(blockedRes.doc.paragraphs).toHaveLength(2);
  });
});
