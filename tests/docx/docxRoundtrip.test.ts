import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import JSZip from 'jszip';
import { DOMParser as NodeDOMParser, XMLSerializer as NodeXMLSerializer } from '@xmldom/xmldom';
import { beforeAll, describe, expect, it } from 'vitest';
import { createLemmatizerFromText, SpanishLemmatizer } from '../../src/core/nlp/lemmatizerEs';
import { analyzeDocumentRepetitions } from '../../src/core/nlp/repetitionEngine';
import { createAllCatalogStopwordsSet } from '../../src/core/nlp/stopwordsEs';
import { PALETTE } from '../../src/types';
import { applyWordEditToDocx } from '../../src/core/docx/docxEditor';
import { exportAnnotatedDocx } from '../../src/core/docx/docxExporter';
import { parseDocxBytes } from '../../src/core/docx/docxParser';
import {
  childElements,
  findDirectChild,
  findDirectChildren,
  getElementsByLocalName,
  getLocalName,
  getWAttr,
  parseXml,
  serializeXml,
  setXmlDomAdapter,
} from '../../src/core/docx/xmlDom';

let lemmatizer: SpanishLemmatizer;

beforeAll(() => {
  setXmlDomAdapter({
    DOMParser: NodeDOMParser as unknown as typeof DOMParser,
    XMLSerializer: NodeXMLSerializer as unknown as typeof XMLSerializer,
  });

  const dictPath = path.resolve(process.cwd(), 'public', 'data', 'lemmas-es.bin');
  const gzBytes = fs.readFileSync(dictPath);
  const tsvText = zlib.gunzipSync(gzBytes).toString('utf8');
  lemmatizer = createLemmatizerFromText(tsvText);
});

async function buildRichSpanishTestDocx(): Promise<Uint8Array> {
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:t>Capítulo Primero</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Ayer </w:t></w:r>
      <w:r><w:rPr><w:b/><w:highlight w:val="none"/></w:rPr><w:t>fui</w:t></w:r>
      <w:r><w:t xml:space="preserve"> al parque y </w:t></w:r>
      <w:r><w:rPr><w:i/></w:rPr><w:t>camin</w:t></w:r>
      <w:r><w:rPr><w:i/></w:rPr><w:t>aba</w:t></w:r>
      <w:r><w:t xml:space="preserve"> tranquilo mientras pensaba en volver a caminar antes de ir a casa, porque siempre </w:t></w:r>
      <w:r><w:commentRangeStart w:id="0"/><w:t>iba</w:t><w:commentRangeEnd w:id="0"/></w:r>
      <w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>
      <w:r><w:t xml:space="preserve"> solo.</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`;

  const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Autor Original" w:initials="AO">
    <w:p><w:r><w:t>Nota previa del autor.</w:t></w:r></w:p>
  </w:comment>
</w:comments>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
</Relationships>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/document.xml', docXml);
  zip.file('word/comments.xml', commentsXml);
  zip.file('word/_rels/document.xml.rels', docRelsXml);
  return await zip.generateAsync({ type: 'uint8array' });
}

async function buildComplexBookDocxFixture() {
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
  </w:style>
</w:styles>`;

  const numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`;

  const headerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Manuscrito de Prueba — Encabezado</w:t></w:r></w:p>
</w:hdr>`;

  const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Página 1 — Pie de página</w:t></w:r></w:p>
</w:ftr>`;

  const footnotesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:t>Nota al pie original.</w:t></w:r></w:p></w:footnote>
</w:footnotes>`;

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Heading1"/>
        <w:spacing w:before="240" w:after="120" w:line="360" w:lineRule="auto"/>
        <w:ind w:firstLine="708"/>
        <w:jc w:val="both"/>
      </w:pPr>
      <w:r w:rsidR="00AA11BB">
        <w:rPr>
          <w:rFonts w:ascii="Garamond" w:hAnsi="Garamond"/>
          <w:b/>
          <w:color w:val="1F4E79"/>
          <w:sz w:val="28"/>
          <w:lang w:val="es-ES"/>
          <w14:ligatures w14:val="standard"/>
        </w:rPr>
        <w:t>La casa silenciosa</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:pPr>
        <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
        <w:spacing w:after="160" w:line="276" w:lineRule="auto"/>
        <w:ind w:left="720" w:hanging="360"/>
      </w:pPr>
      <w:r w:rsidR="00CC22DD">
        <w:rPr>
          <w:rFonts w:ascii="Palatino" w:hAnsi="Palatino"/>
          <w:i/>
          <w:color w:val="333333"/>
          <w:sz w:val="24"/>
          <w:u w:val="single"/>
          <w:lang w:val="es-ES"/>
          <w14:ligatures w14:val="standard"/>
        </w:rPr>
        <w:t xml:space="preserve">En la vieja </w:t>
        <w:t>ca</w:t>
        <w:t>sa</w:t>
        <w:t xml:space="preserve"> escribió una carta mientras </w:t>
      </w:r>
      <w:r w:rsidR="00EE33FF">
        <w:rPr>
          <w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>
          <w:b/>
          <w:sz w:val="22"/>
        </w:rPr>
        <w:t>escrib</w:t>
      </w:r>
      <w:r w:rsidR="00EE33FF">
        <w:rPr>
          <w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>
          <w:b/>
          <w:sz w:val="22"/>
        </w:rPr>
        <w:t>ía</w:t>
      </w:r>
      <w:r w:rsidR="00CC22DD">
        <w:rPr><w:sz w:val="24"/></w:rPr>
        <w:t xml:space="preserve"> sobre otra casa, un caminante y su camino.</w:t>
      </w:r>
    </w:p>
    <w:tbl>
      <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
      <w:tr><w:tc><w:p><w:r><w:t>Celda única sin repetición</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId2"/>
      <w:footerReference w:type="default" r:id="rId3"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1701"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
</Relationships>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/document.xml', docXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('word/numbering.xml', numberingXml);
  zip.file('word/header1.xml', headerXml);
  zip.file('word/footer1.xml', footerXml);
  zip.file('word/footnotes.xml', footnotesXml);
  zip.file('word/_rels/document.xml.rels', docRelsXml);

  const bytes = await zip.generateAsync({ type: 'uint8array' });
  return { bytes, stylesXml, numberingXml, headerXml, footerXml, footnotesXml };
}

function extractWrappedTextBetweenCommentMarkers(pEl: Element, commentId: string): string {
  let inside = false;
  let captured = '';
  for (let i = 0; i < pEl.childNodes.length; i++) {
    const child = pEl.childNodes[i];
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    const name = getLocalName(el);
    if (name === 'commentRangeStart' && getWAttr(el, 'id') === commentId) {
      inside = true;
      continue;
    }
    if (name === 'commentRangeEnd' && getWAttr(el, 'id') === commentId) {
      break;
    }
    if (inside && name === 'r') {
      for (const rChild of childElements(el)) {
        if (getLocalName(rChild) === 't') {
          captured += rChild.textContent ?? '';
        }
      }
    }
  }
  return captured;
}

describe('.docx OOXML roundtrip (colors, dynamic comments, inline editing & 100% format preservation)', () => {
  it('exports exact palette w:shd fills, strips overriding w:highlight, uses dynamic group w:author, and wraps exact word runs', async () => {
    const inputBytes = await buildRichSpanishTestDocx();
    const parsedInput = await parseDocxBytes('novela.docx', inputBytes);

    const analysis = analyzeDocumentRepetitions(
      parsedInput.paragraphs,
      lemmatizer,
      createAllCatalogStopwordsSet(),
      {
        scopeMode: 'paragraph',
        sentenceWindow: 3,
        wordWindow: 50,
        minOccurrences: 2,
        detectionMode: 'unified',
        minWordLength: 2,
      }
    );

    expect(analysis.groups.map((g) => g.key).sort()).toEqual(['camin', 'ir']);

    const outBytes = await exportAnnotatedDocx(parsedInput, analysis.groups, {
      includeHighlights: true,
      highlightStyle: 'shd',
      includeComments: true,
      includeGroupSuperscripts: false,
    });

    const parsedOutput = await parseDocxBytes('novela_revisado.docx', outBytes);
    expect(parsedOutput.paragraphs.map((p) => p.text)).toEqual(
      parsedInput.paragraphs.map((p) => p.text)
    );
    expect(parsedOutput.paragraphs[0].headingLevel).toBe(1);
    expect(parsedOutput.paragraphs[0].alignment).toBe('center');

    const outZip = await JSZip.loadAsync(outBytes);
    const outDocXml = await outZip.file('word/document.xml')!.async('string');
    const outCommentsXml = await outZip.file('word/comments.xml')!.async('string');

    const docDom = parseXml(outDocXml);
    expect(getElementsByLocalName(docDom, 'vertAlign')).toHaveLength(0);
    const runs = getElementsByLocalName(docDom, 'r');

    const irGroup = analysis.groups.find((g) => g.key === 'ir')!;
    const expectedIrPalette = PALETTE[irGroup.colorIndex % PALETTE.length];

    const fuiRun = runs.find((r) => r.textContent === 'fui');
    expect(fuiRun).toBeDefined();
    const fuiRPr = findDirectChild(fuiRun!, 'rPr')!;
    const fuiChildren = childElements(fuiRPr).map(getLocalName);
    expect(fuiChildren).toContain('b');
    expect(fuiChildren).toContain('u');
    expect(fuiChildren).toContain('shd');
    expect(fuiChildren).not.toContain('highlight');
    const fuiShd = findDirectChild(fuiRPr, 'shd')!;
    expect(getWAttr(fuiShd, 'val')).toBe('clear');
    expect(getWAttr(fuiShd, 'color')).toBe('auto');
    expect(getWAttr(fuiShd, 'fill')).toBe(expectedIrPalette.wordShdFill);
    const fuiU = findDirectChild(fuiRPr, 'u')!;
    expect(getWAttr(fuiU, 'val')).toBe('thick');
    expect(getWAttr(fuiU, 'color')).toBe(expectedIrPalette.wordUnderlineColor);

    const caminGroup = analysis.groups.find((g) => g.key === 'camin')!;
    const expectedCaminFill = PALETTE[caminGroup.colorIndex % PALETTE.length].wordShdFill;
    expect(expectedCaminFill).not.toBe(expectedIrPalette.wordShdFill);

    const caminRun = runs.find((r) => r.textContent === 'camin');
    expect(caminRun).toBeDefined();
    const caminRPr = findDirectChild(caminRun!, 'rPr')!;
    expect(childElements(caminRPr).map(getLocalName)).toContain('i');
    expect(getWAttr(findDirectChild(caminRPr, 'shd')!, 'fill')).toBe(expectedCaminFill);

    // Verify EXACTLY 1 comment per group (not 1 per occurrence!), anchored only to the LAST occurrence
    const commentsDom = parseXml(outCommentsXml);
    const commentNodes = getElementsByLocalName(commentsDom, 'comment');
    expect(commentNodes.length).toBe(1 + analysis.groups.length);
    expect(outCommentsXml).not.toContain('Corrector de Repeticiones');
    expect(outCommentsXml).toContain('Nota previa del autor.');

    const newComments = commentNodes.filter((c) => getWAttr(c, 'id') !== '0');
    const authors = new Set(newComments.map((c) => getWAttr(c, 'author')));
    const initials = new Set(newComments.map((c) => getWAttr(c, 'initials')));
    expect(authors).toEqual(new Set(['«ir» (×3)', '«caminar» (×2)']));
    expect(initials).toEqual(new Set(['G1', 'G2']));

    const irComment = newComments.find((c) => getWAttr(c, 'author') === '«ir» (×3)')!;
    expect(irComment.textContent).toContain('fui (Párrafo 2, pal.');
    expect(irComment.textContent).toContain('ir (Párrafo 2, pal.');
    expect(irComment.textContent).toContain('iba (Párrafo 2, pal.');

    // Verify commentRangeStart..commentRangeEnd wraps strictly the LAST occurrence of each group
    const para2El = getElementsByLocalName(docDom, 'p')[1];
    const wrappedLastWords = newComments.map((c) =>
      extractWrappedTextBetweenCommentMarkers(para2El, getWAttr(c, 'id')!)
    );
    expect(wrappedLastWords.sort()).toEqual(['caminar', 'iba'].sort());
  });

  it('preserves 100% of complex .docx formatting (styles.xml, numbering.xml, headers, footers, footnotes, tables, w:pPr, w:sectPr, w14:* extensions, fragmented runs)', async () => {
    const fixture = await buildComplexBookDocxFixture();
    const parsedInput = await parseDocxBytes('libro_complejo.docx', fixture.bytes);

    const analysis = analyzeDocumentRepetitions(
      parsedInput.paragraphs,
      lemmatizer,
      createAllCatalogStopwordsSet(),
      {
        scopeMode: 'paragraph',
        sentenceWindow: 3,
        wordWindow: 50,
        minOccurrences: 2,
        detectionMode: 'unified',
        minWordLength: 2,
      }
    );

    // Should detect "casa" (exact, split across <w:t>ca</w:t><w:t>sa</w:t> + "casa"),
    // "escrib" (lemma "escribir": "escribió" + split <w:r>escrib</w:r><w:r>ía</w:r>),
    // and "camin" (root "camin-": "caminante" + "camino")
    expect(analysis.groups.map((g) => g.key).sort()).toEqual(['camin', 'casa', 'escrib']);

    const outBytes = await exportAnnotatedDocx(parsedInput, analysis.groups, {
      includeHighlights: true,
      highlightStyle: 'shd',
      includeComments: true,
      includeGroupSuperscripts: false,
    });

    const inZip = await JSZip.loadAsync(fixture.bytes);
    const outZip = await JSZip.loadAsync(outBytes);

    // 1. Auxiliary OOXML parts remain byte-for-byte identical
    expect(await outZip.file('word/styles.xml')!.async('string')).toBe(fixture.stylesXml);
    expect(await outZip.file('word/numbering.xml')!.async('string')).toBe(fixture.numberingXml);
    expect(await outZip.file('word/header1.xml')!.async('string')).toBe(fixture.headerXml);
    expect(await outZip.file('word/footer1.xml')!.async('string')).toBe(fixture.footerXml);
    expect(await outZip.file('word/footnotes.xml')!.async('string')).toBe(fixture.footnotesXml);

    const inDocDom = parseXml(await inZip.file('word/document.xml')!.async('string'));
    const outDocDom = parseXml(await outZip.file('word/document.xml')!.async('string'));

    // 2. Every w:pPr, w:tblPr, and w:sectPr remains identical
    const inPPrs = getElementsByLocalName(inDocDom, 'pPr').map((e) =>
      serializeXml(e as unknown as Document)
    );
    const outPPrs = getElementsByLocalName(outDocDom, 'pPr').map((e) =>
      serializeXml(e as unknown as Document)
    );
    expect(outPPrs).toEqual(inPPrs);

    const inSectPr = serializeXml(getElementsByLocalName(inDocDom, 'sectPr')[0] as unknown as Document);
    const outSectPr = serializeXml(
      getElementsByLocalName(outDocDom, 'sectPr')[0] as unknown as Document
    );
    expect(outSectPr).toBe(inSectPr);

    const inTblPr = serializeXml(getElementsByLocalName(inDocDom, 'tblPr')[0] as unknown as Document);
    const outTblPr = serializeXml(
      getElementsByLocalName(outDocDom, 'tblPr')[0] as unknown as Document
    );
    expect(outTblPr).toBe(inTblPr);

    // 3. Reconstructed paragraph text is 100% identical (including split <w:t>ca</w:t><w:t>sa</w:t>)
    const parsedOut = await parseDocxBytes('libro_complejo_revisado.docx', outBytes);
    expect(parsedOut.paragraphs.map((p) => p.text)).toEqual(
      parsedInput.paragraphs.map((p) => p.text)
    );

    // 4. Split sub-runs of "ca" and "sa" preserve w:rsidR, Palatino, italic, color, sz, underline, lang, AND w14:ligatures AFTER w:shd
    const getRunText = (r: Element): string =>
      findDirectChildren(r, 't')
        .map((t) => t.textContent ?? '')
        .join('');
    const outRuns = getElementsByLocalName(outDocDom, 'r');
    const caRun = outRuns.find((r) => getRunText(r) === 'ca')!;
    const saRun = outRuns.find((r) => getRunText(r) === 'sa')!;
    expect(caRun).toBeDefined();
    expect(saRun).toBeDefined();
    expect(getWAttr(caRun, 'rsidR')).toBe('00CC22DD');
    expect(getWAttr(saRun, 'rsidR')).toBe('00CC22DD');

    const caRPr = findDirectChild(caRun, 'rPr')!;
    const caRPrChildren = childElements(caRPr).map(getLocalName);
    expect(caRPrChildren).toEqual([
      'rFonts',
      'i',
      'color',
      'sz',
      'u',
      'shd',
      'lang',
      'ligatures',
    ]);
    // Original underline style "single" is preserved while adding group color
    expect(getWAttr(findDirectChild(caRPr, 'u')!, 'val')).toBe('single');

    // 5. Verify 1 comment per group, dynamic author names, positions, and exact last-occurrence wrapping
    const outCommentsXml = await outZip.file('word/comments.xml')!.async('string');
    expect(outCommentsXml).not.toContain('Corrector de Repeticiones');
    const comments = getElementsByLocalName(parseXml(outCommentsXml), 'comment');
    expect(comments).toHaveLength(3);
    const commentAuthors = new Set(comments.map((c) => getWAttr(c, 'author')));
    expect(commentAuthors).toEqual(new Set(['«casa» (×2)', '«escribir» (×2)', '«camin-» (×2)']));
    for (const c of comments) {
      expect(c.textContent).toContain('Párrafo 2, pal.');
    }

    const bodyPara2 = getElementsByLocalName(outDocDom, 'p')[1];
    const wrappedWords = comments.map((c) =>
      extractWrappedTextBetweenCommentMarkers(bodyPara2, getWAttr(c, 'id')!)
    );
    expect(wrappedWords.sort()).toEqual(['casa', 'escribía', 'camino'].sort());

    // Ensure the comment for "casa" is specifically anchored on the SECOND occurrence ("sobre otra casa")
    const casaComment = comments.find((c) => getWAttr(c, 'author') === '«casa» (×2)')!;
    const casaCommentId = getWAttr(casaComment, 'id')!;
    let textBeforeCasaComment = '';
    for (let i = 0; i < bodyPara2.childNodes.length; i++) {
      const node = bodyPara2.childNodes[i];
      if (node.nodeType === 1) {
        const el = node as Element;
        if (getLocalName(el) === 'commentRangeStart' && getWAttr(el, 'id') === casaCommentId) {
          break;
        }
        if (getLocalName(el) === 'r') {
          textBeforeCasaComment += findDirectChildren(el, 't')
            .map((t) => t.textContent ?? '')
            .join('');
        }
      }
    }
    expect(textBeforeCasaComment).toContain('sobre otra ');
  });

  it('edits bold and split-run words directly in .docx, recalculates repetitions, and preserves formatting on export', async () => {
    const inputBytes = await buildRichSpanishTestDocx();
    const stopwords = createAllCatalogStopwordsSet();
    let doc = await parseDocxBytes('novela.docx', inputBytes);

    let analysis = analyzeDocumentRepetitions(doc.paragraphs, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 3,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 2,
    });

    const irGroup = analysis.groups.find((g) => g.key === 'ir')!;
    const fuiOcc = irGroup.occurrences.find((o) => o.surface === 'fui')!;
    doc = await applyWordEditToDocx(doc, {
      paragraphIndex: fuiOcc.paragraphIndex,
      charStart: fuiOcc.charStart,
      charEnd: fuiOcc.charEnd,
      replacement: 'acudí',
    });

    expect(doc.paragraphs[1].text).toContain('Ayer acudí al parque');

    analysis = analyzeDocumentRepetitions(doc.paragraphs, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 3,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 2,
    });
    const caminGroup = analysis.groups.find((g) => g.key === 'camin')!;
    const caminabaOcc = caminGroup.occurrences.find((o) => o.surface === 'caminaba')!;
    doc = await applyWordEditToDocx(doc, {
      paragraphIndex: caminabaOcc.paragraphIndex,
      charStart: caminabaOcc.charStart,
      charEnd: caminabaOcc.charEnd,
      replacement: 'paseaba',
    });

    expect(doc.paragraphs[1].text).toContain('y paseaba tranquilo');

    const afterAnalysis = analyzeDocumentRepetitions(doc.paragraphs, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 3,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 2,
    });
    expect(afterAnalysis.groups.map((g) => g.key)).toEqual(['ir']);

    const exportedBytes = await exportAnnotatedDocx(doc, afterAnalysis.groups, {
      includeHighlights: true,
      highlightStyle: 'shd',
      includeComments: true,
      includeGroupSuperscripts: false,
    });
    const exportedZip = await JSZip.loadAsync(exportedBytes);
    const exportedDocXml = await exportedZip.file('word/document.xml')!.async('string');
    const dom = parseXml(exportedDocXml);
    const runs = getElementsByLocalName(dom, 'r');

    const acudiRun = runs.find((r) => r.textContent === 'acudí');
    expect(acudiRun).toBeDefined();
    expect(childElements(findDirectChild(acudiRun!, 'rPr')!).map(getLocalName)).toContain('b');

    const paseabaRun = runs.find((r) => r.textContent === 'paseaba');
    expect(paseabaRun).toBeDefined();
    expect(childElements(findDirectChild(paseabaRun!, 'rPr')!).map(getLocalName)).toContain('i');
  });

  it('adds discrete numeric group superscripts preserving original typeface when includeGroupSuperscripts is enabled', async () => {
    const fixture = await buildComplexBookDocxFixture();
    const parsedInput = await parseDocxBytes('libro_complejo.docx', fixture.bytes);
    const analysis = analyzeDocumentRepetitions(
      parsedInput.paragraphs,
      lemmatizer,
      createAllCatalogStopwordsSet(),
      {
        scopeMode: 'paragraph',
        sentenceWindow: 3,
        wordWindow: 50,
        minOccurrences: 2,
        detectionMode: 'unified',
        minWordLength: 2,
      }
    );

    const outBytes = await exportAnnotatedDocx(parsedInput, analysis.groups, {
      includeHighlights: true,
      highlightStyle: 'shd',
      includeComments: true,
      includeGroupSuperscripts: true,
    });

    const outZip = await JSZip.loadAsync(outBytes);
    const outDocXml = await outZip.file('word/document.xml')!.async('string');
    const outDocDom = parseXml(outDocXml);

    const vertAlignEls = getElementsByLocalName(outDocDom, 'vertAlign');
    expect(vertAlignEls).toHaveLength(analysis.occurrences.length);
    for (const va of vertAlignEls) {
      expect(getWAttr(va, 'val')).toBe('superscript');
      const supRun = va.parentNode!.parentNode as Element;
      const supText = findDirectChildren(supRun, 't')
        .map((t) => t.textContent ?? '')
        .join('');
      expect(['1', '2', '3']).toContain(supText);
    }

    // Verify the Palatino typeface was cloned into the superscript run after "ca"+"sa"
    const supRuns = vertAlignEls.map((va) => va.parentNode!.parentNode as Element);
    const palatinoSup = supRuns.find((r) => {
      const rPr = findDirectChild(r, 'rPr');
      const fonts = rPr ? findDirectChild(rPr, 'rFonts') : null;
      return fonts && getWAttr(fonts, 'ascii') === 'Palatino';
    });
    expect(palatinoSup).toBeDefined();

    // Ensure superscript sits outside the commentRangeStart..commentRangeEnd wrapper
    const bodyPara2 = getElementsByLocalName(outDocDom, 'p')[1];
    const outCommentsXml = await outZip.file('word/comments.xml')!.async('string');
    const comments = getElementsByLocalName(parseXml(outCommentsXml), 'comment');
    const wrappedWords = comments.map((c) =>
      extractWrappedTextBetweenCommentMarkers(bodyPara2, getWAttr(c, 'id')!)
    );
    expect(wrappedWords.sort()).toEqual(['casa', 'escribía', 'camino'].sort());
  });

  it('keeps repetition comments intact on the last occurrence when first occurrences are deleted top-to-bottom', async () => {
    const inputBytes = await buildRichSpanishTestDocx();
    const parsedInput = await parseDocxBytes('novela.docx', inputBytes);
    const analysis = analyzeDocumentRepetitions(
      parsedInput.paragraphs,
      lemmatizer,
      createAllCatalogStopwordsSet(),
      {
        scopeMode: 'paragraph',
        sentenceWindow: 3,
        wordWindow: 50,
        minOccurrences: 2,
        detectionMode: 'unified',
        minWordLength: 2,
      }
    );

    const exportedBytes = await exportAnnotatedDocx(parsedInput, analysis.groups, {
      includeHighlights: true,
      highlightStyle: 'shd',
      includeComments: true,
      includeGroupSuperscripts: false,
    });

    // Simulate a reviewer reading top-to-bottom in Word and deleting the first occurrence of each group
    let reviewedDoc = await parseDocxBytes('novela_revisado.docx', exportedBytes);
    const paraText1 = reviewedDoc.paragraphs[1].text;
    const fuiIdx = paraText1.indexOf('fui');
    reviewedDoc = await applyWordEditToDocx(reviewedDoc, {
      paragraphIndex: 1,
      charStart: fuiIdx,
      charEnd: fuiIdx + 'fui'.length,
      replacement: '',
      cleanupSpacing: true,
    });

    const paraText2 = reviewedDoc.paragraphs[1].text;
    const caminabaIdx = paraText2.indexOf('caminaba');
    reviewedDoc = await applyWordEditToDocx(reviewedDoc, {
      paragraphIndex: 1,
      charStart: caminabaIdx,
      charEnd: caminabaIdx + 'caminaba'.length,
      replacement: '',
      cleanupSpacing: true,
    });

    expect(reviewedDoc.paragraphs[1].text).toBe(
      'Ayer al parque y tranquilo mientras pensaba en volver a caminar antes de ir a casa, porque siempre iba solo.'
    );

    const reviewedZip = await JSZip.loadAsync(reviewedDoc.rawBytes);
    const reviewedDocDom = parseXml(await reviewedZip.file('word/document.xml')!.async('string'));
    const reviewedCommentsDom = parseXml(
      await reviewedZip.file('word/comments.xml')!.async('string')
    );

    const newComments = getElementsByLocalName(reviewedCommentsDom, 'comment').filter(
      (c) => getWAttr(c, 'id') !== '0'
    );
    expect(newComments).toHaveLength(2);

    const para2El = getElementsByLocalName(reviewedDocDom, 'p')[1];
    const remainingCommentTargets = newComments.map((c) => {
      const id = getWAttr(c, 'id')!;
      const hasRef = getElementsByLocalName(para2El, 'commentReference').some(
        (ref) => getWAttr(ref, 'id') === id
      );
      expect(hasRef).toBe(true);
      return extractWrappedTextBetweenCommentMarkers(para2El, id);
    });
    expect(remainingCommentTargets.sort()).toEqual(['caminar', 'iba'].sort());
  });
});
