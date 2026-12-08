import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import JSZip from 'jszip';
import { DOMParser as NodeDOMParser, XMLSerializer as NodeXMLSerializer } from '@xmldom/xmldom';
import { beforeAll, describe, expect, it } from 'vitest';
import { createLemmatizerFromText, SpanishLemmatizer } from '../../nlp/lemmatizerEs';
import { analyzeDocumentRepetitions } from '../../nlp/repetitionEngine';
import { createAllCatalogStopwordsSet } from '../../nlp/stopwordsEs';
import { PALETTE } from '../../types';
import { applyWordEditToDocx } from '../docxEditor';
import { exportAnnotatedDocx } from '../docxExporter';
import { parseDocxBytes } from '../docxParser';
import {
  childElements,
  findDirectChild,
  getElementsByLocalName,
  getLocalName,
  getWAttr,
  parseXml,
  setXmlDomAdapter,
} from '../xmlDom';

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

describe('.docx OOXML roundtrip (colors, unified mode, inline editing & native comments)', () => {
  it('exports exact palette w:shd fills, strips overriding w:highlight, uses point comments, and preserves styles', async () => {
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
    const runs = getElementsByLocalName(docDom, 'r');

    // Verify "fui" keeps bold, has <w:highlight w:val="none"/> stripped, and has exact palette fill
    const irGroup = analysis.groups.find((g) => g.key === 'ir')!;
    const expectedIrFill = PALETTE[irGroup.colorIndex % PALETTE.length].wordShdFill;

    const fuiRun = runs.find((r) => r.textContent === 'fui');
    expect(fuiRun).toBeDefined();
    const fuiRPr = findDirectChild(fuiRun!, 'rPr')!;
    const fuiChildren = childElements(fuiRPr).map(getLocalName);
    expect(fuiChildren).toContain('b');
    expect(fuiChildren).toContain('shd');
    expect(fuiChildren).not.toContain('highlight');
    const fuiShd = findDirectChild(fuiRPr, 'shd')!;
    expect(getWAttr(fuiShd, 'val')).toBe('clear');
    expect(getWAttr(fuiShd, 'color')).toBe('auto');
    expect(getWAttr(fuiShd, 'fill')).toBe(expectedIrFill);

    // Verify "ir" and "iba" share the exact same group color
    const ibaRun = runs.find((r) => r.textContent === 'iba');
    expect(ibaRun).toBeDefined();
    const ibaShd = findDirectChild(findDirectChild(ibaRun!, 'rPr')!, 'shd')!;
    expect(getWAttr(ibaShd, 'fill')).toBe(expectedIrFill);

    // Verify "camin" + "aba" keep italic and match the "camin" group color
    const caminGroup = analysis.groups.find((g) => g.key === 'camin')!;
    const expectedCaminFill = PALETTE[caminGroup.colorIndex % PALETTE.length].wordShdFill;
    expect(expectedCaminFill).not.toBe(expectedIrFill);

    const caminRun = runs.find((r) => r.textContent === 'camin');
    expect(caminRun).toBeDefined();
    const caminRPr = findDirectChild(caminRun!, 'rPr')!;
    expect(childElements(caminRPr).map(getLocalName)).toContain('i');
    expect(getWAttr(findDirectChild(caminRPr, 'shd')!, 'fill')).toBe(expectedCaminFill);

    // Verify point-anchored comments (commentRangeStart immediately followed by commentRangeEnd after run)
    const commentsDom = parseXml(outCommentsXml);
    const commentNodes = getElementsByLocalName(commentsDom, 'comment');
    expect(commentNodes.length).toBe(1 + analysis.occurrences.length);

    const rangeStarts = getElementsByLocalName(docDom, 'commentRangeStart');
    const newRangeStart = rangeStarts.find((el) => getWAttr(el, 'id') === '1');
    expect(newRangeStart).toBeDefined();
    expect(getLocalName(newRangeStart!.nextSibling as Element)).toBe('commentRangeEnd');
    expect(getWAttr(newRangeStart!.nextSibling as Element, 'id')).toBe('1');
    expect(outCommentsXml).toContain('Nota previa del autor.');
    expect(outCommentsXml).toContain('Color del grupo:');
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

    // Replace bold "fui" -> "acudí"
    const irGroup = analysis.groups.find((g) => g.key === 'ir')!;
    const fuiOcc = irGroup.occurrences.find((o) => o.surface === 'fui')!;
    doc = await applyWordEditToDocx(doc, {
      paragraphIndex: fuiOcc.paragraphIndex,
      charStart: fuiOcc.charStart,
      charEnd: fuiOcc.charEnd,
      replacement: 'acudí',
    });

    expect(doc.paragraphs[1].text).toContain('Ayer acudí al parque');
    expect(doc.paragraphs[1].text).not.toContain('Ayer fui al parque');

    // Re-analyze and replace split-run italic "camin"+"aba" -> "paseaba"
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

    // After replacing caminaba -> paseaba, "camin" repetition is resolved!
    const afterAnalysis = analyzeDocumentRepetitions(doc.paragraphs, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 3,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 2,
    });
    expect(afterAnalysis.groups.map((g) => g.key)).toEqual(['ir']);

    // Export and inspect final XML: both edits and original bold/italic formatting remain intact
    const exportedBytes = await exportAnnotatedDocx(doc, afterAnalysis.groups, {
      includeHighlights: true,
      highlightStyle: 'shd',
      includeComments: true,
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
});
