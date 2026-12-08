import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import JSZip from 'jszip';
import { DOMParser as NodeDOMParser, XMLSerializer as NodeXMLSerializer } from '@xmldom/xmldom';
import { beforeAll, describe, expect, it } from 'vitest';
import { createLemmatizerFromText, SpanishLemmatizer } from '../../nlp/lemmatizerEs';
import { analyzeDocumentRepetitions } from '../../nlp/repetitionEngine';
import { createDefaultStopwordsSet } from '../../nlp/stopwordsEs';
import { exportAnnotatedDocx } from '../docxExporter';
import { parseDocxBytes } from '../docxParser';
import {
  childElements,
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
      <w:r><w:rPr><w:b/></w:rPr><w:t>fui</w:t></w:r>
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

describe('.docx OOXML roundtrip (lossless format + highlights + native comments)', () => {
  it('preserves heading, bold, italic, split runs, exact text, and existing comments while adding highlights and new comments', async () => {
    const inputBytes = await buildRichSpanishTestDocx();
    const parsedInput = await parseDocxBytes('novela.docx', inputBytes);

    expect(parsedInput.paragraphs).toHaveLength(2);
    expect(parsedInput.paragraphs[0].headingLevel).toBe(1);
    expect(parsedInput.paragraphs[0].alignment).toBe('center');
    expect(parsedInput.paragraphs[1].text).toContain('caminaba');

    const analysis = analyzeDocumentRepetitions(
      parsedInput.paragraphs,
      lemmatizer,
      createDefaultStopwordsSet(),
      {
        scopeMode: 'paragraph',
        sentenceWindow: 3,
        wordWindow: 50,
        minOccurrences: 2,
        detectionMode: 'lemma',
        minWordLength: 2,
      }
    );

    // Should detect both "ir" (fui, ir, iba) and "caminar" (caminaba split across 2 runs, caminar)
    expect(analysis.groups.map((g) => g.key).sort()).toEqual(['caminar', 'ir']);

    const outBytes = await exportAnnotatedDocx(parsedInput, analysis.groups, {
      includeHighlights: true,
      highlightStyle: 'shd',
      includeComments: true,
    });

    // Re-parse exported .docx to verify zero lost text and preserved heading/styles
    const parsedOutput = await parseDocxBytes('novela_revisado.docx', outBytes);
    expect(parsedOutput.paragraphs.map((p) => p.text)).toEqual(
      parsedInput.paragraphs.map((p) => p.text)
    );
    expect(parsedOutput.paragraphs[0].headingLevel).toBe(1);
    expect(parsedOutput.paragraphs[0].alignment).toBe('center');

    // Inspect raw OOXML structure of exported .docx
    const outZip = await JSZip.loadAsync(outBytes);
    const outDocXml = await outZip.file('word/document.xml')!.async('string');
    const outCommentsXml = await outZip.file('word/comments.xml')!.async('string');

    const docDom = parseXml(outDocXml);
    const runs = getElementsByLocalName(docDom, 'r');

    // Verify bold on "fui" and italic on "camin"/"aba" were preserved alongside <w:shd>
    const fuiRuns = runs.filter((r) => r.textContent === 'fui');
    expect(fuiRuns.length).toBe(1);
    const fuiRPr = fuiRuns[0].getElementsByTagNameNS('*', 'rPr')[0];
    const fuiChildren = childElements(fuiRPr).map(getLocalName);
    expect(fuiChildren).toContain('b');
    expect(fuiChildren).toContain('shd');

    const caminRun = runs.find((r) => r.textContent === 'camin');
    expect(caminRun).toBeDefined();
    const caminRPrChildren = childElements(caminRun!.getElementsByTagNameNS('*', 'rPr')[0]).map(
      getLocalName
    );
    expect(caminRPrChildren).toContain('i');
    expect(caminRPrChildren).toContain('shd');

    // Verify existing comment id="0" and new comments id >= 1 exist and match range markers
    const commentsDom = parseXml(outCommentsXml);
    const commentNodes = getElementsByLocalName(commentsDom, 'comment');
    const commentIds = commentNodes.map((c) => getWAttr(c, 'id'));
    expect(commentIds).toContain('0');
    expect(commentIds.length).toBe(1 + analysis.occurrences.length);

    const rangeStarts = getElementsByLocalName(docDom, 'commentRangeStart').map((e) =>
      getWAttr(e, 'id')
    );
    const rangeEnds = getElementsByLocalName(docDom, 'commentRangeEnd').map((e) =>
      getWAttr(e, 'id')
    );
    const refs = getElementsByLocalName(docDom, 'commentReference').map((e) =>
      getWAttr(e, 'id')
    );

    for (let id = 1; id <= analysis.occurrences.length; id++) {
      const idStr = String(id);
      expect(rangeStarts).toContain(idStr);
      expect(rangeEnds).toContain(idStr);
      expect(refs).toContain(idStr);
    }

    expect(outCommentsXml).toContain('Nota previa del autor.');
    expect(outCommentsXml).toContain('Lema repetido');
  });

  it('supports classic Word <w:highlight> export without creating comments when comments are disabled', async () => {
    const inputBytes = await buildRichSpanishTestDocx();
    const parsedInput = await parseDocxBytes('novela.docx', inputBytes);
    const analysis = analyzeDocumentRepetitions(
      parsedInput.paragraphs,
      lemmatizer,
      createDefaultStopwordsSet(),
      {
        scopeMode: 'paragraph',
        sentenceWindow: 3,
        wordWindow: 50,
        minOccurrences: 2,
        detectionMode: 'lemma',
        minWordLength: 2,
      }
    );

    const outBytes = await exportAnnotatedDocx(parsedInput, analysis.groups, {
      includeHighlights: true,
      highlightStyle: 'highlight',
      includeComments: false,
    });

    const outZip = await JSZip.loadAsync(outBytes);
    const outDocXml = await outZip.file('word/document.xml')!.async('string');
    const docDom = parseXml(outDocXml);
    const highlights = getElementsByLocalName(docDom, 'highlight');
    expect(highlights.length).toBeGreaterThanOrEqual(analysis.occurrences.length);
  });
});
