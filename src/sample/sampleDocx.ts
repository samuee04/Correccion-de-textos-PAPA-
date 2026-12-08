import JSZip from 'jszip';

const SAMPLE_DOCUMENT_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Capítulo I: La vieja casa del puerto</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Aquella mañana </w:t></w:r>
      <w:r><w:rPr><w:b/></w:rPr><w:t>fui</w:t></w:r>
      <w:r><w:t xml:space="preserve"> al muelle muy temprano, mientras el viento golpeaba la puerta de madera. Siempre </w:t></w:r>
      <w:r><w:rPr><w:i/></w:rPr><w:t>iba</w:t></w:r>
      <w:r><w:t xml:space="preserve"> al mismo rincón antes de que abrieran las barcas, porque prefería ir sin prisas y contemplar la luz sobre el agua.</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">El viejo farol iluminaba la vieja escalera de piedra. En la vieja plaza, las luces del amanecer parecían otra luz distinta, aunque todo el pueblo miraba el mar mirándolo en silencio.</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">«¿Qué hice ayer?», me pregunté sin recordar lo que había hecho en la reunión. Mi padre dijo que ya estaba dicho todo, pero nadie hizo caso de sus palabras cuando empezó a caminar por la caminata habitual.</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`;

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

const ROOT_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const DOC_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;

export async function createSampleSpanishDocxBytes(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES_XML);
  zip.file('_rels/.rels', ROOT_RELS_XML);
  zip.file('word/document.xml', SAMPLE_DOCUMENT_XML);
  zip.file('word/_rels/document.xml.rels', DOC_RELS_XML);
  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
