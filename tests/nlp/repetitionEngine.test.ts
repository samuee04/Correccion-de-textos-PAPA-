import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { beforeAll, describe, expect, it } from 'vitest';
import { AnalysisConfig, DocParagraph, PALETTE } from '../../src/types';
import { createLemmatizerFromText, SpanishLemmatizer } from '../../src/core/nlp/lemmatizerEs';
import { analyzeDocumentRepetitions, splitSpanishSentenceSpans } from '../../src/core/nlp/repetitionEngine';
import {
  createAllCatalogStopwordsSet,
  createCategoryStopwordsSet,
} from '../../src/core/nlp/stopwordsEs';

let lemmatizer: SpanishLemmatizer;

function makeParagraphs(texts: string[]): DocParagraph[] {
  return texts.map((text, index) => ({
    index,
    xmlParagraphIndex: index,
    text,
    headingLevel: 0,
    alignment: 'left',
    segments: [
      {
        text,
        charStart: 0,
        charEnd: text.length,
        style: { bold: false, italic: false, underline: false },
      },
    ],
  }));
}

beforeAll(() => {
  const dictPath = path.resolve(process.cwd(), 'public', 'data', 'lemmas-es.bin');
  const gzBytes = fs.readFileSync(dictPath);
  const tsvText = zlib.gunzipSync(gzBytes).toString('utf8');
  lemmatizer = createLemmatizerFromText(tsvText);
});

describe('Spanish repetition engine (unified + exact modes)', () => {
  const stopwords = createAllCatalogStopwordsSet();

  it('splits Spanish sentences while respecting abbreviations like Sr., Dr., etc.', () => {
    const text =
      'El Sr. García visitó al Dr. López, etc. Luego volvió a casa. ¿Qué pasó después? ¡Nada!';
    const spans = splitSpanishSentenceSpans(text);
    expect(spans.length).toBe(3);
    expect(text.slice(spans[0].start, spans[0].end)).toBe(
      'El Sr. García visitó al Dr. López, etc. Luego volvió a casa.'
    );
  });

  it('detects exact words, irregular lemmas, and lexical roots in a single unified pass without duplicate marks', () => {
    const paras = makeParagraphs([
      'Ayer fui al mercado viejo y viejo era el puente. Más tarde iba con luces y otra luz al caminante que decidió caminar por el camino e ir al teatro.',
    ]);
    const config: AnalysisConfig = {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 2,
    };

    const result = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, config);

    // 1) Exact match: viejo / viejo
    const viejoGroup = result.groups.find((g) => g.uniqueForms.includes('viejo'));
    expect(viejoGroup).toBeDefined();
    expect(viejoGroup!.matchKind).toBe('exact');
    expect(viejoGroup!.occurrences).toHaveLength(2);

    // 2) Irregular verb lemma match: fui / iba / ir
    const irGroup = result.groups.find((g) => g.key === 'ir');
    expect(irGroup).toBeDefined();
    expect(irGroup!.matchKind).toBe('lemma');
    expect(irGroup!.occurrences.map((o) => o.surface)).toEqual(['fui', 'iba', 'ir']);

    // 3) Plural noun lemma match: luces / luz
    const luzGroup = result.groups.find((g) => g.key === 'luz');
    expect(luzGroup).toBeDefined();
    expect(luzGroup!.matchKind).toBe('lemma');
    expect(luzGroup!.occurrences.map((o) => o.surface)).toEqual(['luces', 'luz']);

    // 4) Lexical root match: caminante / caminar / camino
    const caminGroup = result.groups.find((g) => g.key === 'camin');
    expect(caminGroup).toBeDefined();
    expect(caminGroup!.matchKind).toBe('root');
    expect(caminGroup!.occurrences.map((o) => o.surface)).toEqual([
      'caminante',
      'caminar',
      'camino',
    ]);

    // Ensure every occurrence span is strictly unique (no overlapping duplicate marks)
    const spanSet = new Set(result.occurrences.map((o) => `${o.paragraphIndex}:${o.charStart}-${o.charEnd}`));
    expect(spanSet.size).toBe(result.occurrences.length);
  });

  it('does not falsely merge short 3-letter stems like casa vs caso in unified mode, while grouping casa/casas', () => {
    const paras = makeParagraphs(['La casa tenía otras casas, pero ese caso era distinto.']);
    const result = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 3,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 2,
    });

    expect(result.groups).toHaveLength(1);
    expect(result.groups[0].key).toBe('casa');
    expect(result.groups[0].occurrences.map((o) => o.surface)).toEqual(['casa', 'casas']);
  });

  it('supports exact-only mode when selected', () => {
    const paras = makeParagraphs([
      'La casa vieja tenía luz. Otras luces iluminaban la vieja plaza del caminante que empezó a caminar.',
    ]);

    const exactRes = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'exact',
      minWordLength: 2,
    });
    expect(exactRes.groups.map((g) => g.key)).toEqual(['vieja']);
    expect(exactRes.groups[0].matchKind).toBe('exact');
  });

  it('supports N-sentence sliding window across paragraph boundaries', () => {
    const paras = makeParagraphs([
      'La montaña nevada brillaba.',
      'El valle dormía tranquilo.',
      'Otra montaña esperaba el alba.',
      'Un río lejano cantaba.',
      'La nieve cubría la senda.',
      'Aquella montaña parecía eterna.',
    ]);

    const res = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'sentences',
      sentenceWindow: 3,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'exact',
      minWordLength: 2,
    });
    expect(res.groups.length).toBe(1);
    expect(res.groups[0].key).toBe('montaña');
    expect(res.groups[0].occurrences.length).toBe(2);
  });

  it('supports sliding window of N words and minOccurrences threshold', () => {
    const paras = makeParagraphs([
      'El barco zarpó temprano. Alfa beta gamma delta épsilon zeta eta theta. El barco regresó pronto. Lunes martes miércoles jueves viernes sábado domingo enero febrero marzo abril mayo junio julio agosto septiembre. Otro barco esperaba.',
    ]);

    const narrowRes = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'words',
      sentenceWindow: 2,
      wordWindow: 15,
      minOccurrences: 2,
      detectionMode: 'exact',
      minWordLength: 2,
    });
    expect(narrowRes.groups.length).toBe(1);
    expect(narrowRes.groups[0].occurrences.length).toBe(2);

    const threshold3Res = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'words',
      sentenceWindow: 2,
      wordWindow: 25,
      minOccurrences: 3,
      detectionMode: 'exact',
      minWordLength: 2,
    });
    expect(threshold3Res.groups.length).toBe(1);
    expect(threshold3Res.groups[0].occurrences.length).toBe(3);
  });

  it('detects functional repetitions when stopwords list is empty, and filters them when categories are activated', () => {
    const paras = makeParagraphs(['Para el niño y para la ventana, era la casa y el árbol.']);

    // With empty stopwords, "para", "el", "la", "y" are all detected
    const emptyRes = analyzeDocumentRepetitions(paras, lemmatizer, new Set(), {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 1,
    });
    expect(emptyRes.groups.map((g) => g.key)).toContain('para');
    expect(emptyRes.groups.map((g) => g.key)).toContain('el');

    // Activate only articles + prepositions: "el", "la", "para" disappear, while "y" stays detected
    const catStopwords = createCategoryStopwordsSet(['articles', 'prepositions']);
    const filteredRes = analyzeDocumentRepetitions(paras, lemmatizer, catStopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 1,
    });
    expect(filteredRes.groups.map((g) => g.key)).toEqual(['y']);
  });

  it('excludes stopwords in both surface and lemma forms', () => {
    const paras = makeParagraphs(['Para el niño y para la ventana, era la casa y eran los árboles.']);
    const res = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'unified',
      minWordLength: 2,
    });
    expect(res.groups).toHaveLength(0);
  });

  it('assigns non-colliding pastel colors to adjacent groups and avoids overlaps', () => {
    const paras = makeParagraphs([
      'Sol luna mar viento cielo. Sol luna mar viento cielo.',
    ]);
    const res = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'exact',
      minWordLength: 2,
    });
    expect(res.groups.length).toBe(5);
    const usedColors = new Set(res.groups.map((g) => g.colorIndex));
    expect(usedColors.size).toBe(5);
    for (const c of usedColors) {
      expect(c).toBeGreaterThanOrEqual(0);
      expect(c).toBeLessThan(PALETTE.length);
    }

    for (let i = 1; i < res.occurrences.length; i++) {
      const prev = res.occurrences[i - 1];
      const curr = res.occurrences[i];
      if (prev.paragraphIndex === curr.paragraphIndex) {
        expect(prev.charEnd).toBeLessThanOrEqual(curr.charStart);
      }
    }
  });
});
