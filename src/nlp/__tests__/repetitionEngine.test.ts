import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { beforeAll, describe, expect, it } from 'vitest';
import { AnalysisConfig, DocParagraph, PALETTE } from '../../types';
import { createLemmatizerFromText, SpanishLemmatizer } from '../lemmatizerEs';
import { analyzeDocumentRepetitions, splitSpanishSentenceSpans } from '../repetitionEngine';
import { createDefaultStopwordsSet } from '../stopwordsEs';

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

describe('Spanish repetition engine', () => {
  const stopwords = createDefaultStopwordsSet();

  it('splits Spanish sentences while respecting abbreviations like Sr., Dr., etc.', () => {
    const text = 'El Sr. García visitó al Dr. López, etc. Luego volvió a casa. ¿Qué pasó después? ¡Nada!';
    const spans = splitSpanishSentenceSpans(text);
    expect(spans.length).toBe(3);
    expect(text.slice(spans[0].start, spans[0].end)).toBe(
      'El Sr. García visitó al Dr. López, etc. Luego volvió a casa.'
    );
  });

  it('detects irregular verb repetitions in lemma mode within a paragraph', () => {
    const paras = makeParagraphs([
      'Ayer fui al mercado. Más tarde iba hacia la plaza y decidí ir al teatro.',
    ]);
    const config: AnalysisConfig = {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'lemma',
      minWordLength: 2,
    };

    const result = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, config);
    const irGroup = result.groups.find((g) => g.key === 'ir');
    expect(irGroup).toBeDefined();
    expect(irGroup!.occurrences.map((o) => o.surface)).toEqual(['fui', 'iba', 'ir']);
  });

  it('respects exact vs lemma vs root detection modes', () => {
    const paras = makeParagraphs([
      'La casa vieja tenía luz. Otras luces iluminaban la vieja plaza del caminante que empezó a caminar.',
    ]);

    const exactCfg: AnalysisConfig = {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'exact',
      minWordLength: 2,
    };
    const exactRes = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, exactCfg);
    expect(exactRes.groups.map((g) => g.key)).toEqual(['vieja']);

    const lemmaRes = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      ...exactCfg,
      detectionMode: 'lemma',
    });
    expect(lemmaRes.groups.map((g) => g.key).sort()).toEqual(['luz', 'viejo']);

    const rootRes = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      ...exactCfg,
      detectionMode: 'root',
    });
    const hasCaminarRoot = rootRes.groups.some(
      (g) => g.occurrences.some((o) => o.surface === 'caminante') &&
             g.occurrences.some((o) => o.surface === 'caminar')
    );
    expect(hasCaminarRoot).toBe(true);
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

    const cfgWindow2: AnalysisConfig = {
      scopeMode: 'sentences',
      sentenceWindow: 3,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'exact',
      minWordLength: 2,
    };

    const res = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, cfgWindow2);
    // Sentences 0 and 2 are delta=2 (within 3-sentence window), while sentence 5 is delta=3 (separate)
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

  it('excludes stopwords in both surface and lemma forms', () => {
    const paras = makeParagraphs(['Para el niño y para la ventana, era la casa y eran los árboles.']);
    const res = analyzeDocumentRepetitions(paras, lemmatizer, stopwords, {
      scopeMode: 'paragraph',
      sentenceWindow: 2,
      wordWindow: 50,
      minOccurrences: 2,
      detectionMode: 'lemma',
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

    // Check strictly non-overlapping occurrences
    for (let i = 1; i < res.occurrences.length; i++) {
      const prev = res.occurrences[i - 1];
      const curr = res.occurrences[i];
      if (prev.paragraphIndex === curr.paragraphIndex) {
        expect(prev.charEnd).toBeLessThanOrEqual(curr.charStart);
      }
    }
  });
});
