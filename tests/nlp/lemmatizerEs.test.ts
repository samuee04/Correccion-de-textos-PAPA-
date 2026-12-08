import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { beforeAll, describe, expect, it } from 'vitest';
import { createLemmatizerFromText, SpanishLemmatizer } from '../../src/core/nlp/lemmatizerEs';

let lemmatizer: SpanishLemmatizer;

beforeAll(() => {
  const dictPath = path.resolve(process.cwd(), 'public', 'data', 'lemmas-es.bin');
  const gzBytes = fs.readFileSync(dictPath);
  const tsvText = zlib.gunzipSync(gzBytes).toString('utf8');
  lemmatizer = createLemmatizerFromText(tsvText);
});

describe('Spanish Lemmatizer (dictionary + enclitics + Snowball fallback)', () => {
  it('loads full Spanish morphological dictionary', () => {
    expect(lemmatizer.lemmaCount).toBeGreaterThan(50000);
    expect(lemmatizer.formCount).toBeGreaterThan(400000);
  });

  it('lemmatizes irregular verbs accurately', () => {
    expect(lemmatizer.lemmatize('fui')).toBe('ir');
    expect(lemmatizer.lemmatize('iba')).toBe('ir');
    expect(lemmatizer.lemmatize('vamos')).toBe('ir');

    expect(lemmatizer.lemmatize('hice')).toBe('hacer');
    expect(lemmatizer.lemmatize('hecho')).toBe('hacer');
    expect(lemmatizer.lemmatize('haría')).toBe('hacer');

    expect(lemmatizer.lemmatize('dijo')).toBe('decir');
    expect(lemmatizer.lemmatize('dicho')).toBe('decir');

    expect(lemmatizer.lemmatize('puso')).toBe('poner');
    expect(lemmatizer.lemmatize('puesto')).toBe('poner');

    expect(lemmatizer.lemmatize('tuvo')).toBe('tener');
    expect(lemmatizer.lemmatize('tiene')).toBe('tener');

    expect(lemmatizer.lemmatize('supe')).toBe('saber');
    expect(lemmatizer.lemmatize('sabía')).toBe('saber');
  });

  it('decomposes Spanish enclitic pronouns', () => {
    expect(lemmatizer.lemmatize('mirándolo')).toBe('mirar');
    expect(lemmatizer.lemmatize('decírmelo')).toBe('decir');
    expect(lemmatizer.lemmatize('siéntate')).toBe('sentar');
    expect(lemmatizer.lemmatize('dímelo')).toBe('decir');
    expect(lemmatizer.lemmatize('vámonos')).toBe('ir');
  });

  it('handles irregular plurals and adjective inflection', () => {
    expect(lemmatizer.lemmatize('luces')).toBe('luz');
    expect(lemmatizer.lemmatize('felices')).toBe('feliz');
    expect(lemmatizer.lemmatize('viejas')).toBe('viejo');
  });

  it('keeps functional words and nouns distinct without false merges', () => {
    expect(lemmatizer.lemmatize('para')).toBe('para');
    expect(lemmatizer.lemmatize('como')).toBe('como');
    expect(lemmatizer.lemmatize('sobre')).toBe('sobre');
    expect(lemmatizer.lemmatize('vino')).toBe('vino');
  });

  it('groups lexical family derivatives via Snowball root key', () => {
    const r1 = lemmatizer.getRootKey('caminar');
    const r2 = lemmatizer.getRootKey('caminaba');
    const r3 = lemmatizer.getRootKey('caminante');
    expect(r1).toBe(r2);
    expect(r1).toBe(r3);
  });
});
