import { describe, expect, it } from 'vitest';
import {
  addCustomStopwords,
  buildActiveStopwordsSet,
  clearAllStopwordsState,
  clearCustomStopwords,
  createEmptyStopwordsState,
  loadStopwordsState,
  removeCustomStopword,
  saveStopwordsState,
  STOPWORD_CATEGORIES,
  STOPWORDS_STORAGE_KEY,
  toggleStopwordCategory,
  toggleWordInCategory,
} from '../../src/core/nlp/stopwordsEs';

function createMemoryStorage(initial: Record<string, string> = {}) {
  const store = new Map<string, string>(Object.entries(initial));
  return {
    getItem(key: string): string | null {
      return store.get(key) ?? null;
    },
    setItem(key: string, value: string): void {
      store.set(key, value);
    },
    rawMap: store,
  };
}

describe('Categorized Spanish stopwords & persistence', () => {
  it('starts completely empty by default when no saved configuration exists', () => {
    const empty = createEmptyStopwordsState();
    expect(buildActiveStopwordsSet(empty).size).toBe(0);

    const storage = createMemoryStorage();
    const loaded = loadStopwordsState(storage);
    expect(buildActiveStopwordsSet(loaded).size).toBe(0);
    expect(loaded.custom).toEqual([]);
  });

  it('toggles whole grammatical categories on and off and allows toggling individual words', () => {
    let state = createEmptyStopwordsState();

    state = toggleStopwordCategory(state, 'articles');
    const articlesCatalog = STOPWORD_CATEGORIES.find((c) => c.id === 'articles')!;
    expect(state.categories.articles).toEqual([...articlesCatalog.words]);
    expect(buildActiveStopwordsSet(state).has('el')).toBe(true);
    expect(buildActiveStopwordsSet(state).has('la')).toBe(true);

    // Toggle off one specific word inside the active category
    state = toggleWordInCategory(state, 'articles', 'el');
    expect(state.categories.articles).not.toContain('el');
    expect(state.categories.articles).toContain('la');

    // Toggle category again: since it was partial, completes the category
    state = toggleStopwordCategory(state, 'articles');
    expect(state.categories.articles).toEqual([...articlesCatalog.words]);

    // Toggle full category once more: empties it
    state = toggleStopwordCategory(state, 'articles');
    expect(state.categories.articles).toEqual([]);
    expect(buildActiveStopwordsSet(state).size).toBe(0);
  });

  it('manages custom words independently under custom section', () => {
    let state = createEmptyStopwordsState();
    state = addCustomStopwords(state, ['  Puerto ', 'casa', 'PUERTO', '']);
    expect(state.custom).toEqual(['casa', 'puerto']);
    expect(buildActiveStopwordsSet(state).has('puerto')).toBe(true);

    state = removeCustomStopword(state, 'casa');
    expect(state.custom).toEqual(['puerto']);

    state = clearCustomStopwords(state);
    expect(state.custom).toEqual([]);
  });

  it('persists and restores categories, partial selections, and custom words across reloads', () => {
    const storage = createMemoryStorage();
    let state = createEmptyStopwordsState();
    state = toggleStopwordCategory(state, 'prepositions');
    state = toggleWordInCategory(state, 'prepositions', 'para');
    state = addCustomStopwords(state, ['protagonista', 'capítulo']);
    saveStopwordsState(state, storage);

    const restored = loadStopwordsState(storage);
    expect(restored.categories.prepositions).toContain('de');
    expect(restored.categories.prepositions).not.toContain('para');
    expect(restored.custom).toEqual(['capítulo', 'protagonista']);

    const cleared = clearAllStopwordsState(storage);
    expect(buildActiveStopwordsSet(cleared).size).toBe(0);
    expect(buildActiveStopwordsSet(loadStopwordsState(storage)).size).toBe(0);
  });

  it('falls back safely to empty state when saved localStorage data is corrupted or legacy', () => {
    const invalidJson = createMemoryStorage({ [STOPWORDS_STORAGE_KEY]: '{broken json' });
    expect(buildActiveStopwordsSet(loadStopwordsState(invalidJson)).size).toBe(0);

    const wrongVersion = createMemoryStorage({
      [STOPWORDS_STORAGE_KEY]: JSON.stringify({ version: 1, words: ['el', 'la'] }),
    });
    expect(buildActiveStopwordsSet(loadStopwordsState(wrongVersion)).size).toBe(0);

    const malformedCategories = createMemoryStorage({
      [STOPWORDS_STORAGE_KEY]: JSON.stringify({
        version: 2,
        categories: { articles: ['el', 'not_in_catalog', 123] },
        custom: ['  miPalabra ', null],
      }),
    });
    const sanitized = loadStopwordsState(malformedCategories);
    expect(sanitized.categories.articles).toEqual(['el']);
    expect(sanitized.custom).toEqual(['mipalabra']);
  });
});
