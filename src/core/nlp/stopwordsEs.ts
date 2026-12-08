export type StopwordCategoryId =
  | 'articles'
  | 'prepositions'
  | 'conjunctions'
  | 'pronouns'
  | 'determiners'
  | 'adverbs'
  | 'auxVerbs';

export interface StopwordCategory {
  id: StopwordCategoryId;
  label: string;
  description: string;
  words: readonly string[];
}

export interface StopwordsState {
  version: 2;
  categories: Record<StopwordCategoryId, string[]>;
  custom: string[];
}

export const STOPWORDS_STORAGE_KEY = 'corrector_repeticiones_stopwords_es_v2';

export const STOPWORD_CATEGORIES: readonly StopwordCategory[] = [
  {
    id: 'articles',
    label: 'Artículos y contracciones',
    description: 'el, la, los, las, lo, un, una, unos, unas, al, del',
    words: ['el', 'la', 'los', 'las', 'lo', 'un', 'una', 'unos', 'unas', 'al', 'del'],
  },
  {
    id: 'prepositions',
    label: 'Preposiciones',
    description: 'a, ante, bajo, con, contra, de, desde, en, entre, para, por, sin, sobre...',
    words: [
      'a', 'ante', 'bajo', 'cabe', 'con', 'contra', 'de', 'desde', 'durante',
      'en', 'entre', 'hacia', 'hasta', 'mediante', 'para', 'por', 'según', 'sin',
      'so', 'sobre', 'tras', 'versus', 'vía',
    ],
  },
  {
    id: 'conjunctions',
    label: 'Conjunciones y conectores básicos',
    description: 'y, e, ni, o, u, que, pero, mas, sino, aunque, porque, pues, si, como...',
    words: [
      'y', 'e', 'ni', 'o', 'u', 'que', 'pero', 'mas', 'sino', 'aunque',
      'porque', 'pues', 'si', 'como', 'cuando', 'donde', 'mientras',
    ],
  },
  {
    id: 'pronouns',
    label: 'Pronombres y posesivos',
    description: 'yo, tú, él, ella, me, te, se, nos, le, les, mi, tu, su, nuestro, quien, qué...',
    words: [
      'yo', 'tú', 'vos', 'usted', 'ustedes', 'él', 'ella', 'ello', 'ellos', 'ellas',
      'nosotros', 'nosotras', 'vosotros', 'vosotras',
      'me', 'te', 'se', 'nos', 'os', 'le', 'les',
      'mí', 'ti', 'sí', 'conmigo', 'contigo', 'consigo',
      'quien', 'quienes', 'cual', 'cuales', 'cuyo', 'cuya', 'cuyos', 'cuyas',
      'qué', 'quién', 'quiénes', 'cuál', 'cuáles', 'dónde', 'cuándo', 'cómo', 'cuánto',
      'mi', 'mis', 'tu', 'tus', 'su', 'sus',
      'nuestro', 'nuestra', 'nuestros', 'nuestras',
      'vuestro', 'vuestra', 'vuestros', 'vuestras',
      'mío', 'mía', 'míos', 'mías',
      'tuyo', 'tuya', 'tuyos', 'tuyas',
      'suyo', 'suya', 'suyos', 'suyas',
    ],
  },
  {
    id: 'determiners',
    label: 'Determinantes y demostrativos',
    description: 'este, esta, ese, esa, aquel, todo, mucho, poco, otro, mismo, algún, cada...',
    words: [
      'este', 'esta', 'estos', 'estas', 'esto',
      'ese', 'esa', 'esos', 'esas', 'eso',
      'aquel', 'aquella', 'aquellos', 'aquellas', 'aquello',
      'algo', 'alguien', 'algún', 'alguna', 'algunos', 'algunas',
      'nada', 'nadie', 'ningún', 'ninguna', 'ningunos', 'ningunas',
      'todo', 'toda', 'todos', 'todas',
      'otro', 'otra', 'otros', 'otras',
      'mismo', 'misma', 'mismos', 'mismas',
      'mucho', 'mucha', 'muchos', 'muchas',
      'poco', 'poca', 'pocos', 'pocas',
      'varios', 'varias', 'cada', 'ambos', 'ambas', 'demás',
    ],
  },
  {
    id: 'adverbs',
    label: 'Adverbios y marcadores frecuentes',
    description: 'no, sí, ya, muy, más, menos, tan, también, solo, aquí, allí, siempre, nunca...',
    words: [
      'no', 'sí', 'ya', 'muy', 'más', 'menos', 'tan', 'tanto', 'tanta', 'tantos', 'tantas',
      'también', 'tampoco', 'solo', 'sólo', 'aún', 'aun', 'todavía',
      'aquí', 'ahí', 'allí', 'allá', 'acá', 'entonces', 'luego', 'después', 'antes',
      'ahora', 'hoy', 'ayer', 'siempre', 'nunca', 'jamás', 'casi', 'bien', 'mal', 'así',
    ],
  },
  {
    id: 'auxVerbs',
    label: 'Verbos auxiliares y muy frecuentes',
    description: 'ser, estar, haber, tener, hacer (y sus formas conjugadas comunes)',
    words: [
      'ser', 'soy', 'eres', 'es', 'somos', 'sois', 'son',
      'era', 'eras', 'éramos', 'erais', 'eran',
      'fue', 'fueron', 'sea', 'seas', 'seamos', 'seáis', 'sean',
      'seré', 'será', 'serán', 'sería', 'sido', 'siendo',
      'haber', 'he', 'has', 'ha', 'hay', 'hemos', 'habéis', 'han',
      'había', 'habían', 'hubo', 'habrá', 'habría',
      'haya', 'hubiera', 'hubiese', 'habido', 'habiendo',
      'estar', 'estoy', 'estás', 'está', 'estamos', 'están',
      'estaba', 'estaban', 'estuvo', 'estuvieron', 'estado', 'estando',
      'tener', 'tengo', 'tienes', 'tiene', 'tenemos', 'tienen', 'tenía', 'tuvo', 'tenido',
      'hacer', 'hago', 'haces', 'hace', 'hacemos', 'hacen', 'hacía', 'hizo', 'hecho',
    ],
  },
];

const CATEGORY_MAP = new Map<StopwordCategoryId, StopwordCategory>(
  STOPWORD_CATEGORIES.map((cat) => [cat.id, cat])
);

export function createEmptyStopwordsState(): StopwordsState {
  return {
    version: 2,
    categories: {
      articles: [],
      prepositions: [],
      conjunctions: [],
      pronouns: [],
      determiners: [],
      adverbs: [],
      auxVerbs: [],
    },
    custom: [],
  };
}

export function buildActiveStopwordsSet(state: StopwordsState): Set<string> {
  const active = new Set<string>();
  for (const cat of STOPWORD_CATEGORIES) {
    for (const w of state.categories[cat.id] ?? []) {
      if (w) active.add(w.toLowerCase());
    }
  }
  for (const w of state.custom) {
    if (w) active.add(w.toLowerCase());
  }
  return active;
}

export function createCategoryStopwordsSet(categoryIds: readonly StopwordCategoryId[]): Set<string> {
  const out = new Set<string>();
  for (const id of categoryIds) {
    const cat = CATEGORY_MAP.get(id);
    if (!cat) continue;
    for (const w of cat.words) {
      out.add(w.toLowerCase());
    }
  }
  return out;
}

export function createAllCatalogStopwordsSet(): Set<string> {
  return createCategoryStopwordsSet(STOPWORD_CATEGORIES.map((c) => c.id));
}

export function toggleStopwordCategory(
  state: StopwordsState,
  categoryId: StopwordCategoryId
): StopwordsState {
  const cat = CATEGORY_MAP.get(categoryId);
  if (!cat) return state;

  const current = state.categories[categoryId] ?? [];
  const nextWords = current.length < cat.words.length ? [...cat.words] : [];

  return {
    ...state,
    categories: {
      ...state.categories,
      [categoryId]: nextWords,
    },
  };
}

export function toggleWordInCategory(
  state: StopwordsState,
  categoryId: StopwordCategoryId,
  word: string
): StopwordsState {
  const cat = CATEGORY_MAP.get(categoryId);
  const normalized = word.trim().toLowerCase();
  if (!cat || !cat.words.includes(normalized)) return state;

  const current = new Set(state.categories[categoryId] ?? []);
  if (current.has(normalized)) {
    current.delete(normalized);
  } else {
    current.add(normalized);
  }

  // Keep category catalog order for predictable display
  const ordered = cat.words.filter((w) => current.has(w));
  return {
    ...state,
    categories: {
      ...state.categories,
      [categoryId]: ordered,
    },
  };
}

export function addCustomStopwords(
  state: StopwordsState,
  words: readonly string[]
): StopwordsState {
  const next = new Set(state.custom);
  for (const raw of words) {
    const normalized = raw.trim().toLowerCase();
    if (normalized) {
      next.add(normalized);
    }
  }
  return {
    ...state,
    custom: [...next].sort((a, b) => a.localeCompare(b, 'es')),
  };
}

export function removeCustomStopword(state: StopwordsState, word: string): StopwordsState {
  const normalized = word.trim().toLowerCase();
  return {
    ...state,
    custom: state.custom.filter((w) => w !== normalized),
  };
}

export function clearCustomStopwords(state: StopwordsState): StopwordsState {
  return {
    ...state,
    custom: [],
  };
}

function sanitizeLoadedState(rawObj: unknown): StopwordsState | null {
  if (!rawObj || typeof rawObj !== 'object' || Array.isArray(rawObj)) {
    return null;
  }
  const obj = rawObj as Record<string, unknown>;
  if (obj.version !== 2) {
    return null;
  }
  if (!obj.categories || typeof obj.categories !== 'object' || Array.isArray(obj.categories)) {
    return null;
  }

  const rawCategories = obj.categories as Record<string, unknown>;
  const clean = createEmptyStopwordsState();

  for (const cat of STOPWORD_CATEGORIES) {
    const allowed = new Set(cat.words);
    const entry = rawCategories[cat.id];
    if (Array.isArray(entry)) {
      const validSet = new Set(
        entry
          .filter((item): item is string => typeof item === 'string')
          .map((w) => w.trim().toLowerCase())
          .filter((w) => allowed.has(w))
      );
      clean.categories[cat.id] = cat.words.filter((w) => validSet.has(w));
    }
  }

  if (Array.isArray(obj.custom)) {
    const customSet = new Set(
      obj.custom
        .filter((item): item is string => typeof item === 'string')
        .map((w) => w.trim().toLowerCase())
        .filter(Boolean)
    );
    clean.custom = [...customSet].sort((a, b) => a.localeCompare(b, 'es'));
  }

  return clean;
}

export function loadStopwordsState(
  storage?: Pick<Storage, 'getItem'> | null
): StopwordsState {
  try {
    const targetStorage =
      storage !== undefined
        ? storage
        : typeof localStorage !== 'undefined'
          ? localStorage
          : null;
    if (!targetStorage) {
      return createEmptyStopwordsState();
    }
    const raw = targetStorage.getItem(STOPWORDS_STORAGE_KEY);
    if (!raw) {
      return createEmptyStopwordsState();
    }
    const parsed: unknown = JSON.parse(raw);
    return sanitizeLoadedState(parsed) ?? createEmptyStopwordsState();
  } catch {
    return createEmptyStopwordsState();
  }
}

export function saveStopwordsState(
  state: StopwordsState,
  storage?: Pick<Storage, 'setItem'> | null
): void {
  try {
    const targetStorage =
      storage !== undefined
        ? storage
        : typeof localStorage !== 'undefined'
          ? localStorage
          : null;
    if (!targetStorage) return;
    targetStorage.setItem(STOPWORDS_STORAGE_KEY, JSON.stringify(state));
  } catch {
    // Ignore storage quota / security errors gracefully
  }
}

export function clearAllStopwordsState(
  storage?: Pick<Storage, 'setItem'> | null
): StopwordsState {
  const empty = createEmptyStopwordsState();
  saveStopwordsState(empty, storage);
  return empty;
}
