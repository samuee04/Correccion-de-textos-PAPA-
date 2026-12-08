const STORAGE_KEY = 'corrector_repeticiones_stopwords_es_v1';

/**
 * Curated Spanish functional stopwords (articles, prepositions, conjunctions,
 * pronouns, possessives, demonstratives, basic adverbs, and copular/auxiliary verbs).
 *
 * IMPORTANT: Lexical verbs (including irregular "ir", "hacer", "decir", "tener",
 * "ver", "dar", "poner", "venir") are intentionally excluded so that literary
 * repetitions like "fui / iba / ir" are detected out of the box.
 */
export const DEFAULT_SPANISH_STOPWORDS: readonly string[] = [
  // Artículos y contracciones
  'el', 'la', 'los', 'las', 'lo', 'un', 'una', 'unos', 'unas', 'al', 'del',
  // Preposiciones
  'a', 'ante', 'bajo', 'cabe', 'con', 'contra', 'de', 'desde', 'durante',
  'en', 'entre', 'hacia', 'hasta', 'mediante', 'para', 'por', 'según', 'sin',
  'so', 'sobre', 'tras', 'versus', 'vía',
  // Conjunciones y nexos
  'y', 'e', 'ni', 'o', 'u', 'pero', 'mas', 'sino', 'aunque', 'porque',
  'pues', 'que', 'si', 'como', 'cuando', 'donde', 'mientras', 'aunque',
  // Pronombres personales, reflexivos y relativos
  'yo', 'tú', 'vos', 'usted', 'ustedes', 'él', 'ella', 'ello', 'ellos', 'ellas',
  'nosotros', 'nosotras', 'vosotros', 'vosotras',
  'me', 'te', 'se', 'nos', 'os', 'le', 'les', 'la', 'lo', 'las', 'los',
  'mí', 'ti', 'sí', 'conmigo', 'contigo', 'consigo',
  'quien', 'quienes', 'cual', 'cuales', 'cuyo', 'cuya', 'cuyos', 'cuyas',
  'qué', 'quién', 'quiénes', 'cuál', 'cuáles', 'dónde', 'cuándo', 'cómo', 'cuánto',
  // Posesivos
  'mi', 'mis', 'tu', 'tus', 'su', 'sus', 'nuestro', 'nuestra', 'nuestros', 'nuestras',
  'vuestro', 'vuestra', 'vuestros', 'vuestras', 'mío', 'mía', 'míos', 'mías',
  'tuyo', 'tuya', 'tuyos', 'tuyas', 'suyo', 'suya', 'suyos', 'suyas',
  // Demostrativos
  'este', 'esta', 'estos', 'estas', 'esto',
  'ese', 'esa', 'esos', 'esas', 'eso',
  'aquel', 'aquella', 'aquellos', 'aquellas', 'aquello',
  'éste', 'ésta', 'éstos', 'éstas', 'ése', 'ésa', 'ésos', 'ésas',
  'aquél', 'aquélla', 'aquéllos', 'aquéllas',
  // Indefinidos y cuantificadores muy comunes
  'algo', 'alguien', 'algún', 'alguna', 'algunos', 'algunas',
  'nada', 'nadie', 'ningún', 'ninguna', 'ningunos', 'ningunas',
  'todo', 'toda', 'todos', 'todas',
  'otro', 'otra', 'otros', 'otras',
  'mismo', 'misma', 'mismos', 'mismas',
  'mucho', 'mucha', 'muchos', 'muchas',
  'poco', 'poca', 'pocos', 'pocas',
  'varios', 'varias', 'cada', 'ambos', 'ambas', 'demás',
  // Adverbios muy frecuentes y marcadores básicos
  'no', 'sí', 'ya', 'muy', 'más', 'menos', 'tan', 'tanto', 'tanta', 'tantos', 'tantas',
  'también', 'tampoco', 'solo', 'sólo', 'aún', 'aun', 'todavía',
  'aquí', 'ahí', 'allí', 'allá', 'acá', 'entonces', 'luego', 'después', 'antes',
  'ahora', 'hoy', 'ayer', 'siempre', 'nunca', 'jamás', 'casi', 'bien', 'mal', 'así',
  // Verbo ser y haber (formas auxiliares/copulativas muy frecuentes)
  'ser', 'soy', 'eres', 'es', 'somos', 'sois', 'son',
  'era', 'eras', 'éramos', 'erais', 'eran',
  'fue', 'fueron', 'sea', 'seas', 'seamos', 'seáis', 'sean',
  'seré', 'serás', 'será', 'seremos', 'seréis', 'serán',
  'sería', 'serías', 'seríamos', 'seríais', 'serían', 'sido', 'siendo',
  'haber', 'he', 'has', 'ha', 'hay', 'hemos', 'habéis', 'han',
  'había', 'habías', 'habíamos', 'habíais', 'habían',
  'hube', 'hubiste', 'hubo', 'hubimos', 'hubisteis', 'hubieron',
  'habré', 'habrás', 'habrá', 'habremos', 'habréis', 'habrán',
  'habría', 'habrías', 'habríamos', 'habríais', 'habrían',
  'haya', 'hayas', 'hayamos', 'hayáis', 'hayan', 'hubiera', 'hubiese', 'habido', 'habiendo',
  // Estar (formas más frecuentes)
  'estar', 'estoy', 'estás', 'está', 'estamos', 'estáis', 'están',
  'estaba', 'estabas', 'estábamos', 'estabais', 'estaban',
  'estuvo', 'estuvieron', 'estado', 'estando',
];

export function createDefaultStopwordsSet(): Set<string> {
  return new Set(DEFAULT_SPANISH_STOPWORDS.map((w) => w.toLowerCase()));
}

export function loadStopwords(): Set<string> {
  try {
    if (typeof localStorage === 'undefined') {
      return createDefaultStopwordsSet();
    }
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) {
      return createDefaultStopwordsSet();
    }
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed)) {
      return new Set(
        parsed
          .filter((item): item is string => typeof item === 'string')
          .map((w) => w.trim().toLowerCase())
          .filter(Boolean)
      );
    }
  } catch {
    // Ignore storage errors and return defaults
  }
  return createDefaultStopwordsSet();
}

export function saveStopwords(words: Set<string>): void {
  try {
    if (typeof localStorage === 'undefined') return;
    const sorted = [...words].sort((a, b) => a.localeCompare(b, 'es'));
    localStorage.setItem(STORAGE_KEY, JSON.stringify(sorted));
  } catch {
    // Ignore storage errors
  }
}

export function resetStopwords(): Set<string> {
  const defaults = createDefaultStopwordsSet();
  saveStopwords(defaults);
  return defaults;
}
