import { snowballStemEs } from './snowballEs';

export interface LemmaResolution {
  lemma: string;
  root: string;
  source: 'dict' | 'enclitic' | 'identity' | 'oov';
}

export interface SpanishLemmatizer {
  readonly formCount: number;
  readonly lemmaCount: number;
  lemmatize(word: string): string;
  resolve(word: string): LemmaResolution;
  getRootKey(word: string): string;
}

const COMPOUND_ENCLITICS = [
  'melo', 'mela', 'melos', 'melas', 'meles',
  'telo', 'tela', 'telos', 'telas', 'teles',
  'selo', 'sela', 'selos', 'selas', 'seles',
  'noslo', 'nosla', 'noslos', 'noslas', 'nosle',
  'oslo', 'osla', 'oslos', 'oslas', 'osle',
];

const SINGLE_ENCLITICS = [
  'nos', 'los', 'las', 'les', 'me', 'te', 'se', 'lo', 'la', 'le', 'os',
];

const ALL_ENCLITICS = [...COMPOUND_ENCLITICS, ...SINGLE_ENCLITICS];

// Imperatives of "decir" with clitics where bare "di" conflicts with "dar"
const DECIR_ENCLITIC_FORMS = new Set([
  'dime', 'dilo', 'dila', 'dile', 'dilos', 'dilas', 'diles', 'dinos',
  'dímelo', 'dímela', 'dímelos', 'dímelas',
  'díselo', 'dísela', 'díselos', 'díselas',
  'dínoslo', 'dínosla', 'dínoslos', 'dínoslas',
]);

function stripSpanishAcutes(s: string): string {
  return s
    .replace(/á/g, 'a')
    .replace(/é/g, 'e')
    .replace(/í/g, 'i')
    .replace(/ó/g, 'o')
    .replace(/ú/g, 'u');
}

function generateEncliticBaseCandidates(word: string): string[] {
  const candidates: string[] = [];
  for (const enc of ALL_ENCLITICS) {
    if (!word.endsWith(enc)) continue;
    const rawStem = word.slice(0, word.length - enc.length);
    if (rawStem.length < 2) continue;

    // 1. Direct stem & acute-restored stem (e.g. "mirándo" -> "mirando", "decír" -> "decir")
    candidates.push(rawStem);
    const noAcute = stripSpanishAcutes(rawStem);
    if (noAcute !== rawStem) {
      candidates.push(noAcute);
    }

    // 2. First-person plural "-mos + nos" drops the 's' -> "-monos" (e.g. "vámonos" -> "vamos", "sentémonos" -> "sentemos")
    if (enc === 'nos' && (rawStem.endsWith('mo') || rawStem.endsWith('mó'))) {
      const mos = stripSpanishAcutes(rawStem) + 's';
      candidates.push(mos);
    }

    // 3. Second-person plural imperative "-d + os" drops the 'd' (e.g. "sentaos" -> "sentad", "callaos" -> "callad")
    if (enc === 'os') {
      if (noAcute.endsWith('a') || noAcute.endsWith('e')) {
        candidates.push(noAcute + 'd');
      } else if (rawStem.endsWith('í')) {
        candidates.push(rawStem.slice(0, -1) + 'id');
      }
    }
  }
  return candidates;
}

export function createLemmatizerFromText(tsvText: string): SpanishLemmatizer {
  const formToLemma = new Map<string, string>();
  const knownLemmas = new Set<string>();

  const lines = tsvText.split(/\r?\n/);
  for (const line of lines) {
    if (!line) continue;
    const tabIdx = line.indexOf('\t');
    if (tabIdx <= 0) continue;
    const lemma = line.slice(0, tabIdx);
    const formsRaw = line.slice(tabIdx + 1);
    knownLemmas.add(lemma);
    const forms = formsRaw.split(',');
    for (const form of forms) {
      if (form) {
        formToLemma.set(form, lemma);
      }
    }
  }

  const lookupDirect = (w: string): string | null => {
    const mapped = formToLemma.get(w);
    if (mapped) return mapped;
    if (knownLemmas.has(w)) return w;
    return null;
  };

  const resolve = (input: string): LemmaResolution => {
    const w = input.toLowerCase();
    let source: LemmaResolution['source'] = 'oov';
    let lemma = w;

    if (DECIR_ENCLITIC_FORMS.has(w)) {
      lemma = 'decir';
      source = 'enclitic';
    } else {
      const directMapped = formToLemma.get(w);
      if (directMapped) {
        lemma = directMapped;
        source = 'dict';
      } else if (knownLemmas.has(w)) {
        lemma = w;
        source = 'identity';
      } else {
        // Try enclitic decomposition (e.g., mirándolo -> mirar, siéntate -> sentar)
        let matchedEnclitic: string | null = null;
        for (const cand of generateEncliticBaseCandidates(w)) {
          const hit = lookupDirect(cand);
          if (hit) {
            matchedEnclitic = hit;
            break;
          }
        }
        if (matchedEnclitic) {
          lemma = matchedEnclitic;
          source = 'enclitic';
        } else {
          // Light plural / -mente fallback only if candidate is verified in dictionary
          const fallbacks: string[] = [];
          if (w.endsWith('ces') && w.length > 4) {
            fallbacks.push(w.slice(0, -3) + 'z');
          }
          if (w.endsWith('es') && w.length > 4) {
            fallbacks.push(w.slice(0, -2));
          }
          if (w.endsWith('s') && w.length > 3) {
            fallbacks.push(w.slice(0, -1));
          }
          for (const fb of fallbacks) {
            const hit = lookupDirect(fb);
            if (hit) {
              lemma = hit;
              source = 'dict';
              break;
            }
          }
        }
      }
    }

    const stem = snowballStemEs(lemma);
    const root = stem.length >= 2 ? stem : stripSpanishAcutes(lemma);
    return { lemma, root, source };
  };

  return {
    formCount: formToLemma.size,
    lemmaCount: knownLemmas.size,
    lemmatize(word: string): string {
      return resolve(word).lemma;
    },
    resolve,
    getRootKey(word: string): string {
      return resolve(word).root;
    },
  };
}

export async function decompressGzipBytes(bytes: Uint8Array): Promise<string> {
  if (typeof DecompressionStream !== 'undefined') {
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    const stream = new Blob([copy.buffer]).stream().pipeThrough(new DecompressionStream('gzip'));
    const text = await new Response(stream).text();
    return text;
  }
  throw new Error('El navegador no soporta DecompressionStream para cargar el diccionario.');
}

export async function loadBrowserSpanishLemmatizer(
  url?: string
): Promise<SpanishLemmatizer> {
  const base =
    typeof import.meta !== 'undefined' && import.meta.env?.BASE_URL
      ? import.meta.env.BASE_URL
      : './';
  const resolvedUrl = url ?? `${base.endsWith('/') ? base : `${base}/`}data/lemmas-es.bin`;
  const response = await fetch(resolvedUrl);
  if (!response.ok) {
    throw new Error(`No se pudo cargar el diccionario español (${response.status}).`);
  }
  const buffer = await response.arrayBuffer();
  const text = await decompressGzipBytes(new Uint8Array(buffer));
  return createLemmatizerFromText(text);
}
