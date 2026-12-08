import {
  AnalysisConfig,
  DocParagraph,
  MatchKind,
  Occurrence,
  PALETTE,
  RepetitionGroup,
} from '../../types';
import { SpanishLemmatizer } from './lemmatizerEs';

export interface TokenizedWord {
  paragraphIndex: number;
  charStart: number;
  charEnd: number;
  surface: string;
  normalized: string;
  lemma: string;
  root: string;
  wordIndex: number;
  sentenceIndex: number;
}

export interface AnalysisResult {
  groups: RepetitionGroup[];
  occurrences: Occurrence[];
  totalWords: number;
  sentenceCount: number;
}

const WORD_REGEX = /\p{L}+(?:['’-]\p{L}+)*/gu;

const ABBREVIATIONS = new Set([
  'sr', 'sra', 'srta', 'dr', 'dra', 'd', 'dña', 'ud', 'uds', 'vd', 'vds',
  'etc', 'p', 'pp', 'ej', 'pág', 'págs', 'núm', 'cap', 'vol', 'art',
  'prof', 'ing', 'lic', 'atte', 'aprox', 'tel', 'av', 'avda', 'c',
  'ee', 'uu', 'a', 'c', 'm', 's',
]);

interface SentenceSpan {
  start: number;
  end: number;
}

/**
 * Splits a Spanish paragraph into sentence character spans, preserving
 * common abbreviations (Sr., Dr., etc.), ellipses, guillemets, and ¿...? / ¡...!
 */
export function splitSpanishSentenceSpans(text: string): SentenceSpan[] {
  if (!text.trim()) return [];

  const spans: SentenceSpan[] = [];
  let currentStart = 0;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch !== '.' && ch !== '!' && ch !== '?') continue;

    // Handle ellipsis "..." or multiple "!!" / "??"
    if (ch === '.' && text[i + 1] === '.') {
      while (i + 1 < text.length && text[i + 1] === '.') {
        i++;
      }
      // Treat ellipsis as sentence end only if followed by space + uppercase / opening punctuation
      const afterEllipsis = text.slice(i + 1).match(/^[»"')\]\s]+([A-ZÁÉÍÓÚÜÑ¿¡])/);
      if (!afterEllipsis) continue;
    }

    while (i + 1 < text.length && (text[i + 1] === '!' || text[i + 1] === '?')) {
      i++;
    }

    // Check abbreviation before a single period
    if (ch === '.') {
      const before = text.slice(currentStart, i);
      const wordMatch = before.match(/(\p{L}+)$/u);
      if (wordMatch && ABBREVIATIONS.has(wordMatch[1].toLowerCase())) {
        continue;
      }
      // Decimal numbers or initials like "J. R."
      if (/\d$/.test(before) && /^\d/.test(text.slice(i + 1))) {
        continue;
      }
    }

    // Consume trailing closing quotes/parentheses
    let endPos = i + 1;
    while (endPos < text.length && /[»"')\]\u201D\u2019]/.test(text[endPos])) {
      endPos++;
    }

    // Ensure boundary is at end of text or followed by whitespace
    if (endPos < text.length && !/\s/.test(text[endPos])) {
      continue;
    }

    spans.push({ start: currentStart, end: endPos });
    currentStart = endPos;
    while (currentStart < text.length && /\s/.test(text[currentStart])) {
      currentStart++;
    }
    i = Math.max(i, currentStart - 1);
  }

  if (currentStart < text.length && text.slice(currentStart).trim().length > 0) {
    spans.push({ start: currentStart, end: text.length });
  }

  return spans.length > 0 ? spans : [{ start: 0, end: text.length }];
}

export function tokenizeDocument(
  paragraphs: DocParagraph[],
  lemmatizer: SpanishLemmatizer
): { tokens: TokenizedWord[]; totalWords: number; sentenceCount: number } {
  const tokens: TokenizedWord[] = [];
  let globalWordIndex = 0;
  let globalSentenceIndex = 0;

  for (const para of paragraphs) {
    const sentenceSpans = splitSpanishSentenceSpans(para.text);
    const paraSentenceBase = globalSentenceIndex;
    if (sentenceSpans.length > 0) {
      globalSentenceIndex += sentenceSpans.length;
    } else if (para.text.trim().length > 0) {
      globalSentenceIndex += 1;
    }

    let spanCursor = 0;
    WORD_REGEX.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = WORD_REGEX.exec(para.text)) !== null) {
      const surface = match[0];
      const charStart = match.index;
      const charEnd = charStart + surface.length;
      const normalized = surface.toLowerCase();

      while (
        spanCursor + 1 < sentenceSpans.length &&
        charStart >= sentenceSpans[spanCursor].end
      ) {
        spanCursor++;
      }

      const resolved = lemmatizer.resolve(normalized);

      tokens.push({
        paragraphIndex: para.index,
        charStart,
        charEnd,
        surface,
        normalized,
        lemma: resolved.lemma,
        root: resolved.root,
        wordIndex: globalWordIndex,
        sentenceIndex: paraSentenceBase + spanCursor,
      });

      globalWordIndex++;
    }
  }

  return {
    tokens,
    totalWords: globalWordIndex,
    sentenceCount: globalSentenceIndex,
  };
}

function getKeyForToken(token: TokenizedWord, mode: AnalysisConfig['detectionMode']): string {
  if (mode === 'exact') {
    return token.normalized;
  }
  // Unified single-pass key:
  // Use Snowball lexical root when >= 4 chars (unifies caminar/caminaba/caminante/camino),
  // and full lemma when root < 4 chars (unifies fui/iba/ir, hice/hecho/hacer, luz/luces,
  // casa/casas without falsely colliding short stems like casa vs caso -> "cas").
  return token.root.length >= 4 ? token.root : token.lemma;
}

function inferMatchKind(cluster: TokenizedWord[]): MatchKind {
  const uniqueNormalized = new Set(cluster.map((t) => t.normalized));
  if (uniqueNormalized.size <= 1) {
    return 'exact';
  }
  const uniqueLemmas = new Set(cluster.map((t) => t.lemma));
  if (uniqueLemmas.size <= 1) {
    return 'lemma';
  }
  return 'root';
}

function buildDisplayLabel(
  key: string,
  cluster: TokenizedWord[],
  matchKind: MatchKind
): string {
  if (matchKind === 'exact') {
    return cluster[0].normalized;
  }
  if (matchKind === 'lemma') {
    return cluster[0].lemma;
  }
  // Root match with multiple lemmas: display the most frequent (tie-break shortest) lemma + root hint
  const lemmaCounts = new Map<string, number>();
  for (const tok of cluster) {
    lemmaCounts.set(tok.lemma, (lemmaCounts.get(tok.lemma) ?? 0) + 1);
  }
  const bestLemma = [...lemmaCounts.entries()].sort((a, b) => {
    if (b[1] !== a[1]) return b[1] - a[1];
    if (a[0].length !== b[0].length) return a[0].length - b[0].length;
    return a[0].localeCompare(b[0], 'es');
  })[0][0];

  return bestLemma === key ? key : `${bestLemma} (raíz «${key}-»)`;
}

function buildScopeSummary(cluster: TokenizedWord[], config: AnalysisConfig): string {
  if (config.scopeMode === 'paragraph') {
    return `Párrafo ${cluster[0].paragraphIndex + 1}`;
  }
  const firstPara = cluster[0].paragraphIndex + 1;
  const lastPara = cluster[cluster.length - 1].paragraphIndex + 1;
  const paraPart = firstPara === lastPara ? `Párrafo ${firstPara}` : `Párrafos ${firstPara}–${lastPara}`;
  if (config.scopeMode === 'sentences') {
    const sentSpan = cluster[cluster.length - 1].sentenceIndex - cluster[0].sentenceIndex + 1;
    return `${paraPart} (${sentSpan} ${sentSpan === 1 ? 'oración' : 'oraciones'})`;
  }
  const wordSpan = cluster[cluster.length - 1].wordIndex - cluster[0].wordIndex + 1;
  return `${paraPart} (${wordSpan} palabras)`;
}

function clusterTokensByScope(
  items: TokenizedWord[],
  config: AnalysisConfig
): TokenizedWord[][] {
  if (items.length < config.minOccurrences) return [];
  const clusters: TokenizedWord[][] = [];

  if (config.scopeMode === 'paragraph') {
    let current: TokenizedWord[] = [items[0]];
    for (let i = 1; i < items.length; i++) {
      if (items[i].paragraphIndex === current[0].paragraphIndex) {
        current.push(items[i]);
      } else {
        if (current.length >= config.minOccurrences) clusters.push(current);
        current = [items[i]];
      }
    }
    if (current.length >= config.minOccurrences) clusters.push(current);
    return clusters;
  }

  if (config.scopeMode === 'sentences') {
    const maxDelta = Math.max(0, config.sentenceWindow - 1);
    let current: TokenizedWord[] = [items[0]];
    for (let i = 1; i < items.length; i++) {
      const prev = current[current.length - 1];
      if (items[i].sentenceIndex - prev.sentenceIndex <= maxDelta) {
        current.push(items[i]);
      } else {
        if (current.length >= config.minOccurrences) clusters.push(current);
        current = [items[i]];
      }
    }
    if (current.length >= config.minOccurrences) clusters.push(current);
    return clusters;
  }

  // Sliding window of N words
  const maxWordDelta = Math.max(1, config.wordWindow);
  let current: TokenizedWord[] = [items[0]];
  for (let i = 1; i < items.length; i++) {
    const prev = current[current.length - 1];
    if (items[i].wordIndex - prev.wordIndex <= maxWordDelta) {
      current.push(items[i]);
    } else {
      if (current.length >= config.minOccurrences) clusters.push(current);
      current = [items[i]];
    }
  }
  if (current.length >= config.minOccurrences) clusters.push(current);
  return clusters;
}

/**
 * Assigns colors greedily so neighboring repetition groups within ±40 words
 * avoid sharing the same pastel color.
 */
function assignAntiSaturationColors(groups: RepetitionGroup[]): void {
  const PROXIMITY_WORDS = 40;

  interface AssignedInterval {
    start: number;
    end: number;
    colorIndex: number;
  }
  const assigned: AssignedInterval[] = [];

  for (const group of groups) {
    const start = group.occurrences[0].wordIndex;
    const end = group.occurrences[group.occurrences.length - 1].wordIndex;

    const usedNearby = new Set<number>();
    for (const prev of assigned) {
      if (prev.end >= start - PROXIMITY_WORDS && prev.start <= end + PROXIMITY_WORDS) {
        usedNearby.add(prev.colorIndex);
      }
    }

    let chosen = 0;
    let foundFree = false;
    for (let c = 0; c < PALETTE.length; c++) {
      if (!usedNearby.has(c)) {
        chosen = c;
        foundFree = true;
        break;
      }
    }
    if (!foundFree) {
      // Pick the least recently colliding color
      for (let i = assigned.length - 1; i >= 0; i--) {
        if (usedNearby.has(assigned[i].colorIndex)) {
          chosen = (assigned[i].colorIndex + 1) % PALETTE.length;
          break;
        }
      }
    }

    group.colorIndex = chosen;
    assigned.push({ start, end, colorIndex: chosen });
  }
}

export function analyzeDocumentRepetitions(
  paragraphs: DocParagraph[],
  lemmatizer: SpanishLemmatizer,
  stopwords: Set<string>,
  config: AnalysisConfig
): AnalysisResult {
  const { tokens, totalWords, sentenceCount } = tokenizeDocument(paragraphs, lemmatizer);

  const byKey = new Map<string, TokenizedWord[]>();
  for (const tok of tokens) {
    if (tok.normalized.length < config.minWordLength) continue;
    if (stopwords.has(tok.normalized) || stopwords.has(tok.lemma)) continue;

    const key = getKeyForToken(tok, config.detectionMode);
    let bucket = byKey.get(key);
    if (!bucket) {
      bucket = [];
      byKey.set(key, bucket);
    }
    bucket.push(tok);
  }

  const groups: RepetitionGroup[] = [];

  for (const [key, items] of byKey.entries()) {
    const clusters = clusterTokensByScope(items, config);
    for (let cIdx = 0; cIdx < clusters.length; cIdx++) {
      const cluster = clusters[cIdx];
      const first = cluster[0];
      const groupId = `${config.detectionMode}::${key}::p${first.paragraphIndex}w${first.wordIndex}`;

      const uniqueFormsMap = new Map<string, string>();
      for (const tok of cluster) {
        if (!uniqueFormsMap.has(tok.normalized)) {
          uniqueFormsMap.set(tok.normalized, tok.normalized);
        }
      }

      const occurrences: Occurrence[] = cluster.map((tok) => ({
        id: `${groupId}::p${tok.paragraphIndex}c${tok.charStart}`,
        paragraphIndex: tok.paragraphIndex,
        charStart: tok.charStart,
        charEnd: tok.charEnd,
        surface: tok.surface,
        normalized: tok.normalized,
        lemma: tok.lemma,
        root: tok.root,
        wordIndex: tok.wordIndex,
        sentenceIndex: tok.sentenceIndex,
        groupId,
      }));

      const matchKind = inferMatchKind(cluster);

      groups.push({
        id: groupId,
        key,
        displayLabel: buildDisplayLabel(key, cluster, matchKind),
        detectionMode: config.detectionMode,
        matchKind,
        colorIndex: 0,
        occurrences,
        uniqueForms: [...uniqueFormsMap.values()],
        firstParagraphIndex: first.paragraphIndex,
        firstWordIndex: first.wordIndex,
        scopeSummary: buildScopeSummary(cluster, config),
      });
    }
  }

  groups.sort((a, b) => a.firstWordIndex - b.firstWordIndex);
  assignAntiSaturationColors(groups);

  const allOccurrences = groups
    .flatMap((g) => g.occurrences)
    .sort((a, b) => {
      if (a.paragraphIndex !== b.paragraphIndex) return a.paragraphIndex - b.paragraphIndex;
      return a.charStart - b.charStart;
    });

  return {
    groups,
    occurrences: allOccurrences,
    totalWords,
    sentenceCount,
  };
}
