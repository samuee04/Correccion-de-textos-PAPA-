/**
 * Faithful TypeScript implementation of the Snowball Spanish stemming algorithm
 * (http://snowballstem.org/algorithms/spanish/stemmer.html).
 *
 * Used both as an out-of-vocabulary fallback and for the "Lemas + familia léxica"
 * detection mode (e.g., grouping "caminar", "caminata", "caminante").
 */

const VOWELS = new Set(['a', 'e', 'i', 'o', 'u', 'á', 'é', 'í', 'ó', 'ú', 'ü']);

function isVowel(ch: string): boolean {
  return VOWELS.has(ch);
}

function removeAcuteAccents(s: string): string {
  return s
    .replace(/á/g, 'a')
    .replace(/é/g, 'e')
    .replace(/í/g, 'i')
    .replace(/ó/g, 'o')
    .replace(/ú/g, 'u');
}

function findRegions(word: string): { r1: number; r2: number; rv: number } {
  const len = word.length;
  let r1 = len;
  let r2 = len;
  let rv = len;

  for (let i = 1; i < len; i++) {
    if (!isVowel(word[i]) && isVowel(word[i - 1])) {
      r1 = i + 1;
      break;
    }
  }

  for (let i = r1 + 1; i < len; i++) {
    if (!isVowel(word[i]) && isVowel(word[i - 1])) {
      r2 = i + 1;
      break;
    }
  }

  if (len >= 3) {
    if (!isVowel(word[1])) {
      for (let i = 2; i < len; i++) {
        if (isVowel(word[i])) {
          rv = i + 1;
          break;
        }
      }
    } else if (isVowel(word[0]) && isVowel(word[1])) {
      for (let i = 2; i < len; i++) {
        if (!isVowel(word[i])) {
          rv = i + 1;
          break;
        }
      }
    } else {
      rv = 3;
    }
  }

  return { r1, r2, rv };
}

function endsWithAny(word: string, suffixes: readonly string[]): string | null {
  for (const suffix of suffixes) {
    if (word.endsWith(suffix)) return suffix;
  }
  return null;
}

const STEP0_PRONOUNS = [
  'selas', 'selos', 'sela', 'selo', 'las', 'les', 'los', 'nos', 'me', 'se', 'la', 'le', 'lo',
];

const STEP0_AFTER_STRESSED = ['iéndo', 'ándo', 'ár', 'ér', 'ír'];
const STEP0_AFTER_UNSTRESSED = ['ando', 'iendo', 'ar', 'er', 'ir'];

const STEP1_GROUP_A = [
  'amientos', 'imientos', 'amiento', 'imiento',
  'anzas', 'ismos', 'ables', 'ibles', 'istas',
  'anza', 'icos', 'icas', 'ismo', 'able', 'ible', 'ista',
  'osos', 'osas', 'ico', 'ica', 'oso', 'osa',
];
const STEP1_GROUP_B = [
  'aciones', 'uciones', 'adoras', 'adores', 'ancias',
  'ación', 'ución', 'adora', 'antes', 'ancia',
  'ador', 'ante',
];
const STEP1_GROUP_C = ['ologías', 'ología'];
const STEP1_GROUP_D = ['uciones', 'ución'];
const STEP1_GROUP_E = ['encias', 'encia'];
const STEP1_GROUP_F = ['amente'];
const STEP1_GROUP_G = ['mente'];
const STEP1_GROUP_H = ['idades', 'idad'];
const STEP1_GROUP_I = ['ivos', 'ivas', 'ivo', 'iva'];

const ALL_STEP1_SUFFIXES = [
  ...STEP1_GROUP_A,
  ...STEP1_GROUP_B,
  ...STEP1_GROUP_C,
  ...STEP1_GROUP_D,
  ...STEP1_GROUP_E,
  ...STEP1_GROUP_F,
  ...STEP1_GROUP_G,
  ...STEP1_GROUP_H,
  ...STEP1_GROUP_I,
].sort((a, b) => b.length - a.length);

const STEP2A_SUFFIXES = [
  'yeron', 'yendo', 'yamos', 'yais', 'yan', 'yen', 'yas', 'yes', 'ya', 'ye', 'yo', 'yó',
].sort((a, b) => b.length - a.length);

const STEP2B_GROUP1 = ['aríamos', 'eríamos', 'iríamos', 'iéramos', 'iésemos', 'aríais', 'eríais', 'iríais', 'ierais', 'ieseis', 'asteis', 'isteis', 'ábamos', 'aremos', 'eremos', 'iremos', 'arían', 'erían', 'irían', 'ieran', 'iesen', 'ieron', 'iendo', 'ieron', 'arías', 'erías', 'irías', 'ieras', 'ieses', 'abais', 'arais', 'aseis', 'íamos', 'aréis', 'eréis', 'iréis', 'aría', 'ería', 'iría', 'iera', 'iese', 'aban', 'aron', 'aran', 'asen', 'emos', 'ando', 'aste', 'iste', 'abas', 'adas', 'idas', 'aras', 'ases', 'íais', 'aría', 'arán', 'erán', 'irán', 'arás', 'erás', 'irás', 'ad', 'ed', 'id', 'an', 'en', 'es', 'ís', 'ió', 'ar', 'er', 'ir', 'as', 'ía', 'aba', 'ada', 'ida', 'ara', 'ase', 'aré', 'eré', 'iré', 'ía', 'ió', 'ado', 'ido', 'amos', 'imos', 'áis', 'ían', 'ías', 'ará', 'erá', 'irá'].sort((a, b) => b.length - a.length);

const STEP3_RESIDUAL = ['os', 'a', 'o', 'á', 'í', 'ó'];

export function snowballStemEs(input: string): string {
  let word = input.trim().toLowerCase();
  if (word.length <= 2) return removeAcuteAccents(word);

  const { r1, r2, rv } = findRegions(word);

  // Step 0: Attached pronoun
  for (const pron of STEP0_PRONOUNS) {
    if (word.endsWith(pron)) {
      const before = word.slice(0, word.length - pron.length);
      if (before.length >= rv) {
        const stressedMatch = endsWithAny(before, STEP0_AFTER_STRESSED);
        if (stressedMatch) {
          word = removeAcuteAccents(before);
          break;
        }
        const unstressedMatch = endsWithAny(before, STEP0_AFTER_UNSTRESSED);
        if (unstressedMatch) {
          word = before;
          break;
        }
        if (before.endsWith('yendo') && word.slice(0, word.length - pron.length - 5).endsWith('u')) {
          word = before;
          break;
        }
      }
    }
  }

  // Recompute regions after Step 0 if length changed
  const reg = findRegions(word);
  let step1Changed = false;

  // Step 1: Standard suffix removal
  const s1 = endsWithAny(word, ALL_STEP1_SUFFIXES);
  if (s1) {
    const stemPos = word.length - s1.length;
    if (STEP1_GROUP_A.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos);
        step1Changed = true;
      }
    } else if (STEP1_GROUP_B.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos);
        step1Changed = true;
        if (word.endsWith('ic') && word.length - 2 >= reg.r2) {
          word = word.slice(0, -2);
        }
      }
    } else if (STEP1_GROUP_C.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos) + 'log';
        step1Changed = true;
      }
    } else if (STEP1_GROUP_D.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos) + 'u';
        step1Changed = true;
      }
    } else if (STEP1_GROUP_E.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos) + 'ente';
        step1Changed = true;
      }
    } else if (STEP1_GROUP_F.includes(s1)) {
      if (stemPos >= reg.r1) {
        word = word.slice(0, stemPos);
        step1Changed = true;
        for (const extra of ['iv', 'os', 'ic', 'ad']) {
          if (word.endsWith(extra) && word.length - extra.length >= reg.r2) {
            word = word.slice(0, -extra.length);
            if (extra === 'iv' && word.endsWith('at') && word.length - 2 >= reg.r2) {
              word = word.slice(0, -2);
            }
            break;
          }
        }
      }
    } else if (STEP1_GROUP_G.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos);
        step1Changed = true;
        for (const extra of ['abil', 'ic', 'iv']) {
          if (word.endsWith(extra) && word.length - extra.length >= reg.r2) {
            word = word.slice(0, -extra.length);
            break;
          }
        }
      }
    } else if (STEP1_GROUP_H.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos);
        step1Changed = true;
        for (const extra of ['abil', 'ic', 'iv']) {
          if (word.endsWith(extra) && word.length - extra.length >= reg.r2) {
            word = word.slice(0, -extra.length);
            break;
          }
        }
      }
    } else if (STEP1_GROUP_I.includes(s1)) {
      if (stemPos >= reg.r2) {
        word = word.slice(0, stemPos);
        step1Changed = true;
        if (word.endsWith('at') && word.length - 2 >= reg.r2) {
          word = word.slice(0, -2);
        }
      }
    }
  }

  // Step 2a & 2b: Verb suffixes (only if Step 1 did not change word)
  if (!step1Changed) {
    let step2aChanged = false;
    const s2a = endsWithAny(word, STEP2A_SUFFIXES);
    if (s2a) {
      const stemPos = word.length - s2a.length;
      if (stemPos >= reg.rv && stemPos > 0 && word[stemPos - 1] === 'u') {
        word = word.slice(0, stemPos);
        step2aChanged = true;
      }
    }

    if (!step2aChanged) {
      if (
        (word.endsWith('en') || word.endsWith('es') || word.endsWith('éis') || word.endsWith('emos'))
      ) {
        const suf = endsWithAny(word, ['emos', 'éis', 'en', 'es'])!;
        const stemPos = word.length - suf.length;
        if (stemPos >= reg.rv) {
          word = word.slice(0, stemPos);
          if (word.endsWith('gu')) {
            word = word.slice(0, -1);
          }
        }
      } else {
        const s2b = endsWithAny(word, STEP2B_GROUP1);
        if (s2b) {
          const stemPos = word.length - s2b.length;
          if (stemPos >= reg.rv) {
            word = word.slice(0, stemPos);
          }
        }
      }
    }
  }

  // Step 3: Residual suffix
  const reg3 = findRegions(word);
  if (word.endsWith('e') || word.endsWith('é')) {
    const stemPos = word.length - 1;
    if (stemPos >= reg3.rv) {
      word = word.slice(0, stemPos);
      if (word.endsWith('u') && (word.endsWith('gu') || word.endsWith('qu')) && word.length - 1 >= reg3.rv) {
        word = word.slice(0, -1);
      }
    }
  } else {
    const s3 = endsWithAny(word, STEP3_RESIDUAL);
    if (s3 && word.length - s3.length >= reg3.rv) {
      word = word.slice(0, word.length - s3.length);
    }
  }

  void r1;
  void r2;
  return removeAcuteAccents(word);
}
