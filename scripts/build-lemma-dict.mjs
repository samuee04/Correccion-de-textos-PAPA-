import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(__dirname, '..');
const OUTPUT_PATH = path.join(ROOT_DIR, 'public', 'data', 'lemmas-es.bin');
const SOURCE_URL =
  'https://raw.githubusercontent.com/michmech/lemmatization-lists/master/lemmatization-es.txt';

/**
 * Curated priority overrides for high-frequency irregular Spanish verb forms
 * and common ambiguous words where writers expect a consistent canonical lemma.
 */
const PRIORITY_OVERRIDES = new Map([
  // ir (fui/fuiste/fuimos/fueron/iba/voy/va...) — note: "fue" stays "ser" unless handled separately;
  // in Spanish literary editing "fui/iba/ir" are commonly grouped under "ir"
  ...[
    'fui',
    'fuiste',
    'fuimos',
    'fuisteis',
    'fueron',
    'iba',
    'ibas',
    'íbamos',
    'ibais',
    'iban',
    'voy',
    'vas',
    'va',
    'vamos',
    'vais',
    'van',
    'iré',
    'irás',
    'irá',
    'iremos',
    'iréis',
    'irán',
    'iría',
    'irías',
    'iríamos',
    'iríais',
    'irían',
    'yendo',
    'ido',
    'vaya',
    'vayas',
    'vayamos',
    'vayáis',
    'vayan',
  ].map((w) => [w, 'ir']),

  // hacer
  ...[
    'hice',
    'hiciste',
    'hizo',
    'hicimos',
    'hicisteis',
    'hicieron',
    'hecho',
    'hecha',
    'hechos',
    'hechas',
    'hago',
    'haces',
    'hace',
    'hacemos',
    'hacéis',
    'hacen',
    'hacía',
    'hacías',
    'hacíamos',
    'hacíais',
    'hacían',
    'haré',
    'harás',
    'hará',
    'haremos',
    'haréis',
    'harán',
    'haría',
    'harías',
    'haríamos',
    'haríais',
    'harían',
    'haz',
    'haga',
    'hagas',
    'hagamos',
    'hagáis',
    'hagan',
    'haciendo',
  ].map((w) => [w, 'hacer']),

  // decir
  ...[
    'dije',
    'dijiste',
    'dijo',
    'dijimos',
    'dijisteis',
    'dijeron',
    'dicho',
    'dicha',
    'dichos',
    'dichas',
    'digo',
    'dices',
    'dice',
    'decimos',
    'decís',
    'dicen',
    'decía',
    'decías',
    'decíamos',
    'decíais',
    'decían',
    'diré',
    'dirás',
    'dirá',
    'diremos',
    'diréis',
    'dirán',
    'diría',
    'dirías',
    'diríamos',
    'diríais',
    'dirían',
    'diga',
    'digas',
    'digamos',
    'digáis',
    'digan',
    'diciendo',
  ].map((w) => [w, 'decir']),

  // poner
  ...[
    'puse',
    'pusiste',
    'puso',
    'pusimos',
    'pusisteis',
    'pusieron',
    'puesto',
    'puesta',
    'puestos',
    'puestas',
    'pongo',
    'pones',
    'pone',
    'ponemos',
    'ponéis',
    'ponen',
    'ponía',
    'ponías',
    'poníamos',
    'poníais',
    'ponían',
    'pondré',
    'pondrás',
    'pondrá',
    'pondremos',
    'pondréis',
    'pondrán',
    'pondría',
    'pondrías',
    'pondríamos',
    'pondríais',
    'pondrían',
    'ponga',
    'pongas',
    'pongamos',
    'pongáis',
    'pongan',
    'poniendo',
  ].map((w) => [w, 'poner']),

  // tener
  ...[
    'tuve',
    'tuviste',
    'tuvo',
    'tuvimos',
    'tuvisteis',
    'tuvieron',
    'tengo',
    'tienes',
    'tiene',
    'tenemos',
    'tenéis',
    'tienen',
    'tenía',
    'tenías',
    'teníamos',
    'teníais',
    'tenían',
    'tendré',
    'tendrás',
    'tendrá',
    'tendremos',
    'tendréis',
    'tendrán',
    'tendría',
    'tendrías',
    'tendríamos',
    'tendríais',
    'tendrían',
    'tenga',
    'tengas',
    'tengamos',
    'tengáis',
    'tengan',
    'teniendo',
    'tenido',
  ].map((w) => [w, 'tener']),

  // venir (leaving "vino" as identity so the noun "vino" isn't falsely merged)
  ...[
    'vine',
    'viniste',
    'vinimos',
    'vinisteis',
    'vinieron',
    'vengo',
    'vienes',
    'viene',
    'venimos',
    'venís',
    'vienen',
    'venía',
    'venías',
    'veníamos',
    'veníais',
    'venían',
    'vendré',
    'vendrás',
    'vendrá',
    'vendremos',
    'vendréis',
    'vendrán',
    'vendría',
    'vendrías',
    'vendríamos',
    'vendríais',
    'vendrían',
    'venga',
    'vengas',
    'vengamos',
    'vengáis',
    'vengan',
    'viniendo',
    'venido',
  ].map((w) => [w, 'venir']),

  // poder
  ...[
    'pude',
    'pudiste',
    'pudo',
    'pudimos',
    'pudisteis',
    'pudieron',
    'puedo',
    'puedes',
    'puede',
    'podemos',
    'podéis',
    'pueden',
    'podía',
    'podías',
    'podíamos',
    'podíais',
    'podían',
    'podré',
    'podrás',
    'podrá',
    'podremos',
    'podréis',
    'podrán',
    'podría',
    'podrías',
    'podríamos',
    'podríais',
    'podrían',
    'pueda',
    'puedas',
    'podamos',
    'podáis',
    'puedan',
    'pudiendo',
    'podido',
  ].map((w) => [w, 'poder']),

  // querer
  ...[
    'quise',
    'quisiste',
    'quiso',
    'quisimos',
    'quisisteis',
    'quisieron',
    'quiero',
    'quieres',
    'quiere',
    'queremos',
    'queréis',
    'quieren',
    'quería',
    'querías',
    'queríamos',
    'queríais',
    'querían',
    'querré',
    'querrás',
    'querrá',
    'querremos',
    'querréis',
    'querrán',
    'querría',
    'querrías',
    'querríamos',
    'querríais',
    'querrían',
    'quiera',
    'quieras',
    'queramos',
    'queráis',
    'quieran',
    'queriendo',
    'querido',
  ].map((w) => [w, 'querer']),

  // saber
  ...[
    'supe',
    'supiste',
    'supo',
    'supimos',
    'supisteis',
    'supieron',
    'sé',
    'sabes',
    'sabe',
    'sabemos',
    'sabéis',
    'saben',
    'sabía',
    'sabías',
    'sabíamos',
    'sabíais',
    'sabían',
    'sabré',
    'sabrás',
    'sabrá',
    'sabremos',
    'sabréis',
    'sabrán',
    'sabría',
    'sabrías',
    'sabríamos',
    'sabríais',
    'sabrían',
    'sepa',
    'sepas',
    'sepamos',
    'sepáis',
    'sepan',
    'sabiendo',
    'sabido',
  ].map((w) => [w, 'saber']),

  // ver
  ...[
    'vi',
    'viste',
    'vio',
    'vimos',
    'visteis',
    'vieron',
    'visto',
    'vista',
    'vistos',
    'vistas',
    'veo',
    'ves',
    've',
    'vemos',
    'veis',
    'ven',
    'veía',
    'veías',
    'veíamos',
    'veíais',
    'veían',
    'veré',
    'verás',
    'verá',
    'veremos',
    'veréis',
    'verán',
    'vería',
    'verías',
    'veríamos',
    'veríais',
    'verían',
    'vea',
    'veas',
    'veamos',
    'veáis',
    'vean',
    'viendo',
  ].map((w) => [w, 'ver']),

  // dar
  ...[
    'di',
    'diste',
    'dio',
    'dimos',
    'disteis',
    'dieron',
    'doy',
    'das',
    'da',
    'damos',
    'dais',
    'dan',
    'daba',
    'dabas',
    'dábamos',
    'dabais',
    'daban',
    'daré',
    'darás',
    'dará',
    'daremos',
    'daréis',
    'darán',
    'daría',
    'darías',
    'daríamos',
    'daríais',
    'darían',
    'dé',
    'des',
    'demos',
    'deis',
    'den',
    'dando',
    'dado',
  ].map((w) => [w, 'dar']),

  // traer
  ...[
    'traje',
    'trajiste',
    'trajo',
    'trajimos',
    'trajisteis',
    'trajeron',
    'traigo',
    'traes',
    'trae',
    'traemos',
    'traéis',
    'traen',
    'traía',
    'traías',
    'traíamos',
    'traíais',
    'traían',
    'traeré',
    'traerá',
    'traería',
    'traiga',
    'trayendo',
    'traído',
  ].map((w) => [w, 'traer']),

  // oír
  ...[
    'oí',
    'oíste',
    'oyó',
    'oímos',
    'oísteis',
    'oyeron',
    'oigo',
    'oyes',
    'oye',
    'oímos',
    'oís',
    'oyen',
    'oía',
    'oías',
    'oíamos',
    'oíais',
    'oían',
    'oiré',
    'oirá',
    'oiría',
    'oiga',
    'oyendo',
    'oído',
  ].map((w) => [w, 'oír']),

  // dormir, morir, volver, abrir, escribir, romper
  ...['duermo', 'duermes', 'duerme', 'durmió', 'durmieron', 'durmiendo', 'dormido'].map((w) => [
    w,
    'dormir',
  ]),
  ...['muero', 'mueres', 'muere', 'murió', 'murieron', 'muerto', 'muerta', 'muertos', 'muertas'].map(
    (w) => [w, 'morir']
  ),
  ...['vuelvo', 'vuelves', 'vuelve', 'vuelven', 'vuelto', 'vuelta', 'vueltos', 'vueltas'].map(
    (w) => [w, 'volver']
  ),
  ...['abierto', 'abierta', 'abiertos', 'abiertas'].map((w) => [w, 'abrir']),
  ...['escrito', 'escrita', 'escritos', 'escritas'].map((w) => [w, 'escribir']),
  ...['roto', 'rota', 'rotos', 'rotas'].map((w) => [w, 'romper']),

  // Keep "mejor/mejores" under "mejor" rather than merging into "bueno"
  ['mejor', 'mejor'],
  ['mejores', 'mejor'],

  // Functional prepositions / conjunctions / adverbs kept as identity
  ...['para', 'como', 'sobre', 'entre', 'bajo', 'ante', 'tras', 'desde', 'hasta', 'sin', 'con', 'por', 'contra', 'según', 'hacia'].map(
    (w) => [w, w]
  ),
]);

function isInfinitive(lemma) {
  return (
    lemma.endsWith('ar') ||
    lemma.endsWith('er') ||
    lemma.endsWith('ir') ||
    lemma.endsWith('ír')
  );
}

function chooseBestLemma(token, candidates, allRawLemmas) {
  if (PRIORITY_OVERRIDES.has(token)) {
    return PRIORITY_OVERRIDES.get(token);
  }
  if (allRawLemmas.has(token) || candidates.includes(token)) {
    return token;
  }
  const sorted = [...new Set(candidates)].sort((a, b) => {
    // Prefer shorter base lemmas (e.g. "luz" over "lucir", "casa" over "casar")
    if (a.length !== b.length) return a.length - b.length;
    const aNonInf = isInfinitive(a) ? 1 : 0;
    const bNonInf = isInfinitive(b) ? 1 : 0;
    if (aNonInf !== bNonInf) return aNonInf - bNonInf;
    return a.localeCompare(b, 'es');
  });
  return sorted[0];
}

async function main() {
  console.log(`Descargando diccionario español desde ${SOURCE_URL}...`);
  const response = await fetch(SOURCE_URL);
  if (!response.ok) {
    throw new Error(`Error al descargar (${response.status} ${response.statusText})`);
  }
  const text = await response.text();
  const lines = text.split(/\r?\n/);

  /** @type {Map<string, string[]>} */
  const tokenCandidates = new Map();
  /** @type {Set<string>} */
  const allRawLemmas = new Set();
  let rawPairs = 0;

  for (const line of lines) {
    if (!line) continue;
    const tabIdx = line.indexOf('\t');
    if (tabIdx <= 0) continue;
    const lemma = line.slice(0, tabIdx).trim().toLowerCase();
    const token = line.slice(tabIdx + 1).trim().toLowerCase();
    if (!lemma || !token) continue;
    if (!/^[\p{L}-]+$/u.test(token) || !/^[\p{L}-]+$/u.test(lemma)) continue;
    rawPairs++;
    allRawLemmas.add(lemma);
    let list = tokenCandidates.get(token);
    if (!list) {
      list = [];
      tokenCandidates.set(token, list);
    }
    list.push(lemma);
  }

  // Ensure all priority overrides are represented even if absent in raw list
  for (const [token, lemma] of PRIORITY_OVERRIDES.entries()) {
    if (!tokenCandidates.has(token)) {
      tokenCandidates.set(token, [lemma]);
    }
    allRawLemmas.add(lemma);
  }

  /** @type {Map<string, string[]>} */
  const groupedByLemma = new Map();
  let mappedTokens = 0;

  for (const [token, candidates] of tokenCandidates.entries()) {
    const bestLemma = chooseBestLemma(token, candidates, allRawLemmas);
    if (bestLemma === token) {
      continue;
    }
    mappedTokens++;
    let forms = groupedByLemma.get(bestLemma);
    if (!forms) {
      forms = [];
      groupedByLemma.set(bestLemma, forms);
    }
    forms.push(token);
  }

  const outputLines = [];
  const sortedLemmas = [...groupedByLemma.keys()].sort((a, b) => a.localeCompare(b, 'es'));
  for (const lemma of sortedLemmas) {
    const forms = [...new Set(groupedByLemma.get(lemma))].sort((a, b) => a.localeCompare(b, 'es'));
    outputLines.push(`${lemma}\t${forms.join(',')}`);
  }

  const payload = outputLines.join('\n') + '\n';
  const compressed = zlib.gzipSync(Buffer.from(payload, 'utf8'), { level: 9 });

  fs.mkdirSync(path.dirname(OUTPUT_PATH), { recursive: true });
  fs.writeFileSync(OUTPUT_PATH, compressed);

  const kb = (compressed.length / 1024).toFixed(1);
  console.log(
    `Diccionario generado: ${OUTPUT_PATH} (${kb} KB, ${sortedLemmas.length} lemas, ${mappedTokens} formas flexionadas de ${rawPairs} pares originales)`
  );
}

main().catch((err) => {
  console.error('Fallo al construir el diccionario de lemas:', err);
  process.exit(1);
});
