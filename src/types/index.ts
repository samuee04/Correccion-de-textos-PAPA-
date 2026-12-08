export type ScopeMode = 'paragraph' | 'sentences' | 'words';

export type DetectionMode = 'unified' | 'exact';

export type MatchKind = 'exact' | 'lemma' | 'root';

export type HighlightStyle = 'shd' | 'highlight';

export interface AnalysisConfig {
  scopeMode: ScopeMode;
  sentenceWindow: number;
  wordWindow: number;
  minOccurrences: number;
  detectionMode: DetectionMode;
  minWordLength: number;
}

export interface DocRunStyle {
  bold: boolean;
  italic: boolean;
  underline: boolean;
}

export interface DocSegment {
  text: string;
  charStart: number;
  charEnd: number;
  style: DocRunStyle;
}

export interface DocParagraph {
  index: number;
  xmlParagraphIndex: number;
  text: string;
  headingLevel: 0 | 1 | 2 | 3 | 4 | 5 | 6;
  alignment: 'left' | 'center' | 'right' | 'justify';
  segments: DocSegment[];
}

export interface ParsedDocument {
  fileName: string;
  rawBytes: Uint8Array;
  paragraphs: DocParagraph[];
  totalWords: number;
}

export interface WordEditRequest {
  paragraphIndex: number;
  charStart: number;
  charEnd: number;
  replacement: string;
}

export interface Occurrence {
  id: string;
  paragraphIndex: number;
  charStart: number;
  charEnd: number;
  surface: string;
  normalized: string;
  lemma: string;
  root: string;
  wordIndex: number;
  sentenceIndex: number;
  groupId: string;
}

export interface RepetitionGroup {
  id: string;
  key: string;
  displayLabel: string;
  detectionMode: DetectionMode;
  matchKind: MatchKind;
  colorIndex: number;
  occurrences: Occurrence[];
  uniqueForms: string[];
  firstParagraphIndex: number;
  firstWordIndex: number;
  scopeSummary: string;
}

export interface ExportOptions {
  includeHighlights: boolean;
  highlightStyle: HighlightStyle;
  includeComments: boolean;
}

export interface PaletteColor {
  id: number;
  name: string;
  bgHex: string;
  borderHex: string;
  activeBgHex: string;
  textHex: string;
  wordShdFill: string;
  wordHighlight: string;
}

/**
 * 10-color readable medium-pastel palette synchronized 1:1 between the web preview
 * (`bgHex`) and Microsoft Word shading (`wordShdFill`) so group colors stand out
 * unmistakably on a white Word page while keeping text dark and crisp.
 */
export const PALETTE: PaletteColor[] = [
  {
    id: 0,
    name: 'Amarillo claro',
    bgHex: '#FDE68A',
    borderHex: '#D97706',
    activeBgHex: '#FCD34D',
    textHex: '#78350F',
    wordShdFill: 'FDE68A',
    wordHighlight: 'yellow',
  },
  {
    id: 1,
    name: 'Azul cielo',
    bgHex: '#93C5FD',
    borderHex: '#2563EB',
    activeBgHex: '#60A5FA',
    textHex: '#1E3A8A',
    wordShdFill: '93C5FD',
    wordHighlight: 'cyan',
  },
  {
    id: 2,
    name: 'Verde menta',
    bgHex: '#86EFAC',
    borderHex: '#059669',
    activeBgHex: '#4ADE80',
    textHex: '#064E3B',
    wordShdFill: '86EFAC',
    wordHighlight: 'green',
  },
  {
    id: 3,
    name: 'Rosa claro',
    bgHex: '#F9A8D4',
    borderHex: '#DB2777',
    activeBgHex: '#F472B6',
    textHex: '#831843',
    wordShdFill: 'F9A8D4',
    wordHighlight: 'magenta',
  },
  {
    id: 4,
    name: 'Lavanda',
    bgHex: '#C4B5FD',
    borderHex: '#7C3AED',
    activeBgHex: '#A78BFA',
    textHex: '#4C1D95',
    wordShdFill: 'C4B5FD',
    wordHighlight: 'lightGray',
  },
  {
    id: 5,
    name: 'Melocotón',
    bgHex: '#FDBA74',
    borderHex: '#EA580C',
    activeBgHex: '#FB923C',
    textHex: '#7C2D12',
    wordShdFill: 'FDBA74',
    wordHighlight: 'darkYellow',
  },
  {
    id: 6,
    name: 'Turquesa',
    bgHex: '#5EEAD4',
    borderHex: '#0D9488',
    activeBgHex: '#2DD4BF',
    textHex: '#134E4A',
    wordShdFill: '5EEAD4',
    wordHighlight: 'cyan',
  },
  {
    id: 7,
    name: 'Coral',
    bgHex: '#FDA4AF',
    borderHex: '#E11D48',
    activeBgHex: '#FB7185',
    textHex: '#881337',
    wordShdFill: 'FDA4AF',
    wordHighlight: 'red',
  },
  {
    id: 8,
    name: 'Lima',
    bgHex: '#BEF264',
    borderHex: '#65A30D',
    activeBgHex: '#A3E635',
    textHex: '#365314',
    wordShdFill: 'BEF264',
    wordHighlight: 'green',
  },
  {
    id: 9,
    name: 'Índigo claro',
    bgHex: '#A5B4FC',
    borderHex: '#4F46E5',
    activeBgHex: '#818CF8',
    textHex: '#312E81',
    wordShdFill: 'A5B4FC',
    wordHighlight: 'blue',
  },
];
