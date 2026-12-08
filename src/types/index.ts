export type ScopeMode = 'paragraph' | 'sentences' | 'words';

export type DetectionMode = 'exact' | 'lemma' | 'root';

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
 * 10-color readable pastel palette designed to avoid visual saturation
 * while keeping text crisp and legible both in the web UI and in Microsoft Word.
 */
export const PALETTE: PaletteColor[] = [
  {
    id: 0,
    name: 'Ámbar suave',
    bgHex: '#FEF3C7',
    borderHex: '#D97706',
    activeBgHex: '#FDE68A',
    textHex: '#78350F',
    wordShdFill: 'FEF3C7',
    wordHighlight: 'yellow',
  },
  {
    id: 1,
    name: 'Cielo suave',
    bgHex: '#DBEAFE',
    borderHex: '#2563EB',
    activeBgHex: '#BFDBFE',
    textHex: '#1E3A8A',
    wordShdFill: 'DBEAFE',
    wordHighlight: 'cyan',
  },
  {
    id: 2,
    name: 'Menta suave',
    bgHex: '#D1FAE5',
    borderHex: '#059669',
    activeBgHex: '#A7F3D0',
    textHex: '#064E3B',
    wordShdFill: 'D1FAE5',
    wordHighlight: 'green',
  },
  {
    id: 3,
    name: 'Rosa suave',
    bgHex: '#FCE7F3',
    borderHex: '#DB2777',
    activeBgHex: '#FBCFE8',
    textHex: '#831843',
    wordShdFill: 'FCE7F3',
    wordHighlight: 'magenta',
  },
  {
    id: 4,
    name: 'Lavanda suave',
    bgHex: '#EDE9FE',
    borderHex: '#7C3AED',
    activeBgHex: '#DDD6FE',
    textHex: '#4C1D95',
    wordShdFill: 'EDE9FE',
    wordHighlight: 'lightGray',
  },
  {
    id: 5,
    name: 'Melocotón suave',
    bgHex: '#FFEDD5',
    borderHex: '#EA580C',
    activeBgHex: '#FED7AA',
    textHex: '#7C2D12',
    wordShdFill: 'FFEDD5',
    wordHighlight: 'darkYellow',
  },
  {
    id: 6,
    name: 'Turquesa suave',
    bgHex: '#CCFBF1',
    borderHex: '#0D9488',
    activeBgHex: '#99F6E4',
    textHex: '#134E4A',
    wordShdFill: 'CCFBF1',
    wordHighlight: 'cyan',
  },
  {
    id: 7,
    name: 'Coral suave',
    bgHex: '#FFE4E6',
    borderHex: '#E11D48',
    activeBgHex: '#FECDD3',
    textHex: '#881337',
    wordShdFill: 'FFE4E6',
    wordHighlight: 'red',
  },
  {
    id: 8,
    name: 'Lima suave',
    bgHex: '#ECFCCB',
    borderHex: '#65A30D',
    activeBgHex: '#D9F99D',
    textHex: '#365314',
    wordShdFill: 'ECFCCB',
    wordHighlight: 'green',
  },
  {
    id: 9,
    name: 'Índigo suave',
    bgHex: '#E0E7FF',
    borderHex: '#4F46E5',
    activeBgHex: '#C7D2FE',
    textHex: '#312E81',
    wordShdFill: 'E0E7FF',
    wordHighlight: 'blue',
  },
];
