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
  cleanupSpacing?: boolean;
}

export interface ParagraphTextEditRequest {
  paragraphIndex: number;
  newText: string;
}

export interface PendingCaretTarget {
  paragraphIndex: number;
  offset: number;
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
  includeGroupSuperscripts: boolean;
}

export interface PaletteColor {
  id: number;
  name: string;
  bgHex: string;
  borderHex: string;
  activeBgHex: string;
  textHex: string;
  wordShdFill: string;
  wordUnderlineColor: string;
  wordHighlight: string;
}

/**
 * 10-color readable high-contrast pastel palette synchronized 1:1 between the web preview
 * (`bgHex`) and Microsoft Word shading + accent underline (`wordShdFill` / `wordUnderlineColor`).
 */
export const PALETTE: PaletteColor[] = [
  {
    id: 0,
    name: 'Amarillo vivo',
    bgHex: '#FDE047',
    borderHex: '#CA8A04',
    activeBgHex: '#FACC15',
    textHex: '#713F12',
    wordShdFill: 'FDE047',
    wordUnderlineColor: 'CA8A04',
    wordHighlight: 'yellow',
  },
  {
    id: 1,
    name: 'Azul cielo',
    bgHex: '#93C5FD',
    borderHex: '#1D4ED8',
    activeBgHex: '#60A5FA',
    textHex: '#1E3A8A',
    wordShdFill: '93C5FD',
    wordUnderlineColor: '1D4ED8',
    wordHighlight: 'cyan',
  },
  {
    id: 2,
    name: 'Verde menta',
    bgHex: '#86EFAC',
    borderHex: '#047857',
    activeBgHex: '#4ADE80',
    textHex: '#064E3B',
    wordShdFill: '86EFAC',
    wordUnderlineColor: '047857',
    wordHighlight: 'green',
  },
  {
    id: 3,
    name: 'Rosa claro',
    bgHex: '#F9A8D4',
    borderHex: '#BE185D',
    activeBgHex: '#F472B6',
    textHex: '#831843',
    wordShdFill: 'F9A8D4',
    wordUnderlineColor: 'BE185D',
    wordHighlight: 'magenta',
  },
  {
    id: 4,
    name: 'Melocotón',
    bgHex: '#FDBA74',
    borderHex: '#C2410C',
    activeBgHex: '#FB923C',
    textHex: '#7C2D12',
    wordShdFill: 'FDBA74',
    wordUnderlineColor: 'C2410C',
    wordHighlight: 'darkYellow',
  },
  {
    id: 5,
    name: 'Lavanda',
    bgHex: '#C4B5FD',
    borderHex: '#6D28D9',
    activeBgHex: '#A78BFA',
    textHex: '#4C1D95',
    wordShdFill: 'C4B5FD',
    wordUnderlineColor: '6D28D9',
    wordHighlight: 'lightGray',
  },
  {
    id: 6,
    name: 'Turquesa',
    bgHex: '#5EEAD4',
    borderHex: '#0F766E',
    activeBgHex: '#2DD4BF',
    textHex: '#134E4A',
    wordShdFill: '5EEAD4',
    wordUnderlineColor: '0F766E',
    wordHighlight: 'cyan',
  },
  {
    id: 7,
    name: 'Coral',
    bgHex: '#FCA5A5',
    borderHex: '#B91C1C',
    activeBgHex: '#F87171',
    textHex: '#7F1D1D',
    wordShdFill: 'FCA5A5',
    wordUnderlineColor: 'B91C1C',
    wordHighlight: 'red',
  },
  {
    id: 8,
    name: 'Lima',
    bgHex: '#BEF264',
    borderHex: '#4D7C0F',
    activeBgHex: '#A3E635',
    textHex: '#365314',
    wordShdFill: 'BEF264',
    wordUnderlineColor: '4D7C0F',
    wordHighlight: 'green',
  },
  {
    id: 9,
    name: 'Índigo claro',
    bgHex: '#A5B4FC',
    borderHex: '#4338CA',
    activeBgHex: '#818CF8',
    textHex: '#312E81',
    wordShdFill: 'A5B4FC',
    wordUnderlineColor: '4338CA',
    wordHighlight: 'blue',
  },
];
