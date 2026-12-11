import React, { useEffect, useMemo, useState } from 'react';
import {
  Ban,
  Check,
  ChevronLeft,
  ChevronRight,
  EyeOff,
  Pencil,
  PenLine,
  Trash2,
  X,
} from 'lucide-react';
import {
  DocParagraph,
  DocRunStyle,
  Occurrence,
  PALETTE,
  PendingCaretTarget,
  RepetitionGroup,
  WordEditRequest,
} from '../types';
import { EditableParagraph } from './EditableParagraph';

interface DocumentPreviewProps {
  paragraphs: DocParagraph[];
  activeGroups: RepetitionGroup[];
  focusMode: boolean;
  editMode: boolean;
  onToggleEditMode: () => void;
  pendingCaret: PendingCaretTarget | null;
  onConsumePendingCaret: () => void;
  onDraftChange: (paragraphIndex: number, nextText: string) => void;
  onCommitParagraph: (paragraphIndex: number) => void;
  onSplitParagraph: (
    paragraphIndex: number,
    splitOffset: number,
    currentText: string
  ) => void;
  onMergeWithPrevious: (paragraphIndex: number, currentText: string) => void;
  onMergeNextIntoCurrent: (paragraphIndex: number, currentText: string) => void;
  onPasteMultiLine: (
    paragraphIndex: number,
    replaceStart: number,
    replaceEnd: number,
    currentText: string,
    lines: string[]
  ) => void;
  onNavigateParagraphEdge: (targetParagraphIndex: number, edge: 'start' | 'end') => void;
  hasPendingDrafts: boolean;
  focusedGroupId: string | null;
  activeOccurrenceIndex: number;
  onSelectGroup: (groupId: string, occIndex?: number, shouldScroll?: boolean) => void;
  onClearFocus: () => void;
  onStepOccurrence: (delta: number) => void;
  onIgnoreGroup: (groupId: string) => void;
  onIgnoreKeyGlobally: (key: string) => void;
  onEditWord: (edit: WordEditRequest) => Promise<void> | void;
  isApplyingEdit: boolean;
  lastEditNotice: string | null;
}

export interface StyledSlice {
  text: string;
  charStart: number;
  charEnd: number;
  style: DocRunStyle;
  occurrence: Occurrence | null;
}

export interface SelectedPlainWord {
  paragraphIndex: number;
  charStart: number;
  charEnd: number;
  surface: string;
}

export const PLAIN_WORD_REGEX = /\p{L}+(?:['’-]\p{L}+)*/gu;

export function buildParagraphSlices(
  para: DocParagraph,
  paraOccurrences: Occurrence[]
): StyledSlice[] {
  if (paraOccurrences.length === 0) {
    return para.segments.map((seg) => ({
      text: seg.text,
      charStart: seg.charStart,
      charEnd: seg.charEnd,
      style: seg.style,
      occurrence: null,
    }));
  }

  const pointsSet = new Set<number>([0, para.text.length]);
  for (const seg of para.segments) {
    pointsSet.add(seg.charStart);
    pointsSet.add(seg.charEnd);
  }
  for (const occ of paraOccurrences) {
    pointsSet.add(occ.charStart);
    pointsSet.add(occ.charEnd);
  }

  const points = [...pointsSet].sort((a, b) => a - b);
  const slices: StyledSlice[] = [];

  for (let i = 0; i < points.length - 1; i++) {
    const start = points[i];
    const end = points[i + 1];
    if (start >= end) continue;

    const seg = para.segments.find((s) => s.charStart <= start && s.charEnd >= end);
    const occ =
      paraOccurrences.find((o) => o.charStart <= start && o.charEnd >= end) ?? null;

    slices.push({
      text: para.text.slice(start, end),
      charStart: start,
      charEnd: end,
      style: seg ? seg.style : { bold: false, italic: false, underline: false },
      occurrence: occ,
    });
  }

  return slices;
}

function renderFormattedText(text: string, style: DocRunStyle): React.ReactNode {
  let content: React.ReactNode = text;
  if (style.bold) content = <strong>{content}</strong>;
  if (style.italic) content = <em>{content}</em>;
  if (style.underline) content = <u>{content}</u>;
  return content;
}

export const DocumentPreview: React.FC<DocumentPreviewProps> = ({
  paragraphs,
  activeGroups,
  focusMode,
  editMode,
  onToggleEditMode,
  pendingCaret,
  onConsumePendingCaret,
  onDraftChange,
  onCommitParagraph,
  onSplitParagraph,
  onMergeWithPrevious,
  onMergeNextIntoCurrent,
  onPasteMultiLine,
  onNavigateParagraphEdge,
  hasPendingDrafts,
  focusedGroupId,
  activeOccurrenceIndex,
  onSelectGroup,
  onClearFocus,
  onStepOccurrence,
  onIgnoreGroup,
  onIgnoreKeyGlobally,
  onEditWord,
  isApplyingEdit,
  lastEditNotice,
}) => {
  const [selectedPlainWord, setSelectedPlainWord] = useState<SelectedPlainWord | null>(null);
  const [editDraft, setEditDraft] = useState<string>('');

  const groupById = useMemo(() => {
    const map = new Map<string, RepetitionGroup>();
    for (const g of activeGroups) {
      map.set(g.id, g);
    }
    return map;
  }, [activeGroups]);

  const focusedGroup = focusedGroupId ? groupById.get(focusedGroupId) ?? null : null;
  const activeOccurrence =
    focusedGroup && focusedGroup.occurrences[activeOccurrenceIndex]
      ? focusedGroup.occurrences[activeOccurrenceIndex]
      : null;

  // Clear any plain-word quick edit banner when entering edit mode
  useEffect(() => {
    if (editMode) {
      setSelectedPlainWord(null);
    }
  }, [editMode]);

  // Keep draft synced with whichever occurrence or plain word is currently selected
  useEffect(() => {
    if (activeOccurrence) {
      setSelectedPlainWord(null);
      setEditDraft(activeOccurrence.surface);
    }
  }, [activeOccurrence]);

  const occsByParagraph = useMemo(() => {
    const map = new Map<number, Occurrence[]>();
    for (const g of activeGroups) {
      for (const occ of g.occurrences) {
        let list = map.get(occ.paragraphIndex);
        if (!list) {
          list = [];
          map.set(occ.paragraphIndex, list);
        }
        list.push(occ);
      }
    }
    for (const list of map.values()) {
      list.sort((a, b) => a.charStart - b.charStart);
    }
    return map;
  }, [activeGroups]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (selectedPlainWord) setSelectedPlainWord(null);
        if (focusedGroupId) onClearFocus();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [focusedGroupId, selectedPlainWord, onClearFocus]);

  const focusedOccId = activeOccurrence ? activeOccurrence.id : null;
  const focusedColor = focusedGroup
    ? PALETTE[focusedGroup.colorIndex % PALETTE.length]
    : null;

  const handleSubmitEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    const target = activeOccurrence
      ? {
          paragraphIndex: activeOccurrence.paragraphIndex,
          charStart: activeOccurrence.charStart,
          charEnd: activeOccurrence.charEnd,
          surface: activeOccurrence.surface,
        }
      : selectedPlainWord;

    if (!target) return;
    const trimmed = editDraft.trim();
    if (trimmed === target.surface) return;

    await onEditWord({
      paragraphIndex: target.paragraphIndex,
      charStart: target.charStart,
      charEnd: target.charEnd,
      replacement: trimmed,
      cleanupSpacing: trimmed === '',
    });
    setSelectedPlainWord(null);
  };

  const handleDeleteTargetWord = async () => {
    const target = activeOccurrence
      ? {
          paragraphIndex: activeOccurrence.paragraphIndex,
          charStart: activeOccurrence.charStart,
          charEnd: activeOccurrence.charEnd,
        }
      : selectedPlainWord;

    if (!target) return;

    await onEditWord({
      paragraphIndex: target.paragraphIndex,
      charStart: target.charStart,
      charEnd: target.charEnd,
      replacement: '',
      cleanupSpacing: true,
    });
    setSelectedPlainWord(null);
  };

  const renderPlainTextWithEditableWords = (
    slice: StyledSlice,
    paraIndex: number,
    sliceKeyPrefix: string
  ): React.ReactNode => {
    const nodes: React.ReactNode[] = [];
    PLAIN_WORD_REGEX.lastIndex = 0;
    let lastPos = 0;
    let match: RegExpExecArray | null;
    let wordCounter = 0;

    while ((match = PLAIN_WORD_REGEX.exec(slice.text)) !== null) {
      const wStart = match.index;
      const wEnd = wStart + match[0].length;
      if (wStart > lastPos) {
        nodes.push(
          <React.Fragment key={`${sliceKeyPrefix}-gap-${wordCounter}`}>
            {renderFormattedText(slice.text.slice(lastPos, wStart), slice.style)}
          </React.Fragment>
        );
      }

      const absStart = slice.charStart + wStart;
      const absEnd = slice.charStart + wEnd;
      const surface = match[0];
      const isSelected =
        selectedPlainWord &&
        selectedPlainWord.paragraphIndex === paraIndex &&
        selectedPlainWord.charStart === absStart &&
        selectedPlainWord.charEnd === absEnd;

      nodes.push(
        <span
          key={`${sliceKeyPrefix}-w-${wordCounter}`}
          role="button"
          tabIndex={0}
          className={`editable-word ${isSelected ? 'editable-word-selected' : ''}`}
          title={`Haz clic para editar «${surface}»`}
          onClick={() => {
            onClearFocus();
            setSelectedPlainWord({
              paragraphIndex: paraIndex,
              charStart: absStart,
              charEnd: absEnd,
              surface,
            });
            setEditDraft(surface);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              onClearFocus();
              setSelectedPlainWord({
                paragraphIndex: paraIndex,
                charStart: absStart,
                charEnd: absEnd,
                surface,
              });
              setEditDraft(surface);
            }
          }}
        >
          {renderFormattedText(surface, slice.style)}
        </span>
      );

      lastPos = wEnd;
      wordCounter++;
    }

    if (lastPos < slice.text.length) {
      nodes.push(
        <React.Fragment key={`${sliceKeyPrefix}-tail`}>
          {renderFormattedText(slice.text.slice(lastPos), slice.style)}
        </React.Fragment>
      );
    }

    return nodes;
  };

  return (
    <section className="manuscript-column" aria-label="Vista previa del documento">
      {lastEditNotice && (
        <div className="edit-toast" role="status">
          <Check size={15} />
          <span>{lastEditNotice}</span>
        </div>
      )}

      <div className="manuscript-dock-slot">
        {focusedGroup && focusedColor && activeOccurrence ? (
          <div className="manuscript-dock-card" role="region" aria-label="Grupo enfocado">
            <div className="focus-top-row">
              <div className="focus-info">
                <span
                  className="color-dot"
                  style={{
                    backgroundColor: focusedColor.activeBgHex,
                    borderColor: focusedColor.borderHex,
                  }}
                />
                <div className="focus-meta">
                  <div>
                    <strong>«{focusedGroup.displayLabel}»</strong> ·{' '}
                    {focusedGroup.occurrences.length} apariciones ·{' '}
                    <span className="scope-badge">{focusedGroup.scopeSummary}</span>
                  </div>
                  <div
                    className="focus-forms"
                    title={`Formas: ${focusedGroup.uniqueForms.join(', ')}`}
                  >
                    Formas: {focusedGroup.uniqueForms.join(', ')}
                  </div>
                </div>
              </div>

              <div className="focus-actions">
                <button
                  type="button"
                  className="btn btn-sm btn-secondary"
                  onClick={() => onStepOccurrence(-1)}
                  title="Ir a la aparición anterior"
                >
                  <ChevronLeft size={15} />
                  Anterior
                </button>
                <span className="control-label">
                  {activeOccurrenceIndex + 1} / {focusedGroup.occurrences.length}
                </span>
                <button
                  type="button"
                  className="btn btn-sm btn-secondary"
                  onClick={() => onStepOccurrence(1)}
                  title="Ir a la aparición siguiente"
                >
                  Siguiente
                  <ChevronRight size={15} />
                </button>
                <button
                  type="button"
                  className="btn btn-sm btn-secondary"
                  onClick={() => onIgnoreGroup(focusedGroup.id)}
                  title="Ignorar solo este grupo de repeticiones"
                >
                  <EyeOff size={14} />
                  Ignorar grupo
                </button>
                <button
                  type="button"
                  className="btn btn-sm btn-danger-soft"
                  onClick={() => onIgnoreKeyGlobally(focusedGroup.key)}
                  title={`No marcar «${focusedGroup.key}» en todo el documento`}
                >
                  <Ban size={14} />
                  Ignorar «{focusedGroup.key}» siempre
                </button>
                {editMode && (
                  <button
                    type="button"
                    className="btn btn-sm btn-secondary"
                    onClick={onToggleEditMode}
                  >
                    Salir de edición
                  </button>
                )}
                <button
                  type="button"
                  className="btn btn-sm btn-ghost"
                  onClick={onClearFocus}
                  aria-label="Cerrar enfoque"
                  title="Salir del enfoque (Esc)"
                >
                  <X size={16} />
                </button>
              </div>
            </div>

            <form className="inline-edit-form" onSubmit={handleSubmitEdit}>
              <Pencil size={14} className="inline-edit-icon" />
              <label htmlFor="inline-word-edit" className="control-label">
                Reemplazar «{activeOccurrence.surface}» por:
              </label>
              <input
                id="inline-word-edit"
                type="text"
                className="inline-edit-input"
                value={editDraft}
                onChange={(e) => setEditDraft(e.target.value)}
                disabled={isApplyingEdit}
              />
              <div className="inline-edit-actions">
                <button
                  type="submit"
                  className="btn btn-sm btn-primary"
                  disabled={isApplyingEdit || editDraft.trim() === activeOccurrence.surface}
                >
                  <Check size={14} />
                  {isApplyingEdit ? 'Aplicando...' : 'Aplicar'}
                </button>
                <button
                  type="button"
                  id="delete-focused-word-btn"
                  className="btn btn-sm btn-danger-soft"
                  disabled={isApplyingEdit}
                  onClick={handleDeleteTargetWord}
                  title="Eliminar esta palabra limpiando espacios sobrantes"
                >
                  <Trash2 size={14} />
                  Eliminar palabra
                </button>
              </div>
            </form>
          </div>
        ) : selectedPlainWord ? (
          <div
            className="manuscript-dock-card"
            role="region"
            aria-label="Edición rápida de palabra"
          >
            <div className="focus-top-row">
              <div className="focus-info">
                <Pencil size={15} className="inline-edit-icon" />
                <div className="focus-meta">
                  <div>
                    <strong>Palabra seleccionada: «{selectedPlainWord.surface}»</strong>
                  </div>
                  <div className="focus-forms">
                    Puedes sustituirla por otra palabra o eliminarla limpiando espacios.
                  </div>
                </div>
              </div>
              <button
                type="button"
                className="btn btn-sm btn-ghost"
                onClick={() => setSelectedPlainWord(null)}
                aria-label="Cancelar edición"
                title="Cerrar selección (Esc)"
              >
                <X size={16} />
              </button>
            </div>

            <form className="inline-edit-form" onSubmit={handleSubmitEdit}>
              <Pencil size={14} className="inline-edit-icon" />
              <label htmlFor="inline-plain-edit" className="control-label">
                Editar «{selectedPlainWord.surface}»:
              </label>
              <input
                id="inline-plain-edit"
                type="text"
                className="inline-edit-input"
                value={editDraft}
                onChange={(e) => setEditDraft(e.target.value)}
                autoFocus={!editMode}
                disabled={isApplyingEdit}
              />
              <div className="inline-edit-actions">
                <button
                  type="submit"
                  className="btn btn-sm btn-primary"
                  disabled={isApplyingEdit || editDraft.trim() === selectedPlainWord.surface}
                >
                  <Check size={14} />
                  {isApplyingEdit ? 'Aplicando...' : 'Aplicar'}
                </button>
                <button
                  type="button"
                  id="delete-plain-word-btn"
                  className="btn btn-sm btn-danger-soft"
                  disabled={isApplyingEdit}
                  onClick={handleDeleteTargetWord}
                  title="Eliminar esta palabra limpiando espacios sobrantes"
                >
                  <Trash2 size={14} />
                  Eliminar palabra
                </button>
              </div>
            </form>
          </div>
        ) : editMode ? (
          <div
            className="manuscript-dock-card manuscript-dock-card-editing"
            role="status"
          >
            <div className="focus-top-row">
              <div className="edit-mode-banner-text">
                <PenLine size={15} />
                <span>
                  <strong>Edición directa activa</strong>
                </span>
              </div>
              <div className="edit-mode-banner-actions">
                <span className="scope-badge">
                  {hasPendingDrafts || isApplyingEdit ? 'Sincronizando...' : 'Sincronizado'}
                </span>
                <button
                  type="button"
                  className="btn btn-sm btn-secondary"
                  onClick={onToggleEditMode}
                >
                  Salir de edición
                </button>
              </div>
            </div>
            <div className="dock-helper-line">
              Escribe libremente, pulsa <kbd>Enter</kbd> para separar párrafos o{' '}
              <kbd>Retroceso</kbd> al inicio para unirlos; los resaltados se actualizan solos.
            </div>
          </div>
        ) : (
          <div className="manuscript-dock-card manuscript-dock-card-idle">
            <div className="dock-idle-title">Panel rápido de revisión</div>
            <div className="dock-helper-line">
              Haz clic en cualquier palabra del texto para sustituirla, eliminarla o enfocar sus
              repeticiones. Activa <strong>Editar texto</strong> arriba para escribir directamente.
            </div>
          </div>
        )}
      </div>

      <article className={`manuscript-paper ${editMode ? 'manuscript-paper-editing' : ''}`}>
        {paragraphs.map((para) => {
          const paraOccs = occsByParagraph.get(para.index) ?? [];

          if (editMode) {
            return (
              <EditableParagraph
                key={para.index}
                paragraph={para}
                occurrences={paraOccs}
                groupById={groupById}
                focusMode={focusMode}
                focusedGroupId={focusedGroupId}
                focusedOccId={focusedOccId}
                pendingCaret={pendingCaret}
                onConsumePendingCaret={onConsumePendingCaret}
                onDraftChange={(idx, nextText) => {
                  setSelectedPlainWord(null);
                  onDraftChange(idx, nextText);
                }}
                onCommitParagraph={onCommitParagraph}
                onSplitParagraph={onSplitParagraph}
                onMergeWithPrevious={onMergeWithPrevious}
                onMergeNextIntoCurrent={onMergeNextIntoCurrent}
                onPasteMultiLine={onPasteMultiLine}
                onNavigateParagraphEdge={onNavigateParagraphEdge}
                onClickOccurrence={(groupId, occIdx) => {
                  setSelectedPlainWord(null);
                  onSelectGroup(groupId, occIdx, false);
                }}
              />
            );
          }

          if (!para.text.trim()) {
            return <div key={para.index} className="doc-para-empty" />;
          }

          const slices = buildParagraphSlices(para, paraOccs);

          const className =
            para.headingLevel === 1
              ? 'doc-h1'
              : para.headingLevel === 2
                ? 'doc-h2'
                : para.headingLevel >= 3
                  ? `doc-h${para.headingLevel}`
                  : 'doc-para';

          const styleAttr: React.CSSProperties = {
            textAlign: para.alignment,
          };

          const children = slices.map((slice, idx) => {
            const occ = slice.occurrence;
            if (!occ) {
              return (
                <React.Fragment key={`p${para.index}-s${idx}`}>
                  {renderPlainTextWithEditableWords(slice, para.index, `p${para.index}-s${idx}`)}
                </React.Fragment>
              );
            }

            const formatted = renderFormattedText(slice.text, slice.style);
            const group = groupById.get(occ.groupId);
            if (!group) {
              return <React.Fragment key={`p${para.index}-s${idx}`}>{formatted}</React.Fragment>;
            }

            const color = PALETTE[group.colorIndex % PALETTE.length];
            const isFocused = focusedGroupId === group.id;
            const isActiveJump = focusedOccId === occ.id;
            const showFullColor = !focusMode || isFocused;

            const occIdxInGroup = group.occurrences.findIndex((o) => o.id === occ.id);

            const tokenStyle: React.CSSProperties = showFullColor
              ? {
                  backgroundColor: isFocused ? color.activeBgHex : color.bgHex,
                  color: color.textHex,
                  ['--token-border' as string]: color.borderHex,
                }
              : {
                  textDecorationColor: color.borderHex,
                };

            return (
              <span
                key={occ.id}
                id={`occ-${occ.id}`}
                role="button"
                tabIndex={0}
                className={[
                  'rep-token',
                  showFullColor ? '' : 'rep-token-subtle',
                  isFocused ? 'rep-token-focused' : '',
                  isActiveJump ? 'rep-token-active-jump' : '',
                ]
                  .filter(Boolean)
                  .join(' ')}
                style={tokenStyle}
                title={`«${group.displayLabel}» (${group.occurrences.length} veces) — Haz clic para enfocar y editar`}
                onClick={() => {
                  setSelectedPlainWord(null);
                  onSelectGroup(group.id, Math.max(0, occIdxInGroup), false);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    setSelectedPlainWord(null);
                    onSelectGroup(group.id, Math.max(0, occIdxInGroup), false);
                  }
                }}
              >
                {formatted}
              </span>
            );
          });

          if (para.headingLevel === 1) {
            return (
              <h1 key={para.index} className={className} style={styleAttr}>
                {children}
              </h1>
            );
          }
          if (para.headingLevel === 2) {
            return (
              <h2 key={para.index} className={className} style={styleAttr}>
                {children}
              </h2>
            );
          }
          if (para.headingLevel >= 3) {
            return (
              <h3 key={para.index} className={className} style={styleAttr}>
                {children}
              </h3>
            );
          }
          return (
            <p key={para.index} className={className} style={styleAttr}>
              {children}
            </p>
          );
        })}
      </article>
    </section>
  );
};
