import React, { useEffect, useMemo } from 'react';
import { ChevronLeft, ChevronRight, EyeOff, Ban, X } from 'lucide-react';
import {
  DocParagraph,
  DocRunStyle,
  Occurrence,
  PALETTE,
  RepetitionGroup,
} from '../types';

interface DocumentPreviewProps {
  paragraphs: DocParagraph[];
  activeGroups: RepetitionGroup[];
  focusMode: boolean;
  focusedGroupId: string | null;
  activeOccurrenceIndex: number;
  onSelectGroup: (groupId: string, occIndex?: number) => void;
  onClearFocus: () => void;
  onStepOccurrence: (delta: number) => void;
  onIgnoreGroup: (groupId: string) => void;
  onIgnoreKeyGlobally: (key: string) => void;
}

interface StyledSlice {
  text: string;
  charStart: number;
  charEnd: number;
  style: DocRunStyle;
  occurrence: Occurrence | null;
}

function buildParagraphSlices(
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

  // Build breakpoints from both segments and occurrences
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
  focusedGroupId,
  activeOccurrenceIndex,
  onSelectGroup,
  onClearFocus,
  onStepOccurrence,
  onIgnoreGroup,
  onIgnoreKeyGlobally,
}) => {
  const groupById = useMemo(() => {
    const map = new Map<string, RepetitionGroup>();
    for (const g of activeGroups) {
      map.set(g.id, g);
    }
    return map;
  }, [activeGroups]);

  const focusedGroup = focusedGroupId ? groupById.get(focusedGroupId) ?? null : null;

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
      if (e.key === 'Escape' && focusedGroupId) {
        onClearFocus();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [focusedGroupId, onClearFocus]);

  const focusedOccId =
    focusedGroup && focusedGroup.occurrences[activeOccurrenceIndex]
      ? focusedGroup.occurrences[activeOccurrenceIndex].id
      : null;

  const focusedColor = focusedGroup
    ? PALETTE[focusedGroup.colorIndex % PALETTE.length]
    : null;

  return (
    <section className="manuscript-column" aria-label="Vista previa del documento">
      {focusedGroup && focusedColor && (
        <div className="focus-banner" role="region" aria-label="Grupo enfocado">
          <div className="focus-info">
            <span
              className="color-dot"
              style={{ backgroundColor: focusedColor.activeBgHex, borderColor: focusedColor.borderHex }}
            />
            <div className="focus-meta">
              <div>
                <strong>«{focusedGroup.displayLabel}»</strong> · {focusedGroup.occurrences.length} apariciones ·{' '}
                <span className="scope-badge">{focusedGroup.scopeSummary}</span>
              </div>
              <div className="focus-forms">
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
      )}

      <article className="manuscript-paper">
        {paragraphs.map((para) => {
          if (!para.text.trim()) {
            return <div key={para.index} className="doc-para-empty" />;
          }

          const paraOccs = occsByParagraph.get(para.index) ?? [];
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
            const formatted = renderFormattedText(slice.text, slice.style);
            const occ = slice.occurrence;
            if (!occ) {
              return <React.Fragment key={idx}>{formatted}</React.Fragment>;
            }

            const group = groupById.get(occ.groupId);
            if (!group) {
              return <React.Fragment key={idx}>{formatted}</React.Fragment>;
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
                title={`«${group.displayLabel}» (${group.occurrences.length} veces) — Haz clic para enfocar sus parejas`}
                onClick={() => onSelectGroup(group.id, Math.max(0, occIdxInGroup))}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    onSelectGroup(group.id, Math.max(0, occIdxInGroup));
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
