import React, { useEffect, useLayoutEffect, useRef } from 'react';
import {
  DocParagraph,
  DocRunStyle,
  Occurrence,
  PALETTE,
  PendingCaretTarget,
  RepetitionGroup,
} from '../types';
import {
  buildParagraphSlices,
  PLAIN_WORD_REGEX,
  SelectedPlainWord,
} from './DocumentPreview';

interface EditableParagraphProps {
  paragraph: DocParagraph;
  occurrences: Occurrence[];
  groupById: Map<string, RepetitionGroup>;
  focusMode: boolean;
  focusedGroupId: string | null;
  focusedOccId: string | null;
  selectedPlainWord: SelectedPlainWord | null;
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
  onClickOccurrence: (groupId: string, occIdxInGroup: number) => void;
  onClickPlainWord: (word: SelectedPlainWord) => void;
}

function readPlainTextFromElement(el: HTMLElement): string {
  let out = '';
  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      out += node.nodeValue ?? '';
      return;
    }
    if (node.nodeType === Node.ELEMENT_NODE) {
      for (let i = 0; i < node.childNodes.length; i++) {
        walk(node.childNodes[i]);
      }
    }
  };
  walk(el);
  return out;
}

function getOffsetInElement(
  root: HTMLElement,
  targetNode: Node,
  targetOffset: number
): number {
  let total = 0;
  let found = false;

  const walk = (node: Node): void => {
    if (found) return;
    if (node === targetNode) {
      if (node.nodeType === Node.TEXT_NODE) {
        total += Math.min(targetOffset, (node.nodeValue ?? '').length);
        found = true;
        return;
      }
      const limit = Math.min(targetOffset, node.childNodes.length);
      for (let i = 0; i < limit; i++) {
        total += readPlainTextFromNode(node.childNodes[i]);
      }
      found = true;
      return;
    }

    if (node.nodeType === Node.TEXT_NODE) {
      total += (node.nodeValue ?? '').length;
      return;
    }

    if (node.nodeType === Node.ELEMENT_NODE) {
      for (let i = 0; i < node.childNodes.length; i++) {
        walk(node.childNodes[i]);
        if (found) return;
      }
    }
  };

  walk(root);
  return total;
}

function readPlainTextFromNode(node: Node): number {
  if (node.nodeType === Node.TEXT_NODE) {
    return (node.nodeValue ?? '').length;
  }
  let len = 0;
  for (let i = 0; i < node.childNodes.length; i++) {
    len += readPlainTextFromNode(node.childNodes[i]);
  }
  return len;
}

function saveSelectionOffsets(
  el: HTMLElement
): { start: number; end: number } | null {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!el.contains(range.startContainer) || !el.contains(range.endContainer)) {
    return null;
  }
  const start = getOffsetInElement(el, range.startContainer, range.startOffset);
  const end = getOffsetInElement(el, range.endContainer, range.endOffset);
  return start <= end ? { start, end } : { start: end, end: start };
}

function resolveOffsetInElement(
  el: HTMLElement,
  targetOffset: number
): { node: Node; offset: number } {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  let pos = 0;
  let lastTextNode: Text | null = null;
  let current = walker.nextNode() as Text | null;

  while (current) {
    const len = (current.nodeValue ?? '').length;
    if (pos + len >= targetOffset) {
      return {
        node: current,
        offset: Math.max(0, targetOffset - pos),
      };
    }
    pos += len;
    lastTextNode = current;
    current = walker.nextNode() as Text | null;
  }

  if (lastTextNode) {
    return {
      node: lastTextNode,
      offset: (lastTextNode.nodeValue ?? '').length,
    };
  }
  return { node: el, offset: 0 };
}

function restoreSelectionOffsets(
  el: HTMLElement,
  start: number,
  end: number
): void {
  const sel = window.getSelection();
  if (!sel) return;
  const startPos = resolveOffsetInElement(el, start);
  const endPos = resolveOffsetInElement(el, end);
  const range = document.createRange();
  range.setStart(startPos.node, startPos.offset);
  range.setEnd(endPos.node, endPos.offset);
  sel.removeAllRanges();
  sel.addRange(range);
}

function createStyledTextNode(text: string, style: DocRunStyle): Node {
  let node: Node = document.createTextNode(text);
  if (style.bold) {
    const strong = document.createElement('strong');
    strong.appendChild(node);
    node = strong;
  }
  if (style.italic) {
    const em = document.createElement('em');
    em.appendChild(node);
    node = em;
  }
  if (style.underline) {
    const u = document.createElement('u');
    u.appendChild(node);
    node = u;
  }
  return node;
}

export const EditableParagraph: React.FC<EditableParagraphProps> = ({
  paragraph,
  occurrences,
  groupById,
  focusMode,
  focusedGroupId,
  focusedOccId,
  selectedPlainWord,
  pendingCaret,
  onConsumePendingCaret,
  onDraftChange,
  onCommitParagraph,
  onSplitParagraph,
  onMergeWithPrevious,
  onMergeNextIntoCurrent,
  onPasteMultiLine,
  onNavigateParagraphEdge,
  onClickOccurrence,
  onClickPlainWord,
}) => {
  const elRef = useRef<HTMLElement | null>(null);
  const isComposingRef = useRef(false);

  const selectedInThisPara =
    selectedPlainWord && selectedPlainWord.paragraphIndex === paragraph.index
      ? selectedPlainWord
      : null;

  useLayoutEffect(() => {
    const el = elRef.current;
    if (!el || isComposingRef.current) return;

    const isFocusedElement = document.activeElement === el;
    const savedSel = isFocusedElement ? saveSelectionOffsets(el) : null;

    const fragment = document.createDocumentFragment();
    if (paragraph.text.length === 0) {
      const br = document.createElement('br');
      br.setAttribute('data-sentinel', 'true');
      fragment.appendChild(br);
    } else {
      const slices = buildParagraphSlices(paragraph, occurrences);
      for (const slice of slices) {
        const occ = slice.occurrence;
        if (!occ) {
          if (
            selectedInThisPara &&
            selectedInThisPara.charEnd > slice.charStart &&
            selectedInThisPara.charStart < slice.charEnd
          ) {
            const localSelStart = Math.max(
              0,
              selectedInThisPara.charStart - slice.charStart
            );
            const localSelEnd = Math.min(
              slice.text.length,
              selectedInThisPara.charEnd - slice.charStart
            );
            if (localSelStart > 0) {
              fragment.appendChild(
                createStyledTextNode(slice.text.slice(0, localSelStart), slice.style)
              );
            }
            const selSpan = document.createElement('span');
            selSpan.className = 'editable-word editable-word-selected';
            selSpan.appendChild(
              createStyledTextNode(
                slice.text.slice(localSelStart, localSelEnd),
                slice.style
              )
            );
            fragment.appendChild(selSpan);
            if (localSelEnd < slice.text.length) {
              fragment.appendChild(
                createStyledTextNode(slice.text.slice(localSelEnd), slice.style)
              );
            }
          } else {
            fragment.appendChild(createStyledTextNode(slice.text, slice.style));
          }
          continue;
        }

        const group = groupById.get(occ.groupId);
        if (!group) {
          fragment.appendChild(createStyledTextNode(slice.text, slice.style));
          continue;
        }

        const color = PALETTE[group.colorIndex % PALETTE.length];
        const isFocused = focusedGroupId === group.id;
        const isActiveJump = focusedOccId === occ.id;
        const showFullColor = !focusMode || isFocused;
        const occIdxInGroup = Math.max(
          0,
          group.occurrences.findIndex((o) => o.id === occ.id)
        );

        const span = document.createElement('span');
        span.id = `occ-${occ.id}`;
        span.setAttribute('data-occ-id', occ.id);
        span.setAttribute('data-group-id', group.id);
        span.setAttribute('data-occ-idx', String(occIdxInGroup));
        span.title = `«${group.displayLabel}» (${group.occurrences.length} veces) — Haz clic para enfocar o sigue escribiendo`;
        span.className = [
          'rep-token',
          showFullColor ? '' : 'rep-token-subtle',
          isFocused ? 'rep-token-focused' : '',
          isActiveJump ? 'rep-token-active-jump' : '',
        ]
          .filter(Boolean)
          .join(' ');

        if (showFullColor) {
          span.style.backgroundColor = isFocused ? color.activeBgHex : color.bgHex;
          span.style.color = color.textHex;
          span.style.setProperty('--token-border', color.borderHex);
        } else {
          span.style.textDecorationColor = color.borderHex;
        }

        span.appendChild(createStyledTextNode(slice.text, slice.style));
        fragment.appendChild(span);
      }
    }

    el.replaceChildren(fragment);

    if (isFocusedElement && savedSel) {
      const clampedStart = Math.min(savedSel.start, paragraph.text.length);
      const clampedEnd = Math.min(savedSel.end, paragraph.text.length);
      restoreSelectionOffsets(el, clampedStart, clampedEnd);
    }
  }, [
    paragraph,
    occurrences,
    groupById,
    focusMode,
    focusedGroupId,
    focusedOccId,
    selectedInThisPara,
  ]);

  useEffect(() => {
    if (!pendingCaret || pendingCaret.paragraphIndex !== paragraph.index) return;
    const el = elRef.current;
    if (!el) return;
    el.focus({ preventScroll: true });
    const clamped = Math.max(0, Math.min(pendingCaret.offset, paragraph.text.length));
    restoreSelectionOffsets(el, clamped, clamped);
    el.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    onConsumePendingCaret();
  }, [pendingCaret, paragraph.index, paragraph.text.length, onConsumePendingCaret]);

  const handleInput = () => {
    if (isComposingRef.current) return;
    const el = elRef.current;
    if (!el) return;
    onDraftChange(paragraph.index, readPlainTextFromElement(el));
  };

  const handleCompositionStart = () => {
    isComposingRef.current = true;
  };

  const handleCompositionEnd = () => {
    isComposingRef.current = false;
    const el = elRef.current;
    if (!el) return;
    onDraftChange(paragraph.index, readPlainTextFromElement(el));
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLElement>) => {
    if (isComposingRef.current) return;
    const el = elRef.current;
    if (!el) return;

    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      const currentText = readPlainTextFromElement(el);
      const sel = saveSelectionOffsets(el) ?? {
        start: currentText.length,
        end: currentText.length,
      };
      const textAfterSelectionDelete =
        sel.start === sel.end
          ? currentText
          : currentText.slice(0, sel.start) + currentText.slice(sel.end);
      onSplitParagraph(paragraph.index, sel.start, textAfterSelectionDelete);
      return;
    }

    if (e.key === 'Backspace') {
      const sel = saveSelectionOffsets(el);
      if (sel && sel.start === 0 && sel.end === 0 && paragraph.index > 0) {
        e.preventDefault();
        onMergeWithPrevious(paragraph.index, readPlainTextFromElement(el));
        return;
      }
    }

    if (e.key === 'Delete') {
      const currentText = readPlainTextFromElement(el);
      const sel = saveSelectionOffsets(el);
      if (
        sel &&
        sel.start === currentText.length &&
        sel.end === currentText.length
      ) {
        e.preventDefault();
        onMergeNextIntoCurrent(paragraph.index, currentText);
        return;
      }
    }

    if (e.key === 'ArrowLeft') {
      const sel = saveSelectionOffsets(el);
      if (sel && sel.start === 0 && sel.end === 0 && paragraph.index > 0) {
        e.preventDefault();
        onNavigateParagraphEdge(paragraph.index - 1, 'end');
      }
      return;
    }

    if (e.key === 'ArrowRight') {
      const currentText = readPlainTextFromElement(el);
      const sel = saveSelectionOffsets(el);
      if (
        sel &&
        sel.start === currentText.length &&
        sel.end === currentText.length
      ) {
        e.preventDefault();
        onNavigateParagraphEdge(paragraph.index + 1, 'start');
      }
    }
  };

  const handlePaste = (e: React.ClipboardEvent<HTMLElement>) => {
    e.preventDefault();
    const el = elRef.current;
    if (!el) return;

    const raw = e.clipboardData.getData('text/plain');
    if (!raw) return;
    const normalized = raw.replace(/\r\n?/g, '\n');
    const currentText = readPlainTextFromElement(el);
    const sel = saveSelectionOffsets(el) ?? {
      start: currentText.length,
      end: currentText.length,
    };

    if (normalized.includes('\n')) {
      const lines = normalized.split('\n');
      onPasteMultiLine(paragraph.index, sel.start, sel.end, currentText, lines);
      return;
    }

    const nextText =
      currentText.slice(0, sel.start) + normalized + currentText.slice(sel.end);
    const nextCaret = sel.start + normalized.length;
    el.textContent = nextText;
    restoreSelectionOffsets(el, nextCaret, nextCaret);
    onDraftChange(paragraph.index, nextText);
  };

  const handleClick = (e: React.MouseEvent<HTMLElement>) => {
    const el = elRef.current;
    if (!el) return;
    const winSel = window.getSelection();
    if (winSel && !winSel.isCollapsed) return;

    const target = e.target as HTMLElement | null;
    const occEl = target?.closest('[data-occ-id]') as HTMLElement | null;
    if (occEl) {
      const groupId = occEl.dataset.groupId;
      const occIdx = Number(occEl.dataset.occIdx ?? '0');
      if (groupId) {
        onClickOccurrence(groupId, Number.isFinite(occIdx) ? occIdx : 0);
        return;
      }
    }

    const sel = saveSelectionOffsets(el);
    if (!sel || sel.start !== sel.end) return;

    const currentText = readPlainTextFromElement(el);
    PLAIN_WORD_REGEX.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = PLAIN_WORD_REGEX.exec(currentText)) !== null) {
      const wStart = match.index;
      const wEnd = wStart + match[0].length;
      if (sel.start >= wStart && sel.start <= wEnd) {
        onClickPlainWord({
          paragraphIndex: paragraph.index,
          charStart: wStart,
          charEnd: wEnd,
          surface: match[0],
        });
        return;
      }
    }
  };

  const baseClass =
    paragraph.headingLevel === 1
      ? 'doc-h1'
      : paragraph.headingLevel === 2
        ? 'doc-h2'
        : paragraph.headingLevel >= 3
          ? `doc-h${paragraph.headingLevel}`
          : 'doc-para';

  const className = [
    baseClass,
    'editable-para',
    paragraph.text.length === 0 ? 'editable-para-empty' : '',
  ]
    .filter(Boolean)
    .join(' ');

  const sharedProps = {
    ref: elRef as React.RefObject<never>,
    className,
    style: { textAlign: paragraph.alignment } as React.CSSProperties,
    contentEditable: true,
    suppressContentEditableWarning: true,
    spellCheck: true,
    'data-para-index': paragraph.index,
    onCompositionStart: handleCompositionStart,
    onCompositionEnd: handleCompositionEnd,
    onInput: handleInput,
    onKeyDown: handleKeyDown,
    onPaste: handlePaste,
    onClick: handleClick,
    onBlur: () => onCommitParagraph(paragraph.index),
  };

  if (paragraph.headingLevel === 1) {
    return <h1 {...sharedProps} />;
  }
  if (paragraph.headingLevel === 2) {
    return <h2 {...sharedProps} />;
  }
  if (paragraph.headingLevel >= 3) {
    return <h3 {...sharedProps} />;
  }
  return <p {...sharedProps} />;
};
