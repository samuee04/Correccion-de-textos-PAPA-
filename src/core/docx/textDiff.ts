import { DocSegment, Occurrence } from '../../types';

export interface TextPatch {
  start: number;
  end: number;
  replacement: string;
}

interface IndexedToken {
  value: string;
  start: number;
  end: number;
}

const DIFF_TOKEN_REGEX = /\p{L}+|\s+|./gsu;

/**
 * Replaces browser-injected non-breaking spaces (`\u00A0`) with regular ASCII spaces
 * inside newly typed/edited fragments so `.docx` XML stays clean.
 */
export function normalizeTypedSpaces(text: string): string {
  return text.replace(/\u00A0/g, ' ');
}

function tokenizeForDiff(text: string, baseOffset: number): IndexedToken[] {
  const tokens: IndexedToken[] = [];
  DIFF_TOKEN_REGEX.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = DIFF_TOKEN_REGEX.exec(text)) !== null) {
    tokens.push({
      value: match[0],
      start: baseOffset + match.index,
      end: baseOffset + match.index + match[0].length,
    });
  }
  return tokens;
}

function refinePatch(
  oldText: string,
  oldStart: number,
  oldEnd: number,
  newText: string,
  newStart: number,
  newEnd: number
): TextPatch | null {
  let oS = oldStart;
  let oE = oldEnd;
  let nS = newStart;
  let nE = newEnd;

  while (oS < oE && nS < nE && oldText[oS] === newText[nS]) {
    oS++;
    nS++;
  }
  while (oE > oS && nE > nS && oldText[oE - 1] === newText[nE - 1]) {
    oE--;
    nE--;
  }

  const replacement = normalizeTypedSpaces(newText.slice(nS, nE));
  if (oS === oE && replacement.length === 0) {
    return null;
  }
  return {
    start: oS,
    end: oE,
    replacement,
  };
}

/**
 * Computes minimal disjoint patches `[start, end) -> replacement` transforming `oldText`
 * into `newText` (with newly inserted `\u00A0` normalized to `' '`).
 * Preserves untouched regions so intermediate formatted `<w:r>` runs stay intact.
 */
export function computeTextPatches(oldText: string, newText: string): TextPatch[] {
  if (oldText === newText) {
    return [];
  }

  let prefixLen = 0;
  const minLen = Math.min(oldText.length, newText.length);
  while (prefixLen < minLen && oldText[prefixLen] === newText[prefixLen]) {
    prefixLen++;
  }

  let oldSuffixStart = oldText.length;
  let newSuffixStart = newText.length;
  while (
    oldSuffixStart > prefixLen &&
    newSuffixStart > prefixLen &&
    oldText[oldSuffixStart - 1] === newText[newSuffixStart - 1]
  ) {
    oldSuffixStart--;
    newSuffixStart--;
  }

  const oldMid = oldText.slice(prefixLen, oldSuffixStart);
  const newMid = newText.slice(prefixLen, newSuffixStart);

  if (oldMid.length === 0 || newMid.length === 0) {
    const single = refinePatch(
      oldText,
      prefixLen,
      oldSuffixStart,
      newText,
      prefixLen,
      newSuffixStart
    );
    return single ? [single] : [];
  }

  const oldTokens = tokenizeForDiff(oldMid, prefixLen);
  const newTokens = tokenizeForDiff(newMid, prefixLen);

  // Safeguard against quadratic DP memory on massive paragraphs
  if (oldTokens.length * newTokens.length > 250_000) {
    const fallback = refinePatch(
      oldText,
      prefixLen,
      oldSuffixStart,
      newText,
      prefixLen,
      newSuffixStart
    );
    return fallback ? [fallback] : [];
  }

  const m = oldTokens.length;
  const n = newTokens.length;
  const dp = new Int32Array((m + 1) * (n + 1));
  const stride = n + 1;

  for (let i = m - 1; i >= 0; i--) {
    const oVal = oldTokens[i].value;
    const row = i * stride;
    const nextRow = (i + 1) * stride;
    for (let j = n - 1; j >= 0; j--) {
      if (oVal === newTokens[j].value) {
        dp[row + j] = dp[nextRow + j + 1] + 1;
      } else {
        const down = dp[nextRow + j];
        const right = dp[row + j + 1];
        dp[row + j] = down >= right ? down : right;
      }
    }
  }

  // Reconstruct matched token anchors
  const anchors: Array<{ oldIdx: number; newIdx: number }> = [];
  let i = 0;
  let j = 0;
  while (i < m && j < n) {
    if (oldTokens[i].value === newTokens[j].value) {
      anchors.push({ oldIdx: i, newIdx: j });
      i++;
      j++;
    } else if (dp[(i + 1) * stride + j] >= dp[i * stride + (j + 1)]) {
      i++;
    } else {
      j++;
    }
  }

  const patches: TextPatch[] = [];
  let prevOldChar = prefixLen;
  let prevNewChar = prefixLen;

  for (const anchor of anchors) {
    const oTok = oldTokens[anchor.oldIdx];
    const nTok = newTokens[anchor.newIdx];
    const patch = refinePatch(
      oldText,
      prevOldChar,
      oTok.start,
      newText,
      prevNewChar,
      nTok.start
    );
    if (patch) {
      patches.push(patch);
    }
    prevOldChar = oTok.end;
    prevNewChar = nTok.end;
  }

  const tailPatch = refinePatch(
    oldText,
    prevOldChar,
    oldSuffixStart,
    newText,
    prevNewChar,
    newSuffixStart
  );
  if (tailPatch) {
    patches.push(tailPatch);
  }

  return patches;
}

function mergeSegmentsList(segments: DocSegment[]): DocSegment[] {
  const merged: DocSegment[] = [];
  let cursor = 0;
  for (const seg of segments) {
    if (seg.text.length === 0) continue;
    const prev = merged[merged.length - 1];
    if (
      prev &&
      prev.style.bold === seg.style.bold &&
      prev.style.italic === seg.style.italic &&
      prev.style.underline === seg.style.underline
    ) {
      prev.text += seg.text;
      prev.charEnd = cursor + seg.text.length;
    } else {
      merged.push({
        text: seg.text,
        charStart: cursor,
        charEnd: cursor + seg.text.length,
        style: { ...seg.style },
      });
    }
    cursor += seg.text.length;
  }
  return merged;
}

/**
 * Projects existing `DocSegment[]` formatting onto live edited paragraph text
 * before the `.docx` XML is rewritten, preserving bold/italic/underline alignment.
 */
export function projectSegmentsToEditedText(
  oldSegments: DocSegment[],
  oldText: string,
  newText: string
): DocSegment[] {
  if (oldText === newText) {
    return oldSegments.map((s) => ({ ...s, style: { ...s.style } }));
  }
  if (newText.length === 0) {
    return [];
  }
  if (oldSegments.length === 0) {
    return [
      {
        text: newText,
        charStart: 0,
        charEnd: newText.length,
        style: { bold: false, italic: false, underline: false },
      },
    ];
  }

  const patches = computeTextPatches(oldText, newText);
  if (patches.length === 0) {
    return oldSegments.map((s) => ({ ...s, style: { ...s.style } }));
  }

  let working: DocSegment[] = oldSegments.map((s) => ({
    text: s.text,
    charStart: s.charStart,
    charEnd: s.charEnd,
    style: { ...s.style },
  }));

  for (let pIdx = patches.length - 1; pIdx >= 0; pIdx--) {
    const patch = patches[pIdx];
    const next: DocSegment[] = [];

    if (patch.start === patch.end) {
      let inserted = false;
      for (let idx = 0; idx < working.length; idx++) {
        const seg = working[idx];
        if (!inserted && patch.start >= seg.charStart && patch.start <= seg.charEnd) {
          const local = patch.start - seg.charStart;
          next.push({
            ...seg,
            text: seg.text.slice(0, local) + patch.replacement + seg.text.slice(local),
          });
          inserted = true;
        } else {
          next.push(seg);
        }
      }
      if (!inserted) {
        const fallbackStyle = working[working.length - 1]?.style ?? {
          bold: false,
          italic: false,
          underline: false,
        };
        next.push({
          text: patch.replacement,
          charStart: 0,
          charEnd: patch.replacement.length,
          style: { ...fallbackStyle },
        });
      }
    } else {
      let placedReplacement = false;
      for (const seg of working) {
        if (seg.charEnd <= patch.start || seg.charStart >= patch.end) {
          next.push(seg);
          continue;
        }

        const localStart = Math.max(0, patch.start - seg.charStart);
        const localEnd = Math.min(seg.text.length, patch.end - seg.charStart);
        const before = seg.text.slice(0, localStart);
        const after = seg.text.slice(localEnd);

        if (!placedReplacement) {
          const combined = before + patch.replacement + after;
          if (combined.length > 0) {
            next.push({ ...seg, text: combined });
          }
          placedReplacement = true;
        } else {
          const remaining = before + after;
          if (remaining.length > 0) {
            next.push({ ...seg, text: remaining });
          }
        }
      }
    }

    working = mergeSegmentsList(next);
  }

  return mergeSegmentsList(working);
}

function patchTouchesOccurrence(patch: TextPatch, occ: Occurrence): boolean {
  if (patch.start === patch.end) {
    if (patch.start === occ.charEnd && /^\s/.test(patch.replacement)) {
      return false;
    }
    if (patch.start === occ.charStart && /\s$/.test(patch.replacement)) {
      return false;
    }
    return patch.start >= occ.charStart && patch.start <= occ.charEnd;
  }
  return patch.start <= occ.charEnd && patch.end >= occ.charStart;
}

/**
 * Shifts or drops a paragraph's occurrences immediately as the user types (`liveText`)
 * relative to the last analyzed text (`analyzedText`) so highlights stay locked on words
 * and stale highlights on words currently being edited disappear until NLP re-runs.
 */
export function projectOccurrencesForLiveText(
  occurrences: Occurrence[],
  analyzedText: string,
  liveText: string
): Occurrence[] {
  if (occurrences.length === 0 || analyzedText === liveText) {
    return occurrences;
  }

  const patches = computeTextPatches(analyzedText, liveText);
  if (patches.length === 0) {
    return occurrences;
  }

  const projected: Occurrence[] = [];
  for (const occ of occurrences) {
    if (patches.some((p) => patchTouchesOccurrence(p, occ))) {
      continue;
    }

    let delta = 0;
    for (const p of patches) {
      const isBefore =
        p.end < occ.charStart ||
        (p.end === occ.charStart &&
          (p.start < p.end || (p.start === occ.charStart && /\s$/.test(p.replacement))));
      if (isBefore) {
        delta += p.replacement.length - (p.end - p.start);
      }
    }

    if (delta === 0) {
      projected.push(occ);
    } else {
      projected.push({
        ...occ,
        charStart: occ.charStart + delta,
        charEnd: occ.charEnd + delta,
      });
    }
  }

  return projected;
}
