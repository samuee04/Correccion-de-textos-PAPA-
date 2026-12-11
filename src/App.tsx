import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { FileText, Sparkles, Upload } from 'lucide-react';
import {
  AnalysisConfig,
  ExportOptions,
  ParagraphTextEditRequest,
  ParsedDocument,
  PendingCaretTarget,
  WordEditRequest,
} from './types';
import {
  loadBrowserSpanishLemmatizer,
  SpanishLemmatizer,
} from './core/nlp/lemmatizerEs';
import { analyzeDocumentRepetitions } from './core/nlp/repetitionEngine';
import {
  buildActiveStopwordsSet,
  clearAllStopwordsState,
  loadStopwordsState,
  saveStopwordsState,
  StopwordsState,
} from './core/nlp/stopwordsEs';
import {
  applyMultipleParagraphEditsToDocx,
  applyParagraphTextEditToDocx,
  applyWordEditToDocx,
  mergeParagraphWithPreviousInDocx,
  splitParagraphInDocx,
} from './core/docx/docxEditor';
import { parseDocxBytes } from './core/docx/docxParser';
import {
  projectOccurrencesForLiveText,
  projectSegmentsToEditedText,
} from './core/docx/textDiff';
import {
  buildRevisedFileName,
  downloadUint8ArrayAsFile,
  exportAnnotatedDocx,
} from './core/docx/docxExporter';
import { createSampleSpanishDocxBytes } from './core/samples/sampleDocx';
import { ControlBar } from './components/ControlBar';
import { DocumentPreview } from './components/DocumentPreview';
import { RepetitionSidebar } from './components/RepetitionSidebar';
import { StopwordsModal } from './components/StopwordsModal';

const DEFAULT_CONFIG: AnalysisConfig = {
  scopeMode: 'paragraph',
  sentenceWindow: 3,
  wordWindow: 60,
  minOccurrences: 2,
  detectionMode: 'unified',
  minWordLength: 2,
};

const DEFAULT_EXPORT_OPTIONS: ExportOptions = {
  includeHighlights: true,
  highlightStyle: 'shd',
  includeComments: true,
  includeGroupSuperscripts: false,
};

export function App() {
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [lemmatizer, setLemmatizer] = useState<SpanishLemmatizer | null>(null);
  const [dictStatus, setDictStatus] = useState<'loading' | 'ready' | 'error'>('loading');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const [parsedDoc, setParsedDoc] = useState<ParsedDocument | null>(null);
  const docRef = useRef<ParsedDocument | null>(null);
  const [undoStack, setUndoStack] = useState<ParsedDocument[]>([]);
  const [config, setConfig] = useState<AnalysisConfig>(DEFAULT_CONFIG);
  const [stopwordsState, setStopwordsState] = useState<StopwordsState>(() => loadStopwordsState());
  const stopwords = useMemo(() => buildActiveStopwordsSet(stopwordsState), [stopwordsState]);
  const [exportOptions, setExportOptions] = useState<ExportOptions>(DEFAULT_EXPORT_OPTIONS);

  const [focusMode, setFocusMode] = useState<boolean>(true);
  const [editMode, setEditMode] = useState<boolean>(false);
  const [draftParagraphTexts, setDraftParagraphTexts] = useState<Record<number, string>>({});
  const [debouncedDrafts, setDebouncedDrafts] = useState<Record<number, string>>({});
  const draftsRef = useRef<Record<number, string>>({});
  const mutationQueueRef = useRef<Promise<void>>(Promise.resolve());
  const [pendingCaret, setPendingCaret] = useState<PendingCaretTarget | null>(null);

  const [focusedGroupId, setFocusedGroupId] = useState<string | null>(null);
  const [activeOccurrenceIndex, setActiveOccurrenceIndex] = useState<number>(0);

  const [ignoredGroupIds, setIgnoredGroupIds] = useState<Set<string>>(() => new Set());
  const [ignoredKeys, setIgnoredKeys] = useState<Set<string>>(() => new Set());

  const [showStopwordsModal, setShowStopwordsModal] = useState<boolean>(false);
  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [isApplyingEdit, setIsApplyingEdit] = useState<boolean>(false);
  const [lastEditNotice, setLastEditNotice] = useState<string | null>(null);

  const loadDictionary = useCallback(() => {
    setDictStatus('loading');
    setErrorMessage(null);
    return loadBrowserSpanishLemmatizer()
      .then((loaded) => {
        setLemmatizer(loaded);
        setDictStatus('ready');
      })
      .catch((err) => {
        setDictStatus('error');
        setErrorMessage(
          err instanceof Error
            ? err.message
            : 'No se pudo cargar el diccionario lingüístico español.'
        );
      });
  }, []);

  useEffect(() => {
    void loadDictionary();
  }, [loadDictionary]);

  const clearAllDrafts = useCallback(() => {
    draftsRef.current = {};
    setDraftParagraphTexts({});
    setDebouncedDrafts({});
  }, []);

  const commitDocState = useCallback((nextDoc: ParsedDocument, previousForUndo?: ParsedDocument) => {
    if (previousForUndo) {
      setUndoStack((prev) => [...prev.slice(-49), previousForUndo]);
    }
    docRef.current = nextDoc;
    setParsedDoc(nextDoc);
  }, []);

  const enqueueMutation = useCallback(<T,>(task: () => Promise<T>): Promise<T> => {
    const run = mutationQueueRef.current.then(task, task);
    mutationQueueRef.current = run.then(
      () => undefined,
      () => undefined
    );
    return run;
  }, []);

  useEffect(() => {
    const keys = Object.keys(draftParagraphTexts);
    if (keys.length === 0) {
      setDebouncedDrafts({});
      return;
    }
    const timer = window.setTimeout(() => {
      setDebouncedDrafts(draftParagraphTexts);
    }, 200);
    return () => window.clearTimeout(timer);
  }, [draftParagraphTexts]);

  const loadDocxFromBytes = useCallback(
    async (fileName: string, bytes: Uint8Array) => {
      setErrorMessage(null);
      try {
        const parsed = await parseDocxBytes(fileName, bytes);
        docRef.current = parsed;
        setParsedDoc(parsed);
        setUndoStack([]);
        clearAllDrafts();
        setEditMode(false);
        setPendingCaret(null);
        setLastEditNotice(null);
        setFocusedGroupId(null);
        setActiveOccurrenceIndex(0);
        setIgnoredGroupIds(new Set());
        setIgnoredKeys(new Set());
      } catch (err) {
        setErrorMessage(
          err instanceof Error ? err.message : 'Error inesperado al leer el archivo .docx.'
        );
      }
    },
    [clearAllDrafts]
  );

  const handleFileSelected = async (file: File | undefined | null) => {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setErrorMessage('Por favor, selecciona un archivo de Microsoft Word con extensión .docx.');
      return;
    }
    const buffer = await file.arrayBuffer();
    await loadDocxFromBytes(file.name, new Uint8Array(buffer));
  };

  const handleLoadSample = async () => {
    const bytes = await createSampleSpanishDocxBytes();
    await loadDocxFromBytes('ejemplo_manuscrito.docx', bytes);
  };

  const displayParagraphs = useMemo(() => {
    if (!parsedDoc) return [];
    const draftKeys = Object.keys(draftParagraphTexts);
    if (draftKeys.length === 0) return parsedDoc.paragraphs;
    return parsedDoc.paragraphs.map((para) => {
      const draftText = draftParagraphTexts[para.index];
      if (draftText === undefined || draftText === para.text) return para;
      return {
        ...para,
        text: draftText,
        segments: projectSegmentsToEditedText(para.segments, para.text, draftText),
      };
    });
  }, [parsedDoc, draftParagraphTexts]);

  const effectiveParagraphs = useMemo(() => {
    if (!parsedDoc) return [];
    const draftKeys = Object.keys(debouncedDrafts);
    if (draftKeys.length === 0) return parsedDoc.paragraphs;
    return parsedDoc.paragraphs.map((para) => {
      const draftText = debouncedDrafts[para.index];
      if (draftText === undefined || draftText === para.text) return para;
      return {
        ...para,
        text: draftText,
        segments: projectSegmentsToEditedText(para.segments, para.text, draftText),
      };
    });
  }, [parsedDoc, debouncedDrafts]);

  const analysis = useMemo(() => {
    if (!parsedDoc || !lemmatizer) return null;
    return analyzeDocumentRepetitions(effectiveParagraphs, lemmatizer, stopwords, config);
  }, [parsedDoc, effectiveParagraphs, lemmatizer, stopwords, config]);

  const { activeGroups, ignoredGroups } = useMemo(() => {
    if (!analysis) {
      return { activeGroups: [], ignoredGroups: [] };
    }
    const active = [];
    const ignored = [];
    for (const group of analysis.groups) {
      if (ignoredGroupIds.has(group.id) || ignoredKeys.has(group.key)) {
        ignored.push(group);
      } else {
        active.push(group);
      }
    }
    return { activeGroups: active, ignoredGroups: ignored };
  }, [analysis, ignoredGroupIds, ignoredKeys]);

  const displayActiveGroups = useMemo(() => {
    const draftKeys = Object.keys(draftParagraphTexts);
    if (draftKeys.length === 0 || activeGroups.length === 0) {
      return activeGroups;
    }

    const dirtyParagraphs = new Set<number>();
    for (const key of draftKeys) {
      const idx = Number(key);
      const draftText = draftParagraphTexts[idx];
      const analyzedText = effectiveParagraphs[idx]?.text;
      if (draftText !== undefined && analyzedText !== undefined && draftText !== analyzedText) {
        dirtyParagraphs.add(idx);
      }
    }
    if (dirtyParagraphs.size === 0) {
      return activeGroups;
    }

    return activeGroups.map((group) => {
      const hasDirtyOcc = group.occurrences.some((occ) =>
        dirtyParagraphs.has(occ.paragraphIndex)
      );
      if (!hasDirtyOcc) return group;

      const byPara = new Map<number, typeof group.occurrences>();
      for (const occ of group.occurrences) {
        let list = byPara.get(occ.paragraphIndex);
        if (!list) {
          list = [];
          byPara.set(occ.paragraphIndex, list);
        }
        list.push(occ);
      }

      const nextOccurrences: typeof group.occurrences = [];
      for (const [pIdx, paraOccs] of byPara.entries()) {
        if (!dirtyParagraphs.has(pIdx)) {
          nextOccurrences.push(...paraOccs);
        } else {
          nextOccurrences.push(
            ...projectOccurrencesForLiveText(
              paraOccs,
              effectiveParagraphs[pIdx].text,
              draftParagraphTexts[pIdx]
            )
          );
        }
      }

      nextOccurrences.sort((a, b) =>
        a.paragraphIndex !== b.paragraphIndex
          ? a.paragraphIndex - b.paragraphIndex
          : a.charStart - b.charStart
      );

      return {
        ...group,
        occurrences: nextOccurrences,
      };
    });
  }, [activeGroups, draftParagraphTexts, effectiveParagraphs]);

  const scrollToOccurrence = useCallback((occId: string) => {
    requestAnimationFrame(() => {
      const el = document.getElementById(`occ-${occId}`);
      if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    });
  }, []);

  const handleSelectGroup = useCallback(
    (groupId: string, occIdx = 0, shouldScroll = true) => {
      const group = activeGroups.find((g) => g.id === groupId);
      if (!group) return;
      const safeIdx = Math.max(0, Math.min(occIdx, group.occurrences.length - 1));
      setFocusedGroupId(groupId);
      setActiveOccurrenceIndex(safeIdx);
      const targetOcc = group.occurrences[safeIdx];
      if (targetOcc && shouldScroll) {
        scrollToOccurrence(targetOcc.id);
      }
    },
    [activeGroups, scrollToOccurrence]
  );

  const handleStepOccurrence = useCallback(
    (delta: number) => {
      if (!focusedGroupId) return;
      const group = activeGroups.find((g) => g.id === focusedGroupId);
      if (!group || group.occurrences.length === 0) return;
      const len = group.occurrences.length;
      const nextIdx = (activeOccurrenceIndex + delta + len) % len;
      setActiveOccurrenceIndex(nextIdx);
      scrollToOccurrence(group.occurrences[nextIdx].id);
    },
    [focusedGroupId, activeGroups, activeOccurrenceIndex, scrollToOccurrence]
  );

  const handleIgnoreGroup = useCallback(
    (groupId: string) => {
      setIgnoredGroupIds((prev) => {
        const next = new Set(prev);
        next.add(groupId);
        return next;
      });
      if (focusedGroupId === groupId) {
        setFocusedGroupId(null);
      }
    },
    [focusedGroupId]
  );

  const handleIgnoreKeyGlobally = useCallback(
    (key: string) => {
      setIgnoredKeys((prev) => {
        const next = new Set(prev);
        next.add(key);
        return next;
      });
      setFocusedGroupId(null);
    },
    []
  );

  const handleRestoreGroup = useCallback((groupId: string) => {
    setIgnoredGroupIds((prev) => {
      const next = new Set(prev);
      next.delete(groupId);
      return next;
    });
  }, []);

  const handleRestoreKey = useCallback((key: string) => {
    setIgnoredKeys((prev) => {
      const next = new Set(prev);
      next.delete(key);
      return next;
    });
  }, []);

  const handleRestoreAllIgnored = useCallback(() => {
    setIgnoredGroupIds(new Set());
    setIgnoredKeys(new Set());
  }, []);

  const handleUpdateStopwordsState = useCallback((next: StopwordsState) => {
    setStopwordsState(next);
    saveStopwordsState(next);
  }, []);

  const handleClearAllStopwords = useCallback(() => {
    setStopwordsState(clearAllStopwordsState());
  }, []);

  const showTimedNotice = useCallback((message: string) => {
    setLastEditNotice(message);
    setTimeout(() => {
      setLastEditNotice((current) => (current === message ? null : current));
    }, 3500);
  }, []);

  const flushDraftsInternal = useCallback(
    async (paragraphIndices?: number[]): Promise<ParsedDocument | null> => {
      const currentDoc = docRef.current;
      if (!currentDoc) return null;

      const entries = Object.entries(draftsRef.current)
        .map(([k, v]) => ({ paragraphIndex: Number(k), newText: v }))
        .filter((item) => {
          if (paragraphIndices && !paragraphIndices.includes(item.paragraphIndex)) {
            return false;
          }
          const para = currentDoc.paragraphs[item.paragraphIndex];
          return para && para.text !== item.newText;
        });

      if (entries.length === 0) {
        if (!paragraphIndices) {
          clearAllDrafts();
        }
        return currentDoc;
      }

      const nextDoc = await applyMultipleParagraphEditsToDocx(currentDoc, entries);
      if (nextDoc !== currentDoc) {
        commitDocState(nextDoc, currentDoc);
      }

      if (!paragraphIndices) {
        clearAllDrafts();
      } else {
        const flushedSet = new Set(paragraphIndices);
        const remaining: Record<number, string> = {};
        for (const [k, v] of Object.entries(draftsRef.current)) {
          const idx = Number(k);
          if (!flushedSet.has(idx)) remaining[idx] = v;
        }
        draftsRef.current = remaining;
        setDraftParagraphTexts(remaining);
        setDebouncedDrafts((prev) => {
          const copy = { ...prev };
          for (const idx of paragraphIndices) delete copy[idx];
          return copy;
        });
      }

      return nextDoc;
    },
    [clearAllDrafts, commitDocState]
  );

  const handleDraftChange = useCallback((paragraphIndex: number, nextText: string) => {
    const baseText = docRef.current?.paragraphs[paragraphIndex]?.text;
    const nextDrafts = { ...draftsRef.current };
    if (baseText !== undefined && nextText === baseText) {
      delete nextDrafts[paragraphIndex];
    } else {
      nextDrafts[paragraphIndex] = nextText;
    }
    draftsRef.current = nextDrafts;
    setDraftParagraphTexts(nextDrafts);
  }, []);

  const handleCommitParagraph = useCallback(
    (paragraphIndex: number) => {
      void enqueueMutation(async () => {
        try {
          await flushDraftsInternal([paragraphIndex]);
        } catch (err) {
          setErrorMessage(
            err instanceof Error ? err.message : 'No se pudieron guardar los cambios del párrafo.'
          );
        }
      });
    },
    [enqueueMutation, flushDraftsInternal]
  );

  const handleToggleEditMode = useCallback(async () => {
    if (editMode) {
      await enqueueMutation(async () => {
        await flushDraftsInternal();
      });
      setEditMode(false);
    } else {
      setEditMode(true);
    }
  }, [editMode, enqueueMutation, flushDraftsInternal]);

  const handleSplitParagraph = useCallback(
    (paragraphIndex: number, splitOffset: number, currentText: string) => {
      void enqueueMutation(async () => {
        setIsApplyingEdit(true);
        setErrorMessage(null);
        try {
          // Commit any drafts in other paragraphs first so indices/text stay synced
          const otherIndices = Object.keys(draftsRef.current)
            .map(Number)
            .filter((idx) => idx !== paragraphIndex);
          if (otherIndices.length > 0) {
            await flushDraftsInternal(otherIndices);
          }

          const currentDoc = docRef.current;
          if (!currentDoc) return;

          const updatedDoc = await splitParagraphInDocx(
            currentDoc,
            paragraphIndex,
            splitOffset,
            currentText
          );
          clearAllDrafts();
          commitDocState(updatedDoc, currentDoc);
          setFocusedGroupId(null);
          setActiveOccurrenceIndex(0);
          setPendingCaret({ paragraphIndex: paragraphIndex + 1, offset: 0 });
        } catch (err) {
          setErrorMessage(
            err instanceof Error ? err.message : 'No se pudo dividir el párrafo.'
          );
        } finally {
          setIsApplyingEdit(false);
        }
      });
    },
    [clearAllDrafts, commitDocState, enqueueMutation, flushDraftsInternal]
  );

  const handleMergeWithPrevious = useCallback(
    (paragraphIndex: number, currentText: string) => {
      if (paragraphIndex <= 0) return;
      void enqueueMutation(async () => {
        setIsApplyingEdit(true);
        setErrorMessage(null);
        try {
          const otherIndices = Object.keys(draftsRef.current)
            .map(Number)
            .filter((idx) => idx !== paragraphIndex && idx !== paragraphIndex - 1);
          if (otherIndices.length > 0) {
            await flushDraftsInternal(otherIndices);
          }

          const currentDoc = docRef.current;
          if (!currentDoc) return;

          const pendingPrevText = draftsRef.current[paragraphIndex - 1];
          const result = await mergeParagraphWithPreviousInDocx(
            currentDoc,
            paragraphIndex,
            currentText,
            pendingPrevText
          );
          if (!result.merged) return;

          clearAllDrafts();
          commitDocState(result.doc, currentDoc);
          setFocusedGroupId(null);
          setActiveOccurrenceIndex(0);
          setPendingCaret({
            paragraphIndex: paragraphIndex - 1,
            offset: result.mergedOffset,
          });
        } catch (err) {
          setErrorMessage(
            err instanceof Error ? err.message : 'No se pudieron unir los párrafos.'
          );
        } finally {
          setIsApplyingEdit(false);
        }
      });
    },
    [clearAllDrafts, commitDocState, enqueueMutation, flushDraftsInternal]
  );

  const handleMergeNextIntoCurrent = useCallback(
    (paragraphIndex: number, currentText: string) => {
      void enqueueMutation(async () => {
        setIsApplyingEdit(true);
        setErrorMessage(null);
        try {
          const otherIndices = Object.keys(draftsRef.current)
            .map(Number)
            .filter((idx) => idx !== paragraphIndex && idx !== paragraphIndex + 1);
          if (otherIndices.length > 0) {
            await flushDraftsInternal(otherIndices);
          }

          const currentDoc = docRef.current;
          if (!currentDoc || paragraphIndex + 1 >= currentDoc.paragraphs.length) return;

          const pendingNextText = draftsRef.current[paragraphIndex + 1];
          const result = await mergeParagraphWithPreviousInDocx(
            currentDoc,
            paragraphIndex + 1,
            pendingNextText,
            currentText
          );
          if (!result.merged) return;

          clearAllDrafts();
          commitDocState(result.doc, currentDoc);
          setFocusedGroupId(null);
          setActiveOccurrenceIndex(0);
          setPendingCaret({
            paragraphIndex,
            offset: result.mergedOffset,
          });
        } catch (err) {
          setErrorMessage(
            err instanceof Error ? err.message : 'No se pudieron unir los párrafos.'
          );
        } finally {
          setIsApplyingEdit(false);
        }
      });
    },
    [clearAllDrafts, commitDocState, enqueueMutation, flushDraftsInternal]
  );

  const handlePasteMultiLine = useCallback(
    (
      paragraphIndex: number,
      replaceStart: number,
      replaceEnd: number,
      currentText: string,
      lines: string[]
    ) => {
      void enqueueMutation(async () => {
        setIsApplyingEdit(true);
        setErrorMessage(null);
        try {
          await flushDraftsInternal(
            Object.keys(draftsRef.current)
              .map(Number)
              .filter((idx) => idx !== paragraphIndex)
          );
          const originalDoc = docRef.current;
          if (!originalDoc) return;

          const prefix = currentText.slice(0, replaceStart) + (lines[0] ?? '');
          const suffix = currentText.slice(replaceEnd);

          let workingDoc = await splitParagraphInDocx(
            originalDoc,
            paragraphIndex,
            prefix.length,
            prefix + suffix
          );

          for (let k = 1; k < lines.length; k++) {
            const targetIdx = paragraphIndex + k;
            const lineText = lines[k];
            const tailExisting = workingDoc.paragraphs[targetIdx]?.text ?? '';
            if (k < lines.length - 1) {
              workingDoc = await splitParagraphInDocx(
                workingDoc,
                targetIdx,
                lineText.length,
                lineText + tailExisting
              );
            } else {
              const editReq: ParagraphTextEditRequest = {
                paragraphIndex: targetIdx,
                newText: lineText + tailExisting,
              };
              workingDoc = await applyParagraphTextEditToDocx(workingDoc, editReq);
            }
          }

          clearAllDrafts();
          commitDocState(workingDoc, originalDoc);
          setFocusedGroupId(null);
          setActiveOccurrenceIndex(0);
          const finalIdx = paragraphIndex + lines.length - 1;
          setPendingCaret({
            paragraphIndex: finalIdx,
            offset: (lines[lines.length - 1] ?? '').length,
          });
        } catch (err) {
          setErrorMessage(
            err instanceof Error ? err.message : 'No se pudo pegar el texto multilínea.'
          );
        } finally {
          setIsApplyingEdit(false);
        }
      });
    },
    [clearAllDrafts, commitDocState, enqueueMutation, flushDraftsInternal]
  );

  const handleNavigateParagraphEdge = useCallback(
    (targetParagraphIndex: number, edge: 'start' | 'end') => {
      const para = displayParagraphs[targetParagraphIndex];
      if (!para) return;
      setPendingCaret({
        paragraphIndex: targetParagraphIndex,
        offset: edge === 'start' ? 0 : para.text.length,
      });
    },
    [displayParagraphs]
  );

  const handleEditWord = useCallback(
    async (edit: WordEditRequest) => {
      await enqueueMutation(async () => {
        setIsApplyingEdit(true);
        setErrorMessage(null);
        try {
          const flushedDoc = await flushDraftsInternal();
          const baseDoc = flushedDoc ?? docRef.current;
          if (!baseDoc) return;

          const previousSurface =
            baseDoc.paragraphs[edit.paragraphIndex]?.text.slice(
              edit.charStart,
              edit.charEnd
            ) ?? '';
          const updatedDoc = await applyWordEditToDocx(baseDoc, edit);
          commitDocState(updatedDoc, baseDoc);
          setFocusedGroupId(null);
          setActiveOccurrenceIndex(0);
          if (edit.replacement) {
            showTimedNotice(`Texto actualizado: «${previousSurface}» → «${edit.replacement}»`);
          } else {
            showTimedNotice(`Palabra «${previousSurface}» eliminada`);
          }
        } catch (err) {
          setErrorMessage(
            err instanceof Error ? err.message : 'No se pudo aplicar la edición en el documento.'
          );
        } finally {
          setIsApplyingEdit(false);
        }
      });
    },
    [commitDocState, enqueueMutation, flushDraftsInternal, showTimedNotice]
  );

  const handleUndoEdit = useCallback(() => {
    void enqueueMutation(async () => {
      clearAllDrafts();
      setUndoStack((prev) => {
        if (prev.length === 0) return prev;
        const previousDoc = prev[prev.length - 1];
        docRef.current = previousDoc;
        setParsedDoc(previousDoc);
        setFocusedGroupId(null);
        setActiveOccurrenceIndex(0);
        showTimedNotice('Última edición deshecha');
        return prev.slice(0, -1);
      });
    });
  }, [clearAllDrafts, enqueueMutation, showTimedNotice]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) {
        const target = e.target as HTMLElement | null;
        const tag = target?.tagName;
        if (tag === 'INPUT' || tag === 'TEXTAREA') return;
        if (target?.isContentEditable && Object.keys(draftsRef.current).length > 0) {
          return;
        }
        if (undoStack.length > 0) {
          e.preventDefault();
          handleUndoEdit();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [undoStack.length, handleUndoEdit]);

  const handleDownloadDocx = async () => {
    if (!parsedDoc) return;
    setIsExporting(true);
    setErrorMessage(null);
    try {
      await enqueueMutation(async () => {
        const latestDoc = (await flushDraftsInternal()) ?? docRef.current;
        if (!latestDoc || !lemmatizer) return;

        const freshAnalysis = analyzeDocumentRepetitions(
          latestDoc.paragraphs,
          lemmatizer,
          stopwords,
          config
        );
        const freshActiveGroups = freshAnalysis.groups.filter(
          (g) => !ignoredGroupIds.has(g.id) && !ignoredKeys.has(g.key)
        );
        const outBytes = await exportAnnotatedDocx(
          latestDoc,
          freshActiveGroups,
          exportOptions
        );
        downloadUint8ArrayAsFile(outBytes, buildRevisedFileName(latestDoc.fileName));
      });
    } catch (err) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'No se pudo generar el archivo Word (.docx) anotado.'
      );
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="app-shell">
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        style={{ display: 'none' }}
        onChange={(e) => {
          handleFileSelected(e.target.files?.[0]);
          e.target.value = '';
        }}
      />

      <ControlBar
        fileName={parsedDoc?.fileName ?? null}
        config={config}
        onConfigChange={(next) => {
          setConfig(next);
          setFocusedGroupId(null);
        }}
        focusMode={focusMode}
        onToggleFocusMode={() => setFocusMode((v) => !v)}
        editMode={editMode}
        onToggleEditMode={() => void handleToggleEditMode()}
        onOpenFilePicker={() => fileInputRef.current?.click()}
        onOpenStopwords={() => setShowStopwordsModal(true)}
        stopwordsCount={stopwords.size}
        exportOptions={exportOptions}
        onExportOptionsChange={setExportOptions}
        onDownloadDocx={handleDownloadDocx}
        isExporting={isExporting}
        activeGroupCount={activeGroups.length}
        undoCount={undoStack.length}
        onUndoEdit={handleUndoEdit}
      />

      {errorMessage && (
        <div className="banner-error" role="alert">
          {errorMessage}
        </div>
      )}

      {dictStatus === 'loading' && (
        <div className="welcome-container">
          <div className="dropzone-card">
            <p className="dropzone-title">Cargando diccionario morfológico español...</p>
            <p className="dropzone-desc">
              Preparando el análisis de lemas y verbos irregulares en local. Tardará menos de un
              segundo.
            </p>
          </div>
        </div>
      )}

      {dictStatus === 'error' && (
        <div className="welcome-container">
          <div className="dropzone-card">
            <p className="dropzone-title">No se pudo cargar el diccionario español</p>
            <p className="dropzone-desc">
              Comprueba que la aplicación está en ejecución y pulsa reintentar para cargar el
              diccionario morfológico.
            </p>
            <button
              type="button"
              className="btn btn-primary"
              onClick={() => void loadDictionary()}
            >
              Reintentar carga
            </button>
          </div>
        </div>
      )}

      {dictStatus === 'ready' && !parsedDoc && (
        <main className="welcome-container">
          <div
            className={`dropzone-card ${isDragging ? 'dragging' : ''}`}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragging(false);
              handleFileSelected(e.dataTransfer.files?.[0]);
            }}
            onClick={() => fileInputRef.current?.click()}
          >
            <div className="dropzone-icon">
              <Upload size={28} />
            </div>
            <h2 className="dropzone-title">Sube tu manuscrito de Word (.docx)</h2>
            <p className="dropzone-desc">
              Arrastra el archivo aquí o pulsa el botón para examinarlo. Todo el análisis se realiza
              en tu propio ordenador: el texto nunca sale de tu equipo.
            </p>
            <div className="dropzone-buttons" onClick={(e) => e.stopPropagation()}>
              <button
                type="button"
                className="btn btn-primary"
                onClick={() => fileInputRef.current?.click()}
              >
                <FileText size={16} />
                Elegir archivo .docx
              </button>
              <button
                type="button"
                className="btn btn-secondary"
                onClick={handleLoadSample}
              >
                <Sparkles size={16} />
                Probar con un texto de ejemplo
              </button>
            </div>
          </div>

          <div className="feature-pills">
            <div className="feature-pill">
              <strong>Detección unificada en una pasada</strong>
              Detecta palabras exactas, verbos irregulares (<em>fui / iba / ir</em>) y familias
              léxicas (<em>caminar / caminante</em>) sin duplicar marcas.
            </div>
            <div className="feature-pill">
              <strong>Edición directa y sin saturación</strong>
              Haz clic en cualquier palabra para corregirla al instante, enfocar sus parejas o
              ignorar falsos positivos antes de exportar.
            </div>
            <div className="feature-pill">
              <strong>Formato Word intacto</strong>
              Descarga un nuevo documento Word conservando títulos, negritas y cursivas, con
              colores visibles y comentarios al margen.
            </div>
          </div>
        </main>
      )}

      {dictStatus === 'ready' && parsedDoc && analysis && (
        <main className="workspace-grid">
          <DocumentPreview
            paragraphs={displayParagraphs}
            activeGroups={displayActiveGroups}
            focusMode={focusMode}
            editMode={editMode}
            onToggleEditMode={() => void handleToggleEditMode()}
            pendingCaret={pendingCaret}
            onConsumePendingCaret={() => setPendingCaret(null)}
            onDraftChange={handleDraftChange}
            onCommitParagraph={handleCommitParagraph}
            onSplitParagraph={handleSplitParagraph}
            onMergeWithPrevious={handleMergeWithPrevious}
            onMergeNextIntoCurrent={handleMergeNextIntoCurrent}
            onPasteMultiLine={handlePasteMultiLine}
            onNavigateParagraphEdge={handleNavigateParagraphEdge}
            hasPendingDrafts={Object.keys(draftParagraphTexts).length > 0}
            focusedGroupId={focusedGroupId}
            activeOccurrenceIndex={activeOccurrenceIndex}
            onSelectGroup={handleSelectGroup}
            onClearFocus={() => setFocusedGroupId(null)}
            onStepOccurrence={handleStepOccurrence}
            onIgnoreGroup={handleIgnoreGroup}
            onIgnoreKeyGlobally={handleIgnoreKeyGlobally}
            onEditWord={handleEditWord}
            isApplyingEdit={isApplyingEdit}
            lastEditNotice={lastEditNotice}
          />

          <RepetitionSidebar
            totalWords={analysis.totalWords}
            activeGroups={activeGroups}
            ignoredGroups={ignoredGroups}
            ignoredKeys={[...ignoredKeys]}
            focusedGroupId={focusedGroupId}
            onSelectGroup={(id) => handleSelectGroup(id, 0)}
            onIgnoreGroup={handleIgnoreGroup}
            onRestoreGroup={handleRestoreGroup}
            onRestoreKey={handleRestoreKey}
            onRestoreAllIgnored={handleRestoreAllIgnored}
          />
        </main>
      )}

      {showStopwordsModal && (
        <StopwordsModal
          state={stopwordsState}
          activeCount={stopwords.size}
          onUpdateState={handleUpdateStopwordsState}
          onClearAll={handleClearAllStopwords}
          onClose={() => setShowStopwordsModal(false)}
        />
      )}
    </div>
  );
}

export default App;
