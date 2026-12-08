import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { FileText, Sparkles, Upload } from 'lucide-react';
import {
  AnalysisConfig,
  ExportOptions,
  ParsedDocument,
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
import { applyWordEditToDocx } from './core/docx/docxEditor';
import { parseDocxBytes } from './core/docx/docxParser';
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
  const [undoStack, setUndoStack] = useState<ParsedDocument[]>([]);
  const [config, setConfig] = useState<AnalysisConfig>(DEFAULT_CONFIG);
  const [stopwordsState, setStopwordsState] = useState<StopwordsState>(() => loadStopwordsState());
  const stopwords = useMemo(() => buildActiveStopwordsSet(stopwordsState), [stopwordsState]);
  const [exportOptions, setExportOptions] = useState<ExportOptions>(DEFAULT_EXPORT_OPTIONS);

  const [focusMode, setFocusMode] = useState<boolean>(true);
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

  const loadDocxFromBytes = useCallback(async (fileName: string, bytes: Uint8Array) => {
    setErrorMessage(null);
    try {
      const parsed = await parseDocxBytes(fileName, bytes);
      setParsedDoc(parsed);
      setUndoStack([]);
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
  }, []);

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

  const analysis = useMemo(() => {
    if (!parsedDoc || !lemmatizer) return null;
    return analyzeDocumentRepetitions(parsedDoc.paragraphs, lemmatizer, stopwords, config);
  }, [parsedDoc, lemmatizer, stopwords, config]);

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

  const scrollToOccurrence = useCallback((occId: string) => {
    requestAnimationFrame(() => {
      const el = document.getElementById(`occ-${occId}`);
      if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    });
  }, []);

  const handleSelectGroup = useCallback(
    (groupId: string, occIdx = 0) => {
      const group = activeGroups.find((g) => g.id === groupId);
      if (!group) return;
      const safeIdx = Math.max(0, Math.min(occIdx, group.occurrences.length - 1));
      setFocusedGroupId(groupId);
      setActiveOccurrenceIndex(safeIdx);
      const targetOcc = group.occurrences[safeIdx];
      if (targetOcc) {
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

  const handleEditWord = useCallback(
    async (edit: WordEditRequest) => {
      if (!parsedDoc) return;
      setIsApplyingEdit(true);
      setErrorMessage(null);
      try {
        const previousSurface =
          parsedDoc.paragraphs[edit.paragraphIndex]?.text.slice(edit.charStart, edit.charEnd) ?? '';
        const updatedDoc = await applyWordEditToDocx(parsedDoc, edit);
        setUndoStack((prev) => [...prev.slice(-49), parsedDoc]);
        setParsedDoc(updatedDoc);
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
    },
    [parsedDoc, showTimedNotice]
  );

  const handleUndoEdit = useCallback(() => {
    setUndoStack((prev) => {
      if (prev.length === 0) return prev;
      const previousDoc = prev[prev.length - 1];
      setParsedDoc(previousDoc);
      setFocusedGroupId(null);
      setActiveOccurrenceIndex(0);
      showTimedNotice('Última edición deshecha');
      return prev.slice(0, -1);
    });
  }, [showTimedNotice]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) {
        const tag = (e.target as HTMLElement | null)?.tagName;
        if (tag === 'INPUT' || tag === 'TEXTAREA') return;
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
      const outBytes = await exportAnnotatedDocx(parsedDoc, activeGroups, exportOptions);
      downloadUint8ArrayAsFile(outBytes, buildRevisedFileName(parsedDoc.fileName));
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
            paragraphs={parsedDoc.paragraphs}
            activeGroups={activeGroups}
            focusMode={focusMode}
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
