import React, { useState } from 'react';
import {
  BookOpenText,
  Download,
  Eye,
  FileUp,
  ListFilter,
  Palette,
  PenLine,
  SlidersHorizontal,
  Undo2,
} from 'lucide-react';
import {
  AnalysisConfig,
  DetectionMode,
  ExportOptions,
  ScopeMode,
} from '../types';

interface ControlBarProps {
  fileName: string | null;
  config: AnalysisConfig;
  onConfigChange: (next: AnalysisConfig) => void;
  focusMode: boolean;
  onToggleFocusMode: () => void;
  editMode: boolean;
  onToggleEditMode: () => void;
  onOpenFilePicker: () => void;
  onOpenStopwords: () => void;
  stopwordsCount: number;
  exportOptions: ExportOptions;
  onExportOptionsChange: (next: ExportOptions) => void;
  onDownloadDocx: () => void;
  isExporting: boolean;
  activeGroupCount: number;
  undoCount: number;
  onUndoEdit: () => void;
}

export const ControlBar: React.FC<ControlBarProps> = ({
  fileName,
  config,
  onConfigChange,
  focusMode,
  onToggleFocusMode,
  editMode,
  onToggleEditMode,
  onOpenFilePicker,
  onOpenStopwords,
  stopwordsCount,
  exportOptions,
  onExportOptionsChange,
  onDownloadDocx,
  isExporting,
  activeGroupCount,
  undoCount,
  onUndoEdit,
}) => {
  const [showExportMenu, setShowExportMenu] = useState(false);

  const updateConfig = (patch: Partial<AnalysisConfig>) => {
    onConfigChange({ ...config, ...patch });
  };

  return (
    <header className="top-header">
      <div className="header-inner">
        <div className="brand-row">
          <div className="brand-title-group">
            <div className="brand-icon" aria-hidden="true">
              <BookOpenText size={19} />
            </div>
            <div>
              <h1 className="brand-title">Detector de Repeticiones en Español</h1>
              <p className="brand-subtitle">
                {fileName ? `Documento abierto: ${fileName}` : 'Corrector local para manuscritos Word (.docx)'}
              </p>
            </div>
          </div>

          <div className="doc-actions-row">
            <button
              type="button"
              className="btn btn-secondary"
              onClick={onOpenFilePicker}
            >
              <FileUp size={16} />
              {fileName ? 'Cambiar archivo' : 'Subir .docx'}
            </button>

            <button
              type="button"
              className="btn btn-secondary"
              onClick={onOpenStopwords}
            >
              <ListFilter size={16} />
              Palabras vacías ({stopwordsCount})
            </button>

            {fileName && undoCount > 0 && (
              <button
                type="button"
                className="btn btn-secondary"
                onClick={onUndoEdit}
                title="Deshacer la última edición de palabra (Ctrl+Z)"
              >
                <Undo2 size={16} />
                Deshacer ({undoCount})
              </button>
            )}

            {fileName && (
              <div className="export-wrapper">
                <button
                  type="button"
                  className="btn btn-primary"
                  onClick={onDownloadDocx}
                  disabled={isExporting}
                >
                  <Download size={16} />
                  {isExporting
                    ? 'Generando Word...'
                    : `Descargar Word (${activeGroupCount})`}
                </button>
                <button
                  type="button"
                  className="btn btn-secondary"
                  aria-label="Opciones de exportación a Word"
                  title="Opciones de exportación a Word"
                  onClick={() => setShowExportMenu((v) => !v)}
                >
                  <SlidersHorizontal size={16} />
                  Opciones Word
                </button>

                {showExportMenu && (
                  <div className="export-popover" role="dialog" aria-label="Opciones del Word descargado">
                    <p className="export-popover-title">Al exportar el Word (.docx):</p>

                    <label className="checkbox-row">
                      <input
                        type="checkbox"
                        checked={exportOptions.includeHighlights}
                        onChange={(e) =>
                          onExportOptionsChange({
                            ...exportOptions,
                            includeHighlights: e.target.checked,
                          })
                        }
                      />
                      <span>Resaltar las repeticiones con colores rotativos suaves</span>
                    </label>

                    {exportOptions.includeHighlights && (
                      <div className="radio-sublist">
                        <label className="checkbox-row">
                          <input
                            type="radio"
                            name="highlightStyle"
                            checked={exportOptions.highlightStyle === 'shd'}
                            onChange={() =>
                              onExportOptionsChange({
                                ...exportOptions,
                                highlightStyle: 'shd',
                              })
                            }
                          />
                          <span>Color de fondo + subrayado de refuerzo (recomendado)</span>
                        </label>
                        <label className="checkbox-row">
                          <input
                            type="radio"
                            name="highlightStyle"
                            checked={exportOptions.highlightStyle === 'highlight'}
                            onChange={() =>
                              onExportOptionsChange({
                                ...exportOptions,
                                highlightStyle: 'highlight',
                              })
                            }
                          />
                          <span>Marcador clásico de Word</span>
                        </label>
                      </div>
                    )}

                    <label className="checkbox-row">
                      <input
                        type="checkbox"
                        checked={exportOptions.includeComments}
                        onChange={(e) =>
                          onExportOptionsChange({
                            ...exportOptions,
                            includeComments: e.target.checked,
                          })
                        }
                      />
                      <span>Añadir 1 comentario nativo por grupo (en la última aparición, con sus posiciones)</span>
                    </label>

                    <label className="checkbox-row">
                      <input
                        id="export-superscript-checkbox"
                        type="checkbox"
                        checked={exportOptions.includeGroupSuperscripts}
                        onChange={(e) =>
                          onExportOptionsChange({
                            ...exportOptions,
                            includeGroupSuperscripts: e.target.checked,
                          })
                        }
                      />
                      <span>Añadir superíndice de grupo en Word (¹, ², ³…)</span>
                    </label>

                    <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                      <button
                        type="button"
                        className="btn btn-sm btn-secondary"
                        onClick={() => setShowExportMenu(false)}
                      >
                        Listo
                      </button>
                    </div>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>

        <div className="controls-row">
          <div className="control-group">
            <label htmlFor="scope-select" className="control-label">
              Ámbito:
            </label>
            <select
              id="scope-select"
              className="control-select"
              value={config.scopeMode}
              onChange={(e) => updateConfig({ scopeMode: e.target.value as ScopeMode })}
            >
              <option value="paragraph">Por párrafo</option>
              <option value="sentences">Cada N oraciones</option>
              <option value="words">Ventana de N palabras</option>
            </select>

            {config.scopeMode === 'sentences' && (
              <>
                <input
                  id="sentence-window-input"
                  aria-label="Número de oraciones"
                  type="number"
                  min={1}
                  max={50}
                  className="control-number"
                  value={config.sentenceWindow}
                  onChange={(e) =>
                    updateConfig({
                      sentenceWindow: Math.max(1, Number(e.target.value) || 1),
                    })
                  }
                />
                <span className="control-label">oraciones</span>
              </>
            )}

            {config.scopeMode === 'words' && (
              <>
                <input
                  id="word-window-input"
                  aria-label="Número de palabras"
                  type="number"
                  min={5}
                  max={1000}
                  step={5}
                  className="control-number"
                  value={config.wordWindow}
                  onChange={(e) =>
                    updateConfig({
                      wordWindow: Math.max(5, Number(e.target.value) || 50),
                    })
                  }
                />
                <span className="control-label">palabras</span>
              </>
            )}
          </div>

          <div className="control-group">
            <label htmlFor="min-occ-input" className="control-label">
              Mínimo repeticiones:
            </label>
            <input
              id="min-occ-input"
              type="number"
              min={2}
              max={20}
              className="control-number"
              value={config.minOccurrences}
              onChange={(e) =>
                updateConfig({
                  minOccurrences: Math.max(2, Number(e.target.value) || 2),
                })
              }
            />
          </div>

          <div className="control-group">
            <label htmlFor="mode-select" className="control-label">
              Detectar:
            </label>
            <select
              id="mode-select"
              className="control-select"
              value={config.detectionMode}
              onChange={(e) => updateConfig({ detectionMode: e.target.value as DetectionMode })}
            >
              <option value="unified">Completo (palabras + lemas + raíces)</option>
              <option value="exact">Solo palabras exactas</option>
            </select>
          </div>

          <button
            type="button"
            className={`btn ${focusMode ? 'btn-toggle-active' : 'btn-secondary'}`}
            onClick={onToggleFocusMode}
            title={
              focusMode
                ? 'En Modo Enfoque solo se colorean las parejas de la palabra seleccionada'
                : 'Mostrando todos los grupos coloreados a la vez'
            }
          >
            {focusMode ? <Eye size={16} /> : <Palette size={16} />}
            {focusMode ? 'Modo Enfoque (activo)' : 'Ver todos los colores'}
          </button>

          {fileName && (
            <button
              type="button"
              id="toggle-edit-mode-btn"
              className={`btn ${editMode ? 'btn-toggle-active' : 'btn-secondary'}`}
              onClick={onToggleEditMode}
              title="Activa la edición directa de texto y párrafos (también puedes hacer doble clic en cualquier palabra)"
            >
              <PenLine size={16} />
              {editMode ? 'Editando texto (activo)' : 'Editar texto'}
            </button>
          )}
        </div>
      </div>
    </header>
  );
};
