import React, { useMemo, useState } from 'react';
import { ChevronDown, ChevronUp, Plus, Trash2, X } from 'lucide-react';
import {
  addCustomStopwords,
  clearCustomStopwords,
  removeCustomStopword,
  STOPWORD_CATEGORIES,
  StopwordCategoryId,
  StopwordsState,
  toggleStopwordCategory,
  toggleWordInCategory,
} from '../core/nlp/stopwordsEs';

interface StopwordsModalProps {
  state: StopwordsState;
  activeCount: number;
  onUpdateState: (next: StopwordsState) => void;
  onClearAll: () => void;
  onClose: () => void;
}

export const StopwordsModal: React.FC<StopwordsModalProps> = ({
  state,
  activeCount,
  onUpdateState,
  onClearAll,
  onClose,
}) => {
  const [newWordsInput, setNewWordsInput] = useState('');
  const [filterText, setFilterText] = useState('');
  const [expandedCategories, setExpandedCategories] = useState<Set<StopwordCategoryId>>(
    () => new Set()
  );

  const query = filterText.trim().toLowerCase();

  const filteredCustomWords = useMemo(() => {
    if (!query) return state.custom;
    return state.custom.filter((w) => w.includes(query));
  }, [state.custom, query]);

  const filteredCategories = useMemo(() => {
    return STOPWORD_CATEGORIES.filter((cat) => {
      if (!query) return true;
      if (cat.label.toLowerCase().includes(query)) return true;
      return cat.words.some((w) => w.includes(query));
    });
  }, [query]);

  const handleAddCustom = (e: React.FormEvent) => {
    e.preventDefault();
    const tokens = newWordsInput
      .split(/[\s,;]+/)
      .map((w) => w.trim().toLowerCase())
      .filter(Boolean);
    if (tokens.length === 0) return;

    onUpdateState(addCustomStopwords(state, tokens));
    setNewWordsInput('');
  };

  const toggleExpand = (categoryId: StopwordCategoryId) => {
    setExpandedCategories((prev) => {
      const next = new Set(prev);
      if (next.has(categoryId)) {
        next.delete(categoryId);
      } else {
        next.add(categoryId);
      }
      return next;
    });
  };

  return (
    <div
      className="modal-backdrop"
      role="dialog"
      aria-modal="true"
      aria-labelledby="stopwords-modal-title"
      onClick={onClose}
    >
      <div className="modal-panel stopwords-modal-panel" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h2 id="stopwords-modal-title" className="modal-title">
              Palabras vacías ({activeCount} {activeCount === 1 ? 'activa' : 'activas'})
            </h2>
            <p className="brand-subtitle">
              Activa categorías gramaticales o añade palabras personalizadas. Tus cambios se guardan
              automáticamente en el navegador.
            </p>
          </div>
          <button
            type="button"
            className="btn btn-sm btn-ghost"
            onClick={onClose}
            aria-label="Cerrar ventana"
          >
            <X size={18} />
          </button>
        </div>

        <div className="modal-body">
          {activeCount === 0 && (
            <div className="stopwords-empty-banner" role="status">
              <strong>La lista está vacía.</strong> No se excluye ninguna palabra todavía: activa
              las categorías que quieras omitir o añade tus propias palabras abajo.
            </div>
          )}

          <form onSubmit={handleAddCustom} style={{ display: 'flex', gap: '8px' }}>
            <input
              id="custom-stopword-input"
              type="text"
              className="search-input"
              placeholder="Añadir palabras personalizadas (separadas por coma o espacio)..."
              value={newWordsInput}
              onChange={(e) => setNewWordsInput(e.target.value)}
            />
            <button type="submit" className="btn btn-primary">
              <Plus size={16} />
              Añadir
            </button>
          </form>

          <input
            type="search"
            className="search-input"
            placeholder="Buscar categoría o palabra..."
            value={filterText}
            onChange={(e) => setFilterText(e.target.value)}
          />

          {(state.custom.length > 0 || (query && filteredCustomWords.length > 0)) && (
            <section className="stopword-section-card" aria-label="Palabras personalizadas">
              <div className="stopword-section-header">
                <div className="stopword-section-meta">
                  <div className="stopword-section-title-row">
                    <strong>Personalizadas</strong>
                    <span className="stopword-status-pill active">
                      {state.custom.length} {state.custom.length === 1 ? 'palabra' : 'palabras'}
                    </span>
                  </div>
                  <span className="brand-subtitle">Palabras añadidas manualmente por ti</span>
                </div>
                <div className="stopword-section-actions">
                  <button
                    type="button"
                    className="btn btn-sm btn-ghost"
                    onClick={() => onUpdateState(clearCustomStopwords(state))}
                  >
                    Vaciar sección
                  </button>
                </div>
              </div>

              <div className="stopword-chips-grid">
                {filteredCustomWords.map((word) => (
                  <span key={word} className="word-chip word-chip-active">
                    <span>{word}</span>
                    <button
                      type="button"
                      className="chip-remove"
                      aria-label={`Quitar ${word}`}
                      title={`Quitar «${word}»`}
                      onClick={() => onUpdateState(removeCustomStopword(state, word))}
                    >
                      <X size={13} />
                    </button>
                  </span>
                ))}
              </div>
            </section>
          )}

          <div className="stopwords-sections-list">
            {filteredCategories.map((cat) => {
              const activeInCat = state.categories[cat.id] ?? [];
              const activeSet = new Set(activeInCat);
              const totalInCat = cat.words.length;
              const isAllActive = activeInCat.length === totalInCat;
              const isPartial = activeInCat.length > 0 && activeInCat.length < totalInCat;
              const isExpanded = expandedCategories.has(cat.id) || Boolean(query);

              const statusClass = isAllActive ? 'active' : isPartial ? 'partial' : 'inactive';
              const statusText = isAllActive
                ? `Activa · ${activeInCat.length}/${totalInCat}`
                : isPartial
                  ? `Parcial · ${activeInCat.length}/${totalInCat}`
                  : `Inactiva · 0/${totalInCat}`;

              const catalogWordsToShow = query
                ? cat.words.filter((w) => w.includes(query) || cat.label.toLowerCase().includes(query))
                : cat.words;

              return (
                <section
                  key={cat.id}
                  className="stopword-section-card"
                  aria-label={cat.label}
                >
                  <div className="stopword-section-header">
                    <div className="stopword-section-meta">
                      <div className="stopword-section-title-row">
                        <strong>{cat.label}</strong>
                        <span className={`stopword-status-pill ${statusClass}`}>{statusText}</span>
                      </div>
                      <span className="brand-subtitle">{cat.description}</span>
                    </div>

                    <div className="stopword-section-actions">
                      <button
                        type="button"
                        className={`btn btn-sm ${isAllActive || isPartial ? 'btn-secondary' : 'btn-primary'}`}
                        onClick={() => onUpdateState(toggleStopwordCategory(state, cat.id))}
                      >
                        {isAllActive ? 'Quitar sección' : 'Activar sección'}
                      </button>
                      <button
                        type="button"
                        className="btn btn-sm btn-ghost"
                        onClick={() => toggleExpand(cat.id)}
                        aria-expanded={isExpanded}
                      >
                        {isExpanded ? <ChevronUp size={15} /> : <ChevronDown size={15} />}
                        {isExpanded ? 'Ocultar' : 'Ver palabras'}
                      </button>
                    </div>
                  </div>

                  {!isExpanded && activeInCat.length > 0 && (
                    <div className="stopword-chips-grid">
                      {activeInCat.map((word) => (
                        <span key={word} className="word-chip word-chip-active">
                          <span>{word}</span>
                          <button
                            type="button"
                            className="chip-remove"
                            aria-label={`Quitar ${word} de ${cat.label}`}
                            title={`Quitar «${word}»`}
                            onClick={() =>
                              onUpdateState(toggleWordInCategory(state, cat.id, word))
                            }
                          >
                            <X size={13} />
                          </button>
                        </span>
                      ))}
                    </div>
                  )}

                  {isExpanded && (
                    <div className="stopword-chips-grid">
                      {catalogWordsToShow.map((word) => {
                        const isOn = activeSet.has(word);
                        return (
                          <button
                            key={word}
                            type="button"
                            className={`word-chip word-chip-btn ${
                              isOn ? 'word-chip-active' : 'word-chip-inactive'
                            }`}
                            aria-pressed={isOn}
                            title={
                              isOn
                                ? `Quitar «${word}» de ${cat.label}`
                                : `Añadir «${word}» desde ${cat.label}`
                            }
                            onClick={() =>
                              onUpdateState(toggleWordInCategory(state, cat.id, word))
                            }
                          >
                            <span>{word}</span>
                            {isOn ? <X size={13} /> : <Plus size={13} />}
                          </button>
                        );
                      })}
                    </div>
                  )}
                </section>
              );
            })}

            {filteredCategories.length === 0 && filteredCustomWords.length === 0 && (
              <div className="empty-state-box">
                No se encontraron categorías ni palabras que coincidan con «{filterText}».
              </div>
            )}
          </div>
        </div>

        <div className="modal-footer">
          <button
            type="button"
            className="btn btn-danger-soft"
            disabled={activeCount === 0}
            onClick={onClearAll}
          >
            <Trash2 size={15} />
            Vaciar toda la lista
          </button>
          <button type="button" className="btn btn-primary" onClick={onClose}>
            Cerrar
          </button>
        </div>
      </div>
    </div>
  );
};
