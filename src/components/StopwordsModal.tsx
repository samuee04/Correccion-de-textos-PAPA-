import React, { useMemo, useState } from 'react';
import { Plus, RotateCcw, X } from 'lucide-react';

interface StopwordsModalProps {
  stopwords: Set<string>;
  onUpdateStopwords: (next: Set<string>) => void;
  onResetDefaults: () => void;
  onClose: () => void;
}

export const StopwordsModal: React.FC<StopwordsModalProps> = ({
  stopwords,
  onUpdateStopwords,
  onResetDefaults,
  onClose,
}) => {
  const [newWordsInput, setNewWordsInput] = useState('');
  const [filterText, setFilterText] = useState('');

  const sortedWords = useMemo(() => {
    const q = filterText.trim().toLowerCase();
    return [...stopwords]
      .filter((w) => (!q ? true : w.includes(q)))
      .sort((a, b) => a.localeCompare(b, 'es'));
  }, [stopwords, filterText]);

  const handleAdd = (e: React.FormEvent) => {
    e.preventDefault();
    const tokens = newWordsInput
      .split(/[\s,;]+/)
      .map((w) => w.trim().toLowerCase())
      .filter(Boolean);
    if (tokens.length === 0) return;

    const next = new Set(stopwords);
    for (const tok of tokens) {
      next.add(tok);
    }
    onUpdateStopwords(next);
    setNewWordsInput('');
  };

  const handleRemove = (word: string) => {
    const next = new Set(stopwords);
    next.delete(word);
    onUpdateStopwords(next);
  };

  return (
    <div
      className="modal-backdrop"
      role="dialog"
      aria-modal="true"
      aria-labelledby="stopwords-modal-title"
      onClick={onClose}
    >
      <div className="modal-panel" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <h2 id="stopwords-modal-title" className="modal-title">
            Palabras vacías ignoradas ({stopwords.size})
          </h2>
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
          <p className="brand-subtitle">
            Estas palabras funcionales (artículos, preposiciones, conjunciones, etc.) nunca se
            marcarán como repeticiones. Puedes añadir o quitar las que necesites.
          </p>

          <form onSubmit={handleAdd} style={{ display: 'flex', gap: '8px' }}>
            <input
              type="text"
              className="search-input"
              placeholder="Añadir palabra(s) separadas por coma o espacio..."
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
            placeholder="Buscar en la lista..."
            value={filterText}
            onChange={(e) => setFilterText(e.target.value)}
          />

          <div className="chips-container">
            {sortedWords.length === 0 ? (
              <span className="brand-subtitle">No hay coincidencias.</span>
            ) : (
              sortedWords.map((word) => (
                <span key={word} className="word-chip">
                  <span>{word}</span>
                  <button
                    type="button"
                    className="chip-remove"
                    aria-label={`Quitar ${word}`}
                    title={`Quitar «${word}»`}
                    onClick={() => handleRemove(word)}
                  >
                    <X size={13} />
                  </button>
                </span>
              ))
            )}
          </div>
        </div>

        <div className="modal-footer">
          <button
            type="button"
            className="btn btn-secondary"
            onClick={onResetDefaults}
          >
            <RotateCcw size={15} />
            Restablecer lista por defecto
          </button>
          <button type="button" className="btn btn-primary" onClick={onClose}>
            Guardar y cerrar
          </button>
        </div>
      </div>
    </div>
  );
};
