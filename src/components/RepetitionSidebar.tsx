import React, { useMemo, useState } from 'react';
import { EyeOff, RotateCcw } from 'lucide-react';
import { PALETTE, RepetitionGroup } from '../types';

interface RepetitionSidebarProps {
  totalWords: number;
  activeGroups: RepetitionGroup[];
  ignoredGroups: RepetitionGroup[];
  ignoredKeys: string[];
  focusedGroupId: string | null;
  onSelectGroup: (groupId: string) => void;
  onIgnoreGroup: (groupId: string) => void;
  onRestoreGroup: (groupId: string) => void;
  onRestoreKey: (key: string) => void;
  onRestoreAllIgnored: () => void;
}

type SortOrder = 'count' | 'order';

export const RepetitionSidebar: React.FC<RepetitionSidebarProps> = ({
  totalWords,
  activeGroups,
  ignoredGroups,
  ignoredKeys,
  focusedGroupId,
  onSelectGroup,
  onIgnoreGroup,
  onRestoreGroup,
  onRestoreKey,
  onRestoreAllIgnored,
}) => {
  const [tab, setTab] = useState<'active' | 'ignored'>('active');
  const [search, setSearch] = useState('');
  const [sortBy, setSortBy] = useState<SortOrder>('count');

  const totalMarkedOccurrences = useMemo(
    () => activeGroups.reduce((acc, g) => acc + g.occurrences.length, 0),
    [activeGroups]
  );

  const displayedGroups = useMemo(() => {
    const source = tab === 'active' ? activeGroups : ignoredGroups;
    const query = search.trim().toLowerCase();
    const filtered = query
      ? source.filter(
          (g) =>
            g.displayLabel.toLowerCase().includes(query) ||
            g.uniqueForms.some((f) => f.toLowerCase().includes(query))
        )
      : source;

    return [...filtered].sort((a, b) => {
      if (sortBy === 'count') {
        if (b.occurrences.length !== a.occurrences.length) {
          return b.occurrences.length - a.occurrences.length;
        }
      }
      return a.firstWordIndex - b.firstWordIndex;
    });
  }, [tab, activeGroups, ignoredGroups, search, sortBy]);

  return (
    <aside className="sidebar-card" aria-label="Panel de repeticiones detectadas">
      <div className="sidebar-header">
        <div className="stats-strip">
          <div>
            <strong>{totalWords.toLocaleString('es-ES')}</strong> palabras
          </div>
          <div>
            <strong>{activeGroups.length}</strong> grupos
          </div>
          <div>
            <strong>{totalMarkedOccurrences}</strong> marcas
          </div>
        </div>

        <div className="tabs-row">
          <button
            type="button"
            className={`tab-btn ${tab === 'active' ? 'active' : ''}`}
            onClick={() => setTab('active')}
          >
            Activas ({activeGroups.length})
          </button>
          <button
            type="button"
            className={`tab-btn ${tab === 'ignored' ? 'active' : ''}`}
            onClick={() => setTab('ignored')}
          >
            Ignoradas ({ignoredGroups.length + ignoredKeys.length})
          </button>
        </div>

        <div className="sidebar-filters">
          <input
            type="search"
            className="search-input"
            placeholder="Filtrar palabra o lema..."
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />
          <select
            aria-label="Ordenar lista"
            className="control-select"
            value={sortBy}
            onChange={(e) => setSortBy(e.target.value as SortOrder)}
          >
            <option value="count">Más repetidas</option>
            <option value="order">Orden del texto</option>
          </select>
        </div>
      </div>

      <div className="sidebar-list">
        {tab === 'ignored' && (ignoredGroups.length > 0 || ignoredKeys.length > 0) && (
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '0 4px 4px' }}>
            <span className="scope-badge">Falsos positivos ocultos</span>
            <button
              type="button"
              className="btn btn-sm btn-secondary"
              onClick={onRestoreAllIgnored}
            >
              <RotateCcw size={13} />
              Restaurar todo
            </button>
          </div>
        )}

        {tab === 'ignored' && ignoredKeys.length > 0 && (
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px', padding: '4px' }}>
            {ignoredKeys.map((key) => (
              <span key={key} className="word-chip">
                <span>Siempre: «{key}»</span>
                <button
                  type="button"
                  className="chip-remove"
                  title={`Volver a detectar «${key}»`}
                  onClick={() => onRestoreKey(key)}
                >
                  <RotateCcw size={12} />
                </button>
              </span>
            ))}
          </div>
        )}

        {displayedGroups.length === 0 && (
          <div className="empty-state-box">
            {tab === 'active'
              ? 'No se han encontrado repeticiones con la configuración actual.'
              : 'No hay grupos ignorados todavía.'}
          </div>
        )}

        {displayedGroups.map((group) => {
          const color = PALETTE[group.colorIndex % PALETTE.length];
          const isSelected = focusedGroupId === group.id && tab === 'active';
          const matchKindLabel =
            group.matchKind === 'exact'
              ? 'Exacta'
              : group.matchKind === 'lemma'
                ? 'Lema'
                : 'Raíz';

          return (
            <div
              key={group.id}
              className={`group-card ${isSelected ? 'selected' : ''}`}
              onClick={() => {
                if (tab === 'active') onSelectGroup(group.id);
              }}
            >
              <div className="group-card-top">
                <div className="group-card-title">
                  <span
                    className="color-dot"
                    style={{ backgroundColor: color.activeBgHex, borderColor: color.borderHex }}
                  />
                  <span>{group.displayLabel}</span>
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '5px', flexShrink: 0 }}>
                  <span className="match-kind-pill">{matchKindLabel}</span>
                  <span className="group-count-badge">{group.occurrences.length}×</span>
                </div>
              </div>

              <div className="group-card-forms">
                {group.uniqueForms.slice(0, 6).join(', ')}
                {group.uniqueForms.length > 6 ? ` (+${group.uniqueForms.length - 6})` : ''}
              </div>

              <div className="group-card-bottom">
                <span className="scope-badge">{group.scopeSummary}</span>
                {tab === 'active' ? (
                  <button
                    type="button"
                    className="btn btn-sm btn-ghost"
                    title="Ignorar este grupo (no se marcará en el Word)"
                    onClick={(e) => {
                      e.stopPropagation();
                      onIgnoreGroup(group.id);
                    }}
                  >
                    <EyeOff size={13} />
                    Ignorar
                  </button>
                ) : (
                  <button
                    type="button"
                    className="btn btn-sm btn-secondary"
                    onClick={(e) => {
                      e.stopPropagation();
                      onRestoreGroup(group.id);
                    }}
                  >
                    <RotateCcw size={13} />
                    Restaurar
                  </button>
                )}
              </div>
            </div>
          );
        })}
      </div>
    </aside>
  );
};
