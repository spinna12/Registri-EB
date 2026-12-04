/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useEffect, useMemo } from 'react';
import { Building2, Search, ChevronDown, Check, X } from 'lucide-react';
import { COMPANIES_CATALOG, CompanyOption } from '../utils/companies';

interface CompanySelectorProps {
  selectedCompany: CompanyOption;
  onSelectCompany: (company: CompanyOption) => void;
}

export function CompanySelector({ selectedCompany, onSelectCompany }: CompanySelectorProps) {
  const [isOpen, setIsOpen] = useState(false);
  const [query, setQuery] = useState('');
  const [highlightedIndex, setHighlightedIndex] = useState(0);

  const containerRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLDivElement>(null);

  const filteredCompanies = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return COMPANIES_CATALOG;
    const tokens = q.split(/\s+/).filter(Boolean);
    return COMPANIES_CATALOG.filter((company) => {
      const hay = `${company.name} ${company.planCode}`.toLowerCase();
      return tokens.every((t) => hay.includes(t));
    });
  }, [query]);

  useEffect(() => {
    setHighlightedIndex(0);
  }, [query, isOpen]);

  useEffect(() => {
    if (isOpen) {
      setTimeout(() => {
        searchInputRef.current?.focus();
      }, 20);
    } else {
      setQuery('');
    }
  }, [isOpen]);

  useEffect(() => {
    const handleOutsideClick = (event: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setIsOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  const handleChoose = (company: CompanyOption) => {
    onSelectCompany(company);
    setIsOpen(false);
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (!isOpen) return;
    if (e.key === 'Escape') {
      e.preventDefault();
      setIsOpen(false);
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      setHighlightedIndex((prev) => Math.min(filteredCompanies.length - 1, prev + 1));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setHighlightedIndex((prev) => Math.max(0, prev - 1));
    } else if (e.key === 'Enter') {
      e.preventDefault();
      const target = filteredCompanies[highlightedIndex];
      if (target) {
        handleChoose(target);
      }
    }
  };

  useEffect(() => {
    if (!isOpen || !listRef.current) return;
    const activeItem = listRef.current.querySelector(`[data-idx="${highlightedIndex}"]`) as HTMLElement | null;
    if (activeItem) {
      activeItem.scrollIntoView({ block: 'nearest' });
    }
  }, [highlightedIndex, isOpen]);

  return (
    <section
      aria-label="Selezionatore Azienda e Codice Piano"
      className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-2xs"
    >
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        {/* Intestazione compatta + Combobox ricercabile */}
        <div className="flex-1 min-w-0 space-y-2">
          <div className="flex items-center justify-between gap-2 flex-wrap">
            <label
              htmlFor="company-selector-trigger"
              className="text-xs sm:text-sm font-bold text-slate-900 flex items-center gap-2"
            >
              <Building2 className="w-4 h-4 text-blue-600 shrink-0" />
              <span>Azienda e Codice Piano</span>
            </label>
            <span className="text-xs text-slate-500">
              Compila automaticamente ragione sociale e ID in tutti i registri
            </span>
          </div>

          <div ref={containerRef} className="relative" onKeyDown={handleKeyDown}>
            <button
              id="company-selector-trigger"
              type="button"
              aria-expanded={isOpen}
              aria-haspopup="listbox"
              onClick={() => setIsOpen((prev) => !prev)}
              className={`w-full flex items-center justify-between gap-3 px-3.5 py-2.5 rounded-xl border text-left transition-colors cursor-pointer bg-white ${
                isOpen
                  ? 'border-blue-600 ring-2 ring-blue-500/20'
                  : 'border-slate-300 hover:border-slate-400'
              }`}
            >
              <div className="flex items-center gap-3 min-w-0 flex-1">
                <span className="font-semibold text-xs sm:text-sm text-slate-900 truncate">
                  {selectedCompany.name}
                </span>
              </div>

              <div className="flex items-center gap-3 shrink-0">
                <span className="font-mono tabular-nums text-xs sm:text-sm font-semibold text-blue-700 whitespace-nowrap">
                  ID {selectedCompany.planCode}
                </span>
                <ChevronDown
                  className={`w-4 h-4 text-slate-500 transition-transform duration-150 ${
                    isOpen ? 'rotate-180 text-blue-600' : ''
                  }`}
                />
              </div>
            </button>

            {isOpen && (
              <div
                role="listbox"
                aria-label="Elenco aziende"
                className="absolute left-0 right-0 mt-1.5 bg-white border border-slate-200 rounded-xl shadow-xl z-40 overflow-hidden"
              >
                {/* Barra di ricerca */}
                <div className="p-2.5 border-b border-slate-100 bg-slate-50/70">
                  <div className="relative flex items-center">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 pointer-events-none" />
                    <input
                      ref={searchInputRef}
                      type="text"
                      value={query}
                      onChange={(e) => setQuery(e.target.value)}
                      placeholder="Cerca impresa o codice piano (es. Corsi, 1.321, DHL...)"
                      className="w-full pl-9 pr-8 py-2 text-xs sm:text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-blue-600 focus:ring-2 focus:ring-blue-500/20 text-slate-900"
                    />
                    {query && (
                      <button
                        type="button"
                        onClick={() => {
                          setQuery('');
                          searchInputRef.current?.focus();
                        }}
                        className="absolute right-2.5 p-0.5 text-slate-400 hover:text-slate-700 cursor-pointer"
                        title="Pulisci ricerca"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                </div>

                {/* Lista risultati */}
                <div ref={listRef} className="max-h-72 overflow-y-auto divide-y divide-slate-100">
                  {filteredCompanies.length === 0 ? (
                    <div className="py-6 px-4 text-center text-xs text-slate-500">
                      Nessuna azienda trovata per &ldquo;{query}&rdquo;
                    </div>
                  ) : (
                    filteredCompanies.map((company, idx) => {
                      const isSelected = company.id === selectedCompany.id;
                      const isHighlighted = idx === highlightedIndex;
                      return (
                        <button
                          key={company.id}
                          type="button"
                          role="option"
                          aria-selected={isSelected}
                          data-idx={idx}
                          onMouseEnter={() => setHighlightedIndex(idx)}
                          onClick={() => handleChoose(company)}
                          className={`w-full px-3.5 py-2.5 flex items-center justify-between gap-3 text-left transition-colors cursor-pointer ${
                            isSelected
                              ? 'bg-blue-50 text-blue-950'
                              : isHighlighted
                              ? 'bg-slate-50 text-slate-900'
                              : 'bg-white text-slate-800 hover:bg-slate-50'
                          }`}
                        >
                          <div className="flex items-center gap-2.5 min-w-0 flex-1">
                            <span className="w-4 h-4 flex items-center justify-center shrink-0">
                              {isSelected && <Check className="w-4 h-4 text-blue-600" />}
                            </span>
                            <span
                              className={`text-xs sm:text-[13px] truncate ${
                                isSelected ? 'font-bold text-blue-950' : 'font-medium text-slate-800'
                              }`}
                            >
                              {company.name}
                            </span>
                          </div>
                          <span
                            className={`font-mono tabular-nums text-xs shrink-0 ${
                              isSelected ? 'font-bold text-blue-700' : 'font-medium text-slate-500'
                            }`}
                          >
                            {company.planCode}
                          </span>
                        </button>
                      );
                    })
                  )}
                </div>

                <div className="px-3.5 py-2 bg-slate-50 border-t border-slate-100 flex items-center justify-between text-[11px] text-slate-500">
                  <span>{filteredCompanies.length} di {COMPANIES_CATALOG.length} imprese</span>
                  <span className="hidden sm:inline">Invio per selezionare · Esc per chiudere</span>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Riepilogo Compilazione Automatica (Azienda + ID sempre leggibili a colpo d'occhio) */}
        <div className="lg:w-[380px] xl:w-[420px] shrink-0 grid grid-cols-3 gap-3 bg-slate-50 border border-slate-200 rounded-xl px-3.5 py-2.5">
          <div className="col-span-2 min-w-0">
            <div className="text-[11px] font-medium text-slate-500">Azienda impostata</div>
            <div
              className="text-xs sm:text-sm font-bold text-slate-900 truncate mt-0.5"
              title={selectedCompany.name}
            >
              {selectedCompany.name}
            </div>
          </div>
          <div className="border-l border-slate-200 pl-3 min-w-0">
            <div className="text-[11px] font-medium text-slate-500">Codice Piano</div>
            <div className="text-xs sm:text-sm font-mono tabular-nums font-bold text-blue-700 mt-0.5 whitespace-nowrap">
              ID {selectedCompany.planCode}
            </div>
          </div>
        </div>
      </div>
    </section>
  );
}
