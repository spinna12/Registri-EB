/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback, useRef, useEffect } from 'react';
import {
  FileText,
  BookOpen,
  Layers,
  FileCheck2,
  CheckCircle2,
  ArrowRight,
} from 'lucide-react';
import { FadDeclarationsView } from './components/FadDeclarationsView';
import { RegisterCourseView } from './components/RegisterCourseView';
import { IndividualRegisterView } from './components/IndividualRegisterView';
import { InteraziendaleRegisterView } from './components/InteraziendaleRegisterView';
import { CompanySelector } from './components/CompanySelector';
import {
  CompanyOption,
  DEFAULT_COMPANY,
  getCompanyById,
  getStoredItem,
  setStoredItem,
} from './utils/companies';

export type SectionType = 'interaziendale' | 'registro' | 'individuale' | 'fad';

interface DocumentOption {
  id: SectionType;
  navLabel: string;
  title: string;
  kicker: string;
  description: string;
  icon: React.ComponentType<{ className?: string }>;
}

const DOCUMENT_OPTIONS: DocumentOption[] = [
  {
    id: 'interaziendale',
    navLabel: 'Interaziendale',
    title: 'Registro Individuale Interaziendale',
    kicker: '2 Pagine · Foglio Firma + CF',
    description: 'Foglio firma (Pag. 1) e dichiarazione sostitutiva compilata da Codice Fiscale (Pag. 2).',
    icon: FileCheck2,
  },
  {
    id: 'registro',
    navLabel: "Corso d'Aula",
    title: "Registro Presenze Corso d'Aula",
    kicker: 'Collettivo · Aula',
    description: "Registro presenze d'aula collettivo con fogli firma giornalieri, orari, materie e docenti.",
    icon: BookOpen,
  },
  {
    id: 'individuale',
    navLabel: 'Individuale',
    title: 'Registro Foglio Firma Individuale',
    kicker: '1 Pagina · Telepresenza / Aula',
    description: 'Foglio firma individuale singolo per ciascun allievo con timbro e firma laterale.',
    icon: Layers,
  },
  {
    id: 'fad',
    navLabel: 'Dichiarazioni FAD',
    title: 'Dichiarazioni FAD Autoapprendimento',
    kicker: 'FAD Asincrono · CF',
    description: 'Attestazione singola per corsi in autoapprendimento con decodifica Codice Fiscale.',
    icon: FileText,
  },
];

export default function App() {
  const [activeSection, setActiveSection] = useState<SectionType>(() =>
    getStoredItem<SectionType>('active_section', 'interaziendale')
  );
  const [selectedCompanyId, setSelectedCompanyId] = useState<string>(() =>
    getStoredItem<string>('selected_company_id', DEFAULT_COMPANY.id)
  );
  const [companyApplyVersion, setCompanyApplyVersion] = useState<number>(0);
  const [notification, setNotification] = useState<string | null>(null);
  const noticeTimerRef = useRef<number | null>(null);

  const selectedCompany = getCompanyById(selectedCompanyId);

  useEffect(() => {
    return () => {
      if (noticeTimerRef.current !== null) {
        window.clearTimeout(noticeTimerRef.current);
      }
    };
  }, []);

  const showNotice = useCallback((text: string) => {
    if (noticeTimerRef.current !== null) {
      window.clearTimeout(noticeTimerRef.current);
    }
    setNotification(text);
    noticeTimerRef.current = window.setTimeout(() => {
      setNotification(null);
      noticeTimerRef.current = null;
    }, 3500);
  }, []);

  const handleChangeSection = (section: SectionType) => {
    setActiveSection(section);
    setStoredItem('active_section', section);
  };

  const handleSelectCompany = useCallback(
    (company: CompanyOption) => {
      setSelectedCompanyId(company.id);
      setStoredItem('selected_company_id', company.id);
      setCompanyApplyVersion((v) => v + 1);
      showNotice(`Azienda selezionata: ${company.name} (ID ${company.planCode})`);
    },
    [showNotice]
  );

  const handleCompanyDetected = useCallback((company: CompanyOption) => {
    setSelectedCompanyId(company.id);
    setStoredItem('selected_company_id', company.id);
  }, []);

  return (
    <div className="min-h-screen bg-slate-100 flex flex-col text-slate-800 font-sans relative">
      {/* Toast Notifica */}
      {notification && (
        <div className="fixed top-4 right-4 z-50 flex items-center gap-2 bg-slate-900 text-emerald-300 px-4 py-2.5 rounded-xl shadow-xl text-xs font-semibold border border-slate-700">
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{notification}</span>
        </div>
      )}

      {/* Barra Superiore Pulita (3 Zone) */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 h-14 flex items-center justify-between gap-6">
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              window.scrollTo({ top: 0, behavior: 'smooth' });
            }}
            className="text-sm sm:text-base font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 flex items-center gap-2.5"
          >
            <span className="w-7 h-7 rounded-lg bg-blue-600 text-white flex items-center justify-center font-extrabold text-xs">
              DF
            </span>
            <span>Piattaforma Segreteria</span>
          </a>

          <nav aria-label="Tipologie documento" className="hidden md:flex items-center gap-6">
            {DOCUMENT_OPTIONS.map((doc) => {
              const isActive = doc.id === activeSection;
              return (
                <button
                  key={doc.id}
                  type="button"
                  onClick={() => handleChangeSection(doc.id)}
                  className={`py-1 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer border-b-2 ${
                    isActive
                      ? 'text-blue-700 border-blue-600'
                      : 'text-slate-600 border-transparent hover:text-slate-900'
                  }`}
                >
                  {doc.navLabel}
                </button>
              );
            })}
          </nav>

          <div className="text-xs font-mono tabular-nums text-slate-600 whitespace-nowrap shrink-0">
            Piano <span className="font-bold text-slate-900">{selectedCompany.planCode}</span>
          </div>
        </div>
      </header>

      {/* Area Principale */}
      <main id="top" className="max-w-7xl mx-auto px-4 sm:px-6 w-full flex-1 py-5 space-y-5">
        {/* SELEZIONATORE AZIENDA VISIBILE IN PRIMO PIANO */}
        <CompanySelector
          selectedCompany={selectedCompany}
          onSelectCompany={handleSelectCompany}
        />

        {/* PASSO 1: SCELTA DEL TIPO DI DOCUMENTO */}
        <section className="bg-white rounded-2xl border border-slate-200 shadow-2xs p-4 sm:p-5 space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div className="flex items-center gap-3">
              <span className="w-7 h-7 rounded-full bg-blue-600 text-white font-bold text-xs flex items-center justify-center shrink-0">
                1
              </span>
              <div>
                <h2 className="text-sm sm:text-base font-bold text-slate-900 leading-tight">
                  Passo 1: Scegli il tipo di documento
                </h2>
                <p className="text-xs text-slate-500">
                  Seleziona il modello da compilare per {selectedCompany.name}
                </p>
              </div>
            </div>

            <div className="hidden lg:flex items-center gap-2 text-xs text-slate-500">
              <span className="font-semibold text-slate-800">1. Azienda e documento</span>
              <span aria-hidden="true">/</span>
              <span>2. Incolla da Excel (Ctrl+V)</span>
              <span aria-hidden="true">/</span>
              <span>3. Scarica Word (.docx)</span>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            {DOCUMENT_OPTIONS.map((doc) => {
              const Icon = doc.icon;
              const isSelected = doc.id === activeSection;

              return (
                <button
                  key={doc.id}
                  type="button"
                  onClick={() => handleChangeSection(doc.id)}
                  className={`text-left p-4 rounded-xl border transition-all cursor-pointer flex flex-col justify-between gap-3 ${
                    isSelected
                      ? 'border-blue-600 bg-blue-50/50 ring-2 ring-blue-500/20'
                      : 'border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50/60'
                  }`}
                >
                  <div className="space-y-2.5">
                    <div className="flex items-center justify-between gap-2">
                      <div
                        className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 border ${
                          isSelected
                            ? 'bg-blue-600 text-white border-blue-600'
                            : 'bg-slate-50 text-slate-700 border-slate-200'
                        }`}
                      >
                        <Icon className="w-4 h-4" />
                      </div>
                      <span
                        className={`text-[11px] font-medium truncate ${
                          isSelected ? 'text-blue-700 font-semibold' : 'text-slate-500'
                        }`}
                      >
                        {doc.kicker}
                      </span>
                    </div>

                    <div>
                      <h3
                        className={`text-[13px] font-bold leading-snug ${
                          isSelected ? 'text-blue-950' : 'text-slate-900'
                        }`}
                      >
                        {doc.title}
                      </h3>
                      <p className="text-xs text-slate-500 mt-1 line-clamp-2 leading-relaxed">
                        {doc.description}
                      </p>
                    </div>
                  </div>

                  <div className="pt-2.5 border-t border-slate-200/70 flex items-center justify-between text-xs">
                    <span className={isSelected ? 'font-semibold text-blue-700' : 'text-slate-500'}>
                      {isSelected ? 'Selezionato' : 'Apri modello'}
                    </span>
                    <ArrowRight
                      className={`w-3.5 h-3.5 transition-transform ${
                        isSelected ? 'text-blue-700 translate-x-0.5' : 'text-slate-300'
                      }`}
                    />
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {/* CONTENUTO DEL MODULO SELEZIONATO */}
        {activeSection === 'interaziendale' ? (
          <InteraziendaleRegisterView
            selectedCompany={selectedCompany}
            companyApplyVersion={companyApplyVersion}
            onCompanyDetected={handleCompanyDetected}
          />
        ) : activeSection === 'registro' ? (
          <RegisterCourseView
            selectedCompany={selectedCompany}
            companyApplyVersion={companyApplyVersion}
            onCompanyDetected={handleCompanyDetected}
          />
        ) : activeSection === 'individuale' ? (
          <IndividualRegisterView
            selectedCompany={selectedCompany}
            companyApplyVersion={companyApplyVersion}
            onCompanyDetected={handleCompanyDetected}
          />
        ) : (
          <FadDeclarationsView
            selectedCompany={selectedCompany}
            companyApplyVersion={companyApplyVersion}
          />
        )}
      </main>
    </div>
  );
}
