/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useEffect } from 'react';
import {
  Download,
  RotateCcw,
  Plus,
  Trash2,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ClipboardPaste,
  Table,
  SlidersHorizontal,
  Globe,
  Calendar,
  Users,
  Layers,
  Archive,
  ChevronDown,
  ChevronUp,
  Check,
  Building2,
  Clock,
  FileCheck2,
} from 'lucide-react';
import {
  RegisterCourseData,
  RegisterSession,
  RegisterParticipant,
  parseRegisterExcelClipboard,
  calculatePeriodo,
  isPlatformUrl,
  isCodiceFiscale,
} from '../utils/registerExcelParser';
import {
  IndividualPlatformConfig,
  DEFAULT_PLATFORM_CONFIG,
  generateSingleIndividualDocx,
  generateCombinedIndividualDocx,
  generateIndividualZipArchive,
} from '../utils/individualDocxEngine';
import { downloadBlobAsFile } from '../utils/docxEngine';
import {
  getUserStorageItem,
  setUserStorageItem,
} from '../utils/userProfiles';

// Dati predefiniti specifici per il Registro Individuale (conformi a image_d9274970.png)
const DEFAULT_INDIVIDUAL_COURSE_DATA: RegisterCourseData = {
  titoloCorso: 'AGGIORNAMENTO PER PREPOSTI',
  oreTotali: 6,
  codiceCorso: 'EBL1072036',
  periodo: '19/10/2026',
  modalitaFormativa: 'TELEPRESENZA',
  indirizzoSede: 'https://fad.ifoa.it/',
  aziendaNome: 'DHL EXPRESS (ITALY) SRL',
  codicePianoFormativo: 'ID: 1.072',
  bandoAnno: 'BANDO PER LA FORMAZIONE DEI LAVORATORI DELLE AZIENDE ADERENTI 2026',
  docente: '', // Non presente nel registro individuale
  tutor: '',
  coordinatore: 'OLIVIERI CONSUELO',
  responsabileProgetto: 'MELISE FRIGO PAOLA',
  sessioni: [
    {
      id: 'sess-ind-1',
      data: '19/10/2026',
      ore: 4,
      orario: '09:00-13:00',
      fascia: 'MATTINO',
    },
    {
      id: 'sess-ind-2',
      data: '19/10/2026',
      ore: 2,
      orario: '14:00-16:00',
      fascia: 'POMERIGGIO',
    },
  ],
  partecipanti: [
    { id: 'all-ind-1', cognome: 'SIMI', nome: 'CAMILLA', codiceFiscale: 'SMICLL99L63B157A' },
  ],
};

interface IndividualRegisterViewProps {
  userId?: string;
}

export function IndividualRegisterView({ userId = 'user_1' }: IndividualRegisterViewProps) {
  const [data, setData] = useState<RegisterCourseData>(() =>
    getUserStorageItem<RegisterCourseData>(userId, 'individuale_data', DEFAULT_INDIVIDUAL_COURSE_DATA)
  );
  const [platformConfig, setPlatformConfig] = useState<IndividualPlatformConfig>(() =>
    getUserStorageItem<IndividualPlatformConfig>(userId, 'individuale_platform', DEFAULT_PLATFORM_CONFIG)
  );
  const [currentParticipantIndex, setCurrentParticipantIndex] = useState<number>(0);
  const [pasteText, setPasteText] = useState<string>('');
  const [isGenerating, setIsGenerating] = useState<boolean>(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [activeFormTab, setActiveFormTab] = useState<'percorso' | 'piattaforma' | 'sessioni' | 'allievi'>('percorso');
  const [isPasteBoxOpen, setIsPasteBoxOpen] = useState<boolean>(false);
  const [isManualEditOpen, setIsManualEditOpen] = useState<boolean>(false);
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  // Ricarica i dati dell'utente quando cambia operatore
  useEffect(() => {
    setData(getUserStorageItem<RegisterCourseData>(userId, 'individuale_data', DEFAULT_INDIVIDUAL_COURSE_DATA));
    setPlatformConfig(getUserStorageItem<IndividualPlatformConfig>(userId, 'individuale_platform', DEFAULT_PLATFORM_CONFIG));
    setCurrentParticipantIndex(0);
  }, [userId]);

  // Salva automaticamente le modifiche per l'operatore attivo
  useEffect(() => {
    setUserStorageItem(userId, 'individuale_data', data);
  }, [userId, data]);

  useEffect(() => {
    setUserStorageItem(userId, 'individuale_platform', platformConfig);
  }, [userId, platformConfig]);

  const showToast = (msg: string) => {
    setToastMessage(msg);
    setTimeout(() => setToastMessage(null), 4000);
  };

  const participants = data.partecipanti.length > 0 ? data.partecipanti : [
    { id: 'default', cognome: 'SIMI', nome: 'CAMILLA', codiceFiscale: 'SMICLL99L63B157A' }
  ];

  const currentParticipant = participants[currentParticipantIndex] || participants[0];
  const totalParticipants = participants.length;

  // Listener globale per consentire di premere Ctrl+V ovunque nella pagina
  useEffect(() => {
    const handleWindowPaste = (e: ClipboardEvent) => {
      if (e.defaultPrevented) return;
      const activeEl = document.activeElement;
      const isOtherFormInput =
        activeEl &&
        ((activeEl.tagName === 'INPUT' && activeEl.getAttribute('type') !== 'button') ||
          (activeEl.tagName === 'TEXTAREA' && activeEl !== textareaRef.current));

      if (isOtherFormInput) return;

      const pastedText = e.clipboardData?.getData('text');
      if (pastedText && pastedText.trim()) {
        e.preventDefault();
        handleProcessExcelPaste(pastedText);
      }
    };

    window.addEventListener('paste', handleWindowPaste);
    return () => window.removeEventListener('paste', handleWindowPaste);
  }, [data]);

  // Incolla direttamente dagli appunti
  const handlePasteFromClipboardDirect = async () => {
    try {
      if (!navigator.clipboard?.readText) throw new Error('Clipboard API non supportata');
      const text = await navigator.clipboard.readText();
      if (!text || !text.trim()) {
        showToast('Gli appunti sono vuoti. Copia prima le celle da Excel.');
        setIsPasteBoxOpen(true);
        setTimeout(() => textareaRef.current?.focus(), 50);
        return;
      }
      handleProcessExcelPaste(text);
    } catch {
      setIsPasteBoxOpen(true);
      setTimeout(() => {
        textareaRef.current?.focus();
        textareaRef.current?.select();
      }, 50);
      showToast('Premi Ctrl+V per incollare le celle copiate da Excel.');
    }
  };

  // Elaborazione blocco Excel copiato
  const handleProcessExcelPaste = (textToParse: string) => {
    if (!textToParse.trim()) {
      showToast('Incolla prima il testo delle celle da Excel.');
      return;
    }
    const parsed = parseRegisterExcelClipboard(textToParse, data);
    const sessCount = parsed.sessioni?.length || 0;
    const partCount = parsed.partecipanti?.length || 0;
    const hasTitle = Boolean(parsed.titoloCorso && parsed.titoloCorso !== data.titoloCorso);
    const hasCode = Boolean(parsed.codiceCorso && parsed.codiceCorso !== data.codiceCorso);

    if (sessCount === 0 && partCount === 0 && !hasTitle && !hasCode && !parsed.indirizzoSede) {
      showToast('Nessun dato riconosciuto nel testo incollato. Assicurati di copiare le celle da Excel.');
      setPasteText(textToParse);
      setIsPasteBoxOpen(true);
      return;
    }

    // Se nella colonna indirizzo c'è un URL (es. https://fad.ifoa.it/ o https://www.vegaformazione.it/...), aggiorniamo la piattaforma
    if (parsed.indirizzoSede && isPlatformUrl(parsed.indirizzoSede)) {
      setPlatformConfig((prev) => ({
        ...prev,
        indirizzoUrl: parsed.indirizzoSede || prev.indirizzoUrl,
      }));
    }

    setData((prev) => ({
      ...prev,
      ...parsed,
      titoloCorso: parsed.titoloCorso || prev.titoloCorso,
      codiceCorso: parsed.codiceCorso || prev.codiceCorso,
      indirizzoSede: parsed.indirizzoSede || prev.indirizzoSede,
      aziendaNome: parsed.aziendaNome || prev.aziendaNome,
      modalitaFormativa: parsed.modalitaFormativa || 'TELEPRESENZA',
      oreTotali: parsed.oreTotali || prev.oreTotali,
      periodo: parsed.periodo || prev.periodo,
      sessioni: parsed.sessioni || prev.sessioni,
      partecipanti: parsed.partecipanti || prev.partecipanti,
    }));

    setCurrentParticipantIndex(0);
    setPasteText('');
    const titleInfo = parsed.titoloCorso ? `"${parsed.titoloCorso}"` : '';
    const incompleteCount = (parsed.partecipanti || []).filter((p) => !isCodiceFiscale(p.codiceFiscale)).length;
    const incompleteNote =
      incompleteCount > 0
        ? ` · Attenzione: ${incompleteCount} CF incompleto/i (verifica nella scheda Allievi)`
        : '';
    showToast(
      `✓ Dati Excel importati: ${titleInfo ? `${titleInfo} · ` : ''}${sessCount} sessioni, ${partCount} allievi!${incompleteNote}`
    );
  };

  // Scarica il file Word del singolo allievo corrente
  const handleDownloadSingle = async () => {
    try {
      setIsGenerating(true);
      const blob = await generateSingleIndividualDocx(currentParticipant, data, platformConfig);
      const cleanName = `${currentParticipant.cognome}_${currentParticipant.nome}`.replace(/[^a-zA-Z0-9_-]/g, '_');
      const filename = `Registro_Individuale_${cleanName}.docx`;
      downloadBlobAsFile(blob, filename);
      showToast(`Scaricato: ${filename}`);
    } catch (err) {
      console.error(err);
      showToast('Errore durante la generazione del documento Word.');
    } finally {
      setIsGenerating(false);
    }
  };

  // Scarica archivio ZIP con 1 file separato per ciascun allievo
  const handleDownloadZip = async () => {
    if (participants.length === 0) {
      showToast('Nessun allievo presente da esportare.');
      return;
    }
    if (participants.length === 1) {
      await handleDownloadSingle();
      return;
    }
    try {
      setIsGenerating(true);
      showToast(`Generazione archivio ZIP con ${participants.length} registri in corso...`);
      const zipBlob = await generateIndividualZipArchive(data, platformConfig);
      const cleanCourse = (data.codiceCorso || 'CORSO').replace(/[^a-zA-Z0-9_-]/g, '_');
      const filename = `Registri_Individuali_${cleanCourse}_ZIP.zip`;
      downloadBlobAsFile(zipBlob, filename);
      showToast(`Scaricato archivio ZIP con successo (${participants.length} registri)!`);
    } catch (err) {
      console.error('Errore generazione ZIP:', err);
      showToast('Errore durante la generazione dell\'archivio ZIP.');
    } finally {
      setIsGenerating(false);
    }
  };

  // Scarica tutti (ZIP se >= 2 allievi, altrimenti singolo docx)
  const handleDownloadAll = async () => {
    if (participants.length <= 1) {
      await handleDownloadSingle();
    } else {
      await handleDownloadZip();
    }
  };

  // Scarica un unico file Word cumulativo con tutti gli allievi
  const handleDownloadCombined = async () => {
    try {
      setIsGenerating(true);
      const blob = await generateCombinedIndividualDocx(data, platformConfig);
      const cleanTitle = (data.codiceCorso || 'Corso').replace(/[^a-zA-Z0-9_-]/g, '_');
      const filename = `Registri_Individuali_${cleanTitle}_Tutti_Allievi.docx`;
      downloadBlobAsFile(blob, filename);
      showToast(`Registro cumulativo scaricato (${participants.length} allievi): ${filename}`);
    } catch (err) {
      console.error(err);
      showToast('Errore durante la generazione del documento Word cumulativo.');
    } finally {
      setIsGenerating(false);
    }
  };

  // Svuota per nuovo corso
  const handleClearForNewCourse = () => {
    setData({
      titoloCorso: '',
      oreTotali: 0,
      codiceCorso: '',
      periodo: '',
      modalitaFormativa: 'TELEPRESENZA',
      indirizzoSede: 'https://fad.ifoa.it/',
      aziendaNome: 'DHL EXPRESS (ITALY) SRL',
      codicePianoFormativo: 'ID: 1.072',
      bandoAnno: 'BANDO PER LA FORMAZIONE DEI LAVORATORI DELLE AZIENDE ADERENTI 2026',
      docente: '',
      tutor: '',
      coordinatore: 'OLIVIERI CONSUELO',
      responsabileProgetto: 'MELISE FRIGO PAOLA',
      sessioni: [],
      partecipanti: [],
    });
    setCurrentParticipantIndex(0);
    setIsPasteBoxOpen(true);
    showToast('Nuovo corso avviato: pronto per incollare da Excel.');
  };

  return (
    <div className="space-y-4">
      {/* Toast Alert */}
      {toastMessage && (
        <div className="fixed top-14 right-4 z-50 bg-slate-900 text-white px-4 py-2.5 rounded-lg shadow-xl border border-slate-700 text-xs flex items-center gap-2 animate-in fade-in slide-in-from-top-2">
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{toastMessage}</span>
        </div>
      )}

      {/* ========================================================================= */}
      {/* 1. BARRA AZIONI PRINCIPALI (UNIFORMATA ALLA UI GENERALE)                 */}
      {/* ========================================================================= */}
      {/* ========================================================================= */}
      {/* 1. BARRA STRUMENTI SUPERIORE UNIFORMATA                                   */}
      {/* ========================================================================= */}
      {/* ========================================================================= */}
      {/* PASSO 2: INCOLLA I DATI DA EXCEL (SEMPLICE & DIRETTO PER LA SEGRETERIA)  */}
      {/* ========================================================================= */}
      <section className="bg-emerald-50/60 border-2 border-emerald-300/80 rounded-2xl p-4 sm:p-5 shadow-xs space-y-3.5">
        <div className="flex items-center gap-2.5">
          <span className="w-7 h-7 rounded-full bg-emerald-600 text-white font-black text-xs flex items-center justify-center shrink-0 shadow-xs">
            2
          </span>
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900 leading-tight">
              Passo 2: Incolla i dati copiati da Excel
            </h2>
            <p className="text-xs text-slate-600">
              Copia le celle del registro da Excel (corso, date e allievi) e incollale nel riquadro con <strong>Ctrl+V</strong>
            </p>
          </div>
        </div>

        {/* Area di testo per incollare direttamente con Ctrl+V */}
        <div className="bg-white p-3.5 rounded-xl border border-emerald-200 space-y-2">
          <textarea
            ref={textareaRef}
            value={pasteText}
            onChange={(e) => setPasteText(e.target.value)}
            onPaste={(e) => {
              const pasted = e.clipboardData?.getData('text');
              if (pasted && pasted.trim()) {
                e.preventDefault();
                e.stopPropagation();
                handleProcessExcelPaste(pasted);
              }
            }}
            placeholder="Clicca qui e premi Ctrl+V sulla tastiera per incollare le celle copiate da Excel..."
            rows={3}
            className="w-full px-3 py-2 text-xs font-mono border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 resize-none shadow-2xs"
          />
          <div className="flex items-center justify-between flex-wrap gap-2">
            <span className="text-[11px] text-slate-500">
              💡 Clicca nel riquadro e premi <strong>Ctrl+V</strong> sulla tastiera per inserire i dati
            </span>
            {pasteText && (
              <button
                type="button"
                onClick={() => handleProcessExcelPaste(pasteText)}
                className="px-4 py-1.5 bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold rounded-lg cursor-pointer transition-colors shadow-2xs"
              >
                Elabora Dati Incollati
              </button>
            )}
          </div>
        </div>

        {/* Badge di Riepilogo Rassicurante sui Dati Attualmente Riconosciuti */}
        <div className="bg-white/90 border border-emerald-200 rounded-xl p-3 flex flex-wrap items-center gap-2 sm:gap-3 text-xs">
          <span className="font-bold text-slate-700 flex items-center gap-1">
            <Check className="w-4 h-4 text-emerald-600" /> Dati caricati:
          </span>
          <span className="inline-flex items-center gap-1 bg-emerald-100/80 text-emerald-900 font-bold px-2.5 py-1 rounded-lg">
            <Users className="w-3.5 h-3.5 text-emerald-700" />
            {participants.length} {participants.length === 1 ? 'Allievo' : 'Allievi'}
          </span>
          <span className="inline-flex items-center gap-1 bg-blue-100/80 text-blue-900 font-bold px-2.5 py-1 rounded-lg">
            <Calendar className="w-3.5 h-3.5 text-blue-700" />
            {data.sessioni.length} Sessioni ({data.oreTotali} ore)
          </span>
          <span className="inline-flex items-center gap-1 bg-slate-100 text-slate-800 font-semibold px-2.5 py-1 rounded-lg">
            <Building2 className="w-3.5 h-3.5 text-slate-600" />
            {data.aziendaNome || 'Azienda non impostata'}
          </span>
          {data.indirizzoSede && (
            <span className="inline-flex items-center gap-1 bg-amber-50 text-amber-900 border border-amber-200 font-medium px-2 py-0.5 rounded-lg text-[11px]">
              🌐 Piattaforma/Sede: {data.indirizzoSede}
            </span>
          )}
        </div>
      </section>

      {/* ========================================================================= */}
      {/* PASSO 3: SCARICA I DOCUMENTI PRONTI (ZERO CONFUSIONE)                     */}
      {/* ========================================================================= */}
      <section className="bg-white border-2 border-blue-200 rounded-2xl p-4 sm:p-5 shadow-xs space-y-3.5">
        <div className="flex items-center justify-between flex-wrap gap-2">
          <div className="flex items-center gap-2.5">
            <span className="w-7 h-7 rounded-full bg-blue-600 text-white font-black text-xs flex items-center justify-center shrink-0 shadow-xs">
              3
            </span>
            <div>
              <h2 className="text-sm sm:text-base font-extrabold text-slate-900 leading-tight">
                Passo 3: Scarica i registri firma Word (.docx)
              </h2>
              <p className="text-xs text-slate-500">
                Fogli firma individuali orizzontali (Landscape A4), conformi alle specifiche di rendicontazione
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={() => {
              if (window.confirm('Vuoi azzerare i dati correnti per un nuovo corso?')) {
                handleClearForNewCourse();
              }
            }}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors cursor-pointer"
            title="Svuota o ripristina per iniziare un nuovo corso"
          >
            <RotateCcw className="w-3.5 h-3.5 text-slate-500" />
            <span>Nuovo Corso</span>
          </button>
        </div>

        {/* Pulsante Principale Gigante per la Segreteria */}
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-3">
          <button
            type="button"
            onClick={handleDownloadAll}
            disabled={isGenerating || participants.length === 0}
            className="flex-1 inline-flex items-center justify-center gap-3 px-6 py-3.5 text-sm sm:text-base font-black text-white bg-blue-600 hover:bg-blue-700 active:bg-blue-800 rounded-xl shadow-xs transition-all cursor-pointer disabled:opacity-50 transform hover:-translate-y-0.5"
          >
            {isGenerating ? (
              <>
                <div className="w-5 h-5 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                <span>Generazione documenti in corso...</span>
              </>
            ) : participants.length <= 1 ? (
              <>
                <Download className="w-5 h-5 text-white" />
                <div className="text-left">
                  <div className="leading-tight">Scarica Foglio Firma Word (.docx)</div>
                  <div className="text-[11px] font-normal text-blue-100">Pronto per la firma di {currentParticipant.cognome} {currentParticipant.nome}</div>
                </div>
              </>
            ) : (
              <>
                <Archive className="w-5 h-5 text-white" />
                <div className="text-left">
                  <div className="leading-tight">Scarica Tutti in ZIP ({participants.length} file separati)</div>
                  <div className="text-[11px] font-normal text-blue-100">Un file Word .docx individuale per ciascun allievo</div>
                </div>
              </>
            )}
          </button>

          {participants.length > 1 && (
            <div className="flex items-center gap-2 flex-wrap">
              <button
                type="button"
                onClick={handleDownloadCombined}
                disabled={isGenerating}
                className="inline-flex items-center justify-center gap-2 px-4 py-3.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-xl transition-colors cursor-pointer disabled:opacity-50"
                title="Genera un unico documento Word contenente tutte le pagine"
              >
                <Download className="w-4 h-4 text-slate-600" />
                <span>File Unico Cumulativo (.docx)</span>
              </button>

              <button
                type="button"
                onClick={handleDownloadSingle}
                disabled={isGenerating}
                className="inline-flex items-center justify-center gap-2 px-4 py-3.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-xl transition-colors cursor-pointer disabled:opacity-50"
                title="Scarica solo l'allievo correntemente visualizzato nell'anteprima"
              >
                <FileCheck2 className="w-4 h-4 text-blue-600" />
                <span>Solo allievo visualizzato</span>
              </button>
            </div>
          )}
        </div>
      </section>

      {/* ========================================================================= */}
      {/* 4. MODIFICA MANUALE DATI (COLLASSATA DI DEFAULT PER NON CONFONDERE)       */}
      {/* ========================================================================= */}
      <div className="bg-white rounded-2xl border border-slate-200 shadow-2xs overflow-hidden">
        <button
          type="button"
          onClick={() => setIsManualEditOpen(!isManualEditOpen)}
          className="w-full px-4 py-3 bg-slate-50 hover:bg-slate-100/80 transition-colors flex items-center justify-between cursor-pointer border-b border-slate-200/80 text-left"
        >
          <div className="flex items-center gap-2.5">
            <SlidersHorizontal className="w-4 h-4 text-blue-600" />
            <div>
              <span className="text-xs sm:text-sm font-bold text-slate-800">
                Vuoi modificare o correggere qualche dato a mano? (Opzionale)
              </span>
              <p className="text-[11px] text-slate-500">
                {isManualEditOpen
                  ? 'Clicca per nascondere i campi manuali'
                  : 'Se i dati copiati da Excel sono già corretti, puoi ignorare questa sezione'}
              </p>
            </div>
          </div>
          <div className="flex items-center gap-1.5 text-xs font-bold text-blue-600 bg-blue-50 px-2.5 py-1 rounded-lg border border-blue-200">
            <span>{isManualEditOpen ? 'Comprimi' : 'Modifica a mano'}</span>
            {isManualEditOpen ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
          </div>
        </button>

        {isManualEditOpen && (
          <div className="p-4 space-y-3 animate-in fade-in duration-200">
            {/* Schede di Navigazione dei Dati */}
            <div className="flex items-center gap-1 border-b border-slate-200 pb-2 flex-wrap">
              <button
                type="button"
                onClick={() => setActiveFormTab('percorso')}
                className={`flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
                  activeFormTab === 'percorso'
                    ? 'bg-blue-50 text-blue-700 border border-blue-200'
                    : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                }`}
              >
                <SlidersHorizontal className="w-3.5 h-3.5" />
                <span>Dati Percorso Formativo</span>
              </button>

              <button
                type="button"
                onClick={() => setActiveFormTab('piattaforma')}
            className={`flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
              activeFormTab === 'piattaforma'
                ? 'bg-blue-50 text-blue-700 border border-blue-200'
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
            }`}
          >
            <Globe className="w-3.5 h-3.5" />
            <span>Credenziali Piattaforma</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveFormTab('sessioni')}
            className={`flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
              activeFormTab === 'sessioni'
                ? 'bg-blue-50 text-blue-700 border border-blue-200'
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
            }`}
          >
            <Calendar className="w-3.5 h-3.5" />
            <span>Sessioni Didattiche ({data.sessioni.length})</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveFormTab('allievi')}
            className={`flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold rounded-lg transition-all cursor-pointer ${
              activeFormTab === 'allievi'
                ? 'bg-blue-50 text-blue-700 border border-blue-200'
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
            }`}
          >
            <Users className="w-3.5 h-3.5" />
            <span>Allievi ({participants.length})</span>
          </button>
        </div>

        {/* Tab 1: Percorso Formativo */}
        {activeFormTab === 'percorso' && (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3 text-xs">
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Titolo Azione Formativa</label>
              <input
                type="text"
                value={data.titoloCorso}
                onChange={(e) => setData({ ...data, titoloCorso: e.target.value })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Codice Azione (EBL...)</label>
              <input
                type="text"
                value={data.codiceCorso}
                onChange={(e) => setData({ ...data, codiceCorso: e.target.value.toUpperCase() })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-mono shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Azienda</label>
              <input
                type="text"
                value={data.aziendaNome}
                onChange={(e) => setData({ ...data, aziendaNome: e.target.value.toUpperCase() })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Codice Piano Formativo</label>
              <input
                type="text"
                value={data.codicePianoFormativo}
                onChange={(e) => setData({ ...data, codicePianoFormativo: e.target.value })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Modalità Formativa</label>
              <input
                type="text"
                value={data.modalitaFormativa}
                onChange={(e) => setData({ ...data, modalitaFormativa: e.target.value.toUpperCase() })}
                placeholder="es. TELEPRESENZA o PRESENZA"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Durata Complessiva (Ore)</label>
              <input
                type="number"
                value={data.oreTotali}
                onChange={(e) => setData({ ...data, oreTotali: parseInt(e.target.value, 10) || 0 })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-mono shadow-2xs"
              />
            </div>
          </div>
        )}

        {/* Tab 2: Piattaforma */}
        {activeFormTab === 'piattaforma' && (
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Indirizzo URL Piattaforma</label>
              <input
                type="text"
                value={platformConfig.indirizzoUrl}
                onChange={(e) => setPlatformConfig({ ...platformConfig, indirizzoUrl: e.target.value })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-mono shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Istruzioni Username</label>
              <input
                type="text"
                value={platformConfig.usernameFormula}
                onChange={(e) => setPlatformConfig({ ...platformConfig, usernameFormula: e.target.value })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Istruzioni Password</label>
              <input
                type="text"
                value={platformConfig.passwordFormula}
                onChange={(e) => setPlatformConfig({ ...platformConfig, passwordFormula: e.target.value })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
          </div>
        )}

        {/* Tab 3: Sessioni */}
        {activeFormTab === 'sessioni' && (
          <div className="space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-700">Elenco Sessioni Didattiche</span>
              <button
                type="button"
                onClick={() => {
                  const newSess: RegisterSession = {
                    id: `sess-${Date.now()}`,
                    data: data.sessioni[data.sessioni.length - 1]?.data || '20/10/2026',
                    ore: 4,
                    orario: '09:00-13:00',
                    fascia: 'MATTINO',
                  };
                  const updated = [...data.sessioni, newSess];
                  setData({
                    ...data,
                    sessioni: updated,
                    oreTotali: updated.reduce((acc, s) => acc + s.ore, 0),
                    periodo: calculatePeriodo(updated),
                  });
                }}
                className="inline-flex items-center gap-1 px-3 py-1 bg-blue-50 hover:bg-blue-100 text-blue-700 text-xs font-bold rounded-lg cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Aggiungi Sessione</span>
              </button>
            </div>
            <div className="space-y-2">
              {data.sessioni.map((s, idx) => (
                <div key={s.id || idx} className="flex items-center gap-2 p-2 bg-slate-50 border border-slate-200 rounded-lg flex-wrap text-xs">
                  <span className="font-bold text-slate-500 w-6">#{idx + 1}</span>
                  <input
                    type="text"
                    value={s.data}
                    onChange={(e) => {
                      const updated = [...data.sessioni];
                      updated[idx].data = e.target.value;
                      setData({ ...data, sessioni: updated, periodo: calculatePeriodo(updated) });
                    }}
                    placeholder="Data es. 19/10/2026"
                    className="px-2 py-1 border border-slate-300 rounded w-28 font-mono"
                  />
                  <input
                    type="text"
                    value={s.orario}
                    onChange={(e) => {
                      const updated = [...data.sessioni];
                      updated[idx].orario = e.target.value;
                      setData({ ...data, sessioni: updated });
                    }}
                    placeholder="Orario es. 09:00-13:00"
                    className="px-2 py-1 border border-slate-300 rounded w-32 font-mono"
                  />
                  <input
                    type="number"
                    value={s.ore}
                    onChange={(e) => {
                      const updated = [...data.sessioni];
                      updated[idx].ore = parseInt(e.target.value, 10) || 0;
                      setData({
                        ...data,
                        sessioni: updated,
                        oreTotali: updated.reduce((acc, sess) => acc + sess.ore, 0),
                      });
                    }}
                    className="px-2 py-1 border border-slate-300 rounded w-16 font-mono text-center"
                  />
                  <span className="text-slate-500 text-xs">ore</span>
                  <button
                    type="button"
                    onClick={() => {
                      const updated = data.sessioni.filter((_, i) => i !== idx);
                      setData({
                        ...data,
                        sessioni: updated,
                        oreTotali: updated.reduce((acc, sess) => acc + sess.ore, 0),
                        periodo: calculatePeriodo(updated),
                      });
                    }}
                    className="p-1 text-slate-400 hover:text-rose-600 rounded ml-auto cursor-pointer"
                    title="Elimina sessione"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Tab 4: Allievi (Sola visualizzazione dei dati incollati da Excel) */}
        {activeFormTab === 'allievi' && (
          <div className="space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-700">
                Elenco Allievi Incollati ({participants.length})
              </span>
              <span className="text-[11px] text-slate-500">
                Clicca su un allievo per visualizzarne l&apos;anteprima
              </span>
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-72">
              <table className="w-full text-left text-xs border-collapse">
                <thead className="bg-slate-50 border-b border-slate-200 text-slate-700 font-bold sticky top-0">
                  <tr>
                    <th className="py-2 px-3 w-12 text-center">N.</th>
                    <th className="py-2 px-3">Cognome</th>
                    <th className="py-2 px-3">Nome</th>
                    <th className="py-2 px-3 font-mono">Codice Fiscale</th>
                    <th className="py-2 px-3 text-right">Stato</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {participants.map((p, idx) => {
                    const isSelected = idx === currentParticipantIndex;
                    const cfValid = isCodiceFiscale(p.codiceFiscale);
                    return (
                      <tr
                        key={p.id || idx}
                        onClick={() => setCurrentParticipantIndex(idx)}
                        className={`transition-colors cursor-pointer ${
                          isSelected
                            ? 'bg-blue-50 font-semibold text-blue-950'
                            : 'hover:bg-slate-50 text-slate-800'
                        }`}
                      >
                        <td className="py-2 px-3 text-center text-slate-500 font-mono">
                          {idx + 1}
                        </td>
                        <td className="py-2 px-3 uppercase">{p.cognome || '-'}</td>
                        <td className="py-2 px-3 uppercase">{p.nome || '-'}</td>
                        <td className="py-1.5 px-3" onClick={(e) => e.stopPropagation()}>
                          <div className="flex items-center gap-1.5">
                            <input
                              type="text"
                              maxLength={16}
                              value={p.codiceFiscale || ''}
                              onChange={(e) => {
                                const updated = [...participants];
                                updated[idx] = { ...updated[idx], codiceFiscale: e.target.value.toUpperCase() };
                                setData({ ...data, partecipanti: updated });
                              }}
                              placeholder="CODICE FISCALE"
                              className={`font-mono text-[11px] uppercase px-2 py-1 rounded border w-40 ${
                                cfValid
                                  ? 'border-slate-200 bg-white text-slate-700'
                                  : 'border-amber-400 bg-amber-50 text-amber-900 font-semibold'
                              }`}
                            />
                            {!cfValid && (
                              <span
                                className="text-[10px] font-semibold text-amber-700 whitespace-nowrap"
                                title="Codice Fiscale incompleto o non valido (attesi 16 caratteri)"
                              >
                                {p.codiceFiscale ? `${p.codiceFiscale.length}/16 car.` : 'Mancante'}
                              </span>
                            )}
                          </div>
                        </td>
                        <td className="py-2 px-3 text-right">
                          {isSelected ? (
                            <span className="inline-flex items-center text-[10px] font-bold text-blue-700 bg-blue-100/80 px-2 py-0.5 rounded-full">
                              Visualizzato
                            </span>
                          ) : (
                            <span className="text-[10px] text-slate-400">
                              Clicca per vedere
                            </span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}
          </div>
        )}
      </div>

      {/* ========================================================================= */}
      {/* SELETTORE ALLIEVO PER ANTEPRIMA A4                                        */}
      {/* ========================================================================= */}
      <div className="bg-white rounded-2xl border border-slate-200 shadow-2xs p-3.5 sm:p-4 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-4">
        {/* Navigatore Allievi a Grandi Pulsanti */}
        <div className="flex items-center gap-2 flex-wrap">
          <button
            type="button"
            disabled={currentParticipantIndex === 0}
            onClick={() => setCurrentParticipantIndex((prev) => Math.max(0, prev - 1))}
            className="inline-flex items-center gap-1 px-3 py-2 text-xs font-bold rounded-xl border border-slate-300 hover:bg-slate-100 disabled:opacity-30 disabled:cursor-not-allowed cursor-pointer transition-colors"
          >
            <ChevronLeft className="w-4 h-4" />
            <span className="hidden sm:inline">Precedente</span>
          </button>

          <div className="bg-slate-50 border border-slate-200 px-3.5 py-1.5 rounded-xl flex items-center gap-2.5">
            <span className="text-[11px] font-bold bg-blue-100 text-blue-800 px-2 py-0.5 rounded-full">
              {currentParticipantIndex + 1} di {totalParticipants}
            </span>
            <div className="text-left">
              <span className="text-xs sm:text-sm font-black text-slate-900 block leading-tight">
                {currentParticipant.cognome} {currentParticipant.nome}
              </span>
              <span className="text-[10px] font-mono text-slate-500 block">
                C.F. {currentParticipant.codiceFiscale}
              </span>
            </div>
          </div>

          <button
            type="button"
            disabled={currentParticipantIndex >= totalParticipants - 1}
            onClick={() => setCurrentParticipantIndex((prev) => Math.min(totalParticipants - 1, prev + 1))}
            className="inline-flex items-center gap-1 px-3 py-2 text-xs font-bold rounded-xl border border-slate-300 hover:bg-slate-100 disabled:opacity-30 disabled:cursor-not-allowed cursor-pointer transition-colors"
          >
            <span className="hidden sm:inline">Successivo</span>
            <ChevronRight className="w-4 h-4" />
          </button>
        </div>

        <div className="text-xs font-medium text-slate-500 flex items-center gap-2">
          <span className="w-2 h-2 rounded-full bg-emerald-500" />
          <span>Anteprima fedele 1:1 al documento Word (.docx)</span>
        </div>
      </div>

      {/* ========================================================================= */}
      {/* 5. ANTEPRIMA ORIZZONTALE (LANDSCAPE A4) FEDELE 1:1 CON DESIDERATA         */}
      {/* ========================================================================= */}
      <div className="bg-slate-100/90 p-3 sm:p-5 rounded-2xl border border-slate-200">
        <div className="flex items-center justify-between pb-3">
          <div className="flex items-center gap-2">
            <span className="w-2.5 h-2.5 rounded-full bg-emerald-500 animate-pulse" />
            <h4 className="text-xs font-bold uppercase tracking-wider text-slate-700">
              Anteprima Foglio Firma Individuale (1:1 con il Word Scaricabile)
            </h4>
          </div>
          <span className="text-[11px] text-slate-500 font-mono">
            Formato A4 Orizzontale (Landscape)
          </span>
        </div>

        {/* Foglio Bianco Proporzionato Landscape A4 con Font Calibri */}
        <div className="overflow-x-auto pb-2">
          <div
            className="min-w-[920px] bg-white rounded-lg shadow-md border border-slate-300 p-6 sm:p-8 text-slate-900 space-y-4"
            style={{ fontFamily: 'Calibri, Candara, "Segoe UI", Arial, sans-serif' }}
          >
            {/* Header Loghi e Titolo con Proporzioni Intatte */}
            <div className="flex items-center justify-between pb-2 border-b border-transparent">
              <div className="w-[28%] flex items-center justify-start">
                <img
                  src="/assets/anita_logo.png"
                  alt="Anita Business"
                  style={{ height: '38px', width: 'auto', aspectRatio: '209 / 54' }}
                  className="h-[38px] w-auto max-h-[40px] object-contain shrink-0"
                />
              </div>
              <div className="w-[44%] text-center space-y-0.5">
                <h2 className="text-base font-bold text-slate-800">Registro Fogli firma individuali</h2>
                <p className="text-[11pt] font-bold underline text-slate-800 tracking-wide uppercase">
                  BANDO PER LA FORMAZIONE DEI LAVORATORI
                </p>
                <p className="text-[11pt] font-bold underline text-slate-800 tracking-wide uppercase">
                  DELLE AZIENDE ADERENTI 2026
                </p>
              </div>
              <div className="w-[28%] flex items-center justify-end">
                <img
                  src="/assets/ebilog_logo.png"
                  alt="Ebilog"
                  style={{ height: '38px', width: 'auto', aspectRatio: '178 / 72' }}
                  className="h-[38px] w-auto max-h-[40px] object-contain shrink-0"
                />
              </div>
            </div>

            {/* Tabella 1: Dati Corso (Corpo normale Calibri 11pt) */}
            <table className="w-full table-fixed border-collapse border border-slate-900 text-[11pt]">
              <colgroup>
                <col className="w-[22%]" />
                <col className="w-[12%]" />
                <col className="w-[12%]" />
                <col className="w-[42%]" />
                <col className="w-[12%]" />
              </colgroup>
              <thead>
                <tr className="bg-slate-50 border-b border-slate-900 text-center font-bold">
                  <th className="border-r border-slate-900 py-1 px-2">Azienda</th>
                  <th className="border-r border-slate-900 py-1 px-1">Codice Piano Formativo</th>
                  <th className="border-r border-slate-900 py-1 px-2">Codice Azione</th>
                  <th className="border-r border-slate-900 py-1 px-2">Titolo Azione</th>
                  <th className="py-1 px-2">Durata</th>
                </tr>
              </thead>
              <tbody>
                <tr className="text-center h-8">
                  <td className="border-r border-slate-900 px-2 py-1 font-normal text-slate-900 uppercase">{data.aziendaNome}</td>
                  <td className="border-r border-slate-900 px-2 py-1 font-normal text-slate-900">{data.codicePianoFormativo}</td>
                  <td className="border-r border-slate-900 px-2 py-1 font-normal text-slate-900">{data.codiceCorso}</td>
                  <td className="border-r border-slate-900 px-2 py-1 font-normal text-slate-900 uppercase">{data.titoloCorso}</td>
                  <td className="px-2 py-1 font-normal text-slate-900">{data.oreTotali}</td>
                </tr>
              </tbody>
            </table>

            {/* Tabella 2: Dati Partecipante e Piattaforma (Corpo normale Calibri 11pt) */}
            <table className="w-full table-fixed border-collapse border border-slate-900 text-[11pt]">
              <colgroup>
                <col className="w-[22%]" />
                <col className="w-[21%]" />
                <col className="w-[23%]" />
                <col className="w-[34%]" />
              </colgroup>
              <thead>
                <tr className="bg-slate-50 border-b border-slate-900 text-center font-bold">
                  <th className="border-r border-slate-900 py-1 px-2">Cognome</th>
                  <th className="border-r border-slate-900 py-1 px-2">Nome</th>
                  <th className="border-r border-slate-900 py-1 px-2">Codice Fiscale</th>
                  <th className="py-1 px-2">Piattaforma/Sede</th>
                </tr>
              </thead>
              <tbody>
                <tr className="h-14">
                  <td className="border-r border-slate-900 px-3 py-1 font-normal text-slate-900 text-left align-middle uppercase">
                    {currentParticipant.cognome}
                  </td>
                  <td className="border-r border-slate-900 px-3 py-1 font-normal text-slate-900 text-left align-middle uppercase">
                    {currentParticipant.nome}
                  </td>
                  <td className="border-r border-slate-900 px-2 py-1 font-normal font-mono text-slate-900 text-center align-middle">
                    {currentParticipant.codiceFiscale}
                  </td>
                  <td className="px-3 py-1 text-center text-[11pt] leading-tight text-slate-800 align-middle break-words break-all">
                    <div>Indirizzo: {platformConfig.indirizzoUrl}</div>
                    <div>Username: {platformConfig.usernameFormula}</div>
                    <div>Password: {platformConfig.passwordFormula}</div>
                  </td>
                </tr>
              </tbody>
            </table>

            {/* Sezione Principale: Tabella Sessioni + Box Timbro e Firma Laterale */}
            <div className="flex items-stretch gap-3">
              {/* Tabella Sessioni a Sinistra (Corpo normale Calibri 11pt) */}
              <div className="flex-1">
                <table className="w-full table-fixed border-collapse border border-slate-900 text-[11pt]">
                  <colgroup>
                    <col className="w-[12%]" />
                    <col className="w-[8%]" />
                    <col className="w-[8%]" />
                    <col className="w-[6%]" />
                    <col className="w-[17%]" />
                    <col className="w-[10%]" />
                    <col className="w-[21%]" />
                    <col className="w-[18%]" />
                  </colgroup>
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-900 text-center font-bold">
                      <th rowSpan={2} className="border-r border-slate-900 py-1">Data</th>
                      <th colSpan={2} className="border-r border-slate-900 py-0.5">Orario</th>
                      <th rowSpan={2} className="border-r border-slate-900 py-1">Ore</th>
                      <th rowSpan={2} className="border-r border-slate-900 py-1">Modalità Formativa</th>
                      <th rowSpan={2} className="border-r border-slate-900 py-1">Presente (SI/NO)</th>
                      <th rowSpan={2} className="border-r border-slate-900 py-1">Note</th>
                      <th rowSpan={2} className="py-1">Firma Partecipante</th>
                    </tr>
                    <tr className="bg-slate-50 border-b border-slate-900 text-center font-normal text-[10pt]">
                      <th className="border-r border-slate-900 py-0.5 italic">dalle</th>
                      <th className="border-r border-slate-900 py-0.5 italic">alle</th>
                    </tr>
                  </thead>
                  <tbody>
                    {Array.from({ length: Math.max(10, data.sessioni.length) }).map((_, i) => {
                      const s = data.sessioni[i];
                      const startH = s?.orario ? s.orario.split('-')[0].trim() : '';
                      const endH = s?.orario ? s.orario.split('-')[1]?.trim() || '' : '';
                      return (
                        <tr key={i} className="border-b border-slate-300 h-6 text-center">
                          <td className="border-r border-slate-900 font-normal">{s?.data || ''}</td>
                          <td className="border-r border-slate-900 font-normal">{startH}</td>
                          <td className="border-r border-slate-900 font-normal">{endH}</td>
                          <td className="border-r border-slate-900 font-normal">{s?.ore || ''}</td>
                          <td className="border-r border-slate-900 font-normal">{s ? (data.modalitaFormativa || 'TELEPRESENZA') : ''}</td>
                          <td className="border-r border-slate-900"></td>
                          <td className="border-r border-slate-900"></td>
                          <td></td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {/* Box Timbro e Firma Laterale a Destra */}
              <div className="w-[18%] border border-slate-900 p-2 flex items-center justify-end min-h-[260px] bg-slate-50/40">
                <div
                  className="text-[11pt] font-normal text-slate-800 whitespace-nowrap"
                  style={{ writingMode: 'vertical-rl', transform: 'rotate(180deg)' }}
                >
                  Timbro e firma Responsabile di progetto
                </div>
              </div>
            </div>

            {/* Numero di Pagina in basso a destra */}
            <div className="text-right text-[10pt] text-slate-600 font-normal pt-1">
              Pag. {currentParticipantIndex + 1}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
