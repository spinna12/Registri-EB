/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useRef, useEffect } from 'react';
import {
  Download,
  RotateCcw,
  Plus,
  Trash2,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  SlidersHorizontal,
  Globe,
  Calendar,
  Users,
  FileCheck2,
  FileText,
  Archive,
  ChevronDown,
  ChevronUp,
  Check,
  Building2,
} from 'lucide-react';
import {
  RegisterCourseData,
  RegisterSession,
  parseRegisterExcelClipboard,
  calculatePeriodo,
  enrichClipboardTextWithHtmlLinks,
  isCodiceFiscale,
} from '../utils/registerExcelParser';
import {
  IndividualPlatformConfig,
  DEFAULT_PLATFORM_CONFIG,
} from '../utils/individualDocxEngine';
import {
  InteraziendaleConfig,
  DEFAULT_INTERAZIENDALE_CONFIG,
  generateSingleInteraziendaleDocx,
  generateInteraziendaleZipArchive,
  extractOnlyCity,
  getLastSessionDate,
  isRemoteTrainingMode,
  resolveLuogoDataDichiarazione,
} from '../utils/interaziendaleDocxEngine';
import { decodeCodiceFiscale } from '../utils/codiceFiscale';
import { downloadBlobAsFile } from '../utils/docxEngine';
import {
  CompanyOption,
  findCompanyByName,
  findCompanyByPlanCode,
  getStoredItem,
  setStoredItem,
} from '../utils/companies';

// Dati predefiniti specifici per il Registro Individuale Interaziendale
const DEFAULT_INTERAZIENDALE_COURSE_DATA: RegisterCourseData = {
  numeroAzione: '278',
  titoloCorso: 'AGGIORNAMENTO ADDETTI ANTINCENDIO LIVELLO 2',
  oreTotali: 8,
  codiceCorso: 'EBL1072034',
  periodo: '08/10/2026',
  modalitaFormativa: 'PRESENZA',
  indirizzoSede: '',
  aziendaNome: 'DHL EXPRESS (ITALY) S.R.L.',
  codicePianoFormativo: '1.072',
  bandoAnno: 'BANDO PER LA FORMAZIONE DEI LAVORATORI DELLE AZIENDE ADERENTI 2026',
  docente: '', // Non presente nei registri individuali
  tutor: '',
  coordinatore: 'OLIVIERI CONSUELO',
  responsabileProgetto: 'MELISE FRIGO PAOLA',
  sessioni: [
    {
      id: 'sess-int-1',
      data: '08/10/2026',
      ore: 4,
      orario: '09:00-13:00',
      fascia: 'MATTINO',
    },
    {
      id: 'sess-int-2',
      data: '08/10/2026',
      ore: 4,
      orario: '14:00-18:00',
      fascia: 'POMERIGGIO',
    },
  ],
  partecipanti: [
    { id: 'all-int-1', cognome: 'MARTINELLI', nome: 'MATTEO', codiceFiscale: 'MRTMTT78L04A794L' },
  ],
};

interface InteraziendaleRegisterViewProps {
  selectedCompany: CompanyOption;
  companyApplyVersion: number;
  onCompanyDetected?: (company: CompanyOption) => void;
}

const LEGACY_DHL_PLATFORM_DEFAULTS = new Set([
  'https://fad.ifoa.it/',
  'CODICE FISCALE (maiuscolo)',
  'DHL123_ (senza spazi)',
]);

function stripLegacyPlatformDefault(val?: string): string {
  const trimmed = (val || '').trim();
  return LEGACY_DHL_PLATFORM_DEFAULTS.has(trimmed) ? '' : trimmed;
}

export function InteraziendaleRegisterView({
  selectedCompany,
  companyApplyVersion,
  onCompanyDetected,
}: InteraziendaleRegisterViewProps) {
  const [data, setData] = useState<RegisterCourseData>(() => {
    const saved = getStoredItem<RegisterCourseData>('interaziendale_data', DEFAULT_INTERAZIENDALE_COURSE_DATA);
    const cleanedSede =
      saved.indirizzoSede === 'Dalmine (BG)' && (saved.codiceCorso === 'EBL1072034' || isRemoteTrainingMode(saved.modalitaFormativa))
        ? ''
        : saved.indirizzoSede;
    return {
      ...saved,
      indirizzoSede: cleanedSede,
      aziendaNome: selectedCompany.name,
      codicePianoFormativo: selectedCompany.planCode,
    };
  });
  const [platformConfig, setPlatformConfig] = useState<IndividualPlatformConfig>(() => {
    const saved = getStoredItem<IndividualPlatformConfig>('interaziendale_platform', DEFAULT_PLATFORM_CONFIG);
    return {
      indirizzoUrl: stripLegacyPlatformDefault(saved.indirizzoUrl),
      usernameFormula: stripLegacyPlatformDefault(saved.usernameFormula),
      passwordFormula: stripLegacyPlatformDefault(saved.passwordFormula),
    };
  });
  const [interaziendaleConfig, setInteraziendaleConfig] = useState<InteraziendaleConfig>(() => {
    const saved = getStoredItem<InteraziendaleConfig>('interaziendale_config', DEFAULT_INTERAZIENDALE_CONFIG);
    const cleanedLuogoData = (saved.luogoDataDichiarazione || '')
      .replace(/^dalmine(?:\s*\(bg\))?\s*,\s*/i, '')
      .trim();
    return {
      ...saved,
      luogoDataDichiarazione: cleanedLuogoData || DEFAULT_INTERAZIENDALE_CONFIG.luogoDataDichiarazione,
    };
  });
  const [currentParticipantIndex, setCurrentParticipantIndex] = useState<number>(0);
  const [previewPage, setPreviewPage] = useState<1 | 2>(1);
  const [pasteText, setPasteText] = useState<string>('');
  const [isGenerating, setIsGenerating] = useState<boolean>(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [confirmReset, setConfirmReset] = useState<boolean>(false);
  const [activeFormTab, setActiveFormTab] = useState<'percorso' | 'autocertificazione' | 'piattaforma' | 'sessioni' | 'allievi'>('percorso');
  const [isManualEditOpen, setIsManualEditOpen] = useState<boolean>(false);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const toastTimerRef = useRef<number | null>(null);

  // Salva automaticamente i dati in localStorage
  useEffect(() => {
    setStoredItem('interaziendale_data', data);
  }, [data]);

  useEffect(() => {
    setStoredItem('interaziendale_platform', platformConfig);
  }, [platformConfig]);

  useEffect(() => {
    setStoredItem('interaziendale_config', interaziendaleConfig);
  }, [interaziendaleConfig]);

  useEffect(() => {
    return () => {
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
      }
    };
  }, []);

  // Compila automaticamente azienda e ID quando l'utente seleziona un'azienda dal selezionatore
  useEffect(() => {
    if (companyApplyVersion === 0) return;
    setData((prev) => ({
      ...prev,
      aziendaNome: selectedCompany.name,
      codicePianoFormativo: selectedCompany.planCode,
    }));
  }, [companyApplyVersion, selectedCompany.name, selectedCompany.planCode]);

  const showToast = (msg: string) => {
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
    }
    setToastMessage(msg);
    toastTimerRef.current = window.setTimeout(() => {
      setToastMessage(null);
      toastTimerRef.current = null;
    }, 4000);
  };

  const participants = data.partecipanti.length > 0 ? data.partecipanti : [
    { id: 'default', cognome: 'PORCO', nome: 'RAFFAELE', codiceFiscale: 'PRCRFL94M12D086M' }
  ];

  useEffect(() => {
    setCurrentParticipantIndex((prev) => Math.min(prev, Math.max(0, participants.length - 1)));
  }, [participants.length]);

  const currentParticipant = participants[currentParticipantIndex] || participants[0];
  const totalParticipants = participants.length;

  // Calcolo dati anagrafici dal Codice Fiscale per l'autocertificazione
  const decodedCf = decodeCodiceFiscale(currentParticipant.codiceFiscale || '');
  const birthPlace = decodedCf?.luogoCompleto || 'Cosenza (CS)';
  const birthDate = decodedCf?.dataNascita || '12/08/1994';
  const formulaSottoscritto = decodedCf?.formulaSottoscritto || 'Il sottoscritto';
  const formulaNato = decodedCf?.formulaNato || 'nato a';
  const numeroAzioneDisplay = data.numeroAzione || '259';
  const cleanPianoDisplay = (data.codicePianoFormativo || '1.072').replace(/^(?:id:?\s*)/i, '').trim();

  // Se il nome è tutto maiuscolo, converti in Title Case (es. "Martinelli Matteo" come nella desiderata)
  const rawParticipantName = `${currentParticipant.cognome || ''} ${currentParticipant.nome || ''}`.trim();
  const isParticipantAllUpper = rawParticipantName.length > 0 && rawParticipantName === rawParticipantName.toUpperCase();
  const displayName = isParticipantAllUpper
    ? rawParticipantName.toLowerCase().split(' ').filter(Boolean).map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ')
    : rawParticipantName;

  // Luogo e data della dichiarazione (per telepresenza/online mostra soltanto la data)
  const luogoDataDisplay = resolveLuogoDataDichiarazione(data, interaziendaleConfig);

  // Elabora il testo incollato da Excel
  const handleProcessExcelPaste = (rawText: string, htmlText?: string) => {
    const enrichedText = enrichClipboardTextWithHtmlLinks(rawText, htmlText);
    if (!enrichedText.trim()) return;

    try {
      const parsed = parseRegisterExcelClipboard(enrichedText);

      const parsedSessions = parsed.sessioni || [];
      const parsedPartecipanti = parsed.partecipanti || [];
      const parsedOreTotali = typeof parsed.oreTotali === 'number' && parsed.oreTotali > 0
        ? parsed.oreTotali
        : data.oreTotali;

      // Sede o luogo del corso: copia esattamente il valore della cella incollata sotto "Piattaforma/Sede"
      const parsedSede = (parsed.indirizzoSede || '').trim() || data.indirizzoSede || '';
      const lastSessionDate = parsedSessions[parsedSessions.length - 1]?.data || data.sessioni[data.sessioni.length - 1]?.data || '';

      // Riconoscimento automatico azienda e ID dal catalogo se presenti nei dati incollati
      const matchedCompany =
        findCompanyByName(parsed.aziendaNome) ||
        findCompanyByPlanCode(parsed.codicePianoFormativo);
      if (matchedCompany && onCompanyDetected) {
        onCompanyDetected(matchedCompany);
      }

      const resolvedAziendaNome = matchedCompany
        ? matchedCompany.name
        : parsed.aziendaNome || data.aziendaNome;
      const resolvedCodicePiano = matchedCompany
        ? matchedCompany.planCode
        : parsed.codicePianoFormativo || data.codicePianoFormativo;

      // Manteniamo o aggiorniamo i dati del corso
      const updatedData: RegisterCourseData = {
        ...data,
        numeroAzione: parsed.numeroAzione || data.numeroAzione || '278',
        titoloCorso: parsed.titoloCorso || data.titoloCorso,
        oreTotali: parsedOreTotali,
        codiceCorso: parsed.codiceCorso || data.codiceCorso,
        periodo: parsed.periodo || data.periodo,
        modalitaFormativa: parsed.modalitaFormativa || data.modalitaFormativa,
        indirizzoSede: parsedSede,
        aziendaNome: resolvedAziendaNome,
        codicePianoFormativo: resolvedCodicePiano,
        docente: '', // Non presente nei registri individuali
        tutor: parsed.tutor || data.tutor,
        coordinatore: parsed.coordinatore || data.coordinatore,
        responsabileProgetto: parsed.responsabileProgetto || data.responsabileProgetto,
        sessioni: parsedSessions.length > 0 ? parsedSessions : data.sessioni,
        partecipanti: parsedPartecipanti.length > 0 ? parsedPartecipanti : data.partecipanti,
      };

      if (parsed.indirizzoSede) {
        setPlatformConfig((prev) => ({
          ...prev,
          indirizzoUrl: parsed.indirizzoSede!.trim(),
        }));
      }

      // Aggiorna automaticamente luogo e data per la dichiarazione (Pag. 2):
      // per telepresenza/online mostra soltanto la data; in presenza la città estratta + data
      const nextModalita = parsed.modalitaFormativa || data.modalitaFormativa;
      const isRemoteCourse = isRemoteTrainingMode(nextModalita);
      const parsedCity = isRemoteCourse ? '' : extractOnlyCity(parsedSede);
      const effectiveLastDate = lastSessionDate || (parsedSessions.length > 0 ? parsedSessions[parsedSessions.length - 1].data : '08/10/2026');
      const nextLuogoData = parsedCity ? `${parsedCity}, ${effectiveLastDate}` : effectiveLastDate;
      const nextInterConfig: InteraziendaleConfig = {
        ...interaziendaleConfig,
        luogoDataDichiarazione: nextLuogoData,
      };
      setInteraziendaleConfig(nextInterConfig);

      setData(updatedData);
      setPasteText('');
      setCurrentParticipantIndex(0);

      const incompleteCount = parsedPartecipanti.filter((p) => !isCodiceFiscale(p.codiceFiscale)).length;
      const incompleteNote =
        incompleteCount > 0
          ? ` (attenzione: ${incompleteCount} CF incompleto/i, verifica nella scheda Allievi)`
          : '';
      showToast(
        `Importati con successo ${parsedPartecipanti.length} allievi e ${parsedSessions.length} sessioni!${incompleteNote}`
      );
    } catch (err) {
      console.error('Errore parsing Excel:', err);
      showToast('Errore durante la lettura dei dati Excel. Verifica il formato copiato.');
    }
  };

  const processPasteRef = useRef(handleProcessExcelPaste);
  processPasteRef.current = handleProcessExcelPaste;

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
      const pastedHtml = e.clipboardData?.getData('text/html');
      if (pastedText && pastedText.trim()) {
        e.preventDefault();
        processPasteRef.current(pastedText, pastedHtml);
      }
    };

    window.addEventListener('paste', handleWindowPaste);
    return () => window.removeEventListener('paste', handleWindowPaste);
  }, []);

  // Download singolo allievo (.docx - 2 pagine)
  const handleDownloadSingle = async () => {
    try {
      setIsGenerating(true);
      const blob = await generateSingleInteraziendaleDocx(
        currentParticipant,
        data,
        platformConfig,
        interaziendaleConfig
      );
      const safeCognome = (currentParticipant.cognome || 'ALLIEVO').replace(/[^a-zA-Z0-9]/g, '_');
      const safeNome = (currentParticipant.nome || '').replace(/[^a-zA-Z0-9]/g, '_');
      const filename = `Registro_Interaziendale_${safeCognome}_${safeNome}.docx`;
      downloadBlobAsFile(blob, filename);
      showToast(`Scaricato documento 2 pagine per ${currentParticipant.cognome} ${currentParticipant.nome}`);
    } catch (err) {
      console.error(err);
      showToast('Errore durante la generazione del documento Word.');
    } finally {
      setIsGenerating(false);
    }
  };

  // Download per tutti i partecipanti:
  // - Se c'è 1 solo allievo: scarica il file singolo .docx
  // - Se ci sono 2 o più allievi: scarica un archivio ZIP contenente un file .docx separato per ciascun allievo
  const handleDownloadAll = async () => {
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
      showToast(`Generazione archivio ZIP con ${participants.length} file singoli in corso...`);
      const zipBlob = await generateInteraziendaleZipArchive(
        data,
        platformConfig,
        interaziendaleConfig
      );
      const cleanCourse = (data.codiceCorso || 'CORSO').replace(/[^a-zA-Z0-9_-]/g, '_');
      const filename = `Registri_Interaziendali_${cleanCourse}_ZIP.zip`;
      downloadBlobAsFile(zipBlob, filename);
      showToast(`Scaricato archivio ZIP con successo (${participants.length} registri individuali)!`);
    } catch (err) {
      console.error('Errore generazione ZIP:', err);
      showToast('Errore durante la generazione dell\'archivio ZIP.');
    } finally {
      setIsGenerating(false);
    }
  };

  // Reset del corso mantenendo azienda e codice piano selezionati
  const handleResetCourse = () => {
    setData({
      ...DEFAULT_INTERAZIENDALE_COURSE_DATA,
      aziendaNome: selectedCompany.name,
      codicePianoFormativo: selectedCompany.planCode,
    });
    setPlatformConfig(DEFAULT_PLATFORM_CONFIG);
    setInteraziendaleConfig(DEFAULT_INTERAZIENDALE_CONFIG);
    setCurrentParticipantIndex(0);
    setPreviewPage(1);
    setConfirmReset(false);
    showToast('Dati ripristinati con successo.');
  };

  return (
    <div className="space-y-5 font-sans text-slate-800">
      {/* Toast Notifiche */}
      {toastMessage && (
        <div className="fixed top-16 right-4 z-50 flex items-center gap-2 bg-slate-900 text-white px-4 py-2.5 rounded-lg shadow-xl text-xs font-medium animate-in fade-in slide-in-from-top-2 duration-200">
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{toastMessage}</span>
        </div>
      )}

      {/* PASSO 2: INCOLLA I DATI DA EXCEL */}
      <section className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-2xs space-y-3.5">
        <div className="flex items-center gap-3">
          <span className="w-7 h-7 rounded-full bg-emerald-600 text-white font-bold text-xs flex items-center justify-center shrink-0">
            2
          </span>
          <div>
            <h2 className="text-sm sm:text-base font-bold text-slate-900 leading-tight">
              Passo 2: Incolla i dati copiati da Excel
            </h2>
            <p className="text-xs text-slate-500">
              Copia le celle della tabella da Excel e incollale nel riquadro sottostante premendo <strong>Ctrl+V</strong>
            </p>
          </div>
        </div>

        <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2">
          <textarea
            ref={textareaRef}
            value={pasteText}
            onChange={(e) => setPasteText(e.target.value)}
            onPaste={(e) => {
              const pasted = e.clipboardData?.getData('text');
              const pastedHtml = e.clipboardData?.getData('text/html');
              if (pasted && pasted.trim()) {
                e.preventDefault();
                e.stopPropagation();
                handleProcessExcelPaste(pasted, pastedHtml);
              }
            }}
            placeholder="Clicca qui e premi Ctrl+V sulla tastiera per incollare le celle copiate da Excel..."
            rows={3}
            className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-600 resize-none"
          />
          <div className="flex items-center justify-between flex-wrap gap-2">
            <span className="text-xs text-slate-500">
              Premi <strong className="text-slate-700">Ctrl+V</strong> dopo aver copiato le righe da Excel
            </span>
            {pasteText && (
              <button
                type="button"
                onClick={() => handleProcessExcelPaste(pasteText)}
                className="px-4 py-1.5 bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold rounded-lg cursor-pointer transition-colors"
              >
                Elabora Dati Incollati
              </button>
            )}
          </div>
        </div>

        {/* Riepilogo Dati Caricati */}
        <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5 pt-1 text-xs text-slate-600">
          <span className="font-semibold text-slate-800 inline-flex items-center gap-1.5">
            <Check className="w-3.5 h-3.5 text-emerald-600" />
            Dati attivi:
          </span>
          <span className="inline-flex items-center gap-1.5 font-medium text-slate-800 tabular-nums">
            <Users className="w-3.5 h-3.5 text-slate-400" />
            {participants.length} {participants.length === 1 ? 'Allievo' : 'Allievi'}
          </span>
          <span aria-hidden="true" className="text-slate-300">·</span>
          <span className="inline-flex items-center gap-1.5 font-medium text-slate-800 tabular-nums">
            <Calendar className="w-3.5 h-3.5 text-slate-400" />
            {data.sessioni.length} Sessioni ({data.oreTotali} ore)
          </span>
          <span aria-hidden="true" className="text-slate-300">·</span>
          <span className="inline-flex items-center gap-1.5 font-medium text-slate-800">
            <Building2 className="w-3.5 h-3.5 text-slate-400" />
            {data.aziendaNome || 'Azienda non impostata'} ({data.codicePianoFormativo || '-'})
          </span>
          {data.indirizzoSede && (
            <>
              <span aria-hidden="true" className="text-slate-300">·</span>
              <span className="text-slate-600 truncate max-w-md">
                Sede/Piattaforma: <strong className="text-slate-800 font-medium">{data.indirizzoSede}</strong>
              </span>
            </>
          )}
        </div>
      </section>

      {/* PASSO 3: SCARICA I DOCUMENTI PRONTI */}
      <section className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-2xs space-y-3.5">
        <div className="flex items-center justify-between flex-wrap gap-2">
          <div className="flex items-center gap-2.5">
            <span className="w-7 h-7 rounded-full bg-blue-600 text-white font-black text-xs flex items-center justify-center shrink-0 shadow-xs">
              3
            </span>
            <div>
              <h2 className="text-sm sm:text-base font-extrabold text-slate-900 leading-tight">
                Passo 3: Scarica i tuoi documenti Word (.docx)
              </h2>
              <p className="text-xs text-slate-500">
                Documenti già conformi allo standard Ebilog/Anita, font Calibri 11pt, impaginati su 2 pagine A4
              </p>
            </div>
          </div>

          {confirmReset ? (
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={handleResetCourse}
                className="px-3 py-1.5 text-xs font-bold text-white bg-rose-600 hover:bg-rose-700 rounded-lg transition-colors cursor-pointer"
              >
                Conferma azzeramento
              </button>
              <button
                type="button"
                onClick={() => setConfirmReset(false)}
                className="px-2.5 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors cursor-pointer"
              >
                Annulla
              </button>
            </div>
          ) : (
            <button
              type="button"
              onClick={() => setConfirmReset(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors cursor-pointer"
              title="Svuota o ripristina per iniziare un nuovo corso"
            >
              <RotateCcw className="w-3.5 h-3.5 text-slate-500" />
              <span>Nuovo Corso</span>
            </button>
          )}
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
                  <div className="leading-tight">Scarica Registro Word (.docx) • 2 Pagine A4</div>
                  <div className="text-[11px] font-normal text-blue-100">Pronto per la stampa o la firma</div>
                </div>
              </>
            ) : (
              <>
                <Archive className="w-5 h-5 text-white" />
                <div className="text-left">
                  <div className="leading-tight">Scarica Tutti in ZIP ({participants.length} file separati)</div>
                  <div className="text-[11px] font-normal text-blue-100">Un file Word .docx indipendente per ciascun allievo</div>
                </div>
              </>
            )}
          </button>

          {participants.length > 1 && (
            <button
              type="button"
              onClick={handleDownloadSingle}
              disabled={isGenerating}
              className="inline-flex items-center justify-center gap-2 px-4 py-3.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-xl transition-colors cursor-pointer disabled:opacity-50"
              title="Scarica solo l'allievo correntemente visualizzato nell'anteprima"
            >
              <FileCheck2 className="w-4 h-4 text-blue-600" />
              <span>Scarica solo allievo visualizzato (.docx)</span>
            </button>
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
            {/* Tab di navigazione del pannello */}
            <div className="flex items-center gap-1 border-b border-slate-200 pb-2 flex-wrap">
              <button
                type="button"
                onClick={() => setActiveFormTab('percorso')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold transition-colors cursor-pointer ${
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
                onClick={() => setActiveFormTab('autocertificazione')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                  activeFormTab === 'autocertificazione'
                    ? 'bg-blue-50 text-blue-700 border border-blue-200'
                    : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                }`}
              >
                <FileText className="w-3.5 h-3.5" />
                <span>Dati Autocertificazione (Pag. 2)</span>
              </button>

              <button
                type="button"
                onClick={() => setActiveFormTab('piattaforma')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold transition-all cursor-pointer ${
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
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold transition-all cursor-pointer ${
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
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold transition-all cursor-pointer ${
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
          <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3 text-xs">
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
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">N. Azione (es. 259)</label>
              <input
                type="text"
                value={data.numeroAzione || ''}
                onChange={(e) => setData({ ...data, numeroAzione: e.target.value })}
                placeholder="259"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-mono shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Codice Azione / Corso</label>
              <input
                type="text"
                value={data.codiceCorso}
                onChange={(e) => setData({ ...data, codiceCorso: e.target.value })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-mono shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Titolo Azione</label>
              <input
                type="text"
                value={data.titoloCorso}
                onChange={(e) => setData({ ...data, titoloCorso: e.target.value.toUpperCase() })}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Modalità Formativa</label>
              <input
                type="text"
                value={data.modalitaFormativa}
                onChange={(e) => {
                  const nextMod = e.target.value.toUpperCase();
                  setData({ ...data, modalitaFormativa: nextMod });
                  const lastD = getLastSessionDate(data);
                  const cityOnly = isRemoteTrainingMode(nextMod) ? '' : extractOnlyCity(data.indirizzoSede || '');
                  setInteraziendaleConfig((prev) => ({
                    ...prev,
                    luogoDataDichiarazione: cityOnly ? `${cityOnly}, ${lastD}` : lastD,
                  }));
                }}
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
            <div className="sm:col-span-2 md:col-span-3">
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">
                Luogo del Corso / Sede (incollato sotto la colonna &quot;Piattaforma/Sede&quot;)
              </label>
              <input
                type="text"
                value={data.indirizzoSede || ''}
                onChange={(e) => {
                  const newSede = e.target.value;
                  setData({ ...data, indirizzoSede: newSede });
                  const lastD = getLastSessionDate(data);
                  const cityOnly = isRemoteTrainingMode(data.modalitaFormativa) ? '' : extractOnlyCity(newSede);
                  setInteraziendaleConfig((prev) => ({
                    ...prev,
                    luogoDataDichiarazione: cityOnly ? `${cityOnly}, ${lastD}` : lastD,
                  }));
                }}
                placeholder="es. Sede / Indirizzo o link piattaforma"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs font-semibold"
              />
            </div>
          </div>
        )}

        {/* Tab 2: Autocertificazione (Pagina 2) */}
        {activeFormTab === 'autocertificazione' && (
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">
                Luogo e Data della Dichiarazione (in basso a sinistra)
              </label>
              <input
                type="text"
                value={interaziendaleConfig.luogoDataDichiarazione}
                onChange={(e) =>
                  setInteraziendaleConfig({
                    ...interaziendaleConfig,
                    luogoDataDichiarazione: e.target.value,
                  })
                }
                placeholder="Peschiera Borromeo (MI), 28/10/2025"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>

            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">
                Codice Modello a piè di pagina (sinistra)
              </label>
              <input
                type="text"
                value={interaziendaleConfig.codiceModelloFooter}
                onChange={(e) =>
                  setInteraziendaleConfig({
                    ...interaziendaleConfig,
                    codiceModelloFooter: e.target.value,
                  })
                }
                placeholder="FM-MD0830 ED00_00"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-mono shadow-2xs"
              />
            </div>

            <div className="md:col-span-2">
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">
                Testo Dichiarazione (dopo "DICHIARA")
              </label>
              <textarea
                rows={2}
                value={interaziendaleConfig.testoDichiara}
                onChange={(e) =>
                  setInteraziendaleConfig({
                    ...interaziendaleConfig,
                    testoDichiara: e.target.value,
                  })
                }
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans resize-none shadow-2xs"
              />
            </div>
          </div>
        )}

        {/* Tab 3: Piattaforma / Sede */}
        {activeFormTab === 'piattaforma' && (
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Piattaforma / Sede</label>
              <input
                type="text"
                value={data.indirizzoSede || platformConfig.indirizzoUrl}
                onChange={(e) => {
                  const nextVal = e.target.value;
                  setPlatformConfig({ ...platformConfig, indirizzoUrl: nextVal });
                  setData((prev) => ({ ...prev, indirizzoSede: nextVal }));
                }}
                placeholder="es. Piattaforma o Sede"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Username (opzionale)</label>
              <input
                type="text"
                value={platformConfig.usernameFormula}
                onChange={(e) => setPlatformConfig({ ...platformConfig, usernameFormula: e.target.value })}
                placeholder="Lascia vuoto se non richiesto"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
            <div>
              <label className="block font-semibold text-slate-700 text-[11px] mb-1">Password (opzionale)</label>
              <input
                type="text"
                value={platformConfig.passwordFormula}
                onChange={(e) => setPlatformConfig({ ...platformConfig, passwordFormula: e.target.value })}
                placeholder="Lascia vuoto se non richiesto"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 text-xs font-sans shadow-2xs"
              />
            </div>
          </div>
        )}

        {/* Tab 4: Sessioni */}
        {activeFormTab === 'sessioni' && (
          <div className="space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-700">Elenco Sessioni Didattiche</span>
              <button
                type="button"
                onClick={() => {
                  const newSess: RegisterSession = {
                    id: `sess-${Date.now()}`,
                    data: data.sessioni[data.sessioni.length - 1]?.data || '28/10/2025',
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

            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-xs text-left">
                <thead className="bg-slate-50 text-slate-700 font-bold border-b border-slate-200">
                  <tr>
                    <th className="py-2 px-3">Data</th>
                    <th className="py-2 px-3">Orario (da - a)</th>
                    <th className="py-2 px-3">Ore</th>
                    <th className="py-2 px-3">Fascia</th>
                    <th className="py-2 px-3 text-right">Azioni</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {data.sessioni.map((s, idx) => (
                    <tr key={s.id || idx} className="hover:bg-slate-50">
                      <td className="py-1.5 px-3">
                        <input
                          type="text"
                          value={s.data}
                          onChange={(e) => {
                            const updated = [...data.sessioni];
                            updated[idx].data = e.target.value;
                            setData({ ...data, sessioni: updated, periodo: calculatePeriodo(updated) });
                          }}
                          className="px-2 py-1 border border-slate-300 rounded text-xs w-28 font-mono"
                        />
                      </td>
                      <td className="py-1.5 px-3">
                        <input
                          type="text"
                          value={s.orario}
                          onChange={(e) => {
                            const updated = [...data.sessioni];
                            updated[idx].orario = e.target.value;
                            setData({ ...data, sessioni: updated });
                          }}
                          className="px-2 py-1 border border-slate-300 rounded text-xs w-32 font-mono"
                        />
                      </td>
                      <td className="py-1.5 px-3">
                        <input
                          type="number"
                          value={s.ore}
                          onChange={(e) => {
                            const updated = [...data.sessioni];
                            updated[idx].ore = parseInt(e.target.value, 10) || 0;
                            setData({
                              ...data,
                              sessioni: updated,
                              oreTotali: updated.reduce((acc, x) => acc + x.ore, 0),
                            });
                          }}
                          className="px-2 py-1 border border-slate-300 rounded text-xs w-16 font-mono"
                        />
                      </td>
                      <td className="py-1.5 px-3 text-slate-600 font-mono text-[11px]">
                        {s.fascia || '-'}
                      </td>
                      <td className="py-1.5 px-3 text-right">
                        <button
                          type="button"
                          onClick={() => {
                            const updated = data.sessioni.filter((_, i) => i !== idx);
                            setData({
                              ...data,
                              sessioni: updated,
                              oreTotali: updated.reduce((acc, x) => acc + x.ore, 0),
                              periodo: calculatePeriodo(updated),
                            });
                          }}
                          className="p-1 text-slate-400 hover:text-rose-600 transition-colors cursor-pointer"
                          title="Elimina sessione"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Tab 5: Allievi (Solo visualizzazione pulita) */}
        {activeFormTab === 'allievi' && (
          <div className="space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-700">
                Elenco Allievi Rilevati ({participants.length})
              </span>
              <span className="text-[11px] text-slate-500">
                Clicca su un allievo per selezionarlo nell'anteprima
              </span>
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-lg max-h-64">
              <table className="w-full text-xs text-left">
                <thead className="bg-slate-50 text-slate-700 font-bold border-b border-slate-200 sticky top-0">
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
      {/* SELETTORE ALLIEVO E PAGINA PER ANTEPRIMA A4                               */}
      {/* ========================================================================= */}
      <div className="bg-white rounded-2xl border border-slate-200 shadow-2xs p-3.5 sm:p-4 flex flex-col md:flex-row items-stretch md:items-center justify-between gap-4">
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

        {/* Toggle Pagina 1 / Pagina 2 */}
        <div className="flex items-center justify-center bg-slate-100 p-1 rounded-xl border border-slate-200">
          <button
            type="button"
            onClick={() => setPreviewPage(1)}
            className={`flex-1 sm:flex-none px-4 py-2 text-xs font-bold rounded-lg transition-all cursor-pointer ${
              previewPage === 1
                ? 'bg-white text-blue-700 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            📄 Pagina 1: Foglio Firma
          </button>
          <button
            type="button"
            onClick={() => setPreviewPage(2)}
            className={`flex-1 sm:flex-none px-4 py-2 text-xs font-bold rounded-lg transition-all cursor-pointer ${
              previewPage === 2
                ? 'bg-white text-blue-700 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            📝 Pagina 2: Autocertificazione (CF)
          </button>
        </div>
      </div>

      {/* ANTEPRIMA ORIZZONTALE (LANDSCAPE A4) FEDELE 1:1 CON LE DUE PAGINE */}
      <div className="bg-slate-200/60 p-3 sm:p-5 rounded-2xl border border-slate-200">
        <div className="flex items-center justify-between pb-3 flex-wrap gap-2">
          <h4 className="text-xs font-bold uppercase tracking-wider text-slate-700">
            Anteprima {previewPage === 1 ? 'Pagina 1: Foglio Firma' : 'Pagina 2: Autocertificazione'} (1:1 con il Word)
          </h4>
          <span className="text-[11px] text-slate-500 font-mono">
            A4 Orizzontale · Calibri
          </span>
        </div>

        {/* Foglio Bianco Proporzionato Landscape A4 con Font Calibri Ufficiale */}
        <div className="overflow-x-auto pb-2">
          <div
            className="min-w-[920px] bg-white rounded-lg shadow-md border border-slate-300 p-6 sm:p-8 text-slate-900 space-y-4"
            style={{ fontFamily: 'Calibri, Candara, "Segoe UI", Arial, sans-serif' }}
          >
            
            {/* ================================================================ */}
            {/* PAGINA 1: FOGLIO FIRMA INDIVIDUALE                               */}
            {/* ================================================================ */}
            {previewPage === 1 && (
              <>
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
                        <div>{(data.indirizzoSede || platformConfig.indirizzoUrl || '').trim()}</div>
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
                              <td className="border-r border-slate-900 font-normal">{s ? (data.modalitaFormativa || 'PRESENZA') : ''}</td>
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
                  Pag. 1
                </div>
              </>
            )}

            {/* ================================================================ */}
            {/* PAGINA 2: DICHIARAZIONE SOSTITUTIVA (1:1 CON Desiderata_fd0658de.png) */}
            {/* ================================================================ */}
            {previewPage === 2 && (
              <div className="py-6 px-4 space-y-7">
                {/* Titolo Dichiarazione (SENZA LOGHI, IDENTICO A Desiderata_fd0658de.png) */}
                <div className="text-center space-y-1.5 pt-2">
                  <h3 className="text-base font-bold tracking-wide uppercase text-slate-950">
                    DICHIARAZIONE SOSTITUTIVA DI CERTIFICAZIONE
                  </h3>
                  <p className="text-[11pt] text-slate-800 font-normal">
                    (art. 46 del D.P.R. 28/12/2000 n. 445)
                  </p>
                </div>

                {/* Paragrafo Principale con dati in grassetto (Calibri 11pt, Giustificato) */}
                <div className="text-justify text-[11pt] leading-relaxed text-slate-900 pt-3 px-1">
                  <span>{formulaSottoscritto} </span>
                  <strong className="font-bold text-black">{displayName}</strong>
                  <span>, {formulaNato} </span>
                  <strong className="font-bold text-black">{birthPlace}</strong>
                  <span> il </span>
                  <strong className="font-bold text-black">{birthDate}</strong>
                  <span>, C.F.: </span>
                  <strong className="font-bold text-black">{currentParticipant.codiceFiscale}</strong>
                  <span>, in qualità di </span>
                  <strong className="font-bold text-black">Partecipante</strong>
                  <span> del corso </span>
                  <strong className="font-bold text-black">n. {numeroAzioneDisplay} “{data.titoloCorso}”</strong>
                  <span>, codice corso </span>
                  <strong className="font-bold text-black">{data.codiceCorso}</strong>
                  <span>, facente parte del Piano Formativo aziendale </span>
                  <strong className="font-bold text-black">{data.aziendaNome}</strong>
                  <span> presentato nell’ambito del Bando Ebilog per la formazione dei lavoratori delle aziende aderenti 2026, Codice Piano Formativo: </span>
                  <strong className="font-bold text-black">{cleanPianoDisplay}</strong>
                  <span> , ai sensi e per gli effetti dell'art. 76 del D.P.R. 445/2000, consapevole delle responsabilità e conseguenze civili e penali previste in caso di rilascio di dichiarazioni mendaci e/o formazione di atti falsi e/o uso degli stessi, sotto la sua personale responsabilità,</span>
                </div>

                {/* DICHIARA (MOLTO ARIOSO E SPAZIATO) */}
                <div className="text-center font-bold text-[11pt] uppercase tracking-wider text-black my-7">
                  DICHIARA
                </div>

                {/* Testo Dichiarazione (Calibri 11pt) */}
                <div className="text-left text-[11pt] leading-relaxed text-slate-900 px-1 mb-8">
                  {interaziendaleConfig.testoDichiara}
                </div>

                {/* Sezione Inferiore: Luogo/Data + Allegato a Sinistra, Partecipante a Destra */}
                <div className="pt-6 flex items-start justify-between px-1 text-[11pt]">
                  {/* Blocco Sinistro: Data in alto, mandato a capo una volta, poi Allegato sottolineato */}
                  <div className="text-slate-900">
                    <div>{luogoDataDisplay}</div>
                    <div className="underline font-normal text-[11pt] text-slate-900 pt-3">
                      Allegato: copia documento identità
                    </div>
                  </div>

                  {/* Blocco Destro: Firma Partecipante */}
                  <div className="text-center space-y-1 text-slate-900 pr-16">
                    <div>Il Partecipante</div>
                    <div className="font-bold text-black">
                      {displayName}
                    </div>
                    <div className="italic text-slate-700 pt-3">Firma</div>
                  </div>
                </div>

                {/* Footer Pagina 2: solo Pag. 2 a destra */}
                <div className="pt-8 pb-2 text-right text-[10pt] text-slate-600">
                  Pag. 2
                </div>
              </div>
            )}

          </div>
        </div>
      </div>
    </div>
  );
}
