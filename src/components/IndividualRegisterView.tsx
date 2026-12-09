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
  Archive,
  ChevronDown,
  ChevronUp,
  Check,
  Building2,
  FileCheck2,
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
  generateSingleIndividualDocx,
  generateCombinedIndividualDocx,
  generateIndividualZipArchive,
} from '../utils/individualDocxEngine';
import { downloadBlobAsFile } from '../utils/docxEngine';
import {
  CompanyOption,
  findCompanyByName,
  findCompanyByPlanCode,
  getStoredItem,
  setStoredItem,
} from '../utils/companies';

// Dati predefiniti specifici per il Registro Individuale
const DEFAULT_INDIVIDUAL_COURSE_DATA: RegisterCourseData = {
  titoloCorso: 'AGGIORNAMENTO PER PREPOSTI',
  oreTotali: 6,
  codiceCorso: 'EBL1072036',
  periodo: '19/10/2026',
  modalitaFormativa: 'TELEPRESENZA',
  indirizzoSede: '',
  aziendaNome: 'DHL EXPRESS (ITALY) S.R.L.',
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

export function IndividualRegisterView({
  selectedCompany,
  companyApplyVersion,
  onCompanyDetected,
}: IndividualRegisterViewProps) {
  const [data, setData] = useState<RegisterCourseData>(() => {
    const saved = getStoredItem<RegisterCourseData>('individuale_data', DEFAULT_INDIVIDUAL_COURSE_DATA);
    return {
      ...saved,
      indirizzoSede: stripLegacyPlatformDefault(saved.indirizzoSede),
      aziendaNome: selectedCompany.name,
      codicePianoFormativo: `ID: ${selectedCompany.planCode}`,
    };
  });
  const [platformConfig, setPlatformConfig] = useState<IndividualPlatformConfig>(() => {
    const savedPlatform = getStoredItem<IndividualPlatformConfig>('individuale_platform', DEFAULT_PLATFORM_CONFIG);
    const savedData = getStoredItem<RegisterCourseData>('individuale_data', DEFAULT_INDIVIDUAL_COURSE_DATA);
    const cleanedUrl =
      stripLegacyPlatformDefault(savedPlatform.indirizzoUrl) ||
      stripLegacyPlatformDefault(savedData.indirizzoSede);
    return {
      indirizzoUrl: cleanedUrl,
      usernameFormula: stripLegacyPlatformDefault(savedPlatform.usernameFormula),
      passwordFormula: stripLegacyPlatformDefault(savedPlatform.passwordFormula),
    };
  });
  const [currentParticipantIndex, setCurrentParticipantIndex] = useState<number>(0);
  const [pasteText, setPasteText] = useState<string>('');
  const [isGenerating, setIsGenerating] = useState<boolean>(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [confirmReset, setConfirmReset] = useState<boolean>(false);
  const [activeFormTab, setActiveFormTab] = useState<'percorso' | 'piattaforma' | 'sessioni' | 'allievi'>('percorso');
  const [isManualEditOpen, setIsManualEditOpen] = useState<boolean>(false);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const toastTimerRef = useRef<number | null>(null);

  // Salva automaticamente le modifiche in localStorage
  useEffect(() => {
    setStoredItem('individuale_data', data);
  }, [data]);

  useEffect(() => {
    setStoredItem('individuale_platform', platformConfig);
  }, [platformConfig]);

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
      codicePianoFormativo: `ID: ${selectedCompany.planCode}`,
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
    { id: 'default', cognome: 'SIMI', nome: 'CAMILLA', codiceFiscale: 'SMICLL99L63B157A' }
  ];

  useEffect(() => {
    setCurrentParticipantIndex((prev) => Math.min(prev, Math.max(0, participants.length - 1)));
  }, [participants.length]);

  const currentParticipant = participants[currentParticipantIndex] || participants[0];
  const totalParticipants = participants.length;

  // Elaborazione blocco Excel copiato
  const handleProcessExcelPaste = (textToParse: string, htmlText?: string) => {
    const enrichedText = enrichClipboardTextWithHtmlLinks(textToParse, htmlText);
    if (!enrichedText.trim()) {
      showToast('Incolla prima il testo delle celle da Excel.');
      return;
    }
    const parsed = parseRegisterExcelClipboard(enrichedText);
    const sessCount = parsed.sessioni?.length || 0;
    const partCount = parsed.partecipanti?.length || 0;
    const hasTitle = Boolean(parsed.titoloCorso && parsed.titoloCorso !== data.titoloCorso);
    const hasCode = Boolean(parsed.codiceCorso && parsed.codiceCorso !== data.codiceCorso);

    if (sessCount === 0 && partCount === 0 && !hasTitle && !hasCode && !parsed.indirizzoSede) {
      showToast('Nessun dato riconosciuto nel testo incollato. Assicurati di copiare le celle da Excel.');
      setPasteText(textToParse);
      return;
    }

    // Copia fedelmente il contenuto della cella Piattaforma/Sede incollata da Excel
    const resolvedSede = (parsed.indirizzoSede || '').trim();
    if (resolvedSede) {
      setPlatformConfig((prev) => ({
        ...prev,
        indirizzoUrl: resolvedSede,
      }));
    }

    // Riconoscimento automatico azienda e ID dal catalogo se presenti nei dati incollati
    const matchedCompany =
      findCompanyByName(parsed.aziendaNome) ||
      findCompanyByPlanCode(parsed.codicePianoFormativo);
    if (matchedCompany && onCompanyDetected) {
      onCompanyDetected(matchedCompany);
    }

    const updatedData: RegisterCourseData = {
      ...data,
      ...parsed,
      titoloCorso: parsed.titoloCorso || data.titoloCorso,
      codiceCorso: parsed.codiceCorso || data.codiceCorso,
      indirizzoSede: resolvedSede || data.indirizzoSede,
      aziendaNome: matchedCompany ? matchedCompany.name : parsed.aziendaNome || data.aziendaNome,
      codicePianoFormativo: matchedCompany
        ? `ID: ${matchedCompany.planCode}`
        : parsed.codicePianoFormativo || data.codicePianoFormativo,
      modalitaFormativa: parsed.modalitaFormativa || 'TELEPRESENZA',
      oreTotali: parsed.oreTotali || data.oreTotali,
      periodo: parsed.periodo || data.periodo,
      sessioni: parsed.sessioni || data.sessioni,
      partecipanti: parsed.partecipanti || data.partecipanti,
    };

    setData(updatedData);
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

  // Svuota per nuovo corso mantenendo azienda e codice piano selezionati
  const handleClearForNewCourse = () => {
    setData({
      titoloCorso: '',
      oreTotali: 0,
      codiceCorso: '',
      periodo: '',
      modalitaFormativa: 'TELEPRESENZA',
      indirizzoSede: '',
      aziendaNome: selectedCompany.name,
      codicePianoFormativo: `ID: ${selectedCompany.planCode}`,
      bandoAnno: 'BANDO PER LA FORMAZIONE DEI LAVORATORI DELLE AZIENDE ADERENTI 2026',
      docente: '',
      tutor: '',
      coordinatore: 'OLIVIERI CONSUELO',
      responsabileProgetto: 'MELISE FRIGO PAOLA',
      sessioni: [],
      partecipanti: [],
    });
    setPlatformConfig(DEFAULT_PLATFORM_CONFIG);
    setCurrentParticipantIndex(0);
    showToast('Nuovo corso avviato: pronto per incollare da Excel.');
  };

  return (
    <div className="space-y-5">
      {/* Toast Alert */}
      {toastMessage && (
        <div className="fixed top-14 right-4 z-50 bg-slate-900 text-white px-4 py-2.5 rounded-lg shadow-xl border border-slate-700 text-xs flex items-center gap-2 animate-in fade-in slide-in-from-top-2">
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
              Copia le celle del registro da Excel (corso, date e allievi) e incollale nel riquadro con <strong>Ctrl+V</strong>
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
                Piattaforma/Sede: <strong className="text-slate-800 font-medium">{data.indirizzoSede}</strong>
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
                Passo 3: Scarica i registri firma Word (.docx)
              </h2>
              <p className="text-xs text-slate-500">
                Fogli firma individuali orizzontali (Landscape A4), conformi alle specifiche di rendicontazione
              </p>
            </div>
          </div>

          {confirmReset ? (
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  handleClearForNewCourse();
                  setConfirmReset(false);
                }}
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
            <span>Piattaforma / Sede</span>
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

        {/* Tab 2: Piattaforma / Sede */}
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
                placeholder="es. Microsoft Teams o indirizzo sede"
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

        <div className="text-xs font-medium text-slate-500">
          Anteprima fedele 1:1 al documento Word (.docx)
        </div>
      </div>

      {/* ANTEPRIMA ORIZZONTALE (LANDSCAPE A4) */}
      <div className="bg-slate-200/60 p-3 sm:p-5 rounded-2xl border border-slate-200">
        <div className="flex items-center justify-between pb-3 flex-wrap gap-2">
          <h4 className="text-xs font-bold uppercase tracking-wider text-slate-700">
            Anteprima Foglio Firma Individuale (1:1 con il Word)
          </h4>
          <span className="text-[11px] text-slate-500 font-mono">
            A4 Orizzontale · Calibri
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
                  <td className="px-3 py-1 text-center text-[11pt] leading-tight text-slate-800 align-middle break-words">
                    {(data.indirizzoSede || platformConfig.indirizzoUrl || '').trim() && (
                      <div>{(data.indirizzoSede || platformConfig.indirizzoUrl || '').trim()}</div>
                    )}
                    {platformConfig.usernameFormula.trim() && (
                      <div>Username: {platformConfig.usernameFormula.trim()}</div>
                    )}
                    {platformConfig.passwordFormula.trim() && (
                      <div>Password: {platformConfig.passwordFormula.trim()}</div>
                    )}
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
