/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useCallback, useRef } from 'react';
import JSZip from 'jszip';
import {
  FileText,
  Download,
  CheckCircle2,
  AlertCircle,
  Calendar,
  RotateCcw,
  Trash2,
  Plus,
  ChevronLeft,
  ChevronRight,
  Table,
  Check,
  SlidersHorizontal,
  X,
  Edit3,
  BookOpen,
  Archive,
  Building2,
  Users,
} from 'lucide-react';
import {
  decodeCodiceFiscale,
  validateCodiceFiscale,
} from '../utils/codiceFiscale';
import {
  downloadBlobAsFile,
  generateDocxFromConfig,
  generatePreviewFromConfig,
  FadTemplateConfig,
  DEFAULT_FAD_CONFIG,
  CompilationData,
  PreviewParagraph,
} from '../utils/docxEngine';
import {
  parseExcelClipboardRows,
  ParsedParticipant,
  DEFAULT_DATA_FINE_CORSO,
  normalizeItalianDate,
} from '../utils/excelParser';
import {
  CompanyOption,
  getStoredItem,
  setStoredItem,
} from '../utils/companies';

const INITIAL_PARTICIPANTS: ParsedParticipant[] = [
  {
    id: 'p-default',
    cognome: 'Bellotta',
    nome: 'Gianluca',
    codiceFiscale: 'BLLGLC78R28A515E',
    dataFineCorso: '17/08/2026',
  },
];

interface FadDeclarationsViewProps {
  selectedCompany: CompanyOption;
  companyApplyVersion: number;
}

function formatCompanyForFad(company: CompanyOption): string {
  return `${company.name} – ID ${company.planCode}`;
}

export function FadDeclarationsView({
  selectedCompany,
  companyApplyVersion,
}: FadDeclarationsViewProps) {
  const [participants, setParticipants] = useState<ParsedParticipant[]>(() =>
    getStoredItem<ParsedParticipant[]>('fad_participants', INITIAL_PARTICIPANTS)
  );
  const [previewIndex, setPreviewIndex] = useState(0);

  const [templateConfig, setTemplateConfig] = useState<FadTemplateConfig>(() => {
    const saved = getStoredItem<FadTemplateConfig>('fad_template_config', DEFAULT_FAD_CONFIG);
    return {
      ...saved,
      pianoAziendale: formatCompanyForFad(selectedCompany),
      luogoCorso: saved.luogoCorso ?? DEFAULT_FAD_CONFIG.luogoCorso,
      includeLuogo: saved.includeLuogo !== undefined ? saved.includeLuogo : true,
    };
  });
  const [showTemplateModal, setShowTemplateModal] = useState(false);
  const [editingConfig, setEditingConfig] = useState<FadTemplateConfig>(() => {
    const saved = getStoredItem<FadTemplateConfig>('fad_template_config', DEFAULT_FAD_CONFIG);
    return {
      ...saved,
      pianoAziendale: formatCompanyForFad(selectedCompany),
      luogoCorso: saved.luogoCorso ?? DEFAULT_FAD_CONFIG.luogoCorso,
      includeLuogo: saved.includeLuogo !== undefined ? saved.includeLuogo : true,
    };
  });

  const [toastMessage, setToastMessage] = useState<{ text: string; type: 'info' | 'success' | 'error' } | null>(null);
  const [confirmClear, setConfirmClear] = useState(false);
  const [batchDate, setBatchDate] = useState(DEFAULT_DATA_FINE_CORSO);
  const [showBatchDatePrompt, setShowBatchDatePrompt] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [previewParagraphs, setPreviewParagraphs] = useState<PreviewParagraph[]>([]);

  // Box incolla rapido
  const [pasteText, setPasteText] = useState('');
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const toastTimerRef = useRef<number | null>(null);

  // Salva automaticamente le modifiche in localStorage
  useEffect(() => {
    setStoredItem('fad_participants', participants);
  }, [participants]);

  useEffect(() => {
    setStoredItem('fad_template_config', templateConfig);
  }, [templateConfig]);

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
    const formatted = formatCompanyForFad(selectedCompany);
    setTemplateConfig((prev) => ({
      ...prev,
      pianoAziendale: formatted,
    }));
    setEditingConfig((prev) => ({
      ...prev,
      pianoAziendale: formatted,
    }));
  }, [companyApplyVersion, selectedCompany]);

  const showToast = (text: string, type: 'info' | 'success' | 'error' = 'info') => {
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
    }
    setToastMessage({ text, type });
    toastTimerRef.current = window.setTimeout(() => {
      setToastMessage(null);
      toastTimerRef.current = null;
    }, 3500);
  };

  useEffect(() => {
    if (participants.length === 0) {
      setPreviewIndex(0);
    } else if (previewIndex >= participants.length) {
      setPreviewIndex(participants.length - 1);
    }
  }, [participants.length, previewIndex]);

  const currentParticipant = participants[previewIndex] || null;

  const updatePreviewRuns = useCallback(() => {
    if (!currentParticipant) {
      setPreviewParagraphs([]);
      return;
    }

    const decoded = decodeCodiceFiscale(currentParticipant.codiceFiscale);
    const luogoNascita = currentParticipant.luogoNascitaCustom || decoded.luogoCompleto || '';

    const includeLuogo = templateConfig.includeLuogo !== false;
    const compData: CompilationData = {
      nome: currentParticipant.nome,
      cognome: currentParticipant.cognome,
      codiceFiscale: currentParticipant.codiceFiscale,
      dataFineCorso: currentParticipant.dataFineCorso || DEFAULT_DATA_FINE_CORSO,
      luogoCorso: includeLuogo ? templateConfig.luogoCorso || 'Peschiera Borromeo' : '',
      includeLuogo,
      luogoNascita,
      decodedCF: decoded,
    };

    const paragraphs = generatePreviewFromConfig(templateConfig, compData);
    setPreviewParagraphs(paragraphs);
  }, [currentParticipant, templateConfig]);

  useEffect(() => {
    updatePreviewRuns();
  }, [updatePreviewRuns]);

  const handleOpenTemplateModal = () => {
    setEditingConfig({ ...templateConfig });
    setShowTemplateModal(true);
  };

  const handleSaveTemplateConfig = () => {
    setTemplateConfig(editingConfig);
    setStoredItem('fad_template_config', editingConfig);
    setShowTemplateModal(false);
    showToast(`Modello "${editingConfig.titoloCorso}" salvato e attivo!`, 'success');
  };

  const handleResetToPresetDefault = () => {
    setEditingConfig({
      ...DEFAULT_FAD_CONFIG,
      pianoAziendale: formatCompanyForFad(selectedCompany),
      includeLuogo: true,
    });
    showToast('Ripristinati i valori predefiniti per l\'azienda selezionata.', 'info');
  };

  const handleToggleIncludeLuogo = (checked: boolean) => {
    setTemplateConfig((prev) => ({
      ...prev,
      includeLuogo: checked,
      luogoCorso: checked ? prev.luogoCorso || 'Peschiera Borromeo' : prev.luogoCorso,
    }));
    setEditingConfig((prev) => ({
      ...prev,
      includeLuogo: checked,
      luogoCorso: checked ? prev.luogoCorso || 'Peschiera Borromeo' : prev.luogoCorso,
    }));
  };

  const applyPastedExcelData = (text: string, targetRowIndex: number = 0) => {
    const parsedRows = parseExcelClipboardRows(text, DEFAULT_DATA_FINE_CORSO);

    if (parsedRows.length === 0) {
      showToast('Nessun dato partecipante riconosciuto negli appunti.', 'error');
      return;
    }

    const isSingleDefaultRow =
      participants.length === 1 &&
      (!participants[0].cognome || participants[0].cognome === 'Bellotta' || participants[0].cognome === 'Adobati');

    let baseList = [...participants];
    let startIdx = targetRowIndex;

    if (isSingleDefaultRow && targetRowIndex === 0) {
      baseList = [];
      startIdx = 0;
    }

    const updated = [...baseList];

    parsedRows.forEach((row, i) => {
      const destIndex = startIdx + i;
      const existing = updated[destIndex];

      const newRow: ParsedParticipant = {
        id: existing?.id || `p-${Date.now()}-${i}-${Math.random().toString(36).slice(2, 6)}`,
        cognome: row.cognome,
        nome: row.nome,
        codiceFiscale: row.codiceFiscale,
        dataFineCorso: row.dataFineCorso || existing?.dataFineCorso || DEFAULT_DATA_FINE_CORSO,
      };

      if (destIndex < updated.length) {
        updated[destIndex] = newRow;
      } else {
        updated.push(newRow);
      }
    });

    setParticipants(updated);
    setPreviewIndex(Math.min(startIdx, updated.length - 1));

    if (parsedRows.length === 1) {
      showToast(
        `Celle compilate con successo: ${parsedRows[0].cognome} ${parsedRows[0].nome}`,
        'success'
      );
    } else {
      showToast(
        `Incollate con successo ${parsedRows.length} righe da Excel nelle rispettive colonne!`,
        'success'
      );
    }
  };

  const handleCellPaste = (
    e: React.ClipboardEvent<HTMLInputElement>,
    rowIndex: number,
    field: keyof ParsedParticipant
  ) => {
    const text = e.clipboardData.getData('text');
    if (!text) return;

    const cleanLines = text
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);

    const hasTabs = text.includes('\t');
    const hasSemicolon = text.includes(';') && text.split(';').length >= 3;
    const hasCf = /[A-Za-z0-9]{16}/i.test(text);

    if (field === 'dataFineCorso') {
      if (!hasTabs && !hasCf && cleanLines.length > 0) {
        e.preventDefault();

        if (cleanLines.length === 1) {
          const rawDate = cleanLines[0];
          const norm = normalizeItalianDate(rawDate);
          const current = participants[rowIndex];
          if (current) {
            handleCellChange(current.id, 'dataFineCorso', norm);
            showToast(`Data fine corso aggiornata: ${norm}`, 'success');
          }
          return;
        }

        const updated = [...participants];
        let updatedCount = 0;

        cleanLines.forEach((line, idx) => {
          const destIdx = rowIndex + idx;
          if (destIdx < updated.length) {
            const norm = normalizeItalianDate(line);
            updated[destIdx] = {
              ...updated[destIdx],
              dataFineCorso: norm,
            };
            updatedCount++;
          }
        });

        if (updatedCount > 0) {
          setParticipants(updated);
          showToast(
            `Incollate con successo ${updatedCount} date di fine corso da Excel!`,
            'success'
          );
          return;
        }
      }
    }

    const hasMultipleActualLines = cleanLines.length > 1;
    const isMultiColumnOrMultiRow =
      hasTabs ||
      hasMultipleActualLines ||
      hasSemicolon ||
      (hasCf && text.trim().split(/\s+/).length >= 3);

    if (isMultiColumnOrMultiRow) {
      e.preventDefault();
      applyPastedExcelData(text, rowIndex);
      return;
    }

    e.preventDefault();
    const cleanVal = cleanLines[0] || text.trim();
    const current = participants[rowIndex];
    if (current) {
      if (field === 'dataFineCorso') {
        const norm = normalizeItalianDate(cleanVal);
        handleCellChange(current.id, field, norm);
        showToast(`Data fine corso: ${norm}`, 'info');
      } else {
        handleCellChange(current.id, field, cleanVal);
      }
    }
  };

  const handleGridTablePaste = (e: React.ClipboardEvent) => {
    if ((e.target as HTMLElement).tagName === 'INPUT') {
      return;
    }
    const text = e.clipboardData.getData('text');
    if (!text) return;
    e.preventDefault();
    const targetIdx = participants.length > 0 ? previewIndex : 0;
    applyPastedExcelData(text, targetIdx);
  };

  const handleAddEmptyRow = () => {
    const lastDate = participants[participants.length - 1]?.dataFineCorso || DEFAULT_DATA_FINE_CORSO;
    const newP: ParsedParticipant = {
      id: `p-${Date.now()}`,
      cognome: '',
      nome: '',
      codiceFiscale: '',
      dataFineCorso: lastDate,
    };
    const updated = [...participants, newP];
    setParticipants(updated);
    setPreviewIndex(updated.length - 1);
  };

  const handleCellChange = (
    id: string,
    field: keyof ParsedParticipant,
    val: string
  ) => {
    const updated = participants.map((p) => {
      if (p.id !== id) return p;
      return {
        ...p,
        [field]: field === 'codiceFiscale' ? val.toUpperCase() : val,
      };
    });
    setParticipants(updated);
  };

  const handleRemoveRow = (id: string) => {
    const updated = participants.filter((p) => p.id !== id);
    setParticipants(updated);
  };

  const handleClearAll = () => {
    setParticipants([]);
    setConfirmClear(false);
    showToast('Tutte le righe sono state rimosse.', 'info');
  };

  const handleApplyBatchDate = () => {
    if (!batchDate.trim()) return;
    const formatted = normalizeItalianDate(batchDate.trim());
    const updated = participants.map((p) => ({
      ...p,
      dataFineCorso: formatted,
    }));
    setParticipants(updated);
    setShowBatchDatePrompt(false);
    showToast(`Data ${formatted} applicata a tutti.`, 'success');
  };

  const compileForParticipant = async (p: ParsedParticipant): Promise<Blob> => {
    const decoded = decodeCodiceFiscale(p.codiceFiscale);
    const luogoNascita = p.luogoNascitaCustom || decoded.luogoCompleto || '';

    const includeLuogo = templateConfig.includeLuogo !== false;
    const compilationData: CompilationData = {
      nome: p.nome,
      cognome: p.cognome,
      codiceFiscale: p.codiceFiscale,
      dataFineCorso: p.dataFineCorso || DEFAULT_DATA_FINE_CORSO,
      luogoCorso: includeLuogo ? templateConfig.luogoCorso || 'Peschiera Borromeo' : '',
      includeLuogo,
      luogoNascita,
      decodedCF: decoded,
    };

    return await generateDocxFromConfig(templateConfig, compilationData);
  };

  const handleDownloadSingle = async (p: ParsedParticipant) => {
    try {
      setIsGenerating(true);
      const blob = await compileForParticipant(p);
      const cleanCognome = (p.cognome || 'Documento').replace(/[^a-zA-Z0-9_-]/g, '_');
      const cleanNome = (p.nome || '').replace(/[^a-zA-Z0-9_-]/g, '_');
      const fileName = `Dichiarazione_${cleanCognome}${cleanNome ? '_' + cleanNome : ''}.docx`;
      downloadBlobAsFile(blob, fileName);
      showToast(`Scaricato: ${fileName}`, 'success');
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'Errore compilazione.';
      showToast(msg, 'error');
    } finally {
      setIsGenerating(false);
    }
  };

  const handleDownloadMain = async () => {
    if (participants.length === 0) {
      showToast('Nessun partecipante presente da generare.', 'error');
      return;
    }

    if (participants.length === 1) {
      await handleDownloadSingle(participants[0]);
      return;
    }

    try {
      setIsGenerating(true);
      showToast(`Generazione di ${participants.length} documenti Word in corso...`, 'info');

      const zip = new JSZip();
      const usedNames = new Set<string>();

      for (let i = 0; i < participants.length; i++) {
        const p = participants[i];
        const blob = await compileForParticipant(p);

        const cleanCognome = (p.cognome || `Partecipante_${i + 1}`).replace(/[^a-zA-Z0-9_-]/g, '_');
        const cleanNome = (p.nome || '').replace(/[^a-zA-Z0-9_-]/g, '_');
        let baseName = `Dichiarazione_${cleanCognome}${cleanNome ? '_' + cleanNome : ''}`;

        let finalName = `${baseName}.docx`;
        let counter = 1;
        while (usedNames.has(finalName)) {
          finalName = `${baseName}_${counter}.docx`;
          counter++;
        }
        usedNames.add(finalName);

        zip.file(finalName, blob);
      }

      const zipBlob = await zip.generateAsync({
        type: 'blob',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 },
      });

      const today = new Date().toISOString().slice(0, 10);
      downloadBlobAsFile(zipBlob, `Dichiarazioni_DHL_${today}.zip`);
      showToast(`Archivio ZIP scaricato con ${participants.length} documenti!`, 'success');
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'Errore nella generazione dello ZIP.';
      showToast(msg, 'error');
    } finally {
      setIsGenerating(false);
    }
  };

  const goToPrevious = () => {
    if (previewIndex > 0) setPreviewIndex(previewIndex - 1);
  };

  const goToNext = () => {
    if (previewIndex < participants.length - 1) setPreviewIndex(previewIndex + 1);
  };

  return (
    <div className="space-y-5 font-sans text-slate-800">
      {/* Toast Notifiche */}
      {toastMessage && (
        <div className="fixed top-14 right-4 z-50 flex flex-col gap-2 max-w-sm pointer-events-none animate-in fade-in slide-in-from-top-2 duration-200">
          <div
            className={`px-4 py-2.5 rounded-lg shadow-xl text-xs flex items-center gap-2 ${
              toastMessage.type === 'success'
                ? 'bg-slate-900 text-emerald-300 border border-slate-700'
                : toastMessage.type === 'error'
                ? 'bg-slate-900 text-rose-300 border border-slate-700'
                : 'bg-slate-900 text-white border border-slate-700'
            }`}
          >
            {toastMessage.type === 'success' ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
            ) : (
              <AlertCircle className="w-4 h-4 text-rose-400 shrink-0" />
            )}
            <span>{toastMessage.text}</span>
          </div>
        </div>
      )}

      {/* PASSO 2: INCOLLA I PARTECIPANTI DA EXCEL */}
      <section className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-2xs space-y-3.5">
        <div className="flex items-center gap-3">
          <span className="w-7 h-7 rounded-full bg-emerald-600 text-white font-bold text-xs flex items-center justify-center shrink-0">
            2
          </span>
          <div>
            <h2 className="text-sm sm:text-base font-bold text-slate-900 leading-tight">
              Passo 2: Incolla i partecipanti da Excel
            </h2>
            <p className="text-xs text-slate-500">
              Copia la lista (Cognome, Nome, Codice Fiscale, Data fine corso) dal tuo Excel e incollala nel riquadro sottostante premendo <strong>Ctrl+V</strong>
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
              if (pasted && pasted.trim()) {
                e.preventDefault();
                applyPastedExcelData(pasted, 0);
                setPasteText('');
              }
            }}
            placeholder="Clicca qui e premi Ctrl+V sulla tastiera per incollare la lista dei partecipanti copiata da Excel..."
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
                onClick={() => {
                  applyPastedExcelData(pasteText, 0);
                  setPasteText('');
                }}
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
            {participants.length} {participants.length === 1 ? 'Partecipante' : 'Partecipanti'}
          </span>
          <span aria-hidden="true" className="text-slate-300">·</span>
          <span className="inline-flex items-center gap-1.5 font-medium text-slate-800">
            <BookOpen className="w-3.5 h-3.5 text-slate-400" />
            {templateConfig.titoloCorso} ({templateConfig.durataOre || '6 ore'})
          </span>
          <span aria-hidden="true" className="text-slate-300">·</span>
          <span className="inline-flex items-center gap-1.5 font-medium text-slate-800">
            <Building2 className="w-3.5 h-3.5 text-slate-400" />
            {templateConfig.pianoAziendale}
          </span>
        </div>
      </section>

      {/* PASSO 3: SCARICA LE DICHIARAZIONI WORD */}
      <section className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-2xs space-y-3.5">
        <div className="flex items-center justify-between flex-wrap gap-2">
          <div className="flex items-center gap-2.5">
            <span className="w-7 h-7 rounded-full bg-blue-600 text-white font-black text-xs flex items-center justify-center shrink-0 shadow-xs">
              3
            </span>
            <div>
              <h2 className="text-sm sm:text-base font-extrabold text-slate-900 leading-tight">
                Passo 3: Scarica le Dichiarazioni Word (.docx)
              </h2>
              <p className="text-xs text-slate-500">
                Attestazioni FAD individuali con dati anagrafici e luogo di nascita decodificati automaticamente dal Codice Fiscale
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              type="button"
              onClick={handleOpenTemplateModal}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded-lg shadow-2xs transition-colors cursor-pointer"
              title="Personalizza modello FAD (titolo, codice, ore, azienda, bando)"
            >
              <SlidersHorizontal className="w-3.5 h-3.5 text-blue-600" />
              <span>Modifica Modello FAD</span>
            </button>

            {confirmClear ? (
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={handleClearAll}
                  className="px-3 py-1.5 text-xs font-bold text-white bg-rose-600 hover:bg-rose-700 rounded-lg transition-colors cursor-pointer"
                >
                  Conferma svuota
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmClear(false)}
                  className="px-2.5 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors cursor-pointer"
                >
                  Annulla
                </button>
              </div>
            ) : (
              <button
                type="button"
                onClick={() => setConfirmClear(true)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors cursor-pointer"
                title="Svuota la lista partecipanti"
              >
                <RotateCcw className="w-3.5 h-3.5 text-slate-500" />
                <span>Svuota Lista</span>
              </button>
            )}
          </div>
        </div>

        {/* Spunta Luogo di Firma prima della data */}
        <div className="flex items-center justify-between flex-wrap gap-3 px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl">
          <label className="inline-flex items-center gap-2.5 cursor-pointer select-none text-xs font-semibold text-slate-800">
            <input
              type="checkbox"
              checked={templateConfig.includeLuogo !== false}
              onChange={(e) => handleToggleIncludeLuogo(e.target.checked)}
              className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer accent-blue-600"
            />
            <span>
              Includi luogo vicino alla data ({templateConfig.luogoCorso || 'Peschiera Borromeo'})
            </span>
          </label>
          <span className="text-[11px] font-mono text-slate-500">
            {templateConfig.includeLuogo !== false
              ? `${templateConfig.luogoCorso || 'Peschiera Borromeo'}, ${currentParticipant?.dataFineCorso || DEFAULT_DATA_FINE_CORSO}`
              : currentParticipant?.dataFineCorso || DEFAULT_DATA_FINE_CORSO}
          </span>
        </div>

        {/* Pulsante Principale Gigante per la Segreteria */}
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-3">
          <button
            type="button"
            onClick={handleDownloadMain}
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
                  <div className="leading-tight">Scarica Dichiarazione Word (.docx)</div>
                  <div className="text-[11px] font-normal text-blue-100">Pronto per la firma di {currentParticipant ? `${currentParticipant.cognome} ${currentParticipant.nome}` : 'allievo'}</div>
                </div>
              </>
            ) : (
              <>
                <Archive className="w-5 h-5 text-white" />
                <div className="text-left">
                  <div className="leading-tight">Scarica Tutti in ZIP ({participants.length} file separati)</div>
                  <div className="text-[11px] font-normal text-blue-100">Un file Word .docx compilato per ciascun allievo</div>
                </div>
              </>
            )}
          </button>

          {participants.length > 1 && currentParticipant && (
            <button
              type="button"
              onClick={() => handleDownloadSingle(currentParticipant)}
              disabled={isGenerating}
              className="inline-flex items-center justify-center gap-2 px-4 py-3.5 text-xs font-bold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-xl transition-colors cursor-pointer disabled:opacity-50"
              title="Scarica solo la dichiarazione dell'allievo selezionato"
            >
              <FileText className="w-4 h-4 text-blue-600" />
              <span>Solo allievo visualizzato</span>
            </button>
          )}
        </div>
      </section>

      {/* ========================================================================= */}
      {/* 3. GRIGLIA A 2 COLONNE: TABELLA PARTECIPANTI (SX) / ANTEPRIMA WORD (DX)    */}
      {/* ========================================================================= */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* COLONNA SINISTRA (lg:col-span-7): Griglia Partecipanti Excel */}
        <div className="lg:col-span-7 space-y-3">
          <div
            onPaste={handleGridTablePaste}
            className="bg-white rounded-xl border border-slate-200 shadow-2xs overflow-hidden"
          >
            {/* Barra Superiore Tabella */}
            <div className="px-4 py-3 bg-white border-b border-slate-200 flex items-center justify-between gap-3 flex-wrap">
              <div className="flex items-center gap-2.5">
                <div className="w-7 h-7 rounded-lg bg-emerald-50 text-emerald-700 border border-emerald-200 flex items-center justify-center shrink-0">
                  <Table className="w-4 h-4" />
                </div>
                <div>
                  <div className="flex items-center gap-2">
                    <h3 className="text-xs font-bold text-slate-900 tracking-tight">
                      Partecipanti al Corso
                    </h3>
                    <span className="text-[11px] font-semibold px-2 py-0.5 rounded-full bg-slate-100 text-slate-700 border border-slate-200">
                      {participants.length} {participants.length === 1 ? 'persona' : 'persone'}
                    </span>
                  </div>
                </div>
              </div>

              {/* Pulsanti Toolbar Tabella */}
              <div className="flex items-center gap-1.5 flex-wrap">
                <button
                  type="button"
                  onClick={() => {
                    textareaRef.current?.scrollIntoView({ behavior: 'smooth' });
                    textareaRef.current?.focus();
                  }}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-slate-700 bg-slate-50 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer border border-slate-300 shadow-2xs"
                  title="Vai all'area di inserimento per incollare con Ctrl+V"
                >
                  <Plus className="w-3.5 h-3.5 text-emerald-600" />
                  <span>Incolla con Ctrl+V</span>
                </button>

                <button
                  type="button"
                  onClick={handleAddEmptyRow}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:text-slate-900 bg-white hover:bg-slate-50 rounded-lg transition-colors cursor-pointer border border-slate-300 shadow-2xs"
                  title="Aggiungi una nuova riga vuota"
                >
                  <Plus className="w-3.5 h-3.5 text-blue-600" />
                  <span>Aggiungi riga</span>
                </button>

                {participants.length > 1 && (
                  <button
                    type="button"
                    onClick={() => setShowBatchDatePrompt(!showBatchDatePrompt)}
                    className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold rounded-lg transition-colors cursor-pointer border shadow-2xs ${
                      showBatchDatePrompt
                        ? 'bg-blue-50 text-blue-700 border-blue-300'
                        : 'bg-white text-slate-700 hover:text-slate-900 border-slate-300 hover:bg-slate-50'
                    }`}
                    title="Imposta la stessa data di fine corso per tutti"
                  >
                    <Calendar className="w-3.5 h-3.5 text-blue-500" />
                    <span>Data comune</span>
                  </button>
                )}

                {participants.length > 0 && (
                  confirmClear ? (
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={handleClearAll}
                        className="px-2.5 py-1 text-[11px] font-bold text-white bg-rose-600 hover:bg-rose-700 rounded-md transition-colors cursor-pointer"
                      >
                        Conferma
                      </button>
                      <button
                        type="button"
                        onClick={() => setConfirmClear(false)}
                        className="px-2 py-1 text-[11px] font-semibold text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 rounded-md transition-colors cursor-pointer"
                      >
                        Annulla
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setConfirmClear(true)}
                      className="p-1.5 text-slate-400 hover:text-rose-600 rounded-lg hover:bg-rose-50 transition-colors cursor-pointer"
                      title="Svuota tutte le righe"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  )
                )}
              </div>
            </div>

            {/* Barra comparsa per impostare data cumulativa */}
            {showBatchDatePrompt && (
              <div className="px-4 py-2.5 bg-blue-50/80 border-b border-blue-200/80 flex items-center justify-between gap-3 text-xs animate-in fade-in duration-150">
                <div className="flex items-center gap-2 flex-wrap">
                  <Calendar className="w-4 h-4 text-blue-600 shrink-0" />
                  <span className="font-semibold text-blue-900">
                    Data fine corso comune:
                  </span>
                  <input
                    type="text"
                    value={batchDate}
                    onChange={(e) => setBatchDate(e.target.value)}
                    placeholder="17/08/2026"
                    className="text-xs px-2.5 py-1 bg-white border border-blue-300 rounded-md w-28 text-center font-mono focus:ring-1 focus:ring-blue-500 text-slate-900"
                  />
                  <button
                    type="button"
                    onClick={handleApplyBatchDate}
                    className="px-3 py-1 bg-blue-600 hover:bg-blue-700 text-white font-semibold rounded-md cursor-pointer transition-colors shadow-2xs"
                  >
                    Applica
                  </button>
                </div>
                <button
                  type="button"
                  onClick={() => setShowBatchDatePrompt(false)}
                  className="text-slate-400 hover:text-slate-600 text-xs cursor-pointer font-medium"
                >
                  Chiudi
                </button>
              </div>
            )}

            {/* GRIGLIA TABELLARE */}
            <div className="overflow-x-auto max-h-[560px]">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 text-slate-600 border-b border-slate-200 font-semibold select-none sticky top-0 z-10">
                    <th className="w-10 px-2 py-2 text-center text-[11px] text-slate-400 border-r border-slate-200/80">
                      #
                    </th>
                    <th className="px-3 py-2 border-r border-slate-200/80 text-slate-700">
                      Cognome
                    </th>
                    <th className="px-3 py-2 border-r border-slate-200/80 text-slate-700">
                      Nome
                    </th>
                    <th className="px-3 py-2 border-r border-slate-200/80 text-slate-700">
                      Codice Fiscale
                    </th>
                    <th className="px-3 py-2 border-r border-slate-200/80 text-slate-700">
                      <div className="flex items-center justify-between">
                        <span>Data fine corso</span>
                        <span className="text-[10px] text-slate-400 font-normal">
                          {templateConfig.includeLuogo !== false
                            ? templateConfig.luogoCorso || 'Peschiera B.'
                            : 'Solo data'}
                        </span>
                      </div>
                    </th>
                    <th className="w-10 px-2 py-2 text-center text-slate-400"></th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 bg-white">
                  {participants.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="py-12 px-4 text-center">
                        <div className="w-12 h-12 rounded-xl bg-slate-100 text-slate-400 flex items-center justify-center mx-auto mb-3">
                          <Table className="w-6 h-6" />
                        </div>
                        <h4 className="text-xs font-bold text-slate-700">
                          Nessun partecipante nella lista
                        </h4>
                        <p className="text-[11px] text-slate-500 mt-1 max-w-sm mx-auto leading-relaxed">
                          Copia le celle da Excel (colonne <strong>Cognome, Nome, Codice Fiscale</strong>) e premi <strong>Ctrl+V</strong> in qualsiasi punto.
                        </p>
                        <div className="mt-4 flex items-center justify-center gap-2">
                          <button
                            type="button"
                            onClick={() => {
                              textareaRef.current?.scrollIntoView({ behavior: 'smooth' });
                              textareaRef.current?.focus();
                            }}
                            className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-blue-600 hover:bg-blue-700 text-white font-semibold text-xs rounded-lg shadow-2xs transition-colors cursor-pointer"
                          >
                            <Plus className="w-3.5 h-3.5" />
                            <span>Vai al riquadro Incolla (Ctrl+V)</span>
                          </button>
                          <button
                            type="button"
                            onClick={handleAddEmptyRow}
                            className="inline-flex items-center gap-1 px-3 py-1.5 bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 font-medium text-xs rounded-lg transition-colors cursor-pointer shadow-2xs"
                          >
                            <Plus className="w-3.5 h-3.5 text-blue-600" />
                            <span>Aggiungi riga</span>
                          </button>
                        </div>
                      </td>
                    </tr>
                  ) : (
                    participants.map((p, idx) => {
                      const isSelected = idx === previewIndex;
                      const decoded = decodeCodiceFiscale(p.codiceFiscale);
                      const validation = validateCodiceFiscale(p.codiceFiscale);

                      return (
                        <tr
                          key={p.id}
                          onClick={() => setPreviewIndex(idx)}
                          className={`transition-colors cursor-pointer group ${
                            isSelected
                              ? 'bg-blue-50/70'
                              : idx % 2 === 0
                              ? 'bg-white hover:bg-slate-50/90'
                              : 'bg-slate-50/40 hover:bg-slate-50'
                          }`}
                        >
                          <td
                            className={`px-2 py-2 text-center font-mono text-[11px] border-r border-slate-200/70 select-none ${
                              isSelected
                                ? 'text-blue-700 font-bold border-l-2 border-l-blue-600 bg-blue-100/50'
                                : 'text-slate-400 group-hover:text-slate-600'
                            }`}
                          >
                            {idx + 1}
                          </td>

                          <td className="p-1 border-r border-slate-200/70">
                            <input
                              type="text"
                              value={p.cognome}
                              onChange={(e) => handleCellChange(p.id, 'cognome', e.target.value)}
                              onPaste={(e) => handleCellPaste(e, idx, 'cognome')}
                              placeholder="Cognome"
                              className="w-full px-2 py-1 text-xs font-semibold text-slate-900 bg-transparent rounded border border-transparent hover:border-slate-200 focus:bg-white focus:border-blue-500 focus:ring-1 focus:ring-blue-500 focus:outline-none transition-all truncate"
                            />
                          </td>

                          <td className="p-1 border-r border-slate-200/70">
                            <input
                              type="text"
                              value={p.nome}
                              onChange={(e) => handleCellChange(p.id, 'nome', e.target.value)}
                              onPaste={(e) => handleCellPaste(e, idx, 'nome')}
                              placeholder="Nome"
                              className="w-full px-2 py-1 text-xs text-slate-800 bg-transparent rounded border border-transparent hover:border-slate-200 focus:bg-white focus:border-blue-500 focus:ring-1 focus:ring-blue-500 focus:outline-none transition-all truncate"
                            />
                          </td>

                          <td className="p-1 border-r border-slate-200/70">
                            <div className="flex items-center gap-1.5">
                              <input
                                type="text"
                                value={p.codiceFiscale}
                                maxLength={16}
                                onChange={(e) => handleCellChange(p.id, 'codiceFiscale', e.target.value)}
                                onPaste={(e) => handleCellPaste(e, idx, 'codiceFiscale')}
                                placeholder="Codice Fiscale"
                                className="w-full px-2 py-1 text-xs font-mono uppercase tracking-wider text-slate-900 bg-transparent rounded border border-transparent hover:border-slate-200 focus:bg-white focus:border-blue-500 focus:ring-1 focus:ring-blue-500 focus:outline-none transition-all"
                              />
                              {p.codiceFiscale.trim().length > 0 && (
                                validation.isValid ? (
                                  <span
                                    className="text-[10px] text-emerald-800 bg-emerald-100/90 border border-emerald-300 px-1.5 py-0.2 rounded font-mono font-medium shrink-0 cursor-help"
                                    title={`Nato/a il ${decoded.dataNascita || ''} a ${decoded.luogoCompleto || ''}`}
                                  >
                                    {decoded.provincia || 'OK'}
                                  </span>
                                ) : (
                                  <span
                                    className="text-[10px] text-amber-700 bg-amber-100 border border-amber-300 px-1 py-0.2 rounded font-mono shrink-0 cursor-help"
                                    title="Codice Fiscale non standard o incompleto"
                                  >
                                    CF?
                                  </span>
                                )
                              )}
                            </div>
                          </td>

                          <td className="p-1 border-r border-slate-200/70">
                            <input
                              type="text"
                              value={p.dataFineCorso}
                              onChange={(e) => handleCellChange(p.id, 'dataFineCorso', e.target.value)}
                              onPaste={(e) => handleCellPaste(e, idx, 'dataFineCorso')}
                              onBlur={(e) => {
                                const norm = normalizeItalianDate(e.target.value);
                                if (norm && norm !== e.target.value) {
                                  handleCellChange(p.id, 'dataFineCorso', norm);
                                }
                              }}
                              placeholder="17/08/2026"
                              className="w-full px-2 py-1 text-xs font-mono text-center text-slate-800 bg-transparent rounded border border-transparent hover:border-slate-200 focus:bg-white focus:border-blue-500 focus:ring-1 focus:ring-blue-500 focus:outline-none transition-all"
                            />
                          </td>

                          <td
                            className="px-1 text-center"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <button
                              type="button"
                              onClick={() => handleRemoveRow(p.id)}
                              className="p-1 text-slate-300 hover:text-rose-600 rounded hover:bg-rose-50 transition-colors cursor-pointer"
                              title="Elimina questa riga"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        {/* COLONNA DESTRA (lg:col-span-5): ANTEPRIMA DOCUMENTO WORD */}
        <div className="lg:col-span-5 sticky top-14">
          <div className="bg-white rounded-xl border border-slate-200 shadow-2xs overflow-hidden">
            {/* Barra di Navigazione Anteprima */}
            <div className="px-4 py-2.5 bg-slate-900 text-white flex items-center justify-between gap-2">
              <div className="flex items-center gap-2.5 min-w-0">
                <div className="w-6 h-6 rounded-md bg-blue-500/20 text-blue-400 flex items-center justify-center shrink-0 border border-blue-500/30">
                  <FileText className="w-3.5 h-3.5" />
                </div>
                <div className="min-w-0">
                  <span className="text-xs font-bold block leading-tight text-slate-100">
                    Anteprima Documento
                  </span>
                  <span className="text-[11px] text-slate-300 truncate block">
                    {participants.length > 0 && currentParticipant ? (
                      <span className="text-blue-300 font-semibold">
                        {currentParticipant.cognome} {currentParticipant.nome}
                      </span>
                    ) : (
                      'Nessun partecipante'
                    )}
                  </span>
                </div>
              </div>

              {/* Paginatore Allievi */}
              <div className="flex items-center gap-2 shrink-0">
                <div className="flex items-center bg-slate-800 rounded-lg p-0.5 border border-slate-700">
                  <button
                    type="button"
                    onClick={goToPrevious}
                    disabled={previewIndex <= 0 || participants.length <= 1}
                    className="p-1 text-slate-300 hover:text-white disabled:text-slate-600 disabled:cursor-not-allowed rounded hover:bg-slate-700 transition-colors cursor-pointer"
                    title="Partecipante precedente"
                  >
                    <ChevronLeft className="w-4 h-4" />
                  </button>
                  <span className="text-[11px] font-mono px-2 text-slate-200 font-medium">
                    {participants.length > 0 ? `${previewIndex + 1} / ${participants.length}` : '0 / 0'}
                  </span>
                  <button
                    type="button"
                    onClick={goToNext}
                    disabled={previewIndex >= participants.length - 1 || participants.length <= 1}
                    className="p-1 text-slate-300 hover:text-white disabled:text-slate-600 disabled:cursor-not-allowed rounded hover:bg-slate-700 transition-colors cursor-pointer"
                    title="Partecipante successivo"
                  >
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              </div>
            </div>

            {/* Foglio Renderizzato */}
            <div className="p-4 sm:p-5 bg-slate-100 max-h-[720px] overflow-y-auto">
              {currentParticipant && previewParagraphs.length > 0 ? (
                <div className="bg-white p-6 sm:p-8 rounded-sm shadow-md border border-slate-300/80 text-[11px] leading-relaxed text-slate-900 font-sans min-h-[500px] flex flex-col justify-between">
                  <div className="space-y-3.5">
                    {previewParagraphs.map((para, pIdx) => {
                      const alignClass =
                        para.align === 'center'
                          ? 'text-center'
                          : para.align === 'right'
                          ? 'text-right'
                          : para.align === 'both'
                          ? 'text-justify'
                          : 'text-left';

                      const isHeaderTitle = pIdx === 0 && para.align === 'center';
                      const isHeaderSubtitle = pIdx === 1 && para.align === 'center';
                      const isDichiara = para.runs.some((r) => r.text.trim() === 'DICHIARA');
                      const isSignature = para.align === 'right';

                      const spacingClass = isHeaderTitle
                        ? 'mb-0.5'
                        : isHeaderSubtitle
                        ? 'mt-0 mb-4'
                        : isDichiara
                        ? 'my-4 text-xs tracking-wider'
                        : isSignature
                        ? 'my-0.5'
                        : '';

                      return (
                        <p key={pIdx} className={`${alignClass} ${spacingClass} leading-relaxed`}>
                          {para.runs.map((run, rIdx) => {
                            if (run.isBold && run.isItalic) {
                              return (
                                <strong key={rIdx} className="font-bold italic text-slate-950 font-sans">
                                  {run.text}
                                </strong>
                              );
                            }
                            if (run.isBold) {
                              return (
                                <strong
                                  key={rIdx}
                                  className={`font-bold text-slate-950 font-sans ${
                                    isHeaderTitle ? 'text-xs tracking-wide' : ''
                                  }`}
                                >
                                  {run.text}
                                </strong>
                              );
                            }
                            if (run.isItalic) {
                              return (
                                <em key={rIdx} className="italic text-slate-700">
                                  {run.text}
                                </em>
                              );
                            }
                            return (
                              <span key={rIdx} className="text-slate-800 font-sans">
                                {run.text}
                              </span>
                            );
                          })}
                        </p>
                      );
                    })}
                  </div>
                </div>
              ) : (
                <div className="p-12 text-center text-slate-400 bg-white rounded-lg border border-slate-200">
                  <p className="text-xs">Nessun dato da mostrare nell&apos;anteprima.</p>
                </div>
              )}
            </div>

            {/* Barra inferiore */}
            <div className="px-4 py-2 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-[11px] text-slate-500">
              <div className="flex items-center gap-1.5">
                <Check className="w-3.5 h-3.5 text-emerald-600" />
                <span>Anteprima generata dal motore Word</span>
              </div>
              {currentParticipant && (
                <span className="font-mono text-slate-700 font-semibold">
                  {currentParticipant.dataFineCorso || DEFAULT_DATA_FINE_CORSO}
                </span>
              )}
            </div>
          </div>
        </div>
      </div>

      {/* Modale Personalizza Modello FAD */}
      {showTemplateModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4 animate-in fade-in duration-150">
          <div className="bg-white rounded-xl max-w-3xl w-full shadow-2xl border border-slate-200 overflow-hidden flex flex-col max-h-[92vh] animate-in zoom-in-95 duration-150">
            <div className="px-5 py-3.5 bg-slate-900 text-white flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <div className="w-8 h-8 rounded-lg bg-blue-500/20 text-blue-400 border border-blue-500/30 flex items-center justify-center shrink-0">
                  <SlidersHorizontal className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="text-sm font-bold text-white leading-tight">
                    Personalizzazione Modello FAD
                  </h3>
                  <p className="text-[11px] text-slate-300">
                    Configura il modello nativo per le dichiarazioni sostitutive
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowTemplateModal(false)}
                className="text-slate-400 hover:text-white p-1 rounded-lg hover:bg-slate-800 transition-colors cursor-pointer"
                title="Chiudi"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 sm:p-5 space-y-3.5 overflow-y-auto flex-1 text-xs">
              <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50/50 space-y-2.5">
                <span className="font-bold text-[11px] text-slate-800 uppercase tracking-wider flex items-center gap-1.5">
                  <FileText className="w-3.5 h-3.5 text-blue-600" />
                  Intestazione Documento & Riferimento Normativo
                </span>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Titolo Superiore (in grassetto)
                    </label>
                    <input
                      type="text"
                      value={editingConfig.titoloDocumento}
                      onChange={(e) => setEditingConfig({ ...editingConfig, titoloDocumento: e.target.value })}
                      placeholder="DICHIARAZIONE SOSTITUTIVA DI CERTIFICAZIONE"
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs font-bold text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Riferimento Normativo
                    </label>
                    <input
                      type="text"
                      value={editingConfig.sottotitoloDocumento}
                      onChange={(e) => setEditingConfig({ ...editingConfig, sottotitoloDocumento: e.target.value })}
                      placeholder="(art. 46 del D.P.R. 28/12/2000 n. 445)"
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs font-bold text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                    />
                  </div>
                </div>
              </div>

              <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50/50 space-y-2.5">
                <span className="font-bold text-[11px] text-slate-800 uppercase tracking-wider flex items-center gap-1.5">
                  <BookOpen className="w-3.5 h-3.5 text-blue-600" />
                  Dettagli Corso Formativo
                </span>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  <div className="sm:col-span-2">
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Titolo del Corso
                    </label>
                    <input
                      type="text"
                      value={editingConfig.titoloCorso}
                      onChange={(e) => setEditingConfig({ ...editingConfig, titoloCorso: e.target.value })}
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs font-bold text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Durata Ore
                    </label>
                    <input
                      type="text"
                      value={editingConfig.durataOre}
                      onChange={(e) => setEditingConfig({ ...editingConfig, durataOre: e.target.value })}
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                    />
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Codice Identificativo Corso
                    </label>
                    <input
                      type="text"
                      value={editingConfig.codiceCorso}
                      onChange={(e) => setEditingConfig({ ...editingConfig, codiceCorso: e.target.value })}
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs font-mono font-bold text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                    />
                  </div>
                  <div>
                    <div className="flex items-center justify-between mb-1 gap-2">
                      <label className="block text-[11px] font-semibold text-slate-700">
                        Luogo di Firma
                      </label>
                      <label className="inline-flex items-center gap-1.5 text-[11px] font-medium text-slate-600 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={editingConfig.includeLuogo !== false}
                          onChange={(e) =>
                            setEditingConfig({
                              ...editingConfig,
                              includeLuogo: e.target.checked,
                              luogoCorso: e.target.checked
                                ? editingConfig.luogoCorso || 'Peschiera Borromeo'
                                : editingConfig.luogoCorso,
                            })
                          }
                          className="w-3.5 h-3.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer accent-blue-600"
                        />
                        <span>Includi luogo</span>
                      </label>
                    </div>
                    <input
                      type="text"
                      disabled={editingConfig.includeLuogo === false}
                      value={editingConfig.luogoCorso}
                      onChange={(e) => setEditingConfig({ ...editingConfig, luogoCorso: e.target.value })}
                      placeholder="Peschiera Borromeo"
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs disabled:bg-slate-100 disabled:text-slate-400"
                    />
                  </div>
                </div>
              </div>

              <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50/50 space-y-2.5">
                <span className="font-bold text-[11px] text-slate-800 uppercase tracking-wider flex items-center gap-1.5">
                  <Table className="w-3.5 h-3.5 text-blue-600" />
                  Piano Formativo Aziendale & Bando
                </span>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Piano Formativo / Azienda
                    </label>
                    <input
                      type="text"
                      value={editingConfig.pianoAziendale}
                      onChange={(e) => setEditingConfig({ ...editingConfig, pianoAziendale: e.target.value })}
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs font-bold text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                      Bando / Finanziamento / Anno
                    </label>
                    <input
                      type="text"
                      value={editingConfig.bandoAnno}
                      onChange={(e) => setEditingConfig({ ...editingConfig, bandoAnno: e.target.value })}
                      className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                    />
                  </div>
                </div>
              </div>

              <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50/50 space-y-2.5">
                <span className="font-bold text-[11px] text-slate-800 uppercase tracking-wider flex items-center gap-1.5">
                  <Edit3 className="w-3.5 h-3.5 text-blue-600" />
                  Oggetto della Dichiarazione & Nota a piè pagina
                </span>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Attività Svolta (dopo &quot;DICHIARA&quot;)
                  </label>
                  <textarea
                    rows={2}
                    value={editingConfig.testoAttivita}
                    onChange={(e) => setEditingConfig({ ...editingConfig, testoAttivita: e.target.value })}
                    className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 resize-none leading-relaxed shadow-2xs"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                    Dicitura Allegato a fondo pagina
                  </label>
                  <input
                    type="text"
                    value={editingConfig.notaAllegato}
                    onChange={(e) => setEditingConfig({ ...editingConfig, notaAllegato: e.target.value })}
                    className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 shadow-2xs"
                  />
                </div>
              </div>
            </div>

            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-between gap-3 flex-wrap">
              <button
                type="button"
                onClick={handleResetToPresetDefault}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs text-slate-600 hover:text-slate-900 rounded-lg hover:bg-slate-200/70 transition-colors cursor-pointer"
              >
                <RotateCcw className="w-3.5 h-3.5 text-slate-500" />
                <span>Ripristina Default</span>
              </button>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowTemplateModal(false)}
                  className="px-3.5 py-1.5 text-xs font-semibold text-slate-600 hover:text-slate-800 rounded-lg transition-colors cursor-pointer"
                >
                  Annulla
                </button>
                <button
                  type="button"
                  onClick={handleSaveTemplateConfig}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 bg-blue-600 hover:bg-blue-700 text-white font-bold text-xs rounded-lg shadow-2xs transition-colors cursor-pointer"
                >
                  <Check className="w-4 h-4" />
                  <span>Salva e Applica</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
