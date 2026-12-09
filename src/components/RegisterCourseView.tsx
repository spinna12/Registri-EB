/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useRef, useEffect } from 'react';
import {
  FileText,
  Download,
  RotateCcw,
  Plus,
  Trash2,
  Calendar,
  Users,
  CheckCircle2,
  BookOpen,
  ChevronLeft,
  ChevronRight,
  Check,
  Layers,
  Building2,
} from 'lucide-react';
import {
  RegisterCourseData,
  DEFAULT_REGISTER_DATA,
  RegisterSession,
  RegisterParticipant,
  parseRegisterExcelClipboard,
  parseDocentiList,
  enrichClipboardTextWithHtmlLinks,
  calculatePeriodo,
  determineFascia,
  isCodiceFiscale,
} from '../utils/registerExcelParser';
import { generateRegisterDocx } from '../utils/registerDocxEngine';
import { downloadBlobAsFile } from '../utils/docxEngine';
import {
  CompanyOption,
  findCompanyByName,
  findCompanyByPlanCode,
  getStoredItem,
  setStoredItem,
} from '../utils/companies';

interface RegisterCourseViewProps {
  selectedCompany: CompanyOption;
  companyApplyVersion: number;
  onCompanyDetected?: (company: CompanyOption) => void;
}

export function RegisterCourseView({
  selectedCompany,
  companyApplyVersion,
  onCompanyDetected,
}: RegisterCourseViewProps) {
  const [data, setData] = useState<RegisterCourseData>(() => {
    const saved = getStoredItem<RegisterCourseData>('registro_data', DEFAULT_REGISTER_DATA);
    return {
      ...saved,
      aziendaNome: selectedCompany.name,
      codicePianoFormativo: `ID: ${selectedCompany.planCode}`,
    };
  });
  const [activePreviewPage, setActivePreviewPage] = useState<number>(1);
  const [pasteText, setPasteText] = useState<string>('');
  const [isGenerating, setIsGenerating] = useState<boolean>(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [confirmReset, setConfirmReset] = useState<boolean>(false);
  const [activeFormTab, setActiveFormTab] = useState<'percorso' | 'sessioni' | 'allievi' | 'tutto'>('percorso');
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const toastTimerRef = useRef<number | null>(null);

  // Salva automaticamente le modifiche in localStorage
  useEffect(() => {
    setStoredItem('registro_data', data);
  }, [data]);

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

  const N = data.sessioni.length;
  const totalPages = 5 + N;
  const firstSessionPage = 4;
  const lastSessionPage = 3 + N;

  useEffect(() => {
    setActivePreviewPage((prev) => Math.min(prev, totalPages));
  }, [totalPages]);

  // Gestione dell'incolla blocco Excel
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

    if (sessCount === 0 && partCount === 0 && !hasTitle && !hasCode && !parsed.docente && !parsed.indirizzoSede) {
      showToast('Nessun dato riconosciuto nel testo incollato. Assicurati di copiare le celle da Excel.');
      setPasteText(textToParse);
      return;
    }

    // Riconoscimento automatico azienda e ID dal catalogo se presenti nei dati incollati
    const matchedCompany =
      findCompanyByName(parsed.aziendaNome) ||
      findCompanyByPlanCode(parsed.codicePianoFormativo);
    if (matchedCompany && onCompanyDetected) {
      onCompanyDetected(matchedCompany);
    }

    setData((prev) => ({
      ...prev,
      ...parsed,
      titoloCorso: parsed.titoloCorso || prev.titoloCorso,
      codiceCorso: parsed.codiceCorso || prev.codiceCorso,
      indirizzoSede: parsed.indirizzoSede || prev.indirizzoSede,
      aziendaNome: matchedCompany ? matchedCompany.name : parsed.aziendaNome || prev.aziendaNome,
      codicePianoFormativo: matchedCompany
        ? `ID: ${matchedCompany.planCode}`
        : parsed.codicePianoFormativo || prev.codicePianoFormativo,
      docente: parsed.docente || prev.docente,
      modalitaFormativa: parsed.modalitaFormativa || prev.modalitaFormativa,
      oreTotali: parsed.oreTotali || prev.oreTotali,
      periodo: parsed.periodo || prev.periodo,
      sessioni: parsed.sessioni || prev.sessioni,
      partecipanti: parsed.partecipanti || prev.partecipanti,
    }));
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
      // Se l'utente sta digitando in un altro input del form (es. titolo, codice, date manuali), non intercettiamo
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

  // Scarica il file Word ufficiale
  const handleDownloadWord = async () => {
    try {
      setIsGenerating(true);
      const blob = await generateRegisterDocx(data);
      const cleanTitle = (data.codiceCorso || 'Corso').replace(/[^a-zA-Z0-9_-]/g, '_');
      const filename = `Registro_Presenze_${cleanTitle}.docx`;
      downloadBlobAsFile(blob, filename);
      showToast(`Registro scaricato: ${filename}`);
    } catch (err: unknown) {
      console.error(err);
      showToast('Errore durante la generazione del documento Word.');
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
      modalitaFormativa: 'PRESENZA',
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
    setActivePreviewPage(1);
    setActiveFormTab('percorso');
    showToast('Nuovo corso avviato: pronto per incollare da Excel.');
  };

  // Aggiungi una nuova sessione
  const handleAddSession = () => {
    const last = data.sessioni[data.sessioni.length - 1];
    const newSess: RegisterSession = {
      id: `sess-${Date.now()}`,
      data: last?.data || '11/07/2026',
      ore: 4,
      orario: '09:00-13:00',
      fascia: 'MATTINO',
      docente: data.docente,
    };
    const updated = [...data.sessioni, newSess];
    setData({
      ...data,
      sessioni: updated,
      oreTotali: updated.reduce((acc, s) => acc + s.ore, 0),
      periodo: calculatePeriodo(updated),
    });
  };

  // Rimuovi sessione
  const handleRemoveSession = (id: string) => {
    const updated = data.sessioni.filter((s) => s.id !== id);
    setData({
      ...data,
      sessioni: updated,
      oreTotali: updated.reduce((acc, s) => acc + s.ore, 0),
      periodo: calculatePeriodo(updated),
    });
  };

  // Aggiungi partecipante
  const handleAddParticipant = () => {
    const newP: RegisterParticipant = {
      id: `all-${Date.now()}`,
      cognome: '',
      nome: '',
      codiceFiscale: '',
    };
    setData({ ...data, partecipanti: [...data.partecipanti, newP] });
  };

  // Rimuovi partecipante
  const handleRemoveParticipant = (id: string) => {
    setData({
      ...data,
      partecipanti: data.partecipanti.filter((p) => p.id !== id),
    });
  };

  // Rendering del contenuto anteprima in base alla pagina selezionata (1:1 con il file Word scaricabile e le Desiderate)
  const renderPagePreviewContent = () => {
    if (activePreviewPage === 1) {
      // PAGINA 1: COPERTINA (Header 1 Ebilog + Bando su 2 righe, Box doppio, Dati Corso alto, Divisore centrale 68%, Footer 1 Anita)
      return (
        <div className="text-slate-900 font-sans flex flex-col justify-between h-full min-h-[960px]">
          <div>
            {/* Header 1 (Word header1.xml: Logo Ebilog a sinistra, Bando su 2 righe a destra) */}
            <div className="flex items-center justify-between pb-3 border-b border-slate-200">
              <img src="/assets/ebilog_logo.png" alt="Ebilog" className="h-8 object-contain" />
              <div className="text-right text-[10px] font-bold text-slate-600 max-w-xs leading-tight">
                <div>BANDO PER LA FORMAZIONE DEI LAVORATORI</div>
                <div>DELLE AZIENDE ADERENTI 2026</div>
              </div>
            </div>

            {/* Logo Anita Business centrato */}
            <div className="text-center pt-5 pb-2">
              <img src="/assets/anita_logo.png" alt="Anita Business" className="h-10 mx-auto object-contain" />
            </div>

            {/* Box con bordo doppio REGISTRO PRESENZE ALLIEVI */}
            <div className="border-4 border-double border-slate-900 p-2.5 text-center my-4">
              <h2 className="text-[15px] sm:text-[16px] font-bold tracking-wider uppercase">
                REGISTRO PRESENZE ALLIEVI
              </h2>
            </div>

            {/* Intestazione Piano Formativo e Azienda in rosso */}
            <div className="text-center space-y-1.5 my-4">
              <p className="text-xs font-bold uppercase tracking-wider text-slate-800">PIANO FORMATIVO AZIENDALE</p>
              <p className="text-base font-black text-rose-600 uppercase tracking-tight">{data.aziendaNome}</p>
              <p className="text-xs font-black text-rose-600">
                CODICE PIANO FORMATIVO: {data.codicePianoFormativo ? data.codicePianoFormativo.replace(/:\s*/g, ': ') : 'ID: 1.072'}
              </p>
            </div>

            {/* Linea orizzontale parziale centrata (~68% larghezza come in Desiderata 1) */}
            <div className="w-[68%] mx-auto border-t-2 border-slate-900 my-4" />

            {/* Box Dati Corso con altezza proporzionata a Desiderata 1 */}
            <div className="border border-slate-900 p-4 text-[11px] font-sans space-y-2.5 pb-10 min-h-[200px]">
              <div>
                <span className="text-slate-700">CODICE IDENTIFICATIVO AZIONE FORMATIVA: </span>
                <strong className="text-slate-950 font-bold">{data.codiceCorso}</strong>
              </div>
              <div>
                <span className="text-slate-700">TITOLO AZIONE FORMATIVA: </span>
                <strong className="text-slate-950 font-bold">{data.titoloCorso}</strong>
              </div>
              <div>
                <span className="text-slate-700">PERIODO: </span>
                <strong className="text-slate-950 font-bold">{data.periodo}</strong>
              </div>
              <div>
                <span className="text-slate-700">SEDE DI SVOLGIMENTO DEL CORSO: </span>
                <strong className="text-slate-950 font-bold whitespace-pre-line">{data.indirizzoSede}</strong>
              </div>
              <div>
                <span className="text-slate-700">NUMERO DI ORE PREVISTE PER LA FORMAZIONE: </span>
                <strong className="text-slate-950 font-bold">{data.oreTotali}</strong>
              </div>
            </div>

            {/* Dicitura numero pagine (font regolare, non in grassetto come in Desiderata 1) */}
            <div className="text-center pt-8">
              <p className="text-xs sm:text-[13px] font-normal text-slate-900">
                Il presente registro è composto di n° <span className="underline font-normal">{totalPages}</span> pagine, numerate dalla n° <span className="underline font-normal">{firstSessionPage}</span> alla n° <span className="underline font-normal">{lastSessionPage}</span>
              </p>
            </div>
          </div>

          {/* Footer 1 (Word footer1.xml: dati societari ufficiali Anita Business a 8pt corsivo grigio) */}
          <div className="pt-8 text-center text-[8px] text-slate-500 italic leading-snug space-y-0.5 border-t border-slate-200">
            <div>ANITA BUSINESS Srl Unipersonale - Società ad unico socio soggetta ad attività di direzione e coordinamento di ANITA</div>
            <div>Sede Legale: Via Oglio, 9 - 00198 ROMA • Tel. 06 8550263 • info@anitabusiness.it</div>
            <div>Sede Operativa: Viale Gino Cervi, 14 int.1/B - 00139 ROMA • Tel. 06 24304662</div>
            <div>P.I. 00865321004 - Numero REA RM 424003 - Codice Fiscale 00291860336 e n. iscr.ne Registro Imprese • Capitale Sociale euro 119.000,00 interamente versato</div>
          </div>
        </div>
      );
    }

    if (activePreviewPage === 2) {
      const docentiList = parseDocentiList(data.docente || '');
      const docentiRows = docentiList.length > 0 ? docentiList : [''];
      const emptyFillerCount = Math.max(12, 20 - Math.max(0, docentiRows.length - 1));

      // PAGINA 2: DOCENTI (Word header2.xml: Logo Anita centrato, 4+ ruoli + righe vuote, nomi centrati)
      return (
        <div className="space-y-4 text-slate-900 font-sans">
          <div className="text-center pt-1 pb-1">
            <img src="/assets/anita_logo.png" alt="Anita Business" className="h-8 mx-auto object-contain" />
          </div>

          <div className="border border-slate-900 py-2 px-3 text-center font-bold text-[11px] uppercase bg-slate-50">
            ELENCO DEI DOCENTI O DI ALTRE FIGURE PRESENTI NELL’INTERVENTO FORMATIVO
          </div>

          <table className="w-full table-fixed border-collapse border border-slate-900 text-[10.5px]">
            <colgroup>
              <col className="w-[24%]" />
              <col className="w-[28%]" />
              <col className="w-[24%]" />
              <col className="w-[24%]" />
            </colgroup>
            <thead>
              <tr className="bg-slate-100 border-b border-slate-900 text-center font-bold">
                <th className="border-r border-slate-900 px-3 py-1.5">INCARICO</th>
                <th className="border-r border-slate-900 px-3 py-1.5">COGNOME</th>
                <th className="border-r border-slate-900 px-3 py-1.5">NOME</th>
                <th className="px-3 py-1.5">FIRMA</th>
              </tr>
            </thead>
            <tbody>
              {docentiRows.map((docName, idx) => {
                const nameParts = docName.split(/\s+/).filter(Boolean);
                const docCognome = nameParts[0] || docName;
                const docNome = nameParts.slice(1).join(' ');
                return (
                  <tr key={`doc-${idx}`} className="border-b border-slate-300 h-7">
                    <td className="border-r border-slate-900 px-3 py-1 italic font-normal text-slate-800">DOCENTE</td>
                    <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{docCognome}</td>
                    <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{docNome}</td>
                    <td className="px-3 py-1"></td>
                  </tr>
                );
              })}
              <tr className="border-b border-slate-300 h-7">
                <td className="border-r border-slate-900 px-3 py-1 italic font-normal text-slate-800">TUTOR</td>
                <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{data.tutor ? data.tutor.split(' ')[0] : ''}</td>
                <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{data.tutor ? data.tutor.split(' ').slice(1).join(' ') : ''}</td>
                <td className="px-3 py-1"></td>
              </tr>
              <tr className="border-b border-slate-300 h-7">
                <td className="border-r border-slate-900 px-3 py-1 italic font-normal text-slate-800">COORDINATORE</td>
                <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{data.coordinatore.split(' ')[0] || 'OLIVIERI'}</td>
                <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{data.coordinatore.split(' ').slice(1).join(' ') || 'CONSUELO'}</td>
                <td className="px-3 py-1"></td>
              </tr>
              <tr className="border-b border-slate-300 h-7">
                <td className="border-r border-slate-900 px-3 py-1 italic font-normal text-slate-800">RESP.LE PROGETTO</td>
                <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{data.responsabileProgetto.split(' ').slice(0, -1).join(' ') || 'MELISE FRIGO'}</td>
                <td className="border-r border-slate-900 px-3 py-1 text-center font-normal">{data.responsabileProgetto.split(' ').slice(-1).join(' ') || 'PAOLA'}</td>
                <td className="px-3 py-1"></td>
              </tr>
              {Array.from({ length: emptyFillerCount }).map((_, i) => (
                <tr key={i} className="border-b border-slate-200 h-6">
                  <td className="border-r border-slate-900"></td>
                  <td className="border-r border-slate-900"></td>
                  <td className="border-r border-slate-900"></td>
                  <td></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
    }

    if (activePreviewPage === 3) {
      // PAGINA 3: ALLIEVI (Word header2.xml: Logo Anita, 30 righe partecipanti, celle centrate, Note box alto con dicitura esterna sotto)
      return (
        <div className="space-y-3 text-slate-900 font-sans">
          <div className="text-center pt-1 pb-1">
            <img src="/assets/anita_logo.png" alt="Anita Business" className="h-8 mx-auto object-contain" />
          </div>

          <div className="border border-slate-900 py-2 px-3 text-center font-bold text-[11px] uppercase bg-slate-50">
            ELENCO NUMERATO DEGLI ALLIEVI
          </div>

          <table className="w-full table-fixed border-collapse border border-slate-900 text-[10px]">
            <colgroup>
              <col className="w-[7%]" />
              <col className="w-[33%]" />
              <col className="w-[28%]" />
              <col className="w-[32%]" />
            </colgroup>
            <thead>
              <tr className="bg-slate-100 border-b border-slate-900 text-center font-bold">
                <th className="border-r border-slate-900 px-2 py-1">N.</th>
                <th className="border-r border-slate-900 px-3 py-1">COGNOME</th>
                <th className="border-r border-slate-900 px-3 py-1">NOME</th>
                <th className="px-3 py-1">CODICE FISCALE</th>
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: 30 }).map((_, i) => {
                const p = data.partecipanti[i];
                return (
                  <tr key={i} className="border-b border-slate-200 h-[19px]">
                    <td className="border-r border-slate-900 px-2 py-0.5 text-center font-bold text-[10.5px] text-slate-900">{i + 1}</td>
                    <td className="border-r border-slate-900 px-2 py-0.5 text-center font-normal text-slate-900 truncate">{p?.cognome || ''}</td>
                    <td className="border-r border-slate-900 px-2 py-0.5 text-center font-normal text-slate-900 truncate">{p?.nome || ''}</td>
                    <td className="px-2 py-0.5 text-center font-mono text-slate-800 text-[9px]">{p?.codiceFiscale || ''}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>

          {/* Box Note alto e vuoto all'interno, dicitura sotto all'esterno come in Desiderata 3 */}
          <div>
            <div className="border border-slate-900 p-2 min-h-[50px]">
              <div className="font-bold text-[10px] text-slate-900">NOTE:</div>
            </div>
            <div className="text-[9px] text-slate-700 italic pt-1 pl-0.5">
              Specificare nelle note i possibili abbandoni dei corsisti e le eventuali sostituzioni
            </div>
          </div>
        </div>
      );
    }

    // PAGINE SESSIONI LEZIONI (da 4 a 3 + N)
    // Struttura 1:1 identica al file Word generato da registerDocxEngine e Desiderata 4:
    // Tabella a 6 colonne con bordo esterno doppio, caselle MATTINO/POMERIGGIO riquadrate, 25 righe partecipanti + didattica, 6 righe tutor/coordinatore, presenti/assenti e note
    if (activePreviewPage >= firstSessionPage && activePreviewPage <= lastSessionPage) {
      const sessIdx = activePreviewPage - firstSessionPage;
      const sess = data.sessioni[sessIdx] || data.sessioni[0];
      const isMattino = sess?.fascia === 'MATTINO';

      const startH = sess?.orario ? sess.orario.split('-')[0].trim() : '09:00';
      const endH = sess?.orario ? sess.orario.split('-')[1]?.trim() || '12:00' : '12:00';
      const formattedStart = startH.includes(':') ? (startH.split(':')[0].padStart(2, '0') + ':' + startH.split(':')[1]) : startH;
      const formattedEnd = endH.includes(':') ? (endH.split(':')[0].padStart(2, '0') + ':' + endH.split(':')[1]) : endH;

      const rightColProgrammaRows: Array<{ label?: string; bold?: string; italic?: string; empty?: boolean; isHours?: boolean; startH?: string; endH?: string }> = [
        { label: sess?.materia ? 'Materia: ' + sess.materia : 'Materia' },                                               // Row 1 (N° 1)
        { label: sess?.argomento ? 'Argomento: ' + sess.argomento : 'Argomento' },                                       // Row 2 (N° 2)
        { empty: true },                                                                                                // Row 3 (N° 3)
        { isHours: true, startH: formattedStart, endH: formattedEnd },                                                  // Row 4 (N° 4)
        { italic: 'Nominativo Docente ', bold: parseDocentiList(sess?.docente || data.docente || '').join(', ') }, // Row 5 (N° 5)
        { bold: 'Firma Docente' },                                                                                      // Row 6 (N° 6)
        { italic: 'Nominativo Codocente' },                                                                             // Row 7 (N° 7)
        { bold: 'Firma Codocente' },                                                                                    // Row 8 (N° 8)
        { label: 'Materia' },                                                                                           // Row 9 (N° 9)
        { label: 'Argomento' },                                                                                         // Row 10 (N° 10)
        { empty: true },                                                                                                // Row 11 (N° 11)
        { label: 'Dalle ore ............alle ore.............' },                                                       // Row 12 (N° 12)
        { italic: 'Nominativo Docente' },                                                                               // Row 13 (N° 13)
        { bold: 'Firma Docente' },                                                                                      // Row 14 (N° 14)
        { italic: 'Nominativo Codocente' },                                                                             // Row 15 (N° 15)
        { bold: 'Firma Codocente' },                                                                                    // Row 16 (N° 16)
        { label: 'Materia' },                                                                                           // Row 17 (N° 17)
        { label: 'Argomento' },                                                                                         // Row 18 (N° 18)
        { empty: true },                                                                                                // Row 19 (N° 19)
        { label: 'Dalle ore ............alle ore.............' },                                                       // Row 20 (N° 20)
        { italic: 'Nominativo Docente' },                                                                               // Row 21 (N° 21)
        { bold: 'Firma Docente' },                                                                                      // Row 22 (N° 22)
        { italic: 'Nominativo Codocente' },                                                                             // Row 23 (N° 23)
        { bold: 'Firma Codocente' },                                                                                    // Row 24 (N° 24)
        { empty: true },                                                                                                // Row 25 (N° 25)
      ];

      const rightColTutorRows: Array<{ label?: string; bold?: string; italic?: string; empty?: boolean }> = [
        { label: data.tutor ? 'Nominativo Tutor: ' + data.tutor : 'Nominativo Tutor' },
        { label: 'Dalle ore ............alle ore.............' },
        { bold: 'Firma Tutor' },
        { label: 'Coordinatore ', bold: data.coordinatore },
        { bold: 'Firma Coordinatore' },
        { empty: true },
      ];

      return (
        <div className="space-y-2 text-slate-900 font-sans">
          {/* Header 2 (Word header2.xml: Logo Anita centrato) */}
          <div className="text-center pt-1 pb-1">
            <img src="/assets/anita_logo.png" alt="Anita Business" className="h-8 mx-auto object-contain" />
          </div>

          {/* Numero pagina a destra con font regolare come Desiderata */}
          <div className="text-right font-normal text-[10.5px] text-slate-700 pb-1">
            Pag. n°: {activePreviewPage} di {lastSessionPage}
          </div>

          {/* Riga Data & Fascia con caselle quadrate identiche a Desiderata_d5f38521.png */}
          <div className="flex items-center justify-between font-bold text-[11px] pb-1">
            <div>Data <span className="font-bold text-slate-950">{sess?.data}</span></div>
            <div className="flex items-center gap-8">
              <div className="flex items-center gap-2">
                <span>MATTINO</span>
                <span className="w-4 h-4 border border-slate-900 flex items-center justify-center font-bold text-xs bg-white">
                  {isMattino ? 'X' : ''}
                </span>
              </div>
              <div className="flex items-center gap-2">
                <span>POMERIGGIO</span>
                <span className="w-4 h-4 border border-slate-900 flex items-center justify-center font-bold text-xs bg-white">
                  {!isMattino ? 'X' : ''}
                </span>
              </div>
            </div>
          </div>

          {/* Unica tabella a 6 colonne con bordo esterno doppio, identica al Word e a Desiderata */}
          <table className="w-full table-fixed border-collapse border-4 border-double border-slate-900 text-[9.5px]">
            <colgroup>
              <col className="w-[4.5%]" />
              <col className="w-[22%]" />
              <col className="w-[17%]" />
              <col className="w-[14%]" />
              <col className="w-[14%]" />
              <col className="w-[28.5%]" />
            </colgroup>
            <thead>
              {/* Riga 1 Header: N° (rowSpan 2) | PARTECIPANTI (colSpan 4) | Programma svolto */}
              <tr className="bg-slate-100 border-b border-slate-900">
                <th rowSpan={2} className="border-r border-slate-900 py-1 text-center font-bold text-[10.5px]">
                  N°
                </th>
                <th colSpan={4} className="border-r border-slate-900 py-1 text-center font-bold text-[10.5px] uppercase tracking-wide">
                  PARTECIPANTI
                </th>
                <th className="py-1 text-center font-bold text-[10.5px]">
                  Programma svolto
                </th>
              </tr>
              {/* Riga 2 Sotto-header: Cognome | Nome | Firma Entrata | Firma Uscita | Nota */}
              <tr className="bg-slate-50 border-b border-slate-900 text-center font-bold text-[9.5px]">
                <th className="border-r border-slate-900 py-0.5">Cognome</th>
                <th className="border-r border-slate-900 py-0.5">Nome</th>
                <th className="border-r border-slate-900 py-0.5 text-[8.5px] whitespace-nowrap">Firma Entrata</th>
                <th className="border-r border-slate-900 py-0.5 text-[8.5px] whitespace-nowrap">Firma Uscita</th>
                <th className="py-0.5 italic text-slate-700 font-normal text-[8.5px]">(Evidenziare eventuali esercitazioni)</th>
              </tr>
            </thead>
            <tbody>
              {/* Righe 1..25 Partecipanti */}
              {Array.from({ length: 25 }).map((_, pIdx) => {
                const p = data.partecipanti[pIdx];
                const rightRow = rightColProgrammaRows[pIdx] || { empty: true };
                return (
                  <tr key={pIdx} className="border-b border-slate-300 h-[20px]">
                    <td className="border-r border-slate-900 text-center font-bold text-[10.5px] text-slate-900">
                      {pIdx + 1}
                    </td>
                    <td className="border-r border-slate-900 px-1.5 py-0.5 truncate text-[10px] font-normal text-slate-900">
                      {p?.cognome || ''}
                    </td>
                    <td className="border-r border-slate-900 px-1.5 py-0.5 truncate text-[10px] font-normal text-slate-900">
                      {p?.nome || ''}
                    </td>
                    <td className="border-r border-slate-900"></td>
                    <td className="border-r border-slate-900"></td>
                    <td className="px-1.5 py-0.5 text-[8.5px] leading-tight truncate">
                      {rightRow.empty ? (
                        <span>&nbsp;</span>
                      ) : rightRow.isHours ? (
                        <span>Dalle ore <strong className="font-bold text-slate-950">{rightRow.startH}</strong> alle ore <strong className="font-bold text-slate-950">{rightRow.endH}</strong></span>
                      ) : rightRow.bold && rightRow.italic ? (
                        <span><em className="italic">{rightRow.italic}</em> <strong className="font-bold text-slate-950">{rightRow.bold}</strong></span>
                      ) : rightRow.bold && rightRow.label ? (
                        <span>{rightRow.label}<strong className="font-bold text-slate-950">{rightRow.bold}</strong></span>
                      ) : rightRow.bold ? (
                        <strong className="font-bold text-slate-950">{rightRow.bold}</strong>
                      ) : rightRow.italic ? (
                        <em className="italic text-slate-700">{rightRow.italic}</em>
                      ) : (
                        <span>{rightRow.label}</span>
                      )}
                    </td>
                  </tr>
                );
              })}

              {/* Righe 26..31 Blocco Tutor/Coordinatore a destra e spazio unito a sinistra */}
              {rightColTutorRows.map((r, idx) => (
                <tr key={`tutor-${idx}`} className="border-b border-slate-300 h-[20px]">
                  {idx === 0 && (
                    <td colSpan={5} rowSpan={6} className="border-r border-slate-900 bg-white" />
                  )}
                  <td className="px-1.5 py-0.5 text-[8.5px] leading-tight truncate">
                    {r.empty ? (
                      <span>&nbsp;</span>
                    ) : r.bold && r.italic ? (
                      <span><em className="italic">{r.italic}</em> <strong className="font-bold text-slate-950">{r.bold}</strong></span>
                    ) : r.bold && r.label ? (
                      <span>{r.label}<strong className="font-bold text-slate-950">{r.bold}</strong></span>
                    ) : r.bold ? (
                      <strong className="font-bold text-slate-950">{r.bold}</strong>
                    ) : r.italic ? (
                      <em className="italic text-slate-700">{r.italic}</em>
                    ) : (
                      <span>{r.label}</span>
                    )}
                  </td>
                </tr>
              ))}

              {/* Riga 32 Presenti / Assenti */}
              <tr className="border-b border-slate-900 h-[24px]">
                <td colSpan={4} className="border-r border-slate-900 px-2 py-1 font-bold text-[10px]">
                  Presenti n°: ______
                </td>
                <td colSpan={2} className="px-2 py-1 font-bold text-[10px]">
                  Assenti n°: ______
                </td>
              </tr>

              {/* Riga 33 Note */}
              <tr className="h-[36px]">
                <td colSpan={6} className="px-2 py-1 align-top">
                  <div className="font-bold italic text-[9.5px] text-slate-900">NOTE:</div>
                  <div className="h-4"></div>
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      );
    }

    if (activePreviewPage === lastSessionPage + 1) {
      // PAGINA MATERIALI DIDATTICI (Word header2.xml: Logo Anita, Tabella materiali 4 righe, Tabella 25 allievi centrati come Desiderata 5)
      return (
        <div className="space-y-3 text-slate-900 font-sans">
          <div className="text-center pt-1 pb-1">
            <img src="/assets/anita_logo.png" alt="Anita Business" className="h-8 mx-auto object-contain" />
          </div>

          <div className="border border-slate-900 py-2 px-3 text-center font-bold text-[11px] uppercase bg-slate-50">
            MODULO DI CONSEGNA DI MATERIALI DIDATTICI
          </div>

          <div className="text-center font-bold underline text-[10.5px]">
            GLI ALLIEVI DEL CORSO DICHIARANO DI AVER RICEVUTO
          </div>

          <table className="w-full table-fixed border-collapse border border-slate-900 text-[10px] mb-2">
            <colgroup>
              <col className="w-[70%]" />
              <col className="w-[30%]" />
            </colgroup>
            <thead>
              <tr className="bg-slate-100 font-bold border-b border-slate-900 text-center">
                <th className="px-3 py-1 border-r border-slate-900">DESCRIZIONE</th>
                <th className="px-3 py-1">QUANTITÀ</th>
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: 4 }).map((_, i) => (
                <tr key={i} className="border-b border-slate-300 h-6">
                  <td className="border-r border-slate-900 px-3 py-1"></td>
                  <td className="px-3 py-1"></td>
                </tr>
              ))}
            </tbody>
          </table>

          <table className="w-full table-fixed border-collapse border border-slate-900 text-[10px]">
            <colgroup>
              <col className="w-[7%]" />
              <col className="w-[33%]" />
              <col className="w-[30%]" />
              <col className="w-[30%]" />
            </colgroup>
            <thead>
              <tr className="bg-slate-100 font-bold border-b border-slate-900 text-center">
                <th className="px-2 py-1 border-r border-slate-900">N.</th>
                <th className="px-3 py-1 border-r border-slate-900">COGNOME</th>
                <th className="px-3 py-1 border-r border-slate-900">NOME</th>
                <th className="px-3 py-1">FIRMA PER LA RICEVUTA</th>
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: 25 }).map((_, i) => {
                const p = data.partecipanti[i];
                return (
                  <tr key={i} className="border-b border-slate-200 h-[21px]">
                    <td className="px-2 py-0.5 text-center font-bold text-[11px] border-r border-slate-900 text-slate-900">{i + 1}</td>
                    <td className="px-2.5 py-0.5 text-center font-normal text-[10px] border-r border-slate-900 text-slate-900 truncate">{p?.cognome || ''}</td>
                    <td className="px-2.5 py-0.5 text-center font-normal text-[10px] border-r border-slate-900 text-slate-900 truncate">{p?.nome || ''}</td>
                    <td className="px-2.5 py-0.5"></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      );
    }

    // PAGINA PROCEDURE COMPILAZIONE (Word header2.xml: Logo Anita, Box Titolo, 11 punti numerati con interlinea rilassata)
    return (
      <div className="space-y-3.5 text-slate-900 font-sans leading-relaxed">
        <div className="text-center pt-1 pb-1">
          <img src="/assets/anita_logo.png" alt="Anita Business" className="h-8 mx-auto object-contain" />
        </div>

        <div className="border border-slate-900 py-2 px-3 text-center font-bold text-[11px] uppercase bg-slate-50">
          PROCEDURE PER LA COMPILAZIONE DEL “REGISTRO PRESENZE ALLIEVI”
        </div>

        <p className="font-bold text-[11px] text-slate-900">Il REGISTRO PRESENZE ALLIEVI deve:</p>
        <ol className="list-decimal pl-5 space-y-1.5 text-[10px] text-slate-800 leading-normal">
          <li>essere compilato in tutte le sue parti;</li>
          <li>trovarsi nell’aula in cui si svolge la formazione;</li>
          <li>essere sempre rilegato in tutte le sue parti, tanto da poter essere consultato sia nelle pagine che si riferiscono ai giorni di corso già realizzati sia a quelli che devono ancora essere svolti;</li>
          <li>contenere le firme degli allievi ed essere l’unico Registro riferito al corso di formazione finanziato con i contributi di cui al Bando per la Formazione dei lavoratori delle aziende aderenti 2026 di Ebilog, Ente Bilaterale del settore Trasporto Merci, Spedizione e Logistica;</li>
          <li>riportare i nomi degli allievi partecipanti nelle righe degli appositi elenchi, con il numero di riferimento sempre uguale in ogni pagina del registro e corrispondente a quello dell’“elenco numerato degli allievi”;</li>
          <li>contenere le firme degli allievi in entrata (prima dell’inizio della lezione) e quella in uscita (dopo la fine dell’ultima ora di corso). Gli allievi potranno consultare il Registro Didattico in qualsiasi momento;</li>
          <li>riportare su ogni pagina del “foglio firme presenze allievi” il giorno e gli orari riferiti ad ogni periodo continuativo di formazione svolta (un foglio per la mattina ed uno per il pomeriggio nel caso in cui vi sia un intervallo di almeno un’ora). Deve inoltre contenere gli argomenti trattati con l’orario di riferimento e la firma dei docenti, del tutor e del Responsabile del corso;</li>
          <li>indicare l’assenza degli allievi con la dicitura “ASSENTE” da apporre nello spazio riservato alla firma;</li>
          <li>riportare nella parte riservata alle note tutte le eventuali modifiche e/o segnalazioni su momenti del corso non programmati o prevedibili (sostituzione in corso di allievi, modifiche dell’articolazione didattica, sostituzione di docenti, ecc.);</li>
          <li>essere aggiornato quotidianamente dai docenti apponendo le loro firme e gli argomenti trattati;</li>
          <li>essere conservato e custodito dal Tutor del Corso o dal Docente ed essere inviato tempestivamente ad ANITA Business Srl.</li>
        </ol>
      </div>
    );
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
              Copia la tabella del registro da Excel (corso, date, docenti e allievi) e incollala con <strong>Ctrl+V</strong> nel riquadro sottostante
            </p>
          </div>
        </div>

        <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2">
          <textarea
            ref={textareaRef}
            rows={3}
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
            {data.partecipanti.length} {data.partecipanti.length === 1 ? 'Allievo' : 'Allievi'}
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
                Sede: <strong className="text-slate-800 font-medium">{data.indirizzoSede}</strong>
              </span>
            </>
          )}
        </div>
      </section>

      {/* PASSO 3: SCARICA IL REGISTRO WORD */}
      <section className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5 shadow-2xs space-y-3.5">
        <div className="flex items-center justify-between flex-wrap gap-2">
          <div className="flex items-center gap-2.5">
            <span className="w-7 h-7 rounded-full bg-blue-600 text-white font-black text-xs flex items-center justify-center shrink-0 shadow-xs">
              3
            </span>
            <div>
              <h2 className="text-sm sm:text-base font-extrabold text-slate-900 leading-tight">
                Passo 3: Scarica il Registro Presenze Word (.docx)
              </h2>
              <p className="text-xs text-slate-500">
                Registro d'aula completo ({totalPages} pagine: copertina, anagrafica, fogli firma giornalieri e materiali)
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
        <div>
          <button
            type="button"
            onClick={handleDownloadWord}
            disabled={isGenerating}
            className="w-full inline-flex items-center justify-center gap-3 px-6 py-3.5 text-sm sm:text-base font-black text-white bg-blue-600 hover:bg-blue-700 active:bg-blue-800 rounded-xl shadow-xs transition-all cursor-pointer disabled:opacity-50 transform hover:-translate-y-0.5"
          >
            {isGenerating ? (
              <>
                <div className="w-5 h-5 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                <span>Generazione registro Word in corso...</span>
              </>
            ) : (
              <>
                <Download className="w-5 h-5 text-white" />
                <div className="text-left">
                  <div className="leading-tight">Scarica Registro Presenze Corso d'Aula (.docx)</div>
                  <div className="text-[11px] font-normal text-blue-100">Documento pronto per la stampa, conforme alle specifiche di rendicontazione</div>
                </div>
              </>
            )}
          </button>
        </div>
      </section>

      {/* Griglia Principale a 2 Colonne: Controlli a Sinistra / Anteprima 1:1 a Destra */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* COLONNA SINISTRA: Dati del Percorso Formativo & Elenchi */}
        <div className="lg:col-span-6 space-y-3">
          {/* Selettore Schede di Modifica */}
          <div className="bg-slate-100 p-1 rounded-xl border border-slate-200 flex items-center gap-1 text-xs font-bold">
            <button
              type="button"
              onClick={() => setActiveFormTab('percorso')}
              className={`flex-1 py-1.5 px-2 rounded-lg transition-all flex items-center justify-center gap-1.5 cursor-pointer ${
                activeFormTab === 'percorso'
                  ? 'bg-white text-blue-700 shadow-xs border border-slate-200'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <BookOpen className="w-3.5 h-3.5" />
              <span>Dati Corso</span>
            </button>

            <button
              type="button"
              onClick={() => setActiveFormTab('sessioni')}
              className={`flex-1 py-1.5 px-2 rounded-lg transition-all flex items-center justify-center gap-1.5 cursor-pointer ${
                activeFormTab === 'sessioni'
                  ? 'bg-white text-blue-700 shadow-xs border border-slate-200'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Calendar className="w-3.5 h-3.5" />
              <span>Sessioni ({data.sessioni.length})</span>
            </button>

            <button
              type="button"
              onClick={() => setActiveFormTab('allievi')}
              className={`flex-1 py-1.5 px-2 rounded-lg transition-all flex items-center justify-center gap-1.5 cursor-pointer ${
                activeFormTab === 'allievi'
                  ? 'bg-white text-blue-700 shadow-xs border border-slate-200'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Users className="w-3.5 h-3.5" />
              <span>Allievi ({data.partecipanti.length})</span>
            </button>

            <button
              type="button"
              onClick={() => setActiveFormTab('tutto')}
              className={`py-1.5 px-2.5 rounded-lg transition-all flex items-center justify-center gap-1 cursor-pointer ${
                activeFormTab === 'tutto'
                  ? 'bg-white text-blue-700 shadow-xs border border-slate-200'
                  : 'text-slate-500 hover:text-slate-900'
              }`}
              title="Mostra tutti i pannelli contemporaneamente"
            >
              <Layers className="w-3.5 h-3.5" />
              <span className="text-[11px]">Tutto</span>
            </button>
          </div>

          {/* SCHEDA 1: DATI DEL PERCORSO FORMATIVO */}
          {(activeFormTab === 'percorso' || activeFormTab === 'tutto') && (
            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-2xs space-y-3 text-xs">
              <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                <span className="font-bold text-slate-800 uppercase tracking-wider text-[11px] flex items-center gap-1.5">
                  <BookOpen className="w-3.5 h-3.5 text-blue-600" />
                  Dati del Percorso Formativo
                </span>
                <span className="text-[10px] text-slate-400">Copertina e Registro</span>
              </div>

              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">
                  Titolo Azione Formativa
                </label>
                <input
                  type="text"
                  value={data.titoloCorso}
                  onChange={(e) => setData({ ...data, titoloCorso: e.target.value })}
                  placeholder="es. ADDETTI ALLA CONDUZIONE DI CARRELLI ELEVATORI..."
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-bold text-slate-900 focus:border-blue-500 focus:ring-1 focus:ring-blue-500"
                />
              </div>

              <div className="grid grid-cols-3 gap-2">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Codice Corso</label>
                  <input
                    type="text"
                    value={data.codiceCorso}
                    onChange={(e) => setData({ ...data, codiceCorso: e.target.value })}
                    placeholder="EBL1072014"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono font-bold text-slate-900"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Ore Totali</label>
                  <input
                    type="number"
                    value={data.oreTotali}
                    onChange={(e) => setData({ ...data, oreTotali: parseInt(e.target.value, 10) || 0 })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-bold text-slate-900 text-center"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Periodo Svolgimento</label>
                  <input
                    type="text"
                    value={data.periodo}
                    onChange={(e) => setData({ ...data, periodo: e.target.value })}
                    placeholder="es. 09/07/2026 e 10/07/2026"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded text-slate-900"
                  />
                </div>
              </div>

              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">
                  Sede di Svolgimento del Corso
                </label>
                <textarea
                  rows={2}
                  value={data.indirizzoSede}
                  onChange={(e) => setData({ ...data, indirizzoSede: e.target.value })}
                  placeholder="Via, civico, CAP, città, provincia"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded resize-none text-slate-900"
                />
              </div>

              <div className="grid grid-cols-2 gap-2 pt-1 border-t border-slate-100">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Docente</label>
                  <input
                    type="text"
                    value={data.docente}
                    onChange={(e) => setData({ ...data, docente: e.target.value })}
                    onBlur={() =>
                      setData((prev) => {
                        const normalized = parseDocentiList(prev.docente);
                        return {
                          ...prev,
                          docente: normalized.length > 0 ? normalized.join(', ') : prev.docente.trim(),
                        };
                      })
                    }
                    placeholder="es. SALARIS GIANNI (o ROSSI MARIO E BIANCHI LUCA)"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-semibold text-slate-900"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Eventuale Tutor</label>
                  <input
                    type="text"
                    value={data.tutor || ''}
                    onChange={(e) => setData({ ...data, tutor: e.target.value })}
                    placeholder="(opzionale)"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded text-slate-900"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Coordinatore Corso</label>
                  <input
                    type="text"
                    value={data.coordinatore}
                    onChange={(e) => setData({ ...data, coordinatore: e.target.value })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded text-slate-900 font-semibold"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Responsabile Progetto</label>
                  <input
                    type="text"
                    value={data.responsabileProgetto}
                    onChange={(e) => setData({ ...data, responsabileProgetto: e.target.value })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded text-slate-900 font-semibold"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 gap-2 pt-1 border-t border-slate-100">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Azienda (rosso in copertina)</label>
                  <input
                    type="text"
                    value={data.aziendaNome}
                    onChange={(e) => setData({ ...data, aziendaNome: e.target.value })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-semibold text-rose-600"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-600 mb-0.5">Codice Piano (ID)</label>
                  <input
                    type="text"
                    value={data.codicePianoFormativo}
                    onChange={(e) => setData({ ...data, codicePianoFormativo: e.target.value })}
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-semibold text-rose-600"
                  />
                </div>
              </div>
            </div>
          )}

          {/* SCHEDA 2: SESSIONI & CALENDARIO */}
          {(activeFormTab === 'sessioni' || activeFormTab === 'tutto') && (
            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-2xs space-y-3">
              <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                <div className="flex items-center gap-1.5">
                  <Calendar className="w-3.5 h-3.5 text-blue-600" />
                  <span className="text-xs font-bold uppercase tracking-wider text-slate-800">
                    Sessioni & Fogli di Firma ({data.sessioni.length})
                  </span>
                </div>
                <button
                  type="button"
                  onClick={handleAddSession}
                  className="inline-flex items-center gap-1 px-2.5 py-1 bg-blue-50 text-blue-700 hover:bg-blue-100 rounded text-xs font-semibold transition-colors cursor-pointer"
                >
                  <Plus className="w-3 h-3" />
                  <span>Aggiungi Sessione</span>
                </button>
              </div>

              {data.sessioni.length === 0 ? (
                <div className="py-8 text-center text-slate-400 text-xs">
                  Nessuna sessione presente. Incolla i dati da Excel o clicca su Aggiungi Sessione.
                </div>
              ) : (
                <div className="space-y-1.5 max-h-72 overflow-y-auto pr-1">
                  {data.sessioni.map((s, idx) => (
                    <div
                      key={s.id}
                      className="p-2 border border-slate-200 rounded-lg bg-slate-50 flex items-center justify-between gap-2 text-xs"
                    >
                      <div className="font-bold text-slate-400 w-6 text-center shrink-0">#{idx + 1}</div>
                      <input
                        type="text"
                        value={s.data}
                        onChange={(e) => {
                          const updated = [...data.sessioni];
                          updated[idx].data = e.target.value;
                          setData({ ...data, sessioni: updated, periodo: calculatePeriodo(updated) });
                        }}
                        placeholder="GG/MM/AAAA"
                        className="w-24 px-2 py-1 bg-white border border-slate-300 rounded text-center font-mono font-bold"
                      />
                      <input
                        type="text"
                        value={s.orario}
                        onChange={(e) => {
                          const updated = [...data.sessioni];
                          updated[idx].orario = e.target.value;
                          updated[idx].fascia = determineFascia(e.target.value);
                          setData({ ...data, sessioni: updated });
                        }}
                        placeholder="10:00-13:00"
                        className="w-28 px-2 py-1 bg-white border border-slate-300 rounded text-center font-mono"
                      />
                      <div className="flex items-center gap-1 shrink-0">
                        <input
                          type="number"
                          value={s.ore}
                          onChange={(e) => {
                            const updated = [...data.sessioni];
                            updated[idx].ore = parseInt(e.target.value, 10) || 0;
                            setData({ ...data, sessioni: updated, oreTotali: updated.reduce((a, b) => a + b.ore, 0) });
                          }}
                          className="w-12 px-1 py-1 bg-white border border-slate-300 rounded text-center font-bold"
                        />
                        <span className="text-[11px] text-slate-500">h</span>
                      </div>
                      <span
                        className={`text-[10px] px-2 py-0.5 rounded font-bold uppercase shrink-0 ${
                          s.fascia === 'MATTINO' ? 'bg-amber-100 text-amber-800' : 'bg-purple-100 text-purple-800'
                        }`}
                      >
                        {s.fascia}
                      </span>
                      <button
                        type="button"
                        onClick={() => handleRemoveSession(s.id)}
                        className="text-slate-400 hover:text-rose-600 p-1 cursor-pointer shrink-0"
                        title="Elimina sessione"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {/* SCHEDA 3: ELENCO ALLIEVI */}
          {(activeFormTab === 'allievi' || activeFormTab === 'tutto') && (
            <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-2xs space-y-3">
              <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                <div className="flex items-center gap-1.5">
                  <Users className="w-3.5 h-3.5 text-blue-600" />
                  <span className="text-xs font-bold uppercase tracking-wider text-slate-800">
                    Elenco Allievi Iscritti ({data.partecipanti.length})
                  </span>
                </div>
                <button
                  type="button"
                  onClick={handleAddParticipant}
                  className="inline-flex items-center gap-1 px-2.5 py-1 bg-blue-50 text-blue-700 hover:bg-blue-100 rounded text-xs font-semibold transition-colors cursor-pointer"
                >
                  <Plus className="w-3 h-3" />
                  <span>Aggiungi Allievo</span>
                </button>
              </div>

              {data.partecipanti.length === 0 ? (
                <div className="py-8 text-center text-slate-400 text-xs">
                  Nessun allievo inserito. Incolla da Excel oppure clicca su Aggiungi Allievo.
                </div>
              ) : (
                <div className="space-y-1.5 max-h-80 overflow-y-auto pr-1">
                  {data.partecipanti.map((p, idx) => (
                    <div key={p.id} className="grid grid-cols-12 gap-1.5 items-center text-xs">
                      <div className="col-span-1 text-center font-mono text-slate-400 font-bold">{idx + 1}</div>
                      <input
                        type="text"
                        value={p.cognome}
                        onChange={(e) => {
                          const updated = [...data.partecipanti];
                          updated[idx].cognome = e.target.value.toUpperCase();
                          setData({ ...data, partecipanti: updated });
                        }}
                        placeholder="COGNOME"
                        className="col-span-4 px-2 py-1 border border-slate-300 rounded font-semibold uppercase"
                      />
                      <input
                        type="text"
                        value={p.nome}
                        onChange={(e) => {
                          const updated = [...data.partecipanti];
                          updated[idx].nome = e.target.value.toUpperCase();
                          setData({ ...data, partecipanti: updated });
                        }}
                        placeholder="NOME"
                        className="col-span-3 px-2 py-1 border border-slate-300 rounded uppercase"
                      />
                      <input
                        type="text"
                        value={p.codiceFiscale}
                        maxLength={16}
                        onChange={(e) => {
                          const updated = [...data.partecipanti];
                          updated[idx].codiceFiscale = e.target.value.toUpperCase();
                          setData({ ...data, partecipanti: updated });
                        }}
                        placeholder="CODICE FISCALE"
                        title={
                          isCodiceFiscale(p.codiceFiscale)
                            ? 'Codice Fiscale valido (16 caratteri)'
                            : `Codice Fiscale incompleto (${p.codiceFiscale ? p.codiceFiscale.length : 0}/16 caratteri)`
                        }
                        className={`col-span-3 px-1.5 py-1 border rounded font-mono text-[11px] uppercase ${
                          !p.codiceFiscale || isCodiceFiscale(p.codiceFiscale)
                            ? 'border-slate-300'
                            : 'border-amber-400 bg-amber-50 text-amber-900 font-semibold'
                        }`}
                      />
                      <button
                        type="button"
                        onClick={() => handleRemoveParticipant(p.id)}
                        className="col-span-1 text-slate-300 hover:text-rose-600 text-center cursor-pointer"
                        title="Rimuovi"
                      >
                        <Trash2 className="w-3.5 h-3.5 mx-auto" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>

        {/* COLONNA DESTRA: ANTEPRIMA MULTI-PAGINA FEDELE 1:1 */}
        <div className="lg:col-span-6 sticky top-14">
          <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden flex flex-col">
            {/* Header Barra Anteprima */}
            <div className="px-4 py-2.5 bg-slate-900 text-white flex items-center justify-between gap-3 flex-wrap">
              <div className="flex items-center gap-2">
                <FileText className="w-4 h-4 text-amber-400" />
                <span className="text-xs font-bold text-slate-100">
                  Anteprima Fogli Registro ({activePreviewPage} di {totalPages})
                </span>
              </div>

              {/* Controlli Scorrimento Pagine & Scarica Rapido */}
              <div className="flex items-center gap-2">
                <div className="flex items-center gap-1 bg-slate-800 px-1.5 py-0.5 rounded-lg border border-slate-700">
                  <button
                    type="button"
                    onClick={() => setActivePreviewPage((prev) => Math.max(1, prev - 1))}
                    disabled={activePreviewPage <= 1}
                    className="p-1 rounded text-slate-300 hover:text-white disabled:text-slate-600 hover:bg-slate-700 transition-colors cursor-pointer"
                    title="Pagina precedente"
                  >
                    <ChevronLeft className="w-3.5 h-3.5" />
                  </button>
                  <span className="text-xs font-mono font-bold text-blue-300 px-1">
                    {activePreviewPage}/{totalPages}
                  </span>
                  <button
                    type="button"
                    onClick={() => setActivePreviewPage((prev) => Math.min(totalPages, prev + 1))}
                    disabled={activePreviewPage >= totalPages}
                    className="p-1 rounded text-slate-300 hover:text-white disabled:text-slate-600 hover:bg-slate-700 transition-colors cursor-pointer"
                    title="Pagina successiva"
                  >
                    <ChevronRight className="w-3.5 h-3.5" />
                  </button>
                </div>

                <button
                  type="button"
                  onClick={handleDownloadWord}
                  disabled={isGenerating}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-blue-600 hover:bg-blue-700 active:bg-blue-800 text-white font-bold text-xs rounded-lg transition-colors cursor-pointer shadow-2xs disabled:opacity-50"
                  title="Scarica il file Word completo (.docx)"
                >
                  <Download className="w-3.5 h-3.5 text-white" />
                  <span className="hidden sm:inline">Scarica Word</span>
                </button>
              </div>
            </div>

            {/* Selettore Rapido delle Pagine */}
            <div className="px-3 py-1.5 bg-slate-100 border-b border-slate-200 flex items-center gap-1 overflow-x-auto text-[11px]">
              <button
                type="button"
                onClick={() => setActivePreviewPage(1)}
                className={`px-2 py-0.5 rounded cursor-pointer whitespace-nowrap ${activePreviewPage === 1 ? 'bg-blue-600 text-white font-bold' : 'text-slate-600 hover:bg-slate-200'}`}
              >
                1. Copertina
              </button>
              <button
                type="button"
                onClick={() => setActivePreviewPage(2)}
                className={`px-2 py-0.5 rounded cursor-pointer whitespace-nowrap ${activePreviewPage === 2 ? 'bg-blue-600 text-white font-bold' : 'text-slate-600 hover:bg-slate-200'}`}
              >
                2. Docenti
              </button>
              <button
                type="button"
                onClick={() => setActivePreviewPage(3)}
                className={`px-2 py-0.5 rounded cursor-pointer whitespace-nowrap ${activePreviewPage === 3 ? 'bg-blue-600 text-white font-bold' : 'text-slate-600 hover:bg-slate-200'}`}
              >
                3. Allievi
              </button>
              {data.sessioni.map((_, i) => {
                const pNum = 4 + i;
                return (
                  <button
                    key={i}
                    type="button"
                    onClick={() => setActivePreviewPage(pNum)}
                    className={`px-2 py-0.5 rounded cursor-pointer whitespace-nowrap ${activePreviewPage === pNum ? 'bg-blue-600 text-white font-bold' : 'text-slate-600 hover:bg-slate-200'}`}
                  >
                    {pNum}. Sess. {i + 1}
                  </button>
                );
              })}
              <button
                type="button"
                onClick={() => setActivePreviewPage(lastSessionPage + 1)}
                className={`px-2 py-0.5 rounded cursor-pointer whitespace-nowrap ${activePreviewPage === lastSessionPage + 1 ? 'bg-blue-600 text-white font-bold' : 'text-slate-600 hover:bg-slate-200'}`}
              >
                {lastSessionPage + 1}. Materiali
              </button>
              <button
                type="button"
                onClick={() => setActivePreviewPage(lastSessionPage + 2)}
                className={`px-2 py-0.5 rounded cursor-pointer whitespace-nowrap ${activePreviewPage === lastSessionPage + 2 ? 'bg-blue-600 text-white font-bold' : 'text-slate-600 hover:bg-slate-200'}`}
              >
                {lastSessionPage + 2}. Procedure
              </button>
            </div>

            {/* Foglio A4 Renderizzato 1:1 */}
            <div className="p-4 sm:p-8 bg-slate-300/80 overflow-y-auto max-h-[840px] flex justify-center">
              <div className="w-full max-w-[794px] bg-white p-6 sm:p-8 rounded-sm shadow-2xl border border-slate-300/80 min-h-[1040px] transition-all">
                {renderPagePreviewContent()}
              </div>
            </div>

            {/* Footer Informativo Anteprima */}
            <div className="px-4 py-2 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-[11px] text-slate-500">
              <span className="font-semibold text-slate-700">
                Formato Word OpenXML 1:1 con loghi incorporati
              </span>
              <span>
                Fogli firme lezioni: da <strong>Pag. {firstSessionPage}</strong> a <strong>Pag. {lastSessionPage}</strong>
              </span>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
