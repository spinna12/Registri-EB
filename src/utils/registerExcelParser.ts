/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { normalizeItalianDate, isDateFormat } from './excelParser';

export interface RegisterSession {
  id: string;
  data: string; // es. "09/07/2026"
  ore: number; // es. 3
  orario: string; // es. "10:00-13:00"
  fascia: 'MATTINO' | 'POMERIGGIO';
  materia?: string;
  argomento?: string;
  docente?: string;
}

export interface RegisterParticipant {
  id: string;
  cognome: string;
  nome: string;
  codiceFiscale: string;
}

export interface RegisterCourseData {
  // Dati identificativi corso
  titoloCorso: string;
  oreTotali: number;
  codiceCorso: string;
  numeroAzione?: string; // es. "259"
  periodo: string; // es. "09/07/2026 e 10/07/2026"
  modalitaFormativa: string; // es. "PRESENZA"
  indirizzoSede: string;

  // Riferimenti bando e azienda
  aziendaNome: string; // es. "DHL EXPRESS (ITALY) SRL"
  codicePianoFormativo: string; // es. "ID: 1.072"
  bandoAnno: string; // es. "BANDO PER LA FORMAZIONE DEI LAVORATORI DELLE AZIENDE ADERENTI 2026"

  // Figure di progetto
  docente: string; // es. "SALARIS GIANNI"
  tutor?: string;
  coordinatore: string; // es. "OLIVIERI CONSUELO"
  responsabileProgetto: string; // es. "MELISE FRIGO PAOLA"

  // Sessioni e Allievi
  sessioni: RegisterSession[];
  partecipanti: RegisterParticipant[];
}

/**
 * Verifica rigorosa del Codice Fiscale italiano:
 * - Esattamente 16 caratteri alfanumerici
 * - Pattern ufficiale: 6 lettere + 2 cifre/omocodia + 1 lettera mese + 2 cifre giorno + 1 lettera comune + 3 cifre belfiore + 1 lettera CIN
 * - Deve contenere cifre (anno, giorno o comune)
 * Questo impedisce a nomi di persone lunghi 16 lettere (es. "SIMONELLIDANIELE") o a indirizzi di essere scambiati per CF.
 */
export function isCodiceFiscale(val: string): boolean {
  if (!val) return false;
  const s = val.replace(/\s+/g, '').toUpperCase();
  if (s.length !== 16) return false;
  if (!/\d/.test(s)) return false; // Un vero CF italiano contiene sempre cifre!
  return /^[A-Z]{6}[0-9LMNP-V]{2}[A-EHLMPR-T][0-9LMNP-V]{2}[A-Z][0-9LMNP-V]{3}[A-Z]$/i.test(s);
}

/**
 * Riconosce un Codice Fiscale italiano di 15 caratteri (manca solo l'ultimo carattere di controllo CIN)
 * es. "CLPRNN97P62L781" copiato incompleto da Excel.
 */
export function isPartialCodiceFiscale(val: string): boolean {
  if (!val) return false;
  const s = val.replace(/\s+/g, '').toUpperCase();
  if (s.length !== 15) return false;
  if (!/\d/.test(s)) return false;
  return /^[A-Z]{6}[0-9LMNP-V]{2}[A-EHLMPR-T][0-9LMNP-V]{2}[A-Z][0-9LMNP-V]{3}$/i.test(s);
}

/**
 * Riconosce un Codice Fiscale completo (16 caratteri), incompleto (15 caratteri senza CIN),
 * o troncato/con refuso (12-17 caratteri con struttura anagrafica italiana e cifre).
 */
export function isLikelyCodiceFiscale(val: string): boolean {
  if (!val) return false;
  if (isCodiceFiscale(val) || isPartialCodiceFiscale(val)) return true;
  const s = val.replace(/\s+/g, '').toUpperCase();
  if (s.length < 12 || s.length > 17) return false;
  if (!/\d/.test(s)) return false;
  if (/^EBL/i.test(s)) return false;
  return /^[A-Z]{6}[0-9LMNP-V]{2}[A-EHLMPR-T][0-9LMNP-V]{2}[A-Z0-9]{1,6}$/i.test(s);
}

/**
 * Pulisce il nome del docente rimuovendo prefissi, etichette e qualsiasi numero di telefono o cellulare
 * (es. "SIMONELLI DANIELE 3481234567" -> "SIMONELLI DANIELE")
 */
export function cleanDocenteName(raw: string): string {
  if (!raw) return '';
  let s = raw.trim();

  // Rimuove etichette iniziali
  s = s.replace(/^(?:docente|formatore|trainer|nominativo\s+docente|insegnante|istruttore)\s*[:=-]\s*/i, '');

  // Rimuove parentesi tonde o quadre contenenti numeri (es. "(348 1234567)", "(+39 333 ...)", "[348...]")
  s = s.replace(/\([^)]*\d+[^)]*\)/g, '');
  s = s.replace(/\[[^\]]*\d+[^\]]*\]/g, '');

  // Rimuove etichette telefoniche esplicite con numero (es. "Tel. 348 1234567", "Cell: +39 333 1234567")
  s = s.replace(/\b(?:tel\.?|cell\.?|cellulare|telefono|mobile|recapito|contatto|mob)\s*[:=-]?\s*(?:\+?\d[\d\s./-]{4,}\d)/gi, '');

  // Rimuove numeri di telefono internazionali o nazionali (prefissi +39 o sequenze di 6+ cifre con spazi/trattini/punti)
  s = s.replace(/(?:\b(?:\+|00)\d{1,3}[\s./-]?)?(?:\(?\d{2,4}\)?[\s./-]?)?\d{3,4}[\s./-]?\d{3,4}\b/g, '');

  // Rimuove qualsiasi residua sequenza continua di 6 o più cifre
  s = s.replace(/\b\d{6,}\b/g, '');

  // Rimuove parole chiave telefoniche isolate rimaste
  s = s.replace(/\b(?:tel\.?|cell\.?|cellulare|telefono|mobile|recapito|contatto|mob)\b/gi, '');

  // Rimuove parentesi e virgolette rimaste
  s = s.replace(/[\(\)\[\]\"']/g, '');

  // Rimuove punteggiatura di separazione a inizio/fine stringa (inclusi punti e due punti)
  s = s.replace(/^[\s,;:\-–—/|•.]+|[\s,;:\-–—/|•.]+$/g, '');

  // Normalizza gli spazi multipli
  s = s.replace(/\s{2,}/g, ' ').trim();

  return s;
}

/**
 * Estrae una lista ordinata e deduplicata di docenti da una stringa singola o multipla
 * (es. "COGNOME NOME E COGNOME NOME", "ROSSI MARIO, BIANCHI LUCA", "ROSSI / BIANCHI", ecc.)
 */
export function parseDocentiList(raw: string): string[] {
  if (!raw) return [];
  const preCleaned = cleanDocenteName(raw);
  if (!preCleaned) return [];

  const chunks = preCleaned
    .split(/(?:\s+[eE]\s+|\s*[,;&/|\n+]+\s*|\s+[-–—]\s+)/)
    .map((chunk) => cleanDocenteName(chunk))
    .filter((chunk) => chunk.length >= 3);

  const unique: string[] = [];
  const seen = new Set<string>();
  for (const name of chunks) {
    const key = name.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      unique.push(name);
    }
  }
  return unique;
}

/**
 * Determina se una stringa rappresenta una ragione sociale aziendale
 */
export function isCompanyName(val: string): boolean {
  if (!val || val.length < 3) return false;
  return /\b(?:S\.?[Rr]\.?[Ll]\.?|S\.?[Pp]\.?[Aa]\.?|S\.?[Nn]\.?[Cc]\.?|S\.?[Aa]\.?[Ss]\.?|Inc\.?|Ltd\.?|GmbH|Co\.?|Azienda|Societ[aà]|Societa)\b/i.test(val) ||
         /\b(?:DHL\s+EXPRESS|AMAZON|POSTE|BRT|GLS|FEDEX|UPS)\b/i.test(val);
}

/**
 * Estrae un URL di piattaforma formativa da una cella (anche se preceduto/seguito da testo, etichette o note)
 */
export function extractPlatformUrl(val: string): string | null {
  if (!val) return null;
  const clean = val.trim();
  if (!clean) return null;

  // 1. URL espliciti con http://, https:// o www.
  const explicitMatch = clean.match(/\b((?:https?:\/\/|www\.)[^\s<>"']+)/i);
  if (explicitMatch) {
    let url = explicitMatch[1].replace(/[.,;>]+$/, '');
    // Rimuove eventuale ')' finale non bilanciata (es. "(https://zoom.us/j/123)")
    while (url.endsWith(')')) {
      const openCount = (url.match(/\(/g) || []).length;
      const closeCount = (url.match(/\)/g) || []).length;
      if (closeCount > openCount) {
        url = url.slice(0, -1);
      } else {
        break;
      }
    }
    return url;
  }

  // 2. Domini senza protocollo (es. fad.ifoa.it, meet.google.com/abc-defg-hij, teams.microsoft.com/...)
  const tokens = clean.split(/\s+/);
  for (const rawToken of tokens) {
    const token = rawToken.replace(/^[<("']+|[.,;>)"']+$/g, '');
    if (!token || token.includes('@')) continue;
    if (
      /^(?:[a-z0-9-]{2,}\.)+(?:it|com|org|net|eu|edu|gov|io|us|me|co|info|biz|tv|cc|app|live|cloud|online|academy|school|training)(?:\/\S*)?$/i.test(
        token
      ) ||
      /^(?:[a-z0-9-]{2,}\.)+[a-z]{2,10}\/\S+$/i.test(token)
    ) {
      return token;
    }
  }

  return null;
}

/**
 * Verifica se la stringa è o contiene un URL di piattaforma formativa (es. https://www.vegaformazione.it/..., www...., fad.ifoa.it)
 */
export function isPlatformUrl(val: string): boolean {
  return extractPlatformUrl(val) !== null;
}

/**
 * Riconosce nomi testuali espliciti di piattaforme o aule virtuali (es. "Teams", "Zoom", "Piattaforma FAD")
 */
export function isPlatformName(val: string): boolean {
  if (!val) return false;
  const clean = val.trim();
  if (!clean || isCompanyName(clean) || isLikelyCodiceFiscale(clean) || isDateFormat(clean)) {
    return false;
  }
  if (MODALITA_FORMATIVA_REGEX.test(clean)) return false;
  if (/\binserimento\s+in\s+piattaforma\b/i.test(clean)) return false;

  return (
    /^(?:zoom|teams|meet|webex|skype|gotomeeting|aula\s+virtuale|piattaforma)$/i.test(clean) ||
    /\b(?:microsoft\s+teams|google\s+meet|cisco\s+webex|gotomeeting|bluejeans|aula\s+virtuale|piattaforma\s+(?:fad|zoom|teams|meet|webex|ifoa|formazione|formativa|e-?learning|[a-z0-9.-]+))\b/i.test(
      clean
    )
  );
}

/**
 * Arricchisce il testo copiato da Excel (TSV) estraendo gli URL reali dai collegamenti ipertestuali HTML (<a href="https://...">)
 * quando nella cella Excel il testo visibile è solo un'etichetta (es. "Link", "Teams", "Clicca qui") o un URL troncato.
 */
export function enrichClipboardTextWithHtmlLinks(plainText: string, htmlText?: string): string {
  if (!plainText || !htmlText || typeof DOMParser === 'undefined') return plainText;
  if (!/href\s*=\s*["']https?:\/\//i.test(htmlText)) return plainText;

  try {
    const doc = new DOMParser().parseFromString(htmlText, 'text/html');
    const trs = Array.from(doc.querySelectorAll('table tr'));
    if (trs.length === 0) return plainText;

    const matrix = parseExcelTsvRows(plainText);
    if (matrix.length === 0) return plainText;

    // Cerca eventuali indici di colonna header che rappresentano Piattaforma/Sede/Link
    const linkColIndices = new Set<number>();
    matrix.forEach((row) => {
      row.forEach((cell, idx) => {
        if (/^(?:indirizzo|sede|luogo|piattaforma|sede\s*\/\s*piattaforma|piattaforma\s*\/\s*sede|indirizzo\s*\/\s*piattaforma|link|url|aula)/i.test(cell.trim())) {
          linkColIndices.add(idx);
        }
      });
    });

    let modified = false;
    const htmlRows = trs
      .map((tr) => Array.from(tr.querySelectorAll('td, th')))
      .filter((cells) => cells.some((c) => (c.textContent || '').trim().length > 0));

    if (htmlRows.length === matrix.length) {
      for (let r = 0; r < matrix.length; r++) {
        const htmlCells = htmlRows[r];
        for (let c = 0; c < Math.min(matrix[r].length, htmlCells.length); c++) {
          const anchor = htmlCells[c].querySelector('a[href^="http://"], a[href^="https://"]');
          if (!anchor) continue;
          const href = (anchor.getAttribute('href') || '').trim();
          if (!href) continue;

          const cellText = matrix[r][c].trim();
          if (isCompanyName(cellText)) continue;

          const existingUrl = extractPlatformUrl(cellText);
          const isTruncatedUrl =
            existingUrl &&
            href.toLowerCase().startsWith(existingUrl.replace(/\.{3}$/, '').toLowerCase()) &&
            href.length > existingUrl.length;
          const isLinkLabel =
            !existingUrl &&
            (linkColIndices.has(c) ||
              /^(?:link|url|teams|zoom|meet|webex|fad|piattaforma|aula(?:\s+virtuale)?|clicca(?:\s+qui)?|accedi|entra|collegamento|riunione|stanza|webinar|videoconferenza)\b/i.test(
                cellText
              ));

          if (isTruncatedUrl || isLinkLabel) {
            matrix[r][c] = href;
            modified = true;
          }
        }
      }
    }

    if (!modified) return plainText;
    return matrix.map((row) => row.join('\t')).join('\n');
  } catch {
    return plainText;
  }
}

/**
 * Regex unificata per tutte le modalità formative ammesse (incluse Telepresenza e varianti FAD)
 */
export const MODALITA_FORMATIVA_REGEX =
  /^(?:PRESENZA|IN\s+PRESENZA|TELEPRESENZA|FAD(?:\s+(?:SINCRONA|ASINCRONA))?|VIDEOCONFERENZA|WEBINAR|AULA|MISTA|BLENDED|SINCRONA|ASINCRONA|ONLINE|ON[\s-]?LINE|E[\s-]?LEARNING)$/i;

/**
 * Estrae e normalizza un intervallo orario (es. "08:30-12:30" o "13:15-17-15" -> "13:15-17:15")
 */
export function extractNormalizedTimeRange(val: string): string | null {
  if (!val) return null;
  const m = val.match(/\b(\d{1,2})[:.](\d{2})\s*[-–]\s*(\d{1,2})[:.\-](\d{2})\b/);
  if (!m) return null;
  const h1 = parseInt(m[1], 10);
  const m1 = parseInt(m[2], 10);
  const h2 = parseInt(m[3], 10);
  const m2 = parseInt(m[4], 10);
  if (h1 > 23 || h2 > 24 || m1 > 59 || m2 > 59) return null;
  return `${String(h1).padStart(2, '0')}:${m[2]}-${String(h2).padStart(2, '0')}:${m[4]}`;
}

/**
 * Determina se una stringa rappresenta un indirizzo, la sede di svolgimento o un URL piattaforma del corso
 */
export function isAddress(val: string): boolean {
  if (!val) return false;
  const clean = val.trim();
  if (clean.length < 4) return false;

  // Esclude codici fiscali (inclusi 15 caratteri incompleti)
  if (isLikelyCodiceFiscale(clean)) return false;

  // Riconosce URL o nomi espliciti di piattaforme (https://..., www...., Teams, Zoom, Piattaforma...)
  if (isPlatformUrl(clean) || isPlatformName(clean)) return true;

  if (clean.length < 5) return false;

  // Esclude codici corso (es. EBL1072014, EBL1072031)
  if (/\bEBL\w+/i.test(clean)) return false;

  // Indicatori espliciti di via/strada/sede e CAP
  const hasRealStreetIndicator = /\b(?:via|v\.le|viale|p\.zza|piazza|piazzale|piazzetta|c\.so|largo|strada|str\.|stradello|stradina|vicolo|contrada|borgo|localit[aà]|loc\.|interporto|zona\s+industriale|z\.i\.|aeroporto|c\/o|presso)\b/i.test(clean);
  const hasCapWithCity = /\b\d{5}\b\s+[A-Za-z]/i.test(clean);
  const hasHouseNumber = /,\s*\d+[\w/]*\b/.test(clean);
  const hasCorsoStreet =
    /\bcorso\s+(?!ebl\b|di\b|per\b|su\b|sul\b|sulla\b|sui\b|sulle\b|base\b|avanzato\b|sicurezza\b|formazione\b|aggiornamento\b|addetti\b|blsd\b|primo\b|antincendio\b|carrelli\b|guida\b|preposti\b|dirigenti\b|lavoratori\b|rls\b|rspp\b|haccp\b)[a-zà-ÿ']{3,}(?:\s+[a-zà-ÿ']{2,})*\s*(?:,?\s*\d{1,4}[\w/]*\b|\b\d{5}\b|\([A-Z]{2}\))/i.test(
      clean
    );
  const hasStreetIndicator = hasRealStreetIndicator || hasCorsoStreet;

  // Esclude se la stringa inizia con "Corso" come titolo formativo privo di via/CAP/civico
  if (/^corso\b/i.test(clean) && !hasRealStreetIndicator && !hasCorsoStreet && !hasCapWithCity && !hasHouseNumber) {
    return false;
  }

  // Esclude ragioni sociali pure con sola provincia (es. "ROSSI TRASPORTI S.R.L. (MI)") se prive di via o CAP
  if (isCompanyName(clean) && !hasStreetIndicator && !hasCapWithCity) {
    return false;
  }

  // Esclude titoli tipici di corso se non contengono vie/indirizzi o CAP
  if (
    /\b(?:corso|addetti|conduzione|formazione|aggiornamento|patentino|modulo|primo\s*soccorso|antincendio|preposti|dirigenti|lavoratori|carrelli|haccp|sicurezza|rls|rspp|blsd|defibrillation|basic\s+life|guida\s+sicura|non\s*sanitario|nonsanitario|d\.?lgs|81\/08)\b/i.test(clean) &&
    !hasStreetIndicator &&
    !hasCapWithCity
  ) {
    return false;
  }

  const hasProvince = /\([A-Z]{2}\)/.test(clean) && clean.length >= 6;
  const hasFacilityKeyword = /\b(?:hub|gateway|gtw|sede|stabilimento|filiale|magazzino|terminal|hangar)\b/i.test(clean) && clean.length > 8;
  const hasSedeLabel = /^(?:sede|indirizzo|luogo|piattaforma|link|url)(?:\s+di\s+svolgimento|\s+corso|\s+piattaforma)?\s*[:=-]/i.test(clean);

  return hasStreetIndicator || hasCapWithCity || hasProvince || hasFacilityKeyword || hasSedeLabel || (hasHouseNumber && clean.length > 10);
}

/**
 * Estrae azienda e indirizzo pulito da una stringa composita di sede
 * (es. "DHL EXPRESS (Italy) Srl Via del Maggiolino, 80/82 00155 Roma Maggiolino (RM)")
 */
export function extractAziendaAndSede(raw: string): { azienda: string; sede: string } {
  const clean = raw
    .replace(/^(?:sede|indirizzo|luogo(?:\s+di\s+svolgimento)?|piattaforma|link(?:\s+piattaforma)?|url)\s*[:=-]\s*/i, '')
    .replace(/\s+/g, ' ')
    .trim();

  let azienda = '';
  const sede = clean;

  if (!isPlatformUrl(clean)) {
    const compMatch = clean.match(
      /^([A-Za-z0-9\s&().'-]+?\b(?:S\.?[Rr]\.?[Ll]\.?|S\.?[Pp]\.?[Aa]\.?|S\.?[Nn]\.?[Cc]\.?|S\.?[Aa]\.?[Ss]\.?|Inc\.?|Ltd\.?))\s+(.+)$/i
    );
    if (compMatch) {
      azienda = compMatch[1].trim();
    }
  }

  return { azienda, sede };
}

/**
 * Riconosce le intestazioni di colonna che NON rappresentano sessioni didattiche.
 * Tassativo: la colonna "Inserimento in piattaforma" (presente nei registri Excel dell'utente)
 * deve essere sempre esclusa dalle sessioni per non generare pagine aggiuntive con la data di inserimento!
 */
export function isExcludedColumnHeader(headerText: string): boolean {
  if (!headerText) return false;
  const h = headerText.toLowerCase().trim();
  // Non escludere una colonna esplicita Indirizzo/Piattaforma o Piattaforma/Sede
  if (/^(?:indirizzo\s*\/\s*piattaforma|piattaforma\s*\/\s*sede|sede\s*\/\s*piattaforma|piattaforma|link(?:\s+piattaforma)?|url(?:\s+piattaforma)?)$/i.test(h)) {
    return false;
  }
  return (
    // Inserimento piattaforma / caricamento / invio / questionari
    /\b(?:inserimento(?:\s+in\s+piattaforma)?|data\s+(?:di\s+)?inserimento|invio|inviato|caricamento|creazione|protocollo|approvazione|presentazione|richiesta|questionario(?:\s+gradimento)?|gradimento)\b/i.test(h) ||
    // Dati nascita (esclude SOLO luogo di nascita, NON il luogo del corso)
    /\b(?:nascita|nato|nasc|d\.?n\.?|comune\s*di\s*nascita|luogo\s*(?:di\s*)?nascita)\b/i.test(h) ||
    // Dati anagrafici e lavorativi allievo
    /\b(?:cognome|nome|nominativo|codice\s*fiscale|cf|matricola|badge|mansione|qualifica|livello|genere|sesso|residenza|domicilio|cap|citt[aà]|prov|provincia|mail|email|telefono|cellulare)\b/i.test(h) ||
    // Date non di lezione d'aula: attestato, rilascio, scadenza, fine piano, fine corso
    /\b(?:attestato|rilascio|scadenza|emissione|avvio\s*piano|fine\s*piano|fine\s*corso|data\s*fine|termine|chiusura|validit[aà]|comunicazione|assunzione|iscrizione)\b/i.test(h) ||
    // Totali, percentuali e frequenze
    /\b(?:totale|tot\.?|ore\s*totali|ore\s*effettuate|ore\s*effettive|ore\s*previste|ore\s*presenza|ore\s*frequenza|ore\s*assenza|assenze|frequenza|percentuale|%)\b/i.test(h) ||
    // Esiti, note, firme, contatori previsti/comunicati/effettivi
    /\b(?:note|esito|stato|idoneo|idoneit[aà]|firma|firme|firma\s*allievo|conferma|ricevuto|previsti|comunicati|effettivi|credenziali)\b/i.test(h)
  );
}

/**
 * Dati di default conformi al registro ufficiale (DHL / Ebilog / Anita Business)
 */
export const DEFAULT_REGISTER_DATA: RegisterCourseData = {
  titoloCorso: 'ADDETTI ALLA CONDUZIONE DI CARRELLI ELEVATORISEMOVENTI CONCONDUCENTE A BORDO',
  oreTotali: 12,
  codiceCorso: 'EBL1072014',
  numeroAzione: '259',
  periodo: '09/07/2026 e 10/07/2026',
  modalitaFormativa: 'PRESENZA',
  indirizzoSede: 'DHL EXPRESS (Italy) Srl Aeroporto Gabriele D Annunzio via aeroporto, 34 25018 Montichiari GTW (BS)',
  aziendaNome: 'DHL EXPRESS (ITALY) SRL',
  codicePianoFormativo: 'ID: 1.072',
  bandoAnno: 'BANDO PER LA FORMAZIONE DEI LAVORATORI DELLE AZIENDE ADERENTI 2026',
  docente: 'SALARIS GIANNI',
  tutor: '',
  coordinatore: 'OLIVIERI CONSUELO',
  responsabileProgetto: 'MELISE FRIGO PAOLA',
  sessioni: [
    {
      id: 'sess-1',
      data: '09/07/2026',
      ore: 3,
      orario: '10:00-13:00',
      fascia: 'MATTINO',
      docente: 'SALARIS GIANNI',
    },
    {
      id: 'sess-2',
      data: '09/07/2026',
      ore: 4,
      orario: '14:00-18:00',
      fascia: 'POMERIGGIO',
      docente: 'SALARIS GIANNI',
    },
    {
      id: 'sess-3',
      data: '10/07/2026',
      ore: 3,
      orario: '10:00-13:00',
      fascia: 'MATTINO',
      docente: 'SALARIS GIANNI',
    },
    {
      id: 'sess-4',
      data: '10/07/2026',
      ore: 2,
      orario: '14:00-16:00',
      fascia: 'POMERIGGIO',
      docente: 'SALARIS GIANNI',
    },
  ],
  partecipanti: [
    { id: 'all-1', cognome: 'CARLOMAGNO', nome: 'GIULIA', codiceFiscale: 'CRLGLI94P49G975O' },
    { id: 'all-2', cognome: 'BIANCHINI', nome: 'DARIO', codiceFiscale: 'BNCDRA71M09B157F' },
    { id: 'all-3', cognome: 'SYED', nome: 'ASHFAQ UL HASAN', codiceFiscale: 'SYDSFQ74B10Z236F' },
    { id: 'all-4', cognome: 'NEMBRINI', nome: 'PIERGIORGIO', codiceFiscale: 'NMBPGR86T09E884X' },
    { id: 'all-5', cognome: 'SANDOR', nome: 'LORENA ANDREA', codiceFiscale: 'SNDLNN93S55Z129W' },
    { id: 'all-6', cognome: 'MALANCA', nome: 'ALICE', codiceFiscale: 'MLNLCA92M70B157H' },
  ],
};

/**
 * Calcola la fascia oraria (MATTINO o POMERIGGIO) in base all'orario di inizio
 */
export function determineFascia(orarioStr: string): 'MATTINO' | 'POMERIGGIO' {
  const match = orarioStr.match(/(\d{1,2}):\d{2}/);
  if (match) {
    const startHour = parseInt(match[1], 10);
    if (startHour >= 13) return 'POMERIGGIO';
  }
  return 'MATTINO';
}

/**
 * Calcola la stringa del periodo formato da inizio e fine date delle sessioni
 */
export function calculatePeriodo(sessioni: RegisterSession[]): string {
  if (sessioni.length === 0) return '';
  const dateList = Array.from(new Set(sessioni.map((s) => s.data).filter(Boolean)));
  if (dateList.length === 1) return dateList[0];
  if (dateList.length === 2) return `${dateList[0]} e ${dateList[1]}`;
  return `dal ${dateList[0]} al ${dateList[dateList.length - 1]}`;
}

/**
 * Parser conforme a RFC 4180 per dati copiati da Excel:
 * Gestisce correttamente celle multi-riga con Alt+Enter racchiuse tra virgolette doppie,
 * sostituendo il ritorno a capo interno con uno spazio per mantenere integra la riga Excel!
 */
export function parseExcelTsvRows(rawText: string): string[][] {
  const normalized = rawText.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const rows: string[][] = [];
  let currentRow: string[] = [];
  let currentCell = '';
  let insideQuotes = false;

  for (let i = 0; i < normalized.length; i++) {
    const ch = normalized[i];

    if (ch === '"') {
      if (insideQuotes && normalized[i + 1] === '"') {
        currentCell += '"';
        i++;
      } else {
        insideQuotes = !insideQuotes;
      }
    } else if (ch === '\t' && !insideQuotes) {
      currentRow.push(currentCell.replace(/\s+/g, ' ').trim());
      currentCell = '';
    } else if (ch === '\n' && !insideQuotes) {
      currentRow.push(currentCell.replace(/\s+/g, ' ').trim());
      if (currentRow.some((c) => c.length > 0)) {
        rows.push(currentRow);
      }
      currentRow = [];
      currentCell = '';
    } else if (ch === '\n' && insideQuotes) {
      // Sostituisce l'a capo dentro una cella Excel (Alt+Enter) con uno spazio
      currentCell += ' ';
    } else {
      currentCell += ch;
    }
  }

  // Ultima cella / riga residua
  if (currentCell.length > 0 || currentRow.length > 0) {
    currentRow.push(currentCell.replace(/\s+/g, ' ').trim());
    if (currentRow.some((c) => c.length > 0)) {
      rows.push(currentRow);
    }
  }

  return rows;
}

/**
 * Parser specializzato e ultra-robusto per analizzare il blocco Excel del Registro Presenze:
 * - Supporta sia fogli con intestazione (N., Titolo, Data, Ore, Orario, Inserimento in piattaforma, Docente, Cognome, Nome, CF)
 *   sia selezioni di sole righe dati senza intestazione.
 * - Estrae correttamente e contestualmente sia le Sessioni Didattiche sia i Partecipanti, ANCHE QUANDO SONO SULLA STESSA RIGA!
 * - Esclude tassativamente colonne non didattiche come "Inserimento in piattaforma" (che contengono date come 03/07/2026 o 18/09/2026
 *   ma non costituiscono sessioni di docenza e generavano pagine duplicate).
 * - Identifica i partecipanti solo tramite validazione rigorosa del Codice Fiscale, evitando che nomi di 16 caratteri o sedi
 *   vengano interpretati erroneamente come allievi.
 */
export function parseRegisterExcelClipboard(rawText: string): Partial<RegisterCourseData> {
  const trimmed = rawText.trim();
  if (!trimmed) return {};

  const matrix = parseExcelTsvRows(trimmed);
  if (matrix.length === 0) return {};

  const result: Partial<RegisterCourseData> = {};
  const collectedDocenti: string[] = [];
  const collectedSedi: string[] = [];
  const addDocentiFromRaw = (rawVal: string) => {
    for (const d of parseDocentiList(rawVal)) {
      if (!collectedDocenti.some((x) => x.toLowerCase() === d.toLowerCase())) {
        collectedDocenti.push(d);
      }
    }
  };
  const addSedeFromRaw = (rawVal: string) => {
    const rawTrimmed = rawVal.replace(/\s+/g, ' ').trim();
    if (
      !rawTrimmed ||
      isLikelyCodiceFiscale(rawTrimmed) ||
      isDateFormat(rawTrimmed) ||
      /^\d+$/.test(rawTrimmed) ||
      /^[-–—/.,;:]+$/.test(rawTrimmed) ||
      /^n\/?[da]$/i.test(rawTrimmed)
    ) {
      return;
    }
    const ext = extractAziendaAndSede(rawTrimmed);
    const cleanSede = ext.sede.replace(/\s+/g, ' ').trim();
    if (
      !cleanSede ||
      isLikelyCodiceFiscale(cleanSede) ||
      isDateFormat(cleanSede) ||
      /^\d+$/.test(cleanSede) ||
      /^[-–—/.,;:]+$/.test(cleanSede) ||
      /^n\/?[da]$/i.test(cleanSede)
    ) {
      return;
    }
    if (ext.azienda && !result.aziendaNome) {
      result.aziendaNome = ext.azienda.toUpperCase();
    }
    const key = cleanSede.toLowerCase();
    if (!collectedSedi.some((x) => x.toLowerCase() === key)) {
      collectedSedi.push(cleanSede);
    }
  };
  const isLikelyColumnHeaderCell = (val: string) =>
    /^(?:n\.|titolo|ore(?:\s*totali)?|codice|data|orario|inserimento|modalit[aà]?|indirizzo|piattaforma|sede|luogo|link|url|docent[ei]|cognome|nome|codice\s*fiscale|cf|azienda|ragione\s*sociale)\b/i.test(
      val.trim()
    );
  const extractedSessions: RegisterSession[] = [];
  const extractedParticipants: RegisterParticipant[] = [];
  const participantCfSet = new Set<string>();
  const participantNamesSet = new Set<string>();
  const sessionKeysSet = new Set<string>();

  // 1. Scansione preliminare per eventuali righe chiave-valore esplicite (es. "Titolo Corso: ...")
  for (const row of matrix) {
    const fullRowText = row.join(' ').replace(/\s+/g, ' ').trim();
    const cell0 = (row[0] || '').trim();
    const cell1 = (row[1] || '').trim();

    const isKeyValueRow = row.length === 2 && cell0 && cell1 && (/[:=-]$/.test(cell0) || !isLikelyColumnHeaderCell(cell1));
    if (isKeyValueRow) {
      if (!result.titoloCorso && /^(?:titolo(?:\s+dell['’]azione(?:\s+formativa)?)?|titolo\s+azione(?:\s+formativa)?|titolo\s+(?:del\s+)?corso|azione\s+formativa|denominazione(?:\s+corso)?|nome\s+corso|corso)\s*[:=-]?$/i.test(cell0)) {
        result.titoloCorso = cell1.replace(/^(?:titolo|titolo\s+corso|corso)\s*[:=-]\s*/i, '').trim();
      }
      if (!result.codiceCorso && /^(?:codice|codice\s+corso|cod\.?\s*corso|codice\s+azione|id\s+corso|avviso|piano)\s*[:=-]?$/i.test(cell0)) {
        result.codiceCorso = cell1.replace(/^(?:codice|cod\.?)\s*[:=-]\s*/i, '').trim().toUpperCase();
      }
      if (/^(?:docent[ei]|formator[ei]|trainer|insegnant[ei]|istruttori?)\s*[:=-]?$/i.test(cell0)) {
        addDocentiFromRaw(cell1);
      }
      if (/^(?:sede|luogo|indirizzo|sede\s+corso|sede\s+di\s+svolgimento(?:\s+(?:del\s+)?corso)?|piattaforma|piattaforma\s*\/\s*sede|sede\s*\/\s*piattaforma|indirizzo\s*\/\s*piattaforma|link(?:\s+piattaforma)?|url(?:\s+piattaforma)?)\s*[:=-]?$/i.test(cell0)) {
        addSedeFromRaw(cell1);
      }
      if (!result.aziendaNome && /^(?:azienda|ragione\s+sociale)\s*[:=-]?$/i.test(cell0)) {
        result.aziendaNome = cell1.toUpperCase();
      }
      if (!result.modalitaFormativa && /^(?:modalit[aà]|modalita(?:\s+formativa)?)\s*[:=-]?$/i.test(cell0) && MODALITA_FORMATIVA_REGEX.test(cell1)) {
        result.modalitaFormativa = cell1.toUpperCase();
      }
    }

    const eblMatch = fullRowText.match(/\b(EBL\w+)\b/i);
    if (eblMatch && !result.codiceCorso) {
      result.codiceCorso = eblMatch[1].toUpperCase();
    }
  }

  // 2. Analisi della struttura a colonne: ricerca dell'intestazione o inferenza automatica
  let headerRowIndex = -1;
  let colIdxTitolo = -1;
  let colIdxOreTotali = -1;
  let colIdxCodice = -1;
  let colIdxSessionDate = -1;
  let colIdxSessionOre = -1;
  let colIdxSessionOrario = -1;
  let colIdxModalita = -1;
  let colIdxSede = -1;
  let colIdxDocente = -1;
  let colIdxCognome = -1;
  let colIdxNome = -1;
  let colIdxCf = -1;
  const excludedColumnIndices = new Set<number>();

  // Cerca riga di intestazione (contiene indicatori noti come Titolo, Codice, Data, Ore, Orario, Cognome, Nome, CF)
  for (let r = 0; r < matrix.length; r++) {
    const parts = matrix[r];
    const matchCount = parts.filter((p) =>
      /^(?:n\.|titolo|ore\s*totali|codice|data|ore|orario|inserimento|modalit|indirizzo|piattaforma|sede|luogo|link|url|docente|cognome|nome|codice\s*fiscale|cf)\b/i.test(p.trim())
    ).length;

    if (matchCount >= 2) {
      headerRowIndex = r;
      parts.forEach((p, idx) => {
        const h = p.trim().toLowerCase();
        if (isExcludedColumnHeader(p)) {
          excludedColumnIndices.add(idx);
        }
        if (/^(?:titolo|titolo\s+azione|titolo\s+corso|azione\s+formativa|denominazione)\b/i.test(h)) {
          colIdxTitolo = idx;
        } else if (/^(?:ore\s*totali|totale\s*ore|durata\s*totale)\b/i.test(h)) {
          colIdxOreTotali = idx;
        } else if (/^(?:codice(?:\s+corso|\s+azione)?|cod\.?\s*corso)\b/i.test(h)) {
          colIdxCodice = idx;
        } else if (/^(?:data|data\s+lezione|giorno)\b/i.test(h) && !isExcludedColumnHeader(p)) {
          colIdxSessionDate = idx;
        } else if (/^(?:ore|durata|ore\s+lezione)$/i.test(h) && !/totali|previste|effettive/i.test(h)) {
          colIdxSessionOre = idx;
        } else if (/^(?:orario|orari|fascia\s*oraria)\b/i.test(h)) {
          colIdxSessionOrario = idx;
        } else if (/^(?:modalit[aà]|modalita(?:\s+formativa)?)\b/i.test(h)) {
          colIdxModalita = idx;
        } else if (
          colIdxSede === -1 &&
          !isExcludedColumnHeader(p) &&
          !/\b(?:e-?mail|mail|pec|residenza|domicilio|nascita)\b/i.test(h) &&
          /^(?:indirizzo|sede|luogo|luogo\s*(?:di\s*)?svolgimento|citt[aà]|localit[aà]|indirizzo\s*\/\s*piattaforma|piattaforma\s*\/\s*sede|sede\s*\/\s*piattaforma|piattaforma|link(?:\s+(?:piattaforma|aula|lezione|corso|telepresenza|teams|zoom|meet))?|url(?:\s+(?:piattaforma|lezione))?|aula\s*(?:\/\s*piattaforma|virtuale))\b/i.test(h)
        ) {
          colIdxSede = idx;
        } else if (/^(?:docent[ei]|formator[ei]|trainer|nominativo\s+docent[ei])\b/i.test(h)) {
          colIdxDocente = idx;
        } else if (/^cognome\b/i.test(h)) {
          colIdxCognome = idx;
        } else if (/^nome\b/i.test(h)) {
          colIdxNome = idx;
        } else if (/^(?:codice\s*fiscale|cf)\b/i.test(h)) {
          colIdxCf = idx;
        }
      });
      break;
    }
  }

  // Fallback per selezione di una sola colonna con intestazione esplicita (es. solo colonna "SEDE" copiata)
  if (headerRowIndex === -1 && matrix.length >= 2 && matrix[0].length === 1) {
    const singleHeader = (matrix[0][0] || '').trim();
    if (/^(?:sede(?:\s+(?:di\s+)?svolgimento(?:\s+(?:del\s+)?corso)?|\s+corso)?|indirizzo(?:\s*\/\s*piattaforma)?|piattaforma(?:\s*\/\s*sede)?|sede\s*\/\s*piattaforma)$/i.test(singleHeader)) {
      headerRowIndex = 0;
      colIdxSede = 0;
    }
  }

  // 3. Se NON c'è intestazione (o mancano colonne chiave), inferiamo la mappatura dal contenuto delle celle:
  if (headerRowIndex === -1 || colIdxSessionDate === -1 || colIdxCf === -1) {
    // 3a. Trova colonna Codice Fiscale (prima cerca CF completi a 16 caratteri, poi fallback su CF incompleti 15/12-17 caratteri)
    if (colIdxCf === -1) {
      for (let c = 0; c < 30; c++) {
        let validCfCount = 0;
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          if (isCodiceFiscale(matrix[r][c])) validCfCount++;
        }
        if (validCfCount >= 1) {
          colIdxCf = c;
          if (colIdxNome === -1 && c >= 1) colIdxNome = c - 1;
          if (colIdxCognome === -1 && c >= 2) colIdxCognome = c - 2;
          break;
        }
      }
    }

    if (colIdxCf === -1) {
      for (let c = 0; c < 30; c++) {
        let likelyCfCount = 0;
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          if (isLikelyCodiceFiscale(matrix[r][c])) likelyCfCount++;
        }
        if (likelyCfCount >= 1) {
          colIdxCf = c;
          if (colIdxNome === -1 && c >= 1) colIdxNome = c - 1;
          if (colIdxCognome === -1 && c >= 2) colIdxCognome = c - 2;
          break;
        }
      }
    }

    // 3b. Trova colonna Orario (es. "10:00-13:00", "09:00 - 13:00" o "13:15-17-15")
    if (colIdxSessionOrario === -1) {
      for (let c = 0; c < 30; c++) {
        let orarioCount = 0;
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          const val = matrix[r][c] || '';
          if (extractNormalizedTimeRange(val)) {
            orarioCount++;
          }
        }
        if (orarioCount >= 1) {
          colIdxSessionOrario = c;
          // Tipicamente nel foglio DHL/Ebilog:
          // c-2 = Data (es. 09/07/2026), c-1 = Ore (es. 3), c = Orario (10:00-13:00)
          // c+1 = Inserimento in piattaforma (es. 03/07/2026 o 18/09/2026) -> DA ESCLUDERE!
          if (colIdxSessionOre === -1 && c >= 1) colIdxSessionOre = c - 1;
          if (colIdxSessionDate === -1 && c >= 2) colIdxSessionDate = c - 2;
          // Esclude la colonna successiva dell'orario (Inserimento in piattaforma)
          excludedColumnIndices.add(c + 1);
          break;
        }
      }
    }

    // 3c. Trova colonna Data se ancora non trovata
    if (colIdxSessionDate === -1) {
      for (let c = 0; c < 30; c++) {
        if (excludedColumnIndices.has(c) || c === colIdxSessionOrario || c === colIdxCf) continue;
        let dateCount = 0;
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          const val = matrix[r][c] || '';
          if (isDateFormat(val)) {
            const norm = normalizeItalianDate(val);
            const yr = parseInt(norm.split('/')[2] || '0', 10);
            if (yr >= 2024 && yr <= 2035) dateCount++;
          }
        }
        if (dateCount >= 1) {
          colIdxSessionDate = c;
          break;
        }
      }
    }

    // 3d. Trova colonna Codice Corso (EBL...)
    if (colIdxCodice === -1) {
      for (let c = 0; c < 30; c++) {
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          if (/\b(EBL\w+)\b/i.test(matrix[r][c] || '')) {
            colIdxCodice = c;
            break;
          }
        }
        if (colIdxCodice !== -1) break;
      }
    }

    // 3e. Se manca intestazione ma c'è il codice EBL..., inferisci PRIMA Ore Totali (col precedente) e Titolo Corso
    if (headerRowIndex === -1 && colIdxCodice >= 1) {
      if (colIdxOreTotali === -1) {
        const prevCol = colIdxCodice - 1;
        const firstVal = (matrix[0]?.[prevCol] || '').trim();
        if (/^\d{1,3}$/.test(firstVal)) {
          const n = parseInt(firstVal, 10);
          if (n >= 1 && n <= 300) {
            colIdxOreTotali = prevCol;
          }
        }
      }
      if (colIdxTitolo === -1) {
        for (let c = 0; c < colIdxCodice; c++) {
          if (c === colIdxOreTotali || c === colIdxCf || c === colIdxCognome || c === colIdxNome) continue;
          const val = (matrix[0]?.[c] || '').trim();
          if (
            val.length >= 4 &&
            !/^\d+$/.test(val) &&
            !isDateFormat(val) &&
            !isLikelyCodiceFiscale(val) &&
            !isPlatformUrl(val) &&
            !isAddress(val) &&
            !isCompanyName(val) &&
            !MODALITA_FORMATIVA_REGEX.test(val)
          ) {
            colIdxTitolo = c;
            break;
          }
        }
      }
    }

    // 3f. Trova colonna Modalità
    if (colIdxModalita === -1) {
      for (let c = 0; c < 30; c++) {
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          if (MODALITA_FORMATIVA_REGEX.test((matrix[r][c] || '').trim())) {
            colIdxModalita = c;
            break;
          }
        }
        if (colIdxModalita !== -1) break;
      }
    }

    // 3g. Trova colonna Sede / Piattaforma (dopo aver escluso Titolo, Ore, Codice e Modalità)
    if (colIdxSede === -1) {
      const skipCols = new Set([
        colIdxCf,
        colIdxCognome,
        colIdxNome,
        colIdxCodice,
        colIdxSessionDate,
        colIdxSessionOrario,
        colIdxOreTotali,
        colIdxTitolo,
        colIdxModalita,
      ]);
      // Passaggio 1: cerca colonna con URL piattaforma (https://..., www...., teams/zoom/meet/fad...)
      for (let c = 0; c < 30; c++) {
        if (skipCols.has(c) || excludedColumnIndices.has(c)) continue;
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          if (isPlatformUrl(matrix[r][c] || '')) {
            colIdxSede = c;
            break;
          }
        }
        if (colIdxSede !== -1) break;
      }
    }
    if (colIdxSede === -1) {
      const skipCols = new Set([
        colIdxCf,
        colIdxCognome,
        colIdxNome,
        colIdxCodice,
        colIdxSessionDate,
        colIdxSessionOrario,
        colIdxOreTotali,
        colIdxTitolo,
        colIdxModalita,
      ]);
      // Passaggio 2: cerca colonna con indirizzo fisico
      for (let c = 0; c < 30; c++) {
        if (skipCols.has(c) || excludedColumnIndices.has(c)) continue;
        for (let r = 0; r < matrix.length; r++) {
          if (r === headerRowIndex) continue;
          if (isAddress(matrix[r][c] || '')) {
            colIdxSede = c;
            break;
          }
        }
        if (colIdxSede !== -1) break;
      }
    }
  }

  // 4. ESTRAZIONE DATI RIGA PER RIGA
  const startRow = headerRowIndex !== -1 ? headerRowIndex + 1 : 0;

  for (let r = startRow; r < matrix.length; r++) {
    const parts = matrix[r];
    if (!parts || parts.length === 0 || !parts.some((p) => p.trim().length > 0)) {
      continue;
    }

    // A. ESTRAZIONE CORSO (Dati generali)
    if (!result.numeroAzione && parts[0] && /^\d+$/.test(parts[0].trim())) {
      result.numeroAzione = parts[0].trim();
    }

    if (!result.codiceCorso && colIdxCodice !== -1 && parts[colIdxCodice]) {
      const match = parts[colIdxCodice].match(/\b(EBL\w+)\b/i);
      if (match) result.codiceCorso = match[1].toUpperCase();
    }

    if (!result.titoloCorso && colIdxTitolo !== -1 && parts[colIdxTitolo]) {
      const t = parts[colIdxTitolo].trim();
      if (t.length >= 2 && !/^\d+$/.test(t) && !isDateFormat(t) && !isLikelyCodiceFiscale(t)) {
        result.titoloCorso = t;
      }
    }

    if (result.oreTotali === undefined && colIdxOreTotali !== -1 && parts[colIdxOreTotali]) {
      const ot = parseInt(parts[colIdxOreTotali].trim(), 10);
      if (!isNaN(ot) && ot > 0 && ot <= 300) {
        result.oreTotali = ot;
      }
    }

    if (colIdxSede !== -1 && parts[colIdxSede]) {
      addSedeFromRaw(parts[colIdxSede]);
    }

    if (!result.modalitaFormativa && colIdxModalita !== -1 && parts[colIdxModalita]) {
      const m = parts[colIdxModalita].trim().toUpperCase();
      if (MODALITA_FORMATIVA_REGEX.test(m)) {
        result.modalitaFormativa = m;
      }
    }

    if (colIdxDocente !== -1 && parts[colIdxDocente]) {
      addDocentiFromRaw(parts[colIdxDocente]);
    }

    // Se non ancora trovati tramite colonna fissa, cerca nelle celle
    for (let c = 0; c < parts.length; c++) {
      const val = parts[c]?.trim();
      if (!val) continue;

      if (!result.codiceCorso && /\b(EBL\w+)\b/i.test(val)) {
        const m = val.match(/\b(EBL\w+)\b/i);
        if (m) result.codiceCorso = m[1].toUpperCase();
      }

      if (colIdxSede === -1) {
        const foundUrl = extractPlatformUrl(val);
        if (foundUrl) {
          addSedeFromRaw(extractAziendaAndSede(val).sede || foundUrl);
        } else if (isAddress(val)) {
          addSedeFromRaw(val);
        }
      }

      if (!result.aziendaNome && isCompanyName(val) && !isAddress(val)) {
        result.aziendaNome = val.toUpperCase();
      }

      if (!result.modalitaFormativa && MODALITA_FORMATIVA_REGEX.test(val)) {
        result.modalitaFormativa = val.toUpperCase();
      }

      // Riconoscimento Titolo Corso flessibile (es. "AGGIORNAMENTO ADDETTI...", "ADDETTI ALLA CONDUZIONE...")
      if (!result.titoloCorso &&
          c !== colIdxSede &&
          val.length >= 8 &&
          !isAddress(val) &&
          !isCompanyName(val) &&
          !isLikelyCodiceFiscale(val) &&
          !isDateFormat(val) &&
          !/^\d+$/.test(val) &&
          !extractNormalizedTimeRange(val) &&
          !/\d{1,2}[:.]\d{2}/.test(val) &&
          !MODALITA_FORMATIVA_REGEX.test(val) &&
          !/^(?:RICEVUTO|CONFERMATO)$/i.test(val)) {
        if (/\b(?:corso|addetti|formazione|sicurezza|aggiornamento|carrelli|antincendio|primo\s*soccorso|rls|rspp|preposti|dirigenti|haccp|blsd)\b/i.test(val)) {
          result.titoloCorso = val.replace(/^(?:titolo(?:\s+corso|\s+azione)?)\s*[:=-]\s*/i, '').trim();
        }
      }

      // Docente (supporta anche celle con 2 nomi es. "COGNOME NOME E COGNOME NOME" senza intestazione)
      const isNonDocenteColumn =
        excludedColumnIndices.has(c) ||
        c === colIdxCognome ||
        c === colIdxNome ||
        c === colIdxCf ||
        c === colIdxTitolo ||
        c === colIdxSede ||
        c === colIdxCodice ||
        c === colIdxModalita;

      if (
        colIdxDocente === -1 &&
        !isNonDocenteColumn &&
        collectedDocenti.length === 0 &&
        val !== result.titoloCorso &&
        !collectedSedi.some((s) => s.toLowerCase() === val.toLowerCase()) &&
        !isAddress(val) &&
        !isCompanyName(val) &&
        !isLikelyCodiceFiscale(val) &&
        !isDateFormat(val) &&
        !/^\d+$/.test(val) &&
        !extractNormalizedTimeRange(val) &&
        !/\d{1,2}[:.]\d{2}/.test(val) &&
        !MODALITA_FORMATIVA_REGEX.test(val)
      ) {
        const candidateDocenti = parseDocentiList(val);
        const allValid =
          candidateDocenti.length >= 1 &&
          candidateDocenti.length <= 4 &&
          candidateDocenti.every((d) => {
            const words = d.split(/\s+/).filter(Boolean);
            return (
              words.length >= 2 &&
              words.length <= 4 &&
              /^[A-Za-zÀ-ÿ\s'-]+$/.test(d) &&
              d.length >= 4 &&
              d.length <= 35 &&
              !/\b(?:presenza|telepresenza|videoconferenza|fad|aula|dhl|ebilog|bando|corso|addetti|ricevuto|confermato|effettivi|previsti)\b/i.test(d)
            );
          });
        if (allValid) {
          addDocentiFromRaw(val);
        }
      }
    }

    // B. ESTRAZIONE SESSIONI DIDATTICHE
    // Leggiamo la sessione didattica se presente su questa riga
    let sessDate = '';
    let sessOre = 0;
    let sessOrario = '';

    if (colIdxSessionDate !== -1 && parts[colIdxSessionDate]) {
      const rawD = parts[colIdxSessionDate].trim();
      if (isDateFormat(rawD)) {
        const normD = normalizeItalianDate(rawD);
        const yr = parseInt(normD.split('/')[2] || '0', 10);
        if (yr >= 2024 && yr <= 2035) {
          sessDate = normD;
        }
      }
    }

    if (colIdxSessionOrario !== -1 && parts[colIdxSessionOrario]) {
      const normalizedTime = extractNormalizedTimeRange(parts[colIdxSessionOrario].trim());
      if (normalizedTime) {
        sessOrario = normalizedTime;
      }
    }

    if (colIdxSessionOre !== -1 && parts[colIdxSessionOre]) {
      const oreNum = parseInt(parts[colIdxSessionOre].trim(), 10);
      if (!isNaN(oreNum) && oreNum >= 1 && oreNum <= 12) {
        sessOre = oreNum;
      }
    }

    // Se la riga non aveva colonna fissa per l'orario, cerchiamo un orario esplicito sulla riga
    if (sessDate && !sessOrario) {
      for (let c = 0; c < parts.length; c++) {
        if (c === colIdxSessionDate || excludedColumnIndices.has(c)) continue;
        const normalizedTime = extractNormalizedTimeRange(parts[c] || '');
        if (normalizedTime) {
          sessOrario = normalizedTime;
          break;
        }
      }
    }

    // Se abbiamo trovato una sessione valida:
    if (sessDate) {
      const fascia = sessOrario ? determineFascia(sessOrario) : 'MATTINO';
      const finalOrario = sessOrario || (fascia === 'MATTINO' ? '09:00-13:00' : '14:00-18:00');
      const finalOre = sessOre > 0 ? sessOre : 4;
      const key = `${sessDate}_${finalOrario}`;

      if (!sessionKeysSet.has(key)) {
        sessionKeysSet.add(key);
        const rowDocenti =
          colIdxDocente !== -1 && parts[colIdxDocente] ? parseDocentiList(parts[colIdxDocente]) : [];
        extractedSessions.push({
          id: `sess-${extractedSessions.length + 1}`,
          data: sessDate,
          ore: finalOre,
          orario: finalOrario,
          fascia,
          docente: rowDocenti.join(', '),
        });
      }
    }

    // C. ESTRAZIONE PARTECIPANTE SULLA STESSA RIGA
    let foundCf = '';
    let foundCognome = '';
    let foundNome = '';
    let matchedViaColumnLayout = false;

    // Metodo 1: dalle colonne identificate (supporta CF a 16 caratteri, CF incompleti a 15 caratteri, o righe con solo Cognome+Nome)
    if (colIdxCf !== -1) {
      const cfCell = (parts[colIdxCf] || '').trim();
      const cognomeCell = colIdxCognome !== -1 ? (parts[colIdxCognome] || '').trim() : '';
      const nomeCell = colIdxNome !== -1 ? (parts[colIdxNome] || '').trim() : '';

      if (isLikelyCodiceFiscale(cfCell)) {
        foundCf = cfCell.replace(/\s+/g, '').toUpperCase();
        foundCognome = cognomeCell.toUpperCase();
        foundNome = nomeCell.toUpperCase();
        matchedViaColumnLayout = true;
      } else if (cognomeCell && nomeCell) {
        // Anche se il CF in Excel è mancante o troppo corto/errato, non perdere l'allievo se Cognome e Nome sono valorizzati nella colonna corretta
        const cleanCfCandidate = cfCell.replace(/\s+/g, '').toUpperCase();
        foundCf = /^[A-Z0-9]{6,17}$/i.test(cleanCfCandidate) && /\d/.test(cleanCfCandidate) ? cleanCfCandidate : '';
        foundCognome = cognomeCell.toUpperCase();
        foundNome = nomeCell.toUpperCase();
        matchedViaColumnLayout = true;
      }
    }

    // Metodo 2: scansione di tutte le celle per Codice Fiscale (prima completo 16, poi parziale 15/12-17)
    if (!matchedViaColumnLayout) {
      let cfIdx = parts.findIndex((p) => isCodiceFiscale(p));
      if (cfIdx === -1) {
        cfIdx = parts.findIndex((p) => isLikelyCodiceFiscale(p));
      }
      if (cfIdx !== -1) {
        foundCf = parts[cfIdx].replace(/\s+/g, '').toUpperCase();
        // Cerca a ritroso prima del CF cognome e nome
        const prevTokens: string[] = [];
        for (let c = cfIdx - 1; c >= 0; c--) {
          const val = parts[c]?.trim();
          if (!val) continue;
          if (isAddress(val) || isCompanyName(val) || isDateFormat(val) || /^\d{1,2}[:.]\d{2}/.test(val)) break;
          prevTokens.unshift(val);
          if (prevTokens.length >= 2) break;
        }

        if (prevTokens.length >= 2) {
          foundCognome = prevTokens[0].toUpperCase();
          foundNome = prevTokens[1].toUpperCase();
        } else if (prevTokens.length === 1) {
          const words = prevTokens[0].split(/\s+/).filter(Boolean);
          foundCognome = words[0]?.toUpperCase() || '';
          foundNome = words.slice(1).join(' ').toUpperCase() || '';
        }
      }
    }

    // Validazione partecipante: non deve essere azienda, indirizzo, intestazione o contenere cifre nel cognome
    if (foundCognome && (foundCf || (matchedViaColumnLayout && foundNome))) {
      const isHeaderOrNoise = /^(?:cognome|nome|nominativo|allievo|partecipante|totale|note|codice\s*fiscale|cf)$/i.test(foundCognome) ||
        /^(?:cognome|nome|nominativo|allievo|partecipante|totale|note)$/i.test(foundNome);
      const isValid =
        !isHeaderOrNoise &&
        !isAddress(foundCognome) &&
        !isCompanyName(foundCognome) &&
        !/\d/.test(foundCognome) &&
        !/\d/.test(foundNome) &&
        !MODALITA_FORMATIVA_REGEX.test(foundCognome) &&
        !/\b(?:presenza|telepresenza|fad|aula|ricevuto|ebilog|dhl|aggiornamento|antincendio)\b/i.test(foundCognome) &&
        (isLikelyCodiceFiscale(foundCf) || !/\bcorso\b/i.test(foundCognome));

      const fullNameKey = `${foundCognome} ${foundNome}`.toLowerCase();
      const isDuplicate = foundCf ? participantCfSet.has(foundCf) : participantNamesSet.has(fullNameKey);

      if (isValid && !isDuplicate) {
        if (foundCf) {
          participantCfSet.add(foundCf);
        }
        extractedParticipants.push({
          id: `all-${extractedParticipants.length + 1}`,
          cognome: foundCognome,
          nome: foundNome,
          codiceFiscale: foundCf,
        });
        participantNamesSet.add(fullNameKey);
        if (foundNome) {
          participantNamesSet.add(`${foundNome} ${foundCognome}`.toLowerCase());
        }
      }
    }
  }

  // Sedi di svolgimento raccolte dalla colonna SEDE (una per cella, deduplicate)
  if (collectedSedi.length > 0) {
    result.indirizzoSede = collectedSedi.join(' / ');
  }

  // Se abbiamo trovato partecipanti, verifichiamo che nessun docente sia in realtà un allievo
  const filteredDocenti = collectedDocenti.filter((d) => !participantNamesSet.has(d.toLowerCase()));
  if (filteredDocenti.length > 0) {
    result.docente = filteredDocenti.join(', ');
  }

  // Risultati allievi e sessioni
  if (extractedParticipants.length > 0) {
    result.partecipanti = extractedParticipants;
  }

  if (extractedSessions.length > 0) {
    result.sessioni = extractedSessions;
    if (result.oreTotali === undefined || result.oreTotali === 0) {
      result.oreTotali = extractedSessions.reduce((acc, s) => acc + s.ore, 0);
    }
    result.periodo = calculatePeriodo(extractedSessions);
  }

  // Assegna i docenti del corso alle sessioni che non hanno un docente specifico
  if (result.docente && result.sessioni) {
    result.sessioni.forEach((s) => {
      if (!s.docente) s.docente = result.docente;
    });
  }

  return result;
}
