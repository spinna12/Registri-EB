/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface ParsedParticipant {
  id: string;
  cognome: string;
  nome: string;
  codiceFiscale: string;
  dataFineCorso: string;
  luogoNascitaCustom?: string;
}

export interface ParsedClipboardRow {
  cognome: string;
  nome: string;
  codiceFiscale: string;
  dataFineCorso?: string;
}

export const DEFAULT_DATA_FINE_CORSO = '17/08/2026';

const ITALIAN_MONTHS_MAP: Record<string, string> = {
  gen: '01', gennaio: '01',
  feb: '02', febbraio: '02',
  mar: '03', marzo: '03',
  apr: '04', aprile: '04',
  mag: '05', maggio: '05',
  giu: '06', giugno: '06',
  lug: '07', luglio: '07',
  ago: '08', agosto: '08',
  set: '09', sett: '09', settembre: '09',
  ott: '10', ottobre: '10',
  nov: '11', novembre: '11',
  dic: '12', dicembre: '12',
  jan: '01', january: '01',
  may: '05',
  jun: '06', june: '06',
  jul: '07', july: '07',
  aug: '08', august: '08',
  sep: '09', september: '09',
  oct: '10', october: '10',
  dec: '12', december: '12',
};

/**
 * Normalizza una data copiata da Excel (in qualsiasi formato) nello standard italiano DD/MM/YYYY
 */
export function normalizeItalianDate(raw: string): string {
  if (!raw) return '';
  let s = raw.trim().replace(/^["']|["']$/g, '').trim();
  if (!s) return '';

  // Rimuove eventuale orario allegato da Excel (es. "17/08/2026 00:00:00" o "2026-08-17T00:00:00")
  s = s.replace(/[\s,T]+\d{1,2}:\d{2}(:\d{2})?(\.\d+)?(Z|[+-]\d{2}:?\d{2})?$/i, '').trim();

  // YYYY-MM-DD o YYYY/MM/DD o YYYY.MM.DD
  const isoMatch = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/);
  if (isoMatch) {
    const [, y, m, d] = isoMatch;
    return `${d.padStart(2, '0')}/${m.padStart(2, '0')}/${y}`;
  }

  // DD/MM/YYYY o DD-MM-YYYY o DD.MM.YYYY o DD/MM/YY
  const itMatch = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/);
  if (itMatch) {
    const [, d, m, y] = itMatch;
    const fullYear = y.length === 2 ? (parseInt(y, 10) > 50 ? `19${y}` : `20${y}`) : y;
    return `${d.padStart(2, '0')}/${m.padStart(2, '0')}/${fullYear}`;
  }

  // Formato testuale mese (es. "17-ago-2026", "17 ago 2026", "17 agosto 2026")
  const textMonthMatch = s.match(/^(\d{1,2})[-\/\s.]+([A-Za-z]+)[-\/\s.]+(\d{2,4})$/);
  if (textMonthMatch) {
    const [, d, monthStr, y] = textMonthMatch;
    const monthKey = monthStr.toLowerCase();
    const foundEntry = Object.entries(ITALIAN_MONTHS_MAP).find(([k]) => monthKey.startsWith(k));
    if (foundEntry) {
      const m = foundEntry[1];
      const fullYear = y.length === 2 ? (parseInt(y, 10) > 50 ? `19${y}` : `20${y}`) : y;
      return `${d.padStart(2, '0')}/${m}/${fullYear}`;
    }
  }

  // Numero seriale data Excel (es. 46251 per anno 2026)
  if (/^\d{5}$/.test(s)) {
    const serial = parseInt(s, 10);
    if (serial >= 30000 && serial <= 60000) {
      const utcDays = serial - 25569;
      const date = new Date(utcDays * 86400 * 1000);
      if (!isNaN(date.getTime())) {
        const d = String(date.getUTCDate()).padStart(2, '0');
        const m = String(date.getUTCMonth() + 1).padStart(2, '0');
        const y = date.getUTCFullYear();
        return `${d}/${m}/${y}`;
      }
    }
  }

  return s;
}

/**
 * Riconosce se una stringa è in formato data (DD/MM/YYYY, YYYY-MM-DD, ecc.)
 */
export function isDateFormat(val: string): boolean {
  if (!val) return false;
  const norm = normalizeItalianDate(val);
  return /^\d{2}\/\d{2}\/\d{4}$/.test(norm);
}

/**
 * Analizza una singola riga di testo copiata da Excel o inserita manualmente.
 */
export function parseExcelSingleLine(
  raw: string,
  fallbackDate: string = DEFAULT_DATA_FINE_CORSO
): { cognome: string; nome: string; codiceFiscale: string; dataFineCorso: string } | null {
  const line = raw.trim();
  if (!line) return null;

  // 1. Righe con delimitatore tab (\t), punto e virgola (;) o virgola (,)
  let parts: string[] = [];
  if (line.includes('\t')) {
    parts = line.split('\t').map((p) => p.trim());
  } else if (line.includes(';')) {
    parts = line.split(';').map((p) => p.trim());
  } else if (line.includes(',') && !line.includes('  ')) {
    parts = line.split(',').map((p) => p.trim());
  }

  if (parts.length >= 2) {
    // Se ci sono 3 o 4 colonne separate da tab o punto e virgola:
    // Schema classico Excel DHL: [0] Cognome, [1] Nome, [2] Codice Fiscale, [3] eventuale Data
    if (parts.length >= 3) {
      const col0 = parts[0];
      const col1 = parts[1];
      const col2Clean = parts[2].replace(/\s+/g, '').toUpperCase();
      const col3 = parts[3] ? normalizeItalianDate(parts[3]) : '';

      // Verifica se col2 è effettivamente il CF (16 o 15 caratteri con cifre)
      if (/^(?=.*\d)[A-Z0-9]{15,16}$/i.test(col2Clean)) {
        return {
          cognome: col0,
          nome: col1,
          codiceFiscale: col2Clean,
          dataFineCorso: col3 || fallbackDate,
        };
      }
    }

    // Altrimenti scansiona le parti per identificare CF, Data e Nomi
    let cf = '';
    let date = '';
    const nameTokens: string[] = [];

    for (const part of parts) {
      const clean = part.replace(/\s+/g, '');
      if (!cf && /^(?=.*\d)[A-Za-z0-9]{15,16}$/i.test(clean)) {
        cf = clean.toUpperCase();
      } else if (!date && isDateFormat(part)) {
        date = normalizeItalianDate(part);
      } else if (part.length > 0) {
        nameTokens.push(part);
      }
    }

    if (cf || nameTokens.length > 0) {
      let cognome = '';
      let nome = '';

      if (nameTokens.length >= 2) {
        cognome = nameTokens[0];
        nome = nameTokens.slice(1).join(' ');
      } else if (nameTokens.length === 1) {
        const words = nameTokens[0].split(/\s+/).filter(Boolean);
        cognome = words[0] || '';
        nome = words.slice(1).join(' ') || '';
      }

      return {
        cognome,
        nome,
        codiceFiscale: cf,
        dataFineCorso: date || fallbackDate,
      };
    }
  }

  // 2. Fallback con regex: ricerca del Codice Fiscale di 16 o 15 caratteri ovunque nella riga
  const cfMatch = line.match(/\b([A-Za-z]{6}[0-9LMNP-Vlmnp-v]{2}[A-EHLMPR-Ta-ehlmpr-t][0-9LMNP-Vlmnp-v]{2}[A-Za-z][0-9LMNP-Vlmnp-v]{3}[A-Za-z]?)\b/);
  if (cfMatch) {
    const cf = cfMatch[1].toUpperCase();
    let remaining = line.replace(cfMatch[0], '').trim();

    // Cerca eventuale data
    let date = '';
    const dateMatch = remaining.match(/(\d{4}[-\/.]\d{1,2}[-\/.]\d{1,2}|\d{1,2}[-\/.]\d{1,2}[-\/.]\d{2,4})/);
    if (dateMatch) {
      date = normalizeItalianDate(dateMatch[0]);
      remaining = remaining.replace(dateMatch[0], '').trim();
    }

    const words = remaining.split(/\s+/).filter(Boolean);
    return {
      cognome: words[0] || '',
      nome: words.slice(1).join(' ') || '',
      codiceFiscale: cf,
      dataFineCorso: date || fallbackDate,
    };
  }

  return null;
}

/**
 * Analizza i dati degli appunti (clipboard) incollati direttamente nelle celle della griglia Excel.
 * Gestisce:
 * - 3 celle Excel orizzontali: Cognome \t Nome \t Codice Fiscale
 * - 4 celle Excel orizzontali: Cognome \t Nome \t Codice Fiscale \t Data fine corso
 * - Selezione verticale di 3 o 4 righe
 * - Selezione massiva di decine di righe Excel con celle tabulate
 */
export function parseExcelClipboardRows(
  rawText: string,
  fallbackDate: string = DEFAULT_DATA_FINE_CORSO
): ParsedClipboardRow[] {
  const trimmed = rawText.trim();
  if (!trimmed) return [];

  const rawLines = trimmed
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  if (rawLines.length === 0) return [];

  // Riconoscimento selezione verticale (3 o 4 righe singole per una persona: Cognome, Nome, CF, [Data])
  if (
    (rawLines.length === 3 || rawLines.length === 4) &&
    !rawLines[0].includes('\t') &&
    !rawLines[1].includes('\t') &&
    /^(?=.*\d)[A-Z0-9]{15,16}$/i.test(rawLines[2].replace(/\s+/g, ''))
  ) {
    const cf = rawLines[2].replace(/\s+/g, '').toUpperCase();
    let date = fallbackDate;
    if (rawLines.length === 4 && isDateFormat(rawLines[3])) {
      date = normalizeItalianDate(rawLines[3]);
    }
    return [
      {
        cognome: rawLines[0],
        nome: rawLines[1],
        codiceFiscale: cf,
        dataFineCorso: date,
      },
    ];
  }

  const results: ParsedClipboardRow[] = [];

  for (const line of rawLines) {
    // 1. Se la riga ha il carattere tabulazione (\t), Excel separa così le colonne orizzontali:
    if (line.includes('\t')) {
      const parts = line.split('\t').map((p) => p.trim());
      if (parts.length >= 2) {
        let cognome = parts[0] || '';
        let nome = parts[1] || '';
        let cf = '';
        let date = '';

        if (parts.length >= 3) {
          const cleanPart2 = parts[2].replace(/\s+/g, '').toUpperCase();
          if (/^(?=.*\d)[A-Z0-9]{15,16}$/i.test(cleanPart2)) {
            cf = cleanPart2;
          } else {
            cf = parts[2].toUpperCase();
          }
        }

        if (parts.length >= 4 && parts[3] && isDateFormat(parts[3])) {
          date = normalizeItalianDate(parts[3]);
        }

        // Se la data non è ancora stata identificata, cerca se una qualsiasi colonna contiene una data
        if (!date) {
          for (let j = 0; j < parts.length; j++) {
            if (isDateFormat(parts[j])) {
              date = normalizeItalianDate(parts[j]);
              break;
            }
          }
        }

        // Se la colonna 2 non era un CF, controlla se il CF è in un'altra colonna
        if (!cf || (cf.length !== 16 && cf.length !== 15)) {
          for (let i = 0; i < parts.length; i++) {
            const clean = parts[i].replace(/\s+/g, '').toUpperCase();
            if (/^(?=.*\d)[A-Z0-9]{15,16}$/i.test(clean)) {
              cf = clean;
              if (i === 0) {
                cognome = parts[1] || '';
                nome = parts[2] || '';
              }
              break;
            }
          }
        }

        results.push({
          cognome,
          nome,
          codiceFiscale: cf,
          dataFineCorso: date || fallbackDate,
        });
        continue;
      }
    }

    // 2. Se non ha tabulazione, usa il parser intelligente per punti e virgola, virgole o spazi
    const parsed = parseExcelSingleLine(line, fallbackDate);
    if (parsed && (parsed.cognome || parsed.nome || parsed.codiceFiscale)) {
      results.push({
        cognome: parsed.cognome,
        nome: parsed.nome,
        codiceFiscale: parsed.codiceFiscale,
        dataFineCorso: parsed.dataFineCorso,
      });
    }
  }

  return results;
}



/**
 * Converte la lista dei partecipanti in testo con celle separate da tabulazione (TSV Excel).
 */
export function formatParticipantsToExcelText(participants: ParsedParticipant[]): string {
  return participants
    .map((p) => `${p.cognome}\t${p.nome}\t${p.codiceFiscale}\t${p.dataFineCorso || ''}`)
    .join('\n');
}
