/**
 * Utility per la validazione del Codice Fiscale italiano e l'estrapolazione automatica
 * di sesso, data di nascita, formule di genere e comune di nascita da archivio completo.
 */

// Importa l'elenco ufficiale completo di tutti i 13.670 comuni italiani e stati esteri
// @ts-expect-error - modulo JS interno di codice-fiscale-js
import { COMUNI } from 'codice-fiscale-js/src/lista-comuni.js';

export interface DecodedCF {
  isValid: boolean;
  validationMessage: string;
  sesso: 'M' | 'F' | null;
  dataNascita: string; // formato GG/MM/AAAA
  giorno: number | null;
  mese: number | null;
  meseNome: string;
  anno: number | null;
  comuneCodice: string;
  comuneNome: string;
  provincia: string;
  luogoCompleto: string; // es. "Calcinate (BG)"
  formulaSottoscritto: string; // "Il sottoscritto" | "La sottoscritta"
  formulaNato: string; // "nato a" | "nata a"
  eta: number | null;
}

// Mappa dei mesi del codice fiscale
const MESI_CF: Record<string, { num: number; nome: string }> = {
  A: { num: 1, nome: 'Gennaio' },
  B: { num: 2, nome: 'Febbraio' },
  C: { num: 3, nome: 'Marzo' },
  D: { num: 4, nome: 'Aprile' },
  E: { num: 5, nome: 'Maggio' },
  H: { num: 6, nome: 'Giugno' },
  L: { num: 7, nome: 'Luglio' },
  M: { num: 8, nome: 'Agosto' },
  P: { num: 9, nome: 'Settembre' },
  R: { num: 10, nome: 'Ottobre' },
  S: { num: 11, nome: 'Novembre' },
  T: { num: 12, nome: 'Dicembre' },
};

// Tabella caratteri pari e dispari per il carattere di controllo (CIN)
const VALORI_PARI: Record<string, number> = {
  '0': 0, '1': 1, '2': 2, '3': 3, '4': 4, '5': 5, '6': 6, '7': 7, '8': 8, '9': 9,
  A: 0, B: 1, C: 2, D: 3, E: 4, F: 5, G: 6, H: 7, I: 8, J: 9,
  K: 10, L: 11, M: 12, N: 13, O: 14, P: 15, Q: 16, R: 17, S: 18, T: 19,
  U: 20, V: 21, W: 22, X: 23, Y: 24, Z: 25,
};

const VALORI_DISPARI: Record<string, number> = {
  '0': 1, '1': 0, '2': 5, '3': 7, '4': 9, '5': 13, '6': 15, '7': 17, '8': 19, '9': 21,
  A: 1, B: 0, C: 5, D: 7, E: 9, F: 13, G: 15, H: 17, I: 19, J: 21,
  K: 2, L: 4, M: 18, N: 20, O: 11, P: 3, Q: 6, R: 8, S: 12, T: 14,
  U: 16, V: 10, W: 22, X: 25, Y: 24, Z: 23,
};

// Mappa completa in memoria dei codici Belfiore (13.670 comuni e stati esteri)
const belfioreLookup = new Map<string, { nome: string; prov: string }>();

try {
  if (Array.isArray(COMUNI)) {
    for (const item of COMUNI) {
      const [code, prov, rawName, active] = item;
      if (!belfioreLookup.has(code) || active === 1) {
        belfioreLookup.set(code, {
          prov: prov || '',
          nome: formatComuneTitleCase(rawName),
        });
      }
    }
  }
} catch (e) {
  console.warn('Errore inizializzazione archivio comuni:', e);
}

/**
 * Converte il nome tutto maiuscolo in Title Case pulito (es. "CALCINATE" -> "Calcinate")
 */
export function formatComuneTitleCase(raw: string): string {
  if (!raw) return '';
  return raw
    .toLowerCase()
    .replace(/(?:^|\s|['’\-])\S/g, (char) => char.toUpperCase());
}

/**
 * Cerca un comune per codice Belfiore (es. "B393" -> { nome: "Calcinate", prov: "BG", display: "Calcinate (BG)" })
 */
export function findComuneByBelfiore(code: string): { nome: string; prov: string; display: string } | null {
  if (!code || code.length !== 4) return null;
  const upper = code.toUpperCase();
  const entry = belfioreLookup.get(upper);
  if (!entry) return null;

  const display = entry.prov ? `${entry.nome} (${entry.prov})` : entry.nome;
  return {
    nome: entry.nome,
    prov: entry.prov,
    display,
  };
}

/**
 * Valida formalmente il codice fiscale.
 */
export function validateCodiceFiscale(cf: string): { isValid: boolean; message: string } {
  const clean = cf.replace(/[^A-Za-z0-9]/g, '').toUpperCase();

  if (!clean) {
    return { isValid: false, message: 'Inserisci il Codice Fiscale (16 caratteri).' };
  }

  if (clean.length < 16) {
    return { isValid: false, message: `Codice Fiscale incompleto (${clean.length}/16 caratteri).` };
  }

  if (clean.length > 16) {
    return { isValid: false, message: `Codice Fiscale troppo lungo (${clean.length} caratteri).` };
  }

  // Verifica carattere di controllo CIN
  let somma = 0;
  for (let i = 0; i < 15; i++) {
    const char = clean[i];
    if (i % 2 === 0) {
      somma += VALORI_DISPARI[char] ?? 0;
    } else {
      somma += VALORI_PARI[char] ?? 0;
    }
  }

  const cinPrevisto = String.fromCharCode(65 + (somma % 26));
  const cinEffettivo = clean[15];

  if (cinPrevisto !== cinEffettivo) {
    return {
      isValid: false,
      message: `Carattere di controllo: rilevato '${cinEffettivo}', calcolato '${cinPrevisto}'.`,
    };
  }

  return { isValid: true, message: 'Codice Fiscale formalmente corretto.' };
}

/**
 * Estrapola tutti i dati anagrafici dal codice fiscale:
 * - Data di nascita (GG/MM/AAAA)
 * - Sesso ('M' o 'F')
 * - Formule di genere ("Il sottoscritto" vs "La sottoscritta", "nato a" vs "nata a")
 * - Comune di nascita dall'archivio Belfiore completo
 */
export function decodeCodiceFiscale(cf: string): DecodedCF {
  const clean = cf.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
  const validation = validateCodiceFiscale(clean);

  const fallback: DecodedCF = {
    isValid: false,
    validationMessage: validation.message,
    sesso: null,
    dataNascita: '',
    giorno: null,
    mese: null,
    meseNome: '',
    anno: null,
    comuneCodice: '',
    comuneNome: '',
    provincia: '',
    luogoCompleto: '',
    formulaSottoscritto: 'Il/La sottoscritto/a',
    formulaNato: 'nato/a a',
    eta: null,
  };

  // Se non ci sono almeno i caratteri anagrafici (fino al Belfiore compreso, ossia 15 caratteri)
  if (clean.length < 11) {
    return fallback;
  }

  try {
    // 1. Anno di nascita (caratteri 6 e 7)
    const annoStr = clean.substring(6, 8);
    const annoDueCifre = parseInt(annoStr, 10);
    if (isNaN(annoDueCifre)) return fallback;

    const currentYearShort = new Date().getFullYear() % 100;
    // Per i lavoratori maggiorenni: se anno + 2000 supera l'anno corrente - 16, si tratta del 1900
    const annoCompleto = annoDueCifre <= currentYearShort - 14 ? 2000 + annoDueCifre : 1900 + annoDueCifre;

    // 2. Mese di nascita (carattere 8)
    const meseChar = clean[8];
    const meseInfo = MESI_CF[meseChar];
    if (!meseInfo) return fallback;

    // 3. Giorno di nascita e Sesso (caratteri 9 e 10)
    const giornoStr = clean.substring(9, 11);
    let giornoNum = parseInt(giornoStr, 10);
    if (isNaN(giornoNum)) return fallback;

    let sesso: 'M' | 'F' = 'M';
    if (giornoNum > 40) {
      sesso = 'F';
      giornoNum -= 40;
    }

    if (giornoNum < 1 || giornoNum > 31) return fallback;

    const giornoFormat = giornoNum.toString().padStart(2, '0');
    const meseFormat = meseInfo.num.toString().padStart(2, '0');
    const dataNascita = `${giornoFormat}/${meseFormat}/${annoCompleto}`;

    // Calcolo età
    const oggi = new Date();
    let eta = oggi.getFullYear() - annoCompleto;
    const meseOggi = oggi.getMonth() + 1;
    const giornoOggi = oggi.getDate();
    if (meseOggi < meseInfo.num || (meseOggi === meseInfo.num && giornoOggi < giornoNum)) {
      eta -= 1;
    }

    // 4. Formule di genere corrette
    const formulaSottoscritto = sesso === 'F' ? 'La sottoscritta' : 'Il sottoscritto';
    const formulaNato = sesso === 'F' ? 'nata a' : 'nato a';

    // 5. Comune di nascita (caratteri 11-14: codice Belfiore)
    let comuneCodice = '';
    let comuneNome = '';
    let provincia = '';
    let luogoCompleto = '';

    if (clean.length >= 15) {
      comuneCodice = clean.substring(11, 15);
      const comuneDati = findComuneByBelfiore(comuneCodice);

      if (comuneDati) {
        comuneNome = comuneDati.nome;
        provincia = comuneDati.prov;
        luogoCompleto = comuneDati.display;
      } else if (comuneCodice.startsWith('Z')) {
        comuneNome = 'Stato estero';
        provincia = 'EE';
        luogoCompleto = 'Stato estero';
      }
    }

    return {
      isValid: clean.length === 16,
      validationMessage: validation.message,
      sesso,
      dataNascita,
      giorno: giornoNum,
      mese: meseInfo.num,
      meseNome: meseInfo.nome,
      anno: annoCompleto,
      comuneCodice,
      comuneNome,
      provincia,
      luogoCompleto,
      formulaSottoscritto,
      formulaNato,
      eta: eta >= 0 ? eta : null,
    };
  } catch {
    return fallback;
  }
}
