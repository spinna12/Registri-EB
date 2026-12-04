/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface CompanyOption {
  id: string;
  name: string;
  planCode: string;
}

/**
 * Elenco ufficiale aziende aderenti e rispettivo Codice Piano Formativo (ID).
 */
export const COMPANIES_CATALOG: CompanyOption[] = [
  { id: '1.141', name: 'ADAMI AUTOTRASPORTI S.P.A.', planCode: '1.141' },
  { id: '1.079', name: 'AMBROGIO TRASPORTI S.P.A.', planCode: '1.079' },
  { id: '1.717', name: 'ANGELUCCI TRASPORTI S.R.L.', planCode: '1.717' },
  { id: '1.009', name: 'ANITA', planCode: '1.009' },
  { id: '1.010', name: 'ANITA BUSINESS S.R.L.', planCode: '1.010' },
  { id: '1.335', name: 'ARCESE TRASPORTI S.P.A.', planCode: '1.335' },
  { id: '1.721', name: 'ATS S.P.A.', planCode: '1.721' },
  { id: '1.127', name: 'AUTOTRASPORTI CARMINE SALERNO S.R.L.', planCode: '1.127' },
  { id: '1.210', name: 'AUTOTRASPORTI CUCCU RICCARDO S.R.L.', planCode: '1.210' },
  { id: '1.181', name: 'AUTOTRASPORTI MARCONI ERCOLE & FIGLI S.N.C.', planCode: '1.181' },
  { id: '1.040', name: 'AUTOTRASPORTI PIGLIACELLI S.P.A.', planCode: '1.040' },
  { id: '1.015', name: 'BERTANI REMO DI SILVIO BERTANI & C. S.R.L.', planCode: '1.015' },
  { id: '1.403', name: 'BERTANI TRASPORTI S.P.A.', planCode: '1.403' },
  { id: '1.462', name: 'BRACCHI S.P.A.', planCode: '1.462' },
  { id: '1.451', name: 'BRAGATTO', planCode: '1.451' },
  { id: '1.470', name: 'CAMPAGNOLO TRASPORTI S.R.L.', planCode: '1.470' },
  { id: '1.332', name: 'CDF LOGISTICA S.R.L.', planCode: '1.332' },
  { id: '1.326', name: 'CENTRO SMISTAMENTO MERCI S.R.L.', planCode: '1.326' },
  { id: '1.099', name: 'CONTESSA TRASPORTI S.R.L.', planCode: '1.099' },
  { id: '1.152', name: 'CORNALI AUTOTRASPORTI S.R.L.', planCode: '1.152' },
  { id: '1.469', name: 'CORRIERE ROSA S.R.L.', planCode: '1.469' },
  { id: '1.321', name: 'CORSI S.P.A.', planCode: '1.321' },
  { id: '1.072', name: 'DHL EXPRESS (ITALY) S.R.L.', planCode: '1.072' },
  { id: '1.495', name: 'DORICA EXPRESS GROUP S.R.L.', planCode: '1.495' },
  { id: '1.088', name: 'EUROLOGISTICA S.P.A.', planCode: '1.088' },
  { id: '1.630', name: "FAS DI D'ARCANGELO N.E C. S.R.L.", planCode: '1.630' },
  { id: '1.624', name: 'FAS S.R.L.', planCode: '1.624' },
  { id: '1.251', name: 'FAVARO SERVIZI S.R.L.', planCode: '1.251' },
  { id: '1.094', name: 'FIORESE LOGISTICA S.R.L.', planCode: '1.094' },
  { id: '1.254', name: 'FRITTELLI MARITIME GROUP S.P.A.', planCode: '1.254' },
  { id: '1.289', name: "GE.A.T. - GESTIONE AUSILIARI TRAFFICO - SOCIETA' COOPERATIVA", planCode: '1.289' },
  { id: '1.270', name: 'GEODIS RT ITALIA S.R.L.', planCode: '1.270' },
  { id: '1.341', name: 'GRUBER LOGISTICS S.P.A.', planCode: '1.341' },
  { id: '1.342', name: 'LOBLEIN ITALIA S.R.L.', planCode: '1.342' },
  { id: '1.130', name: 'LOGISTICA MEDITERRANEA S.P.A.', planCode: '1.130' },
  { id: '1.055', name: 'LOGITRANS S.R.L.', planCode: '1.055' },
  { id: '1.220', name: 'NIZZI S.R.L. SPEDIZIONI E TRASPORTI NAZIONALI ED INTERNAZIONALI', planCode: '1.220' },
  { id: '1.229', name: 'PAGANELLA S.P.A.', planCode: '1.229' },
  { id: '1.238', name: 'POLETTO GIRMO - SPEDIZIONI E TRASPORTI INTERNAZIONALI S.R.L.', planCode: '1.238' },
  { id: '1.641', name: 'RANDAZZO S.R.L.', planCode: '1.641' },
  { id: '1.060', name: 'SARTORI TRASPORTI S.R.L.', planCode: '1.060' },
  { id: '1.048', name: 'SKYCHEM S.R.L.', planCode: '1.048' },
  { id: '1.344', name: 'TARTABINI TRASPORTI S.R.L.', planCode: '1.344' },
  { id: '1.272', name: 'TOSCANA DISTRIBUZIONI S.R.L.', planCode: '1.272' },
  { id: '1.355', name: 'TRANSMEC LOG S.R.L.', planCode: '1.355' },
  { id: '1.122', name: 'TRASGO S.R.L.', planCode: '1.122' },
  { id: '1.013', name: 'TRASPORTI E SPEDIZIONI ARCIERI S.R.L.', planCode: '1.013' },
  { id: '1.357', name: 'TRASPORTI INTERNAZIONALI TRANSMEC S.P.A.', planCode: '1.357' },
  { id: '1.294', name: 'TREND LOG S.R.L.', planCode: '1.294' },
  { id: '1.056', name: 'VELOTRANS S.R.L.', planCode: '1.056' },
];

export const DEFAULT_COMPANY: CompanyOption =
  COMPANIES_CATALOG.find((c) => c.id === '1.072') || COMPANIES_CATALOG[0];

export function getCompanyById(id: string | null | undefined): CompanyOption {
  if (!id) return DEFAULT_COMPANY;
  return COMPANIES_CATALOG.find((c) => c.id === id) || DEFAULT_COMPANY;
}

function normalizeCompanyKey(raw: string): string {
  return raw
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\bS\.?\s*R\.?\s*L\.?\b/g, 'SRL')
    .replace(/\bS\.?\s*P\.?\s*A\.?\b/g, 'SPA')
    .replace(/\bS\.?\s*N\.?\s*C\.?\b/g, 'SNC')
    .replace(/['’`".,\-–—()/]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function stripLegalSuffix(norm: string): string {
  return norm.replace(/\b(?:SRL|SPA|SNC|SAS|SCARL|SOCIETA COOPERATIVA)\b/g, '').replace(/\s+/g, ' ').trim();
}

/**
 * Cerca un'azienda nel catalogo a partire dal nome (es. incollato da Excel)
 */
export function findCompanyByName(rawName: string | null | undefined): CompanyOption | undefined {
  if (!rawName || !rawName.trim()) return undefined;
  const target = normalizeCompanyKey(rawName);
  if (!target) return undefined;

  // 1. Corrispondenza esatta normalizzata
  const exact = COMPANIES_CATALOG.find((c) => normalizeCompanyKey(c.name) === target);
  if (exact) return exact;

  // 2. Corrispondenza senza forma giuridica (es. "CORSI" vs "CORSI S.P.A.")
  const targetCore = stripLegalSuffix(target);
  if (targetCore.length >= 4) {
    const coreMatches = COMPANIES_CATALOG.filter((c) => stripLegalSuffix(normalizeCompanyKey(c.name)) === targetCore);
    if (coreMatches.length === 1) return coreMatches[0];
  }

  // 3. Corrispondenza parziale univoca (es. nomi lunghi troncati come NIZZI o POLETTO GIRMO)
  if (targetCore.length >= 6) {
    const partialMatches = COMPANIES_CATALOG.filter((c) => {
      const cCore = stripLegalSuffix(normalizeCompanyKey(c.name));
      return cCore.startsWith(targetCore) || targetCore.startsWith(cCore);
    });
    if (partialMatches.length === 1) return partialMatches[0];
  }

  return undefined;
}

/**
 * Cerca un'azienda a partire dal Codice Piano Formativo (es. "ID: 1.321" o "1.321")
 */
export function findCompanyByPlanCode(rawCode: string | null | undefined): CompanyOption | undefined {
  if (!rawCode || !rawCode.trim()) return undefined;
  const cleaned = rawCode.replace(/^(?:id:?\s*)/i, '').trim();
  return COMPANIES_CATALOG.find((c) => c.planCode === cleaned);
}

/**
 * Helper persistenti in localStorage per conservare i dati dell'utente tra ricaricamenti
 */
const STORAGE_PREFIX = 'docufill_v2_';

export function getStoredItem<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(`${STORAGE_PREFIX}${key}`);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

export function setStoredItem<T>(key: string, value: T): void {
  try {
    localStorage.setItem(`${STORAGE_PREFIX}${key}`, JSON.stringify(value));
  } catch (err) {
    console.warn('Impossibile salvare in localStorage:', err);
  }
}
