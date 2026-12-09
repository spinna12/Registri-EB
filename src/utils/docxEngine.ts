import JSZip from 'jszip';
import { DecodedCF } from './codiceFiscale';

export interface CompilationData {
  nome: string;
  cognome: string;
  codiceFiscale: string;
  dataFineCorso: string; // formato GG/MM/AAAA (es. 17/08/2026)
  luogoCorso: string; // es. "Peschiera Borromeo"
  includeLuogo?: boolean; // se false, mostra solo la data senza luogo
  luogoNascita: string; // es. "Avezzano (AQ)"
  decodedCF: DecodedCF;
}

export interface FadTemplateConfig {
  id: string;
  name: string;
  titoloDocumento: string; // es. "DICHIARAZIONE SOSTITUTIVA DI CERTIFICAZIONE"
  sottotitoloDocumento: string; // es. "(art. 46 del D.P.R. 28/12/2000 n. 445)"
  titoloCorso: string; // es. "AGGIORNAMENTO FORMAZIONE LAVORATORI"
  durataOre: string; // es. "6 ore"
  codiceCorso: string; // es. "EBL1072008"
  pianoAziendale: string; // es. "DHL EXPRESS (Italy) Srl – ID 1.072"
  bandoAnno: string; // es. "Bando per la formazione dei lavoratori delle aziende aderenti 2026"
  luogoCorso: string; // es. "Peschiera Borromeo"
  includeLuogo?: boolean; // se true (default), antepone il luogo alla data
  testoAttivita: string; // es. "di aver svolto e completato, nell’ambito del corso sopra indicato, l’attività di formazione in autoapprendimento, con fruizione individuale del pacchetto didattico."
  notaAllegato: string; // es. "Allegato: copia documento identità"
}

export const DEFAULT_FAD_CONFIG: FadTemplateConfig = {
  id: 'dhl-fad-aggiornamento-6h',
  name: 'DHL - Aggiornamento 6 ore (Ufficiale)',
  titoloDocumento: 'DICHIARAZIONE SOSTITUTIVA DI CERTIFICAZIONE',
  sottotitoloDocumento: '(art. 46 del D.P.R. 28/12/2000 n. 445)',
  titoloCorso: 'AGGIORNAMENTO FORMAZIONE LAVORATORI',
  durataOre: '6 ore',
  codiceCorso: 'EBL1072008',
  pianoAziendale: 'DHL EXPRESS (Italy) Srl – ID 1.072',
  bandoAnno: 'Bando per la formazione dei lavoratori delle aziende aderenti 2026',
  luogoCorso: 'Peschiera Borromeo',
  includeLuogo: true,
  testoAttivita: "di aver svolto e completato, nell'ambito del corso sopra indicato, l'attività di formazione in autoapprendimento, con fruizione individuale del pacchetto didattico.",
  notaAllegato: 'Allegato: copia documento identità',
};

function escapeXml(unsafe: string): string {
  return unsafe
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Genera il file Word OpenXML (.docx) IDENTICO al modello Word reale
 * con la formattazione, i grassetti e l'impaginazione esatta dello screenshot.
 */
export async function generateDocxFromConfig(
  config: FadTemplateConfig,
  data: CompilationData
): Promise<Blob> {
  const zip = new JSZip();

  // [Content_Types].xml
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>`
  );

  // _rels/.rels
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  // word/_rels/document.xml.rels
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>`
  );

  // word/styles.xml
  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="22"/>
        <w:lang w:val="it-IT"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:line="276" w:lineRule="auto" w:after="160"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
</w:styles>`
  );

  // word/settings.xml
  zip.file(
    'word/settings.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:defaultTabStop w:val="720"/>
</w:settings>`
  );

  const cognomeNome = `${data.cognome.trim()} ${data.nome.trim()}`.trim() || 'Bellotta Gianluca';
  const codiceFiscale = data.codiceFiscale.trim().toUpperCase() || 'BLLGLC78R28A515E';
  const dataNascita = data.decodedCF.dataNascita || '28/10/1978';
  const luogoNascita = data.luogoNascita.trim() || data.decodedCF.luogoCompleto || 'Avezzano (AQ)';
  const formulaSottoscritto = data.decodedCF.formulaSottoscritto || (data.decodedCF.sesso === 'M' ? 'Il sottoscritto' : 'La sottoscritta');
  const formulaNato = (data.decodedCF.formulaNato || '').replace(/\s+a$/i, '').trim() || (data.decodedCF.sesso === 'M' ? 'nato' : 'nata');
  const formulaNatoConA = `${formulaNato} a`;
  const dataFineCorso = data.dataFineCorso.trim() || '17/08/2026';
  const includeLuogo = data.includeLuogo ?? (config.includeLuogo !== false);
  const luogoCorso = includeLuogo
    ? data.luogoCorso.trim() || config.luogoCorso.trim() || 'Peschiera Borromeo'
    : '';
  const dataLuogoText = luogoCorso ? `${luogoCorso}, ${dataFineCorso}` : dataFineCorso;

  // word/document.xml generato IDENTICO allo screenshot dell'utente
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <!-- TITOLO CENTRATO IN GRASSETTO -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="0" w:after="80"/>
        <w:jc w:val="center"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:bCs/>
          <w:sz w:val="24"/>
          <w:szCs w:val="24"/>
        </w:rPr>
        <w:t>${escapeXml(config.titoloDocumento)}</w:t>
      </w:r>
    </w:p>
    
    <!-- RIFERIMENTO NORMATIVO CENTRATO IN GRASSETTO (COME DA SCREENSHOT) -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="0" w:after="380"/>
        <w:jc w:val="center"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:bCs/>
          <w:sz w:val="20"/>
          <w:szCs w:val="20"/>
        </w:rPr>
        <w:t>${escapeXml(config.sottotitoloDocumento)}</w:t>
      </w:r>
    </w:p>
    
    <!-- PARAGRAFO DICHIARANTE CON GRASSETTI ESATTI DELLO SCREENSHOT -->
    <w:p>
      <w:pPr>
        <w:spacing w:after="280" w:line="320" w:lineRule="auto"/>
        <w:jc w:val="both"/>
      </w:pPr>
      <w:r>
        <w:t xml:space="preserve">${escapeXml(formulaSottoscritto)} </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(cognomeNome)}</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve">, ${escapeXml(formulaNatoConA)} </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(luogoNascita)}</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve"> il </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(dataNascita)}</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve">, C.F.: </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(codiceFiscale)}</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve">, in qualità di </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">Partecipante</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve"> del corso “</w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(config.titoloCorso)}</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve">”, della durata di ${escapeXml(config.durataOre)}, codice </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(config.codiceCorso)}</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve">, facente parte del Piano Formativo aziendale </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:b/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(config.pianoAziendale)}</w:t>
      </w:r>
      <w:r>
        <w:t xml:space="preserve">, presentato nell’ambito del ${escapeXml(config.bandoAnno)}, consapevole delle responsabilità e conseguenze civili e penali previste in caso di rilascio di dichiarazioni mendaci e/o formazione di atti falsi e/o uso degli stessi, sotto la sua personale responsabilità,</w:t>
      </w:r>
    </w:p>
    
    <!-- DICHIARA CENTRATO -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="240" w:after="240"/>
        <w:jc w:val="center"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:sz w:val="24"/>
        </w:rPr>
        <w:t>DICHIARA</w:t>
      </w:r>
    </w:p>
    
    <!-- TESTO ATTIVITA GIUSTIFICATO -->
    <w:p>
      <w:pPr>
        <w:spacing w:after="360" w:line="320" w:lineRule="auto"/>
        <w:jc w:val="both"/>
      </w:pPr>
      <w:r>
        <w:t>${escapeXml(config.testoAttivita)}</w:t>
      </w:r>
    </w:p>
    
    <!-- DATA E LUOGO A SINISTRA -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="360" w:after="240"/>
      </w:pPr>
      <w:r>
        <w:t xml:space="preserve">${escapeXml(dataLuogoText)}</w:t>
      </w:r>
    </w:p>
    
    <!-- BLOCCO FIRMA A DESTRA (COME NELLO SCREENSHOT) -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="200" w:after="40"/>
        <w:jc w:val="right"/>
      </w:pPr>
      <w:r>
        <w:t>Il Partecipante</w:t>
      </w:r>
    </w:p>
    
    <w:p>
      <w:pPr>
        <w:spacing w:before="40" w:after="40"/>
        <w:jc w:val="right"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:i/>
        </w:rPr>
        <w:t>${escapeXml(cognomeNome)}</w:t>
      </w:r>
    </w:p>
    
    <w:p>
      <w:pPr>
        <w:spacing w:before="40" w:after="300"/>
        <w:jc w:val="right"/>
      </w:pPr>
      <w:r>
        <w:t>Firma</w:t>
      </w:r>
    </w:p>
    
    <!-- NOTA ALLEGATO A SINISTRA IN BASSO -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="120" w:after="120"/>
      </w:pPr>
      <w:r>
        <w:t>${escapeXml(config.notaAllegato)}</w:t>
      </w:r>
    </w:p>
    
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
      <w:cols w:space="720"/>
      <w:docGrid w:linePitch="360"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file('word/document.xml', docXml);

  return await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

export function downloadBlobAsFile(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export interface PreviewRun {
  text: string;
  isBold: boolean;
  isItalic?: boolean;
}

export interface PreviewParagraph {
  align: 'left' | 'center' | 'right' | 'both';
  runs: PreviewRun[];
}

/**
 * Genera l'anteprima formattata direttamente dalla configurazione del modello FAD
 * in tempo reale senza dover decomprimere o rileggere alcun file zip.
 */
export function generatePreviewFromConfig(
  config: FadTemplateConfig,
  data: CompilationData
): PreviewParagraph[] {
  const cognomeNome = `${data.cognome.trim()} ${data.nome.trim()}`.trim() || 'Bellotta Gianluca';
  const codiceFiscale = data.codiceFiscale.trim().toUpperCase() || 'BLLGLC78R28A515E';
  const dataNascita = data.decodedCF.dataNascita || '28/10/1978';
  const luogoNascita = data.luogoNascita.trim() || data.decodedCF.luogoCompleto || 'Avezzano (AQ)';
  const formulaSottoscritto = data.decodedCF.formulaSottoscritto || (data.decodedCF.sesso === 'M' ? 'Il sottoscritto' : 'La sottoscritta');
  const formulaNato = (data.decodedCF.formulaNato || '').replace(/\s+a$/i, '').trim() || (data.decodedCF.sesso === 'M' ? 'nato' : 'nata');
  const formulaNatoConA = `${formulaNato} a`;
  const dataFineCorso = data.dataFineCorso.trim() || '17/08/2026';
  const includeLuogo = data.includeLuogo ?? (config.includeLuogo !== false);
  const luogoCorso = includeLuogo
    ? data.luogoCorso.trim() || config.luogoCorso.trim() || 'Peschiera Borromeo'
    : '';
  const dataLuogoText = luogoCorso ? `${luogoCorso}, ${dataFineCorso}` : dataFineCorso;

  return [
    {
      align: 'center',
      runs: [{ text: config.titoloDocumento, isBold: true }],
    },
    {
      align: 'center',
      runs: [{ text: config.sottotitoloDocumento, isBold: true }],
    },
    {
      align: 'both',
      runs: [
        { text: `${formulaSottoscritto} `, isBold: false },
        { text: cognomeNome, isBold: true },
        { text: `, ${formulaNatoConA} `, isBold: false },
        { text: luogoNascita, isBold: true },
        { text: ' il ', isBold: false },
        { text: dataNascita, isBold: true },
        { text: ', C.F.: ', isBold: false },
        { text: codiceFiscale, isBold: true },
        { text: ', in qualità di ', isBold: false },
        { text: 'Partecipante', isBold: true },
        { text: ' del corso “', isBold: false },
        { text: config.titoloCorso, isBold: true },
        { text: `”, della durata di ${config.durataOre}, codice `, isBold: false },
        { text: config.codiceCorso, isBold: true },
        { text: ', facente parte del Piano Formativo aziendale ', isBold: false },
        { text: config.pianoAziendale, isBold: true },
        {
          text: `, presentato nell’ambito del ${config.bandoAnno}, consapevole delle responsabilità e conseguenze civili e penali previste in caso di rilascio di dichiarazioni mendaci e/o formazione di atti falsi e/o uso degli stessi, sotto la sua personale responsabilità,`,
          isBold: false,
        },
      ],
    },
    {
      align: 'center',
      runs: [{ text: 'DICHIARA', isBold: true }],
    },
    {
      align: 'both',
      runs: [{ text: config.testoAttivita, isBold: false }],
    },
    {
      align: 'left',
      runs: [{ text: dataLuogoText, isBold: false }],
    },
    {
      align: 'right',
      runs: [{ text: 'Il Partecipante', isBold: false }],
    },
    {
      align: 'right',
      runs: [{ text: cognomeNome, isBold: true, isItalic: true }],
    },
    {
      align: 'right',
      runs: [{ text: 'Firma', isBold: false }],
    },
    {
      align: 'left',
      runs: [{ text: config.notaAllegato, isBold: false }],
    },
  ];
}
