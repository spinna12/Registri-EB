/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import JSZip from 'jszip';
import { RegisterCourseData, RegisterParticipant, RegisterSession, isPlatformUrl } from './registerExcelParser';
import { IndividualPlatformConfig, DEFAULT_PLATFORM_CONFIG } from './individualDocxEngine';
import { decodeCodiceFiscale } from './codiceFiscale';
import { ANITA_LOGO_BASE64, EBILOG_LOGO_BASE64 } from './registerLogos';

export interface InteraziendaleConfig {
  luogoDataDichiarazione: string; // es. "Dalmine (BG), 08/10/2026"
  testoDichiara: string; // es. "Che la formazione è stata realizzata in presenza e la veridicità delle informazioni riportate nel presente registro di presenza."
  codiceModelloFooter: string; // facoltativo
}

export const DEFAULT_INTERAZIENDALE_CONFIG: InteraziendaleConfig = {
  luogoDataDichiarazione: 'Dalmine (BG), 08/10/2026',
  testoDichiara:
    'Che la formazione è stata realizzata in presenza e la veridicità delle informazioni riportate nel presente registro di presenza.',
  codiceModelloFooter: '',
};

function escapeXml(unsafe: string): string {
  if (!unsafe) return '';
  return unsafe
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Converte base64 in Uint8Array per packaging binario JSZip
 */
function base64ToUint8Array(base64: string): Uint8Array {
  const binaryString = atob(base64);
  const len = binaryString.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes;
}

let globalDocIdCounter = 1;

/**
 * Genera l'XML di un'immagine DrawingML conforme ISO/IEC 29500 con ID univoco e proporzioni esatte.
 * Anita Logo (209x54 px): cx = 1857778, cy = 480000 (ratio 3.87037)
 * Ebilog Logo (178x72 px): cx = 1186667, cy = 480000 (ratio 2.47222)
 */
function makeDrawingXml(rId: string, cx: number, cy: number, name: string): string {
  const docPrId = globalDocIdCounter++;
  const picId = globalDocIdCounter++;
  return `<w:r>
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="${cx}" cy="${cy}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        <wp:docPr id="${docPrId}" name="${escapeXml(name)}"/>
        <wp:cNvGraphicFramePr>
          <a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
        </wp:cNvGraphicFramePr>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:nvPicPr>
                <pic:cNvPr id="${picId}" name="${escapeXml(name)}"/>
                <pic:cNvPicPr>
                  <a:picLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
                </pic:cNvPicPr>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${rId}"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm>
                  <a:off x="0" y="0"/>
                  <a:ext cx="${cx}" cy="${cy}"/>
                </a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>`;
}

/**
 * Dimensioni precise in EMUs per garantire assenza assoluta di deformazioni (stretch)
 */
const ANITA_CX = 1857778; // 480000 * (209/54)
const ANITA_CY = 480000;
const EBILOG_CX = 1186667; // 480000 * (178/72)
const EBILOG_CY = 480000;

/**
 * Genera il blocco XML per la Pagina 1: Foglio Firma Individuale (Landscape A4)
 * Struttura OpenXML 100% valida con font Calibri e il luogo correttamente posizionato sotto la voce Piattaforma.
 */
function buildPage1FoglioFirmaXml(
  participant: RegisterParticipant,
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig
): string {
  const sessions = courseData.sessioni || [];
  const totalHours = courseData.oreTotali || sessions.reduce((acc, s) => acc + s.ore, 0);
  const rawPiano = courseData.codicePianoFormativo || 'ID: 1.072';
  const azienda = courseData.aziendaNome || 'DHL EXPRESS (ITALY) SRL';
  const titoloCorso = courseData.titoloCorso || 'AGGIORNAMENTO PER PREPOSTI';
  const codiceAzione = courseData.codiceCorso || 'EBL1072041';

  // Luogo inserito sotto la voce "Piattaforma"
  const luogoPiattaforma = courseData.indirizzoSede || platformConfig.indirizzoUrl || 'Dalmine (BG)';

  const totalSessionRows = Math.max(10, sessions.length);

  let sessionRowsXml = '';
  for (let i = 0; i < totalSessionRows; i++) {
    const s: RegisterSession | undefined = sessions[i];
    const dataVal = s?.data || '';
    const startH = s?.orario ? s.orario.split('-')[0].trim() : '';
    const endH = s?.orario ? s.orario.split('-')[1]?.trim() || '' : '';
    const oreVal = s?.ore ? String(s.ore) : '';
    const modVal = s ? (courseData.modalitaFormativa || 'PRESENZA') : '';

    sessionRowsXml += `
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="340" w:hRule="atLeast"/></w:trPr>
        <!-- Data -->
        <w:tc>
          <w:tcPr><w:tcW w:w="1400" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(dataVal)}</w:t></w:r></w:p>
        </w:tc>
        <!-- Orario dalle -->
        <w:tc>
          <w:tcPr><w:tcW w:w="850" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(startH)}</w:t></w:r></w:p>
        </w:tc>
        <!-- Orario alle -->
        <w:tc>
          <w:tcPr><w:tcW w:w="850" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(endH)}</w:t></w:r></w:p>
        </w:tc>
        <!-- Ore -->
        <w:tc>
          <w:tcPr><w:tcW w:w="750" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(oreVal)}</w:t></w:r></w:p>
        </w:tc>
        <!-- Modalità Formativa -->
        <w:tc>
          <w:tcPr><w:tcW w:w="2100" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(modVal)}</w:t></w:r></w:p>
        </w:tc>
        <!-- Presente (SI/NO) -->
        <w:tc>
          <w:tcPr><w:tcW w:w="1100" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr></w:p>
        </w:tc>
        <!-- Note -->
        <w:tc>
          <w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
        </w:tc>
        <!-- Firma Partecipante -->
        <w:tc>
          <w:tcPr><w:tcW w:w="2750" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
        </w:tc>
      </w:tr>
    `;
  }

  const anitaDrawing = makeDrawingXml('rIdAnita', ANITA_CX, ANITA_CY, 'Logo Anita Business');
  const ebilogDrawing = makeDrawingXml('rIdEbilog', EBILOG_CX, EBILOG_CY, 'Logo Ebilog');

  return `
    <!-- HEADER CON LOGHI ANITA E EBILOG E TITOLO CENTRALE -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="15400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="none"/>
          <w:left w:val="none"/>
          <w:bottom w:val="none"/>
          <w:right w:val="none"/>
          <w:insideH w:val="none"/>
          <w:insideV w:val="none"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="0" w:type="dxa"/>
          <w:left w:w="0" w:type="dxa"/>
          <w:bottom w:w="0" w:type="dxa"/>
          <w:right w:w="0" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="4200"/>
        <w:gridCol w:w="7000"/>
        <w:gridCol w:w="4200"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/></w:trPr>
        <!-- Logo Anita a sinistra -->
        <w:tc>
          <w:tcPr><w:tcW w:w="4200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>
            ${anitaDrawing}
          </w:p>
        </w:tc>
        <!-- Titolo Centrale su 3 righe -->
        <w:tc>
          <w:tcPr><w:tcW w:w="7000" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="40"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:color w:val="333333"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>Registro Fogli firma individuali</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:color w:val="333333"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:u w:val="single"/></w:rPr><w:t>BANDO PER LA FORMAZIONE DEI LAVORATORI</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:color w:val="333333"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:u w:val="single"/></w:rPr><w:t>DELLE AZIENDE ADERENTI 2026</w:t></w:r>
          </w:p>
        </w:tc>
        <!-- Logo Ebilog a destra -->
        <w:tc>
          <w:tcPr><w:tcW w:w="4200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="right"/></w:pPr>
            ${ebilogDrawing}
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="40" w:after="60"/></w:pPr></w:p>

    <!-- TABELLA 1: DATI CORSO -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="15400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="40" w:type="dxa"/>
          <w:left w:w="80" w:type="dxa"/>
          <w:bottom w:w="40" w:type="dxa"/>
          <w:right w:w="80" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="3400"/>
        <w:gridCol w:w="1600"/>
        <w:gridCol w:w="1600"/>
        <w:gridCol w:w="6800"/>
        <w:gridCol w:w="2000"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="3400" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Azienda</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Codice Piano Formativo</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Codice Azione</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="6800" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Titolo Azione</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Durata</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="320" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="3400" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(azienda)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(rawPiano)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(codiceAzione)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="6800" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(titoloCorso)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${totalHours}</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="40" w:after="60"/></w:pPr></w:p>

    <!-- TABELLA 2: DATI PARTECIPANTE E PIATTAFORMA (CON IL LUOGO SOTTO LA VOCE PIATTAFORMA) -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="15400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="40" w:type="dxa"/>
          <w:left w:w="80" w:type="dxa"/>
          <w:bottom w:w="40" w:type="dxa"/>
          <w:right w:w="80" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="3400"/>
        <w:gridCol w:w="3200"/>
        <w:gridCol w:w="3600"/>
        <w:gridCol w:w="5200"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="3400" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Cognome</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Nome</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Codice Fiscale</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Piattaforma/Sede</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="500" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="3400" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(participant.cognome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(participant.nome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(participant.codiceFiscale || '')}</w:t></w:r></w:p></w:tc>
        <!-- Cella sotto la voce Piattaforma: contiene il luogo del corso -->
        <w:tc><w:tcPr><w:tcW w:w="5200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(luogoPiattaforma)}</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="40" w:after="60"/></w:pPr></w:p>

    <!-- SEZIONE TABELLA SESSIONI + BOX TIMBRO E FIRMA LATERALE -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="15400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="none"/>
          <w:left w:val="none"/>
          <w:bottom w:val="none"/>
          <w:right w:val="none"/>
          <w:insideH w:val="none"/>
          <w:insideV w:val="none"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="0" w:type="dxa"/>
          <w:left w:w="0" w:type="dxa"/>
          <w:bottom w:w="0" w:type="dxa"/>
          <w:right w:w="0" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="12800"/>
        <w:gridCol w:w="300"/>
        <w:gridCol w:w="2300"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/></w:trPr>
        <!-- Cella Sinistra: Tabella Sessioni -->
        <w:tc>
          <w:tcPr><w:tcW w:w="12800" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>
          <w:tbl>
            <w:tblPr>
              <w:tblW w:w="12800" w:type="dxa"/>
              <w:jc w:val="left"/>
              <w:tblBorders>
                <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>
              </w:tblBorders>
              <w:tblCellMar>
                <w:top w:w="30" w:type="dxa"/>
                <w:left w:w="50" w:type="dxa"/>
                <w:bottom w:w="30" w:type="dxa"/>
                <w:right w:w="50" w:type="dxa"/>
              </w:tblCellMar>
            </w:tblPr>
            <w:tblGrid>
              <w:gridCol w:w="1400"/>
              <w:gridCol w:w="850"/>
              <w:gridCol w:w="850"/>
              <w:gridCol w:w="750"/>
              <w:gridCol w:w="2100"/>
              <w:gridCol w:w="1100"/>
              <w:gridCol w:w="3000"/>
              <w:gridCol w:w="2750"/>
            </w:tblGrid>
            <!-- Header Tabella Sessioni (2 righe) -->
            <w:tr>
              <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/><w:tblHeader/></w:trPr>
              <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Data</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/><w:gridSpan w:val="2"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Orario</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="750" w:type="dxa"/><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Ore</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="2100" w:type="dxa"/><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Modalità Formativa</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="1100" w:type="dxa"/><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Presente (SI/NO)</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Note</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="2750" w:type="dxa"/><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Firma Partecipante</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:trPr><w:cantSplit/><w:trHeight w:val="240" w:hRule="atLeast"/><w:tblHeader/></w:trPr>
              <w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="850" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:i/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>dalle</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="850" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:i/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>alle</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="750" w:type="dxa"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="2100" w:type="dxa"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="1100" w:type="dxa"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc>
              <w:tc><w:tcPr><w:tcW w:w="2750" w:type="dxa"/><w:vMerge w:val="continue"/></w:tcPr><w:p/></w:tc>
            </w:tr>
            ${sessionRowsXml}
          </w:tbl>
          <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
        </w:tc>
        <!-- Spazio separatore -->
        <w:tc>
          <w:tcPr><w:tcW w:w="300" w:type="dxa"/></w:tcPr>
          <w:p/>
        </w:tc>
        <!-- Cella Destra: Box Timbro e firma Responsabile di progetto (Verticale, schema-compliant) -->
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="2300" w:type="dxa"/>
            <w:tcBorders>
              <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
              <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
              <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
              <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            </w:tcBorders>
            <w:shd w:val="clear" w:color="auto" w:fill="FAFAFA"/>
            <w:textDirection w:val="btLr"/>
            <w:vAlign w:val="center"/>
          </w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="333333"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Timbro e firma Responsabile di progetto</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <!-- NUMERO PAGINA 1 IN BASSO A DESTRA CON INTERRUZIONE DI PAGINA INTEGRATA -->
    <w:p>
      <w:pPr><w:spacing w:before="40" w:after="0"/><w:jc w:val="right"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="666666"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>
        <w:t>Pag. 1</w:t>
      </w:r>
      <w:r>
        <w:br w:type="page"/>
      </w:r>
    </w:p>
  `;
}

/**
 * Genera il blocco XML per la Pagina 2: Dichiarazione Sostitutiva di Certificazione (Landscape A4)
 * Fedele 1:1 all'immagine allegata dall'utente image_ab17bb3b.png:
 * - NESSUN logo in testa (inizio pulito con titolo centrato)
 * - Testo dell'autocertificazione con grassetti mirati da Codice Fiscale
 * - Sezione firma e luogo a fondo pagina
 * - Nessun codice modello residuo
 * - Numero di pagina: Pag. 2
 */
function toTitleCase(str: string): string {
  if (!str) return '';
  return str
    .toLowerCase()
    .split(' ')
    .filter(Boolean)
    .map(word => word.charAt(0).toUpperCase() + word.slice(1))
    .join(' ');
}

export function extractOnlyCity(rawLocation: string): string {
  if (!rawLocation) return 'Dalmine';
  const s = rawLocation.trim();
  // Un URL di piattaforma (es. https://www.vegaformazione.it/...) non è una città
  if (isPlatformUrl(s)) return '';

  // 1. Cerca il CAP (5 cifre) seguito dal Comune: es. "00138 Roma (RM)" o "20121 Milano (MI)"
  const capMatch = s.match(/\b\d{5}\s+([A-Za-zÀ-ÿ\s'-]+?)(?:\s*\([A-Z]{2}\))?(?:,|$)/);
  if (capMatch && capMatch[1] && capMatch[1].trim()) {
    return capMatch[1].trim();
  }

  // 2. Cerca "Comune (PR)": es. "Dalmine (BG)" o "Roma (RM)"
  const provMatch = s.match(/([A-Za-zÀ-ÿ\s'-]+?)\s*\([A-Z]{2}\)/);
  if (provMatch && provMatch[1]) {
    let part = provMatch[1].trim();
    if (part.includes(',')) {
      part = part.split(',').pop()!.trim();
    }
    part = part.replace(/^\d+\s*/, '').trim();
    if (part) return part;
  }

  // 3. Se ci sono virgole (es. via o indirizzo), prendi l'ultima parte
  if (s.includes(',')) {
    let lastPart = s.split(',').pop()!.trim();
    lastPart = lastPart.replace(/\s*\([A-Z]{2}\)/g, '').trim();
    lastPart = lastPart.replace(/^\d+\s*/, '').trim();
    if (lastPart) return lastPart;
  }

  // 4. Rimuovi eventuale sigla provincia residua (es. "Dalmine (BG)" -> "Dalmine")
  const cleaned = s.replace(/\s*\([A-Z]{2}\)/g, '').trim();
  return cleaned || s;
}

export function getLastSessionDate(courseData: RegisterCourseData): string {
  const sessions = courseData.sessioni || [];
  if (sessions.length > 0) {
    for (let i = sessions.length - 1; i >= 0; i--) {
      if (sessions[i].data && sessions[i].data.trim()) {
        return sessions[i].data.trim();
      }
    }
  }
  return '08/10/2026';
}

/**
 * Genera il blocco XML per la Pagina 2: Dichiarazione Sostitutiva di Certificazione (Landscape A4)
 * Fedele 1:1 alla richiesta dell'utente:
 * - Data dell'ultimo giorno di corso e SOLO la città (es. "Roma, 05/11/2026" o "Dalmine, 08/10/2026")
 * - Un solo a capo tra "Luogo e data" e "Allegato: copia documento identità"
 * - NESSUN logo in testa (inizio pulito con titolo centrato)
 * - Testo dell'autocertificazione con grassetti mirati da Codice Fiscale
 * - Nessun codice modello residuo
 * - Numero di pagina: Pag. 2
 */
function buildPage2DichiarazioneXml(
  participant: RegisterParticipant,
  courseData: RegisterCourseData,
  interaziendaleConfig: InteraziendaleConfig
): string {
  const decoded = decodeCodiceFiscale(participant.codiceFiscale);
  const formulaSottoscritto = decoded.formulaSottoscritto || 'Il sottoscritto';
  const formulaNato = decoded.formulaNato || 'nato a';
  const luogoNascita = decoded.luogoCompleto || 'Bergamo (BG)';
  const dataNascita = decoded.dataNascita || '04/07/1978';

  const rawCognomeNome = `${participant.cognome || ''} ${participant.nome || ''}`.trim();
  const isAllUpper = rawCognomeNome.length > 0 && rawCognomeNome === rawCognomeNome.toUpperCase();
  const cognomeNome = isAllUpper ? toTitleCase(rawCognomeNome) : rawCognomeNome;

  const cf = participant.codiceFiscale;
  const nAzione = courseData.numeroAzione || '278';
  const titoloCorso = courseData.titoloCorso || 'AGGIORNAMENTO ADDETTI ANTINCENDIO LIVELLO 2';
  const codiceCorso = courseData.codiceCorso || 'EBL1072034';
  const azienda = courseData.aziendaNome || 'DHL EXPRESS (Italy) Srl';
  const rawPiano = courseData.codicePianoFormativo || '1.072';
  const cleanPiano = rawPiano.replace(/^(?:id:?\s*)/i, '').trim();

  // Luogo e data dichiarazione: SOLO LA CITTÀ e DATA ULTIMO GIORNO (es. "Roma, 05/11/2026" o "Dalmine, 08/10/2026")
  const onlyCity = extractOnlyCity(courseData.indirizzoSede || '');
  const lastSessionDate = getLastSessionDate(courseData);
  let luogoDataStr = interaziendaleConfig.luogoDataDichiarazione;
  if (!luogoDataStr || luogoDataStr.includes('(') || luogoDataStr.includes('HSA') || luogoDataStr.includes('Via') || luogoDataStr.includes('http') || luogoDataStr.includes('www.')) {
    luogoDataStr = `${onlyCity || 'Dalmine'}, ${lastSessionDate}`;
  }

  return `
    <!-- TITOLO DICHIARAZIONE SOSTITUTIVA DI CERTIFICAZIONE -->
    <w:p>
      <w:pPr><w:spacing w:before="240" w:after="80"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:color w:val="000000"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr><w:t>DICHIARAZIONE SOSTITUTIVA DI CERTIFICAZIONE</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:before="0" w:after="360"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="000000"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>(art. 46 del D.P.R. 28/12/2000 n. 445)</w:t></w:r>
    </w:p>

    <!-- TESTO PRINCIPALE AUTOCERTIFICAZIONE CON GRASSETTI MIRATI (CALIBRI 11pt, GIUSTIFICATO) -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="0" w:after="360" w:line="276" w:lineRule="auto"/>
        <w:jc w:val="both"/>
      </w:pPr>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(formulaSottoscritto)} </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(cognomeNome)}</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">, ${escapeXml(formulaNato)} </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(luogoNascita)}</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve"> il </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(dataNascita)}</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">, C.F.: </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(cf)}</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">, in qualità di </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">Partecipante</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve"> del corso </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">n. ${escapeXml(nAzione)} “${escapeXml(titoloCorso)}”</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">, codice corso </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(codiceCorso)}</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">, facente parte del Piano Formativo aziendale </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(azienda)}</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve"> presentato nell’ambito del Bando Ebilog per la formazione dei lavoratori delle aziende aderenti 2026, Codice Piano Formativo: </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(cleanPiano)}</w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve"> , ai sensi e per gli effetti dell'art. 76 del D.P.R. 445/2000, consapevole delle responsabilità e conseguenze civili e penali previste in caso di rilascio di dichiarazioni mendaci e/o formazione di atti falsi e/o uso degli stessi, sotto la sua personale responsabilità,</w:t></w:r>
    </w:p>

    <!-- DICHIARA (MOLTO ARIOSO) -->
    <w:p>
      <w:pPr><w:spacing w:before="280" w:after="280"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>DICHIARA</w:t></w:r>
    </w:p>

    <!-- TESTO DICHIARAZIONE (CALIBRI 11pt) -->
    <w:p>
      <w:pPr>
        <w:spacing w:before="0" w:after="480" w:line="276" w:lineRule="auto"/>
        <w:jc w:val="left"/>
      </w:pPr>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(interaziendaleConfig.testoDichiara)}</w:t></w:r>
    </w:p>

    <!-- SEZIONE INFERIORE: DATA E FIRMA -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="15400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="none"/>
          <w:left w:val="none"/>
          <w:bottom w:val="none"/>
          <w:right w:val="none"/>
          <w:insideH w:val="none"/>
          <w:insideV w:val="none"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="0" w:type="dxa"/>
          <w:left w:w="0" w:type="dxa"/>
          <w:bottom w:w="0" w:type="dxa"/>
          <w:right w:w="0" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="8200"/>
        <w:gridCol w:w="7200"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/></w:trPr>
        <!-- Colonna Sinistra: Luogo, Data e Allegato (mandato a capo una sola volta come da richiesta) -->
        <w:tc>
          <w:tcPr><w:tcW w:w="8200" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(luogoDataStr)}</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:before="240" w:after="0"/><w:jc w:val="left"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:u w:val="single"/></w:rPr><w:t>Allegato: copia documento identità</w:t></w:r>
          </w:p>
        </w:tc>
        <!-- Colonna Destra: Il Partecipante, Nome, Firma con spazio firma -->
        <w:tc>
          <w:tcPr><w:tcW w:w="7200" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="40"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Il Partecipante</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="80"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(cognomeNome)}</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:before="140" w:after="0"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:i/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Firma</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <!-- FOOTER PAGINA 2: SOLO PAG. 2 A DESTRA -->
    <w:p>
      <w:pPr><w:spacing w:before="400" w:after="0"/><w:jc w:val="right"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="666666"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>
        <w:t>Pag. 2</w:t>
      </w:r>
    </w:p>
  `;
}

/**
 * Assembla il file .docx completo per il Registro Individuale Interaziendale (Landscape A4).
 */
function assembleInteraziendaleDocxXml(bodyPagesXml: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${bodyPagesXml}
    <w:sectPr>
      <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
      <w:pgMar w:top="600" w:right="600" w:bottom="600" w:left="600" w:header="300" w:footer="300" w:gutter="0"/>
      <w:cols w:space="720"/>
      <w:docGrid w:linePitch="360"/>
    </w:sectPr>
  </w:body>
</w:document>`;
}

/**
 * Confeziona lo ZIP OpenXML standard .docx includendo immagini, stili Calibri e relazioni.
 */
async function packageZipDocx(documentXml: string): Promise<Blob> {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rIdAnita" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/anita.png"/>
  <Relationship Id="rIdEbilog" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/ebilog.png"/>
</Relationships>`
  );

  zip.file('word/media/anita.png', base64ToUint8Array(ANITA_LOGO_BASE64));
  zip.file('word/media/ebilog.png', base64ToUint8Array(EBILOG_LOGO_BASE64));

  zip.file(
    'word/settings.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:defaultTabStop w:val="720"/>
</w:settings>`
  );

  // word/styles.xml: Calibri 11pt di default conforme ad ECMA-376 CT_RPr sequence
  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/>
        <w:color w:val="000000"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
        <w:lang w:val="it-IT"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
      <w:sz w:val="22"/>
      <w:szCs w:val="22"/>
      <w:lang w:val="it-IT"/>
    </w:rPr>
  </w:style>
</w:styles>`
  );

  zip.file('word/document.xml', documentXml);

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

/**
 * Genera il documento Word (.docx) di 2 pagine per il singolo allievo:
 * - Pagina 1: Foglio Firma Individuale
 * - Pagina 2: Dichiarazione Sostitutiva di Certificazione
 */
export async function generateSingleInteraziendaleDocx(
  participant: RegisterParticipant,
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig = DEFAULT_PLATFORM_CONFIG,
  interaziendaleConfig: InteraziendaleConfig = DEFAULT_INTERAZIENDALE_CONFIG
): Promise<Blob> {
  globalDocIdCounter = 1;
  const page1Xml = buildPage1FoglioFirmaXml(participant, courseData, platformConfig);
  const page2Xml = buildPage2DichiarazioneXml(participant, courseData, interaziendaleConfig);

  const combinedXml = page1Xml + page2Xml;
  const docXml = assembleInteraziendaleDocxXml(combinedXml);
  return packageZipDocx(docXml);
}

/**
 * Genera un unico file Word (.docx) cumulativo contenente per ciascun allievo le sue 2 pagine:
 * Allievo 1 (Pag. 1 e Pag. 2) -> Allievo 2 (Pag. 1 e Pag. 2) -> ...
 */
export async function generateCombinedInteraziendaleDocx(
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig = DEFAULT_PLATFORM_CONFIG,
  interaziendaleConfig: InteraziendaleConfig = DEFAULT_INTERAZIENDALE_CONFIG
): Promise<Blob> {
  globalDocIdCounter = 1;
  const participants = courseData.partecipanti.length > 0 ? courseData.partecipanti : [
    { id: 'default', cognome: 'PORCO', nome: 'RAFFAELE', codiceFiscale: 'PRCRFL94M12D086M' }
  ];

  const pageBreakXml = '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>';
  const allPartsXml = participants.map((p) => {
    const page1 = buildPage1FoglioFirmaXml(p, courseData, platformConfig);
    const page2 = buildPage2DichiarazioneXml(p, courseData, interaziendaleConfig);
    return page1 + page2;
  }).join(pageBreakXml);

  const docXml = assembleInteraziendaleDocxXml(allPartsXml);
  return packageZipDocx(docXml);
}

/**
 * Genera un archivio ZIP contenente un file Word (.docx) separato di 2 pagine per ciascun allievo.
 * Nel caso di 2 o più partecipanti garantisce che ogni allievo abbia il proprio file singolo.
 */
export async function generateInteraziendaleZipArchive(
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig = DEFAULT_PLATFORM_CONFIG,
  interaziendaleConfig: InteraziendaleConfig = DEFAULT_INTERAZIENDALE_CONFIG
): Promise<Blob> {
  const participants = courseData.partecipanti.length > 0 ? courseData.partecipanti : [
    { id: 'default', cognome: 'PORCO', nome: 'RAFFAELE', codiceFiscale: 'PRCRFL94M12D086M' }
  ];

  const zip = new JSZip();
  const usedNames = new Set<string>();

  for (let i = 0; i < participants.length; i++) {
    const p = participants[i];
    const docxBlob = await generateSingleInteraziendaleDocx(
      p,
      courseData,
      platformConfig,
      interaziendaleConfig
    );

    const safeCognome = (p.cognome || `Allievo_${i + 1}`).trim().toUpperCase().replace(/[^a-zA-Z0-9_-]/g, '_');
    const safeNome = (p.nome || '').trim().toUpperCase().replace(/[^a-zA-Z0-9_-]/g, '_');
    const baseName = `Registro_Interaziendale_${safeCognome}${safeNome ? '_' + safeNome : ''}`;

    let finalName = `${baseName}.docx`;
    let counter = 1;
    while (usedNames.has(finalName)) {
      finalName = `${baseName}_${counter}.docx`;
      counter++;
    }
    usedNames.add(finalName);

    zip.file(finalName, docxBlob);
  }

  return zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
