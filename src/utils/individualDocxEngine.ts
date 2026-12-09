/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import JSZip from 'jszip';
import { RegisterCourseData, RegisterParticipant, RegisterSession } from './registerExcelParser';
import { ANITA_LOGO_BASE64, EBILOG_LOGO_BASE64 } from './registerLogos';

export interface IndividualPlatformConfig {
  indirizzoUrl: string;
  usernameFormula: string;
  passwordFormula: string;
}

export const DEFAULT_PLATFORM_CONFIG: IndividualPlatformConfig = {
  indirizzoUrl: '',
  usernameFormula: '',
  passwordFormula: '',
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
 * Dimensioni precise in EMUs per garantire assenza assoluta di deformazioni (stretch)
 */
const ANITA_CX = 1857778; // 480000 * (209/54)
const ANITA_CY = 480000;
const EBILOG_CX = 1186667; // 480000 * (178/72)
const EBILOG_CY = 480000;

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
 * Genera il blocco XML per la singola pagina di un allievo (formato orizzontale Landscape A4).
 * Layout 1:1 identico allo screenshot con font Calibri e schema OpenXML rigorosamente valido.
 */
function buildIndividualPageXml(
  participant: RegisterParticipant,
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig,
  pageNum: number
): string {
  const sessions = courseData.sessioni || [];
  const totalHours = courseData.oreTotali || sessions.reduce((acc, s) => acc + s.ore, 0);
  const codicePiano = courseData.codicePianoFormativo || '';
  const azienda = courseData.aziendaNome || '';
  const titoloCorso = courseData.titoloCorso || '';
  const codiceAzione = courseData.codiceCorso || '';
  const resolvedIndirizzo = (courseData.indirizzoSede || platformConfig.indirizzoUrl || '').trim();

  const totalSessionRows = Math.max(10, sessions.length);

  let sessionRowsXml = '';
  for (let i = 0; i < totalSessionRows; i++) {
    const s: RegisterSession | undefined = sessions[i];
    const dataVal = s?.data || '';
    const startH = s?.orario ? s.orario.split('-')[0].trim() : '';
    const endH = s?.orario ? s.orario.split('-')[1]?.trim() || '' : '';
    const oreVal = s?.ore ? String(s.ore) : '';
    const modVal = s ? (courseData.modalitaFormativa || 'TELEPRESENZA') : '';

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
        <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(codicePiano)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(codiceAzione)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="6800" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(titoloCorso)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${totalHours}</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="40" w:after="60"/></w:pPr></w:p>

    <!-- TABELLA 2: DATI PARTECIPANTE E PIATTAFORMA -->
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
        <w:trPr><w:cantSplit/><w:trHeight w:val="750" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="3400" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(participant.cognome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(participant.nome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(participant.codiceFiscale || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5200" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
          ${(() => {
            const userVal = (platformConfig.usernameFormula || '').trim();
            const passVal = (platformConfig.passwordFormula || '').trim();
            const lines: string[] = [];
            if (resolvedIndirizzo) {
              lines.push(resolvedIndirizzo);
            }
            if (userVal) {
              lines.push(`Username: ${userVal}`);
            }
            if (passVal) {
              lines.push(`Password: ${passVal}`);
            }
            if (lines.length === 0) {
              return `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr></w:p>`;
            }
            return lines
              .map((line, i) => {
                const afterSpace = i < lines.length - 1 ? '20' : '0';
                return `<w:p><w:pPr><w:spacing w:before="0" w:after="${afterSpace}"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(line)}</w:t></w:r></w:p>`;
              })
              .join('\n          ');
          })()}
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

    <!-- NUMERO PAGINA IN BASSO A DESTRA -->
    <w:p>
      <w:pPr><w:spacing w:before="40" w:after="0"/><w:jc w:val="right"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="666666"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>
        <w:t>Pag. ${pageNum}</w:t>
      </w:r>
    </w:p>
  `;
}

/**
 * Assembla il file XML finale del documento Word in formato Landscape A4
 */
function assembleDocxXml(bodyPagesXml: string): string {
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
 * Confeziona lo ZIP OpenXML standard .docx includendo immagini, font Calibri e relazioni.
 */
async function packageZipDocx(documentXml: string): Promise<Blob> {
  const zip = new JSZip();

  // [Content_Types].xml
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

  // _rels/.rels
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  // word/_rels/document.xml.rels (Loghi Anita ed Ebilog)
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

  // Immagini binarie
  zip.file('word/media/anita.png', base64ToUint8Array(ANITA_LOGO_BASE64));
  zip.file('word/media/ebilog.png', base64ToUint8Array(EBILOG_LOGO_BASE64));

  zip.file(
    'word/settings.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:defaultTabStop w:val="720"/>
</w:settings>`
  );

  // word/styles.xml (Font Calibri pulito ufficiale, schema-compliant CT_RPr sequence)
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

  // word/document.xml
  zip.file('word/document.xml', documentXml);

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

/**
 * Genera il file Word (.docx) per un singolo partecipante.
 */
export async function generateSingleIndividualDocx(
  participant: RegisterParticipant,
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig = DEFAULT_PLATFORM_CONFIG
): Promise<Blob> {
  globalDocIdCounter = 1;
  const pageXml = buildIndividualPageXml(participant, courseData, platformConfig, 1);
  const docXml = assembleDocxXml(pageXml);
  return packageZipDocx(docXml);
}

/**
 * Genera un unico file Word (.docx) cumulativo contenente le pagine di tutti i partecipanti,
 * ciascuno sulla propria pagina Landscape A4 separata da interruzione di pagina.
 */
export async function generateCombinedIndividualDocx(
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig = DEFAULT_PLATFORM_CONFIG
): Promise<Blob> {
  globalDocIdCounter = 1;
  const participants = courseData.partecipanti.length > 0 ? courseData.partecipanti : [
    { id: 'default', cognome: 'SIMI', nome: 'CAMILLA', codiceFiscale: 'SMICLL99L63B157A' }
  ];

  const pageBreakXml = '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>';
  const pagesXml = participants.map((p, idx) => {
    return buildIndividualPageXml(p, courseData, platformConfig, idx + 1);
  }).join(pageBreakXml);

  const docXml = assembleDocxXml(pagesXml);
  return packageZipDocx(docXml);
}

/**
 * Genera un archivio ZIP contenente un file Word (.docx) separato per ciascun allievo.
 */
export async function generateIndividualZipArchive(
  courseData: RegisterCourseData,
  platformConfig: IndividualPlatformConfig = DEFAULT_PLATFORM_CONFIG
): Promise<Blob> {
  const participants = courseData.partecipanti.length > 0 ? courseData.partecipanti : [
    { id: 'default', cognome: 'SIMI', nome: 'CAMILLA', codiceFiscale: 'SMICLL99L63B157A' }
  ];

  const zip = new JSZip();
  const usedNames = new Set<string>();

  for (let i = 0; i < participants.length; i++) {
    const p = participants[i];
    const docxBlob = await generateSingleIndividualDocx(p, courseData, platformConfig);

    const safeCognome = (p.cognome || `Allievo_${i + 1}`).trim().toUpperCase().replace(/[^a-zA-Z0-9_-]/g, '_');
    const safeNome = (p.nome || '').trim().toUpperCase().replace(/[^a-zA-Z0-9_-]/g, '_');
    const baseName = `Registro_Individuale_${safeCognome}${safeNome ? '_' + safeNome : ''}`;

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

