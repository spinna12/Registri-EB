/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import JSZip from 'jszip';
import { RegisterCourseData, parseDocentiList } from './registerExcelParser';
import { EBILOG_LOGO_BASE64, ANITA_LOGO_BASE64 } from './registerLogos';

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
 * Converte una stringa base64 in Uint8Array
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

let docIdCounter = 1;

/**
 * Genera l'XML di un'immagine incorporata in Word (OpenXML DrawingML conforme ISO/IEC 29500)
 */
function makeDrawingXml(rId: string, cx: number, cy: number, name: string): string {
  const docId = docIdCounter++;
  return `<w:r>
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="${cx}" cy="${cy}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        <wp:docPr id="${docId}" name="${escapeXml(name)}"/>
        <wp:cNvGraphicFramePr>
          <a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
        </wp:cNvGraphicFramePr>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:nvPicPr>
                <pic:cNvPr id="${docId}" name="${escapeXml(name)}"/>
                <pic:cNvPicPr/>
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
 * Genera il file Word .docx del REGISTRO CORSO 100% conforme agli screenshot ufficiali
 * Struttura OpenXML ECMA-376 rigorosa senza errori all'apertura in Microsoft Word
 */
export async function generateRegisterDocx(data: RegisterCourseData): Promise<Blob> {
  const zip = new JSZip();

  const sessions = data.sessioni && data.sessioni.length > 0 ? data.sessioni : [
    { id: 'def-1', data: '09/07/2026', ore: 4, orario: '09:00-13:00', fascia: 'MATTINO' as const }
  ];
  const participants = data.partecipanti || [];
  const N = sessions.length;
  const totalPages = 5 + N;
  const firstSessionPage = 4;
  const lastSessionPage = 3 + N;

  // 1. [Content_Types].xml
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
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/footer2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`
  );

  // 2. _rels/.rels
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  // 3. word/_rels/document.xml.rels
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rIdHeaderFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdHeaderDefault" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
  <Relationship Id="rIdFooterFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdFooterDefault" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/>
  <Relationship Id="rIdAnita" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/anita_logo.png"/>
</Relationships>`
  );

  // 4. word/_rels/header1.xml.rels e header2.xml.rels
  zip.file(
    'word/_rels/header1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdEbilog" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/ebilog_logo.png"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/header2.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdAnita" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/anita_logo.png"/>
</Relationships>`
  );

  // 5. word/media/ loghi estratti in alta risoluzione
  zip.file('word/media/ebilog_logo.png', base64ToUint8Array(EBILOG_LOGO_BASE64));
  zip.file('word/media/anita_logo.png', base64ToUint8Array(ANITA_LOGO_BASE64));

  // 6. word/settings.xml
  zip.file(
    'word/settings.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:defaultTabStop w:val="720"/>
</w:settings>`
  );

  // 7. word/styles.xml: Calibri 11pt di default (sz=22)
  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:color w:val="000000"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
        <w:lang w:val="it-IT"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:line="240" w:lineRule="auto" w:before="0" w:after="60"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
</w:styles>`
  );

  // 8. word/header1.xml (Intestazione Pagina 1: Logo Ebilog a sinistra e Bando a destra)
  // Notare: obbligatorio <w:p> dopo la tabella per piena conformità Word
  docIdCounter = 1;
  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="9600" w:type="dxa"/>
      <w:tblBorders>
        <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>
        <w:insideH w:val="none"/><w:insideV w:val="none"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tblGrid>
      <w:gridCol w:w="4800"/>
      <w:gridCol w:w="4800"/>
    </w:tblGrid>
    <w:tr>
      <w:tc>
        <w:tcPr><w:tcW w:w="4800" w:type="dxa"/></w:tcPr>
        <w:p>${makeDrawingXml('rIdEbilog', 1335000, 540000, 'Logo Ebilog')}</w:p>
      </w:tc>
      <w:tc>
        <w:tcPr><w:tcW w:w="4800" w:type="dxa"/></w:tcPr>
        <w:p>
          <w:pPr><w:spacing w:line="240" w:lineRule="auto"/><w:jc w:val="right"/></w:pPr>
          <w:r>
            <w:rPr><w:b/><w:color w:val="444444"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>
            <w:t>BANDO PER LA FORMAZIONE DEI LAVORATORI</w:t>
          </w:r>
          <w:r>
            <w:rPr><w:b/><w:color w:val="444444"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>
            <w:br/>
            <w:t>DELLE AZIENDE ADERENTI 2026</w:t>
          </w:r>
        </w:p>
      </w:tc>
    </w:tr>
  </w:tbl>
  <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
</w:hdr>`
  );

  // 9. word/header2.xml (Intestazione Pagine Successive: Logo Anita Business centrato)
  zip.file(
    'word/header2.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:p>
    <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>
    ${makeDrawingXml('rIdAnita', 2100000, 542500, 'Logo Anita Business')}
  </w:p>
</w:hdr>`
  );

  // 10. word/footer1.xml (Piè di Pagina Pagina 1: Dati societari ufficiali Anita Business)
  zip.file(
    'word/footer1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
    <w:r>
      <w:rPr><w:i/><w:color w:val="666666"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>
      <w:t>ANITA BUSINESS Srl Unipersonale - Società ad unico socio soggetta ad attività di direzione e coordinamento di ANITA</w:t>
    </w:r>
  </w:p>
  <w:p>
    <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
    <w:r>
      <w:rPr><w:i/><w:color w:val="666666"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>
      <w:t>Sede Legale: Via Oglio, 9 - 00198 ROMA • Tel. 06 8550263 • info@anitabusiness.it</w:t>
    </w:r>
  </w:p>
  <w:p>
    <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
    <w:r>
      <w:rPr><w:i/><w:color w:val="666666"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>
      <w:t>Sede Operativa: Viale Gino Cervi, 14 int.1/B - 00139 ROMA • Tel. 06 24304662</w:t>
    </w:r>
  </w:p>
  <w:p>
    <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
    <w:r>
      <w:rPr><w:i/><w:color w:val="666666"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>
      <w:t>P.I. 00865321004 - Numero REA RM 424003 - Codice Fiscale 00291860336 e n. iscr.ne Registro Imprese • Capitale Sociale euro 119.000,00 interamente versato</w:t>
    </w:r>
  </w:p>
</w:ftr>`
  );

  // 11. word/footer2.xml (Piè di Pagina predefinito per le altre pagine: vuoto e valido)
  zip.file(
    'word/footer2.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
</w:ftr>`
  );

  // Costruzione delle pagine in word/document.xml
  let docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>`;

  const pageBreakXml = `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;

  // Assicuriamo spazio dopo i due punti
  const formatCodeWithSpace = (val: string) => {
    if (!val) return 'ID: 1.072';
    return val.replace(/:\s*/g, ': ');
  };

  // =========================================================================
  // PAGINA 1: COPERTINA REGISTRO
  // =========================================================================
  docXml += `
    <!-- PAGINA 1: COPERTINA -->
    <w:p><w:pPr><w:spacing w:before="120" w:after="240"/><w:jc w:val="center"/></w:pPr>${makeDrawingXml('rIdAnita', 1990725, 514350, 'Logo Anita Business')}</w:p>

    <!-- BOX TITOLO REGISTRO PRESENZE ALLIEVI (Calibri Corpo 14 = sz 28) -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9200" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="double" w:sz="12" w:space="0" w:color="000000"/>
          <w:left w:val="double" w:sz="12" w:space="0" w:color="000000"/>
          <w:bottom w:val="double" w:sz="12" w:space="0" w:color="000000"/>
          <w:right w:val="double" w:sz="12" w:space="0" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="9200"/>
      </w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9200" w:type="dxa"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="140" w:after="140"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>REGISTRO PRESENZE ALLIEVI</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p>
      <w:pPr><w:spacing w:before="240" w:after="60"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/><w:b/></w:rPr><w:t>PIANO FORMATIVO AZIENDALE</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:before="40" w:after="40"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(data.aziendaNome || '')}</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:before="0" w:after="160"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">CODICE PIANO FORMATIVO: </w:t></w:r>
      <w:r><w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(formatCodeWithSpace(data.codicePianoFormativo))}</w:t></w:r>
    </w:p>

    <!-- Linea separatrice nera centrata a larghezza parziale (6400 dxa) come da Desiderata 1 -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="6400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>
          <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="6400"/></w:tblGrid>
      <w:tr><w:tc><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p></w:tc></w:tr>
    </w:tbl>
    <w:p><w:pPr><w:spacing w:before="0" w:after="200"/></w:pPr></w:p>

    <!-- BOX CENTRALE DATI CORSO: con a capo / respiro tra una voce e l'altra -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9200" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="9200"/>
      </w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9200" w:type="dxa"/></w:tcPr>
          
          <!-- Voce 1 -->
          <w:p>
            <w:pPr><w:spacing w:before="100" w:after="60"/></w:pPr>
            <w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">CODICE IDENTIFICATIVO AZIONE FORMATIVA: </w:t></w:r>
            <w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(data.codiceCorso || '')}</w:t></w:r>
          </w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>

          <!-- Voce 2 -->
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr>
            <w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">TITOLO AZIONE FORMATIVA: </w:t></w:r>
            <w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(data.titoloCorso || '')}</w:t></w:r>
          </w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>

          <!-- Voce 3 -->
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr>
            <w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">PERIODO: </w:t></w:r>
            <w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(data.periodo || '')}</w:t></w:r>
          </w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>

          <!-- Voce 4 -->
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr>
            <w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">SEDE DI SVOLGIMENTO DEL CORSO: </w:t></w:r>
            <w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>${(data.indirizzoSede || '').split(/\r?\n/).map((line, idx) => `${idx > 0 ? '<w:br/>' : ''}<w:t xml:space="preserve">${escapeXml(line)}</w:t>`).join('')}</w:r>
          </w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>

          <!-- Voce 5 -->
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr>
            <w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">NUMERO DI ORE PREVISTE PER LA FORMAZIONE: </w:t></w:r>
            <w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${data.oreTotali || 0}</w:t></w:r>
          </w:p>

          <!-- Spazio vuoto interno per raggiungere l'altezza di Desiderata 1 -->
          <w:p><w:pPr><w:spacing w:before="0" w:after="160"/></w:pPr></w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="160"/></w:pPr></w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="160"/></w:pPr></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p>
      <w:pPr><w:spacing w:before="240" w:after="160"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Il presente registro è composto di n° ${totalPages} pagine, numerate dalla n° ${firstSessionPage} alla n° ${lastSessionPage}</w:t></w:r>
    </w:p>
  `;

  // =========================================================================
  // PAGINA 2: ELENCO DOCENTI O ALTRE FIGURE
  // =========================================================================
  docXml += pageBreakXml;
  docXml += `
    <!-- PAGINA 2: ELENCO DOCENTI -->
    <w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr></w:p>

    <!-- BOX TITOLO -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="9400"/>
      </w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9400" w:type="dxa"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="100" w:after="100"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:b/><w:sz w:val="21"/></w:rPr><w:t>ELENCO DEI DOCENTI O DI ALTRE FIGURE PRESENTI NELL’INTERVENTO FORMATIVO</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="0" w:after="160"/></w:pPr></w:p>

    <!-- TABELLA DOCENTI: Incarichi in corsivo (non bold), nomi in Calibri 11 (sz=22) -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
          <w:insideH w:val="single" w:sz="6" w:color="000000"/>
          <w:insideV w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="0" w:type="dxa"/>
          <w:left w:w="120" w:type="dxa"/>
          <w:bottom w:w="0" w:type="dxa"/>
          <w:right w:w="120" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="2400"/>
        <w:gridCol w:w="2600"/>
        <w:gridCol w:w="2400"/>
        <w:gridCol w:w="2000"/>
      </w:tblGrid>
      <!-- HEADER TABELLA -->
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="300" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>INCARICO</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>COGNOME</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>NOME</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>FIRMA</w:t></w:r></w:p></w:tc>
      </w:tr>
      <!-- RIGHE DOCENTI: solo corsivo, senza grassetto per gli incarichi -->
      ${(() => {
        const docentiList = parseDocentiList(data.docente || '');
        const docentiRows = docentiList.length > 0 ? docentiList : [''];
        return docentiRows
          .map((docName) => {
            const nameParts = docName.split(/\s+/).filter(Boolean);
            const docCognome = nameParts[0] || docName;
            const docNome = nameParts.slice(1).join(' ');
            return `
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:ind w:left="120"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:i/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>DOCENTE</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(docCognome)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(docNome)}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc>
      </w:tr>`;
          })
          .join('');
      })()}
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:ind w:left="120"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:i/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>TUTOR</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(data.tutor || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:ind w:left="120"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:i/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>COORDINATORE</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml((data.coordinatore || '').split(' ')[0] || 'OLIVIERI')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml((data.coordinatore || '').split(' ').slice(1).join(' ') || 'CONSUELO')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:ind w:left="120"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:i/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>RESP.LE PROGETTO</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml((data.responsabileProgetto || '').split(' ').slice(0, -1).join(' ') || 'MELISE FRIGO')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml((data.responsabileProgetto || '').split(' ').slice(-1).join(' ') || 'PAOLA')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc>
      </w:tr>
  `;

  // Righe vuote di riempimento pagina 2 (mantiene impaginazione costante al crescere dei docenti)
  const docentiExtraCount = Math.max(0, parseDocentiList(data.docente || '').length - 1);
  const emptyFillerCount = Math.max(12, 20 - docentiExtraCount);
  for (let i = 0; i < emptyFillerCount; i++) {
    docXml += `
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p/></w:tc>
      </w:tr>`;
  }
  docXml += `</w:tbl>`;

  // =========================================================================
  // PAGINA 3: ELENCO NUMERATO DEGLI ALLIEVI
  // =========================================================================
  docXml += pageBreakXml;
  docXml += `
    <!-- PAGINA 3: ELENCO ALLIEVI -->
    <w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr></w:p>

    <!-- BOX TITOLO: più fino (sz=4, padding ridotto) -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="9400"/>
      </w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9400" w:type="dxa"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="60" w:after="60"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:b/><w:sz w:val="21"/></w:rPr><w:t>ELENCO NUMERATO DEGLI ALLIEVI</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr></w:p>

    <!-- TABELLA ALLIEVI (25 righe): numeri in Calibri Bold 12 (sz=24), nomi in Calibri 11 (sz=22) -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
          <w:insideH w:val="single" w:sz="6" w:color="000000"/>
          <w:insideV w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="0" w:type="dxa"/>
          <w:left w:w="120" w:type="dxa"/>
          <w:bottom w:w="0" w:type="dxa"/>
          <w:right w:w="120" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="700"/>
        <w:gridCol w:w="3000"/>
        <w:gridCol w:w="2700"/>
        <w:gridCol w:w="3000"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="300" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>N.</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>COGNOME</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>NOME</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>CODICE FISCALE</w:t></w:r></w:p></w:tc>
      </w:tr>
  `;

  for (let idx = 0; idx < 30; idx++) {
    const p = participants[idx];
    docXml += `
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="270" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t>${idx + 1}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(p?.cognome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(p?.nome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(p?.codiceFiscale || '')}</w:t></w:r></w:p></w:tc>
      </w:tr>`;
  }
  docXml += `</w:tbl>`;

  // Box NOTE ALLIEVI (alto e vuoto all'interno, come da Desiderata 3)
  docXml += `
    <w:p><w:pPr><w:spacing w:before="60" w:after="20"/></w:pPr></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="60" w:type="dxa"/>
          <w:left w:w="120" w:type="dxa"/>
          <w:bottom w:w="60" w:type="dxa"/>
          <w:right w:w="120" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="9400"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="700" w:hRule="atLeast"/></w:trPr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9400" w:type="dxa"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="40" w:after="40"/></w:pPr>
            <w:r><w:rPr><w:b/><w:sz w:val="20"/></w:rPr><w:t>NOTE:</w:t></w:r>
          </w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="200"/></w:pPr></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <!-- Testo esplicativo all'esterno sotto al box come in Desiderata 3 -->
    <w:p>
      <w:pPr><w:spacing w:before="60" w:after="0"/></w:pPr>
      <w:r>
        <w:rPr><w:sz w:val="17"/><w:color w:val="333333"/></w:rPr>
        <w:t>Specificare nelle note i possibili abbandoni dei corsisti e le eventuali sostituzioni</w:t>
      </w:r>
    </w:p>
  `;

  // =========================================================================
  // PAGINE SESSIONI CORSO (da 4 a 3 + N)
  // Struttura 100% conforme a image_0f603ed7.png:
  // 1) Data e Mattino/Pomeriggio come paragrafo con tabulazione destra (nessun conflitto tra tabelle adiacenti)
  // 2) Tabella a 6 colonne con bordo esterno doppio, coerente con lo screenshot originale
  // =========================================================================
  sessions.forEach((sess, sIdx) => {
    const pageNum = 4 + sIdx;
    const isMattino = sess.fascia === 'MATTINO';

    const startH = sess.orario ? sess.orario.split('-')[0].trim() : '09:00';
    const endH = sess.orario ? sess.orario.split('-')[1]?.trim() || '12:00' : '12:00';
    const formattedStart = startH.includes(':') ? (startH.split(':')[0].padStart(2, '0') + ':' + startH.split(':')[1]) : startH;
    const formattedEnd = endH.includes(':') ? (endH.split(':')[0].padStart(2, '0') + ':' + endH.split(':')[1]) : endH;

    // Lista contenuti delle 25 righe del box Programma Svolto a destra (image_35d58092.png e Desiderata_d5f38521.png)
    const rightColProgrammaRows: Array<{ label?: string; bold?: string; italic?: string; empty?: boolean; isDotLine?: boolean; isHours?: boolean; startH?: string; endH?: string }> = [
      { label: sess.materia ? 'Materia: ' + sess.materia : 'Materia' },                                               // Row 1 (N° 1)
      { label: sess.argomento ? 'Argomento: ' + sess.argomento : 'Argomento' },                                       // Row 2 (N° 2)
      { empty: true },                                                                                                // Row 3 (N° 3)
      { isHours: true, startH: formattedStart, endH: formattedEnd },                                                  // Row 4 (N° 4)
      { italic: 'Nominativo Docente ', bold: parseDocentiList(sess.docente || data.docente || '').join(', ') }, // Row 5 (N° 5)
      { bold: 'Firma Docente' },                                                                                      // Row 6 (N° 6)
      { italic: 'Nominativo Codocente' },                                                                             // Row 7 (N° 7)
      { bold: 'Firma Codocente' },                                                                                    // Row 8 (N° 8)
      { label: 'Materia' },                                                                                           // Row 9 (N° 9)
      { label: 'Argomento' },                                                                                         // Row 10 (N° 10)
      { empty: true },                                                                                                // Row 11 (N° 11)
      { label: 'Dalle ore ............alle ore.............', isDotLine: true },                                      // Row 12 (N° 12)
      { italic: 'Nominativo Docente' },                                                                               // Row 13 (N° 13)
      { bold: 'Firma Docente' },                                                                                      // Row 14 (N° 14)
      { italic: 'Nominativo Codocente' },                                                                             // Row 15 (N° 15)
      { bold: 'Firma Codocente' },                                                                                    // Row 16 (N° 16)
      { label: 'Materia' },                                                                                           // Row 17 (N° 17)
      { label: 'Argomento' },                                                                                         // Row 18 (N° 18)
      { empty: true },                                                                                                // Row 19 (N° 19)
      { label: 'Dalle ore ............alle ore.............', isDotLine: true },                                      // Row 20 (N° 20)
      { italic: 'Nominativo Docente' },                                                                               // Row 21 (N° 21)
      { bold: 'Firma Docente' },                                                                                      // Row 22 (N° 22)
      { italic: 'Nominativo Codocente' },                                                                             // Row 23 (N° 23)
      { bold: 'Firma Codocente' },                                                                                    // Row 24 (N° 24)
      { empty: true },                                                                                                // Row 25 (N° 25)
    ];

    // Contenuti sotto la riga 25 (Tutor, Coordinatore)
    const rightColTutorRows = [
      { label: data.tutor ? 'Nominativo Tutor: ' + data.tutor : 'Nominativo Tutor' },
      { label: 'Dalle ore ............alle ore.............' },
      { bold: 'Firma Tutor' },
      { label: 'Coordinatore ', bold: data.coordinatore },
      { bold: 'Firma Coordinatore' },
      { empty: true },
    ];

    docXml += pageBreakXml;
    docXml += `
      <!-- PAGINA SESSIONE ${sIdx + 1} (Pag. ${pageNum}) -->
      <w:p>
        <w:pPr><w:spacing w:before="40" w:after="140"/><w:jc w:val="right"/></w:pPr>
        <w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>Pag. n°: ${pageNum} di ${lastSessionPage}</w:t></w:r>
      </w:p>

      <!-- RIGA DATA E FASCIA MATTINO/POMERIGGIO: tabella a 1 riga senza bordi, perfetta al 100% (9400 dxa) -->
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="9400" w:type="dxa"/>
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
          <w:gridCol w:w="3800"/>
          <w:gridCol w:w="1800"/>
          <w:gridCol w:w="140"/>
          <w:gridCol w:w="340"/>
          <w:gridCol w:w="2840"/>
          <w:gridCol w:w="140"/>
          <w:gridCol w:w="340"/>
        </w:tblGrid>
        <w:tr>
          <w:trPr><w:cantSplit/><w:trHeight w:val="340" w:hRule="atLeast"/></w:trPr>
          <!-- Cella 1: Data 15/10/2026 -->
          <w:tc>
            <w:tcPr><w:tcW w:w="3800" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Data ${escapeXml(sess.data)}</w:t></w:r></w:p>
          </w:tc>
          <!-- Cella 2: MATTINO -->
          <w:tc>
            <w:tcPr><w:tcW w:w="1800" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>MATTINO</w:t></w:r></w:p>
          </w:tc>
          <!-- Cella 3: spaziatore -->
          <w:tc>
            <w:tcPr><w:tcW w:w="140" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
          </w:tc>
          <!-- Cella 4: Box quadrato MATTINO -->
          <w:tc>
            <w:tcPr>
              <w:tcW w:w="340" w:type="dxa"/>
              <w:tcBorders>
                <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
                <w:left w:val="single" w:sz="12" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>
                <w:right w:val="single" w:sz="12" w:space="0" w:color="000000"/>
              </w:tcBorders>
              <w:vAlign w:val="center"/>
            </w:tcPr>
            <w:p>
              <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>
              <w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${isMattino ? 'X' : ''}</w:t></w:r>
            </w:p>
          </w:tc>
          <!-- Cella 5: POMERIGGIO -->
          <w:tc>
            <w:tcPr><w:tcW w:w="2840" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>POMERIGGIO</w:t></w:r></w:p>
          </w:tc>
          <!-- Cella 6: spaziatore -->
          <w:tc>
            <w:tcPr><w:tcW w:w="140" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
          </w:tc>
          <!-- Cella 7: Box quadrato POMERIGGIO -->
          <w:tc>
            <w:tcPr>
              <w:tcW w:w="340" w:type="dxa"/>
              <w:tcBorders>
                <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
                <w:left w:val="single" w:sz="12" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>
                <w:right w:val="single" w:sz="12" w:space="0" w:color="000000"/>
              </w:tcBorders>
              <w:vAlign w:val="center"/>
            </w:tcPr>
            <w:p>
              <w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>
              <w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${!isMattino ? 'X' : ''}</w:t></w:r>
            </w:p>
          </w:tc>
        </w:tr>
      </w:tbl>

      <!-- Spazio di separazione tra riga dati e tabella -->
      <w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr></w:p>

      <!-- UNICA TABELLA NATIVA A 6 COLONNE: 100% CONFORME A DESIDERATA -->
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="9400" w:type="dxa"/>
          <w:jc w:val="center"/>
          <w:tblBorders>
            <w:top w:val="double" w:sz="12" w:space="0" w:color="000000"/>
            <w:left w:val="double" w:sz="12" w:space="0" w:color="000000"/>
            <w:bottom w:val="double" w:sz="12" w:space="0" w:color="000000"/>
            <w:right w:val="double" w:sz="12" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="6" w:color="000000"/>
            <w:insideV w:val="single" w:sz="6" w:color="000000"/>
          </w:tblBorders>
          <w:tblCellMar>
            <w:top w:w="0" w:type="dxa"/>
            <w:left w:w="80" w:type="dxa"/>
            <w:bottom w:w="0" w:type="dxa"/>
            <w:right w:w="80" w:type="dxa"/>
          </w:tblCellMar>
        </w:tblPr>
        <w:tblGrid>
          <w:gridCol w:w="420"/>
          <w:gridCol w:w="2050"/>
          <w:gridCol w:w="1600"/>
          <w:gridCol w:w="1300"/>
          <w:gridCol w:w="1300"/>
          <w:gridCol w:w="2730"/>
        </w:tblGrid>

        <!-- RIGA 1: Header Principale N° (vMerge) | PARTECIPANTI (gridSpan 4) | Programma svolto -->
        <w:tr>
          <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
          <w:tc>
            <w:tcPr><w:tcW w:w="420" w:type="dxa"/><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="18"/></w:rPr><w:t>N°</w:t></w:r></w:p>
          </w:tc>
          <w:tc>
            <w:tcPr><w:tcW w:w="6250" w:type="dxa"/><w:gridSpan w:val="4"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="18"/></w:rPr><w:t>PARTECIPANTI</w:t></w:r></w:p>
          </w:tc>
          <w:tc>
            <w:tcPr><w:tcW w:w="2730" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="17"/></w:rPr><w:t>Programma svolto</w:t></w:r></w:p>
          </w:tc>
        </w:tr>

        <!-- RIGA 2: Sotto-intestazioni Colonne: N° (continue) | Cognome | Nome | Firma Entrata | Firma Uscita | Nota -->
        <w:tr>
          <w:trPr><w:cantSplit/><w:trHeight w:val="240" w:hRule="atLeast"/></w:trPr>
          <w:tc>
            <w:tcPr><w:tcW w:w="420" w:type="dxa"/><w:vMerge w:val="continue"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
          </w:tc>
          <w:tc><w:tcPr><w:tcW w:w="2050" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="10" w:after="10"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>Cognome</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="10" w:after="10"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>Nome</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="1300" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="10" w:after="10"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="15"/></w:rPr><w:t>Firma Entrata</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="1300" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="10" w:after="10"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="15"/></w:rPr><w:t>Firma Uscita</w:t></w:r></w:p></w:tc>
          <w:tc>
            <w:tcPr><w:tcW w:w="2730" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="10" w:after="10"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:i/><w:sz w:val="14"/></w:rPr><w:t>(Evidenziare eventuali esercitazioni)</w:t></w:r></w:p>
          </w:tc>
        </w:tr>
    `;

    // RIGHE 3 A 27: 25 partecipanti a sinistra, e corrispondente voce didattica a destra
    for (let pIdx = 0; pIdx < 25; pIdx++) {
      const p = participants[pIdx];
      const rightRow = rightColProgrammaRows[pIdx] || { empty: true };

      let rightCellXml = '<w:p><w:pPr><w:ind w:left="60"/><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="auto"/></w:pPr>';
      if (rightRow.empty) {
        rightCellXml += '</w:p>';
      } else if (rightRow.isHours) {
        rightCellXml += `<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">Dalle ore </w:t></w:r>`;
        rightCellXml += `<w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(rightRow.startH || '')}</w:t></w:r>`;
        rightCellXml += `<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve"> alle ore </w:t></w:r>`;
        rightCellXml += `<w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(rightRow.endH || '')}</w:t></w:r></w:p>`;
      } else if (rightRow.bold && rightRow.italic) {
        rightCellXml += `<w:r><w:rPr><w:i/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">${escapeXml(rightRow.italic)}</w:t></w:r>`;
        rightCellXml += `<w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(rightRow.bold)}</w:t></w:r></w:p>`;
      } else if (rightRow.bold) {
        rightCellXml += `<w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(rightRow.bold)}</w:t></w:r></w:p>`;
      } else if (rightRow.italic) {
        rightCellXml += `<w:r><w:rPr><w:i/><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(rightRow.italic)}</w:t></w:r></w:p>`;
      } else {
        rightCellXml += `<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(rightRow.label || '')}</w:t></w:r></w:p>`;
      }

      docXml += `
        <w:tr>
          <w:trPr><w:cantSplit/><w:trHeight w:val="250" w:hRule="atLeast"/></w:trPr>
          <w:tc><w:tcPr><w:tcW w:w="420" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${pIdx + 1}</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="2050" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:ind w:left="80"/><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:t>${escapeXml(p?.cognome || '')}</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:ind w:left="80"/><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:t>${escapeXml(p?.nome || '')}</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="1300" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="1300" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p></w:tc>
          <w:tc><w:tcPr><w:tcW w:w="2730" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${rightCellXml}</w:tc>
        </w:tr>`;
    }

    // RIGHE 28 A 33: Blocco Tutor/Coordinatore a destra e spazio unito a sinistra
    rightColTutorRows.forEach((r, idx) => {
      let rightCellXml = '<w:p><w:pPr><w:ind w:left="60"/><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="auto"/></w:pPr>';
      if (r.empty) {
        rightCellXml += '</w:p>';
      } else if (r.label && r.bold) {
        rightCellXml += `<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">${escapeXml(r.label)}</w:t></w:r>`;
        rightCellXml += `<w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(r.bold)}</w:t></w:r></w:p>`;
      } else if (r.bold) {
        rightCellXml += `<w:r><w:rPr><w:b/><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(r.bold)}</w:t></w:r></w:p>`;
      } else {
        rightCellXml += `<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>${escapeXml(r.label || '')}</w:t></w:r></w:p>`;
      }

      const vMergeVal = idx === 0 ? 'restart' : 'continue';
      docXml += `
        <w:tr>
          <w:trPr><w:cantSplit/><w:trHeight w:val="250" w:hRule="atLeast"/></w:trPr>
          <w:tc>
            <w:tcPr><w:tcW w:w="6670" w:type="dxa"/><w:gridSpan w:val="5"/><w:vMerge w:val="${vMergeVal}"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
          </w:tc>
          <w:tc><w:tcPr><w:tcW w:w="2730" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${rightCellXml}</w:tc>
        </w:tr>`;
    });

    // RIGA 34: Presenti e Assenti
    docXml += `
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="300" w:hRule="atLeast"/></w:trPr>
        <w:tc>
          <w:tcPr><w:tcW w:w="5370" w:type="dxa"/><w:gridSpan w:val="4"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="20" w:after="20"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="18"/></w:rPr><w:t>Presenti n°: ______</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="4030" w:type="dxa"/><w:gridSpan w:val="2"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="20" w:after="20"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="18"/></w:rPr><w:t>Assenti n°: ______</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    `;

    // RIGA 35: NOTE (con spazio per note scritte a mano)
    docXml += `
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="380" w:hRule="atLeast"/></w:trPr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9400" w:type="dxa"/><w:gridSpan w:val="6"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="20" w:after="10"/></w:pPr><w:r><w:rPr><w:i/><w:b/><w:sz w:val="16"/></w:rPr><w:t>NOTE:</w:t></w:r></w:p>
          <w:p><w:pPr><w:spacing w:before="0" w:after="40"/></w:pPr></w:p>
        </w:tc>
      </w:tr>
    `;

    docXml += `</w:tbl>`;
  });

  // =========================================================================
  // PAGINA (4 + N): MODULO DI CONSEGNA MATERIALI DIDATTICI
  // =========================================================================
  docXml += pageBreakXml;
  docXml += `
    <!-- PAGINA CONSEGNA MATERIALI DIDATTICI -->
    <w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr></w:p>

    <!-- BOX TITOLO -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="9400"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9400" w:type="dxa"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="50" w:after="50"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:b/><w:sz w:val="21"/></w:rPr><w:t>MODULO DI CONSEGNA DI MATERIALI DIDATTICI</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p>
      <w:pPr><w:spacing w:before="50" w:after="60"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:b/><w:u w:val="single"/><w:sz w:val="18"/></w:rPr><w:t>GLI ALLIEVI DEL CORSO DICHIARANO DI AVER RICEVUTO</w:t></w:r>
    </w:p>

    <!-- TABELLA MATERIALI CONSEGNATI: DESCRIZIONE | QUANTITÀ (con 4 righe vuote come da screenshot originale) -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
          <w:insideH w:val="single" w:sz="6" w:color="000000"/>
          <w:insideV w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="0" w:type="dxa"/>
          <w:left w:w="120" w:type="dxa"/>
          <w:bottom w:w="0" w:type="dxa"/>
          <w:right w:w="120" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="6700"/>
        <w:gridCol w:w="2700"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc>
          <w:tcPr><w:tcW w:w="6700" w:type="dxa"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="21"/></w:rPr><w:t>DESCRIZIONE</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr>
          <w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="21"/></w:rPr><w:t>QUANTITÀ</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
      <!-- 4 righe vuote -->
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="260" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="6700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="260" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="6700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="260" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="6700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="260" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="6700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/></w:pPr></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="40" w:after="30"/></w:pPr></w:p>

    <!-- TABELLA RICEVUTA ALLIEVI (25 righe): numeri in Calibri Bold 12 (sz=24), nomi in Calibri 11 (sz=22) -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
          <w:insideH w:val="single" w:sz="6" w:color="000000"/>
          <w:insideV w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
        <w:tblCellMar>
          <w:top w:w="0" w:type="dxa"/>
          <w:left w:w="120" w:type="dxa"/>
          <w:bottom w:w="0" w:type="dxa"/>
          <w:right w:w="120" w:type="dxa"/>
        </w:tblCellMar>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="700"/>
        <w:gridCol w:w="3000"/>
        <w:gridCol w:w="2900"/>
        <w:gridCol w:w="2800"/>
      </w:tblGrid>
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="280" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>N.</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>COGNOME</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2900" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>NOME</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2800" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>FIRMA PER LA RICEVUTA</w:t></w:r></w:p></w:tc>
      </w:tr>
  `;

  for (let idx = 0; idx < 25; idx++) {
    const p = participants[idx];
    docXml += `
      <w:tr>
        <w:trPr><w:cantSplit/><w:trHeight w:val="260" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:w="700" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t>${idx + 1}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:ind w:left="120"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(p?.cognome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2900" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:ind w:left="120"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${escapeXml(p?.nome || '')}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2800" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p></w:tc>
      </w:tr>`;
  }
  docXml += `</w:tbl>`;

  // =========================================================================
  // PAGINA (5 + N): PROCEDURE PER LA COMPILAZIONE
  // =========================================================================
  docXml += pageBreakXml;
  docXml += `
    <!-- PAGINA PROCEDURE DI COMPILAZIONE -->
    <w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr></w:p>

    <!-- BOX TITOLO -->
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9400" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="000000"/>
          <w:left w:val="single" w:sz="6" w:color="000000"/>
          <w:bottom w:val="single" w:sz="6" w:color="000000"/>
          <w:right w:val="single" w:sz="6" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="9400"/>
      </w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="9400" w:type="dxa"/></w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:before="80" w:after="40"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:b/><w:sz w:val="22"/></w:rPr><w:t>PROCEDURE PER LA COMPILAZIONE DEL</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:before="0" w:after="80"/><w:jc w:val="center"/></w:pPr>
            <w:r><w:rPr><w:b/><w:sz w:val="22"/></w:rPr><w:t>“REGISTRO PRESENZE ALLIEVI”</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:t>Il REGISTRO PRESENZE ALLIEVI deve:</w:t></w:r></w:p>

    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>1.  essere compilato in tutte le sue parti;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>2.  trovarsi nell’aula in cui si svolge la formazione;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>3.  essere sempre rilegato in tutte le sue parti, tanto da poter essere consultato sia nelle pagine che si riferiscono ai giorni di corso già realizzati sia a quelli che devono ancora essere svolti;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>4.  contenere le firme degli allievi ed essere l'unico Registro riferito al corso di formazione finanziato con i contributi di cui al Bando per la Formazione dei lavoratori delle aziende aderenti 2026 di Ebilog, Ente Bilaterale del settore Trasporto Merci, Spedizione e Logistica;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>5.  riportare i nomi degli allievi partecipanti nelle righe degli appositi elenchi, con il numero di riferimento sempre uguale in ogni pagina del registro e corrispondente a quello dell'”elenco numerato degli allievi”;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>6.  contenere le firme degli allievi in entrata (prima dell'inizio della lezione) e quella in uscita (dopo la fine dell'ultima ora di corso). Gli allievi potranno consultare il Registro Didattico in qualsiasi momento;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>7.  riportare su ogni pagina del "foglio firme presenze allievi" il giorno e gli orari riferiti ad ogni periodo continuativo di formazione svolta (un foglio per la mattina ed uno per il pomeriggio nel caso in cui vi sia un intervallo di almeno un'ora). Deve inoltre contenere gli argomenti trattati con l'orario di riferimento e la firma dei docenti, del tutor e del Responsabile del corso;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>8.  indicare l'assenza degli allievi con la dicitura "ASSENTE" da apporre nello spazio riservato alla firma;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>9.  riportare nella parte riservata alle note tutte le eventuali modifiche e/o segnalazioni su momenti del corso non programmati o prevedibili (sostituzione in corso di allievi, modifiche dell'articolazione didattica, sostituzione di docenti, ecc.);</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>10. essere aggiornato quotidianamente dai docenti apponendo le loro firme e gli argomenti trattati;</w:t></w:r></w:p>
    <w:p><w:pPr><w:spacing w:before="60" w:after="60" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>11. essere conservato e custodito dal Tutor del Corso o dal Docente ed essere inviato tempestivamente ad ANITA Business Srl.</w:t></w:r></w:p>
  `;

  // Chiusura body e document con sequenza rigorosamente valida CT_SectPr conforme ECMA-376
  docXml += `
    <w:sectPr>
      <w:headerReference w:type="first" r:id="rIdHeaderFirst"/>
      <w:headerReference w:type="default" r:id="rIdHeaderDefault"/>
      <w:footerReference w:type="first" r:id="rIdFooterFirst"/>
      <w:footerReference w:type="default" r:id="rIdFooterDefault"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="800" w:right="950" w:bottom="800" w:left="950" w:header="500" w:footer="500" w:gutter="0"/>
      <w:docGrid w:linePitch="360"/>
      <w:titlePg/>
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
