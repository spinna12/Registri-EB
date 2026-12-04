# Specifiche e Linee Guida di Progettazione Documenti Word (.docx)

Questo documento costituisce la fonte di verità (Single Source of Truth) per la generazione di tutti i file Microsoft Word (`.docx`) e per le relative anteprime a video all'interno della piattaforma.

Tutte le modifiche al codice delle cartelle `src/utils/` (in particolare `interaziendaleDocxEngine.ts`, `individualDocxEngine.ts`, `registerDocxEngine.ts`, `docxEngine.ts`) e dei componenti di visualizzazione in `src/components/` devono attenersi rigorosamente a questo standard.

---

## 1. Tipografia e Stili di Base

Tutti i documenti generati devono utilizzare **esclusivamente** il font Calibri ufficiale.

| Elemento | Font Family | Dimensione (pt) | Tag OpenXML (`w:sz` = mezze pt) | Stile / Peso | Colore Esadecimale |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Corpo Testo Normale** | Calibri | **11 pt** | `w:val="22"`, `w:szCs="22"` | Normale / Regular | `#000000` |
| **Dati in Grassetto (CF, Nomi, Corso)** | Calibri | **11 pt** | `w:val="22"`, `w:szCs="22"` | Grassetto (`<w:b/>`) | `#000000` |
| **Intestazioni Tabella (Header)** | Calibri | **11 pt** | `w:val="22"`, `w:szCs="22"` | Grassetto (`<w:b/>`) | `#000000` / `#333333` |
| **Sotto-header (es. "dalle", "alle")** | Calibri | **10 pt** | `w:val="20"`, `w:szCs="20"` | Corsivo (`<w:i/>`) | `#000000` |
| **Titoli Principali Centrati** | Calibri | **13 - 14 pt** | `w:val="26"` o `w:val="28"` | Grassetto (`<w:b/>`) | `#000000` |
| **Sottotitoli Normativi (es. art. 46)** | Calibri | **11 pt** | `w:val="22"`, `w:szCs="22"` | Normale | `#000000` |
| **Numeri di Pagina (Footer)** | Calibri | **10 pt** | `w:val="20"`, `w:szCs="20"` | Normale | `#666666` |
| **Note / Codici Modello a Piè Pagina** | Calibri | **10 pt** | `w:val="20"`, `w:szCs="20"` | Normale / Corsivo | `#666666` |

### Interlinea (Line Spacing)
- **Testo corrente ed elenchi**: Interlinea singola standard `w:line="240" w:lineRule="auto"`.
- **Paragrafi ampi di autocertificazione**: Interlinea 1.15x `w:line="276" w:lineRule="auto"`.

---

## 2. Formato Pagina e Margini (A4 Orizzontale / Landscape)

I registri (Presenza d'aula, Individuale e Individuale Interaziendale) sono impaginati in **A4 Orizzontale (Landscape)**:

- **Larghezza Pagina (`w:pgSz w:w`)**: `16838 dxa` (297 mm)
- **Altezza Pagina (`w:pgSz w:h`)**: `11906 dxa` (210 mm)
- **Orientamento**: `w:orient="landscape"`
- **Margini (`w:pgMar`)**:
  - Superiore (`w:top`): `600 dxa` (~10.5 mm)
  - Inferiore (`w:bottom`): `600 dxa` (~10.5 mm)
  - Sinistro (`w:left`): `600 dxa` (~10.5 mm)
  - Destro (`w:right`): `600 dxa` (~10.5 mm)
  - Intestazione / Piè di pagina (`w:header` / `w:footer`): `300 dxa` (~5.3 mm)
- **Larghezza Tabelle Principali (`w:tblW`)**: `15400 dxa` (centrate rispetto alla pagina)

---

## 3. Loghi Istituzionali e Proporzioni (Anti-Stretch)

I loghi sono inseriti tramite DrawingML (ISO/IEC 29500 / ECMA-376) utilizzando valori esatti in **EMUs** (English Metric Units) per evitare qualsiasi deformazione dell'aspect ratio originale.

### Logo Anita Business
- **Risoluzione nativa**: 209 × 54 px (Aspect Ratio: 3.87037)
- **Altezza (`cy`)**: `480000 EMUs` (~12.7 mm)
- **Larghezza (`cx`)**: `1857778 EMUs` (~49.15 mm)
- **ID Relazione in document.xml.rels**: `rIdAnita` -> `media/anita.png`

### Logo Ebilog
- **Risoluzione nativa**: 178 × 72 px (Aspect Ratio: 2.47222)
- **Altezza (`cy`)**: `480000 EMUs` (~12.7 mm)
- **Larghezza (`cx`)**: `1186667 EMUs` (~31.4 mm)
- **ID Relazione in document.xml.rels**: `rIdEbilog` -> `media/ebilog.png`

### Regole DrawingML
- Utilizzare sempre `<a:graphicFrameLocks xmlns:a="..." noChangeAspect="1"/>` per bloccare le proporzioni.
- Assegnare sempre attributi univoci numerici e crescenti per `<wp:docPr id="..." name="..."/>` e `<pic:cNvPr id="..." name="..."/>` tramite contatore globale.

---

## 4. Registro Individuale Interaziendale (Specifica 2 Pagine)

Il registro individuale interaziendale è composto da due pagine distinte per ciascun allievo.

### Pagina 1: Foglio Firma Individuale
1. **Intestazione**:
   - Tabella 3 colonne senza bordi (Larghezza 15400 dxa):
     - Colonna Sinistra (4200 dxa): Logo Anita allineato a sinistra.
     - Colonna Centrale (7000 dxa): Titolo centrale su 3 righe (titolo 14pt bold, sottotitolo 11pt bold sottolineato).
     - Colonna Destra (4200 dxa): Logo Ebilog allineato a destra.
2. **Tabella 1 - Dati Percorso Formativo (Bordi neri singoli sz="6")**:
   - Colonne: Azienda (3400 dxa), Codice Piano Formativo (1600 dxa), Codice Azione (1600 dxa), Titolo Azione (6800 dxa), Durata (2000 dxa).
   - Testo interno in Calibri 11pt.
3. **Tabella 2 - Partecipante e Piattaforma/Sede**:
   - Colonne: Cognome (3400 dxa), Nome (3200 dxa), Codice Fiscale (3600 dxa), **Piattaforma/Sede** (5200 dxa).
   - **Regola**: Sotto la colonna "Piattaforma/Sede" va stampata la sede/luogo del corso o URL piattaforma con indirizzo completo (es. `HSA Via Salaria, 1399/G 00138 Roma (RM)`, `Dalmine (BG)` o URL FAD).
4. **Tabella 3 - Sessioni e Box Timbro**:
   - Composta da:
     - Cella sinistra (12800 dxa) contenente la tabella sessioni (Data, Dalle, Alle, Ore, Modalità Formativa, Presente SI/NO, Note, Firma).
     - Spazio separatore (300 dxa).
     - Cella destra (2300 dxa) con bordo singolo contenente la scritta verticale a 90°: `"Timbro e firma Responsabile di progetto"` (`w:textDirection w:val="btLr"`).
   - **REGOLA CRITICA SCHEMA ECMA-376**: La cella sinistra che ospita la tabella sessioni nidificata **DEVE terminare con un paragrafo `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>`** subito dopo `</w:tbl>`, altrimenti Microsoft Word segnala errore di contenuto illeggibile.
5. **Chiusura Pagina 1**:
   - `Pag. 1` a destra, 10pt `#666666`.
   - Interruzione di pagina: `<w:br w:type="page"/>`.

---

### Pagina 2: Dichiarazione Sostitutiva di Certificazione
1. **Intestazione**:
   - **NESSUN LOGO** (inizio pulito a filo).
   - Titolo: `DICHIARAZIONE SOSTITUTIVA DI CERTIFICAZIONE` (13pt / `sz="26"`, centrato, grassetto, `w:before="240" w:after="80"`).
   - Riferimento: `(art. 46 del D.P.R. 28/12/2000 n. 445)` (11pt / `sz="22"`, centrato, `w:after="360"`).
2. **Corpo Dichiarazione Anagrafica**:
   - Calibri 11pt, Giustificato (`w:jc w:val="both"`), interlinea `w:line="276"`, spazio dopo `w:after="360"`.
   - Formattazione del nome partecipante: **Title Case** (es. `Traversi Iolanda Sabina`, `Martinelli Matteo`) in grassetto.
   - Declinazione automatica da Codice Fiscale: `Il sottoscritto` / `La sottoscritta`, `nato a` / `nata a`, data e comune/provincia di nascita decodificati.
   - Grassetti mirati su: Nome, Luogo e Data di nascita, Codice Fiscale, Partecipante, N. e Titolo corso, Codice corso, Azienda, Codice Piano Formativo.
3. **Parola "DICHIARA"**:
   - Centrata, maiuscola, in grassetto, 11pt.
   - Spaziatura: `w:before="280" w:after="280"` (fornisce l'ariosità voluta).
4. **Testo Dichiarazione**:
   - Calibri 11pt, allineato a sinistra:  
     `Che la formazione è stata realizzata in presenza e la veridicità delle informazioni riportate nel presente registro di presenza.`
   - Spaziatura dopo: `w:after="480"`.
5. **Sezione Firme e Data (Tabella 2 colonne senza bordi: 8200 dxa sinistra, 7200 dxa destra)**:
   - **Colonna Sinistra (Data e Allegato)**:
     - Riga 1: **SOLO la Città** e la data dell'ultimo giorno di corso (es. `Roma, 05/11/2026` o `Dalmine, 08/10/2026`). Niente indirizzo di via, niente CAP, niente sigla provincia tra parentesi.
     - Riga 2: **Un solo a capo** (`w:spacing w:before="240" w:after="0"`), sottolineato:  
       `<w:u w:val="single"/>Allegato: copia documento identità</w:u>`.
   - **Colonna Destra (Firma Partecipante)**:
     - `Il Partecipante` (centrato, 11pt, `w:after="40"`).
     - `[Cognome e Nome]` in grassetto Title Case (centrato, 11pt, `w:after="80"`).
     - `Firma` in corsivo (centrato, 11pt, `w:before="140"` per consentire lo spazio della firma a penna).
6. **Piè di Pagina Pagina 2**:
   - `Pag. 2` allineato a destra, Calibri 10pt (`sz="20"`), colore `#666666`, spazio prima `w:before="400"`.
   - Se specificato un codice modello footer, viene inserito allineato a sinistra.

### Regola di Esportazione per Partecipanti Multipli
- **1 partecipante**: Viene scaricato il singolo file Word `.docx` di 2 pagine (`Registro_Interaziendale_[COGNOME]_[NOME].docx`).
- **2 o più partecipanti**: Viene scaricato un **archivio ZIP** contenente un file Word separato di 2 pagine per ciascun allievo, per garantire che non vengano accorpati in un unico documento cumulativo.

---

## 5. Regole di Validità Schema OpenXML (ECMA-376 / ISO/IEC 29500)

Per garantire che Microsoft Word apra sempre i documenti generati **senza mostrare avvisi di file danneggiato o contenuto illeggibile**, è tassativo rispettare l'ordine sequenziale degli elementi figli definito dagli schemi XML XSD.

### Sequenza Proprietà Paragrafo (`w:pPr`)
Gli elementi figli di `<w:pPr>` devono apparire rigorosamente nel seguente ordine:
1. `w:pStyle`
2. `w:keepNext`
3. `w:keepLines`
4. `w:pageBreakBefore`
5. `w:framePr`
6. `w:widowControl`
7. `w:spacing` *(prima di ind e jc!)*
8. `w:ind`
9. `w:jc` *(dopo spacing!)*
10. `w:textDirection`
11. `w:rPr`

### Sequenza Proprietà Run / Carattere (`w:rPr`)
Gli elementi figli di `<w:rPr>` devono apparire nel seguente ordine:
1. `w:rFonts`
2. `w:b`
3. `w:bCs`
4. `w:i`
5. `w:iCs`
6. `w:color` *(prima di sz!)*
7. `w:spacing`
8. `w:sz`
9. `w:szCs`
10. `w:u` *(dopo sz!)*
11. `w:lang`

### Sequenza Proprietà Cella Tabella (`w:tcPr`)
1. `w:tcW`
2. `w:gridSpan`
3. `w:vMerge`
4. `w:tcBorders`
5. `w:shd`
6. `w:textDirection`
7. `w:vAlign`

### Regola Fondamentale di Chiusura Celle (`<w:tc>`)
In ECMA-376, il modello di contenuto di `<w:tc>` impone che l'ultimo elemento figlio a livello di blocco sia **obbligatoriamente un paragrafo (`<w:p>`)**.  
Se una cella contiene una tabella nidificata (`<w:tbl>`), **non può terminare con `</w:tbl></w:tc>`**, ma deve sempre avere `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>` tra `</w:tbl>` e `</w:tc>`.

### File Ausiliari Obbligatori nel pacchetto ZIP
1. **`word/styles.xml`**:
   Deve contenere sempre:
   - `<w:docDefaults>` con `Calibri 11pt` (`sz="22"`) e `lang="it-IT"`.
   - La definizione dello stile predefinito di paragrafo `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">`.
2. **`word/settings.xml`**:
   - Includere `<w:defaultTabStop w:val="720"/>`. Non inserire nodi `<w:zoom>` non conformi.
3. **`[Content_Types].xml`**:
   - Includere sempre gli override per `/word/document.xml`, `/word/styles.xml`, `/word/settings.xml`, e l'estensione default `png`.
4. **`word/_rels/document.xml.rels`**:
   - Relazioni univoche per `styles.xml`, `settings.xml`, e le immagini in `media/`.
