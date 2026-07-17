# Progetto Summer School 2026 — Confronto Liste Cavi

## Cos'è

Tool client-side (nessun backend, nessuna chiamata AI a runtime) per l'industrializzazione
delle modifiche sui treni Coradia Stream (Pop1, Pop2, Donizetti) in Alstom. Risolve due
inefficienze del processo di Laura (ingegnere industrializzazione):

1. Confrontare due liste cavi (export Excel di Change Request diverse, applicate a
   trainset diversi) per capire quali cavi si ripetono e se la modifica è analoga.
2. Trasformare automaticamente la lista cavi in una descrizione testuale, raggruppata per
   device, da inserire nell'istruzione operativa — invece di trascriverla a mano.

Si apre semplicemente con doppio click / drag in Chrome (`file://`), non serve un server.

## File

- `confronto_liste_cavi.html` — l'intera applicazione (HTML + CSS + JS in un unico file).
  Legge file `.xlsx` via SheetJS (cdnjs) e genera `.docx` via JSZip (cdnjs), interamente
  nel browser.
- `template_data.js` — il template Word aziendale (`IND-SV-IT-TEM-009-V2.docx`) incorporato
  come stringa base64 (`TEMPLATE_BASE64`), incluso via `<script src="template_data.js">`.
  **Deve sempre stare nella stessa cartella** di `confronto_liste_cavi.html`, altrimenti la
  generazione Word fallisce con "template_data.js non trovato".

## Come funziona (logica chiave)

- **Parsing Excel**: colonne identificate per nome (non per indice fisso), vedi `HEADER_MAP`
  in cima allo script — così il tool tollera export con colonne in ordine diverso.
- **Diff dei campi (righe OLD/NEW)**: `diffFields()` confronta ogni colonna tranne `Mod.` e
  quelle in `IGNORED_DIFF_HEADERS` (`fm`, `from term short code`, `to term short code`).
  Questo replica la convenzione Excel originale "cella nera = valore cambiato" — verificato
  empiricamente (0 discrepanze su 24 coppie OLD/NEW reali).
- **Cavi ADD**: mostrano in grigio sotto la riga le caratteristiche del nuovo cavo
  (terminale from/to, codice cavo — colonne `From_Term.Official_Code`, `To Term Official
  Code`, `Cable_Official_Code`).
- **Raggruppamento per device**: `buildDeviceGroups()` raggruppa i cavi per device di
  partenza/arrivo solo se il device compare in ≥ 2 collegamenti; un cavo può comparire sotto
  più device. Filtro Dir. in UI: "from" (ingresso) / "to" (uscita).
- **Cavi con sola variazione "Potential"**: separati in una sezione finale a parte
  (`splitPotentialOnly()`), non rilevanti per l'industrializzazione.
- **Formato riferimenti**: sempre `device pin` (spazio, non punto) — vedi `connLabel()`.
- **Modalità singolo file**: il tool funziona anche con un solo file caricato (analisi, non
  confronto) — necessario per abilitare la generazione Word.

## Generazione Word

- Solo in modalità singolo file (non nel confronto tra due file).
- Il capitolo 8 (`WORD_CHAPTER_NUMBER`) del template contiene già, per costruzione, **una
  tabella "operazione"** (righe N°OP / materiali / attrezzatura / competenza operatore). La
  **prima riga** ha una cella grande e vuota (larghezza ~6573 dxa, estesa su 3 colonne e
  unita verticalmente con la riga sotto, accanto a "N°OP") che fa da campo descrizione
  operazione. Questa tabella **non va mai fatta sparire**: è il contenitore che il tool deve
  riusare, non un placeholder da buttare.
- `findOperationTableTemplate()` individua il capitolo contando i paragrafi di stile
  `Titolo1`, **escludendo "SOMMARIO"** (l'indice è anch'esso in stile Titolo1 ma non è un
  capitolo reale — bug trovato e corretto, altrimenti la numerazione si sfasa di uno), poi
  estrae la prima (unica) `<w:tbl>` di quel capitolo.
- Per ogni device/sezione (device raggruppati, "Altri cavi", "Potential-only")
  `buildDocxSectionsXml(d, tableXml, sheetName, chapterNumber)` genera **un titolo di livello
  2** (`titolo2Xml()`, stile `Titolo2` = Heading 2, col nome del device) **seguito da una
  copia della tabella**. In ogni copia:
  - **Numero operazione N°OP**: `fillOpNumberCellXml()` sostituisce il valore della cella
    sotto "N°OP" (nel template "Par.8"/"0010") con `opNumberFor(chapterNumber, paraIndex)` =
    capitolo a 2 cifre + `-` + (indice paragrafo × 10) a 4 cifre. Quindi il paragrafo 8.1 →
    `08-0010`, l'8.2 → `08-0020`, ecc. La cella è individuata dal testo "Par.".
  - **Riquadro descrizione** (cella vuota più larga della **prima riga**, trovata
    dinamicamente come la `<w:tc>` senza testo con `w:tcW` massimo — nel template è quella da
    ~6573 dxa accanto a N°OP): `fillFirstRowLargestCellXml()` vi inserisce, nell'ordine:
    1) **"Applicabilità: CASSA &lt;foglio&gt;"** in grassetto e blu brand `#2850F0`
       (`applicabilityParaXml()`), dove `<foglio>` è il **nome dello sheet Excel selezionato**
       (catturato in `lastRender.sheet1/sheet2` al momento dell'analisi);
    2) una **riga vuota** di stacco;
    3) i cavi come **elenco puntato** (`bulletParaXml()`, stile `Paragrafoelenco` + `numId 1`
       = pallino tondo del template), **un pallino per cavo**, con il **nome del cavo (ID) in
       grassetto** e le eventuali righe di dettaglio (campi modificati / caratteristiche del
       cavo aggiunto) a capo sotto lo stesso pallino.
  - Si conserva il `<w:tcPr>` originale del riquadro (larghezza, gridSpan, merge verticale,
    bordi) portando solo l'allineamento verticale da "center" a "top".
  - **Codici materiale (DTR)**: `collectDtrCounts()` cerca nei cavi del paragrafo i codici tipo
    `DTR...` (nel valore NUOVO dei campi cambiati e nelle caratteristiche del cavo aggiunto) e
    li conta; `fillMaterialRowsXml()` li scrive uno per riga nella colonna **Cod.** e la
    relativa quantità nella colonna **Q.tà** delle righe materiali (individua l'header
    "Cod./Q.tà" per gli indici di colonna, usa le righe vuote sotto e **ne clona di nuove** se
    i codici sono più delle righe disponibili). La colonna "Materiale" resta da compilare.
  - **Compressione**: `compressLastRowXml()` porta l'altezza dell'ultima riga della tabella
    (il grande riquadro ~6195 dxa ormai inutilizzato) a un minimo (340), così ogni tabella
    sta in una pagina.
  - Le altre righe/celle non citate (attrezzatura, OnC, ecc.) restano vuote da compilare a mano.
- **Ogni paragrafo su una nuova pagina**: il titolo `Titolo2` dei device dal 2º in poi ha
  `<w:pageBreakBefore/>` (il 1º resta sotto il titolo del capitolo, che è già a inizio pagina).
- **Tabella riepilogo materiali (paragrafo 3.1 "Materiali")**: `buildDocxSectionsXml()`
  restituisce `{sectionsXml, dtrTotals}`, dove `dtrTotals` somma le quantità di ogni DTR su
  **tutti** i paragrafi del cap. 8 (nota: un cavo che collega due device compare in entrambi
  i paragrafi, quindi il suo DTR viene contato in entrambi — il totale è la somma di ciò che
  si vede in ogni paragrafo, come richiesto). Dopo aver sostituito il cap. 8, il generatore
  trova la tabella del paragrafo 3.1 con `findChapterParagraphTable(docXml, 3, 1)`
  (`WORD_MATERIALS_CHAPTER`/`WORD_MATERIALS_PARA`) e la riempie con lo **stesso**
  `fillMaterialRowsXml()`: un DTR per riga in **Cod.**, il totale in **Q. tà** (l'header lì è
  "Q. tà" con lo spazio: il riconoscimento colonne normalizza spazi/punti/accenti). La
  sostituzione del cap. 8 (offset alti) va fatta **prima**, così gli offset del cap. 3
  (che viene prima nel documento) restano validi.
- La prima sezione (titolo + tabella) prende **esattamente il posto** della tabella originale
  del template (non se ne aggiunge una in più); le sezioni successive seguono di fila. Il
  paragrafo Titolo2 che apre ogni sezione fa anche da separatore tra le tabelle (senza un
  paragrafo in mezzo Word fonde visivamente due tabelle adiacenti).
- Il documento generato va scaricato con un click ("Genera e scarica Word"). I nomi dei device
  sono veri heading di livello 2: dopo l'apertura in Word conviene aggiornare il sommario
  (tasto destro → Aggiorna campo) perché li includa.

## Note operative / vincoli tecnici

- **File singolo, niente moduli**: tutto in un HTML per poter essere aperto da `file://`
  senza server. Le uniche dipendenze esterne sono CDN (xlsx.full.min.js, jszip.min.js da
  cdnjs) — serve connessione internet la prima volta che si apre.
- **Palette grafica**: identità visiva Alstom (navy `#1E3246`, rosso `#DC3223`, ecc.),
  estratta dal template PowerPoint aziendale. Logo Alstom come SVG inline nell'header.
- **Editing di `confronto_liste_cavi.html`**: è un file grande (~830 righe). In passato lo
  strumento di edit "a patch" ha troncato silenziosamente il file più volte. Il metodo
  affidabile è **riscrivere l'intero file** (es. `cat > file << 'EOF' ... EOF` da shell) e
  poi verificare con `node --check` sul blocco `<script>` estratto, prima di considerare la
  modifica conclusa.

## Stato attuale

Tool completo e funzionante: confronto tra due file, analisi di un file singolo,
raggruppamento per device, diff dei campi, gestione Potential-only, generazione Word con
template incorporato (nessun upload richiesto). Nessuna richiesta pendente al momento di
scrivere questo file.
