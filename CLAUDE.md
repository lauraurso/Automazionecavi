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
- Ogni device diventa un sottoparagrafo di stile `Titolo2` (Heading 2) dentro il capitolo 8
  (`WORD_CHAPTER_NUMBER`) del template, con il nome del device come titolo.
- `insertIntoChapterByNumber()` individua il capitolo contando i paragrafi di stile
  `Titolo1`, **escludendo "SOMMARIO"** (l'indice è anch'esso in stile Titolo1 ma non è un
  capitolo reale — bug trovato e corretto, altrimenti la numerazione si sfasa di uno).
- Il documento generato va scaricato con un click ("Genera e scarica Word"); dopo
  l'apertura in Word conviene aggiornare il sommario (tasto destro → Aggiorna campo).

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
