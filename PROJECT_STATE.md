# PROJECT_STATE — rend-script-psa

Ultimo aggiornamento: 2026-12-20 (`elabora_progetti.py` — dettaglio coerenza OPA e riepilogo combinazioni in `.Error`).

### Sessione 2026-12-20 — `elabora_progetti.py` (log verboso → `.Error`)

- File **`.Error`** accanto all’input PSA: dettaglio discrepanze OPA/rif./progetto con **righe Excel** e riepilogo combinazioni distinte (prima in console); **10 righe vuote** tra ogni messaggio ex-log.
- In console restano solo riepiloghi sintetici con rimando a `.Error`; foglio **VERIFICA** invariato.

### Sessione 2026-12-14 — `elabora_JKAN.py` (report HTML completo vs baseline JBoss)

- **`<input>.html`**: CFD con split **Acronimi Done** / **In Produzione** (come `-baseline-JBoss.html`); nuova sezione **Acronimi Done e in Produzione**; burnup e vista colonne con serie produzione; mini-grafico **In Produzione** nella griglia colonne.
- **Legenda Chart.js**: su CFD, colonne comparate, Done/Produzione e burnup default come baseline (`legendeSoloPrimaSerie` — visibile solo la prima serie).
- **KPI stato attuale**: riquadri presenti anche nel baseline con sfondo giallo pastello (`#fffde7`); aggiunta riga **In Produzione** nei KPI dettaglio; griglia «Stato per colonna» come nel report baseline.
- `genera_html_jkan(..., card=card)` per serie produzione da tag `# Produzione -`.
- **`goAll`**: copia su Drive anche `<input>-baseline-JBoss.html` (cartella MIRO).

### Sessione 2026-12-14 (b) — `elabora_JKAN.py` (HTML bontà stima / Scrum)

- Sezione **stima-ore**: sottotitoli esplicativi su **Delta ore** (G−U) e **Rapporto lavorato/stima** (U÷G); titolo corretto **F/G vs T/U** (non col. V).
- Nuovi grafici Scrum su Done: scatter **F vs T**, barre **% col. S**, distribuzione fasce S, **totali team** F/T e G/U.
- `riepilogo_stima_ore_da_gruppi`: campi `giornate_stimate`, `giorni_lavorati`, `percent_lavorato_su_stima`.

### Sessione 2026-12-09 — `elabora_JKAN.py` (HTML baseline JBoss — sezioni rimosse)

- **`-baseline-JBoss.html`**: rimosse sezioni **Rapporto lavorato e attesa**, **Pipeline Scrum** e **Burndown** (indice, markup e Chart.js associati). Restano riepilogo acronimi, Done e Produzione, CFD, colonne Kanban, burnup, WIP.

### Sessione 2026-12-08 — `elabora_JKAN.py` (HTML baseline JBoss)

- Nuovo output **`<input>-baseline-JBoss.html`**: titolo «Report attivita' di innalzamento baseline JBoss»; indice e data generazione/snapshot; riepilogo acronimi per **scope** e colonne Kanban + riquadro **In Produzione**; sezione **Acronimi Done e in Produzione** (cumulativo da data tag `# Produzione -` per settimana ISO); CFD; colonne Kanban; burnup; WIP.
- `serie_cumulativa_in_produzione_per_snapshot` + `date_messa_in_produzione_da_card`; `genera_html_baseline_jboss(..., card=card)`.

Documento di handoff per sessioni successive: cosa c’è nel repo, come funziona, cosa è stato toccato di recente, e cosa evitare.

---

## Panoramica del progetto

Automazione per elaborare export **PSA** (assegnazioni / pianificazione) e **MIRO** (Kanban JBOSS) copiati da Google Drive, con output Excel, HTML e CSV di storico.

| Componente | Ruolo |
|------------|--------|
| `goAll` | Orchestrazione: copia Drive → elabora solo file nuovi → rinomina sorgenti |
| `elabora_progetti.py` | Export PSA → Excel multi-foglio + HTML |
| `elabora_JKAN.py` | Export MIRO Kanban → Excel + `dbJKAN.csv` + report HTML Scrum/Kanban |
| `elabora_Ass.py` | Export RHCC assignments → Excel semplificato |
| `estrai-mail.py` | Estrae DA/DATA/OGGETTO da export mail Apps Script su Drive → `email.lst` |
| `copia_drive-PSA.sh` / `copia_drive-Miro.sh` | Copia incrementale da Drive |
| `script.config` / `cust.config` | Indici colonne input e parametri report PSA |
| `.prjIgnore` | Codici progetto esclusi dalla **Tabella di Export** (non dai calcoli) |
| `.Error` | Dettaglio coerenza OPA/rif./progetto (righe Excel) e riepilogo combinazioni distinte |

**Esecuzione consigliata:** `cd rend-script-psa/venv && ../goAll`

**Dati e output:** `venv/Data/` (non tracciati in git, vedi `.gitignore`).

**Repo:** `https://github.com/rhn-support-dpini/rend-script-psa.git` — branch attivo di sviluppo: `Cursor`.

---

## Implementato / modificato (cronologia recente)

### Sessione 2026-12-01 — `elabora_progetti.py` (coerenza A/B vs rif. tabella 1)

- Verifica **OPA / Rif. tabella 1 / Progetto**: combinazioni distinte dal tab **dati** confrontate con `RifTab1OpaProgettoN` in **cust.config** (formato `OPA|rif1|Project Name`); segnala più triple per stesso rif. 1 o triple diverse dal riferimento.
- Discrepanze → dettaglio in **`.Error`** (+ `log.warning` sintetico) e tabella in fondo al foglio **VERIFICA** (OPA, progetto, attesi, motivo, righe Excel).
- Tab **dati**: riga grigia solo se ≠ 6 campi `|` (campi vuoti ammessi); giallo pastello se ref-key non è esattamente `A@B@C@D` o `A&B&C&D` (vuoto o 1–3 codici inclusi).
- A fine run: tabella distinte **OPA / Rif. tabella 1 / Progetto** in **`.Error`** e foglio **VERIFICA**.

### Sessione 2026-11-23 — `crea_PSA_Doc.py`

- Nuovo script che genera **`Note_gestione_PSA.docx`** («Note sulla gestione di PSA»): indice con hyperlink e campi **PAGEREF**, capitoli Introduzione (TBD o testo conservato), colonne PSA da file **DvP***, RHProj (indici ref-key + elenco progetti unici da tab **dati**), **Tabella di Export 2**. In aggiornamento preserva il capitolo 1 se non è più il segnaposto TBD.

### Sessione 2026-11-17 — `elabora_progetti.py` / `goAll` (Result-PSA solo con timestamp)

- Output PSA unico: `YYYY-MM-DD-Result-PSA-HH-MM-SS.xlsx`; il file senza suffisso orario non viene mantenuto (locale né Drive). `goAll` sincronizza su Drive solo la versione timestamp.

### Sessione 2026-11-17 — `elabora_progetti.py` (validazione sorgente PSA)

- Intestazione PSA da **file `DvP*`**; persistita in **`.psaIntestazioneRiferimento`** (cartella sorgente) se il DvP viene rimosso; fallback intestazione del file in elaborazione.
- Assignment Name: **6** segmenti `|` obbligatori; &lt; 6 (o ≠ 6) → **`.RecordErrorAssignment`**.
- `assegnazione_conforme` allineato a 6 segmenti (primo non vuoto).

### Sessione 2026-11-10 — `elabora_progetti.py` (Dettaglio Ruoli)

- Colonne settimana: se estimated ≈ actual (tolleranza 1e-6 gg) → valore **actual**; altrimenti **estimated** + sfondo **giallo pastello** (`FFFDE7`), anche in HTML; legenda «Scostamento stima / consuntivo». Colori K×L restano sulle celle in accordo; lo scostamento sovrascrive con il giallo.

### Sessione 2026-11-12 — `elabora_JKAN.py` (exportData asterisco Timeout + docx)

- Colonna **senza titolo** dopo Fix: `*` centrato se Timeout (gg) su data-all è in fascia rossa (`>55` gg o valore errore). Solo su **exportData** Excel (non replicato nel **.docx**).
- **.docx** indice sotto il titolo (righe vuote prima/dopo): elenco acronimi con link interni ai rispettivi Heading1 (bookmark).
- **.docx** `_sezione_acronimo_documento_export`: niente campi Rework/Fix; Status senza suffisso ` *` per timeout oltre soglia.

### Sessione 2026-11-16 — `elabora_JKAN.py` (Timeout-done / Timeout Prod)

- **data-all**: tag `# Timeout-done` (ex `# Timeout -`) → col. **Timeout Done (gg)**; nuova col. **Timeout Prod (gg)** da `# Timeout-prod` (stessa legenda riga 2 «Dal Timeout ad oggi»); `COL_LAST` = 29 (Description in AC).

### Sessione 2026-11-16 — `elabora_JKAN.py` (docx -Barison)

- Secondo **`.docx`** `<input>-Barison.docx`: stesso contenuto del report standard ma **senza** la riga **Inizio Attivita'** per acronimo (`DOCX_CAMPI_ORDINE_DOC_BARISON`).
- **`goAll`**: copia su Drive anche il file `-Barison.docx`.

### Sessione 2026-11-13 — `elabora_JKAN.py` (docx Note e ordine campi)

- **.docx** riga **Note:** da Title `data-all` (escluse righe che iniziano con `#` o `-`); **5 tab** in testa per riga; omessa se vuota.
- **.docx** sotto ogni Heading1: **Status**, **Inizio Attivita'**, **Rilascio**, **Done/Rilascio**, **Produzione**, **Note**.
- **Rilascio** exportData/docx: tag `# Rilascio - <data>` (`_data_rilascio_da_tag_righe`); vuoto se assente.
- **Produzione** exportData/docx: tag `# Production -` / `# Produzione -` (`_data_produzione_da_tag_righe`); date anche `gg-mm-aaaa`.

### Sessione 2026-11-11 — `elabora_JKAN.py` (exportData allineamento)

- **Disallineamento tabella**: dopo `normalizza_title_colonna_a_export_data` ogni sotto-riga aveva l’acronimo in col. A; `allinea_gruppi_acronimo_export_data` trattava ogni riga come nuovo gruppo → righe fantasma. Fix: `gruppi_export_data_per_acronimo` (righe consecutive stesso acronimo), `unifica_export_data_una_riga_per_acronimo` (consolida e cancella sotto-righe), niente più `applica_merge_gruppi_export_data` in pipeline; merge smontati con `rimuovi_tutte_celle_unite` dopo colonne date/conteggi.
- **Regressione 2026-11-12 (file Intesa)**: la pre-unifica prima delle colonne date cancellava i TAG multi-riga; `unifica` con `delete_rows` in ordine ascendente corrompeva i gruppi. Fix: colonne date da `data-all` (`_tag_righe_gruppo_data_all`, abbinamento ordinato senza gruppi «(senza title)»), unifica solo dopo `applica_colonne_inizio_done_export_data`, eliminazione gruppi dal basso verso l’alto.

### Sessione 2026-11-11 — `elabora_JKAN.py` (exportData + documento)

- **exportData**: solo Title, Status, TAG + colonne date/conteggi; niente riga 2 legenda né % Stimato/Totali/Timeout/Delta/Stimate−Lavorate.
- **`.docx`**: titolo «Innalzamento baseline JBoss-JBoss - \<data/ora produzione\>» (stile Title); acronimo Heading 1; campi indentati con tab e valori allineati; copia Drive da `goAll`.
- Colonna **Description** rimossa da exportData; escluso Status **delayed to 2027** (con Abandoned, new - to be verified, POC 10).
- Colonne finali date **gg-mm-aaaa** e conteggi Rework/Fix; niente footer data-all.
- Tag `# Produzione -` riconosciuto come `# Production -` (`PRODUCTION_TAG_RE`); riga conservata in TAG Temporali come Production.
- **Rework / Fix**: righe tag escluse da exportData; totali (hh)/(gg) restano sulla riga consolidata `# Inizio Attività` (colonne Rework/Fix da `consolida_gruppo_export_su_inizio_attivita`).

### Sessione 2026-11-10 — `elabora_JKAN.py` (foglio `exportData`)

- Bordo rosso pastello: la riga `# Done` (col. TAG) resta nello stesso gruppo Title della card — non si azzera più col. A sulle sotto-righe tag esclusi; `ripristina_title_gruppi_export_data` dopo pulizia; consolidamento non elimina la riga `# Done`.
- **exportData** col. A: solo prima riga Title (`normalizza_title_colonna_a_export_data`); in TAG Temporali restano anche righe `# Production - <data>` (come `# Done`), tag operativi ancora esclusi.

### Sessione 2026-11-09 — `elabora_JKAN.py` (Excel `data-all`)

- Nessuna **formula** nel foglio: totali hh/gg, Delta Giorni riga, Totale Lavorate ecc. sono **valori** scritti da `applica_totali_gruppo` / `applica_valori_delta_giorni_tag_righe`.
- **Riga 2** sotto intestazioni: descrizione colonne (`legenda_colonne_data_all`); E e H = «non utilizzato»; dati da riga 3 (`DATA_FIRST_ROW`).
- **Ordine colonne**: coppie metriche (gg) prima di (hh) per Waiting/Working/Rework/Fix; dopo % Stimato: T Totale Lavorate (gg), **U** Totale Lavorate (hh), **V** Timeout (scambio ex U/V).

### Sessione 2026-11-02 — `cust.config` / Export 2

- **team PaaS 2025-2** (`CodiceInterno4`): colonna I **gg/u acquistati** = **280** (commit iniziale; successive righe Export in `cust.config` aggiornate a parte).
- **Tabella di Export 2**, riga **Giornate Patching**: colonne D/E/G/I = Fast Patching, Consulenza ed implementazione, Celli, Gruppo Residente Red Hat (`elabora_progetti.py`).

### Sessione 2026-10-20 — `goAll` / email

- **`goAll`**: prima di JKAN copia `Email_Esportate___JBOSS-Barison_Parte_*.txt` dalla radice Drive → `Data/Email` e `Customers/Miro/JBOSS-Barison-Mail`, poi `estrai-mail.py` (`EMAIL_DIR` / `EMAIL_LST` in `TARGET_DIR`).
- **`estrai-mail.py`**: variabili d’ambiente `EMAIL_DIR` e `EMAIL_LST`.

### Sessione 2026-10-21 — `elabora_JKAN.py` (Excel email)

- Foglio **`email-mittenti`**: un grafico a colonne per acronimo con distribuzione email per mittente (periodo **2026-W12** … settimana ISO corrente), esclusi mittenti in `ignora.addr` / `other.addr`; tabella dati affiancata; posizionato prima del foglio **`storico`** (dump `dbJKAN.csv` + colonna Totale).
- `percorso_file_lista_addr`: ricerca liste esclusione anche in `EMAIL_DIR` e cartella export email.
- **`goAll`**: `EMAIL_DIR` / `EMAIL_LST` passati a `elabora_JKAN.py` all’elaborazione di un CSV JKAN nuovo.

### Sessione 2026-10-21 — `elabora_JKAN.py` (colonne `data-all`)

- Foglio **`data-all`**: nuova col. **X «Delta Giorni»** (`=Y/8` per riga tag); ex col. **Ore** rinominata **«Delta ore»** (col. Y); delta a livello card in **Z–AA**; **Description** in **AB** (`COL_LAST` = 28). Chiavi pandas `Delta Giorni__riga`, `Delta ore__card`, `Delta Giorni__card` per evitare nomi duplicati.

### Sessione 2026-10-20 — `elabora_JKAN.py`

- Report **HTML**: sezione «Email per acronimo e settimana» — barre impilate Chart.js (settimana ISO × conteggio email per acronimo); lettura da `venv/Data/Email` (export Apps Script) o `email.lst`; deduplica DATA+OGGETTO; acronimo da pattern `| CODE (` nel soggetto o match sui Title del board; top 12 acronimi + «Altri». Env: `EMAIL_DIR`, `EMAIL_LST`.

### Sessione 2026-10-30 — ref-key quaterna (Export 2)

- Ref-key assegnazione: parsing `a@b@c@d` (legacy `&`); **tab. 4** alimenta solo **Tabella di Export 2** (accoppiato a tab. 3); **tab. 2** non sum più su Export 2 (solo codice interno Export 1).

### Sessione 2026-10-13 — `elabora_progetti.py`

- Nuovo foglio **`Tabella di Export 2`**: col. A «Riferimento Tabella 3» (per riga: CELLI=1, CNS=5, Patching=3, JBoss=12); col. B etichette; gg acquistati/consumati (logica aggiornata sessione 2026-10-30 con ref-key `a@b@c@d`).
- **Ref-key assegnazione** (originale): parsing `6`, `6@4`, `6@4@9`; Dettaglio Ruoli colonne tab. 1–3.

### Sessione 2026-10-07 — `elabora_JKAN.py`

- Report **HTML**: sezione «Bontà stima» con KPI e grafici Chart.js (scatter Ore Stimate G vs Totale ore lavorate V, barre delta e rapporto lavorato/stima) sullo snapshot corrente; card **Acronimi Done** evidenziate in verde. Dati da `riepilogo_stima_ore_da_gruppi` dopo formattazione Excel; `scrivi_excel` restituisce il riepilogo per `genera_html_jkan`.

### Sessione 2026-10-02 — `elabora_JKAN.py`

- Foglio **`data-all`**: colonna **Description** spostata in fondo (AA, `COL_DESCRIPTION`); ordine CSV in `colonne_output()` senza Description tra Title e Status; aggiornati `COL_*`, `CENTER_COLS`, merge verticali.
- Tag **`# Nota - <data> -`**: riga in TAG Temporali (come gli altri `#`), senza Ore; cella TAG Temporali con sfondo giallo pastello (`applica_sfondo_tag_nota`).

### Sessione 2026-10-01 — `elabora_JKAN.py`

- Foglio **`data-all`**: colonne (hh)/(gg) affiancate per Waiting, Lavorazione, Rework e Fix (L–S); totali hh da somma colonna **Ore** (Y), gg invariati per Waiting/Lavorazione (giornate da tag), Rework/Fix gg da somma **Giorni Lavorati** (U). Intestazioni in minuscolo: `(hh)`, `(gg)`. Colonne tag/ore/delta (X–AA). `COL_LAST` = 27.

### Sessione 2026-09-28 — `elabora_JKAN.py`

- Colonna **Ore** spostata tra **TAG Temporali** (T) e **Delta ore** (V); aggiornati `COL_*`, `colonne_output()`, docstring e regola Cursor.
- Foglio **`data-all`**: ordinamento per Status (Acronimi Done → Fab. Test in progress → in progress → Waiting for fab. → Backlog → POC → Abandoned; altri in coda), alfabetico per prima riga Title nel gruppo card.
- Nuovo foglio **`time-Waiting`**: nome card (prima riga Title) e somma ore sui tag `# Waiting`; ordine decrescente per ore.

### Sessione 2026-09-25 — `elabora_JKAN.py`

- Colonna **Ore** (S): sfondo rosso pastello se ultimo tag `# Waiting -` e ore ≥ 56.
- Colonne **Delta ore** (V) e **Delta Giorni** (W): valorizzate solo per Status Acronimi Done; Delta ore = Ore Stimate (H) − Totale Ore Lavorate (R); Delta Giorni = Delta ore / 8.

### Sessione 2026-08-12 — foglio `data-export` in `elabora_JKAN.py`

Commits: `025ef4e`, `64041d9`.

1. **Colonna E — Tags**
   - Intestazione `Tags`, valore dal campo `Tags` della card MIRO (colonna 9 del CSV Kanban).
   - `COLONNE_EXPORT` = Title, Status, Start Date, End Date, Tags.

2. **Allineamento**
   - Tutte le celle del foglio `data-export` centrificate in orizzontale e verticale (`wrap_text` attivo).

3. **Bordi visibili su sfondi colorati**
   - Perimetro di ogni riga: bordo blu `medium` (`#2563EB`) — funzione `applica_bordo_riga_export`.
   - Divisori tra colonne: bordo `thin` blu chiaro (`#93C5FD`) sul bordo destro di A–D.
   - Sfondo per Status (col. B) esteso su colonne A–E.

### Prima della sessione (branch `Cursor`, ultimi ~15 commit)

**elabora_JKAN.py**

- Calcolo giorni lavorativi con fine esclusa su tag a due date; validazione struttura tag `# Working -`, `# Waiting -`, ecc.
- Palette colori `data-export` per Status (pastello + verde acceso per Acronimi done).
- Stati esclusi da `data-export` aggiornati al nuovo formato CSV aggregato.
- Report HTML omonimo dell’`.xlsx` (CFD, burnup, WIP, velocità, griglia colonne Kanban).
- `dbJKAN.csv` con upsert per data snapshot; migrazione colonne legacy.

**elabora_progetti.py**

- Foglio **VERIFICA** con diagnostica ref keys e righe omesse da `.prjIgnore`.
- `.prjIgnore`: filtro solo sulla stampa tabellare **Tabella di Export**; calcoli su tutti i dati.
- Codice interno colonna A: chiavi `CodiceInterno` in config; lookup `ref_key` normalizzato (col. M/N).
- Evidenziazione gialla righe **assegnazioni non conformi** nel foglio `dati`.
- Evidenziazione grigio chiaro per progetti in `.prjIgnore` nel dettaglio ruoli.

**goAll / infra**

- Rielaborazione PSA se manca file `RHCC-*` corrispondente.
- `script.config` e `cust.config` tracciati in git.
- Documentazione in `docs/` (JKAN, progetti, Assignment, goAll).

---

## Decisioni di architettura e convenzioni

### Struttura repo

- **Whitelist in `.gitignore`:** solo script, config, docs, regole Cursor; artefatti (xlsx, csv di dati, html generati) fuori repo.
- **Config:** `script.config` (layout colonne PSA, WeeksLimit), `cust.config` (mapping contratti / codice interno). Risoluzione path: cartella script, poi `venv/`.
- **Virtualenv:** `venv/` opzionale; `goAll` usa `venv/bin/python3` se presente.

### elabora_JKAN.py

- Input CSV MIRO con sezioni Kanban ripetute (header standard 9 colonne); **nessun filtro per nome kanban**.
- Data snapshot estratta dal **nome file** (`yyyy-mm-dd` o `yyyy/mm/dd`); obbligatoria.
- Output: `<input>.xlsx` (fogli `data-all`, `data-export`, `time-Waiting`, `stat`), `<input>.html`, aggiornamento `dbJKAN.csv` nella cartella script.
- **Estimate (col. G):** sempre da tag `# Estimate` in Description, non dal CSV.
- **Espansione righe:** ogni tag `#` in Description (eccetto Estimate) → sotto-riga da colonna N; merge A–M per Title.
- **Giorni lavorativi:** lun–ven; intervalli a due date `[inizio, fine)` con fine esclusa; senza seconda data → fino a oggi incluso (eccetto Done).
- **Modifiche layout colonne `data-all`:** aggiornare insieme `COL_*`, `COL_CARD_END`, `COL_LAST`, `CENTER_COLS`, `colonne_output()`, `LEGENDA_COLONNE`, docstring iniziale.
- **Regola Cursor:** `.cursor/rules/elabora-jkan.mdc` (allineata al codice).

### elabora_progetti.py

- Filtro cliente default `Intesa`; input Excel/CSV PSA.
- Output tipico: `YYYY-MM-DD-Result-PSA-HH-MM-SS.xlsx` + HTML (stesso stem).
- `.prjIgnore` → solo esclusione visiva/export tabella codice interno; **non** alterare pivot e totali.
- Assegnazioni: conformità controllata con evidenziazione nel foglio `dati`.

### Commit

- Stile: `feat(jkan): …`, `feat(progetti): …`, `fix(…): …`.
- Commit e push **solo su richiesta esplicita** dell’utente.

### Formattazione Excel (openpyxl)

- Colori pastello centralizzati come `PatternFill` + `Side` in costanti.
- Bordi per gruppi: `applica_bordo_gruppo` (perimetro rettangolo).
- `data-export`: `applica_bordo_riga_export` (perimetro riga + divisori colonna) — **non** riusare `applica_bordo_gruppo` se servono entrambi.

---

## Bug e lezioni apprese

| Problema | Causa | Come evitare |
|----------|--------|----------------|
| Tag temporali con Warning a runtime | Tag MIRO non conformi al pattern `# <tag> - <data> - <data> -` (es. `# Working - 30/06/2026 - 01/07/2026` senza trattino finale, spazi in date `29/06/2026` vs `29-5-2026`) | Validare su board MIRO; `valida_struttura_tag_due_date` stampa Warning ma non blocca; estendere regex solo se il formato diventa standard |
| Colonna Tags vuota in export | Nel CSV Intesa-JBOSS il campo `Tags` è spesso vuoto | La colonna è corretta; i tag operativi stanno in Description (`# …`); non confondere con TAG Temporali col. O |
| `.prjIgnore` alterava i totali | Filtro applicato troppo presto nel pipeline | Filtro solo in `formatta_tabella_codice_interno` / export tabellare; `df_per_calc` su dati completi |
| Ref key codice interno non trovata | Normalizzazione chiavi (spazi, maiuscole) incoerente tra somme e lookup | Usare `norm_ref_key` / `lookup_somma_ref`; verificare foglio VERIFICA |
| PSA non rielaborato | File `RHCC-*` già presente ma `Result-PSA` mancante | `goAll` controlla entrambi i pattern (fix `81252f6`) |
| Bordi colonne persi | `applica_bordo_gruppo` sostituisce l’intero `Border` della cella | Per `data-export` usare `applica_bordo_riga_export` con logica left/right diversa per divisori |
| Layout colonne JKAN incoerente | Modifica di una costante `COL_*` senza aggiornare legenda/merge | Checklist in regola `elabora-jkan.mdc` |
| Card Status non mappato in snapshot | Status aggregati MIRO (`Attività …`) o Abandoned non entrano in `dbJKAN` | Conteggio stampa `Card con Status non mappato: N`; rivedere `classifica_colonna_kanban` se cambiano label |

---

## Stato attuale noto (smoke test)

- `python elabora_JKAN.py 2026-07-10-Intesa-JBOSS.csv` → OK (43 card, warning su tag x1pr0).
- Snapshot 2026-07-10: Under analysis 10, backlog 11, in progress 1, waiting for fab. 1, Fab test 4, Acronimi done 0, 16 non mappate.
- `data-export`: 44 righe (header + 43 card filtrate), 5 colonne, bordi verificati via openpyxl.

---

## Prossimi passi suggeriti

### Priorità alta

1. **Allineare `docs/elabora_JKAN.md`** alla tabella `data-export` attuale (Tags, bordi, 5 colonne A–E) — la doc ancora elenca solo 4 colonne senza formattazione.
2. **Status non mappati (16 card)** — valutare mapping per `Abandoned` e stati aggregati se devono entrare in `dbJKAN` o restare solo in `data-all`/`data-export`.
3. **Tag MIRO malformati** — guida operativa per chi edita Description (formato `# Waiting - dd/mm/yyyy - dd/mm/yyyy - causale`).

### Priorità media

4. **Tracciare `PROJECT_STATE.md` in git** — attualmente non è nella whitelist `.gitignore`; aggiungere `!PROJECT_STATE.md` se deve essere versionato.
5. **Test automatici** — almeno smoke su parsing tag, `righe_export`, bordi export (openpyxl senza Excel GUI).
6. **elabora_Ass.py** — verificare allineamento con pipeline `goAll` (oggi goAll non lo invoca).

### Priorità bassa / idee

7. Larghezza colonne auto-fit su `data-export` per Tags lunghi.
8. Esportare tag da Description (non solo campo Tags CSV) in colonna E se il campo è vuoto.
9. Sincronizzare palette colori Status tra `data-export` e legenda HTML JKAN.

---

## Eredità per la sessione successiva

**Branch:** `Cursor` (allineato a `origin/Cursor` dopo push `64041d9`).

**File toccati di recente:**

- `elabora_JKAN.py` — riordino col. Ore, ordinamento `data-all`, foglio `time-Waiting`
- `.cursor/rules/elabora-jkan.mdc` — layout colonne e foglio `time-Waiting`

**Non modificati in questa sessione ma rilevanti:**

- `elabora_progetti.py` — VERIFICA, prjIgnore, codice interno
- `goAll`, `copia_drive-*.sh`
- `docs/*` — possono essere stale rispetto al codice JKAN export

**Comandi utili:**

```bash
# JKAN manuale
python elabora_JKAN.py path/to/YYYY-MM-DD-Intesa-JBOSS.csv

# Pipeline completa
cd venv && ../goAll

# PSA manuale
python elabora_progetti.py Intesa RHCC-All-Assignments-Full-....csv
```

**Contesto utente:** report per cliente Intesa / JBOSS Kanban; target scope 30 card (`SCOPE_TOTALE_CARD`); focus su leggibilità Excel (colori, bordi) oltre ai calcoli temporali.

---

*Aggiornare questo file alla fine di ogni sessione significativa o prima di un handoff a un altro agente.*
