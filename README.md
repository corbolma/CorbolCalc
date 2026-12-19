<h1 align="center">CorbolCalc</h1>

<p align="center">
  Foglio di calcolo minimale con l'assistente, della famiglia Corbol.<br>
  Formule semplici, CSV, .xlsx e .ods, richieste in linguaggio naturale. Senza installare nulla di aggiuntivo.<br>
  <a href="#english">English below</a>
</p>

---

## Italiano

### Cosa fa
- **Griglia** con riferimenti in stile Excel (`A1`, `$A$1`, `A1:B9`, `C:C`) e operatori `+ - * / ^ & = <> < > <= >= %`.
- **Funzioni** con il nome inglese o italiano: `SUM`/`SOMMA`, `AVERAGE`/`MEDIA`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `IF`/`SE`, `IFERROR`/`SE.ERRORE`, `ROUND`/`ARROTONDA`, `SUMIF`/`SOMMA.SE`, `COUNTIF`/`CONTA.SE`, `VLOOKUP`/`CERCA.VERT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `LEN`, `UPPER`, `LOWER`, `TRIM`, `TEXT`, `TODAY`, `DATE`, `YEAR`, `MONTH`, `DAY` e altre (menu *? > Funzioni disponibili*). Argomenti separati da `,` oppure `;`; con `;`, e fuori dalle parentesi, i decimali possono avere la virgola (`=B2*0,22`).
- **Numeri come li scrivi**: `12,5`, `1.234,56`, `22%`, `€ 10`; le date (`06/12/2026`) diventano date vere.
- **Formati**: numero, intero, valuta, percentuale, data, più/meno decimali.
- **Aspetto delle celle** (menu *Formato*): colore di sfondo e del testo, grassetto (`Ctrl+B`) e corsivo (`Ctrl+I`), carattere e dimensione (caselle a destra della barra della formula), bordi sottili o spessi, allineamento a sinistra, al centro o a destra, celle unite (*Unisci e centra*, *Unisci celle*, *Dividi celle*). Copia, incolla e riempi portano con sé anche l'aspetto e le celle unite.
- **Unità di misura dentro i numeri**: scrivi `12 kg`, `3,50 €/kg`, `90 km/h`, `2 h`, `1,5 l`, `3 kWh`, `10 pz`, `€ 12`, e le formule calcolano anche le unità. `=A1*B1` con 12 kg e 3,50 €/kg dà `42,00 €`; `1 kg + 500 g` dà `1,5 kg`; `120 km / 2 h` dà `60 km/h`; `2 kW × 3 h` dà `6 kWh`. Se sommi chili con euro la cella mostra `#UNIT!` invece di un numero senza senso. Un numero senza unità si adatta (`12 kg + 3` = `15 kg`). L'unità si può scrivere anche dentro la formula (`=A1*25 €/h`). `=CONVERTI(A1; "g")` cambia unità, `=UNITÀ(A1)` dà l'unità come testo, `=VALORE(A1)` la toglie. SOMMA, MEDIA, MIN, MAX, ARROTONDA, SOMMA.SE e la barra di stato tengono le unità. Unità conosciute: peso (mg, g, hg, kg, q, t), lunghezza (mm, cm, dm, m, km), superficie (mq, m², ha), volume (ml, cl, dl, l, hl, mc, m³), tempo (s, min, h, gg, sett), energia e potenza (J, kJ, cal, kcal, Wh, kWh, MWh, W, kW, MW, CV), valute (€, $, £: non si convertono tra loro), pezzi (pz), byte (B, kB, KB, MB, GB, TB), °C.
- **Modifica**: annulla/ripeti (`Ctrl+Z`/`Ctrl+Y`), copia e incolla da e verso Excel (testo separato da tabulazioni), riempi in basso/a destra (`Ctrl+D`/`Ctrl+R`) con i riferimenti che si spostano, inserisci/elimina righe e colonne con le formule corrette, ordina per la colonna attiva (l'intestazione resta in alto).
- **Barra di stato**: somma, media e numero di celle della selezione.
- **Schede**: più fogli aperti insieme; un foglio nuovo con la linguetta **+**, *File > Nuovo foglio* o `Ctrl+N`; `Ctrl+W` o il tasto centrale chiude.

### Foglio libero A4
All'avvio CorbolCalc si apre con un foglio libero vuoto (se non gli si passa un file). Aprendo una scheda nuova con il **+** si sceglie tra *Scheda standard* e *Foglio libero A4* (`Ctrl+Maiusc+N`): una pagina di carta millimetrata dove testi e tabelle si mettono dove si vuole.
- **Posizioni**: caselle di 1 cm con lettere e numeri, come la Griglia IA di CorbolImg (`B3`); `B3-E5` indica il millimetro dentro la casella. Scrivendo una posizione nella casella a sinistra della barra della formula, l'elemento scelto ci va.
- **Mouse e tastiera**: trascinando si va a scatti di 5 mm (con `Alt` di 1 mm); frecce 1 mm, con `Maiusc` 1 cm; doppio clic per scrivere un testo nuovo, cambiarlo o aprire una tabella; `Ctrl`+rotella ingrandisce.
- **Tabelle** con le stesse formule, unità e formati delle schede standard. Un testo può mostrare il valore di una cella: `Da pagare: {Conto!D4}`.
- **A voce** (pulsante *Comandi a voce*, usa la dettatura di Windows): «scrivi Preventivo in B3», «tabella 5 righe e 3 colonne in B8», «sposta la tabella 2 centimetri a destra», «metti il totale sotto la tabella», «sposta il titolo in alto al centro», «titolo in grassetto», «annulla». Questi comandi non hanno bisogno dell'assistente; le altre richieste («fammi un preventivo per 3 finestre») le esegue l'assistente, se è attivo.
- **Carattere e dimensione**: le due caselle nella barra del foglio valgono per l'elemento scelto; se non ne hai scelto uno, il carattere cambia su tutto il foglio e resta per quello che aggiungi dopo (la dimensione vale per i prossimi testi). A voce: «titolo in Georgia», «tutto in Verdana», «titolo a 24 punti». I font sono numerati: «mostra i font» apre l'elenco, «cambia con il font numero 73» lo sceglie (anche nelle schede a griglia).
- **Grassetto e corsivo su una parola**: doppio clic sul testo, scegli le parole, poi `Ctrl+B` o `Ctrl+I` (o i pulsanti *G* e *C*). A voce: «metti in grassetto la parola totale». Se non stai scrivendo valgono per tutto l'elemento.
- **Guide di allineamento**: trascinando un elemento (o allargandolo) i bordi e il centro si attaccano a quelli degli altri e al centro del foglio, con una linea rosa tratteggiata. Con `Alt` le guide non ci sono.
- **Voce senza mani** (pulsante *Senza mani*): «Corbol, centra il titolo», «Corbol, sposta la tabella due centimetri a destra», «Corbol, annulla». Per una frase libera di' «Corbol», aspetta il suono e parla. «Corbol, basta» spegne il microfono, che non si accende mai da solo. I comandi brevi li riconosce il PC; le frasi libere passano dalla dettatura di Windows, che può usare internet.
- **Aprire un documento Word** (`.docx`, da *File > Apri* o trascinandolo): diventa un foglio libero con testi, tabelle e immagini da spostare. L'originale non si tocca. Il grassetto e il corsivo sulle singole parole restano (non nelle celle delle tabelle); carattere, colore e dimensione sono uno per testo.
- **Excel, Word e LibreOffice**: *File > Salva con nome* salva una copia del foglio in `.xlsx` o `.ods` (celle con le formule) e in `.docx` o `.odt` (testi e tabelle nella stessa posizione, con i valori al posto delle formule). Il foglio da riaprire in CorbolCalc resta il `.corbolcalc`.
- **Logo e immagini**: *+ Logo* (la prima volta lo scegli, poi resta per tutti i fogli) e *+ Immagine*, oppure trascinando il file sul foglio o con `Ctrl+V`. A voce: «metti il logo in alto a destra», «logo largo 4 centimetri», «cambia il logo». Le immagini restano dentro il file.
- **Modelli** (*File > Modelli*): salva un foglio come modello e poi aprilo dal **+** o a voce («nuovo preventivo», «salva come modello Fattura»). Nei testi e nelle celle del modello `{data}`, `{data+30}`, `{anno}` e `{numero}` prendono il valore vero in ogni foglio nuovo. Il numero riparte da 1 ogni anno e si consuma salvando, stampando o facendo il PDF. *Crea un preventivo di esempio* dà una base da cui partire. I modelli stanno in `%APPDATA%\CorbolCalc\modelli`.
- **Stampa, PDF** (con la stampante *Microsoft Print to PDF* di Windows) e file `.corbolcalc`. La carta millimetrata non si stampa.
- **Più pagine**: *+ Pagina* ne aggiunge una; in fondo compare «pagina 1 di 2» (si toglie con il tasto destro sul foglio). Una tabella lunga continua da sola sulla pagina dopo con l'intestazione ripetuta, e quello che c'era sotto scende. Testi e immagini si possono ripetere su tutte le pagine (tasto destro), per esempio il logo; `{pagina}` e `{pagine}` in un testo danno i numeri. A voce: «aggiungi una pagina», «vai a pagina 2», «sposta la tabella a pagina 2», «scrivi Firma in C5 a pagina 2», «elimina pagina 3», «ripeti il logo su tutte le pagine».
- **Tabelle collegate**: una formula può usare le celle di un'altra tabella dello stesso foglio con il suo nome: `=Materiali!D8 + Manodopera!D5`, `=SOMMA(Materiali!B2:B9)`; se il nome ha segni strani, tra apostrofi: `'Costi-extra'!B2`. Se la tabella cambia nome o vi si inseriscono righe, le formule si aggiornano; un nome che non esiste dà `#REF!`.

### Assistente (facoltativo)
È **spento** finché non lo attivi in *Assistente > Impostazioni dell'assistente*: le stesse scelte di CorbolPad (assistente locale con llama.cpp, Claude con chiave API, Claude Code con il tuo abbonamento, servizi compatibili OpenAI). Il modello locale già scaricato da un'altra app Corbol viene riusato.

- **Pannello a destra del foglio**, come nelle altre app Corbol (`F1` o *Chiedi all'assistente* sulla barra dei menu lo apre e lo chiude, `Ctrl+K` porta il cursore nella domanda). È una conversazione, così si può continuare ("e adesso in percentuale"): "aggiungi colonna IVA 22%", "ordina per importo", "riempi con dati di esempio", "spiegami questa formula". L'assistente legge il foglio e risponde con le modifiche da fare; tutte insieme si annullano con un solo `Ctrl+Z`.
- **Funzione `=AI("istruzione"; A2)`** nelle celle: per i lavori sul testo che una formula non sa fare (tradurre, classificare, estrarre). Finché la risposta non arriva la cella mostra `…`. Le risposte restano salvate in `%LOCALAPPDATA%\CorbolCalc\ai-cells.txt`, così riaprendo il file non si richiedono; *Assistente > Ricalcola le celle =AI selezionate* le chiede di nuovo.
- L'assistente vede e cambia anche colori, grassetto, corsivo, bordi, allineamento e celle unite ("metti l'intestazione in grassetto su sfondo giallo").
- **Ricerca su internet** (solo con Claude Code, se la permetti nelle impostazioni): per rispondere l'assistente può cercare e leggere siti; ogni ricerca compare nella conversazione e un pallino verde accanto a *Chiedi all'assistente* ricorda che è attiva.
- La prima volta che usi un servizio in rete, CorbolCalc chiede conferma prima di inviare il contenuto del foglio.

### File
- **.xlsx**: valori, formule (anche quelle condivise di Excel), formati numerici, colori (anche quelli del tema di Excel), grassetto, corsivo, bordi, allineamento, celle unite, larghezza delle colonne e altezza delle righe. Si apre il foglio attivo (o il primo con dati); se il file ne ha più d'uno si salva con un altro nome, per non perdere gli altri. Le formule con funzioni che CorbolCalc non conosce (per esempio `XLOOKUP`) mostrano il valore calcolato da Excel. Le celle `=AI(...)` si salvano come valori. I numeri con un'unità restano numeri, con l'unità nel formato (Excel mostra "12 kg" e ci fa i conti, ma non converte g in kg).
- **.ods** (LibreOffice Calc, OpenDocument): lettura e salvataggio di valori, formule (convertite dalla sintassi OpenFormula, per esempio `of:=SUM([.A1:.A3])`), formati numerici, date, colori, grassetto, corsivo, bordi, allineamento, celle unite, larghezza delle colonne e altezza delle righe. Come per l'.xlsx si apre il foglio attivo; le formule che puntano ad altri fogli tengono il valore salvato nel file.
- **CSV / TSV**: separatore (`;` `,` tabulazione) e codifica (UTF-8, UTF-16, ANSI) riconosciuti. Il CSV salva solo i valori: se il foglio ha formule, CorbolCalc propone l'.xlsx.
- Il salvataggio scrive prima un file temporaneo e poi sostituisce l'originale.

### Con le altre app Corbol
CorbolCalc è nel file condiviso `CorbolLink.cs`, con questi comandi:
- `open <file .csv, .tsv, .xlsx, .ods>`: li apre in nuove schede;
- `text <titolo> <tabella>`: apre un nuovo foglio con una tabella in CSV, TSV o Markdown (le celle che iniziano con `=` sono formule); così CorbolPrompt e gli assistenti delle altre app possono mandargli tabelle direttamente;
- `get`: restituisce il foglio attivo in CSV.

### Installare e aggiornare
- **Installazione**: scarica `CorbolCalc-Setup-X.Y.Z.exe` dalle [Releases](https://github.com/corbolma/CorbolCalc/releases/latest) e avvialo. Installa solo per il tuo utente, senza permessi di amministratore, in `%LOCALAPPDATA%\Programs\CorbolCalc`. A scelta propone CorbolCalc in "Apri con" e nelle App predefinite per i file `.csv`, `.tsv`, `.xlsx` e `.ods`. `/silent` installa senza finestre.
- **Aggiornamento automatico** (attivo di default; si spegne dal menu *? > Aggiorna automaticamente*):
  - una volta al giorno CorbolCalc controlla su GitHub se c'è una versione nuova;
  - se c'è, scarica l'installer e lo verifica con l'impronta SHA-256 pubblicata nella release;
  - sulla barra dei menu compare **Aggiornamento pronto**, per installarlo subito; altrimenti si installa da solo, in silenzio, **quando chiudi CorbolCalc**;
  - l'installer non chiude mai CorbolCalc a forza: se ci sono fogli modificati, CorbolCalc chiede prima se salvarli.

  *? > Controlla aggiornamenti* controlla subito. Una copia di CorbolCalc non installata (avviata da un'altra cartella) avvisa e basta.
- **Disinstallazione**: Impostazioni → App → App installate → CorbolCalc. Chiede se eliminare anche i dati (impostazioni, risposte delle celle `=AI`, file dell'assistente); di default li tiene. I tuoi fogli non vengono toccati.

### Lingua
Italiano e inglese sono nel programma; *? > Lingua / Language* li cambia subito, senza riavviare (*Automatica* segue la lingua di Windows). Altre lingue si aggiungono con un file di testo in `lang\`, senza programmare: vedi [lang/README.md](lang/README.md).

### Compilare
Si usa il compilatore C# incluso in Windows (.NET Framework 4.x, 64 bit):

```bat
build.bat                    :: crea CorbolCalc.exe (con l'icona e le traduzioni incorporate)
build-installer.bat          :: crea dist\CorbolCalc-Setup-X.Y.Z.exe con la versione di Version.cs
build-installer.bat patch    :: prima aumenta la versione: 1.0.0 -> 1.0.1 (anche: minor, major, oppure X.Y.Z)
lang-check.ps1               :: aggiorna lang\_template.txt e controlla le traduzioni
```

Per pubblicare una versione: crea su GitHub una release con tag `vX.Y.Z`, allega `dist\CorbolCalc-Setup-X.Y.Z.exe` e scrivi nelle note la riga `SHA-256: ...` che `build-installer.bat` stampa alla fine (la trovi anche in `dist\CorbolCalc-Setup-X.Y.Z.sha256.txt`). Senza quella riga l'aggiornamento automatico non scarica l'installer e si limita ad aprire la pagina della release.

### Dove salva i dati
- Impostazioni: `%APPDATA%\CorbolCalc\settings.txt`
- Risposte delle celle `=AI`: `%LOCALAPPDATA%\CorbolCalc\ai-cells.txt`
- Assistente locale: `%LOCALAPPDATA%\CorbolCalc\ai\` (oppure i file già scaricati dalle altre app Corbol)

### Privacy

**Assistente IA e dati personali.** Verso i servizi in rete (Claude, Claude Code, OpenAI, Mistral...) nome del PC e dell'utente, email, telefoni, IBAN, codici fiscali e chiavi partono come segnaposti e tornano veri solo sul PC. Con **Stesse impostazioni in tutte le app Corbol** servizio, chiavi, modelli e dati personali sono in comune con le altre app (`%APPDATA%\Corbol\ai.txt`, chiavi cifrate); si possono scegliere anche da CorbolSuite, pulsante **Assistente IA**. L'interruttore **Memoria** è comune a tutte le app: per ora la memoria la usa CorbolPrompt.
CorbolCalc non raccoglie dati. Va in rete solo se attivi l'assistente: quello locale scarica solo i suoi file; con Claude o un altro servizio, il contenuto del foglio e le tue richieste vengono inviati a quel servizio.

---

## English

**CorbolCalc** is a minimal spreadsheet with an assistant, part of the Corbol family.

- Excel-style references and operators; functions with English or Italian names (`SUM`, `AVERAGE`, `IF`, `ROUND`, `SUMIF`, `COUNTIF`, `VLOOKUP`, `CONCAT`, `TEXT`, `DATE`…).
- Cell look (*Format* menu): fill and text color, bold (`Ctrl+B`) and italic (`Ctrl+I`), thin or thick borders, left/center/right alignment, merged cells; copy, paste and fill carry them along.
- **Units inside numbers**: type `12 kg`, `3.50 €/kg`, `90 km/h`, `2 h` and formulas compute the units too: 12 kg × 3.50 €/kg = `42.00 €`, `1 kg + 500 g` = `1.5 kg`, `120 km / 2 h` = `60 km/h`; adding kilograms to euros gives `#UNIT!`. Units can be typed inside formulas (`=A1*25 €/h`); `=CONVERT(A1, "g")` changes unit, `=UNIT(A1)` returns it, `=VALUE(A1)` drops it. In .xlsx/.ods files the value stays a number and the unit goes into the number format.
- **Free A4 page** (the **+** of the tabs or `Ctrl+Shift+N`): millimeter paper where texts and tables with formulas go anywhere, addressed by 1 cm squares (`B3`, or `B3-E5` to the millimeter). Move things with the mouse, the arrows or by voice ("write Quote in B3", "move the table 2 centimeters right"); logo and images; templates with automatic date and number ({date}, {date+30}, {year}, {number}; "new quote"); several pages, with long tables continuing on the next page under a repeated header; tables linked by name (`=Materials!D8+Labor!D5`); print, PDF, `.corbolcalc` files.
- Number formats, undo/redo, copy/paste with Excel, fill down/right, insert/delete rows and columns with formulas adjusted, sort by the active column, selection sum/average/count.
- **Assistant** (off until turned on, same providers as CorbolPad): a panel on the right of the sheet, like the other Corbol apps (`F1` toggles it, `Ctrl+K` focuses the question), holding a conversation, for things like "add a VAT 22% column", "sort by amount", "fill with sample data", "explain this formula"; the changes, including colors, fonts, borders, alignment and merged cells, are applied together and undone with one `Ctrl+Z`. With Claude Code it can also search and read websites, if you allow it in the settings. The `=AI("instruction", A2)` cell function asks the assistant for a value, with answers cached between sessions.
- **Files**: .xlsx and .ods (values, formulas including shared ones, number formats, colors, bold/italic, borders, alignment, merged cells, column widths, row heights; unknown functions show Excel's cached value) and CSV/TSV (separator and encoding detected; values only).
- **Corbol link verbs**: `open <.csv/.tsv/.xlsx/.ods files>`, `text <title> <CSV/TSV/Markdown table>`, `get` (active sheet as CSV).
- **Install**: `CorbolCalc-Setup-X.Y.Z.exe` from the [Releases](https://github.com/corbolma/CorbolCalc/releases/latest), per user, no administrator rights. **Automatic updates** from GitHub (on by default, *? > Update automatically*): the installer is downloaded, verified with the SHA-256 in the release notes and installed when you close CorbolCalc, which first asks to save modified sheets.
- **Languages**: Italian and English built in (*? > Lingua / Language*); more languages are plain text files in `lang\`, see [lang/README.md](lang/README.md).
- Build with `build.bat` and `build-installer.bat` (they use the C# compiler included in Windows).
- **Privacy**: no data collection; the sheet is sent to an online service only if you choose one for the assistant.

### AI assistant and personal data

**AI assistant and personal data.** Towards online services (Claude, Claude Code, OpenAI, Mistral...) the PC and user name, emails, phone numbers, IBANs, tax codes and keys leave as placeholders and come back real only on this PC. With **Same settings in all Corbol apps** service, keys, models and personal data are shared with the other apps (`%APPDATA%\Corbol\ai.txt`, keys encrypted); they can also be chosen from CorbolSuite, **AI assistant** button. The **Memory** switch is shared by all the apps: for now the memory is used by CorbolPrompt.
