**Italiano** · [English](Files-and-formats)

# File e formati

| Formato | Apre | Salva |
|---|---|---|
| `.corbolcalc` | sì | sì: il formato di CorbolCalc, anche per il foglio libero |
| `.xlsx` (Excel) | sì | sì |
| `.ods` (LibreOffice Calc) | sì | sì |
| `.csv`, `.tsv` | sì | sì, solo i valori |
| `.docx` (Word) | sì, come foglio libero | sì, copia del foglio libero |
| `.odt` (LibreOffice Writer) | no | sì, copia del foglio libero |

Il salvataggio scrive prima un file temporaneo e poi sostituisce l'originale.

## Excel (.xlsx)
- Valori, formule (anche quelle condivise di Excel), formati numerici, colori (anche quelli del tema di Excel), grassetto, corsivo, bordi, allineamento, celle unite, larghezza delle colonne e altezza delle righe.
- Si apre il foglio attivo, o il primo con dati. Se il file ne ha più d'uno, si salva con un altro nome, per non perdere gli altri.
- Le formule con funzioni che CorbolCalc non conosce (per esempio `XLOOKUP`) mostrano il valore calcolato da Excel.
- Le celle `=AI(...)` si salvano come valori.
- I numeri con un'unità restano numeri, con l'unità nel formato (vedi [[Unità di misura|Unita-di-misura]]).

## LibreOffice (.ods)
Lettura e salvataggio di valori, formule (convertite dalla sintassi OpenFormula, per esempio `of:=SUM([.A1:.A3])`), formati numerici, date, colori, grassetto, corsivo, bordi, allineamento, celle unite, larghezza delle colonne e altezza delle righe. Come per l'.xlsx si apre il foglio attivo; le formule che puntano ad altri fogli tengono il valore salvato nel file.

## CSV e TSV
Separatore (`;` `,` tabulazione) e codifica (UTF-8, UTF-16, ANSI) sono riconosciuti da soli. Il CSV salva solo i valori: se il foglio ha formule, CorbolCalc propone l'.xlsx.

## Word (.docx)
Un `.docx` aperto da *File > Apri* o trascinato diventa un [[foglio libero|Foglio-libero-A4]] con testi, tabelle e immagini da spostare; l'originale non si tocca. Il grassetto e il corsivo sulle singole parole restano (non nelle celle delle tabelle); carattere, colore e dimensione sono uno per testo.

Dal foglio libero, *File > Salva con nome* crea una copia `.docx` o `.odt` con testi e tabelle nella stessa posizione e i valori al posto delle formule.

## Con le altre app Corbol
CorbolCalc risponde ai comandi del collegamento comune alle app Corbol (`CorbolLink.cs`):

| Comando | Cosa fa |
|---|---|
| `open <file>` | apre file `.csv`, `.tsv`, `.xlsx`, `.ods` in nuove schede |
| `text <titolo> <tabella>` | apre un nuovo foglio con una tabella in CSV, TSV o Markdown; le celle che iniziano con `=` sono formule |
| `get` | restituisce il foglio attivo in CSV |

Così [CorbolPrompt](https://github.com/corbolma/CorbolPrompt) e gli assistenti delle altre app possono mandargli tabelle direttamente.
