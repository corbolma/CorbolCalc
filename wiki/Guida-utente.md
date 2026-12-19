**Italiano** · [English](User-guide)

# Guida utente

## Celle e formule
- Riferimenti in stile Excel: `A1`, `$A$1`, `A1:B9`, `C:C`.
- Operatori: `+ - * / ^ & = <> < > <= >= %`.
- Argomenti separati da `,` oppure `;`. Con `;`, e fuori dalle parentesi, i decimali possono avere la virgola: `=B2*0,22`.
- **Numeri come li scrivi**: `12,5`, `1.234,56`, `22%`, `€ 10`; le date (`06/12/2026`) diventano date vere.
- Con un'unità di misura i conti tengono anche l'unità: vedi [[Unità di misura|Unita-di-misura]].
- Una tabella di un [[foglio libero|Foglio-libero-A4]] può usare le celle di un'altra con il suo nome: `=Materiali!D8 + Manodopera!D5`.

## Funzioni
Con il nome inglese o italiano. Le più usate:

| Italiano | Inglese | Cosa fa |
|---|---|---|
| `SOMMA` | `SUM` | somma |
| `MEDIA` | `AVERAGE` | media |
| `MIN`, `MAX` | `MIN`, `MAX` | minimo e massimo |
| `CONTA.NUMERI`, `CONTA.VALORI` | `COUNT`, `COUNTA` | conta numeri o celle non vuote |
| `SE`, `SE.ERRORE` | `IF`, `IFERROR` | condizioni |
| `ARROTONDA` | `ROUND` | arrotonda |
| `SOMMA.SE`, `CONTA.SE` | `SUMIF`, `COUNTIF` | somma o conta con una condizione |
| `CERCA.VERT` | `VLOOKUP` | cerca in una tabella |
| `CONCATENA` | `CONCATENATE`, `CONCAT` | unisce testi |
| `SINISTRA`, `DESTRA`, `STRINGA.ESTRAI`, `LUNGHEZZA` | `LEFT`, `RIGHT`, `MID`, `LEN` | parti di testo |
| `MAIUSC`, `MINUSC`, `ANNULLA.SPAZI` | `UPPER`, `LOWER`, `TRIM` | maiuscole, minuscole, spazi |
| `TESTO` | `TEXT` | numero come testo formattato |
| `OGGI`, `DATA`, `ANNO`, `MESE`, `GIORNO` | `TODAY`, `DATE`, `YEAR`, `MONTH`, `DAY` | date |

L'elenco completo, con i nomi esatti, è nel menu *? > Funzioni disponibili*. Per i lavori sul testo che una formula non sa fare c'è `=AI(...)`: vedi [[Assistente IA|Assistente-IA]].

## Formati e aspetto
- **Formati**: numero, intero, valuta, percentuale, data, più/meno decimali.
- **Aspetto delle celle** (menu *Formato*): colore di sfondo e del testo, grassetto (`Ctrl+B`) e corsivo (`Ctrl+I`), carattere e dimensione (caselle a destra della barra della formula), bordi sottili o spessi, allineamento a sinistra, al centro o a destra.
- **Celle unite**: *Unisci e centra*, *Unisci celle*, *Dividi celle*.
- **Larghezza e altezza**: trascina il bordo delle lettere delle colonne o dei numeri delle righe; doppio clic sul bordo per adattare. *Formato > Dimensioni di righe e colonne…* fa scrivere le misure in millimetri per tutte le colonne e righe scelte, o le rimette automatiche. Si salvano nei file xlsx e ods.
- Copia, incolla e riempi portano con sé anche l'aspetto e le celle unite.

## Modifica
| Tasto | Cosa fa |
|---|---|
| `Ctrl+Z` / `Ctrl+Y` | annulla / ripeti |
| `Ctrl+C` / `Ctrl+V` | copia e incolla, anche da e verso Excel (testo separato da tabulazioni) |
| `Ctrl+D` / `Ctrl+R` | riempi in basso / a destra, con i riferimenti che si spostano |
| `Ctrl+B` / `Ctrl+I` | grassetto / corsivo |
| `F1` | apre e chiude il pannello dell'assistente |
| `Ctrl+K` | porta il cursore nella domanda all'assistente |

- **Inserisci/elimina righe e colonne**: le formule si correggono da sole.
- **Ordina** per la colonna attiva: l'intestazione resta in alto.
- **Barra di stato**: somma, media e numero di celle della selezione.

## Schede
Più fogli aperti insieme, ognuno nella sua scheda.
- Il **+** delle linguette apre una scheda nuova e chiede se *Scheda standard* (la griglia) o *Foglio libero A4*.
- `Ctrl+N` o *File > Nuovo foglio*: foglio nuovo; `Ctrl+Maiusc+N`: foglio libero A4.
- `Ctrl+W` o il tasto centrale del mouse sulla linguetta: chiude.

All'avvio senza un file CorbolCalc apre un foglio libero vuoto.
