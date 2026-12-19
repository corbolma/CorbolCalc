**Italiano** · [English](Free-A4-page)

# Foglio libero A4

Il foglio libero è una **pagina A4 di carta millimetrata** dove testi, tabelle, logo e immagini si mettono dove si vuole: adatto a preventivi, fatture, listini, moduli.

Si apre dal **+** delle schede (*Foglio libero A4*) o con `Ctrl+Maiusc+N`; all'avvio senza un file CorbolCalc parte proprio con un foglio libero vuoto.

## Posizioni
- La pagina è divisa in **caselle di 1 cm** con lettere e numeri, come la Griglia IA di CorbolImg: `B3`.
- `B3-E5` indica il millimetro dentro la casella.
- Scrivendo una posizione nella casella a sinistra della barra della formula, l'elemento scelto ci va.

## Mouse e tastiera
- Trascinando si va a scatti di **5 mm** (con `Alt` di 1 mm).
- Frecce: 1 mm; con `Maiusc`: 1 cm.
- **Doppio clic**: scrive un testo nuovo, cambia un testo o apre una tabella.
- `Ctrl`+rotella: ingrandisce.
- **Dimensioni**: l'elemento scelto ha un quadratino a destra per la larghezza; le caselle di testo ne hanno anche uno in basso per l'altezza e uno nell'angolo per tutte e due. Se il testo non ci sta la casella si allunga. Per le misure esatte: tasto destro > *Dimensioni…* (o *Formato > Dimensioni di righe e colonne…*); *Largo/Alto quanto il testo* le rimette automatiche. A voce: *«titolo largo 8 centimetri»*, *«titolo alto 4 centimetri»*.
- **Guide di allineamento**: trascinando o allargando un elemento, bordi e centro si attaccano a quelli degli altri e al centro del foglio, con una linea rosa tratteggiata. Con `Alt` le guide non ci sono.

## Testi e tabelle
- Le **tabelle** hanno le stesse formule, unità e formati delle schede a griglia.
- Un testo può mostrare il valore di una cella: `Da pagare: {Conto!D4}`.
- **Tabelle collegate**: una formula usa le celle di un'altra tabella con il suo nome: `=Materiali!D8 + Manodopera!D5`, `=SOMMA(Materiali!B2:B9)`. Se il nome ha segni strani va tra apostrofi: `'Costi-extra'!B2`. Se la tabella cambia nome o vi si inseriscono righe, le formule si aggiornano; un nome che non esiste dà `#REF!`.
- **Carattere e dimensione**: le due caselle nella barra del foglio valgono per l'elemento scelto; senza un elemento scelto il carattere cambia su tutto il foglio e resta per quello che aggiungi dopo.
- **Grassetto e corsivo su una parola**: doppio clic sul testo, scegli le parole, poi `Ctrl+B` o `Ctrl+I` (o i pulsanti *G* e *C*). Se non stai scrivendo valgono per tutto l'elemento.

## A voce
**Comandi a voce** usa la dettatura di Windows:
- *«scrivi Preventivo in B3»*, *«tabella 5 righe e 3 colonne in B8»*
- *«sposta la tabella 2 centimetri a destra»*, *«metti il totale sotto la tabella»*, *«sposta il titolo in alto al centro»*
- *«titolo in grassetto»*, *«titolo in Georgia»*, *«tutto in Verdana»*, *«titolo a 24 punti»*
- *«mostra i font»* apre l'elenco numerato, *«cambia con il font numero 73»* lo sceglie (anche nelle schede a griglia)
- *«metti in grassetto la parola totale»*
- *«annulla»*

Questi comandi non hanno bisogno dell'assistente; le altre richieste (*«fammi un preventivo per 3 finestre»*) le esegue l'assistente, se è attivo.

**Senza mani**: il microfono resta in ascolto della parola **«Corbol»**: *«Corbol, centra il titolo»*, *«Corbol, sposta la tabella due centimetri a destra»*, *«Corbol, annulla»*. Per una frase libera di' «Corbol», aspetta il suono e parla. *«Corbol, basta»* spegne il microfono, che non si accende mai da solo. I comandi brevi li riconosce il PC; le frasi libere passano dalla dettatura di Windows, che può usare internet.

## Logo e immagini
- **+ Logo**: la prima volta lo scegli, poi resta per tutti i fogli. **+ Immagine**: un'immagine qualsiasi. Si possono anche trascinare sul foglio o incollare con `Ctrl+V`.
- A voce: *«metti il logo in alto a destra»*, *«logo largo 4 centimetri»*, *«cambia il logo»*.
- Le immagini restano dentro il file.

## Modelli
*File > Modelli*: salva un foglio come modello e poi aprilo dal **+** o a voce (*«nuovo preventivo»*, *«salva come modello Fattura»*).

Nei testi e nelle celle del modello:
| Segnaposto | Diventa |
|---|---|
| `{data}` | la data di oggi |
| `{data+30}` | la data fra 30 giorni |
| `{anno}` | l'anno |
| `{numero}` | il numero progressivo: riparte da 1 ogni anno e si consuma salvando, stampando o facendo il PDF |

*Crea un preventivo di esempio* dà una base da cui partire. I modelli stanno in `%APPDATA%\CorbolCalc\modelli`.

## Più pagine
- **+ Pagina** ne aggiunge una; in fondo compare «pagina 1 di 2». Si toglie con il tasto destro sul foglio.
- Una tabella lunga **continua da sola** sulla pagina dopo, con l'intestazione ripetuta, e quello che c'era sotto scende.
- Testi e immagini si possono **ripetere su tutte le pagine** (tasto destro), per esempio il logo; `{pagina}` e `{pagine}` in un testo danno i numeri.
- A voce: *«aggiungi una pagina»*, *«vai a pagina 2»*, *«sposta la tabella a pagina 2»*, *«scrivi Firma in C5 a pagina 2»*, *«elimina pagina 3»*, *«ripeti il logo su tutte le pagine»*.

## Stampa, PDF e file
- **Stampa** e **PDF** (con la stampante *Microsoft Print to PDF* di Windows). La carta millimetrata non si stampa.
- Il foglio si salva come `.corbolcalc`, l'unico formato che CorbolCalc riapre come foglio libero.
- *File > Salva con nome* salva anche una copia in `.xlsx` o `.ods` (celle con le formule) e in `.docx` o `.odt` (testi e tabelle nella stessa posizione, con i valori al posto delle formule).
- Un documento **Word** (`.docx`) aperto con *File > Apri* o trascinato diventa un foglio libero: vedi [[File e formati|File-e-formati]].
