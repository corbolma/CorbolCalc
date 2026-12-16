**Italiano** · [English](AI-assistant)

# Assistente IA

L'assistente è **spento** finché non lo attivi in *Assistente > Impostazioni dell'assistente*.

## Il pannello
Il pannello sta **a destra del foglio**, come nelle altre app Corbol: `F1` o *Chiedi all'assistente* sulla barra dei menu lo apre e lo chiude, `Ctrl+K` porta il cursore nella domanda.

È una **conversazione**, così si può continuare (*«e adesso in percentuale»*). Esempi:
- *«aggiungi colonna IVA 22%»*
- *«ordina per importo»*
- *«riempi con dati di esempio»*
- *«spiegami questa formula»*
- *«metti l'intestazione in grassetto su sfondo giallo»*

L'assistente legge il foglio e risponde con le modifiche da fare, anche colori, grassetto, corsivo, bordi, allineamento e celle unite. Tutte insieme si annullano con **un solo `Ctrl+Z`**.

Nel [[foglio libero A4|Foglio-libero-A4]] l'assistente esegue anche le richieste a voce che i comandi brevi non capiscono, come *«fammi un preventivo per 3 finestre»*.

## La funzione `=AI`
`=AI("istruzione"; A2)` (anche `=IA(...)`) nelle celle serve per i lavori sul testo che una formula non sa fare: tradurre, classificare, estrarre.

- Finché la risposta non arriva la cella mostra `…`.
- Le risposte restano salvate in `%LOCALAPPDATA%\CorbolCalc\ai-cells.txt`, così riaprendo il file non si richiedono.
- *Assistente > Ricalcola le celle =AI selezionate* le chiede di nuovo.
- Nei file `.xlsx` le celle `=AI(...)` si salvano come valori.

## Servizi
| Servizio | Cosa serve |
|---|---|
| **Assistente locale** | niente account né chiave, i dati non escono dal PC; modello e llama.cpp si scaricano una volta. Se un'altra app Corbol li ha già scaricati, CorbolCalc li riusa |
| **Claude** | una chiave API di Anthropic |
| **Claude Code** | [Claude Code](https://claude.com/claude-code) installato e collegato al tuo abbonamento Claude: nessuna chiave |
| **Compatibile OpenAI** | indirizzo, chiave e modello: OpenAI, Mistral, Groq, OpenRouter, Ollama, LM Studio... |

**Ricerca su internet** (solo con Claude Code, se la permetti nelle impostazioni): per rispondere l'assistente può cercare e leggere siti; ogni ricerca compare nella conversazione e un pallino verde accanto a *Chiedi all'assistente* ricorda che è attiva.

## Dati personali e impostazioni comuni
Verso i servizi in rete (Claude, Claude Code, OpenAI, Mistral...) nome del PC e dell'utente, email, telefoni, IBAN, codici fiscali e chiavi partono come **segnaposti** e tornano veri solo sul PC.

Con **Stesse impostazioni in tutte le app Corbol** servizio, chiavi, modelli e dati personali sono in comune con le altre app (`%APPDATA%\Corbol\ai.txt`, chiavi cifrate); si possono scegliere anche da **CorbolSuite**, pulsante **Assistente IA**.

## Cosa viene inviato
Con l'assistente locale non esce niente dal PC. Con un servizio in rete vengono inviati il contenuto del foglio e le tue richieste. La prima volta che usi un servizio in rete CorbolCalc chiede conferma prima di inviare il foglio.

CorbolCalc non raccoglie dati: senza assistente non va in rete, se non per il controllo degli aggiornamenti su GitHub.

## Memoria (tutte le app Corbol)
*Dalla 0.15.1.* Nelle impostazioni dell'assistente la casella **Ricorda le risposte e riusale senza richiederle all'IA** accende o spegne la memoria. È una sola per tutte le app e tutti i servizi, ed è accesa all'inizio.

Per ora la usa soltanto la scheda Lisp di **CorbolPrompt**, con `(know "domanda")`: CorbolCalc non salva e non riusa risposte. Le risposte restano su questo PC, in file leggibili (`%LOCALAPPDATA%\Corbol\brain`); password e chiavi riconosciute non si salvano. Spegnerla non cancella niente. Vedi [la memoria](https://github.com/corbolma/CorbolPrompt/wiki/Lisp#la-memoria) nella wiki di CorbolPrompt.
