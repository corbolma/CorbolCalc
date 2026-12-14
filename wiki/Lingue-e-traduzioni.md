**Italiano** · [English](Languages-and-translations)

# Lingue e traduzioni

## Cambiare lingua
Menu *? > Lingua / Language*: **Automatica** (segue la lingua di Windows), **Italiano**, **English** e le altre lingue disponibili. La lingua cambia **subito**, senza riavviare. Anche l'installer usa la lingua scelta nell'app (o quella di Windows).

I nomi delle funzioni valgono in italiano e in inglese qualunque sia la lingua: `=SOMMA(A1:A3)` e `=SUM(A1:A3)` funzionano sempre.

## Aggiungere una lingua
Italiano e inglese sono nel codice; le altre lingue sono file di testo nella cartella `lang` del [repository](https://github.com/corbolma/CorbolCalc/tree/main/lang), incorporati nell'exe e nell'installer quando si compila. Non serve programmare.

1. Copia `lang\_template.txt` in `lang\<codice>.txt`, con il codice di lingua di Windows: `de.txt`, `fr.txt`, `es.txt`, `pt-BR.txt`...
2. Sulla prima riga scrivi il nome della lingua nella lingua stessa: `language = Deutsch`
3. Scrivi ogni traduzione dopo ` = `:
   ```
   New sheet = Neues Blatt
   {0} cells = {0} Zellen
   ```
4. Lancia `powershell -ExecutionPolicy Bypass -File lang-check.ps1` per vedere cosa manca, poi `build.bat` e prova.

Regole:
- il testo a sinistra (inglese) è la chiave: non va cambiato
- mantieni i segnaposto `{0}`, `{1}` e gli a capo scritti `\n`
- una riga vuota o mancante resta in inglese
- le righe che iniziano con `#` sono commenti; salva in UTF-8

Le traduzioni sono benvenute come *pull request*. I dettagli sono in [lang/README.md](https://github.com/corbolma/CorbolCalc/blob/main/lang/README.md).

## Tenere aggiornate le traduzioni
Quando cambiano i testi nel codice, `lang-check.ps1` rigenera `_template.txt` e per ogni lingua elenca i testi **mancanti**, quelli **obsoleti** e i **segnaposto** sbagliati.
