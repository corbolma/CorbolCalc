**Italiano** · [English](Installation)

# Installazione

## Installare
1. Scarica `CorbolCalc-Setup-X.Y.Z.exe` dalla pagina [Releases](https://github.com/corbolma/CorbolCalc/releases/latest).
2. Avvialo. Se compare *Windows ha protetto il PC*, clicca **Ulteriori informazioni** → **Esegui comunque** (l'installer non è firmato con un certificato a pagamento).
3. Scegli le opzioni e clicca **Installa**:
   - **Proponi CorbolCalc per aprire i fogli** `.csv`, `.tsv`, `.xlsx`, `.ods` e `.corbolcalc` (in *Apri con* e nelle *App predefinite*)
   - **Crea un collegamento sul desktop**
   - **Avvia CorbolCalc al termine**

CorbolCalc si installa **solo per il tuo utente**, senza permessi di amministratore, in `%LOCALAPPDATA%\Programs\CorbolCalc`, con il collegamento nel menu Start e la voce in *Impostazioni → App*.

Per aprire sempre i `.csv` con CorbolCalc: tasto destro su un file `.csv` → *Apri con* → *Scegli un'altra app* → CorbolCalc → *Sempre*.

## Aggiornare
L'aggiornamento automatico è **attivo di default** (si spegne dal menu *? > Aggiorna automaticamente*):
- una volta al giorno CorbolCalc controlla su GitHub se c'è una versione nuova;
- se c'è, scarica l'installer e lo verifica con l'impronta **SHA-256** pubblicata nella release;
- sulla barra dei menu compare **Aggiornamento pronto**, per installarlo subito; altrimenti si installa da solo, in silenzio, **quando chiudi CorbolCalc**;
- l'installer non chiude mai CorbolCalc a forza: se ci sono fogli modificati, CorbolCalc chiede prima se salvarli.

*? > Controlla aggiornamenti* controlla subito. Una copia di CorbolCalc non installata (avviata da un'altra cartella) avvisa e basta.

Si può anche scaricare il nuovo installer e avviarlo: riconosce la versione installata e la aggiorna.

## Disinstallare
*Impostazioni → App → App installate → CorbolCalc*. Chiede se eliminare anche i dati (impostazioni, risposte delle celle `=AI`, file dell'assistente); di default li tiene. **I tuoi fogli non vengono toccati.**

## Installazione silenziosa (per l'IT)
```bat
CorbolCalc-Setup-X.Y.Z.exe /silent
CorbolCalc-Setup-X.Y.Z.exe /silent /force          :: consente di tornare a una versione più vecchia
"%LOCALAPPDATA%\Programs\CorbolCalc\Uninstall.exe" /uninstall /silent
"%LOCALAPPDATA%\Programs\CorbolCalc\Uninstall.exe" /uninstall /silent /purge   :: cancella anche impostazioni e dati dell'assistente
```

## Dove sono i file
| Cosa | Dove |
|---|---|
| Programma | `%LOCALAPPDATA%\Programs\CorbolCalc` |
| Impostazioni | `%APPDATA%\CorbolCalc\settings.txt` |
| Modelli dei fogli liberi | `%APPDATA%\CorbolCalc\modelli` |
| Risposte delle celle `=AI` | `%LOCALAPPDATA%\CorbolCalc\ai-cells.txt` |
| Assistente locale | `%LOCALAPPDATA%\CorbolCalc\ai\` (oppure i file già scaricati dalle altre app Corbol) |
| Impostazioni dell'assistente comuni alle app Corbol | `%APPDATA%\Corbol\ai.txt` (chiavi cifrate con DPAPI di Windows) |
