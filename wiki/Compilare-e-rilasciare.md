**Italiano** · [English](Building-and-releasing)

# Compilare e rilasciare

Non serve Visual Studio né l'SDK .NET: si usa il compilatore C# di .NET Framework 4.x incluso in Windows (`csc.exe`, 64 bit). Il codice è quindi in **C# 5** (niente `$"..."`, `?.`, `=>` nei membri, `nameof`). L'interfaccia è in WinForms.

## File
| File | Contenuto |
|---|---|
| `CorbolCalc.cs` | avvio, impostazioni |
| `MainForm.cs` | finestra principale, griglia, menu, tasti |
| `MainForm.Page.cs`, `Page.cs`, `PageView.cs`, `PageVoice.cs` | foglio libero A4: barra degli strumenti, contenuto, disegno sulla carta millimetrata, comandi a voce |
| `PageExport.cs` | copie del foglio libero in `.xlsx`, `.ods`, `.docx` e `.odt` |
| `MainForm.Templates.cs` | logo, immagini e modelli con `{data}`, `{numero}`... |
| `MainForm.Hands.cs`, `HandsFree.cs` | voce senza mani («Corbol, ...») |
| `MainForm.Ai.cs` | pannello dell'assistente e celle `=AI` |
| `Sheet.cs`, `Formula.cs`, `Functions.cs`, `Units.cs` | foglio, formule, funzioni, unità di misura |
| `Rich.cs`, `TabStrip.cs` | testo con grassetto e corsivo, linguette delle schede |
| `FileIO.cs`, `Ods.cs`, `Docx.cs` | CSV/TSV, tabelle incollate come testo, .xlsx; .ods; .docx aperti come foglio libero |
| `AiProviders.cs`, `AiHost.cs`, `LocalAi.cs`, `AiDownloader.cs` | impostazioni e servizi dell'assistente (la finestra è `CorbolAiForm.cs`, comune a tutte le app Corbol), assistente locale |
| `CorbolAi.cs` | motore IA comune a tutte le app Corbol (**file condiviso**, va tenuto identico) |
| `CorbolLink.cs` | collegamento tra le app Corbol (**file condiviso**, va tenuto identico) |
| `Updater.cs` | aggiornamento automatico da GitHub |
| `Setup.cs` | l'installer, che contiene `CorbolCalc.exe` come risorsa |
| `Version.cs` | versione, condivisa da app e installer |
| `Lang.cs`, `lang\*.txt` | lingua dell'interfaccia e traduzioni; vedi [[Lingue e traduzioni|Lingue-e-traduzioni]] |
| `lang-check.ps1` | rigenera `lang\_template.txt` e controlla le traduzioni |
| `make-icon.ps1` | genera `corbolcalc.ico` e `icon-preview.png` |
| `build.bat`, `build-installer.bat`, `bump-version.ps1` | compilazione, installer, versione |
| `wiki\*.md`, `publish-wiki.ps1` | pagine della wiki e script che le pubblica |

I file condivisi arrivano da [CorbolPrompt](https://github.com/corbolma/CorbolPrompt) con il suo `copy-shared.ps1`: non vanno cambiati qui.

## Compilare
```bat
build.bat                    :: crea CorbolCalc.exe (con l'icona e le traduzioni incorporate)
build-installer.bat          :: crea dist\CorbolCalc-Setup-X.Y.Z.exe con la versione di Version.cs
build-installer.bat patch    :: prima aumenta la versione: 1.0.0 -> 1.0.1 (anche: minor, major, oppure X.Y.Z)
lang-check.ps1               :: aggiorna lang\_template.txt e controlla le traduzioni
```
Chiudi CorbolCalc prima di compilare, altrimenti l'exe è bloccato.

Ogni testo visibile va scritto con `L.T("italiano", "english")` (o `L.F(...)` con segnaposto `{0}`); dopo aver aggiunto o cambiato testi, lancia `lang-check.ps1`.

## Pubblicare una release
```bat
git commit -am "Versione X.Y.Z"
git tag vX.Y.Z
git push --follow-tags
gh release create vX.Y.Z dist\CorbolCalc-Setup-X.Y.Z.exe --title "CorbolCalc X.Y.Z" --notes-file note.md
```
Le note della release **devono** contenere la riga `SHA-256: ...` che `build-installer.bat` stampa alla fine (la trovi anche in `dist\CorbolCalc-Setup-X.Y.Z.sha256.txt`). Senza quella riga l'aggiornamento automatico non scarica l'installer e si limita ad aprire la pagina della release.

## Pubblicare la wiki
Le pagine sono nella cartella `wiki\` del repository. Dopo averle cambiate:
```bat
powershell -ExecutionPolicy Bypass -File publish-wiki.ps1
```
Lo script clona la wiki in una cartella temporanea, la rende uguale a `wiki\` e fa il push.
