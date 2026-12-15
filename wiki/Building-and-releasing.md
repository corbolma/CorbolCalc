[Italiano](Compilare-e-rilasciare) · **English**

# Building and releasing

No Visual Studio or .NET SDK needed: the C# compiler of .NET Framework 4.x included in Windows (`csc.exe`, 64 bit) is used. The code is therefore **C# 5** (no `$"..."`, `?.`, expression-bodied members, `nameof`). The interface is WinForms.

## Files
| File | Contents |
|---|---|
| `CorbolCalc.cs` | startup, settings |
| `MainForm.cs` | main window, grid, menus, keys |
| `MainForm.Page.cs`, `Page.cs`, `PageView.cs`, `PageVoice.cs` | free A4 page: toolbar, content, drawing on millimeter paper, voice commands |
| `PageExport.cs` | copies of the free page as `.xlsx`, `.ods`, `.docx` and `.odt` |
| `MainForm.Templates.cs` | logo, images and templates with `{data}`, `{numero}`... |
| `MainForm.Hands.cs`, `HandsFree.cs` | hands-free voice ("Corbol, ...") |
| `MainForm.Ai.cs` | assistant panel and `=AI` cells |
| `Sheet.cs`, `Formula.cs`, `Functions.cs`, `Units.cs` | sheet, formulas, functions, units |
| `Rich.cs`, `TabStrip.cs` | text with bold and italic, tab strip |
| `FileIO.cs`, `Ods.cs`, `Docx.cs` | CSV/TSV, tables pasted as text, .xlsx; .ods; .docx opened as a free page |
| `AiProviders.cs`, `AiHost.cs`, `LocalAi.cs`, `AiDownloader.cs` | assistant settings and services (the window is `CorbolAiForm.cs`, shared by all Corbol apps), local assistant |
| `CorbolAi.cs` | AI engine shared by all Corbol apps (**shared file**, keep it identical) |
| `CorbolLink.cs` | link between the Corbol apps (**shared file**, keep it identical) |
| `Updater.cs` | automatic updates from GitHub |
| `Setup.cs` | the installer, which holds `CorbolCalc.exe` as a resource |
| `Version.cs` | version, shared by app and installer |
| `Lang.cs`, `lang\*.txt` | interface language and translations; see [[Languages and translations|Languages-and-translations]] |
| `lang-check.ps1` | regenerates `lang\_template.txt` and checks the translations |
| `make-icon.ps1` | generates `corbolcalc.ico` and `icon-preview.png` |
| `build.bat`, `build-installer.bat`, `bump-version.ps1` | build, installer, version |
| `wiki\*.md`, `publish-wiki.ps1` | wiki pages and the script that publishes them |

The shared files come from [CorbolPrompt](https://github.com/corbolma/CorbolPrompt) through its `copy-shared.ps1`: do not change them here.

## Build
```bat
build.bat                    :: creates CorbolCalc.exe (with the icon and the translations embedded)
build-installer.bat          :: creates dist\CorbolCalc-Setup-X.Y.Z.exe with the version in Version.cs
build-installer.bat patch    :: first bumps the version: 1.0.0 -> 1.0.1 (also: minor, major, or X.Y.Z)
lang-check.ps1               :: updates lang\_template.txt and checks the translations
```
Close CorbolCalc before building, otherwise the exe is locked.

Every visible text is written with `L.T("italiano", "english")` (or `L.F(...)` with `{0}` placeholders); after adding or changing texts, run `lang-check.ps1`.

## Publishing a release
```bat
git commit -am "Version X.Y.Z"
git tag vX.Y.Z
git push --follow-tags
gh release create vX.Y.Z dist\CorbolCalc-Setup-X.Y.Z.exe --title "CorbolCalc X.Y.Z" --notes-file note.md
```
The release notes **must** contain the `SHA-256: ...` line that `build-installer.bat` prints at the end (also in `dist\CorbolCalc-Setup-X.Y.Z.sha256.txt`). Without it automatic updates do not download the installer and just open the release page.

## Publishing the wiki
The pages are in the `wiki\` folder of the repository. After changing them:
```bat
powershell -ExecutionPolicy Bypass -File publish-wiki.ps1
```
The script clones the wiki into a temporary folder, makes it match `wiki\` and pushes.
