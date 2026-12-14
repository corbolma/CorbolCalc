[Italiano](Installazione) · **English**

# Installation

## Install
1. Download `CorbolCalc-Setup-X.Y.Z.exe` from the [Releases](https://github.com/corbolma/CorbolCalc/releases/latest) page.
2. Run it. If *Windows protected your PC* appears, click **More info** → **Run anyway** (the installer is not signed with a paid certificate).
3. Choose the options and click **Install**:
   - **Offer CorbolCalc to open** `.csv`, `.tsv`, `.xlsx`, `.ods` and `.corbolcalc` sheets (in *Open with* and in *Default apps*)
   - **Create a desktop shortcut**
   - **Launch CorbolCalc when finished**

CorbolCalc installs **for your user only**, without administrator rights, in `%LOCALAPPDATA%\Programs\CorbolCalc`, with a Start menu shortcut and an entry in *Settings → Apps*.

To always open `.csv` files with CorbolCalc: right-click a `.csv` file → *Open with* → *Choose another app* → CorbolCalc → *Always*.

## Update
Automatic updates are **on by default** (turn them off from *? > Update automatically*):
- once a day CorbolCalc checks GitHub for a new version;
- if there is one, it downloads the installer and verifies it with the **SHA-256** published in the release;
- **Update ready: CorbolCalc X.Y.Z** appears on the menu bar, to install it now; otherwise it installs by itself, silently, **when you close CorbolCalc**;
- the installer never force-closes CorbolCalc: if sheets were changed, CorbolCalc first asks whether to save them.

*? > Check for updates* checks right away. A copy of CorbolCalc that is not installed (run from another folder) just tells you.

You can also download the new installer and run it: it recognizes the installed version and updates it.

## Uninstall
*Settings → Apps → Installed apps → CorbolCalc*. It asks whether to delete the data too (settings, `=AI` cell answers, assistant files); by default it keeps them. **Your sheets are not touched.**

## Silent install (for IT)
```bat
CorbolCalc-Setup-X.Y.Z.exe /silent
CorbolCalc-Setup-X.Y.Z.exe /silent /force          :: allows going back to an older version
"%LOCALAPPDATA%\Programs\CorbolCalc\Uninstall.exe" /uninstall /silent
"%LOCALAPPDATA%\Programs\CorbolCalc\Uninstall.exe" /uninstall /silent /purge   :: also deletes settings and assistant data
```

## Where the files are
| What | Where |
|---|---|
| Program | `%LOCALAPPDATA%\Programs\CorbolCalc` |
| Settings | `%APPDATA%\CorbolCalc\settings.txt` |
| Free page templates | `%APPDATA%\CorbolCalc\modelli` |
| `=AI` cell answers | `%LOCALAPPDATA%\CorbolCalc\ai-cells.txt` |
| Local assistant | `%LOCALAPPDATA%\CorbolCalc\ai\` (or the files already downloaded by the other Corbol apps) |
| Assistant settings shared by the Corbol apps | `%APPDATA%\Corbol\ai.txt` (keys encrypted with Windows DPAPI) |
