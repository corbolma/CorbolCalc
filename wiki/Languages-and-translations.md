[Italiano](Lingue-e-traduzioni) · **English**

# Languages and translations

## Switching language
Menu *? > Lingua / Language*: **Automatic** (follows the Windows language), **Italiano**, **English** and the other available languages. The language changes **at once**, without restarting. The installer also uses the language chosen in the app (or the Windows one).

Function names work in English and Italian whatever the language: `=SUM(A1:A3)` and `=SOMMA(A1:A3)` always work.

## Adding a language
English and Italian are in the code; the other languages are text files in the `lang` folder of the [repository](https://github.com/corbolma/CorbolCalc/tree/main/lang), embedded into the exe and the installer at build time. No programming needed.

1. Copy `lang\_template.txt` to `lang\<code>.txt`, with the Windows language code: `de.txt`, `fr.txt`, `es.txt`, `pt-BR.txt`...
2. On the first line write the language name in the language itself: `language = Deutsch`
3. Write each translation after ` = `:
   ```
   New sheet = Neues Blatt
   {0} cells = {0} Zellen
   ```
4. Run `powershell -ExecutionPolicy Bypass -File lang-check.ps1` to see what is missing, then `build.bat` and try it.

Rules:
- the text on the left (English) is the key: do not change it
- keep placeholders `{0}`, `{1}` and line breaks written as `\n`
- an empty or missing line stays in English
- lines starting with `#` are comments; save as UTF-8

Translations are welcome as *pull requests*. Details are in [lang/README.md](https://github.com/corbolma/CorbolCalc/blob/main/lang/README.md).

## Keeping translations up to date
When texts change in the code, `lang-check.ps1` regenerates `_template.txt` and lists, for each language, the **missing** texts, the **obsolete** ones and wrong **placeholders**.
