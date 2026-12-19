[Italiano](File-e-formati) · **English**

# Files and formats

| Format | Opens | Saves |
|---|---|---|
| `.corbolcalc` | yes | yes: CorbolCalc's own format, also for the free page |
| `.xlsx` (Excel) | yes | yes |
| `.ods` (LibreOffice Calc) | yes | yes |
| `.csv`, `.tsv` | yes | yes, values only |
| `.docx` (Word) | yes, as a free page | yes, copy of the free page |
| `.odt` (LibreOffice Writer) | no | yes, copy of the free page |

Saving first writes a temporary file and then replaces the original.

## Excel (.xlsx)
- Values, formulas (including Excel's shared formulas), number formats, colors (including Excel theme colors), bold, italic, borders, alignment, merged cells, column widths and row heights.
- The active sheet opens, or the first one with data. If the file has more than one, it is saved under another name, so the others are not lost.
- Formulas with functions CorbolCalc does not know (for example `XLOOKUP`) show the value calculated by Excel.
- `=AI(...)` cells are saved as values.
- Numbers with a unit stay numbers, with the unit in the format (see [[Units]]).

## LibreOffice (.ods)
Reading and saving of values, formulas (converted from OpenFormula syntax, for example `of:=SUM([.A1:.A3])`), number formats, dates, colors, bold, italic, borders, alignment, merged cells, column widths and row heights. As with .xlsx the active sheet opens; formulas pointing to other sheets keep the value saved in the file.

## CSV and TSV
Separator (`;` `,` tab) and encoding (UTF-8, UTF-16, ANSI) are detected automatically. CSV saves values only: if the sheet has formulas, CorbolCalc suggests .xlsx.

## Word (.docx)
A `.docx` opened from *File > Open* or dragged becomes a [[free page|Free-A4-page]] with texts, tables and images to move around; the original is not touched. Bold and italic on single words are kept (not in table cells); font, color and size are one per text.

From the free page, *File > Save as* creates a `.docx` or `.odt` copy with texts and tables in the same place and values instead of formulas.

## With the other Corbol apps
CorbolCalc answers the commands of the link shared by the Corbol apps (`CorbolLink.cs`):

| Command | What it does |
|---|---|
| `open <file>` | opens `.csv`, `.tsv`, `.xlsx`, `.ods` files in new tabs |
| `text <title> <table>` | opens a new sheet with a CSV, TSV or Markdown table; cells starting with `=` are formulas |
| `get` | returns the active sheet as CSV |

This way [CorbolPrompt](https://github.com/corbolma/CorbolPrompt) and the assistants of the other apps can send it tables directly.
