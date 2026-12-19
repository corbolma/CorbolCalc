[Italiano](Guida-utente) · **English**

# User guide

## Cells and formulas
- Excel-style references: `A1`, `$A$1`, `A1:B9`, `C:C`.
- Operators: `+ - * / ^ & = <> < > <= >= %`.
- Arguments separated by `,` or `;`. With `;`, and outside parentheses, decimals may use a comma: `=B2*0,22`.
- **Numbers as you type them**: `12.5`, `1,234.56`, `22%`, `€ 10`; dates (`12/06/2026`) become real dates.
- With a unit, calculations keep the unit too: see [[Units]].
- A table on a [[free page|Free-A4-page]] can use the cells of another one by its name: `=Materials!D8 + Labor!D5`.

## Functions
With the English or Italian name. The most used:

| English | Italian | What it does |
|---|---|---|
| `SUM` | `SOMMA` | sum |
| `AVERAGE` | `MEDIA` | average |
| `MIN`, `MAX` | `MIN`, `MAX` | minimum and maximum |
| `COUNT`, `COUNTA` | `CONTA.NUMERI`, `CONTA.VALORI` | count numbers or non-empty cells |
| `IF`, `IFERROR` | `SE`, `SE.ERRORE` | conditions |
| `ROUND` | `ARROTONDA` | round |
| `SUMIF`, `COUNTIF` | `SOMMA.SE`, `CONTA.SE` | sum or count with a condition |
| `VLOOKUP` | `CERCA.VERT` | look up in a table |
| `CONCATENATE`, `CONCAT` | `CONCATENA` | join texts |
| `LEFT`, `RIGHT`, `MID`, `LEN` | `SINISTRA`, `DESTRA`, `STRINGA.ESTRAI`, `LUNGHEZZA` | parts of text |
| `UPPER`, `LOWER`, `TRIM` | `MAIUSC`, `MINUSC`, `ANNULLA.SPAZI` | upper case, lower case, spaces |
| `TEXT` | `TESTO` | number as formatted text |
| `TODAY`, `DATE`, `YEAR`, `MONTH`, `DAY` | `OGGI`, `DATA`, `ANNO`, `MESE`, `GIORNO` | dates |

The full list, with the exact names, is in *? > Available functions*. For text work a formula cannot do there is `=AI(...)`: see [[AI assistant|AI-assistant]].

## Formats and look
- **Formats**: number, integer, currency, percentage, date, more/fewer decimals.
- **Cell look** (*Format* menu): fill and text color, bold (`Ctrl+B`) and italic (`Ctrl+I`), font and size (boxes to the right of the formula bar), thin or thick borders, left, center or right alignment.
- **Width and height**: drag the edge of the column letters or row numbers; double-click the edge to fit. *Format > Row and column size…* lets you type the sizes in millimeters for all chosen columns and rows, or set them back to automatic. They are saved in xlsx and ods files.
- **Merged cells**: *Merge and center*, *Merge cells*, *Unmerge cells*.
- Copy, paste and fill carry the look and the merged cells along.

## Editing
| Key | What it does |
|---|---|
| `Ctrl+Z` / `Ctrl+Y` | undo / redo |
| `Ctrl+C` / `Ctrl+V` | copy and paste, also to and from Excel (tab-separated text) |
| `Ctrl+D` / `Ctrl+R` | fill down / right, with references moving along |
| `Ctrl+B` / `Ctrl+I` | bold / italic |
| `F1` | opens and closes the assistant panel |
| `Ctrl+K` | puts the cursor in the question to the assistant |

- **Insert/delete rows and columns**: formulas are fixed by themselves.
- **Sort** by the active column: the header stays on top.
- **Status bar**: sum, average and count of the selection.

## Tabs
Several sheets open together, each in its tab.
- The **+** of the tabs opens a new tab and asks for *Standard tab* (the grid) or *Free A4 page*.
- `Ctrl+N` or *File > New page*: new sheet; `Ctrl+Shift+N`: free A4 page.
- `Ctrl+W` or the middle mouse button on the tab: closes it.

Started without a file, CorbolCalc opens an empty free page.
