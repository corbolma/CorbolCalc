[Italiano](Foglio-libero-A4) · **English**

# Free A4 page

The free page is an **A4 page of millimeter paper** where texts, tables, logo and images go anywhere: good for quotes, invoices, price lists, forms.

Open it from the **+** of the tabs (*Free A4 page*) or with `Ctrl+Shift+N`; started without a file, CorbolCalc opens an empty free page.

## Positions
- The page is divided into **1 cm squares** with letters and numbers, like the AI Grid of CorbolImg: `B3`.
- `B3-E5` points to the millimeter inside the square.
- Typing a position in the box to the left of the formula bar moves the chosen item there.

## Mouse and keyboard
- Dragging moves in **5 mm** steps (with `Alt`, 1 mm).
- Arrows: 1 mm; with `Shift`: 1 cm.
- **Double-click**: writes a new text, edits a text or opens a table.
- `Ctrl`+wheel: zoom.
- **Size**: the chosen item has a small square on the right for the width; text boxes also have one at the bottom for the height and one in the corner for both. If the text does not fit, the box grows. For exact sizes: right-click > *Size…* (or *Format > Row and column size…*); *As wide/tall as the text* makes them automatic again. By voice: *«titolo largo 8 centimetri»* (title 8 cm wide), *«titolo alto 4 centimetri»* (title 4 cm tall).
- **Alignment guides**: when dragging or resizing an item, its edges and center snap to those of the others and to the center of the page, with a dashed pink line. With `Alt` there are no guides.

## Texts and tables
- **Tables** have the same formulas, units and formats as the grid tabs.
- A text can show the value of a cell: `To pay: {Bill!D4}`.
- **Linked tables**: a formula uses the cells of another table by its name: `=Materials!D8 + Labor!D5`, `=SUM(Materials!B2:B9)`. Names with odd characters go between apostrophes: `'Extra-costs'!B2`. If a table is renamed or rows are inserted, formulas update; a name that does not exist gives `#REF!`.
- **Font and size**: the two boxes in the page bar apply to the chosen item; with no item chosen the font changes on the whole page and stays for what you add later.
- **Bold and italic on a word**: double-click the text, select the words, then `Ctrl+B` or `Ctrl+I` (or the *B* and *I* buttons). When not typing they apply to the whole item.

## By voice
**Voice commands** uses Windows dictation. The commands are in Italian:
- *«scrivi Preventivo in B3»* (write Quote in B3), *«tabella 5 righe e 3 colonne in B8»* (table of 5 rows and 3 columns in B8)
- *«sposta la tabella 2 centimetri a destra»* (move the table 2 centimeters right), *«metti il totale sotto la tabella»*, *«sposta il titolo in alto al centro»*
- *«titolo in grassetto»* (title in bold), *«titolo in Georgia»*, *«tutto in Verdana»*, *«titolo a 24 punti»*
- *«mostra i font»* opens the numbered list, *«cambia con il font numero 73»* picks one (also in the grid tabs)
- *«annulla»* (undo)

These commands do not need the assistant; other requests (*"make me a quote for 3 windows"*) are carried out by the assistant, if it is on.

**Hands-free**: the microphone listens for the word **"Corbol"**: *«Corbol, centra il titolo»*, *«Corbol, annulla»*. For a free sentence say "Corbol", wait for the sound and speak. *«Corbol, basta»* turns the microphone off; it never turns on by itself. Short commands are recognized by the PC; free sentences go through Windows dictation, which may use the internet.

## Logo and images
- **+ Logo**: chosen the first time, then it stays for every page. **+ Image**: any image. They can also be dragged onto the page or pasted with `Ctrl+V`.
- By voice: *«metti il logo in alto a destra»*, *«logo largo 4 centimetri»*, *«cambia il logo»*.
- Images are kept inside the file.

## Templates
*File > Templates*: save a page as a template and then open it from the **+** or by voice (*«nuovo preventivo»*, *«salva come modello Fattura»*).

In the template's texts and cells:
| Placeholder | Becomes |
|---|---|
| `{data}` | today's date |
| `{data+30}` | the date in 30 days |
| `{anno}` | the year |
| `{numero}` | the progressive number: restarts from 1 every year and is used up by saving, printing or making the PDF |

*Create a sample quote* gives a starting point. Templates are in `%APPDATA%\CorbolCalc\modelli`.

## Several pages
- **+ Page** adds one; "page 1 of 2" appears at the bottom. Remove it with a right-click on the page.
- A long table **continues by itself** on the next page, with the header repeated, and what was below moves down.
- Texts and images can be **repeated on every page** (right-click), for example the logo; `{pagina}` and `{pagine}` in a text give the page numbers.
- By voice: *«aggiungi una pagina»*, *«vai a pagina 2»*, *«sposta la tabella a pagina 2»*, *«elimina pagina 3»*, *«ripeti il logo su tutte le pagine»*.

## Print, PDF and files
- **Print** and **PDF** (with the Windows *Microsoft Print to PDF* printer). The millimeter paper is not printed.
- The page is saved as `.corbolcalc`, the only format CorbolCalc reopens as a free page.
- *File > Save as* also saves a copy as `.xlsx` or `.ods` (cells with formulas) and as `.docx` or `.odt` (texts and tables in the same place, values instead of formulas).
- A **Word** document (`.docx`) opened with *File > Open* or dragged becomes a free page: see [[Files and formats|Files-and-formats]].
