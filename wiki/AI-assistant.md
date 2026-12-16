[Italiano](Assistente-IA) · **English**

# AI assistant

The assistant is **off** until you turn it on in *Assistant > Assistant settings*.

## The panel
The panel sits **to the right of the sheet**, like in the other Corbol apps: `F1` or *Ask the assistant* on the menu bar opens and closes it, `Ctrl+K` puts the cursor in the question.

It is a **conversation**, so you can go on (*"and now as a percentage"*). Examples:
- *"add a VAT 22% column"*
- *"sort by amount"*
- *"fill with sample data"*
- *"explain this formula"*
- *"make the header bold on a yellow background"*

The assistant reads the sheet and answers with the changes to make, including colors, bold, italic, borders, alignment and merged cells. They are all undone together with **a single `Ctrl+Z`**.

On the [[free A4 page|Free-A4-page]] the assistant also carries out the voice requests that the short commands do not understand, such as *"make me a quote for 3 windows"*.

## The `=AI` function
`=AI("instruction", A2)` (also `=IA(...)`) in cells is for text work a formula cannot do: translating, classifying, extracting.

- Until the answer arrives the cell shows `…`.
- Answers are saved in `%LOCALAPPDATA%\CorbolCalc\ai-cells.txt`, so reopening the file does not ask again.
- *Assistant > Recalculate the selected =AI cells* asks again.
- In `.xlsx` files `=AI(...)` cells are saved as values.

## Services
| Service | What you need |
|---|---|
| **Local assistant** | no account or key, data never leaves the PC; model and llama.cpp are downloaded once. If another Corbol app already downloaded them, CorbolCalc reuses them |
| **Claude** | an Anthropic API key |
| **Claude Code** | [Claude Code](https://claude.com/claude-code) installed and linked to your Claude subscription: no key |
| **OpenAI-compatible** | address, key and model: OpenAI, Mistral, Groq, OpenRouter, Ollama, LM Studio... |

**Web search** (Claude Code only, if you allow it in the settings): to answer, the assistant can search and read websites; every search shows in the conversation and a green dot next to *Ask the assistant* reminds you it is on.

## Personal data and shared settings
Towards online services (Claude, Claude Code, OpenAI, Mistral...) the PC and user name, emails, phone numbers, IBANs, tax codes and keys leave as **placeholders** and come back real only on this PC.

With **Same settings in all Corbol apps** service, keys, models and personal data are shared with the other apps (`%APPDATA%\Corbol\ai.txt`, keys encrypted); they can also be chosen from **CorbolSuite**, **AI assistant** button.

## What is sent
With the local assistant nothing leaves the PC. With an online service the content of the sheet and your requests are sent. The first time you use an online service CorbolCalc asks for confirmation before sending the sheet.

CorbolCalc collects no data: without the assistant it only goes online to check GitHub for updates.

## Memory (all Corbol apps)
*Since 0.15.1.* In the assistant settings the box **Remember the answers and reuse them without asking the AI again** turns the memory on or off. There is one switch for all the apps and services, and it is on at first.

For now only **CorbolPrompt**'s Lisp tab uses it, with `(know "question")`: CorbolCalc neither saves nor reuses answers. The answers stay on this PC, in readable files (`%LOCALAPPDATA%\Corbol\brain`); recognized passwords and keys are not saved. Turning it off deletes nothing. See [the memory](https://github.com/corbolma/CorbolPrompt/wiki/Lisp-guide#the-memory) in CorbolPrompt's wiki.
