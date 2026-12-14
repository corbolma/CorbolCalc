**Italiano** · [English](Units)

# Unità di misura

In CorbolCalc un numero può avere la sua **unità di misura**, e le formule calcolano anche le unità.

## Scrivere un numero con l'unità
Scrivi l'unità dopo il numero (le valute anche prima): `12 kg`, `3,50 €/kg`, `90 km/h`, `2 h`, `1,5 l`, `3 kWh`, `10 pz`, `€ 12`.

## I conti
| Formula | Risultato |
|---|---|
| `=A1*B1` con 12 kg e 3,50 €/kg | `42,00 €` |
| `1 kg + 500 g` | `1,5 kg` |
| `120 km / 2 h` | `60 km/h` |
| `2 kW × 3 h` | `6 kWh` |
| `12 kg + 3` | `15 kg` (un numero senza unità si adatta) |
| chili più euro | `#UNIT!` invece di un numero senza senso |

L'unità si può scrivere anche dentro la formula: `=A1*25 €/h`.

`SOMMA`, `MEDIA`, `MIN`, `MAX`, `ARROTONDA`, `SOMMA.SE` e la barra di stato tengono le unità.

## Funzioni per le unità
| Funzione | Cosa fa |
|---|---|
| `=CONVERTI(A1; "g")` | cambia unità (`CONVERT` in inglese) |
| `=UNITÀ(A1)` | l'unità come testo (`UNIT`) |
| `=VALORE(A1)` | il numero senza unità (`VALUE`) |

## Unità conosciute
| Grandezza | Unità |
|---|---|
| peso | mg, g, hg, kg, q, t |
| lunghezza | mm, cm, dm, m, km |
| superficie | mq, m², ha |
| volume | ml, cl, dl, l, hl, mc, m³ |
| tempo | s, min, h, gg, sett |
| energia e potenza | J, kJ, cal, kcal, Wh, kWh, MWh, W, kW, MW, CV |
| valute | €, $, £ (non si convertono tra loro) |
| pezzi | pz |
| dati | B, kB, KB, MB, GB, TB |
| temperatura | °C |

## Nei file .xlsx e .ods
Un numero con l'unità resta un **numero**, con l'unità nel formato: Excel e LibreOffice mostrano «12 kg» e ci fanno i conti, ma non convertono g in kg. Vedi [[File e formati|File-e-formati]].
