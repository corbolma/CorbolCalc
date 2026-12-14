[Italiano](Unita-di-misura) · **English**

# Units

In CorbolCalc a number can have its own **unit**, and formulas compute the units too.

## Typing a number with a unit
Type the unit after the number (currencies also before): `12 kg`, `3.50 €/kg`, `90 km/h`, `2 h`, `1.5 l`, `3 kWh`, `10 pz`, `€ 12`.

## Calculations
| Formula | Result |
|---|---|
| `=A1*B1` with 12 kg and 3.50 €/kg | `42.00 €` |
| `1 kg + 500 g` | `1.5 kg` |
| `120 km / 2 h` | `60 km/h` |
| `2 kW × 3 h` | `6 kWh` |
| `12 kg + 3` | `15 kg` (a number without a unit adapts) |
| kilograms plus euros | `#UNIT!` instead of a meaningless number |

Units can also be typed inside the formula: `=A1*25 €/h`.

`SUM`, `AVERAGE`, `MIN`, `MAX`, `ROUND`, `SUMIF` and the status bar keep the units.

## Unit functions
| Function | What it does |
|---|---|
| `=CONVERT(A1, "g")` | changes unit (`CONVERTI` in Italian) |
| `=UNIT(A1)` | the unit as text (`UNITÀ`) |
| `=VALUE(A1)` | the number without its unit (`VALORE`) |

## Known units
| Quantity | Units |
|---|---|
| weight | mg, g, hg, kg, q, t |
| length | mm, cm, dm, m, km |
| area | mq, m², ha |
| volume | ml, cl, dl, l, hl, mc, m³ |
| time | s, min, h, gg, sett |
| energy and power | J, kJ, cal, kcal, Wh, kWh, MWh, W, kW, MW, CV |
| currencies | €, $, £ (not converted into each other) |
| pieces | pz |
| data | B, kB, KB, MB, GB, TB |
| temperature | °C |

## In .xlsx and .ods files
A number with a unit stays a **number**, with the unit in the number format: Excel and LibreOffice show "12 kg" and calculate with it, but do not convert g to kg. See [[Files and formats|Files-and-formats]].
