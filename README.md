# Fleet audit pipeline (demo)

R scripts that audit an industrial fishing fleet from the records that vessels report to the national system. They check that each trip adds up: days at sea, sets, fuel in the tank, catch and positions. When something does not add up, the scripts say which vessel, which trip and why.

I built this for a national industrial tuna and multipurpose fleet. The real version runs on official data that is not public. With it, each audit run went from about 8 hours of manual work to 4 minutes, and the fleet is now audited three times a week. This repository runs the same scripts on a made-up fleet of 20 vessels, with 8 problems planted on purpose, so anyone can run it and check that each one is found.

Author: David Gómez Segredo

## The problem

Each trip is reported in three places that do not always agree:

- SIRENA, the national reporting system: trip dates, days, distance, fuel used, number of sets and the category of the vessel.
- The set log: one row per set, with time, position and estimated catch by species.
- The HOJA BASE, a spreadsheet kept by the fisheries office: fuel delivered, fuel in the tank when the vessel leaves and returns, and the catch landed.

On top of that, vessel owners fill in a form with engine and generator power, which decides the vessel category (I to IV). The scripts join all of this, apply a set of rules that come from field work, and produce reports for the people who make decisions.

## How it flows

```mermaid
flowchart LR
  S[SIRENA.xlsx<br>trips] --> A
  L[LANCES.xlsx<br>sets and positions] --> C
  H[HP TOTALES.xlsx<br>owner form] --> P
  B[entrada/hoja_base_kg.csv<br>fuel and landings] --> A
  subgraph correr.bat
    P[hp_totales.R<br>category by total power] --> A[auditoria_PA.R<br>audit]
    A --> C[limpiar_lances.R<br>clean positions, zone of each trip]
  end
  C --> F[fichas.bat<br>one report per vessel]
  C --> T[patron.bat<br>fleet pattern and checks]
  B --> G[faenando.bat<br>who is fishing now, AIS]
  GFW[(Global Fishing Watch)] --> G
```

## The four buttons

On Windows each step is a double click on a `.bat` file. On other systems run the same R scripts with `Rscript`.

| Button | What it runs | What it produces |
|---|---|---|
| `correr.bat` | `hp_totales.R`, `auditoria_PA.R`, `limpiar_lances.R` | Audit workbook, list of data missing in SIRENA, Word diagnosis, HTML dashboard, power and category check, sets to fix |
| `fichas.bat` | `fichas_buques.R` | One Word report per vessel (asks for names, a fleet or all), with a summary workbook |
| `patron.bat` | `patron_flota.R` | Fleet pattern by fleet and zone, five verification tests, vessels to review, executive summary |
| `faenando.bat` | `faenando_gfw.R` | Which vessels show fishing events in AIS in the last days, a map, and vessels that should be at sea but are not seen |

Two helpers: `arte_gfw.bat` looks up the gear that Global Fishing Watch assigns to one vessel, and `guardar_token_gfw.bat` saves your own Global Fishing Watch token.

## Rules that come from experience

These are the parts I care most about, because they come from knowing how the fleet works and not from the data alone.

- Category comes from total power (main engines plus generators, kW × 1.341), not from engine power alone. When the owner form gives a value, it wins over the category in SIRENA.
- A trip with at least one usable set in the Caribbean and one in the Atlantic is "Mixed". Averaging the positions put those trips in the sea off Trinidad, which was wrong.
- Vessels in port keep burning fuel in their generators. Before calling fuel missing, the pattern report discounts 100 L for each day in port.
- The catch written per set is the captain's estimate. A gap between the sum of the sets and the landed catch is normal and is not an alert.
- Positions are read in any format captains write them (degrees, minutes, seconds, decimals, swapped hemisphere, latitude and longitude swapped). Only what cannot be fixed goes to the "to review" list.

## The eight planted cases

Run the four buttons and look for each case in the file listed.

| # | Case | Vessel and trip | Where it shows up |
|---|---|---|---|
| 1 | SIRENA has the wrong category: total power gives II, SIRENA says III | DEMO MARLIN | `salida/hp/HP_totales_*.xlsx`, sheet Buques, column Resultado. Also sheet Revision of the audit workbook |
| 2 | Same, total power gives III, SIRENA says IV | DEMO CORVINA | Same files as case 1 |
| 3 | 7,140 L missing from the tank, 6,340 L after discounting 8 days in port | DEMO DORADO, trip of 14/06/2026 | `salida/patron/Patron_flota_respaldo_*.xlsx`, sheet Buques a revisar (group 1) and sheet Faenas. Also the vessel report |
| 4 | 2,600 L missing from the tank, but the vessel spent 31 days in port | DEMO PETO, trip of 14/09/2026 | Sheet Faenas of the pattern workbook: difference −2,600, unexplained 0, no failed test |
| 5 | Mixed trip, Atlantic and Caribbean | DEMO ESPADA, trip of 04/10/2026 | `entrada/zonas_faena.csv` (zone Mixta) and the vessel report |
| 6 | Catch in the sets is 14 % below the landing (4,447 kg vs 5,170 kg) | DEMO RABIL, trip of 10/09/2026 | Nowhere as an alert, which is the expected result |
| 7 | Multipurpose vessel that received 6,000 L of fuel and never left port in the year | DEMO SARDINA | `fichas/<date>/Resumen_fichas_*.xlsx`, sheet Suministro sin faena. `faenando.bat` also lists it as "should be at sea" |
| 8 | One set with its position on land | DEMO PARGO, set of 09/05/2026 (trip of 07/05/2026) | `salida/lances/Lances_para_revisar_*.xlsx` |

Apart from these cases, the made-up fleet works well: each vessel keeps a steady fuel use per day, yield, speed and trip length, so the vessel reports of the other vessels come out with no alerts. Only DEMO DORADO and DEMO PETO get one alert each (the tank, cases 3 and 4).

The pattern report sets its limit at the 90th percentile of each fleet and zone, so about one trip in ten is always above it. In the demo those trips all belong to the two vessels with the largest engines of their fleets, DEMO ALBACORA (LL, category I) and DEMO BAGRE (PO, category II), which burn about 12 % more per day than the rest. They show up in group 3 ("over the limit in two or more trips"). This comes from the rule itself and is not one of the planted cases. With enough trips per category, a result like this is the reason to set limits by category.

All the made-up vessels fish in the Caribbean. The Atlantic only appears in the mixed trip of case 5, so the pattern has one group per fleet.

Like the real system, the made-up SIRENA is also incomplete: one landing in the HOJA BASE has no trip in SIRENA, and three trips lack fuel or the number of sets. They appear in `salida/Faltantes_Sirena_*.xlsx`.

Case 4 shows a difference between two reports. The vessel report compares the tank as declared and flags the 2,600 L. The pattern report applies the port rule and clears it. Both are kept on purpose: the first says what the record says, the second says whether it matters.

## What is made up

Everything in the data. Vessel names start with DEMO, registrations are DEMO-PE-0001 to DEMO-PE-0020, owners are "Armador demo 01" and so on, MMSI numbers start with 999 (not a valid country code), and all trips, catches, fuel and positions are generated by `generar_datos_demo.R` with a fixed seed. Targets in `entrada/metas.csv` are invented too.

Without a `.gfw_token` file, `faenando.bat` and `arte_gfw.bat` run in demo mode: `gfw_demo.R` answers like the Global Fishing Watch API v3, using `demo_data/gfw/buques_gfw_demo.csv`. The dates of those events are counted back from the day you run it, so the "fishing now" window always has data. With your own token (free at globalfishingwatch.org, saved with `guardar_token_gfw.bat`) the scripts query the real API.

The rules, thresholds, ports and zones are the ones used with the real data.

## How to run it

You need R 4.2 or newer. The scripts install the packages they miss the first time (readxl, dplyr, openxlsx, officer, flextable, ggplot2, scales, base64enc, maps, mapdata, httr, jsonlite). marmap is optional: if it is installed, `limpiar_lances.R` downloads the NOAA bathymetry once to check positions against the coast.

Windows:

1. Download or clone the repository.
2. Double click `correr.bat`. The first time it creates the made-up data, then runs the audit.
3. Double click `fichas.bat` and press Enter for all vessels.
4. Double click `patron.bat`.
5. Double click `faenando.bat` and press Enter.

Other systems:

```sh
Rscript generar_datos_demo.R
Rscript hp_totales.R
Rscript auditoria_PA.R
Rscript limpiar_lances.R
Rscript fichas_buques.R ""
Rscript patron_flota.R
Rscript faenando_gfw.R 5
```

To start again from zero, delete `SIRENA.xlsx` and run `correr.bat`.

## Files

```
correr.bat, fichas.bat, patron.bat, faenando.bat   the four buttons
arte_gfw.bat, guardar_token_gfw.bat                 helpers
generar_datos_demo.R      made-up fleet and data
hp_totales.R              total power and category
auditoria_PA.R            audit (calls reportes.R for the Word and HTML)
limpiar_lances.R          positions, sets on land, zone of each trip
fichas_buques.R           report per vessel
patron_flota.R            fleet pattern and verification tests
faenando_gfw.R            AIS activity in the last days
arte_gfw.R                gear in Global Fishing Watch
gfw_demo.R                simulated Global Fishing Watch answers
combustible_por_milla.R   fuel per nautical mile (optional, run by hand)
demo_data/gfw/            made-up vessels for the simulated API
```

The reports and messages are in Spanish, because the people who use them work in Spanish.

## Real version

The real pipeline reads SIRENA downloads, the set log, the owner form and the HOJA BASE from Google Sheets, all with official fisheries data. None of that data, nor any vessel name, registration, token or account, is in this repository.

## License

Code released under the MIT License (see LICENSE).
