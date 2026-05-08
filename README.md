# guns-homicide

Bar charts of civilian firearm holdings and intentional-homicide victim counts by country.

## Sources used

| Metric | Publisher | File parsed | Field / filter |
|---|---|---|---|
| Civilian firearms (count, 2017) | Small Arms Survey, 2018 briefing-paper *Annexe (REV1)* | [`SAS-BP-Civilian-held-firearms-annexe-REV1.pdf`](https://www.smallarmssurvey.org/sites/default/files/SAS-BP-Civilian-held-firearms-annexe-REV1.pdf) (in this repo) | column *Estimate of firearms in civilian possession* |
| Civilian firearms per 100 persons (2017) | Small Arms Survey, same source | same PDF | column *Estimate of civilian firearms per 100 persons* |
| Population (2017) | Small Arms Survey, same source | same PDF | column *Population 2017* |
| Intentional homicide victims (count) | UNODC dataUNODC | [`2025-11/data_cts_intentional_homicide.xlsx`](https://data.unodc.org/sites/dataportal.unodc.org/files/2025-11/data_cts_intentional_homicide.xlsx) saved locally as `homicide_2025-11.xlsx` | sheet `data_cts_intentional_homicide`; indicator = *Victims of intentional homicide*; dimension / sex / age = Total; unit = Counts; latest reported year per country |
| Homicides per 100,000 persons | computed | — | `homicides ÷ (2017 population ÷ 100,000)`; numerator and denominator can be from different years (latest reported homicide year, 2017 population), so this is an approximation |

### Note on the UNODC homicide file

The UNODC report page <https://data.unodc.org/datareport/hom-victim> currently links to a release at `…/files/2026-04/data_cts_intentional_homicide.xlsx`. That file is **corrupted on UNODC's server**: it has no zip / OLE / XML signature, Shannon entropy ≈ 8.0 bits/byte (essentially uniform random), and is rejected by both `openpyxl` and LibreOffice. The bytes are byte-identical across fresh downloads with different headers, so the breakage is on UNODC's end, not transport.

The **previous release** (2025-11) on the same UNODC server is a valid xlsx, byte-clean, and contains the same dataset (sheets `data_cts_intentional_homicide` and `data_cts_homicide_reg_estimates`). That is the file this project parses.

UNODC data-stewards contact: `unodc-dass@un.org` (listed in cell A1 of the working file).

## Layout

```
extract.py                                     # build script (PDF + xlsx -> data.json + index.html)
index.template.html                            # HTML template with __DATA_JSON__ placeholder
index.html                                     # built page (JSON inlined; open directly in a browser)
data.json                                      # extracted dataset
SAS-BP-Civilian-held-firearms-annexe-REV1.pdf  # firearms source (gitignored; see Build)
homicide_2025-11.xlsx                          # homicide source (gitignored; see Build)
venv/                                          # Python virtualenv (gitignored)
```

## Just want to look at the charts?

`index.html` has the data inlined — open it directly in a browser, no build or server needed.

## Build

The two source files (firearms PDF, homicide xlsx) are not redistributed in this repo. Fetch them from their original publishers, then build:

```sh
# 1. fetch source data
curl -L -o SAS-BP-Civilian-held-firearms-annexe-REV1.pdf \
  "https://www.smallarmssurvey.org/sites/default/files/SAS-BP-Civilian-held-firearms-annexe-REV1.pdf"
curl -L -o homicide_2025-11.xlsx \
  "https://data.unodc.org/sites/dataportal.unodc.org/files/2025-11/data_cts_intentional_homicide.xlsx"

# 2. install deps and run
python3 -m venv venv
source venv/bin/activate
pip install pdfplumber openpyxl
python3 extract.py
```

This (re)generates `data.json` and `index.html`.
