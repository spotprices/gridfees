# gridfee-store

Austrian grid fees (Systemnutzungsentgelte) from the SNE-V, served as a static JSON API via GitHub Pages.

## Source

The Excel file is downloaded from E-Control:
https://www.e-control.at/industrie/strom/strompreis/systemnutzungsentgelte

The file is called "Entgelte SNE-V" (xlsx) and is stored in `source/Entgelte_SNE-V.xlsx`.

## How to add a new amendment (Novelle)

1. Download the latest "Entgelte SNE-V" Excel from the URL above
2. Replace `source/Entgelte_SNE-V.xlsx` with the new file
3. In `scripts/build.py`:
   - Add the new sheet name to `SHEET_MAP` (watch for typos in sheet names - e.g. "Noivelle 2021")
   - Add the validity period to `PERIODS` and set the previous amendment's `valid_to`
   - Update `LATEST_KEY` to the new year
4. Run `python3 scripts/build.py` (requires `pip install openpyxl`)
5. Verify the output in `docs/`
6. Commit and push — GitHub Actions deploys automatically

## Build

```bash
pip install openpyxl
python3 scripts/build.py
```

Reads `source/Entgelte_SNE-V.xlsx`, writes all JSON files into `docs/`.

## Data structure

Each Excel sheet is one amendment (Novelle). The structure per sheet:

- **Netzebene 1** (row ~12): 3 regions (AT, Tirol, Vorarlberg) with Nettokomponente (LP + AP), Bruttokomponente, Netzverlustentgelt
- **Netzebene 2** (row ~19): 3 regions, Tirol/Vorarlberg have note "sind in den Tarifen der Ebene 3 enthalten"
- **Netzebene 3-6**: 9-20 regions per Bundesland/Netzbetreiber, with LP + AP + Netzverlustentgelt
- **Netzebene 7 gemessen**: Metered customers — LP, AP, SNAP (Sommer-Nieder-Arbeitspreis)
- **Netzebene 7 nicht gemessen**: Non-metered — LP, AP, SNAP, plus Doppeltarif variants for some regions
- **Netzebene 7 unterbrechbar**: Interruptible supply — LP=0, AP, SNAP
- **Netzverlustentgelt Einspeiser**: Feed-in network loss fee (single value, all network levels)

### Tariff period abbreviations

**Seasonal tariff periods (Novelle 2015-2025):**
- **SHT** = Sommer-Hochtarifzeit (summer peak, Apr-Sep)
- **SNT** = Sommer-Niedertarifzeit (summer off-peak, Apr-Sep)
- **WHT** = Winter-Hochtarifzeit (winter peak, Oct-Mar)
- **WNT** = Winter-Niedertarifzeit (winter off-peak, Oct-Mar)

The exact hour boundaries for SHT/SNT/WHT/WNT are not defined in the SNE-V itself — they vary by grid operator. Do not assume specific hours.

**Simple tariff (Novelle 2026+):**
- **AP** = Arbeitspreis (single energy charge, no seasonal split)
- **SNAP** = Sommer-Nieder-Arbeitspreis (summer low tariff: Apr 1 - Sep 30, 10:00-16:00, 20% reduction on AP). Only applies to NE7. Source: https://www.e-control.at/sommer-nieder-arbeitspreis

Note: SNT and SNAP are different concepts. SNT is a seasonal off-peak (night) period used in the old format. SNAP is a midday summer discount used in the new format. They use different JSON keys to avoid confusion.

### Key format differences between years

- **Novelle 2026**: Simple LP/AP columns (no seasonal tariffs). Column I = Netzverlustentgelt.
- **Novelle 2015-2025**: Seasonal tariff columns SHT/SNT/WHT/WNT in cols F-I (Arbeitspreis) and K-N (Netzverlustentgelt).
- **2. Novelle 2023**: Has additional feeder-specific Netzverlustentgelt columns in Q-T.

### Column layout (typical)

NE1/NE2: E=Leistung, F=Arbeit, G=Bruttokomponente, J=Netzverlustentgelt
NE3-6 (simple): E=LP, F=AP, I=NVE
NE3-6 (seasonal): E=LP, F=SHT, G=SNT, H=WHT, I=WNT, K-N=NVE per season
NE7 gem (simple): E=LP, F=AP, G=SNAP (Sommer-Nieder-Arbeitspreis), I=NVE
NE7 nicht gem (simple): E=LP, F=AP, G=SNAP (Sommer-Nieder-Arbeitspreis), H=DTAP, I=DNAP, J=NVE
NE7 unterbrechbar (simple): E=LP, F=AP, G=SNAP (Sommer-Nieder-Arbeitspreis), I=NVE

The build script auto-detects whether a sheet uses seasonal or simple format by checking if cell F in the header row equals "SHT".

## Output structure

```
docs/
├── index.json                  # Directory with metadata + amendment list
└── v1/
    ├── latest.json             # Copy of newest amendment
    ├── all.json                # All amendments + metadata in one file
    ├── periods.json            # Validity date ranges for each amendment
    ├── schema.json             # JSON Schema for individual amendment files
    ├── all.schema.json         # JSON Schema for all.json
    └── amendments/
        ├── 2026.json           # Individual amendment files
        ├── 2025.json
        └── ...
```

## Deployment

GitHub Pages via Actions (`.github/workflows/deploy.yml`), serving `docs/` directory. Deploys automatically on push to `main`.

Settings needed in GitHub repo: Pages > Source > "GitHub Actions".
