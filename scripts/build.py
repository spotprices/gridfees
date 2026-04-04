#!/usr/bin/env python3
"""
Build script: Extract Austrian grid fees from SNE-V Excel file
and produce structured JSON files for GitHub Pages static API.

Usage:
    python3 scripts/build.py

Reads:  source/Entgelte_SNE-V.xlsx
Writes: docs/index.json
        docs/v1/all.json
        docs/v1/latest.json
        docs/v1/amendments/<year>.json
"""

import json
import os
import shutil
import openpyxl

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX_PATH = os.path.join(BASE_DIR, "source", "Entgelte_SNE-V.xlsx")
DOCS_DIR = os.path.join(BASE_DIR, "docs")
V1_DIR = os.path.join(DOCS_DIR, "v1")
AMENDMENTS_DIR = os.path.join(V1_DIR, "amendments")

LATEST_KEY = "2026"

# Sheet name -> normalized key
SHEET_MAP = {
    "Novelle 2026": "2026",
    "Novelle 2025": "2025",
    "Novelle 2024": "2024",
    "2. Novelle 2023": "2023_2",
    "1. Novelle 2023": "2023_1",
    "Novelle 2022": "2022",
    "Noivelle 2021": "2021",
    "Novelle 2020": "2020",
    "Novelle 2019": "2019",
    "Novelle 2018": "2018",
    "Novelle 2017": "2017",
    "Novelle 2016": "2016",
    "Novelle 2015": "2015",
}

# Validity periods for each amendment (valid_from, valid_to).
# valid_to is None for the currently active amendment.
PERIODS = {
    "2026": ("2026-01-01", None),
    "2025": ("2025-01-01", "2025-12-31"),
    "2024": ("2024-01-01", "2024-12-31"),
    "2023_2": ("2023-03-01", "2023-12-31"),
    "2023_1": ("2023-01-01", "2023-02-28"),
    "2022": ("2022-01-01", "2022-12-31"),
    "2021": ("2021-01-01", "2021-12-31"),
    "2020": ("2020-01-01", "2020-12-31"),
    "2019": ("2019-01-01", "2019-12-31"),
    "2018": ("2018-01-01", "2018-12-31"),
    "2017": ("2017-01-01", "2017-12-31"),
    "2016": ("2016-01-01", "2016-12-31"),
    "2015": ("2015-01-01", "2015-12-31"),
}

TARIFF_PERIODS = {
    "SHT": "Sommer-Hochtarifzeit (Summer peak: Apr-Sep)",
    "SNT": "Sommer-Niedertarifzeit (Summer off-peak: Apr-Sep)",
    "WHT": "Winter-Hochtarifzeit (Winter peak: Oct-Mar)",
    "WNT": "Winter-Niedertarifzeit (Winter off-peak: Oct-Mar)",
}

NETWORK_LEVELS = {
    "netzebene_1": "Höchstspannungsebene (Extra-high voltage: 220/380 kV)",
    "netzebene_2": "Umspannung Höchst-/Hochspannung",
    "netzebene_3": "Hochspannungsebene (High voltage: 110 kV)",
    "netzebene_4": "Umspannung Hoch-/Mittelspannung",
    "netzebene_5": "Mittelspannungsebene (Medium voltage: 1-36 kV)",
    "netzebene_6": "Umspannung Mittel-/Niederspannung",
    "netzebene_7": "Niederspannungsebene (Low voltage: 0.4 kV)",
}

FEE_COMPONENTS = {
    "netznutzungsentgelt": "Grid usage fee (Leistungspreis = demand charge in cent/kW, Arbeitspreis = energy charge in cent/kWh)",
    "netzverlustentgelt": "Network loss fee in cent/kWh",
    "nettokomponente": "Net component (for NE1/NE2)",
    "bruttokomponente": "Gross component (for NE1)",
}

# Column letter -> 1-based index
C, D, E, F, G, H, I, J, K, L, M, N = 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14
Q, R, S, T = 17, 18, 19, 20


def cell(ws, col, row):
    v = ws.cell(row=row, column=col).value
    if v is None:
        return None
    if isinstance(v, str):
        v = v.strip()
        if v in ("-", ""):
            return None
    return v


def num(v):
    if v is None:
        return None
    if isinstance(v, str):
        return None
    if isinstance(v, float):
        return round(v, 4)
    return v


def find_section_start(ws, label_text, start_row=1, end_row=170):
    for r in range(start_row, end_row):
        v = cell(ws, C, r)
        if v and label_text in str(v):
            return r
    return None


def detect_has_seasonal(ws, ne3_row):
    if ne3_row is None:
        return False
    return cell(ws, F, ne3_row + 1) == "SHT"


def parse_ne1(ws, ne1_row):
    if ne1_row is None:
        return None
    data_start = ne1_row + 3
    regions = []
    for r in range(data_start, data_start + 5):
        name = cell(ws, D, r)
        if name is None:
            continue
        regions.append({
            "region": name,
            "netznutzungsentgelt": {
                "nettokomponente": {
                    "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                    "arbeitspreis_cent_per_kwh": num(cell(ws, F, r)),
                },
                "bruttokomponente_cent_per_kwh": num(cell(ws, G, r)),
            },
            "netzverlustentgelt_cent_per_kwh": num(cell(ws, J, r)),
        })
    return regions


def parse_ne2(ws, ne2_row):
    if ne2_row is None:
        return None
    data_start = ne2_row + 3
    regions = []
    for r in range(data_start, data_start + 5):
        name = cell(ws, D, r)
        if name is None:
            continue
        lp = cell(ws, E, r)
        if isinstance(lp, str):
            entry = {
                "region": name,
                "netznutzungsentgelt": {"note": lp},
                "netzverlustentgelt_cent_per_kwh": num(cell(ws, J, r)),
            }
        else:
            entry = {
                "region": name,
                "netznutzungsentgelt": {
                    "nettokomponente": {
                        "leistungspreis_cent_per_kw": num(lp),
                        "arbeitspreis_cent_per_kwh": num(cell(ws, F, r)),
                    }
                },
                "netzverlustentgelt_cent_per_kwh": num(cell(ws, J, r)),
            }
        regions.append(entry)
    return regions


def parse_ne_block_simple(ws, section_row, max_entries=25):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        regions.append({
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {"AP": num(cell(ws, F, r))},
            },
            "netzverlustentgelt_cent_per_kwh": {"AP": num(cell(ws, I, r))},
        })
    return regions


def parse_ne_block_seasonal(ws, section_row, max_entries=25, has_feeder_nve=False):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        entry = {
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {
                    "SHT": num(cell(ws, F, r)),
                    "SNT": num(cell(ws, G, r)),
                    "WHT": num(cell(ws, H, r)),
                    "WNT": num(cell(ws, I, r)),
                },
            },
            "netzverlustentgelt_cent_per_kwh": {
                "SHT": num(cell(ws, K, r)),
                "SNT": num(cell(ws, L, r)),
                "WHT": num(cell(ws, M, r)),
                "WNT": num(cell(ws, N, r)),
            },
        }
        if has_feeder_nve:
            entry["netzverlustentgelt_einspeiser_cent_per_kwh"] = {
                "SHT": num(cell(ws, Q, r)),
                "SNT": num(cell(ws, R, r)),
                "WHT": num(cell(ws, S, r)),
                "WNT": num(cell(ws, T, r)),
            }
        regions.append(entry)
    return regions


def parse_ne7_gem_simple(ws, section_row, max_entries=20):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        regions.append({
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {"AP": num(cell(ws, F, r)), "SNAP": num(cell(ws, G, r))},
            },
            "netzverlustentgelt_cent_per_kwh": {"AP": num(cell(ws, I, r))},
        })
    return regions


def parse_ne7_gem_seasonal(ws, section_row, max_entries=20):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        regions.append({
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {
                    "SHT": num(cell(ws, F, r)),
                    "SNT": num(cell(ws, G, r)),
                    "WHT": num(cell(ws, H, r)),
                    "WNT": num(cell(ws, I, r)),
                },
            },
            "netzverlustentgelt_cent_per_kwh": {
                "SHT": num(cell(ws, K, r)),
                "SNT": num(cell(ws, L, r)),
                "WHT": num(cell(ws, M, r)),
                "WNT": num(cell(ws, N, r)),
            },
        })
    return regions


def parse_ne7_nichtgem_simple(ws, section_row, max_entries=25):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        entry = {
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {"AP": num(cell(ws, F, r)), "SNAP": num(cell(ws, G, r))},
            },
        }
        dt_ap = num(cell(ws, H, r))
        dt_nap = num(cell(ws, I, r))
        if dt_ap is not None:
            entry["netznutzungsentgelt"]["doppeltarif_tagarbeitspreis_cent_per_kwh"] = dt_ap
            entry["netznutzungsentgelt"]["doppeltarif_nachtarbeitspreis_cent_per_kwh"] = dt_nap
        entry["netzverlustentgelt_cent_per_kwh"] = {"AP": num(cell(ws, J, r))}
        regions.append(entry)
    return regions


def parse_ne7_nichtgem_seasonal(ws, section_row, max_entries=25):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        regions.append({
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {
                    "SHT": num(cell(ws, F, r)),
                    "SNT": num(cell(ws, G, r)),
                    "WHT": num(cell(ws, H, r)),
                    "WNT": num(cell(ws, I, r)),
                },
            },
            "netzverlustentgelt_cent_per_kwh": {
                "SHT": num(cell(ws, K, r)),
                "SNT": num(cell(ws, L, r)),
                "WHT": num(cell(ws, M, r)),
                "WNT": num(cell(ws, N, r)),
            },
        })
    return regions


def parse_ne7_unterbrechbar_simple(ws, section_row, max_entries=20):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        regions.append({
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {"AP": num(cell(ws, F, r)), "SNAP": num(cell(ws, G, r))},
            },
            "netzverlustentgelt_cent_per_kwh": {"AP": num(cell(ws, I, r))},
        })
    return regions


def parse_ne7_unterbrechbar_seasonal(ws, section_row, max_entries=20):
    if section_row is None:
        return None
    data_start = section_row + 3
    regions = []
    for r in range(data_start, data_start + max_entries):
        name = cell(ws, D, r)
        if name is None:
            c_val = cell(ws, C, r)
            if c_val and "Netzebene" in str(c_val):
                break
            continue
        regions.append({
            "region": name,
            "netznutzungsentgelt": {
                "leistungspreis_cent_per_kw": num(cell(ws, E, r)),
                "arbeitspreis_cent_per_kwh": {
                    "SHT": num(cell(ws, F, r)),
                    "SNT": num(cell(ws, G, r)),
                    "WHT": num(cell(ws, H, r)),
                    "WNT": num(cell(ws, I, r)),
                },
            },
            "netzverlustentgelt_cent_per_kwh": {
                "SHT": num(cell(ws, K, r)),
                "SNT": num(cell(ws, L, r)),
                "WHT": num(cell(ws, M, r)),
                "WNT": num(cell(ws, N, r)),
            },
        })
    return regions


def parse_sheet(ws, sheet_name):
    title_val = cell(ws, C, 2) or sheet_name

    feeder_nve = None
    for r in range(8, 12):
        v = cell(ws, C, r)
        if v and "Einspeiser" in str(v):
            feeder_nve = num(cell(ws, J, r + 1)) or num(cell(ws, J, r))
            if feeder_nve is None:
                feeder_nve = num(cell(ws, J, r))
            break

    ne1_row = find_section_start(ws, "Netzebene 1")
    ne2_row = find_section_start(ws, "Netzebene 2")
    ne3_row = find_section_start(ws, "Netzebene 3")
    ne4_row = find_section_start(ws, "Netzebene 4")
    ne5_row = find_section_start(ws, "Netzebene 5")
    ne6_row = find_section_start(ws, "Netzebene 6")
    ne7_gem_row = find_section_start(ws, "Netzebene 7 - gem.")
    ne7_nichtgem_row = find_section_start(ws, "Netzebene 7 - nicht gem.")
    ne7_unterbrech_row = find_section_start(ws, "Netzebene 7 - unterbrechbar")

    has_seasonal = detect_has_seasonal(ws, ne3_row)

    has_feeder_nve_columns = False
    if ne3_row:
        q_val = cell(ws, Q, ne3_row)
        if q_val and "Netzverlust" in str(q_val):
            has_feeder_nve_columns = True

    result = {
        "title": title_val,
        "unit_info": "all values in cent/kW (Leistungspreis) or cent/kWh (Arbeitspreis)",
    }

    if feeder_nve is not None:
        result["netzverlustentgelt_einspeiser_cent_per_kwh"] = feeder_nve

    result["netzebene_1"] = parse_ne1(ws, ne1_row)
    result["netzebene_2"] = parse_ne2(ws, ne2_row)

    if has_seasonal:
        result["netzebene_3"] = parse_ne_block_seasonal(ws, ne3_row, has_feeder_nve=has_feeder_nve_columns)
        result["netzebene_4"] = parse_ne_block_seasonal(ws, ne4_row, has_feeder_nve=has_feeder_nve_columns)
        result["netzebene_5"] = parse_ne_block_seasonal(ws, ne5_row, has_feeder_nve=has_feeder_nve_columns)
        result["netzebene_6"] = parse_ne_block_seasonal(ws, ne6_row, has_feeder_nve=has_feeder_nve_columns)
        result["netzebene_7_gemessen"] = parse_ne7_gem_seasonal(ws, ne7_gem_row)
        result["netzebene_7_nicht_gemessen"] = parse_ne7_nichtgem_seasonal(ws, ne7_nichtgem_row)
        result["netzebene_7_unterbrechbar"] = parse_ne7_unterbrechbar_seasonal(ws, ne7_unterbrech_row)
    else:
        result["netzebene_3"] = parse_ne_block_simple(ws, ne3_row)
        result["netzebene_4"] = parse_ne_block_simple(ws, ne4_row)
        result["netzebene_5"] = parse_ne_block_simple(ws, ne5_row)
        result["netzebene_6"] = parse_ne_block_simple(ws, ne6_row)
        result["netzebene_7_gemessen"] = parse_ne7_gem_simple(ws, ne7_gem_row)
        result["netzebene_7_nicht_gemessen"] = parse_ne7_nichtgem_simple(ws, ne7_nichtgem_row)
        result["netzebene_7_unterbrechbar"] = parse_ne7_unterbrechbar_simple(ws, ne7_unterbrech_row)

    return result


def write_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"  wrote {path} ({os.path.getsize(path) // 1024} KB)")


def main():
    print(f"Reading {XLSX_PATH}")
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)

    amendments = {}
    for sheet_name in wb.sheetnames:
        key = SHEET_MAP.get(sheet_name)
        if key is None:
            print(f"  WARNING: Unknown sheet '{sheet_name}', skipping.")
            continue
        print(f"  Parsing sheet '{sheet_name}' -> {key}")
        amendments[key] = parse_sheet(wb[sheet_name], sheet_name)

    # 1. Write individual amendment files
    print("\nWriting individual amendment files:")
    for key, data in amendments.items():
        write_json(os.path.join(AMENDMENTS_DIR, f"{key}.json"), data)

    # 2. Write latest.json (copy of newest amendment)
    print("\nWriting latest.json:")
    write_json(os.path.join(V1_DIR, "latest.json"), amendments[LATEST_KEY])

    # 3. Write all.json (full dataset with metadata)
    print("\nWriting all.json:")
    all_data = {
        "description": "Austrian grid fees (Systemnutzungsentgelte) according to SNE-V (Systemnutzungsentgelte-Verordnung). Contains all amendments (Novellen) from 2015 to 2026.",
        "source": "E-Control Austria, SNE-V amendments published in the Austrian Federal Law Gazette (Bundesgesetzblatt)",
        "tariff_periods": TARIFF_PERIODS,
        "network_levels": NETWORK_LEVELS,
        "fee_components": FEE_COMPONENTS,
        "amendments": amendments,
    }
    write_json(os.path.join(V1_DIR, "all.json"), all_data)

    # 4. Write periods.json
    print("\nWriting periods.json:")
    periods_list = []
    for key in sorted(amendments.keys(), reverse=True):
        valid_from, valid_to = PERIODS[key]
        periods_list.append({
            "id": key,
            "title": amendments[key]["title"],
            "valid_from": valid_from,
            "valid_to": valid_to,
            "url": f"amendments/{key}.json",
        })
    periods_data = {
        "description": "Validity periods for each SNE-V amendment, with links to the corresponding tariff data.",
        "periods": periods_list,
    }
    write_json(os.path.join(V1_DIR, "periods.json"), periods_data)

    # 5. Write index.json
    print("\nWriting index.json:")
    amendment_index = []
    for key in sorted(amendments.keys(), reverse=True):
        amendment_index.append({
            "id": key,
            "title": amendments[key]["title"],
            "url": f"v1/amendments/{key}.json",
        })

    index_data = {
        "description": "Austrian grid fees (Systemnutzungsentgelte) according to SNE-V",
        "source": "E-Control Austria, SNE-V (Systemnutzungsentgelte-Verordnung)",
        "latest": f"v1/latest.json",
        "all": f"v1/all.json",
        "periods": f"v1/periods.json",
        "tariff_periods": TARIFF_PERIODS,
        "network_levels": NETWORK_LEVELS,
        "fee_components": FEE_COMPONENTS,
        "amendments": amendment_index,
    }
    write_json(os.path.join(DOCS_DIR, "index.json"), index_data)

    print(f"\nDone. {len(amendments)} amendments processed.")


if __name__ == "__main__":
    main()
