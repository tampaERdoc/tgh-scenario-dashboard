#!/usr/bin/env python3
"""Build a standalone TGH scenario dashboard from the current ESI model workbook.

This script uses only the Python standard library so it can run in a clean
environment. It reads a handful of known sheets/rows from the workbook and
generates a self-contained HTML modeling dashboard with site-level and
portfolio-level controls.
"""

from __future__ import annotations

import argparse
import copy
import datetime as dt
import html
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


XLSX_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
DEFAULT_INPUT = Path(os.environ.get("TGH_ESI_MODEL_PATH", "CURRENT ESI MODEL.xlsx"))
DEFAULT_PHYSICIAN_INPUT = Path(
    os.environ.get(
        "TGH_PHYSICIAN_MODEL_PATH",
        "Emergency Medicine TeamHealth Contract FY2027- New Model.xlsx",
    )
)
DEFAULT_OUTPUT = Path("tgh_scenario_dashboard.html")
ACCESS_PASSWORD = "USFEMTGHESI2026"


def col_to_num(col: str) -> int:
    value = 0
    for char in col:
        value = value * 26 + (ord(char.upper()) - 64)
    return value


def normalize_number(value: str):
    if value == "":
        return ""
    try:
        number = float(value)
    except ValueError:
        return value
    return int(number) if number.is_integer() else number


class WorkbookReader:
    def __init__(self, path: Path):
        self.path = path
        self.archive = zipfile.ZipFile(path)
        self.shared_strings = self._load_shared_strings()
        self.sheet_paths = self._load_sheet_paths()

    def _load_shared_strings(self) -> list[str]:
        try:
            root = ET.fromstring(self.archive.read("xl/sharedStrings.xml"))
        except KeyError:
            return []
        items: list[str] = []
        for si in root.findall(f"{XLSX_NS}si"):
            items.append("".join(node.text or "" for node in si.iter(f"{XLSX_NS}t")))
        return items

    def _load_sheet_paths(self) -> dict[str, str]:
        workbook = ET.fromstring(self.archive.read("xl/workbook.xml"))
        rels = ET.fromstring(self.archive.read("xl/_rels/workbook.xml.rels"))
        rel_map = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels.findall(f"{PKG_REL_NS}Relationship")
        }
        mapping: dict[str, str] = {}
        for sheet in workbook.find(f"{XLSX_NS}sheets"):
            rid = sheet.attrib[f"{REL_NS}id"]
            target = rel_map[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = f"xl/{target}"
            mapping[sheet.attrib["name"]] = target
        return mapping

    def _cell_text(self, cell: ET.Element) -> str:
        cell_type = cell.attrib.get("t")
        value_node = cell.find(f"{XLSX_NS}v")
        if cell_type == "inlineStr":
            inline = cell.find(f"{XLSX_NS}is")
            return (
                "".join(node.text or "" for node in inline.iter(f"{XLSX_NS}t"))
                if inline is not None
                else ""
            )
        if value_node is None:
            return ""
        value = value_node.text or ""
        if cell_type == "s":
            if value.isdigit():
                idx = int(value)
                if idx < len(self.shared_strings):
                    return self.shared_strings[idx]
            return value
        return value

    def rows(self, sheet_name: str) -> dict[int, dict[int, object]]:
        path = self.sheet_paths[sheet_name]
        root = ET.fromstring(self.archive.read(path))
        sheet_data = root.find(f"{XLSX_NS}sheetData")
        parsed: dict[int, dict[int, object]] = {}
        for row in sheet_data.findall(f"{XLSX_NS}row"):
            row_index = int(row.attrib["r"])
            values: dict[int, object] = {}
            for cell in row.findall(f"{XLSX_NS}c"):
                ref = cell.attrib.get("r", "")
                match = re.match(r"([A-Z]+)(\d+)", ref)
                if not match:
                    continue
                col_num = col_to_num(match.group(1))
                values[col_num] = normalize_number(self._cell_text(cell))
            parsed[row_index] = values
        return parsed


def get_cell(rows: dict[int, dict[int, object]], row_num: int, col_num: int):
    return rows.get(row_num, {}).get(col_num, "")


def as_float(value: object) -> float:
    if value in ("", None):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def as_text(value: object) -> str:
    return "" if value in ("", None) else str(value)


def normalize_person_name(name: str) -> str:
    name = name.strip()
    aliases = {
        # The public generator avoids hard-coded full-name alias lists. If a
        # workbook needs aliases, normalize the source file before publishing.
    }
    return aliases.get(name, name)


def initials_for_name(name: str) -> str:
    if name.startswith("cFTE") or name.startswith("Ped cFTE"):
        return name
    clean = re.sub(r"\s+", " ", name.replace(".", "")).strip()
    if not clean:
        return name
    if "," in clean:
        last, first = [part.strip() for part in clean.split(",", 1)]
        first_initial = first[:1].upper()
        last_initial = last[:1].upper()
    else:
        parts = clean.split()
        first_initial = parts[0][:1].upper()
        last_initial = parts[-1][:1].upper() if len(parts) > 1 else ""
    return f"{first_initial}. {last_initial}.".strip()


def first_last_for_name(name: str) -> str:
    if "," not in name:
        return name
    last, first = [part.strip() for part in name.split(",", 1)]
    return f"{first} {last}".strip()


def anonymize_public_model(model_data: dict[str, object]) -> dict[str, object]:
    public_data = copy.deepcopy(model_data)
    physicians = public_data.get("physicians", [])
    replacements: list[tuple[str, str]] = []

    for person in physicians:
        original = as_text(person.get("name"))
        initials = initials_for_name(original)
        if original != initials:
            replacements.append((original, initials))
            replacements.append((first_last_for_name(original), initials))
        person["name"] = initials

    for person in physicians:
        for item in person.get("stipends", []):
            description = as_text(item.get("description"))
            for original, initials in replacements:
                if original:
                    description = description.replace(original, initials)
            item["description"] = description
        notes = as_text(person.get("fundingNotes"))
        for original, initials in replacements:
            if original:
                notes = notes.replace(original, initials)
        person["fundingNotes"] = notes

    assumptions = public_data.get("assumptions", {})
    for key in ("sourceWorkbook", "physicianWorkbook"):
        if assumptions.get(key):
            assumptions[key] = Path(as_text(assumptions[key])).name

    return public_data


def build_stipend_map(rows: dict[int, dict[int, object]]) -> dict[str, list[dict[str, object]]]:
    stipends: dict[str, list[dict[str, object]]] = {}
    for row_num in range(2, max(rows) + 1):
        assignment = as_text(get_cell(rows, row_num, 2))
        if not assignment:
            continue
        name = normalize_person_name(assignment)
        stipends.setdefault(name, []).append(
            {
                "description": as_text(get_cell(rows, row_num, 1)),
                "amount": as_float(get_cell(rows, row_num, 3)),
            }
        )
    return stipends


def build_gme_map(rows: dict[int, dict[int, object]]) -> dict[str, dict[str, object]]:
    funding: dict[str, dict[str, object]] = {}
    for row_num in range(2, 35):
        name = normalize_person_name(as_text(get_cell(rows, row_num, 1)))
        if not name or name == "Total":
            continue
        funding[name] = {
            "gmeFunding": as_float(get_cell(rows, row_num, 2)),
            "umeFunding": as_float(get_cell(rows, row_num, 3)),
            "notes": as_text(get_cell(rows, row_num, 4)),
        }
    return funding


def build_incentive_map(rows: dict[int, dict[int, object]]) -> dict[str, dict[str, object]]:
    incentives: dict[str, dict[str, object]] = {}
    for row_num in range(3, max(rows) + 1):
        name = normalize_person_name(as_text(get_cell(rows, row_num, 1)))
        if not name:
            continue
        incentives[name] = {
            "historicalRvus": as_float(get_cell(rows, row_num, 2)),
            "historicalHours": as_float(get_cell(rows, row_num, 3)),
            "rvusPerHour": as_float(get_cell(rows, row_num, 8)),
            "rvuPayment": as_float(get_cell(rows, row_num, 9)),
            "pipTotal": as_float(get_cell(rows, row_num, 10)),
        }
    return incentives


def extract_physician_data(
    physician_workbook_path: Path, legacy_workbook_path: Path
) -> list[dict[str, object]]:
    if not physician_workbook_path.exists():
        return []

    reader = WorkbookReader(physician_workbook_path)
    cost_rows = reader.rows("New Cost")
    stipend_map = build_stipend_map(reader.rows("Stipend Information"))
    gme_map = build_gme_map(reader.rows("GME & UME"))
    incentive_map = build_incentive_map(reader.rows("Incentive Historical Informatio"))

    shift_cols = [
        (6, "Brandon Day"),
        (7, "Brandon Night"),
        (8, "Kennedy Day"),
        (9, "Kennedy Night"),
        (10, "TGH Main Day"),
        (11, "TGH Main Midday"),
        (12, "TGH Main Night"),
        (13, "Pivot Day"),
        (14, "Pivot Night"),
        (15, "TGH Main Peds Day"),
        (16, "TGH Main Peds Night"),
        (17, "Crystal River Day"),
        (18, "Crystal River Night"),
        (19, "Brooksville & Spring Hill Day"),
        (20, "Brooksville & Spring Hill Night"),
    ]

    physicians: list[dict[str, object]] = []
    seen: set[str] = set()
    for row_num in range(2, max(cost_rows) + 1):
        raw_name = as_text(get_cell(cost_rows, row_num, 1))
        if not raw_name or raw_name == "Grand Total":
            continue
        name = normalize_person_name(raw_name)
        stipends = stipend_map.get(name, [])
        gme = gme_map.get(name, {})
        historical = incentive_map.get(name, {})
        shift_hours = {
            label: as_float(get_cell(cost_rows, row_num, col))
            for col, label in shift_cols
            if as_float(get_cell(cost_rows, row_num, col))
        }
        total_expense = as_float(get_cell(cost_rows, row_num, 51))
        funding = {
            "clinicalIncentives": as_float(get_cell(cost_rows, row_num, 52)),
            "clinicalBase": as_float(get_cell(cost_rows, row_num, 53)),
            "stipends": as_float(get_cell(cost_rows, row_num, 55))
            or sum(item["amount"] for item in stipends),
            "umeGme": as_float(get_cell(cost_rows, row_num, 56))
            or as_float(gme.get("gmeFunding"))
            + as_float(gme.get("umeFunding")),
            "otherUsf": as_float(get_cell(cost_rows, row_num, 57)),
        }
        total_funding = sum(funding.values())
        physicians.append(
            {
                "id": f"physician-{len(physicians)}",
                "name": name,
                "kind": "Named Physician",
                "status": as_text(get_cell(cost_rows, row_num, 2)) or "Existing",
                "adminFte": as_float(get_cell(cost_rows, row_num, 3)),
                "educationFte": as_float(get_cell(cost_rows, row_num, 4)),
                "clinicalFte": as_float(get_cell(cost_rows, row_num, 5)),
                "fte": as_float(get_cell(cost_rows, row_num, 38)),
                "annualClinicalHours": as_float(get_cell(cost_rows, row_num, 34)),
                "totalClinicalHours": as_float(get_cell(cost_rows, row_num, 21)),
                "overContractHours": as_float(get_cell(cost_rows, row_num, 35)),
                "weightedExtraBaseRate": as_float(get_cell(cost_rows, row_num, 36)),
                "maxAnnualHours": as_float(get_cell(cost_rows, row_num, 37)),
                "ucsSalary": as_float(get_cell(cost_rows, row_num, 39)),
                "asfSalary": as_float(get_cell(cost_rows, row_num, 40)),
                "ucsFringe": as_float(get_cell(cost_rows, row_num, 41)),
                "asfFringe": as_float(get_cell(cost_rows, row_num, 42)),
                "incentiveExpense": as_float(get_cell(cost_rows, row_num, 43)),
                "signOnBonus": as_float(get_cell(cost_rows, row_num, 44)),
                "clinicalBenefits": as_float(get_cell(cost_rows, row_num, 45)),
                "baseSalaryExpense": as_float(get_cell(cost_rows, row_num, 46)),
                "extraHoursExpense": as_float(get_cell(cost_rows, row_num, 47)),
                "malCme": as_float(get_cell(cost_rows, row_num, 48)),
                "deanTax": as_float(get_cell(cost_rows, row_num, 49)),
                "departmentOverhead": as_float(get_cell(cost_rows, row_num, 50)),
                "totalExpense": total_expense,
                "funding": funding,
                "totalFunding": total_funding,
                "netPosition": total_funding - total_expense,
                "shiftHours": shift_hours,
                "stipends": stipends,
                "gmeFunding": as_float(gme.get("gmeFunding")),
                "umeFunding": as_float(gme.get("umeFunding")),
                "fundingNotes": as_text(gme.get("notes")),
                "historical": historical,
            }
        )
        seen.add(name)

    for name in sorted(set(stipend_map) | set(gme_map) | set(incentive_map)):
        if name in seen:
            continue
        stipends = stipend_map.get(name, [])
        gme = gme_map.get(name, {})
        historical = incentive_map.get(name, {})
        total_funding = (
            sum(item["amount"] for item in stipends)
            + as_float(gme.get("gmeFunding"))
            + as_float(gme.get("umeFunding"))
        )
        physicians.append(
            {
                "id": f"physician-{len(physicians)}",
                "name": name,
                "kind": "Named Physician",
                "status": "Funding-only",
                "adminFte": 0.0,
                "educationFte": 0.0,
                "clinicalFte": 0.0,
                "fte": 0.0,
                "annualClinicalHours": 0.0,
                "totalClinicalHours": as_float(historical.get("historicalHours")),
                "overContractHours": 0.0,
                "weightedExtraBaseRate": 0.0,
                "maxAnnualHours": 0.0,
                "ucsSalary": 0.0,
                "asfSalary": 0.0,
                "ucsFringe": 0.0,
                "asfFringe": 0.0,
                "incentiveExpense": as_float(historical.get("pipTotal")),
                "signOnBonus": 0.0,
                "clinicalBenefits": 0.0,
                "baseSalaryExpense": 0.0,
                "extraHoursExpense": 0.0,
                "malCme": 0.0,
                "deanTax": 0.0,
                "departmentOverhead": 0.0,
                "totalExpense": 0.0,
                "funding": {
                    "clinicalIncentives": 0.0,
                    "clinicalBase": 0.0,
                    "stipends": sum(item["amount"] for item in stipends),
                    "umeGme": as_float(gme.get("gmeFunding"))
                    + as_float(gme.get("umeFunding")),
                    "otherUsf": 0.0,
                },
                "totalFunding": total_funding,
                "netPosition": total_funding,
                "shiftHours": {},
                "stipends": stipends,
                "gmeFunding": as_float(gme.get("gmeFunding")),
                "umeFunding": as_float(gme.get("umeFunding")),
                "fundingNotes": as_text(gme.get("notes")),
                "historical": historical,
            }
        )

    if legacy_workbook_path.exists():
        legacy_reader = WorkbookReader(legacy_workbook_path)
        coverage_rows = legacy_reader.rows("Coverage Model Sheet")
        for row_num in range(2, max(coverage_rows) + 1):
            name = as_text(get_cell(coverage_rows, row_num, 1))
            if not name.startswith("cFTE") and not name.startswith("Ped cFTE"):
                continue
            total_expense = as_float(get_cell(coverage_rows, row_num, 24))
            total_funding = as_float(get_cell(coverage_rows, row_num, 23))
            physicians.append(
                {
                    "id": f"physician-{len(physicians)}",
                    "name": name,
                    "kind": "Generic FTE",
                    "status": "Modeled",
                    "adminFte": 0.0,
                    "educationFte": 0.0,
                    "clinicalFte": as_float(get_cell(coverage_rows, row_num, 7)),
                    "fte": as_float(get_cell(coverage_rows, row_num, 7)),
                    "annualClinicalHours": as_float(get_cell(coverage_rows, row_num, 6)),
                    "totalClinicalHours": as_float(get_cell(coverage_rows, row_num, 6)),
                    "overContractHours": 0.0,
                    "weightedExtraBaseRate": 0.0,
                    "maxAnnualHours": 1440.0,
                    "ucsSalary": 0.0,
                    "asfSalary": 0.0,
                    "ucsFringe": 0.0,
                    "asfFringe": 0.0,
                    "incentiveExpense": 0.0,
                    "signOnBonus": 0.0,
                    "clinicalBenefits": 0.0,
                    "baseSalaryExpense": 0.0,
                    "extraHoursExpense": 0.0,
                    "malCme": 0.0,
                    "deanTax": 0.0,
                    "departmentOverhead": 0.0,
                    "totalExpense": total_expense,
                    "funding": {
                        "clinicalIncentives": 0.0,
                        "clinicalBase": total_funding,
                        "stipends": 0.0,
                        "umeGme": 0.0,
                        "otherUsf": 0.0,
                    },
                    "totalFunding": total_funding,
                    "netPosition": total_funding - total_expense,
                    "shiftHours": {
                        "Main": as_float(get_cell(coverage_rows, row_num, 2)),
                        "BHP": as_float(get_cell(coverage_rows, row_num, 3)),
                        "Kennedy": as_float(get_cell(coverage_rows, row_num, 4)),
                        "Peds": as_float(get_cell(coverage_rows, row_num, 5)),
                    },
                    "stipends": [],
                    "gmeFunding": 0.0,
                    "umeFunding": 0.0,
                    "fundingNotes": "Generic FTE row from the current ESI coverage model.",
                    "historical": {},
                }
            )

    return physicians


def extract_model_data(
    workbook_path: Path, physician_workbook_path: Path = DEFAULT_PHYSICIAN_INPUT
) -> dict[str, object]:
    reader = WorkbookReader(workbook_path)
    site_rows = reader.rows("Site Summary")
    facility_rows = reader.rows("Facility Fee Revenue")
    cost_rows = reader.rows("Cost Model")
    scenario_rows = reader.rows("TH Profit Scenarios")

    sites: list[dict[str, object]] = []
    for row_num in range(4, 12):
        site_name = get_cell(site_rows, row_num, 1)
        if not site_name:
            continue
        site = {
            "name": site_name,
            "encounters": float(get_cell(site_rows, row_num, 2) or 0),
            "dollarsPerRvu": float(get_cell(site_rows, row_num, 3) or 0),
            "physicianHours": float(get_cell(site_rows, row_num, 4) or 0),
            "encountersPerHour": float(get_cell(site_rows, row_num, 5) or 0),
            "netApc": float(get_cell(site_rows, row_num, 6) or 0),
            "rvuPerEncounter": float(get_cell(site_rows, row_num, 7) or 0),
            "rvus": float(get_cell(site_rows, row_num, 8) or 0),
            "professionalRevenue": float(get_cell(site_rows, row_num, 9) or 0),
            "appHours": 0.0,
            "discharges": 0.0,
            "dischargeRate": 0.0,
            "facilityFee": 0.0,
            "facilityRevenue": 0.0,
        }
        sites.append(site)

    site_lookup = {site["name"]: site for site in sites}

    for row_num in range(16, 23):
        site_name = get_cell(site_rows, row_num, 1)
        if site_name in site_lookup:
            site_lookup[site_name]["appHours"] = float(
                get_cell(site_rows, row_num, 2) or 0
            )

    for row_num in range(5, 13):
        site_name = get_cell(facility_rows, row_num, 1)
        if site_name in site_lookup:
            site_lookup[site_name]["discharges"] = float(
                get_cell(facility_rows, row_num, 3) or 0
            )
            site_lookup[site_name]["dischargeRate"] = float(
                get_cell(facility_rows, row_num, 4) or 0
            )
            site_lookup[site_name]["facilityFee"] = float(
                get_cell(facility_rows, row_num, 7) or 0
            )
            site_lookup[site_name]["facilityRevenue"] = float(
                get_cell(facility_rows, row_num, 9) or 0
            )

    contract_subsidy = float(get_cell(scenario_rows, 11, 2) or 0)
    target_margin = float(get_cell(scenario_rows, 12, 2) or 0)

    assumptions = {
        "mdCostPerHour": float(get_cell(cost_rows, 24, 2) or 0),
        "appCostPerHour": float(get_cell(cost_rows, 58, 2) or 0),
        "northAppCostPerHour": float(get_cell(cost_rows, 97, 2) or 0),
        "overheadTotal": float(get_cell(cost_rows, 13, 2) or 0),
        "deanCapTotal": float(get_cell(cost_rows, 20, 2) or 0),
        "contractSubsidy": contract_subsidy,
        "targetMargin": target_margin,
        "sourceWorkbook": str(workbook_path),
        "physicianWorkbook": str(physician_workbook_path),
        "generatedAt": dt.datetime.now(dt.timezone.utc).astimezone().isoformat(),
    }

    north_sites = {"Brooksville", "Spring Hill", "CRMC", "CRFS"}
    for site in sites:
        site["appCostPerHour"] = (
            assumptions["northAppCostPerHour"]
            if site["name"] in north_sites
            else assumptions["appCostPerHour"]
        )

    notes = [
        "Placeholder: operating margin currently includes only professional service fees as the modeled expense base at present.",
        "APP compensation is now pulled from the Cost Model tab using the standard APP all-in cost/hour for south and peds sites and the north APP premium rate for Brooksville, Spring Hill, CRMC, and CRFS.",
        "The current MD cost/hour is taken from the workbook's physician cost model and is applied across all physician hours in this first-pass dashboard, including Peds.",
        "Facility fee revenue is modeled separately from professional revenue so you can test hospital-side sensitivity.",
        "The dashboard treats encounters/hour as an editable operational throughput lever and recalculates encounters, RVUs, and revenue from that value.",
        "Professional revenue is recalculated from encounters x NET APC. RVUs are shown using encounters x RVU per encounter to preserve operational logic.",
    ]

    physicians = extract_physician_data(physician_workbook_path, workbook_path)

    return {
        "sites": sites,
        "physicians": physicians,
        "assumptions": assumptions,
        "notes": notes,
    }


def build_html(model_data: dict[str, object]) -> str:
    public_model_data = anonymize_public_model(model_data)
    payload = json.dumps(public_model_data, separators=(",", ":"))
    generated_at = html.escape(public_model_data["assumptions"]["generatedAt"])
    source_workbook = html.escape(public_model_data["assumptions"]["sourceWorkbook"])
    template = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>TGH Strategic Modeling Dashboard</title>
  <style>
    :root {{
      --bg: #f4efe7;
      --panel: #fffaf2;
      --panel-strong: #fff;
      --ink: #102a43;
      --muted: #5c6b7a;
      --line: #d9cbb7;
      --accent: #c26d2d;
      --accent-soft: #f5d9bf;
      --good: #246a3d;
      --bad: #a63d40;
      --shadow: 0 14px 40px rgba(16, 42, 67, 0.08);
      --radius: 18px;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: Georgia, "Times New Roman", serif;
      color: var(--ink);
      background:
        radial-gradient(circle at top left, rgba(194, 109, 45, 0.16), transparent 24%),
        linear-gradient(180deg, #fbf7f0 0%, var(--bg) 100%);
    }}
    .wrap {{
      max-width: 1500px;
      margin: 0 auto;
      padding: 32px 20px 60px;
    }}
    .hero {{
      display: grid;
      grid-template-columns: 1.2fr 0.8fr;
      gap: 18px;
      align-items: stretch;
      margin-bottom: 22px;
    }}
    .panel {{
      background: rgba(255, 250, 242, 0.92);
      border: 1px solid rgba(217, 203, 183, 0.8);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      padding: 22px;
      backdrop-filter: blur(8px);
    }}
    h1, h2, h3 {{ margin: 0 0 10px; }}
    h1 {{
      font-size: clamp(2rem, 4vw, 3.5rem);
      line-height: 0.95;
      letter-spacing: -0.03em;
      text-transform: uppercase;
    }}
    h2 {{
      font-size: 1.2rem;
      letter-spacing: 0.04em;
      text-transform: uppercase;
    }}
    p {{ margin: 0 0 12px; line-height: 1.5; }}
    .meta {{
      color: var(--muted);
      font-size: 0.95rem;
    }}
    .summary-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 14px;
      margin: 18px 0 0;
    }}
    .metric {{
      padding: 16px;
      border-radius: 16px;
      background: var(--panel-strong);
      border: 1px solid var(--line);
    }}
    .metric .label {{
      color: var(--muted);
      font-size: 0.85rem;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      margin-bottom: 4px;
    }}
    .metric .value {{
      font-size: clamp(1.3rem, 2vw, 2rem);
      font-weight: 700;
    }}
    .metric .subvalue {{
      margin-top: 4px;
      font-size: 0.92rem;
      color: var(--muted);
    }}
    .warning {{
      margin-top: 16px;
      padding: 14px 16px;
      border-radius: 14px;
      background: #fff1dc;
      border: 1px solid #e9c38f;
      color: #7c3f12;
      font-size: 0.95rem;
      line-height: 1.4;
    }}
    .main-grid {{
      display: grid;
      grid-template-columns: 1.2fr 0.8fr;
      gap: 18px;
      align-items: start;
    }}
    .site-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 14px;
    }}
    .site-card {{
      background: var(--panel-strong);
      border: 1px solid var(--line);
      border-radius: 18px;
      padding: 16px;
    }}
    .site-card header {{
      display: flex;
      justify-content: space-between;
      align-items: baseline;
      gap: 12px;
      margin-bottom: 12px;
    }}
    .site-card h3 {{
      font-size: 1.15rem;
    }}
    .delta {{
      font-size: 0.85rem;
      padding: 4px 8px;
      border-radius: 999px;
      background: var(--accent-soft);
      color: #7c3f12;
    }}
    .input-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 10px 12px;
    }}
    label {{
      display: block;
      font-size: 0.86rem;
      color: var(--muted);
      margin-bottom: 4px;
      text-transform: uppercase;
      letter-spacing: 0.04em;
    }}
    input[type="number"] {{
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 10px;
      padding: 10px 12px;
      font: inherit;
      color: var(--ink);
      background: #fffdfa;
    }}
    input[type="range"] {{
      width: 100%;
      accent-color: var(--accent);
    }}
    .control {{
      border-top: 1px dashed rgba(217, 203, 183, 0.8);
      padding-top: 10px;
    }}
    .control:first-child {{
      border-top: 0;
      padding-top: 0;
    }}
    .site-outcomes {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px 12px;
      margin-top: 14px;
      padding-top: 14px;
      border-top: 1px solid var(--line);
      font-size: 0.92rem;
    }}
    .site-outcomes strong {{
      display: block;
      font-size: 1rem;
      margin-top: 2px;
    }}
    .sidebar-stack {{
      display: grid;
      gap: 18px;
    }}
    .global-grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 10px 12px;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 0.92rem;
    }}
    th, td {{
      padding: 10px 8px;
      border-bottom: 1px solid rgba(217, 203, 183, 0.8);
      text-align: right;
    }}
    th:first-child, td:first-child {{ text-align: left; }}
    th {{
      color: var(--muted);
      font-size: 0.8rem;
      text-transform: uppercase;
      letter-spacing: 0.05em;
    }}
    .bars {{
      display: grid;
      gap: 10px;
    }}
    .bar-row {{
      display: grid;
      grid-template-columns: 120px 1fr 90px;
      gap: 10px;
      align-items: center;
      font-size: 0.92rem;
    }}
    .bar-track {{
      height: 14px;
      background: #efe4d5;
      border-radius: 999px;
      overflow: hidden;
    }}
    .bar-fill {{
      height: 100%;
      background: linear-gradient(90deg, #d18b4c 0%, #c26d2d 100%);
      border-radius: 999px;
    }}
    .note-list {{
      padding-left: 18px;
      margin: 0;
      color: var(--muted);
    }}
    .good {{ color: var(--good); }}
    .bad {{ color: var(--bad); }}
    .footer {{
      margin-top: 18px;
      color: var(--muted);
      font-size: 0.9rem;
    }}
    .action-row {{
      display: flex;
      justify-content: flex-end;
      margin-top: 14px;
    }}
    button {{
      border: 0;
      border-radius: 999px;
      padding: 10px 16px;
      font: inherit;
      background: var(--accent);
      color: #fff8f1;
      cursor: pointer;
    }}
    button:hover {{
      filter: brightness(0.96);
    }}
    .gate {{
      position: fixed;
      inset: 0;
      z-index: 1000;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 24px;
      background: rgba(16, 42, 67, 0.72);
      backdrop-filter: blur(10px);
    }}
    .gate.hidden {{ display: none; }}
    .gate-card {{
      width: min(460px, 100%);
      background: #fffaf2;
      border: 1px solid rgba(217, 203, 183, 0.95);
      border-radius: 24px;
      box-shadow: 0 24px 60px rgba(16, 42, 67, 0.2);
      padding: 28px;
    }}
    .gate-field {{ margin-top: 18px; }}
    .gate-field input, .physician-toolbar input, .physician-toolbar select {{
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 12px;
      padding: 10px 12px;
      font: inherit;
      background: #fffdfa;
      color: var(--ink);
    }}
    .gate-actions {{
      display: flex;
      gap: 10px;
      align-items: center;
      margin-top: 16px;
    }}
    .gate-note {{
      margin-top: 12px;
      font-size: 0.86rem;
      color: var(--muted);
    }}
    .gate-error {{
      min-height: 1.2em;
      color: var(--bad);
      font-size: 0.9rem;
      margin-top: 10px;
    }}
    .physician-shell {{
      display: grid;
      grid-template-columns: minmax(240px, 0.45fr) minmax(0, 1fr);
      gap: 16px;
      align-items: start;
    }}
    .physician-toolbar {{
      display: grid;
      grid-template-columns: 1fr 180px;
      gap: 10px;
      margin-bottom: 12px;
    }}
    .physician-list {{
      display: grid;
      gap: 8px;
      max-height: 620px;
      overflow: auto;
      padding-right: 4px;
    }}
    .physician-button {{
      width: 100%;
      text-align: left;
      border-radius: 10px;
      padding: 10px 12px;
      background: #fffdfa;
      color: var(--ink);
      border: 1px solid var(--line);
    }}
    .physician-button.active {{
      border-color: var(--accent);
      background: #fff1dc;
    }}
    .physician-button small {{
      display: block;
      margin-top: 3px;
      color: var(--muted);
    }}
    .physician-detail {{
      background: #fffdfa;
      border: 1px solid var(--line);
      border-radius: 16px;
      padding: 16px;
    }}
    .physician-header {{
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 14px;
      margin-bottom: 14px;
    }}
    .physician-metrics {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
      margin-bottom: 14px;
    }}
    .compact-metric {{
      border: 1px solid var(--line);
      border-radius: 12px;
      padding: 10px;
      background: #fff;
    }}
    .compact-metric span {{
      display: block;
      color: var(--muted);
      font-size: 0.78rem;
      text-transform: uppercase;
      letter-spacing: 0.04em;
    }}
    .compact-metric strong {{
      display: block;
      margin-top: 4px;
      font-size: 1rem;
    }}
    .physician-edit-grid {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px 12px;
    }}
    .detail-section {{
      margin-top: 16px;
      padding-top: 14px;
      border-top: 1px solid var(--line);
    }}
    .mini-list {{
      margin: 0;
      padding-left: 18px;
      color: var(--muted);
    }}
    @media (max-width: 1180px) {{
      .hero, .main-grid {{ grid-template-columns: 1fr; }}
      .site-grid {{ grid-template-columns: 1fr; }}
      .physician-shell {{ grid-template-columns: 1fr; }}
    }}
    @media (max-width: 720px) {{
      .summary-grid, .global-grid, .input-grid, .site-outcomes, .physician-toolbar, .physician-metrics, .physician-edit-grid {{
        grid-template-columns: 1fr;
      }}
      .bar-row {{
        grid-template-columns: 1fr;
      }}
    }}
  </style>
</head>
<body>
  <div class="gate" id="gate">
    <div class="gate-card">
      <h2>Restricted View</h2>
      <p>Enter the shared password to view the TGH strategic modeling dashboard.</p>
      <div class="gate-field">
        <label for="gatePassword">Password</label>
        <input id="gatePassword" type="password" autocomplete="current-password">
      </div>
      <div class="gate-actions">
        <button id="gateSubmit" type="button">Open Dashboard</button>
      </div>
      <div class="gate-error" id="gateError"></div>
      <div class="gate-note">Lightweight page-level screen only. This is not secure document protection.</div>
    </div>
  </div>
  <div class="wrap">
    <section class="hero">
      <div class="panel">
        <div class="meta">Generated __GENERATED_AT__</div>
        <h1>TGH Strategic Modeling Dashboard</h1>
        <p>Adjust site-specific revenue, throughput, hours, and facility assumptions to see the portfolio impact immediately. This first version is built directly from the current ESI workbook snapshot.</p>
        <p class="meta">Source workbook: __SOURCE_WORKBOOK__</p>
        <div class="summary-grid" id="summaryGrid"></div>
        <div class="warning">
          Placeholder: operating margin currently includes only professional service fees as the modeled expense base at present.
        </div>
      </div>
      <div class="panel">
        <h2>How This Model Thinks</h2>
        <p>Professional revenue is driven by physician hours, encounters per hour, and NET APC. Facility revenue is driven by discharge rate and facility fee. Costs are separated into direct hourly costs and portfolio-level strategic cost buckets.</p>
        <p>That makes it easy to test ideas like shifting staffing, changing fee schedules, or pressure-testing margin under different contract assumptions.</p>
      </div>
    </section>

    <section class="main-grid">
      <div class="sidebar-stack">
        <div class="panel">
          <h2>Site Controls</h2>
          <div class="site-grid" id="siteGrid"></div>
        </div>
        <div class="panel">
          <h2>Physician & FTE Explorer</h2>
          <div id="physicianExplorer"></div>
        </div>
      </div>

      <div class="sidebar-stack">
        <div class="panel">
          <h2>Strategic Assumptions</h2>
          <div class="global-grid" id="globalControls"></div>
          <div class="action-row">
            <button id="resetButton" type="button">Reset To Baseline</button>
          </div>
        </div>
        <div class="panel">
          <h2>System View</h2>
          <table>
            <tbody id="systemTable"></tbody>
          </table>
        </div>
        <div class="panel">
          <h2>Revenue Mix by Site</h2>
          <div class="bars" id="revenueBars"></div>
        </div>
        <div class="panel">
          <h2>Model Notes</h2>
          <ul class="note-list" id="notesList"></ul>
          <div class="footer">Use this as a planning tool, not a replacement for the full contract workbook.</div>
        </div>
      </div>
    </section>
  </div>

  <script>
    const gatePasswordValue = '__ACCESS_PASSWORD__';
    const gateStorageKey = 'tgh-dashboard-gate';

    function unlockGate() {{
      document.getElementById('gate').classList.add('hidden');
    }}

    function checkGate() {{
      if (sessionStorage.getItem(gateStorageKey) === 'open') {{
        unlockGate();
      }}
    }}

    function submitGate() {{
      const input = document.getElementById('gatePassword');
      const error = document.getElementById('gateError');
      if (input.value === gatePasswordValue) {{
        sessionStorage.setItem(gateStorageKey, 'open');
        unlockGate();
        error.textContent = '';
        input.value = '';
        return;
      }}
      error.textContent = 'Incorrect password.';
    }}

    checkGate();
    document.getElementById('gateSubmit').addEventListener('click', submitGate);
    document.getElementById('gatePassword').addEventListener('keydown', event => {{
      if (event.key === 'Enter') {{
        submitGate();
      }}
    }});

    const baseModel = __PAYLOAD__;
    const numberFormat = new Intl.NumberFormat('en-US', {{ maximumFractionDigits: 0 }});
    const currencyFormat = new Intl.NumberFormat('en-US', {{
      style: 'currency',
      currency: 'USD',
      maximumFractionDigits: 0
    }});
    const percentFormat = new Intl.NumberFormat('en-US', {{
      style: 'percent',
      minimumFractionDigits: 1,
      maximumFractionDigits: 1
    }});
    const floatFormat = new Intl.NumberFormat('en-US', {{
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    }});

    const state = {{
      assumptions: clone(baseModel.assumptions),
      sites: baseModel.sites.map(site => ({
        ...clone(site),
        baseline: clone(site)
      })),
      physicians: baseModel.physicians.map(person => ({
        ...clone(person),
        baseline: clone(person)
      }))
    }};
    let selectedPhysicianIndex = 0;
    let physicianSearch = '';
    let physicianKindFilter = 'all';

    const globalFields = [
      ['mdCostPerHour', 'MD Cost / Hour', 0.01],
      ['appCostPerHour', 'Standard APP Cost / Hour', 0.01],
      ['northAppCostPerHour', 'North APP Cost / Hour', 0.01],
      ['overheadTotal', 'Overhead Total', 1],
      ['deanCapTotal', 'Dean Cap Total', 1],
      ['contractSubsidy', 'Contract Subsidy', 1],
      ['targetMargin', 'Target Margin', 0.001],
    ];

    const siteFields = [
      ['netApc', 'NET APC', 0.01],
      ['facilityFee', 'Facility Fee / Discharge', 0.01],
      ['physicianHours', 'Physician Hours', 1],
      ['appHours', 'APP Hours', 1],
      ['appCostPerHour', 'APP Cost / Hour', 0.01],
      ['encountersPerHour', 'Encounters / Hour', 0.01],
      ['dischargeRate', 'Discharge Rate', 0.001],
      ['rvuPerEncounter', 'RVU / Encounter', 0.01],
      ['dollarsPerRvu', '$ / RVU', 0.01],
    ];

    function clone(obj) {{
      return JSON.parse(JSON.stringify(obj));
    }}

    function formatValue(key, value) {{
      if (key.includes('Margin') || key.includes('Rate')) return percentFormat.format(value);
      if (key.includes('Hours')) return numberFormat.format(value);
      if (key === 'encountersPerHour' || key === 'rvuPerEncounter') return floatFormat.format(value);
      return currencyFormat.format(value);
    }}

    function recalcSite(site) {{
      const encounters = site.physicianHours * site.encountersPerHour;
      const rvus = encounters * site.rvuPerEncounter;
      const professionalRevenue = encounters * site.netApc;
      const discharges = encounters * site.dischargeRate;
      const facilityRevenue = discharges * site.facilityFee;
      const physicianCost = site.physicianHours * state.assumptions.mdCostPerHour;
      const appCost = site.appHours * site.appCostPerHour;
      return {{
        ...site,
        encounters,
        rvus,
        professionalRevenue,
        discharges,
        facilityRevenue,
        physicianCost,
        appCost,
        totalRevenue: professionalRevenue + facilityRevenue,
      }};
    }}

    function recalcSystem() {{
      const siteResults = state.sites.map(recalcSite);
      const totals = siteResults.reduce((acc, site) => {{
        acc.encounters += site.encounters;
        acc.rvus += site.rvus;
        acc.professionalRevenue += site.professionalRevenue;
        acc.facilityRevenue += site.facilityRevenue;
        acc.totalRevenue += site.totalRevenue;
        acc.discharges += site.discharges;
        acc.physicianHours += site.physicianHours;
        acc.appHours += site.appHours;
        acc.physicianCost += site.physicianCost;
        acc.appCost += site.appCost;
        return acc;
      }}, {{
        encounters: 0,
        rvus: 0,
        professionalRevenue: 0,
        facilityRevenue: 0,
        totalRevenue: 0,
        discharges: 0,
        physicianHours: 0,
        appHours: 0,
        physicianCost: 0,
        appCost: 0,
      }});

      totals.directCost = totals.physicianCost + totals.appCost;
      totals.totalCost = totals.directCost + state.assumptions.overheadTotal + state.assumptions.deanCapTotal;
      totals.operatingMargin = totals.totalRevenue - totals.totalCost;
      totals.operatingMarginPct = totals.totalRevenue ? totals.operatingMargin / totals.totalRevenue : 0;
      totals.targetMarginDollars = totals.totalRevenue * state.assumptions.targetMargin;
      totals.marginGap = totals.operatingMargin - totals.targetMarginDollars;
      totals.totalWithSubsidy = totals.totalRevenue + state.assumptions.contractSubsidy;
      totals.marginWithSubsidy = totals.totalWithSubsidy - totals.totalCost;
      totals.marginWithSubsidyPct = totals.totalWithSubsidy ? totals.marginWithSubsidy / totals.totalWithSubsidy : 0;
      return {{ siteResults, totals }};
    }}

    function renderSummary(totals) {{
      const items = [
        ['Professional Revenue', currencyFormat.format(totals.professionalRevenue), 'Collections-sensitive physician revenue'],
        ['Facility Revenue', currencyFormat.format(totals.facilityRevenue), 'Discharges x facility fee'],
        ['Operating Margin', currencyFormat.format(totals.operatingMargin), percentFormat.format(totals.operatingMarginPct)],
        ['Margin vs Target', currencyFormat.format(totals.marginGap), currencyFormat.format(totals.targetMarginDollars) + ' target'],
        ['Revenue + Subsidy', currencyFormat.format(totals.totalWithSubsidy), 'Includes fixed annual subsidy'],
        ['Margin + Subsidy', currencyFormat.format(totals.marginWithSubsidy), percentFormat.format(totals.marginWithSubsidyPct)],
      ];
      document.getElementById('summaryGrid').innerHTML = items.map(([label, value, subvalue]) => `
        <div class="metric">
          <div class="label">${{label}}</div>
          <div class="value">${{value}}</div>
          <div class="subvalue">${{subvalue}}</div>
        </div>
      `).join('');
    }}

    function renderGlobalControls() {{
      document.getElementById('globalControls').innerHTML = globalFields.map(([key, label, step]) => `
        <div>
          <label for="global-${{key}}">${{label}}</label>
          <input id="global-${{key}}" type="number" step="${{step}}" value="${{state.assumptions[key]}}">
        </div>
      `).join('');
      globalFields.forEach(([key]) => {{
        document.getElementById(`global-${{key}}`).addEventListener('input', event => {{
          state.assumptions[key] = Number(event.target.value || 0);
          if (key === 'appCostPerHour' || key === 'northAppCostPerHour') {{
            state.sites.forEach(site => {{
              const isNorth = ['Brooksville', 'Spring Hill', 'CRMC', 'CRFS'].includes(site.name);
              site.appCostPerHour = isNorth
                ? state.assumptions.northAppCostPerHour
                : state.assumptions.appCostPerHour;
            }});
          }}
          render();
        }});
      }});
    }}

    function controlBlock(siteIndex, site, key, label, step) {{
      const baseline = site.baseline[key];
      const numericBaseline = typeof baseline === 'number' ? baseline : 0;
      const sliderMin = Math.max(0, numericBaseline * 0.5);
      const sliderMax = Math.max(numericBaseline * 1.5, numericBaseline + step * 10, step * 100);
      return `
        <div class="control">
          <label for="site-${{siteIndex}}-${{key}}">${{label}}</label>
          <input id="site-${{siteIndex}}-${{key}}" type="number" step="${{step}}" value="${{site[key]}}">
          <input id="site-${{siteIndex}}-${{key}}-range" type="range" min="${{sliderMin}}" max="${{sliderMax}}" step="${{step}}" value="${{site[key]}}">
        </div>
      `;
    }}

    function bindSiteControls() {{
      state.sites.forEach((site, siteIndex) => {{
        siteFields.forEach(([key]) => {{
          const numberInput = document.getElementById(`site-${{siteIndex}}-${{key}}`);
          const rangeInput = document.getElementById(`site-${{siteIndex}}-${{key}}-range`);
          const sync = rawValue => {{
            const value = Number(rawValue || 0);
            site[key] = value;
            numberInput.value = value;
            rangeInput.value = value;
            render();
          }};
          numberInput.addEventListener('input', event => sync(event.target.value));
          rangeInput.addEventListener('input', event => sync(event.target.value));
        }});
      }});
    }}

    function renderSites(siteResults) {{
      document.getElementById('siteGrid').innerHTML = state.sites.map((site, siteIndex) => {{
        const result = siteResults[siteIndex];
        const deltaRevenue = result.totalRevenue - (site.baseline.professionalRevenue + site.baseline.facilityRevenue);
        const deltaClass = deltaRevenue >= 0 ? 'good' : 'bad';
        return `
          <article class="site-card">
            <header>
              <h3>${{site.name}}</h3>
              <div class="delta ${{deltaClass}}">${{currencyFormat.format(deltaRevenue)}} vs baseline</div>
            </header>
            <div class="input-grid">
              ${siteFields.map(([key, label, step]) => controlBlock(siteIndex, site, key, label, step)).join('')}
            </div>
            <div class="site-outcomes">
              <div>Encounters<strong>${{numberFormat.format(result.encounters)}}</strong></div>
              <div>Discharges<strong>${{numberFormat.format(result.discharges)}}</strong></div>
              <div>Professional Rev<strong>${{currencyFormat.format(result.professionalRevenue)}}</strong></div>
              <div>Facility Rev<strong>${{currencyFormat.format(result.facilityRevenue)}}</strong></div>
              <div>Direct Cost<strong>${{currencyFormat.format(result.physicianCost + result.appCost)}}</strong></div>
              <div>Total Site Rev<strong>${{currencyFormat.format(result.totalRevenue)}}</strong></div>
            </div>
          </article>
        `;
      }}).join('');
      bindSiteControls();
    }}

    function renderSystemTable(totals) {{
      const rows = [
        ['Physician Hours', numberFormat.format(totals.physicianHours)],
        ['APP Hours', numberFormat.format(totals.appHours)],
        ['Encounters', numberFormat.format(totals.encounters)],
        ['Discharges', numberFormat.format(totals.discharges)],
        ['Professional Revenue', currencyFormat.format(totals.professionalRevenue)],
        ['Facility Revenue', currencyFormat.format(totals.facilityRevenue)],
        ['Direct Physician Cost', currencyFormat.format(totals.physicianCost)],
        ['Direct APP Cost', currencyFormat.format(totals.appCost)],
        ['Overhead', currencyFormat.format(state.assumptions.overheadTotal)],
        ['Dean Cap', currencyFormat.format(state.assumptions.deanCapTotal)],
        ['Total Cost', currencyFormat.format(totals.totalCost)],
        ['Operating Margin %', percentFormat.format(totals.operatingMarginPct)],
      ];
      document.getElementById('systemTable').innerHTML = rows.map(([label, value]) => `
        <tr><td>${{label}}</td><td>${{value}}</td></tr>
      `).join('');
    }}

    function renderBars(siteResults) {{
      const maxRevenue = Math.max(...siteResults.map(site => site.totalRevenue), 1);
      document.getElementById('revenueBars').innerHTML = siteResults.map(site => `
        <div class="bar-row">
          <div>${{site.name}}</div>
          <div class="bar-track">
            <div class="bar-fill" style="width: ${(site.totalRevenue / maxRevenue) * 100}%"></div>
          </div>
          <div>${{currencyFormat.format(site.totalRevenue)}}</div>
        </div>
      `).join('');
    }}

    function physicianExpenseLineTotal(person) {{
      return [
        'baseSalaryExpense',
        'extraHoursExpense',
        'clinicalBenefits',
        'malCme',
        'deanTax',
        'departmentOverhead',
        'incentiveExpense',
        'signOnBonus'
      ].reduce((sum, key) => sum + Number(person[key] || 0), 0);
    }}

    function recalcPhysician(person) {{
      const lineExpense = physicianExpenseLineTotal(person);
      const totalExpense = lineExpense > 0 ? lineExpense : Number(person.totalExpense || 0);
      const funding = person.funding || {{}};
      const totalFunding = [
        'clinicalIncentives',
        'clinicalBase',
        'stipends',
        'umeGme',
        'otherUsf'
      ].reduce((sum, key) => sum + Number(funding[key] || 0), 0);
      return {{
        ...person,
        totalExpense,
        totalFunding,
        netPosition: totalFunding - totalExpense
      }};
    }}

    function physicianSummary() {{
      return state.physicians.map(recalcPhysician).reduce((acc, person) => {{
        acc.expense += person.totalExpense;
        acc.funding += person.totalFunding;
        acc.net += person.netPosition;
        if (person.kind === 'Generic FTE') acc.generic += 1;
        if (person.kind === 'Named Physician') acc.named += 1;
        return acc;
      }}, {{ expense: 0, funding: 0, net: 0, named: 0, generic: 0 }});
    }}

    function physicianMatches(person, index) {{
      const query = physicianSearch.trim().toLowerCase();
      const kindMatches = physicianKindFilter === 'all' || person.kind === physicianKindFilter;
      const searchMatches = !query || person.name.toLowerCase().includes(query) || person.status.toLowerCase().includes(query);
      return kindMatches && searchMatches;
    }}

    function physicianInput(index, key, label, step = 1) {{
      const person = state.physicians[index];
      return `
        <div>
          <label for="phys-${{index}}-${{key}}">${{label}}</label>
          <input id="phys-${{index}}-${{key}}" type="number" step="${{step}}" value="${{Number(person[key] || 0)}}">
        </div>
      `;
    }}

    function physicianFundingInput(index, key, label, step = 1) {{
      const person = state.physicians[index];
      return `
        <div>
          <label for="phys-${{index}}-funding-${{key}}">${{label}}</label>
          <input id="phys-${{index}}-funding-${{key}}" type="number" step="${{step}}" value="${{Number((person.funding || {{}})[key] || 0)}}">
        </div>
      `;
    }}

    function bindPhysicianInputs(index) {{
      [
        'adminFte',
        'educationFte',
        'clinicalFte',
        'annualClinicalHours',
        'totalClinicalHours',
        'overContractHours',
        'baseSalaryExpense',
        'extraHoursExpense',
        'clinicalBenefits',
        'malCme',
        'deanTax',
        'departmentOverhead',
        'incentiveExpense',
        'signOnBonus',
        'totalExpense'
      ].forEach(key => {{
        const input = document.getElementById(`phys-${{index}}-${{key}}`);
        if (!input) return;
        input.addEventListener('input', event => {{
          state.physicians[index][key] = Number(event.target.value || 0);
          render();
        }});
      }});
      ['clinicalIncentives', 'clinicalBase', 'stipends', 'umeGme', 'otherUsf'].forEach(key => {{
        const input = document.getElementById(`phys-${{index}}-funding-${{key}}`);
        if (!input) return;
        input.addEventListener('input', event => {{
          state.physicians[index].funding[key] = Number(event.target.value || 0);
          render();
        }});
      }});
    }}

    function renderPhysicianExplorer() {{
      const summary = physicianSummary();
      const filtered = state.physicians
        .map((person, index) => ({{ person, index }}))
        .filter(({ person, index }) => physicianMatches(person, index));
      if (!filtered.some(item => item.index === selectedPhysicianIndex) && filtered.length) {{
        selectedPhysicianIndex = filtered[0].index;
      }}
      const selected = recalcPhysician(state.physicians[selectedPhysicianIndex] || state.physicians[0]);
      const selectedIndex = selectedPhysicianIndex;
      const stipends = selected.stipends || [];
      const shifts = Object.entries(selected.shiftHours || {{}}).filter(([, value]) => Number(value || 0));
      const historical = selected.historical || {{}};
      document.getElementById('physicianExplorer').innerHTML = `
        <div class="physician-metrics">
          <div class="compact-metric"><span>Named</span><strong>${{numberFormat.format(summary.named)}}</strong></div>
          <div class="compact-metric"><span>Generic FTE</span><strong>${{numberFormat.format(summary.generic)}}</strong></div>
          <div class="compact-metric"><span>Total Expense</span><strong>${{currencyFormat.format(summary.expense)}}</strong></div>
          <div class="compact-metric"><span>Net Position</span><strong class="${{summary.net >= 0 ? 'good' : 'bad'}}">${{currencyFormat.format(summary.net)}}</strong></div>
        </div>
        <div class="physician-toolbar">
          <input id="physicianSearch" type="search" placeholder="Search physician or FTE" value="${{physicianSearch}}">
          <select id="physicianKindFilter">
            <option value="all" ${{physicianKindFilter === 'all' ? 'selected' : ''}}>All rows</option>
            <option value="Named Physician" ${{physicianKindFilter === 'Named Physician' ? 'selected' : ''}}>Named physicians</option>
            <option value="Generic FTE" ${{physicianKindFilter === 'Generic FTE' ? 'selected' : ''}}>Generic FTE</option>
          </select>
        </div>
        <div class="physician-shell">
          <div class="physician-list">
            ${{filtered.map(({ person, index }) => {{
              const result = recalcPhysician(person);
              return `
                <button class="physician-button ${{index === selectedIndex ? 'active' : ''}}" type="button" data-phys-index="${{index}}">
                  ${{person.name}}
                  <small>${{person.kind}} · ${{person.status}} · ${{currencyFormat.format(result.netPosition)}}</small>
                </button>
              `;
            }}).join('') || '<p class="meta">No matching physicians or FTE rows.</p>'}}
          </div>
          <div class="physician-detail">
            <div class="physician-header">
              <div>
                <h3>${{selected.name}}</h3>
                <p class="meta">${{selected.kind}} · ${{selected.status}}</p>
              </div>
              <div class="delta ${{selected.netPosition >= 0 ? 'good' : 'bad'}}">${{currencyFormat.format(selected.netPosition)}} net</div>
            </div>
            <div class="physician-metrics">
              <div class="compact-metric"><span>Funding</span><strong>${{currencyFormat.format(selected.totalFunding)}}</strong></div>
              <div class="compact-metric"><span>Expense</span><strong>${{currencyFormat.format(selected.totalExpense)}}</strong></div>
              <div class="compact-metric"><span>Clinical Hours</span><strong>${{numberFormat.format(selected.totalClinicalHours)}}</strong></div>
              <div class="compact-metric"><span>Clinical FTE</span><strong>${{floatFormat.format(selected.clinicalFte)}}</strong></div>
            </div>
            <div class="detail-section">
              <h3>FTE & Cost Inputs</h3>
              <div class="physician-edit-grid">
                ${{physicianInput(selectedIndex, 'adminFte', 'Admin FTE', 0.01)}}
                ${{physicianInput(selectedIndex, 'educationFte', 'Education FTE', 0.01)}}
                ${{physicianInput(selectedIndex, 'clinicalFte', 'Clinical FTE', 0.01)}}
                ${{physicianInput(selectedIndex, 'annualClinicalHours', 'Annual Clinical Hours', 1)}}
                ${{physicianInput(selectedIndex, 'totalClinicalHours', 'Worked Clinical Hours', 1)}}
                ${{physicianInput(selectedIndex, 'overContractHours', 'Over Contract Hours', 1)}}
                ${{physicianInput(selectedIndex, 'baseSalaryExpense', 'Base Salary Expense', 1)}}
                ${{physicianInput(selectedIndex, 'extraHoursExpense', 'Extra Hours Expense', 1)}}
                ${{physicianInput(selectedIndex, 'clinicalBenefits', 'Clinical Benefits', 1)}}
                ${{physicianInput(selectedIndex, 'malCme', 'Mal + CME', 1)}}
                ${{physicianInput(selectedIndex, 'deanTax', 'Dean Tax', 1)}}
                ${{physicianInput(selectedIndex, 'departmentOverhead', 'Department OH', 1)}}
                ${{physicianInput(selectedIndex, 'incentiveExpense', 'Incentive Expense', 1)}}
                ${{physicianInput(selectedIndex, 'signOnBonus', 'Sign On Bonus', 1)}}
                ${{physicianInput(selectedIndex, 'totalExpense', 'Fallback Total Expense', 1)}}
              </div>
            </div>
            <div class="detail-section">
              <h3>Funding Inputs</h3>
              <div class="physician-edit-grid">
                ${{physicianFundingInput(selectedIndex, 'clinicalIncentives', 'TH Incentive Funding', 1)}}
                ${{physicianFundingInput(selectedIndex, 'clinicalBase', 'TH Base Funding', 1)}}
                ${{physicianFundingInput(selectedIndex, 'stipends', 'TH Stipends Funding', 1)}}
                ${{physicianFundingInput(selectedIndex, 'umeGme', 'UME / GME Funding', 1)}}
                ${{physicianFundingInput(selectedIndex, 'otherUsf', 'Other USF Funding', 1)}}
              </div>
            </div>
            <div class="detail-section">
              <h3>Workbook Detail</h3>
              <p class="meta">${{selected.fundingNotes || 'No specific GME/UME note in the workbook.'}}</p>
              <p class="meta">Historical RVUs: ${{numberFormat.format(historical.historicalRvus || 0)}} · RVUs/hour: ${{floatFormat.format(historical.rvusPerHour || 0)}} · Historical PIP: ${{currencyFormat.format(historical.pipTotal || 0)}}</p>
              <p class="meta">Shift hours: ${{shifts.map(([label, value]) => `${{label}} ${{numberFormat.format(value)}}`).join(' · ') || 'No shift-hour detail loaded.'}}</p>
              <ul class="mini-list">
                ${{stipends.map(item => `<li>${{item.description}}: ${{currencyFormat.format(item.amount || 0)}}</li>`).join('') || '<li>No stipend line items loaded.</li>'}}
              </ul>
            </div>
          </div>
        </div>
      `;
      document.getElementById('physicianSearch').addEventListener('input', event => {{
        physicianSearch = event.target.value;
        render();
      }});
      document.getElementById('physicianKindFilter').addEventListener('change', event => {{
        physicianKindFilter = event.target.value;
        render();
      }});
      document.querySelectorAll('[data-phys-index]').forEach(button => {{
        button.addEventListener('click', () => {{
          selectedPhysicianIndex = Number(button.dataset.physIndex);
          render();
        }});
      }});
      bindPhysicianInputs(selectedIndex);
    }}

    function renderNotes() {{
      document.getElementById('notesList').innerHTML = baseModel.notes.map(note => `<li>${{note}}</li>`).join('');
    }}

    function resetModel() {{
      state.assumptions = clone(baseModel.assumptions);
      state.sites = baseModel.sites.map(site => ({
        ...clone(site),
        baseline: clone(site)
      }));
      state.physicians = baseModel.physicians.map(person => ({
        ...clone(person),
        baseline: clone(person)
      }));
      renderGlobalControls();
      render();
    }}

    function render() {{
      const {{ siteResults, totals }} = recalcSystem();
      renderSummary(totals);
      renderSites(siteResults);
      renderSystemTable(totals);
      renderBars(siteResults);
      renderPhysicianExplorer();
      renderNotes();
    }}

    renderGlobalControls();
    document.getElementById('resetButton').addEventListener('click', resetModel);
    render();
  </script>
</body>
</html>
"""
    template = template.replace("{{", "{").replace("}}", "}")
    return (
        template.replace("__PAYLOAD__", payload)
        .replace("__GENERATED_AT__", generated_at)
        .replace("__SOURCE_WORKBOOK__", source_workbook)
        .replace("__ACCESS_PASSWORD__", ACCESS_PASSWORD)
    )


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate a standalone TGH strategic modeling dashboard."
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=DEFAULT_INPUT,
        help=f"Workbook path (default: {DEFAULT_INPUT})",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help=f"Output HTML path (default: {DEFAULT_OUTPUT})",
    )
    parser.add_argument(
        "--physician-input",
        type=Path,
        default=DEFAULT_PHYSICIAN_INPUT,
        help=f"FY2027 physician workbook path (default: {DEFAULT_PHYSICIAN_INPUT})",
    )
    return parser.parse_args(argv)


def main(argv: list[str]) -> int:
    args = parse_args(argv)
    if not args.input.exists():
        print(f"Workbook not found: {args.input}", file=sys.stderr)
        return 1
    model_data = extract_model_data(args.input, args.physician_input)
    args.output.write_text(build_html(model_data), encoding="utf-8")
    print(f"Wrote dashboard to {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
