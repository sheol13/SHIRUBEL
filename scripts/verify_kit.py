#!/usr/bin/env python3
"""SHIRUBEL 整合性・リンク・XLSX/CSV 自動検証スクリプト。"""

from __future__ import annotations

import csv
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent

EXPECTED_FILES = [
    "README.md",
    "docs/01_standards-overview.md",
    "docs/02_process-matrix.md",
    "docs/03_domain-tailoring-guide.md",
    "docs/04_acceptance-criteria.md",
    "spreadsheets/embedded_sw_process_matrix.csv",
    "spreadsheets/embedded_sw_process_matrix.xlsx",
    "templates/README.md",
    "templates/01_planning/TPL-01_SW-Development-Plan.md",
    "templates/01_planning/TPL-02_Safety-and-QA-Plan.md",
    "templates/01_planning/TPL-03_Config-and-Change-Mgmt-Plan.md",
    "templates/01_planning/TPL-04_Tool-Qualification-Package.md",
    "templates/01_planning/TPL-05_Hazard-and-Risk-Analysis.md",
    "templates/01_planning/TPL-06_Cybersecurity-TARA.md",
    "templates/02_requirements/TPL-07_System-SW-Allocation-and-HSI.md",
    "templates/02_requirements/TPL-08_Env-EMC-Radiation-FDIR-Spec.md",
    "templates/02_requirements/TPL-09_SOUP-OSS-Evaluation-and-SBOM.md",
    "templates/02_requirements/TPL-10_SW-Requirements-Spec.md",
    "templates/02_requirements/TPL-11_Traceability-Matrix.md",
    "templates/03_design/TPL-12_SW-Architecture-Design.md",
    "templates/03_design/TPL-13_SW-Safety-Analysis-FMEA-DFA.md",
    "templates/03_design/TPL-14_SW-Detailed-Design.md",
    "templates/04_implementation_unit_test/TPL-15_Coding-Standard-and-Static-Analysis.md",
    "templates/04_implementation_unit_test/TPL-16_SW-Unit-Test-and-Coverage.md",
    "templates/05_integration_qualification/TPL-17_SW-Integration-and-Qual-Test.md",
    "templates/05_integration_qualification/TPL-18_Security-Verification-Report.md",
    "templates/05_integration_qualification/TPL-19_HWSW-FaultInjection-Env-Test.md",
    "templates/06_validation_release/TPL-20_Safety-Case-and-SAS.md",
    "templates/06_validation_release/TPL-21_Independent-Audit-Record.md",
    "templates/06_validation_release/TPL-22_SW-Release-and-PostMarket-Ops.md",
    "scripts/generate_matrix_and_xlsx.py",
    "scripts/verify_kit.py",
]

NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def check_files_and_templates(errors: list[str]) -> None:
    for rel in EXPECTED_FILES:
        p = ROOT_DIR / rel
        if not p.is_file():
            errors.append(f"MISSING FILE: {rel}")
        elif p.stat().st_size == 0:
            errors.append(f"EMPTY FILE: {rel}")

    # Template quality checks
    for rel in EXPECTED_FILES:
        if rel.startswith("templates/") and rel.endswith(".md") and rel != "templates/README.md":
            p = ROOT_DIR / rel
            if not p.is_file():
                continue
            text = p.read_text(encoding="utf-8")
            lines = text.splitlines()
            if len(lines) < 70:
                errors.append(f"TEMPLATE TOO SHORT ({len(lines)} lines < 70): {rel}")
            if "文書管理メタデータ" not in text:
                errors.append(f"TEMPLATE MISSING METADATA TABLE: {rel}")
            if "チェックリスト" not in text:
                errors.append(f"TEMPLATE MISSING CHECKLIST: {rel}")


def check_acceptance_criteria_and_md_matrix(errors: list[str]) -> list[str]:
    ac_path = ROOT_DIR / "docs/04_acceptance-criteria.md"
    ac_text = ac_path.read_text(encoding="utf-8")
    for i in range(1, 29):
        pid = f"P{i:02d}"
        anchor = f'<a id="{pid.lower()}"></a>'
        if anchor not in ac_text or f"### {pid}:" not in ac_text:
            errors.append(f"ACCEPTANCE CRITERIA MISSING SECTION/ANCHOR: {pid}")

    md_path = ROOT_DIR / "docs/02_process-matrix.md"
    md_text = md_path.read_text(encoding="utf-8")
    md_pids: list[str] = []
    for line in md_text.splitlines():
        if re.match(r"^\|\s*\d{2}\s*\|\s*P\d{2}\s*\|", line):
            cols = [c.strip() for c in line.strip("|").split("|")]
            if len(cols) != 20:
                errors.append(f"MD MATRIX COLUMN COUNT != 20 ({len(cols)}): {line[:60]}")
            md_pids.append(cols[1])
            for idx, val in enumerate(cols):
                if not val:
                    errors.append(f"MD MATRIX EMPTY CELL at {cols[1]} col {idx+1}")
    if len(md_pids) != 28:
        errors.append(f"MD MATRIX ROW COUNT != 28 ({len(md_pids)})")
    return md_pids


def check_csv(errors: list[str]) -> list[list[str]]:
    csv_path = ROOT_DIR / "spreadsheets/embedded_sw_process_matrix.csv"
    raw = csv_path.read_bytes()
    if not raw.startswith(b"\xef\xbb\xbf"):
        errors.append("CSV MISSING UTF-8 BOM")
    text = raw.decode("utf-8-sig")
    rows = list(csv.reader(text.splitlines()))
    if len(rows) != 29:
        errors.append(f"CSV ROW COUNT != 29 ({len(rows)})")
    for r_idx, row in enumerate(rows, start=1):
        if len(row) != 20:
            errors.append(f"CSV ROW {r_idx} COLUMN COUNT != 20 ({len(row)})")
        for c_idx, cell in enumerate(row, start=1):
            if not cell.strip():
                errors.append(f"CSV EMPTY CELL at row {r_idx} col {c_idx}")
    return rows


def check_xlsx(errors: list[str], csv_rows: list[list[str]]) -> None:
    xlsx_path = ROOT_DIR / "spreadsheets/embedded_sw_process_matrix.xlsx"
    if not zipfile.is_zipfile(xlsx_path):
        errors.append("XLSX IS NOT A VALID ZIP FILE")
        return

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names = zf.namelist()
        for name in names:
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    ET.fromstring(zf.read(name))
                except ET.ParseError as exc:
                    errors.append(f"XLSX XML PARSE ERROR in {name}: {exc}")

        # Check styles.xml fills[0]=none, fills[1]=gray125
        styles_root = ET.fromstring(zf.read("xl/styles.xml"))
        fills = styles_root.find(f"{NS_MAIN}fills")
        if fills is None or len(list(fills)) < 2:
            errors.append("XLSX STYLES MISSING REQUIRED FILLS")
        else:
            fill_list = list(fills)
            pf0 = fill_list[0].find(f"{NS_MAIN}patternFill")
            pf1 = fill_list[1].find(f"{NS_MAIN}patternFill")
            if pf0 is None or pf0.attrib.get("patternType") != "none":
                errors.append("XLSX STYLES fills[0] IS NOT patternType='none'")
            if pf1 is None or pf1.attrib.get("patternType") != "gray125":
                errors.append("XLSX STYLES fills[1] IS NOT patternType='gray125'")

        # Check workbook has 4 sheets
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets = wb_root.findall(f".//{NS_MAIN}sheet")
        if len(sheets) != 4:
            errors.append(f"XLSX SHEET COUNT != 4 ({len(sheets)})")

        # Compare Sheet 1 data rows against CSV
        s1_root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        s1_rows_el = s1_root.findall(f".//{NS_MAIN}sheetData/{NS_MAIN}row")
        if len(s1_rows_el) != 29:
            errors.append(f"XLSX SHEET1 ROW COUNT != 29 ({len(s1_rows_el)})")
        else:
            for r_i, row_el in enumerate(s1_rows_el):
                cells = row_el.findall(f"{NS_MAIN}c")
                if len(cells) != 20:
                    errors.append(f"XLSX SHEET1 ROW {r_i+1} CELL COUNT != 20 ({len(cells)})")
                    continue
                if r_i < len(csv_rows):
                    for c_i, cell_el in enumerate(cells):
                        t_el = cell_el.find(f"{NS_MAIN}is/{NS_MAIN}t")
                        val = t_el.text if (t_el is not None and t_el.text is not None) else ""
                        if val != csv_rows[r_i][c_i]:
                            errors.append(f"XLSX vs CSV MISMATCH at R{r_i+1}C{c_i+1}")


def check_markdown_links(errors: list[str]) -> None:
    link_re = re.compile(r"\[[^\]]+\]\(([^)]+)\)")
    for md_file in ROOT_DIR.rglob("*.md"):
        text = md_file.read_text(encoding="utf-8")
        # Strip fenced code blocks to avoid false positives
        cleaned = re.sub(r"```.*?```", "", text, flags=re.DOTALL)
        for match in link_re.finditer(cleaned):
            target = match.group(1).strip()
            if target.startswith(("http://", "https://", "mailto:")):
                continue
            path_part, _, anchor_part = target.partition("#")
            if not path_part:
                target_file = md_file
            else:
                target_file = (md_file.parent / path_part).resolve()
            if not target_file.exists():
                errors.append(f"BROKEN LINK in {md_file.relative_to(ROOT_DIR)}: {target}")
                continue
            if anchor_part and target_file.suffix.lower() == ".md":
                t_text = target_file.read_text(encoding="utf-8")
                if f'id="{anchor_part}"' not in t_text and f"id='{anchor_part}'" not in t_text:
                    # Also allow github-style heading slug fallback check
                    headings = re.findall(r"^#+\s+(.+)$", t_text, flags=re.MULTILINE)
                    slugs = [
                        re.sub(r"[^\w\s-]", "", h.lower()).strip().replace(" ", "-")
                        for h in headings
                    ]
                    if anchor_part.lower() not in slugs:
                        errors.append(
                            f"BROKEN ANCHOR in {md_file.relative_to(ROOT_DIR)}: {target}"
                        )


def main() -> int:
    errors: list[str] = []
    check_files_and_templates(errors)
    md_pids = check_acceptance_criteria_and_md_matrix(errors)
    csv_rows = check_csv(errors)
    if len(csv_rows) == 29 and len(md_pids) == 28:
        csv_pids = [r[1] for r in csv_rows[1:]]
        if csv_pids != md_pids:
            errors.append(f"PID MISMATCH MD vs CSV: {md_pids} != {csv_pids}")
    check_xlsx(errors, csv_rows)
    check_markdown_links(errors)

    if errors:
        print("VERIFICATION FAILED:")
        for e in errors:
            print(f"  - {e}")
        return 1

    print(f"ALL CHECKS PASS ({len(EXPECTED_FILES)} files, 28 processes, 22 templates, CSV/XLSX/MD synced, 0 broken links).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
