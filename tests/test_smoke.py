"""Small end-to-end checks using only the synthetic example workbooks."""

from __future__ import annotations

import hashlib
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from copy import copy
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "TrgID_Sync.py"
EXE = os.environ.get("TRGID_SYNC_EXE")
COMMAND = [str(Path(EXE).resolve())] if EXE else [sys.executable, str(MAIN)]
EXAMPLES = (Path(COMMAND[0]).parent if EXE else ROOT) / "examples"
XML_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _subprocess_env(temp_root: Path) -> dict[str, str]:
    env = dict(os.environ)
    env.pop("PYTHONUTF8", None)
    env.pop("PYTHONIOENCODING", None)
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    env["TEMP"] = str(temp_root)
    env["TMP"] = str(temp_root)
    return env


def _run_cli(
    file_a: Path,
    sheet_a: str,
    file_b: Path,
    sheet_b: str,
    output_dir: Path,
    temp_root: Path,
    *options: str,
) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [
            *COMMAND,
            "--cli",
            str(file_a),
            sheet_a,
            str(file_b),
            sheet_b,
            "--out",
            str(output_dir),
            *options,
        ],
        cwd=ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8" if EXE else None,
        errors="replace",
        env=_subprocess_env(temp_root),
        check=False,
    )


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _ids_from_workbook(path: Path) -> list[str]:
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        sheet = workbook.active
        header_row = None
        id_column = None
        for row_number, row in enumerate(sheet.iter_rows(min_row=1, max_row=20), start=1):
            for column_number, cell in enumerate(row, start=1):
                if cell.value == "TrgID":
                    header_row, id_column = row_number, column_number
                    break
            if id_column is not None:
                break
        if id_column is None:
            raise AssertionError(f"TrgID header not found in {path.name}")
        ids = []
        for row in sheet.iter_rows(min_row=header_row + 1):
            cell = row[id_column - 1]
            if not isinstance(cell.value, str) or cell.number_format != "@":
                raise AssertionError(f"Expected a text ID at {cell.coordinate} in {path.name}")
            ids.append(cell.value)
        return ids
    finally:
        workbook.close()


def _remove_theme(source: Path, destination: Path) -> None:
    """Copy an XLSX while removing its theme part and package references."""
    with zipfile.ZipFile(source) as source_zip, zipfile.ZipFile(
        destination, "w", compression=zipfile.ZIP_DEFLATED
    ) as destination_zip:
        for info in source_zip.infolist():
            if info.filename == "xl/theme/theme1.xml":
                continue
            data = source_zip.read(info.filename)
            if info.filename == "xl/_rels/workbook.xml.rels":
                root = ET.fromstring(data)
                for child in list(root):
                    if child.get("Type", "").endswith("/theme"):
                        root.remove(child)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif info.filename == "[Content_Types].xml":
                root = ET.fromstring(data)
                for child in list(root):
                    if child.get("PartName") == "/xl/theme/theme1.xml":
                        root.remove(child)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            destination_zip.writestr(copy(info), data)


def _make_variant(source: Path, destination: Path, cell: str, value: object) -> None:
    workbook = load_workbook(source)
    try:
        sheet = workbook.active
        sheet[cell] = value
        if cell.startswith("A") or cell.startswith("C"):
            sheet[cell].number_format = "@"
        workbook.save(destination)
    finally:
        workbook.close()


def _make_formula_without_cache(source: Path, destination: Path) -> None:
    _make_variant(source, destination, "B2", "=1+1")


def _assert_no_formal_outputs(test_case: unittest.TestCase, output_dir: Path) -> None:
    test_case.assertEqual(list(output_dir.rglob("*.xlsx")), [])
    test_case.assertEqual(list(output_dir.glob("_tmp_*")), [])


class SmokeTest(unittest.TestCase):
    def test_environment_and_cli(self) -> None:
        with tempfile.TemporaryDirectory(prefix=".smoke-", dir=ROOT) as temporary:
            temporary_root = Path(temporary)
            environment = subprocess.run(
                [*COMMAND, "--check-env"],
                cwd=ROOT,
                capture_output=True,
                text=True,
                encoding="utf-8" if EXE else None,
                errors="replace",
                env=_subprocess_env(temporary_root),
                check=False,
            )
            self.assertEqual(environment.returncode, 0, environment.stdout + environment.stderr)

            input_a = EXAMPLES / "demo_a.xlsx"
            input_b = EXAMPLES / "demo_b.xlsx"
            before = {input_a: _sha256(input_a), input_b: _sha256(input_b)}
            expected_ids = [
                "90000000000000003",
                "90000000000000001",
                "90000000000000005",
                "90000000000000002",
            ]
            output_dir = temporary_root / "positive-output"
            result = _run_cli(input_a, "SheetA", input_b, "SheetB", output_dir, temporary_root)
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            self.assertIn("最终状态：PASS", result.stdout)
            candidates = sorted(
                (path for path in output_dir.rglob("*.xlsx") if "交集" in path.name),
                key=lambda path: path.name,
            )
            self.assertEqual(len(candidates), 2, sorted(path.name for path in candidates))
            for candidate in candidates:
                self.assertEqual(_ids_from_workbook(candidate), expected_ids)

        self.assertEqual({path: _sha256(path) for path in before}, before)

    def test_base_b_and_exclusive_rows(self) -> None:
        with tempfile.TemporaryDirectory(prefix=".smoke-", dir=ROOT) as temporary:
            root = Path(temporary)
            out = root / "result"
            result = _run_cli(
                EXAMPLES / "demo_a.xlsx", "SheetA", EXAMPLES / "demo_b.xlsx", "SheetB",
                out, root, "--base", "B", "--only-a", "--only-b",
            )
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            files = sorted(out.rglob("*.xlsx"))
            self.assertEqual(len(files), 4)
            for side, exclusive in (("A", [6, 7]), ("B", [4, 8])):
                for kind, suffixes in (("交集", [5, 2, 1, 3]), ("独有", exclusive)):
                    matches = [f for f in files if f.match(f"{side}_*_{kind}.xlsx")]
                    self.assertEqual(len(matches), 1)
                    self.assertEqual(_ids_from_workbook(matches[0]),
                                     [f"9000000000000000{i}" for i in suffixes])
            reports = list(out.rglob("匹配报告.txt"))
            self.assertEqual(len(reports), 1)
            self.assertIn("共同事件数量：4", reports[0].read_text(encoding="utf-8-sig"))

    def test_zero_intersection_without_report(self) -> None:
        with tempfile.TemporaryDirectory(prefix=".smoke-", dir=ROOT) as temporary:
            root = Path(temporary)
            out = root / "result"
            disjoint = root / "disjoint.xlsx"
            workbook = load_workbook(EXAMPLES / "demo_b.xlsx")
            try:
                for index, cell in enumerate(workbook.active["C"][1:], start=1):
                    cell.value = f"8000000000000000{index}"
                workbook.save(disjoint)
            finally:
                workbook.close()
            result = _run_cli(
                EXAMPLES / "demo_a.xlsx", "SheetA", disjoint, "SheetB", out, root, "--no-report",
            )
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            outputs = list(out.rglob("*.xlsx"))
            self.assertEqual(len(outputs), 2)
            for path in outputs:
                self.assertEqual(_ids_from_workbook(path), [])
            self.assertEqual(list(out.rglob("匹配报告.txt")), [])

    def test_no_theme_workbook_is_accepted(self) -> None:
        input_b = EXAMPLES / "demo_b.xlsx"
        with tempfile.TemporaryDirectory(prefix=".smoke-", dir=ROOT) as temporary:
            temporary_root = Path(temporary)
            no_theme_a = temporary_root / "no_theme_a.xlsx"
            _remove_theme(EXAMPLES / "demo_a.xlsx", no_theme_a)
            workbook = load_workbook(no_theme_a, read_only=True)
            try:
                self.assertIsNone(workbook.loaded_theme)
            finally:
                workbook.close()

            output_dir = temporary_root / "no-theme-output"
            result = _run_cli(no_theme_a, "SheetA", input_b, "SheetB", output_dir, temporary_root)
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            self.assertIn("最终状态：PASS", result.stdout)
            outputs = sorted(output_dir.rglob("*.xlsx"))
            self.assertEqual(len(outputs), 2)
            self.assertEqual(_ids_from_workbook(outputs[0]), [
                "90000000000000003",
                "90000000000000001",
                "90000000000000005",
                "90000000000000002",
            ])
            no_theme_output = next(path for path in outputs if path.name.startswith("A_"))
            output_workbook = load_workbook(no_theme_output, read_only=True)
            try:
                self.assertIsNone(output_workbook.loaded_theme)
            finally:
                output_workbook.close()

    def test_duplicate_id_is_rejected_without_formal_output(self) -> None:
        with tempfile.TemporaryDirectory(prefix=".smoke-", dir=ROOT) as temporary:
            temporary_root = Path(temporary)
            duplicate_a = temporary_root / "duplicate_a.xlsx"
            _make_variant(EXAMPLES / "demo_a.xlsx", duplicate_a, "A7", "90000000000000003")
            output_dir = temporary_root / "duplicate-output"
            result = _run_cli(
                duplicate_a,
                "SheetA",
                EXAMPLES / "demo_b.xlsx",
                "SheetB",
                output_dir,
                temporary_root,
            )
            self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
            self.assertIn("最终状态：FAIL", result.stdout)
            self.assertIn("重复", result.stdout)
            _assert_no_formal_outputs(self, output_dir)

    def test_invalid_id_is_rejected_without_formal_output(self) -> None:
        with tempfile.TemporaryDirectory(prefix=".smoke-", dir=ROOT) as temporary:
            temporary_root = Path(temporary)
            invalid_a = temporary_root / "invalid_a.xlsx"
            _make_variant(EXAMPLES / "demo_a.xlsx", invalid_a, "A7", "DEMO_001")
            output_dir = temporary_root / "invalid-output"
            result = _run_cli(
                invalid_a,
                "SheetA",
                EXAMPLES / "demo_b.xlsx",
                "SheetB",
                output_dir,
                temporary_root,
            )
            self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
            self.assertIn("最终状态：FAIL", result.stdout)
            self.assertIn("非法", result.stdout)
            _assert_no_formal_outputs(self, output_dir)

    def test_formula_without_cached_value_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory(prefix=".smoke-", dir=ROOT) as temporary:
            temporary_root = Path(temporary)
            formula_a = temporary_root / "formula_a.xlsx"
            _make_formula_without_cache(EXAMPLES / "demo_a.xlsx", formula_a)
            with zipfile.ZipFile(formula_a) as archive:
                sheet_xml = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            formula_cell = next(
                cell for cell in sheet_xml.iter(XML_MAIN + "c") if cell.get("r") == "B2"
            )
            self.assertIsNotNone(formula_cell.find(XML_MAIN + "f"))
            cached = formula_cell.find(XML_MAIN + "v")
            self.assertTrue(cached is None or not (cached.text or "").strip())

            output_dir = temporary_root / "formula-output"
            result = _run_cli(
                formula_a,
                "SheetA",
                EXAMPLES / "demo_b.xlsx",
                "SheetB",
                output_dir,
                temporary_root,
            )
            self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
            self.assertIn("最终状态：FAIL", result.stdout)
            self.assertIn("公式", result.stdout)
            _assert_no_formal_outputs(self, output_dir)


if __name__ == "__main__":
    unittest.main()
