"""Recalculate the trusted dynamic-arrays.xlsx Playwright fixture in LibreOffice Calc."""
import argparse
from pathlib import Path
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
from zipfile import ZipFile

SHEET = "xl/worksheets/sheet1.xml"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
EXPECTED = dict(
    E1=3, F1=30, E2=2, F2=10,  # FILTER and SORT
    E4=10, E5=20, E6=30,  # UNIQUE and SORT
    E8=3, E9=2, E10=1, E11=4,  # SORTBY with two keys
    G1=11, H1=9, I1=7, G2=5, H2=3, I2=1,  # SEQUENCE
    G4=1, H4=2, I4=3, G5=30, H5=10, I5=30,  # TRANSPOSE
    G7=40, G8=99,  # SUM and no matching rows
)


def remove_caches(source, target):
    with ZipFile(source) as original, ZipFile(target, "w") as copy:
        sheet = ET.fromstring(original.read(SHEET))
        formulas = {c.get("r") for c in sheet.iter(NS + "c") if c.find(NS + "f") is not None}
        if formulas != {"E1", "E4", "E8", "G1", "G4", "G7", "G8"}:
            raise ValueError("需要浏览器用例生成的七公式样本")
        for cell in sheet.iter(NS + "c"):
            if cell.get("r") in EXPECTED:
                for value in cell.findall(NS + "v"):
                    cell.remove(value)
        for name in original.namelist():
            copy.writestr(name, ET.tostring(sheet, encoding="utf-8") if name == SHEET else original.read(name))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--soffice", default=shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory(prefix="sheets-calc-") as tmp:
        root = Path(tmp)
        source = root / "recalculate.xlsx"
        output = root / "out"
        output.mkdir()
        remove_caches(args.workbook, source)
        subprocess.run([args.soffice, "-env:UserInstallation=" + (root / "profile").as_uri(),
                        "--headless", "--convert-to", "xlsx", "--outdir", str(output), str(source)],
                       timeout=120, check=True)
        with ZipFile(output / source.name) as result:
            sheet = ET.fromstring(result.read(SHEET))
            values = {c.get("r"): c.findtext(NS + "v") for c in sheet.iter(NS + "c")}
            for address, expected in EXPECTED.items():
                actual = values.get(address)
                if actual is None or float(actual) != expected:
                    raise ValueError(f"{address} 应为 {expected}，实际为 {actual}")
            print(f"LibreOffice Calc 重算通过，共 {len(EXPECTED)} 格")


if __name__ == "__main__":
    main()
