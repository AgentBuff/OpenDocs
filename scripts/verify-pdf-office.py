"""Round-trip only the six synthetic downloads from a trusted pdf-ruled.spec.ts report."""
import argparse
import base64
from collections import Counter
import json
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile

FORMATS = {"docx": "odt", "xlsx": "ods", "pptx": "odp"}
ODF_NS = "urn:oasis:names:tc:opendocument:xmlns:"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def downloads(suites):
    for suite in suites:
        yield from downloads(suite.get("suites", []))
        for spec in suite.get("specs", []):
            if not spec["file"].endswith("pdf-ruled.spec.ts"):
                continue
            for test in spec["tests"]:
                require(len(test["results"]) == 1 and test["results"][0]["status"] == "passed"
                        and test["results"][0]["retry"] == 0, "PDF 用例未首次通过")
                for item in test["results"][0]["attachments"]:
                    if re.fullmatch(r"(grids|rotated)\.(xlsx|docx|pptx)", item["name"]):
                        yield item["name"], base64.b64decode(item["body"], validate=True)


def verify(path):
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("content.xml"))
    words = "".join(root.itertext())
    multiple = path.stem == "grids"
    samples = (["First grid", "Second grid", "Third grid", "Between the tables", "End note",
                "Down", "Up", "00173", "=7+8", "-27"] if multiple else ["Inventory", "0017", "=2+3"])
    for text in samples:
        require(words.count(text) == (1 if multiple else 4), f"{path.name} 内容或次数不符 {text}")
    if path.suffix == ".odp":
        if multiple:
            for word, sign in [("Down", "-"), ("Up", "")]:
                frames = [n for n in root.iter() if "".join(n.itertext()) == word]
                require(any("rotate (" + sign + "1.570" in v for n in frames for v in n.attrib.values()),
                        f"{path.name} 方向不符 {word}")
        return
    tables = list(root.iter("{" + ODF_NS + "table:1.0}table"))
    expected = (3 if path.suffix == ".odt" else 1) if multiple else 4
    require(len(tables) == expected, f"{path.name} 表格数不符")
    cells = list(root.iter("{" + ODF_NS + "table:1.0}table-cell"))
    spans = Counter((k.split("}")[-1], int(v)) for cell in cells for k, v in cell.attrib.items()
                    if k.endswith(("-columns-spanned", "-rows-spanned")) and int(v) > 1)
    target = {("number-columns-spanned", 2): 3} if multiple else {
        ("number-columns-spanned", 3): 4, ("number-rows-spanned", 2): 4}
    require(spans == target, f"{path.name} 合并范围不符 {spans}")
    if path.suffix == ".ods":
        require(not any(k.endswith("}formula") for cell in cells for k in cell.attrib),
                f"{path.name} 公式样文本被执行")
    if multiple:
        styles = {v for n in root.iter() for k, v in n.attrib.items()
                  if k.endswith(("}rotation-angle", "}writing-mode"))}
        directions = {"tb-rl", "bt-lr"} if path.suffix == ".odt" else {"90", "270"}
        require(directions <= styles, f"{path.name} 缺少旋转方向")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path)
    parser.add_argument("--soffice", default=shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory(prefix="docs-office-") as tmp:
        directory = Path(tmp).resolve()
        for name, data in downloads(json.loads(args.report.read_text())["suites"]):
            with (directory / name).open("xb") as out:
                out.write(data)
        for source, target in FORMATS.items():
            inputs = [directory / f"{name}.{source}" for name in ("grids", "rotated")]
            require(all(path.is_file() for path in inputs), "缺少下载文件 " + source)
            subprocess.run([args.soffice, "-env:UserInstallation=" + (directory / "profile").as_uri(),
                            "--headless", "--convert-to", target, "--outdir", directory, *inputs],
                           check=True, timeout=90, stdout=subprocess.DEVNULL)
            for path in inputs:
                verify(path.with_suffix("." + target))
                print(path.name, "回读通过")


if __name__ == "__main__":
    main()
