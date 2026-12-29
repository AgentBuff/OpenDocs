"""Check only the synthetic inline-cell.docx attachment from a trusted Playwright run."""
import argparse
import base64
import io
import json
from pathlib import Path
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile


def require(value, message):
    if not value:
        raise ValueError(message)


def attachments(suites):
    for suite in suites:
        yield from attachments(suite.get("suites", []))
        for spec in suite.get("specs", []):
            if not spec["file"].endswith("document/context-actions.spec.ts"):
                continue
            for test in spec["tests"]:
                for result in test["results"]:
                    for item in result["attachments"]:
                        if item["name"] == "inline-cell.docx":
                            require(len(test["results"]) == 1 and result["status"] == "passed"
                                    and result["retry"] == 0, "单元格图片用例未首次通过")
                            yield base64.b64decode(item["body"], validate=True)


def verify_word(data):
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))
        media = [name for name in archive.namelist() if name.startswith("word/media/")]
        require(media and all(archive.read(name).startswith(b"\x89PNG") for name in media), "图片资源丢失")
    cells = root.findall(".//{*}tc")
    require(len(cells) == 2 and not cells[1].findall(".//{*}drawing"), "图片移出原单元格")
    chunks = []
    ids = set()
    for node in cells[0].iter():
        local = node.tag.split("}")[-1]
        if local == "t":
            chunks.append(node.text or "")
        elif local == "docPr":
            ids.add(node.attrib["id"])
            chunks.append("[" + node.attrib["descr"] + "]")
    require(len(ids) == 2 and "".join(chunks) == "甲🙂[首图]中[次图]尾", "文字、替代文本或对象次序变化")
    require(len(root.findall(".//{*}inline")) == 2, "图片未保持行内布局")
    for size in cells[0].findall(".//{*}inline/{*}extent"):
        for key, pixels in [("cx", 60), ("cy", 30)]:
            require(abs(int(size.attrib[key]) / 9525 - pixels) < 1, "图片尺寸变化")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path)
    parser.add_argument("--soffice", default=shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice")
    args = parser.parse_args()
    files = list(attachments(json.loads(args.report.read_bytes())["suites"]))
    require(len(files) == 1, "需要一份合成的单元格图片导出文件")
    verify_word(files[0])
    with tempfile.TemporaryDirectory(prefix="docs-inline-") as tmp:
        root = Path(tmp)
        source = root / "inline-cell.docx"
        source.write_bytes(files[0])
        output = root / "converted"
        output.mkdir()
        for target in ("odt", "docx"):
            subprocess.run([args.soffice, "-env:UserInstallation=" + (root / "profile").as_uri(),
                            "--headless", "--convert-to", target, "--outdir", str(output), str(source)],
                           timeout=120, check=True)
            source = output / ("inline-cell." + target)
        verify_word(source.read_bytes())
    print("DOCX → ODT → DOCX 单元格图片、尺寸、位置、替代文本和 Unicode 字符检查通过")


if __name__ == "__main__":
    main()
