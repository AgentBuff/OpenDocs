"""Round-trip synthetic body-picture attachments from a trusted Playwright run."""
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


def pictures(suites, name):
    for suite in suites:
        yield from pictures(suite.get("suites", []), name)
        for spec in suite.get("specs", []):
            if not spec["file"].endswith("document/office-clipboard.spec.ts"):
                continue
            for test in spec["tests"]:
                for result in test["results"]:
                    for item in result["attachments"]:
                        if item["name"] != name:
                            continue
                        if len(test["results"]) != 1 or result["status"] != "passed" or result["retry"]:
                            raise ValueError("正文图片粘贴用例未首次通过")
                        yield spec["title"], base64.b64decode(item["body"], validate=True)


def verify(data, right):
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))
        media = [name for name in archive.namelist() if name.startswith("word/media/") and not name.endswith("/")]
        if len(media) != 1 or not archive.read(media[0]).startswith(b"\x89PNG"):
            raise ValueError("PNG 图片缺失或重复")
    paragraphs = root.findall("{*}body/{*}p")
    text = ["".join(t.text or "" for t in p.findall(".//{*}t")) for p in paragraphs]
    if text != ["a", "开头", "", "结尾", "f"] or len(root.findall(".//{*}drawing")) != 1:
        raise ValueError("正文或图片数量变化 " + repr(text))
    picture = paragraphs[2].find(".//{*}anchor" if right else ".//{*}inline")
    if picture is None or picture.find("{*}docPr").get("descr") != "图例":
        raise ValueError("图片位置或说明变化")
    for axis, target in [("cx", 96), ("cy", 48)]:
        measured = int(picture.find("{*}extent").get(axis)) / 9525
        if abs(measured - target) > 0.1:
            raise ValueError(f"{axis} 应为 {target}，实际为 {measured}")
    if right:
        horizontal = picture.find("{*}positionH")
        vertical = picture.find("{*}positionV")
        wrap = picture.find("{*}wrapSquare")
        if (horizontal is None or horizontal.get("relativeFrom") != "column"
                or horizontal.findtext("{*}align") != "right"
                or vertical is None or vertical.get("relativeFrom") != "paragraph"
                or vertical.findtext("{*}posOffset") != str(16 * 9525)
                or wrap is None or wrap.get("wrapText") != "left"):
            raise ValueError("右浮图的栏对齐、纵向偏移或文字环绕变化")
        return
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    props = paragraphs[2].find("{*}pPr")
    for tag, field, target in [("ind", "left", 32), ("spacing", "before", 16)]:
        element = props.find(ns + tag)
        raw = element.get(ns + field)
        if tag == "ind" and raw is None:
            raw = element.get(ns + "start")
        if raw is None or abs(int(raw) / 15 - target) > 0.1:
            raise ValueError(f"{tag} 应为 {target} 像素，实际为 {raw} twips")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path)
    parser.add_argument("--soffice", default=shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice")
    parser.add_argument("--right-wrap", action="store_true", help="额外核对两份 Writer 右浮图")
    args = parser.parse_args()
    suites = json.loads(args.report.read_bytes())["suites"]
    items = []
    for right in ([False, True] if args.right_wrap else [False]):
        name = "right-picture.docx" if right else "flow-picture.docx"
        samples = list(pictures(suites, name))
        if len(samples) != 2 or {title[:4] for title, _ in samples} != {"原生粘贴", "右键粘贴"}:
            raise ValueError(name + " 需要原生粘贴和右键粘贴各一份测试文件")
        items.extend((right, data) for _, data in samples)
    with tempfile.TemporaryDirectory(prefix="docs-pictures-") as tmp:
        root = Path(tmp)
        sources = []
        for index, (right, data) in enumerate(items):
            verify(data, right)
            source = root / f"picture-{index}.docx"
            source.write_bytes(data)
            sources.append(source)
        for target in ("odt", "docx"):
            output = root / target
            output.mkdir()
            subprocess.run([args.soffice, "-env:UserInstallation=" + (root / "profile").as_uri(),
                            "--headless", "--convert-to", target, "--outdir", str(output), *map(str, sources)],
                           timeout=120, check=True)
            sources = [output / (src.stem + "." + target) for src in sources]
        for source, (right, _) in zip(sources, items):
            verify(source.read_bytes(), right)
    print(f"{len(items)} 份图文样本，两条粘贴路径 DOCX → ODT → DOCX 正文、图片顺序、尺寸、段落偏移和替代文字通过")


if __name__ == "__main__":
    main()
