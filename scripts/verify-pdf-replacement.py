"""Check the pdf-replace*.spec.ts Playwright JSON with pypdf and Poppler."""
import base64
from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys

from pypdf import PdfReader, PdfWriter


def attachments(suite):
    for child in suite.get("suites", []):
        yield from attachments(child)
    for spec in suite.get("specs", []):
        if not spec["file"].split("/")[-1].startswith("pdf-replace"):
            continue
        for test in spec["tests"]:
            result = test["results"][-1]
            assert result["status"] == "passed", spec["title"]
            for item in result["attachments"]:
                if item["contentType"] == "application/pdf":
                    yield item["name"], base64.b64decode(item["body"], validate=True)



def raster(data, page=1, hide=False):
    args = ["pdftoppm", "-r", "72", "-f", str(page), "-singlefile", "-gray"]
    if hide:
        args.append("-hide-annotations")
    result = subprocess.run(args + ["-"], input=data, stdout=subprocess.PIPE, check=True, timeout=60)
    magic, size, peak, pixels = result.stdout.split(b"\n", 3)
    assert (magic, size, peak) == (b"P5", b"420 560", b"255")
    assert len(pixels) == 420 * 560
    return pixels


def ink(pixels, rect):
    left, bottom, right, top = rect
    return sum(
        pixels[y * 420 + x] < 200
        for x in range(left + 3, right - 3)
        for y in range(560 - top + 3, 560 - bottom - 3)
    )


def values(reader):
    return {key: field["/V"] for key, field in reader.get_fields().items()}


def check_form(data):
    pdf = PdfReader(BytesIO(data), strict=True)
    original = dict(customer="Taylor", approved="/Yes", region="E", plan="/A", office="上海")
    assert values(pdf) == original
    root = pdf.root_object
    assert "/OpenAction" not in root and "/Names" not in root
    fields = {f.get_object()["/T"]: f.get_object() for f in root["/AcroForm"]["/Fields"]}
    assert all("/AA" not in f and "/A" not in f for f in fields.values())
    assert fields["customer"]["/MaxLen"] == 40
    assert fields["customer"]["/Ff"] == 2 and fields["office"]["/Ff"] == 1
    assert fields["region"]["/Opt"] == [["E", "East"], ["W", "West"]]
    assert fields["region"]["/Ff"] == 131072 and fields["plan"]["/Ff"] == 32768
    for number, page in enumerate(pdf.pages, 1):
        visible, background = raster(data, number), raster(data, number, hide=True)
        widgets = [a.get_object() for a in page["/Annots"]]
        assert len(widgets) == (5 if number == 1 else 1)
        for w in widgets:
            assert w["/Subtype"] == "/Widget" and "/AA" not in w and "/A" not in w
            rect = tuple(map(int, w["/Rect"]))
            assert not ink(background, rect), ("old value baked into page", rect)
            assert bool(ink(visible, rect)) == (w.get("/AS") != "/Off"), rect
    writer = PdfWriter(clone_from=pdf)
    changes = dict(customer="Morgan", approved="/Off", region="W", plan="/B")
    writer.update_page_form_field_values(writer.pages[0], changes, auto_regenerate=False)
    out = BytesIO()
    writer.write(out)
    edited = PdfReader(out, strict=True)
    assert values(edited) == {**original, **changes}
    states = [w.get_object().get("/AS") for w in edited.pages[0]["/Annots"]]
    assert states == [None, "/Off", None, "/Off", "/B"]
    modified = raster(out.getvalue())
    assert ink(modified, (55, 348, 300, 376))
    assert not ink(modified, (55, 284, 75, 304))
    assert not ink(modified, (55, 168, 75, 188))
    assert ink(modified, (100, 168, 120, 188))


def main():
    if not __debug__ or len(sys.argv) == 1:
        raise SystemExit("usage: python3 scripts/verify-pdf-replacement.py results.json [...]")
    files = dict(item for path in sys.argv[1:] for item in attachments(json.loads(Path(path).read_text())))
    expected = {
        "changed.pdf": ["采购 2026", "", ""],
        "searchable.pdf": ["采购 2026\nAgentBuff Office", "Delivery\nAgentBuff Office", "Settlement\nAgentBuff Office"],
        "repeat.pdf": ["Procurement\nAgentBuff Office\n中间一处\nProcurement"],
        "form.pdf": ["订单", "Notes"],
        "saved.pdf": ["季度采购\nAgentBuff Office"],
        "edited.pdf": ["Budget"],
    }
    for name, lines in expected.items():
        reader = PdfReader(BytesIO(files[name]), strict=True)
        actual = [page.extract_text() for page in reader.pages]
        assert actual == lines, (name, actual)
        fonts = reader.pages[0]["/Resources"]["/Font"]
        visible = set()
        for font in fonts.values():
            f = font.get_object()
            assert f["/Subtype"] == "/Type3"
            assert b"beginbfchar" in f["/ToUnicode"].get_data()
            for key, code in f["/CharProcs"].items():
                if b" re\n" in code.get_object().get_data():
                    visible.add(key)
        assert visible, ("no embedded visible glyphs", name)
    assert ink(raster(files["repeat.pdf"]), (62, 309, 196, 341)), "invisible replacement"
    check_form(files["form.pdf"])
    print("PDF replacement passed: 6 files, 11 pages, 5 fields, independent edit and raster checks")


if __name__ == "__main__":
    main()
