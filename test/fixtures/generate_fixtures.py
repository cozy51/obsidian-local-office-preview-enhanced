"""Generates the test vault used by test/run-tests.mjs.

Requires: Python 3, XlsxWriter, LibreOffice (soffice) for legacy-format regression files.
Usage: python3 test/fixtures/generate_fixtures.py <output-vault-dir>
"""
import datetime
import os
import shutil
import subprocess
import sys
import zipfile

import xlsxwriter

HERE = os.path.dirname(os.path.abspath(__file__))
VBA_BIN = os.path.join(HERE, "vbaProject.bin")


def path(vault, *parts):
    full = os.path.join(vault, *parts)
    os.makedirs(os.path.dirname(full), exist_ok=True)
    return full


def basic_workbook(filename, with_vba=False, sheets=1):
    wb = xlsxwriter.Workbook(filename)
    if with_vba:
        wb.add_vba_project(VBA_BIN)
    merge = wb.add_format({"align": "center", "bold": True})
    date_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    for index in range(sheets):
        name = "Sheet1" if index == 0 else f"シート{index + 1}"
        ws = wb.add_worksheet(name)
        ws.write("A1", f"Header {index + 1}")
        ws.write("B1", "日本語の見出し")
        ws.write("A2", 123)
        ws.write("B2", 4.5)
        ws.write_boolean("C2", True)
        ws.write_formula("D2", "=A2*2", None, 246)
        ws.write_datetime("E2", datetime.datetime(2026, 1, 2), date_fmt)
        ws.merge_range("A4:C5", f"Merged {index + 1}", merge)
        ws.write("F10", "far cell")
    wb.close()


def big_workbook(filename, rows, cols):
    wb = xlsxwriter.Workbook(filename, {"constant_memory": True})
    wb.add_vba_project(VBA_BIN)
    ws = wb.add_worksheet("Big")
    for r in range(rows):
        for c in range(cols):
            if c % 3 == 0:
                ws.write_string(r, c, f"R{r + 1}C{c + 1} テキスト")
            else:
                ws.write_number(r, c, r * cols + c)
    wb.close()


def phonetic_workbook(filename):
    """xlsx/xlsm whose shared string has a Japanese phonetic guide (<rPh>)."""
    tmp = filename + ".tmp"
    wb = xlsxwriter.Workbook(tmp)
    ws = wb.add_worksheet("ふりがな")
    ws.write("A1", "東京")
    wb.close()
    with zipfile.ZipFile(tmp) as src, zipfile.ZipFile(filename, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "xl/sharedStrings.xml":
                data = data.decode("utf-8").replace(
                    "<si><t>東京</t></si>",
                    '<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh>'
                    '<phoneticPr fontId="1"/></si>',
                ).encode("utf-8")
            dst.writestr(item, data)
    os.remove(tmp)


def soffice_convert(src, target_ext, outdir):
    subprocess.run(
        ["soffice", "--headless", "--convert-to", target_ext, "--outdir", outdir, src],
        check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180,
    )


def main():
    vault = os.path.abspath(sys.argv[1])
    if os.path.exists(vault):
        shutil.rmtree(vault)
    os.makedirs(vault)

    # .xlsm variants
    basic_workbook(path(vault, "basic.xlsm"))
    basic_workbook(path(vault, "macro.xlsm"), with_vba=True)
    basic_workbook(path(vault, "multi-sheet.xlsm"), with_vba=True, sheets=3)
    basic_workbook(path(vault, "日本語フォルダ", "日本語ファイル名.xlsm"), with_vba=True)
    basic_workbook(path(vault, "folder with spaces & #", "file name (1) [x] 'q' %20 +#.xlsm"), with_vba=True)
    basic_workbook(path(vault, "UPPER CASE.XLSM"), with_vba=True)
    basic_workbook(path(vault, "OneDrive - Contoso", "Docs", "cloud.xlsm"), with_vba=True)
    phonetic_workbook(path(vault, "phonetic.xlsm"))
    big_workbook(path(vault, "big.xlsm"), 50000, 20)

    # Broken files
    with open(path(vault, "macro.xlsm"), "rb") as fh:
        good = fh.read()
    with open(path(vault, "broken", "truncated.xlsm"), "wb") as fh:
        fh.write(good[: len(good) // 2])
    with open(path(vault, "broken", "random.xlsm"), "wb") as fh:
        fh.write(os.urandom(4096))
    open(path(vault, "broken", "empty.xlsm"), "wb").close()
    with open(path(vault, "broken", "encrypted.xlsm"), "wb") as fh:
        fh.write(bytes([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]) + b"\0" * 1024)
    with zipfile.ZipFile(path(vault, "broken", "badxml.xlsm"), "w") as zf:
        zf.writestr("xl/workbook.xml", "<workbook><sheets><sheet name='a'")
        zf.writestr("xl/_rels/workbook.xml.rels", "<Relationships/>")

    # Regression files for the formats of the original plugin
    basic_workbook(path(vault, "regression", "basic.xlsx"), sheets=2)
    with open(path(vault, "regression", "note.txt"), "w", encoding="utf-8") as fh:
        fh.write("plain text 日本語\n")
    with open(path(vault, "regression", "app.log"), "w", encoding="utf-8") as fh:
        fh.write("2026-01-01 INFO started\n")
    soffice_convert(path(vault, "regression", "note.txt"), "docx:MS Word 2007 XML", path(vault, "regression"))
    soffice_convert(path(vault, "regression", "note.txt"), "doc:MS Word 97", path(vault, "regression"))
    soffice_convert(path(vault, "regression", "basic.xlsx"), "xls:MS Excel 97", path(vault, "regression"))
    from pptx import Presentation  # python-pptx
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Slide title"
    slide.placeholders[1].text = "Bullet 日本語"
    prs.save(path(vault, "regression", "deck.pptx"))
    soffice_convert(path(vault, "regression", "deck.pptx"), "ppt:MS PowerPoint 97", path(vault, "regression"))

    # Multi-page files for the inline preview (embed) tests
    os.makedirs(path(vault, "embed"), exist_ok=True)
    prs = Presentation()
    for number in range(1, 6):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = f"Embed slide {number}"
        slide.placeholders[1].text = f"ページ {number}"
    prs.save(path(vault, "embed", "slides.pptx"))
    basic_workbook(path(vault, "embed", "book.xlsx"), sheets=1)
    with open(path(vault, "embed", "マニュアル 1.pdf"), "wb") as fh:
        fh.write(b"%PDF-1.4\n%%EOF\n")
    with open(path(vault, "embed", "Embeds.md"), "w", encoding="utf-8") as fh:
        fh.write("![[slides.pptx]]\n![[book.xlsx|300]]\n")


if __name__ == "__main__":
    main()
