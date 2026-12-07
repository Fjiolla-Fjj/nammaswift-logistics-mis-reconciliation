"""Render the README screenshots from the recalculated Excel workbook.

Needs LibreOffice (soffice) and poppler (pdftoppm, pdftotext) on PATH, plus Pillow.
    python scripts/render_images.py
The images are LibreOffice renderings of the workbook, so fonts and chart styling can
look slightly different in Excel. The numbers are the workbook's own calculated values.
"""
import shutil
import subprocess
import tempfile
from pathlib import Path

from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "excel" / "NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx"
PAGES = {  # title text on the page -> image name
    "Karnataka MIS Scorecard": "01_executive_summary.png",
    "Monthly trend, Karnataka total": "02_monthly_trend.png",
    "Operations vs Finance reconciliation": "03_reconciliation.png",
    "Data-quality log": "04_data_quality_log.png",
    "City x Month scorecard": "05_city_month.png",
}


def trim(img, pad=24):
    bg = Image.new(img.mode, img.size, (255, 255, 255))
    box = ImageChops.difference(img.convert("RGB"), bg.convert("RGB")).getbbox()
    if not box:
        return img
    l, t, r, b = box
    return img.crop((max(l - pad, 0), max(t - pad, 0), min(r + pad, img.width), min(b + pad, img.height)))


def main():
    out = ROOT / "images"
    out.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "wb.xlsx"
        shutil.copy(XLSX, src)
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, str(src)],
                       check=True, capture_output=True, timeout=300)
        pdf = Path(tmp) / "wb.pdf"
        done = set()
        for page in range(1, 12):
            text = subprocess.run(["pdftotext", "-f", str(page), "-l", str(page), "-layout", str(pdf), "-"],
                                  capture_output=True, text=True).stdout
            for title, name in PAGES.items():
                if title in text and name not in done:
                    prefix = Path(tmp) / f"p{page}"
                    subprocess.run(["pdftoppm", "-f", str(page), "-l", str(page), "-r", "130", "-png",
                                    "-singlefile", str(pdf), str(prefix)], check=True)
                    trim(Image.open(f"{prefix}.png")).save(out / name, optimize=True)
                    done.add(name)
                    print(f"page {page} -> images/{name}")


if __name__ == "__main__":
    main()
