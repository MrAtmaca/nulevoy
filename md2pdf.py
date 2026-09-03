# -*- coding: utf-8 -*-
"""Конвертер отчётов Markdown -> PDF.

Печать выполняется headless-браузером (Edge/Chrome), поэтому кириллица,
широкие таблицы и переносы страниц отрабатывают так же, как при обычной
печати из браузера.

    python md2pdf.py "smeta_app/output/*.md"
    python md2pdf.py "902-ТУ. Отчет НДС 22%.md" -o pdf
    python md2pdf.py report.md --orientation portrait --keep-html
"""

import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import markdown

BROWSERS = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]

# Ширина таблицы, начиная с которой лист разворачивается в альбомный.
LANDSCAPE_MIN_COLS = 6

CSS = """
@page {{
    size: A4 {orientation};
    margin: 12mm 10mm 14mm 10mm;
}}
* {{ box-sizing: border-box; }}
body {{
    font-family: "Segoe UI", "DejaVu Sans", Arial, sans-serif;
    font-size: 9.5pt;
    line-height: 1.45;
    color: #14161a;
    margin: 0;
}}
h1 {{ font-size: 17pt; margin: 0 0 .6em; padding-bottom: .3em; border-bottom: 2px solid #c9663a; }}
h2 {{ font-size: 13pt; margin: 1.5em 0 .5em; color: #8a4526; }}
h3 {{ font-size: 11pt; margin: 1.2em 0 .4em; }}
h1, h2, h3, h4 {{ break-after: avoid; page-break-after: avoid; }}
p {{ margin: .5em 0; orphans: 3; widows: 3; }}
strong {{ color: #000; }}
code {{
    font-family: Consolas, "DejaVu Sans Mono", monospace;
    font-size: .88em;
    background: #f2f3f5;
    padding: .1em .3em;
    border-radius: 3px;
}}
pre {{
    background: #f6f7f9;
    border: 1px solid #dfe2e6;
    border-left: 3px solid #c9663a;
    border-radius: 4px;
    padding: .7em .9em;
    margin: .8em 0;
    white-space: pre-wrap;
    word-break: break-word;
    break-inside: avoid;
    page-break-inside: avoid;
}}
pre code {{ background: none; padding: 0; font-size: .85em; }}
table {{
    border-collapse: collapse;
    width: 100%;
    margin: .8em 0 1.2em;
    font-size: {table_font};
}}
thead {{ display: table-header-group; }}
tfoot {{ display: table-footer-group; }}
tr {{ break-inside: avoid; page-break-inside: avoid; }}
th, td {{
    border: 1px solid #c4c9d0;
    padding: 3.5px 5px;
    text-align: left;
    vertical-align: top;
    word-break: break-word;
    overflow-wrap: anywhere;
}}
th {{ background: #ececf0; font-weight: 600; }}
tbody tr:nth-child(even) {{ background: #fafafb; }}
blockquote {{
    margin: .8em 0;
    padding: .3em .9em;
    border-left: 3px solid #c9663a;
    background: #faf6f4;
    color: #3c4048;
}}
ul, ol {{ margin: .5em 0; padding-left: 1.6em; }}
li {{ margin: .18em 0; }}
hr {{ border: none; border-top: 1px solid #d5d8dd; margin: 1.2em 0; }}
"""

HTML = """<!doctype html>
<meta charset="utf-8">
<title>{title}</title>
<style>{css}</style>
{body}
"""


def find_browser():
    for name in ("chrome", "msedge"):
        found = shutil.which(name)
        if found:
            return found
    for path in BROWSERS:
        if os.path.exists(path):
            return path
    return None


def max_table_cols(md_text):
    """Наибольшее число колонок среди таблиц документа."""
    widest = 0
    for line in md_text.splitlines():
        stripped = line.strip()
        if stripped.startswith("|"):
            widest = max(widest, stripped.count("|") - 1)
    return widest


def build_html(md_path, orientation):
    md_text = md_path.read_text(encoding="utf-8")
    cols = max_table_cols(md_text)

    if orientation == "auto":
        orientation = "landscape" if cols >= LANDSCAPE_MIN_COLS else "portrait"

    # Чем шире таблица, тем мельче шрифт — иначе колонки не помещаются в лист.
    if cols >= 11:
        table_font = "7pt"
    elif cols >= 8:
        table_font = "7.8pt"
    elif cols >= 6:
        table_font = "8.5pt"
    else:
        table_font = "9pt"

    body = markdown.markdown(
        md_text,
        extensions=["tables", "fenced_code", "sane_lists"],
        output_format="html5",
    )
    css = CSS.format(orientation=orientation, table_font=table_font)
    return HTML.format(title=md_path.stem, css=css, body=body), orientation, cols


def convert(md_path, outdir, browser, orientation, keep_html):
    md_path = Path(md_path).resolve()
    out_pdf = Path(outdir).resolve() / (md_path.stem + ".pdf")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    html, used_orientation, cols = build_html(md_path, orientation)

    if keep_html:
        html_path = out_pdf.with_suffix(".html")
        html_path.write_text(html, encoding="utf-8")
        cleanup = None
    else:
        # Временный файл кладём рядом с PDF: путь короткий и без сюрпризов.
        fd, tmp = tempfile.mkstemp(suffix=".html", dir=str(out_pdf.parent))
        os.close(fd)
        html_path = Path(tmp)
        html_path.write_text(html, encoding="utf-8")
        cleanup = html_path

    profile = tempfile.mkdtemp(prefix="md2pdf-")
    try:
        proc = subprocess.run(
            [
                browser,
                "--headless=new",
                "--disable-gpu",
                "--no-sandbox",
                "--no-first-run",
                "--no-pdf-header-footer",
                # Данные отчёта не должны никуда уходить: браузеру запрещена
                # любая фоновая сетевая активность, он только печатает file://.
                "--disable-background-networking",
                "--disable-component-update",
                "--disable-default-apps",
                "--disable-extensions",
                "--disable-sync",
                "--no-default-browser-check",
                "--metrics-recording-only",
                f"--user-data-dir={profile}",
                f"--print-to-pdf={out_pdf}",
                html_path.as_uri(),
            ],
            capture_output=True,
            text=True,
            # Браузер пишет в stderr не в кодировке консоли — иначе UnicodeDecodeError.
            encoding="utf-8",
            errors="replace",
            timeout=180,
        )
    finally:
        shutil.rmtree(profile, ignore_errors=True)
        if cleanup:
            cleanup.unlink(missing_ok=True)

    if not out_pdf.exists():
        raise RuntimeError(
            f"браузер не создал PDF (код {proc.returncode})\n{proc.stderr.strip()[:600]}"
        )

    return out_pdf, used_orientation, cols


def main():
    ap = argparse.ArgumentParser(description="Markdown -> PDF")
    ap.add_argument("inputs", nargs="+", help="файлы .md или маски (*.md)")
    ap.add_argument("-o", "--outdir", default=None,
                    help="каталог для PDF (по умолчанию — рядом с .md)")
    ap.add_argument("--orientation", choices=["auto", "portrait", "landscape"],
                    default="auto", help="ориентация листа (по умолчанию auto)")
    ap.add_argument("--keep-html", action="store_true",
                    help="сохранить промежуточный .html рядом с PDF")
    args = ap.parse_args()

    browser = find_browser()
    if not browser:
        sys.exit("Не найден Chrome или Edge — печатать PDF нечем.")

    files = []
    for pattern in args.inputs:
        hits = glob.glob(pattern)
        if not hits:
            print(f"  пропуск: ничего не найдено — {pattern}")
        files.extend(hits)

    if not files:
        sys.exit("Нет входных файлов.")

    print(f"Браузер: {browser}\n")
    ok = 0
    for f in files:
        src = Path(f)
        outdir = args.outdir or src.parent
        try:
            pdf, orientation, cols = convert(src, outdir, browser,
                                             args.orientation, args.keep_html)
            size = pdf.stat().st_size / 1024
            print(f"  OK  {src.name}\n      -> {pdf}  ({size:.0f} КБ, {orientation}, макс. {cols} кол.)")
            ok += 1
        except Exception as exc:
            print(f"  ОШИБКА  {src.name}: {exc}")

    print(f"\nГотово: {ok} из {len(files)}.")
    return 0 if ok == len(files) else 1


if __name__ == "__main__":
    sys.exit(main())
