# -*- coding: utf-8 -*-
"""
Локальный веб-сервис заполнения сводной таблицы предложений.

ТОЛЬКО LOCALHOST. Сервер слушает 127.0.0.1 — извне недоступен.
Данные не покидают компьютер: нет внешних запросов, нет CDN, нет телеметрии.

Запуск:  python app.py        ->  http://127.0.0.1:5000
"""
from __future__ import annotations

import glob
import io
import os
import sys
import shutil
import tempfile
import traceback
import webbrowser
from datetime import datetime
from threading import Thread, Timer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# Windows konsolu cp1251/cp866 olabilir; kiril + cerceve karakterleri icin UTF-8.
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from flask import (Flask, request, render_template, send_file,
                   jsonify, abort, redirect, url_for)
from werkzeug.utils import secure_filename

import core

try:
    import md2pdf
except Exception:            # нет пакета markdown — работаем без выгрузки в PDF
    md2pdf = None

BASE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.join(BASE, "work")        # geçici çalışma alanı
OUTDIR = os.path.join(BASE, "output")    # hazır dosyalar
for d in (WORK, OUTDIR):
    os.makedirs(d, exist_ok=True)

HOST, PORT = "127.0.0.1", 5000
MAX_MB = 200

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_MB * 1024 * 1024

# son işlem sonucu (tek kullanıcılı yerel araç)
LAST: dict = {}
# yüklenen dosyalar hazır, enflasyon parametreleri bekleniyor (input adımı)
STAGE: dict = {}


# ------------------------------------------------------------ güvenlik: yerel
@app.before_request
def only_localhost():
    """Yalnızca bu bilgisayardan gelen istekleri kabul et."""
    if request.remote_addr not in ("127.0.0.1", "::1"):
        abort(403, "Доступ разрешён только с локального компьютера.")


@app.after_request
def no_store(resp):
    resp.headers["Cache-Control"] = "no-store"
    resp.headers["X-Content-Type-Options"] = "nosniff"
    # tamamen yerel: harici kaynak yüklenmesini tarayıcı düzeyinde de engelle
    resp.headers["Content-Security-Policy"] = (
        "default-src 'self'; style-src 'self' 'unsafe-inline'; "
        "script-src 'self' 'unsafe-inline'; img-src 'self' data:")
    return resp


# --------------------------------------------------------------------- yardımcı
def fmt(x, dash="—"):
    if x is None or isinstance(x, str):
        return x if isinstance(x, str) else dash
    return f"{x:,.2f}".replace(",", " ")


app.jinja_env.filters["money"] = fmt


def _clear(path):
    if os.path.isdir(path):
        shutil.rmtree(path, ignore_errors=True)
    os.makedirs(path, exist_ok=True)


def _inside(parent: str, path: str) -> bool:
    """path, parent klasörünün içinde mi? (silme kazasını önlemek için)"""
    try:
        parent = os.path.abspath(parent)
        return os.path.commonpath([parent, os.path.abspath(path)]) == parent
    except ValueError:                  # farklı sürücüler (C: vs D:)
        return False


def _guess_target() -> str:
    """Formda onerilecek svodnaya tablo yolu: $SMETA_TARGET > work/target > bos."""
    env = os.environ.get("SMETA_TARGET", "")
    if env and os.path.isfile(env):
        return env
    found = sorted(glob.glob(os.path.join(WORK, "target", "*.xlsx")))
    return found[0] if found else ""


def _guess_srcdir() -> str:
    """Formda onerilecek smeta klasoru: $SMETA_SOURCES > work/sources > bos."""
    env = os.environ.get("SMETA_SOURCES", "")
    if env and os.path.isdir(env):
        return env
    d = os.path.join(WORK, "sources")
    return d if glob.glob(os.path.join(d, "*.xlsx")) else ""


def _bg_prefill(bg: dict) -> dict:
    """Form kutularının ön dolgusu: varsayılan < tablo ipucu < BG_FORCED."""
    vals = {**core.BG_DEFAULTS, **(bg.get("hints") or {})}
    for k in core.BG_FORCED:                   # tablodakini yok say
        vals[k] = core.BG_DEFAULTS[k]
    return vals


def _stage_view() -> dict:
    """«Input adımı» ekranı için veriler: tespit edilen yıllar, gerekli oranlar."""
    files = STAGE.get("years", [])
    found = sorted({y["year"] for y in files if y["year"]})
    now = datetime.now()
    base = max(found + [now.year]) if found else now.year
    span = list(range(min(found), base + 1)) if found else [now.year]
    bg = STAGE.get("bg") or {"rows": [], "hints": {}}
    return {"files": files, "found": found, "base_year": base, "span": span,
            "unknown": [y for y in files if not y["year"]],
            "min_sim": int(STAGE.get("min_sim", 0.6) * 100),
            "max_use": STAGE.get("max_use", 12),
            "base_fraction": round(now.timetuple().tm_yday / 365 * 100),
            "cur_year": now.year,
            "bg_rows": bg.get("rows", []),
            # 6.0 -> «6» (в форме числа без лишнего .0); tablodan okunan
            # değerler varsayılanların üzerine yazar — BG_FORCED alanları hariç
            "bg_hints": {k: f"{v:g}" for k, v in _bg_prefill(bg).items()},
            "bg_vat": int(core.BG_VAT_DEFAULT * 100)}


def _finish(res: dict, out_x: str, out_m: str, min_sim: float, max_use: int):
    """Sonucu LAST'a yaz ve /result sayfasina yonlendir."""
    global LAST
    LAST = {
        "when": datetime.now().strftime("%d.%m.%Y %H:%M:%S"),
        "xlsx": os.path.basename(out_x),
        "md": os.path.basename(out_m),
        "stats": res["stats"],
        "totals": res["totals"],
        "cols": res["target_cols"],
        "yellow": res["yellow_cells"],
        "broken": res["broken_formulas"],
        "violations": res["violations"],
        "unmatched": res["unmatched"],
        "flags": res["flags"],
        "rows": res["rows"],
        "src_report": res["source_report"],
        "min_sim": int(min_sim * 100),
        "max_use": max_use,
        "new_vat": res.get("new_vat"),
        "idx": res.get("idx_stats"),
        "bg": res.get("bg"),
    }
    _prewarm_pdf(LAST["md"])
    return redirect(url_for("result"))


# ------------------------------------------------------------------- rotalar
@app.route("/")
def index():
    # varsayilan yollari oner; hicbiri yoksa alanlar bos kalir
    return render_template("index.html",
                           default_target=_guess_target(),
                           default_srcdir=_guess_srcdir(),
                           max_mb=MAX_MB, last=LAST)


@app.route("/process", methods=["POST"])
def process():
    """İki mod: yüklenen dosyalar veya diskteki yollar."""
    global LAST
    mode = request.form.get("mode", "upload")
    if mode == "staged":
        return _run_staged()
    try:
        min_sim = float(request.form.get("min_sim", 60)) / 100.0
        max_use = int(request.form.get("max_use", 12))
    except ValueError:
        return render_template("error.html", msg="Некорректные параметры."), 400
    min_sim = min(max(min_sim, 0.10), 1.0)
    max_use = min(max(max_use, 1), 100)

    tgt_dir = os.path.join(WORK, "target")
    src_dir = os.path.join(WORK, "sources")

    try:
        if mode == "paths":
            tpath = (request.form.get("target_path") or "").strip().strip('"')
            spath = (request.form.get("src_dir") or "").strip().strip('"')
            if not os.path.isfile(tpath):
                raise ValueError(f"Файл таблицы не найден:\n{tpath}")
            if not os.path.isdir(spath):
                raise ValueError(f"Папка со сметами не найдена:\n{spath}")
            # work/ TEMİZLİĞİ: bu modda smetalar yerinde okunur, work/sources'a
            # hiçbir şey kopyalanmaz — o klasöre DOKUNULMAZ. Yalnızca eski
            # hedef kopyası tazelenir; hedefin kendisi work/target içindeyse
            # (formda önerilen varsayılan yol) temizlik hiç yapılmaz, aksi
            # halde kendi girdimizi silmiş olurduk.
            if not _inside(WORK, tpath):
                _clear(tgt_dir)
            os.makedirs(tgt_dir, exist_ok=True)
            os.makedirs(src_dir, exist_ok=True)
            # orijinali korumak için kopya üzerinde çalış
            work_t = os.path.join(tgt_dir, os.path.basename(tpath))
            if os.path.abspath(work_t) != os.path.abspath(tpath):
                shutil.copy2(tpath, work_t)
            else:
                work_t = tpath          # zaten work/target içinde
            work_s = spath
            base_name = os.path.splitext(os.path.basename(tpath))[0]
        else:
            _clear(WORK)                # yükleme modu: her zaman temiz başla
            os.makedirs(tgt_dir, exist_ok=True)
            os.makedirs(src_dir, exist_ok=True)
            f = request.files.get("target_file")
            if not f or not f.filename:
                raise ValueError("Не выбран файл сводной таблицы.")
            if not f.filename.lower().endswith((".xlsx", ".xlsm")):
                raise ValueError("Таблица должна быть в формате .xlsx")
            tname = secure_filename(f.filename) or "target.xlsx"
            work_t = os.path.join(tgt_dir, tname)
            f.save(work_t)

            smetas = request.files.getlist("src_files")
            saved = 0
            for sf in smetas:
                if not sf or not sf.filename:
                    continue
                if not sf.filename.lower().endswith((".xlsx", ".xlsm")):
                    continue
                if os.path.basename(sf.filename).startswith("~$"):
                    continue
                nm = secure_filename(os.path.basename(sf.filename))
                sf.save(os.path.join(src_dir, nm))
                saved += 1
            if not saved:
                raise ValueError("Не выбрано ни одной сметы (.xlsx).")
            work_s = src_dir
            base_name = os.path.splitext(f.filename)[0]

        # --- input adımı: dosya adlarından yıllar tespit edilir ve işlem
        # başlamadan önce yıllık enflasyon oranları sorulur.
        STAGE.clear()
        STAGE.update({"target": work_t, "src": work_s, "base_name": base_name,
                      "min_sim": min_sim, "max_use": max_use,
                      "years": core.detect_years_in_dir(work_s),
                      # üç «Банковская гарантия …» kalemi + ön dolgu önerileri
                      "bg": core.scan_target_bg(work_t)})
        return render_template("years.html", **_stage_view())

    except Exception as e:
        tb = traceback.format_exc(limit=3)
        return render_template("error.html", msg=str(e), tb=tb), 400


def _run_staged():
    """İkinci adım: enflasyon oranları girildikten sonra hesabı çalıştır."""
    if not STAGE:
        return redirect(url_for("index"))
    try:
        skip = bool(request.form.get("skip"))
        inflation, overrides = {}, {}
        for k, v in request.form.items():
            v = (v or "").strip().replace(",", ".")
            if not v:
                continue
            if k.startswith("infl_"):
                inflation[int(k[5:])] = float(v)
            elif k.startswith("year_"):
                overrides[k[5:]] = int(float(v))
        base_year = int(request.form.get("base_year") or datetime.now().year)
        pos = float((request.form.get("offer_pos") or "0.5").replace(",", "."))
        pos = min(max(pos, 0.0), 1.0)
        frac = float((request.form.get("base_fraction") or "100").replace(",", ".")) / 100.0
        frac = min(max(frac, 0.0), 1.0)
        if skip:
            inflation = None

        # --- банковские гарантии: 6 параметров из формы
        bg = None
        if request.form.get("bg_on"):
            bg = core.bg_params({k: request.form.get("bg_" + k)
                                 for k in core.BG_FIELDS})
            if bg is None and (STAGE.get("bg") or {}).get("rows"):
                raise ValueError(
                    "В таблице найдены позиции банковских гарантий, но не "
                    "указана «Комиссия банка, % в год» — без неё стоимость БГ "
                    "рассчитать нельзя.\nЗаполните поле или снимите галочку "
                    "«Рассчитывать банковские гарантии по формуле» (тогда эти "
                    "позиции будут заполнены средней ценой по сметам).")

        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        tag = "" if skip else f"_ИНДЕКС{base_year}"
        base_name = STAGE["base_name"]
        out_x = os.path.join(OUTDIR, f"{base_name}_ЗАПОЛНЕНО{tag}_{stamp}.xlsx")
        out_m = os.path.join(OUTDIR, f"{base_name}_отчет{tag}_{stamp}.md")

        res = core.run(STAGE["target"], STAGE["src"], out_x, out_m,
                       min_sim=STAGE["min_sim"], max_use=STAGE["max_use"],
                       inflation=inflation, base_year=base_year,
                       offer_pos=pos, base_fraction=frac,
                       year_overrides=overrides, bg=bg)
        return _finish(res, out_x, out_m, STAGE["min_sim"], STAGE["max_use"])
    except Exception as e:
        tb = traceback.format_exc(limit=3)
        return render_template("error.html", msg=str(e), tb=tb), 400


@app.route("/years")
def years():
    """Son yüklemenin «input adımı» ekranını yeniden göster."""
    if not STAGE:
        return redirect(url_for("index"))
    return render_template("years.html", **_stage_view())


@app.route("/result")
def result():
    if not LAST:
        return redirect(url_for("index"))
    # кнопку .pdf показываем, только если есть чем печатать
    return render_template(
        "result.html", r=LAST,
        pdf_ok=md2pdf is not None and md2pdf.find_browser() is not None)


def _report_pdf(md_name: str) -> str:
    """Отчёт .md -> .pdf рядом с ним. Готовый PDF переиспользуется."""
    md_path = os.path.join(OUTDIR, md_name)
    pdf_path = os.path.splitext(md_path)[0] + ".pdf"

    if (os.path.isfile(pdf_path)
            and os.path.getmtime(pdf_path) >= os.path.getmtime(md_path)):
        return pdf_path

    if md2pdf is None:
        raise RuntimeError(
            "Не установлен пакет markdown — печатать PDF нечем.\n"
            "Выполните: python -m pip install markdown\n"
            "Отчёт по-прежнему доступен в формате .md.")

    browser = md2pdf.find_browser()
    if not browser:
        raise RuntimeError(
            "Не найден Chrome или Edge — печатать PDF нечем.\n"
            "Отчёт по-прежнему доступен в формате .md.")

    md2pdf.convert(md_path, OUTDIR, browser, orientation="auto", keep_html=False)
    return pdf_path


def _prewarm_pdf(md_name: str) -> None:
    """Печатаем PDF заранее, в фоне: к моменту клика файл обычно уже готов.

    Сбой здесь не критичен — /download/pdf просто повторит попытку
    синхронно и покажет ошибку пользователю.
    """
    def job():
        try:
            _report_pdf(md_name)
        except Exception:
            traceback.print_exc()

    Thread(target=job, daemon=True).start()


@app.route("/download/<kind>")
def download(kind):
    if not LAST:
        abort(404)
    if kind not in ("xlsx", "md", "pdf"):
        abort(404)

    if kind == "pdf":
        md_name = LAST.get("md")
        if not md_name or not os.path.isfile(os.path.join(OUTDIR, md_name)):
            abort(404)
        try:
            path = _report_pdf(md_name)
        except Exception as exc:
            return render_template("error.html", msg=str(exc),
                                   tb=traceback.format_exc()), 500
        name = os.path.basename(path)
    else:
        name = LAST.get("xlsx" if kind == "xlsx" else "md")
        if not name:
            abort(404)
        path = os.path.join(OUTDIR, name)
        if not os.path.isfile(path):
            abort(404)

    return send_file(path, as_attachment=True, download_name=name)


@app.route("/api/run", methods=["POST"])
def api_run():
    """Programatik erişim (yerel scriptler için)."""
    d = request.get_json(silent=True) or {}
    t, s = d.get("target_path"), d.get("src_dir")
    if not (t and s):
        return jsonify({"error": "target_path ve src_dir gerekli"}), 400
    if not os.path.isfile(t) or not os.path.isdir(s):
        return jsonify({"error": "yol bulunamadi"}), 400
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = os.path.splitext(os.path.basename(t))[0]
    out_x = os.path.join(OUTDIR, f"{base}_ЗАПОЛНЕНО_{stamp}.xlsx")
    out_m = os.path.join(OUTDIR, f"{base}_отчет_{stamp}.md")
    work_t = os.path.join(WORK, os.path.basename(t))
    os.makedirs(WORK, exist_ok=True)
    shutil.copy2(t, work_t)
    try:
        res = core.run(work_t, s, out_x, out_m,
                       min_sim=float(d.get("min_sim", 0.60)),
                       max_use=int(d.get("max_use", 12)),
                       inflation=d.get("inflation") or None,
                       base_year=d.get("base_year"),
                       offer_pos=float(d.get("offer_pos", 0.5)),
                       base_fraction=float(d.get("base_fraction", 1.0)),
                       year_overrides=d.get("year_overrides"),
                       bg=core.bg_params(d.get("bg")))
    except Exception as e:
        return jsonify({"error": str(e)}), 400
    return jsonify({"stats": res["stats"], "totals": res["totals"],
                    "idx_stats": res.get("idx_stats"), "bg": res.get("bg"),
                    "yellow_cells": res["yellow_cells"],
                    "broken_formulas": res["broken_formulas"],
                    "violations": res["violations"],
                    "xlsx": out_x, "report": out_m})


@app.errorhandler(413)
def too_big(e):
    return render_template("error.html",
                           msg=f"Файлы слишком большие (лимит {MAX_MB} МБ)."), 413


def open_browser():
    webbrowser.open(f"http://{HOST}:{PORT}/")


if __name__ == "__main__":
    url = f"http://{HOST}:{PORT}"
    lines = [
        "=" * 64,
        "  Заполнение сводной таблицы по подписанным сметам",
        "",
        f"  Адрес:  {url}",
        "  Режим:  ТОЛЬКО ЛОКАЛЬНО - данные не уходят из компьютера",
        "",
        "  Остановить: Ctrl+C",
        "=" * 64,
    ]
    for ln in lines:
        try:
            print(ln)
        except UnicodeEncodeError:          # cok eski konsol kodlamasi
            print(ln.encode("ascii", "replace").decode("ascii"))
    if "--no-browser" not in sys.argv:
        Timer(1.2, open_browser).start()
    # debug=False: yerel araç, reloader kapalı
    app.run(host=HOST, port=PORT, debug=False, threaded=True)
