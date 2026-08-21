# -*- coding: utf-8 -*-
"""
Банковские гарантии — тест расчёта (только 127.0.0.1, только чтение диска).

Проверяется:
  1) формула на «ручном» примере (арифметика без Excel);
  2) три позиции БГ находятся в сводной таблице по наименованию;
  3) предзаполнение из блока «Дополнительная информация»;
  4) сквозной расчёт: значение попало в СМР (K), J/L не изменены,
     прочие ячейки файла не тронуты;
  5) шаг 2 через HTTP: форма отдаёт поля БГ, расчёт доходит до /result;
  6) без «Комиссии банка» — понятная ошибка, а не выдуманная цифра.

Запуск:
    python test_bg.py                 # пункты 1-4 (сервер не нужен)
    python test_bg.py --http          # + пункты 5-6 (нужен запущенный app.py)
"""
import glob
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = "http://127.0.0.1:5000"
TGT = (sys.argv[1] if len(sys.argv) > 1 and sys.argv[1].endswith(".xlsx")
       else (sorted(glob.glob(os.path.join(HERE, "work", "target", "*.xlsx")))
             or [""])[0])
SRC = os.path.join(HERE, "work", "sources")

FAIL = []


def check(ok, label, extra=""):
    print(f"  [{'OK ' if ok else 'HATA'}] {label}" + (f" — {extra}" if extra else ""))
    if not ok:
        FAIL.append(label)


PARAMS = {"work_months": "12", "advance_pct": "30", "bank_fee_pct": "5",
          "perf_bond_pct": "10", "retention_pct": "5", "guarantee_months": "24"}

print("=" * 70)
print("1) формула (арифметика)")
p = core.bg_params(PARAMS)
check(p is not None and abs(p["advance_pct"] - 0.30) < 1e-12,
      "проценты вводятся в процентах (30 -> 0,30)", str(p and p["advance_pct"]))
check(core.bg_params({"bank_fee_pct": ""}) is None,
      "без комиссии банка расчёт отключается (None)")
a = core.bg_amounts(1_000_000.0, p)
# аванс 300 000 × 5% × 12/12 = 15 000 ; +22% = 18 300
check(a["advance"]["amount"] == 300_000.0 and a["advance"]["net"] == 15_000.0
      and a["advance"]["gross"] == 18_300.0, "БГ на возврат аванса",
      f"{a['advance']['amount']} -> {a['advance']['net']} -> {a['advance']['gross']}")
# PB 100 000 × 5% × 12/12 = 5 000 ; +22% = 6 100
check(a["warranty"]["amount"] == 100_000.0 and a["warranty"]["gross"] == 6_100.0,
      "БГ на гарантийные обязательства (performance bond, срок работ)",
      f"{a['warranty']['amount']} -> {a['warranty']['gross']}")
# удержание 50 000 × 5% × 24/12 = 5 000 ; +22% = 6 100
check(a["contract"]["amount"] == 50_000.0 and a["contract"]["term"] == 24.0
      and a["contract"]["gross"] == 6_100.0,
      "БГ на обязательства по договору (удержание, срок гарантии)",
      f"{a['contract']['amount']} -> {a['contract']['gross']}")
# неполные параметры: считается только то, что можно посчитать
half = core.bg_params({**PARAMS, "retention_pct": "", "guarantee_months": ""})
ah = core.bg_amounts(1_000_000.0, half)
check(ah["advance"] is not None and ah["contract"] is None,
      "без % удержания третья БГ не выдумывается (None)")
check(abs(core.bg_params({**PARAMS, "bank_fee_pct": "0,5"})["bank_fee_pct"]
          - 0.005) < 1e-12, "«0,5» = 0,5% (запятая и доли процента)")

print("=" * 70)
print("2) поиск позиций в сводной таблице")
for nm, key in [("Банковская гарантия на возврат аванса", "advance"),
                ("Банковская гарантия на исполнение гарантийных обязательств", "warranty"),
                ("Банковская гарантия на исполнение обязательств по договору", "contract"),
                ("Страхование объекта", None),
                ("Мобилизация подрядчика", None)]:
    check(core.bg_key(nm) == key, f"«{nm[:52]}» -> {key}", str(core.bg_key(nm)))

if not TGT or not os.path.isfile(TGT):
    print("\nСводная таблица не найдена — пункты 3-4 пропущены.")
else:
    print("=" * 70)
    print(f"3) предзаполнение из «Дополнительная информация» ({os.path.basename(TGT)})")
    sc = core.scan_target_bg(TGT)
    check(len(sc["rows"]) == 3, "найдено 3 позиции БГ",
          ", ".join(f"стр.{r['row']}={r['key']}" for r in sc["rows"]))
    check(sc["hints"].get("work_months") is not None, "срок работ подсказан",
          str(sc["hints"].get("work_months")))
    check(0 < (sc["hints"].get("advance_pct") or 0) <= 100,
          "аванс подсказан из блока, а не из строки таблицы",
          str(sc["hints"].get("advance_pct")))

    print("=" * 70)
    print("4) сквозной расчёт по файлу")
    out_x = os.path.join(HERE, "output", "TEST_BG_check.xlsx")
    out_m = os.path.join(HERE, "output", "TEST_BG_check.md")
    res = core.run(TGT, SRC, out_x, out_m, bg=p)
    bg = res["bg"]
    check(bg is not None and len(bg["rows"]) == 3, "рассчитаны 3 позиции")
    check(not res["violations"], "вне J/K/L/R ничего не изменено",
          str(res["violations"][:5]))
    check(not res["broken_formulas"], "формулы целы", str(res["broken_formulas"][:5]))

    import openpyxl
    wa = openpyxl.load_workbook(TGT).worksheets[0]
    wb_ = openpyxl.load_workbook(out_x).worksheets[0]
    for b in bg["rows"]:
        r = b["row"]
        k = wb_.cell(r, 11).value                       # K = СМР
        check(isinstance(k, (int, float)) and abs(k - b["price"]) < 0.005,
              f"стр.{r}: K = стоимость БГ", f"{k}")
        check(wa.cell(r, 10).value == wb_.cell(r, 10).value
              and wa.cell(r, 12).value == wb_.cell(r, 12).value,
              f"стр.{r}: J и L не изменены",
              f"J={wb_.cell(r, 10).value} L={wb_.cell(r, 12).value}")
        check("расчёт БГ" in str(wb_.cell(r, 18).value),
              f"стр.{r}: расшифровка в столбце R")
    # база расчёта не включает сами БГ
    bg_sum = sum(b["price"] * b["qty"] for b in bg["rows"] if b.get("calc"))
    check(abs(res["totals"]["all"] - bg["base_total"] - bg_sum) < 1.0,
          "итог = база расчёта + стоимость БГ (циклов нет)",
          f"{res['totals']['all']:,.2f} = {bg['base_total']:,.2f} + {bg_sum:,.2f}")

if "--http" in sys.argv:
    def post(path, fields):
        data = urllib.parse.urlencode(fields).encode()
        req = urllib.request.Request(BASE + path, data=data, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=600) as r:
                return r.status, r.read().decode("utf-8", "replace")
        except urllib.error.HTTPError as e:
            return e.code, e.read().decode("utf-8", "replace")

    print("=" * 70)
    print("5) шаг 2 через HTTP")
    st, html = post("/process", {"mode": "paths", "target_path": TGT,
                                 "src_dir": SRC, "min_sim": "60", "max_use": "12"})
    check(st == 200 and "Банковские гарантии" in html,
          "шаг 2 показывает блок БГ", f"HTTP {st}")
    check('name="bg_bank_fee_pct"' in html and 'name="bg_on"' in html,
          "поля БГ есть в форме")
    check("стр. 16" in html or "стр. 1" in html, "найденные позиции перечислены")

    form = {"mode": "staged", "skip": "1", "bg_on": "1"}
    form.update({"bg_" + k: v for k, v in PARAMS.items()})
    st, html = post("/process", form)
    check(st in (200, 302), "расчёт со staged-формой прошёл", f"HTTP {st}")
    st, html = urllib.request.urlopen(BASE + "/result", timeout=120).status, \
        urllib.request.urlopen(BASE + "/result", timeout=120).read().decode("utf-8", "replace")
    check("Банковские гарантии — рассчитаны по формуле" in html,
          "/result показывает блок БГ")
    m = re.search(r"База расчёта — <b>([^<]+)</b>", html)
    check(m is not None, "база расчёта показана", m.group(1) if m else "")

    print("=" * 70)
    print("6) без комиссии банка — понятная ошибка")
    form2 = dict(form)
    form2["bg_bank_fee_pct"] = ""
    st, html = post("/process", form2)
    check(st == 400 and "Комиссия банка" in html,
          "просит указать комиссию, а не выдумывает цифру", f"HTTP {st}")

    print("=" * 70)
    print("7) галочка снята — старое поведение (среднее по сметам)")
    post("/process", {"mode": "paths", "target_path": TGT, "src_dir": SRC,
                      "min_sim": "60", "max_use": "12"})
    form3 = {"mode": "staged", "skip": "1"}          # bg_on yok
    st, html = post("/process", form3)
    st2 = urllib.request.urlopen(BASE + "/result", timeout=120)
    h2 = st2.read().decode("utf-8", "replace")
    check(st in (200, 302) and "Банковские гарантии — рассчитаны по формуле" not in h2,
          "без галочки блок БГ не показывается, расчёт не падает", f"HTTP {st}")
    check("расц." in h2, "позиции заполнены средними по сметам")

print("=" * 70)
print("SONUC:", "TEMIZ" if not FAIL else f"{len(FAIL)} HATA -> {FAIL}")
sys.exit(1 if FAIL else 0)
