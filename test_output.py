# -*- coding: utf-8 -*-
"""
Çıktı denetimi — TEK KURAL: hedef dosyada yalnızca J/K/L (fiyatlar) ve
R (kaynak smeta referansı) değişmiş olmalı.

Motorun kendi iç denetimine güvenmez; orijinal ile çıktıyı sıfırdan,
bağımsız olarak karşılaştırır:
  1) ZIP paketi   — parça listesi, sırası ve baytları
  2) styles.xml   — yalnızca EKLEME yapılmış olmalı
  3) sheet XML    — değişen her hücre J/K/L/R olmalı; satır etiketleri aynı
  4) hücre değeri — J/K/L/R dışında hiçbir değer/formül değişmemiş olmalı
  5) sayfa yapısı — birleştirme, sütun genişliği (R hariç), satır yüksekliği
  6) R biçimi     — her satırda Q ile aynı stil indeksi kullanılmış olmalı

Kullanım:
    python test_output.py                      # en yeni çıktıyı denetler
    python test_output.py <orijinal> <cikti>
"""
import glob
import os
import re
import sys
import zipfile
from collections import Counter

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import xlsx_patch  # noqa: E402
import core         # noqa: E402  (yalnızca BG satırlarını tanımak için)

sys.stdout.reconfigure(encoding="utf-8")

PRICE_COLS = ("J", "K", "L")     # fiyat sütunları
REF_COL = "R"                    # kaynak referansı
STYLE_SRC = "Q"                  # R'nin biçimini kopyaladığı sütun
ALLOWED = PRICE_COLS + (REF_COL,)
HERE = os.path.dirname(os.path.abspath(__file__))


def default_orig() -> str:
    """Orijinal svodnaya tablo: $SMETA_TARGET, yoksa work/target icindeki ilk .xlsx."""
    env = os.environ.get("SMETA_TARGET")
    if env:
        return env
    found = sorted(glob.glob(os.path.join(HERE, "work", "target", "*.xlsx")))
    return found[0] if found else ""


def cells_of(sheet_xml: str) -> dict[str, str]:
    """{'J16': '<c .../>'} — hücre XML'lerini referansa göre döndürür."""
    out = {}
    for rm in re.finditer(r"<row\b[^>]*\br=\"(\d+)\"[^>]*?(?:/>|>.*?</row>)",
                          sheet_xml, re.S):
        m = re.match(r"(<row\b[^>]*?)(/>|>)(.*)", rm.group(0), re.S)
        body = "" if m.group(2) == "/>" else re.sub(r"</row>$", "", m.group(3))
        for c in xlsx_patch.split_elements(body, "c"):
            ref = re.search(r"\br=\"([A-Z]+\d+)\"", c)
            if ref:
                out[ref.group(1)] = c
    return out


def row_tags(sheet_xml: str) -> dict[str, str]:
    out = {}
    for rm in re.finditer(r"<row\b[^>]*\br=\"(\d+)\"[^>]*?(?:/>|>.*?</row>)",
                          sheet_xml, re.S):
        out[rm.group(1)] = re.match(r"<row\b[^>]*?[/>]", rm.group(0)).group(0)
    return out


def main(orig: str, new: str) -> int:
    print(f"orijinal: {os.path.basename(orig)}")
    print(f"cikti   : {os.path.basename(new)}\n")
    fails: list[str] = []

    def check(ok: bool, label: str, detail: str = "") -> None:
        print(f"  [{'OK ' if ok else 'HATA'}] {label}" + (f" — {detail}" if detail else ""))
        if not ok:
            fails.append(label)

    with zipfile.ZipFile(orig) as za, zipfile.ZipFile(new) as zb:
        na = [i.filename for i in za.infolist()]
        nb = [i.filename for i in zb.infolist()]
        sheet = xlsx_patch._sheet_path(za)

        print("1) ZIP paketi")
        check(na == nb, "parca listesi ve sirasi ayni",
              f"{len(na)} parca" if na == nb else f"kayip={set(na)-set(nb)} eklenen={set(nb)-set(na)}")
        diff_parts = [n for n in set(na) & set(nb) if za.read(n) != zb.read(n)]
        allowed_parts = {sheet, "xl/styles.xml"}
        check(set(diff_parts) <= allowed_parts, "yalnizca sayfa+styles degisti",
              f"degisen: {sorted(diff_parts)}")
        check("xl/sharedStrings.xml" not in (set(na) - set(nb)),
              "sharedStrings.xml korundu")

        print("\n2) styles.xml (yalnizca ekleme olmali)")
        sa = za.read("xl/styles.xml").decode("utf-8")
        sb = zb.read("xl/styles.xml").decode("utf-8")
        for tag in ("numFmts", "fonts", "borders", "cellStyleXfs", "fills", "cellXfs"):
            ma = re.search(rf"<{tag}[^>]*>(.*?)</{tag}>", sa, re.S)
            mb = re.search(rf"<{tag}[^>]*>(.*?)</{tag}>", sb, re.S)
            if not ma and not mb:
                continue
            ba = ma.group(1) if ma else ""
            bb = mb.group(1) if mb else ""
            if ba == bb:
                print(f"  [OK ] {tag}: degismedi")
            else:
                check(bb.startswith(ba), f"{tag}: yalnizca eklendi",
                      f"+{len(bb) - len(ba)} karakter")
        # count attribute'lari gercek eleman sayisiyla uyusmali (bozuk styles = Excel onarimi)
        for tag, child in (("fills", "fill"), ("cellXfs", "xf")):
            mb = re.search(rf"<{tag}[^>]*count=\"(\d+)\"[^>]*>(.*?)</{tag}>", sb, re.S)
            if mb:
                n = len(xlsx_patch.split_elements(mb.group(2), child))
                check(int(mb.group(1)) == n, f"{tag} count tutarli",
                      f"attr={mb.group(1)} gercek={n}")

        print("\n3) sayfa XML (hucre duzeyi)")
        xa = za.read(sheet).decode("utf-8")
        xb = zb.read(sheet).decode("utf-8")
        ca, cb = cells_of(xa), cells_of(xb)
        check(set(ca) == set(cb), "hucre kumesi ayni",
              f"{len(ca)} hucre" if set(ca) == set(cb) else
              f"kayip={sorted(set(ca)-set(cb))[:5]} eklenen={sorted(set(cb)-set(ca))[:5]}")
        changed = sorted(k for k in set(ca) | set(cb) if ca.get(k) != cb.get(k))
        outside = [k for k in changed if not re.match(r"^(?:%s)\d+$" % "|".join(ALLOWED), k)]
        check(not outside, f"degisen her hucre {'/'.join(ALLOWED)} icinde",
              f"{len(changed)} degisti: {dict(Counter(re.match(r'[A-Z]+', k).group(0) for k in changed))}"
              if not outside else f"IHLAL: {outside[:20]}")
        check(row_tags(xa) == row_tags(xb), "satir acilis etiketleri ayni")
        for tag in ("headerFooter", "pageSetup", "pageMargins", "printOptions",
                    "sheetProtection", "dataValidation", "conditionalFormatting",
                    "autoFilter", "mergeCells", "sheetView", "extLst"):
            if xa.count("<" + tag) or xb.count("<" + tag):
                check(xa.count("<" + tag) == xb.count("<" + tag), f"<{tag}> korundu",
                      f"{xa.count('<' + tag)} -> {xb.count('<' + tag)}")
        # <cols>: yalnızca R'nin genişliği değişebilir; diğer sütun tanımları aynı
        def col_widths(x):
            m = re.search(r"<cols>(.*?)</cols>", x, re.S)
            out = {}
            if not m:
                return out
            for it in xlsx_patch.split_elements(m.group(1), "col"):
                mn = re.search(r'\bmin="(\d+)"', it)
                mx = re.search(r'\bmax="(\d+)"', it)
                w = re.search(r'\bwidth="([^"]*)"', it)
                hd = re.search(r'\bhidden="([^"]*)"', it)
                if mn and mx:
                    for i in range(int(mn.group(1)), int(mx.group(1)) + 1):
                        out[i] = (w.group(1) if w else None, hd.group(1) if hd else None)
            return out
        wa, wb2 = col_widths(xa), col_widths(xb)
        ridx = xlsx_patch.col_to_idx(REF_COL)
        diff_w = sorted(i for i in set(wa) | set(wb2)
                        if wa.get(i) != wb2.get(i) and i != ridx)
        check(not diff_w, f"<cols>: yalnizca {REF_COL} genisligi degisti",
              f"{REF_COL}: {wa.get(ridx)} -> {wb2.get(ridx)}" if not diff_w
              else f"IHLAL sutun indeksleri: {diff_w[:10]}")

    print("\n4) hucre degerleri (openpyxl)")
    a = openpyxl.load_workbook(orig).worksheets[0]
    b = openpyxl.load_workbook(new).worksheets[0]
    allowed_idx = {openpyxl.utils.column_index_from_string(c) for c in ALLOWED}
    bad = []
    for r in range(1, max(a.max_row, b.max_row) + 1):
        for c in range(1, max(a.max_column, b.max_column) + 1):
            if c in allowed_idx:
                continue
            if a.cell(r, c).value != b.cell(r, c).value:
                bad.append(f"{openpyxl.utils.get_column_letter(c)}{r}")
    check(not bad, f"{'/'.join(ALLOWED)} disinda hicbir deger degismedi",
          f"IHLAL: {bad[:20]}" if bad else "")

    print("\n5) sayfa yapisi")
    check(sorted(map(str, a.merged_cells.ranges)) == sorted(map(str, b.merged_cells.ranges)),
          "birlestirilmis alanlar ayni")
    check({k: (d.width, d.hidden) for k, d in a.column_dimensions.items() if k != REF_COL} ==
          {k: (d.width, d.hidden) for k, d in b.column_dimensions.items() if k != REF_COL},
          f"sutun genislikleri ayni ({REF_COL} haric)",
          f"{REF_COL}: {a.column_dimensions[REF_COL].width} -> {b.column_dimensions[REF_COL].width}")
    check({k: (d.height, d.hidden) for k, d in a.row_dimensions.items()} ==
          {k: (d.height, d.hidden) for k, d in b.row_dimensions.items()},
          "satir yukseklikleri ayni")

    print("\n6) J/K/L icerigi")
    tgt = [r for r in range(1, b.max_row + 1)
           if b.cell(r, 4).value and b.cell(r, 2).value in (None, "")
           and b.cell(r, 8).value is not None]
    filled = yellow = mismatch = 0
    ylist = []
    bg_skip = []
    for r in tgt:
        # «Банковская гарантия …»: değer YALNIZCA СМР (K) sütununa yazılır,
        # Материалы/Косвенные kasten değiştirilmez — sarı da beklenmez.
        is_bg = core.bg_key(b.cell(r, 4).value) is not None
        for col in PRICE_COLS:
            if is_bg and col != "K":
                bg_skip.append(f"{col}{r}")
                continue
            cell = b[f"{col}{r}"]
            rgb = cell.fill.fgColor.rgb if cell.fill and cell.fill.fgColor else None
            is_y = cell.fill.fill_type == "solid" and rgb == "FFFFFF00"
            has = isinstance(cell.value, (int, float))
            filled += has
            if is_y:
                yellow += 1
                ylist.append(f"{col}{r}")
            if has == is_y:          # dolu+sarı ya da boş+sarı-değil → tutarsız
                mismatch += 1
    print(f"  kalem satiri: {len(tgt)} · dolu hucre: {filled}/"
          f"{len(tgt) * len(PRICE_COLS) - len(bg_skip)} · sari: {yellow}")
    if bg_skip:
        print(f"  BG satirlarinda denetim disi (yalnizca K yazilir): "
              f"{', '.join(bg_skip)}")
    check(mismatch == 0, "sari isaretleme tutarli (bos<=>sari)", f"{mismatch} tutarsiz")
    if ylist:
        print(f"  sari hucreler: {', '.join(ylist)}")

    print(f"\n7) {REF_COL} sutunu — bicim {STYLE_SRC} ile ayni mi?")
    with zipfile.ZipFile(new) as zb:
        xb2 = zb.read(xlsx_patch._sheet_path(zb)).decode("utf-8")
    cb2 = cells_of(xb2)
    wrote = sorted(int(k[len(REF_COL):]) for k in cb2
                   if re.match(rf"^{REF_COL}\d+$", k)
                   and re.search(r"<(?:v|is)>", cb2[k] or ""))
    mismatch_style, missing_q = [], []
    for rr in wrote:
        qk, rk = f"{STYLE_SRC}{rr}", f"{REF_COL}{rr}"
        qs = re.search(r'\bs="(\d+)"', cb2.get(qk) or "")
        rs = re.search(r'\bs="(\d+)"', cb2.get(rk) or "")
        if not qs:
            missing_q.append(qk)
        elif not rs or rs.group(1) != qs.group(1):
            mismatch_style.append(f"{rk}(s={rs.group(1) if rs else None} != {qs.group(1)})")
    print(f"  {REF_COL} yazilan hucre: {len(wrote)} · satirlar: "
          f"{wrote[:4]}...{wrote[-2:] if len(wrote) > 6 else ''}")
    check(not mismatch_style, f"her {REF_COL} hucresi {STYLE_SRC} ile ayni stil indeksinde",
          f"IHLAL: {mismatch_style[:8]}")

    # görsel karşılaştırma: font/dolgu/kenarlık/hizalama openpyxl gözüyle.
    # Q hücresi birleşmenin parçası (MergedCell) ise openpyxl ona varsayılan
    # stil döndürür — o durumda birleşmenin ÇAPA hücresiyle karşılaştırılır.
    merged = list(b.merged_cells.ranges)

    def anchor(ws, ref: str):
        cell = ws[ref]
        if type(cell).__name__ != "MergedCell":
            return cell
        for rng in merged:
            if ref in rng:
                return ws.cell(rng.min_row, rng.min_col)
        return cell

    def look(cell):
        f = cell.font
        return (f.name, f.sz, bool(f.b), f.color.rgb if f.color else None,
                cell.fill.fill_type,
                cell.fill.fgColor.rgb if cell.fill and cell.fill.fgColor else None,
                cell.border.left.style, cell.border.right.style,
                cell.border.top.style, cell.border.bottom.style,
                cell.alignment.horizontal, cell.alignment.vertical,
                cell.alignment.wrap_text)

    look_bad = []
    for rr in wrote:
        q = anchor(b, f"{STYLE_SRC}{rr}")
        if look(b[f"{REF_COL}{rr}"]) != look(q):
            look_bad.append(f"{REF_COL}{rr} (vs {q.coordinate})")
    check(not look_bad, f"{REF_COL} gorunumu {STYLE_SRC} ile birebir (font/dolgu/kenarlik/hizalama)",
          f"IHLAL: {look_bad[:8]}")
    if wrote:
        s = b[f"{REF_COL}{wrote[0]}"]
        print(f"  ornek {REF_COL}{wrote[0]}: font={s.font.name} {s.font.sz} b={bool(s.font.b)} "
              f"fill={s.fill.fgColor.rgb} border={s.border.left.style} "
              f"align={s.alignment.horizontal}/{s.alignment.vertical}")
        # genişlik <cols>'tan okunur: openpyxl aralık tanımına dahil sütunlar
        # için (Q, min=10..max=17) gerçek değeri döndürmez.
        wq = xlsx_patch.read_col_width(new, STYLE_SRC)
        wr = xlsx_patch.read_col_width(new, REF_COL)
        print(f"  genislik (cols'tan) {STYLE_SRC}={wq} {REF_COL}={wr}")
        check(wr == wq, f"{REF_COL} genisligi {STYLE_SRC} ile ayni")

    print(f"\n8) {REF_COL} icerigi — kaynak smetalar yazili mi?")
    empty_price_rows = [rr for rr in tgt
                        if not any(isinstance(b[f"{c}{rr}"].value, (int, float))
                                   for c in PRICE_COLS)]
    no_ref = [rr for rr in tgt if not (b[f"{REF_COL}{rr}"].value or "")]
    check(not no_ref, f"her kalem satirinda {REF_COL} dolu", f"bos: {no_ref[:10]}")
    with_src = [rr for rr in tgt if "расц." in str(b[f"{REF_COL}{rr}"].value or "")]
    print(f"  kaynak belirtilen satir: {len(with_src)}/{len(tgt)}")
    print(f"  aciklama yazilan (fiyatsiz) satir: {len(empty_price_rows)} -> "
          + "; ".join(f"{rr}: {str(b[f'{REF_COL}{rr}'].value)[:60]}" for rr in empty_price_rows))
    print(f"  baslik: {REF_COL}11={b[f'{REF_COL}11'].value!r} {REF_COL}12={b[f'{REF_COL}12'].value!r}")
    print("  ornek satirlar:")
    for rr in tgt[:3] + tgt[-2:]:
        print(f"    {REF_COL}{rr} = {str(b[f'{REF_COL}{rr}'].value)[:95]}")

    print("\n" + "=" * 60)
    if fails:
        print(f"SONUC: {len(fails)} HATA — " + "; ".join(fails))
        return 1
    print(f"SONUC: TEMIZ — yalnizca {'/'.join(PRICE_COLS)} (fiyat) ve {REF_COL} (kaynak) degisti;")
    print(f"        {REF_COL} bicimi {STYLE_SRC} ile birebir; dosyanin geri kalani ayni.")
    return 0


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        o, n = sys.argv[1], sys.argv[2]
    else:
        o = default_orig()
        files = sorted(glob.glob(os.path.join(HERE, "output", "*ЗАПОЛНЕНО*.xlsx")) +
                       glob.glob(os.path.join(HERE, "output", "TEST_patch.xlsx")),
                       key=os.path.getmtime)
        if not files:
            print("cikti bulunamadi — once bir hesaplama yapin.")
            raise SystemExit(1)
        n = files[-1]
    if not os.path.isfile(o):
        print(f"orijinal bulunamadi: {o or '(yol verilmedi)'}\n"
              "  python test_output.py <orijinal.xlsx> <cikti.xlsx>\n"
              "  ya da SMETA_TARGET ortam degiskenini verin / dosyayi"
              " work/target icine koyun.")
        raise SystemExit(1)
    raise SystemExit(main(o, n))
