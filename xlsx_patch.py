# -*- coding: utf-8 -*-
"""
Cerrahi .xlsx yazıcı — YALNIZCA belirtilen hücreleri değiştirir.

Neden gerekli: openpyxl bir dosyayı açıp kaydettiğinde tüm paketi yeniden
üretir. Ölçüldü: sharedStrings.xml kayboluyor, theme1.xml ekleniyor,
workbook.xml/docProps yeniden yazılıyor ve sayfanın <headerFooter> (yazdırma
üst/alt bilgisi) bloğu düşüyor. Yani "sadece J/K/L'ye dokun" garantisi
openpyxl ile verilemez.

Bu modül bunun yerine .xlsx'i bir ZIP olarak açar, HER parçayı bayt bayt
kopyalar ve yalnızca sayfa XML'i içindeki hedef hücreleri metin düzeyinde
değiştirir. Sarı dolgu istenirse styles.xml'e yalnızca EK yapılır (mevcut
girdiler değiştirilmez); bu ekin etkisi de sadece hedef hücrelerde görünür.
"""
from __future__ import annotations

import re
import shutil
import zipfile

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
YELLOW_RGB = "FFFFFF00"


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n


def _fmt_num(v: float) -> str:
    """Excel'in beklediği biçim: gereksiz sıfır yok, bilimsel gösterim yok."""
    if isinstance(v, int) or float(v).is_integer():
        return str(int(v))
    return repr(round(float(v), 10))


def split_elements(body: str, tag: str) -> list[str]:
    """
    body içindeki en üst düzey <tag> elemanlarını doğru şekilde ayırır.
    Basit non-greedy regex burada YANLIŞ çalışır: <xf> elemanları <alignment/>
    gibi kendi kendine kapanan çocuklar içerir ve regex ilk '/>' de keser.
    """
    out, i, n = [], 0, len(body)
    open_pat = re.compile(rf"<{tag}(?=[\s/>])")
    while i < n:
        m = open_pat.search(body, i)
        if not m:
            break
        start = m.start()
        # açılış etiketinin sonunu bul (tırnak içindeki > sayılmaz)
        j, quote = m.end(), None
        while j < n:
            ch = body[j]
            if quote:
                if ch == quote:
                    quote = None
            elif ch in "\"'":
                quote = ch
            elif ch == ">":
                break
            j += 1
        self_closing = body[j - 1] == "/"
        if self_closing:
            out.append(body[start:j + 1])
            i = j + 1
            continue
        # kapanış </tag> ara (iç içe aynı tag'i de say)
        depth, k = 1, j + 1
        close_pat = re.compile(rf"</{tag}\s*>|<{tag}(?=[\s/>])")
        while k < n and depth:
            mm = close_pat.search(body, k)
            if not mm:
                break
            if mm.group(0).startswith("</"):
                depth -= 1
                k = mm.end()
            else:
                # iç içe açılış: kendi kendine kapanıyorsa derinliği artırma
                jj, q2 = mm.end(), None
                while jj < n:
                    c2 = body[jj]
                    if q2:
                        if c2 == q2:
                            q2 = None
                    elif c2 in "\"'":
                        q2 = c2
                    elif c2 == ">":
                        break
                    jj += 1
                if body[jj - 1] != "/":
                    depth += 1
                k = jj + 1
        out.append(body[start:k])
        i = k
    return out


# --------------------------------------------------------------- styles.xml
def _ensure_yellow_styles(styles_xml: str, s_indices: set[int]):
    """
    styles.xml'e sarı dolgu ve gereken cellXfs girdilerini EKLER.
    Mevcut hiçbir girdi değiştirilmez/silinmez.
    Döner: (yeni_styles_xml, {eski_s: yeni_s})
    """
    if not s_indices:
        return styles_xml, {}

    # 1) sarı patternFill zaten var mı?
    fills_m = re.search(r"<fills[^>]*>(.*?)</fills>", styles_xml, re.S)
    if not fills_m:
        raise ValueError("styles.xml icinde <fills> bulunamadi")
    fills_body = fills_m.group(1)
    fill_items = split_elements(fills_body, "fill")

    yellow_id = None
    for i, f in enumerate(fill_items):
        if 'patternType="solid"' in f and YELLOW_RGB in f.upper():
            yellow_id = i
            break

    new_styles = styles_xml
    if yellow_id is None:
        yellow_id = len(fill_items)
        new_fill = (f'<fill><patternFill patternType="solid">'
                    f'<fgColor rgb="{YELLOW_RGB}"/><bgColor rgb="{YELLOW_RGB}"/>'
                    f'</patternFill></fill>')
        new_fills = f"<fills count=\"{len(fill_items) + 1}\">{fills_body}{new_fill}</fills>"
        new_styles = new_styles.replace(fills_m.group(0), new_fills, 1)

    # 2) cellXfs: her hedef s indeksi için fillId'si sarı olan bir kopya ekle
    cx_m = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", new_styles, re.S)
    if not cx_m:
        raise ValueError("styles.xml icinde <cellXfs> bulunamadi")
    cx_body = cx_m.group(1)
    xf_items = split_elements(cx_body, "xf")

    remap: dict[int, int] = {}
    added: list[str] = []
    for s in sorted(s_indices):
        base = xf_items[s] if s < len(xf_items) else '<xf numFmtId="0" fontId="0" borderId="0"/>'
        xf = base
        if re.search(r'\bfillId="\d+"', xf):
            xf = re.sub(r'\bfillId="\d+"', f'fillId="{yellow_id}"', xf, count=1)
        else:
            xf = re.sub(r"<xf\b", f'<xf fillId="{yellow_id}"', xf, count=1)
        if 'applyFill=' in xf:
            xf = re.sub(r'\bapplyFill="[^"]*"', 'applyFill="1"', xf, count=1)
        else:
            xf = re.sub(r"<xf\b", '<xf applyFill="1"', xf, count=1)

        # aynı xf zaten eklendiyse tekrar ekleme
        pool = xf_items + added
        if xf in pool:
            remap[s] = pool.index(xf)
        else:
            remap[s] = len(pool)
            added.append(xf)

    if added:
        total = len(xf_items) + len(added)
        new_cx = f"<cellXfs count=\"{total}\">{cx_body}{''.join(added)}</cellXfs>"
        new_styles = new_styles.replace(cx_m.group(0), new_cx, 1)

    return new_styles, remap


# ---------------------------------------------------------------- sheet xml
_ROW_RE = r'<row\b[^>]*\br="{r}"[^>]*?(?:/>|>.*?</row>)'


def _set_s(cell_xml: str, s_new: int) -> str:
    """Hücrenin yalnızca s= (biçim indeksi) attribute'unu değiştirir."""
    if re.search(r'\bs="\d+"', cell_xml):
        return re.sub(r'\bs="\d+"', f's="{s_new}"', cell_xml, count=1)
    return re.sub(r"<c\b", f'<c s="{s_new}"', cell_xml, count=1)


def _esc(s: str) -> str:
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def _cell_xml(ref: str, s_attr: str | None, value) -> str:
    """
    Hücre XML'i. Sayı -> <v>, metin -> inlineStr.

    Metin için sharedStrings.xml YERİNE inlineStr kullanılır: böylece
    sharedStrings.xml bayt bayt korunur (paketin geri kalanına dokunmama
    garantisi bozulmaz). inlineStr geçerli OOXML'dir, Excel sorunsuz okur.
    """
    s = f' s="{s_attr}"' if s_attr is not None else ""
    if value is None:
        return f'<c r="{ref}"{s}/>'
    if isinstance(value, str):
        return (f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">'
                f"{_esc(value)}</t></is></c>")
    return f'<c r="{ref}"{s} t="n"><v>{_fmt_num(value)}</v></c>'


def _patch_row(row_xml: str, row_no: int, edits: dict[str, dict]) -> str:
    """
    edits: {"J": {"value": 12.5 | None, "style_override": int | None}}
    value verilirse hücre sayısal değerle değiştirilir.
    value None ise hücrenin İÇERİĞİ korunur, yalnızca biçim (sarı) uygulanır.
    """
    # self-closing satır: hücre yok, gövde açalım
    m_open = re.match(r"(<row\b[^>]*?)(/>|>)(.*)$", row_xml, re.S)
    if not m_open:
        return row_xml
    head, close, rest = m_open.groups()
    if close == "/>":
        body, tail = "", "</row>"
    else:
        m_end = re.match(r"(.*)</row>$", rest, re.S)
        body, tail = (m_end.group(1) if m_end else rest), "</row>"

    cells = split_elements(body, "c")
    by_ref = {}
    for c in cells:
        rm = re.search(r'\br="([A-Z]+)(\d+)"', c)
        if rm:
            by_ref[rm.group(1)] = c

    for col, ed in edits.items():
        ref = f"{col}{row_no}"
        old = by_ref.get(col)
        s_attr = None
        if old:
            sm = re.search(r'\bs="(\d+)"', old)
            s_attr = sm.group(1) if sm else None
        if ed.get("style_override") is not None:
            s_attr = str(ed["style_override"])

        if ed.get("value") is None and old is not None:
            # Değer yazmıyoruz: hücrenin formülü/değeri AYNEN kalsın,
            # yalnızca biçim (s=) değişsin.
            new_c = _set_s(old, int(s_attr)) if s_attr is not None else old
        else:
            new_c = _cell_xml(ref, s_attr, ed.get("value"))

        if old:
            cells[cells.index(old)] = new_c
        else:
            # doğru sütun sırasına ekle
            pos = len(cells)
            for i, c in enumerate(cells):
                rm = re.search(r'\br="([A-Z]+)\d+"', c)
                if rm and col_to_idx(rm.group(1)) > col_to_idx(col):
                    pos = i
                    break
            cells.insert(pos, new_c)

    # spans attribute'u varsa yeniden hesapla (Excel bunu tolere eder ama düzgün olsun)
    new_head = head
    if cells and re.search(r'\bspans="', new_head):
        idxs = [col_to_idx(re.search(r'\br="([A-Z]+)\d+"', c).group(1))
                for c in cells if re.search(r'\br="([A-Z]+)\d+"', c)]
        if idxs:
            new_head = re.sub(r'\bspans="[^"]*"',
                              f'spans="{min(idxs)}:{max(idxs)}"', new_head, count=1)
    return f"{new_head}>{''.join(cells)}{tail}"


def _sheet_path(zf: zipfile.ZipFile) -> str:
    """İlk sayfanın paket içi yolunu workbook rels üzerinden bulur."""
    wb = zf.read("xl/workbook.xml").decode("utf-8")
    m = re.search(r"<sheet\b[^>]*?r:id=\"(rId\d+)\"", wb)
    if m:
        rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        rm = re.search(rf'<Relationship[^>]*Id="{m.group(1)}"[^>]*Target="([^"]+)"', rels)
        if not rm:
            rm = re.search(rf'<Relationship[^>]*Target="([^"]+)"[^>]*Id="{m.group(1)}"', rels)
        if rm:
            t = rm.group(1).lstrip("/")
            return t if t.startswith("xl/") else "xl/" + t
    return "xl/worksheets/sheet1.xml"


def read_cell_styles(src_path: str, refs: list[tuple[int, str]]) -> dict[tuple[int, str], int | None]:
    """Verilen hücrelerin mevcut s= (biçim) indekslerini okur."""
    with zipfile.ZipFile(src_path) as zf:
        sheet_xml = zf.read(_sheet_path(zf)).decode("utf-8")
    out: dict[tuple[int, str], int | None] = {}
    rows: dict[int, str] = {}
    for (r, col) in refs:
        if r not in rows:
            rm = re.search(_ROW_RE.format(r=r), sheet_xml, re.S)
            rows[r] = rm.group(0) if rm else ""
        s_idx = None
        cm = re.search(rf'<c\b[^>]*?\br="{col}{r}"[^>]*?[/>]', rows[r])
        if cm:
            sm = re.search(r'\bs="(\d+)"', cm.group(0))
            s_idx = int(sm.group(1)) if sm else None
        out[(r, col)] = s_idx
    return out


def read_col_width(src_path: str, col: str) -> float | None:
    """
    Sütunun <cols> içindeki GERÇEK genişliğini döndürür.

    openpyxl'in ws.column_dimensions[col].width değeri burada güvenilmez:
    sütun bir aralık tanımının (ör. min=10 max=17) parçasıysa openpyxl kendi
    varsayılanını döndürür, dosyadaki gerçek genişliği değil.
    """
    idx = col_to_idx(col)
    with zipfile.ZipFile(src_path) as zf:
        sheet_xml = zf.read(_sheet_path(zf)).decode("utf-8")
    cm = re.search(r"<cols>(.*?)</cols>", sheet_xml, re.S)
    if not cm:
        return None
    for it in split_elements(cm.group(1), "col"):
        mn = re.search(r'\bmin="(\d+)"', it)
        mx = re.search(r'\bmax="(\d+)"', it)
        w = re.search(r'\bwidth="([^"]*)"', it)
        if mn and mx and int(mn.group(1)) <= idx <= int(mx.group(1)) and w:
            try:
                return float(w.group(1))
            except ValueError:
                return None
    return None


def _set_col_width(sheet_xml: str, col_idx: int, width: float) -> str:
    """
    <cols> içinde tek bir sütunun genişliğini ayarlar. Sütun bir aralığın
    (min<max) parçasıysa aralık bölünür; diğer sütunların tanımı korunur.
    """
    cm = re.search(r"<cols>(.*?)</cols>", sheet_xml, re.S)
    if not cm:
        return sheet_xml
    items = split_elements(cm.group(1), "col")
    out: list[str] = []
    done = False
    for it in items:
        mn = re.search(r'\bmin="(\d+)"', it)
        mx = re.search(r'\bmax="(\d+)"', it)
        if not mn or not mx:
            out.append(it)
            continue
        lo, hi = int(mn.group(1)), int(mx.group(1))
        if not (lo <= col_idx <= hi):
            out.append(it)
            continue
        done = True

        def with_range(src: str, a: int, b: int, w: float | None = None) -> str:
            s = re.sub(r'\bmin="\d+"', f'min="{a}"', src, count=1)
            s = re.sub(r'\bmax="\d+"', f'max="{b}"', s, count=1)
            if w is not None:
                s = re.sub(r'\bwidth="[^"]*"', f'width="{w}"', s, count=1)
                if 'customWidth="true"' not in s:
                    s = re.sub(r'\bcustomWidth="[^"]*"', 'customWidth="true"', s, count=1)
            return s

        if lo < col_idx:
            out.append(with_range(it, lo, col_idx - 1))
        out.append(with_range(it, col_idx, col_idx, width))
        if col_idx < hi:
            out.append(with_range(it, col_idx + 1, hi))
    if not done:
        return sheet_xml
    return sheet_xml.replace(cm.group(0), f"<cols>{''.join(out)}</cols>", 1)


def patch_cells(src_path: str, out_path: str,
                values: dict[tuple[int, str], float | str | None],
                yellow: set[tuple[int, str]] | None = None,
                styles: dict[tuple[int, str], int] | None = None,
                col_widths: dict[str, float] | None = None) -> dict:
    """
    src_path'i out_path'e kopyalar ve YALNIZCA `values` içindeki hücreleri yazar.

    values:     {(satir_no, "J"): 1234.56 | "metin" | None}
    yellow:     {(satir_no, "J"), ...} -> bu hücrelere sarı dolgu uygulanır
    styles:     {(satir_no, "R"): s_index} -> hücreye bu biçim indeksi atanır
                (ör. Q sütunundan kopyalanan stil). yellow'dan önce uygulanır.
    col_widths: {"R": 52.0} -> yalnızca bu sütunun genişliği değişir
    """
    yellow = yellow or set()
    styles = styles or {}
    col_widths = col_widths or {}
    with zipfile.ZipFile(src_path) as zf:
        parts = {i.filename: zf.read(i.filename) for i in zf.infolist()}
        infos = zf.infolist()
        sheet = _sheet_path(zf)

    if sheet not in parts:
        raise ValueError(f"sayfa XML'i bulunamadi: {sheet}")
    sheet_xml = parts[sheet].decode("utf-8")

    # --- sarı hücrelerin mevcut s= indekslerini topla
    need_yellow_s: set[int] = set()
    cur_s: dict[tuple[int, str], int | None] = {}
    for (r, col) in sorted(values):
        rm = re.search(_ROW_RE.format(r=r), sheet_xml, re.S)
        s_idx = None
        if rm:
            cm = re.search(rf'<c\b[^>]*?\br="{col}{r}"[^>]*?[/>]', rm.group(0))
            if cm:
                sm = re.search(r'\bs="(\d+)"', cm.group(0))
                s_idx = int(sm.group(1)) if sm else None
        # açık stil ataması varsa sarı onun üzerine kurulur
        if (r, col) in styles:
            s_idx = styles[(r, col)]
        cur_s[(r, col)] = s_idx
        if (r, col) in yellow:
            need_yellow_s.add(s_idx if s_idx is not None else 0)

    remap: dict[int, int] = {}
    if need_yellow_s:
        st_name = "xl/styles.xml"
        if st_name not in parts:
            raise ValueError("styles.xml paket icinde yok")
        new_st, remap = _ensure_yellow_styles(parts[st_name].decode("utf-8"), need_yellow_s)
        parts[st_name] = new_st.encode("utf-8")

    # --- satır satır yaz
    by_row: dict[int, dict[str, dict]] = {}
    for (r, col), v in values.items():
        ed = {"value": v}
        if (r, col) in styles:
            ed["style_override"] = styles[(r, col)]
        if (r, col) in yellow:
            base = cur_s[(r, col)]
            ed["style_override"] = remap.get(base if base is not None else 0)
        by_row.setdefault(r, {})[col] = ed

    missing_rows = []
    for r in sorted(by_row):
        rm = re.search(_ROW_RE.format(r=r), sheet_xml, re.S)
        if not rm:
            missing_rows.append(r)
            continue
        new_row = _patch_row(rm.group(0), r, by_row[r])
        sheet_xml = sheet_xml[:rm.start()] + new_row + sheet_xml[rm.end():]

    # --- sütun genişlikleri (yalnızca istenen sütun)
    for col, w in col_widths.items():
        sheet_xml = _set_col_width(sheet_xml, col_to_idx(col), w)

    parts[sheet] = sheet_xml.encode("utf-8")

    # --- yeniden paketle: sıkıştırma ve giriş sırası orijinalle aynı
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zo:
        for info in infos:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zi.internal_attr = info.internal_attr
            zi.create_system = info.create_system
            zo.writestr(zi, parts[info.filename])

    return {"sheet": sheet, "written": len(values),
            "yellow": len(yellow), "missing_rows": missing_rows}
