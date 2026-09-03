# -*- coding: utf-8 -*-
"""
Çekirdek motor: imzalanmış sözleşme smetalarındaki birim fiyatları kullanarak
ihale karşılaştırma tablosunun "Расчетная стоимость" bölümünü doldurur.

TAMAMEN YEREL ÇALIŞIR. Ağ erişimi yoktur, hiçbir veri dışarıya gönderilmez.
Bu modül yalnızca dosya sistemi okur/yazar.

Eşleşme kuralı: bir sözleşme reçetesinin birim fiyatı hedef satıra ancak isim
benzerliği eşiği (varsayılan %60) aşıldığında VE reçetenin ölçü birimi (G
sütunu, «Ед. изм») hedef satırın birimiyle uyumlu olduğunda yazılır. Birim
uyumu ubase() ile normalize edilerek karşılaştırılır («пог.м» = «м»). Uyumlu
birime sahip aday yoksa satır boş bırakılır, gerekçesi R sütununa yazılır.

Hedef tablo sütunları (alt başlık satırından otomatik bulunur):
  Материалы          -> birim fiyat        (yazılır)
  СМР                -> birim fiyat        (yazılır)
  Косвенные расходы  -> birim fiyat        (yazılır)
  referans sütunu    -> kaynak smeta adı   (yazılır; biçimi «Всего»/Q'dan kopya)
  diğer HER ŞEY      -> DOKUNULMAZ

KATI KURAL: hedef dosyada yalnızca Материалы / СМР / Косвенные расходы
(J/K/L) ve referans sütunu (R) hücrelerine yazılır. Başka hiçbir hücre,
satır, sütun, formül, başlık veya birleştirilmiş alan değiştirilmez.

R sütununun görünümü: her satırda Q sütunundaki hücrenin biçim indeksi
(font, dolgu, kenarlık, hizalama) aynen kopyalanır — başlık, lot, bölüm ve
kalem satırları Q ile birebir aynı görünür. Sütun genişliği de Q kadardır.
"""
from __future__ import annotations

import glob
import math
import os
import re
import zipfile
from copy import copy
from statistics import mean

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

import xlsx_patch

# --------------------------------------------------------------------- ayarlar
MIN_SIM_DEFAULT = 0.60     # isim benzerliği eşiği
MAX_USE_DEFAULT = 12       # ortalamaya girecek azami reçete sayısı
NEAR_FALLBACK = 0.45       # eşik altı "en yakın analog" tabanı
EPS = 0.02                 # karşılıklı eşleşmede yakın skor toleransı
NEW_VAT_DEFAULT = 0.22     # hedef tabloya yazılacak yeni KDV (НДС) oranı

YELLOW = PatternFill(fill_type="solid", start_color="FFFFFF00", end_color="FFFFFF00")

# ------------------------------------------------------------------ benzerlik
STOP = set("""и в на с по для при из до от к не или а также т ч тч включая учетом
том числе всего шт компл м м2 м3 мм см кг т руб под над за это его их что как
необходимости требуется случае объем объема объеме виды вида все всех""".split())


def toks(s: str) -> list[str]:
    s = str(s).lower().replace("ё", "е")
    s = re.sub(r"[^\wа-я0-9]+", " ", s)
    return [w[:6] for w in s.split() if w not in STOP and len(w) >= 3]


def sim(a: str, b: str) -> float:
    """Dice katsayısı: 0..1 arası isim benzerliği."""
    A, B = set(toks(a)), set(toks(b))
    if not A or not B:
        return 0.0
    return 2 * len(A & B) / (len(A) + len(B))


# ölçü birimi normalizasyonu (hedef tabloda G sütunu = «Ед. изм»)
UNIT_ALIAS = {
    # uzunluk
    "м": "m", "пог.м": "m", "погм": "m", "п.м": "m", "м.п": "m", "пм": "m",
    "мп": "m", "м/п": "m", "пог.метр": "m", "метр": "m", "метров": "m",
    # alan
    "м2": "m2", "м²": "m2", "кв.м": "m2", "м.кв": "m2", "м^2": "m2",
    # hacim
    "м3": "m3", "м³": "m3", "куб.м": "m3", "м.куб": "m3", "м^3": "m3",
    # ağırlık
    "т": "t", "тн": "t", "тонн": "t", "тонна": "t", "тонны": "t",
    "кг": "kg", "килограмм": "kg",
    # adet / komple
    "шт": "ea", "штук": "ea", "штука": "ea", "ед": "ea",
    "компл": "set", "комп": "set", "комплект": "set", "к-т": "set", "кт": "set",
    # zaman
    "мес": "mo", "месяц": "mo", "месяцев": "mo",
    "сут": "day", "сутки": "day", "день": "day",
    "м/час": "h", "маш/час": "h", "маш.-час": "h", "машчас": "h",
    "час": "h", "ч": "h", "смена": "shift",
    # diğer
    "л": "l", "литр": "l",
}


def ubase(u) -> str:
    """Ölçü birimini karşılaştırılabilir bir anahtara indirger.

    Boşluk / büyük-küçük harf / «ё» ve sondaki nokta yok sayılır, eşdeğer
    yazımlar tek anahtara toplanır: «пог.м» = «м/п» = «м» -> "m".
    """
    s = str(u).strip().lower().replace("ё", "е").replace(" ", "").rstrip(".")
    return UNIT_ALIAS.get(s, s)


def ucompat(tu: str, su) -> bool:
    """Kaynak reçetenin ölçü birimi hedef satırın birimiyle uyumlu mu?

    `tu` hedef birimin ubase() değeridir. Hedef satırda birim yazmıyorsa
    karşılaştırma yapılamaz; o satırda birim şartı uygulanmaz — aksi hâlde
    hiçbir aday kalmaz ve satır gereksiz yere boş kalırdı.
    """
    if not tu:
        return True
    return ubase(su) == tu


# --------------------------------------- ölçü birimi dönüşümü (delgi işleri)
# Lider delgi kimi smetada metre (₽/м), kimisinde hacim (₽/м³) üzerinden
# fiyatlanmış. İkisini aynı ortalamaya sokabilmek için metre fiyatını hacim
# fiyatına çevirmek gerekir; bunun için delik ÇAPI şarttır ve çap yalnızca
# kalem adından okunur — asla tahmin edilmez.
DIA_RE = re.compile(r"(?:ø|d\s*=|диаметр\w*|шнеком)\s*(\d{2,4})\s*(?:мм)?", re.I)

# Hedef kalemin çapına göre kabul aralığı: ±%50 (Ø500 için 250..750 mm).
# Ø132 pilot delgi ile Ø500 lider delgi aynı iş değildir — matematiksel olarak
# çevrilebilse de ortalamaya girmemesi gerekir.
DIA_TOL = 0.5

# Dönüşümde ölçeklenecek fiyat alanları. KDV ve endeksleme kırılımları da
# ölçeklenir, aksi hâlde raporun «öncesi / sonrası» sayıları tutarsız kalır.
_PRICE_KEYS = ("mat", "smr", "kos", "tot",
               "mat_net", "smr_net", "kos_net",
               "mat_gross0", "smr_gross0", "kos_gross0",
               "mat_pre_idx", "smr_pre_idx", "kos_pre_idx")


def parse_dia_mm(name) -> int | None:
    """Kalem adından delik çapını mm olarak okur; okuyamazsa None.

    Tanınan yazımlar: «Ø650мм», «d=500 мм», «диаметром 500мм»,
    «шнеком 550 мм». «Ø***мм» gibi çapı belirsiz adlar None döner.
    """
    m = DIA_RE.search(str(name).replace("ё", "е"))
    if not m:
        return None
    d = int(m.group(1))
    return d if 50 <= d <= 3000 else None


def m3_per_m(dia_mm: int) -> float:
    """1 metre delginin hacmi: A = π d² / 4  (m³/m)."""
    return math.pi * (dia_mm / 1000.0) ** 2 / 4.0


def to_unit(s: dict, need: str, target_name: str = "") -> dict | None:
    """Reçeteyi `need` birimine getirir; getiremezse None döner.

    Birimi zaten `need` ise reçete olduğu gibi kullanılır. Tek dönüşüm delgi
    işlerinde metre fiyatının hacim fiyatına çevrilmesidir:

        ₽/м³ = (₽/м) ÷ (π d² / 4)

    Çapı adında yazmayan reçete çevrilemez ve elenir — hedefin çapı ona
    atanmaz, çünkü yanlış çap sessiz bir hesap hatası olurdu. Çapı hedeften
    DIA_TOL kadar uzak olan reçete de elenir.

    Dönüşüm KOPYA üzerinde yapılır; kaynak listesindeki reçete bozulmaz.
    """
    su = ubase(s["unit"])
    if su == need:
        return s
    if not (su == "m" and need == "m3"):
        return None
    d = parse_dia_mm(s["name"])
    if not d:
        return None
    dt = parse_dia_mm(target_name)
    if dt and not (1 - DIA_TOL) * dt <= d <= (1 + DIA_TOL) * dt:
        return None
    a = m3_per_m(d)
    c = dict(s)
    for k in _PRICE_KEYS:
        v = c.get(k)
        if isinstance(v, (int, float)):
            c[k] = v / a
    c["unit"] = "м3"
    c["unit_conv"] = f"Ø{d}: ₽/м ÷ {a:.5f}"
    return c


# ------------------------------------------------- anlamsal eşleşme kuralları
# Otomatik isim benzerliğinin yakalayamadığı, ancak aynı işi ifade eden kalemler.
# Satır numarasına DEĞİL kalem ADINA bağlıdır; böylece başka tablolarda da çalışır.
# (hedef_ad_regex, kaynak_ad_regex, gerekli_birim | None, açıklama)
SEMANTIC_RULES: list[tuple[str, str, str | None, str]] = [
    (r"труба ограждения",
     r"(поставка и стыковка труб 530|погружение (в |ограждения)|"
     r"устройству промежуточных опор из труб)", "t",
     "boru tedarik + cakma, ton bazinda"),

    (r"заполнение труб ограждения",
     r"(заполнение холостого хода .*(песк|грунт)|обратная засыпка полости песком)", "m3",
     "boru ici kum/grunt dolgusu"),

    (r"^швеллер",
     r"(швеллер|узлов крепления|узлов распорной системы|узлы обвязки)", "t",
     "svellerli dagitim kusagi / baglanti dugumleri"),

    (r"уголок стальной.*забирк",
     r"крепления забирки", "t",
     "zabirka kose profili"),

    (r"доска .*забирк",
     r"(деревянн\w* (элемент|забирк)|забирки t=40)", "m3",
     "zabirka ahsap elemani"),

    (r"подкос",
     r"(монтаж труб распорной системы|распорной системы из (стальных )?труб|"
     r"распорно-распределительной системы из труб)", "t",
     "celik boru payanda = rasporka boru montaji"),

    (r"грунтовых анкеров ан-",
     r"грунтовые анкеры аг-", "ea",
     "adet bazli komple grunt ankraji"),

    (r"бурение лидерных скважин d=",
     r"(лидерн\w* бурени\w*|бурени\w* лидерных скважин)", "m3",
     "lider delgi: hedef m3; metre fiyatli receteler capindan m3'e cevrilir"),

    (r"^обратная засыпка песком$",
     r"(обратная засыпка полости песком|засыпка песком|"
     r"заполнение холостого хода бурения песком)", "m3",
     "kum ile geri dolgu"),

    (r"распределительных поясов",
     r"(распределительн\w* (поя|бал)|распределительного пояса)", "t",
     "dagitim kusagi"),

    (r"угловая распорка",
     r"(распорной системы из (стальных )?труб|монтаж труб распорной системы|"
     r"распорно-распределительной системы из труб)", "t",
     "kose rasporkasi"),
]

# Kaynaklarda gerçek karşılığı olmayan kalemler: uydurma fiyat yerine boş bırakılır.
NO_ANALOG_RULES: list[tuple[str, str]] = [
    (r"аренда.*(модул|containex)",
     "аналог не найден: в сметах нет аренды модулей за мес "
     "(есть только устройство мобильных зданий, компл)"),
]


# ------------------------------------------------------- БАНКОВСКИЕ ГАРАНТИИ
# Üç banka garantisi kalemi smeta ortalamasıyla DEĞİL, formülle hesaplanır.
# Sonuç YALNIZCA СМР (K) sütununa yazılır; Материалы/Косвенные dokunulmaz.
#
#   1) на возврат аванса            : сумма = итог × % аванса          , срок работ
#   2) на исполнение гарантийных …  : сумма = итог × % performance bond, срок работ
#   3) на исполнение обязательств … : сумма = итог × % гар. удержания  , срок гарантии
#
#   стоимость БГ = сумма × комиссия банка × срок (мес) / 12 × (1 + НДС)
#
# «итог» (общая стоимость) = Σ (цена × кол-во) по ВСЕМ ОСТАЛЬНЫМ позициям
# таблицы; сами три позиции БГ в базу не входят — иначе расчёт был бы
# циклическим (стоимость БГ зависела бы от стоимости БГ).
BG_VAT_DEFAULT = 0.22           # комиссия банка облагается НДС 22%

# Kullanıcıdan alınan 6 girdi. Yüzdeler DAİMA yüzde olarak yorumlanır:
# 30 -> 0.30, «0,5» -> 0.005. Süreler ay cinsindendir.
BG_FIELDS = ("work_months", "advance_pct", "bank_fee_pct",
             "perf_bond_pct", "retention_pct", "guarantee_months")
BG_PCT_FIELDS = ("advance_pct", "bank_fee_pct", "perf_bond_pct", "retention_pct")

BG_RULES: list[dict] = [
    {"key": "advance",
     "rx": r"банковск\w*\s+гарант\w*.*аванс",
     "title": "Банковская гарантия на возврат аванса",
     "pct": "advance_pct", "term": "work_months",
     "sum_label": "аванс", "term_label": "срок работ",
     "need": "аванс, % и срок работ, мес"},
    {"key": "warranty",
     "rx": r"банковск\w*\s+гарант\w*.*гарантийн\w*\s+обязательств",
     "title": "Банковская гарантия на исполнение гарантийных обязательств",
     "pct": "perf_bond_pct", "term": "work_months",
     "sum_label": "performance bond", "term_label": "срок работ",
     "need": "performance bond, % и срок работ, мес"},
    # Bu garanti farkli tablolarda iki bicimde adlandiriliyor:
    #   «... на исполнение обязательств по договору»  ve
    #   «... на гарантийное удержание выполненных работ»
    # Ikisi de ayni seydir (retention_pct + guarantee_months), bu yuzden
    # regex her iki yazimi da kabul eder.
    {"key": "contract",
     "rx": r"банковск\w*\s+гарант\w*.*(обязательств.*договор|удержани)",
     "title": "Банковская гарантия на исполнение обязательств по договору",
     "pct": "retention_pct", "term": "guarantee_months",
     "sum_label": "гарантийное удержание", "term_label": "срок гарантии",
     "need": "гарантийное удержание, % и срок гарантии, мес"},
]
BG_BY_KEY = {r["key"]: r for r in BG_RULES}
_BG_RX = [(r["key"], re.compile(r["rx"], re.I)) for r in BG_RULES]


def _numx(v):
    """_num gibi, ama «=140000» türü sabit formülleri de sayıya çevirir."""
    n = _num(v)
    if n is not None:
        return n
    if isinstance(v, str) and v.startswith("="):
        return _num(v[1:])
    return None


def _m(x) -> str:
    return "—" if x is None else f"{x:,.2f}".replace(",", " ")


def _pc(x) -> str:
    """0.055 -> «5,5%»"""
    if x is None:
        return "—"
    t = f"{x * 100:.4f}".rstrip("0").rstrip(".")
    return t.replace(".", ",") + "%"


def _mo(x) -> str:
    return "—" if x is None else f"{x:g}"


def bg_key(name) -> str | None:
    """Kalem adı üç banka garantisinden birine mi ait? (değilse None)"""
    for key, rx in _BG_RX:
        if rx.search(str(name)):
            return key
    return None


def bg_params(src: dict | None) -> dict | None:
    """
    Formdan/JSON'dan gelen 6 girdiyi normalize eder.
    Banka komisyonu verilmemişse None döner — o zaman BG kalemleri
    eskisi gibi smeta ortalamasıyla doldurulur.
    """
    if not src:
        return None
    out: dict = {}
    for k in BG_FIELDS:
        v = src.get(k)
        if isinstance(v, str):
            v = v.strip().replace("%", "").replace(" ", "").replace(",", ".")
        if v in (None, ""):
            out[k] = None
            continue
        try:
            out[k] = float(v)
        except (TypeError, ValueError):
            out[k] = None
    for k in BG_PCT_FIELDS:
        if out[k] is not None:
            out[k] = out[k] / 100.0
    vat = src.get("vat")
    out["vat"] = BG_VAT_DEFAULT if vat in (None, "") else float(vat)
    if not out["bank_fee_pct"]:
        return None
    return out


def bg_amounts(base_total: float, p: dict) -> dict:
    """
    Üç BG kaleminin tutarını hesaplar.
    base_total: BG kalemleri hariç toplam sözleşme bedeli (KDV'li).
    Döner: {key: {...} | None} — parametresi eksik olan kalem None.
    """
    fee, vat = p["bank_fee_pct"], p["vat"]
    out: dict = {}
    for rule in BG_RULES:
        pct, term = p.get(rule["pct"]), p.get(rule["term"])
        if pct is None or term is None:
            out[rule["key"]] = None
            continue
        amount = base_total * pct              # аванс / PB / удержание
        net = round(amount * fee * term / 12.0, 2)   # комиссия банка за срок
        gross = round(net * (1.0 + vat), 2)          # + НДС
        out[rule["key"]] = {
            "base": round(base_total, 2), "pct": pct, "amount": round(amount, 2),
            "fee": fee, "term": term, "vat": vat,
            # нетто + НДС = итог копейка в копейку (все три из одних округлений)
            "net": net, "vat_sum": round(gross - net, 2), "gross": gross,
        }
    return out


def bg_text(rule: dict, d: dict) -> str:
    """K sütunundaki değerin nasıl çıktığını anlatan denetlenebilir metin."""
    return (f"расчёт БГ: {rule['sum_label']} = {_m(d['base'])} × {_pc(d['pct'])} "
            f"= {_m(d['amount'])}; × комиссия банка {_pc(d['fee'])} × "
            f"{rule['term_label']} {_mo(d['term'])} мес / 12 = {_m(d['net'])}; "
            f"+ НДС {_pc(d['vat'])} = {_m(d['gross'])}")


# «Дополнительная информация» blokundan öneri (ön dolgu) değerleri
BG_HINTS: list[tuple[str, str]] = [
    ("work_months",      r"срок\s+(выполнени\w*\s+смр|работ|смр)"),
    ("guarantee_months", r"гаранти\w*\s+на\s+работы"),
    ("advance_pct",      r"аванс"),
    ("perf_bond_pct",    r"performance\s*bond"),
    ("retention_pct",    r"гарантийн\w*\s+удержани"),
]
_PCT_IN_TEXT = re.compile(r"(\d+(?:[.,]\d+)?)\s*%")

# Formda («girdi adımı») kutuların ÖN DOLGUSU: tabloda karşılığı bulunamayan
# alanlar bu sabitlerle açılır. Tablodan okunan «Дополнительная информация»
# değerleri normalde bunların önüne geçer; kullanıcı da elle değiştirebilir.
BG_DEFAULTS: dict[str, float] = {
    "work_months":      6,
    "advance_pct":      20,
    "bank_fee_pct":     3,
    "perf_bond_pct":    3,
    "retention_pct":    1.5,
    "guarantee_months": 24,
}

# Bu alanlar tabloda ne yazıyorsa yazsın HER ZAMAN BG_DEFAULTS ile açılır
# (garanti kesintisi sözleşmelerde sabit) — kullanıcı elle değiştirebilir.
BG_FORCED: frozenset[str] = frozenset({"retention_pct"})


def scan_target_bg(target_path: str) -> dict:
    """
    Hedef tabloyu İŞLEM ÖNCESİ inceler (arayüzün «girdi adımı» için):
      rows  — bulunan üç BG kalemi (satır, ad, key)
      hints — «Дополнительная информация» bloğundan öneri değerler
    Dosyaya hiçbir şey yazılmaz.
    """
    out: dict = {"rows": [], "hints": {}}
    try:
        ws = openpyxl.load_workbook(target_path).worksheets[0]
    except Exception:
        return out

    hdr, name_col, cols = _find_header(ws)
    if hdr:
        c_sec = cols.get("№ раздела") or 2
        for r in range(hdr + 2, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if a is not None and str(a).strip().startswith("ИТОГО"):
                break
            nm = ws.cell(r, name_col).value
            if not nm or ws.cell(r, c_sec).value not in (None, ""):
                continue
            k = bg_key(nm)
            if k:
                out["rows"].append({"row": r, "name": str(nm).strip(), "key": k,
                                    "title": BG_BY_KEY[k]["title"]})

    # öneri değerler YALNIZCA «Дополнительная информация» bloğundan okunur:
    # tablo gövdesindeki kalem adları da «аванс» gibi kelimeler içeriyor.
    start = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and "дополнительн" in v.lower():
            start = r + 1
            break
        if start is None and isinstance(v, str) and v.strip().startswith("ИТОГО"):
            start = r + 1                      # блок ниже итогов
    for r in range(start or 1, ws.max_row + 1):
        label = " ".join(str(ws.cell(r, c).value) for c in range(1, 10)
                         if isinstance(ws.cell(r, c).value, str)).lower()
        if not label:
            continue
        for field, rx in BG_HINTS:
            if field in out["hints"] or not re.search(rx, label):
                continue
            val = None
            for c in range(10, min(ws.max_column, 60) + 1):
                val = _numx(ws.cell(r, c).value)
                if val is not None:
                    break
            if val is None:                      # «…удержания 5%» — из текста
                m = _PCT_IN_TEXT.search(label)
                val = float(m.group(1).replace(",", ".")) if m else None
            if val is not None:
                out["hints"][field] = val
    return out


# ---------------------------------------------------------------- yardımcılar
def _num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


# ------------------------------------------------------------------- КДВ/НДС
VAT_HDR_RX = re.compile(r"НДС\s*(\d{1,2}(?:[.,]\d+)?)\s*%", re.I)


def detect_vat(ws, hdr_row: int) -> tuple[float | None, str]:
    """
    Smetada uygulanmış mevcut KDV (НДС) oranını tespit eder.

    İki bağımsız kaynak kullanılır ve karşılaştırılır:
      1) başlık metni  — «Цена за ед. изм., RUB, ОСН, с учетом НДС 20%»
      2) ИТОГО blokları — «с учетом НДС» / «без учета НДС» oranı

    Döner: (oran | None, nasıl bulunduğunun açıklaması)
    """
    # 1) başlık satırı: "Цена за ед..." veya "Стоимость всего..." hücresi
    from_hdr = None
    for r in (hdr_row, hdr_row - 1, hdr_row + 1):
        if r < 1:
            continue
        for c in range(1, 40):
            v = ws.cell(r, c).value
            if not isinstance(v, str):
                continue
            m = VAT_HDR_RX.search(v)
            if m and ("цена за ед" in v.lower() or "стоимость всего" in v.lower()):
                from_hdr = round(float(m.group(1).replace(",", ".")) / 100, 4)
                break
        if from_hdr is not None:
            break

    # 2) ИТОГО с учетом НДС / без учета НДС
    gross = net = None
    for r in range(1, ws.max_row + 1):
        for c in range(1, 8):
            v = ws.cell(r, c).value
            if not isinstance(v, str):
                continue
            t = v.strip().lower()
            if not t.startswith("итого"):
                continue
            nums = [ws.cell(r, cc).value for cc in range(c + 1, c + 22)]
            nums = [x for x in nums if isinstance(x, (int, float)) and x]
            if not nums:
                continue
            if "без учет" in t and net is None:
                net = nums[0]
            elif "с учет" in t and gross is None:
                gross = nums[0]
    from_tot = None
    if gross and net:
        from_tot = round(gross / net - 1, 4)

    if from_hdr is not None and from_tot is not None:
        if abs(from_hdr - from_tot) <= 0.005:
            return from_hdr, f"заголовок {from_hdr:.0%} = ИТОГО {from_tot:.2%}"
        return from_hdr, (f"заголовок {from_hdr:.0%}, но ИТОГО даёт {from_tot:.2%} "
                          f"— взят заголовок, требуется проверка")
    if from_hdr is not None:
        return from_hdr, f"заголовок {from_hdr:.0%}"
    if from_tot is not None:
        return from_tot, f"ИТОГО с НДС / без НДС = {from_tot:.2%}"
    return None, "ставка НДС не найдена"


def revat(records: list[dict], new_vat: float = NEW_VAT_DEFAULT) -> dict:
    """
    Kayıtlardaki KDV'li birim fiyatları yeni orana çevirir.

        нетто      = брутто / (1 + текущая ставка)
        новое НДС  = нетто * new_vat
        новое брутто = нетто * (1 + new_vat)

    Orijinal değerler *_gross0, KDV'siz değerler *_net alanlarında saklanır;
    mat/smr/kos/tot alanları YENİ brüt fiyatla değiştirilir — böylece
    eşleştirme ve ortalama zinciri değişmeden yeni fiyatlarla çalışır.
    Oranı tespit edilemeyen kayıt dokunulmadan bırakılır.
    """
    stats = {"converted": 0, "already": 0, "unknown": 0, "rates": {}}
    for s in records:
        v = s.get("vat")
        for k in ("mat", "smr", "kos", "tot"):
            s[k + "_gross0"] = s[k]
        if v is None:
            s["vat_new"] = None
            s["vat_note"] = "ставка не определена — цена оставлена как есть"
            stats["unknown"] += 1
            continue
        if abs(v - new_vat) > 1e-9:
            stats["rates"][v] = stats["rates"].get(v, 0) + 1
        f = (1.0 + new_vat) / (1.0 + v)
        for k in ("mat", "smr", "kos", "tot"):
            net = s[k] / (1.0 + v)
            s[k + "_net"] = net
            s[k + "_vat"] = net * new_vat
            s[k] = s[k] * f
        s["vat_new"] = new_vat
        s["vat_factor"] = f
        if abs(v - new_vat) < 1e-9:
            stats["already"] += 1
        else:
            stats["converted"] += 1
    return stats


# ---------------------------------------------------------------- ИНДЕКСАЦИЯ
# Dosya adindan teklif yili tespiti + yillik enflasyonla bugune endeksleme.
YEAR_MIN = 2000
_YEAR_RX = re.compile(r"(?<!\d)(20[0-4]\d)(?!\d)")
# ГОСТ 7473-2010, СП 22.13330-2016 gibi standart kodlarindaki yil, teklif yili degildir
_STD_RX = re.compile(r"\d{3,6}\s*[-–.]\s*(?:19|20)\d{2}")


def detect_year(name: str, base_year: int | None = None) -> tuple[int | None, str]:
    """
    Dosya adindan teklif yilini cikarir:
        «Taseron_Teklif_2022.xlsx»            -> 2022
        «Teklif_2024_ProjeA.xlsx»             -> 2024
        «Оферта_..._823-ТУ_лот №1 - 2026.xlsx» -> 2026

    Standart/GOST kodlarindaki yillar (ГОСТ 7473-2010) yil sanilmaz.
    Adda birden fazla yil varsa SONUNCUSU alinir ve not dusulur.
    Doner: (yil | None, aciklama)
    """
    hi = base_year if base_year else 2049
    cleaned = _STD_RX.sub(" ", os.path.splitext(os.path.basename(name))[0])
    found = [int(y) for y in _YEAR_RX.findall(cleaned) if YEAR_MIN <= int(y) <= hi]
    if not found:
        return None, "год не найден в имени файла"
    if len(set(found)) > 1:
        return found[-1], (f"в имени несколько лет {sorted(set(found))} — взят "
                           f"последний ({found[-1]}), требуется проверка")
    return found[0], f"год из имени файла: {found[0]}"


def detect_years_in_dir(src_dir: str, base_year: int | None = None) -> list[dict]:
    """
    Klasordeki her .xlsx icin tespit edilen teklif yili (arayuzun «input adimi»
    icin: islem baslamadan once hangi yillarin bulundugunu gostermek).
    """
    out = []
    for p in sorted(glob.glob(os.path.join(src_dir, "*.xlsx"))):
        base = os.path.basename(p)
        if base.startswith("~$"):
            continue
        y, note = detect_year(base, base_year)
        out.append({"file": base, "year": y, "note": note})
    return out


def index_factor(year: int | None, inflation: dict, base_year: int,
                 offer_pos: float = 0.5, base_fraction: float = 1.0,
                 include_offer_year: bool | None = None) -> tuple[float, list, list]:
    """
    Teklif yilindan base_year'a kumulatif enflasyon katsayisi.

    Teklif, kendi yili icinde `offer_pos` konumuna yerlestirilir (0 = yil basi,
    0.5 = yil ortasi, 1 = yil sonu); hedef nokta base_year + base_fraction.
    Her takvim yilinin enflasyonu, [teklif; hedef] araliginin o yila dusen
    kismi (agirlik w) kadar uygulanir:

        katsayi = П (1 + инфляция_года × w_года)

    Ornek: teklif 2025 ortasi, hedef 2026'nin %63'u
        2025: w = 0.50    2026: w = 0.63
    Doner: (katsayi, [(yil, oran, agirlik), ...], [orani girilmemis yillar])
    """
    if include_offer_year is not None and offer_pos is None:
        offer_pos = 0.0 if include_offer_year else 1.0
    offer_pos = min(max(float(0.5 if offer_pos is None else offer_pos), 0.0), 1.0)
    base_fraction = min(max(float(base_fraction), 0.0), 1.0)

    steps: list = []
    missing: list = []
    if year is None:
        return 1.0, steps, missing
    start = year + offer_pos
    end = base_year + base_fraction
    if end <= start:
        return 1.0, steps, missing

    f = 1.0
    for y in range(year, base_year + 1):
        w = min(y + 1.0, end) - max(float(y), start)
        if w <= 1e-9:
            continue
        r = inflation.get(y, inflation.get(str(y)))
        if r is None:
            missing.append(y)
            continue
        f *= 1.0 + r * w
        steps.append((y, r, round(w, 4)))
    return f, steps, missing


def index_prices(records: list[dict], inflation: dict, base_year: int,
                 offer_pos: float = 0.5, base_fraction: float = 1.0,
                 year_overrides: dict | None = None) -> dict:
    """
    Gecmis yil tekliflerinin birim fiyatlarini base_year seviyesine endeksler.

    Endeksleme oncesi degerler *_pre_idx alanlarinda saklanir; mat/smr/kos/tot
    endekslenmis fiyatla degistirilir — eslestirme ve ortalama zinciri
    degismeden guncel fiyatlarla calisir. Yili bilinmeyen dosya dokunulmaz.

    year_overrides: {dosya_adi: yil} — ada guvenilmedigi durumda elle atama.
    """
    # oran yüzde (25 -> %25) veya kesir (0.25 -> %25) olarak verilebilir;
    # normalizasyon YALNIZCA burada yapılır.
    inflation = {int(k): (float(v) / 100.0 if abs(float(v)) >= 1.0 else float(v))
                 for k, v in (inflation or {}).items() if v not in (None, "")}
    ov = {str(k).strip().lower(): int(v)
          for k, v in (year_overrides or {}).items() if v}
    cache: dict = {}
    stats = {"base_year": base_year, "offer_pos": offer_pos,
             "base_fraction": base_fraction, "inflation": dict(inflation),
             "files": {}, "years": {}, "missing": [], "indexed": 0,
             "unchanged": 0, "unknown_year": 0}
    missing: set = set()
    for s in records:
        base = os.path.basename(s["file"])
        y = ov.get(base.lower())
        note = f"год задан вручную: {y}" if y else None
        if y is None:
            y, note = detect_year(base, base_year)
        s["year"], s["year_note"] = y, note
        if y not in cache:
            cache[y] = index_factor(y, inflation, base_year,
                                    offer_pos, base_fraction)
        f, steps, miss = cache[y]
        missing.update(miss)
        for k in ("mat", "smr", "kos", "tot"):
            s.setdefault(k + "_gross0", s[k])   # KDV çevrimi yapılmadıysa da
            s[k + "_pre_idx"] = s[k]            # «цена сметы» doğru kalsın
            s[k] = s[k] * f
        s["idx_factor"] = f
        s["idx_steps"] = steps
        if base not in stats["files"]:
            stats["files"][base] = {"year": y, "factor": f, "steps": steps,
                                    "note": note, "missing": miss, "items": 0}
        stats["files"][base]["items"] += 1
        key = "—" if y is None else y
        stats["years"][key] = stats["years"].get(key, 0) + 1
        if y is None:
            stats["unknown_year"] += 1
        elif abs(f - 1.0) > 1e-12:
            stats["indexed"] += 1
        else:
            stats["unchanged"] += 1
    stats["missing"] = sorted(missing)
    return stats


def clone_style(dst, src_cell):
    dst.font = copy(src_cell.font)
    dst.fill = copy(src_cell.fill)
    dst.border = copy(src_cell.border)
    dst.alignment = copy(src_cell.alignment)
    dst.number_format = src_cell.number_format
    dst.protection = copy(src_cell.protection)


def _find_header(ws, max_scan=40):
    """'Наименование работ' başlığının satır ve sütun haritasını döndürür."""
    for r in range(1, min(ws.max_row, max_scan) + 1):
        for c in range(1, 20):
            if str(ws.cell(r, c).value).strip() == "Наименование работ":
                cols = {}
                for cc in range(1, 25):
                    v = ws.cell(r, cc).value
                    if v is None:
                        continue
                    key = str(v).strip().rstrip().lower()
                    cols.setdefault(key, cc)
                return r, c, cols
    return None, None, None


def _audit(orig_path: str, new_path: str, allowed_cols: set[int],
           width_exempt: set[str] | None = None) -> list[str]:
    """
    Çıktının orijinalden YALNIZCA allowed_cols sütunlarında farklı olduğunu
    doğrular. Üç düzeyde bakar:
      1) ZIP paket yapısı — kaybolan/eklenen parça, izinsiz değişen parça
      2) Hücre değerleri (formüller dahil)
      3) Sayfa/sütun/satır düzeyi özellikler ve birleştirilmiş alanlar
    width_exempt: genişliği değişmesine izin verilen sütun harfleri (ör. {"R"}).
    Döner: ihlal listesi (boş = temiz).
    """
    width_exempt = width_exempt or set()
    v: list[str] = []

    # 1) paket düzeyi
    with zipfile.ZipFile(orig_path) as za, zipfile.ZipFile(new_path) as zb:
        na = {i.filename for i in za.infolist()}
        nb = {i.filename for i in zb.infolist()}
        for n in sorted(na - nb):
            v.append(f"пропала часть пакета: {n}")
        for n in sorted(nb - na):
            v.append(f"добавлена часть пакета: {n}")
        sheet = xlsx_patch._sheet_path(za)
        # sayfa ve styles dışındaki her parça bayt bayt aynı olmalı
        for n in sorted(na & nb):
            if n in (sheet, "xl/styles.xml"):
                continue
            if za.read(n) != zb.read(n):
                v.append(f"изменена часть пакета: {n}")
        # styles.xml yalnızca EKLEME içerebilir (mevcut girdiler korunmalı)
        sa = za.read("xl/styles.xml").decode("utf-8") if "xl/styles.xml" in na else ""
        sb = zb.read("xl/styles.xml").decode("utf-8") if "xl/styles.xml" in nb else ""
        if sa != sb:
            for tag in ("cellXfs", "fills"):
                ma = re.search(rf"<{tag}[^>]*>(.*?)</{tag}>", sa, re.S)
                mb = re.search(rf"<{tag}[^>]*>(.*?)</{tag}>", sb, re.S)
                if ma and mb and not mb.group(1).startswith(ma.group(1)):
                    v.append(f"styles.xml: {tag} изменён, а не дополнен")
        # sayfa XML'inde yazdırma/koruma blokları korunmalı
        xa = za.read(sheet).decode("utf-8")
        xb = zb.read(sheet).decode("utf-8")
        tags = ["headerFooter", "pageSetup", "pageMargins", "printOptions",
                "sheetProtection", "dataValidation", "conditionalFormatting",
                "autoFilter", "hyperlink", "sheetView", "mergeCells",
                "legacyDrawing", "drawing", "extLst", "rowBreaks", "colBreaks"]
        if not width_exempt:
            # R'nin genişliği ayarlanınca <col> aralığı bölünür; bu beklenen.
            tags.append("cols")
        for tag in tags:
            if xa.count("<" + tag) != xb.count("<" + tag):
                v.append(f"лист: блок <{tag}> изменён")

    # 2) hücre değerleri + 3) sayfa özellikleri
    a = openpyxl.load_workbook(orig_path).worksheets[0]
    b = openpyxl.load_workbook(new_path).worksheets[0]
    for r in range(1, max(a.max_row, b.max_row) + 1):
        for c in range(1, max(a.max_column, b.max_column) + 1):
            if c in allowed_cols:
                continue
            if a.cell(r, c).value != b.cell(r, c).value:
                v.append(f"{get_column_letter(c)}{r}")
                if len(v) >= 60:
                    return v
    if sorted(map(str, a.merged_cells.ranges)) != sorted(map(str, b.merged_cells.ranges)):
        v.append("объединённые ячейки изменены")
    wa = {k: (d.width, d.hidden) for k, d in a.column_dimensions.items()
          if k not in width_exempt}
    wb_ = {k: (d.width, d.hidden) for k, d in b.column_dimensions.items()
           if k not in width_exempt}
    if wa != wb_:
        bad_w = sorted(k for k in set(wa) | set(wb_) if wa.get(k) != wb_.get(k))
        v.append(f"ширина столбцов изменена: {bad_w}")
    if {k: (d.height, d.hidden) for k, d in a.row_dimensions.items()} != \
       {k: (d.height, d.hidden) for k, d in b.row_dimensions.items()}:
        v.append("высота строк изменена")
    return v


def _sub_labels(ws, sub_row, span=45):
    """Alt başlık satırındaki etiket -> [sütun...] haritası."""
    out: dict[str, list[int]] = {}
    for c in range(1, span):
        v = ws.cell(sub_row, c).value
        if v is None:
            continue
        out.setdefault(str(v).strip(), []).append(c)
    return out


# ============================================================ 1) KAYNAK OKUMA
def extract_sources(src_dir: str) -> tuple[list[dict], list[dict]]:
    """
    Klasördeki tüm .xlsx tekliflerden kalem/birim fiyat çıkarır.
    Döner: (kayitlar, dosya_raporu)
    """
    records: list[dict] = []
    report: list[dict] = []

    files = sorted(glob.glob(os.path.join(src_dir, "*.xlsx")))
    for f in files:
        base = os.path.basename(f)
        if base.startswith("~$"):          # Excel kilit dosyası
            continue
        try:
            wb = openpyxl.load_workbook(f, data_only=True)
        except Exception as e:
            report.append({"file": base, "items": 0, "note": f"okunamadi: {e}"})
            continue

        ws = wb.worksheets[0]
        hdr, name_col, cols = _find_header(ws)
        if not hdr:
            report.append({"file": base, "items": 0, "note": "baslik bulunamadi"})
            continue

        sub = hdr + 1
        labels = _sub_labels(ws, sub)

        def first(label):
            v = labels.get(label)
            return v[0] if v else None

        c_mat = first("Материалы")
        c_smr = first("СМР")
        c_kos = first("Косвенные расходы")
        c_tot = first("Всего")
        if not any((c_mat, c_smr, c_kos)):
            report.append({"file": base, "items": 0, "note": "fiyat sutunlari bulunamadi"})
            continue

        c_unit = cols.get("ед. изм") or cols.get("ед.изм") or cols.get("ед. изм.") or 7
        c_qty = cols.get("общее кол-во") or 8
        c_sec = cols.get("№ раздела") or 2

        # yüklenici adı
        contractor = None
        for r in range(1, hdr):
            for c in range(1, 15):
                if str(ws.cell(r, c).value).strip() == "Наименование контрагента":
                    for cc in range(c + 1, c + 10):
                        if ws.cell(r, cc).value:
                            contractor = str(ws.cell(r, cc).value).strip()
                            break
            if contractor:
                break
        if not contractor:
            m = re.search(r"Оферта_(.+?)_\d+-", base)
            contractor = m.group(1) if m else os.path.splitext(base)[0]

        m = re.search(r"_(\d+)-ТУ", base)
        tender = (m.group(1) + "-ТУ") if m else os.path.splitext(base)[0]

        # dosyada uygulanmış mevcut KDV (НДС) oranı
        vat, vat_note = detect_vat(ws, hdr)

        n = 0
        for r in range(sub + 1, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if a is not None and str(a).strip().startswith("ИТОГО"):
                break

            name = ws.cell(r, name_col).value
            if name is None or str(name).strip() == "":
                continue
            # bölüm/alt-bölüm başlığı (toplam satırı) -> kalem değil
            if ws.cell(r, c_sec).value not in (None, ""):
                continue

            mat = _num(ws.cell(r, c_mat).value) if c_mat else None
            smr = _num(ws.cell(r, c_smr).value) if c_smr else None
            kos = _num(ws.cell(r, c_kos).value) if c_kos else None
            if all(x is None for x in (mat, smr, kos)):
                continue

            tot = _num(ws.cell(r, c_tot).value) if c_tot else None
            records.append({
                "file": base, "tender": tender, "contractor": contractor, "row": r,
                "name": str(name).strip(),
                "unit": str(ws.cell(r, c_unit).value or "").strip(),
                "qty": _num(ws.cell(r, c_qty).value),
                "vat": vat, "vat_note": vat_note,
                "mat": mat or 0.0, "smr": smr or 0.0, "kos": kos or 0.0,
                "tot": tot if tot is not None else (mat or 0) + (smr or 0) + (kos or 0),
            })
            n += 1

        report.append({"file": base, "items": n, "contractor": contractor,
                       "tender": tender, "vat": vat, "vat_note": vat_note,
                       "note": "ok"})

    return records, report


# ======================================================== 2) HEDEF TABLO DOLDUR
def fill_target(target_path: str, sources: list[dict], out_path: str,
                min_sim: float = MIN_SIM_DEFAULT,
                max_use: int = MAX_USE_DEFAULT,
                bg: dict | None = None) -> dict:
    """
    Hedef tabloyu doldurur ve out_path'e kaydeder.
    YALNIZCA Материалы/СМР/Косвенные расходы hücrelerine yazar; dosyadaki
    diğer hiçbir hücreye, formüle, başlığa veya biçime dokunmaz.

    bg: bg_params() ile normalize edilmiş banka garantisi parametreleri.
        Verilirse üç «Банковская гарантия …» kalemi smeta ortalamasıyla DEĞİL
        formülle hesaplanır ve sonuç yalnızca СМР (K) sütununa yazılır.
    """
    src = [s for s in sources if s.get("tot")]
    if not src:
        raise ValueError("Kaynak smetalarda fiyatlı kalem bulunamadi.")

    wb = openpyxl.load_workbook(target_path)
    ws = wb.worksheets[0]
    wsv = openpyxl.load_workbook(target_path, data_only=True).worksheets[0]

    hdr, name_col, cols = _find_header(ws)
    if not hdr:
        raise ValueError("Hedef tabloda 'Наименование работ' basligi bulunamadi.")

    sub = hdr + 1
    labels = _sub_labels(ws, sub)

    # "Расчетная стоимость" bloğu = ilk Материалы/СМР/Косвенные/Всего grubu
    def nth(label, i=0):
        v = labels.get(label, [])
        return v[i] if len(v) > i else None

    c_mat, c_smr, c_kos, c_tot = (nth("Материалы"), nth("СМР"),
                                  nth("Косвенные расходы"), nth("Всего"))
    if not all((c_mat, c_smr, c_kos)):
        raise ValueError("Hedef tabloda Материалы/СМР/Косвенные sutunlari bulunamadi.")

    # referans sütunu: "Стоимость всего" bloğunun Всего'sundan sonraki ilk sütun.
    # Biçimi bu Всего sütunundan (Q) kopyalanır.
    tot2 = nth("Всего", 1)
    c_style_src = tot2 or c_tot or c_kos      # biçim kaynağı = Q
    c_ref = c_style_src + 1

    c_unit = cols.get("ед. изм") or cols.get("ед.изм") or 7
    c_qty = cols.get("общее кол-во") or 8
    c_sec = cols.get("№ раздела") or 2

    # miktar hücresi formül olabilir (ör. "=140000"), bu yüzden hesaplanmış
    # değeri (data_only kopya) kullanıp gerekirse sabit formülü çözeriz.
    def qty_num(r):
        v = wsv.cell(r, c_qty).value
        n = _num(v)
        if n is not None:
            return n
        raw = ws.cell(r, c_qty).value          # "=140000" gibi sabit formül
        if isinstance(raw, str) and raw.startswith("="):
            return _num(raw[1:]) or 0.0
        return 0.0

    # --- teklif bloklarını bul: üst başlıkta "Цена за ед" yazan her blok bir
    # birim-fiyat grubudur. İlki = hesaplanan maliyet (bizim yazdığımız),
    # sonrakiler = katılımcı teklifleri. Her bloğun "Всего" alt sütununu alırız.
    price_blocks = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(hdr, c).value
        if v and "цена за ед" in str(v).strip().lower():
            price_blocks.append(c)
    all_tot_cols = labels.get("Всего", [])
    offer_cols = []
    for b in price_blocks[1:]:                    # ilk blok bizim hesabımız
        nxt = [t for t in all_tot_cols if t >= b]
        if nxt:
            offer_cols.append(min(nxt))

    # --- hedef kalemler.
    # body_end = "ИТОГО" satırından hemen önceki satır: tablo gövdesinin sonu.
    # Referans sütununun biçimi bu gövde boyunca uygulanır (lot/bölüm satırları
    # dahil), böylece sütun Всего sütunuyla aynı görünür.
    targets = []
    body_end = sub
    for r in range(sub + 1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if a is not None and str(a).strip().startswith("ИТОГО"):
            break
        body_end = r
        nm = ws.cell(r, name_col).value
        if not nm:
            continue
        if ws.cell(r, c_sec).value not in (None, ""):
            continue
        if ws.cell(r, c_qty).value is None:
            continue
        targets.append((r, str(nm).strip(), str(ws.cell(r, c_unit).value or "").strip()))

    if not targets:
        raise ValueError("Hedef tabloda doldurulacak kalem bulunamadi.")

    # --- банковские гарантии: считаются по формуле (см. BG_RULES), поэтому
    # из обычного сопоставления со сметами исключаются.
    tmap = {r: (nm, un) for r, nm, un in targets}
    bg_rows: dict[int, str] = {}
    if bg:
        for r, nm, _un in targets:
            k = bg_key(nm)
            if k:
                bg_rows[r] = k

    # --- karşılıklı en iyi eşleşme tabanı:
    # her kaynak reçete, en çok benzediği hedefe aittir. Böylece örneğin
    # "Ручная разработка" (el ile kazı) reçeteleri mekanize kazı satırının
    # ortalamasına karışmaz.
    best_for_src = {}
    for si, s in enumerate(src):
        best_for_src[si] = max(sim(nm, s["name"]) for _, nm, _ in targets)

    sem = [(re.compile(t, re.I), re.compile(p, re.I), u, d)
           for t, p, u, d in SEMANTIC_RULES]
    noan = [(re.compile(t, re.I), msg) for t, msg in NO_ANALOG_RULES]

    rows_out, unmatched = [], []
    # {(satir, sutun_no): deger} — dosyaya yazılacak TEK şey budur
    pending: dict[tuple[int, int], float] = {}
    # {(satir, c_ref): metin} — R sütununa yazılacak kaynak referansları
    ref_text: dict[int, str] = {}

    # R başlıkları: Q ile aynı iki satırlık başlık yapısı
    ref_text[hdr] = "Источник расценки"
    ref_text[sub] = "Смета / контрагент"

    for r, name, unit in targets:
        if r in bg_rows:               # ниже — отдельным расчётом по формуле
            continue
        tu = ubase(unit)
        qty = ws.cell(r, c_qty).value
        no_col = ws.cell(r, 1).value

        # --- karşılığı olmayan kalem: boş bırak + gerekçe
        hit = next((msg for rx, msg in noan if rx.search(name)), None)
        if hit:
            # J/K/L boş kalır (sarı işaretlenir), gerekçe R sütununa yazılır
            ref_text[r] = hit
            unmatched.append({"row": r, "name": name, "unit": unit, "reason": hit})
            rows_out.append({"row": r, "no": no_col, "name": name, "unit": unit,
                             "qty": qty, "mat": None, "smr": None, "kos": None,
                             "ref": hit, "mode": "нет аналога", "used": 0})
            continue

        # --- adayları seç
        picked, mode = [], ""
        rule = next(((p, u) for t, p, u, _ in sem if t.search(name)), None)
        if rule:
            pat, need = rule
            cand = [s for s in src if pat.search(s["name"])]
            if need is not None:
                # Birim uyuşmuyorsa çevrilebiliyorsa çevrilir (delgide
                # ₽/м → ₽/м³), çevrilemiyorsa aday listeden düşer.
                cand = [c for c in (to_unit(s, need, name) for s in cand) if c]
            picked = cand
            mode = "смысловое соответствие"
            if any(s.get("unit_conv") for s in picked):
                mode += " + пересчёт ₽/м→₽/м³"

        if not picked:
            scored = [(sim(name, s["name"]), si, s) for si, s in enumerate(src)]
            own = [(sc, s) for sc, si, s in scored if sc >= best_for_src[si] - EPS]

            # KATI KURAL: bir reçetenin birim fiyatı hedef satıra ancak
            # (a) isim benzerliği eşiği aşarsa VE (b) ölçü birimi (G sütunu)
            # hedef satırın birimiyle uyumluysa yazılır. Birim uyuşmayan aday
            # hiçbir kademede kullanılmaz — «мес» fiyatı «компл» satırının
            # ortalamasına karışırsa sonuç kat kat şişer.
            picked = [s for sc, s in own if sc >= min_sim and ucompat(tu, s["unit"])]
            mode = f"≥{int(min_sim * 100)}% + ед.изм."
            if not picked:
                # karşılıklılık şartı kalkar; isim eşiği + birim şartı kalır
                picked = [s for sc, si, s in scored
                          if sc >= min_sim and ucompat(tu, s["unit"])]
                mode = f"≥{int(min_sim * 100)}% + ед.изм. (без взаимности)"
            if not picked:
                # eşik altı en yakın 3 analog — birim şartı burada da geçerli
                near = sorted([(sc, s) for sc, si, s in scored
                               if sc >= NEAR_FALLBACK and ucompat(tu, s["unit"])],
                              key=lambda x: -x[0])[:3]
                picked = [s for _, s in near]
                mode = f"ближайшие аналоги (<{int(min_sim * 100)}%) + ед.изм."

        if not picked:
            msg = ("нет аналога в подписанных сметах" if not tu else
                   f"нет аналога с ед. изм. «{unit}» в подписанных сметах")
            ref_text[r] = msg
            unmatched.append({"row": r, "name": name, "unit": unit, "reason": msg})
            rows_out.append({"row": r, "no": no_col, "name": name, "unit": unit,
                             "qty": qty, "mat": None, "smr": None, "kos": None,
                             "ref": msg, "mode": mode, "used": 0})
            continue

        used = picked[:max_use]
        mat = round(mean([s["mat"] for s in used]), 2)
        smr = round(mean([s["smr"] for s in used]), 2)
        kos = round(mean([s["kos"] for s in used]), 2)

        # KDV kırılımı: kaynaklar zaten yeni orana çevrilmiş durumda
        # (bkz. revat) — burada yalnızca net ve KDV tutarı raporlanır.
        def _avg(key, fb):
            return round(mean([s.get(key, s[fb]) for s in used]), 2)
        mat_net, smr_net, kos_net = _avg("mat_net", "mat"), _avg("smr_net", "smr"), _avg("kos_net", "kos")
        mat_old, smr_old, kos_old = (_avg("mat_gross0", "mat"), _avg("smr_gross0", "smr"),
                                     _avg("kos_gross0", "kos"))
        vat_rates = sorted({s["vat"] for s in used if s.get("vat") is not None})

        # endeksleme kirilimi: kaynaklar zaten base_year seviyesine cevrilmis
        # (bkz. index_prices) — burada endeksleme oncesi ortalama raporlanir.
        mat_pre, smr_pre, kos_pre = (_avg("mat_pre_idx", "mat"), _avg("smr_pre_idx", "smr"),
                                     _avg("kos_pre_idx", "kos"))
        years_src = sorted({s["year"] for s in used if s.get("year") is not None})
        idx_facs = sorted({round(s.get("idx_factor", 1.0), 6) for s in used})

        # yazma isteği kuyruğa alınır; dosyaya cerrahi yazıcı ile işlenir
        pending[(r, c_mat)] = mat
        pending[(r, c_smr)] = smr
        pending[(r, c_kos)] = kos

        ref = "; ".join(sorted({f"{s['tender']} {s['contractor']}" for s in used}))
        # R sütunu: kaç reçetenin ortalaması + hangi smetalardan alındığı;
        # birim dönüşümü uygulandıysa kaç reçetede uygulandığı da yazılır.
        nconv = sum(1 for s in used if s.get("unit_conv"))
        cnote = f" (из них {nconv} пересчитаны ₽/м→₽/м³ по Ø)" if nconv else ""
        ref_text[r] = f"ср. по {len(used)} расц.{cnote}: {ref}"
        rows_out.append({"row": r, "no": no_col, "name": name, "unit": unit,
                         "qty": qty, "mat": mat, "smr": smr, "kos": kos,
                         "mat_net": mat_net, "smr_net": smr_net, "kos_net": kos_net,
                         "mat_vat": round(mat - mat_net, 2),
                         "smr_vat": round(smr - smr_net, 2),
                         "kos_vat": round(kos - kos_net, 2),
                         "mat_old": mat_old, "smr_old": smr_old, "kos_old": kos_old,
                         "vat_src": vat_rates,
                         "mat_pre": mat_pre, "smr_pre": smr_pre, "kos_pre": kos_pre,
                         "years_src": years_src, "idx_factors": idx_facs,
                         "ref": ref, "mode": mode, "used": len(used),
                         "sources": [{"tender": s["tender"], "contractor": s["contractor"],
                                      "name": s["name"], "unit": s["unit"],
                                      "unit_conv": s.get("unit_conv"),
                                      "mat": s["mat"], "smr": s["smr"], "kos": s["kos"]}
                                     for s in used]})

    # ------------------------------------------------ БАНКОВСКИЕ ГАРАНТИИ (K)
    # База расчёта = Σ (цена × кол-во) по всем ОСТАЛЬНЫМ позициям таблицы:
    # сами три позиции БГ в базу не входят, иначе расчёт был бы циклическим.
    bg_info = None
    if bg_rows:
        base_total = 0.0
        for row in rows_out:
            if row["mat"] is None:
                continue
            base_total += ((row["mat"] + row["smr"] + row["kos"])
                           * qty_num(row["row"]))
        base_total = round(base_total, 2)
        amounts = bg_amounts(base_total, bg)
        # disp — hazır gösterim metinleri (arayüz sayı biçimiyle uğraşmasın)
        bg_info = {"base_total": base_total, "params": dict(bg), "rows": [],
                   "disp": {"work_months": _mo(bg["work_months"]),
                            "guarantee_months": _mo(bg["guarantee_months"]),
                            "vat": _pc(bg["vat"]),
                            **{k: _pc(bg[k]) for k in BG_PCT_FIELDS}}}
        for r in sorted(bg_rows):
            rule = BG_BY_KEY[bg_rows[r]]
            d = amounts.get(rule["key"])
            nm, un = tmap[r]
            q = qty_num(r) or 1.0
            no_col = ws.cell(r, 1).value
            if not d:                          # параметр не задан — не выдумываем
                msg = f"БГ не рассчитана — не заданы: {rule['need']}"
                ref_text[r] = msg
                unmatched.append({"row": r, "name": nm, "unit": un, "reason": msg})
                rows_out.append({"row": r, "no": no_col, "name": nm, "unit": un,
                                 "qty": q, "mat": None, "smr": None, "kos": None,
                                 "ref": msg, "mode": "расчёт БГ", "used": 0})
                bg_info["rows"].append({"row": r, "key": rule["key"], "qty": q,
                                        "title": rule["title"], "name": nm,
                                        "calc": None, "reason": msg})
                continue
            price = round(d["gross"] / q, 2)   # K — цена за ед. изм.
            pending[(r, c_smr)] = price
            # J/L не трогаем: стоимость БГ относится только к СМР.
            mat = _numx(wsv.cell(r, c_mat).value) or 0.0
            kos = _numx(wsv.cell(r, c_kos).value) or 0.0
            net = round(d["net"] / q, 2)       # rapordaki nettoyla birebir aynı
            txt = bg_text(rule, d)
            ref_text[r] = txt
            rows_out.append({
                "row": r, "no": no_col, "name": nm, "unit": un, "qty": q,
                "mat": mat, "smr": price, "kos": kos,
                "mat_net": mat, "smr_net": net, "kos_net": kos,
                "mat_vat": 0.0, "smr_vat": round(price - net, 2), "kos_vat": 0.0,
                "mat_old": mat, "smr_old": price, "kos_old": kos,
                "mat_pre": mat, "smr_pre": price, "kos_pre": kos,
                "vat_src": [d["vat"]], "years_src": [], "idx_factors": [],
                "ref": txt, "mode": "расчёт БГ", "used": 0, "sources": [],
            })
            bg_info["rows"].append({"row": r, "key": rule["key"], "qty": q,
                                    "title": rule["title"], "name": nm,
                                    "unit": un, "price": price, "calc": d,
                                    "text": txt,
                                    "disp": {"sum_label": rule["sum_label"],
                                             "term_label": rule["term_label"],
                                             "pct": _pc(d["pct"]),
                                             "fee": _pc(d["fee"]),
                                             "term": _mo(d["term"])}})
        rows_out.sort(key=lambda x: x["row"])

    # --- güvenlik taraması: doldurulamayan her birim fiyat hücresi SARI.
    # Sarı, yalnızca J/K/L hücrelerinin kendi biçimine uygulanır.
    yellow_cells, yellow_keys = [], set()
    for r, _nm, _un in targets:
        for c in (c_mat, c_smr, c_kos):
            # BG satırlarında Материалы/Косвенные kasten yazılmaz — sarı değil
            if r in bg_rows and c != c_smr:
                continue
            if not isinstance(pending.get((r, c)), (int, float)):
                yellow_keys.add((r, get_column_letter(c)))
                yellow_cells.append(f"{get_column_letter(c)}{r}")

    # --- formül bütünlüğü kontrolü (yazmadığımız sütunlar formül kalmalı)
    formula_cols = [c for c in [c_tot, nth("Материалы", 1), nth("СМР", 1),
                                nth("Косвенные расходы", 1), tot2] if c]
    broken = []
    for r, _nm, _un in targets:
        for c in formula_cols:
            v = ws.cell(r, c).value
            if v is not None and not (isinstance(v, str) and v.startswith("=")):
                broken.append(f"{get_column_letter(c)}{r}")

    # --- YAZMA: openpyxl ile DEĞİL. openpyxl kaydederken tüm paketi yeniden
    # üretir (sharedStrings kaybı, theme eklenmesi, <headerFooter> düşmesi).
    # xlsx_patch dosyanın her baytını korur, yalnızca hedef hücreleri değiştirir.
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    ref_col = get_column_letter(c_ref)
    style_col = get_column_letter(c_style_src)

    values = {(r, get_column_letter(c)): v for (r, c), v in pending.items()}
    for key in yellow_keys:
        values.setdefault(key, None)
    for r, txt in ref_text.items():
        values[(r, ref_col)] = txt

    # R'nin görünümü: TABLO GÖVDESİ boyunca her satırda Q hücresinin biçim
    # indeksi aynen kullanılır — yalnızca yazı yazdığımız satırlarda değil.
    # Aksi halde lot/bölüm satırlarında (Q'da turuncu) R beyaz kalır ve
    # sütun "Q gibi" görünmez. Değer yazılmayan satırlarda hücre içeriği
    # korunur, sadece biçim değişir.
    style_rows = sorted(set(range(hdr, body_end + 1)) | set(ref_text))
    q_styles = xlsx_patch.read_cell_styles(
        target_path, [(r, style_col) for r in style_rows])
    ref_styles = {(r, ref_col): s for (r, _c), s in q_styles.items() if s is not None}
    for r in style_rows:                      # biçim uygulanacak her satır yazıma girsin
        values.setdefault((r, ref_col), None)

    # Q sütununun genişliğini R'ye uygula. Genişlik <cols>'tan okunur:
    # openpyxl, aralık tanımına dahil sütunlar için gerçek değeri vermez.
    q_width = xlsx_patch.read_col_width(target_path, style_col)
    col_widths = {ref_col: q_width} if q_width else {}

    patch_info = xlsx_patch.patch_cells(target_path, out_path, values,
                                        yellow_keys, ref_styles, col_widths)

    # --- KURAL DENETIMI: J/K/L ve R dışında hiçbir hücre değişmemiş olmalı.
    violations = _audit(target_path, out_path, {c_mat, c_smr, c_kos, c_ref},
                        width_exempt={ref_col})

    # --- kontrol: hesap vs mevcut teklifler (varsa)
    flags = []
    for row in rows_out:
        if row["mat"] is None:
            continue
        calc = row["mat"] + row["smr"] + row["kos"]
        offers = []
        for oc in offer_cols:
            v = wsv.cell(row["row"], oc).value
            offers.append(v if isinstance(v, (int, float)) else None)
        row["offers"] = offers
        devs = [((calc / o - 1) * 100 if o else None) for o in offers]
        row["devs"] = devs
        comparable = [d for d in devs if d is not None]
        if comparable and all(abs(d) > 60 for d in comparable):
            flags.append({"row": row["row"], "name": row["name"], "calc": calc,
                          "offers": offers, "devs": devs})

    # Toplamlar (qty_num yukarıda tanımlı)
    totals = {"mat": 0.0, "smr": 0.0, "kos": 0.0}
    for row in rows_out:
        if row["mat"] is None:
            continue
        q = qty_num(row["row"])
        row["qty"] = q                          # raporda formül yerine sayı görünsün
        totals["mat"] += row["mat"] * q
        totals["smr"] += row["smr"] * q
        totals["kos"] += row["kos"] * q
    totals = {k: round(v, 2) for k, v in totals.items()}
    totals["all"] = round(totals["mat"] + totals["smr"] + totals["kos"], 2)
    for row in rows_out:                        # doldurulamayanlarin da miktari
        if row["mat"] is None:
            row["qty"] = qty_num(row["row"])

    from collections import Counter
    return {
        "out_path": out_path,
        "bg": bg_info,
        "rows": rows_out,
        "unmatched": unmatched,
        "yellow_cells": yellow_cells,
        "broken_formulas": broken,
        "violations": violations,
        "flags": flags,
        "totals": totals,
        "target_cols": {
            "mat": get_column_letter(c_mat), "smr": get_column_letter(c_smr),
            "kos": get_column_letter(c_kos),
            "tot": get_column_letter(c_tot) if c_tot else None,
            "ref": ref_col,
            "offers": [get_column_letter(c) for c in offer_cols],
        },
        "stats": {
            "targets": len(targets),
            "filled": sum(1 for r in rows_out if r["mat"] is not None),
            "unmatched": len(unmatched),
            "yellow": len(yellow_cells),
            "sources_used": len(src),
            "violations": len(violations),
            "methods": dict(Counter(r["mode"] for r in rows_out)),
        },
    }


# ============================================================== 3) MD RAPORU
def write_report(result: dict, sources: list[dict], path: str) -> str:
    def f(x):
        return "—" if x is None else f"{x:,.2f}".replace(",", " ")

    src_files = len({s["file"] for s in sources if s.get("tot")})
    tc = result["target_cols"]

    L = []
    L.append("# Расчетная стоимость — заполнено по подписанным контрактным сметам\n")
    L.append(f"Источников: **{src_files}** смет, **{result['stats']['sources_used']}** расценок. "
             f"Заполнено **{result['stats']['filled']}/{result['stats']['targets']}** позиций.\n")
    # ------------------------------------------------------------ НДС
    nv = result.get("new_vat")
    if nv is not None:
        L.append(f"\n## Пересчёт НДС → **{nv:.0%}**\n")
        L.append("Из каждой цены вычтен НДС по ставке, фактически применённой "
                 "в самой смете, затем к полученной нетто-цене начислен новый НДС:\n")
        L.append("```\n"
                 "нетто        = цена сметы / (1 + ставка сметы)\n"
                 f"НДС {nv:.0%}      = нетто × {nv:.2f}\n"
                 f"новая цена   = нетто × {1 + nv:.2f}\n"
                 "```\n")
        L.append("Ставка определялась по заголовку «Цена за ед. изм., … с учетом НДС X%» "
                 "и независимо проверялась по строкам «ИТОГО с учетом НДС» / "
                 "«ИТОГО без учета НДС».\n")
        L.append("\n| Смета | Контрагент | Расценок | Ставка в смете | Коэфф. | Проверка |")
        L.append("|---|---|---:|:--:|---:|---|")
        for sr in sorted(result.get("source_vat", []), key=lambda x: str(x.get("tender"))):
            v = sr.get("vat")
            rate = "—" if v is None else f"{v:.0%}"
            k = "—" if v is None else f"×{(1 + nv) / (1 + v):.6f}"
            L.append(f"| {sr.get('tender')} | {sr.get('contractor')} | {sr.get('items')} | "
                     f"{rate} | {k} | {sr.get('vat_note')} |")
        vs = result.get("vat_stats") or {}
        rates = ", ".join(f"{r:.0%} — {n} расц."
                          for r, n in sorted((vs.get("rates") or {}).items()))
        L.append(f"\nПересчитано расценок: **{vs.get('converted', 0)}** ({rates}); "
                 f"уже по {nv:.0%}: **{vs.get('already', 0)}**; "
                 f"ставка не определена: **{vs.get('unknown', 0)}**.\n")
        L.append(f"В столбцы **{tc['mat']} / {tc['smr']} / {tc['kos']}** записана "
                 f"итоговая цена **с учётом НДС {nv:.0%}**.\n")
    # ------------------------------------------------ ИНДЕКСАЦИЯ (инфляция)
    ix = result.get("idx_stats")
    if ix:
        by = ix["base_year"]
        L.append(f"\n## Индексация цен прошлых лет → уровень **{by} г.**\n")
        L.append("Год предложения определяется по имени файла сметы; цены смет "
                 "прошлых лет приводятся к текущему уровню накопленной инфляцией:\n")
        L.append("```\n"
                 "коэффициент     = П (1 + инфляция года × доля года)\n"
                 f"цена {by} г.  = цена сметы × коэффициент\n"
                 "```\n")
        pos = {0.0: "начало", 0.5: "середина", 1.0: "конец"}.get(
            round(float(ix["offer_pos"]), 2), f"{ix['offer_pos']:.0%} года")
        L.append(f"Дата предложения внутри своего года принята как **{pos} года**, "
                 f"целевая точка — **{ix['base_fraction']:.0%}** {by} года. Инфляция "
                 f"каждого календарного года применяется пропорционально той его "
                 f"части, которая попала в интервал «предложение → сегодня».\n")

        L.append("\n| Год | Инфляция, % |")
        L.append("|---:|---:|")
        for y in sorted(ix["inflation"]):
            L.append(f"| {y} | {ix['inflation'][y] * 100:.2f} |")

        L.append("\n| Смета (файл) | Год | Расценок | Цепочка индексации | Коэфф. | Примечание |")
        L.append("|---|:--:|---:|---|---:|---|")
        for fname in sorted(ix["files"]):
            d = ix["files"][fname]
            chain = " × ".join(f"(1+{r:.4f}×{w:g})" for _y, r, w in d["steps"]) or "—"
            miss = f"; НЕТ ставки за {d['missing']}" if d["missing"] else ""
            L.append(f"| {fname} | {d['year'] or '—'} | {d['items']} | {chain} | "
                     f"×{d['factor']:.6f} | {d['note']}{miss} |")

        yline = ", ".join(f"{k} — {v} расц."
                          for k, v in sorted(ix["years"].items(), key=lambda x: str(x[0])))
        L.append(f"\nПо годам: {yline}.")
        L.append(f"Проиндексировано расценок: **{ix['indexed']}**; "
                 f"без изменения: **{ix['unchanged']}**; "
                 f"год не определён: **{ix['unknown_year']}**.\n")
        if ix["missing"]:
            L.append(f"> ⚠ Не заданы ставки инфляции за годы: "
                     f"**{', '.join(str(y) for y in ix['missing'])}** — эти годы "
                     f"в коэффициент не вошли.\n")
        if ix["unknown_year"]:
            L.append("> ⚠ Для расценок без определённого года цены оставлены как есть "
                     "(без индексации).\n")
        L.append(f"В столбцы **{tc['mat']} / {tc['smr']} / {tc['kos']}** записана цена "
                 f"уровня **{by} г.**\n")

    L.append(f"Изменены только столбцы: **{tc['mat']} Материалы · {tc['smr']} СМР · "
             f"{tc['kos']} Косвенные расходы · {tc['ref']} Источник расценки**. "
             f"Ни одна другая ячейка, формула, строка или столбец файла не затронуты. "
             f"Оформление столбца {tc['ref']} скопировано со столбца "
             f"{tc['tot'] or tc['kos']} (шрифт, заливка, границы, выравнивание, ширина).\n")

    L.append("\n| Стр. | № | Наименование работ | Ед. | Кол-во | Материалы | СМР | Косв. | Всего | Метод | Источник |")
    L.append("|---:|---:|---|:--:|---:|---:|---:|---:|---:|---|---|")
    for r in result["rows"]:
        tot = None if r["mat"] is None else r["mat"] + r["smr"] + r["kos"]
        nm = r["name"] if len(r["name"]) <= 90 else r["name"][:87] + "…"
        L.append(f"| {r['row']} | {r['no']} | {nm} | {r['unit']} | {r['qty']} | "
                 f"{f(r['mat'])} | {f(r['smr'])} | {f(r['kos'])} | {f(tot)} | "
                 f"{r['mode']} | {r['ref']} |")

    t = result["totals"]
    L.append(f"\n**Итого (цена × кол-во):** Материалы {f(t['mat'])} · СМР {f(t['smr'])} · "
             f"Косвенные {f(t['kos'])} · **Всего {f(t['all'])}**\n")
    if result.get("new_vat") is not None:
        nv = result["new_vat"]
        L.append(f"\n## Пересчёт НДС по позициям (нетто → НДС {nv:.0%} → брутто)\n")
        L.append(f"| Стр. | Наименование работ | Ставка смет | "
                 f"Мат. нетто | Мат. НДС | Мат. {tc['mat']} | "
                 f"СМР нетто | СМР НДС | СМР {tc['smr']} | "
                 f"Косв. нетто | Косв. НДС | Косв. {tc['kos']} |")
        L.append("|---:|---|:--:|---:|---:|---:|---:|---:|---:|---:|---:|---:|")
        for r in result["rows"]:
            if r["mat"] is None:
                continue
            nm = r["name"] if len(r["name"]) <= 70 else r["name"][:67] + "…"
            vr = ", ".join(f"{x:.0%}" for x in r.get("vat_src", [])) or "—"
            L.append(f"| {r['row']} | {nm} | {vr} | "
                     f"{f(r['mat_net'])} | {f(r['mat_vat'])} | **{f(r['mat'])}** | "
                     f"{f(r['smr_net'])} | {f(r['smr_vat'])} | **{f(r['smr'])}** | "
                     f"{f(r['kos_net'])} | {f(r['kos_vat'])} | **{f(r['kos'])}** |")

    # --------------------- динамика цен по позициям (смета -> НДС -> индексация)
    if result.get("idx_stats"):
        by = result["idx_stats"]["base_year"]
        nvt = result.get("new_vat")
        vlbl = f"с НДС {nvt:.0%}" if nvt is not None else "цена сметы"
        L.append(f"\n## Сводная динамика цен по позициям (смета → {vlbl} → {by} г.)\n")
        L.append(f"| Стр. | № | Наименование работ | Ед. | Кол-во | Годы смет | Коэфф. | "
                 f"Цена в смете | {vlbl} | Цена {by} г. | Δ к смете | Стоимость {by} г. |")
        L.append("|---:|---:|---|:--:|---:|:--:|---|---:|---:|---:|---:|---:|")
        s_old = s_vat = s_idx = 0.0
        for r in result["rows"]:
            if r["mat"] is None:
                continue
            nm = r["name"] if len(r["name"]) <= 60 else r["name"][:57] + "…"
            old = (r.get("mat_old", r["mat"]) + r.get("smr_old", r["smr"])
                   + r.get("kos_old", r["kos"]))
            pre = (r.get("mat_pre", r["mat"]) + r.get("smr_pre", r["smr"])
                   + r.get("kos_pre", r["kos"]))
            new = r["mat"] + r["smr"] + r["kos"]
            q = r["qty"] if isinstance(r["qty"], (int, float)) else 0
            yrs = ", ".join(str(y) for y in r.get("years_src", [])) or "—"
            kf = ", ".join(f"×{x:.4f}" for x in r.get("idx_factors", [])) or "—"
            dlt = f"{new / old - 1:+.2%}" if old else "—"
            s_old += old * q
            s_vat += pre * q
            s_idx += new * q
            L.append(f"| {r['row']} | {r['no']} | {nm} | {r['unit']} | {f(r['qty'])} | "
                     f"{yrs} | {kf} | {f(round(old, 2))} | {f(round(pre, 2))} | "
                     f"{f(round(new, 2))} | {dlt} | {f(round(new * q, 2))} |")
        tot_d = (s_idx / s_old - 1) if s_old else 0.0
        L.append(f"| | | **ИТОГО (цена × кол-во)** | | | | | **{f(round(s_old, 2))}** | "
                 f"**{f(round(s_vat, 2))}** | **{f(round(s_idx, 2))}** | "
                 f"**{tot_d:+.2%}** | **{f(round(s_idx, 2))}** |")
        L.append(f"\nИтоговый эффект: цены смет **{f(round(s_old, 2))}** → после "
                 f"пересчёта НДС **{f(round(s_vat, 2))}** → после индексации к {by} г. "
                 f"**{f(round(s_idx, 2))}** (итого {tot_d:+.2%}).\n")

    # ------------------------------------------------- БАНКОВСКИЕ ГАРАНТИИ
    bgi = result.get("bg")
    if bgi:
        p = bgi["params"]
        L.append(f"\n## Банковские гарантии — расчёт по формуле "
                 f"(столбец {tc['smr']} СМР)\n")
        L.append("Три позиции банковских гарантий не усредняются по сметам, "
                 "а рассчитываются от общей стоимости работ:\n")
        L.append("```\n"
                 "сумма        = общая стоимость × % (аванс / PB / удержание)\n"
                 "комиссия     = сумма × комиссия банка × срок, мес / 12\n"
                 f"стоимость БГ = комиссия × (1 + НДС {p['vat']:.0%})\n"
                 "```\n")
        L.append(f"**Общая стоимость (база расчёта): {f(bgi['base_total'])}** — "
                 f"это Σ (цена × кол-во) по всем ОСТАЛЬНЫМ позициям таблицы. "
                 f"Сами позиции БГ в базу не входят: иначе расчёт был бы "
                 f"циклическим (стоимость БГ зависела бы от стоимости БГ).\n")
        L.append("\n| Параметр | Значение |")
        L.append("|---|---:|")
        L.append(f"| Срок работ, мес | {_mo(p['work_months'])} |")
        L.append(f"| Аванс | {_pc(p['advance_pct'])} |")
        L.append(f"| Комиссия банка (годовая) | {_pc(p['bank_fee_pct'])} |")
        L.append(f"| Performance bond | {_pc(p['perf_bond_pct'])} |")
        L.append(f"| Гарантийное удержание | {_pc(p['retention_pct'])} |")
        L.append(f"| Срок гарантии, мес | {_mo(p['guarantee_months'])} |")
        L.append(f"| НДС на комиссию банка | {_pc(p['vat'])} |")
        L.append(f"\n| Стр. | Позиция | База × % | Сумма | Комиссия × срок/12 | "
                 f"Без НДС | НДС | Стоимость БГ | Кол-во | {tc['smr']} (за ед.) |")
        L.append("|---:|---|---|---:|---|---:|---:|---:|---:|---:|")
        for b in bgi["rows"]:
            d = b.get("calc")
            if not d:
                L.append(f"| {b['row']} | {b['title']} | — | — | — | — | — | — | "
                         f"{f(b.get('qty'))} | ⚠ {b.get('reason')} |")
                continue
            L.append(f"| {b['row']} | {b['title']} | {f(d['base'])} × "
                     f"{_pc(d['pct'])} | {f(d['amount'])} | {_pc(d['fee'])} × "
                     f"{_mo(d['term'])}/12 | {f(d['net'])} | {f(d['vat_sum'])} | "
                     f"**{f(d['gross'])}** | {f(b['qty'])} | "
                     f"**{f(b['price'])}** |")
        L.append(f"\nВ столбец **{tc['smr']}** этих строк записана стоимость БГ, "
                 f"делённая на кол-во (столбец — цена за ед. изм.); столбцы "
                 f"**{tc['mat']}** и **{tc['kos']}** этих строк не изменяются.\n")

    if result["unmatched"]:
        L.append("\n## Без аналога (оставлено пустым, выделено жёлтым)\n")
        for u in result["unmatched"]:
            L.append(f"- стр.{u['row']} ({u['unit']}): {u['name']}  \n  → {u['reason']}")

    L.append(f"\n**Жёлтой заливкой отмечено незаполненных ячеек: {len(result['yellow_cells'])}**"
             + (f" — {', '.join(result['yellow_cells'])}" if result["yellow_cells"] else ""))
    L.append(f"\n**Нарушенных формул: {len(result['broken_formulas'])}**"
             + (f" — {', '.join(result['broken_formulas'])}" if result["broken_formulas"] else " ✓"))
    vio = result.get("violations", [])
    L.append(f"\n**Изменений вне {tc['mat']}/{tc['smr']}/{tc['kos']}/{tc['ref']}: {len(vio)}**"
             + (f" — {', '.join(vio)}" if vio else " ✓ (файл в остальном идентичен исходному)"))

    if result["flags"]:
        L.append("\n## Требуют внимания (отклонение >±60% от всех предложений)\n")
        for fl in result["flags"]:
            dv = ", ".join("—" if d is None else f"{d:+.0f}%" for d in fl["devs"])
            L.append(f"- **стр.{fl['row']}** {fl['name'][:80]} — расчет {f(fl['calc'])}; откл.: {dv}")

    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    text = "\n".join(L) + "\n"
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(text)
    return text


# ============================================================== 4) TEK ADIM
def run(target_path: str, src_dir: str, out_path: str, report_path: str,
        min_sim: float = MIN_SIM_DEFAULT, max_use: int = MAX_USE_DEFAULT,
        new_vat: float | None = NEW_VAT_DEFAULT,
        inflation: dict | None = None, base_year: int | None = None,
        offer_pos: float = 0.5, base_fraction: float = 1.0,
        year_overrides: dict | None = None,
        bg: dict | None = None) -> dict:
    """
    Uçtan uca: kaynakları oku -> KDV'yi yeni orana çevir -> geçmiş yıl
    fiyatlarını enflasyonla endeksle -> eşleştir -> doldur -> rapor yaz.

    new_vat=None    verilirse KDV dönüşümü yapılmaz (eski davranış).
    inflation=None  verilirse endeksleme yapılmaz (eski davranış).
    inflation       {yıl: oran} — oran ondalık (0.2500) veya yüzde (25.0) olabilir.
    base_year       endeksin hedef yılı; None ise en büyük teklif yılı.
    offer_pos       teklifin kendi yılı içindeki konumu (0 = yıl başı,
                    0.5 = yıl ortası, 1 = yıl sonu).
    base_fraction   hedef yılın geçen kısmı (0..1).
    bg              bg_params() çıktısı; verilirse üç banka garantisi kalemi
                    formülle hesaplanıp СМР sütununa yazılır.
    """
    sources, src_report = extract_sources(src_dir)
    if not sources:
        raise ValueError(f"'{src_dir}' klasorunde fiyatli kalem iceren .xlsx bulunamadi.")
    vat_stats = revat(sources, new_vat) if new_vat is not None else None

    idx_stats = None
    if inflation:
        infl = {int(k): float(v) for k, v in inflation.items()
                if v not in (None, "")}
        if base_year is None:
            yrs = [detect_year(r["file"])[0] for r in src_report if r.get("note") == "ok"]
            yrs = [y for y in yrs if y] or list(infl)
            base_year = max(yrs + list(infl)) if (yrs or infl) else None
        if base_year:
            idx_stats = index_prices(sources, infl, int(base_year), offer_pos,
                                     base_fraction, year_overrides)

    result = fill_target(target_path, sources, out_path, min_sim, max_use, bg)
    result["new_vat"] = new_vat
    result["vat_stats"] = vat_stats
    result["source_vat"] = [r for r in src_report if r.get("note") == "ok"]
    result["idx_stats"] = idx_stats
    result["report_md"] = write_report(result, sources, report_path)
    result["report_path"] = report_path
    result["source_report"] = src_report
    return result
