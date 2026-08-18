# -*- coding: utf-8 -*-
"""
Arayuzdeki "Заполнить таблицу" butonuna basmakla ayni islem:
form POST /process (mode=paths) -> 302 -> /result

Yalnizca 127.0.0.1 ile konusur, disari cikmaz.
"""
import re
import sys
import urllib.error
import urllib.parse
import urllib.request

sys.stdout.reconfigure(encoding="utf-8")

BASE = "http://127.0.0.1:5000"
TGT = r"C:\Users\Atmaca_a\Desktop\902-ТУ. Сводная таблица предложений.xlsx"
SRC = r"C:\Users\Atmaca_a\Desktop\Teklifler"

# 1) Formu gonder — tarayicidaki alanlarla birebir ayni degerler
fields = {
    "mode": "paths",
    "target_path": TGT,
    "src_dir": SRC,
    "min_sim": "60",     # kaydiricinin varsayilani
    "max_use": "12",     # ortalamaya girecek azami recete
}
data = urllib.parse.urlencode(fields).encode()

# redirect'i kendimiz gorebilmek icin yonlendirmeyi kapat
class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *a, **k):
        return None

op = urllib.request.build_opener(NoRedirect)

print("POST /process  (mode=paths)")
try:
    r = op.open(urllib.request.Request(BASE + "/process", data=data, method="POST"),
                timeout=600)
    status, loc, html = r.status, r.headers.get("Location"), r.read().decode("utf-8", "replace")
except urllib.error.HTTPError as e:
    status = e.code
    loc = e.headers.get("Location")
    html = e.read().decode("utf-8", "replace")

print(f"  status: {status}   Location: {loc}")
if status >= 400:
    m = re.search(r'class="msg">(.*?)</pre>', html, re.S)
    print("  HATA:", (m.group(1).strip() if m else html[:400]))
    raise SystemExit(1)

# 2) Sonuc sayfasini oku
with urllib.request.urlopen(BASE + "/result", timeout=120) as r:
    page = r.read().decode("utf-8", "replace")
print(f"GET /result    status: {r.status}  ({len(page):,} bayt)")


def txt(pattern, default="—"):
    m = re.search(pattern, page, re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else default


print("\n" + "=" * 62)
print("SONUC")
print("=" * 62)

kpi = re.findall(r'<div class="kpi[^"]*">\s*<b>(.*?)</b>\s*<small>(.*?)</small>', page, re.S)
for val, lbl in kpi:
    v = re.sub(r"<[^>]+>", "", val)
    print(f"  {re.sub(r'\s+', ' ', v).strip():>12}   {lbl.strip()}")

cells = re.findall(r"<td>(.*?)</td>", txt(r'<table class="totals">(.*?)</table>'), re.S)
if len(cells) >= 4:
    labels = ["Материалы", "СМР", "Косвенные", "ВСЕГО"]
    print()
    for lbl, c in zip(labels, cells[:4]):
        print(f"  {lbl:>10}: {re.sub(r'<[^>]+>', '', c).strip()}")

# sari hucreler
ym = re.search(r"Ячейки:\s*(.*?)</p>", page, re.S)
if ym:
    print(f"\n  Жёлтые ячейки: {re.sub(r'<[^>]+>', '', ym.group(1)).strip()}")

# indirme baglantilari
print("\n  Dosyalar:")
for kind in ("xlsx", "md"):
    try:
        with urllib.request.urlopen(f"{BASE}/download/{kind}", timeout=180) as d:
            blob = d.read()
            name = d.headers.get("Content-Disposition", "")
            nm = re.search(r"filename\*?=(?:UTF-8''|\")?([^\";]+)", name)
        print(f"    {kind:4s}  {len(blob):>9,} bayt  "
              f"{urllib.parse.unquote(nm.group(1)) if nm else ''}")
    except urllib.error.HTTPError as e:
        print(f"    {kind:4s}  HTTP {e.code}")

print("\n  Arayuz: " + BASE + "/result")
