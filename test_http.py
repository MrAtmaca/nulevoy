# -*- coding: utf-8 -*-
"""Yerel sunucu ucdan uca testi (yalnizca 127.0.0.1)."""
import json, sys, urllib.request, urllib.parse, re, os, glob
sys.stdout.reconfigure(encoding="utf-8")

BASE = "http://127.0.0.1:5000"
HERE = os.path.dirname(os.path.abspath(__file__))


def default_target() -> str:
    """Сводная таблица: $SMETA_TARGET, иначе первый .xlsx в work/target."""
    env = os.environ.get("SMETA_TARGET")
    if env:
        return env
    found = sorted(glob.glob(os.path.join(HERE, "work", "target", "*.xlsx")))
    return found[0] if found else ""


def default_sources() -> str:
    """Папка со сметами: $SMETA_SOURCES, иначе work/sources."""
    return os.environ.get("SMETA_SOURCES") or os.path.join(HERE, "work", "sources")


# Yol sirasi: komut satiri > ortam degiskeni > work/ klasoru
TGT = sys.argv[1] if len(sys.argv) > 1 else default_target()
SRC = sys.argv[2] if len(sys.argv) > 2 else default_sources()

if not TGT or not os.path.isfile(TGT) or not os.path.isdir(SRC):
    raise SystemExit(
        "Не найдены входные файлы.\n"
        "  python test_http.py <сводная.xlsx> <папка_со_сметами>\n"
        "  либо задайте SMETA_TARGET и SMETA_SOURCES,\n"
        "  либо положите файлы в work/target и work/sources."
    )


def get(path):
    with urllib.request.urlopen(BASE + path, timeout=180) as r:
        return r.status, r.read().decode("utf-8", "replace")


def post_form(path, fields):
    data = urllib.parse.urlencode(fields).encode()
    req = urllib.request.Request(BASE + path, data=data, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=300) as r:
            return r.status, r.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", "replace")


print("=" * 70)
print("1) JSON API")
body = json.dumps({"target_path": TGT, "src_dir": SRC}).encode()
req = urllib.request.Request(BASE + "/api/run", data=body,
                            headers={"Content-Type": "application/json"}, method="POST")
try:
    with urllib.request.urlopen(req, timeout=300) as r:
        d = json.loads(r.read().decode("utf-8"))
    print("   stats :", d["stats"])
    print("   totals:", d["totals"])
    print("   yellow:", d["yellow_cells"])
    print("   broken:", d["broken_formulas"])
    vio = d.get("violations", [])
    print(f"   J/K/L disi degisiklik: {len(vio)}", "OK" if not vio else f"IHLAL {vio[:10]}")
    print("   xlsx  :", os.path.basename(d["xlsx"]), os.path.exists(d["xlsx"]))
except urllib.error.HTTPError as e:
    print("   HTTP", e.code, e.read().decode("utf-8", "replace")[:400])

print("=" * 70)
print("2) Form (paths modu) -> 302 beklenir")
st, html = post_form("/process", {
    "mode": "paths", "target_path": TGT, "src_dir": SRC,
    "min_sim": "60", "max_use": "12",
})
print("   status:", st)
if st >= 400:
    m = re.search(r'class="msg">(.*?)</pre>', html, re.S)
    print("   error :", (m.group(1).strip()[:300] if m else html[:300]))

print("=" * 70)
print("3) /result sayfasi")
st, html = get("/result")
print("   status:", st, "len:", len(html))
for pat, label in [
    (r"Заполнено|позиций заполнено", "KPI blogu"),
    (r"жёлтых ячеек", "sari sayaci"),
    (r"нарушенных формул", "formul sayaci"),
    (r"Всего", "toplam"),
    (r"J21|Аренда", "sari kalem"),
    (r"Скачать заполненный", "indirme butonu"),
]:
    print(f"   {'OK ' if re.search(pat, html) else 'YOK'} {label}")

print("=" * 70)
print("4) Indirme")
for kind in ("xlsx", "md"):
    try:
        with urllib.request.urlopen(f"{BASE}/download/{kind}", timeout=120) as r:
            data = r.read()
        print(f"   {kind}: {r.status}  {len(data):,} bayt  "
              f"{'ZIP/xlsx OK' if (kind=='xlsx' and data[:2]==b'PK') else ''}")
    except urllib.error.HTTPError as e:
        print(f"   {kind}: HTTP {e.code}")

print("=" * 70)
print("5) Hatali girdi kontrolu (olmayan yol) -> 400 beklenir")
st, html = post_form("/process", {"mode": "paths",
                                  "target_path": r"C:\yok\olmayan.xlsx",
                                  "src_dir": SRC})
m = re.search(r'class="msg">(.*?)</pre>', html, re.S)
print("   status:", st, "|", (m.group(1).strip()[:120] if m else ""))
