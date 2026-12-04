"""엑셀 장부(통장내역 시트)를 읽어 data.json 을 만든다.
사용법:  python build_data.py "장부.xlsx 경로"
"""
import json, sys, shutil, tempfile, os, re, datetime
import openpyxl

MONTHLY = 10000
START_YEAR = 2015          # 2015년 1월부터 회비 시작
SKIP_YEARS = {2020}        # 2020년 회비는 반환(면제)
# 통장에 다른 이름으로 찍힌 회비 입금 → 회원 이름으로 합산 (원래 이름은 메모에 남김)
ALIASES = {"오현민(김굽는청년)": "오현민"}
# 개명한 회원: 통장에 찍힌 옛 이름·새 이름 입금을 요약표 이름(O열)으로 합산
RENAMED = {"박가영": "박서윤(박가영)", "박서윤": "박서윤(박가영)"}

src = sys.argv[1]
tmp = os.path.join(tempfile.gettempdir(), "_dues_copy.xlsx")
try:
    shutil.copyfile(src, tmp)  # 엑셀/OneDrive가 파일을 잠가도 읽을 수 있게 복사본 사용
except PermissionError:
    import subprocess
    subprocess.run(["powershell", "-NoProfile", "-Command",
                    "Copy-Item -LiteralPath $env:SRC -Destination $env:DST -Force"],
                   check=True, env={**os.environ, "SRC": src, "DST": tmp})
wb = openpyxl.load_workbook(tmp, data_only=True)
ws = wb["통장내역"]

# 회원 명단: 요약표(O열) 이름
members = []
for r in ws.iter_rows(min_row=2, min_col=15, max_col=15, values_only=True):
    n = r[0]
    if n and n != "이자" and isinstance(n, str):
        members.append(n.strip())

tx = []
for r in ws.iter_rows(min_row=2, max_col=8, values_only=True):
    dt, year, kind, amt, bal, ch, name, memo = r
    if not dt or amt is None:
        continue
    name = (name or "").strip()
    memo = (memo or "").strip() if isinstance(memo, str) else ""
    if kind == "입금" and name in ALIASES:
        memo = (memo + " " if memo else "") + f"(통장 표기: {name})"
        name = ALIASES[name]
    elif kind == "입금" and name in RENAMED:
        name = RENAMED[name]
    tx.append({
        "d": str(dt).strip(),
        "y": int(year),
        "k": kind,
        "a": int(amt),
        "b": int(bal) if bal is not None else None,
        "c": str(ch) if ch not in (None, 32) else "",
        "n": name,
        "m": memo,
    })

# manual.json: 엑셀에 아직 없는 앱 입금 내역과 세이프박스 실제 잔액
safebox = None
mp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "manual.json")
if os.path.exists(mp):
    with open(mp, encoding="utf-8") as f:
        manual = json.load(f)
    have = {(t["d"][:10], t["n"], t["a"]) for t in tx}
    added = 0
    for e in sorted(manual.get("extraTx", []), key=lambda e: e["d"]):
        if (e["d"][:10], e["n"], e["a"]) in have:
            continue
        tx.append({**e, "y": int(e["d"][:4])})
        added += 1
    safebox = manual.get("safebox")
    print(f"manual.json: 추가 거래 {added}건")

out = {
    "generated": datetime.date.today().isoformat(),
    "lastTx": tx[-1]["d"] if tx else None,
    "monthly": MONTHLY,
    "startYear": START_YEAR,
    "skipYears": sorted(SKIP_YEARS),
    "members": members,
    "safebox": safebox,
    "tx": tx,
}
dst = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data.json")
with open(dst, "w", encoding="utf-8") as f:
    json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
print(f"data.json 생성: 회원 {len(members)}명, 거래 {len(tx)}건, 마지막 거래 {out['lastTx']}")
