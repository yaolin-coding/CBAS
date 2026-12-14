"""每日下載櫃買中心 CBAS 日報表（CBdas001 選擇權端、CBdas002 固定端）與 CB 行情，存成 data/cbas.json。
用法：python scripts/update.py [回補天數，預設 10]"""
import csv, io, json, os, re, sys, time, datetime as dt, urllib.request
BASE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data")
OUT = os.path.join(BASE_DIR, "cbas.json")
INFO_OUT = os.path.join(BASE_DIR, "cbinfo.json")
INFO_URL = "https://www.tpex.org.tw/openapi/v1/bond_ISSBD5_data"
URL = "https://www.tpex.org.tw/www/zh-tw/extendProduct/statTrDl?type=daily&fileName=CBdas00%d&date=%s"
CBURL = "https://www.tpex.org.tw/storage/bond_zone/tradeinfo/cb/%d/%s/RSta0113.%s-C.csv"
UA = {"User-Agent": "Mozilla/5.0 (cbas-desk)"}
num = lambda s: float(str(s).replace(",", "").strip())

def get(url):
    for i in range(3):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=60) as r:
                return r.read()
        except Exception as e:
            err = e; time.sleep(2 * (i + 1))
    print("  下載失敗", url[-40:], err); return None

def cs(c):
    if c is None: return ""
    return str(int(c)) if isinstance(c, float) and c.is_integer() else str(c)

def to_rows(raw):
    if raw[:4] == b"\xd0\xcf\x11\xe0":  # 舊版 Excel (.xls)
        import xlrd
        sh = xlrd.open_workbook(file_contents=raw).sheet_by_index(0)
        return [[cs(c) for c in sh.row_values(i)] for i in range(sh.nrows)], ""
    if raw[:2] == b"PK":  # xlsx
        import openpyxl
        ws = openpyxl.load_workbook(io.BytesIO(raw), data_only=True).active
        return [[cs(c) for c in r] for r in ws.iter_rows(values_only=True)], ""
    try: t = raw.decode("utf-8")
    except UnicodeDecodeError: t = raw.decode("big5", errors="ignore")
    rows = [(l.split("\t") if "\t" in l else next(csv.reader([l]), [])) for l in t.splitlines()]
    return rows, t[:800]

def parse(raw):
    rows, head = to_rows(raw)
    head = head or " ".join(" ".join(r) for r in rows[:4])
    kind = "fix" if re.search("Fixed Income|固定收益", head) else "opt" if re.search("Option|選擇權", head) else None
    if not kind: return None, []
    out = []
    for r in rows:
        v = [str(x).strip() for x in r if str(x).strip() != ""]
        if len(v) >= 8 and re.fullmatch(r"[0-9A-Z]{4,7}", v[0]):
            try: out.append(dict(c=v[0], nm=v[1], amt=num(v[2]), tx=num(v[3]), lo=num(v[4]), hi=num(v[5]), av=num(v[6]), t=num(v[7])))
            except ValueError: pass
    return kind, out

def cb_day(day):
    """回傳 (均價, 成交張數)；成交張數含全市場合計（代號 _all）。"""
    raw = get(CBURL % (day.year, day.strftime("%Y%m"), day.strftime("%Y%m%d")))
    if not raw: return None, None
    t = raw.decode("big5", errors="ignore")
    if "BODY" not in t: return None, None
    avg, vol = {}, {}
    for r in csv.reader(io.StringIO(t)):
        if len(r) >= 16 and r[0] == "BODY" and r[1].strip():
            code = "_all" if r[1].strip() == "合計" else r[1].strip()
            try: vol[code] = num(r[10])
            except ValueError: pass
            try: avg[code] = num(r[12])
            except ValueError: pass
    return avg, vol

def fetch_info():
    """可轉債發行日、發行額、流通餘額（櫃買中心開放資料），成功才覆蓋 cbinfo.json。"""
    raw = get(INFO_URL)
    if not raw: return
    try:
        rows = json.loads(raw.decode("utf-8"))
        info = {}
        for x in rows:
            c = str(x.get("BondCode", "")).strip()
            if c and x.get("IssueDate"):
                info[c] = [str(x["IssueDate"]), num(x.get("IssueAmount") or 0), num(x.get("OutstandingAmount") or 0)]
        if len(info) > 50:
            json.dump(info, open(INFO_OUT, "w", encoding="utf-8"), separators=(",", ":"))
            print("發行資料：%d 檔" % len(info))
    except Exception as e:
        print("發行資料讀取失敗", e)

def main(days):
    try: D = json.load(open(OUT, encoding="utf-8"))
    except Exception: D = {}
    for k in ("opt", "fix", "cb", "cbv"): D.setdefault(k, {})
    D["miss"] = []
    D.setdefault("miss404", [])
    today = dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).date()
    for i in range(days):
        d = today - dt.timedelta(days=i)
        if d.weekday() > 4: continue
        iso = d.isoformat()
        if iso in D["miss404"] and i > 4: continue
        got = False; html = False
        for n, key in ((1, "opt"), (2, "fix")):
            if iso in D[key]: got = True; continue
            raw = get(URL % (n, d.strftime("%Y%m%d")))
            if not raw: continue
            if raw[:1] == b"<": html = True; continue
            kind, rows = parse(raw)
            print(iso, "CBdas00%d" % n, kind, len(rows), "筆" if rows else "（無資料）head=%r" % raw[:60])
            if rows and kind: D[kind][iso] = rows; got = True
        if (iso in D["opt"] or iso in D["fix"]) and iso not in D["cbv"]:
            avg, vol = cb_day(d)
            if avg: D["cb"][iso] = avg
            if vol: D["cbv"][iso] = vol
        if got and iso in D["miss404"]: D["miss404"].remove(iso)
        if not got and html and iso not in D["miss404"]: D["miss404"].append(iso)
    for k in ("opt", "fix", "cb", "cbv"):  # 只留最近 400 天
        for old in sorted(D[k])[:-400]: del D[k][old]
    fetch_info()
    json.dump(D, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print("完成：選擇權 %d 天、固定端 %d 天" % (len(D["opt"]), len(D["fix"])))

main(int(sys.argv[1]) if len(sys.argv) > 1 else 10)
