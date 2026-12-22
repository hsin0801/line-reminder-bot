"""
觸發任務「CR-V e:HEV S 庫存車銷售競賽」（巧克力五個課：歸一、歸二、永康一二三課，取前兩名）
-----------------------------------------------------------------------------
規則（宗鑫 2026-12-12 定）：
  - CR-V e:HEV S、到車日在 12/1 之前的庫存車、訂車日 12/1 之後
  - 分「已領牌」「未領牌」，排名看兩者合計；退訂（從管制表消失）自動扣掉
  - 來源：新車動態管制表。管制表資料夾不分享給 Bot，改由 Claude 排程每天 17:30（沒更新就 18:00）
    讀管制表，只把「業代×台數」彙總寫成 Drive 日報表資料夾的 crv_es_stock_YYYYMMDD.json（不含客戶姓名）
  - LINE 小幫手（只有宗鑫能用）：
      定緯 CRV ES 流星灰+1 / -1      → 卡車（帶車色，從剩餘庫存扣掉）；管制表登到他名下就由管制表接手，
                                       該色 12/1 前庫存被別人卡完才作廢
      定緯 CRV ES庫存+1              → 同上，不帶車色（剩餘庫存不扣）
      定緯 CRV ES修正+1 / -1         → 永久修正（管制表漏記、車型登錯…，不影響剩餘庫存）
      ES庫存                         → 查五課排名
  LINE 紀錄：crv_es_stock_manual.json（必須先由宗鑫帳號建立，服務帳戶不能新建檔）
"""
import re
import threading
from datetime import datetime, timezone, timedelta

TPE = timezone(timedelta(hours=8))

CONFIG = {
    "title": "CR-V e:HEV S 庫存車銷售競賽",
    "start": "2026-12-01",
    "end": "2026-12-31",
    "hide_from": "2027-01-11",
    "arrive_before": "2026-12-01",
    "winners": 2,
}
DEPTS = ["歸仁一課", "歸仁二課", "永康一課", "永康二課", "永康三課"]
DEPT_TEXT = {"歸一": "歸仁一課", "歸二": "歸仁二課", "一課": "永康一課", "二課": "永康二課", "三課": "永康三課"}
EXTRA_PEOPLE = {"田炎樹": "歸仁一課"}
FILE_PREFIX = "crv_es_stock_2"          # crv_es_stock_20261211.json
MANUAL_FILENAME = "crv_es_stock_manual.json"
COLORS = {"白": "白", "白色": "白", "流星灰": "流星灰", "黑": "黑", "黑色": "黑", "紅": "紅", "紅色": "紅",
          "風尚灰": "風尚灰"}
# 舊紀錄補車色（宗鑫 12/12：定緯那筆是流星灰）
COLOR_OVERRIDE = {"2026-12-12T17:00:25|林定緯": "流星灰"}


def _people():
    from crv_trip import BRANCHES
    d = {}
    for c in BRANCHES.values():
        d.update(c["dept"])
    d.update(EXTRA_PEOPLE)
    return d


PEOPLE = _people()
ALIAS = {}
for _p in PEOPLE:
    ALIAS[_p] = _p
    ALIAS[_p[1:]] = _p
ALIAS["文智"] = "歐陽文智"


def _now():
    return datetime.now(TPE).replace(tzinfo=None).isoformat(timespec="seconds")


def _dept(name, text):
    return PEOPLE.get(name) or DEPT_TEXT.get((text or "").strip()) or ""


# ───────────────────────── 管制表彙總（Drive） ─────────────────────────
def load_snapshot():
    """最新一份 crv_es_stock_YYYYMMDD.json → dict（含 file 名稱）"""
    import json
    from drive_reader import get_drive_service, download_file, DAILY_REPORT_FOLDER_ID
    svc = get_drive_service()
    q = f"'{DAILY_REPORT_FOLDER_ID}' in parents and name contains '{FILE_PREFIX}' and trashed = false"
    files = svc.files().list(q=q, pageSize=50, fields="files(id,name,createdTime)").execute().get("files", [])
    files = [f for f in files if re.match(r"crv_es_stock_\d{8}\.json$", f["name"])]
    if not files:
        return None
    f = max(files, key=lambda x: (x["name"], x.get("createdTime", "")))
    data = json.loads(download_file(f["id"]).decode("utf-8"))
    data["file"] = f["name"]
    try:   # 這份管制表彙總放上 Drive 的時間（台北），LINE 回報／不出車／調撥以它為新舊分界
        ct = datetime.fromisoformat(f["createdTime"].replace("Z", "+00:00")).astimezone(TPE)
        data.setdefault("ingested", ct.replace(tzinfo=None).isoformat(timespec="seconds"))   # 重算檔可自帶原上傳時間
    except Exception:
        pass
    return data


_cache = {"entries": None}
_lock = threading.Lock()


def load(force=False):
    if _cache["entries"] is None or force:
        from drive_json_store import load_json_from_drive
        from drive_reader import DAILY_REPORT_FOLDER_ID
        data = load_json_from_drive(DAILY_REPORT_FOLDER_ID, MANUAL_FILENAME) or {}
        _cache["entries"] = list(data.get("entries", []))
    return list(_cache["entries"])


def _add(name, delta, fix, color=""):
    from drive_json_store import save_json_to_drive
    from drive_reader import DAILY_REPORT_FOLDER_ID
    with _lock:
        entries = load(force=True)
        e = {"ts": _now(), "name": name, "delta": delta, "fix": bool(fix)}
        if color:
            e["color"] = color
        entries.append(e)
        save_json_to_drive(DAILY_REPORT_FOLDER_ID, MANUAL_FILENAME, {"entries": entries})
        _cache["entries"] = entries


def build():
    """前端用：五課排名＋每人已領/未領/LINE。"""
    snap = load_snapshot() or {"made": None, "cars": []}
    made = snap.get("made") or ""
    people = {}

    def P(n, dtext=""):
        if n not in people:
            people[n] = {"name": n, "dept": _dept(n, dtext), "reg": 0, "unreg": 0, "fix": 0, "pending": 0, "cars": []}
        return people[n]

    for c in snap.get("cars", []):
        if not c.get("count"):
            continue
        p = P(c["rep"], c.get("dept"))
        p["reg" if c["status"] == "已領牌" else "unreg"] += 1
        p["cars"].append({k: c.get(k) for k in ("status", "color", "vin", "arrive", "order", "reg")})
    stock = {}
    for k in snap.get("stock", []):
        stock[k["color"]] = stock.get(k["color"], 0) + 1
    stock_tab = dict(stock)
    # 帶車色的 LINE 回報＝「卡車」：管制表還沒登到業代名下前一直算（宗鑫 12/14）
    #   - 管制表已出現此人、同色、訂車日不早於回報前 3 天的車 → 被管制表吸收，不重複算
    #   - 管制表上該色 12/1 前庫存已經沒了（被別人卡走）→ 作廢
    used = set()
    from datetime import date as _date
    for e in sorted(load(), key=lambda x: x.get("ts", "")):
        n = e.get("name")
        if not n or e.get("kind") in ("avail", "hold"):   # 可販售回報／不出車不算 ES 競賽
            continue
        color = e.get("color") or COLOR_OVERRIDE.get(f"{e['ts']}|{n}", "")
        if e.get("fix"):
            P(n)["fix"] += e["delta"]
            continue
        fresh = e["ts"] > _cutoff(snap)      # 這份管制表進來之後才回報的
        if not fresh:
            if not color or e["delta"] <= 0:
                continue                      # 沒帶車色的即時回報：以管制表為準
            since = (_date.fromisoformat(e["ts"][:10]) - timedelta(days=3)).isoformat()
            hit = next((i for i, c in enumerate(snap.get("cars", []))
                        if i not in used and c.get("count") and c["rep"] == n and c["color"] == color
                        and (c.get("order") or "") >= since), None)
            if hit is not None:
                used.add(hit)
                continue                      # 管制表已登到他名下
            if stock.get(color, 0) <= 0:
                continue                      # 該色庫存已被別人卡走
        P(n)["pending"] += e["delta"]
        if color:
            P(n)["line_colors"] = P(n).get("line_colors", []) + [f"{color}{e['delta']:+d}"]
            stock[color] = stock.get(color, 0) - e["delta"]
    for p in people.values():
        p["total"] = p["reg"] + p["unreg"] + p["fix"] + p["pending"]
    depts = []
    for d in DEPTS:
        mem = sorted([p for p in people.values() if p["dept"] == d], key=lambda x: -x["total"])
        depts.append({"dept": d, "total": sum(p["total"] for p in mem),
                      "reg": sum(p["reg"] for p in mem), "unreg": sum(p["unreg"] for p in mem),
                      "line": sum(p["fix"] + p["pending"] for p in mem), "people": mem})
    depts.sort(key=lambda x: (-x["total"], -x["reg"]))
    rank, prev = 0, None
    for i, d in enumerate(depts, 1):
        key = (d["total"], d["reg"])
        if key != prev:
            rank, prev = i, key
        d["rank"] = rank
    stock = {c: max(0, v) for c, v in stock.items() if v or stock_tab.get(c)}
    return {**CONFIG, "made": made, "file": snap.get("file"), "depts": depts,
            "stock": stock, "stock_total": sum(stock.values()), "stock_known": "stock" in snap,
            "today": datetime.now(TPE).strftime("%Y-%m-%d")}


# ───────────────────────── LINE 小幫手 ─────────────────────────
_NAMES = "|".join(sorted(ALIAS, key=len, reverse=True))
_COLORS = "|".join(sorted(COLORS, key=len, reverse=True))
_PAT = re.compile(rf"^({_NAMES})CRVES(?:庫存)?(修正)?({_COLORS})?(?:庫存)?([+＋\-－])(\d{{0,2}})台?$|^(CRV)?ES庫存(排名|進度)?$", re.I)


def _norm_text(text):
    return (text.replace(" ", "").replace("　", "").upper()
            .replace("CR-V", "CRV").replace("E:HEVS", "ES").replace("EHEVS", "ES"))


def match(text):
    return (bool(_PAT.match(_norm_text(text))) or bool(_AV_PAT.match(_av_norm(text)))
            or bool(_HOLD_PAT.match(_av_norm(text))))


def handle(text):
    m = _PAT.match(_norm_text(text))
    if not m:
        return handle_hold(text) or handle_avail(text) or "看不懂指令"
    lines = []
    if m and m.group(1):
        name = ALIAS[m.group(1)]
        fix, color, sign, num = bool(m.group(2)), COLORS.get(m.group(3) or "", ""), m.group(4), m.group(5)
        n = int(num) if num else 1
        if n == 0 or n > 5:
            return "數字怪怪的，一次請回報 1～5 台，例如：建道 CRV ES庫存+1"
        delta = n if sign in "+＋" else -n
        try:
            _add(name, delta, fix, "" if fix else color)
        except Exception as e:
            return f"記錄失敗，請稍後再試（{str(e)[:60]}）"
        kind = "永久修正" if fix else ("卡車（管制表登到名下前都算，該色庫存被卡完才作廢）" if color
                                         else "即時回報（下一份管制表進來後以管制表為準）")
        lines.append(f"✅ 已記錄 {name} CR-V e:HEV S 庫存車 {color}{delta:+d}｜{kind}")
    try:
        data = build()
    except Exception as e:
        lines.append(f"目前讀不到競賽資料（{str(e)[:60]}），紀錄已存好，晚點會反映。")
        return "\n".join(lines)
    md = data.get("made") or ""
    lines.append(f"🚙 CR-V e:HEV S 庫存車競賽（管制表 {int(md[5:7])}/{int(md[8:10])}）" if md
                 else "🚙 CR-V e:HEV S 庫存車競賽（尚無管制表資料）")
    for d in data["depts"]:
        medal = "🏆" if d["rank"] <= CONFIG["winners"] and d["total"] > 0 else f"{d['rank']}."
        extra = f"｜LINE {d['line']:+d}" if d["line"] else ""
        lines.append(f"{medal} {d['dept']} {d['total']} 台（已領 {d['reg']}／未領 {d['unreg']}{extra}）")
    if data.get("stock_known"):
        detail = "、".join(f"{c} {n}" for c, n in data["stock"].items() if n) or "無"
        lines.append(f"📦 12/1 前庫存剩 {data['stock_total']} 台（{detail}）")
    return "\n".join(lines)


# ───────────────────────── 12 月可販售車輛（同一份管制表彙總） ─────────────────────────
AVAIL_HIDE_FROM = "2027-01-01"
_MODEL_NAME = {"CRV": "CR-V", "ZRV": "ZR-V", "HR-V": "HR-V", "FIT": "FIT", "CIVIC": "CIVIC", "Prelude": "Prelude"}


AV_ORDER = [("CRV", "e:HEV S"), ("CRV", "e:HEV P"), ("HR-V", "e:HEV S"), ("HR-V", "e:HEV P"), ("FIT", "e:HEV"), ("FIT", "Home"), ("ZRV", "e:HEV")]
AV_COLOR_ORDER = ["白", "流星灰", "風尚灰", "黑"]
AV_MODEL = {"CRV": "CRV", "HRV": "HR-V", "FIT": "FIT", "ZRV": "ZRV"}
AV_TRIM = {"EHEVS": "e:HEV S", "ES": "e:HEV S", "S": "e:HEV S",
           "EHEVP": "e:HEV P", "EHEVPRESTIGE": "e:HEV P", "PRESTIGE": "e:HEV P", "EP": "e:HEV P", "P": "e:HEV P",
           "EHEV": "e:HEV", "HOME": "Home"}


def _av_sort_key(t):
    base = t["trim"].replace(" 特仕車", "")
    try:
        mi = AV_ORDER.index((t["model"], base))
    except ValueError:
        mi = len(AV_ORDER)
    ci = AV_COLOR_ORDER.index(t["color"]) if t["color"] in AV_COLOR_ORDER else len(AV_COLOR_ORDER)
    return (mi, t["model"], base, t["trim"] != base, ci, t["color"])


def _av_entries(snap):
    """LINE 即時回報（賣掉＝可販售 -1）：管制表登到他名下（同車型顏色、訂車日不早於回報前 3 天）就由管制表接手。
    CR-V ES 庫存車競賽帶車色的回報也一併扣可販售。"""
    out = []
    sold = list(snap.get("avail_sold", []))
    used = set()
    from datetime import date as _date
    for e in sorted(load(), key=lambda x: x.get("ts", "")):
        n = e.get("name")
        if not n or e.get("fix"):
            continue
        if e.get("kind") == "avail":
            model, trim, color = e["model"], e["trim"], e["color"]
        else:
            color = e.get("color") or COLOR_OVERRIDE.get(f"{e['ts']}|{n}", "")
            if not color:
                continue
            model, trim = "CRV", "e:HEV S"
        if e["delta"] > 0:
            since = (_date.fromisoformat(e["ts"][:10]) - timedelta(days=3)).isoformat()
            hit = next((i for i, c in enumerate(sold) if i not in used and c["rep"] == n and c["model"] == model
                        and c["trim"] == trim and c["color"] == color and (c.get("order") or "") >= since), None)
            if hit is not None:
                used.add(hit)
                continue
        out.append({"name": n, "model": model, "trim": trim, "color": color, "delta": e["delta"], "ts": e["ts"]})
    return out


def build_avail():
    """前端「12月可販售車輛」分頁用。"""
    snap = load_snapshot() or {}
    T = {}
    for t in snap.get("avail", []):
        T[(t["model"], t["trim"], t["color"])] = {**t, "line": 0, "line_who": []}
    for e in _av_entries(snap) if "avail_sold" in snap else []:
        k = (e["model"], e["trim"], e["color"])
        if k not in T:
            T[k] = {"model": k[0], "trim": k[1], "color": k[2], "now": 0, "quota": 0, "demo_ded": 0,
                    "quota_dates": [], "avail": 0, "line": 0, "line_who": []}
        T[k]["line"] -= e["delta"]
        T[k]["line_who"].append(f"{e['name']}{e['delta']:+d}")
    hs, xs = _holds(snap, both=True) if "avail" in snap else ({}, {})
    for field, src in (("hold", hs), ("xfer", xs)):
        for k, n in src.items():
            if k not in T:
                T[k] = {"model": k[0], "trim": k[1], "color": k[2], "now": 0, "quota": 0, "demo_ded": 0,
                        "quota_dates": [], "avail": 0, "line": 0, "line_who": []}
            T[k][field] = n
    rows = []
    for t in sorted(T.values(), key=_av_sort_key):
        t.setdefault("hold", 0)
        t.setdefault("xfer", 0)          # 調撥：正＝調入、負＝調出
        t["avail"] = max(0, t["now"] + t["quota"] + t["line"] - t["hold"] + t["xfer"])
        if not t["avail"] and not t["line"] and not t["hold"] and not t["xfer"]:
            continue
        base = t["trim"].replace(" 特仕車", "")
        rows.append({**t, "model_name": _MODEL_NAME.get(t["model"], t["model"]),
                     "group": f"{_MODEL_NAME.get(t['model'], t['model'])} {base}"})
    return {"made": snap.get("made"), "file": snap.get("file"), "rows": rows,
            "has_avail": "avail" in snap, "hide_from": AVAIL_HIDE_FROM,
            "today": datetime.now(TPE).strftime("%Y-%m-%d"),
            "total": {k: sum(r[k] for r in rows) for k in ("now", "quota", "avail", "line", "hold", "xfer")}}


_AV_COLORS = _COLORS
_AV_PAT = re.compile(rf"^({_NAMES})(CRV|HRV|FIT|ZRV)(EHEVPRESTIGE|EHEVS|EHEVP|EHEV|PRESTIGE|HOME|ES|EP)?"
                     rf"(特仕車?)?({_AV_COLORS})([+＋\-－])(\d{{0,2}})台?$|^(可販售|可販售車輛|可賣車)$")


def _av_norm(text):
    return (text.replace(" ", "").replace("　", "").upper().replace("CR-V", "CRV").replace("HR-V", "HRV")
            .replace("ZR-V", "ZRV").replace("E:HEV", "EHEV").replace("E：HEV", "EHEV"))


def _av_summary(data, focus=None):
    md = data.get("made") or ""
    lines = [f"📋 12 月可販售車輛（管制表 {int(md[5:7])}/{int(md[8:10])}）：共 {data['total']['avail']} 台" if md
             else "📋 12 月可販售車輛"]
    grp = None
    for r in data["rows"]:
        if focus and (r["model"], r["trim"].replace(" 特仕車", "")) != focus:
            continue
        if r["group"] != grp:
            grp = r["group"]
            lines.append(f"【{grp}】")
        sp = "特仕車 " if r["trim"].endswith("特仕車") else ""
        ln = ((f"（LINE {r['line']:+d}）" if r["line"] else "") + (f"（不出車 -{r['hold']}）" if r.get("hold") else "")
              + (f"（調撥 {r['xfer']:+d}）" if r.get("xfer") else ""))
        lines.append(f"  {sp}{r['color']} {r['avail']} 台{ln}")
    return "\n".join(lines)


def handle_avail(text):
    m = _AV_PAT.match(_av_norm(text))
    if not m:
        return None
    if m.group(8):
        return _av_summary(build_avail())
    name = ALIAS[m.group(1)]
    model = AV_MODEL[m.group(2)]
    trim = AV_TRIM.get(m.group(3) or "", "")
    if not trim:
        trim = {"FIT": "e:HEV", "ZRV": "e:HEV"}.get(model, "")
    if not trim:
        return "請寫車型等級，例如：姉瑀 HRV e:HEV Prestige 風尚灰+1"
    if model in ("FIT", "ZRV") and trim in ("e:HEV S", "e:HEV P"):
        trim = "e:HEV"
    if m.group(4):
        trim += " 特仕車"
    color = COLORS[m.group(5)]
    n = int(m.group(7)) if m.group(7) else 1
    if n == 0 or n > 5:
        return "數字怪怪的，一次請回報 1～5 台"
    delta = n if m.group(6) in "+＋" else -n
    try:
        from drive_json_store import save_json_to_drive
        from drive_reader import DAILY_REPORT_FOLDER_ID
        with _lock:
            entries = load(force=True)
            entries.append({"ts": _now(), "name": name, "delta": delta, "fix": False, "kind": "avail",
                            "model": model, "trim": trim, "color": color})
            save_json_to_drive(DAILY_REPORT_FOLDER_ID, MANUAL_FILENAME, {"entries": entries})
            _cache["entries"] = entries
    except Exception as e:
        return f"記錄失敗，請稍後再試（{str(e)[:60]}）"
    head = (f"✅ 已記錄 {name} {_MODEL_NAME.get(model, model)} {trim} {color} {delta:+d}"
            f"｜可販售 {'-' if delta > 0 else '+'}{abs(delta)}（管制表登到他名下後以管制表為準）")
    try:
        return head + "\n" + _av_summary(build_avail(), focus=(model, trim.replace(" 特仕車", "")))
    except Exception:
        return head


# ───────────────────────── 配額不出車／調撥（宗鑫 12/17、12/20） ─────────────────────────
#   不出車 CRV EP 白1 / 不出車 CRV EP 白恢復1   → 可販售先扣／加回
#   調出 FIT e:HEV 流星灰2 / 調入 FIT e:HEV 流星灰1 → 調撥：調出扣、調入加（打錯可用「取消」：調出 … 取消1）
#   不出車 / 調撥                                 → 列出目前扣著／調撥中的
#   新的管制表出來（製表日當天 17:00 以後才算新）就自動恢復
_HOLD_PAT = re.compile(rf"^(不出車|調出|調入|調撥)(?:(CRV|HRV|FIT|ZRV)(EHEVPRESTIGE|EHEVS|EHEVP|EHEV|PRESTIGE|HOME|ES|EP)?"
                       rf"(特仕車?)?({_AV_COLORS})(恢復|取消|[+＋\-－])?(\d{{0,2}})台?)?$")


def _cutoff(snap):
    """管制表新舊分界：彙總檔上傳時間；舊檔沒有就用製表日 17:00"""
    return snap.get("ingested") or ((snap.get("made") or "") + "T17:00:00")


def _holds(snap, both=False):
    """回傳 不出車 {key: 扣幾台}；both=True 時再回傳 調撥 {key: 淨調入台數（負＝調出）}"""
    made = _cutoff(snap)
    hold, xfer = {}, {}
    for e in load():
        if e.get("kind") != "hold" or e["ts"] <= made:
            continue
        k = (e["model"], e["trim"], e["color"])
        if e.get("tag") in ("調出", "調入"):
            xfer[k] = xfer.get(k, 0) + e["delta"]
        else:
            hold[k] = hold.get(k, 0) + e["delta"]
    hold = {k: v for k, v in hold.items() if v > 0}
    xfer = {k: v for k, v in xfer.items() if v}
    return (hold, xfer) if both else hold


def _hold_list(snap, which):
    hs, xs = _holds(snap, both=True)
    key = lambda kv: _av_sort_key({"model": kv[0][0], "trim": kv[0][1], "color": kv[0][2]})
    if which == "不出車":
        if not hs:
            return "目前沒有扣著的不出車配額"
        lines = ["🚫 不出車（下一份管制表出來自動恢復）"]
        for (m, t, c), n in sorted(hs.items(), key=key):
            lines.append(f"  {_MODEL_NAME.get(m, m)} {t} {c} -{n}")
    else:
        if not xs:
            return "目前沒有調撥中的車"
        lines = ["🔁 調撥（下一份管制表出來自動恢復）"]
        for (m, t, c), n in sorted(xs.items(), key=key):
            lines.append(f"  {_MODEL_NAME.get(m, m)} {t} {c} {'調入' if n > 0 else '調出'} {abs(n)}")
    return "\n".join(lines)


def handle_hold(text):
    m = _HOLD_PAT.match(_av_norm(text))
    if not m:
        return None
    verb = m.group(1)
    if not m.group(2):
        return _hold_list(load_snapshot() or {}, "不出車" if verb == "不出車" else "調撥")
    if verb == "調撥":
        return "請寫「調出」或「調入」，例如：調出 FIT e:HEV 流星灰2"
    model = AV_MODEL[m.group(2)]
    trim = AV_TRIM.get(m.group(3) or "", "") or {"FIT": "e:HEV", "ZRV": "e:HEV"}.get(model, "")
    if not trim:
        return f"請寫車型等級，例如：{verb} CRV EP 白1"
    if model in ("FIT", "ZRV") and trim in ("e:HEV S", "e:HEV P"):
        trim = "e:HEV"
    if m.group(4):
        trim += " 特仕車"
    color = COLORS[m.group(5)]
    n = int(m.group(7)) if m.group(7) else 1
    if n == 0 or n > 9:
        return "數字怪怪的，一次 1～9 台"
    undo = m.group(6) in ("恢復", "取消", "+", "＋")
    if verb == "不出車":
        delta, tag = (-n if undo else n), "不出車"
        msg = f"{'↩️ 恢復' if undo else '🚫 不出車'} {{car}} {'+' if undo else '-'}{n}"
    else:
        sign = 1 if verb == "調入" else -1          # 調撥淨值：調入 +、調出 -
        delta, tag = (-sign * n if undo else sign * n), verb
        msg = f"{'↩️ 取消' if undo else '🔁'}{verb} {{car}} {n} 台（可販售 {'-' if (sign > 0) == undo else '+'}{n}）"
    try:
        from drive_json_store import save_json_to_drive
        from drive_reader import DAILY_REPORT_FOLDER_ID
        with _lock:
            entries = load(force=True)
            entries.append({"ts": _now(), "name": "", "delta": delta, "fix": False, "kind": "hold", "tag": tag,
                            "model": model, "trim": trim, "color": color})
            save_json_to_drive(DAILY_REPORT_FOLDER_ID, MANUAL_FILENAME, {"entries": entries})
            _cache["entries"] = entries
    except Exception as e:
        return f"記錄失敗，請稍後再試（{str(e)[:60]}）"
    head = msg.format(car=f"{_MODEL_NAME.get(model, model)} {trim} {color}") + "｜下一份管制表出來自動恢復"
    try:
        return head + "\n" + _av_summary(build_avail(), focus=(model, trim.replace(" 特仕車", "")))
    except Exception:
        return head
