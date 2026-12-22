"""
CR-V e:HEV S 庫存車競賽：把「新車動態管制表」彙總成 JSON（不含客戶姓名）
用法：python3 tools/crv_es_kanri.py 管制表.xlsx > crv_es_stock_YYYYMMDD.json
規則（宗鑫 2026-12-12 定）：
  - 車種 CRV、車型 e:HEV S
  - 到車日在 2026-12-01 之前（庫存車）
  - 訂車日 2026-12-01 之後（含）
  - 已領牌＝「本月領牌」區；未領牌＝主表有車身號碼、有業代的車；「本月退訂」不算
  - 到車日寫「永康12/11」這種，日期就是到車日（宗鑫 12/12 確認：VF102435 是 12/11 才到，不算 12/1 前庫存）
  - stock＝主表有車身號碼、還沒掛業代、12/1 前在庫的 CR-V e:HEV S（＝剩餘可賣的庫存車）
"""
import re, sys, json
from datetime import datetime, date

YEAR = 2026
CUTOFF = date(2026, 12, 1)


def _d(v, ref_month=12):
    """到車日/訂車日：datetime、'12/6'、'10/16配額外'、'12/9提前' → date；讀不到回 None"""
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    m = re.search(r'(\d{1,2})\s*/\s*(\d{1,2})', str(v))
    if not m:
        return None
    mo, dd = int(m.group(1)), int(m.group(2))
    y = YEAR if mo <= ref_month + 1 else YEAR - 1
    try:
        return date(y, mo, dd)
    except ValueError:
        return None


def _s(v):
    return str(v).strip() if v is not None else ""


def parse(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["車輛動態"]
    rows = list(ws.iter_rows(values_only=True))
    made = None
    for r in rows[:3]:
        for v in r:
            if isinstance(v, datetime):
                made = v.date()
                break
        if made:
            break
    # 主表欄位（第 3 列表頭）
    hdr = [_s(x) for x in rows[2]]
    H = {k: hdr.index(k) for k in ("車種", "車型", "車色", "車身號碼", "到車日", "課別", "業代", "訂車日")}
    end_main = next(i for i, r in enumerate(rows) if _s(r[3]) == "庫存" and not r[6])
    cars, stock = [], []
    for r in rows[3:end_main]:
        if _s(r[H["車種"]]).upper() != "CRV" or _s(r[H["車型"]]) != "e:HEV S":
            continue
        vin, rep = _s(r[H["車身號碼"]]), _s(r[H["業代"]])
        if not re.search(r'[A-Z]{2}\d{5,}', vin):
            continue
        arr, od = _d(r[H["到車日"]]), _d(r[H["訂車日"]])
        if not rep:
            if arr and arr < CUTOFF:
                stock.append(dict(vin=re.search(r'[A-Z]{2}\d{5,}', vin).group(0)[-6:], color=_s(r[H["車色"]]),
                                  arrive=arr.isoformat()))
            continue
        cars.append(dict(vin=re.search(r'[A-Z]{2}\d{5,}', vin).group(0)[-6:], color=_s(r[H["車色"]]),
                         rep=rep, dept=_s(r[H["課別"]]), arrive=arr, order=od, reg=None, status="未領牌"))
    # 本月領牌
    st = next((i for i, r in enumerate(rows) if _s(r[3]) == "本月領牌"), None)
    if st is not None:
        h2 = [_s(x) for x in rows[st + 1]]
        G = {k: h2.index(k) for k in ("車種", "車型", "車色", "車身號碼", "到車日", "課別", "業代", "訂車日", "領牌日")}
        for r in rows[st + 2:]:
            if _s(r[G["車種"]]).upper() != "CRV" or _s(r[G["車型"]]) != "e:HEV S":
                continue
            vin = re.search(r'[A-Z]{2}\d{5,}', _s(r[G["車身號碼"]]))
            cars.append(dict(vin=vin.group(0)[-6:] if vin else "", color=_s(r[G["車色"]]), rep=_s(r[G["業代"]]),
                             dept=_s(r[G["課別"]]),
                             arrive=_d(r[G["到車日"]]), order=_d(r[G["訂車日"]]),
                             reg=_d(r[G["領牌日"]]), status="已領牌"))
    out = []
    for c in cars:
        ok = bool(c["arrive"] and c["arrive"] < CUTOFF and c["order"] and c["order"] >= CUTOFF)
        c["count"] = ok
        for k in ("arrive", "order", "reg"):
            c[k] = c[k].isoformat() if c[k] else None
        out.append(c)
    av, sold = available(rows, end_main)
    if st is not None:    # 本月領牌也算「已登到業代名下」
        for r in rows[st + 2:]:
            if not _s(r[G["車種"]]) or not _s(r[G["業代"]]):
                continue
            sp = "特仕" in _s(r[G["到車日"]])
            od = _d(r[G["訂車日"]])
            sold.append({"rep": _s(r[G["業代"]]), "model": _s(r[G["車種"]]),
                         "trim": _s(r[G["車型"]]) + (" 特仕車" if sp else ""), "color": _s(r[G["車色"]]),
                         "order": od.isoformat() if od else None})
    return {"made": made.isoformat() if made else None, "cars": out, "stock": stock,
            "avail": av, "avail_sold": sold}


def available(rows, end_main):
    """12 月可販售車輛（宗鑫 2026-12-15 定）：
    - 現車：到車日有填、後面沒有課別/業代/客戶
    - 配額：最前面（預定到車日欄）有字、後面沒有課別/業代/客戶
    - 特仕車（最前面或到車日欄有「特仕」）獨立一列：車型後加「特仕車」
    - 展示車（車身號碼有「展」）沒配訂單、後面緊接著有排隊訂單（同車型顏色、中間沒空白列、
      沒車也沒配額的訂單）→ 那台展示車扣掉；一般現車/配額不扣；拉到最下面（隔空白列）的訂單不管
    - 現車與已掛業代的配額互換（12/22）：同車型顏色有空現車、又有掛業代的配額，現車改算配額
    - 可販售＝現車＋配額
    """
    T = {}
    order = []
    sold_rows = []   # 已掛業代的車／配額（給 LINE 即時回報對帳用，不含客戶姓名）
    grp, gap, queue, demo = None, False, {}, {}
    for r in rows[3:end_main]:
        if not _s(r[6]):
            continue
        c, k, vin = _s(r[2]), _s(r[10]), _s(r[9])
        g = (_s(r[6]), _s(r[7]), _s(r[8]).replace("\t", ""))
        if g != grp:
            grp, gap = g, False
        sp = "特仕" in c or "特仕" in k
        key = (g[0], g[1] + (" 特仕車" if sp else ""), g[2])
        if key not in T:
            T[key] = {"model": key[0], "trim": key[1], "color": key[2], "now": 0, "quota": 0,
                      "demo_ded": 0, "quota_dates": [], "sold_quota": 0, "swap": 0}
            order.append(key)
        t = T[key]
        sold = any(_s(r[j]) for j in (11, 12, 13))
        if not (c or k or vin or sold):
            gap = True
            continue
        if sold:
            if not k and not c and not vin and not gap:
                queue[g] = queue.get(g, 0) + 1
            if c and not k:      # 配額已掛業代（車還沒到）
                t["sold_quota"] += 1
            if k or c or vin:
                od = _d(r[14])
                sold_rows.append({"rep": _s(r[12]), "model": key[0], "trim": key[1], "color": key[2],
                                  "order": od.isoformat() if od else None})
            continue
        if k:
            t["now"] += 1
            if "展" in vin:
                demo.setdefault(g, []).append(key)
        elif c:
            t["quota"] += 1
            t["quota_dates"].append(c)
    for g, keys in demo.items():
        n = min(len(keys), queue.get(g, 0))
        for key in keys[:n]:
            T[key]["now"] -= 1
            T[key]["demo_ded"] += 1
    # 宗鑫 12/22：同車型顏色有空的現車、又有已掛業代的配額 → 業代改領現車就零庫存，
    #   所以把現車移到配額欄（可販售總數不變，只是現車變少、配額變多）
    for key in order:
        t = T[key]
        n = min(t["now"], t.pop("sold_quota"))
        t["now"] -= n
        t["quota"] += n
        t["swap"] = n
    out = []
    for key in order:
        t = T[key]
        t["avail"] = t["now"] + t["quota"]
        if t["avail"] or t["demo_ded"]:
            out.append(t)
    return out, sold_rows


if __name__ == "__main__":
    print(json.dumps(parse(sys.argv[1]), ensure_ascii=False, indent=1))
