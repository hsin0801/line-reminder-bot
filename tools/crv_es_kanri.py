"""
CR-V e:HEV S 庫存車競賽：把「新車動態管制表」彙總成 JSON（不含客戶姓名）
用法：python3 tools/crv_es_kanri.py 管制表.xlsx > crv_es_stock_YYYYMMDD.json
規則（宗鑫 2026-12-12 定）：
  - 車種 CRV、車型 e:HEV S
  - 到車日在 2026-12-01 之前（庫存車）
  - 訂車日 2026-12-01 之後（含）
  - 已領牌＝「本月領牌」區；未領牌＝主表有車身號碼、有業代的車；「本月退訂」不算
  - 到車日寫「永康12/11」「歸仁…」這種（展示車／據點間調撥日）視為 12/1 前就在庫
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


def _transfer(v):
    return isinstance(v, str) and bool(re.match(r'\s*(永康|歸仁)', v))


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
        if _transfer(r[H["到車日"]]):
            arr = date(2026, 11, 30)
        if not rep:
            if arr and arr < CUTOFF:
                stock.append(dict(vin=re.search(r'[A-Z]{2}\d{5,}', vin).group(0)[-6:], color=_s(r[H["車色"]]),
                                  arrive=arr.isoformat(), note=_s(r[H["到車日"]]) if _transfer(r[H["到車日"]]) else ""))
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
                             arrive=date(2026, 11, 30) if _transfer(r[G["到車日"]]) else _d(r[G["到車日"]]), order=_d(r[G["訂車日"]]),
                             reg=_d(r[G["領牌日"]]), status="已領牌"))
    out = []
    for c in cars:
        ok = bool(c["arrive"] and c["arrive"] < CUTOFF and c["order"] and c["order"] >= CUTOFF)
        c["count"] = ok
        for k in ("arrive", "order", "reg"):
            c[k] = c[k].isoformat() if c[k] else None
        out.append(c)
    return {"made": made.isoformat() if made else None, "cars": out, "stock": stock}


if __name__ == "__main__":
    print(json.dumps(parse(sys.argv[1]), ensure_ascii=False, indent=1))
