"""
guiren_kpi_reader.py v5
低記憶體版：用 zipfile+xml 直接解析，不用 openpyxl
v5 新增：read_llc_guiren / read_llc_yongkang（LLC聯絡完成率）
"""
import io, json, logging, zipfile, re
from datetime import datetime
from collections import defaultdict
import pytz

TZ = pytz.timezone('Asia/Taipei')

SA_DISPLAY = ['林定緯','林適緯','陳建道','陳星佑','張姉瑀','歐陽文智','蔡明憬']
SA_ALL     = ['林定緯','林適緯','劉珈微','陳建道','陳星佑','張姉瑀','歐陽文智','蔡明憬']
C1_ALL     = ['林定緯','林適緯','劉珈微','陳建道']
C2_ALL     = ['陳星佑','蔡明憬','張姉瑀','歐陽文智']
COMPANY    = '巧克力汽車商業股份有限公司'

KPI_FILE_ID   = '1-8JmC6MlF-WPMsgeWqh43f_q5BiA3Q_G'
RENEW_FILE_ID = '1-6Wmly1lKSLVOEUspwcV9TPsghdjyMC_'
DAILY_FOLDER  = '1SDP7OJ79g6WqaoDqAQEeHZwj09MHTWyf'
LLC_FOLDER_ID = '1qIU-rh6fvHS8lbXnKSXKV96QeGnoaZEq'

SA_MAP = {'定緯':'林定緯','適緯':'林適緯','珈微':'劉珈微','建道':'陳建道',
          '星佑':'陳星佑','姉瑀':'張姉瑀','文智':'歐陽文智','明憬':'蔡明憬'}

MONTH_NAMES = ['一月','二月','三月','四月','五月','六月',
               '七月','八月','九月','十月','十一月','十二月']

def _safe_pct(n, d):
    return round(n/d, 4) if d and d > 0 else None

def _download(service, file_id):
    req = service.files().get_media(fileId=file_id)
    return req.execute()

def _latest_file(service, folder_id=None, name_contains=None):
    parts = ["trashed=false"]
    if folder_id:
        parts.append(f"'{folder_id}' in parents")
    if name_contains:
        parts.append(f"name contains '{name_contains}'")
    parts.append("mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'")
    result = service.files().list(
        q=" and ".join(parts),
        orderBy='modifiedTime desc',
        pageSize=1,
        fields='files(id,name)'
    ).execute()
    items = result.get('files', [])
    return (items[0]['id'], items[0]['name']) if items else (None, None)


def _latest_daily_file(service):
    """最新歸仁日報表：依檔名日期挑（10/02 起改寄 .xls，不能再限 xlsx）。"""
    from dashboard_parser import _parse_filename_date
    resp = service.files().list(
        q=f"'{DAILY_FOLDER}' in parents and name contains '歸仁日報表115' and trashed=false",
        pageSize=200, fields='files(id,name,modifiedTime)').execute()
    files = resp.get('files', [])
    if not files:
        return (None, None)
    best = max(files, key=lambda f: (_parse_filename_date(f['name']), f.get('modifiedTime', '')))
    return (best['id'], best['name'])


def _parse_sheets(raw, target_sheets):
    """xls(OLE 檔頭) 用 xlrd，其餘走低記憶體 xlsx 解析。回傳 {sheet: [row list]}。"""
    if raw[:4] != b'\xd0\xcf\x11\xe0':
        return _parse_xlsx_sheets(raw, target_sheets)
    import xlrd
    wb = xlrd.open_workbook(file_contents=raw, on_demand=True)
    out = {}
    for sname in target_sheets:
        if sname in wb.sheet_names():
            sh = wb.sheet_by_name(sname)
            out[sname] = [[None if v == '' else v for v in sh.row_values(r)] for r in range(sh.nrows)]
    wb.release_resources()
    return out


def _modified_date(service, file_id):
    """Drive 檔案最後修改日（台北時間 YYYY-MM-DD）。"""
    try:
        mt = service.files().get(fileId=file_id, fields='modifiedTime').execute().get('modifiedTime', '')
        return datetime.fromisoformat(mt.replace('Z', '+00:00')).astimezone(TZ).date().isoformat()
    except Exception:
        return None

def _latest_prospect_file(service):
    return _latest_file(service, folder_id=DAILY_FOLDER, name_contains='歸仁有望客名單')

def _parse_xlsx_sheets(xlsx_bytes, target_sheets):
    import xml.etree.ElementTree as ET
    result = {}
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as zf:
        names = zf.namelist()
        shared = []
        if 'xl/sharedStrings.xml' in names:
            with zf.open('xl/sharedStrings.xml') as f:
                tree = ET.parse(f)
                ns = {'ns': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
                for si in tree.findall('.//ns:si', ns):
                    t_nodes = si.findall('.//ns:t', ns)
                    shared.append(''.join(t.text or '' for t in t_nodes))
        sheet_map = {}
        if 'xl/workbook.xml' in names:
            with zf.open('xl/workbook.xml') as f:
                tree = ET.parse(f)
                ns = {'ns': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
                      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
                for sh in tree.findall('.//ns:sheet', ns):
                    sname = sh.get('name','')
                    rid   = sh.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id','')
                    sheet_map[sname] = rid
        rid_to_path = {}
        rels_path = 'xl/_rels/workbook.xml.rels'
        if rels_path in names:
            with zf.open(rels_path) as f:
                tree = ET.parse(f)
                for rel in tree.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                    rid_to_path[rel.get('Id','')] = 'xl/' + rel.get('Target','').lstrip('/')

        def parse_cell(c, shared):
            t = c.get('t','')
            v_node = c.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
            if v_node is None: return None
            val = v_node.text or ''
            if t == 's':
                try: return shared[int(val)]
                except: return val
            try: return float(val) if '.' in val else int(val)
            except: return val

        for sname in target_sheets:
            if sname not in sheet_map: continue
            rid = sheet_map[sname]
            path = rid_to_path.get(rid)
            if not path or path not in names: continue
            rows_data = []
            with zf.open(path) as f:
                tree = ET.parse(f)
                ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
                for row_el in tree.findall(f'.//{{{ns}}}row'):
                    cells = row_el.findall(f'{{{ns}}}c')
                    if not cells:
                        rows_data.append([])
                        continue
                    import re
                    def col_idx(ref):
                        m = re.match(r'([A-Z]+)', ref or '')
                        if not m: return 0
                        s = m.group(1)
                        r = 0
                        for ch in s: r = r*26 + (ord(ch)-64)
                        return r-1
                    max_col = col_idx(cells[-1].get('r',''))
                    row = [None] * (max_col+1)
                    for c in cells:
                        ci = col_idx(c.get('r',''))
                        row[ci] = parse_cell(c, shared)
                    rows_data.append(row)
            result[sname] = rows_data
    return result


# ─────────────────────────────────────────
# LLC 完成率讀取
# ─────────────────────────────────────────
def _read_llc_xls(service, filename, exclude_rows=None):
    """共用 LLC xls 讀取邏輯。
    B=營業員(col1), C=保有客(col2), D=成功(col3), 資料從row12開始。
    exclude_rows: set of 1-indexed row numbers to skip。
    """
    import xlrd
    from drive_reader import download_file

    q = f"'{LLC_FOLDER_ID}' in parents and name='{filename}' and trashed=false"
    resp = service.files().list(q=q, pageSize=1, orderBy='modifiedTime desc', fields='files(id,name,modifiedTime)').execute()
    files = resp.get('files', [])
    if not files:
        return {'error': f'找不到{filename}'}

    content = download_file(files[0]['id'])
    wb = xlrd.open_workbook(file_contents=content)
    sh = wb.sheet_by_index(0)

    DATA_START = 12
    exclude_rows = exclude_rows or set()
    person_data = {}

    for r_0 in range(DATA_START - 1, sh.nrows):
        r_1 = r_0 + 1
        if r_1 in exclude_rows:
            continue
        name = str(sh.cell_value(r_0, 1)).strip()
        if not name or name in ('合計', '總計', '劉宗鑫'):
            continue
        try:
            hav = int(sh.cell_value(r_0, 2) or 0)
            suc = int(sh.cell_value(r_0, 3) or 0)
        except (ValueError, TypeError):
            continue
        if hav == 0 and suc == 0:
            continue
        person_data[name] = {
            '保有客': hav,
            '成功':   suc,
            '比率':   round(suc / hav * 100, 1) if hav > 0 else 0.0,
        }

    total_hav = sum(v['保有客'] for v in person_data.values())
    total_suc = sum(v['成功']   for v in person_data.values())
    total = {
        '保有客': total_hav,
        '成功':   total_suc,
        '比率':   round(total_suc / total_hav * 100, 1) if total_hav > 0 else 0.0,
    }
    mt = files[0].get('modifiedTime', '')
    try:
        file_date = datetime.fromisoformat(mt.replace('Z', '+00:00')).astimezone(TZ).date().isoformat()
    except Exception:
        file_date = None
    return {'person': person_data, 'total': total, 'file_date': file_date}


def read_llc_guiren(service):
    """歸仁 LLC 完成率，排除劉宗鑫(row15)。"""
    return _read_llc_xls(service, 'LLC_歸仁_完成率.xls', exclude_rows=None)


def read_llc_yongkang(service):
    """永康 LLC 完成率（無排除人員）。"""
    return _read_llc_xls(service, 'LLC_永康_完成率.xls', exclude_rows=None)


# ─────────────────────────────────────────
# 1. 日報表
# ─────────────────────────────────────────
def read_daily(service, month=None):
    now = datetime.now(TZ)
    curr_m = month or now.month
    file_id, title = _latest_daily_file(service)
    if not file_id: return {}
    raw = _download(service, file_id)
    sheets = _parse_sheets(raw, ['115年度', f'{curr_m}月'])
    del raw
    ws = sheets.get('115年度', [])
    # 當月改讀「N月」分頁（col0 姓名、col30 領牌個人月累、col75 訂單個人月累）。
    # 115年度分頁的當月欄常常沒填（10 月就是全 0），只靠它當月會一直不動。
    month_live = {}
    for row in sheets.get(f'{curr_m}月', []):
        if not row: continue
        nm = str(row[0] or '').strip()
        if not nm or nm in month_live: continue
        def gm(i): return int(row[i]) if i<len(row) and isinstance(row[i],(int,float)) else None
        reg, ord_ = gm(30), gm(75)
        if reg is not None or ord_ is not None:
            month_live[nm] = {'ord': ord_ or 0, 'reg': reg or 0}
    ytd={};  curr={}
    DAILY_MAP = {
        '林定緯':'林定緯','林適緯':'林適緯','劉珈微':'劉珈微','陳建道':'陳建道',
        '陳星佑':'陳星佑','蔡明憬':'蔡明憬','張姉瑀':'張姉瑀','歐陽文智':'歐陽文智',
        '一課合計':'歸仁一課','二課合計':'歸仁二課','總月累':'歸仁據點'
    }
    for row in ws:
        if not row: continue
        name = str(row[0] or '').strip()
        if name not in DAILY_MAP: continue
        key = DAILY_MAP[name]
        if key in ytd: continue  # 同名合計列出現第二次（下方空白區塊）不覆蓋
        def g(i): return int(row[i]) if i<len(row) and isinstance(row[i],(int,float)) else 0
        cm_ord_c = 1+(curr_m-1)*2;  cm_reg_c = 2+(curr_m-1)*2
        if name in month_live:
            # 年累 = 115年度 1~(N-1) 月 + 當月分頁即時數字
            prev_ord = sum(g(1+(m-1)*2) for m in range(1, curr_m))
            prev_reg = sum(g(2+(m-1)*2) for m in range(1, curr_m))
            curr[key] = dict(month_live[name])
            ytd[key]  = {'ord': prev_ord+curr[key]['ord'], 'reg': prev_reg+curr[key]['reg']}
        else:
            ytd[key]  = {'ord': g(25), 'reg': g(26)}
            curr[key] = {'ord': g(cm_ord_c), 'reg': g(cm_reg_c)}
    return {'ytd':ytd,'curr':curr,'curr_month':curr_m,'last_updated':title}


# ─────────────────────────────────────────
# 2. 週邊指標
# ─────────────────────────────────────────
def read_kpi(service, curr_month):
    raw = _download(service, KPI_FILE_ID)
    target = ['2026年度', f'2026.{curr_month:02d}月']
    sheets = _parse_xlsx_sheets(raw, target)
    del raw
    sa_data = defaultdict(lambda: defaultdict(lambda:{
        'reg':0,'acc':0,'yi':0,'bing':0,'full':0,'loan':0,
        'rental':0,'no_ins':0,'base':0,'prem':0
    }))
    for sname, rows in sheets.items():
        if sname == '2026年度':
            period = 'YTD'
        else:
            try:
                m = int(sname.replace('2026.','').replace('月',''))
                period = f'M{m}'
            except: continue
        for row in rows:
            if not row or len(row)<7: continue
            sa_abbr  = str(row[1] or '').strip()
            customer = str(row[2] or '').strip()
            acc      = row[3]
            loan_co  = str(row[4] or '').strip()
            ins_type = str(row[6] or '').strip()
            premium  = row[7] if len(row)>7 else None
            if sa_abbr not in SA_MAP: continue
            sa = SA_MAP[sa_abbr]
            if COMPANY in customer: continue
            is_rental = (customer=='租車')
            sa_data[sa][period]['reg'] += 1
            if isinstance(acc,(int,float)): sa_data[sa][period]['acc'] += acc
            if isinstance(premium,(int,float)): sa_data[sa][period]['prem'] += premium
            if is_rental: sa_data[sa][period]['rental']+=1; continue
            sa_data[sa][period]['base'] += 1
            if loan_co=='元大': sa_data[sa][period]['loan'] += 1
            if ins_type=='乙式': sa_data[sa][period]['yi']+=1; sa_data[sa][period]['full']+=1
            elif ins_type=='丙式': sa_data[sa][period]['bing']+=1; sa_data[sa][period]['full']+=1
            elif ins_type=='甲式': sa_data[sa][period]['full']+=1
            else: sa_data[sa][period]['no_ins']+=1

    result = {}
    for sa in SA_ALL:
        yr  = sa_data[sa]['YTD']
        cm  = sa_data[sa][f'M{curr_month}']
        def mk(d):
            reg=d.get('reg',0); base=d.get('base',0)
            acc=d.get('acc',0); full=d.get('full',0); yi=d.get('yi',0); loan=d.get('loan',0)
            return {'reg':reg,'base':base,'acc_t':int(acc),'full':full,'yi':yi,'loan':loan,
                    'acc_per':round(acc/reg) if reg>0 else 0,
                    '全險比':_safe_pct(full,base),'乙式比':_safe_pct(yi,base),
                    '分期比':_safe_pct(loan,base)}
        def merge(a,b):
            return {k: a.get(k,0)+b.get(k,0) for k in ['reg','base','full','yi','loan','acc','prem']}
        result[sa] = {'ytd': mk(merge(yr, cm)), 'curr': mk(cm)}
    return result


# ─────────────────────────────────────────
# 2b. 日報表：當月指標
# ─────────────────────────────────────────
def read_daily_curr_kpi(service, curr_month):
    file_id, _ = _latest_daily_file(service)
    if not file_id: return {}
    raw = _download(service, file_id)
    month_sheet = f'{curr_month}月'
    sheets = _parse_sheets(raw, [month_sheet])
    del raw
    ws = sheets.get(month_sheet, [])
    result = {}
    SA_NAMES = set(['林定緯','林適緯','劉珈微','陳建道','陳星佑','蔡明憬','張姉瑀','歐陽文智'])
    for row in ws:
        if not row or len(row) < 50: continue
        name = str(row[0] or '').strip()
        if name not in SA_NAMES: continue
        def g(i): return int(row[i]) if i < len(row) and isinstance(row[i],(int,float)) else 0
        reg   = g(30)
        yi    = g(36)
        bing  = g(37)
        loan  = g(46)
        acc   = g(161) if len(row)>161 and isinstance(row[161],(int,float)) else 0
        full  = yi + bing
        base  = reg
        result[name] = {
            'reg': reg, 'base': base, 'full': full,
            'yi': yi, 'loan': loan, 'acc_t': int(acc),
            'acc_per': round(acc/reg) if reg > 0 else 0,
            '全險比': _safe_pct(full, base),
            '乙式比': _safe_pct(yi, base),
            '分期比': _safe_pct(loan, base),
        }
    return result


# ─────────────────────────────────────────
# 3. 續保進度表
# ─────────────────────────────────────────
def read_renew(service, curr_month):
    raw = _download(service, RENEW_FILE_ID)
    month_sheet = f'115.{curr_month:02d}月續保'
    target = [month_sheet, '2026續保成績']
    sheets = _parse_xlsx_sheets(raw, target)
    del raw
    SA_RENEW = set(SA_ALL + ['歸仁一課', '歸仁二課', '合計', '劉宗鑫', '歸仁據點'])
    MONTH_ZH  = ['一月','二月','三月','四月','五月','六月',
                 '七月','八月','九月','十月','十一月','十二月']
    curr_data = {}
    for row in sheets.get(month_sheet, []):
        if not row: continue
        sa = str(row[0] or '').strip()
        if sa not in SA_RENEW: continue
        def g(i): return row[i] if i<len(row) and isinstance(row[i],(int,float)) else 0
        curr_data[sa] = {
            '整體':    {'den':g(1), 'num':g(3),  'rate':_safe_pct(g(3), g(1))},
            '首年':    {'den':g(7), 'num':g(9),  'rate':_safe_pct(g(9), g(7))},
            '首年車體': {'den':g(13),'num':g(15), 'rate':_safe_pct(g(15),g(13))},
        }
    ws_yr = sheets.get('2026續保成績', [])
    completed = list(range(1, curr_month))
    month_cols = {}
    for row in ws_yr:
        if not row: continue
        if str(row[0] or '').strip() == '營業員' and not month_cols:
            for j, v in enumerate(row):
                if v is None: continue
                vs = str(v).strip()
                for mi, mn in enumerate(MONTH_ZH, 1):
                    if vs == f'{mn}母數':
                        month_cols[mi] = (j, j+1)
            break
    SECTION_TITLES = {
        '2026整體續保':    '整體',
        '2026首年車體續保': '首年車體',
        '2026首年續保':    '首年',
    }
    current_section = None
    ytd_data = {}
    for row in ws_yr:
        if not row: continue
        sa = str(row[0] or '').strip()
        if not sa: continue
        for title, sec in SECTION_TITLES.items():
            if title in sa:
                current_section = sec
                break
        if current_section is None or sa in SECTION_TITLES or sa == '營業員':
            continue
        if sa not in SA_RENEW: continue
        n = d = 0
        for m in completed:
            if m not in month_cols: continue
            dc, nc = month_cols[m]
            d += int(row[dc]) if dc<len(row) and isinstance(row[dc],(int,float)) else 0
            n += int(row[nc]) if nc<len(row) and isinstance(row[nc],(int,float)) else 0
        if sa not in ytd_data: ytd_data[sa] = {}
        ytd_data[sa][current_section] = {'den':d, 'num':n, 'rate':_safe_pct(n,d)}
    return {'curr': curr_data, 'ytd': ytd_data}


# ─────────────────────────────────────────
# 4. 有望客
# ─────────────────────────────────────────
def read_prospect(service):
    file_id,_ = _latest_file(service, folder_id=DAILY_FOLDER, name_contains='歸仁有望客名單')
    if not file_id: return {}
    raw = _download(service, file_id)
    sheets = _parse_xlsx_sheets(raw, ['750000'])
    del raw
    SUCCESS={'訂單','領牌','交車','退購'}
    EXCL={'來廠','外展'}
    result=defaultdict(lambda:{'walk':0,'walkC':0,'inv':0,'invC':0})
    ws=sheets.get('750000',[])
    for i,row in enumerate(ws):
        if i==0 or not row or len(row)<25: continue
        sa=row[5]; status=row[6]; source=row[14]; media=row[15]
        if not sa or sa not in SA_ALL: continue
        is_ok=status in SUCCESS
        if source=='自然來店':
            result[sa]['walk']+=1
            if is_ok: result[sa]['walkC']+=1
        elif source=='邀約來店' and str(media or '') not in EXCL:
            result[sa]['inv']+=1
            if is_ok: result[sa]['invC']+=1
    return dict(result)


# ─────────────────────────────────────────
# 主入口
# ─────────────────────────────────────────
def get_guiren_kpi(service):
    now=datetime.now(TZ)
    _dn=(_latest_daily_file(service) or (None,""))[1] or ""; _m=re.search(r"\d{3}\s+(\d{1,2})\s", _dn); _fm=int(_m.group(1)) if _m else 0; curr_month=_fm if _fm in (now.month, (now.month-2)%12+1) else now.month  # 以最新歸仁日報表檔名的月份為準（月初讀上月底檔仍算上個月）

    daily        = read_daily(service, curr_month)
    kpi          = read_kpi(service, curr_month)
    daily_curr   = read_daily_curr_kpi(service, curr_month)
    renew        = read_renew(service, curr_month)
    prospect     = read_prospect(service)

    ytd_map  = daily.get('ytd',{})
    curr_map = daily.get('curr',{})

    def _sum_kpi(members, pkey):
        r=b=f=yi=ln=at=0
        for sa in members:
            d=kpi.get(sa,{}).get(pkey,{})
            r+=d.get('reg',0); b+=d.get('base',0); f+=d.get('full',0)
            yi+=d.get('yi',0); ln+=d.get('loan',0); at+=d.get('acc_t',0)
        return {'reg':r,'base':b,'full':f,'yi':yi,'loan':ln,'acc_t':at,
                'acc_per':round(at/r) if r>0 else 0,
                '全險比':_safe_pct(f,b),'乙式比':_safe_pct(yi,b),'分期比':_safe_pct(ln,b)}

    def _sum_pros(members, inc_hsin=False):
        wk=wkc=iv=ivc=0
        for sa in members:
            p=prospect.get(sa,{})
            wk+=p.get('walk',0); wkc+=p.get('walkC',0)
            iv+=p.get('inv',0);  ivc+=p.get('invC',0)
        if inc_hsin: iv+=1
        return {'walk':wk,'walkC':wkc,'inv':iv,'invC':ivc,
                'walk_rate':_safe_pct(wkc,wk),'inv_rate':_safe_pct(ivc,iv)}

    def build(members, key, is_depot=False):
        ytd_reg  = sum(ytd_map.get(sa,{}).get('reg',0) for sa in members)
        curr_reg = sum(curr_map.get(sa,{}).get('reg',0) for sa in members)
        ytd_ord  = sum(ytd_map.get(sa,{}).get('ord',0) for sa in members)
        curr_ord = sum(curr_map.get(sa,{}).get('ord',0) for sa in members)
        kq = _sum_kpi(members,'ytd')
        kq['reg'] = ytd_reg
        r=b=f=yi=ln=at=0
        for sa in members:
            d = daily_curr.get(sa, {})
            r+=d.get('reg',0); b+=d.get('base',0)
            f+=d.get('full',0); yi+=d.get('yi',0)
            ln+=d.get('loan',0); at+=d.get('acc_t',0)
        kc = {'reg':r,'base':b,'full':f,'yi':yi,'loan':ln,'acc_t':at,
              'acc_per':round(at/r) if r>0 else 0,
              '全險比':_safe_pct(f,b),'乙式比':_safe_pct(yi,b),'分期比':_safe_pct(ln,b)}
        pros=_sum_pros(members, inc_hsin=is_depot)
        curr_rkey = '合計'    if is_depot else key
        ytd_rkey  = '歸仁據點' if is_depot else key
        return {
            'ytd':{**kq,'reg':ytd_reg,'ord':ytd_ord,**pros},
            'curr':{**kc,'reg':curr_reg,'ord':curr_ord},
            'renew':{
                'curr':renew.get('curr',{}).get(curr_rkey,{}),
                'ytd': renew.get('ytd',{}).get(ytd_rkey,{})
            }
        }

    entities={}
    entities['歸仁據點']=build(C1_ALL+C2_ALL,'歸仁據點',is_depot=True)
    entities['歸仁一課']=build(C1_ALL,'歸仁一課')
    entities['歸仁二課']=build(C2_ALL,'歸仁二課')
    for sa in SA_DISPLAY:
        entities[sa]=build([sa],sa)

    # LLC 完成率
    try:
        llc = read_llc_guiren(service)
    except Exception as e:
        import traceback
        llc = {'error': str(e), 'trace': traceback.format_exc()[-200:]}

    # 資料新鮮度：各來源檔日期
    sources = {'續保表': _modified_date(service, RENEW_FILE_ID),
               '週邊指標': _modified_date(service, KPI_FILE_ID)}
    try:
        _pn = _latest_prospect_file(service)[1] or ''
        # 檔名「…20260101~1030」或「…0101~1130」都吃：取 ~ 後面的 MMDD 當資料截止日
        _pm = re.search(r'(?:(\d{4}))?\d{4}~(\d{2})(\d{2})', _pn)
        _y = _pm.group(1) if _pm and _pm.group(1) else str(datetime.now(TZ).year)
        sources['有望客'] = f"{_y}-{_pm.group(2)}-{_pm.group(3)}" if _pm else None
    except Exception:
        sources['有望客'] = None

    # 永康 LLC 一併提供（這支每 5 分鐘重算，LLC 早上更新後不用等晚上的永康日報表）
    try:
        llc_yk = read_llc_yongkang(service)
    except Exception as e:
        llc_yk = {'error': str(e)}

    return {
        'sources': sources,
        'llc_yk': llc_yk,
        'meta':{'curr_month':curr_month,'curr_month_name':MONTH_NAMES[curr_month-1],
                'updated_at':now.strftime('%Y-%m-%d %H:%M'),
                'daily_source':daily.get('last_updated','')},
        'entities': entities,
        'llc': llc,
    }
