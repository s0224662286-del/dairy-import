# -*- coding: utf-8 -*-
"""
moa_core.py -- 農業部農產貿易統計 TradeCcc 進口量值樞紐表核心模組

流程：
  1. fetch_ods()   驅動 ASP.NET WebForms（ViewState + AJAX postback）取得 ODS
  2. parse_ods()   讀 office:value（完整精度，非畫面上四捨五入的字串）
  3. build_table() 組成「直列＝期間／橫欄＝國家（重量・價值・平均價格）」樞紐表

固定查詢條件：進口、新台幣、量值皆取、國別不限、顯示代碼。
"""
import io
import os
import re
import json
import hashlib
import zipfile
import xml.etree.ElementTree as ET

import requests

URL = 'https://agrstat.moa.gov.tw/moasdweb/inquire/TradeCcc.aspx'
TIMEOUT = 90

NS_TABLE = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'
NS_OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'
NS_TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'

# 使用者可能手打的國家順序 → ISO2（僅用於「該國沒有進口、仍要留欄位」的情況）
NAME2CODE = {
    '澳洲': 'AU', '澳大利亞': 'AU', '紐西蘭': 'NZ', '日本': 'JP', '美國': 'US',
    '德國': 'DE', '法國': 'FR', '荷蘭': 'NL', '比利時': 'BE', '波蘭': 'PL',
    '丹麥': 'DK', '瑞典': 'SE', '義大利': 'IT', '立陶宛': 'LT', '愛爾蘭': 'IE',
    '芬蘭': 'FI', '西班牙': 'ES', '斯洛凡尼亞': 'SI', '斯洛維尼亞': 'SI',
    '印尼': 'ID', '馬來西亞': 'MY', '菲律賓': 'PH', '新加坡': 'SG', '泰國': 'TH',
    '越南': 'VN', '大韓民國': 'KR', '南韓': 'KR', '韓國': 'KR', '英國': 'GB',
    '中國大陸': 'CN', '中國': 'CN', '香港': 'HK', '澳門': 'MO', '加拿大': 'CA',
    '智利': 'CL', '阿根廷': 'AR', '巴西': 'BR', '墨西哥': 'MX', '印度': 'IN',
    '土耳其': 'TR', '瑞士': 'CH', '奧地利': 'AT', '捷克': 'CZ', '匈牙利': 'HU',
    '希臘': 'GR', '葡萄牙': 'PT', '挪威': 'NO', '烏拉圭': 'UY', '南非': 'ZA',
}
CODE2NAME_FALLBACK = {}
for _n, _c in NAME2CODE.items():
    CODE2NAME_FALLBACK.setdefault(_c, _n)

TOTAL_KEY = 'TOTAL'
TOTAL_NAME = '各國家總'


# ---------------------------------------------------------------- 查詢網站

def _hidden_from_html(html, name):
    m = re.search(r'id="%s"[^>]*value="([^"]*)"' % re.escape(name), html)
    return m.group(1) if m else ''


def _hidden_from_delta(text, name):
    m = re.search(r'\|hiddenField\|%s\|([^|]*)\|' % re.escape(name), text)
    return m.group(1) if m else ''


class TradeCccSession(object):
    """重播網站的 postback 序列：搬移報表版面欄位 → 產生報表 → 下載 ODS。"""

    def __init__(self, codes, beg_y, beg_m, end_y, end_m, cycle):
        self.codes = codes
        self.beg_y, self.beg_m = str(beg_y), '%02d' % int(beg_m)
        self.end_y, self.end_m = str(end_y), '%02d' % int(end_m)
        self.cycle = cycle
        self.s = requests.Session()
        # 網站會擋掉 python-requests 的預設 User-Agent（回傳錯誤頁），必須偽裝成瀏覽器
        self.s.headers.update({
            'User-Agent': ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                           '(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36'),
            'Accept-Language': 'zh-TW,zh;q=0.9',
        })
        self.vs = self.vg = self.ev = ''

    def _base_form(self):
        return {
            '__EVENTTARGET': '', '__EVENTARGUMENT': '', '__LASTFOCUS': '',
            'ctl00_ContentPlaceHolder1_uctlCtyCode_tvwCountryCode_ExpandState': 'n' * 23,
            'ctl00_ContentPlaceHolder1_uctlCtyCode_tvwCountryCode_SelectedNode': '',
            'ctl00_ContentPlaceHolder1_uctlCtyCode_tvwCountryCode_PopulateLog': '',
            'ctl00_ContentPlaceHolder1_uctlCccCode_tvwCccCode_ExpandState': 'n' + 'c' * 24,
            'ctl00_ContentPlaceHolder1_uctlCccCode_tvwCccCode_SelectedNode': '',
            'ctl00_ContentPlaceHolder1_uctlCccCode_tvwCccCode_PopulateLog': '',
            'ctl00$ContentPlaceHolder1$ddlBegYear': self.beg_y,
            'ctl00$ContentPlaceHolder1$ddlBegMonth': self.beg_m,
            'ctl00$ContentPlaceHolder1$ddlEndYear': self.end_y,
            'ctl00$ContentPlaceHolder1$ddlEndMonth': self.end_m,
            'ctl00$ContentPlaceHolder1$ddlCycle': self.cycle,
            'ctl00$ContentPlaceHolder1$chkIE_Type$1': 'on',       # 進口
            'ctl00$ContentPlaceHolder1$chkWet': 'on',             # 量
            'ctl00$ContentPlaceHolder1$chkAmt': 'on',             # 值
            'ctl00$ContentPlaceHolder1$rdbGroup': 'rdoCifob_NT',  # 新台幣
            'ctl00$ContentPlaceHolder1$txtCountry': '',           # 全部國家
            'ctl00$ContentPlaceHolder1$txtCccCode': self.codes,
            'ctl00$ContentPlaceHolder1$chkShowCode': 'on',
            'ctl00$ContentPlaceHolder1$uctlCtyCode$hiddenCtyCode': '',
            'ctl00$ContentPlaceHolder1$uctlCccCode$hiddenCccCode': '',
        }

    def _with_tokens(self, form):
        form['__VIEWSTATE'] = self.vs
        form['__VIEWSTATEGENERATOR'] = self.vg
        form['__EVENTVALIDATION'] = self.ev
        return form

    def _async(self, button, extra=None):
        form = self._base_form()
        if extra:
            form.update(extra)
        form['ctl00$ContentPlaceHolder1$ScriptManager1'] = \
            'ctl00$ContentPlaceHolder1$UpdatePanel1|' + button
        form[button] = ''
        form['__ASYNCPOST'] = 'true'
        r = self.s.post(URL, data=self._with_tokens(form),
                        headers={'X-MicrosoftAjax': 'Delta=true'}, timeout=TIMEOUT)
        t = r.text
        for attr, name in (('vs', '__VIEWSTATE'), ('ev', '__EVENTVALIDATION'),
                           ('vg', '__VIEWSTATEGENERATOR')):
            val = _hidden_from_delta(t, name)
            if val:
                setattr(self, attr, val)
        return t

    def download_ods(self):
        """回傳 ODS bytes；查無資料回傳 None。"""
        r = self.s.get(URL, timeout=TIMEOUT)
        html = r.text
        self.vs = _hidden_from_html(html, '__VIEWSTATE')
        self.vg = _hidden_from_html(html, '__VIEWSTATEGENERATOR')
        self.ev = _hidden_from_html(html, '__EVENTVALIDATION')
        if not self.vs:
            raise RuntimeError('無法取得網站 ViewState，來源網站可能改版或暫時無法連線。')

        P = 'ctl00$ContentPlaceHolder1$'
        self._async(P + 'btnAdd_V', {P + 'lstQueryA': 'CCC_CODE'})  # 稅則號列 → 列
        self._async(P + 'btnAdd_V', {P + 'lstQueryA': 'CTY2'})      # 國別   → 列
        self._async(P + 'btnAdd_H', {P + 'lstQueryA': 'YM'})        # 資料期間 → 行
        self._async(P + 'btnQuery')                                  # 產生報表

        form = self._base_form()
        form[P + 'btnOds'] = 'ods'
        r = self.s.post(URL, data=self._with_tokens(form), timeout=TIMEOUT)
        data = r.content
        return data if data[:2] == b'PK' else None


def cache_key(codes, beg_y, beg_m, end_y, end_m, cycle):
    norm = ','.join(sorted(c.strip() for c in codes.split(',') if c.strip()))
    sig = '%s|%s%02d|%s%02d|%s' % (norm, beg_y, int(beg_m), end_y, int(end_m), cycle)
    return hashlib.md5(sig.encode('utf-8')).hexdigest()[:16]


def fetch_ods(codes, beg_y, beg_m, end_y, end_m, cycle, cache_dir=None, refresh=False):
    """取得 ODS bytes（可快取）。查無資料回傳 None。"""
    path = None
    if cache_dir:
        os.makedirs(cache_dir, exist_ok=True)
        path = os.path.join(cache_dir, cache_key(codes, beg_y, beg_m, end_y, end_m, cycle) + '.ods')
        if not refresh and os.path.exists(path) and os.path.getsize(path) > 0:
            with open(path, 'rb') as f:
                return f.read()
        empty = (path[:-4] + '.empty') if path else None
        if not refresh and empty and os.path.exists(empty):
            return None

    data = TradeCccSession(codes, beg_y, beg_m, end_y, end_m, cycle).download_ods()
    if path:
        if data:
            with open(path, 'wb') as f:
                f.write(data)
        else:
            open(path[:-4] + '.empty', 'w').close()
    return data


# ---------------------------------------------------------------- 解析 ODS

def _expand_row(row):
    """把一列展開成儲存格串列，處理 number-columns-repeated。"""
    out = []
    for cell in list(row):
        tag = cell.tag
        if tag not in ('{%s}table-cell' % NS_TABLE, '{%s}covered-table-cell' % NS_TABLE):
            continue
        rep = cell.get('{%s}number-columns-repeated' % NS_TABLE)
        rep = int(rep) if rep and rep.isdigit() else 1
        if rep > 50:
            rep = 1
        raw = cell.get('{%s}value' % NS_OFFICE)
        val = float(raw) if raw not in (None, '') else 0.0
        has = raw not in (None, '')
        txt = ' '.join(''.join(p.itertext()).strip()
                       for p in cell.iter('{%s}p' % NS_TEXT)).strip()
        for _ in range(rep):
            out.append((txt, val, has))
    return out


def parse_ods(data):
    """回傳 (periods, countries, ccc_codes_seen)。

    countries: {ISO2: {'name': 中文名, 'vals': [w1, v1, w2, v2, ...]}}（依原始順序）
    """
    z = zipfile.ZipFile(io.BytesIO(data))
    root = ET.fromstring(z.read('content.xml'))
    rows = list(root.iter('{%s}table-row' % NS_TABLE))

    periods = []
    for row in rows:
        exp = _expand_row(row)
        if len(exp) < 3:
            continue
        hits = [c[0] for c in exp[2:] if re.search(r'\d+\s*年', c[0])]
        if hits:
            periods = hits
            break
    if not periods:
        raise RuntimeError('ODS 內找不到期間欄位標題，網站版面可能已變更。')
    P = len(periods)

    countries = {}
    order = []
    codes_seen = []
    for row in rows:
        exp = _expand_row(row)
        if len(exp) < 2 + 2 * P:
            continue
        m0 = re.match(r'\s*(\d{6,12})', exp[0][0])
        if m0 and m0.group(1) not in codes_seen:
            codes_seen.append(m0.group(1))
        c1 = exp[1][0]
        if not re.match(r'^[A-Z]{2}\s', c1):
            continue
        cc, name = c1[:2], c1[2:].strip()
        if cc not in countries:
            countries[cc] = {'name': name, 'vals': [0.0] * (2 * P)}
            order.append(cc)
        arr = countries[cc]['vals']
        for k in range(2 * P):
            txt, val, has = exp[2 + k]
            if has:
                arr[k] += val
    ordered = dict((cc, countries[cc]) for cc in order)
    return periods, ordered, codes_seen


# ---------------------------------------------------------------- 組表

def _avg(v, w):
    return None if round(w, 3) <= 0 else v / w


def resolve_order(countries, wanted=None, include_total=True):
    """決定欄位順序，並回傳使用者指定的顯示名稱。

    wanted 可為中文名或 ISO2 的清單；未指定則依總重量遞減排序。
    使用者若以中文名指定（如「澳洲」），表頭就用該名稱，而非網站原始名（澳大利亞）。
    回傳 (cols, labels)。
    """
    cols = []
    labels = {}
    if include_total:
        cols.append(TOTAL_KEY)
    if wanted:
        for raw in wanted:
            t = raw.strip()
            if not t:
                continue
            if t in ('總計', '合計', '各國家總', '各國總計', 'TOTAL'):
                if TOTAL_KEY not in cols:
                    cols.append(TOTAL_KEY)
                continue
            if re.match(r'^[A-Za-z]{2}$', t):
                cc = t.upper()
            else:
                cc = NAME2CODE.get(t)
                if not cc:
                    for k, v in countries.items():
                        if v['name'] == t:
                            cc = k
                            break
                if cc:
                    labels[cc] = t
            if cc and cc not in cols:
                cols.append(cc)
        for cc in countries:  # 使用者沒列到、但確實有進口的國家補在後面
            if cc not in cols:
                cols.append(cc)
    else:
        ranked = sorted(countries.items(),
                        key=lambda kv: -sum(kv[1]['vals'][0::2]))
        cols.extend(cc for cc, _ in ranked)
    return cols, labels


def build_table(periods, countries, cols, labels=None):
    """回傳可直接餵給前端 / CSV / Excel 的表格結構。"""
    P = len(periods)
    data = {}
    for cc in cols:
        if cc == TOTAL_KEY:
            continue
        data[cc] = countries.get(cc, {'vals': [0.0] * (2 * P)})['vals']
    if TOTAL_KEY in cols:
        tot = [0.0] * (2 * P)
        for v in countries.values():          # 各國家總＝來源全部國家加總
            for k in range(2 * P):
                tot[k] += v['vals'][k]
        data[TOTAL_KEY] = tot

    labels = labels or {}

    def name_of(cc):
        if cc == TOTAL_KEY:
            return TOTAL_NAME
        if cc in labels:
            return labels[cc]
        if cc in countries:
            return countries[cc]['name']
        return CODE2NAME_FALLBACK.get(cc, cc)

    columns = [{'code': cc, 'name': name_of(cc)} for cc in cols]
    rows = []
    for m in range(P):
        cells = []
        for cc in cols:
            w, v = data[cc][2 * m], data[cc][2 * m + 1]
            cells.append([w, v, _avg(v, w)])
        rows.append({'label': periods[m], 'cells': cells})

    total_cells = []
    for cc in cols:
        w = sum(data[cc][0::2])
        v = sum(data[cc][1::2])
        total_cells.append([w, v, _avg(v, w)])
    rows.append({'label': '合計', 'cells': total_cells, 'is_total': True})

    zero = [c['name'] for c, cc in zip(columns, cols)
            if cc != TOTAL_KEY and sum(data[cc][0::2]) <= 0]
    return {'periods': periods, 'columns': columns, 'rows': rows, 'zero_countries': zero}


# ---------------------------------------------------------------- 匯出

HDR = ['重量(公噸)', '價值(千元)', '平均價格(千元/公噸)']


def _f1(x):
    return '%.1f' % round(x, 1)


def _cell_text(c):
    return [_f1(c[0]), _f1(c[1]), ('-' if c[2] is None else _f1(c[2]))]


def preamble(product, codes, period_label):
    return [
        ['%s 各國進口量值表（直列＝期間／橫欄＝國家：重量・價值・平均價格）' % product],
        ['資料來源', '農業部農產貿易統計 TradeCcc'],
        ['查詢條件', '進出口別＝進口；幣別＝新台幣；期間＝%s' % period_label],
        ['品項定義', '%s＝稅則號列 %s 彙整' % (product, '+'.join(
            c.strip() for c in codes.split(',') if c.strip()))],
        ['單位', '重量＝公噸；價值＝千元新台幣；平均價格＝價值÷重量（千元/公噸）；計算採完整精度、顯示至一位小數'],
        [],
    ]


def table_matrix(table, with_preamble=None):
    """把表格轉成二維字串陣列（含兩列表頭）。"""
    out = list(with_preamble) if with_preamble else []
    h1 = ['期間']
    h2 = ['']
    for col in table['columns']:
        h1 += [col['name'], '', '']
        h2 += HDR
    out.append(h1)
    out.append(h2)
    for row in table['rows']:
        line = [row['label']]
        for c in row['cells']:
            line += _cell_text(c)
        out.append(line)
    return out


def to_csv_bytes(matrix):
    import csv as _csv
    buf = io.StringIO(newline='')
    w = _csv.writer(buf, lineterminator='\r\n')
    for line in matrix:
        w.writerow(line)
    return b'\xef\xbb\xbf' + buf.getvalue().encode('utf-8')  # 加 BOM，Excel 才不亂碼


def to_xlsx_bytes(sheets):
    """sheets: [(sheet_name, matrix), ...] → 單一 xlsx 位元組。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style='thin', color='D0D0D0')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for name, matrix in sheets:
        ws = wb.create_sheet(title=name[:31])
        for line in matrix:
            ws.append(line if line else [''])
        # 找兩列表頭（含 "(公噸)" 的那列是第二列表頭）
        hdr2 = None
        for i, line in enumerate(matrix, start=1):
            if any('(公噸)' in str(c) for c in line):
                hdr2 = i
                break
        ncol = max(len(l) for l in matrix if l)
        for r in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ncol):
            for c in r:
                c.font = Font(name='Microsoft JhengHei', size=10)
        if hdr2:
            hdr1 = hdr2 - 1
            for col in range(2, ncol + 1, 3):
                ws.merge_cells(start_row=hdr1, start_column=col,
                               end_row=hdr1, end_column=min(col + 2, ncol))
            for r in (hdr1, hdr2):
                for c in ws[r]:
                    c.font = Font(name='Microsoft JhengHei', size=10, bold=True)
                    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    c.fill = PatternFill('solid', fgColor='EEF3F8')
                    c.border = border
            for row in ws.iter_rows(min_row=hdr2 + 1, max_row=ws.max_row, max_col=ncol):
                for c in row:
                    c.border = border
                    if c.column > 1:
                        try:
                            c.value = float(c.value)
                            c.number_format = '#,##0.0'
                        except (TypeError, ValueError):
                            pass
                        c.alignment = Alignment(horizontal='right')
            last = ws.max_row
            for c in ws[last]:
                c.font = Font(name='Microsoft JhengHei', size=10, bold=True)
            ws.freeze_panes = ws.cell(row=hdr2 + 1, column=2)
        ws.column_dimensions['A'].width = 14
        for i in range(2, ncol + 1):
            ws.column_dimensions[get_column_letter(i)].width = 13
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- 一次完成

def run_query(product, codes, beg_y, beg_m, end_y, end_m, cycle,
              order=None, include_total=True, cache_dir=None, refresh=False):
    """查詢並回傳完整結果 dict（查無資料時 has_data=False）。"""
    data = fetch_ods(codes, beg_y, beg_m, end_y, end_m, cycle, cache_dir, refresh)
    period_label = '%s年%s月～%s年%s月' % (beg_y, int(beg_m), end_y, int(end_m))
    if not data:
        return {'product': product, 'codes': codes, 'has_data': False,
                'period_label': period_label,
                'message': '此期間、此稅則號列查無進口紀錄。'}
    periods, countries, codes_seen = parse_ods(data)
    cols, labels = resolve_order(countries, order, include_total)
    table = build_table(periods, countries, cols, labels)
    req = [c.strip() for c in codes.split(',') if c.strip()]
    table.update({
        'product': product,
        'codes': codes,
        'has_data': True,
        'period_label': period_label,
        'codes_with_data': [c for c in req if any(s.startswith(c) or c.startswith(s)
                                                  for s in codes_seen)],
        'codes_no_data': [c for c in req if not any(s.startswith(c) or c.startswith(s)
                                                    for s in codes_seen)],
    })
    return table
