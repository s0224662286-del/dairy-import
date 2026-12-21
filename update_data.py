# -*- coding: utf-8 -*-
"""
update_data.py -- 乳品進口量資料更新器（每天中午由工作排程器執行）

做的事：
  1. 向農業部農產貿易統計 TradeCcc 重新查詢「鮮乳／保久乳／其他液態乳／冷凍濃縮乳」
     自民國 110 年 1 月起、到最新有資料月份的各國進口量值（逐月）。
  2. 與上一次存下的 data.json 比對；有任何數字變動（新月份或舊月份修正）才更新
     「資料更新時間」，並記一筆更新紀錄。沒變動就只更新「最後檢查時間」。
  3. 輸出 data.json（備份／給程式用）與 data.js（網頁直接載入，雙擊 index.html 即可開）。

查詢失敗時【不會覆蓋】舊資料，只在 data.json 記錄失敗原因與時間。
"""
import os
import sys
import json
import hashlib
import re
import time
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import moa_core as core  # noqa: E402

DATA_JSON = os.path.join(HERE, 'data.json')
DATA_JS = os.path.join(HERE, 'data.js')
LOG = os.path.join(HERE, 'update.log')

START_Y, START_M = 110, 1          # 起查年月（民國）
HISTORY_KEEP = 40

# 品項定義（稅則號列與「乳品進口報表」一致；液態乳 = 鮮乳＋保久乳＋其他液態乳，由網頁端加總）
PRODUCTS = [
    ('milk', '鮮乳', '04011010,04012010,04014010,04015010,04029910'),
    ('uht', '保久乳', '04011020,04012020,04014020,04015020'),
    ('other', '其他液態乳',
     '04029920,04029992,04039029,04039040,04039059,04039090,18069053,18069055,19019025,19019027'),
    ('frozen', '冷凍濃縮乳', '0402919010,0402919020,0402919030,0402919040'),
]
NAME_OVERRIDE = {'AU': '澳洲'}      # 網站寫「澳大利亞」，習慣稱「澳洲」


def log(msg):
    line = '[%s] %s' % (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), msg)
    try:
        with open(LOG, 'a', encoding='utf-8') as f:
            f.write(line + '\n')
    except Exception:
        pass
    try:
        if sys.stdout:
            print(line)
    except Exception:
        pass


def now_str():
    return datetime.now().strftime('%Y-%m-%d %H:%M')


def retry(fn, tries=3, wait=8):
    last = None
    for i in range(tries):
        try:
            return fn()
        except Exception as e:  # 網路或網站暫時錯誤
            last = e
            log('  第 %d 次失敗：%s' % (i + 1, e))
            time.sleep(wait)
    raise last


def find_end_month():
    """由本月往回找，第一個「全部品項合併有進口紀錄」的民國年月。"""
    all_codes = ','.join(c for _, _, c in PRODUCTS)
    n = datetime.now()
    y, m = n.year - 1911, n.month
    for _ in range(5):
        data = retry(lambda: core.TradeCccSession(all_codes, y, m, y, m, 'YM').download_ods())
        if data:
            return y, m
        m -= 1
        if m < 1:
            y, m = y - 1, 12
    raise RuntimeError('往回查了 5 個月都沒有任何進口資料，來源網站可能異常。')


def fetch_product(codes, end_y, end_m):
    """回傳 {ym(int,如11510): {cc: [重量, 價值]}} 與 {cc: 中文名}。"""
    data = retry(lambda: core.TradeCccSession(codes, START_Y, START_M, end_y, end_m, 'YM').download_ods())
    months, names = {}, {}
    if not data:
        return months, names
    periods, countries, _ = core.parse_ods(data)
    for cc, info in countries.items():
        names[cc] = NAME_OVERRIDE.get(cc, info['name'])
        vals = info['vals']
        for i, label in enumerate(periods):
            mm = re.match(r'\s*(\d+)\s*年\s*(\d+)\s*月', label)
            if not mm:                       # 跨年查詢時網站會夾「110年」年度小計欄，略過
                continue
            w, v = vals[2 * i], vals[2 * i + 1]
            if w == 0 and v == 0:
                continue
            ym = int(mm.group(1)) * 100 + int(mm.group(2))
            months.setdefault(ym, {})[cc] = [round(w, 3), round(v, 3)]
    return months, names


def ym_label(ym):
    return '%d年%d月' % (ym // 100, ym % 100)


def diff_summary(old_products, new_products, old_latest, new_latest):
    notes = []
    if old_latest and new_latest > old_latest:
        notes.append('新增 %s 資料' % ym_label(new_latest))
    changed = {}
    for key, name, _ in PRODUCTS:
        o = (old_products.get(key) or {}).get('months', {})
        n = new_products[key]['months']
        for ym in set(o) | set(n):
            if o.get(str(ym)) != n.get(str(ym)) and (not old_latest or ym <= old_latest):
                changed.setdefault(ym, []).append(name)
    for ym in sorted(changed, reverse=True)[:4]:
        notes.append('修正 %s（%s）' % (ym_label(ym), '、'.join(changed[ym])))
    return '；'.join(notes) if notes else '數字有異動'


def load_old():
    try:
        with open(DATA_JSON, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return None


def save(doc):
    for path, text in ((DATA_JSON, json.dumps(doc, ensure_ascii=False, indent=1)),
                       (DATA_JS, 'window.DAIRY_DATA = ' + json.dumps(doc, ensure_ascii=False) + ';\n')):
        tmp = path + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as f:
            f.write(text)
        os.replace(tmp, path)


def main():
    old = load_old()
    checked = now_str()
    log('開始檢查農業部資料')
    try:
        end_y, end_m = find_end_month()
        log('最新有資料月份：%d年%d月' % (end_y, end_m))
        products, names = {}, {}
        for key, name, codes in PRODUCTS:
            log('查詢 %s ...' % name)
            months, nm = fetch_product(codes, end_y, end_m)
            names.update(nm)
            products[key] = {'name': name, 'codes': codes,
                             'months': dict((str(k), months[k]) for k in sorted(months))}
            log('  %d 個月有進口' % len(months))
        if not any(p['months'] for p in products.values()):
            raise RuntimeError('四個品項都查無資料，不覆蓋舊檔。')
    except Exception as e:
        log('失敗：%s' % e)
        doc = old or {'meta': {'history': []}, 'products': {}, 'countries': {}}
        meta = doc.setdefault('meta', {})
        meta['checked_at'] = checked
        meta['last_status'] = 'error'
        meta['last_error'] = str(e)[:300]
        save(doc)
        return 1

    new_hash = hashlib.md5(json.dumps(products, sort_keys=True, ensure_ascii=False)
                           .encode('utf-8')).hexdigest()
    latest_ym = end_y * 100 + end_m
    old_meta = (old or {}).get('meta', {})
    history = list(old_meta.get('history', []))
    changed_at = old_meta.get('data_changed_at')

    if not old or old_meta.get('data_hash') != new_hash:
        note = '首次建立資料' if not old or not old_meta.get('data_hash') else \
            diff_summary(old.get('products', {}), products, old_meta.get('latest_ym'), latest_ym)
        changed_at = checked
        history.insert(0, {'at': checked, 'note': note, 'latest_ym': latest_ym})
        log('資料有更新：%s' % note)
    else:
        log('資料與上次相同，無更新')

    doc = {
        'meta': {
            'source': '農業部農產貿易統計 TradeCcc（agrstat.moa.gov.tw）',
            'checked_at': checked,
            'data_changed_at': changed_at,
            'data_hash': new_hash,
            'first_ym': START_Y * 100 + START_M,
            'latest_ym': latest_ym,
            'last_status': 'ok',
            'last_error': '',
            'history': history[:HISTORY_KEEP],
        },
        'countries': dict(sorted(names.items())),
        'products': products,
    }
    save(doc)
    log('完成')
    return 0


def push_with_gh_token(run):
    """排程（無視窗）環境下 git 的互動式認證不可用，改用 gh 的登入權杖直接帶在這次推送上。"""
    import subprocess, base64
    gh = r'C:\Program Files\GitHub CLI\gh.exe'
    if not os.path.exists(gh):
        gh = 'gh'
    flags = 0x08000000 if os.name == 'nt' else 0   # CREATE_NO_WINDOW
    cfg = os.path.join(os.path.expanduser('~'), '.dairy_gh')   # 專用 gh 登入設定（不放 AppData / OneDrive）
    if os.path.isdir(cfg):
        os.environ['GH_CONFIG_DIR'] = cfg
    subprocess.run([gh, 'api', 'user', '--silent'], capture_output=True, timeout=60, creationflags=flags)  # 順便觸發權杖更新
    p = subprocess.run([gh, 'auth', 'token'], capture_output=True, text=True, timeout=60,
                       creationflags=flags)
    tok = p.stdout.strip()
    if not tok:
        log('gh 取不到權杖：' + (p.stderr or '')[:200])
        return run('push')
    b64 = base64.b64encode(('x-access-token:' + tok).encode()).decode()
    return run('-c', 'credential.helper=', '-c',
               'http.https://github.com/.extraheader=AUTHORIZATION: basic ' + b64, 'push')


def push_to_github():
    """把 data.js / data.json 推到 GitHub（GitHub Pages 會自動重新發布）。失敗只記錄，不影響本機資料。"""
    import subprocess
    def run(*a):
        return subprocess.run(['git'] + list(a), cwd=HERE, capture_output=True, text=True,
                              encoding='utf-8', errors='replace', timeout=120)
    try:
        run('add', 'data.js', 'data.json')
        if run('diff', '--cached', '--quiet').returncode != 0:
            run('commit', '-m', 'update data ' + now_str())
        if not run('rev-list', 'origin/main..HEAD').stdout.strip():
            log('雲端：沒有需要推送的變動')
            return
        r = push_with_gh_token(run)
        log('雲端推送' + ('成功' if r.returncode == 0 else '失敗：' + (r.stderr or '')[-200:]))
    except Exception as e:
        log('雲端推送失敗：%s' % e)


if __name__ == '__main__':
    code = main()
    if '--push' in sys.argv:
        push_to_github()
    sys.exit(code)
