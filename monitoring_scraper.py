#!/usr/bin/env python3
"""
EGC 自主的取組・競争状態モニタリング報告
地域別市場シェアグラフ 半自動抽出スクリプト（Claude Vision API使用）

【使い方】
  # 1. 処理状況確認
  python monitoring_scraper.py --status

  # 2. 全回分を処理（Claude APIキー必要）
  python monitoring_scraper.py --run

  # 3. 特定モニタリング回次のみ処理
  python monitoring_scraper.py --run --mon 9

  # 4. 処理済みデータからHTMLを再生成
  python monitoring_scraper.py --html

【必要環境】
  pip install pdfplumber pdf2image pillow
  apt install poppler-utils   (Linux)
  brew install poppler        (macOS)

【APIキー設定】
  export ANTHROPIC_API_KEY=sk-ant-xxxx
"""

import json, os, sys, re, time, base64, subprocess, tempfile, glob
import urllib.request, urllib.error
from pathlib import Path
from datetime import datetime

# ─── 設定 ─────────────────────────────────────────
SCRIPT_DIR = Path(__file__).parent
PDF_DIR    = SCRIPT_DIR / 'pdfs'
IMG_DIR    = SCRIPT_DIR / 'images'
DATA_FILE  = SCRIPT_DIR / 'monitoring_data.json'
HTML_FILE  = SCRIPT_DIR / 'monitoring_dashboard.html'

PDF_DIR.mkdir(exist_ok=True)
IMG_DIR.mkdir(exist_ok=True)

API_KEY = os.environ.get('ANTHROPIC_API_KEY', '')
API_URL = 'https://api.anthropic.com/v1/messages'
MODEL   = 'claude-sonnet-4-20250514'

BASE_URL = 'https://www.egc.meti.go.jp'
HTTP_HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
    'Accept': 'text/html,*/*',
    'Accept-Language': 'ja,en;q=0.9',
}

# ─── 定数 ─────────────────────────────────────────
AREAS = ['北海道','東北','東京','中部','北陸','関西','中国','四国','九州','沖縄','合計']
CATS  = ['self_minashi','self_related','other_minashi','other_related','shin_denryoku']
CAT_LABELS = {
    'self_minashi':  '自エリアみなし小売',
    'self_related':  '自エリアみなし関連会社(≥20%)',
    'other_minashi': '他エリアみなし小売',
    'other_related': '他エリアみなし関連会社(≥20%)',
    'shin_denryoku': '新電力',
}
CAT_COLORS = {
    'self_minashi':  '#3a78c9',
    'self_related':  '#6bb8d8',
    'other_minashi': '#7aaa3a',
    'other_related': '#c8d840',
    'shin_denryoku': '#7e57c2',
}

# ─── 全45回 PDF URL対応表 ──────────────────────────
# (モニタリング回次, 会合回次, 資料番号, 期間ラベル, URL種別)
# URL種別: 'old'=emsc_system, 'new'=emsc_systemsurveillance
# 第1〜8回はグラフ掲載なし（第9回から対象）
# 会合回次・資料番号は公開情報と既知URLから推定。
# --run 実行時に404の場合はスキップ→手動確認を促す。
REPORT_LIST = [
    # 第9〜45回（グラフ掲載あり）
    # 制度設計・監視専門会合（新, 2024年7月〜）
    (45, 16,  6, 'R7.7-9  (2025年7〜9月)',    'new'),
    (44, 13,  7, 'R7.4-6  (2025年4〜6月)',    'new'),
    (43, 10, 10, 'R7.1-3  (2025年1〜3月)',    'new'),
    (42,  7,  8, 'R6.10-12(2024年10〜12月)',  'new'),
    (41,  4,  7, 'R6.7-9  (2024年7〜9月)',    'new'),
    (40,  1,  7, 'R6.4-6  (2024年4〜6月)',    'new'),
    # 制度設計専門会合（旧, 〜2024年6月）
    (39, 98,  8, 'R6.1-3  (2024年1〜3月)',    'old'),
    (38, 95,  9, 'R5.10-12(2023年10〜12月)',  'old'),
    (37, 92,  6, 'R5.7-9  (2023年7〜9月)',    'old'),
    (36, 89, 11, 'R5.4-6  (2023年4〜6月)',    'old'),
    (35, 86, 11, 'R5.1-3  (2023年1〜3月)',    'old'),
    (34, 83,  9, 'R4.10-12(2022年10〜12月)',  'old'),
    (33, 80,  7, 'R4.7-9  (2022年7〜9月)',    'old'),
    (32, 77,  7, 'R4.4-6  (2022年4〜6月)',    'old'),
    (31, 74,  4, 'R4.1-3  (2022年1〜3月)',    'old'),
    (30, 71,  5, 'R3.10-12(2021年10〜12月)',  'old'),
    (29, 68,  5, 'R3.7-9  (2021年7〜9月)',    'old'),
    (28, 65,  5, 'R3.4-6  (2021年4〜6月)',    'old'),
    (27, 62,  5, 'R3.1-3  (2021年1〜3月)',    'old'),
    (26, 59,  5, 'R2.10-12(2020年10〜12月)',  'old'),
    (25, 56,  5, 'R2.7-9  (2020年7〜9月)',    'old'),
    (24, 53,  5, 'R2.4-6  (2020年4〜6月)',    'old'),
    (23, 50,  5, 'R2.1-3  (2020年1〜3月)',    'old'),
    (22, 47,  5, 'R1.10-12(2019年10〜12月)',  'old'),
    (21, 44,  5, 'R1.7-9  (2019年7〜9月)',    'old'),
    (20, 41,  5, 'R1.4-6  (2019年4〜6月)',    'old'),
    (19, 38,  5, 'H31.1-3 (2019年1〜3月)',    'old'),
    (18, 35,  5, 'H30.10-12(2018年10〜12月)', 'old'),
    (17, 32,  5, 'H30.7-9 (2018年7〜9月)',    'old'),
    (16, 29,  5, 'H30.4-6 (2018年4〜6月)',    'old'),
    (15, 26,  5, 'H30.1-3 (2018年1〜3月)',    'old'),
    (14, 23,  5, 'H29.10-12(2017年10〜12月)', 'old'),
    (13, 20,  5, 'H29.7-9 (2017年7〜9月)',    'old'),
    (12, 17,  5, 'H29.4-6 (2017年4〜6月)',    'old'),
    (11, 14,  5, 'H29.1-3 (2017年1〜3月)',    'old'),
    (10, 11,  5, 'H28.10-12(2016年10〜12月)', 'old'),
    ( 9,  8,  5, 'H28.7-9 (2016年7〜9月)',    'old'),
]

def make_url(conf: int, doc: int, utype: str) -> str:
    base = 'emsc_systemsurveillance' if utype == 'new' else 'emsc_system'
    return f"{BASE_URL}/activity/{base}/pdf/{conf:03d}_{doc:02d}_00.pdf"

def get_info(mon: int) -> dict | None:
    for row in REPORT_LIST:
        if row[0] == mon:
            mon_n, conf, doc, period, utype = row
            return {
                'mon_num':  mon_n,
                'conf_num': conf,
                'doc_num':  doc,
                'period':   period,
                'url_type': utype,
                'url':      make_url(conf, doc, utype),
                'fname':    f"{conf:03d}_{doc:02d}_00.pdf",
            }
    return None

# ─── データ管理 ────────────────────────────────────
def load_data() -> dict:
    if DATA_FILE.exists():
        with open(DATA_FILE, encoding='utf-8') as f:
            return json.load(f)
    return {'entries': {}, 'meta': {'updated': '', 'count': 0}}

def save_data(data: dict):
    data['meta']['updated'] = datetime.now().strftime('%Y-%m-%d %H:%M')
    data['meta']['count']   = len(data['entries'])
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"    → 保存完了 ({data['meta']['count']}件蓄積)")

# ─── HTTP ─────────────────────────────────────────
def http_get(url: str, binary=False, timeout=120):
    req = urllib.request.Request(url, headers=HTTP_HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        raw = r.read()
    return raw if binary else raw.decode('utf-8', errors='replace')

# ─── PDF → 画像 ────────────────────────────────────
def pdf_page_to_png(pdf_bytes: bytes, page_num: int, dpi=200) -> bytes:
    with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
        f.write(pdf_bytes); tmp_pdf = f.name
    prefix = tmp_pdf.replace('.pdf', '_p')
    try:
        r = subprocess.run(
            ['pdftoppm', '-r', str(dpi), '-f', str(page_num), '-l', str(page_num),
             '-png', tmp_pdf, prefix],
            capture_output=True)
        if r.returncode != 0:
            raise RuntimeError(f"pdftoppm: {r.stderr.decode()}")
        imgs = sorted(glob.glob(prefix + '*.png'))
        if not imgs:
            raise FileNotFoundError('pdftoppm: 出力なし')
        return Path(imgs[0]).read_bytes()
    finally:
        for p in [tmp_pdf] + glob.glob(prefix + '*.png'):
            try: os.unlink(p)
            except: pass

# ─── ページ特定 ────────────────────────────────────
def find_target_page(pdf_bytes: bytes) -> int | None:
    try:
        import pdfplumber, io
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            best_score, best_page = 0, None
            for i, page in enumerate(pdf.pages, 1):
                text = page.extract_text() or ''
                score = 0
                if '地域別' in text:             score += 3
                if '市場シェア' in text:         score += 3
                if '自エリア' in text:           score += 3
                if '旧供給区域' in text:         score += 4
                if 'みなし小売電気事業者' in text: score += 2
                if '北海道' in text and '東京' in text: score += 2
                if score > best_score:
                    best_score, best_page = score, i
            return best_page if best_score >= 4 else None
    except Exception as e:
        print(f"    pdfplumber: {e}")
        return None

# ─── Claude Vision ─────────────────────────────────
EXTRACTION_PROMPT = """\
この画像は日本の電力市場「地域別の市場シェア」を示す積み上げ棒グラフです。

横軸: 北海道、東北、東京、中部、北陸、関西、中国、四国、九州、沖縄、合計

各棒グラフは以下5カテゴリの積み上げ（凡例を参照）:
1. 自エリアのみなし小売電気事業者 → キー: self_minashi
2. 自エリアのみなし関連会社（出資比率20%以上）→ キー: self_related
3. 他エリアのみなし小売電気事業者 → キー: other_minashi
4. 他エリアのみなし関連会社（出資比率20%以上）→ キー: other_related
5. 新電力（※1、※2を除く）→ キー: shin_denryoku

グラフタイトルから対象期間を読み取ってください。
グラフに数値ラベルが付いている場合はそれを最優先で使用してください。

以下のJSON形式のみで回答（説明文不要）:

{
  "period": "期間文字列（例: 2025年9月）",
  "data": {
    "北海道": {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "東北":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "東京":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "中部":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "北陸":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "関西":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "中国":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "四国":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "九州":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "沖縄":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値},
    "合計":   {"self_minashi": 数値, "self_related": 数値, "other_minashi": 数値, "other_related": 数値, "shin_denryoku": 数値}
  }
}

注意:
- 数値はパーセント（小数点1桁）。読み取れない項目はnull。
- JSONのみ返答。
"""

def call_claude_vision(img_bytes: bytes) -> dict:
    payload = json.dumps({
        'model': MODEL,
        'max_tokens': 2000,
        'messages': [{
            'role': 'user',
            'content': [
                {'type': 'image',
                 'source': {'type': 'base64', 'media_type': 'image/png',
                            'data': base64.b64encode(img_bytes).decode()}},
                {'type': 'text', 'text': EXTRACTION_PROMPT},
            ]
        }]
    }).encode()

    req = urllib.request.Request(API_URL, data=payload, method='POST', headers={
        'Content-Type': 'application/json',
        'x-api-key': API_KEY,
        'anthropic-version': '2023-06-01',
    })
    with urllib.request.urlopen(req, timeout=90) as r:
        resp = json.loads(r.read())

    raw = resp['content'][0]['text'].strip()
    raw = re.sub(r'^```json\s*', '', raw)
    raw = re.sub(r'\s*```\s*$', '', raw)
    return json.loads(raw)

# ─── 1件処理 ──────────────────────────────────────
def process_one(info: dict, data: dict, force=False) -> bool:
    mon = info['mon_num']
    key = str(mon)
    if key in data['entries'] and not force:
        print(f"  スキップ（済）: 第{mon:2d}回")
        return False

    print(f"\n{'─'*55}")
    print(f"  第{mon:2d}回: {info['period']}")
    print(f"  {info['url']}")

    # ── PDF ──
    pdf_path = PDF_DIR / info['fname']
    if pdf_path.exists():
        print(f"  PDF: キャッシュ ({pdf_path.stat().st_size//1024}KB)")
        pdf_bytes = pdf_path.read_bytes()
    else:
        print(f"  PDF: ダウンロード中...", end=' ', flush=True)
        try:
            pdf_bytes = http_get(info['url'], binary=True)
        except urllib.error.HTTPError as e:
            if e.code == 404:
                print(f"\n    404 Not Found。資料番号が異なる可能性あり。")
                print(f"    monitoring.htmlで正しいURLを確認し --url オプションで指定してください")
                return False
            raise
        pdf_path.write_bytes(pdf_bytes)
        print(f"{len(pdf_bytes)//1024}KB 完了")

    # ── ページ特定 ──
    print(f"  ページ特定中...", end=' ', flush=True)
    page_num = find_target_page(pdf_bytes)
    if page_num:
        print(f"→ ページ {page_num}")
    else:
        print(f"→ 自動特定失敗")
        s = input(f"  ページ番号を入力（0=スキップ）: ").strip()
        page_num = int(s) if s.isdigit() else 0
        if page_num == 0:
            return False

    # ── 画像化 ──
    print(f"  画像化 (p.{page_num}, DPI=200)...", end=' ', flush=True)
    try:
        img_bytes = pdf_page_to_png(pdf_bytes, page_num, dpi=200)
        img_path = IMG_DIR / f"mon{mon:02d}_conf{info['conf_num']:03d}_p{page_num}.png"
        img_path.write_bytes(img_bytes)
        print(f"{len(img_bytes)//1024}KB → {img_path.name}")
    except Exception as e:
        print(f"\n  ✗ 画像化失敗: {e}")
        return False

    # ── Claude Vision ──
    print(f"  Claude Vision 抽出中...", end=' ', flush=True)
    try:
        result = call_claude_vision(img_bytes)
        print(f"完了")
    except json.JSONDecodeError as e:
        print(f"\n  ✗ JSON解析失敗: {e}")
        return False
    except Exception as e:
        print(f"\n  ✗ API失敗: {e}")
        return False

    # サマリ
    period_det = result.get('period', info['period'])
    print(f"  検出期間: {period_det}")
    for area in ['東京','関西','合計']:
        v = result.get('data', {}).get(area, {}).get('shin_denryoku')
        print(f"    {area} 新電力: {v}%")

    # ── 保存 ──
    data['entries'][key] = {
        'mon_num':         mon,
        'conf_num':        info['conf_num'],
        'period_label':    info['period'],
        'period_detected': period_det,
        'page_num':        page_num,
        'data':            result.get('data', {}),
    }
    save_data(data)
    return True

# ─── ステータス ────────────────────────────────────
def show_status():
    data = load_data()
    done = set(data['entries'].keys())
    print(f"\n処理状況: {len(done)}/{len(REPORT_LIST)}件\n")
    print(f"{'回':>4}  {'期間':32}  状態")
    print('─' * 55)
    for mon, conf, doc, period, utype in sorted(REPORT_LIST, key=lambda x: x[0]):
        status = '✓' if str(mon) in done else '─'
        detected = data['entries'].get(str(mon), {}).get('period_detected', '')
        det_str  = f"  [{detected}]" if detected and detected != period else ''
        print(f"  {mon:2d}回  {period:32}  {status}{det_str}")

# ─── HTML 生成 ─────────────────────────────────────
_HTML_TEMPLATE = r'''<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>EGC 地域別市場シェア推移</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600&family=Noto+Sans+JP:wght@400;500;700&display=swap" rel="stylesheet">
<style>
:root{
  --bg:#0b1623;--bg2:#0e1f32;--card:#102035;--bdr:#1a3355;
  --tx:#ccd8e8;--sub:#4e6e92;--acc:#4fc3f7;
  --mono:'JetBrains Mono',monospace;
  --c0:#3a78c9;--c1:#6bb8d8;--c2:#7aaa3a;--c3:#c8d840;--c4:#7e57c2;
}
*{box-sizing:border-box;margin:0;padding:0}
body{background:var(--bg);color:var(--tx);font-family:'Noto Sans JP',sans-serif;font-size:13px}
.hdr{background:var(--bg2);border-bottom:1px solid var(--bdr);padding:12px 24px;
      display:flex;align-items:baseline;gap:14px;flex-wrap:wrap}
.hdr h1{font-size:16px;font-weight:700;color:var(--acc)}
.hdr .sub{font-size:11px;color:var(--sub)}
.nav{display:flex;gap:6px;padding:10px 24px;background:var(--bg2);
      border-bottom:1px solid var(--bdr);flex-wrap:wrap}
.nb{background:none;border:1px solid var(--bdr);color:var(--sub);padding:5px 16px;
     border-radius:4px;cursor:pointer;font-size:12px;font-family:inherit;transition:.15s}
.nb:hover{border-color:var(--acc);color:var(--acc)}
.nb.active{background:var(--acc);color:#000;border-color:var(--acc);font-weight:700}
.main{padding:16px 24px}
.page{display:none}.page.active{display:block}
.card{background:var(--card);border:1px solid var(--bdr);border-radius:8px;
       padding:14px;margin-bottom:14px}
.card-hd{font-size:12px;color:var(--sub);margin-bottom:10px;
          display:flex;align-items:center;gap:12px;flex-wrap:wrap}
.ct{font-size:14px;color:var(--tx);font-weight:600}
.g2{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:14px}
@media(max-width:800px){.g2{grid-template-columns:1fr}}
.legend{display:flex;gap:10px;flex-wrap:wrap}
.li{display:flex;align-items:center;gap:5px;font-size:11px;color:var(--sub)}
.ld{width:10px;height:10px;border-radius:2px;flex-shrink:0}
select{background:var(--bg2);color:var(--tx);border:1px solid var(--bdr);
        padding:4px 10px;border-radius:4px;font-size:12px;font-family:inherit}
.note{font-size:10px;color:var(--sub);margin-top:6px}
.tw{overflow-x:auto;margin-top:4px}
table{width:100%;border-collapse:collapse;font-size:12px}
th,td{padding:5px 10px;text-align:right;border-bottom:1px solid var(--bdr)}
th{color:var(--sub);font-weight:500;background:var(--bg2)}
td:first-child,th:first-child{text-align:left}
tr:hover td{background:rgba(79,195,247,.04)}
.mono{font-family:var(--mono)}
</style>
</head>
<body>
<div class="hdr">
  <h1>EGC 地域別市場シェア推移</h1>
  <span class="sub">自主的取組・競争状態モニタリング報告（第9〜45回）| Claude Vision による自動抽出 | __COUNT__期分</span>
</div>
<div class="nav">
  <button class="nb active" onclick="show('trend',this)">推移グラフ</button>
  <button class="nb" onclick="show('area',this)">エリア別積み上げ</button>
  <button class="nb" onclick="show('snap',this)">期別スナップショット</button>
  <button class="nb" onclick="show('tbl',this)">データテーブル</button>
</div>
<div class="main">

<!-- ══ 推移 ══ -->
<div class="page active" id="trend">
  <div class="card">
    <div class="card-hd">
      <span class="ct">新電力シェア推移（エリア別）</span>
      <div class="legend" id="leg-shin"></div>
    </div>
    <svg id="svg-shin" width="100%" viewBox="0 0 960 300" preserveAspectRatio="xMidYMid meet"></svg>
    <p class="note">※ 新電力（※1・※2除く）の販売電力量シェア推移</p>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd">
        <span class="ct">他エリアみなし小売（旧供給区域外への供給）</span>
      </div>
      <svg id="svg-other" width="100%" viewBox="0 0 460 240" preserveAspectRatio="xMidYMid meet"></svg>
      <p class="note">※ 主要エリアのみ表示（東京・関西・東北・中部・九州・合計）</p>
    </div>
    <div class="card">
      <div class="card-hd">
        <span class="ct">他エリアみなし関連会社（旧供給区域外）</span>
      </div>
      <svg id="svg-otherr" width="100%" viewBox="0 0 460 240" preserveAspectRatio="xMidYMid meet"></svg>
    </div>
  </div>
  <div class="card">
    <div class="card-hd">
      <span class="ct">全カテゴリ推移（合計エリア）</span>
      <div class="legend">
        <div class="li"><div class="ld" style="background:var(--c0)"></div>自エリアみなし</div>
        <div class="li"><div class="ld" style="background:var(--c1)"></div>自エリアみなし関連</div>
        <div class="li"><div class="ld" style="background:var(--c2)"></div>他エリアみなし</div>
        <div class="li"><div class="ld" style="background:var(--c3)"></div>他エリアみなし関連</div>
        <div class="li"><div class="ld" style="background:var(--c4)"></div>新電力</div>
      </div>
    </div>
    <svg id="svg-all" width="100%" viewBox="0 0 960 280" preserveAspectRatio="xMidYMid meet"></svg>
    <p class="note">※ 全国合計エリアの全5カテゴリ推移</p>
  </div>
</div>

<!-- ══ エリア積み上げ ══ -->
<div class="page" id="area">
  <div class="card">
    <div class="card-hd">
      <span class="ct">エリア別 全カテゴリ積み上げ推移</span>
      <select id="area-sel" onchange="renderArea()">
        <option value="合計">合計（全国）</option>
        <option value="北海道">北海道</option><option value="東北">東北</option>
        <option value="東京">東京</option><option value="中部">中部</option>
        <option value="北陸">北陸</option><option value="関西">関西</option>
        <option value="中国">中国</option><option value="四国">四国</option>
        <option value="九州">九州</option><option value="沖縄">沖縄</option>
      </select>
      <div class="legend">
        <div class="li"><div class="ld" style="background:var(--c0)"></div>自エリアみなし</div>
        <div class="li"><div class="ld" style="background:var(--c1)"></div>自エリアみなし関連</div>
        <div class="li"><div class="ld" style="background:var(--c2)"></div>他エリアみなし</div>
        <div class="li"><div class="ld" style="background:var(--c3)"></div>他エリアみなし関連</div>
        <div class="li"><div class="ld" style="background:var(--c4)"></div>新電力</div>
      </div>
    </div>
    <svg id="svg-area" width="100%" viewBox="0 0 960 320" preserveAspectRatio="xMidYMid meet"></svg>
    <p class="note">※ 各カテゴリの%シェア積み上げ面グラフ</p>
  </div>
</div>

<!-- ══ スナップショット ══ -->
<div class="page" id="snap">
  <div class="card">
    <div class="card-hd">
      <span class="ct">期別 地域別市場シェア</span>
      <select id="snap-sel" onchange="renderSnap()"></select>
    </div>
    <svg id="svg-snap" width="100%" viewBox="0 0 960 400" preserveAspectRatio="xMidYMid meet"></svg>
    <div class="legend" style="margin-top:8px;padding-left:4px">
      <div class="li"><div class="ld" style="background:var(--c0)"></div>自エリアみなし小売</div>
      <div class="li"><div class="ld" style="background:var(--c1)"></div>自エリアみなし関連</div>
      <div class="li"><div class="ld" style="background:var(--c2)"></div>他エリアみなし小売</div>
      <div class="li"><div class="ld" style="background:var(--c3)"></div>他エリアみなし関連</div>
      <div class="li"><div class="ld" style="background:var(--c4)"></div>新電力</div>
    </div>
    <p class="note" id="snap-note"></p>
  </div>
</div>

<!-- ══ テーブル ══ -->
<div class="page" id="tbl">
  <div class="card">
    <div class="card-hd">
      <span class="ct">抽出データ一覧</span>
      <select id="tbl-area" onchange="renderTbl()">
        <option value="合計">合計</option>
        <option value="北海道">北海道</option><option value="東北">東北</option>
        <option value="東京">東京</option><option value="中部">中部</option>
        <option value="北陸">北陸</option><option value="関西">関西</option>
        <option value="中国">中国</option><option value="四国">四国</option>
        <option value="九州">九州</option><option value="沖縄">沖縄</option>
      </select>
    </div>
    <div class="tw"><table id="data-tbl"></table></div>
  </div>
</div>

</div>
<script>
const DATA    = __DATA_JS__;
const CATS    = __CATS_JS__;
const CLABELS = __CLABELS_JS__;
const CCOLORS = __CCOLORS_JS__;
const AREAS   = __AREAS_JS__;
const ACOLS   = {'北海道':'#7986cb','東北':'#4db6ac','東京':'#4fc3f7',
  '中部':'#ffb74d','北陸':'#80cbc4','関西':'#ce93d8','中国':'#90a4ae',
  '四国':'#a5d6a7','九州':'#ff8a65','沖縄':'#f06292','合計':'#e0e0e0'};
const N = DATA.length;

// ─── SVG ヘルパー ────────────────────────────────
const NS='http://www.w3.org/2000/svg';
function el(tag,attrs,txt){
  const e=document.createElementNS(NS,tag);
  if(attrs)Object.entries(attrs).forEach(([k,v])=>e.setAttribute(k,v));
  if(txt!=null)e.textContent=txt;
  return e;
}
function clearSvg(id){const s=document.getElementById(id);if(s)s.innerHTML='';return s;}
function periodLabel(r){
  const s=r.period_detected||r.period_label;
  return s.replace(/.*?([\d]{2,4}年[\d]+月).*/,'$1').substring(0,8);
}

// ─── 折れ線グラフ ────────────────────────────────
function drawLines(svgId,seriesArr,W,H){
  const svg=clearSvg(svgId);if(!svg||N<2)return;
  const pl=40,pr=14,pt=12,pb=32,w=W-pl-pr,h=H-pt-pb;
  const allV=seriesArr.flatMap(s=>s.pts.filter(v=>v!=null));
  if(!allV.length)return;
  const raw_mn=Math.min(...allV),raw_mx=Math.max(...allV);
  const mn=Math.max(0,raw_mn-1),mx=raw_mx+1.5;
  const sx=i=>pl+w*i/(N-1);
  const sy=v=>pt+h*(1-(v-mn)/(mx-mn));
  // Grid
  for(let g=0;g<=5;g++){
    const yv=mn+(mx-mn)*g/5,yp=sy(yv);
    svg.appendChild(el('line',{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#172d47','stroke-width':'0.8'}));
    svg.appendChild(el('text',{x:pl-3,y:yp+3,fill:'#3d5a7a','font-size':'9','text-anchor':'end',
      'font-family':'JetBrains Mono'},yv.toFixed(1)+'%'));
  }
  // X軸
  const step=Math.max(1,Math.ceil(N/14));
  DATA.forEach((r,i)=>{
    if(i%step!==0&&i!==N-1)return;
    svg.appendChild(el('text',{x:sx(i),y:H-4,fill:'#3d5a7a','font-size':'8','text-anchor':'middle'},
      periodLabel(r)));
  });
  // 折れ線
  seriesArr.forEach(s=>{
    const pts=s.pts.map((v,i)=>v!=null?[sx(i),sy(v)]:null).filter(Boolean);
    if(pts.length<2)return;
    svg.appendChild(el('polyline',{
      points:pts.map(p=>p.join(',')).join(' '),
      fill:'none',stroke:s.color,'stroke-width':s.bold?'2.5':'1.5','stroke-linejoin':'round'
    }));
    // 最終ドット＋ラベル
    const last=pts[pts.length-1];
    svg.appendChild(el('circle',{cx:last[0],cy:last[1],r:'3',fill:s.color}));
    const lastV=s.pts[N-1];
    if(lastV!=null)svg.appendChild(el('text',{x:last[0]+4,y:last[1]+3,fill:s.color,
      'font-size':'9','font-family':'JetBrains Mono'},lastV.toFixed(1)+'%'));
  });
}

// ─── 積み上げ面グラフ ────────────────────────────
function drawArea(svgId,areaKey,W,H){
  const svg=clearSvg(svgId);if(!svg||N<2)return;
  const pl=40,pr=14,pt=10,pb=32,w=W-pl-pr,h=H-pt-pb;
  const sx=i=>pl+w*i/(N-1);
  const sy=v=>pt+h*(1-v/100);
  for(let y=0;y<=100;y+=20){
    const yp=sy(y);
    svg.appendChild(el('line',{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#172d47','stroke-width':'0.8'}));
    svg.appendChild(el('text',{x:pl-3,y:yp+3,fill:'#3d5a7a','font-size':'9','text-anchor':'end'},y+'%'));
  }
  const step=Math.max(1,Math.ceil(N/14));
  DATA.forEach((r,i)=>{
    if(i%step!==0&&i!==N-1)return;
    svg.appendChild(el('text',{x:sx(i),y:H-4,fill:'#3d5a7a','font-size':'8','text-anchor':'middle'},
      periodLabel(r)));
  });
  // 積み上げ計算
  const cumData=DATA.map(r=>{
    const d=r.data?.[areaKey]||{};
    let cum=0;const out={};
    CATS.forEach(c=>{const v=d[c]||0;out[c]={from:cum,to:cum+v};cum+=v;});
    return out;
  });
  CATS.forEach(cat=>{
    const top=DATA.map((_,i)=>`${sx(i).toFixed(1)},${sy(cumData[i][cat].to).toFixed(1)}`);
    const bot=DATA.map((_,i)=>`${sx(i).toFixed(1)},${sy(cumData[i][cat].from).toFixed(1)}`);
    svg.appendChild(el('polygon',{
      points:[...top,...[...bot].reverse()].join(' '),
      fill:CCOLORS[cat],opacity:'0.85'
    }));
    svg.appendChild(el('polyline',{
      points:top.join(' '),fill:'none',stroke:CCOLORS[cat],'stroke-width':'1'
    }));
  });
}

// ─── 積み上げ棒グラフ（スナップショット）──────────
function drawBar(svgId,entry,W,H){
  const svg=clearSvg(svgId);if(!svg||!entry)return;
  const displayAreas=AREAS.filter(a=>a!=='合計').concat(['合計']);
  const pl=14,pr=14,pt=28,pb=32;
  const w=W-pl-pr,h=H-pt-pb;
  const yMin=55,yMax=100;
  const sy=v=>pt+h*(1-(v-yMin)/(yMax-yMin));
  for(let y=yMin;y<=yMax;y+=5){
    const yp=sy(y);
    svg.appendChild(el('line',{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#172d47','stroke-width':'0.8'}));
    svg.appendChild(el('text',{x:pl-2,y:yp+3,fill:'#3d5a7a','font-size':'8','text-anchor':'end'},y+'%'));
  }
  const bw=Math.max(20,Math.floor(w/displayAreas.length)-5);
  displayAreas.forEach((area,ai)=>{
    const d=entry.data?.[area]||{};
    const x=pl+Math.floor(w*ai/displayAreas.length)+2;
    let cum=0;
    CATS.forEach(cat=>{
      const v=d[cat]||0;if(v<=0)return;
      const y1=sy(cum+v),y2=sy(cum),rh=Math.max(1,y2-y1);
      svg.appendChild(el('rect',{x,y:y1,width:bw,height:rh,fill:CCOLORS[cat],opacity:'0.9'}));
      if(v>=1.5)svg.appendChild(el('text',{
        x:x+bw/2,y:y1+rh/2+3,fill:'#fff','font-size':'8','text-anchor':'middle','font-weight':'600'
      },v.toFixed(1)+'%'));
      cum+=v;
    });
    svg.appendChild(el('text',{x:x+bw/2,y:H-5,fill:'#7a9cc5','font-size':'9','text-anchor':'middle'},
      area==='合計'?'計':area.slice(0,2)));
    if(cum>0)svg.appendChild(el('text',{
      x:x+bw/2,y:sy(cum)-4,fill:'#aec6e0','font-size':'8','text-anchor':'middle'
    },cum.toFixed(0)+'%'));
  });
}

// ─── 各タブ描画 ──────────────────────────────────
function renderTrend(){
  // 新電力（全エリア10本）
  const a10=['北海道','東北','東京','中部','北陸','関西','中国','四国','九州','沖縄'];
  drawLines('svg-shin',a10.map(a=>({'color':ACOLS[a],'pts':DATA.map(r=>r.data?.[a]?.shin_denryoku??null)})),960,300);
  const leg=document.getElementById('leg-shin');
  if(leg&&!leg.children.length)
    a10.forEach(a=>{leg.innerHTML+=`<div class="li"><div class="ld" style="background:${ACOLS[a]}"></div>${a}</div>`;});
  // 他エリアみなし
  const main6=['東京','関西','東北','中部','九州','合計'];
  drawLines('svg-other',main6.map(a=>({'color':ACOLS[a],'pts':DATA.map(r=>r.data?.[a]?.other_minashi??null)})),460,240);
  drawLines('svg-otherr',main6.map(a=>({'color':ACOLS[a],'pts':DATA.map(r=>r.data?.[a]?.other_related??null)})),460,240);
  // 全カテゴリ（合計）
  drawLines('svg-all',CATS.map(c=>({'color':CCOLORS[c],'bold':c==='shin_denryoku',
    'pts':DATA.map(r=>r.data?.['合計']?.[c]??null)})),960,280);
}

function renderArea(){
  const a=document.getElementById('area-sel')?.value||'合計';
  drawArea('svg-area',a,960,320);
}

function renderSnap(){
  const sel=document.getElementById('snap-sel');
  if(!sel.options.length){
    DATA.forEach((r,i)=>{
      const o=document.createElement('option');
      o.value=i;
      o.textContent=`第${r.mon_num}回 ${r.period_detected||r.period_label}`;
      sel.appendChild(o);
    });
    sel.selectedIndex=DATA.length-1;
  }
  const idx=parseInt(sel.value??DATA.length-1);
  const e=DATA[idx];
  drawBar('svg-snap',e,960,400);
  document.getElementById('snap-note').textContent=
    `第${e.mon_num}回 | ${e.period_detected||e.period_label}`;
}

function renderTbl(){
  const area=document.getElementById('tbl-area')?.value||'合計';
  const tbl=document.getElementById('data-tbl');
  tbl.innerHTML=`<thead><tr><th>回次</th><th>期間</th>`+
    CATS.map(c=>`<th style="font-size:10px">${CLABELS[c]}</th>`).join('')+
    `<th>合計</th></tr></thead>`;
  const tb=document.createElement('tbody');
  DATA.forEach(r=>{
    const d=r.data?.[area]||{};
    const vals=CATS.map(c=>d[c]??null);
    const tot=vals.reduce((a,v)=>a+(v||0),0);
    const tr=document.createElement('tr');
    tr.innerHTML=`<td class="mono" style="color:var(--acc)">第${r.mon_num}回</td>`+
      `<td>${r.period_detected||r.period_label}</td>`+
      vals.map(v=>v!=null?`<td class="mono">${v.toFixed(1)}%</td>`:`<td style="color:#2a4060">-</td>`).join('')+
      `<td class="mono" style="font-weight:600">${tot.toFixed(1)}%</td>`;
    tb.appendChild(tr);
  });
  tbl.appendChild(tb);
}

function show(name,btn){
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  document.getElementById(name).classList.add('active');
  document.querySelectorAll('.nb').forEach(b=>b.classList.remove('active'));
  if(btn)btn.classList.add('active');
  setTimeout(()=>renderActive(),50);
}
function renderActive(){
  const id=document.querySelector('.page.active')?.id;
  if(id==='trend')renderTrend();
  else if(id==='area')renderArea();
  else if(id==='snap')renderSnap();
  else if(id==='tbl')renderTbl();
}
window.addEventListener('load',()=>{
  renderTrend();
  const sel=document.getElementById('snap-sel');
  DATA.forEach((r,i)=>{
    const o=document.createElement('option');
    o.value=i;
    o.textContent=`第${r.mon_num}回 ${r.period_detected||r.period_label}`;
    sel.appendChild(o);
  });
  if(sel)sel.selectedIndex=DATA.length-1;
});
</script>
</body></html>"""'''

def generate_html(data: dict):
    entries   = data['entries']
    ordered   = sorted(entries.values(), key=lambda e: e['mon_num'])
    if not ordered:
        print("  データなし。--run で処理してください。"); return

    data_js    = json.dumps(ordered,    ensure_ascii=False)
    cats_js    = json.dumps(CATS,       ensure_ascii=False)
    clabels_js = json.dumps(CAT_LABELS, ensure_ascii=False)
    ccolors_js = json.dumps(CAT_COLORS, ensure_ascii=False)
    areas_js   = json.dumps(AREAS,      ensure_ascii=False)

    html = (_HTML_TEMPLATE
        .replace('__COUNT__',     str(len(ordered)))
        .replace('__DATA_JS__',   data_js)
        .replace('__CATS_JS__',   cats_js)
        .replace('__CLABELS_JS__', clabels_js)
        .replace('__CCOLORS_JS__', ccolors_js)
        .replace('__AREAS_JS__',  areas_js)
    )
    HTML_FILE.write_text(html, encoding='utf-8')
    print(f"    ✓ HTML: {HTML_FILE.name}  ({len(ordered)}期分)")


# ─── メイン ───────────────────────────────────────
def main():
    import argparse
    ap = argparse.ArgumentParser(
        description='EGC モニタリング 地域別市場シェア 自動抽出',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__)
    ap.add_argument('--run',    action='store_true', help='未処理PDFを全件処理')
    ap.add_argument('--mon',    type=int,            help='指定モニタリング回次のみ（9〜45）')
    ap.add_argument('--html',   action='store_true', help='HTMLのみ再生成')
    ap.add_argument('--status', action='store_true', help='処理状況を表示')
    ap.add_argument('--force',  action='store_true', help='処理済みも再処理')
    args = ap.parse_args()

    print('\n⚡ EGC 市場シェア抽出スクリプト\n')

    if args.status:
        show_status(); return

    if args.html:
        data = load_data()
        print(f'[html] {len(data["entries"])}件のデータからHTML生成...')
        generate_html(data); return

    if args.run:
        if not API_KEY:
            print('✗ ANTHROPIC_API_KEY が未設定です')
            print('  export ANTHROPIC_API_KEY=sk-ant-xxxx')
            sys.exit(1)

        target = [r for r in REPORT_LIST if args.mon is None or r[0] == args.mon]
        if not target:
            print(f'✗ 第{args.mon}回が見つかりません（9〜45の範囲で指定）')
            sys.exit(1)

        data = load_data()
        print(f'処理対象: {len(target)}件')
        updated = 0
        for row in sorted(target, key=lambda x: x[0]):
            mon_n, conf, doc, period, utype = row
            info = {
                'mon_num': mon_n, 'conf_num': conf, 'doc_num': doc,
                'period': period, 'url_type': utype,
                'url': make_url(conf, doc, utype),
                'fname': f"{conf:03d}_{doc:02d}_00.pdf",
            }
            try:
                if process_one(info, data, force=args.force):
                    updated += 1
                time.sleep(3)
            except KeyboardInterrupt:
                print('\n中断')
                break
            except Exception as e:
                print(f'  ✗ エラー: {e}')
        print(f'\n完了: {updated}件更新')
        if data['entries']:
            generate_html(data)
        return

    ap.print_help()

if __name__ == '__main__':
    main()
