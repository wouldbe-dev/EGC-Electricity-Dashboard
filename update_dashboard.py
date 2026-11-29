#!/usr/bin/env python3
"""
EGC 電力取引ダッシュボード 月次更新スクリプト
=============================================
使い方:
  # EGCサイトから自動ダウンロード＋更新（推奨）
  python update_dashboard.py --auto

  # 手動でファイルを指定
  python update_dashboard.py 20260220001b.xlsx

--auto モード:
  1. results.html と results_log.html からExcelリンクを収集
  2. data_storage/ に未保存ファイルのみダウンロード（既存はスキップ）
  3. 未処理ファイルを日付古い順に data.json へ反映
     ・_r（修正版）は同じ月のデータを上書き
  4. electricity_dashboard.html を再生成

ファイル命名規則（対応済み）:
  20260220001b.xlsx     通常版
  20230324001b_r.xlsx   修正版（_r）→ 同月データを上書き
  202201017001b.xlsx    日付9桁の異例パターンも対応

対応フォーマット: 令和7年度以降の新フォーマット
  シート: 販売電力量 / 販売額 / 契約口数 / 契約変更 / 規制料金
"""

import sys
import io
import json
import os
import re
import csv
import time
import urllib.request
import urllib.error
from datetime import datetime, timezone, timedelta
import pandas as pd
from pathlib import Path

# ─────────────────────────────────────────
# 定数
# ─────────────────────────────────────────
AREAS = ['北海道','東北','東京','中部','北陸','関西','中国','四国','九州','沖縄']
SCRIPT_DIR   = Path(__file__).parent
DATA_FILE    = SCRIPT_DIR / 'data.json'
HTML_FILE    = SCRIPT_DIR / 'electricity_dashboard.html'
STORAGE_DIR  = SCRIPT_DIR / 'data_storage'
CSV_FILE     = SCRIPT_DIR / 'electricity_data.csv'
LOG_DIR      = SCRIPT_DIR / 'logs'
LOG_HISTORY  = LOG_DIR / 'update_history.log'
LOG_LAST_RUN = LOG_DIR / 'last_run.log'
JST          = timezone(timedelta(hours=9))

# EGC サイト設定
BASE_URL      = 'https://www.egc.meti.go.jp'
LIST_PAGES    = [
    '/info/business/report/results.html',
    '/info/business/report/results_log.html',
    '/info/business/report/results_log2.html',   # 旧ログページ（存在すれば）
    '/info/business/report/results_log3.html',
]
# /info/public/excel/ 以下の xlsx を全取得（スラッシュ1本・2本どちらも対応）
EXCEL_RE      = re.compile(r'/info/public/excel/+([A-Za-z0-9_]+\.xlsx)', re.IGNORECASE)
# ファイル名解析: [8-9桁日付+連番][バージョン文字][オプション_r]
FNAME_RE      = re.compile(r'^(\d+?)([a-z])((?:_r)?)\.xlsx$', re.IGNORECASE)

# 元号ベース年・旧フォーマットシート名パターン「販売電力量(H30.2)」
ERA_BASE      = {'M': 1868, 'T': 1912, 'S': 1926, 'H': 1989, 'R': 2019}
ERA_SHEET_RE  = re.compile(r'([MTSHR])(\d+)\.(\d+)', re.IGNORECASE)

# ─────────────────────────────────────────
# ユーティリティ
# ─────────────────────────────────────────
def unit_price(sen_1000: float, mwh: float) -> float:
    """千円÷MWh → 円/kWh"""
    if mwh == 0:
        return 0.0
    return round(sen_1000 / mwh, 3)

def safe_float(val, default=None):
    try:
        v = float(val)
        return v if pd.notna(v) else default
    except:
        return default

# ─────────────────────────────────────────
# フォーマット判定・期間検出
# ─────────────────────────────────────────
# 元号オフセット（元号+年 → 西暦年）
_GENGO_OFFSET = {'H': 1988, 'R': 2018, 'S': 1925}
_SHEET_PERIOD_RE = re.compile(r'([HRS])(\d+)\.(\d+)', re.IGNORECASE)

def _parse_gengo_period(sheet_name: str):
    """
    '販売電力量(H28.4)'  -> ('1604', '16/4',  '2016年4月')
    '販売電力量(R3.11)'  -> ('2111', '21/11', '2021年11月')
    元号年月がなければ None
    """
    m = _SHEET_PERIOD_RE.search(sheet_name)
    if not m:
        return None
    gengo, yr, mo = m.group(1).upper(), int(m.group(2)), int(m.group(3))
    offset = _GENGO_OFFSET.get(gengo)
    if offset is None:
        return None
    year = offset + yr
    yy   = year % 100
    return f"{yy:02d}{mo:02d}", f"{yy}/{mo}", f"{year}年{mo}月"

def _find_old_vol_sheet(sheet_names: list) -> tuple:
    """
    '販売電力量(H28.4)' 等のシートを探して
    (シート名, (period, label, label_full)) を返す。なければ None。
    """
    for sname in sheet_names:
        result = _parse_gengo_period(sname)
        if result and '販売電力量' in sname:
            return sname, result
    return None

def era_to_western(era, yr, mo):
    """元号年月 → 西暦年月のタプル。失敗時 None"""
    base = ERA_BASE.get(era.upper())
    if base is None:
        return None
    return base + yr - 1, mo

def make_period_info(year, month):
    """西暦年月 → (period, label, label_full)"""
    period     = f"{year % 100:02d}{month:02d}"
    label      = f"{year % 100}/{month}"
    label_full = f"{year}年{month}月"
    return period, label, label_full

def get_sheet(sheet_names, keyword):
    """keyword で始まるシート名を返す（完全一致優先）"""
    if keyword in sheet_names:
        return keyword
    for s in sheet_names:
        if s.startswith(keyword):
            return s
    return None

def get_era_sheet(sheet_names, keyword):
    """keyword を含む元号付きシートを探し (sheet_name, year, month) を返す"""
    for sname in sheet_names:
        if keyword in sname:
            m = ERA_SHEET_RE.search(sname)
            if m:
                result = era_to_western(m.group(1), int(m.group(2)), int(m.group(3)))
                if result:
                    return sname, result[0], result[1]
    return None

def get_era_year_month(sheet_names):
    """元号付きシート名から (year, month) を返す。なければ None"""
    info = get_era_sheet(sheet_names, '販売電力量')
    return (info[1], info[2]) if info else None

def is_new_format(sheet_names):
    """新・旧共通判定: '販売電力量'で始まるシートと'販売額'で始まるシートが両方存在"""
    return (get_sheet(sheet_names, '販売電力量') is not None and
            get_sheet(sheet_names, '販売額') is not None)

def detect_period_old_format(xl) -> tuple:
    """旧フォーマットExcelから期間を検出。シート名の元号年月から直接取得。"""
    found = _find_old_vol_sheet(xl.sheet_names)
    return found[1] if found else None

def parse_old_format(xl, period: str, label: str, label_full: str) -> dict:
    """
    旧フォーマット（～2022年頃）から販売量を抽出。
    シート名: '販売電力量(H28.4)' 等
    電圧別・地域別・規制比率・契約変更は None（新フォーマット以降のみ取得可能）
    """
    minashi_mwh = shin_mwh = None

    # 対象シートを特定（'販売電力量' を含むシートを優先）
    target_sheets = []
    sheet_info = _find_old_vol_sheet(xl.sheet_names)
    if sheet_info:
        target_sheets.append(sheet_info[0])
    for sname in xl.sheet_names:
        if '電力量' in sname and sname not in target_sheets:
            target_sheets.append(sname)

    for sname in target_sheets:
        try:
            df = pd.read_excel(xl, sheet_name=sname, header=None)
            rows, cols = df.shape
            # 全国合計行を探す: 5M MWh 以上の値が2列以上並ぶ行
            for r in range(min(rows, 40)):
                row_vals = [safe_float(df.iloc[r, c], 0.0) for c in range(min(cols, 40))]
                big = [v for v in row_vals if v and v > 5_000_000]
                if len(big) >= 2:
                    big_sorted = sorted(big, reverse=True)
                    # みなし > 新電力 の確認（みなしが1.5倍以上）
                    if big_sorted[0] > big_sorted[1] * 1.5:
                        minashi_mwh = round(big_sorted[0] / 1e6, 3)
                        shin_mwh    = round(big_sorted[1] / 1e6, 3)
                        break
            if minashi_mwh:
                break
        except Exception:
            continue

    if minashi_mwh is None:
        raise ValueError(
            f"旧フォーマット: 販売量データが取得できませんでした\n"
            f"  シート一覧: {xl.sheet_names}"
        )

    total = minashi_mwh + shin_mwh
    return {
        'period':      period,
        'label':       label,
        'label_full':  label_full,
        'minashi':     0.0,
        'shin':        0.0,
        'diff':        0.0,
        'minashi_mwh': minashi_mwh,
        'shin_mwh':    shin_mwh,
        'minashi_pct': round(minashi_mwh / total * 100, 1) if total > 0 else 0,
        'shin_pct':    round(shin_mwh    / total * 100, 1) if total > 0 else 0,
        'vol_breakdown':   None,
        'price_breakdown': None,
        'regional':        None,
        'regulated':       None,
        'contracts':       None,
        'switching':       None,
        '_format': 'old',
    }


def parse_egc_file(path: str) -> dict:
    """新・旧フォーマットを自動判定して解析"""
    xl = pd.ExcelFile(path)
    if is_new_format(xl.sheet_names):
        return _parse_new_format(xl)
    else:
        raise ValueError(
            f"未対応のフォーマットです\n"
            f"  シート: {xl.sheet_names}\n"
            f"  対応: 販売電力量[(*)] / 販売額[(*)] / 契約変更[(*)] / 規制料金[(*)]"
        )

def _parse_new_format(xl: pd.ExcelFile) -> dict:
    sheets = xl.sheet_names

    # ── 期間 ──
    # 旧フォーマットはシート名に元号付き「販売電力量(H30.2)」→ セルRow0に「平成30年2月度」
    # 新フォーマットはRow0に日付値
    vol_sheet   = get_sheet(sheets, '販売電力量')
    price_sheet = get_sheet(sheets, '販売額')
    reg_sheet   = get_sheet(sheets, '規制料金')
    chg_sheet   = get_sheet(sheets, '契約変更')

    df_vol = pd.read_excel(xl, sheet_name=vol_sheet, header=None)

    # 期間取得: 優先順位 ①シート名元号 ②Row0日付値 ③Row0文字列元号 ④col1数値YYYYMM
    era_info = get_era_year_month(sheets)
    if era_info:
        year, month = era_info
        period, label, label_full = make_period_info(year, month)
    else:
        cell0 = df_vol.iloc[0, 0]
        # ② 日付値として変換を試みる
        period_info = None
        try:
            dv = pd.to_datetime(cell0)
            if pd.notna(dv) and 2015 <= dv.year <= 2030:
                period_info = make_period_info(dv.year, dv.month)
        except Exception:
            pass
        if period_info is None:
            # ③ 文字列「令和元年5月度」「平成30年2月度」をパース
            GENGO_RE_CELL = re.compile(r'(明治|大正|昭和|平成|令和)(\d+|元)年(\d+)月')
            ERA_KANJI = {'明治':1868,'大正':1912,'昭和':1926,'平成':1989,'令和':2019}
            m = GENGO_RE_CELL.search(str(cell0))
            if m:
                yr  = 1 if m.group(2) == '元' else int(m.group(2))
                mo  = int(m.group(3))
                yr_w = ERA_KANJI[m.group(1)] + yr - 1
                period_info = make_period_info(yr_w, mo)
        if period_info is None:
            # ④ col1 に YYYYMM 数値 (例: 201905)
            try:
                yyyymm = int(float(df_vol.iloc[0, 1]))
                if 201600 <= yyyymm <= 203012:
                    yr_w, mo = yyyymm // 100, yyyymm % 100
                    period_info = make_period_info(yr_w, mo)
            except Exception:
                pass
        if period_info is None:
            raise ValueError(f"期間を特定できません: Row0={repr(cell0)}, シート={vol_sheet}")
        period, label, label_full = period_info

    # ── 販売電力量 (単位: MWh) ──
    # 合計行: Row15
    # cols: 0=区域, 1=み特高, 2=み高圧, 3=み低圧計, 4=み電灯, 5=み電力, 6=み合計, 7=みその他
    #        8=新特高, 9=新高圧, 10=新低圧計, 11=新電灯, 12=新電力, 13=新合計, 14=新その他
    #       15=計特高, 16=計高圧, 17=計低圧計, 18=計電灯, 19=計電力, 20=計合計

    def v(r, c): return safe_float(df_vol.iloc[r, c], 0.0) if c < df_vol.shape[1] else 0.0

    # ヘッダー行(Row3)のcol6で「合計」か「その他需要」かを確認してフォーマット判定
    # 旧(19列):  Row3 col3='低圧',  col6='合計' → みなし合計=col6,  新電力合計=col12, 総合計=col18
    # 中間(22列): Row3 col3='低圧計', col7='合計' → みなし合計=col7, 新電力合計=col14, 総合計=col21
    # 新(21列):  Row3 col3='低圧計', col6='合計' → みなし合計=col6,  新電力合計=col13, 総合計=col20
    _h3_col3 = str(df_vol.iloc[3, 3]) if df_vol.shape[1] > 3 else ''
    _h3_col6 = str(df_vol.iloc[3, 6]) if df_vol.shape[1] > 6 else ''
    if '低圧計' not in _h3_col3:   # 旧フォーマット（「低圧」のみ）
        _m_total_col, _s_total_col, _all_total_col = 6, 12, 18
        _m_tei_d_col, _m_tei_e_col = 3,  4
        _s_tokko_col, _s_ko_col    = 7,  8
        _s_tei_d_col, _s_tei_e_col = 9, 10
    elif '合計' not in _h3_col6:   # 中間フォーマット（col6=その他需要、col7=合計）
        _m_total_col, _s_total_col, _all_total_col = 7, 14, 21
        _m_tei_d_col, _m_tei_e_col = 4,  5
        _s_tokko_col, _s_ko_col    = 8,  9
        _s_tei_d_col, _s_tei_e_col = 11, 12
    else:                          # 新フォーマット（col6=合計、col7=その他需要）
        _m_total_col, _s_total_col, _all_total_col = 6, 13, 20
        _m_tei_d_col, _m_tei_e_col = 4,  5
        _s_tokko_col, _s_ko_col    = 8,  9
        _s_tei_d_col, _s_tei_e_col = 11, 12

    m_tokko = v(15, 1);         m_ko = v(15, 2)
    m_tei_d = v(15, _m_tei_d_col);  m_tei_e = v(15, _m_tei_e_col);  m_total = v(15, _m_total_col)
    s_tokko = v(15, _s_tokko_col);  s_ko = v(15, _s_ko_col)
    s_tei_d = v(15, _s_tei_d_col);  s_tei_e = v(15, _s_tei_e_col);  s_total = v(15, _s_total_col)

    # ── 販売額 (単位: 千円) ──
    df_price = pd.read_excel(xl, sheet_name=price_sheet, header=None)
    def p(r, c): return safe_float(df_price.iloc[r, c], 0.0)

    # 販売額列構成: 旧(6列)=[区域,特高,高圧,低圧,電灯,電力合計]
    #              中間/新(7列)=[区域,特高,高圧,低圧計,電灯,電力,合計]
    ncols_price = df_price.shape[1]
    _p_total_col = 5 if ncols_price <= 6 else 6   # 合計列
    _p_tei_d_col = 3 if ncols_price <= 6 else 4   # 電灯列（旧=col3低圧一体, 中間/新=col4電灯）
    _p_tei_e_col = 4 if ncols_price <= 6 else 5   # 電力列

    # みなし全国: Row5
    ms_tokko = p(5,1);  ms_ko = p(5,2)
    ms_tei_d = p(5, _p_tei_d_col);  ms_tei_e = p(5, _p_tei_e_col);  ms_total = p(5, _p_total_col)
    # 新電力全国: Row11
    ss_tokko = p(11,1);  ss_ko = p(11,2)
    ss_tei_d = p(11, _p_tei_d_col);  ss_tei_e = p(11, _p_tei_e_col);  ss_total = p(11, _p_total_col)

    # ── 地域別単価 ──
    regional = []
    for i, area in enumerate(AREAS):
        row_vol = 5 + i    # 販売電力量 rows 5-14
        row_val = 17 + i   # 販売額合計 rows 17-26
        mwh_m = v(row_vol, _m_total_col)   # みなし合計MWh
        mwh_s = v(row_vol, _s_total_col)   # 新電力合計MWh
        mwh_t = v(row_vol, _all_total_col) # 合計MWh（みなし+新電力）
        sen_t = p(row_val, _p_total_col)  # 地域別合計額

        regional.append({
            'area': area,
            'total': unit_price(sen_t, mwh_t),
            'minashi_mwh': round(mwh_m / 1e6, 3),
            'shin_mwh':    round(mwh_s / 1e6, 3),
        })

    # ── 規制料金比率 ──
    if reg_sheet:
        df_reg = pd.read_excel(xl, sheet_name=reg_sheet, header=None)
        reg_areas = AREAS + ['全国']
        free_d, free_e = [], []
        for i in range(len(reg_areas)):
            col_d = 2 + i * 2
            col_e = 3 + i * 2
            free_d.append(safe_float(df_reg.iloc[7, col_d]))
            free_e.append(safe_float(df_reg.iloc[7, col_e]))
    else:
        reg_areas = AREAS + ['全国']
        free_d = [None] * len(reg_areas)
        free_e = [None] * len(reg_areas)

    # ── 契約変更・スイッチング（シートがない旧ファイルはゼロ埋め）──
    if chg_sheet:
        df_chg = pd.read_excel(xl, sheet_name=chg_sheet, header=None)
        def c(r, col): return safe_float(df_chg.iloc[r, col], 0)
        contracts = {
            'minashi_new':    int(c(8,13) + c(9,13)),
            'minashi_cancel': int(c(10,13) + c(11,13)),
            'shin_new':       int(c(12,13) + c(13,13)),
            'shin_cancel':    int(c(14,13) + c(15,13)),
        }
        switching = {
            'minashi_to_shin': int(c(19, 13)),
            'shin_to_minashi': int(c(20, 13)),
            'shin_to_shin':    int(c(21, 13)),
        }
    else:
        contracts = {'minashi_new':0,'minashi_cancel':0,'shin_new':0,'shin_cancel':0}
        switching = {'minashi_to_shin':0,'shin_to_minashi':0,'shin_to_shin':0}

    # ── 集計 ──
    minashi_unit = unit_price(ms_total, m_total)
    shin_unit    = unit_price(ss_total, s_total)

    return {
        'period':    period,
        'label':     label,
        'label_full': label_full,
        'minashi':   minashi_unit,
        'shin':      shin_unit,
        'diff':      round(shin_unit - minashi_unit, 3),
        'minashi_mwh': round(m_total / 1e6, 3),
        'shin_mwh':    round(s_total / 1e6, 3),
        'minashi_pct': round(m_total / (m_total + s_total) * 100, 1),
        'shin_pct':    round(s_total / (m_total + s_total) * 100, 1),
        'vol_breakdown': {
            'minashi': {'tokko': round(m_tokko/1e6,3), 'ko': round(m_ko/1e6,3),
                        'tei_d': round(m_tei_d/1e6,3), 'tei_e': round(m_tei_e/1e6,3)},
            'shin':    {'tokko': round(s_tokko/1e6,3), 'ko': round(s_ko/1e6,3),
                        'tei_d': round(s_tei_d/1e6,3), 'tei_e': round(s_tei_e/1e6,3)},
        },
        'price_breakdown': {
            'minashi': {'tokko': unit_price(ms_tokko, m_tokko),
                        'ko':    unit_price(ms_ko,    m_ko),
                        'tei_d': unit_price(ms_tei_d, m_tei_d),
                        'tei_e': unit_price(ms_tei_e, m_tei_e)},
            'shin':    {'tokko': unit_price(ss_tokko, s_tokko),
                        'ko':    unit_price(ss_ko,    s_ko),
                        'tei_d': unit_price(ss_tei_d, s_tei_d),
                        'tei_e': unit_price(ss_tei_e, s_tei_e)},
        },
        'regional':  regional,
        'regulated': {
            'areas':        reg_areas,
            'free_ratio_d': free_d,
            'free_ratio_e': free_e,
        },
        'contracts':  contracts,
        'switching':  switching,
    }

# ─────────────────────────────────────────
# data.json 更新
# ─────────────────────────────────────────
def _remove_label_from_data(label: str):
    """指定ラベルのエントリを全時系列から削除（_r 上書き用）"""
    if not DATA_FILE.exists():
        return
    with open(DATA_FILE, encoding='utf-8') as f:
        data = json.load(f)
    for key in ['price_ts','share_ts','vol_ts','vol_price_ts',
                'regional_ts','regulated_ts','contracts_ts','switching_ts']:
        data[key] = [d for d in data.get(key, []) if d.get('label') != label]
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def update_data_json(new_entry: dict):
    if DATA_FILE.exists():
        with open(DATA_FILE, encoding='utf-8') as f:
            data = json.load(f)
    else:
        data = {}

    # デフォルト初期化
    for key in ['price_ts', 'share_ts', 'vol_ts', 'vol_price_ts',
                'regional_ts', 'regulated_ts', 'contracts_ts', 'switching_ts']:
        data.setdefault(key, [])
    data.setdefault('latest', {})
    data.setdefault('meta', {})

    lbl = new_entry['label']
    existing = {d['label'] for d in data['price_ts']}
    is_new = lbl not in existing

    is_old_format = new_entry.get('_format') == 'old'

    if is_new:
        # ── price_ts ──
        # 旧フォーマットは単価0.0のため、既存 price_ts に同ラベルがあれば単価はそちらを維持
        existing_price = next((d for d in data['price_ts'] if d['label'] == lbl), None)
        if existing_price and is_old_format:
            # 単価は既存値を維持、MWhだけ share_ts に追加
            pass
        else:
            data['price_ts'].append({
                'label':   lbl,
                'minashi': new_entry['minashi'],
                'shin':    new_entry['shin'],
                'diff':    new_entry['diff'],
            })

        # ── share_ts（MWh量 + シェア%）──
        data['share_ts'].append({
            'label':       lbl,
            'minashi_pct': new_entry['minashi_pct'],
            'shin_pct':    new_entry['shin_pct'],
            'minashi_mwh': new_entry['minashi_mwh'],
            'shin_mwh':    new_entry['shin_mwh'],
        })

        if not is_old_format:
            # ── vol_ts（電圧別 販売量 時系列）── 新フォーマットのみ
            vb = new_entry['vol_breakdown']
            data['vol_ts'].append({
                'label': lbl,
                'm_tokko': vb['minashi']['tokko'], 'm_ko': vb['minashi']['ko'],
                'm_tei_d': vb['minashi']['tei_d'], 'm_tei_e': vb['minashi']['tei_e'],
                's_tokko': vb['shin']['tokko'],    's_ko': vb['shin']['ko'],
                's_tei_d': vb['shin']['tei_d'],    's_tei_e': vb['shin']['tei_e'],
            })
            # ── vol_price_ts（電圧別 単価 時系列）──
            pb = new_entry['price_breakdown']
            data['vol_price_ts'].append({
                'label': lbl,
                'm_tokko': pb['minashi']['tokko'], 'm_ko': pb['minashi']['ko'],
                'm_tei_d': pb['minashi']['tei_d'], 'm_tei_e': pb['minashi']['tei_e'],
                's_tokko': pb['shin']['tokko'],    's_ko': pb['shin']['ko'],
                's_tei_d': pb['shin']['tei_d'],    's_tei_e': pb['shin']['tei_e'],
            })
            # ── regional_ts（地域別 単価 + MWh 時系列）──
            data['regional_ts'].append({
                'label': lbl,
                'areas': [{
                    'area':        r['area'],
                    'total':       r['total'],
                    'minashi_mwh': r['minashi_mwh'],
                    'shin_mwh':    r['shin_mwh'],
                } for r in new_entry['regional']],
            })
            # ── regulated_ts（全国の自由料金比率 時系列）──
            reg = new_entry['regulated']
            idx_jp = reg['areas'].index('全国')
            data['regulated_ts'].append({
                'label':  lbl,
                'free_d': reg['free_ratio_d'][idx_jp],
                'free_e': reg['free_ratio_e'][idx_jp],
            })
            # ── contracts_ts（新規・解約 時系列）──
            con = new_entry['contracts']
            data['contracts_ts'].append({
                'label':          lbl,
                'minashi_new':    con['minashi_new'],
                'minashi_cancel': con['minashi_cancel'],
                'shin_new':       con['shin_new'],
                'shin_cancel':    con['shin_cancel'],
                'net_minashi':    con['minashi_new'] - con['minashi_cancel'],
                'net_shin':       con['shin_new']    - con['shin_cancel'],
            })
            # ── switching_ts（スイッチング 時系列）──
            sw = new_entry['switching']
            data['switching_ts'].append({
                'label':           lbl,
                'minashi_to_shin': sw['minashi_to_shin'],
                'shin_to_minashi': sw['shin_to_minashi'],
                'shin_to_shin':    sw['shin_to_shin'],
                'net':             sw['minashi_to_shin'] - sw['shin_to_minashi'],
            })

        fmt_tag = " [旧フォーマット・MWhのみ]" if is_old_format else ""
        print(f"  ✓ 追加: {lbl}{fmt_tag}")
    else:
        print(f"  ⚠ {lbl} は既に存在 → latest のみ更新")

    # latest を更新（新エントリが現在の latest より新しい月の場合のみ上書き）
    def lbl_to_int(l):
        yy, mm = l.split('/')
        yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
        return yr * 100 + int(mm)
    cur_latest_lbl = data['latest'].get('label', '00/1')
    if lbl_to_int(lbl) >= lbl_to_int(cur_latest_lbl):
        data['latest'] = new_entry
    # ソート（期間順）
    def sort_key(d):
        lbl2 = d['label']
        yr, mo = lbl2.split('/') if '/' in lbl2 else (lbl2[:2], lbl2[2:])
        return int(yr) * 100 + int(mo)
    for key in ['price_ts', 'share_ts', 'vol_ts', 'vol_price_ts',
                'regional_ts', 'regulated_ts', 'contracts_ts', 'switching_ts']:
        data[key].sort(key=sort_key)

    # last_updated はソート後の price_ts 末尾（= 最新月）から取得
    if data['price_ts']:
        newest_lbl = data['price_ts'][-1]['label']  # ソート後なので末尾が最新
        yy, mm = newest_lbl.split('/')
        yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
        newest_full = f"{yr}年{int(mm)}月"
    else:
        newest_full = new_entry['label_full']
    meta = data.setdefault('meta', {})
    meta['last_updated'] = newest_full
    meta['source'] = 'EGC 電力・ガス取引監視等委員会'


    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"  ✓ data.json 更新完了 (price_ts: {len(data['price_ts'])}件, vol_ts: {len(data['vol_ts'])}件)")
    return data

# ─────────────────────────────────────────
# CSV エクスポート
# ─────────────────────────────────────────
def export_csv(data: dict, out_path: Path = None) -> Path:
    """
    data.json の全時系列（price_ts, share_ts, vol_ts, vol_price_ts,
    regional_ts, regulated_ts, contracts_ts, switching_ts）を
    label（年月）をキーに横結合し、1枚のCSVに出力する。

    regional_ts は地域別ネスト配列のため、
    '{地域名}_単価' '{地域名}_みなしMWh' '{地域名}_新電力MWh' の形で列展開する。
    """
    out_path = out_path or CSV_FILE

    # label -> 行データ の辞書をマージしていく
    rows: dict[str, dict] = {}

    def get(lbl):
        return rows.setdefault(lbl, {'label': lbl})

    # ── price_ts: みなし/新電力 単価、価格差 ──
    for d in data.get('price_ts', []):
        r = get(d['label'])
        r['みなし単価_円kWh'] = d.get('minashi')
        r['新電力単価_円kWh'] = d.get('shin')
        r['単価差_円kWh']    = d.get('diff')

    # ── share_ts: シェア%、MWh ──
    for d in data.get('share_ts', []):
        r = get(d['label'])
        r['みなしシェア_%']  = d.get('minashi_pct')
        r['新電力シェア_%']  = d.get('shin_pct')
        r['みなし販売量_TWh'] = d.get('minashi_mwh')
        r['新電力販売量_TWh'] = d.get('shin_mwh')

    # ── vol_ts: 電圧別 販売量（新フォーマットのみ）──
    vol_cols = {
        'm_tokko': 'みなし_特高_TWh', 'm_ko': 'みなし_高圧_TWh',
        'm_tei_d': 'みなし_電灯_TWh', 'm_tei_e': 'みなし_電力_TWh',
        's_tokko': '新電力_特高_TWh', 's_ko': '新電力_高圧_TWh',
        's_tei_d': '新電力_電灯_TWh', 's_tei_e': '新電力_電力_TWh',
    }
    for d in data.get('vol_ts', []):
        r = get(d['label'])
        for k, label in vol_cols.items():
            r[label] = d.get(k)

    # ── vol_price_ts: 電圧別 単価（新フォーマットのみ）──
    price_cols = {
        'm_tokko': 'みなし_特高_単価', 'm_ko': 'みなし_高圧_単価',
        'm_tei_d': 'みなし_電灯_単価', 'm_tei_e': 'みなし_電力_単価',
        's_tokko': '新電力_特高_単価', 's_ko': '新電力_高圧_単価',
        's_tei_d': '新電力_電灯_単価', 's_tei_e': '新電力_電力_単価',
    }
    for d in data.get('vol_price_ts', []):
        r = get(d['label'])
        for k, label in price_cols.items():
            r[label] = d.get(k)

    # ── regional_ts: 地域別 単価 + MWh（地域名を列名にプレフィックス展開）──
    for d in data.get('regional_ts', []):
        r = get(d['label'])
        for area_entry in d.get('areas', []):
            area = area_entry.get('area', '')
            r[f'{area}_単価_円kWh']    = area_entry.get('total')
            r[f'{area}_みなしMWh_TWh'] = area_entry.get('minashi_mwh')
            r[f'{area}_新電力MWh_TWh'] = area_entry.get('shin_mwh')

    # ── regulated_ts: 全国 自由料金比率 ──
    for d in data.get('regulated_ts', []):
        r = get(d['label'])
        r['自由料金比率_電灯_%'] = d.get('free_d')
        r['自由料金比率_電力_%'] = d.get('free_e')

    # ── contracts_ts: 新規・解約契約数 ──
    for d in data.get('contracts_ts', []):
        r = get(d['label'])
        r['みなし_新規契約数'] = d.get('minashi_new')
        r['みなし_解約数']    = d.get('minashi_cancel')
        r['新電力_新規契約数'] = d.get('shin_new')
        r['新電力_解約数']    = d.get('shin_cancel')
        r['みなし_純増数']    = d.get('net_minashi')
        r['新電力_純増数']    = d.get('net_shin')

    # ── switching_ts: スイッチング動向 ──
    for d in data.get('switching_ts', []):
        r = get(d['label'])
        r['みなし→新電力_件数'] = d.get('minashi_to_shin')
        r['新電力→みなし_件数'] = d.get('shin_to_minashi')
        r['新電力→新電力_件数'] = d.get('shin_to_shin')
        r['スイッチング純流出入_件数'] = d.get('net')

    if not rows:
        return None

    # label（年月）順にソート
    def sort_key(lbl):
        yr, mo = lbl.split('/')
        return int(yr) * 100 + int(mo)
    sorted_labels = sorted(rows.keys(), key=sort_key)

    # 列順を安定させる: label を先頭に、以降は初出順
    fieldnames = ['label']
    seen = {'label'}
    for lbl in sorted_labels:
        for k in rows[lbl].keys():
            if k not in seen:
                fieldnames.append(k)
                seen.add(k)

    with open(out_path, 'w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for lbl in sorted_labels:
            writer.writerow(rows[lbl])

    return out_path

# ─────────────────────────────────────────
# HTML 生成
# ─────────────────────────────────────────
def generate_html(data: dict):
    price_ts_json    = json.dumps(data['price_ts'],     ensure_ascii=False)
    share_ts_json    = json.dumps(data['share_ts'],     ensure_ascii=False)
    vol_ts_json      = json.dumps(data.get('vol_ts',         []), ensure_ascii=False)
    vol_price_ts_json= json.dumps(data.get('vol_price_ts',   []), ensure_ascii=False)
    regional_ts_json = json.dumps(data.get('regional_ts',    []), ensure_ascii=False)
    regulated_ts_json= json.dumps(data.get('regulated_ts',   []), ensure_ascii=False)
    contracts_ts_json= json.dumps(data.get('contracts_ts',   []), ensure_ascii=False)
    switching_ts_json= json.dumps(data.get('switching_ts',   []), ensure_ascii=False)
    latest_json      = json.dumps(data['latest'],   ensure_ascii=False)
    meta_json        = json.dumps(data['meta'],      ensure_ascii=False)

    html = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="robots" content="noindex, nofollow, noarchive, noimageindex">
<meta name="googlebot" content="noindex, nofollow, noarchive">
<title>電力取引モニター</title>
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+JP:wght@300;400;500;700&family=JetBrains+Mono:wght@400;600&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#09101f; --surface:#111827; --s2:#162033; --s3:#1c2a40;
  --border:#1e2d45; --border2:#243550;
  --accent:#00c8f0; --accent2:#ff6535; --accent3:#7c6af5;
  --green:#00e676; --yellow:#ffd740; --red:#ff4444;
  --minashi:#4fc3f7; --shin:#ff8a65;
  --text:#e2e8f0; --text2:#7a93b4; --text3:#3d5470;
  --font:'Noto Sans JP',sans-serif; --mono:'JetBrains Mono',monospace;
}}
*{{box-sizing:border-box;margin:0;padding:0}}
body{{background:var(--bg);color:var(--text);font-family:var(--font);font-size:13px;line-height:1.5;padding:18px}}
/* HEADER */
.header{{display:flex;align-items:center;justify-content:space-between;margin-bottom:20px;padding-bottom:14px;border-bottom:1px solid var(--border)}}
.logo{{width:34px;height:34px;background:linear-gradient(135deg,var(--accent),#0077aa);border-radius:8px;display:flex;align-items:center;justify-content:center;font-size:17px;flex-shrink:0}}
.header-left{{display:flex;align-items:center;gap:12px}}
.h-title h1{{font-size:17px;font-weight:700;letter-spacing:.04em}}
.h-title p{{font-size:11px;color:var(--text2);margin-top:1px}}
.header-right{{display:flex;align-items:center;gap:12px}}
.tag{{padding:3px 9px;border:1px solid var(--border);border-radius:4px;font-size:10px;font-family:var(--mono);color:var(--text2)}}
.dot-live{{display:flex;align-items:center;gap:5px;font-size:11px;color:var(--text2)}}
.dot{{width:7px;height:7px;border-radius:50%;background:var(--green);animation:pulse 2s infinite}}
@keyframes pulse{{0%,100%{{opacity:1}}50%{{opacity:.3}}}}
/* NAV */
.nav{{display:flex;gap:2px;margin-bottom:18px;background:var(--surface);border-radius:8px;padding:4px;width:fit-content;flex-wrap:wrap}}
.nb{{padding:6px 15px;border:none;border-radius:6px;background:transparent;color:var(--text2);font-family:var(--font);font-size:12px;cursor:pointer;transition:all .2s;white-space:nowrap}}
.nb.active{{background:var(--s2);color:var(--text);box-shadow:0 0 0 1px var(--border)}}
.nb:hover:not(.active){{color:var(--text)}}
/* GRID */
.g4{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:14px}}
.g3{{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin-bottom:14px}}
.g2{{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:14px}}
.g21{{display:grid;grid-template-columns:2fr 1fr;gap:14px;margin-bottom:14px}}
.g12{{display:grid;grid-template-columns:1fr 2fr;gap:14px;margin-bottom:14px}}
.gf{{margin-bottom:14px}}
/* CARD */
.card{{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:16px}}
.card-hd{{display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;gap:8px;flex-wrap:wrap}}
.ct{{font-size:10px;font-weight:500;color:var(--text2);text-transform:uppercase;letter-spacing:.08em}}
.badge{{font-size:9px;padding:2px 7px;border-radius:3px;font-family:var(--mono);letter-spacing:.03em;white-space:nowrap}}
.bb{{background:rgba(0,200,240,.1);color:var(--accent);border:1px solid rgba(0,200,240,.2)}}
.bo{{background:rgba(255,101,53,.1);color:var(--accent2);border:1px solid rgba(255,101,53,.2)}}
.bg{{background:rgba(0,230,118,.1);color:var(--green);border:1px solid rgba(0,230,118,.2)}}
.bv{{background:rgba(124,106,245,.1);color:var(--accent3);border:1px solid rgba(124,106,245,.2)}}
/* KPI */
.kv{{font-family:var(--mono);font-size:26px;font-weight:600;line-height:1;margin-bottom:3px}}
.ku{{font-size:12px;color:var(--text2);margin-left:2px}}
.kc{{font-size:11px;margin-top:5px;display:flex;align-items:center;gap:4px}}
.kl{{font-size:10px;color:var(--text3);margin-top:2px}}
/* COLORS */
.cm{{color:var(--minashi)}} .cs{{color:var(--shin)}} .cg{{color:var(--green)}}
.cr{{color:var(--red)}} .cy{{color:var(--yellow)}} .ca{{color:var(--accent)}}
.co{{color:var(--accent2)}} .cv{{color:var(--accent3)}}
/* CHART */
.legend{{display:flex;gap:14px;margin-bottom:10px;flex-wrap:wrap}}
.li{{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--text2)}}
.ld{{width:8px;height:8px;border-radius:2px}}
svg{{display:block;width:100%;overflow:visible}}
/* RANGE */
.range{{display:flex;gap:3px}}
.rb{{padding:3px 8px;border:1px solid var(--border);background:transparent;color:var(--text2);border-radius:4px;font-size:10px;cursor:pointer;font-family:var(--font);transition:all .15s}}
.rb.active{{background:var(--accent);color:#000;border-color:var(--accent);font-weight:600}}
.rb:hover:not(.active){{border-color:var(--accent);color:var(--accent)}}
/* TABLE */
.tw{{overflow-x:auto}}
table{{width:100%;border-collapse:collapse}}
th{{text-align:left;padding:7px 11px;font-size:10px;font-weight:500;color:var(--text3);text-transform:uppercase;letter-spacing:.06em;border-bottom:1px solid var(--border)}}
td{{padding:8px 11px;font-size:12px;border-bottom:1px solid rgba(30,45,69,.5)}}
tr:last-child td{{border-bottom:none}}
tr:hover td{{background:rgba(255,255,255,.015)}}
.tn{{font-family:var(--mono);text-align:right}}
.mini-b{{height:4px;background:var(--border);border-radius:2px;margin-top:3px}}
.mini-bf{{height:100%;border-radius:2px;transition:width .6s}}
/* PAGE */
.page{{display:none}} .page.active{{display:block}}
/* TOOLTIP */
.tt{{position:fixed;pointer-events:none;background:var(--s2);border:1px solid var(--border2);border-radius:7px;padding:9px 13px;font-size:11px;z-index:1000;opacity:0;transition:opacity .15s;min-width:140px}}
.tt.show{{opacity:1}}
.ttl{{color:var(--text2);font-size:10px;margin-bottom:5px}}
.ttr{{display:flex;justify-content:space-between;gap:14px;margin-top:2px}}
.ttk{{color:var(--text2)}} .ttv{{font-family:var(--mono);font-weight:600}}
/* DIVIDER */
.div{{height:1px;background:var(--border);margin:14px 0}}
/* VOL BARS */
.vol-bar-wrap{{display:flex;flex-direction:column;gap:6px;margin-top:8px}}
.vbr{{display:grid;grid-template-columns:60px 1fr 60px;align-items:center;gap:8px}}
.vbl{{font-size:10px;color:var(--text2);text-align:right}}
.vbv{{font-size:10px;font-family:var(--mono);color:var(--text);text-align:right}}
.vb{{height:8px;background:var(--border);border-radius:4px;overflow:hidden}}
.vbf{{height:100%;border-radius:4px}}
/* SHARE BIG */
.share-big{{display:flex;gap:14px;margin-top:10px}}
.share-col{{flex:1;text-align:center}}
.share-n{{font-family:var(--mono);font-size:36px;font-weight:600;line-height:1}}
.share-l{{font-size:11px;color:var(--text2);margin-top:4px}}
.share-bar{{height:10px;background:var(--border);border-radius:5px;overflow:hidden;margin-top:10px}}
.share-fill{{height:100%;background:var(--minashi);border-radius:5px;transition:width .8s}}
/* SWITCH */
.sw-row{{display:flex;align-items:center;gap:10px;padding:8px 0;border-bottom:1px solid var(--border)}}
.sw-row:last-child{{border-bottom:none}}
.sw-from,.sw-to{{font-size:11px;width:80px;text-align:center;padding:3px 6px;border-radius:4px}}
.sw-arrow{{color:var(--text3);font-size:14px}}
.sw-n{{font-family:var(--mono);font-size:18px;font-weight:600;margin-left:auto}}
/* REG BARS */
.reg-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:10px;margin-top:4px}}
.reg-item{{padding:10px;background:var(--s2);border-radius:6px;border:1px solid var(--border)}}
.reg-area{{font-size:11px;font-weight:500;margin-bottom:6px}}
.reg-bar{{height:6px;background:var(--border);border-radius:3px;overflow:hidden;margin-bottom:3px}}
.reg-fill{{height:100%;border-radius:3px}}
.reg-pct{{display:flex;justify-content:space-between;font-size:10px;font-family:var(--mono)}}
/* CONTRACT CARDS */
.contract-grid{{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:4px}}
.cc{{padding:10px 14px;background:var(--s2);border-radius:7px;border:1px solid var(--border)}}
.cc-t{{font-size:10px;color:var(--text2);margin-bottom:4px}}
.cc-n{{font-family:var(--mono);font-size:22px;font-weight:600}}
/* NOTE */
.note{{font-size:10px;color:var(--text3);margin-top:8px;line-height:1.6}}
/* CSV DOWNLOAD */
.btn-csv{{padding:4px 11px;border:1px solid rgba(0,200,240,.45);border-radius:5px;background:rgba(0,200,240,.1);color:var(--accent);font-family:var(--font);font-size:11px;font-weight:500;cursor:pointer;transition:all .15s;display:inline-flex;align-items:center;gap:5px;white-space:nowrap}}
.btn-csv:hover{{background:var(--accent);color:#000;border-color:var(--accent)}}
@media(max-width:960px){{.g4{{grid-template-columns:1fr 1fr}}.g3{{grid-template-columns:1fr}}.g21,.g12{{grid-template-columns:1fr}}}}
</style>
</head>
<body>
<div class="header">
  <div class="header-left">
    <div class="logo">⚡</div>
    <div class="h-title">
      <h1>電力取引モニター</h1>
      <p>電力・ガス取引監視等委員会 — 小売電気事業者月次実績</p>
    </div>
  </div>
  <div class="header-right">
    <button class="btn-csv" onclick="downloadCSV()" title="全時系列データをCSVでダウンロード（Excel対応 UTF-8 BOM付き）">⬇ CSVダウンロード</button>
    <span class="tag" id="tag-period">loading...</span>
    <span class="tag">出所: EGC</span>
    <span class="dot-live"><span class="dot"></span>最新</span>
  </div>
</div>
<div class="nav">
  <button class="nb active" onclick="showPage('overview',this)">概要</button>
  <button class="nb" onclick="showPage('price',this)">単価推移</button>
  <button class="nb" onclick="showPage('volume',this)">販売量・内訳</button>
  <button class="nb" onclick="showPage('share',this)">市場シェア</button>
  <button class="nb" onclick="showPage('regional',this)">地域別</button>
  <button class="nb" onclick="showPage('regulated',this)">規制料金比率</button>
  <button class="nb" onclick="showPage('switching',this)">契約変更</button>
</div>

<!-- ═══════════ OVERVIEW ═══════════ -->
<div class="page active" id="overview">
  <div class="g4">
    <div class="card">
      <div class="card-hd"><span class="ct">みなし単価</span><span class="badge bb">全国合計</span></div>
      <div class="kv cm" id="kpi-m">--<span class="ku">円/kWh</span></div>
      <div class="kc" id="kpi-m-sub" style="color:var(--text2)"></div>
      <div class="kl">みなし小売 加重平均</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力単価</span><span class="badge bo">全国合計</span></div>
      <div class="kv cs" id="kpi-s">--<span class="ku">円/kWh</span></div>
      <div class="kc" id="kpi-s-sub" style="color:var(--text2)"></div>
      <div class="kl">新電力 加重平均</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力シェア</span><span class="badge bg">販売量比</span></div>
      <div class="kv cs" id="kpi-share">--<span class="ku">%</span></div>
      <div class="kc" id="kpi-share-sub" style="color:var(--text2)"></div>
      <div class="kl">2016年4月時点: 5.2%</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">価格差</span><span class="badge bv">新電力−みなし</span></div>
      <div class="kv" id="kpi-diff" style="color:var(--accent3)">--<span class="ku">円/kWh</span></div>
      <div class="kc" id="kpi-diff-sub" style="color:var(--text2)"></div>
      <div class="kl">ピーク: +5.56円 (2023年2月)</div>
    </div>
  </div>

  <div class="g21">
    <div class="card">
      <div class="card-hd">
        <span class="ct">全国平均単価 — 月次推移</span>
        <div style="display:flex;align-items:center;gap:10px">
          <div class="legend">
            <div class="li"><div class="ld" style="background:var(--minashi)"></div>みなし</div>
            <div class="li"><div class="ld" style="background:var(--shin)"></div>新電力</div>
          </div>
          <div class="range">
            <button class="rb" onclick="updateRange(24,this)">2年</button>
            <button class="rb" onclick="updateRange(48,this)">4年</button>
            <button class="rb active" onclick="updateRange(0,this)">全期間</button>
          </div>
        </div>
      </div>
      <svg id="price-main-svg" height="210" viewBox="0 0 640 210"></svg>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">販売量シェア（最新月）</span><span class="badge bb">MWh比</span></div>
      <div class="share-big">
        <div class="share-col">
          <div class="share-n cm" id="ov-m-pct">--</div>
          <div style="font-size:14px;color:var(--minashi);margin-top:2px">%</div>
          <div class="share-l">みなし小売</div>
          <div style="font-family:var(--mono);font-size:13px;margin-top:6px;color:var(--text2)" id="ov-m-mwh">-- M MWh</div>
        </div>
        <div class="share-col">
          <div class="share-n cs" id="ov-s-pct">--</div>
          <div style="font-size:14px;color:var(--shin);margin-top:2px">%</div>
          <div class="share-l">新電力</div>
          <div style="font-family:var(--mono);font-size:13px;margin-top:6px;color:var(--text2)" id="ov-s-mwh">-- M MWh</div>
        </div>
      </div>
      <div class="share-bar" style="margin-top:16px">
        <div class="share-fill" id="ov-share-fill" style="width:80%"></div>
      </div>
      <div class="div"></div>
      <div class="card-hd"><span class="ct">スイッチング（今月）</span></div>
      <div style="font-size:12px;color:var(--text2);margin-top:2px">みなし → 新電力</div>
      <div style="font-family:var(--mono);font-size:20px;color:var(--shin)" id="ov-sw">--</div>
      <div style="font-size:10px;color:var(--text3);margin-top:2px">件/月</div>
    </div>
  </div>

  <div class="g3">
    <div class="card">
      <div class="card-hd"><span class="ct">地域別 合計単価（最新月）</span><span class="badge bb">円/kWh</span></div>
      <svg id="ov-regional-svg" height="170" viewBox="0 0 280 170"></svg>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">電圧別単価 比較（最新月）</span><span class="badge bo">みなし vs 新電力</span></div>
      <svg id="ov-voltage-svg" height="170" viewBox="0 0 280 170"></svg>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">規制料金比率（全国）</span><span class="badge bg">低圧 経過措置</span></div>
      <div style="margin-top:8px">
        <div style="font-size:11px;color:var(--text2);margin-bottom:6px">電灯（低圧電灯）</div>
        <div class="share-bar"><div class="share-fill" id="ov-reg-d-free" style="width:0%;background:var(--green)"></div></div>
        <div style="display:flex;justify-content:space-between;font-size:11px;margin-top:4px">
          <span style="color:var(--green)">自由料金 <strong id="ov-reg-d-fp">--%</strong></span>
          <span style="color:var(--yellow)">規制料金 <strong id="ov-reg-d-rp">--%</strong></span>
        </div>
        <div style="font-size:11px;color:var(--text2);margin:12px 0 6px">電力（低圧電力）</div>
        <div class="share-bar"><div class="share-fill" id="ov-reg-e-free" style="width:0%;background:var(--green)"></div></div>
        <div style="display:flex;justify-content:space-between;font-size:11px;margin-top:4px">
          <span style="color:var(--green)">自由料金 <strong id="ov-reg-e-fp">--%</strong></span>
          <span style="color:var(--yellow)">規制料金 <strong id="ov-reg-e-rp">--%</strong></span>
        </div>
      </div>
    </div>
  </div>
</div>

<!-- ═══════════ PRICE ═══════════ -->
<div class="page" id="price">
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">全国平均単価 — 全期間月次推移</span>
      <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap">
        <div class="legend">
          <div class="li"><div class="ld" style="background:var(--minashi)"></div>みなし</div>
          <div class="li"><div class="ld" style="background:var(--shin)"></div>新電力</div>
          <div class="li"><div class="ld" style="background:rgba(255,101,53,.4)"></div>差（新電力−みなし）</div>
        </div>
        <div class="range">
          <button class="rb" onclick="updateRangeFull(24,this)">2年</button>
          <button class="rb" onclick="updateRangeFull(48,this)">4年</button>
          <button class="rb active" onclick="updateRangeFull(0,this)">全期間</button>
        </div>
      </div>
    </div>
    <svg id="price-full-svg" height="280" viewBox="0 0 900 280"></svg>
    <p class="note">※ 全国合計ベースの加重平均単価（販売額千円÷販売電力量MWh）。新フォーマット適用前（〜2024年4月）は既存集計データ、以降は月次Excelから自動計算。</p>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">価格差トレンド（新電力−みなし）</span><span class="badge bv">円/kWh</span></div>
      <svg id="diff-full-svg" height="200" viewBox="0 0 420 200"></svg>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">直近24ヶ月 詳細</span><span class="badge bb">最新2年</span></div>
      <div class="tw" style="max-height:240px;overflow-y:auto">
        <table id="recent-table"></table>
      </div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd">
        <span class="ct">電圧別単価 経年推移 — みなし小売</span><span class="badge bb">円/kWh</span>
        <div class="legend" style="gap:8px">
          <div class="li"><div class="ld" style="background:#7986cb"></div>特高</div>
          <div class="li"><div class="ld" style="background:#4db6ac"></div>高圧</div>
          <div class="li"><div class="ld" style="background:#ffb74d"></div>電灯</div>
          <div class="li"><div class="ld" style="background:#f06292"></div>電力</div>
        </div>
      </div>
      <svg id="price-m-ts-svg" height="200" viewBox="0 0 420 200"></svg>
    </div>
    <div class="card">
      <div class="card-hd">
        <span class="ct">電圧別単価 経年推移 — 新電力</span><span class="badge bo">円/kWh</span>
        <div class="legend" style="gap:8px">
          <div class="li"><div class="ld" style="background:#7986cb"></div>特高</div>
          <div class="li"><div class="ld" style="background:#4db6ac"></div>高圧</div>
          <div class="li"><div class="ld" style="background:#ffb74d"></div>電灯</div>
          <div class="li"><div class="ld" style="background:#f06292"></div>電力</div>
        </div>
      </div>
      <svg id="price-s-ts-svg" height="200" viewBox="0 0 420 200"></svg>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">みなし小売 — 電圧別単価（最新月）</span><span class="badge bb">円/kWh</span></div>
      <svg id="price-m-svg" height="160" viewBox="0 0 380 160"></svg>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 — 電圧別単価（最新月）</span><span class="badge bo">円/kWh</span></div>
      <svg id="price-s-svg" height="160" viewBox="0 0 380 160"></svg>
    </div>
  </div>
</div>

<!--<!-- ═══════════ VOLUME ═══════════ -->
<div class="page" id="volume">
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">みなし小売 — 電圧別販売量</span><span class="badge bb">百万MWh・最新月</span></div>
      <svg id="vol-m-svg" height="200" viewBox="0 0 380 200"></svg>
      <div class="vol-bar-wrap" id="vol-m-bars"></div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 — 電圧別販売量</span><span class="badge bo">百万MWh・最新月</span></div>
      <svg id="vol-s-svg" height="200" viewBox="0 0 380 200"></svg>
      <div class="vol-bar-wrap" id="vol-s-bars"></div>
    </div>
  </div>
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">総販売量 経年推移 — みなし vs 新電力</span>
      <div class="legend">
        <div class="li"><div class="ld" style="background:var(--minashi)"></div>みなし合計</div>
        <div class="li"><div class="ld" style="background:var(--shin)"></div>新電力合計</div>
      </div>
    </div>
    <svg id="vol-ts-svg" height="200" viewBox="0 0 900 200"></svg>
    <p class="note">※ 月次Excelを追加するたびに自動で蓄積されます。</p>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd">
        <span class="ct">電圧別販売量 経年推移 — みなし小売</span>
        <div class="legend" style="gap:8px">
          <div class="li"><div class="ld" style="background:#7986cb"></div>特高</div>
          <div class="li"><div class="ld" style="background:#4db6ac"></div>高圧</div>
          <div class="li"><div class="ld" style="background:#ffb74d"></div>電灯</div>
          <div class="li"><div class="ld" style="background:#f06292"></div>電力</div>
        </div>
      </div>
      <svg id="vol-m-ts-svg" height="200" viewBox="0 0 420 200"></svg>
    </div>
    <div class="card">
      <div class="card-hd">
        <span class="ct">電圧別販売量 経年推移 — 新電力</span>
        <div class="legend" style="gap:8px">
          <div class="li"><div class="ld" style="background:#7986cb"></div>特高</div>
          <div class="li"><div class="ld" style="background:#4db6ac"></div>高圧</div>
          <div class="li"><div class="ld" style="background:#ffb74d"></div>電灯</div>
          <div class="li"><div class="ld" style="background:#f06292"></div>電力</div>
        </div>
      </div>
      <svg id="vol-s-ts-svg" height="200" viewBox="0 0 420 200"></svg>
    </div>
  </div>
</div>

<!-- ═══════════ SHARE ═══════════ -->
<div class="page" id="share">
  <div class="g4">
    <div class="card">
      <div class="card-hd"><span class="ct">みなし シェア</span></div>
      <div class="kv cm" id="sh-m-pct">--<span class="ku">%</span></div>
      <div class="kl" id="sh-m-mwh"></div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 シェア</span></div>
      <div class="kv cs" id="sh-s-pct">--<span class="ku">%</span></div>
      <div class="kl" id="sh-s-mwh"></div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">みなし 総量</span></div>
      <div class="kv cm" id="sh-m-total">--<span class="ku">MWh</span></div>
      <div class="kl">百万MWh/月</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 総量</span></div>
      <div class="kv cs" id="sh-s-total">--<span class="ku">MWh</span></div>
      <div class="kl">百万MWh/月</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">市場シェア推移</span><span class="badge bb">販売量MWh比</span></div>
      <svg id="share-ts-svg" height="240" viewBox="0 0 420 240"></svg>
      <p class="note">※ データ点が少ない場合は取得済み月のみ表示。月次更新のたびに自動で点が増えます。</p>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">地域別 みなし vs 新電力 販売量（最新月）</span><span class="badge bo">百万MWh</span></div>
      <svg id="share-regional-svg" height="240" viewBox="0 0 420 240"></svg>
    </div>
  </div>
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">エリア別 新電力シェア推移</span><span class="badge bb">%</span>
      <div class="legend" style="gap:6px;flex-wrap:wrap">
        <div class="li"><div class="ld" style="background:#7986cb"></div>北海道</div>
        <div class="li"><div class="ld" style="background:#4db6ac"></div>東北</div>
        <div class="li"><div class="ld" style="background:#4fc3f7"></div>東京</div>
        <div class="li"><div class="ld" style="background:#ffb74d"></div>中部</div>
        <div class="li"><div class="ld" style="background:#80cbc4"></div>北陸</div>
        <div class="li"><div class="ld" style="background:#ce93d8"></div>関西</div>
        <div class="li"><div class="ld" style="background:#90a4ae"></div>中国</div>
        <div class="li"><div class="ld" style="background:#a5d6a7"></div>四国</div>
        <div class="li"><div class="ld" style="background:#ff8a65"></div>九州</div>
        <div class="li"><div class="ld" style="background:#f06292"></div>沖縄</div>
      </div>
    </div>
    <svg id="share-area-pct-svg" height="240" viewBox="0 0 900 240"></svg>
  </div>
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">エリア別 総販売量 推移</span><span class="badge bb">百万MWh</span>
      <div class="legend" style="gap:6px;flex-wrap:wrap">
        <div class="li"><div class="ld" style="background:#7986cb"></div>北海道</div>
        <div class="li"><div class="ld" style="background:#4db6ac"></div>東北</div>
        <div class="li"><div class="ld" style="background:#4fc3f7"></div>東京</div>
        <div class="li"><div class="ld" style="background:#ffb74d"></div>中部</div>
        <div class="li"><div class="ld" style="background:#80cbc4"></div>北陸</div>
        <div class="li"><div class="ld" style="background:#ce93d8"></div>関西</div>
        <div class="li"><div class="ld" style="background:#90a4ae"></div>中国</div>
        <div class="li"><div class="ld" style="background:#a5d6a7"></div>四国</div>
        <div class="li"><div class="ld" style="background:#ff8a65"></div>九州</div>
        <div class="li"><div class="ld" style="background:#f06292"></div>沖縄</div>
      </div>
    </div>
    <svg id="share-area-mwh-svg" height="240" viewBox="0 0 900 240"></svg>
  </div>
</div>

<!-- ═══════════ REGIONAL ═══════════ -->
<div class="page" id="regional">
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">地域別 合計単価（最新月）</span><span class="badge bb">円/kWh</span></div>
      <svg id="reg-h-svg" height="290" viewBox="0 0 400 290"></svg>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">地域別 みなし vs 新電力 MWh比率</span><span class="badge bo">構成比</span></div>
      <svg id="reg-stack-svg" height="290" viewBox="0 0 400 290"></svg>
    </div>
  </div>
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">地域別 合計単価 推移</span><span class="badge bb">円/kWh</span>
      <div class="legend" style="gap:6px;flex-wrap:wrap">
        <div class="li"><div class="ld" style="background:#7986cb"></div>北海道</div>
        <div class="li"><div class="ld" style="background:#4db6ac"></div>東北</div>
        <div class="li"><div class="ld" style="background:#4fc3f7"></div>東京</div>
        <div class="li"><div class="ld" style="background:#ffb74d"></div>中部</div>
        <div class="li"><div class="ld" style="background:#80cbc4"></div>北陸</div>
        <div class="li"><div class="ld" style="background:#ce93d8"></div>関西</div>
        <div class="li"><div class="ld" style="background:#90a4ae"></div>中国</div>
        <div class="li"><div class="ld" style="background:#a5d6a7"></div>四国</div>
        <div class="li"><div class="ld" style="background:#ff8a65"></div>九州</div>
        <div class="li"><div class="ld" style="background:#f06292"></div>沖縄</div>
      </div>
    </div>
    <svg id="reg-price-ts-svg" height="260" viewBox="0 0 900 260"></svg>
  </div>
  <div class="gf card">
    <div class="card-hd"><span class="ct">地域別 詳細テーブル（最新月）</span><span class="badge bg">全エリア</span></div>
    <div class="tw"><table id="regional-table"></table></div>
  </div>
</div>

<!-- ═══════════ REGULATED ═══════════ -->
<div class="page" id="regulated">
  <div class="gf card">
    <div class="card-hd"><span class="ct">みなし小売 低圧 — 自由料金 vs 経過措置料金 比率（最新月）</span><span class="badge bg">地域別</span></div>
    <div class="legend" style="margin-top:4px">
      <div class="li"><div class="ld" style="background:var(--green)"></div>自由料金（規制外）</div>
      <div class="li"><div class="ld" style="background:var(--yellow)"></div>経過措置料金（規制）</div>
    </div>
    <div class="div"></div>
    <div class="g2">
      <div>
        <div style="font-size:11px;font-weight:500;color:var(--text2);margin-bottom:10px;text-transform:uppercase;letter-spacing:.06em">低圧 電灯</div>
        <div class="reg-grid" id="reg-grid-d"></div>
      </div>
      <div>
        <div style="font-size:11px;font-weight:500;color:var(--text2);margin-bottom:10px;text-transform:uppercase;letter-spacing:.06em">低圧 電力</div>
        <div class="reg-grid" id="reg-grid-e"></div>
      </div>
    </div>
  </div>
  <div class="gf card">
    <div class="card-hd"><span class="ct">地域別 規制料金比率 チャート</span><span class="badge bv">低圧電灯</span></div>
    <svg id="reg-chart-svg" height="200" viewBox="0 0 900 200"></svg>
  </div>
</div>

<!-- ═══════════ SWITCHING ═══════════ -->
<div class="page" id="switching">
  <div class="g4">
    <div class="card">
      <div class="card-hd"><span class="ct">みなし 新規</span><span class="badge bb">件/月</span></div>
      <div class="kv cm" id="sw-mn">--</div>
      <div class="kl">再点＋新設</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">みなし 解約</span><span class="badge bo">件/月</span></div>
      <div class="kv" id="sw-mc" style="color:var(--red)">--</div>
      <div class="kl">廃止＋撤去</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 新規</span><span class="badge bg">件/月</span></div>
      <div class="kv cs" id="sw-sn">--</div>
      <div class="kl">再点＋新設</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 解約</span><span class="badge bo">件/月</span></div>
      <div class="kv" id="sw-sc" style="color:var(--red)">--</div>
      <div class="kl">廃止＋撤去</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">スイッチング フロー（最新月）</span><span class="badge bb">件</span></div>
      <div style="margin-top:8px">
        <div class="sw-row">
          <div class="sw-from" style="background:rgba(79,195,247,.1);color:var(--minashi)">みなし</div>
          <div class="sw-arrow">→</div>
          <div class="sw-to" style="background:rgba(255,138,101,.1);color:var(--shin)">新電力</div>
          <div class="sw-n cs" id="sw-m2s">--</div>
        </div>
        <div class="sw-row">
          <div class="sw-from" style="background:rgba(255,138,101,.1);color:var(--shin)">新電力</div>
          <div class="sw-arrow">→</div>
          <div class="sw-to" style="background:rgba(79,195,247,.1);color:var(--minashi)">みなし</div>
          <div class="sw-n cm" id="sw-s2m">--</div>
        </div>
        <div class="sw-row">
          <div class="sw-from" style="background:rgba(255,138,101,.1);color:var(--shin)">新電力</div>
          <div class="sw-arrow">→</div>
          <div class="sw-to" style="background:rgba(255,138,101,.1);color:var(--shin)">新電力</div>
          <div class="sw-n" style="color:var(--text2)" id="sw-s2s">--</div>
        </div>
      </div>
      <div class="div"></div>
      <div style="font-size:11px;color:var(--text2)">純スイッチング（みなし→新電力 マイナス 新電力→みなし）</div>
      <div style="font-family:var(--mono);font-size:20px;margin-top:4px;color:var(--shin)" id="sw-net">--</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">地域別 スイッチング（みなし→新電力）</span><span class="badge bg">件</span></div>
      <svg id="sw-regional-svg" height="240" viewBox="0 0 380 240"></svg>
    </div>
  </div>
  <div class="g2" style="margin-top:12px">
    <div class="card">
      <div class="card-hd"><span class="ct">みなし 新規・解約の経年推移</span><span class="badge bb">件/月</span></div>
      <svg id="sw-minashi-ts-svg" width="100%" height="200" viewBox="0 0 420 200"></svg>
      <div style="display:flex;gap:16px;margin-top:4px;font-size:11px">
        <span style="color:var(--minashi)">── 新規</span>
        <span style="color:#ef9a9a">── 解約</span>
      </div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 新規・解約の経年推移</span><span class="badge bg">件/月</span></div>
      <svg id="sw-shin-ts-svg" width="100%" height="200" viewBox="0 0 420 200"></svg>
      <div style="display:flex;gap:16px;margin-top:4px;font-size:11px">
        <span style="color:var(--shin)">── 新規</span>
        <span style="color:#a5d6a7">── 解約</span>
      </div>
    </div>
  </div>
  <div style="margin-top:12px">
    <div class="card">
      <div class="card-hd"><span class="ct">スイッチング件数の経年推移</span><span class="badge bo">件/月</span></div>
      <svg id="sw-ts-svg" width="100%" height="200" viewBox="0 0 900 200"></svg>
      <div style="display:flex;gap:16px;margin-top:4px;font-size:11px">
        <span style="color:#ff6535">── みなし→新電力</span>
        <span style="color:var(--minashi)">── 新電力→みなし</span>
        <span style="color:#ff8a65">── 純スイッチング</span>
      </div>
    </div>
  </div>
</div>
<!-- TOOLTIP -->
<div class="tt" id="tooltip">
  <div class="ttl" id="tt-l"></div>
  <div class="ttr"><span class="ttk">みなし</span><span class="ttv cm" id="tt-m"></span></div>
  <div class="ttr"><span class="ttk">新電力</span><span class="ttv cs" id="tt-s"></span></div>
  <div class="ttr"><span class="ttk">差</span><span class="ttv" id="tt-d"></span></div>
</div>

<script>
// ═══════ DATA (generated by update_dashboard.py) ═══════
const PRICE_TS     = {price_ts_json};
const SHARE_TS     = {share_ts_json};
const VOL_TS       = {vol_ts_json};
const VOL_PRICE_TS = {vol_price_ts_json};
const REGIONAL_TS  = {regional_ts_json};
const REGULATED_TS = {regulated_ts_json};
const CONTRACTS_TS = {contracts_ts_json};
const SWITCHING_TS = {switching_ts_json};
const LATEST       = {latest_json};
const META         = {meta_json};

// ═══════ SVG HELPERS ═══════
function svgEl(tag, a={{}}){{
  const el=document.createElementNS('http://www.w3.org/2000/svg',tag);
  for(const[k,v]of Object.entries(a))el.setAttribute(k,v);
  return el;
}}
function defs(svg){{
  let d=svg.querySelector('defs');
  if(!d){{d=svgEl('defs');svg.insertBefore(d,svg.firstChild)}}
  return d;
}}
function linGrad(svg,id,c1,c2,horiz=false){{
  const g=svgEl('linearGradient',{{id,x1:'0',y1:'0',x2:horiz?'1':'0',y2:horiz?'0':'1'}});
  g.appendChild(svgEl('stop',{{'offset':'0%','stop-color':c1}}));
  g.appendChild(svgEl('stop',{{'offset':'100%','stop-color':c2}}));
  defs(svg).appendChild(g);
}}
const tt=document.getElementById('tooltip');
function showTT(e,label,m,s,d){{
  document.getElementById('tt-l').textContent=label;
  document.getElementById('tt-m').textContent=m!=null?m.toFixed(2)+' 円/kWh':'-';
  document.getElementById('tt-s').textContent=s!=null?s.toFixed(2)+' 円/kWh':'-';
  const td=document.getElementById('tt-d');
  td.textContent=d!=null?(d>=0?'+':'')+d.toFixed(2)+' 円/kWh':'-';
  td.style.color=d>=0?'var(--accent2)':'var(--green)';
  tt.style.left=(e.clientX+14)+'px';
  tt.style.top=(e.clientY-20)+'px';
  tt.classList.add('show');
}}
function hideTT(){{tt.classList.remove('show')}}

// ═══════ LINE CHART ═══════
function drawLineChart(svgId,data,W,H,showDiff=true){{
  const svg=document.getElementById(svgId);
  if(!svg)return;
  svg.innerHTML='';
  svg.setAttribute('viewBox',`0 0 ${{W}} ${{H}}`);
  const pl=38,pr=10,pt=10,pb=26;
  const w=W-pl-pr,h=H-pt-pb,n=data.length;
  if(n<2)return;
  const all=data.flatMap(d=>[d.minashi,d.shin]);
  const mn=Math.floor(Math.min(...all))-1,mx=Math.ceil(Math.max(...all))+2;
  const sx=i=>pl+w*i/(n-1);
  const sy=v=>pt+h*(1-(v-mn)/(mx-mn));
  // Grid
  for(let i=0;i<=5;i++){{
    const yv=mn+(mx-mn)*i/5,yp=sy(yv);
    svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#1e2d45','stroke-width':'0.5'}}));
    const t=svgEl('text',{{x:pl-4,y:yp+3.5,fill:'#3d5470','font-size':'9','text-anchor':'end','font-family':'JetBrains Mono'}});
    t.textContent=yv.toFixed(0);svg.appendChild(t);
  }}
  // X labels
  const le=Math.ceil(n/14);
  data.forEach((d,i)=>{{
    if(i%le===0){{
      const t=svgEl('text',{{x:sx(i),y:H-5,fill:'#3d5470','font-size':'8','text-anchor':'middle','font-family':'Noto Sans JP'}});
      t.textContent=d.label;svg.appendChild(t);
    }}
  }});
  if(showDiff){{
    const top=data.map((d,i)=>`${{sx(i).toFixed(1)}},${{sy(d.shin).toFixed(1)}}`).join(' ');
    const bot=[...data].reverse().map((d,i)=>`${{sx(n-1-i).toFixed(1)}},${{sy(d.minashi).toFixed(1)}}`).join(' ');
    svg.appendChild(svgEl('polygon',{{points:top+' '+bot,fill:'rgba(255,101,53,.1)'}}));
  }}
  [['minashi','#4fc3f7'],['shin','#ff8a65']].forEach(([key,col])=>{{
    const pts=data.map((d,i)=>`${{sx(i).toFixed(1)}},${{sy(d[key]).toFixed(1)}}`).join(' ');
    svg.appendChild(svgEl('polyline',{{points:pts,fill:'none',stroke:col,'stroke-width':'1.8','stroke-linejoin':'round'}}));
  }});
  // Latest dot
  const last=data[n-1];
  svg.appendChild(svgEl('circle',{{cx:sx(n-1),cy:sy(last.minashi),r:'3',fill:'#4fc3f7'}}));
  svg.appendChild(svgEl('circle',{{cx:sx(n-1),cy:sy(last.shin),r:'3',fill:'#ff8a65'}}));
  // Hover
  data.forEach((d,i)=>{{
    const x=sx(i);
    const vl=svgEl('line',{{x1:x,x2:x,y1:pt,y2:pt+h,stroke:'rgba(255,255,255,.06)','stroke-width':'1'}});
    svg.appendChild(vl);
    const hit=svgEl('rect',{{x:x-5,y:pt,width:10,height:h,fill:'transparent',cursor:'crosshair'}});
    hit.addEventListener('mousemove',e=>showTT(e,d.label,d.minashi,d.shin,d.diff));
    hit.addEventListener('mouseleave',hideTT);
    svg.appendChild(hit);
  }});
}}

// ═══════ DIFF CHART ═══════
function drawDiffChart(svgId,data,W,H){{
  const svg=document.getElementById(svgId);
  if(!svg)return;
  svg.innerHTML='';
  const pl=32,pr=8,pt=12,pb=22;
  const w=W-pl-pr,h=H-pt-pb,n=data.length;
  const diffs=data.map(d=>d.diff);
  const mn=Math.min(...diffs)-.5,mx=Math.max(...diffs)+.5;
  const sx=i=>pl+w*i/(n-1);
  const sy=v=>pt+h*(1-(v-mn)/(mx-mn));
  const z=sy(0);
  svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:z,y2:z,stroke:'#2a3d56','stroke-width':'1','stroke-dasharray':'3,3'}}));
  for(let i=0;i<n-1;i++){{
    const x1=sx(i),x2=sx(i+1),y1=sy(data[i].diff),y2=sy(data[i+1].diff);
    svg.appendChild(svgEl('polygon',{{points:`${{x1}},${{y1}} ${{x2}},${{y2}} ${{x2}},${{z}} ${{x1}},${{z}}`,fill:data[i].diff>=0?'rgba(255,101,53,.2)':'rgba(0,230,118,.2)'}}));
  }}
  const pts=data.map((d,i)=>`${{sx(i).toFixed(1)}},${{sy(d.diff).toFixed(1)}}`).join(' ');
  svg.appendChild(svgEl('polyline',{{points:pts,fill:'none',stroke:'#ff8a65','stroke-width':'1.5','stroke-linejoin':'round'}}));
  [Math.ceil(mx),0,Math.floor(mn)].forEach(v=>{{
    const yp=sy(v);
    const t=svgEl('text',{{x:pl-3,y:yp+3,fill:'#3d5470','font-size':'8','text-anchor':'end','font-family':'JetBrains Mono'}});
    t.textContent=(v>0?'+':'')+v;svg.appendChild(t);
  }});
  const le=Math.ceil(n/12);
  data.forEach((d,i)=>{{
    if(i%le===0){{
      const t=svgEl('text',{{x:sx(i),y:H-5,fill:'#3d5470','font-size':'8','text-anchor':'middle'}});
      t.textContent=d.label;svg.appendChild(t);
    }}
  }});
}}

// ═══════ DONUT ═══════
function drawDonut(svgId,segments,W,H,cx,cy,r){{
  const svg=document.getElementById(svgId);
  if(!svg)return;
  svg.innerHTML='';
  const total=segments.reduce((a,b)=>a+b.val,0);
  let angle=-Math.PI/2;
  segments.forEach(s=>{{
    const sl=2*Math.PI*s.val/total;
    const x1=cx+r*Math.cos(angle),y1=cy+r*Math.sin(angle);
    const x2=cx+r*Math.cos(angle+sl),y2=cy+r*Math.sin(angle+sl);
    const lg=sl>Math.PI?1:0;
    const d=`M${{cx}},${{cy}} L${{x1.toFixed(1)}},${{y1.toFixed(1)}} A${{r}},${{r}} 0 ${{lg}},1 ${{x2.toFixed(1)}},${{y2.toFixed(1)}} Z`;
    svg.appendChild(svgEl('path',{{d,fill:s.color,opacity:'0.85',stroke:'#09101f','stroke-width':'2'}}));
    // label
    const ma=angle+sl/2,lx=cx+(r+22)*Math.cos(ma),ly=cy+(r+22)*Math.sin(ma);
    if(sl>0.2){{
      const pct=Math.round(s.val/total*100);
      const t=svgEl('text',{{x:lx.toFixed(1),y:ly.toFixed(1),fill:s.color,'font-size':'9','text-anchor':'middle','font-family':'JetBrains Mono','font-weight':'600'}});
      t.textContent=pct+'%';svg.appendChild(t);
    }}
    angle+=sl;
  }});
  svg.appendChild(svgEl('circle',{{cx,cy,r:'30',fill:'var(--surface)'}}));
}}

// ═══════ H-BAR ═══════
function drawHBar(svgId,items,W,H,color='#00c8f0'){{
  const svg=document.getElementById(svgId);
  if(!svg)return;
  svg.innerHTML='';
  const pl=58,pr=60,pt=8,pb=8;
  const w=W-pl-pr,h=H-pt-pb;
  const rh=h/items.length;
  const mx=Math.max(...items.map(d=>d.val))*1.1;
  items.forEach((d,i)=>{{
    const y=pt+rh*i+rh*.2,bh=rh*.6,bw=w*d.val/mx;
    const gid=`hb${{svgId}}${{i}}`;
    linGrad(svg,gid,color,'rgba(0,100,150,.4)',true);
    svg.appendChild(svgEl('rect',{{x:pl,y,width:bw.toFixed(1),height:bh,fill:`url(#${{gid}})`,rx:'2'}}));
    const al=svgEl('text',{{x:pl-4,y:y+bh/2+4,fill:'#7a93b4','font-size':'11','text-anchor':'end','font-family':'Noto Sans JP'}});
    al.textContent=d.label;svg.appendChild(al);
    const vl=svgEl('text',{{x:pl+bw+6,y:y+bh/2+4,fill:'#e2e8f0','font-size':'11','font-family':'JetBrains Mono','font-weight':'600'}});
    vl.textContent=typeof d.val==='number'&&d.val<100?d.val.toFixed(2):d.val.toLocaleString();
    svg.appendChild(vl);
  }});
}}

// ═══════ V-GROUPED BAR ═══════
function drawGroupedBar(svgId,groups,keys,colors,W,H){{
  const svg=document.getElementById(svgId);
  if(!svg)return;
  svg.innerHTML='';
  const pl=10,pr=10,pt=20,pb=24;
  const w=W-pl-pr,h=H-pt-pb,n=groups.length,nk=keys.length;
  const all=groups.flatMap(g=>keys.map(k=>g[k]||0));
  const mx=Math.max(...all)*1.12;
  const gw=w/n,bw=gw*.8/nk;
  // grid
  [0,.25,.5,.75,1].forEach(f=>{{
    const yv=mx*f,yp=pt+h*(1-f);
    svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#1e2d45','stroke-width':'0.5'}}));
    const t=svgEl('text',{{x:pl,y:yp-2,fill:'#3d5470','font-size':'8','font-family':'JetBrains Mono'}});
    t.textContent=yv.toFixed(1);svg.appendChild(t);
  }});
  groups.forEach((g,i)=>{{
    const gx=pl+gw*i;
    keys.forEach((k,ki)=>{{
      const bx=gx+gw*.1+ki*(bw+1);
      const bh=h*(g[k]||0)/mx;
      const by=pt+h-bh;
      svg.appendChild(svgEl('rect',{{x:bx.toFixed(1),y:by.toFixed(1),width:bw.toFixed(1),height:bh.toFixed(1),fill:colors[ki],opacity:'0.85',rx:'1'}}));
    }});
    const at=svgEl('text',{{x:(gx+gw/2).toFixed(1),y:H-7,fill:'#7a93b4','font-size':'9','text-anchor':'middle','font-family':'Noto Sans JP'}});
    at.textContent=g.label;svg.appendChild(at);
  }});
}}

// ═══════ STACKED BAR (horizontal) ═══════
function drawStackedHBar(svgId,items,W,H){{
  const svg=document.getElementById(svgId);
  if(!svg)return;
  svg.innerHTML='';
  const pl=58,pr=60,pt=8,pb=8;
  const w=W-pl-pr,h=H-pt-pb,rh=h/items.length;
  items.forEach((d,i)=>{{
    const y=pt+rh*i+rh*.2,bh=rh*.6;
    const total=d.m+d.s;
    const mw=w*d.m/total,sw=w*d.s/total;
    svg.appendChild(svgEl('rect',{{x:pl,y,width:mw.toFixed(1),height:bh,fill:'rgba(79,195,247,.7)',rx:'2 0 0 2'}}));
    svg.appendChild(svgEl('rect',{{x:(pl+mw).toFixed(1),y,width:sw.toFixed(1),height:bh,fill:'rgba(255,138,101,.7)',rx:'0 2 2 0'}}));
    const al=svgEl('text',{{x:pl-4,y:y+bh/2+4,fill:'#7a93b4','font-size':'10','text-anchor':'end','font-family':'Noto Sans JP'}});
    al.textContent=d.label;svg.appendChild(al);
    if(mw>24){{const t=svgEl('text',{{x:(pl+mw/2).toFixed(1),y:y+bh/2+4,fill:'white','font-size':'9','text-anchor':'middle','font-family':'JetBrains Mono'}});t.textContent=(d.m/total*100).toFixed(0)+'%';svg.appendChild(t);}}
    if(sw>24){{const t=svgEl('text',{{x:(pl+mw+sw/2).toFixed(1),y:y+bh/2+4,fill:'white','font-size':'9','text-anchor':'middle','font-family':'JetBrains Mono'}});t.textContent=(d.s/total*100).toFixed(0)+'%';svg.appendChild(t);}}
    const vl=svgEl('text',{{x:pl+w+5,y:y+bh/2+4,fill:'#7a93b4','font-size':'9','font-family':'JetBrains Mono'}});
    vl.textContent=(total/1).toFixed(2)+'M';svg.appendChild(vl);
  }});
}}

// ═══════ KPI INIT ═══════
function initKPIs(){{
  // ヘッダーに最新月を表示
  const latestMonthStr = LATEST.label_full || META.last_updated;
  document.getElementById('tag-period').textContent='最新データ: '+META.last_updated;
  // 「最新月」ラベルを「最新月（YYYY年M月）」に書き換え
  document.querySelectorAll('.ct, .card-title, .tab-section-title').forEach(el => {{
    if(el.textContent.includes('最新月')) {{
      el.textContent = el.textContent.replace('最新月', '最新月（'+latestMonthStr+'）');
    }}
  }});
  const L=LATEST;
  const fmt=v=>v.toFixed(2);
  document.getElementById('kpi-m').innerHTML=`${{fmt(L.minashi)}}<span class="ku">円/kWh</span>`;
  document.getElementById('kpi-s').innerHTML=`${{fmt(L.shin)}}<span class="ku">円/kWh</span>`;
  document.getElementById('kpi-share').innerHTML=`${{L.shin_pct}}<span class="ku">%</span>`;
  document.getElementById('kpi-diff').innerHTML=`+${{fmt(L.diff)}}<span class="ku">円/kWh</span>`;
  document.getElementById('kpi-diff').style.color=L.diff>=0?'var(--accent2)':'var(--green)';
  document.getElementById('kpi-m-sub').textContent=`前年同月 → 最新値`;
  document.getElementById('kpi-s-sub').textContent=`差 +${{fmt(L.diff)}} 円/kWh`;
  document.getElementById('kpi-share-sub').textContent=`みなし ${{L.minashi_pct}}%`;
  // OV
  document.getElementById('ov-m-pct').textContent=L.minashi_pct;
  document.getElementById('ov-s-pct').textContent=L.shin_pct;
  document.getElementById('ov-m-mwh').textContent=L.minashi_mwh+' M MWh';
  document.getElementById('ov-s-mwh').textContent=L.shin_mwh+' M MWh';
  document.getElementById('ov-share-fill').style.width=L.minashi_pct+'%';
  document.getElementById('ov-sw').textContent=(L.switching.minashi_to_shin).toLocaleString();
  // REG (全国 index=10)
  const rd=L.regulated.free_ratio_d[10],re=L.regulated.free_ratio_e[10];
  document.getElementById('ov-reg-d-free').style.width=(rd*100)+'%';
  document.getElementById('ov-reg-d-fp').textContent=(rd*100).toFixed(1)+'%';
  document.getElementById('ov-reg-d-rp').textContent=((1-rd)*100).toFixed(1)+'%';
  if(re){{
    document.getElementById('ov-reg-e-free').style.width=(re*100)+'%';
    document.getElementById('ov-reg-e-fp').textContent=(re*100).toFixed(1)+'%';
    document.getElementById('ov-reg-e-rp').textContent=((1-re)*100).toFixed(1)+'%';
  }}
  // SHARE page
  document.getElementById('sh-m-pct').innerHTML=`${{L.minashi_pct}}<span class="ku">%</span>`;
  document.getElementById('sh-s-pct').innerHTML=`${{L.shin_pct}}<span class="ku">%</span>`;
  document.getElementById('sh-m-total').innerHTML=`${{L.minashi_mwh}}<span class="ku"> M</span>`;
  document.getElementById('sh-s-total').innerHTML=`${{L.shin_mwh}}<span class="ku"> M</span>`;
  // SWITCHING
  const con=L.contracts,sw=L.switching;
  document.getElementById('sw-mn').textContent=con.minashi_new.toLocaleString();
  document.getElementById('sw-mc').textContent=con.minashi_cancel.toLocaleString();
  document.getElementById('sw-sn').textContent=con.shin_new.toLocaleString();
  document.getElementById('sw-sc').textContent=con.shin_cancel.toLocaleString();
  document.getElementById('sw-m2s').textContent=sw.minashi_to_shin.toLocaleString();
  document.getElementById('sw-s2m').textContent=sw.shin_to_minashi.toLocaleString();
  document.getElementById('sw-s2s').textContent=sw.shin_to_shin.toLocaleString();
  document.getElementById('sw-net').textContent='+'+(sw.minashi_to_shin-sw.shin_to_minashi).toLocaleString()+' 件（純流出）';
}}

// ═══════ RENDER ALL ═══════
let currentPriceRange=0, currentFullRange=0;

function renderAllCharts(){{
  const data=currentPriceRange>0?PRICE_TS.slice(-currentPriceRange):PRICE_TS;
  const fullData=currentFullRange>0?PRICE_TS.slice(-currentFullRange):PRICE_TS;
  drawLineChart('price-main-svg',data,640,210);
  drawLineChart('price-full-svg',fullData,900,280);
  drawDiffChart('diff-full-svg',fullData,420,200);
  buildRecentTable();
  renderVolume();
  renderShare();
  renderRegional();
  renderRegulated();
  renderSwitching();
  renderOverviewCharts();
}}

function renderOverviewCharts(){{
  const L=LATEST;
  // Regional h-bar
  drawHBar('ov-regional-svg',
    L.regional.map(d=>({{label:d.area,val:d.total}})),
    280,170,'#00c8f0');
  // Voltage grouped
  const vg=[
    {{label:'特高',m:L.price_breakdown.minashi.tokko,s:L.price_breakdown.shin.tokko}},
    {{label:'高圧',m:L.price_breakdown.minashi.ko,s:L.price_breakdown.shin.ko}},
    {{label:'電灯',m:L.price_breakdown.minashi.tei_d,s:L.price_breakdown.shin.tei_d}},
    {{label:'電力',m:L.price_breakdown.minashi.tei_e,s:L.price_breakdown.shin.tei_e}},
  ];
  drawGroupedBar('ov-voltage-svg',vg,['m','s'],['#4fc3f7','#ff8a65'],280,170);
}}

// ═══════ MULTI-LINE CHART (複数系列) ═══════
function drawMultiLine(svgId,data,seriesDef,W,H){{
  // seriesDef = [{{key, color, label}}]
  const svg=document.getElementById(svgId);
  if(!svg||!data||data.length<2){{
    if(svg){{svg.innerHTML='';const t=svgEl('text',{{x:W/2,y:H/2,fill:'#3d5470','font-size':'12','text-anchor':'middle'}});t.textContent='データが2件以上になると表示されます';svg.appendChild(t);}}
    return;
  }}
  svg.innerHTML='';
  const pl=38,pr=10,pt=10,pb=26;
  const w=W-pl-pr,h=H-pt-pb,n=data.length;
  const allVals=data.flatMap(d=>seriesDef.map(s=>d[s.key]||0));
  const mn=Math.min(...allVals)*0.95,mx=Math.max(...allVals)*1.05;
  const sx=i=>pl+w*i/(n-1);
  const sy=v=>pt+h*(1-(v-mn)/(mx-mn));
  // Grid
  for(let i=0;i<=4;i++){{
    const yv=mn+(mx-mn)*i/4,yp=sy(yv);
    svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#1e2d45','stroke-width':'0.5'}}));
    const t=svgEl('text',{{x:pl-4,y:yp+3.5,fill:'#3d5470','font-size':'9','text-anchor':'end','font-family':'JetBrains Mono'}});
    t.textContent=yv.toFixed(1);svg.appendChild(t);
  }}
  // X labels
  const le=Math.max(1,Math.ceil(n/14));
  data.forEach((d,i)=>{{
    if(i%le===0){{
      const t=svgEl('text',{{x:sx(i),y:H-5,fill:'#3d5470','font-size':'8','text-anchor':'middle'}});
      t.textContent=d.label;svg.appendChild(t);
    }}
  }});
  // Lines
  seriesDef.forEach(s=>{{
    const pts=data.map((d,i)=>`${{sx(i).toFixed(1)}},${{sy(d[s.key]||0).toFixed(1)}}`).join(' ');
    svg.appendChild(svgEl('polyline',{{points:pts,fill:'none',stroke:s.color,'stroke-width':'1.8','stroke-linejoin':'round'}}));
    // Latest dot
    svg.appendChild(svgEl('circle',{{cx:sx(n-1),cy:sy(data[n-1][s.key]||0),r:'3',fill:s.color}}));
  }});
  // Hover
  data.forEach((d,i)=>{{
    const hit=svgEl('rect',{{x:sx(i)-5,y:pt,width:10,height:h,fill:'transparent',cursor:'crosshair'}});
    const lines=seriesDef.map(s=>`${{s.label}}: ${{(d[s.key]||0).toFixed(2)}}`).join(' / ');
    hit.addEventListener('mousemove',e=>{{
      const tt2=document.getElementById('tooltip');
      document.getElementById('tt-l').textContent=d.label;
      document.getElementById('tt-m').textContent='';
      document.getElementById('tt-s').textContent='';
      document.getElementById('tt-d').textContent=lines;
      tt2.style.left=(e.clientX+14)+'px';tt2.style.top=(e.clientY-20)+'px';
      tt2.classList.add('show');
    }});
    hit.addEventListener('mouseleave',hideTT);
    svg.appendChild(hit);
  }});
}}

// ═══════ BAR CHART (正負両対応) ═══════
function drawBarChart(svgId,data,keyPos,keyNeg,colPos,colNeg,W,H){{
  const svg=document.getElementById(svgId);
  if(!svg||!data||data.length<1)return;
  svg.innerHTML='';
  const pl=50,pr=10,pt=15,pb=26;
  const w=W-pl-pr,h=H-pt-pb,n=data.length;
  const allVals=data.flatMap(d=>[d[keyPos]||0,d[keyNeg]?-(d[keyNeg]):0]);
  const mx=Math.max(...allVals.map(Math.abs))*1.1;
  const bw=Math.max(2,w/n*0.7);
  const gap=w/n;
  const zero=pt+h/2;
  const sy=v=>zero-h/2*v/mx;
  // zero line
  svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:zero,y2:zero,stroke:'#2a3d56','stroke-width':'1'}}));
  // Grid
  [-mx,-mx/2,0,mx/2,mx].forEach(v=>{{
    const yp=sy(v);
    svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#1e2d45','stroke-width':'0.5'}}));
    const t=svgEl('text',{{x:pl-3,y:yp+3,fill:'#3d5470','font-size':'8','text-anchor':'end','font-family':'JetBrains Mono'}});
    t.textContent=(v/1000).toFixed(0)+'K';svg.appendChild(t);
  }});
  data.forEach((d,i)=>{{
    const x=pl+gap*i+gap*0.15;
    const vp=d[keyPos]||0, vn=d[keyNeg]?-(d[keyNeg]):0;
    if(vp>0)svg.appendChild(svgEl('rect',{{x,y:sy(vp),width:bw,height:zero-sy(vp),fill:colPos,opacity:'0.8',rx:'1'}}));
    if(vn<0)svg.appendChild(svgEl('rect',{{x,y:zero,width:bw,height:sy(vn)-zero,fill:colNeg,opacity:'0.8',rx:'1'}}));
    const le=Math.max(1,Math.ceil(n/14));
    if(i%le===0){{
      const t=svgEl('text',{{x:x+bw/2,y:H-5,fill:'#3d5470','font-size':'8','text-anchor':'middle'}});
      t.textContent=d.label;svg.appendChild(t);
    }}
  }});
}}

function renderVolume(){{
  const L=LATEST;
  const vm=L.vol_breakdown.minashi;
  const vs=L.vol_breakdown.shin;
  const vCols=['#7986cb','#4db6ac','#ffb74d','#f06292'];
  const vKeys=['tokko','ko','tei_d','tei_e'];
  const vLabels=['特別高圧','高圧','低圧電灯','低圧電力'];
  // Donut みなし
  const segsM=vKeys.map((k,i)=>{{return{{val:vm[k],color:vCols[i]}};}});
  drawDonut('vol-m-svg',segsM,380,200,110,100,75);
  const bM=document.getElementById('vol-m-bars');
  bM.innerHTML='';
  const totalM=vKeys.reduce((a,k)=>a+vm[k],0);
  vKeys.forEach((k,i)=>{{
    bM.innerHTML+=`<div class="vbr">
      <span class="vbl" style="color:${{vCols[i]}}">${{vLabels[i]}}</span>
      <div class="vb"><div class="vbf" style="width:${{vm[k]/totalM*100}}%;background:${{vCols[i]}}"></div></div>
      <span class="vbv">${{vm[k].toFixed(2)}}M</span></div>`;
  }});
  // Donut 新電力
  const segsS=vKeys.map((k,i)=>{{return{{val:vs[k],color:vCols[i]}};}});
  drawDonut('vol-s-svg',segsS,380,200,110,100,75);
  const bS=document.getElementById('vol-s-bars');
  bS.innerHTML='';
  const totalS=vKeys.reduce((a,k)=>a+vs[k],0);
  vKeys.forEach((k,i)=>{{
    bS.innerHTML+=`<div class="vbr">
      <span class="vbl" style="color:${{vCols[i]}}">${{vLabels[i]}}</span>
      <div class="vb"><div class="vbf" style="width:${{vs[k]/totalS*100}}%;background:${{vCols[i]}}"></div></div>
      <span class="vbv">${{vs[k].toFixed(2)}}M</span></div>`;
  }});
  // 電圧別単価 bars（最新月）
  const pm=L.price_breakdown.minashi;
  const ps=L.price_breakdown.shin;
  drawHBar('price-m-svg',vKeys.map((k,i)=>{{return{{label:vLabels[i],val:pm[k]}};}}).filter(d=>d.val>0),380,160,'#4fc3f7');
  drawHBar('price-s-svg',vKeys.map((k,i)=>{{return{{label:vLabels[i],val:ps[k]}};}}).filter(d=>d.val>0),380,160,'#ff8a65');
  // ── 経年チャート ──
  // 総販売量推移（SHARE_TSのデータ + 既存 price_ts の補完）
  if(SHARE_TS.length>=1){{
    drawMultiLine('vol-ts-svg',
      SHARE_TS.map(d=>{{return{{label:d.label,m:d.minashi_mwh,s:d.shin_mwh}};}})
        .filter(d=>d.m>0),
      [{{key:'m',color:'#4fc3f7',label:'みなし'}},{{key:'s',color:'#ff8a65',label:'新電力'}}],
      900,200);
  }}
  // 電圧別販売量推移
  if(VOL_TS.length>=2){{
    drawMultiLine('vol-m-ts-svg',VOL_TS,
      [{{key:'m_tokko',color:'#7986cb',label:'特高'}},
       {{key:'m_ko',color:'#4db6ac',label:'高圧'}},
       {{key:'m_tei_d',color:'#ffb74d',label:'電灯'}},
       {{key:'m_tei_e',color:'#f06292',label:'電力'}}],420,200);
    drawMultiLine('vol-s-ts-svg',VOL_TS,
      [{{key:'s_tokko',color:'#7986cb',label:'特高'}},
       {{key:'s_ko',color:'#4db6ac',label:'高圧'}},
       {{key:'s_tei_d',color:'#ffb74d',label:'電灯'}},
       {{key:'s_tei_e',color:'#f06292',label:'電力'}}],420,200);
    drawMultiLine('price-m-ts-svg',VOL_PRICE_TS,
      [{{key:'m_tokko',color:'#7986cb',label:'特高'}},
       {{key:'m_ko',color:'#4db6ac',label:'高圧'}},
       {{key:'m_tei_d',color:'#ffb74d',label:'電灯'}},
       {{key:'m_tei_e',color:'#f06292',label:'電力'}}],420,200);
    drawMultiLine('price-s-ts-svg',VOL_PRICE_TS,
      [{{key:'s_tokko',color:'#7986cb',label:'特高'}},
       {{key:'s_ko',color:'#4db6ac',label:'高圧'}},
       {{key:'s_tei_d',color:'#ffb74d',label:'電灯'}},
       {{key:'s_tei_e',color:'#f06292',label:'電力'}}],420,200);
  }} else {{
    ['vol-m-ts-svg','vol-s-ts-svg','price-m-ts-svg','price-s-ts-svg'].forEach(id=>{{
      const el=document.getElementById(id);
      if(el){{el.innerHTML='';const t=svgEl('text',{{x:210,y:100,fill:'#3d5470','font-size':'12','text-anchor':'middle'}});t.textContent='データが2件以上になると表示されます';el.appendChild(t);}}
    }});
  }}
}}

function renderShare(){{
  const L=LATEST;
  // TS chart (share over time)
  const svg=document.getElementById('share-ts-svg');
  if(svg&&SHARE_TS.length>0){{
    svg.innerHTML='';
    const W=420,H=240,pl=40,pr=10,pt=10,pb=25;
    const w=W-pl-pr,h=H-pt-pb,n=SHARE_TS.length;
    if(n>=2){{
      const sx=i=>pl+w*i/(n-1),sy=v=>pt+h*(1-v/100);
      for(let p=0;p<=4;p++){{
        const yv=p*25,yp=sy(yv);
        svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#1e2d45','stroke-width':'0.5'}}));
        const t=svgEl('text',{{x:pl-3,y:yp+3,fill:'#3d5470','font-size':'8','text-anchor':'end'}});
        t.textContent=yv+'%';svg.appendChild(t);
      }}
      // Stack area
      const mTop=SHARE_TS.map((d,i)=>`${{sx(i).toFixed(1)}},${{sy(d.minashi_pct).toFixed(1)}}`).join(' ');
      const bot=`${{sx(n-1).toFixed(1)}},${{sy(0)}} ${{sx(0).toFixed(1)}},${{sy(0)}}`;
      svg.appendChild(svgEl('polygon',{{points:mTop+' '+bot,fill:'rgba(79,195,247,.15)'}}));
      svg.appendChild(svgEl('polyline',{{points:mTop,fill:'none',stroke:'#4fc3f7','stroke-width':'2'}}));
      // ラベル間引き: データ数に応じて表示間隔を調整
      const lStep=n<=24?3:n<=60?6:12;
      SHARE_TS.forEach((d,i)=>{{
        // ドット（全点、小さめ）
        svg.appendChild(svgEl('circle',{{cx:sx(i),cy:sy(d.minashi_pct),r:'2',fill:'#4fc3f7',opacity:'0.7'}}));
        // 数値ラベル: lStepおきのみ
        if(i%lStep===0||i===n-1){{
          const t=svgEl('text',{{x:sx(i),y:sy(d.minashi_pct)-6,fill:'#4fc3f7','font-size':'9','text-anchor':'middle','font-family':'JetBrains Mono','font-weight':'600'}});
          t.textContent=d.minashi_pct+'%';svg.appendChild(t);
        }}
        // X軸ラベル: lStepおきのみ
        if(i%lStep===0||i===n-1){{
          const tl=svgEl('text',{{x:sx(i),y:H-5,fill:'#3d5470','font-size':'8','text-anchor':'middle'}});
          tl.textContent=d.label;svg.appendChild(tl);
        }}
      }});
    }}
  }}
  // Regional stacked
  drawStackedHBar('share-regional-svg',
    L.regional.map(d=>({{label:d.area,m:d.minashi_mwh,s:d.shin_mwh}})),
    420,220);
  // ── MWh経年推移 ──
  if(SHARE_TS.length>=2){{
    drawMultiLine('share-mwh-ts-svg',
      SHARE_TS.map(d=>{{return{{label:d.label,m:d.minashi_mwh,s:d.shin_mwh}};}}).filter(d=>d.m>0),
      [{{key:'m',color:'#4fc3f7',label:'みなし'}},{{key:'s',color:'#ff8a65',label:'新電力'}}],
      420,200);
  }}
  // ── エリア別 新電力シェア推移 & 総販売量推移 ──
  const areaColors=['#7986cb','#4db6ac','#4fc3f7','#ffb74d','#80cbc4','#ce93d8','#90a4ae','#a5d6a7','#ff8a65','#f06292'];
  const AREA_NAMES=['北海道','東北','東京','中部','北陸','関西','中国','四国','九州','沖縄'];
  if(REGIONAL_TS.length>=2){{
    // シェア%推移
    const areaPctTs=REGIONAL_TS.map(snap=>{{
      const row={{label:snap.label}};
      snap.areas.forEach((a,i)=>{{
        const t=a.minashi_mwh+a.shin_mwh;
        row['a'+i]=t>0?Math.round(a.shin_mwh/t*1000)/10:0;
      }});
      return row;
    }});
    drawMultiLine('share-area-pct-svg',areaPctTs,
      AREA_NAMES.map((nm,i)=>{{return{{key:'a'+i,color:areaColors[i],label:nm}};}})
      ,900,240);
    // 総販売量推移（みなし+新電力）
    const areaMwhTs=REGIONAL_TS.map(snap=>{{
      const row={{label:snap.label}};
      snap.areas.forEach((a,i)=>{{
        row['a'+i]=Math.round((a.minashi_mwh+a.shin_mwh)*1000)/1000;
      }});
      return row;
    }});
    drawMultiLine('share-area-mwh-svg',areaMwhTs,
      AREA_NAMES.map((nm,i)=>{{return{{key:'a'+i,color:areaColors[i],label:nm}};}})
      ,900,240);
  }}
}}

function renderRegional(){{
  const L=LATEST;
  drawHBar('reg-h-svg',L.regional.map(d=>({{label:d.area,val:d.total}})),400,290,'#00c8f0');
  drawStackedHBar('reg-stack-svg',L.regional.map(d=>({{label:d.area,m:d.minashi_mwh,s:d.shin_mwh}})),400,290);
  // Table
  const t=document.getElementById('regional-table');
  const mx=Math.max(...L.regional.map(d=>d.total));
  t.innerHTML=`<thead><tr>
    <th>エリア</th>
    <th style="text-align:right">合計単価</th>
    <th style="text-align:right">みなし MWh</th>
    <th style="text-align:right">新電力 MWh</th>
    <th style="text-align:right">新電力比率</th>
    <th>バー</th>
  </tr></thead>`;
  const tb=document.createElement('tbody');
  L.regional.forEach(d=>{{
    const sr=d.shin_mwh/(d.minashi_mwh+d.shin_mwh)*100;
    const tr=document.createElement('tr');
    tr.innerHTML=`
      <td style="font-weight:500">${{d.area}}</td>
      <td class="tn ca" style="font-size:14px">${{d.total.toFixed(2)}}</td>
      <td class="tn cm">${{d.minashi_mwh.toFixed(2)}}M</td>
      <td class="tn cs">${{d.shin_mwh.toFixed(2)}}M</td>
      <td class="tn cs">${{sr.toFixed(1)}}%</td>
      <td><div class="mini-b"><div class="mini-bf" style="width:${{d.total/mx*100}}%;background:var(--accent)"></div></div></td>`;
    tb.appendChild(tr);
  }});
  t.appendChild(tb);
  // ── 地域別 合計単価 推移 ──
  if(REGIONAL_TS.length>=2){{
    const areaColors=['#7986cb','#4db6ac','#4fc3f7','#ffb74d','#80cbc4','#ce93d8','#90a4ae','#a5d6a7','#ff8a65','#f06292'];
    const AREA_NAMES=['北海道','東北','東京','中部','北陸','関西','中国','四国','九州','沖縄'];
    const regPriceTs=REGIONAL_TS.map(snap=>{{
      const row={{label:snap.label}};
      snap.areas.forEach((a,i)=>{{
        row['a'+i]=a.total||0;
      }});
      return row;
    }}).filter(d=>d.a0>0);
    drawMultiLine('reg-price-ts-svg',regPriceTs,
      AREA_NAMES.map((nm,i)=>{{return{{key:'a'+i,color:areaColors[i],label:nm}};}})
      ,900,260);
  }}
}}

function renderRegulated(){{
  const L=LATEST;
  const reg=L.regulated;
  function buildGrid(gridId,ratios){{
    const g=document.getElementById(gridId);
    if(!g)return;
    g.innerHTML='';
    reg.areas.forEach((area,i)=>{{
      const fr=ratios[i];
      if(fr==null)return;
      const rr=1-fr;
      g.innerHTML+=`<div class="reg-item">
        <div class="reg-area">${{area}}</div>
        <div class="reg-bar"><div class="reg-fill" style="width:${{(fr*100).toFixed(0)}}%;background:var(--green)"></div></div>
        <div class="reg-pct"><span style="color:var(--green)">${{(fr*100).toFixed(1)}}%</span><span style="color:var(--yellow)">${{(rr*100).toFixed(1)}}%</span></div>
      </div>`;
    }});
  }}
  buildGrid('reg-grid-d',reg.free_ratio_d);
  buildGrid('reg-grid-e',reg.free_ratio_e);
  // Chart
  const svg=document.getElementById('reg-chart-svg');
  if(!svg)return;
  svg.innerHTML='';
  const W=900,H=200,pl=55,pr=10,pt=15,pb=25;
  const w=W-pl-pr,h=H-pt-pb;
  const validAreas=reg.areas.filter((a,i)=>reg.free_ratio_d[i]!=null);
  const n=validAreas.length,bw=w/n*.6,gap=w/n;
  validAreas.forEach((area,i)=>{{
    const idx=reg.areas.indexOf(area);
    const fr=reg.free_ratio_d[idx];
    const rr=1-fr;
    const x=pl+gap*i+gap*.2;
    // stacked bar
    const fh=h*fr,rh=h*rr;
    svg.appendChild(svgEl('rect',{{x,y:pt+rh,width:bw,height:fh,fill:'rgba(0,230,118,.7)',rx:'0 0 2 2'}}));
    svg.appendChild(svgEl('rect',{{x,y:pt,width:bw,height:rh,fill:'rgba(255,215,64,.5)',rx:'2 2 0 0'}}));
    const at=svgEl('text',{{x:x+bw/2,y:H-7,fill:'#7a93b4','font-size':'10','text-anchor':'middle','font-family':'Noto Sans JP'}});
    at.textContent=area.replace('東電PG','東電');svg.appendChild(at);
    const vt=svgEl('text',{{x:x+bw/2,y:pt+rh+fh/2+4,fill:'white','font-size':'9','text-anchor':'middle','font-family':'JetBrains Mono'}});
    if(fh>14){{vt.textContent=(fr*100).toFixed(0)+'%';svg.appendChild(vt);}}
  }});
  [0,.25,.5,.75,1].forEach(f=>{{
    const yp=pt+h*(1-f);
    svg.appendChild(svgEl('line',{{x1:pl,x2:W-pr,y1:yp,y2:yp,stroke:'#1e2d45','stroke-width':'0.5'}}));
    const t=svgEl('text',{{x:pl-3,y:yp+3,fill:'#3d5470','font-size':'8','text-anchor':'end'}});
    t.textContent=(f*100).toFixed(0)+'%';svg.appendChild(t);
  }});
  // ── 全国 自由料金比率 経年推移 ──
  if(REGULATED_TS.length>=2){{
    drawMultiLine('reg-ts-svg',
      REGULATED_TS.map(d=>{{return{{label:d.label,d:d.free_d!=null?d.free_d*100:null,e:d.free_e!=null?d.free_e*100:null}};}}).filter(d=>d.d!=null),
      [{{key:'d',color:'#00e676',label:'電灯'}},{{key:'e',color:'#7c6af5',label:'電力'}}],
      900,180);
  }} else {{
    const el=document.getElementById('reg-ts-svg');
    if(el){{el.innerHTML='';const t=svgEl('text',{{x:450,y:90,fill:'#3d5470','font-size':'12','text-anchor':'middle'}});t.textContent='データが2件以上になると表示されます';el.appendChild(t);}}
  }}
}}

function renderSwitching(){{
  const L=LATEST;
  const sw=L.switching;
  drawHBar('sw-regional-svg',[
    {{label:'みなし→新電力',val:sw.minashi_to_shin}},
    {{label:'新電力→みなし',val:sw.shin_to_minashi}},
    {{label:'新電力→新電力',val:sw.shin_to_shin}},
  ],380,240,'#ff8a65');
  // ── スイッチング経年推移 ──
  if(SWITCHING_TS.length>=2){{
    drawMultiLine('sw-ts-svg',
      SWITCHING_TS,
      [{{key:'net',color:'#ff8a65',label:'純流出（みなし→新電力）'}},
       {{key:'minashi_to_shin',color:'#ff6535',label:'みなし→新電力'}},
       {{key:'shin_to_minashi',color:'#4fc3f7',label:'新電力→みなし'}}],
      900,200);
  }} else {{
    const el=document.getElementById('sw-ts-svg');
    if(el){{el.innerHTML='';const t=svgEl('text',{{x:450,y:100,fill:'#3d5470','font-size':'12','text-anchor':'middle'}});t.textContent='データが2件以上になると表示されます';el.appendChild(t);}}
  }}
  // ── 新規・解約経年推移 ──
  if(CONTRACTS_TS.length>=2){{
    drawMultiLine('sw-minashi-ts-svg',CONTRACTS_TS,
      [{{key:'minashi_new',color:'#4fc3f7',label:'新規'}},
       {{key:'minashi_cancel',color:'#ff4444',label:'解約'}}],
      420,200);
    drawMultiLine('sw-shin-ts-svg',CONTRACTS_TS,
      [{{key:'shin_new',color:'#ff8a65',label:'新規'}},
       {{key:'shin_cancel',color:'#ff4444',label:'解約'}}],
      420,200);
  }} else {{
    ['sw-minashi-ts-svg','sw-shin-ts-svg'].forEach(id=>{{
      const el=document.getElementById(id);
      if(el){{el.innerHTML='';const t=svgEl('text',{{x:210,y:100,fill:'#3d5470','font-size':'12','text-anchor':'middle'}});t.textContent='データが2件以上になると表示されます';el.appendChild(t);}}
    }});
  }}
}}

// ═══════ TABLE ═══════
function buildRecentTable(){{
  const t=document.getElementById('recent-table');
  if(!t)return;
  const recent=PRICE_TS.slice(-24);
  t.innerHTML=`<thead><tr><th>期間</th><th style="text-align:right">みなし</th><th style="text-align:right">新電力</th><th style="text-align:right">差</th></tr></thead>`;
  const tb=document.createElement('tbody');
  [...recent].reverse().forEach(d=>{{
    const tr=document.createElement('tr');
    tr.innerHTML=`<td style="font-family:var(--mono);color:var(--text2)">${{d.label}}</td>
      <td class="tn cm">${{d.minashi.toFixed(2)}}</td>
      <td class="tn cs">${{d.shin.toFixed(2)}}</td>
      <td class="tn" style="color:${{d.diff>=0?'var(--accent2)':'var(--green)'}}">${{d.diff>=0?'+':''}}${{d.diff.toFixed(2)}}</td>`;
    tb.appendChild(tr);
  }});
  t.appendChild(tb);
}}

// ═══════ RANGE ═══════
function updateRange(months,btn){{
  currentPriceRange=months;
  document.querySelectorAll('.range .rb').forEach(b=>b.classList.remove('active'));
  if(btn)btn.classList.add('active');
  const data=months>0?PRICE_TS.slice(-months):PRICE_TS;
  drawLineChart('price-main-svg',data,640,210);
}}
function updateRangeFull(months,btn){{
  currentFullRange=months;
  document.querySelectorAll('.range .rb').forEach(b=>b.classList.remove('active'));
  if(btn)btn.classList.add('active');
  const data=months>0?PRICE_TS.slice(-months):PRICE_TS;
  drawLineChart('price-full-svg',data,900,280);
  drawDiffChart('diff-full-svg',data,420,200);
}}

// ═══════ NAV ═══════
function showPage(name,btn){{
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  document.getElementById(name).classList.add('active');
  document.querySelectorAll('.nb').forEach(b=>b.classList.remove('active'));
  if(btn)btn.classList.add('active');
  setTimeout(()=>{{
    renderAllCharts();
    if(name==='switching')renderSwitching();
  }},50);
}}

// ═══════ CSV DOWNLOAD ═══════
function buildCSVText(){{
  const rows=new Map();
  const get=lbl=>{{
    if(!rows.has(lbl))rows.set(lbl,{{label:lbl}});
    return rows.get(lbl);
  }};
  (PRICE_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['みなし単価_円kWh']=d.minashi;
    r['新電力単価_円kWh']=d.shin;
    r['単価差_円kWh']=d.diff;
  }});
  (SHARE_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['みなしシェア_%']=d.minashi_pct;
    r['新電力シェア_%']=d.shin_pct;
    r['みなし販売量_TWh']=d.minashi_mwh;
    r['新電力販売量_TWh']=d.shin_mwh;
  }});
  const volCols=[
    ['m_tokko','みなし_特高_TWh'],['m_ko','みなし_高圧_TWh'],
    ['m_tei_d','みなし_電灯_TWh'],['m_tei_e','みなし_電力_TWh'],
    ['s_tokko','新電力_特高_TWh'],['s_ko','新電力_高圧_TWh'],
    ['s_tei_d','新電力_電灯_TWh'],['s_tei_e','新電力_電力_TWh'],
  ];
  (VOL_TS||[]).forEach(d=>{{
    const r=get(d.label);
    volCols.forEach(([k,col])=>{{r[col]=d[k];}});
  }});
  const priceCols=[
    ['m_tokko','みなし_特高_単価'],['m_ko','みなし_高圧_単価'],
    ['m_tei_d','みなし_電灯_単価'],['m_tei_e','みなし_電力_単価'],
    ['s_tokko','新電力_特高_単価'],['s_ko','新電力_高圧_単価'],
    ['s_tei_d','新電力_電灯_単価'],['s_tei_e','新電力_電力_単価'],
  ];
  (VOL_PRICE_TS||[]).forEach(d=>{{
    const r=get(d.label);
    priceCols.forEach(([k,col])=>{{r[col]=d[k];}});
  }});
  (REGIONAL_TS||[]).forEach(d=>{{
    const r=get(d.label);
    (d.areas||[]).forEach(a=>{{
      const area=a.area||'';
      r[area+'_単価_円kWh']=a.total;
      r[area+'_みなしMWh_TWh']=a.minashi_mwh;
      r[area+'_新電力MWh_TWh']=a.shin_mwh;
    }});
  }});
  (REGULATED_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['自由料金比率_電灯_%']=d.free_d;
    r['自由料金比率_電力_%']=d.free_e;
  }});
  (CONTRACTS_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['みなし_新規契約数']=d.minashi_new;
    r['みなし_解約数']=d.minashi_cancel;
    r['新電力_新規契約数']=d.shin_new;
    r['新電力_解約数']=d.shin_cancel;
    r['みなし_純増数']=d.net_minashi;
    r['新電力_純増数']=d.net_shin;
  }});
  (SWITCHING_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['みなし→新電力_件数']=d.minashi_to_shin;
    r['新電力→みなし_件数']=d.shin_to_minashi;
    r['新電力→新電力_件数']=d.shin_to_shin;
    r['スイッチング純流出入_件数']=d.net;
  }});
  if(rows.size===0)return '';
  const sortKey=lbl=>{{
    const [yr,mo]=lbl.split('/');
    return parseInt(yr,10)*100+parseInt(mo,10);
  }};
  const sortedLabels=[...rows.keys()].sort((a,b)=>sortKey(a)-sortKey(b));
  const fieldnames=['label'];
  const seen=new Set(['label']);
  sortedLabels.forEach(lbl=>{{
    Object.keys(rows.get(lbl)).forEach(k=>{{
      if(!seen.has(k)){{fieldnames.push(k);seen.add(k);}}
    }});
  }});
  const esc=v=>{{
    if(v===null||v===undefined)return '';
    const s=String(v);
    return /[",\\r\\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;
  }};
  const lines=[fieldnames.map(esc).join(',')];
  sortedLabels.forEach(lbl=>{{
    const r=rows.get(lbl);
    lines.push(fieldnames.map(k=>esc(r[k])).join(','));
  }});
  return '\\uFEFF'+lines.join('\\r\\n')+'\\r\\n';
}}

function downloadCSV(){{
  const csvText=buildCSVText();
  if(!csvText){{alert('出力できるデータがありません');return;}}
  const blob=new Blob([csvText],{{type:'text/csv;charset=utf-8;'}});
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a');
  const suffix=(LATEST&&LATEST.period)?'_'+LATEST.period:'';
  a.href=url;
  a.download='electricity_data'+suffix+'.csv';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}}

// ═══════ INIT ═══════
window.addEventListener('load',()=>{{initKPIs();renderAllCharts();}});
</script>
</body>
</html>"""
    with open(HTML_FILE, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"  ✓ HTML 生成完了: {HTML_FILE}")

# ─────────────────────────────────────────
# ファイル名ユーティリティ
# ─────────────────────────────────────────
def parse_filename(fname: str) -> dict | None:
    """ファイル名を解析してソート情報を返す。解析不能な場合 None。"""
    m = FNAME_RE.match(fname)
    if not m:
        return None
    num_part = m.group(1)   # 例: 202602200 + 01
    ver      = m.group(2)   # 例: b
    suffix   = m.group(3)   # 例: _r or ""
    # 先頭8桁を公表日とする（9桁以上でも8桁取り出し）
    date_part = num_part[:8]
    seq_part  = num_part[8:] if len(num_part) > 8 else num_part
    is_revised = suffix.lower() == '_r'
    return {
        'fname':      fname,
        'date_part':  date_part,
        'seq':        seq_part,
        'ver':        ver,
        'is_revised': is_revised,
        # 日付昇順→連番→バージョン→修正版（後）の順でソート
        'sort_key':   (date_part, seq_part, ver, int(is_revised)),
    }

# ─────────────────────────────────────────
# 自動ダウンロード
# ─────────────────────────────────────────
_HTTP_HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                  'Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'ja,en;q=0.9',
}

def http_get(url: str, binary=False, timeout=30):
    req = urllib.request.Request(url, headers=_HTTP_HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read() if binary else resp.read().decode('utf-8', errors='replace')

def fetch_excel_links(debug=False) -> list[str]:
    """results.html / results_log.html からExcelファイル名を収集"""
    fnames = set()
    for page in LIST_PAGES:
        url = BASE_URL + page
        try:
            html = http_get(url)
            found = EXCEL_RE.findall(html)
            for fname in found:
                fname = fname.strip()
                if parse_filename(fname):  # 解析できるものだけ
                    fnames.add(fname)
            print(f"  {page.split('/')[-1]}: {len(found)}件 発見")
            if debug:
                print(f"    [DEBUG] 取得文字数: {len(html)}")
                print(f"    [DEBUG] 先頭200文字: {html[:200]!r}")
                if len(found) == 0:
                    has_excel_word = 'excel' in html.lower()
                    has_xlsx_word = '.xlsx' in html.lower()
                    print(f"    [DEBUG] 'excel'含む: {has_excel_word} / '.xlsx'含む: {has_xlsx_word}")
        except Exception as e:
            print(f"  ⚠ {page.split('/')[-1]} 取得失敗: {type(e).__name__}: {e}")
    # sort_key で昇順ソート（日付古い順）
    result = sorted(fnames, key=lambda f: (parse_filename(f) or {}).get('sort_key', ('',)))
    return result

def http_get_with_info(url: str, timeout=30):
    """binary取得 + レスポンスヘッダ情報を返す（診断用）"""
    req = urllib.request.Request(url, headers=_HTTP_HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = resp.read()
        info = {
            'status': resp.status,
            'content_type': resp.headers.get('Content-Type', ''),
            'content_length': resp.headers.get('Content-Length', ''),
            'final_url': resp.geturl(),
        }
        return data, info

def _looks_like_waf_challenge(data: bytes) -> bool:
    """AWS WAF等のJSチャレンジ/ブロックページかどうかを簡易判定"""
    if data[:2] == b'PK':
        return False  # 正常なxlsx (ZIP形式)
    snippet = data[:2000].lower()
    markers = [b'awswafcookiedomainlist', b'gokuprops', b'<html', b'403 forbidden', b'access denied']
    return any(m in snippet for m in markers)

def download_files(filenames: list[str], interval=10, max_retries=3) -> tuple[int, int, int]:
    """未保存ファイルのみダウンロード。(DL件数, スキップ件数, 失敗件数) を返す

    interval: 各リクエスト間の待機秒数（サーバー負荷軽減・WAFレート制限回避）
    max_retries: WAFチャレンジ/ブロック応答を検知した際の再試行回数（指数バックオフ）
    """
    STORAGE_DIR.mkdir(exist_ok=True)
    dl, skip, failed = 0, 0, 0
    for i, fname in enumerate(filenames):
        dest = STORAGE_DIR / fname
        if dest.exists():
            skip += 1
            continue
        url = BASE_URL + '/info/public/excel/' + fname

        success = False
        for attempt in range(1, max_retries + 1):
            try:
                data, info = http_get_with_info(url, timeout=60)
                if _looks_like_waf_challenge(data):
                    wait = interval * (2 ** (attempt - 1))  # 10s, 20s, 40s...
                    print(f"  ⏳ {fname}: WAF/ブロック応答と判定 "
                          f"(試行{attempt}/{max_retries}, status={info['status']}, "
                          f"content_type={info['content_type']!r}, size={len(data)}B) "
                          f"→ {wait}秒待って再試行")
                    if attempt < max_retries:
                        time.sleep(wait)
                        continue
                    else:
                        snippet = data[:300].decode('utf-8', errors='replace')
                        print(f"  ✗ {fname}: リトライ上限到達。保存せずスキップします。")
                        print(f"    [応答内容の先頭300文字] {snippet!r}")
                        break
                # 正常なxlsx
                dest.write_bytes(data)
                sz = dest.stat().st_size
                print(f"  ✓ {fname}  ({sz//1024} KB)")
                dl += 1
                success = True
                break
            except Exception as e:
                print(f"  ✗ {fname}: {type(e).__name__}: {e}")
                break

        if not success:
            failed += 1

        # 次のファイルへ行く前に間隔を空ける（最後のファイルの後は不要）
        if i < len(filenames) - 1:
            time.sleep(interval)

    return dl, skip, failed

def get_storage_files_sorted() -> list[Path]:
    """data_storage 内の全 xlsx を sort_key 順（古→新、_r は後）で返す"""
    if not STORAGE_DIR.exists():
        return []
    files = []
    for p in STORAGE_DIR.glob('*.xlsx'):
        info = parse_filename(p.name)
        if info:
            files.append((info['sort_key'], p))
        else:
            # 解析できないファイルは末尾へ
            files.append(('zzzz', p))
    return [p for _, p in sorted(files)]

def get_processed_labels() -> set[str]:
    """data.json に登録済みの label セット"""
    if not DATA_FILE.exists():
        return set()
    with open(DATA_FILE, encoding='utf-8') as f:
        d = json.load(f)
    return {x['label'] for x in d.get('price_ts', [])}

def get_processed_revised_files() -> set[str]:
    """data.json に適用済みの修正版(_r)ファイル名セット"""
    if not DATA_FILE.exists():
        return set()
    with open(DATA_FILE, encoding='utf-8') as f:
        d = json.load(f)
    return set(d.get('meta', {}).get('processed_revised_files', []))

def record_processed_revised_file(fname: str):
    """適用済みの修正版(_r)ファイル名を data.json の meta に記録"""
    if not DATA_FILE.exists():
        return
    with open(DATA_FILE, encoding='utf-8') as f:
        d = json.load(f)
    meta = d.setdefault('meta', {})
    recorded = set(meta.get('processed_revised_files', []))
    if fname not in recorded:
        recorded.add(fname)
        meta['processed_revised_files'] = sorted(recorded)
        with open(DATA_FILE, 'w', encoding='utf-8') as f:
            json.dump(d, f, ensure_ascii=False, indent=2)

class _TeeWriter:
    """標準出力とメモリバッファの両方に書き込む簡易Tee"""
    def __init__(self, orig, buf: io.StringIO):
        self._orig = orig
        self._buf = buf

    def write(self, s: str) -> int:
        self._buf.write(s)
        return self._orig.write(s)

    def flush(self):
        self._buf.flush()
        self._orig.flush()

def write_auto_logs(
    *,
    started_at: datetime,
    status: str,
    latest: str,
    dl: int,
    dl_failed: int,
    updated: int,
    skipped: int,
    errors: int,
    updated_files: list[str],
    output_text: str,
):
    """--auto の実行ログを logs/update_history.log と logs/last_run.log に保存"""
    LOG_DIR.mkdir(exist_ok=True)
    ts = started_at.strftime('%Y-%m-%d %H:%M:%S JST')
    files_str = ','.join(updated_files) if updated_files else '-'
    summary_line = (
        f"[{ts}] status={status} | latest={latest} | "
        f"dl={dl} dl_err={dl_failed} | updated={updated} skip={skipped} parse_err={errors} | "
        f"files={files_str}\n"
    )
    with open(LOG_HISTORY, 'a', encoding='utf-8') as f:
        f.write(summary_line)
    header = f"=== Run at {ts} | status={status} ===\n"
    with open(LOG_LAST_RUN, 'w', encoding='utf-8') as f:
        f.write(header + output_text)

def detect_period_label(path: Path) -> str | None:
    """Excel を読み込んで期間ラベルを返す（新・旧フォーマット対応）"""
    try:
        xl = pd.ExcelFile(str(path))
        sheets = xl.sheet_names
        if not is_new_format(sheets):
            return None
        era_info = get_era_year_month(sheets)
        if era_info:
            year, month = era_info
            return f"{year % 100}/{month}"
        vol_sheet = get_sheet(sheets, '販売電力量')
        df = pd.read_excel(xl, sheet_name=vol_sheet, header=None, nrows=1)
        cell0 = df.iloc[0, 0]
        # 日付値
        try:
            dv = pd.to_datetime(cell0)
            if pd.notna(dv) and 2015 <= dv.year <= 2030:
                return f"{int(dv.strftime('%y'))}/{int(dv.strftime('%m'))}"
        except Exception:
            pass
        # 文字列元号「令和元年5月度」
        GENGO_RE_CELL = re.compile(r'(明治|大正|昭和|平成|令和)(\d+|元)年(\d+)月')
        ERA_KANJI = {'明治':1868,'大正':1912,'昭和':1926,'平成':1989,'令和':2019}
        m = GENGO_RE_CELL.search(str(cell0))
        if m:
            yr  = 1 if m.group(2) == '元' else int(m.group(2))
            yr_w = ERA_KANJI[m.group(1)] + yr - 1
            return f"{yr_w % 100}/{int(m.group(3))}"
        # col1 YYYYMM数値
        try:
            yyyymm = int(float(df.iloc[0, 1]))
            if 201600 <= yyyymm <= 203012:
                return f"{(yyyymm // 100) % 100}/{yyyymm % 100}"
        except Exception:
            pass
        return None
    except Exception:
        return None
def main():
    print("\n⚡ EGC ダッシュボード更新スクリプト")

    # ────────── --debug-html モード ──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--debug-html':
        # 候補ページを全部試す
        candidates = [
            '/info/business/report/results_log.html',
            '/info/business/report/results_log2.html',
            '/info/business/report/results_log3.html',
            '/info/business/report/results_log4.html',
            '/info/business/report/results_old.html',
            '/info/business/report/results_archive.html',
        ]
        import re as _re
        PAT = re.compile(r'/info/public/excel/+([A-Za-z0-9_]+\.xlsx)', re.IGNORECASE)
        for path in candidates:
            url = BASE_URL + path
            try:
                html = http_get(url)
                found = PAT.findall(html)
                if found:
                    oldest = min(found)
                    newest = max(found)
                    print(f"  ✓ {path.split('/')[-1]}: {len(found)}件  最古={oldest}  最新={newest}")
                else:
                    print(f"  △ {path.split('/')[-1]}: 取得OK({len(html)}文字) Excelリンクなし")
            except Exception as e:
                status = str(e)[:60]
                print(f"  ✗ {path.split('/')[-1]}: {status}")
        sys.exit(0)

    # ────────── --list モード（収集リンク確認）──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--list':
        print("  モード: 収集リンク一覧（ダウンロード・更新はしない）\n")
        print("1. EGCサイトからExcelリンクを収集中...")
        filenames = fetch_excel_links()
        print(f"  合計 {len(filenames)} 件\n")
        if filenames:
            print(f"  最古: {filenames[0]}   最新: {filenames[-1]}")
            print(f"\n  年別内訳:")
            from collections import Counter
            years = Counter(f[:4] for f in filenames)
            for yr in sorted(years):
                print(f"    {yr}年: {years[yr]}件")
        sys.exit(0)

    # ────────── --auto モード ──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--auto':
        extra_flags = set(sys.argv[2:])
        enable_log = '--no-log' not in extra_flags
        fail_on_error = '--fail-on-error' in extra_flags
        started_at = datetime.now(JST)

        log_buf = io.StringIO()
        orig_stdout = sys.stdout
        if enable_log:
            sys.stdout = _TeeWriter(orig_stdout, log_buf)

        site_reachable = False
        dl = skip = dl_failed = 0
        updated = skipped = errors = 0
        updated_files: list[str] = []
        status = 'NO_CHANGE'

        try:
            print("  モード: 自動ダウンロード＋更新\n")

            print("1. EGCサイトからExcelリンクを収集中...")
            filenames = fetch_excel_links()
            site_reachable = bool(filenames)
            if not site_reachable:
                print("  ⚠ サイトからのリンク取得に失敗しました（WAF等でブロックされている可能性）。")
                print("    → ダウンロードはスキップし、data_storage 内の既存ファイルのみで処理を続行します。")
                print("    ・手動ダウンロードしたxlsxを data_storage フォルダに置いておけば、"
                      "この後のステップで反映されます。\n")
            else:
                print(f"  合計 {len(filenames)} 件のExcelを確認\n")

            # 事前チェック: data_storage内に破損ファイル（WAFチャレンジページ等が
            # 誤ってxlsxとして保存されたもの）がないか確認
            bad_files = []
            if STORAGE_DIR.exists():
                for p in STORAGE_DIR.glob('*.xlsx'):
                    try:
                        with open(p, 'rb') as f:
                            head = f.read(2)
                        if head != b'PK':
                            bad_files.append(p)
                    except Exception:
                        pass
            if bad_files:
                print("  ⚠ data_storage 内に破損ファイル（正常なxlsxではない）を検出しました:")
                for p in bad_files:
                    print(f"      {p.name}")
                print("    これらは削除してから再実行することを推奨します"
                      "（削除しないとダウンロード対象から除外＝再取得されません）\n")

            if site_reachable:
                print("2. 未保存ファイルをダウンロード中...")
                dl, skip, dl_failed = download_files(filenames)
                print(f"  ダウンロード: {dl}件 / 既存スキップ: {skip}件 / 失敗: {dl_failed}件\n")
            else:
                print("2. ダウンロードはスキップしました（サイト未到達のため）\n")

            print("3. 未処理ファイルを data.json に反映中...")
            all_files = get_storage_files_sorted()
            processed = get_processed_labels()
            processed_revised = get_processed_revised_files()

            # _r（修正版）の処理：同じ月の正規版より後で処理されるため
            # 未適用の _r のみ強制上書きし、適用済み _r は重複再処理をスキップする
            revised_fnames = {p.name for p in all_files if parse_filename(p.name) and parse_filename(p.name)['is_revised']}

            for path in all_files:
                lbl = detect_period_label(path)
                if lbl is None:
                    print(f"  ⚠ 期間取得失敗: {path.name}")
                    errors += 1
                    continue
                is_revised = path.name in revised_fnames
                if is_revised and path.name in processed_revised:
                    skipped += 1
                    continue
                if lbl in processed and not is_revised:
                    skipped += 1
                    continue
                try:
                    entry = parse_egc_file(str(path))
                    tag = " [修正版・上書き]" if is_revised else ""
                    print(f"  {path.name}{tag}")
                    print(f"    {entry['label_full']}  みなし:{entry['minashi']:.2f}  新電力:{entry['shin']:.2f}  新電力シェア:{entry['shin_pct']}%")
                    # _r の場合は既存エントリを削除してから追加
                    if is_revised and lbl in processed:
                        _remove_label_from_data(lbl)
                        processed.discard(lbl)
                    update_data_json(entry)
                    if is_revised:
                        record_processed_revised_file(path.name)
                        processed_revised.add(path.name)
                    processed.add(lbl)
                    updated += 1
                    updated_files.append(path.name)
                except Exception as e:
                    print(f"  ✗ {path.name}: {e}")
                    errors += 1

            print(f"\n  更新: {updated}件 / スキップ: {skipped}件 / エラー: {errors}件\n")

            if updated > 0:
                print("4. HTML 再生成中...")
                with open(DATA_FILE, encoding='utf-8') as f:
                    data = json.load(f)
                generate_html(data)
                print("  ✓ electricity_dashboard.html を更新しました")
                csv_path = export_csv(data)
                if csv_path:
                    print(f"  ✓ {csv_path.name} を更新しました")
            else:
                print("  データに変更なし（HTMLは最新状態）")

            if not site_reachable:
                status = 'SITE_UNREACHABLE'
            elif dl_failed > 0 or errors > 0:
                status = 'PARTIAL_ERROR'
            elif updated > 0:
                status = 'UPDATED'
            else:
                status = 'NO_CHANGE'

            print("\n✅ 完了！ electricity_dashboard.html をブラウザで開いてください。")
            print("    （CSVも必要な場合: python update_dashboard.py --export-csv）")
        except Exception:
            import traceback
            status = 'EXCEPTION'
            print("\n✗ 予期しないエラーが発生しました:")
            traceback.print_exc(file=sys.stdout)
            raise
        finally:
            if enable_log:
                sys.stdout = orig_stdout
                latest_label = '-'
                if DATA_FILE.exists():
                    try:
                        with open(DATA_FILE, encoding='utf-8') as f:
                            d_meta = json.load(f)
                        latest_label = d_meta.get('meta', {}).get('last_updated', '-')
                    except Exception:
                        pass
                write_auto_logs(
                    started_at=started_at,
                    status=status,
                    latest=latest_label,
                    dl=dl,
                    dl_failed=dl_failed,
                    updated=updated,
                    skipped=skipped,
                    errors=errors,
                    updated_files=updated_files,
                    output_text=log_buf.getvalue(),
                )
                print(f"  📝 ログを保存しました: {LOG_HISTORY.name}, {LOG_LAST_RUN.name}")

        if fail_on_error and status in ('SITE_UNREACHABLE', 'PARTIAL_ERROR'):
            sys.exit(1)
        return

    # ────────── --fix-meta モード（最新月ファイルを再parseしてlatestを修復）──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--fix-meta':
        if not DATA_FILE.exists():
            print("data.json が見つかりません")
            sys.exit(1)
        with open(DATA_FILE, encoding='utf-8') as f:
            data = json.load(f)

        # price_ts の最新ラベルを特定
        if not data.get('price_ts'):
            print("price_ts が空です")
            sys.exit(1)
        def _lbl2int(l):
            yy, mm = l.split('/')
            yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
            return yr * 100 + int(mm)
        newest_lbl = max(data['price_ts'], key=lambda d: _lbl2int(d['label']))['label']
        print(f"  最新月: {newest_lbl}")

        # data_storage から最新月に対応するファイルを探して再parse
        storage_files = get_storage_files_sorted()
        target = None
        for p in reversed(storage_files):  # 新しい順に探す（_r優先）
            lbl = detect_period_label(p)
            if lbl == newest_lbl:
                target = p
                break

        if target:
            print(f"  再parse: {target.name}")
            entry = parse_egc_file(str(target))
            data['latest'] = entry
            yy, mm = newest_lbl.split('/')
            yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
            data['meta']['last_updated'] = f"{yr}年{int(mm)}月"
            with open(DATA_FILE, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            print(f"  ✓ latest を {entry['label_full']} で更新しました")
            print(f"    vol_breakdown: {'あり' if entry.get('vol_breakdown') else 'なし'}")
            print(f"    price_breakdown: {'あり' if entry.get('price_breakdown') else 'なし'}")
            print(f"    regulated: {'あり' if entry.get('regulated') else 'なし'}")
        else:
            print(f"  ⚠ data_storage に {newest_lbl} のファイルが見つかりません")
            print(f"  data_storage の場所: {STORAGE_DIR}")
            print(f"  data_storage の存在: {STORAGE_DIR.exists()}")
            if STORAGE_DIR.exists():
                all_f = list(STORAGE_DIR.glob('*.xlsx'))
                print(f"  data_storage 内ファイル数: {len(all_f)}")
                if all_f:
                    all_f.sort()
                    print(f"  最新ファイル: {all_f[-1].name}")
            print(f"  → 最新月ファイルを直接指定してください:")
            print(f"     python update_dashboard.py <最新月のファイル.xlsx>")

        generate_html(data)
        print("  ✓ HTML を再生成しました")
        sys.exit(0)

    # ────────── --export-csv モード（data.json を CSV に出力）──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--export-csv':
        if not DATA_FILE.exists():
            print("data.json が見つかりません")
            sys.exit(1)
        with open(DATA_FILE, encoding='utf-8') as f:
            data = json.load(f)

        out_arg = sys.argv[2] if len(sys.argv) >= 3 else None
        out_path = Path(out_arg) if out_arg else CSV_FILE

        result = export_csv(data, out_path)
        if result is None:
            print("  ⚠ 出力できるデータがありません（data.json の時系列が空です）")
            sys.exit(1)
        print(f"  ✓ CSV 出力完了: {result}")
        print(f"    行数: {len(data.get('price_ts', []))}件（label: 年月 をキーに横結合）")
        sys.exit(0)

    # ────────── --inspect モード（シート構造診断）──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--inspect':
        target = sys.argv[2] if len(sys.argv) >= 3 else None
        if target:
            files = [Path(target)]
        else:
            files = get_storage_files_sorted()
            if not files:
                print("data_storage にファイルがありません")
                sys.exit(1)
            # 失敗しそうなファイルを抽出（旧フォーマット候補）
            files = [f for f in files if not is_new_format(
                pd.ExcelFile(str(f)).sheet_names)][:5]
            print(f"旧フォーマット候補 最大5件を診断:\n")

        for fpath in files:
            fpath = Path(fpath)
            print(f"{'='*60}")
            print(f"ファイル: {fpath.name}")
            try:
                xl = pd.ExcelFile(str(fpath))
                sheets = xl.sheet_names
                print(f"シート数: {len(sheets)}")
                for s in sheets:
                    print(f"  シート名: {repr(s)}")
                    try:
                        df = pd.read_excel(xl, sheet_name=s, header=None, nrows=5)
                        print(f"  先頭5行×5列:")
                        for r in range(min(5, len(df))):
                            row = [repr(df.iloc[r,c]) if c < df.shape[1] else '' for c in range(min(5,df.shape[1]))]
                            print(f"    Row{r}: {row}")
                    except Exception as e:
                        print(f"  読み込みエラー: {e}")
                print(f"新フォーマット: {is_new_format(sheets)}")
                print(f"旧元号フォーマット: {is_old_era_format(sheets)}")
            except Exception as e:
                print(f"エラー: {e}")
            print()
        sys.exit(0)

    # ────────── 手動ファイル指定モード ──────────
    if len(sys.argv) < 2:
        print()
        print("使い方:")
        print("  python update_dashboard.py --auto                   # 自動ダウンロード＋更新（logs/に記録）")
        print("  python update_dashboard.py --auto --fail-on-error   # エラー/サイト未到達時に終了コード1")
        print("  python update_dashboard.py --auto --no-log          # ログ保存なしで自動実行")
        print("  python update_dashboard.py --export-csv             # data.json を CSV に出力")
        print("  python update_dashboard.py --list                   # 収集できるExcelリンク一覧を表示")
        print("  python update_dashboard.py --inspect                # 旧フォーマットのシート構造を診断")
        print("  python update_dashboard.py --inspect FILE.xlsx      # 特定ファイルを診断")
        print("  python update_dashboard.py <ファイル.xlsx>          # 手動でファイルを指定")
        sys.exit(0)

    path = sys.argv[1]
    if not os.path.exists(path):
        print(f"エラー: ファイルが見つかりません → {path}")
        sys.exit(1)

    print(f"  入力ファイル: {path}\n")

    print("1. Excel 読み込み中...")
    entry = parse_egc_file(path)
    print(f"   期間: {entry['label_full']} ({entry['period']})")
    print(f"   みなし単価: {entry['minashi']:.2f} 円/kWh")
    print(f"   新電力単価: {entry['shin']:.2f} 円/kWh")
    print(f"   市場シェア: みなし {entry['minashi_pct']}% / 新電力 {entry['shin_pct']}%")
    print()

    print("2. data.json 更新中...")
    data = update_data_json(entry)
    print()

    print("3. HTML 生成中...")
    generate_html(data)
    print()

    print("✅ 完了！ electricity_dashboard.html をブラウザで開いてください。")

if __name__ == '__main__':
    main()
