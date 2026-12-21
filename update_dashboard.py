#!/usr/bin/env python3
"""
EGC 電力取引ダッシュボード 月次更新スクリプト
=============================================
使い方:
  # EGCサイトから自動ダウンロード＋更新（推奨・外部ライブラリ不要）
  python update_dashboard.py --auto

  # data_storage の全Excelから data.json / HTML / CSV を完全再構築
  python update_dashboard.py --rebuild

  # 手動でファイルを指定
  python update_dashboard.py 20260220001b.xlsx

--auto モード:
  1. results.html と results_log.html からExcelリンクを収集
  2. data_storage/ に未保存ファイルのみダウンロード（既存はスキップ）
  3. 未処理ファイル・より新しい公表日の差し替えファイル（_r / 非_r 問わず）を data.json へ反映
  4. electricity_dashboard.html と electricity_data.csv を再生成
  5. logs/update_history.log と logs/last_run.log に実行記録を保存

ファイル命名規則（対応済み）:
  20260220001b.xlsx     通常版
  20230324001b_r.xlsx   修正版（_r）→ 同月データを上書き
  20251119001b.xlsx     _r なしの差し替え訂正版 → 同月でより新しい公表日なら自動上書き
  202201017001b.xlsx    日付9桁の異例パターンも対応

対象シート:
  販売電力量 / 販売額 / 契約口数 / 契約変更 / 規制料金（＋2026年1月度〜 域外みなし小売）
"""

import sys
import io
import json
import os
import re
import csv
import math
import time
import zipfile
import urllib.request
import urllib.error
import xml.etree.ElementTree as ET
from datetime import datetime, timezone, timedelta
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
# 取得できなければ新着・差し替えを見逃すおそれがあるページ（失敗時はエラー扱い）
REQUIRED_PAGES = LIST_PAGES[:2]
# /info/public/excel/ 以下の xlsx を全取得（スラッシュ1本・2本どちらも対応）
EXCEL_RE      = re.compile(r'/info/public/excel/+([A-Za-z0-9_]+\.xlsx)', re.IGNORECASE)
# ファイル名解析: [8-9桁日付+連番][バージョン文字][オプション_r]
FNAME_RE      = re.compile(r'^(\d+?)([a-z])((?:_r)?)\.xlsx$', re.IGNORECASE)

# 元号ベース年・シート名パターン「販売電力量(H30.2)」
ERA_BASE      = {'M': 1868, 'T': 1912, 'S': 1926, 'H': 1989, 'R': 2019}
ERA_SHEET_RE  = re.compile(r'([MTSHR])(\d+)\.(\d+)', re.IGNORECASE)

# ─────────────────────────────────────────
# ユーティリティ
# ─────────────────────────────────────────
def unit_price(sen_1000: float, mwh: float) -> float:
    """千円÷MWh → 円/kWh"""
    if not mwh:
        return 0.0
    return round(sen_1000 / mwh, 3)

def safe_float(val, default=None):
    if val is None or val == '' or val == '-':
        return default
    try:
        v = float(val)
        return default if (math.isnan(v) or math.isinf(v)) else v
    except Exception:
        return default

def label_to_int(lbl: str) -> int:
    yy, mm = lbl.split('/') if '/' in lbl else (lbl[:2], lbl[2:])
    yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
    return yr * 100 + int(mm)

def label_to_ym(lbl: str) -> str:
    """'26/7' -> '2026-07'"""
    yy, mm = lbl.split('/')
    yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
    return f"{yr:04d}-{int(mm):02d}"

# ─────────────────────────────────────────
# 標準ライブラリベースの軽量 .xlsx リーダー
# ─────────────────────────────────────────
_XLSX_NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
_CELL_COL_RE = re.compile(r'^([A-Z]+)')

class _SheetGrid:
    """シート1枚分の疎行列ラッパー"""
    def __init__(self, rows: dict[int, dict[int, object]]):
        self._rows = rows
        self.nrows = (max(rows.keys()) + 1) if rows else 0
        self.ncols = (max((max(r.keys()) for r in rows.values()), default=-1) + 1) if rows else 0

    def get(self, r: int, c: int, default=None):
        row = self._rows.get(r)
        if not row:
            return default
        return row.get(c, default)

    def text(self, r: int, c: int) -> str:
        v = self.get(r, c, '')
        return '' if v is None else str(v).strip()

    def num(self, r: int, c: int, default=0.0):
        return safe_float(self.get(r, c), default)

    def find_row(self, keyword: str, col: int = 0, start_row: int = 0) -> int | None:
        for r in sorted(self._rows.keys()):
            if r < start_row:
                continue
            if keyword in self.text(r, col):
                return r
        return None


class _XlsxWorkbook:
    """pandas/openpyxl 不要で .xlsx を高速に読み込むリーダー"""
    def __init__(self, path: str | Path):
        self.path = Path(path)
        self._z = zipfile.ZipFile(self.path, 'r')
        self._sst: list[str] = []
        self._sheet_targets: dict[str, str] = {}
        self.sheet_names: list[str] = []
        self._load_meta()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        self.close()

    def close(self):
        try:
            self._z.close()
        except Exception:
            pass

    def _load_meta(self):
        names = set(self._z.namelist())
        if 'xl/sharedStrings.xml' in names:
            root = ET.fromstring(self._z.read('xl/sharedStrings.xml'))
            for si in root.findall('m:si', _XLSX_NS):
                # <rPh>（ふりがな）を除外して本文のみ抽出
                parts = []
                for child in si:
                    tag = child.tag.split('}')[-1]
                    if tag == 't':
                        parts.append(child.text or '')
                    elif tag == 'r':
                        t = child.find('m:t', _XLSX_NS)
                        if t is not None and t.text:
                            parts.append(t.text)
                self._sst.append(''.join(parts).replace('\n', ' ').strip())

        wb = ET.fromstring(self._z.read('xl/workbook.xml'))
        rels = ET.fromstring(self._z.read('xl/_rels/workbook.xml.rels'))
        rmap = {r.attrib['Id']: r.attrib['Target'] for r in rels}
        rid_attr = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
        for sh in wb.findall('.//m:sheet', _XLSX_NS):
            sname = sh.attrib['name']
            rid = sh.attrib[rid_attr]
            target = rmap[rid].lstrip('/')
            if target not in names:
                target = 'xl/' + target
            self.sheet_names.append(sname)
            self._sheet_targets[sname] = target

    def read_sheet(self, sheet_name: str, max_row: int | None = None) -> _SheetGrid:
        target = self._sheet_targets[sheet_name]
        root = ET.fromstring(self._z.read(target))
        rows: dict[int, dict[int, object]] = {}
        for row_el in root.findall('.//m:sheetData/m:row', _XLSX_NS):
            ridx = int(row_el.attrib['r']) - 1
            if max_row is not None and ridx >= max_row:
                break
            rdict: dict[int, object] = {}
            for c_el in row_el.findall('m:c', _XLSX_NS):
                ref = c_el.attrib.get('r', '')
                m = _CELL_COL_RE.match(ref)
                if not m:
                    continue
                cidx = 0
                for ch in m.group(1):
                    cidx = cidx * 26 + (ord(ch) - ord('A') + 1)
                cidx -= 1
                ctype = c_el.attrib.get('t')
                if ctype == 'inlineStr':
                    t_el = c_el.find('.//m:t', _XLSX_NS)
                    if t_el is not None and t_el.text is not None:
                        rdict[cidx] = t_el.text.replace('\n', ' ').strip()
                else:
                    v_el = c_el.find('m:v', _XLSX_NS)
                    if v_el is not None and v_el.text is not None:
                        if ctype == 's':
                            rdict[cidx] = self._sst[int(v_el.text)]
                        elif ctype == 'str':
                            rdict[cidx] = v_el.text.replace('\n', ' ').strip()
                        else:
                            rdict[cidx] = v_el.text
            if rdict:
                rows[ridx] = rdict
        return _SheetGrid(rows)


def _excel_serial_to_ym(val) -> tuple[int, int] | None:
    """Excel シリアル日付値（例: 46204 -> 2026-07）またはISO日付文字列を (year, month) に変換"""
    if val is None or val == '':
        return None
    s = str(val).strip()
    m = re.match(r'^(20\d{2})[-/](\d{1,2})', s)
    if m:
        yr, mo = int(m.group(1)), int(m.group(2))
        if 2015 <= yr <= 2035 and 1 <= mo <= 12:
            return yr, mo
    num = safe_float(val)
    if num is not None and 40000 <= num <= 55000:
        dt = datetime(1899, 12, 30) + timedelta(days=int(num))
        if 2015 <= dt.year <= 2035:
            return dt.year, dt.month
    return None

# ─────────────────────────────────────────
# フォーマット判定・期間検出
# ─────────────────────────────────────────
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

def is_supported_format(sheet_names):
    """共通判定: '販売電力量'で始まるシートと'販売額'で始まるシートが両方存在"""
    return (get_sheet(sheet_names, '販売電力量') is not None and
            get_sheet(sheet_names, '販売額') is not None)

def _extract_period_from_wb(wb: _XlsxWorkbook, vol_grid: _SheetGrid, vol_sheet: str) -> tuple[str, str, str]:
    """期間取得: ①シート名元号 ②Row0日付シリアル ③Row0文字列元号 ④Row0 col1 YYYYMM"""
    era_info = get_era_year_month(wb.sheet_names)
    if era_info:
        return make_period_info(*era_info)

    cell0 = vol_grid.get(0, 0)
    ym = _excel_serial_to_ym(cell0)
    if ym:
        return make_period_info(*ym)

    GENGO_RE_CELL = re.compile(r'(明治|大正|昭和|平成|令和)(\d+|元)年(\d+)月')
    ERA_KANJI = {'明治':1868,'大正':1912,'昭和':1926,'平成':1989,'令和':2019}
    m = GENGO_RE_CELL.search(str(cell0 or ''))
    if m:
        yr = 1 if m.group(2) == '元' else int(m.group(2))
        mo = int(m.group(3))
        return make_period_info(ERA_KANJI[m.group(1)] + yr - 1, mo)

    c1 = safe_float(vol_grid.get(0, 1))
    if c1 is not None and 201600 <= int(c1) <= 203512:
        yyyymm = int(c1)
        return make_period_info(yyyymm // 100, yyyymm % 100)

    raise ValueError(f"期間を特定できません: Row0={repr(cell0)}, シート={vol_sheet}")

_AREA_ALIASES = {'東京': ('東京', '東電')}

def _assert_label(actual: str, expected: str, context: str):
    if expected not in actual:
        raise ValueError(f"書式変更を検知 ({context}): 期待='{expected}' 実際={actual!r}")

def _assert_area(actual: str, area: str, context: str):
    candidates = _AREA_ALIASES.get(area, (area,))
    if not any(c in actual for c in candidates):
        raise ValueError(f"書式変更を検知 ({context}): 期待={candidates} 実際={actual!r}")

def parse_egc_file(path: str | Path) -> dict:
    """EGC 電力取引報 Excel を検証付きで解析（2016年4月〜最新フォーマット全対応）"""
    with _XlsxWorkbook(path) as wb:
        if not is_supported_format(wb.sheet_names):
            raise ValueError(
                f"未対応のフォーマットです\n"
                f"  シート: {wb.sheet_names}\n"
                f"  対応: 販売電力量 / 販売額 / 契約口数 / 契約変更 / 規制料金"
            )
        return _parse_egc_workbook(wb)

def _parse_egc_workbook(wb: _XlsxWorkbook) -> dict:
    sheets = wb.sheet_names
    vol_sheet   = get_sheet(sheets, '販売電力量')
    price_sheet = get_sheet(sheets, '販売額')
    kuchi_sheet = get_sheet(sheets, '契約口数')
    reg_sheet   = get_sheet(sheets, '規制料金')
    chg_sheet   = get_sheet(sheets, '契約変更')

    sv = wb.read_sheet(vol_sheet, max_row=40)
    period, label, label_full = _extract_period_from_wb(wb, sv, vol_sheet)

    # ── 1. 販売電力量 (単位: MWh) ──
    _assert_label(sv.text(15, 0), '合計', f'{vol_sheet} R15[0]')
    for i, area in enumerate(AREAS):
        _assert_area(sv.text(5 + i, 0), area, f'{vol_sheet} R{5+i}[0]')

    # ヘッダー行(Row3)から旧/中間/新の3世代レイアウトを自動判定
    h3_col3 = sv.text(3, 3)
    h3_col6 = sv.text(3, 6)
    if '低圧計' not in h3_col3:    # 旧(2016/4〜2018/3)
        _m_tei_d_col, _m_tei_e_col = 3, 4
        _s_tokko_col, _s_ko_col, _s_tei_d_col, _s_tei_e_col = 7, 8, 9, 10
        _a_tokko_col, _a_ko_col, _a_tei_d_col, _a_tei_e_col = 13, 14, 15, 16
    elif '合計' not in h3_col6:    # 中間(2018/4〜2020/3)
        _m_tei_d_col, _m_tei_e_col = 4, 5
        _s_tokko_col, _s_ko_col, _s_tei_d_col, _s_tei_e_col = 8, 9, 11, 12
        _a_tokko_col, _a_ko_col, _a_tei_d_col, _a_tei_e_col = 15, 16, 18, 19
    else:                          # 新(2020/4〜現在)
        _m_tei_d_col, _m_tei_e_col = 4, 5
        _s_tokko_col, _s_ko_col, _s_tei_d_col, _s_tei_e_col = 8, 9, 11, 12
        _a_tokko_col, _a_ko_col, _a_tei_d_col, _a_tei_e_col = 15, 16, 18, 19

    m_tokko = sv.num(15, 1);            m_ko    = sv.num(15, 2)
    m_tei_d = sv.num(15, _m_tei_d_col); m_tei_e = sv.num(15, _m_tei_e_col)
    s_tokko = sv.num(15, _s_tokko_col); s_ko    = sv.num(15, _s_ko_col)
    s_tei_d = sv.num(15, _s_tei_d_col); s_tei_e = sv.num(15, _s_tei_e_col)

    # 全期間で「その他需要」を除外した4区分合計に統一（2020/4以降の公式「合計」と完全一致）
    m_total = m_tokko + m_ko + m_tei_d + m_tei_e
    s_total = s_tokko + s_ko + s_tei_d + s_tei_e

    # ── 2. 販売額 (単位: 千円) ──
    sp = wb.read_sheet(price_sheet, max_row=40)
    _assert_label(sp.text(5, 0),  '全国', f'{price_sheet} R05[0]')
    _assert_label(sp.text(11, 0), '全国', f'{price_sheet} R11[0]')
    for i, area in enumerate(AREAS):
        _assert_area(sp.text(17 + i, 0), area, f'{price_sheet} R{17+i}[0]')

    is_old_price = '低圧計' not in sp.text(3, 3)
    _p_tei_d_col = 3 if is_old_price else 4
    _p_tei_e_col = 4 if is_old_price else 5
    _p_total_col = 5 if is_old_price else 6

    ms_tokko = sp.num(5, 1);            ms_ko    = sp.num(5, 2)
    ms_tei_d = sp.num(5, _p_tei_d_col); ms_tei_e = sp.num(5, _p_tei_e_col)
    ms_total = sp.num(5, _p_total_col)

    ss_tokko = sp.num(11, 1);            ss_ko    = sp.num(11, 2)
    ss_tei_d = sp.num(11, _p_tei_d_col); ss_tei_e = sp.num(11, _p_tei_e_col)
    ss_total = sp.num(11, _p_total_col)

    # ── 3. 地域別（合計単価＋電圧別単価＋みなし/新電力販売量＋シェア）──
    regional = []
    for i, area in enumerate(AREAS):
        rv = 5 + i
        rp = 17 + i
        mwh_m = sv.num(rv, 1) + sv.num(rv, 2) + sv.num(rv, _m_tei_d_col) + sv.num(rv, _m_tei_e_col)
        mwh_s = sv.num(rv, _s_tokko_col) + sv.num(rv, _s_ko_col) + sv.num(rv, _s_tei_d_col) + sv.num(rv, _s_tei_e_col)
        all_tokko = sv.num(rv, _a_tokko_col)
        all_ko    = sv.num(rv, _a_ko_col)
        all_tei_d = sv.num(rv, _a_tei_d_col)
        all_tei_e = sv.num(rv, _a_tei_e_col)
        mwh_t = all_tokko + all_ko + all_tei_d + all_tei_e
        area_sum_ms = mwh_m + mwh_s

        regional.append({
            'area':        area,
            'total':       unit_price(sp.num(rp, _p_total_col), mwh_t),
            'tokko':       unit_price(sp.num(rp, 1), all_tokko),
            'ko':          unit_price(sp.num(rp, 2), all_ko),
            'tei_d':       unit_price(sp.num(rp, _p_tei_d_col), all_tei_d),
            'tei_e':       unit_price(sp.num(rp, _p_tei_e_col), all_tei_e),
            'minashi_mwh': round(mwh_m / 1e6, 3),  # 単位: TWh (= 百万MWh)
            'shin_mwh':    round(mwh_s / 1e6, 3),  # 単位: TWh (= 百万MWh)
            'shin_pct':    round(mwh_s / area_sum_ms * 100, 1) if area_sum_ms > 0 else 0.0,
        })

    # ── 4. 契約口数 (単位: 件) ──
    contract_counts = None
    if kuchi_sheet:
        sk = wb.read_sheet(kuchi_sheet, max_row=32)
        _assert_label(sk.text(5, 0),  '全国', f'{kuchi_sheet} R05[0]')
        _assert_label(sk.text(11, 0), '全国', f'{kuchi_sheet} R11[0]')
        is_old_k = '低圧計' not in sk.text(3, 3)
        _k_d = 3 if is_old_k else 4
        _k_e = 4 if is_old_k else 5
        _k_t = 5 if is_old_k else 6

        km_tokko = int(round(sk.num(5, 1)));   km_ko    = int(round(sk.num(5, 2)))
        km_tei_d = int(round(sk.num(5, _k_d))); km_tei_e = int(round(sk.num(5, _k_e)))
        km_total = int(round(sk.num(5, _k_t)))

        ks_tokko = int(round(sk.num(11, 1)));   ks_ko    = int(round(sk.num(11, 2)))
        ks_tei_d = int(round(sk.num(11, _k_d))); ks_tei_e = int(round(sk.num(11, _k_e)))
        ks_total = int(round(sk.num(11, _k_t)))

        ktot = km_total + ks_total
        area_counts = []
        for i, area in enumerate(AREAS):
            _assert_area(sk.text(17 + i, 0), area, f'{kuchi_sheet} R{17+i}[0]')
            area_counts.append({'area': area, 'total': int(round(sk.num(17 + i, _k_t)))})

        contract_counts = {
            'm_total': km_total, 's_total': ks_total,
            'm_tokko': km_tokko, 'm_ko': km_ko, 'm_tei_d': km_tei_d, 'm_tei_e': km_tei_e,
            's_tokko': ks_tokko, 's_ko': ks_ko, 's_tei_d': ks_tei_d, 's_tei_e': ks_tei_e,
            'shin_count_pct':      round(ks_total / ktot * 100, 1) if ktot > 0 else 0.0,
            'm_kwh_per_contract_d': round(m_tei_d * 1000.0 / km_tei_d, 1) if km_tei_d > 0 else None,
            's_kwh_per_contract_d': round(s_tei_d * 1000.0 / ks_tei_d, 1) if ks_tei_d > 0 else None,
            'm_yen_per_contract_d': round(ms_tei_d * 1000.0 / km_tei_d, 0) if km_tei_d > 0 else None,
            's_yen_per_contract_d': round(ss_tei_d * 1000.0 / ks_tei_d, 0) if ks_tei_d > 0 else None,
            'areas': area_counts,
        }

    # ── 5. 規制料金比率・経過措置単価（全国） ──
    reg_areas = AREAS + ['全国']
    if reg_sheet:
        sr = wb.read_sheet(reg_sheet, max_row=15)
        _assert_label(sr.text(4, 1),  '経過措置',     f'{reg_sheet} R04[1]')
        _assert_label(sr.text(7, 1),  '自由料金比率', f'{reg_sheet} R07[1]')
        _assert_label(sr.text(2, 22), '全国',         f'{reg_sheet} R02[22]')

        free_d, free_e = [], []
        for i in range(len(reg_areas)):
            free_d.append(safe_float(sr.get(7, 2 + i * 2)))
            free_e.append(safe_float(sr.get(7, 3 + i * 2)))

        reg_vol_d = sr.num(4, 22); reg_vol_e = sr.num(4, 23)
        reg_sen_d = sr.num(8, 22); reg_sen_e = sr.num(8, 23)
        reg_cnt_d = int(round(sr.num(9, 22))) if sr.num(9, 22) else None
        reg_cnt_e = int(round(sr.num(9, 23))) if sr.num(9, 23) else None

        reg_price_d  = unit_price(reg_sen_d, reg_vol_d) if reg_vol_d > 0 and reg_sen_d > 0 else None
        reg_price_e  = unit_price(reg_sen_e, reg_vol_e) if reg_vol_e > 0 and reg_sen_e > 0 else None
        free_vol_d   = m_tei_d - reg_vol_d
        free_sen_d   = ms_tei_d - reg_sen_d
        free_vol_e   = m_tei_e - reg_vol_e
        free_sen_e   = ms_tei_e - reg_sen_e
        free_price_d = unit_price(free_sen_d, free_vol_d) if free_vol_d > 0 and free_sen_d > 0 else None
        free_price_e = unit_price(free_sen_e, free_vol_e) if free_vol_e > 0 and free_sen_e > 0 else None
    else:
        free_d = [None] * len(reg_areas)
        free_e = [None] * len(reg_areas)
        reg_price_d = reg_price_e = free_price_d = free_price_e = None
        reg_cnt_d = reg_cnt_e = None

    # ── 6. 契約変更・スイッチング（一般送配電＋社内変更含む） ──
    if chg_sheet:
        sc = wb.read_sheet(chg_sheet, max_row=30)
        _assert_label(sc.text(3, 13), '合計',   f'{chg_sheet} R03[13]')
        _assert_label(sc.text(8, 0),  'みなし', f'{chg_sheet} R08[0]')
        _assert_label(sc.text(12, 0), 'その他', f'{chg_sheet} R12[0]')
        _assert_label(sc.text(19, 0), 'みなし', f'{chg_sheet} R19[0]')

        contracts = {
            'dso_new':        int(round(sc.num(4, 13) + sc.num(5, 13))),
            'dso_cancel':     int(round(sc.num(6, 13) + sc.num(7, 13))),
            'minashi_new':    int(round(sc.num(8, 13) + sc.num(9, 13))),
            'minashi_cancel': int(round(sc.num(10, 13) + sc.num(11, 13))),
            'shin_new':       int(round(sc.num(12, 13) + sc.num(13, 13))),
            'shin_cancel':    int(round(sc.num(14, 13) + sc.num(15, 13))),
        }
        switching = {
            'minashi_to_shin':      int(round(sc.num(19, 13))),
            'shin_to_minashi':      int(round(sc.num(20, 13))),
            'shin_to_shin':         int(round(sc.num(21, 13))),
            'internal_reg_to_free': int(round(sc.num(25, 13))) if '特定小売' in sc.text(25, 1) else 0,
            'internal_free_to_reg': int(round(sc.num(26, 13))) if 'その他'   in sc.text(26, 1) else 0,
        }
    else:
        contracts = {'dso_new':0,'dso_cancel':0,'minashi_new':0,'minashi_cancel':0,'shin_new':0,'shin_cancel':0}
        switching = {'minashi_to_shin':0,'shin_to_minashi':0,'shin_to_shin':0,'internal_reg_to_free':0,'internal_free_to_reg':0}

    # ── 7. 域外みなし小売（2026年1月度〜新設テーブル） ──
    ekigai = None
    ek_vol_hdr = sv.find_row('域外みなし', col=0, start_row=16)
    ek_prc_hdr = sp.find_row('域外みなし', col=0, start_row=28)
    if ek_vol_hdr is not None:
        r_nat = sv.find_row('全国計', col=0, start_row=ek_vol_hdr)
        # エリア別表は「表題（域外みなし小売 合計）→ 供給区域ヘッダー → 域外みなし → 全体」の順。
        # 表題も「域外みなし」で始まるため、必ずヘッダー行より下からデータ行を探す
        ek_ctx = f'{vol_sheet} 域外みなし表'
        if r_nat is None:
            raise ValueError(f"書式変更を検知 ({ek_ctx}): 全国計の行が見つかりません")
        r_ahdr = sv.find_row('供給', col=0, start_row=r_nat + 1)
        r_area = sv.find_row('域外みなし', col=0, start_row=r_ahdr + 1) if r_ahdr is not None else None
        r_all  = sv.find_row('全体', col=0, start_row=r_area + 1) if r_area is not None else None
        if r_all is None:
            raise ValueError(f"書式変更を検知 ({ek_ctx}): エリア別の行が見つかりません")
        for i, area in enumerate(AREAS):
            _assert_area(sv.text(r_ahdr, 1 + i), area, f'{ek_ctx} R{r_ahdr}[{1+i}]')
        r_pnat = sp.find_row('全国計', col=0, start_row=ek_prc_hdr) if ek_prc_hdr is not None else None
        ek_tokko = sv.num(r_nat, 1); ek_ko = sv.num(r_nat, 2)
        ek_tei_d = sv.num(r_nat, 4); ek_tei_e = sv.num(r_nat, 5)
        ek_tot   = sv.num(r_nat, 6) or (ek_tokko + ek_ko + ek_tei_d + ek_tei_e)

        ep_tokko = sp.num(r_pnat, 1) if r_pnat is not None else 0.0
        ep_ko    = sp.num(r_pnat, 2) if r_pnat is not None else 0.0
        ep_tei_d = sp.num(r_pnat, 4) if r_pnat is not None else 0.0
        ep_tei_e = sp.num(r_pnat, 5) if r_pnat is not None else 0.0
        ep_tot   = sp.num(r_pnat, 6) if r_pnat is not None else 0.0

        ek_areas = []
        for i, area in enumerate(AREAS):
            av = sv.num(r_area, 1 + i)
            tv = sv.num(r_all, 1 + i)
            ek_areas.append({
                'area':       area,
                'ekigai_twh': round(av / 1e6, 3),
                'total_twh':  round(tv / 1e6, 3),
                'share_pct':  round(av / tv * 100, 2) if tv > 0 else 0.0,
            })
        # 検算: エリア別の合計は全国計と一致するはず（許容差0.1%）
        area_sum = sum(sv.num(r_area, 1 + i) for i in range(len(AREAS)))
        if abs(area_sum - ek_tot) > max(1.0, ek_tot * 0.001):
            raise ValueError(f"域外みなしのエリア別合計が全国計と不一致: {area_sum} / {ek_tot}")

        ekigai = {
            'total_twh':   round(ek_tot / 1e6, 3),
            'tokko_twh':   round(ek_tokko / 1e6, 3),
            'ko_twh':      round(ek_ko / 1e6, 3),
            'tei_d_twh':   round(ek_tei_d / 1e6, 3),
            'tei_e_twh':   round(ek_tei_e / 1e6, 3),
            'unit_price':  unit_price(ep_tot, ek_tot) if ep_tot > 0 else None,
            'price_tokko': unit_price(ep_tokko, ek_tokko) if ep_tokko > 0 else None,
            'price_ko':    unit_price(ep_ko, ek_ko) if ep_ko > 0 else None,
            'price_tei_d': unit_price(ep_tei_d, ek_tei_d) if ep_tei_d > 0 else None,
            'price_tei_e': unit_price(ep_tei_e, ek_tei_e) if ep_tei_e > 0 else None,
            'areas':       ek_areas,
        }

    # ── 8. 集計 ──
    minashi_unit = unit_price(ms_total, m_total)
    shin_unit    = unit_price(ss_total, s_total)

    return {
        'period':      period,
        'label':       label,
        'label_full':  label_full,
        'minashi':     minashi_unit,
        'shin':        shin_unit,
        'diff':        round(shin_unit - minashi_unit, 3),
        'minashi_mwh': round(m_total / 1e6, 3),
        'shin_mwh':    round(s_total / 1e6, 3),
        'minashi_pct': round(m_total / (m_total + s_total) * 100, 1) if (m_total + s_total) > 0 else 0.0,
        'shin_pct':    round(s_total / (m_total + s_total) * 100, 1) if (m_total + s_total) > 0 else 0.0,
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
        'regional':        regional,
        'contract_counts': contract_counts,
        'regulated': {
            'areas':        reg_areas,
            'free_ratio_d': free_d,
            'free_ratio_e': free_e,
            'reg_price_d':  reg_price_d,
            'free_price_d': free_price_d,
            'reg_price_e':  reg_price_e,
            'free_price_e': free_price_e,
            'reg_count_d':  reg_cnt_d,
            'reg_count_e':  reg_cnt_e,
        },
        'contracts': contracts,
        'switching': switching,
        'ekigai':    ekigai,
    }

# ─────────────────────────────────────────
# data.json 更新
# ─────────────────────────────────────────
_TS_KEYS = [
    'price_ts', 'share_ts', 'vol_ts', 'vol_price_ts',
    'regional_ts', 'regulated_ts', 'contracts_ts', 'switching_ts',
    'contracts_count_ts', 'ekigai_ts',
]

def _empty_data_dict() -> dict:
    d = {k: [] for k in _TS_KEYS}
    d['latest'] = {}
    d['meta'] = {'last_updated': '', 'source': 'EGC 電力・ガス取引監視等委員会', 'source_files': {}}
    return d

def _remove_label_from_data_obj(data: dict, label: str):
    for key in _TS_KEYS:
        data[key] = [d for d in data.get(key, []) if d.get('label') != label]

def _remove_label_from_data(label: str):
    """指定ラベルのエントリを全時系列から削除（上書き用）"""
    if not DATA_FILE.exists():
        return
    with open(DATA_FILE, encoding='utf-8') as f:
        data = json.load(f)
    _remove_label_from_data_obj(data, label)
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def _merge_entry_into_data(data: dict, new_entry: dict, source_fname: str | None = None, overwrite: bool = False):
    for key in _TS_KEYS:
        data.setdefault(key, [])
    data.setdefault('latest', {})
    data.setdefault('meta', {})

    lbl = new_entry['label']
    if overwrite:
        _remove_label_from_data_obj(data, lbl)

    existing = {d['label'] for d in data['price_ts']}
    is_new = lbl not in existing

    if is_new:
        data['price_ts'].append({
            'label':   lbl,
            'minashi': new_entry['minashi'],
            'shin':    new_entry['shin'],
            'diff':    new_entry['diff'],
        })
        data['share_ts'].append({
            'label':       lbl,
            'minashi_pct': new_entry['minashi_pct'],
            'shin_pct':    new_entry['shin_pct'],
            'minashi_mwh': new_entry['minashi_mwh'],
            'shin_mwh':    new_entry['shin_mwh'],
        })
        vb = new_entry['vol_breakdown']
        data['vol_ts'].append({
            'label': lbl,
            'm_tokko': vb['minashi']['tokko'], 'm_ko': vb['minashi']['ko'],
            'm_tei_d': vb['minashi']['tei_d'], 'm_tei_e': vb['minashi']['tei_e'],
            's_tokko': vb['shin']['tokko'],    's_ko': vb['shin']['ko'],
            's_tei_d': vb['shin']['tei_d'],    's_tei_e': vb['shin']['tei_e'],
        })
        pb = new_entry['price_breakdown']
        data['vol_price_ts'].append({
            'label': lbl,
            'm_tokko': pb['minashi']['tokko'], 'm_ko': pb['minashi']['ko'],
            'm_tei_d': pb['minashi']['tei_d'], 'm_tei_e': pb['minashi']['tei_e'],
            's_tokko': pb['shin']['tokko'],    's_ko': pb['shin']['ko'],
            's_tei_d': pb['shin']['tei_d'],    's_tei_e': pb['shin']['tei_e'],
        })
        data['regional_ts'].append({
            'label': lbl,
            'areas': [{
                'area':        r['area'],
                'total':       r['total'],
                'tokko':       r.get('tokko'),
                'ko':          r.get('ko'),
                'tei_d':       r.get('tei_d'),
                'tei_e':       r.get('tei_e'),
                'minashi_mwh': r['minashi_mwh'],
                'shin_mwh':    r['shin_mwh'],
                'shin_pct':    r.get('shin_pct'),
            } for r in new_entry['regional']],
        })
        reg = new_entry['regulated']
        idx_jp = reg['areas'].index('全国')
        fd = reg['free_ratio_d'][idx_jp]
        fe = reg['free_ratio_e'][idx_jp]
        data['regulated_ts'].append({
            'label':        lbl,
            'free_d':       fd,
            'free_e':       fe,
            'free_d_pct':   round(fd * 100, 1) if fd is not None else None,
            'free_e_pct':   round(fe * 100, 1) if fe is not None else None,
            'reg_price_d':  reg.get('reg_price_d'),
            'free_price_d': reg.get('free_price_d'),
            'reg_price_e':  reg.get('reg_price_e'),
            'free_price_e': reg.get('free_price_e'),
            'reg_count_d':  reg.get('reg_count_d'),
            'reg_count_e':  reg.get('reg_count_e'),
        })
        con = new_entry['contracts']
        data['contracts_ts'].append({
            'label':          lbl,
            'dso_new':        con.get('dso_new', 0),
            'dso_cancel':     con.get('dso_cancel', 0),
            'net_dso':        con.get('dso_new', 0) - con.get('dso_cancel', 0),
            'minashi_new':    con['minashi_new'],
            'minashi_cancel': con['minashi_cancel'],
            'shin_new':       con['shin_new'],
            'shin_cancel':    con['shin_cancel'],
            'net_minashi':    con['minashi_new'] - con['minashi_cancel'],
            'net_shin':       con['shin_new']    - con['shin_cancel'],
        })
        sw = new_entry['switching']
        data['switching_ts'].append({
            'label':                lbl,
            'minashi_to_shin':      sw['minashi_to_shin'],
            'shin_to_minashi':      sw['shin_to_minashi'],
            'shin_to_shin':         sw['shin_to_shin'],
            'net':                  sw['minashi_to_shin'] - sw['shin_to_minashi'],
            'internal_reg_to_free': sw.get('internal_reg_to_free', 0),
            'internal_free_to_reg': sw.get('internal_free_to_reg', 0),
            'internal_net':         sw.get('internal_reg_to_free', 0) - sw.get('internal_free_to_reg', 0),
        })
        cc = new_entry.get('contract_counts')
        if cc:
            data['contracts_count_ts'].append({
                'label':                lbl,
                'm_total':              cc['m_total'],
                's_total':              cc['s_total'],
                'm_tokko':              cc['m_tokko'],
                'm_ko':                 cc['m_ko'],
                'm_tei_d':              cc['m_tei_d'],
                'm_tei_e':              cc['m_tei_e'],
                's_tokko':              cc['s_tokko'],
                's_ko':                 cc['s_ko'],
                's_tei_d':              cc['s_tei_d'],
                's_tei_e':              cc['s_tei_e'],
                'shin_count_pct':       cc['shin_count_pct'],
                'm_kwh_per_contract_d': cc['m_kwh_per_contract_d'],
                's_kwh_per_contract_d': cc['s_kwh_per_contract_d'],
                'm_yen_per_contract_d': cc['m_yen_per_contract_d'],
                's_yen_per_contract_d': cc['s_yen_per_contract_d'],
            })
        ek = new_entry.get('ekigai')
        if ek:
            data['ekigai_ts'].append({
                'label':       lbl,
                'total_twh':   ek['total_twh'],
                'tokko_twh':   ek['tokko_twh'],
                'ko_twh':      ek['ko_twh'],
                'tei_d_twh':   ek['tei_d_twh'],
                'tei_e_twh':   ek['tei_e_twh'],
                'unit_price':  ek['unit_price'],
                'price_tokko': ek['price_tokko'],
                'price_ko':    ek['price_ko'],
                'price_tei_d': ek['price_tei_d'],
                'price_tei_e': ek['price_tei_e'],
                'areas':       ek['areas'],
            })

    cur_latest_lbl = data['latest'].get('label', '00/1')
    if label_to_int(lbl) >= label_to_int(cur_latest_lbl):
        data['latest'] = new_entry

    for key in _TS_KEYS:
        data[key].sort(key=lambda d: label_to_int(d['label']))

    if data['price_ts']:
        newest_lbl = data['price_ts'][-1]['label']
        yy, mm = newest_lbl.split('/')
        yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
        newest_full = f"{yr}年{int(mm)}月"
    else:
        newest_full = new_entry['label_full']

    meta = data.setdefault('meta', {})
    meta['last_updated'] = newest_full
    meta['source'] = 'EGC 電力・ガス取引監視等委員会'
    if source_fname:
        sf = meta.setdefault('source_files', {})
        sf[lbl] = source_fname

def update_data_json(new_entry: dict, source_fname: str | None = None, overwrite: bool = False):
    if DATA_FILE.exists():
        with open(DATA_FILE, encoding='utf-8') as f:
            data = json.load(f)
    else:
        data = _empty_data_dict()

    _merge_entry_into_data(data, new_entry, source_fname=source_fname, overwrite=overwrite)
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"  ✓ data.json 更新完了 (price_ts: {len(data['price_ts'])}件, latest: {data['meta']['last_updated']})")
    return data

# ─────────────────────────────────────────
# CSV エクスポート
# ─────────────────────────────────────────
def export_csv(data: dict, out_path: Path = None) -> Path:
    """
    data.json の全時系列を label（年月）をキーに横結合し、Excel対応(UTF-8 BOM)で1枚のCSVに出力する。
    """
    out_path = out_path or CSV_FILE
    rows: dict[str, dict] = {}

    def get(lbl):
        return rows.setdefault(lbl, {'年月': label_to_ym(lbl), 'label': lbl})

    for d in data.get('price_ts', []):
        r = get(d['label'])
        r['みなし単価_円kWh'] = d.get('minashi')
        r['新電力単価_円kWh'] = d.get('shin')
        r['単価差_円kWh']    = d.get('diff')

    for d in data.get('share_ts', []):
        r = get(d['label'])
        r['みなしシェア_%']   = d.get('minashi_pct')
        r['新電力シェア_%']   = d.get('shin_pct')
        r['みなし販売量_TWh'] = d.get('minashi_mwh')
        r['新電力販売量_TWh'] = d.get('shin_mwh')

    for d in data.get('contracts_count_ts', []):
        r = get(d['label'])
        r['みなし契約口数_件']          = d.get('m_total')
        r['新電力契約口数_件']          = d.get('s_total')
        r['新電力契約口数シェア_%']     = d.get('shin_count_pct')
        r['みなし電灯_月間使用量_kWh口'] = d.get('m_kwh_per_contract_d')
        r['新電力電灯_月間使用量_kWh口'] = d.get('s_kwh_per_contract_d')
        r['みなし電灯_月額売上_円口']   = d.get('m_yen_per_contract_d')
        r['新電力電灯_月額売上_円口']   = d.get('s_yen_per_contract_d')

    vol_cols = {
        'm_tokko': 'みなし_特高_TWh', 'm_ko': 'みなし_高圧_TWh',
        'm_tei_d': 'みなし_電灯_TWh', 'm_tei_e': 'みなし_電力_TWh',
        's_tokko': '新電力_特高_TWh', 's_ko': '新電力_高圧_TWh',
        's_tei_d': '新電力_電灯_TWh', 's_tei_e': '新電力_電力_TWh',
    }
    for d in data.get('vol_ts', []):
        r = get(d['label'])
        for k, col in vol_cols.items():
            r[col] = d.get(k)

    price_cols = {
        'm_tokko': 'みなし_特高_単価', 'm_ko': 'みなし_高圧_単価',
        'm_tei_d': 'みなし_電灯_単価', 'm_tei_e': 'みなし_電力_単価',
        's_tokko': '新電力_特高_単価', 's_ko': '新電力_高圧_単価',
        's_tei_d': '新電力_電灯_単価', 's_tei_e': '新電力_電力_単価',
    }
    for d in data.get('vol_price_ts', []):
        r = get(d['label'])
        for k, col in price_cols.items():
            r[col] = d.get(k)

    for d in data.get('regional_ts', []):
        r = get(d['label'])
        for a in d.get('areas', []):
            area = a.get('area', '')
            r[f'{area}_単価_円kWh']       = a.get('total')
            r[f'{area}_高圧単価_円kWh']   = a.get('ko')
            r[f'{area}_電灯単価_円kWh']   = a.get('tei_d')
            r[f'{area}_みなし販売量_TWh'] = a.get('minashi_mwh')
            r[f'{area}_新電力販売量_TWh'] = a.get('shin_mwh')
            r[f'{area}_新電力シェア_%']   = a.get('shin_pct')

    for d in data.get('regulated_ts', []):
        r = get(d['label'])
        fd_pct = d.get('free_d_pct')
        if fd_pct is None and d.get('free_d') is not None:
            fd_pct = round(d['free_d'] * 100, 1)
        fe_pct = d.get('free_e_pct')
        if fe_pct is None and d.get('free_e') is not None:
            fe_pct = round(d['free_e'] * 100, 1)
        r['自由料金比率_電灯_%']     = fd_pct
        r['自由料金比率_電力_%']     = fe_pct
        r['経過措置_電灯単価_円kWh'] = d.get('reg_price_d')
        r['みなし自由_電灯単価_円kWh'] = d.get('free_price_d')
        r['経過措置_電力単価_円kWh'] = d.get('reg_price_e')
        r['みなし自由_電力単価_円kWh'] = d.get('free_price_e')
        r['経過措置_電灯契約口数']   = d.get('reg_count_d')
        r['経過措置_電力契約口数']   = d.get('reg_count_e')

    for d in data.get('contracts_ts', []):
        r = get(d['label'])
        r['一般送配電_新規契約数']     = d.get('dso_new')
        r['一般送配電_解約数']         = d.get('dso_cancel')
        r['域内みなし_新規契約数']     = d.get('minashi_new')
        r['域内みなし_解約数']         = d.get('minashi_cancel')
        r['その他小売_新規契約数']     = d.get('shin_new')
        r['その他小売_解約数']         = d.get('shin_cancel')
        r['域内みなし_純増数']         = d.get('net_minashi')
        r['その他小売_純増数']         = d.get('net_shin')

    for d in data.get('switching_ts', []):
        r = get(d['label'])
        r['域内みなし→その他小売_件数'] = d.get('minashi_to_shin')
        r['その他小売→域内みなし_件数'] = d.get('shin_to_minashi')
        r['その他小売→その他小売_件数'] = d.get('shin_to_shin')
        r['スイッチング純流出入_件数']  = d.get('net')
        r['社内変更_規制→自由_件数']    = d.get('internal_reg_to_free')
        r['社内変更_自由→規制_件数']    = d.get('internal_free_to_reg')

    for d in data.get('ekigai_ts', []):
        r = get(d['label'])
        r['域外みなし販売量_TWh']   = d.get('total_twh')
        r['域外みなし単価_円kWh']   = d.get('unit_price')
        r['域外みなし_特高_TWh']    = d.get('tokko_twh')
        r['域外みなし_高圧_TWh']    = d.get('ko_twh')
        r['域外みなし_電灯_TWh']    = d.get('tei_d_twh')

    if not rows:
        return None

    sorted_labels = sorted(rows.keys(), key=label_to_int)
    fieldnames = ['年月', 'label']
    seen = {'年月', 'label'}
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
    price_ts_json          = json.dumps(data['price_ts'],                ensure_ascii=False)
    share_ts_json          = json.dumps(data['share_ts'],                ensure_ascii=False)
    vol_ts_json            = json.dumps(data.get('vol_ts',           []), ensure_ascii=False)
    vol_price_ts_json      = json.dumps(data.get('vol_price_ts',     []), ensure_ascii=False)
    regional_ts_json       = json.dumps(data.get('regional_ts',      []), ensure_ascii=False)
    regulated_ts_json      = json.dumps(data.get('regulated_ts',     []), ensure_ascii=False)
    contracts_ts_json      = json.dumps(data.get('contracts_ts',     []), ensure_ascii=False)
    switching_ts_json      = json.dumps(data.get('switching_ts',     []), ensure_ascii=False)
    contracts_count_ts_json= json.dumps(data.get('contracts_count_ts',[]), ensure_ascii=False)
    ekigai_ts_json         = json.dumps(data.get('ekigai_ts',        []), ensure_ascii=False)
    latest_json            = json.dumps(data['latest'],                  ensure_ascii=False)
    meta_json              = json.dumps(data['meta'],                    ensure_ascii=False)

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
  <button class="nb" onclick="showPage('counts',this)">契約口数・家計</button>
  <button class="nb" onclick="showPage('regional',this)">地域別</button>
  <button class="nb" onclick="showPage('regulated',this)">規制料金</button>
  <button class="nb" onclick="showPage('switching',this)">契約変更</button>
  <button class="nb" onclick="showPage('ekigai',this)">域外みなし</button>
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
      <div class="kl" id="kpi-share-first"></div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">価格差</span><span class="badge bv">新電力−みなし</span></div>
      <div class="kv" id="kpi-diff" style="color:var(--accent3)">--<span class="ku">円/kWh</span></div>
      <div class="kc" id="kpi-diff-sub" style="color:var(--text2)"></div>
      <div class="kl" id="kpi-diff-peak"></div>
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
          <div class="range" id="ov-price-range">
            <button class="rb" onclick="updateRange(24,this)">2年</button>
            <button class="rb" onclick="updateRange(48,this)">4年</button>
            <button class="rb active" onclick="updateRange(0,this)">全期間</button>
          </div>
          <div class="range" id="ov-ma-toggle">
            <button class="rb active" onclick="setPriceMode('monthly',this)">月次</button>
            <button class="rb" onclick="setPriceMode('ma12',this)">12M平均</button>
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
      <span class="ct">地域別 単価推移（電圧別切替）</span>
      <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap">
        <div class="range" id="reg-volt-range">
          <button class="rb active" onclick="setRegVolt('total',this)">全電圧計</button>
          <button class="rb" onclick="setRegVolt('tokko',this)">特高</button>
          <button class="rb" onclick="setRegVolt('ko',this)">高圧</button>
          <button class="rb" onclick="setRegVolt('tei_d',this)">電灯</button>
          <button class="rb" onclick="setRegVolt('tei_e',this)">電力</button>
        </div>
        <span class="badge bb">円/kWh</span>
      </div>
      <div class="legend" style="gap:6px;flex-wrap:wrap;width:100%">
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
    <div class="card-hd"><span class="ct">地域別 新電力シェア 推移</span><span class="badge bo">%（販売量ベース）</span></div>
    <svg id="reg-share-ts-svg" height="240" viewBox="0 0 900 240"></svg>
  </div>
  <div class="gf card">
    <div class="card-hd"><span class="ct">地域別 詳細テーブル（最新月・電圧別単価付き）</span><span class="badge bg">全エリア</span></div>
    <div class="tw"><table id="regional-table"></table></div>
  </div>
</div>

<!-- ═══════════ REGULATED ═══════════ -->
<div class="page" id="regulated">
  <div class="g3">
    <div class="card">
      <div class="card-hd"><span class="ct">経過措置（規制）電灯単価</span><span class="badge bv">全国・最新月</span></div>
      <div class="kv cy" id="reg-kpi-rp">--<span class="ku">円/kWh</span></div>
      <div class="kl" id="reg-kpi-rcnt">経過措置 電灯契約口数: --</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">みなし自由 電灯単価</span><span class="badge bg">全国・最新月</span></div>
      <div class="kv cg" id="reg-kpi-fp">--<span class="ku">円/kWh</span></div>
      <div class="kl" id="reg-kpi-fdiff">規制比: --</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 電灯単価</span><span class="badge bo">全国・最新月</span></div>
      <div class="kv cs" id="reg-kpi-sp">--<span class="ku">円/kWh</span></div>
      <div class="kl" id="reg-kpi-sdiff">規制比: --</div>
    </div>
  </div>
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">低圧電灯 単価比較推移 — 経過措置（規制）vs みなし自由 vs 新電力</span>
      <div class="legend" style="margin-bottom:0">
        <div class="li"><div class="ld" style="background:var(--yellow)"></div>経過措置（規制）</div>
        <div class="li"><div class="ld" style="background:var(--green)"></div>みなし自由</div>
        <div class="li"><div class="ld" style="background:var(--shin)"></div>新電力</div>
      </div>
    </div>
    <svg id="reg-price-compare-svg" height="220" viewBox="0 0 900 220"></svg>
    <div class="note">※ 経過措置単価は「規制料金」シートの全国販売額÷全国販売電力量。みなし自由単価はみなし電灯合計から経過措置分を差し引いた推計値（2023年6月の規制値上げ前後の逆転現象などを比較可能）。</div>
  </div>
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">全国 自由料金比率の経年推移</span>
      <div class="legend" style="margin-bottom:0">
        <div class="li"><div class="ld" style="background:var(--green)"></div>電灯</div>
        <div class="li"><div class="ld" style="background:var(--accent3)"></div>電力</div>
      </div>
    </div>
    <svg id="reg-ts-svg" height="190" viewBox="0 0 900 190"></svg>
  </div>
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
  <div class="gf card" style="padding:10px 14px;border-color:rgba(255,215,64,.3);background:rgba(255,215,64,.05)">
    <div style="font-size:11px;color:var(--text2)">
      <strong style="color:var(--yellow)">定義注記:</strong> 「契約変更」シートの集計区分は <strong>域内みなし（旧供給区域のみなし小売）</strong> vs <strong>その他小売（新電力＋域外みなし）</strong> です。販売電力量・販売額シートの「みなし／新電力」とは域外みなしの帰属が異なります。
    </div>
  </div>
  <div class="g4">
    <div class="card">
      <div class="card-hd"><span class="ct">域内みなし 新規</span><span class="badge bb">件/月</span></div>
      <div class="kv cm" id="sw-mn">--</div>
      <div class="kl">再点＋新設</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">域内みなし 解約</span><span class="badge bo">件/月</span></div>
      <div class="kv" id="sw-mc" style="color:var(--red)">--</div>
      <div class="kl">廃止＋撤去</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">その他小売 新規</span><span class="badge bg">件/月</span></div>
      <div class="kv cs" id="sw-sn">--</div>
      <div class="kl">再点＋新設（新電力＋域外みなし）</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">その他小売 解約</span><span class="badge bo">件/月</span></div>
      <div class="kv" id="sw-sc" style="color:var(--red)">--</div>
      <div class="kl">廃止＋撤去</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">スイッチング フロー（最新月）</span><span class="badge bb">件</span></div>
      <div style="margin-top:8px">
        <div class="sw-row">
          <div class="sw-from" style="background:rgba(79,195,247,.1);color:var(--minashi)">域内みなし</div>
          <div class="sw-arrow">→</div>
          <div class="sw-to" style="background:rgba(255,138,101,.1);color:var(--shin)">その他小売</div>
          <div class="sw-n cs" id="sw-m2s">--</div>
        </div>
        <div class="sw-row">
          <div class="sw-from" style="background:rgba(255,138,101,.1);color:var(--shin)">その他小売</div>
          <div class="sw-arrow">→</div>
          <div class="sw-to" style="background:rgba(79,195,247,.1);color:var(--minashi)">域内みなし</div>
          <div class="sw-n cm" id="sw-s2m">--</div>
        </div>
        <div class="sw-row">
          <div class="sw-from" style="background:rgba(255,138,101,.1);color:var(--shin)">その他小売</div>
          <div class="sw-arrow">→</div>
          <div class="sw-to" style="background:rgba(255,138,101,.1);color:var(--shin)">その他小売</div>
          <div class="sw-n" style="color:var(--text2)" id="sw-s2s">--</div>
        </div>
      </div>
      <div class="div"></div>
      <div style="font-size:11px;color:var(--text2)">純スイッチング（域内みなし→その他小売 マイナス 逆流）</div>
      <div style="font-family:var(--mono);font-size:20px;margin-top:4px;color:var(--shin)" id="sw-net">--</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">スイッチング内訳（最新月）</span><span class="badge bg">件</span></div>
      <svg id="sw-regional-svg" height="240" viewBox="0 0 380 240"></svg>
    </div>
  </div>
  <div class="gf card" style="margin-top:12px;padding:10px 14px;display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap">
    <div style="font-size:11px;color:var(--text2)">
      <strong style="color:var(--text)">経年推移の表示切替</strong> — 毎年3〜4月の引っ越し急増（および24/4元データ九州エリアの突出値）をならしてトレンドを見るには「12ヶ月移動平均」を選択
    </div>
    <div class="range" id="sw-mode-toggle">
      <button class="rb active" onclick="setSwMode('monthly',this)">月次</button>
      <button class="rb" onclick="setSwMode('ma12',this)">12ヶ月移動平均</button>
    </div>
  </div>
  <div class="g2" style="margin-top:12px">
    <div class="card">
      <div class="card-hd"><span class="ct">域内みなし 新規・解約の経年推移</span><span class="badge bb" id="sw-unit-1">件/月</span></div>
      <svg id="sw-minashi-ts-svg" width="100%" height="200" viewBox="0 0 420 200"></svg>
      <div style="display:flex;gap:16px;margin-top:4px;font-size:11px">
        <span style="color:var(--minashi)">── 新規</span>
        <span style="color:#ef9a9a">── 解約</span>
      </div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">その他小売 新規・解約の経年推移</span><span class="badge bg">件/月</span></div>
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
        <span style="color:#ff6535">── 域内みなし→その他小売</span>
        <span style="color:var(--minashi)">── その他小売→域内みなし</span>
        <span style="color:#ff8a65">── 純スイッチング</span>
      </div>
    </div>
  </div>
  <div class="g2" style="margin-top:12px">
    <div class="card">
      <div class="card-hd"><span class="ct">一般送配電事業者（最終保障供給等）新規・解約推移</span><span class="badge bv">件/月</span></div>
      <svg id="sw-dso-ts-svg" width="100%" height="200" viewBox="0 0 420 200"></svg>
      <div style="display:flex;gap:16px;margin-top:4px;font-size:11px">
        <span style="color:var(--yellow)">── 新規（再点＋新設）</span>
        <span style="color:var(--red)">── 解約（廃止＋撤去）</span>
      </div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">みなし社内変更（規制料金⇔自由料金）推移</span><span class="badge bg">件/月</span></div>
      <svg id="sw-internal-ts-svg" width="100%" height="200" viewBox="0 0 420 200"></svg>
      <div style="display:flex;gap:16px;margin-top:4px;font-size:11px">
        <span style="color:var(--green)">── 特定小売（規制）→ 自由料金</span>
        <span style="color:var(--yellow)">── 自由料金 → 特定小売（規制）</span>
      </div>
    </div>
  </div>
</div>

<!-- ═══════════ CONTRACT COUNTS & HOUSEHOLD ═══════════ -->
<div class="page" id="counts">
  <div class="g4">
    <div class="card">
      <div class="card-hd"><span class="ct">みなし 契約口数</span><span class="badge bb">全国・最新月</span></div>
      <div class="kv cm" id="cnt-kpi-m">--<span class="ku">万口</span></div>
      <div class="kl" id="cnt-kpi-m-sub">電灯: --万口</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力 契約口数</span><span class="badge bo">全国・最新月</span></div>
      <div class="kv cs" id="cnt-kpi-s">--<span class="ku">万口</span></div>
      <div class="kl" id="cnt-kpi-s-sub">電灯: --万口</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">新電力シェア（口数比）</span><span class="badge bg">vs 販売量比</span></div>
      <div class="kv cs" id="cnt-kpi-share">--<span class="ku">%</span></div>
      <div class="kl" id="cnt-kpi-share-sub">販売量シェア: --%</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">電灯 1契約あたり月額売上</span><span class="badge bv">最新月</span></div>
      <div class="kv ca" id="cnt-kpi-yen">--<span class="ku">円/口</span></div>
      <div class="kl" id="cnt-kpi-yen-sub">新電力: --円/口</div>
    </div>
  </div>
  <div class="gf card">
    <div class="card-hd">
      <span class="ct">新電力シェア推移比較 — 契約口数ベース vs 販売電力量ベース</span>
      <div class="legend" style="margin-bottom:0">
        <div class="li"><div class="ld" style="background:var(--accent)"></div>契約口数シェア（%）</div>
        <div class="li"><div class="ld" style="background:var(--shin)"></div>販売量シェア（%）</div>
      </div>
    </div>
    <svg id="cnt-share-ts-svg" height="220" viewBox="0 0 900 220"></svg>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd">
        <span class="ct">低圧電灯 1契約あたり月間使用量（kWh/口）</span>
        <div class="legend" style="margin-bottom:0">
          <div class="li"><div class="ld" style="background:var(--minashi)"></div>みなし</div>
          <div class="li"><div class="ld" style="background:var(--shin)"></div>新電力</div>
        </div>
      </div>
      <svg id="cnt-kwh-ts-svg" height="210" viewBox="0 0 420 210"></svg>
    </div>
    <div class="card">
      <div class="card-hd">
        <span class="ct">低圧電灯 1契約あたり月額売上（円/口）</span>
        <div class="legend" style="margin-bottom:0">
          <div class="li"><div class="ld" style="background:var(--minashi)"></div>みなし</div>
          <div class="li"><div class="ld" style="background:var(--shin)"></div>新電力</div>
        </div>
      </div>
      <svg id="cnt-yen-ts-svg" height="210" viewBox="0 0 420 210"></svg>
    </div>
  </div>
</div>

<!-- ═══════════ EKIGAI MINASHI ═══════════ -->
<div class="page" id="ekigai">
  <div class="gf card" style="padding:10px 14px;border-color:rgba(0,200,240,.3);background:rgba(0,200,240,.05)">
    <div style="font-size:11px;color:var(--text2)">
      <strong style="color:var(--accent)">域外みなし小売（2026年1月度〜公表開始）:</strong> 旧供給区域外へ越境参入した他エリアのみなし小売電気事業者の実績（出資関連会社は含まず）。
    </div>
  </div>
  <div class="g4">
    <div class="card">
      <div class="card-hd"><span class="ct">域外みなし 販売量計</span><span class="badge bb">全国・最新月</span></div>
      <div class="kv ca" id="ek-kpi-vol">--<span class="ku">TWh</span></div>
      <div class="kl" id="ek-kpi-vol-sub">全国計比: --%</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">域外みなし 平均単価</span><span class="badge bo">全国・最新月</span></div>
      <div class="kv cs" id="ek-kpi-price">--<span class="ku">円/kWh</span></div>
      <div class="kl" id="ek-kpi-price-sub">みなし全体比: --</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">東京エリア 域外シェア</span><span class="badge bg">最新月</span></div>
      <div class="kv cg" id="ek-kpi-tokyo">--<span class="ku">%</span></div>
      <div class="kl" id="ek-kpi-tokyo-sub">東京域外販売量: -- TWh</div>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">特高＋高圧 構成比</span><span class="badge bv">最新月</span></div>
      <div class="kv cv" id="ek-kpi-hv">--<span class="ku">%</span></div>
      <div class="kl" id="ek-kpi-hv-sub">大口向け越境販売の割合</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="card-hd"><span class="ct">エリア別 域外みなしシェア（最新月）</span><span class="badge bb">%（エリア全体比）</span></div>
      <svg id="ek-area-bar-svg" height="280" viewBox="0 0 400 280"></svg>
    </div>
    <div class="card">
      <div class="card-hd"><span class="ct">域外みなし 販売量・単価の月次推移</span><span class="badge bo">2026年1月〜</span></div>
      <svg id="ek-ts-svg" height="280" viewBox="0 0 400 280"></svg>
      <div style="display:flex;gap:16px;margin-top:4px;font-size:11px">
        <span style="color:var(--accent)">── 平均単価（円/kWh）</span>
        <span style="color:var(--green)">── 特別高圧単価</span>
        <span style="color:var(--shin)">── 高圧単価</span>
      </div>
    </div>
  </div>
  <div class="gf card">
    <div class="card-hd"><span class="ct">エリア別 域外みなし詳細（最新月）</span><span class="badge bg">全10エリア</span></div>
    <div class="tw"><table id="ek-area-table"></table></div>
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
const PRICE_TS           = {price_ts_json};
const SHARE_TS           = {share_ts_json};
const VOL_TS             = {vol_ts_json};
const VOL_PRICE_TS       = {vol_price_ts_json};
const REGIONAL_TS        = {regional_ts_json};
const REGULATED_TS       = {regulated_ts_json};
const CONTRACTS_TS       = {contracts_ts_json};
const SWITCHING_TS       = {switching_ts_json};
const CONTRACTS_COUNT_TS = {contracts_count_ts_json};
const EKIGAI_TS          = {ekigai_ts_json};
const LATEST             = {latest_json};
const META               = {meta_json};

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
  // Hover（判定幅はデータ点の間隔に合わせ、隣の月と重ならないようにする）
  const step=w/(n-1);
  data.forEach((d,i)=>{{
    const x=sx(i);
    const vl=svgEl('line',{{x1:x,x2:x,y1:pt,y2:pt+h,stroke:'rgba(255,255,255,.06)','stroke-width':'1'}});
    svg.appendChild(vl);
    const hit=svgEl('rect',{{x:x-step/2,y:pt,width:step,height:h,fill:'transparent',cursor:'crosshair'}});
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
    if(el.textContent.includes('最新月') && !el.textContent.includes('最新月（')) {{
      el.textContent = el.textContent.replace('最新月', '最新月（'+latestMonthStr+'）');
    }}
  }});
  const L=LATEST;
  const fmt=v=>v.toFixed(2);
  const sgn=(v,d=2)=>(v>=0?'+':'')+v.toFixed(d);
  document.getElementById('kpi-m').innerHTML=`${{fmt(L.minashi)}}<span class="ku">円/kWh</span>`;
  document.getElementById('kpi-s').innerHTML=`${{fmt(L.shin)}}<span class="ku">円/kWh</span>`;
  document.getElementById('kpi-share').innerHTML=`${{L.shin_pct}}<span class="ku">%</span>`;
  document.getElementById('kpi-diff').innerHTML=`${{sgn(L.diff)}}<span class="ku">円/kWh</span>`;
  document.getElementById('kpi-diff').style.color=L.diff>=0?'var(--accent2)':'var(--green)';

  // 前年同月比 (YoY)
  const pPrev = PRICE_TS.length >= 13 ? PRICE_TS[PRICE_TS.length - 13] : null;
  const sPrev = SHARE_TS.length >= 13 ? SHARE_TS[SHARE_TS.length - 13] : null;
  if(pPrev){{
    const dm = L.minashi - pPrev.minashi, pm = dm / pPrev.minashi * 100;
    const ds = L.shin - pPrev.shin, ps = ds / pPrev.shin * 100;
    const dd = L.diff - pPrev.diff;
    document.getElementById('kpi-m-sub').textContent=`前年同月(${{pPrev.label}})比 ${{sgn(dm)}}円 (${{sgn(pm,1)}}%)`;
    document.getElementById('kpi-s-sub').textContent=`前年同月(${{pPrev.label}})比 ${{sgn(ds)}}円 (${{sgn(ps,1)}}%)`;
    document.getElementById('kpi-diff-sub').textContent=`前年同月比 ${{sgn(dd)}}円/kWh`;
  }} else {{
    document.getElementById('kpi-m-sub').textContent=`みなし最新値`;
    document.getElementById('kpi-s-sub').textContent=`差 ${{sgn(L.diff)}} 円/kWh`;
  }}
  if(sPrev){{
    const dsh = L.shin_pct - sPrev.shin_pct;
    document.getElementById('kpi-share-sub').textContent=`前年同月比 ${{sgn(dsh,1)}}pt / みなし ${{L.minashi_pct}}%`;
  }} else {{
    document.getElementById('kpi-share-sub').textContent=`みなし ${{L.minashi_pct}}%`;
  }}
  // 開始時点のシェアと価格差のピークは時系列データから算出
  const ymJa=lbl=>{{const [y,m]=_labelToYm(lbl).split('-');return `${{y}}年${{+m}}月`;}};
  const first=SHARE_TS[0], peak=PRICE_TS.reduce((a,b)=>b.diff>a.diff?b:a);
  document.getElementById('kpi-share-first').textContent=`${{ymJa(first.label)}}時点: ${{first.shin_pct}}%`;
  document.getElementById('kpi-diff-peak').textContent=`ピーク: ${{sgn(peak.diff)}}円 (${{ymJa(peak.label)}})`;
  // OV
  document.getElementById('ov-m-pct').textContent=L.minashi_pct;
  document.getElementById('ov-s-pct').textContent=L.shin_pct;
  document.getElementById('ov-m-mwh').textContent=L.minashi_mwh+' TWh';
  document.getElementById('ov-s-mwh').textContent=L.shin_mwh+' TWh';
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
  document.getElementById('sh-m-total').innerHTML=`${{L.minashi_mwh}}<span class="ku"> TWh</span>`;
  document.getElementById('sh-s-total').innerHTML=`${{L.shin_mwh}}<span class="ku"> TWh</span>`;
  // SWITCHING
  const con=L.contracts,sw=L.switching;
  document.getElementById('sw-mn').textContent=con.minashi_new.toLocaleString();
  document.getElementById('sw-mc').textContent=con.minashi_cancel.toLocaleString();
  document.getElementById('sw-sn').textContent=con.shin_new.toLocaleString();
  document.getElementById('sw-sc').textContent=con.shin_cancel.toLocaleString();
  document.getElementById('sw-m2s').textContent=sw.minashi_to_shin.toLocaleString();
  document.getElementById('sw-s2m').textContent=sw.shin_to_minashi.toLocaleString();
  document.getElementById('sw-s2s').textContent=sw.shin_to_shin.toLocaleString();
  const netSw = sw.minashi_to_shin - sw.shin_to_minashi;
  document.getElementById('sw-net').textContent=(netSw>=0?'+':'')+netSw.toLocaleString()+' 件（'+(netSw>=0?'純流出':'純流入')+'）';
}}

// ═══════ RENDER ALL ═══════
let currentPriceRange=0, currentFullRange=0, currentPriceMode='monthly', currentRegVolt='total';

function getPriceSeries(range){{
  let base = PRICE_TS;
  if(currentPriceMode==='ma12' && PRICE_TS.length>=12){{
    base = PRICE_TS.map((d,i)=>{{
      if(i<11)return null;
      const win = PRICE_TS.slice(i-11, i+1);
      const m = win.reduce((s,x)=>s+x.minashi,0)/12;
      const sh = win.reduce((s,x)=>s+x.shin,0)/12;
      return {{label:d.label, minashi:+m.toFixed(3), shin:+sh.toFixed(3), diff:+(sh-m).toFixed(3)}};
    }}).filter(Boolean);
  }}
  return range>0 ? base.slice(-range) : base;
}}

function renderAllCharts(){{
  const data=getPriceSeries(currentPriceRange);
  const fullData=currentFullRange>0?PRICE_TS.slice(-currentFullRange):PRICE_TS;
  drawLineChart('price-main-svg',data,640,210);
  drawLineChart('price-full-svg',fullData,900,280);
  drawDiffChart('diff-full-svg',fullData,420,200);
  buildRecentTable();
  renderVolume();
  renderShare();
  renderCounts();
  renderRegional();
  renderRegulated();
  renderSwitching();
  renderEkigai();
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
  // Hover（判定幅はデータ点の間隔に合わせ、隣の月と重ならないようにする）
  const step=w/(n-1);
  data.forEach((d,i)=>{{
    const hit=svgEl('rect',{{x:sx(i)-step/2,y:pt,width:step,height:h,fill:'transparent',cursor:'crosshair'}});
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
    <th style="text-align:right">特高</th>
    <th style="text-align:right">高圧</th>
    <th style="text-align:right">電灯</th>
    <th style="text-align:right">電力</th>
    <th style="text-align:right">みなし TWh</th>
    <th style="text-align:right">新電力 TWh</th>
    <th style="text-align:right">新電力シェア</th>
    <th>バー</th>
  </tr></thead>`;
  const tb=document.createElement('tbody');
  L.regional.forEach(d=>{{
    const sr=(d.shin_pct!=null)?d.shin_pct:(d.shin_mwh/(d.minashi_mwh+d.shin_mwh)*100);
    const fv=x=>(x!=null&&x>0)?x.toFixed(2):'-';
    const tr=document.createElement('tr');
    tr.innerHTML=`
      <td style="font-weight:500">${{d.area}}</td>
      <td class="tn ca" style="font-size:13px">${{d.total.toFixed(2)}}</td>
      <td class="tn" style="color:var(--text2)">${{fv(d.tokko)}}</td>
      <td class="tn" style="color:var(--text2)">${{fv(d.ko)}}</td>
      <td class="tn" style="color:var(--text2)">${{fv(d.tei_d)}}</td>
      <td class="tn" style="color:var(--text2)">${{fv(d.tei_e)}}</td>
      <td class="tn cm">${{d.minashi_mwh.toFixed(2)}}</td>
      <td class="tn cs">${{d.shin_mwh.toFixed(2)}}</td>
      <td class="tn cs">${{sr.toFixed(1)}}%</td>
      <td><div class="mini-b"><div class="mini-bf" style="width:${{d.total/mx*100}}%;background:var(--accent)"></div></div></td>`;
    tb.appendChild(tr);
  }});
  t.appendChild(tb);
  // ── 地域別 単価推移（電圧別切替） & 地域別 新電力シェア推移 ──
  if(REGIONAL_TS.length>=2){{
    const areaColors=['#7986cb','#4db6ac','#4fc3f7','#ffb74d','#80cbc4','#ce93d8','#90a4ae','#a5d6a7','#ff8a65','#f06292'];
    const AREA_NAMES=['北海道','東北','東京','中部','北陸','関西','中国','四国','九州','沖縄'];
    const regPriceTs=REGIONAL_TS.map(snap=>{{
      const row={{label:snap.label}};
      snap.areas.forEach((a,i)=>{{
        const val = a[currentRegVolt];
        row['a'+i]=(val!=null && val>0)?val:0;
      }});
      return row;
    }}).filter(d=>d.a0>0);
    drawMultiLine('reg-price-ts-svg',regPriceTs,
      AREA_NAMES.map((nm,i)=>{{return{{key:'a'+i,color:areaColors[i],label:nm}};}})
      ,900,260);
    const regShareTs=REGIONAL_TS.map(snap=>{{
      const row={{label:snap.label}};
      snap.areas.forEach((a,i)=>{{
        const sr=(a.shin_pct!=null)?a.shin_pct:(a.minashi_mwh+a.shin_mwh>0?a.shin_mwh/(a.minashi_mwh+a.shin_mwh)*100:0);
        row['a'+i]=+sr.toFixed(1);
      }});
      return row;
    }});
    drawMultiLine('reg-share-ts-svg',regShareTs,
      AREA_NAMES.map((nm,i)=>{{return{{key:'a'+i,color:areaColors[i],label:nm}};}})
      ,900,240);
  }}
}}

function renderRegulated(){{
  const L=LATEST;
  const reg=L.regulated;
  // KPI cards: 経過措置 vs みなし自由 vs 新電力 電灯単価
  const rp=reg.reg_price_d, fp=reg.free_price_d, sp=L.price_breakdown&&L.price_breakdown.shin?L.price_breakdown.shin.tei_d:null;
  const elRp=document.getElementById('reg-kpi-rp');
  if(elRp){{
    elRp.innerHTML=(rp!=null?rp.toFixed(2):'--')+'<span class="ku">円/kWh</span>';
    document.getElementById('reg-kpi-rcnt').textContent='経過措置 電灯契約口数: '+(reg.reg_count_d?(reg.reg_count_d/1e4).toFixed(1)+'万口':'--');
    document.getElementById('reg-kpi-fp').innerHTML=(fp!=null?fp.toFixed(2):'--')+'<span class="ku">円/kWh</span>';
    document.getElementById('reg-kpi-fdiff').textContent=(rp!=null&&fp!=null)?('規制比 '+((fp-rp)>=0?'+':'')+(fp-rp).toFixed(2)+' 円/kWh'):'--';
    document.getElementById('reg-kpi-sp').innerHTML=(sp!=null?sp.toFixed(2):'--')+'<span class="ku">円/kWh</span>';
    document.getElementById('reg-kpi-sdiff').textContent=(rp!=null&&sp!=null)?('規制比 '+((sp-rp)>=0?'+':'')+(sp-rp).toFixed(2)+' 円/kWh'):'--';
  }}
  // ── 経過措置 vs みなし自由 vs 新電力 電灯単価比較 ──
  if(REGULATED_TS.length>=2){{
    const vpMap=new Map((VOL_PRICE_TS||[]).map(d=>[d.label,d]));
    const cmpTs=REGULATED_TS.map(d=>{{
      const vp=vpMap.get(d.label)||{{}};
      return {{label:d.label, reg:d.reg_price_d, free:d.free_price_d, shin:vp.s_tei_d||null}};
    }}).filter(d=>d.reg!=null && d.free!=null);
    if(cmpTs.length>=2){{
      drawMultiLine('reg-price-compare-svg',cmpTs,
        [{{key:'reg',color:'#ffd740',label:'経過措置（規制）'}},
         {{key:'free',color:'#00e676',label:'みなし自由'}},
         {{key:'shin',color:'#ff8a65',label:'新電力'}}],
        900,220);
    }}
  }}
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
      900,190);
  }}
}}

let currentSwMode='monthly';

function toMA12(arr, keys){{
  if(!arr || arr.length<12)return arr||[];
  const out=[];
  for(let i=11;i<arr.length;i++){{
    const row={{label:arr[i].label}};
    keys.forEach(k=>{{
      let sum=0;
      for(let j=i-11;j<=i;j++) sum+=(arr[j][k]||0);
      row[k]=Math.round(sum/12);
    }});
    out.push(row);
  }}
  return out;
}}

function setSwMode(mode, btn){{
  currentSwMode=mode;
  _setActiveBtn(btn);
  renderSwitching();
}}

function renderSwitching(){{
  const L=LATEST;
  const sw=L.switching;
  drawHBar('sw-regional-svg',[
    {{label:'域内みなし→その他',val:sw.minashi_to_shin}},
    {{label:'その他→域内みなし',val:sw.shin_to_minashi}},
    {{label:'その他→その他',val:sw.shin_to_shin}},
  ],380,240,'#ff8a65');
  const isMA = currentSwMode==='ma12';
  const swSeries = isMA
    ? toMA12(SWITCHING_TS, ['net','minashi_to_shin','shin_to_minashi','internal_reg_to_free','internal_free_to_reg'])
    : SWITCHING_TS;
  const conSeries = isMA
    ? toMA12(CONTRACTS_TS, ['minashi_new','minashi_cancel','shin_new','shin_cancel','dso_new','dso_cancel'])
    : CONTRACTS_TS;
  if(swSeries.length>=2){{
    drawMultiLine('sw-ts-svg',
      swSeries,
      [{{key:'net',color:'#ff8a65',label:'純流出'}},
       {{key:'minashi_to_shin',color:'#ff6535',label:'域内みなし→その他'}},
       {{key:'shin_to_minashi',color:'#4fc3f7',label:'その他→域内みなし'}}],
      900,200);
    drawMultiLine('sw-internal-ts-svg',
      swSeries,
      [{{key:'internal_reg_to_free',color:'#00e676',label:'規制→自由'}},
       {{key:'internal_free_to_reg',color:'#ffd740',label:'自由→規制'}}],
      420,200);
  }}
  if(conSeries.length>=2){{
    drawMultiLine('sw-minashi-ts-svg',conSeries,
      [{{key:'minashi_new',color:'#4fc3f7',label:'新規'}},
       {{key:'minashi_cancel',color:'#ff4444',label:'解約'}}],
      420,200);
    drawMultiLine('sw-shin-ts-svg',conSeries,
      [{{key:'shin_new',color:'#ff8a65',label:'新規'}},
       {{key:'shin_cancel',color:'#ff4444',label:'解約'}}],
      420,200);
    drawMultiLine('sw-dso-ts-svg',conSeries,
      [{{key:'dso_new',color:'#ffd740',label:'新規'}},
       {{key:'dso_cancel',color:'#ff4444',label:'解約'}}],
      420,200);
  }}
}}

function renderCounts(){{
  const cc=LATEST.contract_counts;
  const elM=document.getElementById('cnt-kpi-m');
  if(elM && cc){{
    elM.innerHTML=(cc.m_total/1e4).toFixed(0)+'<span class="ku">万口</span>';
    document.getElementById('cnt-kpi-m-sub').textContent='電灯: '+(cc.m_tei_d/1e4).toFixed(0)+'万口 / 高圧: '+(cc.m_ko/1e4).toFixed(1)+'万口';
    document.getElementById('cnt-kpi-s').innerHTML=(cc.s_total/1e4).toFixed(0)+'<span class="ku">万口</span>';
    document.getElementById('cnt-kpi-s-sub').textContent='電灯: '+(cc.s_tei_d/1e4).toFixed(0)+'万口 / 高圧: '+(cc.s_ko/1e4).toFixed(1)+'万口';
    document.getElementById('cnt-kpi-share').innerHTML=cc.shin_count_pct.toFixed(1)+'<span class="ku">%</span>';
    document.getElementById('cnt-kpi-share-sub').textContent='販売量シェア: '+LATEST.shin_pct+'% (差 '+(cc.shin_count_pct-LATEST.shin_pct>=0?'+':'')+(cc.shin_count_pct-LATEST.shin_pct).toFixed(1)+'pt)';
    document.getElementById('cnt-kpi-yen').innerHTML=(cc.m_yen_per_contract_d?Math.round(cc.m_yen_per_contract_d).toLocaleString():'--')+'<span class="ku">円/口</span>';
    document.getElementById('cnt-kpi-yen-sub').textContent='みなし電灯 / 新電力: '+(cc.s_yen_per_contract_d?Math.round(cc.s_yen_per_contract_d).toLocaleString()+'円/口':'--');
  }}
  if((CONTRACTS_COUNT_TS||[]).length>=2){{
    const shareMap=new Map((SHARE_TS||[]).map(d=>[d.label,d.shin_pct]));
    const cmpShare=CONTRACTS_COUNT_TS.map(d=>({{
      label:d.label, cnt:d.shin_count_pct, vol:shareMap.get(d.label)??null
    }}));
    drawMultiLine('cnt-share-ts-svg',cmpShare,
      [{{key:'cnt',color:'#00c8f0',label:'契約口数シェア'}},
       {{key:'vol',color:'#ff8a65',label:'販売量シェア'}}],
      900,220);
    drawMultiLine('cnt-kwh-ts-svg',
      CONTRACTS_COUNT_TS.filter(d=>d.m_kwh_per_contract_d!=null && d.s_kwh_per_contract_d!=null),
      [{{key:'m_kwh_per_contract_d',color:'#4fc3f7',label:'みなし'}},
       {{key:'s_kwh_per_contract_d',color:'#ff8a65',label:'新電力'}}],
      420,210);
    drawMultiLine('cnt-yen-ts-svg',
      CONTRACTS_COUNT_TS.filter(d=>d.m_yen_per_contract_d!=null && d.s_yen_per_contract_d!=null),
      [{{key:'m_yen_per_contract_d',color:'#4fc3f7',label:'みなし'}},
       {{key:'s_yen_per_contract_d',color:'#ff8a65',label:'新電力'}}],
      420,210);
  }}
}}

function renderEkigai(){{
  const ek=LATEST.ekigai || ((EKIGAI_TS||[]).length ? EKIGAI_TS[EKIGAI_TS.length-1] : null);
  const elVol=document.getElementById('ek-kpi-vol');
  if(!elVol)return;
  if(!ek){{
    elVol.textContent='データなし';
    return;
  }}
  const natTot=(LATEST.minashi_mwh||0)+(LATEST.shin_mwh||0);
  elVol.innerHTML=ek.total_twh.toFixed(2)+'<span class="ku">TWh</span>';
  document.getElementById('ek-kpi-vol-sub').textContent='全国販売量比: '+(natTot>0?(ek.total_twh/natTot*100).toFixed(2):'--')+'%';
  document.getElementById('ek-kpi-price').innerHTML=(ek.unit_price!=null?ek.unit_price.toFixed(2):'--')+'<span class="ku">円/kWh</span>';
  document.getElementById('ek-kpi-price-sub').textContent=(ek.unit_price!=null)?('みなし全体比 '+((ek.unit_price-LATEST.minashi)>=0?'+':'')+(ek.unit_price-LATEST.minashi).toFixed(2)+' 円/kWh'):'--';
  const tokyo=(ek.areas||[]).find(a=>a.area==='東京');
  if(tokyo){{
    document.getElementById('ek-kpi-tokyo').innerHTML=tokyo.share_pct.toFixed(1)+'<span class="ku">%</span>';
    document.getElementById('ek-kpi-tokyo-sub').textContent='東京域外販売量: '+tokyo.ekigai_twh.toFixed(2)+' TWh / 全体 '+tokyo.total_twh.toFixed(2)+' TWh';
  }}
  const hvPct=ek.total_twh>0?((ek.tokko_twh+ek.ko_twh)/ek.total_twh*100):0;
  document.getElementById('ek-kpi-hv').innerHTML=hvPct.toFixed(1)+'<span class="ku">%</span>';
  document.getElementById('ek-kpi-hv-sub').textContent='特高 '+ek.tokko_twh.toFixed(2)+' + 高圧 '+ek.ko_twh.toFixed(2)+' TWh';

  if((ek.areas||[]).length){{
    drawHBar('ek-area-bar-svg',
      [...ek.areas].sort((a,b)=>b.share_pct-a.share_pct).map(a=>({{label:a.area,val:a.share_pct}})),
      400,280,'#00c8f0');
    const tbl=document.getElementById('ek-area-table');
    if(tbl){{
      const mx=Math.max(...ek.areas.map(a=>a.share_pct),1);
      tbl.innerHTML='<thead><tr><th>エリア</th><th style="text-align:right">域外みなし TWh</th><th style="text-align:right">エリア全体 TWh</th><th style="text-align:right">域外シェア</th><th>バー</th></tr></thead>';
      const tb=document.createElement('tbody');
      [...ek.areas].sort((a,b)=>b.share_pct-a.share_pct).forEach(a=>{{
        const tr=document.createElement('tr');
        tr.innerHTML=`<td style="font-weight:500">${{a.area}}</td>
          <td class="tn ca">${{a.ekigai_twh.toFixed(3)}}</td>
          <td class="tn" style="color:var(--text2)">${{a.total_twh.toFixed(3)}}</td>
          <td class="tn cg">${{a.share_pct.toFixed(2)}}%</td>
          <td><div class="mini-b"><div class="mini-bf" style="width:${{a.share_pct/mx*100}}%;background:var(--accent)"></div></div></td>`;
        tb.appendChild(tr);
      }});
      tbl.appendChild(tb);
    }}
  }}
  if((EKIGAI_TS||[]).length>=2){{
    drawMultiLine('ek-ts-svg',
      EKIGAI_TS.filter(d=>d.unit_price!=null),
      [{{key:'unit_price',color:'#00c8f0',label:'平均単価'}},
       {{key:'price_tokko',color:'#00e676',label:'特高単価'}},
       {{key:'price_ko',color:'#ff8a65',label:'高圧単価'}}],
      400,280);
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

// ═══════ RANGE & FILTERS ═══════
function _setActiveBtn(btn){{
  if(!btn||!btn.parentElement)return;
  btn.parentElement.querySelectorAll('.rb').forEach(b=>b.classList.remove('active'));
  btn.classList.add('active');
}}
function updateRange(months,btn){{
  currentPriceRange=months;
  _setActiveBtn(btn);
  drawLineChart('price-main-svg',getPriceSeries(months),640,210);
}}
function setPriceMode(mode,btn){{
  currentPriceMode=mode;
  _setActiveBtn(btn);
  drawLineChart('price-main-svg',getPriceSeries(currentPriceRange),640,210);
}}
function setRegVolt(volt,btn){{
  currentRegVolt=volt;
  _setActiveBtn(btn);
  renderRegional();
}}
function updateRangeFull(months,btn){{
  currentFullRange=months;
  _setActiveBtn(btn);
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
function _labelToYm(lbl){{
  const [yy,mm]=lbl.split('/');
  const yr=parseInt(yy,10)<=30?2000+parseInt(yy,10):1900+parseInt(yy,10);
  return String(yr).padStart(4,'0')+'-'+String(parseInt(mm,10)).padStart(2,'0');
}}
function buildCSVText(){{
  const rows=new Map();
  const get=lbl=>{{
    if(!rows.has(lbl))rows.set(lbl,{{'年月':_labelToYm(lbl),label:lbl}});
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
  (CONTRACTS_COUNT_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['みなし契約口数_件']=d.m_total;
    r['新電力契約口数_件']=d.s_total;
    r['新電力契約口数シェア_%']=d.shin_count_pct;
    r['みなし電灯_月間使用量_kWh口']=d.m_kwh_per_contract_d;
    r['新電力電灯_月間使用量_kWh口']=d.s_kwh_per_contract_d;
    r['みなし電灯_月額売上_円口']=d.m_yen_per_contract_d;
    r['新電力電灯_月額売上_円口']=d.s_yen_per_contract_d;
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
      r[area+'_高圧単価_円kWh']=a.ko;
      r[area+'_電灯単価_円kWh']=a.tei_d;
      r[area+'_みなし販売量_TWh']=a.minashi_mwh;
      r[area+'_新電力販売量_TWh']=a.shin_mwh;
      r[area+'_新電力シェア_%']=a.shin_pct;
    }});
  }});
  (REGULATED_TS||[]).forEach(d=>{{
    const r=get(d.label);
    const fdPct=(d.free_d_pct!=null)?d.free_d_pct:(d.free_d!=null?Math.round(d.free_d*1000)/10:null);
    const fePct=(d.free_e_pct!=null)?d.free_e_pct:(d.free_e!=null?Math.round(d.free_e*1000)/10:null);
    r['自由料金比率_電灯_%']=fdPct;
    r['自由料金比率_電力_%']=fePct;
    r['経過措置_電灯単価_円kWh']=d.reg_price_d;
    r['みなし自由_電灯単価_円kWh']=d.free_price_d;
    r['経過措置_電力単価_円kWh']=d.reg_price_e;
    r['みなし自由_電力単価_円kWh']=d.free_price_e;
    r['経過措置_電灯契約口数']=d.reg_count_d;
    r['経過措置_電力契約口数']=d.reg_count_e;
  }});
  (CONTRACTS_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['一般送配電_新規契約数']=d.dso_new;
    r['一般送配電_解約数']=d.dso_cancel;
    r['域内みなし_新規契約数']=d.minashi_new;
    r['域内みなし_解約数']=d.minashi_cancel;
    r['その他小売_新規契約数']=d.shin_new;
    r['その他小売_解約数']=d.shin_cancel;
    r['域内みなし_純増数']=d.net_minashi;
    r['その他小売_純増数']=d.net_shin;
  }});
  (SWITCHING_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['域内みなし→その他小売_件数']=d.minashi_to_shin;
    r['その他小売→域内みなし_件数']=d.shin_to_minashi;
    r['その他小売→その他小売_件数']=d.shin_to_shin;
    r['スイッチング純流出入_件数']=d.net;
    r['社内変更_規制→自由_件数']=d.internal_reg_to_free;
    r['社内変更_自由→規制_件数']=d.internal_free_to_reg;
  }});
  (EKIGAI_TS||[]).forEach(d=>{{
    const r=get(d.label);
    r['域外みなし販売量_TWh']=d.total_twh;
    r['域外みなし単価_円kWh']=d.unit_price;
    r['域外みなし_特高_TWh']=d.tokko_twh;
    r['域外みなし_高圧_TWh']=d.ko_twh;
    r['域外みなし_電灯_TWh']=d.tei_d_twh;
  }});
  if(rows.size===0)return '';
  const sortKey=lbl=>{{
    const [yr,mo]=lbl.split('/');
    const y=parseInt(yr,10)<=30?2000+parseInt(yr,10):1900+parseInt(yr,10);
    return y*100+parseInt(mo,10);
  }};
  const sortedLabels=[...rows.keys()].sort((a,b)=>sortKey(a)-sortKey(b));
  const fieldnames=['年月','label'];
  const seen=new Set(['年月','label']);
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

def fetch_excel_links(debug=False) -> tuple[list[str], list[str]]:
    """results.html / results_log.html からExcelファイル名を収集。

    (ファイル名リスト, リンクを取得できなかった必須ページ名リスト) を返す
    """
    fnames = set()
    failed_pages: list[str] = []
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
            # 200応答でもリンク0件ならブロックページ等とみなす
            if not found and page in REQUIRED_PAGES:
                failed_pages.append(page.split('/')[-1])
            if debug:
                print(f"    [DEBUG] 取得文字数: {len(html)}")
                print(f"    [DEBUG] 先頭200文字: {html[:200]!r}")
                if len(found) == 0:
                    has_excel_word = 'excel' in html.lower()
                    has_xlsx_word = '.xlsx' in html.lower()
                    print(f"    [DEBUG] 'excel'含む: {has_excel_word} / '.xlsx'含む: {has_xlsx_word}")
        except Exception as e:
            print(f"  ⚠ {page.split('/')[-1]} 取得失敗: {type(e).__name__}: {e}")
            if page in REQUIRED_PAGES:
                failed_pages.append(page.split('/')[-1])
    # sort_key で昇順ソート（日付古い順）
    result = sorted(fnames, key=lambda f: (parse_filename(f) or {}).get('sort_key', ('',)))
    return result, failed_pages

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
            # 「コピー」等の公表ファイル名でないものは新旧を判定できないため対象外
            print(f"  ⚠ 公表ファイル名の形式ではないため対象外: {p.name}")
    return [p for _, p in sorted(files)]

def get_processed_labels() -> set[str]:
    """data.json に登録済みの label セット"""
    if not DATA_FILE.exists():
        return set()
    with open(DATA_FILE, encoding='utf-8') as f:
        d = json.load(f)
    return {x['label'] for x in d.get('price_ts', [])}

def get_source_files_map() -> dict[str, str]:
    """data.json に記録済みの {label: 採用ファイル名} マップ"""
    if not DATA_FILE.exists():
        return {}
    with open(DATA_FILE, encoding='utf-8') as f:
        d = json.load(f)
    return dict(d.get('meta', {}).get('source_files', {}))

def _is_newer_file(candidate_fname: str, current_fname: str | None) -> bool:
    """candidate_fname が current_fname より新しい公表ファイルか（_r / 非_r 問わず判定）"""
    if not current_fname:
        return True
    if candidate_fname == current_fname:
        return False
    c_info = parse_filename(candidate_fname)
    cur_info = parse_filename(current_fname)
    if c_info and cur_info:
        return c_info['sort_key'] > cur_info['sort_key']
    return candidate_fname > current_fname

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
    """Excel を高速に読み込んで期間ラベルを返す"""
    try:
        with _XlsxWorkbook(path) as wb:
            if not is_supported_format(wb.sheet_names):
                return None
            era_info = get_era_year_month(wb.sheet_names)
            if era_info:
                year, month = era_info
                return f"{year % 100}/{month}"
            vol_sheet = get_sheet(wb.sheet_names, '販売電力量')
            sv = wb.read_sheet(vol_sheet, max_row=2)
            _, label, _ = _extract_period_from_wb(wb, sv, vol_sheet)
            return label
    except Exception:
        return None

def rebuild_all_from_storage() -> dict:
    """data_storage/ の全 Excel から data.json / HTML / CSV を完全再構築"""
    all_files = get_storage_files_sorted()
    if not all_files:
        raise FileNotFoundError("data_storage に xlsx ファイルが見つかりません")

    # 同月ファイルが複数ある場合は sort_key 最新（_r・後日付差し替え含む）のみ採用
    latest_by_label: dict[str, Path] = {}
    errors = 0
    for p in all_files:
        lbl = detect_period_label(p)
        if lbl is None:
            print(f"  ⚠ 期間取得失敗（スキップ）: {p.name}")
            errors += 1
            continue
        cur = latest_by_label.get(lbl)
        if cur is None or _is_newer_file(p.name, cur.name):
            latest_by_label[lbl] = p

    data = _empty_data_dict()
    sorted_items = sorted(latest_by_label.items(), key=lambda kv: label_to_int(kv[0]))
    for lbl, path in sorted_items:
        entry = parse_egc_file(path)
        _merge_entry_into_data(data, entry, source_fname=path.name, overwrite=True)

    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"  ✓ data.json 再構築完了: {len(data['price_ts'])}ヶ月 "
          f"({data['price_ts'][0]['label']} 〜 {data['price_ts'][-1]['label']}, "
          f"最新={data['meta']['last_updated']}, エラー={errors}件)")
    generate_html(data)
    csv_path = export_csv(data)
    if csv_path:
        print(f"  ✓ {csv_path.name} を更新しました")
    return data

def main():
    # cp932 等の環境で絵文字を出力しても落ちないよう、表現できない文字は ? に置換
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(errors='replace')

    print("\n⚡ EGC ダッシュボード更新スクリプト")

    # ────────── --rebuild モード（data_storage から完全再構築）──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--rebuild':
        print("  モード: data_storage の全Excelから完全再構築\n")
        rebuild_all_from_storage()
        print("\n✅ 再構築が完了しました！")
        sys.exit(0)

    # ────────── --debug-html モード ──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--debug-html':
        candidates = [
            '/info/business/report/results_log.html',
            '/info/business/report/results_log2.html',
            '/info/business/report/results_log3.html',
            '/info/business/report/results_log4.html',
            '/info/business/report/results_old.html',
            '/info/business/report/results_archive.html',
        ]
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
        filenames, _ = fetch_excel_links()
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
            filenames, failed_pages = fetch_excel_links()
            site_reachable = bool(filenames)
            if not site_reachable:
                print("  ⚠ サイトからのリンク取得に失敗しました（WAF等でブロックされている可能性）。")
                print("    → ダウンロードはスキップし、data_storage 内の既存ファイルのみで処理を続行します。")
                print("    ・手動ダウンロードしたxlsxを data_storage フォルダに置いておけば、"
                      "この後のステップで反映されます。\n")
            else:
                print(f"  合計 {len(filenames)} 件のExcelを確認\n")
                if failed_pages:
                    print(f"  ⚠ 必須ページからリンクを取得できませんでした: {', '.join(failed_pages)}")
                    print("    → 新着・差し替えを見逃している可能性があるため、エラーとして記録します。\n")

            # 事前チェック: data_storage内に破損ファイル（WAFチャレンジページ等）がないか確認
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

            print("3. 未処理・差し替え訂正ファイルを data.json に反映中...")
            all_files = get_storage_files_sorted()
            processed = get_processed_labels()
            source_files = get_source_files_map()

            # 同月で複数のファイルがある場合は最新 sort_key のファイルのみ対象にする
            latest_file_by_label: dict[str, Path] = {}
            for path in all_files:
                lbl = detect_period_label(path)
                if lbl is None:
                    print(f"  ⚠ 期間取得失敗: {path.name}")
                    errors += 1
                    continue
                cur = latest_file_by_label.get(lbl)
                if cur is None or _is_newer_file(path.name, cur.name):
                    latest_file_by_label[lbl] = path

            for lbl, path in sorted(latest_file_by_label.items(), key=lambda kv: label_to_int(kv[0])):
                cur_src = source_files.get(lbl)
                is_replacement = (lbl in processed) and _is_newer_file(path.name, cur_src)
                if lbl in processed and not is_replacement:
                    skipped += 1
                    continue
                try:
                    entry = parse_egc_file(path)
                    tag = f" [差し替え上書き: {cur_src or '旧'} → {path.name}]" if is_replacement else ""
                    print(f"  {path.name}{tag}")
                    print(f"    {entry['label_full']}  みなし:{entry['minashi']:.2f}  新電力:{entry['shin']:.2f}  新電力シェア:{entry['shin_pct']}%")
                    update_data_json(entry, source_fname=path.name, overwrite=is_replacement)
                    processed.add(lbl)
                    source_files[lbl] = path.name
                    updated += 1
                    updated_files.append(path.name)
                except Exception as e:
                    print(f"  ✗ {path.name}: {e}")
                    errors += 1

            print(f"\n  更新: {updated}件 / スキップ: {skipped}件 / エラー: {errors}件\n")

            if updated > 0:
                print("4. HTML・CSV 再生成中...")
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
            elif failed_pages or dl_failed > 0 or errors > 0:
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

        if not data.get('price_ts'):
            print("price_ts が空です")
            sys.exit(1)
        newest_lbl = max(data['price_ts'], key=lambda d: label_to_int(d['label']))['label']
        print(f"  最新月: {newest_lbl}")

        storage_files = get_storage_files_sorted()
        target = None
        for p in reversed(storage_files):
            lbl = detect_period_label(p)
            if lbl == newest_lbl:
                target = p
                break

        if target:
            print(f"  再parse: {target.name}")
            entry = parse_egc_file(target)
            data['latest'] = entry
            yy, mm = newest_lbl.split('/')
            yr = 2000 + int(yy) if int(yy) <= 30 else 1900 + int(yy)
            data.setdefault('meta', {})['last_updated'] = f"{yr}年{int(mm)}月"
            with open(DATA_FILE, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            print(f"  ✓ latest を {entry['label_full']} で更新しました")
        else:
            print(f"  ⚠ data_storage に {newest_lbl} のファイルが見つかりません")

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
        print(f"    行数: {len(data.get('price_ts', []))}件（年月をキーに横結合）")
        sys.exit(0)

    # ────────── --inspect モード（シート構造診断）──────────
    if len(sys.argv) >= 2 and sys.argv[1] == '--inspect':
        target = sys.argv[2] if len(sys.argv) >= 3 else None
        if target:
            files = [Path(target)]
        else:
            files = get_storage_files_sorted()[-5:]
            if not files:
                print("data_storage にファイルがありません")
                sys.exit(1)
            print("直近5件のシート構造を診断:\n")

        for fpath in files:
            fpath = Path(fpath)
            print(f"{'='*60}")
            print(f"ファイル: {fpath.name}")
            try:
                with _XlsxWorkbook(fpath) as wb:
                    sheets = wb.sheet_names
                    print(f"シート数: {len(sheets)}  対応フォーマット: {is_supported_format(sheets)}")
                    for s in sheets:
                        print(f"  シート名: {repr(s)}")
                        grid = wb.read_sheet(s, max_row=5)
                        for r in range(min(5, grid.nrows)):
                            row = [grid.get(r, c, '') for c in range(min(6, grid.ncols))]
                            print(f"    Row{r}: {row}")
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
        print("  python update_dashboard.py --rebuild                # data_storage全件からdata.json/HTML/CSV再構築")
        print("  python update_dashboard.py --export-csv             # data.json を CSV に出力")
        print("  python update_dashboard.py --list                   # 収集できるExcelリンク一覧を表示")
        print("  python update_dashboard.py --inspect [FILE.xlsx]    # シート構造を診断")
        print("  python update_dashboard.py <ファイル.xlsx>          # 手動でファイルを指定して反映")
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
    data = update_data_json(entry, source_fname=Path(path).name, overwrite=True)
    print()

    print("3. HTML・CSV 生成中...")
    generate_html(data)
    export_csv(data)
    print()

    print("✅ 完了！ electricity_dashboard.html をブラウザで開いてください。")

if __name__ == '__main__':
    main()
