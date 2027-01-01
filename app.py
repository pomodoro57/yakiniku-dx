# -*- coding: utf-8 -*-
# 道頓堀 焼肉 新恵 DX注文管理ツール
# 実行: python -m streamlit run app.py

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import os
import uuid
import io
import json
import re
from datetime import date, datetime
import time

import dx_addon as dx   # 追加モジュール（コード表・精度ログ・一括読み取り）

# Google Sheets連携（gspreadがインストール済みの場合のみ有効）
try:
    import gspread
    from google.oauth2.service_account import Credentials
    GSPREAD_AVAILABLE = True
except ImportError:
    GSPREAD_AVAILABLE = False

# google-generativeai はオプション（インストール済みの場合のみOCR機能が有効）
try:
    import google.generativeai as genai
    from PIL import Image
    GEMINI_AVAILABLE = True
except ImportError:
    GEMINI_AVAILABLE = False

# ============================================================
# 定数・設定
# ============================================================

BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
CSV_FILE   = os.path.join(BASE_DIR, "yakiniku_orders.csv")
EXCEL_FILE = os.path.join(BASE_DIR, "yakiniku_orders.xlsx")

# Googleスプレッドシート設定
SPREADSHEET_ID       = "1F8bxccvpRPQdely0W9DU3gR0mDXYi1y4slez0MHm69E"
SHEET_NAME           = "注文データ"   # 2枚目のシート。1枚目(yakiniku_orders)の1〜9月データはアプリから触らない
SERVICE_ACCOUNT_FILE = os.path.join(BASE_DIR, "service_account.json")
GSPREAD_SCOPES       = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

# Gemini モデル名（モデル更新時はここだけ変更すればよい）
GEMINI_MODEL = "gemini-3.5-flash-lite"

# tab2（顧客グループ管理）で1ページに描画するグループ数（変更時はここだけ変更すればよい）
TAB2_PAGE_SIZE = 20

# 国籍6区分コード（中間報告No.04 成果物B と統一。dx_addon.py の NATIONALITY_GROUPS と同一）
# 保存する値はコード1文字。伝票の国籍コード・AI読み取り・分析レポートとすべて一致させる。
NATIONALITY_CODES = ["J", "C", "K", "A", "W", "O"]

NATIONALITY_LABELS = {
    "J": "日本",
    "C": "中国系",
    "K": "韓国",
    "A": "他アジア",
    "W": "欧米",
    "O": "その他・不明",
}

# 旧14国名 → 6区分コード（既存CSVを表示・編集する際の後方互換）
_LEGACY_NATIONALITY_TO_CODE = {
    "日本": "J",
    "中国": "C", "台湾": "C", "香港": "C", "マカオ": "C", "中国系": "C",
    "韓国": "K",
    "タイ": "A", "シンガポール": "A", "ベトナム": "A", "フィリピン": "A",
    "インドネシア": "A", "マレーシア": "A", "インド": "A", "他アジア": "A",
    "アメリカ": "W", "カナダ": "W", "イギリス": "W", "フランス": "W",
    "ドイツ": "W", "オーストラリア": "W", "ニュージーランド": "W",
    "スイス": "W", "イタリア": "W", "スペイン": "W", "オランダ": "W", "欧米": "W",
    "その他": "O", "不明": "O", "": "O", "その他・不明": "O",
}

def to_nationality_code(value):
    """CSVに入っている値（旧国名 or 新コード）を6区分コードに正規化する。"""
    if value in NATIONALITY_LABELS:      # すでにコード（J/C/K/A/W/O）
        return value
    return _LEGACY_NATIONALITY_TO_CODE.get(str(value).strip(), "O")

def nationality_display(code):
    """コード → 「J 日本」形式の表示文字列。"""
    c = to_nationality_code(code)
    return f"{c} {NATIONALITY_LABELS[c]}"

VISIT_ROUTES = [
    "Google Maps", "食べログ", "TripAdvisor", "Instagram",
    "口コミ（知人紹介）", "ホテルフロント", "旅行会社", "その他"
]

# 来店時間：営業時間（17〜23時）を1時間ごとに区切った時間帯。保存する値もこの文字列。
# 「18時台」＝18:00〜18:59（19:00ちょうどは「19時台」）
VISIT_SLOTS = ["17時台", "18時台", "19時台", "20時台", "21時台", "22時台"]
# 以前「19:00〜20:00」の形で保存した行は、読み込み時に自動で「19時台」へ読み替える
LEGACY_VISIT_SLOTS = {
    "17:00〜18:00": "17時台", "18:00〜19:00": "18時台", "19:00〜20:00": "19時台",
    "20:00〜21:00": "20時台", "21:00〜22:00": "21時台", "22:00〜23:00": "22時台",
}
FLYER_MARK = "あり"             # チラシ持参にチェックがあるときだけ記録する値（なしは空欄）
REGULAR_MARK = "あり"           # 常連にチェックがあるときだけ記録する値（なしは空欄）

# 生ビール大の価格: 来店日が2026/6/1以前→¥800、6/2以降→¥950（visit_date確定後に動的計算）

# ============================================================
# 道頓堀 焼肉 新恵 メニュープリセット（PDFコード順）
# ============================================================
MENU_PRESETS = {
    "🥩 熟成牛肉": [
        ("特選ロース",    3720),   # A1
        ("上ロース",      2520),   # A2
        ("特選カルビ",    2380),   # A3
        ("上カルビ",      1580),   # A4
        ("特選ハラミ",    2380),   # A5
        ("上ハラミ",      1580),   # A6
        ("特選フィレ",    3380),   # A7
    ],
    "🥓 その他の肉": [
        ("豚ロース",      1500),   # B1
        ("豚カルビ",      1500),   # B2
        ("豚トロ",        1500),   # B3
    ],
    "🫀 ホルモン": [
        ("タン",          3000),   # E1
        ("うす切りタン",  1200),   # E2
        ("ツラミ",         880),   # E3
        ("ミノ",           680),   # E4
        ("センマイ",       680),   # E5
        ("アカセンマイ",   680),   # E6
        ("シマチョウ",     680),   # E7
        ("ショウチョウ",   680),   # E8
        ("レバー",         680),   # E9
    ],
    "🌟 セット": [
        ("神戸ビーフセット",           21000),  # S1
        ("神戸ビーフセット スペシャル", 41000),  # S2
        ("特選三種",                    9000),  # S3
        ("上物三種",                    6000),  # S4
        ("特上三種",                    7900),  # S6（2027年から）
    ],
    "🥬 野菜・ナムル": [
        ("チシャ菜",     380),   # G1
        ("キャベツ",     380),   # G2
        ("サラダ",       600),   # G3
        ("ナムル盛合せ", 600),   # G4
        ("モヤシナムル", 380),   # G5
        ("焼野菜",       600),   # G6
        ("ネギ",         100),   # G7
        ("ししとう",     400),   # G8
        ("玉ねぎ",       600),   # G9
        ("センマイナムル", 500), # G10（2027年から）
        ("大根ナムル",     500), # G11（2027年から）
        ("胡瓜ナムル",     500), # G12（2027年から）
    ],
    "🥣 キムチ": [
        ("キムチ盛合せ", 700),   # F1
        ("白菜キムチ",   500),   # F2
        ("大根キムチ",   500),   # F3
        ("胡瓜キムチ",   500),   # F4
    ],
    "🥚 トッピング": [
        ("玉子",         100),   # D1
    ],
    "🍚 ライス・スープ": [
        ("ライス",       380),   # H1
        ("ビビンバ",     800),   # H2
        ("石焼ビビンバ", 950),   # H3
        ("クッパ",       700),   # H4
        ("ワカメスープ", 500),   # H5
        ("玉子スープ",   500),   # H6
        ("冷麺",         800),   # H7
        ("ライス大",     480),   # H8
        ("ライス小",     280),   # H9
        ("冷麺小",       600),   # H10
    ],
    "🍺 ビール": [
        ("生ビール 380ml",  600),              # J1
        ("生ビール 大",     950), # J2 ※来店日で価格を動的切替
        ("生ビール 小",     500),              # J3
    ],
    "🍋 サワー・チューハイ": [
        ("レモンサワー",          550),  # K1
        ("ライムサワー",          550),  # K2
        ("ピーチサワー",          550),  # K3
        ("グレープフルーツサワー", 550),  # K4
        ("カルピスサワー",         550),  # K5
        ("プレーンサワー",         500),  # K6（10月以降の統一価格）
    ],
    "🥃 ハイボール": [
        ("ブラックニッカクリア", 600),   # M1
        ("ジャックダニエル",     700),   # M2
        ("山崎ハイボール",      1400),   # M3
        ("白州ハイボール",      1400),   # M4
        ("知多ハイボール",      1000),   # M5
        ("ハイボール大",        1000),   # M6
    ],
    "🍷 ワイン": [
        ("グラス(赤)",              800),   # P1
        ("カベルネ(赤)ハーフボトル", 2200), # P2
    ],
    "🌸 梅酒": [
        ("梅酒(ロック/ソーダ/水割)", 600),  # T1
    ],
    "🥃 焼酎": [
        ("二階堂(麦)",          600),   # L1
        ("佐藤(麦)",            900),   # L2
        ("黒霧島(芋)",          600),   # L3
        ("ジンロマッコリ 375ml", 1000), # L4
    ],
    "🍶 日本酒": [
        ("白鶴 一合 180ml",     600),   # N1
        ("白鶴 二合 360ml",     800),   # N2
        ("冷酒 300ml",          900),   # N3
        ("長兵衛 大吟醸 120ml", 1300),  # N4
    ],
    "🥤 ソフトドリンク": [
        ("ウーロン茶",      400),  # R1
        ("オレンジジュース", 400), # R2
        ("カルピス",        400),  # R3
        ("コーラ",          400),  # R4
        ("ジンジャーエール", 400), # R5
        ("緑茶",            400),  # R6
    ],
}

# 全メニューフラットdict（OCRマッチング・手入力用）
ALL_MENUS = {name: price for items in MENU_PRESETS.values() for name, price in items}


def menus_for(visit_date):
    """来店日の時点のメニューと単価（価格表は dx_addon.py）。MENU_PRESETS は並び順とカテゴリに使う。"""
    return {
        category: [(n, dx.price_of(dx.code_of(n), visit_date))
                   for n, _ in items if dx.is_sold(dx.code_of(n), visit_date)]
        for category, items in MENU_PRESETS.items()
    }


def flat_menus(visit_date):
    return {n: p for items in menus_for(visit_date).values() for n, p in items}


def reprice(items, visit_date):
    """カートや読み取り結果の単価を来店日に合わせる（手入力の品はそのまま）。"""
    for it in items or []:
        code = dx.code_of(it["menu_name"])
        if code and not it.get("manual"):
            it["unit_price"] = dx.price_of(code, visit_date)

# ============================================================
# データ管理関数
# ============================================================

# ============================================================
# Googleスプレッドシート連携関数
# ============================================================

def get_gspread_client():
    if not GSPREAD_AVAILABLE:
        return None
    try:
        if "gcp_service_account" in st.secrets:
            creds = Credentials.from_service_account_info(
                st.secrets["gcp_service_account"], scopes=GSPREAD_SCOPES)
        elif os.path.exists(SERVICE_ACCOUNT_FILE):
            creds = Credentials.from_service_account_file(
                SERVICE_ACCOUNT_FILE, scopes=GSPREAD_SCOPES)
        else:
            return None
        return gspread.authorize(creds)
    except Exception:
        return None


def save_to_spreadsheet(df):
    client = get_gspread_client()
    if client is None:
        return False
    try:
        sh = client.open_by_key(SPREADSHEET_ID)
        try:
            ws = sh.worksheet(SHEET_NAME)
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet(title=SHEET_NAME, rows=5000, cols=25)
        # 安全装置：シート上の行数より極端に少ないデータで上書きしない
        # （読み込み失敗で空のデータのまま保存し、1〜9月の記録が消える事故を防ぐ）
        existing_rows = max(len(ws.get_all_values()) - 1, 0)
        if existing_rows >= 50 and len(df) < existing_rows * 0.5:
            st.error(
                f"❌ 保存を中止しました。シートには {existing_rows} 行ありますが、"
                f"保存しようとしたデータは {len(df)} 行です。"
                "ページを再読み込みしてからもう一度お試しください。"
            )
            return False
        df_clean = df.fillna("").astype(str)
        _need_cols = len(df_clean.columns)
        _need_rows = len(df_clean) + 1
        if ws.col_count < _need_cols:
            ws.add_cols(_need_cols - ws.col_count)
        if ws.row_count < _need_rows:
            ws.add_rows(_need_rows - ws.row_count)
        ws.clear()
        ws.update([df_clean.columns.tolist()] + df_clean.values.tolist())
        return True
    except Exception as e:
        st.error(f"❌ スプレッドシート保存エラー: {e}")
        return False


# ============================================================

# スプレッドシートの列の標準順（1枚目 yakiniku_orders と同じ並び）
def parse_visit_time(text):
    """来店時間の入力を、24時間表記の「HH:MM」にそろえる。読めないときは空文字。
    受け付ける形：19:30 / 1930 / 19時30分 / 19時 / 19.30（全角も可）。
    営業時間は17〜23時なので、5〜11時の入力は午後（+12時間）とみなす（例：6:50 → 18:50）。"""
    t = str(text or "").strip().translate(str.maketrans("０１２３４５６７８９：．", "0123456789:."))
    m = (re.fullmatch(r"(\d{1,2})\s*[:.]\s*(\d{2})(?:\s*:\s*\d{2})?", t)
         or re.fullmatch(r"(\d{1,2})\s*時\s*(?:(\d{1,2})\s*分?)?", t)
         or re.fullmatch(r"(\d{1,2})(\d{2})", t))
    if not m:
        return ""
    hour, minute = int(m.group(1)), int(m.group(2) or 0)
    if minute > 59:
        return ""
    if 5 <= hour <= 11:
        hour += 12
    if hour > 23:
        return ""
    return f"{hour:02d}:{minute:02d}"


def time_to_slot(hhmm):
    """時刻（19:30など）を、VISIT_SLOTS の時間帯（19時台）に変換する。17時台〜22時台の外・読めない場合は空欄。"""
    t = parse_visit_time(hhmm)
    if not t:
        return ""
    hour = int(t[:2])
    return VISIT_SLOTS[hour - 17] if 17 <= hour <= 22 else ""


ORDER_COLUMNS = [
    "日付", "テーブル番号", "国籍", "人数", "メニュー名", "数量", "金額",
    "来店経路", "顧客グループID", "登録日時", "画像名", "割引10%", "仮登録", "メモ",
    "チラシ持参", "来店時間", "時間帯", "常連",
]


def _normalize_orders(df):
    """CSV・スプレッドシートどちらから読んでも、同じ列・型・並び順にそろえる。"""
    if "顧客グループID" not in df.columns:
        df["顧客グループID"] = [str(uuid.uuid4())[:8] for _ in range(len(df))]
    if "テーブル番号" not in df.columns:
        df["テーブル番号"] = ""
    if "画像名" not in df.columns:
        df["画像名"] = ""          # 既存行は空
    if "割引10%" not in df.columns:
        df["割引10%"] = False       # 既存行は割引なし扱い
    if "仮登録" not in df.columns:
        df["仮登録"] = False        # 既存行は本登録扱い
    if "メモ" not in df.columns:
        df["メモ"] = ""             # 既存行はメモ空
    for col in ["チラシ持参", "来店時間", "時間帯", "常連"]:
        if col not in df.columns:
            df[col] = ""            # 既存行はチラシなし・来店時間なし・常連チェックなし（空欄）
    for col in ["人数", "数量", "金額"]:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    for col in ["割引10%", "仮登録"]:
        df[col] = (df[col].astype(str).str.strip().str.lower()
                   .map({"true": True, "false": False, "1": True, "0": False})
                   .fillna(False))
    for col in ["画像名", "メモ", "チラシ持参", "来店時間", "時間帯", "常連"]:
        df[col] = df[col].fillna("")
    df["常連"] = df["常連"].astype(str).str.strip().replace("nan", "")
    # 来店時間（正確な時刻 HH:MM）と、時間帯（19時台）をそろえる
    _t = df["来店時間"].astype(str).str.strip().replace(LEGACY_VISIT_SLOTS)   # 旧表記（19:00〜20:00）→ 19時台
    _slot = df["時間帯"].astype(str).str.strip().replace(LEGACY_VISIT_SLOTS)
    _slot = _slot.where(~_t.isin(VISIT_SLOTS), _t)   # 以前「来店時間」の列に入れていた「19時台」は、時間帯の列へ移す
    _exact = _t.map(parse_visit_time)                # 時刻として読めるものだけ「HH:MM」にする
    df["来店時間"] = _exact
    df["時間帯"] = [time_to_slot(e) if e else (s_ if s_ in VISIT_SLOTS else "")
                    for e, s_ in zip(_exact, _slot)]   # 時刻があれば、時間帯は時刻から決める
    # 廃止した「ホテル名」列：中身が空なら取り除く（値が入っている行があれば、データ保護のため残す）
    if "ホテル名" in df.columns and (df["ホテル名"].fillna("").astype(str).str.strip() == "").all():
        df = df.drop(columns=["ホテル名"])
    # 標準にない列があれば末尾に残し、標準の列は必ず標準の順に並べる
    for col in ORDER_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    extra = [c for c in df.columns if c not in ORDER_COLUMNS]
    return df[ORDER_COLUMNS + extra]


# ttl=60：他の端末（PC⇔スマホ）で保存した内容が、最大1分で反映される
@st.cache_data(ttl=60)
def load_data():
    # ① Googleスプレッドシートを正とする（PC・スマホ共通）
    client = get_gspread_client()
    if client is not None:
        try:
            sh = client.open_by_key(SPREADSHEET_ID)
            ws = sh.worksheet(SHEET_NAME)
            data = ws.get_all_values()
            if len(data) > 1:
                return _normalize_orders(pd.DataFrame(data[1:], columns=data[0]))
            return _normalize_orders(pd.DataFrame(columns=data[0] if data else []))
        except Exception:
            pass  # 接続できないときは②へ
    # ② スプレッドシートに接続できないときだけ、PCのCSV（バックアップ）を読む
    if os.path.exists(CSV_FILE):
        return _normalize_orders(pd.read_csv(CSV_FILE, encoding="utf-8-sig"))
    return _normalize_orders(pd.DataFrame(columns=ORDER_COLUMNS))


def save_data(df):
    df = _normalize_orders(df.copy())  # 列の並び順と数値の形を標準にそろえてから保存
    # CSVのみ即保存する（軽い）。Excelは保存のたびに作らず、
    # タブ1の「Excelを生成」ボタンを押したときだけ generate_excel で生成する。
    # （Excel再生成が保存のたびに走ると「登録して次へ」が待たされるため）
    if os.path.exists(BASE_DIR) and os.access(BASE_DIR, os.W_OK):
        try:
            df.to_csv(CSV_FILE, index=False, encoding="utf-8-sig")
        except Exception:
            pass
    # Googleスプレッドシートに全件上書き保存
    if not save_to_spreadsheet(df):
        st.warning("⚠️ Googleスプレッドシートへの保存に失敗しました")
    # データを保存したらキャッシュを破棄し、次回 load_data() で最新を読み直す
    load_data.clear()


def add_order(visit_date, table_num, nationality, num_people, menu_items, visit_route, group_id,
              image_name="", discount_10=False, provisional=False, memo="",
              flyer="", visit_time="", regular=""):
    load_data.clear()  # 他端末の最新記録を取り込んでから追記する
    df = load_data()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _vt = parse_visit_time(visit_time)   # 正確な来店時間（HH:MM）。読めなければ空欄
    rows = [
        {
            "日付":           str(visit_date),
            "テーブル番号":   table_num,
            "国籍":           nationality,
            "人数":           num_people,
            "メニュー名":     menu_name,
            "数量":           quantity,
            "金額":           price,
            "来店経路":       visit_route,
            "顧客グループID": group_id,
            "登録日時":       now_str,
            "画像名":         image_name,
            "割引10%":        discount_10,
            "仮登録":         provisional,
            "メモ":           memo,
            "チラシ持参":     flyer,
            "来店時間":       _vt,
            "時間帯":         time_to_slot(_vt),
            "常連":           regular,
        }
        for menu_name, quantity, price in menu_items
    ]
    save_data(pd.concat([df, pd.DataFrame(rows)], ignore_index=True))


def is_regular(value):
    """常連列の値が「あり」かどうか（空欄・NaN は常連ではない）。"""
    return str(value).strip() == REGULAR_MARK


def delete_group(group_id):
    load_data.clear()  # 最新を読み直してから削除する
    df = load_data()
    save_data(df[df["顧客グループID"] != group_id])


# ============================================================
# 割引（10%オフ）計算関数
# ============================================================
# 方式A：保存する「金額」は定価のまま。割引は表示・集計のときだけ計算する。
# こうしておくと、あとから定価ベースの売上と割引後の実売上を両方出せる。

def is_discounted(value):
    """割引10%列の値を bool に正規化（CSV再読込で "True"/"False" 文字列になる対策）。"""
    return str(value).strip().lower() in ("true", "1", "1.0", "yes")


def fmt_table(v):
    """テーブル番号を表示用の文字列にする（CSV再読込で 2.0 / NaN になる対策。保存値は変えない）。"""
    if v is None:
        return ""
    if isinstance(v, float):
        if pd.isna(v):
            return ""
        if v.is_integer():
            return str(int(v))
    s = str(v).strip()
    if s.lower() == "nan":
        return ""
    # 文字列で "2.0" と保存されている場合（列に文字と数字が混ざったとき）も "2" にする
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


# ============================================================
# 仮登録（一括読み取りで「後で直す」にした伝票）
# ============================================================
# 仮登録は未確定なので集計・分析には含めない。一覧（tab1・tab2）には表示する。

def is_provisional(value):
    """仮登録列の値を bool に正規化（CSV再読込で "True"/"False" 文字列になる対策）。"""
    return str(value).strip().lower() in ("true", "1", "1.0", "yes")


def exclude_provisional(df):
    """仮登録の行を除いたコピーを返す（集計用）。"""
    if "仮登録" not in df.columns:
        return df
    return df[~df["仮登録"].apply(is_provisional)].copy()


def effective_amount_series(df):
    """各行の実効金額（割引10%グループは×0.9）を Series で返す。元のdfは変更しない。"""
    if "割引10%" not in df.columns:
        return df["金額"].astype(float)
    factor = np.where(df["割引10%"].apply(is_discounted), 0.9, 1.0)
    return df["金額"] * factor


def with_effective_amount(df):
    """集計用に「実効金額」列を足したコピーを返す。元のdfは変更しない。"""
    out = df.copy()
    out["実効金額"] = effective_amount_series(out)
    return out


def group_total(group_df):
    """1グループの割引適用後の合計金額（整数）。"""
    return int(round(effective_amount_series(group_df).sum()))


def group_is_discounted(group_df):
    """そのグループが割引対象か（先頭行のフラグで判定。割引はグループ単位）。"""
    if "割引10%" not in group_df.columns or len(group_df) == 0:
        return False
    return is_discounted(group_df["割引10%"].iloc[0])


# ============================================================
# 分析関数
# ============================================================

@st.cache_data
def calc_sales_by_nationality(df):
    if df.empty:
        return pd.DataFrame()
    # 仮登録を除外してから、割引10%のグループは×0.9した実効金額で集計する（元の金額列は触らない）
    df = exclude_provisional(df)
    if df.empty:
        return pd.DataFrame()
    calc_df = with_effective_amount(df)
    sales = calc_df.groupby("国籍")["実効金額"].sum().reset_index()
    sales["実効金額"] = sales["実効金額"].round(0).astype(int)
    return sales.rename(columns={"実効金額": "売上合計(円)"})


@st.cache_data
def calc_popular_menu_by_nationality(df, nationality):
    if df.empty:
        return pd.DataFrame()
    df = exclude_provisional(df)
    filtered = df[df["国籍"] == nationality]
    if filtered.empty:
        return pd.DataFrame()
    calc_df = with_effective_amount(filtered)
    popular = calc_df.groupby("メニュー名").agg(
        注文数=("数量", "sum"),
        売上合計=("実効金額", "sum")
    ).reset_index().sort_values("注文数", ascending=False)
    popular["売上合計"] = popular["売上合計"].round(0).astype(int)
    return popular


@st.cache_data
def calc_avg_spend_per_person(df):
    df = exclude_provisional(df)   # 仮登録を先に除外してから実効金額を出す
    if df.empty:
        return pd.DataFrame()
    calc_df = with_effective_amount(df)
    visit_summary = calc_df.groupby(["顧客グループID", "国籍", "人数"]).agg(
        合計金額=("実効金額", "sum")
    ).reset_index()
    visit_summary["客単価(円/人)"] = visit_summary["合計金額"] / visit_summary["人数"]
    avg_spend = visit_summary.groupby("国籍")["客単価(円/人)"].mean().reset_index()
    avg_spend["客単価(円/人)"] = avg_spend["客単価(円/人)"].round(0).astype(int)
    return avg_spend.sort_values("客単価(円/人)", ascending=False)


# ============================================================
# Excelエクスポート関数
# ============================================================

def generate_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # 「注文データ」は元値（定価）のまま出す。
        # 「国籍別売上」「平均客単価」は割引10%適用後（集計関数側で×0.9している）。
        # こうすると1ファイルで定価ベースと実売上ベースの両方が見られる。
        df.to_excel(writer, sheet_name="注文データ", index=False)
        sales_df = calc_sales_by_nationality(df)
        if not sales_df.empty:
            sales_df.to_excel(writer, sheet_name="国籍別売上", index=False)
        avg_df = calc_avg_spend_per_person(df)
        if not avg_df.empty:
            avg_df.to_excel(writer, sheet_name="平均客単価", index=False)
    return output.getvalue()


# ============================================================
# AI/OCR 伝票読み取り関数
# ============================================================

def ocr_receipt_with_gemini(image_bytes, api_key, default_date=None):
    """
    コード方式のOCR。
    メニューコード表・国籍コード表をプロンプトに渡すため、
    AIの仕事は「手書き文字を推測する」から「既知のコードから選ぶ」に変わる。
    戻り値は辞書（visit_date / visit_time / table_num / num_people /
    nationality_code / items / total / header_confidence）。
    """
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel(GEMINI_MODEL)
    img = Image.open(io.BytesIO(image_bytes))
    response = model.generate_content([dx.build_ocr_prompt(default_date), img])
    return dx.parse_ocr_response(response.text)


def match_menu_to_presets(ocr_result, visit_date=None):
    """新形式（辞書）・旧形式（配列）どちらでも受け取れる。"""
    items = ocr_result.get("items", []) if isinstance(ocr_result, dict) else ocr_result

    matched, unmatched = [], []
    for item in items:
        code = item.get("code", "")
        qty  = int(item.get("quantity", 1) or 1)
        if code in dx.MENU_CODES:
            name = dx.name_of(code)
            matched.append({
                "menu_name":  name,
                "quantity":   qty,
                "unit_price": dx.price_of(code, visit_date),
                "code":       code,
                "confidence": item.get("confidence", ""),
            })
        else:
            unmatched.append({
                "menu_name": f"[読取失敗 {code}] {item.get('note', '')}",
                "quantity":  qty,
            })
    return matched, unmatched


# ============================================================
# セッション初期化
# ============================================================

if "cart" not in st.session_state:
    st.session_state.cart = []

if "ocr_results" not in st.session_state:
    st.session_state.ocr_results = None

if "ocr_unmatched" not in st.session_state:
    st.session_state.ocr_unmatched = []

# 精度ログ用：AIの生出力・画像名・所要時間を保持する
for _k, _v in [("ocr_raw", []), ("ocr_image", ""), ("ocr_elapsed", None),
               ("ocr_header", {})]:
    if _k not in st.session_state:
        st.session_state[_k] = _v

# ============================================================
# ページ設定
# ============================================================

st.set_page_config(
    page_title="焼肉 新恵 DXツール",
    page_icon="🥩",
    layout="wide"
)

st.title("🥩 道頓堀 焼肉 新恵｜DX注文管理ツール")
st.caption("大学ゼミ研究用 | 外国人観光客向け注文データ分析システム")

# ============================================================
# サイドバー：来店情報
# ============================================================

st.sidebar.header("📝 注文入力")
st.sidebar.markdown("---")

# 保存した直後は、チラシ持参・常連のチェックと来店時間を空に戻す（次の伝票に持ち越さない）
if st.session_state.pop("_reset_sidebar", False):
    st.session_state["sidebar_flyer"] = False
    st.session_state["sidebar_regular"] = False
    st.session_state["sidebar_time"] = ""

st.sidebar.subheader("来店情報")
# 来店日は価格に関わるので、フォームの外に置いて変更がすぐ反映されるようにする
visit_date  = st.sidebar.date_input("📅 来店日", value=date.today())
if visit_date >= dx.PRICE_CHANGE_DATE:
    st.sidebar.info("💴 2027年1月からの新価格です")
else:
    st.sidebar.warning("💴 2026年の旧価格です")
reprice(st.session_state.cart, visit_date)
reprice(st.session_state.ocr_results, visit_date)
with st.sidebar.form("sidebar_form"):
    visit_time_raw = st.text_input("🕐 来店時間", key="sidebar_time", placeholder="例：19:30",
                                   help="24時間表記で入力（19:30、1930、19時30分でもOK）。6:50のように午前の時刻を書くと、営業時間から午後（18:50）とみなします。")
    table_num   = st.text_input("🪑 テーブル番号", placeholder="例：3、A-2")
    nationality = st.selectbox(
        "🌍 国籍",
        options=NATIONALITY_CODES,
        format_func=lambda c: nationality_display(c),
    )
    num_people  = st.number_input("👥 人数（名）", min_value=1, max_value=20, value=2, step=1)
    visit_route = st.selectbox("📍 来店経路", options=VISIT_ROUTES)
    discount_10 = st.checkbox("🏷️ 10%オフ", key="sidebar_disc",
                              help="伝票に「10%off」と書かれている場合にチェック")
    flyer_on = st.checkbox("📄 チラシ持参", key="sidebar_flyer",
                           help="ホテルのチラシを持って来店したグループにチェック")
    regular_on = st.checkbox("⭐ 常連", key="sidebar_regular",
                             help="お店の常連さんのグループにチェック")
    st.form_submit_button("反映")

st.sidebar.markdown("---")

# ============================================================
# サイドバー：AI/OCR 伝票読み取り
# ============================================================

st.sidebar.subheader("🤖 AI/OCR 伝票読み取り")
st.sidebar.caption("伝票を撮影してアップロード → AIが自動でカートに追加")

if not GEMINI_AVAILABLE:
    st.sidebar.warning(
        "OCR機能を使うには以下をインストールしてください：\n"
        "```\npip install google-generativeai Pillow\n```"
    )
else:
    gemini_api_key = st.sidebar.text_input(
        "Gemini API Key",
        type="password",
        placeholder="AIza...",
        help="[Google AI Studio](https://aistudio.google.com) で無料取得できます",
    )

    uploaded_img = st.sidebar.file_uploader(
        "伝票画像（JPG / PNG）",
        type=["jpg", "jpeg", "png"],
    )

    if uploaded_img and gemini_api_key:
        st.sidebar.image(uploaded_img, caption="アップロード画像", use_container_width=True)

        if st.sidebar.button("🔍 AIで伝票を読み取る", use_container_width=True, type="primary"):
            _t0 = time.time()
            with st.spinner("AI読み取り中..."):
                try:
                    image_bytes = uploaded_img.read()
                    ocr_result = ocr_receipt_with_gemini(image_bytes, gemini_api_key, visit_date)
                    matched, unmatched = match_menu_to_presets(ocr_result, visit_date)
                    st.session_state.ocr_results   = matched
                    st.session_state.ocr_unmatched = unmatched
                    st.session_state.ocr_raw       = (
                        ocr_result.get("items", []) if isinstance(ocr_result, dict) else ocr_result)
                    st.session_state.ocr_header    = (
                        ocr_result if isinstance(ocr_result, dict) else {})
                    st.session_state.ocr_image     = uploaded_img.name
                    st.session_state.ocr_elapsed   = time.time() - _t0
                    st.sidebar.success(f"✅ {len(matched)} 品目を読み取りました")
                    if unmatched:
                        st.sidebar.warning(f"⚠️ {len(unmatched)} 品目はメニューに見つかりませんでした")
                except json.JSONDecodeError:
                    st.sidebar.error("❌ AI応答のパースに失敗しました。もう一度お試しください。")
                except Exception as e:
                    st.sidebar.error(f"❌ エラー: {e}")

    if st.session_state.ocr_results is not None:
        st.sidebar.markdown("---")
        st.sidebar.markdown("#### 📋 読み取り結果（確認）")

        # コード表・金額との照合による警告
        _warn_src = st.session_state.get("ocr_header") or st.session_state.get("ocr_raw", [])
        for _w in dx.validate_ocr(_warn_src, visit_date):
            st.sidebar.warning(_w)

        # AIが読み取った来店情報（サイドバー上部の入力欄と違えば知らせる）
        _h = st.session_state.get("ocr_header", {})
        _ai_date = dx.resolve_visit_date(_h.get("visit_date")) if _h else None
        if _ai_date and _ai_date != visit_date:
            st.sidebar.warning(f"📅 伝票の日付（{_ai_date}）と来店日（{visit_date}）が違います。価格は来店日で決まります")
        if _h:
            _bits = []
            if _h.get("visit_date"):       _bits.append(f"日付 {_h['visit_date']}")
            if _h.get("visit_time"):       _bits.append(f"時間 {_h['visit_time']}")
            if _h.get("table_num"):        _bits.append(f"卓 {_h['table_num']}")
            if _h.get("num_people"):       _bits.append(f"{_h['num_people']}名")
            if _h.get("nationality_code"): _bits.append(f"国籍 {_h['nationality_code']}")
            if _bits:
                st.sidebar.info("AIが読んだ来店情報： " + " / ".join(_bits))

        confirmed_items = []
        for idx, item in enumerate(st.session_state.ocr_results):
            col_name, col_qty = st.sidebar.columns([3, 1])
            col_name.write(f"**{item['menu_name']}**  ¥{item['unit_price']:,}")
            new_qty = col_qty.number_input(
                "数量", min_value=0, max_value=99,
                value=item["quantity"],
                key=f"ocr_qty_{idx}",
                label_visibility="collapsed",
            )
            if new_qty > 0:
                confirmed_items.append({**item, "quantity": new_qty})

        if st.session_state.ocr_unmatched:
            st.sidebar.markdown("**⚠️ 手動で対応メニューを選択してください**")
            all_menu_labels = ["（スキップ）"] + [f"{n}　¥{p:,}" for n, p in flat_menus(visit_date).items()]
            all_menu_list = list(flat_menus(visit_date).items())
            for i, unk in enumerate(st.session_state.ocr_unmatched):
                st.sidebar.caption(f"読み取り: 「{unk['menu_name']}」× {unk['quantity']}")
                sel = st.sidebar.selectbox("対応メニュー", options=all_menu_labels, key=f"ocr_fallback_{i}")
                if sel != "（スキップ）":
                    sel_name, sel_price = all_menu_list[all_menu_labels.index(sel) - 1]
                    confirmed_items.append({"menu_name": sel_name, "quantity": unk["quantity"], "unit_price": sel_price})

        ocr_total = sum(i["unit_price"] * i["quantity"] for i in confirmed_items)
        st.sidebar.markdown(f"**合計: ¥{ocr_total:,}**")

        oc1, oc2 = st.sidebar.columns(2)
        if oc1.button("🛒 カートに追加", key="ocr_add_to_cart", type="primary", use_container_width=True):
            for item in confirmed_items:
                for c in st.session_state.cart:
                    if c["menu_name"] == item["menu_name"]:
                        c["quantity"] += item["quantity"]
                        break
                else:
                    st.session_state.cart.append(item)
            st.session_state.ocr_results   = None
            st.session_state.ocr_unmatched = []
            st.sidebar.success("✅ カートに追加しました！")
            st.rerun()

        if oc2.button("✕ キャンセル", key="ocr_cancel", use_container_width=True):
            st.session_state.ocr_results   = None
            st.session_state.ocr_unmatched = []
            st.rerun()

st.sidebar.markdown("---")

# ============================================================
# サイドバー：メニュー選択（プリセット）
# ============================================================

st.sidebar.subheader("🍖 メニュー選択")
st.sidebar.caption("ボタンを押すと即カートに追加。同じメニューを押すと数量+1")

for category, items in menus_for(visit_date).items():
    with st.sidebar.expander(category, expanded=False):
        for name, price in items:
            if st.button(
                f"{name}　¥{price:,}",
                key=f"btn_{name}",
                use_container_width=True
            ):
                for item in st.session_state.cart:
                    if item["menu_name"] == name:
                        item["quantity"] += 1
                        break
                else:
                    st.session_state.cart.append({"menu_name": name, "quantity": 1, "unit_price": price})
                st.rerun()

# 手入力でメニュー追加
with st.sidebar.expander("✍️ 手入力でメニュー追加", expanded=False):
    manual_name = st.text_input("メニュー名", key="manual_menu_name")
    mc1, mc2 = st.columns(2)
    manual_qty   = mc1.number_input("数量", min_value=1, max_value=99, value=1, key="manual_menu_qty")
    manual_price = mc2.number_input("単価（円）", min_value=0, max_value=1000000, value=0, step=10, key="manual_menu_price")
    if st.button("🛒 カートに追加", key="manual_add_to_cart", use_container_width=True):
        if manual_name.strip():
            for item in st.session_state.cart:
                if item["menu_name"] == manual_name.strip():
                    item["quantity"] += manual_qty
                    break
            else:
                st.session_state.cart.append({"menu_name": manual_name.strip(), "quantity": manual_qty, "unit_price": manual_price, "manual": True})
            st.success(f"✅ {manual_name} を追加しました")
            st.rerun()
        else:
            st.warning("メニュー名を入力してください")

st.sidebar.markdown("---")

# ============================================================
# サイドバー：カート
# ============================================================

st.sidebar.subheader("🧾 カート")

if not st.session_state.cart:
    st.sidebar.caption("カートは空です")
else:
    total = 0
    for idx, item in enumerate(st.session_state.cart):
        subtotal = item["quantity"] * item["unit_price"]
        total += subtotal

        col_name, col_minus, col_num, col_plus, col_del = st.sidebar.columns([4, 1, 1, 1, 1])
        col_name.write(f"**{item['menu_name']}**")

        if col_minus.button("－", key=f"minus_{idx}"):
            if st.session_state.cart[idx]["quantity"] > 1:
                st.session_state.cart[idx]["quantity"] -= 1
            st.rerun()

        col_num.write(f"**{item['quantity']}**")

        if col_plus.button("＋", key=f"plus_{idx}"):
            st.session_state.cart[idx]["quantity"] += 1
            st.rerun()

        if col_del.button("🗑", key=f"del_{idx}"):
            st.session_state.cart.pop(idx)
            st.rerun()

        st.sidebar.caption(f"　¥{item['unit_price']:,} × {item['quantity']} = ¥{subtotal:,}")

    # 10%オフのチェックが入っていれば、保存前のカートでも割引後の合計を見せる
    if discount_10:
        net_total = int(round(total * 0.9))
        st.sidebar.markdown(f"### 合計: ¥{net_total:,} 🏷️")
        st.sidebar.caption(f"定価: ¥{total:,}　｜　10%オフ: -¥{total - net_total:,}")
    else:
        st.sidebar.markdown(f"### 合計: ¥{total:,}")
    st.sidebar.markdown("---")

    # 来店時間：入力（手入力）があればそれを使う。空欄のときは、AIが伝票から読んだ時間を使う
    _time_in  = parse_visit_time(visit_time_raw)
    _time_ocr = parse_visit_time((st.session_state.get("ocr_header") or {}).get("visit_time"))
    _time_final = _time_in if visit_time_raw.strip() else _time_ocr
    if visit_time_raw.strip() and not _time_in:
        st.sidebar.warning("🕐 来店時間の形式が正しくありません（例：19:30）。このままだと来店時間は空欄で保存されます")
    elif _time_final:
        _src = "" if visit_time_raw.strip() else "（AIが伝票から読み取った時間）"
        st.sidebar.caption(f"🕐 来店時間 {_time_final}（{time_to_slot(_time_final) or '17時台〜22時台の外'}）で記録します{_src}")

    if st.sidebar.button("💾 このグループを保存", type="primary", use_container_width=True):
        group_id   = str(uuid.uuid4())[:8]
        menu_items = [(i["menu_name"], i["quantity"], i["quantity"] * i["unit_price"]) for i in st.session_state.cart]
        # サイドバーでOCRを使った場合は、その画像名（拡張子なし）を残す
        _img_name = os.path.splitext(st.session_state.get("ocr_image", "") or "")[0]
        add_order(visit_date, table_num, nationality, num_people, menu_items, visit_route, group_id,
                  image_name=_img_name, discount_10=discount_10,
                  flyer=(FLYER_MARK if flyer_on else ""),
                  visit_time=_time_final,
                  regular=(REGULAR_MARK if regular_on else ""))

        # 【最重要】AIの出力と人の修正結果を両方記録する。
        # この差分が読み取り精度そのものであり、12月の比較根拠になる。
        if st.session_state.get("ocr_raw"):
            dx.log_reading(
                group_id    = group_id,
                image_name  = st.session_state.get("ocr_image", ""),
                ai_items    = st.session_state.get("ocr_raw", []),
                final_items = [{"menu_name": i["menu_name"], "quantity": i["quantity"]}
                               for i in st.session_state.cart],
                elapsed_sec = st.session_state.get("ocr_elapsed"),
            )
        # 来店時間ログ（手入力・AI読み取りのどちらでも、来店時間があれば記録する）
        if _time_final:
            dx.log_visit_time(group_id, visit_date, _time_final, table_num,
                              nationality, num_people)

        st.session_state.ocr_raw     = []
        st.session_state.ocr_header  = {}
        st.session_state.ocr_image   = ""
        st.session_state.ocr_elapsed = None
        st.session_state.cart = []
        st.session_state["_reset_sidebar"] = True   # チラシ・来店時間を次の伝票用に空へ戻す
        st.sidebar.success(f"✅ 保存しました！（ID: {group_id}）")
        st.rerun()

    if st.sidebar.button("🗑 カートをリセット", use_container_width=True):
        st.session_state.cart = []
        st.rerun()

# ============================================================
# メインエリア
# ============================================================

df = load_data()

tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
    "📋 データ一覧",
    "👥 顧客グループ管理",
    "📊 国籍別売上",
    "🏆 人気メニュー",
    "💰 平均客単価",
    "📦 一括読み取り",
    "🎯 読み取り精度"
])

# タブ1：データ一覧
with tab1:
    st.subheader("📋 保存済みデータ一覧")
    if df.empty:
        st.info("👈 左のメニューからデータを入力して保存してください")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("総レコード数", f"{len(df)} 件")
        c2.metric("来店区分数",   f"{df['国籍'].apply(to_nationality_code).nunique()} 区分")
        # 総売上は割引10%を反映した実売上。定価ベースとの差は下のキャプションで出す
        # 仮登録は未確定なので先に除外する（順序：仮登録除外 → 実効金額）
        _conf_df     = exclude_provisional(df)
        _gross_total = int(_conf_df["金額"].sum())
        _net_total   = int(round(effective_amount_series(_conf_df).sum()))
        c3.metric("総売上",       f"¥{_net_total:,}")
        if _net_total != _gross_total:
            st.caption(
                f"※ 総売上は10%オフ適用後です（定価ベース: ¥{_gross_total:,}／"
                f"割引分: -¥{_gross_total - _net_total:,}）"
            )
        _n_prov_groups = df.loc[df["仮登録"].apply(is_provisional), "顧客グループID"].nunique()
        if _n_prov_groups:
            st.caption(
                f"🚩 仮登録 {_n_prov_groups} グループは総売上・分析に含めていません"
                "（顧客グループ管理で修正して本登録にすると反映されます）"
            )
        st.markdown("---")
        filt = st.multiselect("🔍 国籍フィルター", options=df["国籍"].unique(), default=[])
        disp = df[df["国籍"].isin(filt)] if filt else df
        st.dataframe(
            disp.sort_values("登録日時", ascending=False).reset_index(drop=True),
            use_container_width=True, height=400
        )
        dl_col1, dl_col2 = st.columns(2)
        with dl_col1:
            st.download_button(
                "📥 CSVダウンロード",
                data=disp.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"),
                file_name=f"yakiniku_orders_{date.today()}.csv",
                mime="text/csv",
                use_container_width=True
            )
        with dl_col2:
            # Excelは3シートを丸ごと作り直すため重い。画面を開くたびに作らず、
            # このボタンを押したときだけ生成する（CSVは保存のたびに更新済み）。
            if st.button("📊 Excelを生成（3シート）", use_container_width=True,
                         key="gen_excel_btn"):
                with st.spinner("Excelを生成中..."):
                    st.session_state.excel_bytes = generate_excel(df)
            if st.session_state.get("excel_bytes"):
                st.download_button(
                    "⬇️ Excelダウンロード",
                    data=st.session_state.excel_bytes,
                    file_name=f"yakiniku_orders_{date.today()}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_excel_btn"
                )

# タブ2：顧客グループ管理
with tab2:
    st.subheader("👥 顧客グループ管理")
    st.caption("来店グループごとに注文内容を確認・編集・削除できます")

    if "editing_group" not in st.session_state:
        st.session_state.editing_group = None

    if df.empty:
        st.info("データがありません。")
    else:
        # 合計金額は割引10%を反映した実効金額で出す（保存されている金額は定価のまま）
        _calc_df = with_effective_amount(df)
        group_summary = _calc_df.groupby("顧客グループID").agg(
            日付=("日付", "first"),
            テーブル番号=("テーブル番号", "first"),
            国籍=("国籍", "first"),
            人数=("人数", "first"),
            来店経路=("来店経路", "first"),
            合計金額=("実効金額", "sum"),
            登録日時=("登録日時", "first"),
            画像名=("画像名", "first"),
        ).reset_index()
        group_summary["合計金額"] = group_summary["合計金額"].round(0).astype(int)
        # 割引対象グループのIDを先に集めておく（一覧の見出しでタグを出すため）
        _disc_gids = (
            set(df.loc[df["割引10%"].apply(is_discounted), "顧客グループID"])
            if "割引10%" in df.columns else set()
        )
        # 仮登録グループのID（見出しの🚩と絞り込みに使う）
        _prov_gids = set(df.loc[df["仮登録"].apply(is_provisional), "顧客グループID"])
        # 常連グループのID（見出しの⭐と絞り込みに使う）
        _reg_gids = set(df.loc[df["常連"].apply(is_regular), "顧客グループID"])

        # --- 絞り込み（国籍・仮登録）→ 並び替え → 表示 の順 ---
        # 国籍は旧国名・新コードが混在しうるので、6区分コードに揃えて絞る
        f_col1, f_col2, f_col3 = st.columns([3, 1, 1])
        tab2_nat_filter = f_col1.multiselect(
            "🔍 国籍フィルター", options=NATIONALITY_CODES,
            format_func=lambda c: nationality_display(c), key="tab2_nat_filter")
        f_col2.markdown("<div style='height: 1.9rem'></div>", unsafe_allow_html=True)
        show_only_provisional = f_col2.checkbox(
            f"🚩 仮登録のみ表示（{len(_prov_gids)} 件）", key="filter_provisional")
        f_col3.markdown("<div style='height: 1.9rem'></div>", unsafe_allow_html=True)
        show_only_regular = f_col3.checkbox(
            f"⭐ 常連のみ表示（{len(_reg_gids)} 件）", key="filter_regular")
        if tab2_nat_filter:
            group_summary = group_summary[
                group_summary["国籍"].apply(to_nationality_code).isin(tab2_nat_filter)]
        if show_only_provisional:
            group_summary = group_summary[group_summary["顧客グループID"].isin(_prov_gids)]
        if show_only_regular:
            group_summary = group_summary[group_summary["顧客グループID"].isin(_reg_gids)]

        sort_col1, sort_col2 = st.columns(2)
        sort_key = sort_col1.selectbox(
            "並び替え", ["登録日時", "日付（来店日）", "合計金額"], key="tab2_sort_key")
        sort_order = sort_col2.radio(
            "順序", ["新しい順 / 大きい順", "古い順 / 小さい順"],
            key="tab2_sort_order", horizontal=True)
        _ascending = (sort_order == "古い順 / 小さい順")
        _sort_col = {"日付（来店日）": "日付", "登録日時": "登録日時", "合計金額": "合計金額"}[sort_key]
        # 日付・登録日時は日時として並べる（文字列のままだと桁で崩れるため）。
        # 同じ値どうしは登録日時で並べて順序を安定させる
        if _sort_col == "合計金額":
            group_summary["_sortkey"] = pd.to_numeric(group_summary["合計金額"], errors="coerce")
        else:
            group_summary["_sortkey"] = pd.to_datetime(group_summary[_sort_col], errors="coerce")
        group_summary["_sortkey2"] = pd.to_datetime(group_summary["登録日時"], errors="coerce")
        group_summary = group_summary.sort_values(
            ["_sortkey", "_sortkey2"], ascending=_ascending, na_position="last"
        ).drop(columns=["_sortkey", "_sortkey2"])

        # --- ページ送り：今のページの TAB2_PAGE_SIZE グループだけ描画する ---
        # フィルター・並び替えが変わったら1ページ目に戻す（編集・保存・削除では同じページのまま）
        _view_sig = (tuple(sorted(tab2_nat_filter)), show_only_provisional, show_only_regular,
                     sort_key, sort_order)
        if st.session_state.get("tab2_view_sig") != _view_sig:
            st.session_state["tab2_view_sig"] = _view_sig
            st.session_state["tab2_page"] = 1
        _n_groups    = len(group_summary)
        _total_pages = max(1, -(-_n_groups // TAB2_PAGE_SIZE))
        # 削除などで総ページ数が減ったときは最後のページに合わせる
        _page = min(max(int(st.session_state.get("tab2_page", 1)), 1), _total_pages)
        st.session_state["tab2_page"] = _page

        def _tab2_set_page(p):
            st.session_state["tab2_page"] = p

        def _tab2_select_page(sel_key):
            st.session_state["tab2_page"] = st.session_state[sel_key]

        def _tab2_pager(pos):
            """ページ移動の部品（一覧の上と下に置く。pos で key を分ける）"""
            sel_key = f"tab2_page_sel_{pos}"
            # 上下の selectbox を今のページに揃える（ウィジェット作成前なので代入してよい）
            st.session_state[sel_key] = _page
            pc1, pc2, pc3 = st.columns([1, 2, 1])
            pc1.button("◀ 前へ", key=f"tab2_prev_{pos}", disabled=(_page <= 1),
                       on_click=_tab2_set_page, args=(_page - 1,), use_container_width=True)
            pc2.selectbox("ページ", list(range(1, _total_pages + 1)), key=sel_key,
                          format_func=lambda p: f"{p} / {_total_pages} ページ",
                          on_change=_tab2_select_page, args=(sel_key,),
                          label_visibility="collapsed")
            pc3.button("次へ ▶", key=f"tab2_next_{pos}", disabled=(_page >= _total_pages),
                       on_click=_tab2_set_page, args=(_page + 1,), use_container_width=True)

        if _n_groups == 0:
            st.info("該当するグループがありません")
            page_summary = group_summary.iloc[0:0]
        else:
            _start = (_page - 1) * TAB2_PAGE_SIZE
            _end   = min(_start + TAB2_PAGE_SIZE, _n_groups)
            st.markdown(f"**全 {_n_groups} グループ中 {_start + 1}〜{_end} 件目（{_page} / {_total_pages} ページ）**")
            _tab2_pager("top")
            page_summary = group_summary.iloc[_start:_end]

        # ページ内グループの明細は、ループの前に1回だけまとめて取り出しておく
        _page_gdfs = {
            g: gd for g, gd in
            df[df["顧客グループID"].isin(page_summary["顧客グループID"])].groupby("顧客グループID", sort=False)
        }

        for _, row in page_summary.iterrows():
            gid = row["顧客グループID"]
            _tbl_val = fmt_table(row.get("テーブル番号", ""))
            tbl = f"🪑{_tbl_val}　" if _tbl_val else ""
            # 割引グループは一覧の見出しでも分かるようにタグを付ける
            disc_tag = "🏷️" if gid in _disc_gids else ""
            prov_tag = "🚩仮登録　" if gid in _prov_gids else ""
            reg_tag  = "⭐常連　" if gid in _reg_gids else ""
            # 画像名は展開しなくても見えるよう見出しの末尾（IDの横）に出す。空なら付けない
            _img = str(row.get("画像名", "")).strip()
            img_tag = f"　📷 {_img}" if _img and _img.lower() != "nan" else ""
            with st.expander(
                f"{prov_tag}{reg_tag}📅 {row['日付']}　{tbl}🌍 {row['国籍']}　👥 {row['人数']}名　"
                f"💴 ¥{int(row['合計金額']):,}{disc_tag}　[ID: {gid}]{img_tag}"
            ):
                gdf = _page_gdfs.get(gid, df.iloc[0:0]).copy()
                is_prov  = gid in _prov_gids
                memo_val = str(gdf["メモ"].iloc[0]) if len(gdf) else ""
                if memo_val.lower() == "nan":
                    memo_val = ""
                if is_prov:
                    st.markdown("🚩 **仮登録（要確認・集計対象外）**")
                    if memo_val:
                        st.caption(f"📝 メモ: {memo_val}")

                if st.session_state.editing_group == gid:
                    st.markdown("#### ✏️ 編集中")
                    with st.form(f"group_form_{gid}"):
                        ec1, ec2, ec3, ec4, ec5, ec6 = st.columns(6)
                        edit_date  = ec1.date_input("来店日", value=pd.to_datetime(row["日付"]).date(), key=f"edate_{gid}")
                        _cur_time = str(gdf["来店時間"].iloc[0]) if "来店時間" in gdf.columns and len(gdf) else ""
                        _cur_time = "" if _cur_time.lower() == "nan" else _cur_time
                        _cur_slot = str(gdf["時間帯"].iloc[0]) if "時間帯" in gdf.columns and len(gdf) else ""
                        _cur_slot = "" if _cur_slot.lower() == "nan" else _cur_slot
                        edit_time  = ec2.text_input("来店時間", value=_cur_time, placeholder="例：19:30",
                                                    key=f"etime_{gid}")
                        edit_tbl   = ec3.text_input("テーブル番号", value=fmt_table(row.get("テーブル番号", "")), key=f"etbl_{gid}")
                        _cur_code = to_nationality_code(row["国籍"])
                        edit_nat   = ec4.selectbox("国籍", NATIONALITY_CODES,
                                        index=NATIONALITY_CODES.index(_cur_code),
                                        format_func=lambda c: nationality_display(c),
                                        key=f"enat_{gid}")
                        edit_ppl   = ec5.number_input("人数", min_value=1, max_value=20,
                                        value=int(row["人数"]), key=f"eppl_{gid}")
                        edit_route = ec6.selectbox("来店経路", VISIT_ROUTES,
                                        index=VISIT_ROUTES.index(row["来店経路"]) if row["来店経路"] in VISIT_ROUTES else 0,
                                        key=f"eroute_{gid}")

                        st.markdown("**注文明細**（数量を変更できます）")
                        edited_rows = []
                        orig_indices = gdf.index.tolist()
                        for i, orig_idx in enumerate(orig_indices):
                            r = gdf.loc[orig_idx]
                            mc1, mc2, mc3 = st.columns([4, 2, 1])
                            mc1.write(f"**{r['メニュー名']}**　¥{int(r['金額']) // int(r['数量']):,}/個")
                            new_q = mc2.number_input("数量", min_value=0, max_value=99,
                                        value=int(r["数量"]), key=f"eq_{gid}_{i}",
                                        label_visibility="collapsed")
                            delete_row = mc3.checkbox("削除", key=f"edel_{gid}_{i}")
                            if not delete_row and new_q > 0:
                                unit_price = int(r["金額"]) // int(r["数量"])
                                edited_rows.append({"メニュー名": r["メニュー名"], "数量": new_q, "金額": unit_price * new_q})

                        st.markdown("**メニューを追加する（プリセット）**")
                        all_menus   = list(ALL_MENUS.items())
                        _row_prices = flat_menus(row["日付"])
                        menu_labels = [f"{n}　¥{_row_prices[n]:,}" if n in _row_prices else f"{n}（2027年から）"
                                       for n, _ in all_menus]
                        add_sel = st.selectbox("追加メニュー", ["（追加しない）"] + menu_labels, key=f"eadd_{gid}")
                        add_qty = st.number_input("追加数量", min_value=1, max_value=99, value=1, key=f"eaddq_{gid}")

                        st.markdown("**手入力でメニューを追加する**")
                        hc1, hc2, hc3 = st.columns(3)
                        manual_add_name  = hc1.text_input("メニュー名", key=f"emanual_name_{gid}")
                        manual_add_price = hc2.number_input("単価（円）", min_value=0, max_value=1000000, value=0, step=10, key=f"emanual_price_{gid}")
                        manual_add_qty   = hc3.number_input("数量", min_value=1, max_value=99, value=1, key=f"emanual_qty_{gid}")

                        edit_reprice = st.checkbox("🔄 明細の単価を来店日の価格に直す（価格を間違えて保存した場合だけ）",
                                                   key=f"ereprice_{gid}")

                        st.markdown("**チラシ・常連**")
                        _cur_flyer = str(gdf["チラシ持参"].iloc[0]) if "チラシ持参" in gdf.columns and len(gdf) else ""
                        _cur_flyer = "" if _cur_flyer.lower() == "nan" else _cur_flyer
                        edit_flyer = st.checkbox("📄 チラシ持参", value=bool(_cur_flyer), key=f"eflyer_{gid}")
                        edit_reg = st.checkbox("⭐ 常連", value=(gid in _reg_gids), key=f"ereg_{gid}")

                        st.markdown("**仮登録・メモ**")
                        edit_prov = st.checkbox("🚩 仮登録のまま（直し終わったら外して保存 → 本登録になり集計に入ります）",
                                                value=is_prov, key=f"eprov_{gid}")
                        edit_memo = st.text_input("📝 メモ", value=memo_val, key=f"ememo_{gid}")

                        sc1, sc2 = st.columns(2)
                        submitted_save   = sc1.form_submit_button("💾 変更を保存", type="primary")
                        submitted_cancel = sc2.form_submit_button("❌ キャンセル")

                    if submitted_save:
                        if edit_reprice:
                            for _e in edited_rows:
                                _c = dx.code_of(_e["メニュー名"])
                                if _c:
                                    _e["金額"] = dx.price_of(_c, edit_date) * _e["数量"]
                        if add_sel != "（追加しない）":
                            sel_idx  = menu_labels.index(add_sel)
                            add_name = all_menus[sel_idx][0]
                            add_price = dx.price_of(dx.code_of(add_name), edit_date)
                            edited_rows.append({"メニュー名": add_name, "数量": add_qty, "金額": add_price * add_qty})
                        if manual_add_name.strip():
                            edited_rows.append({"メニュー名": manual_add_name.strip(), "数量": manual_add_qty, "金額": manual_add_price * manual_add_qty})
                        load_data.clear()  # 最新を読み直してから編集を反映する
                        full_df = load_data()
                        full_df = full_df[full_df["顧客グループID"] != gid]
                        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        # 来店時間：読めない入力のときは、変更前の値のままにする
                        _t_new = parse_visit_time(edit_time) if edit_time.strip() else ""
                        if edit_time.strip() and not _t_new:
                            _t_new = _cur_time
                        # 編集で行を作り直すため、画像名・割引フラグは元の行から引き継ぐ
                        keep_img  = str(gdf["画像名"].iloc[0]) if "画像名" in gdf.columns and len(gdf) else ""
                        if keep_img.lower() == "nan":
                            keep_img = ""
                        keep_disc = group_is_discounted(gdf)
                        new_rows = [{
                            "日付":           str(edit_date),
                            "テーブル番号":   edit_tbl,
                            "国籍":           edit_nat,
                            "人数":           edit_ppl,
                            "メニュー名":     r["メニュー名"],
                            "数量":           r["数量"],
                            "金額":           r["金額"],
                            "来店経路":       edit_route,
                            "顧客グループID": gid,
                            "登録日時":       now_str,
                            "画像名":         keep_img,
                            "割引10%":        keep_disc,
                            "仮登録":         edit_prov,
                            "メモ":           edit_memo,
                            "チラシ持参":     FLYER_MARK if edit_flyer else "",
                            "来店時間":       _t_new,
                            "時間帯":         time_to_slot(_t_new) if _t_new else _cur_slot,
                            "常連":           REGULAR_MARK if edit_reg else "",
                        } for r in edited_rows]
                        if "ホテル名" in gdf.columns and len(gdf):   # 廃止した列に値が残っている場合は、編集で消さない
                            _kh = str(gdf["ホテル名"].iloc[0])
                            _kh = "" if _kh.lower() == "nan" else _kh
                            for _r in new_rows:
                                _r["ホテル名"] = _kh
                        save_data(pd.concat([full_df, pd.DataFrame(new_rows)], ignore_index=True))
                        st.session_state.editing_group = None
                        st.success("✅ 保存しました")
                        st.rerun()

                    if submitted_cancel:
                        st.session_state.editing_group = None
                        st.rerun()

                else:
                    # 明細は定価のまま表示し、合計だけ割引を反映する
                    show_df = gdf[["メニュー名", "数量", "金額"]].copy()
                    show_df["金額"] = show_df["金額"].apply(lambda x: f"¥{x:,}")
                    st.dataframe(show_df.reset_index(drop=True), use_container_width=True)

                    total       = group_total(gdf)
                    gross_total = int(gdf["金額"].sum())
                    if group_is_discounted(gdf):
                        st.markdown(f"**合計: ¥{total:,}**　🏷️（10%オフ適用）")
                        st.caption(f"定価合計: ¥{gross_total:,}　｜　割引分: -¥{gross_total - total:,}")
                    else:
                        st.markdown(f"**合計: ¥{total:,}**")

                    tbl_disp = f"テーブル: {_tbl_val}　｜　" if _tbl_val else ""
                    st.caption(f"{tbl_disp}来店経路: {row['来店経路']}　｜　登録日時: {row['登録日時']}")

                    img_name = str(gdf["画像名"].iloc[0]) if "画像名" in gdf.columns and len(gdf) else ""
                    if img_name and img_name.lower() != "nan":
                        st.caption(f"📷 元画像: {img_name}")

                    _tm = str(gdf["来店時間"].iloc[0]) if "来店時間" in gdf.columns and len(gdf) else ""
                    _sl = str(gdf["時間帯"].iloc[0]) if "時間帯" in gdf.columns and len(gdf) else ""
                    _tm = "" if _tm.lower() == "nan" else _tm
                    _sl = "" if _sl.lower() == "nan" else _sl
                    if _tm:
                        st.caption(f"🕐 来店時間: {_tm}" + (f"（{_sl}）" if _sl else ""))
                    elif _sl:
                        st.caption(f"🕐 時間帯: {_sl}（正確な時刻は未記録）")
                    _fl = str(gdf["チラシ持参"].iloc[0]) if "チラシ持参" in gdf.columns and len(gdf) else ""
                    if _fl and _fl.lower() != "nan":
                        st.caption("📄 チラシ持参")
                    if gid in _reg_gids:
                        st.caption("⭐ 常連")

                    bc1, bc2 = st.columns(2)
                    if bc1.button("✏️ 編集", key=f"edit_group_{gid}"):
                        st.session_state.editing_group = gid
                        st.rerun()
                    if bc2.button("🗑 削除", key=f"del_group_{gid}"):
                        delete_group(gid)
                        st.success("削除しました")
                        st.rerun()

        # 一覧の下にも同じページ移動を置く
        if _n_groups > 0:
            _tab2_pager("bottom")

# タブ3：国籍別売上
with tab3:
    st.subheader("📊 国籍別売上集計")
    if df.empty:
        st.info("データがありません。")
    else:
        sales_df = calc_sales_by_nationality(df)
        if not sales_df.empty:
            c1, c2 = st.columns(2)
            with c1:
                fig = px.bar(
                    sales_df.sort_values("売上合計(円)", ascending=True),
                    x="売上合計(円)", y="国籍", orientation="h",
                    title="国籍別 売上合計（円）",
                    color="売上合計(円)", color_continuous_scale="Reds", text="売上合計(円)"
                )
                fig.update_traces(texttemplate="¥%{text:,}", textposition="outside")
                fig.update_layout(showlegend=False)
                st.plotly_chart(fig, use_container_width=True)
            with c2:
                fig2 = px.pie(sales_df, values="売上合計(円)", names="国籍", title="国籍別 売上シェア")
                st.plotly_chart(fig2, use_container_width=True)
            st.markdown("#### 詳細テーブル")
            s = sales_df.copy()
            s["売上合計(円)"] = s["売上合計(円)"].apply(lambda x: f"¥{x:,}")
            st.dataframe(s, use_container_width=True)

# タブ4：人気メニュー
with tab4:
    st.subheader("🏆 国籍別 人気メニューランキング")
    if df.empty:
        st.info("データがありません。")
    else:
        sel_nat = st.selectbox("🌍 国籍を選択", options=df["国籍"].unique().tolist())
        menu_df = calc_popular_menu_by_nationality(df, sel_nat)
        if menu_df.empty:
            st.info(f"{sel_nat} のデータがありません")
        else:
            c1, c2 = st.columns(2)
            with c1:
                fig = px.bar(
                    menu_df.head(10), x="メニュー名", y="注文数",
                    title=f"{sel_nat} の人気メニュー TOP10",
                    color="注文数", color_continuous_scale="Oranges"
                )
                fig.update_layout(showlegend=False)
                st.plotly_chart(fig, use_container_width=True)
            with c2:
                rank_df = menu_df.head(10).reset_index(drop=True)
                rank_df.index = rank_df.index + 1
                rank_df.index.name = "順位"
                rank_df["売上合計"] = rank_df["売上合計"].apply(lambda x: f"¥{x:,}")
                st.dataframe(rank_df, use_container_width=True)

# タブ5：平均客単価
with tab5:
    st.subheader("💰 国籍別 平均客単価（1人あたり）")
    if df.empty:
        st.info("データがありません。")
    else:
        avg_df = calc_avg_spend_per_person(df)
        if not avg_df.empty:
            overall_avg = avg_df["客単価(円/人)"].mean()
            st.metric("全国籍の平均客単価", f"¥{int(overall_avg):,} / 人")
            st.markdown("---")
            c1, c2 = st.columns(2)
            with c1:
                fig = px.bar(
                    avg_df, x="国籍", y="客単価(円/人)",
                    title="国籍別 平均客単価（円/人）",
                    color="客単価(円/人)", color_continuous_scale="Blues", text="客単価(円/人)"
                )
                fig.update_traces(texttemplate="¥%{text:,}", textposition="outside")
                fig.update_layout(showlegend=False)
                fig.add_hline(y=overall_avg, line_dash="dash", line_color="red",
                              annotation_text=f"全体平均: ¥{int(overall_avg):,}")
                st.plotly_chart(fig, use_container_width=True)
            with c2:
                d = avg_df.copy()
                d["客単価(円/人)"] = d["客単価(円/人)"].apply(lambda x: f"¥{x:,}")
                st.dataframe(d, use_container_width=True)

        # 常連・一般の比較（仮登録は除外、割引は反映）
        st.markdown("---")
        st.markdown("#### ⭐ 常連・一般の比較")
        _rdf = with_effective_amount(exclude_provisional(df))
        if _rdf.empty:
            st.info("集計できるデータがありません。")
        else:
            _rdf["区分"] = _rdf["常連"].apply(lambda v: "常連" if is_regular(v) else "一般（チェックなし）")
            _g = _rdf.groupby(["顧客グループID", "区分", "人数"]).agg(合計金額=("実効金額", "sum")).reset_index()
            _g["客単価"] = _g["合計金額"] / _g["人数"]
            _cmp = _g.groupby("区分").agg(
                グループ数=("顧客グループID", "nunique"),
                合計人数=("人数", "sum"),
                平均客単価=("客単価", "mean"),
            ).reset_index()
            _cmp["平均客単価"] = _cmp["平均客単価"].round(0).astype(int).apply(lambda x: f"¥{x:,} / 人")
            st.dataframe(_cmp, use_container_width=True, hide_index=True)
            st.caption("常連チェックを始める前の伝票はすべて「一般（チェックなし）」に入ります。")

# フッター
st.markdown("---")
st.caption("🎓 大学ゼミ研究用プロトタイプ ｜ データは yakiniku_orders.csv に保存されます")


# ============================================================
# タブ6：一括読み取り（AI優先・PC用）
# 手入力を極力使わず、複数の伝票をまとめて処理する
# ============================================================
def add_order_batch(*args, **kwargs):
    """一括読み取りタブ用：画面の来店時間（HH:MM）を、注文データの「来店時間」「時間帯」の列にも保存する。"""
    _t = st.session_state.get(f"btm_{st.session_state.get('batch_idx', 0)}", "")
    kwargs.setdefault("visit_time", _t)
    return add_order(*args, **kwargs)


with tab6:
    dx.render_batch_tab(
        st, pd, add_order_batch, ALL_MENUS, NATIONALITY_CODES,
        VISIT_ROUTES, ocr_receipt_with_gemini,
        uuid, date, time,
    )


# ============================================================
# タブ7：読み取り精度
# AIの出力と人の修正結果の差分から、精度を自動集計する
# ============================================================
with tab7:
    st.subheader("🎯 OCR読み取り精度")

    summary = dx.accuracy_summary()
    if summary is None:
        st.info("まだ記録がありません。伝票を読み取って登録すると集計されます。")
    else:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric(
            "品目単位精度",
            f"{summary['品目単位精度']:.1%}",
            delta=f"{(summary['品目単位精度'] - summary['旧方式の理論値']) * 100:+.1f}pt",
            help="旧方式（金額から逆引き）の理論値との差",
        )
        c2.metric("伝票単位精度", f"{summary['伝票単位精度']:.1%}")
        c3.metric("読み取り品目数", f"{summary['品目数']:,}")
        c4.metric("伝票枚数", f"{summary['伝票枚数']:,}")

        st.caption(
            f"旧方式（金額から品目を逆引き）の理論上の正答率は "
            f"**{summary['旧方式の理論値']:.1%}** です。"
            "同額の品目が多いため、原理的にそれ以上は上がりません。"
        )

        st.markdown("#### よく間違えるコード")
        conf = dx.confusion_table()
        if len(conf):
            st.dataframe(conf, use_container_width=True, hide_index=True)
            st.caption(
                "特定のペアに偏っていれば、その2つを見分ける指示を "
                "dx_addon.py のプロンプトに追加できます。"
            )
        else:
            st.success("修正が発生していません。")

        st.markdown("#### 所要時間")
        _log = dx.load_accuracy_log()
        _sec = pd.to_numeric(_log["所要秒数"], errors="coerce").dropna()
        if len(_sec):
            st.metric("1枚あたり平均", f"{_sec.mean():.1f} 秒")
            st.caption("⚠️ 30秒を超えると、店舗での運用は現実的ではありません。")

        st.markdown("#### 金額で判別できない品目")
        st.caption("コード体系を導入した理由。旧方式ではこれらを区別できませんでした。")
        _rows = [
            {"価格": f"¥{p:,}", "品数": len(cs), "コード": " ".join(cs)}
            for p, cs in sorted(dx.same_price_groups().items(), reverse=True)
        ]
        st.dataframe(pd.DataFrame(_rows), use_container_width=True, hide_index=True)

        with open(dx.ACCURACY_LOG, "rb") as _f:
            st.download_button(
                "精度ログCSVをダウンロード", _f,
                file_name="ocr_accuracy_log.csv", mime="text/csv",
            )

    # ------------------------------------------------------------
    # 来店時間の分析（7月以降の伝票のみ。1〜6月には時間の記載が無い）
    # 教員コメント「曜日や時間帯への言及が不足」への回答データ
    # ------------------------------------------------------------
    st.markdown("---")
    st.markdown("#### 🕐 来店時間帯の分析")
    _vt = dx.load_visit_times()
    if _vt.empty:
        st.info("来店時間の記録がまだありません。（1〜6月の伝票には時間の記載がありません）")
    else:
        _order = ["〜14時台", "15-16時台", "17-18時台", "19-20時台", "21時以降"]
        _cnt = _vt["時間帯"].value_counts().reindex(_order).fillna(0).astype(int)
        st.bar_chart(_cnt)

        st.markdown("##### 時間帯 × 国籍区分")
        _pivot = pd.crosstab(_vt["時間帯"], _vt["国籍区分"]).reindex(_order).fillna(0).astype(int)
        st.dataframe(_pivot, use_container_width=True)

        st.markdown("##### 曜日 × 時間帯")
        _wd = ["月", "火", "水", "木", "金", "土", "日"]
        _pivot2 = pd.crosstab(_vt["曜日"], _vt["時間帯"])
        _pivot2 = _pivot2.reindex(index=[d for d in _wd if d in _pivot2.index])
        _pivot2 = _pivot2.reindex(columns=[c for c in _order if c in _pivot2.columns])
        st.dataframe(_pivot2, use_container_width=True)
