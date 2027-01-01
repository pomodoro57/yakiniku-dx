# -*- coding: utf-8 -*-
"""
道頓堀 焼肉 新恵 DXツール 追加モジュール

app.py と同じフォルダに置いてください。

機能：
  1. メニューコード表（中間報告No.04 成果物A に対応）
  2. コードを使ったOCRプロンプト（既存の名前ベースを置き換え）
  3. 精度ログ（AI出力 vs 修正後 を自動記録）
  4. 国籍6区分マッピング（成果物B に対応）
"""

import csv
import json
import os
import re
from datetime import date, datetime
from pathlib import Path

# ============================================================
# 1. メニューコード表
#    ※ I（アイ）・O（オー）・Q（キュー）は使用しない
#       1・0・数字との誤読を防ぐため
# ============================================================

MENU_CODES = {
    # 熟成牛肉
    "A1": ("特選ロース", 3720), "A2": ("上ロース", 2520),
    "A3": ("特選カルビ", 2380), "A4": ("上カルビ", 1580),
    "A5": ("特選ハラミ", 2380), "A6": ("上ハラミ", 1580),
    "A7": ("特選フィレ", 3380),
    # ホルモン
    "E1": ("タン", 3000), "E2": ("うす切りタン", 1200),
    "E3": ("ツラミ", 880), "E4": ("ミノ", 680),
    "E5": ("センマイ", 680), "E6": ("アカセンマイ", 680),
    "E7": ("シマチョウ", 680), "E8": ("ショウチョウ", 680),
    "E9": ("レバー", 680),
    # その他の肉（追加）
    "B1": ("豚ロース", 1500),
    "B2": ("豚カルビ", 1500),
    "B3": ("豚トロ", 1500),
    # セット
    "S1": ("神戸ビーフセット", 21000),
    "S2": ("神戸ビーフセット スペシャル", 41000),
    "S3": ("特選三種", 9000),
    "S4": ("上物三種", 6000),
    # 野菜・ナムル
    "G1": ("チシャ菜", 380), "G2": ("キャベツ", 380),
    "G3": ("サラダ", 600), "G4": ("ナムル盛合せ", 600),
    "G5": ("モヤシナムル", 380), "G6": ("焼野菜", 600),
    "G7": ("ネギ", 100),
    "G8": ("ししとう", 400), "G9": ("玉ねぎ", 600),
    # キムチ
    "F1": ("キムチ盛合せ", 700), "F2": ("白菜キムチ", 500),
    "F3": ("大根キムチ", 500), "F4": ("胡瓜キムチ", 500),
    # トッピング（追加）
    "D1": ("玉子", 100),
    # ライス・スープ
    "H1": ("ライス", 380), "H2": ("ビビンバ", 800),
    "H3": ("石焼ビビンバ", 950), "H4": ("クッパ", 700),
    "H5": ("ワカメスープ", 500), "H6": ("玉子スープ", 500),
    "H7": ("冷麺", 800),
    "H8": ("ライス大", 480), "H9": ("ライス小", 280),
    "H10": ("冷麺小", 600),
    # ビール
    "J1": ("生ビール 380ml", 600),
    "J2": ("生ビール 大", 950),  # ※来店日で800/950が切り替わる
    "J3": ("生ビール 小", 500),
    # サワー・チューハイ
    "K1": ("レモンサワー", 550), "K2": ("ライムサワー", 550),
    "K3": ("ピーチサワー", 550), "K4": ("グレープフルーツサワー", 550),
    "K5": ("カルピスサワー", 550),
    "K6": ("プレーンサワー", 500),  # 10月以降の統一価格
    # ハイボール
    "M1": ("ブラックニッカクリア", 600), "M2": ("ジャックダニエル", 700),
    "M3": ("山崎ハイボール", 1400), "M4": ("白州ハイボール", 1400),
    "M5": ("知多ハイボール", 1000),
    "M6": ("ハイボール大", 1000),
    # ワイン
    "P1": ("グラス(赤)", 800), "P2": ("カベルネ(赤)ハーフボトル", 2200),
    # 梅酒
    "T1": ("梅酒(ロック/ソーダ/水割)", 600),
    # 焼酎・マッコリ
    "L1": ("二階堂(麦)", 600), "L2": ("佐藤(麦)", 900),
    "L3": ("黒霧島(芋)", 600), "L4": ("ジンロマッコリ 375ml", 1000),
    # 日本酒
    "N1": ("白鶴 一合 180ml", 600), "N2": ("白鶴 二合 360ml", 800),
    "N3": ("冷酒 300ml", 900), "N4": ("長兵衛 大吟醸 120ml", 1300),
    # ソフトドリンク
    "R1": ("ウーロン茶", 400), "R2": ("オレンジジュース", 400),
    "R3": ("カルピス", 400), "R4": ("コーラ", 400),
    "R5": ("ジンジャーエール", 400), "R6": ("緑茶", 400),
}

# ------------------------------------------------------------
# 価格改定：来店日が 2027-01-01 以降は新価格
# 上の MENU_CODES の価格は 2026年12月31日までのもの（過去の伝票用）
# ------------------------------------------------------------
PRICE_CHANGE_DATE = date(2027, 1, 1)

# 2027年から追加されたコード（2026年の価格はない）
NEW_2027_CODES = {"S6", "G10", "G11", "G12"}
MENU_CODES.update({
    "S6": ("特上三種", 7900), "G10": ("センマイナムル", 500),
    "G11": ("大根ナムル", 500), "G12": ("胡瓜ナムル", 500),
})

# 2027年に価格が変わる品だけ（ここにない品は据え置き）
PRICES_2027 = {
    "A1": 3900, "A2": 2700, "A3": 2700, "A4": 1700, "A5": 2700, "A6": 1700, "A7": 4500,
    "E1": 3400, "E2": 1700, "E3": 1500,
    "E4": 800, "E5": 800, "E6": 800, "E7": 800, "E8": 800, "E9": 800,
    "S1": 23000, "S2": 44000, "S3": 9900, "S4": 6700,
    "G1": 500, "G2": 500, "G3": 800, "G4": 800, "G5": 500, "G6": 800,
    "F1": 900, "F2": 600, "F3": 600, "F4": 600,
    "H2": 1000, "H3": 1300, "H4": 900, "H5": 600, "H6": 600, "H7": 1000, "H8": 500,
}


def to_date(value):
    """date または "YYYY-MM-DD" を date にする。読めなければ今日。"""
    if isinstance(value, date):
        return value
    try:
        return datetime.strptime(str(value)[:10], "%Y-%m-%d").date()
    except ValueError:
        return date.today()


def resolve_visit_date(text, today=None):
    """伝票の日付を date にする。年がない（MM-DD）ときは、未来にならない直近の年。読めなければ None。"""
    today = today or date.today()
    parts = str(text or "").replace("/", "-").split("-")
    try:
        if len(parts) == 3:
            d = date(int(parts[0]), int(parts[1]), int(parts[2]))
            return d if d <= today else d.replace(year=d.year - 1)
        if len(parts) == 2:
            d = date(today.year, int(parts[0]), int(parts[1]))
            return d if d <= today else d.replace(year=d.year - 1)
    except ValueError:
        pass
    return None


def is_sold(code, visit_date):
    return code in MENU_CODES and (
        code not in NEW_2027_CODES or to_date(visit_date) >= PRICE_CHANGE_DATE)


# 品名 → コード（既存の ALL_MENUS と繋ぐため）
NAME_TO_CODE = {name: code for code, (name, _) in MENU_CODES.items()}


def code_of(name):
    return NAME_TO_CODE.get(name, "")


def name_of(code):
    item = MENU_CODES.get(code)
    return item[0] if item else ""


def price_of(code, visit_date=None):
    """来店日の時点の単価。来店日を省くと今日の価格。"""
    item = MENU_CODES.get(code)
    if not item:
        return None
    d = to_date(visit_date)
    if d >= PRICE_CHANGE_DATE:
        return PRICES_2027.get(code, item[1])
    if code == "J2" and d <= date(2026, 6, 1):   # 生ビール大は6/1まで800円
        return 800
    return item[1]


def same_price_groups():
    """同額の品目グループ。金額での自動検証が効かない組み合わせ。"""
    g = {}
    for code, (_, price) in MENU_CODES.items():
        if code not in NEW_2027_CODES:
            g.setdefault(price, []).append(code)
    return {p: cs for p, cs in g.items() if len(cs) > 1}


def theoretical_old_accuracy():
    """
    旧方式（金額から品目を逆引き）の理論上の正答率。
    同額グループ内でランダムに1つ選んだ場合の期待値。
    12月の発表で「Before値」として使える。
    """
    g = {}
    for code, (_, price) in MENU_CODES.items():
        if code not in NEW_2027_CODES:
            g.setdefault(price, []).append(code)
    expected = sum(1 / len(cs) for cs in g.values() for _ in cs)
    return expected / sum(len(cs) for cs in g.values())


# ============================================================
# 2. 国籍6区分（中間報告No.04 成果物B）
#    細分化すると1区分あたりの母数が小さくなり、
#    月次比較の統計的な意味が失われるため統合する
# ============================================================

NATIONALITY_GROUPS = {
    "J": ("日本", ["日本"]),
    "C": ("中国系", ["中国", "台湾", "香港", "マカオ"]),
    "K": ("韓国", ["韓国"]),
    "A": ("他アジア", ["タイ", "シンガポール", "ベトナム", "フィリピン",
                       "インドネシア", "マレーシア", "インド"]),
    "W": ("欧米", ["アメリカ", "カナダ", "イギリス", "フランス", "ドイツ",
                   "オーストラリア", "ニュージーランド", "スイス", "イタリア",
                   "スペイン", "オランダ"]),
    "O": ("その他・不明", ["その他", "不明", ""]),
}

_COUNTRY_TO_GROUP = {
    country: code
    for code, (_, countries) in NATIONALITY_GROUPS.items()
    for country in countries
}


def group_code(country_name):
    """個別の国名を6区分コードに変換する。未知の国は O。"""
    return _COUNTRY_TO_GROUP.get(country_name, "O")


def group_label(country_name):
    return NATIONALITY_GROUPS[group_code(country_name)][0]


# ============================================================
# 3. コードを使ったOCRプロンプト
#    既存の ocr_receipt_with_gemini を置き換える
# ============================================================

def build_code_table_text():
    lines = []
    for code, (name, _) in MENU_CODES.items():
        old = ("なし" if code in NEW_2027_CODES
               else f"¥{price_of(code, '2026-12-31'):,}")
        lines.append(f"{code}: {name} / 2026年まで {old} / 2027年から ¥{price_of(code, PRICE_CHANGE_DATE):,}")
    return "\n".join(lines)


OCR_PROMPT_TEMPLATE = """あなたは焼肉店「新恵」の手書き伝票を読み取る専用AIです。

伝票には、ホールスタッフが以下を手書きしています。
  ・来店日と来店時間
  ・テーブル番号
  ・人数
  ・国籍コード（1文字）
  ・料理名の横のメニューコード

# メニューコード表（これ以外のコードは存在しません）
{code_table}

# 国籍コード表（これ以外のコードは存在しません）
{nat_table}

# 価格の選び方
価格は来店日で決まります。来店日が2027年1月1日以降なら「2027年から」、それより前なら「2026年まで」の価格で照合してください。
伝票に日付がない場合は、来店日を {default_date} として扱ってください（出力の visit_date は null）。

# 読み取りの絶対ルール
1. メニューコードは「アルファベット1文字 + 数字1〜2文字」の形式です（例：A1、H9、H10）。
   2桁のコードは H10（冷麺小）だけです。H1（ライス）と H10 を取り違えないでください。
2. **I（アイ）・O（オー）・Q（キュー）はメニューコードに使用されていません。**
   これらに見える文字は、数字の 1 や 0、または別の文字の誤認です。
   - 「I」に見えたら → 数字の「1」の可能性を最優先で検討
   - 「O」に見えたら → 数字の「0」の可能性を最優先で検討
   ※ ただし国籍コードの「O（その他・不明）」だけは例外で、実在します。
     国籍欄の O は数字の 0 ではありません。
3. 上の表に存在しないコードは出力しないでください。
   読めない場合は "?" にしてください。**推測で存在しないコードを作らないこと。**
4. 金額が読み取れる場合は、コード表の価格と照合してください。
   食い違う場合は、金額のほうを信じてコードを再検討してください。
5. 【数量の読み取り｜最重要】数量は「正の字」（画数で数える方式）で書かれています。
   線の本数（画数）を数えて数量としてください。
   - 横棒1本「一」= 1
   - 2画 = 2、3画 = 3、4画 = 4
   - 「正」の字（5画）= 5。以降、正の字1つごとに +5（正一 = 6、正正 = 10）
   数量が何も書かれていない行は 1 としてください。
5b. 【数量の検算｜必須】正の字は画数を数えるため誤りやすい表記です。
   各行に金額が書かれている場合は、必ず次で検算してください。
   　数量 ≒ その行の金額 ÷ コード表のその品の単価
   画数から数えた数量と、金額から計算した数量が食い違う場合は、
   **金額から計算した数量を優先**し、confidence を "low" にしてください。
   （例：生ビール380ml=単価600円。金額が2400円なら 2400÷600=4 → 数量4）
5c. 数量に少しでも迷いがある行は、confidence を "low" にしてください。
   数量は人間が最終確認します。自信のない数量を high にしないこと。
6. コードが書かれておらず料理名だけの場合は、料理名から該当コードを判断してください。
7. 来店時間は 24時間表記の "HH:MM" で出力してください（例: 19:30）。
   「7時半」のような表記でも、営業時間から判断して 19:30 としてください。
8. 読み取れない項目は null にしてください。空文字ではなく null です。

# 出力形式（このJSONのみ。説明文や```は不要）
{{
  "visit_date": "07-15",
  "visit_time": "19:30",
  "table_num": "3",
  "num_people": 2,
  "nationality_code": "W",
  "items": [
    {{"code": "A1", "quantity": 1, "amount": 3720, "confidence": "high", "note": ""}},
    {{"code": "H1", "quantity": 2, "amount": 760, "confidence": "high", "note": ""}}
  ],
  "total": 4480,
  "header_confidence": "high"
}}

- confidence / header_confidence: "high" | "medium" | "low"
  自信がない箇所は必ず "low" にしてください。人間が確認します。
  **自信がないのに high と書くことが、このシステムで最も避けたい失敗です。**
- note: 迷った理由を短く記述（例: "A1かA4か不明瞭"）
- amount: 読み取れない場合は null
- visit_date: 年が伝票に書かれていない場合は、年を推測せず必ず "MM-DD" にしてください
"""


def build_nationality_table_text():
    return "\n".join(
        f"{code}: {label}" for code, (label, _) in NATIONALITY_GROUPS.items()
    )


def build_ocr_prompt(default_date=None):
    return OCR_PROMPT_TEMPLATE.format(
        default_date=to_date(default_date).isoformat(),
        code_table=build_code_table_text(),
        nat_table=build_nationality_table_text(),
    )


def parse_ocr_response(raw_text):
    """
    ```json フェンスを除去してパースする。
    新形式（辞書）でも旧形式（配列）でも受け取れるようにし、
    常に辞書で返す。
    """
    raw = raw_text.strip()
    m = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", raw)
    if m:
        raw = m.group(1)
    else:
        m = re.search(r"(\{[\s\S]*\}|\[[\s\S]*\])", raw)
        if m:
            raw = m.group(1)
    data = json.loads(raw)

    if isinstance(data, list):          # 旧形式（明細だけ）
        return {"items": data}
    data.setdefault("items", [])
    return data


def validate_ocr(result, visit_date=None):
    """
    読み取り結果を検証し、警告文のリストを返す。
    result は辞書（新形式）でも配列（明細のみ）でも受け取れる。
    """
    warnings = []
    if visit_date is None and isinstance(result, dict):
        visit_date = resolve_visit_date(result.get("visit_date"))
    visit_date = to_date(visit_date)
    if isinstance(result, dict):
        items = result.get("items", [])
        # ヘッダー項目の検証
        if not result.get("visit_time"):
            warnings.append("来店時間が読み取れていません")
        if not result.get("num_people"):
            warnings.append("人数が読み取れていません")
        nat = result.get("nationality_code")
        if not nat:
            warnings.append("国籍コードが読み取れていません")
        elif nat not in NATIONALITY_GROUPS:
            warnings.append(f"国籍コード「{nat}」は表に存在しません")
        if result.get("header_confidence") == "low":
            warnings.append("来店情報（日時・人数・国籍）のAI確信度が低い")
    else:
        items = result

    for i, item in enumerate(items, start=1):
        code = item.get("code", "")
        qty = item.get("quantity") or 1
        amount = item.get("amount")

        if code in ("?", "", None):
            warnings.append(f"{i}行目: コードが読み取れていません")
            continue
        if code not in MENU_CODES:
            warnings.append(f"{i}行目: 「{code}」はコード表に存在しません")
            continue

        if not is_sold(code, visit_date):
            warnings.append(f"{i}行目: {code}（{name_of(code)}）は2027年からのメニューです。来店日を確認してください")
        expected = price_of(code, visit_date) * qty
        if amount is not None and amount != expected:
            warnings.append(
                f"{i}行目: {code}（{name_of(code)}）× {qty} は ¥{expected:,} のはずですが "
                f"¥{amount:,} と読まれています"
            )
        if item.get("confidence") == "low":
            note = item.get("note", "")
            warnings.append(
                f"{i}行目: {code} はAIの確信度が低い{f'（{note}）' if note else ''}"
            )

    # 合計金額の照合
    if isinstance(result, dict) and result.get("total"):
        calc = sum(
            (price_of(it.get("code", ""), visit_date) or 0) * (it.get("quantity") or 1)
            for it in items if it.get("code") in MENU_CODES
        )
        if calc and calc != result["total"]:
            warnings.append(
                f"合計が合いません：明細の積み上げ ¥{calc:,} / 伝票の合計 ¥{result['total']:,}"
            )

    return warnings


# ============================================================
# 4. 精度ログ
#    【最重要】AIの出力と、人が修正した結果を「両方」残す。
#    その差分が読み取り精度そのものであり、
#    12月のBefore/After比較の根拠になる。
#    1〜6月の旧システムは正解データを残していなかったため
#    精度が測れなかった。同じ失敗を繰り返さないこと。
# ============================================================

ACCURACY_LOG = Path(__file__).parent / "ocr_accuracy_log.csv"

LOG_COLUMNS = [
    "記録日時", "顧客グループID", "画像名",
    "AI_コード", "AI_品名", "AI_数量", "AI確信度",
    "修正後_コード", "修正後_品名", "修正後_数量",
    "修正あり", "修正種別", "所要秒数",
]


def log_reading(group_id, image_name, ai_items, final_items, elapsed_sec=None):
    """
    ai_items   : AIが返した [{"code","quantity","confidence",...}, ...]
    final_items: 人が確定した [{"menu_name","quantity"}, ...]（既存カート形式）

    行数が違う場合（AIが読み落とした／余計に読んだ）も記録する。
    """
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = []

    ai_norm = [
        {
            "code": it.get("code", ""),
            "name": name_of(it.get("code", "")),
            "qty": it.get("quantity") or 1,
            "conf": it.get("confidence", ""),
        }
        for it in (ai_items or [])
    ]
    fin_norm = [
        {
            "code": code_of(it.get("menu_name", "")),
            "name": it.get("menu_name", ""),
            "qty": it.get("quantity") or 1,
        }
        for it in (final_items or [])
    ]

    n = max(len(ai_norm), len(fin_norm))
    for i in range(n):
        a = ai_norm[i] if i < len(ai_norm) else {"code": "", "name": "", "qty": "", "conf": ""}
        f = fin_norm[i] if i < len(fin_norm) else {"code": "", "name": "", "qty": ""}

        if not a["code"] and f["code"]:
            kind = "AIが読み落とし"
            changed = True
        elif a["code"] and not f["code"]:
            kind = "AIが余計に読んだ"
            changed = True
        elif a["code"] != f["code"]:
            kind = "品目の誤り"
            changed = True
        elif a["qty"] != f["qty"]:
            kind = "数量の誤り"
            changed = True
        else:
            kind = ""
            changed = False

        rows.append({
            "記録日時": ts,
            "顧客グループID": group_id,
            "画像名": image_name,
            "AI_コード": a["code"], "AI_品名": a["name"],
            "AI_数量": a["qty"], "AI確信度": a["conf"],
            "修正後_コード": f["code"], "修正後_品名": f["name"],
            "修正後_数量": f["qty"],
            "修正あり": changed,
            "修正種別": kind,
            "所要秒数": round(elapsed_sec, 1) if elapsed_sec else "",
        })

    if not rows:
        return

    write_header = not ACCURACY_LOG.exists()
    with ACCURACY_LOG.open("a", newline="", encoding="utf-8-sig") as fp:
        w = csv.DictWriter(fp, fieldnames=LOG_COLUMNS)
        if write_header:
            w.writeheader()
        w.writerows(rows)


# ------------------------------------------------------------
# 来店時間ログ
#   既存の yakiniku_orders.csv の列構成を壊さないため別ファイルに持つ。
#   1〜6月の伝票には時間が書かれていないため、
#   時間帯分析は7月以降のデータでのみ可能。
#   教員コメント3️⃣「曜日や時間帯への言及が不足」への回答データになる。
# ------------------------------------------------------------

VISIT_TIME_LOG = Path(__file__).parent / "visit_times.csv"

VISIT_TIME_COLUMNS = [
    "顧客グループID", "来店日", "来店時間", "時間帯",
    "テーブル番号", "国籍", "国籍区分", "人数", "曜日",
]

WEEKDAY_JP = ["月", "火", "水", "木", "金", "土", "日"]


def time_slot(hhmm):
    """来店時間を時間帯に丸める。"""
    try:
        hour = int(str(hhmm).split(":")[0])
    except (ValueError, IndexError):
        return ""
    if hour < 15:
        return "〜14時台"
    if hour < 17:
        return "15-16時台"
    if hour < 19:
        return "17-18時台"
    if hour < 21:
        return "19-20時台"
    return "21時以降"


def log_visit_time(group_id, visit_date, visit_time, table_num,
                   nationality, num_people):
    row = {
        "顧客グループID": group_id,
        "来店日": str(visit_date),
        "来店時間": visit_time,
        "時間帯": time_slot(visit_time),
        "テーブル番号": table_num,
        "国籍": nationality,
        "国籍区分": group_label(nationality),
        "人数": num_people,
        "曜日": WEEKDAY_JP[visit_date.weekday()] if hasattr(visit_date, "weekday") else "",
    }
    write_header = not VISIT_TIME_LOG.exists()
    with VISIT_TIME_LOG.open("a", newline="", encoding="utf-8-sig") as fp:
        w = csv.DictWriter(fp, fieldnames=VISIT_TIME_COLUMNS)
        if write_header:
            w.writeheader()
        w.writerow(row)


def load_visit_times():
    import pandas as pd
    if not VISIT_TIME_LOG.exists():
        return pd.DataFrame(columns=VISIT_TIME_COLUMNS)
    return pd.read_csv(VISIT_TIME_LOG, encoding="utf-8-sig")


def load_accuracy_log():
    import pandas as pd
    if not ACCURACY_LOG.exists():
        return pd.DataFrame(columns=LOG_COLUMNS)
    return pd.read_csv(ACCURACY_LOG, encoding="utf-8-sig")


def accuracy_summary():
    """
    品目単位精度 = 修正されなかった品目数 ÷ 全品目数
    ※ 伝票単位は1品ミスで0%になり改善が見えにくいため副指標
    """
    df = load_accuracy_log()
    if df.empty:
        return None

    total = len(df)
    correct = int((~df["修正あり"].astype(bool)).sum())

    by_receipt = df.groupby("画像名")["修正あり"].apply(lambda s: not s.astype(bool).any())

    return {
        "品目数": total,
        "正答数": correct,
        "品目単位精度": correct / total if total else 0,
        "伝票枚数": int(df["画像名"].nunique()),
        "伝票単位精度": float(by_receipt.mean()) if len(by_receipt) else 0,
        "旧方式の理論値": theoretical_old_accuracy(),
    }


def confusion_table(top_n=15):
    """よく間違えるコードの組み合わせ。プロンプト改善の材料になる。"""
    df = load_accuracy_log()
    if df.empty:
        return df
    miss = df[df["修正あり"].astype(bool)]
    if miss.empty:
        return miss
    return (
        miss.groupby(["AI_コード", "修正後_コード", "修正種別"])
        .size().reset_index(name="件数")
        .sort_values("件数", ascending=False)
        .head(top_n)
    )


# ============================================================
# 5. 一括読み取りモード（PC用・過去分の入力向け）
#    手入力を極力使わず、AI読み取り → その場で修正 → 次へ
#    という流れで大量の伝票を処理する。
# ============================================================

# 仮登録で有効な明細が1つも無いときに入れる目印の行（行が0だとグループ自体が保存されないため）。
# 数量1・金額0。tab2の編集でこの行を削除し、正しいメニューを追加して本登録にする。
PROVISIONAL_PLACEHOLDER_ITEM = ("（読取不可・要修正）", 1, 0)


def render_batch_tab(st, pd, add_order, all_menus, nationalities,
                     visit_routes, ocr_func, uuid_mod, date_mod, time_mod):
    """
    app.py 側から以下のように呼び出す：

        dx.render_batch_tab(st, pd, add_order, ALL_MENUS, NATIONALITIES,
                            VISIT_ROUTES, ocr_receipt_with_gemini,
                            uuid, date, time)
    """
    st.subheader("📦 一括読み取り（AI優先）")
    st.caption(
        "複数の伝票画像をまとめてアップロードし、1枚ずつAIに読ませて登録します。"
        "手入力は誤りの修正だけに使います。"
    )

    api_key = st.text_input(
        "Gemini API Key", type="password", key="batch_api_key",
        placeholder="AIza...",
    )

    files = st.file_uploader(
        "伝票画像（複数選択できます）",
        type=["jpg", "jpeg", "png"],
        accept_multiple_files=True,
        key="batch_files",
    )

    if not files or not api_key:
        st.info("APIキーを入力し、伝票画像を選んでください。")
        return

    # --- キューの初期化 ---
    names = [f.name for f in files]
    if st.session_state.get("batch_names") != names:
        st.session_state.batch_names = names
        st.session_state.batch_idx = 0
        st.session_state.batch_ocr = {}
        st.session_state.batch_done = []

    idx = st.session_state.batch_idx
    total = len(files)

    if idx >= total:
        done = st.session_state.batch_done
        n_prov = sum(1 for _, kind in done if kind == "仮登録")
        n_reg = len(done) - n_prov
        st.success(f"✅ 処理が完了しました（本登録 {n_reg}枚・仮登録 {n_prov}枚）。")
        if n_prov:
            st.info("🚩 仮登録したものは「顧客グループ管理」で確認・修正できます：\n\n"
                    + "\n".join(f"- {name}" for name, kind in done if kind == "仮登録"))
        if st.button("最初からやり直す"):
            st.session_state.batch_idx = 0
            st.session_state.batch_ocr = {}
            st.session_state.batch_done = []
            st.rerun()
        return

    st.progress((idx) / total, text=f"{idx} / {total} 枚")

    current = files[idx]
    col_img, col_edit = st.columns([1, 2])

    with col_img:
        st.image(current, caption=current.name, use_container_width=True)

    # --- OCR（未実行なら自動で走らせる） ---
    if current.name not in st.session_state.batch_ocr:
        with st.spinner("AI読み取り中..."):
            t0 = time_mod.time()
            try:
                raw = ocr_func(current.getvalue(), api_key)
            except Exception as e:
                st.error(f"読み取り失敗: {e}")
                memo_text = st.text_input(
                    "メモ（任意・仮登録時に記録）", key=f"memo_{idx}",
                    placeholder="例：画像が不鮮明／読み取りエラー など")
                if st.button("🚩 仮登録（後で直す）", key=f"prov_fail_{idx}"):
                    # コードが読めていないので明細は目印の1行だけ。
                    # 来店情報は前の伝票の値を仮に入れておき、後でtab2で直す。
                    add_order(
                        st.session_state.get("batch_last_date", date_mod.today()),
                        "", "O",
                        st.session_state.get("batch_last_people", 2),
                        [PROVISIONAL_PLACEHOLDER_ITEM],
                        st.session_state.get("batch_last_route", visit_routes[0]),
                        str(uuid_mod.uuid4())[:8],
                        image_name=os.path.splitext(current.name)[0],
                        provisional=True,
                        memo=memo_text or f"読み取り失敗: {e}",
                    )
                    st.session_state.batch_done.append((current.name, "仮登録"))
                    st.session_state.batch_idx += 1
                    st.rerun()
                return
            st.session_state.batch_ocr[current.name] = {
                "raw": raw,
                "elapsed": time_mod.time() - t0,
            }

    cache = st.session_state.batch_ocr[current.name]
    result = cache["raw"]
    raw_items = result.get("items", []) if isinstance(result, dict) else result
    header = result if isinstance(result, dict) else {}
    elapsed = cache["elapsed"]

    with col_edit:
        date_default = (resolve_visit_date(header.get("visit_date"))
                        or st.session_state.get("batch_last_date", date_mod.today()))
        visit_date = st.date_input("来店日（価格はこの日付で決まります）",
                                   value=date_default, key=f"bd_{idx}")
        warnings = validate_ocr(result, visit_date)
        if warnings:
            for w in warnings:
                st.warning(w)
        else:
            st.success(f"警告なし（{elapsed:.1f}秒）")

        # --- 明細の編集（コードはプルダウン。存在しないコードを入力できない） ---
        rows = []
        for it in raw_items:
            code = it.get("code", "")
            rows.append({
                "コード": code if code in MENU_CODES else "",
                "品名": name_of(code),
                "数量": int(it.get("quantity", 1) or 1),
                "確信度": it.get("confidence", ""),
            })
        if not rows:
            rows = [{"コード": "", "品名": "", "数量": 1, "確信度": ""}]

        edited = st.data_editor(
            pd.DataFrame(rows),
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            key=f"batch_editor_{idx}",
            column_config={
                "コード": st.column_config.SelectboxColumn(
                    "コード", options=[""] + sorted(MENU_CODES.keys()), width="small"),
                "品名": st.column_config.TextColumn("品名", disabled=True),
                "数量": st.column_config.NumberColumn("数量", min_value=1, step=1, width="small"),
                "確信度": st.column_config.TextColumn("AI確信度", disabled=True, width="small"),
            },
        )

        valid = edited[edited["コード"].isin(MENU_CODES.keys())].copy()
        if len(valid):
            valid["小計"] = valid.apply(
                lambda r: price_of(r["コード"], visit_date) * int(r["数量"]), axis=1)
            st.metric("合計", f"¥{int(valid['小計'].sum()):,}")

    st.markdown("---")

    # --- 来店情報（AIが読んだ値を初期値にする。読めなければ前の伝票を引き継ぐ） ---
    st.markdown("##### 来店情報（AIが読み取った値です。違っていれば直してください）")

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.markdown(f"来店日  \n**{visit_date}**")
    visit_time = c2.text_input(
        "来店時間", value=header.get("visit_time") or "", key=f"btm_{idx}",
        placeholder="19:30")
    table_num = c3.text_input(
        "テーブル番号", value=str(header.get("table_num") or ""), key=f"bt_{idx}")

    # 国籍：6区分コード（J/C/K/A/W/O）で選択・保存する。
    # app.py から渡される nationalities が6区分コードのリストの場合はそれを使い、
    # 旧14ヶ国名リストが渡された場合でも動くよう後方互換をとる。
    _nat_codes = list(NATIONALITY_GROUPS.keys())  # ["J","C","K","A","W","O"]
    if all(n in NATIONALITY_GROUPS for n in nationalities):
        # app.py が6区分コードのリストを渡してきた（想定どおり）
        _nat_options = list(nationalities)
    else:
        # 旧国名リストが渡された場合のフォールバック
        _nat_options = _nat_codes

    # AIが読んだ6区分コードをそのまま初期選択にする
    ai_nat_code = header.get("nationality_code")
    nat_index = 0
    if ai_nat_code in _nat_options:
        nat_index = _nat_options.index(ai_nat_code)

    nationality = c4.selectbox(
        "国籍", _nat_options, index=nat_index, key=f"bn_{idx}",
        format_func=lambda c: f"{c} {NATIONALITY_GROUPS[c][0]}"
            if c in NATIONALITY_GROUPS else str(c),
        help=f"AIの読み取り: {ai_nat_code or '不明'}")

    people_default = header.get("num_people") or st.session_state.get("batch_last_people", 2)
    num_people = c5.number_input(
        "人数", min_value=1, max_value=20, value=int(people_default), key=f"bp_{idx}")

    visit_route = st.selectbox(
        "来店経路（伝票には書かれていないため手動）", visit_routes,
        index=visit_routes.index(st.session_state.get("batch_last_route", visit_routes[0]))
        if st.session_state.get("batch_last_route") in visit_routes else 0,
        key=f"br_{idx}")

    discount_10 = st.checkbox("🏷️ 10%オフ伝票", key=f"disc_{idx}",
                              help="伝票に「10%off」と書かれている場合にチェック")

    memo_text = st.text_input("メモ（任意・仮登録時に記録）",
                              key=f"memo_{idx}",
                              placeholder="例：数量が不明瞭／品目が読めない など")

    b1, b2 = st.columns([3, 1])

    if b1.button("✅ 登録して次へ", type="primary", use_container_width=True,
                 key=f"reg_{idx}"):
        if not len(valid):
            st.error("有効な明細がありません。コードを1つ以上選んでください。")
            return

        group_id = str(uuid_mod.uuid4())[:8]
        menu_items = [
            (name_of(r["コード"]),
             int(r["数量"]),
             price_of(r["コード"], visit_date) * int(r["数量"]))
            for _, r in valid.iterrows()
        ]
        # 画像ファイル名（拡張子なし）を注文データに残す。例: 20260825-1.jpg → 20260825-1
        image_name = os.path.splitext(current.name)[0]
        add_order(visit_date, table_num, nationality, num_people,
                  menu_items, visit_route, group_id,
                  image_name=image_name, discount_10=discount_10)

        # 来店時間を別ファイルに記録（既存CSVの列を壊さないため）
        if visit_time:
            log_visit_time(group_id, visit_date, visit_time, table_num,
                           nationality, num_people)

        # 精度ログ（これが12月の中核データ）
        log_reading(
            group_id=group_id,
            image_name=current.name,
            ai_items=raw_items,
            final_items=[{"menu_name": n, "quantity": q} for n, q, _ in menu_items],
            elapsed_sec=elapsed,
        )

        # 次の伝票へ設定を引き継ぐ
        st.session_state.batch_last_date = visit_date
        st.session_state.batch_last_people = num_people
        st.session_state.batch_last_route = visit_route
        st.session_state.batch_done.append((current.name, "登録"))
        st.session_state.batch_idx += 1
        st.rerun()

    if b2.button("🚩 仮登録（後で直す）", use_container_width=True, key=f"prov_{idx}"):
        # AIが読み取った内容をそのまま仮登録として保存する（案A）。
        # 間違っていてもよい。後でtab2で修正する。集計には含めない。
        # 精度ログ・来店時間ログは内容が未確定なので記録しない。
        menu_items = [
            (name_of(r["コード"]),
             int(r["数量"]),
             price_of(r["コード"], visit_date) * int(r["数量"]))
            for _, r in valid.iterrows()
        ] or [PROVISIONAL_PLACEHOLDER_ITEM]
        add_order(visit_date, table_num, nationality, num_people,
                  menu_items, visit_route, str(uuid_mod.uuid4())[:8],
                  image_name=os.path.splitext(current.name)[0],
                  discount_10=discount_10,
                  provisional=True, memo=memo_text)
        st.session_state.batch_done.append((current.name, "仮登録"))
        st.session_state.batch_idx += 1
        st.rerun()
