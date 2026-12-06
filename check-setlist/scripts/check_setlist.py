#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_setlist.py

`create-setlist` スキルが生成したセットリストExcelを、独立した実装で再検証する。

設計方針:
  generate_setlist.py のロジックをインポート/再利用しない。Sheet1に実際に書き出された
  データ（出演開始時間・出演時間・掛け持ちチーム欄・備考欄の色/文言など）だけを入力とし、
  ルールを一から再計算する。生成側にロジックバグがあっても、このスクリプトが同じ間違いを
  引き継がないようにするため。

  希望時間帯だけは「生成側がどう解釈したか」がSheet4の「解釈した制約」列にしか残らないため、
  次の2層に分けて検証する:
    (1) 達成判定: 生成側の解釈ラベルを前提に、Sheet1の実データから達成/未達を独自に再判定する
        （＝生成側の判定ロジックのバグを検出する。flags に計上）
    (2) 解釈の検証: 原文をこのスクリプト独自のキーワード判定で読み直し、生成側の解釈と
        食い違えば人手確認を促す（自由記述の解釈は正解が一意でないため manual_review に計上）

使い方:
  python3 check_setlist.py --input generated_setlist.xlsx [--output checked.xlsx]
"""

import argparse
import re
import unicodedata
from datetime import datetime, timedelta

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ── 独立に再実装する定数・ルール（create-setlist/SKILL.md 記載値を一次情報として転記） ──
IDEAL_SHARED_GAP_SEC = 3600      # 掛け持ち間隔の目安: 1時間
MIN_SHARED_GAP_SEC = 2400        # 掛け持ち間隔の最低ライン: 40分
MIN_SIMILARITY_GAP = 2           # 曲・アーティストは最低2組空ける
MIN_BREAK_MINUTES = 10           # ブロック間休憩の最低時間
TEAM_INTERVAL_SEC = 30           # チーム間の入退場インターバル

WARN_FILL_RGB = "FFF2CC"
NOTE_FILL_RGB = "E8F4FD"

SHEET_SETLIST = "セットリスト"
SHEET_SHARED = "掛け持ちチェック"
SHEET_SIMILARITY = "曲・アーティスト重複チェック"
SHEET_PREF = "希望時間帯チェック"
DC_SHEETS = ["DCサマリー", "DC_掛け持ち", "DC_曲アーティスト", "DC_希望時間帯",
             "DC_ブロック構成", "DC_備考差異", "DC_異常値"]

HDR_FILL = PatternFill("solid", start_color="1F3864")
HDR_FONT = Font(color="FFFFFF", bold=True, name="Arial")
MISMATCH_FILL = PatternFill("solid", start_color="FFC7CE")
INFO_FILL = PatternFill("solid", start_color="E8F4FD")
THIN = Side(style="thin", color="CCCCCC")

MISMATCH_MARK = "★食い違い"


def bdr():
    return Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def apply_hdr(ws, row_idx, headers):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row_idx, col)
        c.value = h
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = bdr()


def append_row(ws, values, fill=None):
    """1行追記する。チーム名等が =,+,-,@ で始まっても数式化しないよう文字列型に固定する。"""
    ws.append(values)
    ri = ws.max_row
    for col in range(1, len(values) + 1):
        c = ws.cell(ri, col)
        if isinstance(c.value, str) and c.value[:1] in ("=", "+", "-", "@"):
            c.data_type = "s"
        if fill is not None:
            c.fill = fill
        c.font = Font(name="Arial", size=10)
        c.alignment = Alignment(horizontal="left" if col in (1, len(values)) else "center",
                                vertical="center", wrap_text=True)
        c.border = bdr()


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ── 独立再計算ロジック ──────────────────────────────────────────────────

def round_up_15(dt):
    """次の15分刻み (00/15/30/45分) に切り上げる（SKILL.md記載の仕様を独自実装）。"""
    if dt.second > 0 or dt.microsecond > 0:
        dt = dt.replace(second=0, microsecond=0) + timedelta(minutes=1)
    rem = dt.minute % 15
    return dt if rem == 0 else dt + timedelta(minutes=(15 - rem))


def is_on_15_grid(dt):
    return dt.second == 0 and dt.microsecond == 0 and dt.minute % 15 == 0


def block_expected_sizes(n, n_blocks):
    """n チームを n_blocks 個に均等分割した場合の各ブロックサイズ（端数は先頭ブロックへ）。"""
    if n_blocks <= 0:
        return [n]
    base, extra = divmod(n, n_blocks)
    return [base + (1 if b < extra else 0) for b in range(n_blocks)]


def fmt_gap(sec):
    sign = "-" if sec < 0 else ""
    return sign + str(timedelta(seconds=abs(int(sec))))


def fmt_hms(dt):
    s = dt.strftime("%H:%M:%S")
    return s if dt.day == 1 else "{}(+{}日)".format(s, dt.day - 1)


def cell_fill_rgb(cell):
    fill = cell.fill
    if fill is None or fill.fill_type != "solid":
        return None
    rgb = getattr(fill.start_color, "rgb", None)
    if not isinstance(rgb, str):
        return None
    return rgb[-6:].upper()


def parse_duration_to_sec(val):
    """出演時間セル（'3:45' = m:ss 形式の文字列）を秒に変換する。"""
    if val is None:
        return None
    if hasattr(val, "hour") and not hasattr(val, "year"):
        # Excelで再保存され time 型になったケース。'3:45' は 3時間45分と解釈されてしまうため
        # 「時:分」を「分:秒」とみなして読み直す（ダンス1曲が数時間に及ぶことはない）。
        return val.hour * 60 + val.minute
    text = str(val).strip()
    if not text:
        return None
    try:
        parts = [int(p) for p in text.split(":")]
    except ValueError:
        return None
    if len(parts) == 2:
        return parts[0] * 60 + parts[1]
    if len(parts) == 3:
        return parts[0] * 3600 + parts[1] * 60 + parts[2]
    return None


def parse_time_of_day(val):
    """出演開始時間セル（time型 / datetime型 / 'HH:MM:SS' 文字列）を (h, m, s) にする。"""
    if val is None:
        return None
    if hasattr(val, "hour"):
        return (val.hour, val.minute, val.second)
    text = str(val).strip()
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            t = datetime.strptime(text, fmt)
            return (t.hour, t.minute, t.second)
        except ValueError:
            continue
    return None


# ── 希望時間帯 ──────────────────────────────────────────────────────────

_KANJI_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def _normalize_text(t):
    return unicodedata.normalize("NFKC", str(t)).strip()


def _parse_clock(t):
    """'16時' '16:30' '16時半' '16時30分' '午後4時' などから (hh, mm, match) を探す。"""
    m = re.search(r"(午前|午後|夕方|夜)?\s*(\d{1,2})\s*(?:時|:)\s*(半|(\d{1,2})\s*分?)?", t)
    if not m:
        return None
    hh = int(m.group(2))
    if m.group(3) == "半":
        mm = 30
    elif m.group(4):
        mm = int(m.group(4))
    else:
        mm = 0
    if m.group(1) in ("午後", "夕方", "夜") and hh < 12:
        hh += 12
    if hh > 23 or mm > 59:
        return None
    return hh, mm, m


def reinterpret_pref(raw_text):
    """Sheet4「希望時間帯（原文）」の生テキストから、独自のキーワード判定で希望タイプを推定する。
    generate_setlist.py / Step 4 の解釈とは独立した簡易実装（完全一致は保証しない）。
    戻り値: dict（"type" と必要に応じて "time"/"block"/"end"）または None（判定不能）。
    "end": True は「〜までに終わりたい」のように終了時刻についての希望であることを示す。
    """
    if raw_text is None:
        return None
    t = _normalize_text(raw_text)
    if not t or t in ("なし", "特になし", "指定なし", "特にありません", "なんでも", "どこでも"):
        return None

    clock = _parse_clock(t)
    if clock:
        hh, mm, m = clock
        rest = t[m.end():]
        time_s = "{:02d}:{:02d}".format(hh, mm)
        if re.match(r"\s*(まで|より前|以前|前)", rest):
            return {"type": "before", "time": time_s, "end": bool(re.search(r"(終わ|終え|帰)", rest))}
        if re.match(r"\s*(以降|より後|以後|から|過ぎ|後)", rest):
            return {"type": "after", "time": time_s}

    m = re.search(r"([1-9一二三四五六七八九])\s*部", t)
    if m:
        raw = m.group(1)
        return {"type": "block", "block": _KANJI_NUM.get(raw) or int(raw)}
    if "前半" in t:
        return {"type": "first"}
    if "後半" in t:
        return {"type": "second"}
    if re.search(r"(早|前の方|最初|はじめ|始め)", t):
        return {"type": "early"}
    if re.search(r"(遅|最後|後の方|終盤|ラスト)", t):
        return {"type": "late"}
    return None


_LABEL_PATTERNS = [
    (re.compile(r"^前半希望$"), lambda m: {"type": "first"}),
    (re.compile(r"^後半希望$"), lambda m: {"type": "second"}),
    (re.compile(r"^できるだけ早め希望$"), lambda m: {"type": "early"}),
    (re.compile(r"^できるだけ遅め希望$"), lambda m: {"type": "late"}),
    (re.compile(r"^(\d{1,2}:\d{2})までに出演希望$"), lambda m: {"type": "before", "time": m.group(1)}),
    (re.compile(r"^(\d{1,2}:\d{2})以降に出演希望$"), lambda m: {"type": "after", "time": m.group(1)}),
    (re.compile(r"^(\d+)部指定希望$"), lambda m: {"type": "block", "block": int(m.group(1))}),
]


def parse_generator_label(label):
    """Sheet4「解釈した制約」列（生成側の解釈結果）を構造化する。読めなければ None。"""
    if label is None:
        return None
    s = str(label).strip()
    for pat, build in _LABEL_PATTERNS:
        m = pat.match(s)
        if m:
            return build(m)
    return None


def pref_label(pref):
    t = pref["type"]
    return {
        "first": "前半希望", "second": "後半希望",
        "early": "できるだけ早め希望", "late": "できるだけ遅め希望",
        "before": "{}までに出演希望".format(pref.get("time", "?")),
        "after": "{}以降に出演希望".format(pref.get("time", "?")),
        "block": "{}部指定希望".format(pref.get("block", "?")),
    }.get(t, t)


def same_pref(a, b):
    if a is None or b is None:
        return False
    if a["type"] != b["type"]:
        return False
    if a["type"] in ("before", "after"):
        return a.get("time") == b.get("time")
    if a["type"] == "block":
        return a.get("block") == b.get("block")
    return True


def _deadline_on(day_dt, hhmm):
    """day_dt と同じ日付の HH:MM。イベント開始日の時刻として扱う。"""
    t = datetime.strptime(hhmm, "%H:%M")
    return day_dt.replace(hour=t.hour, minute=t.minute, second=0, microsecond=0)


def pref_achieved(pref, team, n, event_day):
    """Sheet1の実データから希望の達成可否を判定する。判定材料がなければ None。"""
    t = pref["type"]
    i = team["order"] - 1
    if t in ("first", "early"):
        return i < n / 2
    if t in ("second", "late"):
        return i >= n / 2
    if t in ("before", "after"):
        if team["start"] is None:
            return None
        try:
            deadline = _deadline_on(event_day, pref["time"])
        except (ValueError, KeyError):
            return None
        return team["start"] <= deadline if t == "before" else team["start"] >= deadline
    if t == "block":
        if team["block"] is None:
            return None
        return team["block"] == pref.get("block")
    return None


def describe_actual(pref, team, n):
    t = pref["type"]
    if t in ("first", "second", "early", "late"):
        return "出演順 {}/{}（{}）".format(team["order"], n, "前半" if team["order"] - 1 < n / 2 else "後半")
    if t in ("before", "after") and team["start"] is not None:
        return "{}開始".format(team["start"].strftime("%H:%M"))
    if t == "block":
        return "{}部".format(team["block"])
    return "-"


# ── Sheet1 読み込み ─────────────────────────────────────────────────────

def load_sheet1(ws):
    """Sheet1を走査し、チーム行のリストと読み込み時に見つかった異常のリストを返す。
    ブロックヘッダー行（"出演順"列が整数でない行）はスキップする。
    出演開始時間が前の行より小さくなった場合は日付をまたいだものとして+1日する。
    """
    header_row = [c.value for c in ws[1]]
    need = ["出演順", "ブロック内番号", "出演開始時間", "チーム名", "受付番号",
            "曲名", "アーティスト名", "出演時間", "備考"]
    missing = [h for h in need if h not in header_row]
    if missing:
        raise SystemExit("Sheet1のヘッダーが想定形式と異なります（不足列: {}）".format(", ".join(missing)))
    idx = {h: header_row.index(h) + 1 for h in need}
    shared_cols = [i + 1 for i, h in enumerate(header_row)
                   if isinstance(h, str) and h.startswith("掛け持ちチーム")]

    teams, anomalies = [], []
    base = datetime(2000, 1, 1)
    day_offset = 0
    prev_start = None
    for r in range(2, ws.max_row + 1):
        try:
            order_num = int(ws.cell(r, idx["出演順"]).value)
        except (TypeError, ValueError):
            continue  # ブロックヘッダー行・空行

        name_val = ws.cell(r, idx["チーム名"]).value
        name = str(name_val).strip() if name_val is not None else ""

        hms = parse_time_of_day(ws.cell(r, idx["出演開始時間"]).value)
        start_dt = None
        if hms is not None:
            start_dt = base.replace(hour=hms[0], minute=hms[1], second=hms[2]) + timedelta(days=day_offset)
            if prev_start is not None and start_dt < prev_start:
                day_offset += 1
                start_dt += timedelta(days=1)
                anomalies.append((name, "参考", "出演開始時間が前のチームより早いため、日付をまたいだものとして扱いました"))
            prev_start = start_dt

        dur_sec = parse_duration_to_sec(ws.cell(r, idx["出演時間"]).value)
        block_label = str(ws.cell(r, idx["ブロック内番号"]).value or "")
        block_num = pos_in_block = None
        m = re.match(r"^\s*(\d+)\s*-\s*(\d+)\s*$", block_label)
        if m:
            block_num, pos_in_block = int(m.group(1)), int(m.group(2))

        shared = []
        for c in shared_cols:
            v = ws.cell(r, c).value
            if v is not None and str(v).strip():
                shared.append(str(v).strip())

        song_cell = ws.cell(r, idx["曲名"])
        artist_cell = ws.cell(r, idx["アーティスト名"])
        teams.append({
            "row": r,
            "order": order_num,
            "block": block_num,
            "pos_in_block": pos_in_block,
            "block_label": block_label,
            "name": name,
            "song": song_cell.value,
            "artist": artist_cell.value,
            "song_cell": song_cell,
            "artist_cell": artist_cell,
            "start": start_dt,
            "dur_sec": dur_sec,
            "shared": shared,
            "remark_text": str(ws.cell(r, idx["備考"]).value or ""),
            "fill_rgb": cell_fill_rgb(ws.cell(r, idx["チーム名"])),  # 名前セルの背景色で warn/note を判定
        })

    teams.sort(key=lambda t: t["order"])
    return teams, anomalies


def cell_anomaly(cell):
    """Excel/openpyxlの数式誤解釈で値が消えた・エラー値になった疑いを検知する。"""
    if cell.data_type == "f":
        return "数式として保存されています（{}）。値が消えている可能性があります".format(cell.value)
    if cell.data_type == "e":
        return "エラー値（{}）になっています".format(cell.value)
    v = cell.value
    if isinstance(v, str) and v.strip().startswith("#") and v.strip().upper() in (
            "#NAME?", "#VALUE!", "#REF!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"):
        return "エラー値（{}）になっています".format(v)
    if v is None or not str(v).strip():
        return "空欄です"
    return None


def check_structure_anomalies(teams):
    """チーム名重複・出演順の欠番・ブロック内番号の不整合・セル値の異常を検出する。"""
    out = []
    seen = {}
    for t in teams:
        if not t["name"]:
            out.append(("(出演順{})".format(t["order"]), "違反", "チーム名が空欄です"))
        elif t["name"] in seen:
            out.append((t["name"], "違反", "チーム名が重複しています（出演順{}と{}）。名前ベースの検証が正しく行えません".format(
                seen[t["name"]], t["order"])))
        else:
            seen[t["name"]] = t["order"]

    orders = [t["order"] for t in teams]
    if orders != list(range(1, len(teams) + 1)):
        out.append(("(全体)", "違反", "出演順が1〜{}の連番になっていません（実際: {}）".format(len(teams), orders)))

    prev_block, expect_pos = None, 0
    for t in teams:
        if t["block"] is None:
            out.append((t["name"], "違反", "ブロック内番号「{}」を読み取れません".format(t["block_label"])))
            continue
        if t["block"] != prev_block:
            if prev_block is not None and t["block"] != prev_block + 1:
                out.append((t["name"], "違反", "ブロック番号が{}から{}に飛んでいます".format(prev_block, t["block"])))
            prev_block, expect_pos = t["block"], 1
        else:
            expect_pos += 1
        if t["pos_in_block"] != expect_pos:
            out.append((t["name"], "違反", "ブロック内番号が「{}」ですが、並びからは「{}-{}」のはずです".format(
                t["block_label"], t["block"], expect_pos)))

    for t in teams:
        for label, key in (("曲名", "song_cell"), ("アーティスト名", "artist_cell")):
            msg = cell_anomaly(t[key])
            if msg:
                out.append((t["name"], "違反", "{}セルが{}".format(label, msg)))
        if t["start"] is None:
            out.append((t["name"], "違反", "出演開始時間を読み取れません（時刻計算に関わるチェックから除外）"))
        if t["dur_sec"] is None:
            out.append((t["name"], "違反", "出演時間を読み取れません（時刻計算に関わるチェックから除外）"))
        elif t["dur_sec"] <= 0:
            out.append((t["name"], "違反", "出演時間が0秒以下です（再生時間の取得漏れの可能性）"))
        elif t["dur_sec"] > 1200:
            out.append((t["name"], "参考", "出演時間が20分を超えています（{}）。ミリ秒/秒の取り違えがないか確認してください".format(
                fmt_gap(t["dur_sec"]))))
    return out


# ── 検証本体 ────────────────────────────────────────────────────────────

def build_shared_pairs(teams):
    """Sheet1の「掛け持ちチーム」列から掛け持ちペアを再構築する。
    入力ファイルまで遡らず、生成済みのSheet1の値をそのまま信頼する
    （名寄せロジックの解釈ズレを避けるため）。
    """
    names = {t["name"] for t in teams}
    pairs, unresolved = set(), []
    for t in teams:
        for other in t["shared"]:
            if other == t["name"]:
                continue
            if other in names:
                pairs.add(frozenset([t["name"], other]))
            else:
                unresolved.append((t["name"], other))
    return pairs, unresolved


def build_similarity_pairs(teams, key):
    groups = {}
    for t in teams:
        val = _normalize_text(t.get(key) or "")
        if not val:
            continue
        groups.setdefault(val, []).append(t["name"])
    pairs = set()
    for names in groups.values():
        for i in range(len(names)):
            for j in range(i + 1, len(names)):
                pairs.add(frozenset([names[i], names[j]]))
    return pairs


def shared_gap_sec(ta, tb):
    """2チームの実際の間隔 = 先に出るチームの出演終了時刻 〜 後に出るチームの出演開始時刻。"""
    if ta["start"] is None or tb["start"] is None or ta["dur_sec"] is None or tb["dur_sec"] is None:
        return None
    first, second = (ta, tb) if ta["start"] <= tb["start"] else (tb, ta)
    first_end = first["start"] + timedelta(seconds=first["dur_sec"])
    return int((second["start"] - first_end).total_seconds())


def judge_shared(gap):
    if gap >= IDEAL_SHARED_GAP_SEC:
        return "OK"
    if gap >= MIN_SHARED_GAP_SEC:
        return "許容(40分以上)"
    return "要確認"


def check_shared_gaps(by_name, pairs):
    rows = []
    for pair in pairs:
        a, b = sorted(pair)
        gap = shared_gap_sec(by_name[a], by_name[b])
        rows.append({"a": a, "b": b, "gap_sec": gap,
                     "judge": judge_shared(gap) if gap is not None else "判定不能"})
    rows.sort(key=lambda r: (r["a"], r["b"]))
    return rows


def check_similarity(by_name, song_pairs, artist_pairs):
    rows = []
    for label, pairs in (("曲", song_pairs), ("アーティスト", artist_pairs)):
        for pair in pairs:
            a, b = sorted(pair)
            gap = abs(by_name[a]["order"] - by_name[b]["order"]) - 1  # 間に挟まるチーム数
            rows.append({"type": label, "a": a, "b": b, "gap": gap,
                         "judge": "OK" if gap >= MIN_SIMILARITY_GAP else "要確認"})
    rows.sort(key=lambda r: (r["type"], r["a"], r["b"]))
    return rows


def check_blocks(teams):
    """ブロック均等割り・ブロック間休憩(15分丸め)・チーム間30秒インターバルを再検証する。
    戻り値: [{"category", "severity"("違反"/"参考"), "detail"}]
    """
    issues = []
    blocks = {}
    for t in teams:
        if t["block"] is not None:
            blocks.setdefault(t["block"], []).append(t)
    block_nums = sorted(blocks)
    expected_sizes = block_expected_sizes(len(teams), len(block_nums))
    actual_sizes = [len(blocks[b]) for b in block_nums]
    if actual_sizes != expected_sizes:
        issues.append({"category": "ブロック均等割り", "severity": "違反",
                       "detail": "実際のブロックサイズ {} が{}ブロック均等分割の期待値 {} と一致しません".format(
                           actual_sizes, len(block_nums), expected_sizes)})

    for k in range(1, len(block_nums)):
        prev_last = max(blocks[block_nums[k - 1]], key=lambda t: t["order"])
        cur_first = min(blocks[block_nums[k]], key=lambda t: t["order"])
        if prev_last["start"] is None or prev_last["dur_sec"] is None or cur_first["start"] is None:
            continue
        label = "ブロック{}→{}".format(block_nums[k - 1], block_nums[k])
        prev_end = prev_last["start"] + timedelta(seconds=prev_last["dur_sec"])
        actual = cur_first["start"]
        break_min = (actual - prev_end).total_seconds() / 60
        # 仕様の解釈は2通りあり得る: 休憩10分を「出演終了」から数えるか、
        # 「出演終了+入退場30秒」から数えるか。どちらで丸めても正しいとみなす。
        earliest = round_up_15(prev_end + timedelta(minutes=MIN_BREAK_MINUTES))
        latest = round_up_15(prev_end + timedelta(seconds=TEAM_INTERVAL_SEC, minutes=MIN_BREAK_MINUTES))
        if not is_on_15_grid(actual):
            issues.append({"category": "ブロック間休憩", "severity": "違反",
                           "detail": "{}: 次ブロック開始 {} が15分刻み(00/15/30/45分)になっていません".format(
                               label, fmt_hms(actual))})
        if break_min < MIN_BREAK_MINUTES - 1e-9:
            issues.append({"category": "ブロック間休憩", "severity": "違反",
                           "detail": "{}: 休憩が{:.1f}分しかなく最低{}分を下回っています（前ブロック終了 {} → 次ブロック開始 {}）".format(
                               label, break_min, MIN_BREAK_MINUTES, fmt_hms(prev_end), fmt_hms(actual))})
        elif actual > latest:
            issues.append({"category": "ブロック間休憩", "severity": "違反",
                           "detail": "{}: 次ブロック開始 {} が、休憩10分＋15分丸めで決まる時刻 {} より遅く、休憩が長すぎます（{:.1f}分）".format(
                               label, fmt_hms(actual), fmt_hms(latest), break_min)})
        elif actual == latest and latest != earliest:
            issues.append({"category": "ブロック間休憩", "severity": "参考",
                           "detail": "{}: 休憩10分を出演終了 {} から数えれば {} 開始にできますが、入退場30秒を足して丸めたため {} 開始（休憩{:.1f}分）になっています。仕様どおりの挙動です".format(
                               label, fmt_hms(prev_end), fmt_hms(earliest), fmt_hms(actual), break_min)})

    for b in block_nums:
        members = sorted(blocks[b], key=lambda t: t["order"])
        for cur, nxt in zip(members, members[1:]):
            if cur["start"] is None or cur["dur_sec"] is None or nxt["start"] is None:
                continue
            expected_next = cur["start"] + timedelta(seconds=cur["dur_sec"] + TEAM_INTERVAL_SEC)
            if nxt["start"] != expected_next:
                diff = (nxt["start"] - expected_next).total_seconds()
                issues.append({"category": "チーム間インターバル", "severity": "違反",
                               "detail": "{} → {}: 期待される開始時刻 {} に対し実際は {}（差 {:+.0f}秒）".format(
                                   cur["name"], nxt["name"], fmt_hms(expected_next), fmt_hms(nxt["start"]), diff)})
    return issues


def check_preferences(teams, by_name, pref4_rows):
    """希望時間帯を「達成判定」「解釈の検証」の2層で再検証する。"""
    n = len(teams)
    event_day = teams[0]["start"] if teams and teams[0]["start"] is not None else datetime(2000, 1, 1)
    rows = []
    for name, info in pref4_rows.items():
        raw, label = info.get("raw"), info.get("label")
        team = by_name.get(name)
        gen_pref = parse_generator_label(label)
        our_pref = reinterpret_pref(raw)
        row = {"name": name, "raw": raw, "gen_label": label,
               "our_label": pref_label(our_pref) if our_pref else "(自動判定不能)",
               "interp": "", "actual": "-", "judge": "判定不能", "self_judge": info.get("judge"),
               "manual_notes": []}
        if team is None:
            row["manual_notes"].append("Sheet1に存在しないチームです")
            row["mismatch"], row["manual"] = False, True
            rows.append(row)
            continue

        basis = gen_pref or our_pref
        if gen_pref is None:
            row["manual_notes"].append("生成側の解釈ラベル「{}」を読み取れないため独自解釈で判定".format(label))
        if basis is not None:
            ok = pref_achieved(basis, team, n, event_day)
            row["actual"] = describe_actual(basis, team, n)
            row["judge"] = "判定不能" if ok is None else ("OK" if ok else "要確認")

        if our_pref is None:
            row["interp"] = "要手動確認(独自解釈不能)"
        elif gen_pref is None or same_pref(gen_pref, our_pref):
            row["interp"] = "一致" if gen_pref is not None else "-"
        else:
            row["interp"] = "要手動確認(解釈が異なる)"
            alt = pref_achieved(our_pref, team, n, event_day)
            if alt is not None and row["judge"] in ("OK", "要確認") and (alt != (row["judge"] == "OK")):
                row["manual_notes"].append("独自解釈（{}）で判定すると{}になります".format(
                    pref_label(our_pref), "OK" if alt else "未達"))

        # 「〜までに終わりたい」なのに開始時刻だけで判定されていないか
        if (our_pref is not None and our_pref.get("end") and basis is not None and basis["type"] == "before"
                and team["start"] is not None and team["dur_sec"] is not None):
            end = team["start"] + timedelta(seconds=team["dur_sec"])
            deadline = _deadline_on(event_day, basis["time"])
            if end > deadline:
                row["manual_notes"].append("原文は終了時刻の希望ですが、実際の出演終了は{}で{}を過ぎています（生成側は開始時刻で判定）".format(
                    end.strftime("%H:%M:%S"), basis["time"]))
        row["mismatch"] = row["judge"] in ("OK", "要確認") and row["self_judge"] != row["judge"]
        row["manual"] = bool(row["interp"].startswith("要手動確認") or row["manual_notes"]
                             or row["judge"] == "判定不能")
        rows.append(row)
    rows.sort(key=lambda r: r["name"])
    return rows


# ── 備考欄・背景色の整合性 ───────────────────────────────────────────────

# カテゴリ → (備考欄の先頭キーワード, 重要度)
REMARK_CATEGORIES = {
    "掛け持ち間隔不足": ("掛け持ち間隔不足", "warn"),
    "掛け持ち間隔目安未達": ("掛け持ち間隔が目安未達", "note"),
    "曲の連続": ("曲の連続", "warn"),
    "アーティストの連続": ("アーティストの連続", "warn"),
    "希望時間帯未達": ("希望時間帯未達", "note"),
}


def build_expected_remarks(teams, shared_rows, similarity_rows, pref_rows):
    """各チームについて、独自再計算の結果として本来つくはずの (カテゴリ, 相手チーム) 集合を組み立てる。
    希望時間帯で判定不能だったチームは、そのカテゴリの検証対象から外す。"""
    expected = {t["name"]: set() for t in teams}
    skip_pref = set()
    for r in shared_rows:
        cat = {"要確認": "掛け持ち間隔不足", "許容(40分以上)": "掛け持ち間隔目安未達"}.get(r["judge"])
        if cat:
            expected[r["a"]].add((cat, r["b"]))
            expected[r["b"]].add((cat, r["a"]))
    for r in similarity_rows:
        if r["judge"] == "要確認":
            cat = "曲の連続" if r["type"] == "曲" else "アーティストの連続"
            expected[r["a"]].add((cat, r["b"]))
            expected[r["b"]].add((cat, r["a"]))
    for r in pref_rows:
        if r["name"] not in expected:
            continue
        if r["judge"] == "要確認":
            expected[r["name"]].add(("希望時間帯未達", None))
        elif r["judge"] == "判定不能":
            skip_pref.add(r["name"])
    return expected, skip_pref


def parse_remark_segments(remark_text, other_names):
    """備考欄を '; ' 区切りで分解し、(カテゴリ, 相手チーム or None) の集合と、
    どのカテゴリにも当てはまらない断片のリストを返す。"""
    found, unknown = set(), []
    for seg in [s.strip() for s in remark_text.split("; ") if s.strip()]:
        cat = next((c for c, (kw, _) in REMARK_CATEGORIES.items() if seg.startswith(kw)), None)
        if cat is None:
            unknown.append(seg)
            continue
        if cat == "希望時間帯未達":
            found.add((cat, None))
            continue
        body = seg[len(REMARK_CATEGORIES[cat][0]):].lstrip(":： ")
        partner = None
        # 最長一致で相手チーム名を特定（チーム名の部分一致による取り違えを避ける）
        for nm in sorted(other_names, key=len, reverse=True):
            if body.startswith(nm + "との"):
                partner = nm
                break
        found.add((cat, partner))
    return found, unknown


def check_remark_consistency(teams, expected, skip_pref):
    rows = []
    names = [t["name"] for t in teams]
    for t in teams:
        name = t["name"]
        exp = set(expected.get(name, set()))
        found, unknown = parse_remark_segments(t["remark_text"], [n for n in names if n != name])
        if name in skip_pref:
            exp = {e for e in exp if e[0] != "希望時間帯未達"}
            found = {f for f in found if f[0] != "希望時間帯未達"}

        severities = {REMARK_CATEGORIES[c][1] for c, _ in exp}
        exp_sev = "warn" if "warn" in severities else ("note" if "note" in severities else "none")
        act_sev = {WARN_FILL_RGB: "warn", NOTE_FILL_RGB: "note"}.get(t["fill_rgb"], "none")

        def fmt(item):
            cat, partner = item
            return cat if partner is None else "{}({})".format(cat, partner)

        missed = sorted(fmt(e) for e in exp - found)
        extra = sorted(fmt(f) for f in found - exp)
        issues = ["見逃し: " + x for x in missed] + ["過剰警告: " + x for x in extra]
        issues += ["解釈できない備考: " + u for u in unknown]
        color_mismatch = exp_sev != act_sev
        if color_mismatch or issues:
            rows.append({"name": name, "expected_severity": exp_sev, "actual_severity": act_sev,
                         "color_mismatch": color_mismatch, "issues": "; ".join(issues),
                         "remark_text": t["remark_text"]})
    return rows


# ── Sheet2/3/4 自己申告の読み込み（存在すれば突き合わせに使う） ────────────

def _cell_str(v):
    return str(v).strip() if v is not None else ""


def read_self_report_sheet2(wb):
    if SHEET_SHARED not in wb.sheetnames:
        return None
    ws = wb[SHEET_SHARED]
    out = {}
    for r in range(2, ws.max_row + 1):
        a, b = _cell_str(ws.cell(r, 1).value), _cell_str(ws.cell(r, 2).value)
        if a and b:
            out[frozenset([a, b])] = {"gap": _cell_str(ws.cell(r, 3).value), "judge": _cell_str(ws.cell(r, 5).value)}
    return out


def read_self_report_sheet3(wb):
    if SHEET_SIMILARITY not in wb.sheetnames:
        return None
    ws = wb[SHEET_SIMILARITY]
    out = {}
    for r in range(2, ws.max_row + 1):
        typ, a, b = (_cell_str(ws.cell(r, c).value) for c in (1, 2, 3))
        if a and b:
            out[(typ, frozenset([a, b]))] = {"gap": ws.cell(r, 4).value, "judge": _cell_str(ws.cell(r, 5).value)}
    return out


def read_self_report_sheet4(wb):
    if SHEET_PREF not in wb.sheetnames:
        return {}
    ws = wb[SHEET_PREF]
    out = {}
    for r in range(2, ws.max_row + 1):
        name = _cell_str(ws.cell(r, 1).value)
        if name:
            out[name] = {"raw": ws.cell(r, 2).value, "label": ws.cell(r, 3).value,
                         "judge": _cell_str(ws.cell(r, 5).value)}
    return out


def _gap_text_to_sec(text):
    m = re.match(r"^\s*(-)?\s*(?:(\d+)\s*days?,\s*)?(\d+):(\d{2}):(\d{2})\s*$", text or "")
    if not m:
        return None
    sec = int(m.group(2) or 0) * 86400 + int(m.group(3)) * 3600 + int(m.group(4)) * 60 + int(m.group(5))
    return -sec if m.group(1) else sec


def compare_shared(rows, self_report):
    """独自再計算とSheet2を双方向に突き合わせる。行に "self_judge" と "mismatch" を付与し、
    Sheet2にしかない行も返す。"""
    if self_report is None:
        for r in rows:
            # 生成側はペアが1つでもあればSheet2を作る。無いのにペアがある＝生成側の見落とし
            r["self_judge"], r["self_gap"], r["mismatch"] = "(Sheet2なし)", "", True
        return []
    for r in rows:
        rep = self_report.get(frozenset([r["a"], r["b"]]))
        if rep is None:
            r["self_judge"], r["self_gap"], r["mismatch"] = "(Sheet2に記載なし)", "", True
            continue
        r["self_judge"], r["self_gap"] = rep["judge"], rep["gap"]
        gap_mismatch = (r["gap_sec"] is not None and _gap_text_to_sec(rep["gap"]) is not None
                        and _gap_text_to_sec(rep["gap"]) != r["gap_sec"])
        r["mismatch"] = rep["judge"] != r["judge"] or gap_mismatch
    ours = {frozenset([r["a"], r["b"]]) for r in rows}
    return [{"a": sorted(k)[0], "b": sorted(k)[1], **v} for k, v in self_report.items() if k not in ours]


def compare_similarity(rows, self_report):
    if self_report is None:
        for r in rows:
            r["self_judge"], r["mismatch"] = "(Sheet3なし)", True
        return []
    for r in rows:
        rep = self_report.get((r["type"], frozenset([r["a"], r["b"]])))
        if rep is None:
            r["self_judge"], r["mismatch"] = "(Sheet3に記載なし)", True
            continue
        r["self_judge"] = rep["judge"]
        try:
            gap_mismatch = int(rep["gap"]) != r["gap"]
        except (TypeError, ValueError):
            gap_mismatch = False
        r["mismatch"] = rep["judge"] != r["judge"] or gap_mismatch
    ours = {(r["type"], frozenset([r["a"], r["b"]])) for r in rows}
    return [{"type": k[0], "a": sorted(k[1])[0], "b": sorted(k[1])[1], **v}
            for k, v in self_report.items() if k not in ours]


# ── レポート出力 ────────────────────────────────────────────────────────

def write_summary(wb, stats):
    ws = wb.create_sheet("DCサマリー")
    apply_hdr(ws, 1, ["項目", "件数", "flagsに計上"])
    for label, value, counted in stats:
        append_row(ws, [label, value, "○" if counted else ""],
                   fill=MISMATCH_FILL if counted and value else None)
    set_widths(ws, [52, 10, 12])


def write_shared_sheet(wb, rows, extra):
    ws = wb.create_sheet("DC_掛け持ち")
    apply_hdr(ws, 1, ["チームA", "チームB", "実際の間隔(独自再計算)", "判定(独自)",
                      "生成側の間隔(Sheet2)", "生成側の判定(Sheet2)", "食い違い"])
    for r in rows:
        gap = fmt_gap(r["gap_sec"]) if r["gap_sec"] is not None else "-"
        fill = MISMATCH_FILL if (r["mismatch"] or r["judge"] == "要確認") else None
        append_row(ws, [r["a"], r["b"], gap, r["judge"], r["self_gap"], r["self_judge"],
                        MISMATCH_MARK if r["mismatch"] else ""], fill=fill)
    for e in extra:
        append_row(ws, [e["a"], e["b"], "-", "(Sheet1の掛け持ち列に無いペア)", e["gap"], e["judge"],
                        MISMATCH_MARK], fill=MISMATCH_FILL)
    if not rows and not extra:
        append_row(ws, ["-", "-", "-", "掛け持ちペアなし", "-", "-", ""])
    set_widths(ws, [18, 18, 20, 18, 18, 18, 12])


def write_similarity_sheet(wb, rows, extra):
    ws = wb.create_sheet("DC_曲アーティスト")
    apply_hdr(ws, 1, ["種別", "チームA", "チームB", "間に挟まる組数(独自再計算)", "判定(独自)",
                      "生成側の判定(Sheet3)", "食い違い"])
    for r in rows:
        fill = MISMATCH_FILL if (r["mismatch"] or r["judge"] == "要確認") else None
        append_row(ws, [r["type"], r["a"], r["b"], r["gap"], r["judge"], r["self_judge"],
                        MISMATCH_MARK if r["mismatch"] else ""], fill=fill)
    for e in extra:
        append_row(ws, [e["type"], e["a"], e["b"], "-", "(Sheet1上は同じ曲/アーティストではない)",
                        e["judge"], MISMATCH_MARK], fill=MISMATCH_FILL)
    if not rows and not extra:
        append_row(ws, ["-", "-", "-", "-", "重複ペアなし", "-", ""])
    set_widths(ws, [12, 18, 18, 18, 16, 18, 12])


def write_pref_sheet(wb, rows):
    ws = wb.create_sheet("DC_希望時間帯")
    apply_hdr(ws, 1, ["チーム名", "原文(Sheet4)", "生成側の解釈(Sheet4)", "独自の解釈", "解釈の一致",
                      "実際の結果(Sheet1から再計算)", "達成判定(独自)", "生成側の判定(Sheet4)", "食い違い",
                      "要手動確認の理由"])
    for r in rows:
        fill = MISMATCH_FILL if r["mismatch"] else (INFO_FILL if r["manual"] else None)
        append_row(ws, [r["name"], r["raw"], r["gen_label"], r["our_label"], r["interp"], r["actual"],
                        r["judge"], r["self_judge"], MISMATCH_MARK if r["mismatch"] else "",
                        " / ".join(r["manual_notes"])], fill=fill)
    if not rows:
        append_row(ws, ["-", "希望時間帯の指定なし（Sheet4なし）", "", "", "", "", "", "", "", ""])
    set_widths(ws, [18, 26, 20, 20, 16, 22, 12, 14, 10, 46])


def write_block_sheet(wb, issues):
    ws = wb.create_sheet("DC_ブロック構成")
    apply_hdr(ws, 1, ["カテゴリ", "重要度", "内容"])
    for it in issues:
        append_row(ws, [it["category"], it["severity"], it["detail"]],
                   fill=MISMATCH_FILL if it["severity"] == "違反" else INFO_FILL)
    if not issues:
        append_row(ws, ["OK", "-", "ブロック均等割り・休憩丸め・チーム間インターバルに問題は見つかりませんでした"])
    set_widths(ws, [20, 10, 100])


def write_remark_sheet(wb, rows):
    ws = wb.create_sheet("DC_備考差異")
    apply_hdr(ws, 1, ["チーム名", "期待される色(独自)", "実際の色(Sheet1)", "色の食い違い",
                      "見逃し/過剰警告", "実際の備考欄テキスト"])
    for r in rows:
        append_row(ws, [r["name"], r["expected_severity"], r["actual_severity"],
                        "★" if r["color_mismatch"] else "", r["issues"], r["remark_text"]],
                   fill=MISMATCH_FILL)
    if not rows:
        append_row(ws, ["OK", "-", "-", "", "全チームで備考欄・背景色と独自再計算結果が一致しています", "-"])
    set_widths(ws, [18, 16, 16, 12, 44, 60])


def write_anomaly_sheet(wb, anomalies):
    ws = wb.create_sheet("DC_異常値")
    apply_hdr(ws, 1, ["チーム名", "重要度", "内容"])
    for name, sev, msg in anomalies:
        append_row(ws, [name, sev, msg], fill=MISMATCH_FILL if sev == "違反" else INFO_FILL)
    if not anomalies:
        append_row(ws, ["OK", "-", "空欄・数式化・名前の重複/不一致などの異常値は見つかりませんでした"])
    set_widths(ws, [18, 10, 90])


# ── メイン ──────────────────────────────────────────────────────────────

def run(input_path, output_path=None):
    """検証を実行してレポートを保存し、(出力パス, stats, flags, manual_review) を返す。"""
    wb = load_workbook(input_path, data_only=False)
    if SHEET_SETLIST not in wb.sheetnames:
        raise SystemExit("入力ファイルに「{}」シートが見つかりません。create-setlist の出力形式ではない可能性があります。".format(
            SHEET_SETLIST))

    teams, anomalies = load_sheet1(wb[SHEET_SETLIST])
    if not teams:
        raise SystemExit("セットリストシートからチーム行を読み取れませんでした。")
    anomalies += check_structure_anomalies(teams)
    by_name = {}
    for t in teams:
        by_name.setdefault(t["name"], t)  # 重複名は先勝ち（DC_異常値に記録済み）

    shared_pairs, unresolved = build_shared_pairs(teams)
    for name, other in unresolved:
        anomalies.append((name, "違反", "掛け持ち先「{}」がセットリスト内のどのチーム名とも一致しません（表記ゆれ・出演取り消しの疑い）。このペアは間隔チェックできません".format(other)))

    shared_rows = check_shared_gaps(by_name, shared_pairs)
    similarity_rows = check_similarity(by_name, build_similarity_pairs(teams, "song"),
                                       build_similarity_pairs(teams, "artist"))
    block_issues = check_blocks(teams)
    pref_rows = check_preferences(teams, by_name, read_self_report_sheet4(wb))
    for r in pref_rows:
        if r["name"] not in by_name:
            anomalies.append((r["name"], "違反", "Sheet4（希望時間帯チェック）にあるチームがSheet1に見つかりません"))

    extra_shared = compare_shared(shared_rows, read_self_report_sheet2(wb))
    extra_sim = compare_similarity(similarity_rows, read_self_report_sheet3(wb))

    expected, skip_pref = build_expected_remarks(teams, shared_rows, similarity_rows, pref_rows)
    remark_rows = check_remark_consistency(teams, expected, skip_pref)

    for name in DC_SHEETS:
        if name in wb.sheetnames:
            del wb[name]

    stats = [
        ("チーム数", len(teams), False),
        ("掛け持ちペア数", len(shared_pairs), False),
        ("掛け持ち間隔: 違反(要確認, 40分未満)", sum(r["judge"] == "要確認" for r in shared_rows), True),
        ("掛け持ち間隔: 許容(40分以上1時間未満)", sum(r["judge"] == "許容(40分以上)" for r in shared_rows), False),
        ("曲・アーティスト連続: 違反(要確認)", sum(r["judge"] == "要確認" for r in similarity_rows), True),
        ("希望時間帯: 未達(要確認・ソフト制約)", sum(r["judge"] == "要確認" for r in pref_rows), False),
        ("ブロック構成・休憩・インターバル: 違反", sum(i["severity"] == "違反" for i in block_issues), True),
        ("ブロック構成・休憩・インターバル: 参考", sum(i["severity"] == "参考" for i in block_issues), False),
        ("Sheet2(掛け持ち自己申告)との食い違い", sum(r["mismatch"] for r in shared_rows) + len(extra_shared), True),
        ("Sheet3(曲/アーティスト自己申告)との食い違い", sum(r["mismatch"] for r in similarity_rows) + len(extra_sim), True),
        ("Sheet4(希望時間帯自己申告)との達成判定の食い違い", sum(r["mismatch"] for r in pref_rows), True),
        ("備考欄/背景色の食い違い(チーム数)", len(remark_rows), True),
        ("異常値: 違反", sum(a[1] == "違反" for a in anomalies), True),
        ("異常値: 参考", sum(a[1] == "参考" for a in anomalies), False),
        ("希望時間帯: 要手動確認(解釈の相違・判定不能など)", sum(r["manual"] for r in pref_rows), False),
    ]
    write_summary(wb, stats)
    write_shared_sheet(wb, shared_rows, extra_shared)
    write_similarity_sheet(wb, similarity_rows, extra_sim)
    write_pref_sheet(wb, pref_rows)
    write_block_sheet(wb, block_issues)
    write_remark_sheet(wb, remark_rows)
    write_anomaly_sheet(wb, anomalies)

    out_path = output_path or re.sub(r"\.xlsx$", "", input_path) + "_checked.xlsx"
    wb.save(out_path)
    flags = sum(v for _, v, counted in stats if counted)
    manual = stats[-1][1]
    return out_path, stats, flags, manual


def main():
    ap = argparse.ArgumentParser(description="create-setlistが生成したセットリストを独立実装で再検証する")
    ap.add_argument("--input", required=True, help="検証対象のセットリストExcel（create-setlist出力）")
    ap.add_argument("--output", help="検証結果を追記したExcelの出力先（省略時は <input>_checked.xlsx）")
    args = ap.parse_args()

    out_path, stats, flags, manual = run(args.input, args.output)
    print("独立検証が完了しました: {}".format(out_path))
    for label, value, counted in stats:
        print("  {}: {}{}".format(label, value, " *" if counted and value else ""))
    print("QUALITY_SUMMARY: flags={} manual_review={}".format(flags, manual))


if __name__ == "__main__":
    main()
