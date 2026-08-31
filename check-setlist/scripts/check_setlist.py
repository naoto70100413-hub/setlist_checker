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

使い方:
  python3 check_setlist.py --input generated_setlist.xlsx [--output checked.xlsx]
                            [--source-input original_input.xlsx]
"""

import argparse
import copy
import re
import sys
from datetime import datetime, timedelta

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ── 独立に再実装する定数・ルール（generate_setlist.py の SKILL.md 記載値を一次情報として転記） ──
IDEAL_SHARED_GAP_SEC = 3600      # 掛け持ち間隔の目安: 1時間
MIN_SHARED_GAP_SEC = 2400        # 掛け持ち間隔の最低ライン: 40分
MIN_SIMILARITY_GAP = 2           # 曲・アーティストは最低2組空ける
MIN_BREAK_MINUTES = 10           # ブロック間休憩の最低時間
TEAM_INTERVAL_SEC = 30           # チーム間の入退場インターバル

WARN_FILL_RGB = "FFF2CC"
NOTE_FILL_RGB = "E8F4FD"

HDR_FILL = PatternFill("solid", start_color="1F3864")
HDR_FONT = Font(color="FFFFFF", bold=True, name="Arial")
WARN_FILL = PatternFill("solid", start_color="FFF2CC")
NOTE_FILL = PatternFill("solid", start_color="E8F4FD")
MISMATCH_FILL = PatternFill("solid", start_color="FFC7CE")
THIN = Side(style="thin", color="CCCCCC")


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


def append_row(ws, values, highlight=False):
    ws.append(values)
    ri = ws.max_row
    for col in range(1, len(values) + 1):
        c = ws.cell(ri, col)
        if highlight:
            c.fill = MISMATCH_FILL
        c.font = Font(name="Arial", size=10)
        c.alignment = Alignment(horizontal="left" if col in (1, len(values)) else "center",
                                 vertical="center", wrap_text=True)
        c.border = bdr()


# ── 独立再計算ロジック ──────────────────────────────────────────────────

def round_up_15(dt):
    """次の15分刻み (00/15/30/45分) に切り上げる。generate_setlist.py と同一仕様
    （SKILL.md記載の一次仕様を独自実装したもの。コードは共有していない）。"""
    if dt.second > 0 or dt.microsecond > 0:
        dt = dt.replace(second=0, microsecond=0) + timedelta(minutes=1)
    rem = dt.minute % 15
    return dt if rem == 0 else dt + timedelta(minutes=(15 - rem))


def block_expected_sizes(n, n_blocks):
    """n チームを n_blocks 個に均等分割した場合の各ブロックサイズ（端数は先頭ブロックへ）。"""
    if n_blocks <= 0:
        return [n]
    base, extra = divmod(n, n_blocks)
    return [base + (1 if b < extra else 0) for b in range(n_blocks)]


def fmt_gap(sec):
    sign = "-" if sec < 0 else ""
    return sign + str(timedelta(seconds=abs(int(sec))))


def cell_fill_rgb(cell):
    fill = cell.fill
    if fill is None or fill.fill_type != "solid":
        return None
    color = fill.start_color
    rgb = getattr(color, "rgb", None)
    if not isinstance(rgb, str):
        return None
    return rgb[-6:].upper()


def parse_duration_to_sec(text):
    """'3:45' (m:ss) 形式を秒に変換する。"""
    if text is None:
        return None
    text = str(text).strip()
    if not text:
        return None
    parts = text.split(":")
    try:
        parts = [int(p) for p in parts]
    except ValueError:
        return None
    if len(parts) == 2:
        m, s = parts
        return m * 60 + s
    if len(parts) == 3:
        h, m, s = parts
        return h * 3600 + m * 60 + s
    return None


def parse_time_cell(val, base_date):
    """出演開始時間セル（time型 or 文字列 "HH:MM:SS")をdatetimeに変換する。"""
    if val is None:
        return None
    if hasattr(val, "hour"):  # datetime.time or datetime.datetime
        if hasattr(val, "year"):
            return val
        return datetime.combine(base_date, val)
    text = str(val).strip()
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            t = datetime.strptime(text, fmt)
            return datetime.combine(base_date, t.time())
        except ValueError:
            continue
    return None


# ── 希望時間帯: Sheet4の原文を独自の簡易パーサで再解釈する（自己申告の解釈結果は使わない） ──

def reinterpret_pref(raw_text):
    """Sheet4「希望時間帯（原文）」の生テキストから、独自のキーワード判定で希望タイプを推定する。
    generate_setlist.py側の解釈ロジックとは独立した簡易実装（完全一致は保証しない）。
    戻り値: dict {"type":..., "time":...} または None（判定不能=手動確認が必要）。
    """
    if not raw_text:
        return None
    t = str(raw_text).strip()
    if not t or t in ("なし", "特になし", "指定なし", "特にありません"):
        return None

    m = re.search(r"(\d{1,2})[時:：](\d{2})?\s*(まで|より前|以前)", t)
    if m:
        hh, mm = int(m.group(1)), int(m.group(2) or 0)
        return {"type": "before", "time": "{:02d}:{:02d}".format(hh, mm)}
    m = re.search(r"(\d{1,2})[時:：](\d{2})?\s*(以降|より後|から)", t)
    if m:
        hh, mm = int(m.group(1)), int(m.group(2) or 0)
        return {"type": "after", "time": "{:02d}:{:02d}".format(hh, mm)}

    if re.search(r"(早|前の方|できるだけ早)", t) and re.search(r"(半|部)", t) is None:
        if "前半" in t:
            return {"type": "first"}
        return {"type": "early"}
    if re.search(r"(遅|最後|後の方|できるだけ遅)", t) and re.search(r"(半|部)", t) is None:
        if "後半" in t:
            return {"type": "second"}
        return {"type": "late"}
    if "前半" in t:
        return {"type": "first"}
    if "後半" in t:
        return {"type": "second"}
    m = re.search(r"([1-9１-９一二三四五六七八九])\s*部", t)
    if m:
        num_map = {"１": 1, "２": 2, "３": 3, "４": 4, "５": 5, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5}
        raw = m.group(1)
        block = num_map.get(raw, None)
        if block is None:
            try:
                block = int(raw)
            except ValueError:
                block = None
        if block is not None:
            return {"type": "block", "block": block}
    return None  # 判定不能。人手での確認を促す。


def pref_ok(pref, i, n, actual_start, actual_block):
    t = pref["type"]
    if t == "first":
        return i < n / 2
    if t == "second":
        return i >= n / 2
    if t == "early":
        return i < n / 2
    if t == "late":
        return i >= n / 2
    if t in ("before", "after"):
        if actual_start is None:
            return None
        try:
            deadline = datetime.strptime(pref["time"], "%H:%M").replace(
                year=actual_start.year, month=actual_start.month, day=actual_start.day)
        except (ValueError, KeyError):
            return None
        return (actual_start <= deadline) if t == "before" else (actual_start >= deadline)
    if t == "block":
        if actual_block is None:
            return None
        return actual_block == pref.get("block")
    return None


# ── Sheet1 読み込み ─────────────────────────────────────────────────────

def load_sheet1(ws):
    """Sheet1を走査し、team行のリストとヘッダー構成を返す。
    ブロックヘッダー行（"出演順"列が数値でない行）はスキップする。
    """
    header_row = [c.value for c in ws[1]]
    try:
        idx_order = header_row.index("出演順")
        idx_blocklabel = header_row.index("ブロック内番号")
        idx_start = header_row.index("出演開始時間")
        idx_name = header_row.index("チーム名")
        idx_id = header_row.index("受付番号")
        idx_song = header_row.index("曲名")
        idx_artist = header_row.index("アーティスト名")
        idx_dur = header_row.index("出演時間")
        idx_remark = header_row.index("備考")
    except ValueError as e:
        raise SystemExit("Sheet1のヘッダーが想定形式と異なります: {}".format(e))

    shared_idxs = [i for i, h in enumerate(header_row)
                   if isinstance(h, str) and h.startswith("掛け持ちチーム")]

    base_date = datetime(2000, 1, 1)
    teams = []
    for r in range(2, ws.max_row + 1):
        order_val = ws.cell(r, idx_order + 1).value
        if order_val is None:
            continue
        try:
            order_num = int(order_val)
        except (TypeError, ValueError):
            continue  # ブロックヘッダー行など

        name = ws.cell(r, idx_name + 1).value
        start_dt = parse_time_cell(ws.cell(r, idx_start + 1).value, base_date)
        dur_sec = parse_duration_to_sec(ws.cell(r, idx_dur + 1).value)
        block_label = str(ws.cell(r, idx_blocklabel + 1).value or "")
        block_num = None
        if "-" in block_label:
            try:
                block_num = int(block_label.split("-")[0])
            except ValueError:
                block_num = None

        shared = []
        for si in shared_idxs:
            v = ws.cell(r, si + 1).value
            if v:
                v = str(v).strip()
                if v:
                    shared.append(v)

        remark_cell = ws.cell(r, idx_remark + 1)
        remark_text = remark_cell.value or ""
        fill_rgb = cell_fill_rgb(ws.cell(r, idx_name + 1))  # 名前セルの背景色で warn/note を判定

        song = ws.cell(r, idx_song + 1).value
        artist = ws.cell(r, idx_artist + 1).value

        teams.append({
            "row": r,
            "order": order_num,
            "block": block_num,
            "name": str(name) if name is not None else "",
            "entry_id": ws.cell(r, idx_id + 1).value,
            "song": song,
            "artist": artist,
            "start": start_dt,
            "dur_sec": dur_sec,
            "shared": shared,
            "remark_text": str(remark_text),
            "fill_rgb": fill_rgb,
            "song_cell_suspect": _is_suspect_formula_loss(ws.cell(r, idx_song + 1)),
            "artist_cell_suspect": _is_suspect_formula_loss(ws.cell(r, idx_artist + 1)),
        })

    teams.sort(key=lambda t: t["order"])
    return teams


def _is_suspect_formula_loss(cell):
    """Excel/openpyxlの数式誤解釈でアーティスト名等が消えていないか、簡易的に検知する。
    セルの型が formula ('f') のまま残っている、または空なのにフォーマットが数式的、という
    ケースを拾う。完全な検知はできないため、あくまで「疑わしい」フラグに留める。
    """
    if cell.data_type == "f":
        return True
    return False


# ── 検証本体 ────────────────────────────────────────────────────────────

def build_shared_pairs(teams):
    """Sheet1の「掛け持ちチーム」列から掛け持ちペアを再構築する。
    入力ファイルまで遡らず、生成済みのSheet1の値をそのまま信頼する
    （手引書の推奨に従う: 名寄せロジックの解釈ズレを避けるため）。
    """
    names = {t["name"] for t in teams}
    pairs = set()
    unresolved = []
    for t in teams:
        for other in t["shared"]:
            if other in names and other != t["name"]:
                pairs.add(frozenset([t["name"], other]))
            elif other != t["name"]:
                unresolved.append((t["name"], other))
    return pairs, unresolved


def build_similarity_pairs(teams, key):
    groups = {}
    for t in teams:
        val = str(t.get(key) or "").strip()
        if not val:
            continue
        groups.setdefault(val, []).append(t["name"])
    pairs = set()
    for names in groups.values():
        for i in range(len(names)):
            for j in range(i + 1, len(names)):
                pairs.add(frozenset([names[i], names[j]]))
    return pairs


def real_gap(by_name, a, b):
    sa, ea = by_name[a]["start"], by_name[a]["start"] + timedelta(seconds=by_name[a]["dur_sec"] or 0)
    sb, eb = by_name[b]["start"], by_name[b]["start"] + timedelta(seconds=by_name[b]["dur_sec"] or 0)
    if sa is None or sb is None:
        return None
    if sa <= sb:
        return int((sb - ea).total_seconds())
    return int((sa - eb).total_seconds())


def position_gap(order_index, a, b):
    ia, ib = order_index[a], order_index[b]
    return abs(ib - ia) - 1


def check_shared_gaps(teams, by_name, pairs):
    rows = []
    for pair in pairs:
        a, b = sorted(pair)
        g = real_gap(by_name, a, b)
        if g is None:
            continue
        if g >= IDEAL_SHARED_GAP_SEC:
            judge = "OK"
        elif g >= MIN_SHARED_GAP_SEC:
            judge = "許容(40分以上)"
        else:
            judge = "要確認"
        rows.append({"a": a, "b": b, "gap_sec": g, "judge": judge})
    rows.sort(key=lambda r: (r["a"], r["b"]))
    return rows


def check_similarity(teams, order_index, song_pairs, artist_pairs):
    rows = []
    for label, pairs in (("曲", song_pairs), ("アーティスト", artist_pairs)):
        for pair in pairs:
            a, b = sorted(pair)
            gap = position_gap(order_index, a, b)
            ok = gap >= MIN_SIMILARITY_GAP
            rows.append({"type": label, "a": a, "b": b, "gap": gap, "judge": "OK" if ok else "要確認"})
    rows.sort(key=lambda r: (r["type"], r["a"], r["b"]))
    return rows


def check_blocks(teams):
    """ブロック均等割り・ブロック間休憩(15分丸め)・チーム間30秒インターバルを再検証する。"""
    issues = []
    blocks = {}
    for t in teams:
        blocks.setdefault(t["block"], []).append(t)
    block_nums = sorted(b for b in blocks if b is not None)
    n = len(teams)
    n_blocks = len(block_nums)
    expected_sizes = block_expected_sizes(n, n_blocks)
    actual_sizes = [len(blocks[b]) for b in block_nums]
    if actual_sizes != expected_sizes:
        issues.append({
            "category": "ブロック均等割り",
            "detail": "実際のブロックサイズ {} が均等分割の期待値 {} と一致しません".format(
                actual_sizes, expected_sizes),
        })

    for idx in range(1, len(block_nums)):
        prev_block = blocks[block_nums[idx - 1]]
        cur_block = blocks[block_nums[idx]]
        prev_last = max(prev_block, key=lambda t: t["order"])
        cur_first = min(cur_block, key=lambda t: t["order"])
        if prev_last["start"] is None or prev_last["dur_sec"] is None or cur_first["start"] is None:
            continue
        break_start = prev_last["start"] + timedelta(seconds=prev_last["dur_sec"])
        expected_break_end = round_up_15(break_start + timedelta(minutes=MIN_BREAK_MINUTES))
        actual_break_end = cur_first["start"]
        if actual_break_end != expected_break_end:
            issues.append({
                "category": "ブロック間休憩",
                "detail": "ブロック{}→{}: 期待される開始時刻 {} に対し実際は {}".format(
                    block_nums[idx - 1], block_nums[idx],
                    expected_break_end.strftime("%H:%M:%S"), actual_break_end.strftime("%H:%M:%S")),
            })
        actual_break_min = (actual_break_end - break_start).total_seconds() / 60
        if actual_break_min < MIN_BREAK_MINUTES - 1e-6:
            issues.append({
                "category": "ブロック間休憩",
                "detail": "ブロック{}→{}: 休憩が{:.1f}分しかなく最低{}分を下回っています".format(
                    block_nums[idx - 1], block_nums[idx], actual_break_min, MIN_BREAK_MINUTES),
            })

    for b in block_nums:
        members = sorted(blocks[b], key=lambda t: t["order"])
        for i in range(len(members) - 1):
            cur, nxt = members[i], members[i + 1]
            if cur["start"] is None or cur["dur_sec"] is None or nxt["start"] is None:
                continue
            expected_next_start = cur["start"] + timedelta(seconds=cur["dur_sec"] + TEAM_INTERVAL_SEC)
            if nxt["start"] != expected_next_start:
                diff = (nxt["start"] - expected_next_start).total_seconds()
                issues.append({
                    "category": "チーム間インターバル",
                    "detail": "{} → {}: 期待される開始時刻との差 {:+.0f}秒".format(
                        cur["name"], nxt["name"], diff),
                })
    return issues


def check_preferences(teams, pref4_rows, order_index):
    """Sheet4の原文を独自解釈し、Sheet1の実データから独自に達成判定する。"""
    n = len(teams)
    by_name = {t["name"]: t for t in teams}
    block_lookup = {}
    for t in teams:
        block_lookup[t["name"]] = t["block"]

    rows = []
    for name, raw in pref4_rows.items():
        pref = reinterpret_pref(raw)
        if pref is None:
            rows.append({
                "name": name, "raw": raw, "our_interpretation": "(自動判定不能: 手動確認推奨)",
                "actual": "-", "judge": "要手動確認",
            })
            continue
        t = by_name.get(name)
        if t is None:
            continue
        i = order_index.get(name)
        ok = pref_ok(pref, i, n, t["start"], block_lookup.get(name))
        actual_desc = ""
        if pref["type"] in ("first", "second", "early", "late"):
            actual_desc = "出演順 {}/{}".format(i + 1, n)
        elif pref["type"] in ("before", "after") and t["start"] is not None:
            actual_desc = "{}開始".format(t["start"].strftime("%H:%M"))
        elif pref["type"] == "block":
            actual_desc = "{}部".format(block_lookup.get(name))
        judge = "要手動確認" if ok is None else ("OK" if ok else "要確認")
        rows.append({
            "name": name, "raw": raw,
            "our_interpretation": _pref_label(pref),
            "actual": actual_desc, "judge": judge,
        })
    rows.sort(key=lambda r: r["name"])
    return rows


def _pref_label(pref):
    t = pref["type"]
    return {
        "first": "前半希望", "second": "後半希望",
        "early": "できるだけ早め希望", "late": "できるだけ遅め希望",
        "before": "{}までに出演希望".format(pref.get("time", "?")),
        "after": "{}以降に出演希望".format(pref.get("time", "?")),
        "block": "{}部指定希望".format(pref.get("block", "?")),
    }.get(t, t)


def build_expected_remark_categories(teams, shared_rows, similarity_rows, pref_rows):
    """各チームについて、独自再計算の結果として本来つくはずの警告カテゴリ集合を組み立てる。"""
    expected = {t["name"]: {"warn": set(), "note": set()} for t in teams}
    for r in shared_rows:
        if r["judge"] == "要確認":
            expected[r["a"]]["warn"].add("掛け持ち間隔不足")
            expected[r["b"]]["warn"].add("掛け持ち間隔不足")
        elif r["judge"] == "許容(40分以上)":
            expected[r["a"]]["note"].add("掛け持ち間隔目安未達")
            expected[r["b"]]["note"].add("掛け持ち間隔目安未達")
    for r in similarity_rows:
        if r["judge"] == "要確認":
            key = "曲の連続" if r["type"] == "曲" else "アーティストの連続"
            expected[r["a"]]["warn"].add(key)
            expected[r["b"]]["warn"].add(key)
    for r in pref_rows:
        if r["judge"] == "要確認":
            expected[r["name"]]["note"].add("希望時間帯未達")
    return expected


REMARK_KEYWORDS = {
    "掛け持ち間隔不足": ("掛け持ち間隔不足", "warn"),
    "掛け持ち間隔目安未達": ("掛け持ち間隔が目安未達", "note"),
    "曲の連続": ("曲の連続", "warn"),
    "アーティストの連続": ("アーティストの連続", "warn"),
    "希望時間帯未達": ("希望時間帯未達", "note"),
}


def check_remark_consistency(teams, expected):
    rows = []
    for t in teams:
        name = t["name"]
        exp = expected.get(name, {"warn": set(), "note": set()})
        exp_severity = "warn" if exp["warn"] else ("note" if exp["note"] else "none")

        actual_fill = t["fill_rgb"]
        if actual_fill == WARN_FILL_RGB:
            actual_severity = "warn"
        elif actual_fill == NOTE_FILL_RGB:
            actual_severity = "note"
        else:
            actual_severity = "none"

        missing_in_remark = []
        for cat, (kw, _) in REMARK_KEYWORDS.items():
            expected_present = cat in exp["warn"] or cat in exp["note"]
            actually_present = kw in t["remark_text"]
            if expected_present and not actually_present:
                missing_in_remark.append(cat + "(見逃し)")
            elif actually_present and not expected_present:
                missing_in_remark.append(cat + "(過剰警告?)")

        color_mismatch = exp_severity != actual_severity
        if color_mismatch or missing_in_remark:
            rows.append({
                "name": name,
                "expected_severity": exp_severity,
                "actual_severity": actual_severity,
                "color_mismatch": color_mismatch,
                "issues": "; ".join(missing_in_remark) if missing_in_remark else "",
                "remark_text": t["remark_text"],
            })
    return rows


# ── Sheet2/3/4 自己申告の読み込み（存在すれば突き合わせに使う） ────────────

def read_self_report_sheet2(wb):
    if "掛け持ちチェック" not in wb.sheetnames:
        return {}
    ws = wb["掛け持ちチェック"]
    out = {}
    for r in range(2, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        judge = ws.cell(r, 5).value
        if a and b:
            out[frozenset([str(a), str(b)])] = judge
    return out


def read_self_report_sheet3(wb):
    if "曲・アーティスト重複チェック" not in wb.sheetnames:
        return {}
    ws = wb["曲・アーティスト重複チェック"]
    out = {}
    for r in range(2, ws.max_row + 1):
        typ, a, b = ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 3).value
        judge = ws.cell(r, 5).value
        if a and b:
            out[(typ, frozenset([str(a), str(b)]))] = judge
    return out


def read_self_report_sheet4(wb):
    if "希望時間帯チェック" not in wb.sheetnames:
        return {}
    ws = wb["希望時間帯チェック"]
    out = {}
    for r in range(2, ws.max_row + 1):
        name, raw, judge = ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 5).value
        if name:
            out[str(name)] = {"raw": raw, "judge": judge}
    return out


# ── レポート出力 ────────────────────────────────────────────────────────

def write_summary(wb, stats):
    ws = wb.create_sheet("DCサマリー")
    apply_hdr(ws, 1, ["項目", "件数/内容"])
    for k, v in stats:
        append_row(ws, [k, v])
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 70


def write_shared_sheet(wb, rows, self_report):
    ws = wb.create_sheet("DC_掛け持ち")
    headers = ["チームA", "チームB", "実際の間隔(独自再計算)", "判定(独自)", "生成側の判定(Sheet2)", "食い違い"]
    apply_hdr(ws, 1, headers)
    for r in rows:
        self_judge = self_report.get(frozenset([r["a"], r["b"]]), "(Sheet2なし)")
        mismatch = (self_judge != "(Sheet2なし)") and (self_judge != r["judge"])
        append_row(ws, [r["a"], r["b"], fmt_gap(r["gap_sec"]), r["judge"], self_judge,
                         "★食い違い" if mismatch else ""], highlight=mismatch)
    widths = [18, 18, 20, 16, 20, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_similarity_sheet(wb, rows, self_report):
    ws = wb.create_sheet("DC_曲アーティスト")
    headers = ["種別", "チームA", "チームB", "間に挟まる組数(独自再計算)", "判定(独自)", "生成側の判定(Sheet3)", "食い違い"]
    apply_hdr(ws, 1, headers)
    for r in rows:
        key = (r["type"], frozenset([r["a"], r["b"]]))
        self_judge = self_report.get(key, "(Sheet3なし)")
        mismatch = (self_judge != "(Sheet3なし)") and (self_judge != r["judge"])
        append_row(ws, [r["type"], r["a"], r["b"], r["gap"], r["judge"], self_judge,
                         "★食い違い" if mismatch else ""], highlight=mismatch)
    widths = [12, 18, 18, 22, 16, 20, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_pref_sheet(wb, rows, self_report):
    ws = wb.create_sheet("DC_希望時間帯")
    headers = ["チーム名", "原文(Sheet4)", "独自の解釈", "独自の実際結果", "判定(独自)",
               "生成側の判定(Sheet4)", "食い違い"]
    apply_hdr(ws, 1, headers)
    for r in rows:
        self_judge = self_report.get(r["name"], {}).get("judge", "(Sheet4なし)")
        mismatch = (self_judge != "(Sheet4なし)") and (self_judge != r["judge"]) and r["judge"] != "要手動確認"
        append_row(ws, [r["name"], r["raw"], r["our_interpretation"], r["actual"], r["judge"],
                         self_judge, "★食い違い" if mismatch else ""], highlight=mismatch)
    widths = [18, 26, 22, 20, 14, 20, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_block_sheet(wb, issues):
    ws = wb.create_sheet("DC_ブロック構成")
    apply_hdr(ws, 1, ["カテゴリ", "内容"])
    for it in issues:
        append_row(ws, [it["category"], it["detail"]], highlight=True)
    if not issues:
        append_row(ws, ["OK", "ブロック均等割り・休憩丸め・チーム間インターバルに問題は見つかりませんでした"])
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 80


def write_remark_sheet(wb, rows):
    ws = wb.create_sheet("DC_備考差異")
    headers = ["チーム名", "期待される色(独自)", "実際の色(Sheet1)", "色の食い違い",
               "見逃し/過剰警告", "実際の備考欄テキスト"]
    apply_hdr(ws, 1, headers)
    for r in rows:
        append_row(ws, [r["name"], r["expected_severity"], r["actual_severity"],
                         "★" if r["color_mismatch"] else "", r["issues"], r["remark_text"]],
                    highlight=True)
    if not rows:
        append_row(ws, ["OK", "-", "-", "", "全チームで備考欄・背景色と独自再計算結果が一致しています", "-"])
    widths = [18, 16, 16, 12, 30, 50]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_anomaly_sheet(wb, teams, unresolved_shared):
    ws = wb.create_sheet("DC_異常値")
    apply_hdr(ws, 1, ["チーム名", "内容"])
    any_row = False
    for t in teams:
        if t["song_cell_suspect"]:
            append_row(ws, [t["name"], "曲名セルが数式として残っている疑いがあります（値が消えている可能性）"],
                        highlight=True)
            any_row = True
        if t["artist_cell_suspect"]:
            append_row(ws, [t["name"], "アーティスト名セルが数式として残っている疑いがあります（値が消えている可能性）"],
                        highlight=True)
            any_row = True
        if not str(t["song"] or "").strip():
            append_row(ws, [t["name"], "曲名が空欄です"], highlight=True)
            any_row = True
        if not str(t["artist"] or "").strip():
            append_row(ws, [t["name"], "アーティスト名が空欄です"], highlight=True)
            any_row = True
        if t["start"] is None or t["dur_sec"] is None:
            append_row(ws, [t["name"], "出演開始時間または出演時間が読み取れませんでした"], highlight=True)
            any_row = True
    for name, other in unresolved_shared:
        append_row(ws, [name, "掛け持ち先チーム「{}」がセットリスト内のチーム名と一致しません（表記ゆれの疑い）".format(other)],
                    highlight=True)
        any_row = True
    if not any_row:
        append_row(ws, ["OK", "数式化・空欄・掛け持ち先名不一致などの異常値は見つかりませんでした"])
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 70


# ── メイン ──────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="create-setlistが生成したセットリストを独立実装で再検証する")
    ap.add_argument("--input", required=True, help="検証対象のセットリストExcel（create-setlist出力）")
    ap.add_argument("--output", help="検証結果を追記したExcelの出力先（省略時は <input>_checked.xlsx）")
    args = ap.parse_args()

    wb = load_workbook(args.input, data_only=False)
    if "セットリスト" not in wb.sheetnames:
        raise SystemExit("入力ファイルに 'セットリスト' シートが見つかりません。create-setlist の出力形式ではない可能性があります。")
    ws1 = wb["セットリスト"]

    teams = load_sheet1(ws1)
    if not teams:
        raise SystemExit("セットリストシートからチーム行を読み取れませんでした。")

    by_name = {t["name"]: t for t in teams}
    order_index = {t["name"]: t["order"] - 1 for t in teams}

    shared_pairs, unresolved_shared = build_shared_pairs(teams)
    song_pairs = build_similarity_pairs(teams, "song")
    artist_pairs = build_similarity_pairs(teams, "artist")

    shared_rows = check_shared_gaps(teams, by_name, shared_pairs)
    similarity_rows = check_similarity(teams, order_index, song_pairs, artist_pairs)
    block_issues = check_blocks(teams)

    pref4_self = read_self_report_sheet4(wb)
    pref4_raw = {name: info.get("raw") for name, info in pref4_self.items()}
    pref_rows = check_preferences(teams, pref4_raw, order_index)

    expected_categories = build_expected_remark_categories(teams, shared_rows, similarity_rows, pref_rows)
    remark_mismatches = check_remark_consistency(teams, expected_categories)

    self_report2 = read_self_report_sheet2(wb)
    self_report3 = read_self_report_sheet3(wb)

    n_warn_shared = sum(1 for r in shared_rows if r["judge"] == "要確認")
    n_note_shared = sum(1 for r in shared_rows if r["judge"] == "許容(40分以上)")
    n_warn_sim = sum(1 for r in similarity_rows if r["judge"] == "要確認")
    n_warn_pref = sum(1 for r in pref_rows if r["judge"] == "要確認")
    n_manual_pref = sum(1 for r in pref_rows if r["judge"] == "要手動確認")

    n_shared_mismatch = sum(
        1 for r in shared_rows
        if frozenset([r["a"], r["b"]]) in self_report2 and self_report2[frozenset([r["a"], r["b"]])] != r["judge"]
    )
    n_sim_mismatch = sum(
        1 for r in similarity_rows
        if (r["type"], frozenset([r["a"], r["b"]])) in self_report3
        and self_report3[(r["type"], frozenset([r["a"], r["b"]]))] != r["judge"]
    )

    stats = [
        ("チーム数", len(teams)),
        ("掛け持ちペア数", len(shared_pairs)),
        ("掛け持ち間隔: 違反(要確認, <40分)", n_warn_shared),
        ("掛け持ち間隔: 許容(40分以上1時間未満)", n_note_shared),
        ("曲・アーティスト連続: 違反(要確認)", n_warn_sim),
        ("希望時間帯: 未達(要確認)", n_warn_pref),
        ("希望時間帯: 自動判定不能(要手動確認)", n_manual_pref),
        ("ブロック構成・休憩・インターバルの問題件数", len(block_issues)),
        ("備考欄/背景色の食い違い(チーム数)", len(remark_mismatches)),
        ("Sheet2(掛け持ち自己申告)との判定不一致", n_shared_mismatch),
        ("Sheet3(曲/アーティスト自己申告)との判定不一致", n_sim_mismatch),
        ("掛け持ち先チーム名が解決できないペア", len(unresolved_shared)),
    ]

    for name in ["DCサマリー", "DC_掛け持ち", "DC_曲アーティスト", "DC_希望時間帯",
                 "DC_ブロック構成", "DC_備考差異", "DC_異常値"]:
        if name in wb.sheetnames:
            del wb[name]

    write_summary(wb, stats)
    write_shared_sheet(wb, shared_rows, self_report2)
    write_similarity_sheet(wb, similarity_rows, self_report3)
    write_pref_sheet(wb, pref_rows, pref4_self)
    write_block_sheet(wb, block_issues)
    write_remark_sheet(wb, remark_mismatches)
    write_anomaly_sheet(wb, teams, unresolved_shared)

    out_path = args.output or re.sub(r"\.xlsx$", "", args.input) + "_checked.xlsx"
    wb.save(out_path)

    print("独立検証が完了しました: {}".format(out_path))
    for k, v in stats:
        print("  {}: {}".format(k, v))
    total_flags = (n_warn_shared + n_warn_sim + n_warn_pref + len(block_issues)
                   + len(remark_mismatches) + n_shared_mismatch + n_sim_mismatch)
    print("QUALITY_SUMMARY: flags={} manual_review={}".format(total_flags, n_manual_pref))


if __name__ == "__main__":
    main()
