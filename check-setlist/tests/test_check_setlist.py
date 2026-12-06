# -*- coding: utf-8 -*-
"""check_setlist.py のテスト。

create-setlist の出力形式を模したExcelをテスト内で組み立て（生成スクリプトには依存しない）、
わざとルール違反・自己申告の食い違いを仕込んで、検証側が検出できるかを確認する。

実行: python3 -m pytest check-setlist/tests -q
"""
import os
import sys
from datetime import datetime, timedelta

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))
import check_setlist as cs  # noqa: E402

WARN = PatternFill("solid", start_color="FFF2CC")
NOTE = PatternFill("solid", start_color="E8F4FD")
HEAD = ["出演順", "ブロック内番号", "出演開始時間", "チーム名", "受付番号", "曲名", "アーティスト名",
        "出演時間", "入りはけ時間", "掛け持ちチーム1", "掛け持ちチーム2", "備考"]


def schedule(durs, n_blocks, start="13:00"):
    """仕様どおりの開始時刻を計算する（テスト用の素朴な実装）。"""
    n = len(durs)
    base, extra = divmod(n, n_blocks)
    sizes = [base + (1 if b < extra else 0) for b in range(n_blocks)]
    cur = datetime.strptime(start, "%H:%M")
    out, i = [], 0
    for b, size in enumerate(sizes):
        if b > 0:
            cur = cs.round_up_15(cur + timedelta(minutes=10))  # cur は「前の終了+30秒」
        for k in range(size):
            out.append((b + 1, k + 1, cur))
            cur = cur + timedelta(seconds=durs[i] + 30)
            i += 1
    return out


def fmt_dur(sec):
    return "{}:{:02d}".format(sec // 60, sec % 60)


def make_teams(n=8):
    return [{"name": "T{}".format(i + 1), "song": "Song{}".format(i + 1), "artist": "Art{}".format(i + 1),
             "dur": 240, "shared": [], "remark": "", "fill": None} for i in range(n)]


def build(path, teams, n_blocks=4, start="13:00", sheet2=None, sheet3=None, sheet4=None, times=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "セットリスト"
    ws.append(HEAD)
    sched = schedule([t["dur"] for t in teams], n_blocks, start)
    prev_block = 1
    for i, (t, (b, k, st)) in enumerate(zip(teams, sched)):
        if b != prev_block:
            ws.append(HEAD)  # ブロックヘッダー行
            prev_block = b
        st_text = times[i] if times else st.strftime("%H:%M:%S")
        sh = t["shared"] + [""] * (2 - len(t["shared"]))
        ws.append([i + 1, "{}-{}".format(b, k), st_text, t["name"], i + 1, t["song"], t["artist"],
                   fmt_dur(t["dur"]), "0:30"] + sh + [t["remark"]])
        r = ws.max_row
        for c in (5, 6, 7):
            v = ws.cell(r, c + 1).value
            if isinstance(v, str) and v[:1] in "=+-@":
                ws.cell(r, c + 1).data_type = "s"
        if t["fill"] is not None:
            for c in range(1, len(HEAD) + 1):
                ws.cell(r, c).fill = t["fill"]
    if sheet2 is not None:
        s = wb.create_sheet("掛け持ちチェック")
        s.append(["チームA", "チームB", "実際の間隔", "目安/最低", "判定"])
        for row in sheet2:
            s.append(row)
    if sheet3 is not None:
        s = wb.create_sheet("曲・アーティスト重複チェック")
        s.append(["種別", "チームA", "チームB", "間に挟まる組数", "判定"])
        for row in sheet3:
            s.append(row)
    if sheet4 is not None:
        s = wb.create_sheet("希望時間帯チェック")
        s.append(["チーム名", "希望時間帯（原文）", "解釈した制約", "実際の結果", "判定"])
        for row in sheet4:
            s.append(row)
    wb.save(path)
    return sched


def run(tmp_path, **kw):
    p = str(tmp_path / "in.xlsx")
    build(p, **kw)
    out, stats, flags, manual = cs.run(p, str(tmp_path / "out.xlsx"))
    return dict((label, v) for label, v, _ in stats), flags, manual, load_workbook(out)


def rows(wb, sheet):
    return [r for r in wb[sheet].iter_rows(min_row=2, values_only=True)]


# ── 正常系 ──────────────────────────────────────────────

def test_clean_setlist_has_no_flags(tmp_path):
    stats, flags, manual, _ = run(tmp_path, teams=make_teams())
    assert flags == 0 and manual == 0


def test_shared_pair_ok_and_self_report_matches(tmp_path):
    teams = make_teams()
    teams[0]["shared"] = ["T8"]
    # T1(13:00開始) と T8 の間隔を計算して Sheet2 に正しく書く
    p = str(tmp_path / "probe.xlsx")
    sched = build(p, teams=teams)
    gap = int((sched[7][2] - (sched[0][2] + timedelta(seconds=240))).total_seconds())
    judge = cs.judge_shared(gap)
    if judge == "許容(40分以上)":
        teams[0]["remark"] = "掛け持ち間隔が目安未達: T8との間隔が{}（…）".format(timedelta(seconds=gap))
        teams[7]["remark"] = "掛け持ち間隔が目安未達: T1との間隔が{}（…）".format(timedelta(seconds=gap))
        teams[0]["fill"] = teams[7]["fill"] = NOTE
    elif judge == "要確認":
        teams[0]["remark"] = "掛け持ち間隔不足: T8との間隔が{}（…）".format(timedelta(seconds=gap))
        teams[7]["remark"] = "掛け持ち間隔不足: T1との間隔が{}（…）".format(timedelta(seconds=gap))
        teams[0]["fill"] = teams[7]["fill"] = WARN
    stats, flags, _, _ = run(tmp_path, teams=teams,
                             sheet2=[["T8", "T1", str(timedelta(seconds=gap)), "1時間 / 40分", judge]])
    assert stats["Sheet2(掛け持ち自己申告)との食い違い"] == 0
    assert stats["備考欄/背景色の食い違い(チーム数)"] == 0


# ── 掛け持ち ────────────────────────────────────────────

def test_shared_violation_missed_in_remark_is_flagged(tmp_path):
    teams = make_teams()
    teams[0]["shared"] = ["T2"]  # 隣接 → 30秒間隔で違反
    stats, flags, _, wb = run(tmp_path, teams=teams,
                              sheet2=[["T1", "T2", "0:00:30", "1時間 / 40分", "要確認"]])
    assert stats["掛け持ち間隔: 違反(要確認, 40分未満)"] == 1
    assert stats["備考欄/背景色の食い違い(チーム数)"] == 2  # T1, T2 とも備考・色なし
    assert stats["Sheet2(掛け持ち自己申告)との食い違い"] == 0
    issues = {r[0]: r[4] for r in rows(wb, "DC_備考差異")}
    assert "見逃し: 掛け持ち間隔不足(T2)" in issues["T1"]


def test_sheet2_wrong_judge_and_missing_pair(tmp_path):
    teams = make_teams()
    teams[0]["shared"] = ["T2"]
    teams[2]["shared"] = ["T3x"]  # 解決できない掛け持ち先
    for i in (0, 1):
        teams[i]["fill"] = WARN
    teams[0]["remark"] = "掛け持ち間隔不足: T2との間隔が0:00:30（目安:1時間、最低:40分）"
    teams[1]["remark"] = "掛け持ち間隔不足: T1との間隔が0:00:30（目安:1時間、最低:40分）"
    stats, _, _, wb = run(tmp_path, teams=teams,
                          sheet2=[["T1", "T2", "1:10:00", "1時間 / 40分", "OK"],  # 判定・間隔とも誤り
                                  ["T5", "T6", "0:00:30", "1時間 / 40分", "要確認"]])  # Sheet1に無いペア
    assert stats["Sheet2(掛け持ち自己申告)との食い違い"] == 2
    assert stats["備考欄/背景色の食い違い(チーム数)"] == 0
    assert any("T3x" in r[2] for r in rows(wb, "DC_異常値"))


def test_remark_with_wrong_partner(tmp_path):
    teams = make_teams()
    teams[0]["shared"] = ["T2"]
    teams[0]["fill"] = teams[1]["fill"] = WARN
    teams[0]["remark"] = "掛け持ち間隔不足: T5との間隔が0:00:30（目安:1時間、最低:40分）"  # 相手が違う
    teams[1]["remark"] = "掛け持ち間隔不足: T1との間隔が0:00:30（目安:1時間、最低:40分）"
    stats, _, _, wb = run(tmp_path, teams=teams)
    issues = {r[0]: r[4] for r in rows(wb, "DC_備考差異")}
    assert set(issues) == {"T1"}
    assert "見逃し: 掛け持ち間隔不足(T2)" in issues["T1"]
    assert "過剰警告: 掛け持ち間隔不足(T5)" in issues["T1"]


def test_team_name_prefix_does_not_confuse_partner(tmp_path):
    teams = make_teams(10)
    teams[0]["shared"] = ["T10"]
    teams[0]["remark"] = "掛け持ち間隔が目安未達: T10との間隔が0:50:00（…）"
    stats, _, _, wb = run(tmp_path, teams=teams)
    issues = {r[0]: r[4] for r in rows(wb, "DC_備考差異")}
    assert "過剰警告: 掛け持ち間隔が目安未達(T1)" not in issues.get("T1", "")


# ── 曲・アーティスト ─────────────────────────────────────

def test_similarity_violation_and_sheet3(tmp_path):
    teams = make_teams()
    teams[3]["song"] = "Song1"  # T1 と T4: 間に2組 → OK
    teams[1]["artist"] = "Art1"  # T1 と T2: 間に0組 → 違反
    teams[0]["fill"] = teams[1]["fill"] = WARN
    teams[0]["remark"] = "アーティストの連続: T2との間が0組（最低2組空け）"
    teams[1]["remark"] = "アーティストの連続: T1との間が0組（最低2組空け）"
    stats, flags, _, _ = run(tmp_path, teams=teams,
                             sheet3=[["曲", "T1", "T4", 2, "OK"], ["アーティスト", "T2", "T1", 0, "OK"]])
    assert stats["曲・アーティスト連続: 違反(要確認)"] == 1
    assert stats["Sheet3(曲/アーティスト自己申告)との食い違い"] == 1  # アーティストの判定が誤り
    assert stats["備考欄/背景色の食い違い(チーム数)"] == 0


# ── ブロック・休憩・インターバル ─────────────────────────

def test_break_off_grid_and_interval_errors(tmp_path):
    teams = make_teams()
    p = str(tmp_path / "probe.xlsx")
    sched = build(p, teams=teams)
    times = [st.strftime("%H:%M:%S") for _, _, st in sched]
    times[2] = (sched[2][2] + timedelta(minutes=7)).strftime("%H:%M:%S")  # 3番目=ブロック2先頭、15分刻みから外す
    times[1] = (sched[1][2] + timedelta(seconds=45)).strftime("%H:%M:%S")  # インターバルずれ
    stats, _, _, wb = run(tmp_path, teams=teams, times=times)
    cats = [r[0] for r in rows(wb, "DC_ブロック構成") if r[1] == "違反"]
    assert "ブロック間休憩" in cats and "チーム間インターバル" in cats


def test_break_counted_from_end_plus_interval_is_not_violation(tmp_path):
    # 1組目が13:19:45に終わる → 終了+10分=13:29:45(→13:30) / 終了+30秒+10分=13:30:15(→13:45)
    teams = make_teams(4)
    teams[0]["dur"] = 1185
    stats, flags, _, _ = run(tmp_path, teams=teams)
    assert flags == 0
    assert stats["ブロック構成・休憩・インターバル: 参考"] == 1


def test_uneven_blocks(tmp_path):
    teams = make_teams(10)
    p = str(tmp_path / "in.xlsx")
    build(p, teams=teams)  # 3,3,2,2
    wb = load_workbook(p)
    ws = wb["セットリスト"]
    # 4番目のチーム(ブロック2の先頭)をブロック1の4番目に書き換える
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == 4:
            ws.cell(r, 2).value = "1-4"
    wb.save(p)
    _, stats, flags, _ = cs.run(p, str(tmp_path / "o.xlsx"))
    labels = dict((l, v) for l, v, _ in stats)
    assert labels["ブロック構成・休憩・インターバル: 違反"] >= 1


def test_midnight_rollover(tmp_path):
    teams = make_teams(4)
    stats, flags, _, _ = run(tmp_path, teams=teams, start="23:50", n_blocks=1)
    assert stats["ブロック構成・休憩・インターバル: 違反"] == 0
    assert flags == 0


# ── 希望時間帯 ──────────────────────────────────────────

def test_pref_self_report_wrong(tmp_path):
    teams = make_teams()
    stats, flags, manual, wb = run(tmp_path, teams=teams,
                                   sheet4=[["T8", "前半がいい", "前半希望", "前半（8/8番目）", "OK"]])
    # 実際は8/8で未達なのに生成側はOKと申告 → 食い違い。備考にも未達がない → 見逃し
    assert stats["Sheet4(希望時間帯自己申告)との達成判定の食い違い"] == 1
    assert stats["備考欄/背景色の食い違い(チーム数)"] == 1


def test_pref_interpretation_differs_goes_to_manual(tmp_path):
    teams = make_teams()
    teams[0]["remark"] = "希望時間帯未達（原文:「遅めがいい」）: 出演順1/8（前半寄り）"
    teams[0]["fill"] = NOTE
    stats, flags, manual, wb = run(tmp_path, teams=teams,
                                   sheet4=[["T1", "遅めがいい", "できるだけ遅め希望", "出演順1/8", "要確認"],
                                           ["T2", "16時半以降", "16:00以降に出演希望", "13:04開始", "要確認"]])
    assert stats["備考欄/背景色の食い違い(チーム数)"] == 1  # T2: 生成側の解釈では未達なのに備考なし
    r = {x[0]: x for x in rows(wb, "DC_希望時間帯")}
    assert r["T1"][4] == "一致"
    assert r["T2"][4].startswith("要手動確認")
    assert r["T2"][3] == "16:30以降に出演希望"
    assert manual >= 1


def test_pref_finish_time_checked_against_end(tmp_path):
    teams = make_teams(4)
    teams[0]["dur"] = 600  # 13:00〜13:10
    stats, flags, manual, wb = run(tmp_path, teams=teams, n_blocks=1,
                                   sheet4=[["T1", "13時5分までに終わりたい", "13:05までに出演希望", "13:00開始", "OK"]])
    r = rows(wb, "DC_希望時間帯")[0]
    assert r[6] == "OK"  # 生成側の解釈（開始時刻）では達成
    assert "出演終了" in r[9]
    assert manual == 1


def test_pref_unknown_text_is_manual_not_flag(tmp_path):
    teams = make_teams()
    stats, flags, manual, wb = run(tmp_path, teams=teams,
                                   sheet4=[["T1", "メンバーの都合次第", "前半希望", "前半（1/8番目）", "OK"]])
    assert flags == 0 and manual == 1


# ── 異常値 ──────────────────────────────────────────────

def test_anomalies_duplicate_name_and_formula(tmp_path):
    teams = make_teams()
    teams[3]["name"] = "T1"
    p = str(tmp_path / "in.xlsx")
    build(p, teams=teams)
    wb = load_workbook(p)
    ws = wb["セットリスト"]
    ws.cell(2, 7).value = "=LOVE"  # 数式として保存されてしまったケース
    wb.save(p)
    _, stats, flags, _ = cs.run(p, str(tmp_path / "o.xlsx"))
    out = load_workbook(str(tmp_path / "o.xlsx"))
    msgs = " ".join(r[2] for r in rows(out, "DC_異常値"))
    assert "重複" in msgs and "数式" in msgs
    assert flags >= 2


def test_formula_like_value_written_as_string_is_ok(tmp_path):
    teams = make_teams()
    teams[0]["artist"] = "=LOVE"
    stats, flags, _, _ = run(tmp_path, teams=teams)
    assert flags == 0


# ── 解釈ユーティリティ ───────────────────────────────────

@pytest.mark.parametrize("text,expected", [
    ("前半がいい", {"type": "first"}),
    ("後半で", {"type": "second"}),
    ("なるべく早い時間がいい", {"type": "early"}),
    ("最後の方でOK", {"type": "late"}),
    ("16時以降がいい", {"type": "after", "time": "16:00"}),
    ("１６時半以降", {"type": "after", "time": "16:30"}),
    ("午後4時以降", {"type": "after", "time": "16:00"}),
    ("14時半より前がいい", {"type": "before", "time": "14:30", "end": False}),
    ("15時までに終わりたい", {"type": "before", "time": "15:00", "end": True}),
    ("2部がいい", {"type": "block", "block": 2}),
    ("三部希望", {"type": "block", "block": 3}),
    ("特になし", None),
])
def test_reinterpret_pref(text, expected):
    assert cs.reinterpret_pref(text) == expected


def test_generator_label_roundtrip():
    for pref in ({"type": "first"}, {"type": "late"}, {"type": "before", "time": "15:00"},
                 {"type": "after", "time": "09:30"}, {"type": "block", "block": 3}):
        assert cs.parse_generator_label(cs.pref_label(pref)) == pref


def test_missing_sheet3_with_pairs_is_flagged(tmp_path):
    teams = make_teams()
    teams[4]["song"] = "Ｓｏｎｇ１"  # 全角。正規化すると T1 と同じ曲（間に3組 → OK）
    stats, flags, _, wb = run(tmp_path, teams=teams)
    assert stats["Sheet3(曲/アーティスト自己申告)との食い違い"] == 1
    assert rows(wb, "DC_曲アーティスト")[0][5] == "(Sheet3なし)"
