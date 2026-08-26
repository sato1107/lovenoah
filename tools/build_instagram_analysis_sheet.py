# -*- coding: utf-8 -*-
"""Instagram アカウント分析シート（スプレッドシート用）を生成するスクリプト。

出力: instagram_account_analysis.xlsx
  - 投稿分析      : 1投稿1行。Instagramインサイト（2025年以降の新UI）の項目に対応
  - 月間サマリー  : 投稿分析から月ごとに自動集計
  - アカウント推移: 週次のフォロワー・アクション推移
  - 記入マニュアル: どの数値をアプリのどこから取るかの対応表

Google スプレッドシートへは、この xlsx をインポートすればそのまま使えます。
"""

from datetime import date

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "Arial"

# ---- 配色 ------------------------------------------------------------------
C_GROUP = "1F3864"   # グループ見出し（濃紺）
C_INPUT = "2E75B6"   # 手入力列の見出し（青）
C_AUTO = "ED7D31"    # 自動計算列の見出し（オレンジ）
C_INPUT_BG = "DEEBF7"
C_AUTO_BG = "FCE4D6"
C_EXAMPLE = "808080"
C_RED = "C00000"

thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

FIRST_ROW = 5          # 入力開始行（4行目は記入例）
EXAMPLE_ROW = 4
LAST_ROW = 104         # 100行分の入力欄（足りなくなったら行をコピーして増やす）


def style_header(cell, bg, bold=True, size=10, color="FFFFFF"):
    cell.font = Font(name=FONT, bold=bold, size=size, color=color)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER


# ---------------------------------------------------------------------------
# 投稿分析シートの列定義
#   (グループ, 見出し, 種別, 表示形式, 幅, 記入例, 数式テンプレート)
#   種別: input=手入力 / auto=自動計算
# ---------------------------------------------------------------------------
COLUMNS = [
    ("投稿情報", "投稿日付", "input", "yyyy/mm/dd", 12, date(2026, 8, 7), None),
    ("投稿情報", "曜日", "auto", "@", 6, None,
     '=IF($A{r}="","",CHOOSE(WEEKDAY($A{r}),"日","月","火","水","木","金","土"))'),
    ("投稿情報", "企画・テーマ", "input", "@", 26, "結婚前に家を建てたい彼氏", None),
    ("投稿情報", "形式", "input", "@", 10, "リール", None),
    ("投稿情報", "広告", "input", "@", 7, "なし", None),
    ("投稿情報", "広告費", "input", '"¥"#,##0;;-', 10, 0, None),
    ("投稿情報", "動画尺(秒)", "input", "0", 10, 48, None),
    ("投稿情報", "投稿時フォロワー数", "input", "#,##0", 11, 847, None),
    ("投稿情報", "記入日(投稿1週間後)", "input", "yyyy/mm/dd", 12, date(2026, 8, 14), None),

    ("概要", "①閲覧数", "input", "#,##0", 10, 935, None),
    ("概要", "②閲覧者", "input", "#,##0", 10, 847, None),
    ("概要", "③リピート閲覧", "auto", "#,##0", 11, None,
     '=IF(OR($J{r}="",$K{r}=""),"",IFERROR($J{r}-$K{r},""))'),
    ("概要", "④平均再生時間(秒)", "input", "0.0", 11, 15, None),
    ("概要", "⑤視聴維持率", "auto", "0.0%", 10, None,
     '=IFERROR($M{r}/$G{r},"")'),

    ("閲覧数に影響するもの", "⑥スキップ率", "input", "0.0%", 10, 0.528, None),
    ("閲覧数に影響するもの", "⑦シェア率", "input", "0.0%", 10, 0.0, None),
    ("閲覧数に影響するもの", "⑧いいね率", "input", "0.0%", 10, 0.013, None),
    ("閲覧数に影響するもの", "⑨保存率", "input", "0.0%", 10, 0.0, None),
    ("閲覧数に影響するもの", "⑩再投稿率", "input", "0.0%", 10, 0.0, None),
    ("閲覧数に影響するもの", "⑪コメント率", "input", "0.0%", 10, 0.0, None),

    ("閲覧数の上位のソース", "⑫リールタブ", "input", "0.0%", 10, 0.503, None),
    ("閲覧数の上位のソース", "⑬発見", "input", "0.0%", 10, 0.403, None),
    ("閲覧数の上位のソース", "⑭プロフィール", "input", "0.0%", 10, 0.076, None),
    ("閲覧数の上位のソース", "⑮フィード", "input", "0.0%", 10, 0.015, None),
    ("閲覧数の上位のソース", "⑯その他", "auto", "0.0%", 9, None,
     '=IF(COUNT($U{r}:$X{r})=0,"",MAX(0,1-SUM($U{r}:$X{r})))'),

    ("表示後のアクション", "⑰プロフィールへのアクセス", "input", "#,##0", 12, 31, None),
    ("表示後のアクション", "⑱フォロー数", "input", "#,##0", 10, 2, None),

    ("インタラクション数", "⑲いいね数", "input", "#,##0", 10, 11, None),
    ("インタラクション数", "⑳コメント数", "input", "#,##0", 10, 0, None),
    ("インタラクション数", "㉑再投稿", "input", "#,##0", 9, 0, None),
    ("インタラクション数", "㉒シェア数", "input", "#,##0", 9, "-", None),
    ("インタラクション数", "㉓保存数", "input", "#,##0", 9, 0, None),

    ("オーディエンス", "㉔フォロワー", "input", "0.0%", 10, None, None),
    ("オーディエンス", "㉕フォロワー以外", "input", "0.0%", 10, None, None),

    ("自動計算", "プロフアクセス率", "auto", "0.0%", 11, None,
     '=IFERROR($Z{r}/$J{r},"")'),
    ("自動計算", "フォロー率", "auto", "0.0%", 10, None,
     '=IFERROR($AA{r}/$J{r},"")'),
    ("自動計算", "フォロー転換率", "auto", "0.0%", 11, None,
     '=IFERROR($AA{r}/$Z{r},"")'),
    ("自動計算", "エンゲージメント率", "auto", "0.0%", 11, None,
     '=IFERROR(SUM($AB{r}:$AF{r})/$J{r},"")'),
    ("自動計算", "保存率(実測)", "auto", "0.0%", 10, None,
     '=IFERROR($AF{r}/$J{r},"")'),
    ("自動計算", "フォロワー増減", "auto", "#,##0;-#,##0;-", 10, None,
     '=IF(AND(ISNUMBER($H{r}),ISNUMBER($H{prev})),$H{r}-$H{prev},"")'),
    ("メモ", "気づき・次の改善", "input", "@", 40, "冒頭2秒が弱い。テロップを大きく。", None),
]

# 列見出しに付けるコメント（どこの数値か）
NOTES = {
    "①閲覧数": "インサイト → 概要 → 閲覧数",
    "②閲覧者": "インサイト → 概要 → 閲覧者（ユニーク人数）",
    "④平均再生時間(秒)": "インサイト → 概要 → 平均再生時間。「15秒」なら 15 と入力",
    "⑥スキップ率": "概要 → 閲覧数に影響するもの → スキップ率",
    "⑫リールタブ": "概要 → 閲覧数の上位のソース → [リール]タブ",
    "⑰プロフィールへのアクセス": "エンゲージメント → 表示後のアクション → プロフィールへのアクセス",
    "⑱フォロー数": "エンゲージメント → 表示後のアクション → フォロー数",
    "⑲いいね数": "エンゲージメント → インタラクション数 → 「いいね！」の数",
    "㉒シェア数": "エンゲージメント → インタラクション数 → シェア数。「--」表示のときは - と入力",
    "㉔フォロワー": "オーディエンスタブ → フォロワー / フォロワー以外の比率",
}


def build_post_sheet(wb):
    ws = wb.create_sheet("投稿分析")
    ws.sheet_view.showGridLines = False

    # --- タイトルと凡例 ---
    ws["A1"] = "投稿分析シート"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color=C_GROUP)
    ws["C1"] = "青見出し＝手入力"
    ws["C1"].font = Font(name=FONT, bold=True, size=10, color=C_INPUT)
    ws["E1"] = "オレンジ見出し＝自動計算（触らない）"
    ws["E1"].font = Font(name=FONT, bold=True, size=10, color=C_AUTO)
    ws["J1"] = "投稿日に①〜⑨と投稿情報を、投稿1週間後にインサイト全項目を記入"
    ws["J1"].font = Font(name=FONT, size=10, color=C_RED)

    # --- グループ見出し（2行目）と項目名（3行目） ---
    col = 1
    group_start = 1
    prev_group = COLUMNS[0][0]
    for idx, (group, header, kind, fmt, width, example, formula) in enumerate(COLUMNS, start=1):
        letter = get_column_letter(idx)
        ws.column_dimensions[letter].width = width

        c = ws.cell(row=3, column=idx, value=header)
        style_header(c, C_INPUT if kind == "input" else C_AUTO)
        if header in NOTES:
            c.comment = Comment(NOTES[header], "設定")

        if group != prev_group:
            ws.merge_cells(start_row=2, start_column=group_start, end_row=2, end_column=idx - 1)
            style_header(ws.cell(row=2, column=group_start, value=prev_group), C_GROUP)
            for k in range(group_start, idx):
                ws.cell(row=2, column=k).border = BORDER
            group_start = idx
            prev_group = group
        col = idx
    ws.merge_cells(start_row=2, start_column=group_start, end_row=2, end_column=col)
    style_header(ws.cell(row=2, column=group_start, value=prev_group), C_GROUP)
    for k in range(group_start, col + 1):
        ws.cell(row=2, column=k).border = BORDER
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 42

    n_cols = len(COLUMNS)

    # --- 記入例行 + 入力行 ---
    for row in range(EXAMPLE_ROW, LAST_ROW + 1):
        for idx, (group, header, kind, fmt, width, example, formula) in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=row, column=idx)
            cell.border = BORDER
            cell.number_format = fmt
            cell.alignment = Alignment(
                horizontal="left" if fmt == "@" and width > 20 else "center",
                vertical="center", wrap_text=(width > 20))

            if formula:
                cell.value = formula.format(r=row, prev=row - 1)
                cell.font = Font(name=FONT, size=10, color="000000")
                cell.fill = PatternFill("solid", fgColor=C_AUTO_BG)
            else:
                cell.font = Font(name=FONT, size=10)

            if row == EXAMPLE_ROW:
                if formula is None:
                    cell.value = example
                cell.font = Font(name=FONT, size=10, italic=True, color=C_EXAMPLE)
                if formula is None:
                    cell.fill = PatternFill("solid", fgColor="F2F2F2")

    ex_note = ws.cell(row=EXAMPLE_ROW, column=3)
    ex_note.comment = Comment(
        "この行は記入例です（お送りいただいたインサイトの実数値）。\n"
        "使い始めるときは行ごと削除するか、1本目の投稿で上書きしてください。", "設定")

    # 入力セルは薄い水色（記入例行は除く）
    for row in range(FIRST_ROW, LAST_ROW + 1):
        for idx, (_, _, kind, _, _, _, formula) in enumerate(COLUMNS, start=1):
            if formula is None:
                ws.cell(row=row, column=idx).fill = PatternFill("solid", fgColor="FFFFFF")

    # --- 入力規則 ---
    dv_format = DataValidation(type="list",
                               formula1='"リール,フィード,カルーセル,ストーリーズ"',
                               allow_blank=True, showDropDown=False)
    dv_format.error = "リスト内から選択してください"
    ws.add_data_validation(dv_format)
    dv_format.add(f"D{FIRST_ROW}:D{LAST_ROW}")

    dv_ad = DataValidation(type="list", formula1='"あり,なし"',
                           allow_blank=True, showDropDown=False)
    ws.add_data_validation(dv_ad)
    dv_ad.add(f"E{FIRST_ROW}:E{LAST_ROW}")

    # --- 条件付き書式（伸びている投稿がひと目でわかるように） ---
    for col_letter in ("N", "AI", "AJ", "AL"):
        ws.conditional_formatting.add(
            f"{col_letter}{FIRST_ROW}:{col_letter}{LAST_ROW}",
            ColorScaleRule(start_type="min", start_color="FFFFFF",
                           end_type="max", end_color="A9D08E"))
    ws.conditional_formatting.add(
        f"O{FIRST_ROW}:O{LAST_ROW}",
        ColorScaleRule(start_type="min", start_color="FFFFFF",
                       end_type="max", end_color="F8696B"))
    ws.conditional_formatting.add(
        f"J{FIRST_ROW}:J{LAST_ROW}",
        ColorScaleRule(start_type="min", start_color="FFFFFF",
                       end_type="max", end_color="9BC2E6"))

    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{get_column_letter(n_cols)}{LAST_ROW}"
    return ws


# ---------------------------------------------------------------------------
# 月間サマリー
# ---------------------------------------------------------------------------
# 集計範囲（投稿分析シートのデータ行）。記入例行も含めるので、
# 1本目の投稿で記入例を上書きしてもそのまま集計されます。行を増やしたらここも広げる
R1, R2 = EXAMPLE_ROW, LAST_ROW


def rng(col):
    return f"'投稿分析'!${col}${R1}:${col}${R2}"


SUM_ROWS = [
    ("投稿数", 'COUNTIFS', None, "#,##0"),
    ("総閲覧数", 'SUMIFS', "J", "#,##0"),
    ("総閲覧者数", 'SUMIFS', "K", "#,##0"),
    ("いいね合計", 'SUMIFS', "AB", "#,##0"),
    ("コメント合計", 'SUMIFS', "AC", "#,##0"),
    ("保存合計", 'SUMIFS', "AF", "#,##0"),
    ("シェア合計", 'SUMIFS', "AE", "#,##0"),
    ("プロフィールアクセス合計", 'SUMIFS', "Z", "#,##0"),
    ("フォロー数合計", 'SUMIFS', "AA", "#,##0"),
    ("広告費合計", 'SUMIFS', "F", '"¥"#,##0;;-'),
    ("平均視聴維持率", 'AVERAGEIFS', "N", "0.0%"),
    ("平均スキップ率", 'AVERAGEIFS', "O", "0.0%"),
]


def build_monthly_sheet(wb):
    ws = wb.create_sheet("月間サマリー")
    ws.sheet_view.showGridLines = False

    ws["A1"] = "月間サマリー"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color=C_GROUP)
    ws["D1"] = "対象年 →"
    ws["D1"].font = Font(name=FONT, bold=True, size=10)
    ws["E1"] = 2026
    ws["E1"].font = Font(name=FONT, bold=True, size=11, color="0000FF")
    ws["E1"].fill = PatternFill("solid", fgColor="FFFF00")
    ws["E1"].number_format = "0"
    ws["E1"].alignment = Alignment(horizontal="center")
    ws["E1"].comment = Comment("ここの年を変えると全ての月次集計が切り替わります。", "設定")
    ws["G1"] = "投稿分析シートから自動集計（黄色セル以外は触らない）"
    ws["G1"].font = Font(name=FONT, size=10, color=C_RED)

    ws.column_dimensions["A"].width = 26
    for i in range(2, 15):
        ws.column_dimensions[get_column_letter(i)].width = 11

    style_header(ws.cell(row=3, column=1, value="指標"), C_GROUP)
    for m in range(1, 13):
        col = m + 1
        c = ws.cell(row=3, column=col, value=f"=DATE($E$1,{m},1)")
        c.number_format = "m月"
        style_header(c, C_GROUP)
    style_header(ws.cell(row=3, column=14, value="年間合計"), C_AUTO)

    row = 4
    for label, func, target, fmt in SUM_ROWS:
        c = ws.cell(row=row, column=1, value=label)
        c.font = Font(name=FONT, bold=True, size=10)
        c.fill = PatternFill("solid", fgColor=C_INPUT_BG)
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")

        for m in range(1, 13):
            col = m + 1
            letter = get_column_letter(col)
            date_rng = rng("A")
            cond = f'{date_rng},">="&{letter}$3,{date_rng},"<="&EOMONTH({letter}$3,0)'
            if func == "COUNTIFS":
                formula = f"=COUNTIFS({cond})"
            else:
                formula = f"=IFERROR({func}({rng(target)},{cond}),0)"
            cell = ws.cell(row=row, column=col, value=formula)
            cell.number_format = fmt
            cell.font = Font(name=FONT, size=10)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center")

        total = ws.cell(row=row, column=14)
        if func == "AVERAGEIFS":
            total.value = f"=IFERROR(AVERAGE(B{row}:M{row}),0)"
        else:
            total.value = f"=SUM(B{row}:M{row})"
        total.number_format = fmt
        total.font = Font(name=FONT, bold=True, size=10)
        total.fill = PatternFill("solid", fgColor=C_AUTO_BG)
        total.border = BORDER
        total.alignment = Alignment(horizontal="center")
        row += 1

    # 手入力＋比率行
    manual_row = row
    c = ws.cell(row=manual_row, column=1, value="月末フォロワー数(手入力)")
    c.font = Font(name=FONT, bold=True, size=10)
    c.fill = PatternFill("solid", fgColor="FFFF00")
    c.border = BORDER
    c.alignment = Alignment(horizontal="left", vertical="center")
    for m in range(1, 13):
        cell = ws.cell(row=manual_row, column=m + 1)
        cell.number_format = "#,##0"
        cell.font = Font(name=FONT, size=10, color="0000FF")
        cell.fill = PatternFill("solid", fgColor="FFFF00")
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")
    ws.cell(row=manual_row, column=14).border = BORDER

    row = manual_row + 1
    growth_row = row
    c = ws.cell(row=row, column=1, value="フォロワー増加数")
    c.font = Font(name=FONT, bold=True, size=10)
    c.fill = PatternFill("solid", fgColor=C_AUTO_BG)
    c.border = BORDER
    c.alignment = Alignment(horizontal="left", vertical="center")
    for m in range(1, 13):
        col = m + 1
        letter = get_column_letter(col)
        prev = get_column_letter(col - 1)
        if m == 1:
            formula = ""
        else:
            formula = (f'=IF(OR({letter}{manual_row}="",{prev}{manual_row}=""),"",'
                       f'{letter}{manual_row}-{prev}{manual_row})')
        cell = ws.cell(row=row, column=col, value=formula)
        cell.number_format = "#,##0;-#,##0;-"
        cell.font = Font(name=FONT, size=10)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")
    ws.cell(row=row, column=14).border = BORDER

    def add_ratio(label, numerator_row, denominator_row, fmt="0.00%"):
        nonlocal row
        row += 1
        c = ws.cell(row=row, column=1, value=label)
        c.font = Font(name=FONT, bold=True, size=10, color=C_RED)
        c.fill = PatternFill("solid", fgColor=C_AUTO_BG)
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")
        for m in range(1, 13):
            col = m + 1
            L = get_column_letter(col)
            cell = ws.cell(row=row, column=col,
                           value=f'=IFERROR({L}{numerator_row}/{L}{denominator_row},"")')
            cell.number_format = fmt
            cell.font = Font(name=FONT, size=10)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center")
        total = ws.cell(row=row, column=14,
                        value=f'=IFERROR(N{numerator_row}/N{denominator_row},"")')
        total.number_format = fmt
        total.font = Font(name=FONT, bold=True, size=10)
        total.fill = PatternFill("solid", fgColor=C_AUTO_BG)
        total.border = BORDER
        total.alignment = Alignment(horizontal="center")

    views_row = 5           # 総閲覧数
    profile_row = 11        # プロフィールアクセス合計
    follow_row = 12         # フォロー数合計
    add_ratio("プロフアクセス率(=⑰/①)", profile_row, views_row)
    add_ratio("フォロー率(=⑱/①)", follow_row, views_row)
    add_ratio("フォロー転換率(=⑱/⑰)", follow_row, profile_row)

    note = ws.cell(row=row + 2, column=1,
                   value="※ 各月の集計は「投稿分析」の投稿日付を基準にしています。"
                         "月末フォロワー数だけは各月末にInstagramのプロアカウント画面から手入力してください。")
    note.font = Font(name=FONT, size=9, color="808080")
    ws.freeze_panes = "B4"
    return ws


# ---------------------------------------------------------------------------
# アカウント推移（週次）
# ---------------------------------------------------------------------------
def build_trend_sheet(wb):
    ws = wb.create_sheet("アカウント推移")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "アカウント推移（週次）"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color=C_GROUP)
    ws["D1"] = "毎週同じ曜日にプロアカウントのインサイト（過去7日間）から転記"
    ws["D1"].font = Font(name=FONT, size=10, color=C_RED)

    headers = [
        ("記入日", "input", "yyyy/mm/dd", 12, date(2026, 8, 7)),
        ("フォロワー数", "input", "#,##0", 12, 847),
        ("前週比", "auto", "#,##0;-#,##0;-", 10, None),
        ("投稿数(7日)", "input", "#,##0", 11, 2),
        ("閲覧数(7日)", "input", "#,##0", 12, 1870),
        ("閲覧者(7日)", "input", "#,##0", 12, 1520),
        ("プロフィールアクセス(7日)", "input", "#,##0", 14, 62),
        ("外部リンククリック(7日)", "input", "#,##0", 14, 5),
        ("プロフアクセス率", "auto", "0.00%", 12, None),
        ("CVR(外部タップ/閲覧数)", "auto", "0.00%", 13, None),
        ("今週の気づき・打ち手", "input", "@", 46, "保存される投稿を週1本入れる"),
    ]
    formulas = {
        3: '=IF(AND(ISNUMBER($B{r}),ISNUMBER($B{p})),$B{r}-$B{p},"")',
        9: '=IFERROR($G{r}/$E{r},"")',
        10: '=IFERROR($H{r}/$E{r},"")',
    }

    for idx, (header, kind, fmt, width, example) in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
        c = ws.cell(row=3, column=idx, value=header)
        style_header(c, C_INPUT if kind == "input" else C_AUTO)
    ws.row_dimensions[3].height = 34

    for row in range(4, 60):
        for idx, (header, kind, fmt, width, example) in enumerate(headers, start=1):
            cell = ws.cell(row=row, column=idx)
            cell.border = BORDER
            cell.number_format = fmt
            cell.alignment = Alignment(horizontal="left" if width > 20 else "center",
                                       vertical="center", wrap_text=(width > 20))
            if idx in formulas:
                cell.value = formulas[idx].format(r=row, p=row - 1)
                cell.fill = PatternFill("solid", fgColor=C_AUTO_BG)
                cell.font = Font(name=FONT, size=10)
            elif row == 4:
                cell.value = example
                cell.font = Font(name=FONT, size=10, italic=True, color=C_EXAMPLE)
                cell.fill = PatternFill("solid", fgColor="F2F2F2")
            else:
                cell.font = Font(name=FONT, size=10)
    ws.cell(row=4, column=3).font = Font(name=FONT, size=10, italic=True, color=C_EXAMPLE)
    ws.freeze_panes = "B4"
    return ws


# ---------------------------------------------------------------------------
# 記入マニュアル
# ---------------------------------------------------------------------------
MANUAL = [
    ("投稿日付", "手入力", "投稿した日"),
    ("曜日", "自動", "投稿日付から自動で出ます"),
    ("企画・テーマ", "手入力", "投稿の企画名（例：結婚前に家を建てたい彼氏）"),
    ("形式", "手入力", "リール／フィード／カルーセル／ストーリーズ から選択"),
    ("広告", "手入力", "広告を回したかどうか（あり／なし）"),
    ("広告費", "手入力", "その投稿にかけた広告費"),
    ("動画尺(秒)", "手入力", "インサイト → 概要 → 再生時間グラフの右端の秒数（例：0:48 → 48）"),
    ("投稿時フォロワー数", "手入力", "投稿した時点のフォロワー数"),
    ("記入日(投稿1週間後)", "手入力", "インサイトを転記した日。投稿から1週間後に統一すると比較できます"),
    ("①閲覧数", "手入力", "リール動画のインサイト → 概要 → 閲覧数"),
    ("②閲覧者", "手入力", "概要 → 閲覧者（重複を除いた人数）"),
    ("③リピート閲覧", "自動", "①−②。同じ人が何回も見た回数"),
    ("④平均再生時間(秒)", "手入力", "概要 → 平均再生時間（「15秒」なら 15）"),
    ("⑤視聴維持率", "自動", "④÷動画尺。50%超えが目安"),
    ("⑥スキップ率", "手入力", "概要 → 閲覧数に影響するもの → スキップ率。冒頭の弱さがここに出ます"),
    ("⑦シェア率", "手入力", "概要 → 閲覧数に影響するもの → シェア率"),
    ("⑧いいね率", "手入力", "概要 → 閲覧数に影響するもの → いいね！率"),
    ("⑨保存率", "手入力", "概要 → 閲覧数に影響するもの → 保存率"),
    ("⑩再投稿率", "手入力", "概要 → 閲覧数に影響するもの → 再投稿率"),
    ("⑪コメント率", "手入力", "概要 → 閲覧数に影響するもの → コメント率"),
    ("⑫リールタブ", "手入力", "概要 → 閲覧数の上位のソース → [リール]タブ"),
    ("⑬発見", "手入力", "概要 → 閲覧数の上位のソース → 発見"),
    ("⑭プロフィール", "手入力", "概要 → 閲覧数の上位のソース → プロフィール"),
    ("⑮フィード", "手入力", "概要 → 閲覧数の上位のソース → フィード"),
    ("⑯その他", "自動", "100%から⑫〜⑮を引いた残り"),
    ("⑰プロフィールへのアクセス", "手入力", "エンゲージメント → 表示後のアクション → プロフィールへのアクセス"),
    ("⑱フォロー数", "手入力", "エンゲージメント → 表示後のアクション → フォロー数"),
    ("⑲いいね数", "手入力", "エンゲージメント → インタラクション数 → 「いいね！」の数"),
    ("⑳コメント数", "手入力", "エンゲージメント → インタラクション数 → コメント数"),
    ("㉑再投稿", "手入力", "エンゲージメント → インタラクション数 → 再投稿"),
    ("㉒シェア数", "手入力", "エンゲージメント → インタラクション数 → シェア数（「--」のときは - と入力）"),
    ("㉓保存数", "手入力", "エンゲージメント → インタラクション数 → 保存数"),
    ("㉔フォロワー", "手入力", "オーディエンスタブ → フォロワーの割合"),
    ("㉕フォロワー以外", "手入力", "オーディエンスタブ → フォロワー以外の割合"),
    ("プロフアクセス率", "自動", "⑰÷①。認知が興味に変わった率"),
    ("フォロー率", "自動", "⑱÷①。見た人のうち何%がフォローしたか"),
    ("フォロー転換率", "自動", "⑱÷⑰。プロフィールを見た人のうち何%がフォローしたか。プロフィール文の通信簿"),
    ("エンゲージメント率", "自動", "（いいね＋コメント＋再投稿＋シェア＋保存）÷①"),
    ("保存率(実測)", "自動", "㉓÷①。伸びる投稿の一番の指標"),
    ("フォロワー増減", "自動", "前の投稿時点からのフォロワーの増減"),
    ("気づき・次の改善", "手入力", "数字を見て気づいたこと、次に試すことを1行で"),
]

TIPS = [
    "スキップ率が高い（50%超）→ 冒頭1〜2秒の問題。テロップ・表情・動きを変える",
    "視聴維持率が低い → 尺が長すぎるか中盤がだれている。カット割りを増やす",
    "閲覧数は多いのにプロフアクセス率が低い → 投稿とプロフィールの興味がつながっていない",
    "プロフアクセスは多いのにフォロー転換率が低い → プロフィール文とハイライトを見直す",
    "保存率が高い投稿 → 同じ切り口でシリーズ化する",
    "「発見」からの閲覧比率が高い → 新規リーチが取れている良い投稿。広告を検討",
]


def build_manual_sheet(wb):
    ws = wb.create_sheet("記入マニュアル")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "記入マニュアル"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color=C_GROUP)
    ws["A2"] = "Instagram → 投稿 → インサイトを見る → 概要 / エンゲージメント / オーディエンス の3タブから転記します。"
    ws["A2"].font = Font(name=FONT, size=10)

    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 78

    for idx, header in enumerate(["項目", "種別", "どこの数字か"], start=1):
        style_header(ws.cell(row=4, column=idx, value=header), C_GROUP)

    row = 5
    for label, kind, where in MANUAL:
        a = ws.cell(row=row, column=1, value=label)
        b = ws.cell(row=row, column=2, value=kind)
        c = ws.cell(row=row, column=3, value=where)
        for cell in (a, b, c):
            cell.border = BORDER
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        a.font = Font(name=FONT, size=10, bold=True)
        if kind == "自動":
            for cell in (a, b, c):
                cell.fill = PatternFill("solid", fgColor=C_AUTO_BG)
        row += 1

    row += 1
    t = ws.cell(row=row, column=1, value="数字の読み方（改善のヒント）")
    t.font = Font(name=FONT, bold=True, size=12, color=C_GROUP)
    row += 1
    for tip in TIPS:
        cell = ws.cell(row=row, column=1, value="・" + tip)
        cell.font = Font(name=FONT, size=10)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="運用ルール").font = Font(
        name=FONT, bold=True, size=12, color=C_GROUP)
    row += 1
    for rule in [
        "投稿した日に「投稿情報」（投稿日付〜投稿時フォロワー数）だけ埋める",
        "投稿から1週間後にインサイトを開いて①〜㉕を埋める（期間を揃えないと比較できません）",
        "オレンジの列は数式が入っています。上書きすると自動計算が止まります",
        "月末に「月間サマリー」の黄色いセル（月末フォロワー数）を入力する",
        "毎週「アカウント推移」に1行追加して、アカウント全体の伸びを見る",
    ]:
        cell = ws.cell(row=row, column=1, value="・" + rule)
        cell.font = Font(name=FONT, size=10)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        row += 1
    return ws


def main():
    wb = Workbook()
    wb.remove(wb.active)
    build_post_sheet(wb)
    build_monthly_sheet(wb)
    build_trend_sheet(wb)
    build_manual_sheet(wb)
    out = "instagram_account_analysis.xlsx"
    wb.save(out)
    print("saved:", out)


if __name__ == "__main__":
    main()
