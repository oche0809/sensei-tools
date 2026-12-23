"""配布用テンプレート(.xlsx)を作る。ダミーデータのみ。生徒は番号だけ。
使い方: python3 templates-src/make_templates.py  → templates/ に4ファイルを書き出す
"""
from datetime import time
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

OUT = Path(__file__).resolve().parent.parent / "templates"
OUT.mkdir(exist_ok=True)

HEAD = PatternFill("solid", fgColor="DCE8F5")
THIN = Side(style="thin", color="BBBBBB")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)


def put(ws, ref, value, font=None):
    ws[ref] = value
    if font:
        ws[ref].font = font


def head(ws, row, values, col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col + i, value=v)
        c.font, c.fill, c.border = BOLD, HEAD, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def box(ws, rng):
    for row in ws[rng]:
        for c in row:
            c.border = BOX


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def center(ws, rng):
    for row in ws[rng]:
        for c in row:
            c.alignment = Alignment(horizontal="center")


def maru_list(ws, rng):
    dv = DataValidation(type="list", formula1='"○"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(rng)


def howto(wb, lines):
    ws = wb.create_sheet("使い方", 0)
    ws.column_dimensions["A"].width = 90
    for i, t in enumerate(lines, 1):
        c = ws.cell(row=i, column=1, value=t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if i == 1:
            c.font = TITLE


RED = PatternFill("solid", bgColor="FADBD8")
GREEN = PatternFill("solid", bgColor="E3F4E8")


# ---------------------------------------------------------------- 提出物管理表
def submit():
    wb = Workbook()
    ws = wb.active
    ws.title = "管理表"
    put(ws, "A1", "提出物管理表(例)", TITLE)
    put(ws, "A2", "期限→")
    for col, d in zip("BCD", ["1/10", "1/17", "1/24"]):
        ws[f"{col}2"] = d
    put(ws, "A3", "提出数", BOLD)
    for col in "BCDEF":
        ws[f"{col}3"] = f'=COUNTIF({col}6:{col}45,"○")'
    ws["G3"] = "←クラスの提出数"
    head(ws, 5, ["番号", "ワーク1", "感想文", "ノート", "", "", "未提出の数"])
    for i in range(40):
        r = 6 + i
        ws[f"A{r}"] = i + 1
        ws[f"G{r}"] = f'=IF(A{r}="","",COUNTA($B$5:$F$5)-COUNTIF(B{r}:F{r},"○"))'
    # ダミーの入力例
    for r, cols in {6: "BCD", 7: "BD", 8: "BC"}.items():
        for col in cols:
            ws[f"{col}{r}"] = "○"
    box(ws, "A5:G45")
    center(ws, "A6:G45")
    maru_list(ws, "B6:F45")
    ws.conditional_formatting.add(
        "B6:F45", FormulaRule(formula=['AND(B$5<>"",$A6<>"",B6<>"○")'], fill=RED))
    widths(ws, [8, 13, 13, 13, 13, 13, 12])
    ws.freeze_panes = "B6"
    howto(wb, [
        "提出物管理表の使い方",
        "1. 5行目に提出物の名前、2行目に期限を入力します(5列まで。足りないときは列をコピーしてください)。",
        "2. 提出されたら、その番号の行に ○ を入力します(セルを選ぶとプルダウンで ○ を選べます)。",
        "3. 提出物の名前がある列で、○がないセルは薄い赤になります(未提出の目印)。",
        "4. 右端の「未提出の数」は、その番号の未提出の件数です。3行目は、クラス全体の提出数です。",
        "5. 番号は1〜40です。人数が違う場合は、使わない行を空にしてください(番号を消すと、未提出の数も空になります)。",
        "※ 生徒の氏名は入れず、番号で管理する形にしています。氏名の扱いは学校の決まりに従ってください。",
        "※ 中の提出物名や○はすべてダミーです。",
    ])
    wb.save(OUT / "提出物管理表.xlsx")


# ---------------------------------------------------------------- 単元計画表
def unit():
    wb = Workbook()
    ws = wb.active
    ws.title = "単元計画"
    put(ws, "A1", "単元計画表(例)", TITLE)
    ws["A2"], ws["B2"] = "単元名", "例:単元A(架空)"
    ws["F2"], ws["G2"] = "予定時数", 8
    head(ws, 4, ["時", "月日", "学習内容", "ねらい", "知識・技能", "思考・判断・表現", "主体的に学習に取り組む態度", "メモ"])
    sample = [
        ("1/10", "導入・見通し", "単元の流れをつかむ", "", "", "○"),
        ("1/12", "新しい表現1", "表現の形を知る", "○", "", ""),
        ("1/14", "新しい表現2", "使い方を知る", "○", "", ""),
        ("1/17", "活動1", "使って伝える", "", "○", ""),
        ("1/19", "活動2", "相手に合わせて話す", "", "○", "○"),
        ("1/21", "読む・書く", "まとまりを書く", "○", "○", ""),
        ("1/24", "発表", "伝え合う", "", "○", "○"),
        ("1/26", "ふり返り", "学びをまとめる", "", "", "○"),
    ]
    for i in range(12):
        r = 5 + i
        ws[f"A{r}"] = i + 1
        if i < len(sample):
            for col, v in zip("BCDEFG", sample[i]):
                if v:
                    ws[f"{col}{r}"] = v
    box(ws, "A4:H16")
    center(ws, "E5:G16")
    maru_list(ws, "E5:G16")
    put(ws, "A18", "集計", BOLD)
    ws["A19"], ws["D19"] = "計画している時数", "=COUNTA(C5:C16)"
    ws["A20"], ws["D20"] = "予定時数との差", "=D19-G2"
    ws["E20"] = '=IF(D20=0,"ちょうど",IF(D20>0,"予定より多い","予定より少ない"))'
    ws["A21"], ws["D21"] = "知識・技能の時数", '=COUNTIF(E5:E16,"○")'
    ws["A22"], ws["D22"] = "思考・判断・表現の時数", '=COUNTIF(F5:F16,"○")'
    ws["A23"], ws["D23"] = "主体的態度の時数", '=COUNTIF(G5:G16,"○")'
    ws.conditional_formatting.add("D20:E20", FormulaRule(formula=["$D$20<>0"], fill=RED))
    widths(ws, [6, 9, 20, 22, 11, 15, 19, 14])
    ws.freeze_panes = "A5"
    howto(wb, [
        "単元計画表の使い方",
        "1. 2行目に単元名と予定時数(G2)を入力します。",
        "2. 時ごとに、月日・学習内容・ねらいを入力し、評価する観点に ○ をつけます(プルダウンで選べます)。",
        "3. 下の「集計」で、計画した時数と予定時数の差、観点ごとの時数が自動で出ます。差があると赤くなります。",
        "4. 12時間まで入力できます。足りないときは行を挿入し、集計の範囲(5〜16行)を広げてください。",
        "※ 内容・観点はすべてダミーです。学校の評価規定に合わせて書き換えてください。",
    ])
    wb.save(OUT / "単元計画表.xlsx")


# ---------------------------------------------------------------- 1日のチェックリスト
def daily():
    wb = Workbook()
    ws = wb.active
    ws.title = "今日"
    put(ws, "A1", "1日のチェックリスト(例)", TITLE)
    head(ws, 3, ["時間帯", "やること", "済んだら○", "メモ"])
    items = [
        ("朝", "連絡事項の確認", "○"), ("朝", "教室の窓・黒板・配付物", "○"), ("朝", "出欠の確認", ""),
        ("授業前", "プリントの印刷・配付準備", ""), ("授業後", "提出物の確認", ""),
        ("昼", "メール・連絡帳の確認", ""), ("放課後", "明日の授業の準備", ""),
        ("放課後", "会議・打ち合わせの記録", ""), ("帰る前", "机の上・施錠・明日の予定", ""),
    ]
    for i, (a, b, c) in enumerate(items):
        r = 4 + i
        ws[f"A{r}"], ws[f"B{r}"] = a, b
        if c:
            ws[f"C{r}"] = c
    box(ws, "A3:D18")
    center(ws, "C4:C18")
    maru_list(ws, "C4:C18")
    ws["A20"], ws["B20"] = "できた数", '=COUNTIF(C4:C18,"○")'
    ws["A21"], ws["B21"] = "全部の数", "=COUNTA(B4:B18)"
    ws["A22"], ws["B22"] = "あと", "=B21-B20"
    ws["C22"] = '=IF(AND(B21>0,B22=0),"全部できました","")'
    ws.conditional_formatting.add(
        "A4:D18", FormulaRule(formula=['$C4="○"'], fill=GREEN, font=Font(color="777777")))
    widths(ws, [10, 38, 12, 24])
    howto(wb, [
        "1日のチェックリストの使い方",
        "1. B列に、毎日のやることを書きます(15行まで)。",
        "2. 済んだら C列に ○ を入力します(プルダウンで選べます)。済んだ行は緑と灰色になります。",
        "3. 20〜22行で、できた数・全部の数・あと何個かが自動で出ます。",
        "4. 翌日は、C列の ○ の範囲を選んで Delete キーで消すと、リセットできます。",
        "※ 中身はすべてダミーです。自分の仕事に合わせて書き換えてください。",
    ])
    wb.save(OUT / "1日のチェックリスト.xlsx")


# ---------------------------------------------------------------- 行事の進行表・分担表
def event():
    wb = Workbook()
    ws = wb.active
    ws.title = "進行表"
    put(ws, "A1", "行事の進行表・分担表(例)", TITLE)
    ws["A2"], ws["B2"] = "行事名", "例:学年行事(架空)"
    head(ws, 4, ["開始", "所要(分)", "終了", "内容", "担当(記号)", "準備するもの"])
    rows = [
        ((9, 0), 10, "集合・出欠確認", "A", "名簿"),
        ((9, 10), 15, "開会・説明", "B", "マイク・原稿"),
        ((9, 25), 40, "活動1", "C", "道具セット"),
        ((10, 5), 10, "休憩・片づけ", "A", ""),
        ((10, 15), 40, "活動2", "B", "プリント"),
        ((10, 55), 15, "発表・講評", "C", ""),
        ((11, 10), 10, "閉会・解散", "A", ""),
    ]
    for i in range(15):
        r = 5 + i
        if i < len(rows):
            (h, m), mins, what, who, prep = rows[i]
            ws[f"A{r}"] = time(h, m)
            ws[f"B{r}"] = mins
            ws[f"D{r}"], ws[f"E{r}"] = what, who
            if prep:
                ws[f"F{r}"] = prep
        ws[f"C{r}"] = f'=IF(OR(A{r}="",B{r}=""),"",A{r}+B{r}/1440)'
        ws[f"A{r}"].number_format = ws[f"C{r}"].number_format = "h:mm"
    box(ws, "A4:F19")
    center(ws, "E5:E19")
    put(ws, "A21", "担当ごとの件数", BOLD)
    for j, k in enumerate("ABCD"):
        ws[f"A{22 + j}"] = k
        ws[f"B{22 + j}"] = f"=COUNTIF($E$5:$E$19,A{22 + j})"
    dv = DataValidation(type="list", formula1='"A,B,C,D"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("E5:E19")
    widths(ws, [9, 10, 9, 26, 12, 22])
    howto(wb, [
        "行事の進行表・分担表の使い方",
        "1. 開始時刻(例 9:00)と所要時間(分)を入力すると、終了時刻が自動で出ます。次の行の開始は、前の終了に合わせて入力します。",
        "2. 内容と、担当を記号(A〜D)で入力します。氏名ではなく記号にしておくと、共有しやすくなります。",
        "3. 下の表で、担当ごとの件数が自動で数えられます。偏りの確認に使えます。",
        "4. 共有するときは、閲覧者・編集者の権限を学校の決まりに合わせて設定してください。",
        "※ 内容はすべてダミーです。",
    ])
    wb.save(OUT / "行事の進行表.xlsx")


if __name__ == "__main__":
    submit()
    unit()
    daily()
    event()
    print("書き出し:", sorted(p.name for p in OUT.glob("*.xlsx")))
