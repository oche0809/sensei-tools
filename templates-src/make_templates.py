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
    widths(ws, [8, 9, 20, 22, 11, 15, 19, 14])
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


# ---------------------------------------------------------------- ルーブリック
def rubric():
    wb = Workbook()
    ws = wb.active
    ws.title = "ルーブリック"
    put(ws, "A1", "ルーブリック(例)", TITLE)
    ws["A2"], ws["B2"] = "課題", "例:自己紹介のスピーチ(架空)"
    head(ws, 4, ["観点", "A(よくできている)", "B(できている)", "C(もう少し)"])
    rows = [
        ("内容", "伝えたいことが具体的で、順序も分かりやすい", "伝えたいことが分かる", "伝えたいことが分かりにくい"),
        ("表現", "学習した表現を正しく使い、工夫もある", "学習した表現をおおむね正しく使っている", "表現の誤りが多い"),
        ("話し方", "相手を見て、聞き取りやすく話している", "聞き取れるが、原稿を見がち", "聞き取りにくい"),
        ("取り組み", "準備や見直しを自分から進めた", "決められた準備をした", "準備が足りない"),
    ]
    for i, row in enumerate(rows):
        for col, v in zip("ABCD", row):
            ws[f"{col}{5 + i}"] = v
            ws[f"{col}{5 + i}"].alignment = Alignment(wrap_text=True, vertical="top")
    box(ws, "A4:D8")
    put(ws, "A10", "段階の点数", BOLD)
    for j, (k, p) in enumerate([("A", 3), ("B", 2), ("C", 1)]):
        ws[f"A{11 + j}"], ws[f"B{11 + j}"] = k, p
    box(ws, "A11:B13")
    center(ws, "A11:B13")
    widths(ws, [10, 34, 34, 30])

    ws2 = wb.create_sheet("記録")
    put(ws2, "A1", "記録(番号と段階)", TITLE)
    head(ws2, 3, ["番号", "内容", "表現", "話し方", "取り組み", "合計点", "満点"])
    for i in range(40):
        r = 4 + i
        ws2[f"A{r}"] = i + 1
        ws2[f"F{r}"] = (
            f'=IF(COUNTA(B{r}:E{r})=0,"",COUNTIF(B{r}:E{r},"A")*ルーブリック!$B$11'
            f'+COUNTIF(B{r}:E{r},"B")*ルーブリック!$B$12+COUNTIF(B{r}:E{r},"C")*ルーブリック!$B$13)')
        ws2[f"G{r}"] = f'=IF(F{r}="","",COUNTA(ルーブリック!$A$5:$A$8)*ルーブリック!$B$11)'
    for r, vals in {4: "AABA", 5: "BBBB", 6: "ABCB"}.items():
        for col, v in zip("BCDE", vals):
            ws2[f"{col}{r}"] = v
    box(ws2, "A3:G43")
    center(ws2, "A4:G43")
    dv = DataValidation(type="list", formula1='"A,B,C"', allow_blank=True)
    ws2.add_data_validation(dv)
    dv.add("B4:E43")
    ws2.conditional_formatting.add("B4:E43", FormulaRule(formula=['B4="C"'], fill=RED))
    put(ws2, "I3", "段階の数(全観点)", BOLD)
    for j, k in enumerate("ABC"):
        ws2[f"I{4 + j}"] = k
        ws2[f"J{4 + j}"] = f'=COUNTIF($B$4:$E$43,"{k}")'
    widths(ws2, [8, 9, 9, 9, 10, 10, 8, 3, 18, 8])
    ws2.freeze_panes = "B4"
    howto(wb, [
        "ルーブリックの使い方",
        "1. 「ルーブリック」シートに、観点と、A・B・Cの段階ごとの基準(言葉)を書きます。例はすべてダミーです。",
        "2. 「記録」シートで、番号ごとに各観点の段階(A・B・C)をプルダウンで選びます。Cは薄い赤になります。",
        "3. 合計点は、A=3点・B=2点・C=1点で自動で出ます(点数は「ルーブリック」シートの11〜13行で変えられます)。",
        "4. 観点を増やすときは、列と行を挿入し、合計点の式と範囲も広げてください。",
        "※ 評価の基準や観点は、学校の評価規定が先です。これはひな形で、評定を決めるものではありません。",
        "※ 生徒の氏名は入れず、番号で管理する形にしています。",
    ])
    wb.save(OUT / "ルーブリック.xlsx")


# ---------------------------------------------------------------- 成績換算と評定
def grade():
    wb = Workbook()
    ws = wb.active
    ws.title = "成績"
    put(ws, "A1", "成績換算と評定の式(例)", TITLE)
    head(ws, 3, ["番号", "テスト(100点満点)", "提出物(10点満点)", "授業への取り組み(10点満点)", "換算の合計(100点)", "評定"])
    sample = {4: (82, 9, 8), 5: (56, 7, 6), 6: (91, 10, 9), 7: (38, 5, 6), 8: (70, 8, 8)}
    for i in range(40):
        r = 4 + i
        ws[f"A{r}"] = i + 1
        if r in sample:
            ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = sample[r]
        ws[f"E{r}"] = (
            f'=IF(COUNT(B{r}:D{r})=0,"",ROUND(B{r}/100*設定!$B$4+C{r}/10*設定!$B$5+D{r}/10*設定!$B$6,1))')
        ws[f"F{r}"] = f'=IF(E{r}="","",LOOKUP(E{r},設定!$B$11:$B$15,設定!$A$11:$A$15))'
    box(ws, "A3:F43")
    center(ws, "A4:F43")
    ws.row_dimensions[3].height = 32
    put(ws, "H3", "評定ごとの人数", BOLD)
    for j, k in enumerate([5, 4, 3, 2, 1]):
        ws[f"H{4 + j}"] = f"評定{k}"
        ws[f"I{4 + j}"] = f"=COUNTIF($F$4:$F$43,{k})"
    ws["H10"], ws["I10"] = "平均(換算)", '=IF(COUNT(E4:E43)=0,"",ROUND(AVERAGE(E4:E43),1))'
    widths(ws, [8, 14, 14, 18, 14, 8, 3, 16, 8])
    ws.freeze_panes = "B4"

    s = wb.create_sheet("設定")
    put(s, "A1", "設定(割合と評定の境目)", TITLE)
    s["A3"], s["B3"] = "項目", "割合(合計100)"
    s["A4"], s["B4"] = "テスト", 60
    s["A5"], s["B5"] = "提出物", 20
    s["A6"], s["B6"] = "授業への取り組み", 20
    s["A7"], s["B7"] = "合計", "=SUM(B4:B6)"
    s["C7"] = '=IF(B7=100,"OK","合計が100になっていません")'
    head(s, 10, ["評定", "この点数以上"])
    for j, (k, b) in enumerate([(1, 0), (2, 30), (3, 45), (4, 65), (5, 85)]):
        s[f"A{11 + j}"], s[f"B{11 + j}"] = k, b
    s["A17"] = "※ 境目の数字は架空です。学校の評価規定に合わせて書き換えてください(小さい順に並べます)。"
    box(s, "A3:B7")
    box(s, "A10:B15")
    center(s, "A11:B15")
    s.conditional_formatting.add("C7", FormulaRule(formula=['$B$7<>100'], fill=RED))
    widths(s, [20, 18, 26])
    howto(wb, [
        "成績換算と評定の式の使い方",
        "1. 「設定」シートで、テスト・提出物・授業への取り組みの割合(合計100)を決めます。",
        "2. 同じシートで、評定1〜5の境目(この点数以上)を入力します。数字は架空です。",
        "3. 「成績」シートに、番号ごとの素点(テスト100点・提出物10点・取り組み10点)を入力すると、換算の合計と評定が自動で出ます。",
        "4. 右の表で、評定ごとの人数と平均が分かります。",
        "5. 満点を変えるときは、成績シートの式(E列)の 100 と 10 を書き換えてください。",
        "※ 評定の付け方は、学校の評価規定と管理職の指示が先です。これは計算のひな形で、評定そのものを決めるものではありません。",
        "※ 生徒の氏名は入れず、番号で管理する形にしています。点数はすべてダミーです。",
    ])
    wb.save(OUT / "成績換算と評定.xlsx")


# ---------------------------------------------------------------- 手順チェックリスト(引き継ぎ)
def handover():
    wb = Workbook()
    ws = wb.active
    ws.title = "手順"
    put(ws, "A1", "手順チェックリスト・引き継ぎ(例)", TITLE)
    ws["A2"], ws["B2"] = "仕事の名前", "例:行事の準備(架空)"
    head(ws, 4, ["順", "いつ", "やること", "注意点", "どこにあるか", "終わったら○"])
    rows = [
        ("2週間前", "日程と会場を確認する", "他の行事と重なっていないか", "年間予定表", "○"),
        ("2週間前", "担当を決めて知らせる", "担当は氏名でなく記号で下書きする", "分担表", "○"),
        ("1週間前", "配付物を印刷する", "枚数は予備を2割足す", "共有フォルダ/行事", ""),
        ("前日", "備品を確認する", "電池・延長コード", "備品庫", ""),
        ("当日", "開始30分前に集合する", "出欠の確認は集合時に", "", ""),
        ("後日", "記録を保存して次の人に残す", "うまくいった点と直す点を書く", "共有フォルダ/行事", ""),
    ]
    for i in range(20):
        r = 5 + i
        ws[f"A{r}"] = i + 1
        if i < len(rows):
            when, what, note, where, done = rows[i]
            ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = when, what, note
            if where:
                ws[f"E{r}"] = where
            if done:
                ws[f"F{r}"] = done
    box(ws, "A4:F24")
    center(ws, "A5:B24")
    center(ws, "F5:F24")
    maru_list(ws, "F5:F24")
    ws.conditional_formatting.add(
        "A5:F24", FormulaRule(formula=['$F5="○"'], fill=GREEN, font=Font(color="777777")))
    put(ws, "H4", "進み具合", BOLD)
    ws["H5"], ws["I5"] = "手順の数", "=COUNTA(C5:C24)"
    ws["H6"], ws["I6"] = "終わった数", '=COUNTIF(F5:F24,"○")'
    ws["H7"], ws["I7"] = "あと", "=I5-I6"
    ws["H8"], ws["I8"] = "進み具合", '=IF(I5=0,"",I6/I5)'
    ws["I8"].number_format = "0%"
    widths(ws, [8, 10, 28, 36, 20, 12, 3, 12, 8])
    ws.freeze_panes = "A5"
    howto(wb, [
        "手順チェックリスト(引き継ぎ)の使い方",
        "1. 2行目に仕事の名前を書き、「いつ」「やること」「注意点」「どこにあるか」を順に書きます(20手順まで)。",
        "2. 終わったら F列に ○ を入力します(プルダウンで選べます)。終わった行は緑と灰色になります。",
        "3. 右の表で、手順の数・終わった数・あと何個か・進み具合(%)が自動で出ます。",
        "4. 次の年の担当者に渡すときは、F列の ○ を消し、注意点を最新にして共有してください。",
        "※ 内容はすべてダミーです。氏名やパスワード、個人情報は書かず、置き場所だけを書く形にしてください。",
    ])
    wb.save(OUT / "手順チェックリスト.xlsx")


# ---------------------------------------------------------------- 面談の準備と記録
def interview():
    from datetime import date
    wb = Workbook()
    ws = wb.active
    ws.title = "準備"
    put(ws, "A1", "面談の準備シート(例)", TITLE)
    ws["A2"], ws["B2"] = "面談の目的", "例:1学期の様子を共有し、2学期の見通しを話す(架空)"
    head(ws, 4, ["区分", "内容", "用意できたら○"])
    rows = [
        ("事実", "出欠・提出物の状況(数字で)", "○"),
        ("事実", "授業での様子(見たことだけ)", "○"),
        ("事実", "よかった点を2つ", ""),
        ("聞きたいこと", "家庭での様子で気づいていること", ""),
        ("聞きたいこと", "本人が困っていそうなこと", ""),
        ("伝えたいこと", "次の学期に向けて、学校でできること", ""),
        ("資料", "成績の一覧・提出物の記録(学校の決まった形式で)", ""),
        ("資料", "面談の時間と場所の確認", ""),
    ]
    for i in range(14):
        r = 5 + i
        if i < len(rows):
            ws[f"A{r}"], ws[f"B{r}"] = rows[i][0], rows[i][1]
            if rows[i][2]:
                ws[f"C{r}"] = rows[i][2]
    box(ws, "A4:C18")
    center(ws, "C5:C18")
    maru_list(ws, "C5:C18")
    ws.conditional_formatting.add(
        "A5:C18", FormulaRule(formula=['$C5="○"'], fill=GREEN, font=Font(color="777777")))
    ws["A20"], ws["B20"] = "用意できた数", '=COUNTIF(C5:C18,"○")'
    ws["A21"], ws["B21"] = "全部の数", "=COUNTA(B5:B18)"
    ws["A22"], ws["B22"] = "あと", "=B21-B20"
    widths(ws, [14, 52, 14])

    r2 = wb.create_sheet("記録")
    put(r2, "A1", "面談の記録(例)", TITLE)
    head(r2, 3, ["日付", "番号など", "話したこと(事実)", "気づき(意見)", "合意したこと", "次にやること", "期限", "済"])
    log = [
        (date(2027, 1, 12), "7番", "宿題の提出が先月より増えたと伝えた。家では机に向かう時間が決まっていないとのこと。", "声をかけると動ける子のようだ。", "毎日10分、同じ時間に取り組む", "週の終わりに提出物を一緒に確認する", date(2027, 1, 26), "○"),
        (date(2027, 1, 14), "12番", "部活動と勉強の両立で疲れが出ていると聞いた。", "休み時間の様子も見ておきたい。", "寝る時間を決める", "次の面談までの様子を担任から連絡する", date(2027, 2, 2), ""),
        (date(2027, 1, 18), "21番", "提出物の出し忘れが2回あったと伝えた。", "", "出し忘れ防止のメモを使う", "メモの使い方を本人に伝える", date(2027, 1, 21), ""),
    ]
    for i in range(30):
        r = 4 + i
        if i < len(log):
            for col, v in zip("ABCDEFGH", log[i]):
                if v != "":
                    r2[f"{col}{r}"] = v
        r2[f"A{r}"].number_format = r2[f"G{r}"].number_format = "m/d"
        for col in "CDEF":
            r2[f"{col}{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    box(r2, "A3:H33")
    center(r2, "A4:B33")
    center(r2, "G4:H33")
    maru_list(r2, "H4:H33")
    r2.conditional_formatting.add(
        "A4:H33", FormulaRule(formula=['$H4="○"'], fill=GREEN, font=Font(color="777777")))
    r2.conditional_formatting.add(
        "F4:G33", FormulaRule(formula=['AND($F4<>"",$H4<>"○",$G4<>"",$G4<TODAY())'], fill=RED))
    put(r2, "J3", "集計", BOLD)
    r2["J4"], r2["K4"] = "面談の件数", "=COUNTA(A4:A33)"
    r2["J5"], r2["K5"] = "次にやること(全部)", "=COUNTA(F4:F33)"
    r2["J6"], r2["K6"] = "済んだ数", '=COUNTIF(H4:H33,"○")'
    r2["J7"], r2["K7"] = "まだの数", "=K5-K6"
    widths(r2, [8, 10, 34, 24, 22, 26, 8, 6, 3, 24, 8])
    r2.freeze_panes = "C4"
    howto(wb, [
        "面談の準備と記録の使い方",
        "1. 「準備」シートに、面談の目的を書き、事実・聞きたいこと・伝えたいこと・資料を並べます。用意できたら ○(プルダウン)。",
        "2. 「記録」シートに、面談のあと、その日のうちに書きます。長く書かず、短くします。",
        "3. 「話したこと」は事実だけ、「気づき」は自分の意見、と列を分けています。事実と意見を混ぜないためです。",
        "4. 「合意したこと」と「次にやること」には、期限を入れます。済んだら ○ を入れると、行が緑と灰色になります。",
        "5. 期限を過ぎて ○ がない「次にやること」は、薄い赤になります(今日の日付で判定します)。",
        "※ 児童生徒は番号、保護者は「保護者A」のような記号だけで書き、氏名は書かないでください。",
        "※ 記録は、学校が決めた保管場所で管理してください。個人のパソコンや個人のアカウントに残さず、AIや外部のサービスには入れないでください。",
        "※ 中身はすべてダミーです。",
    ])
    wb.save(OUT / "面談の準備と記録.xlsx")


# ---------------------------------------------------------------- 連絡文の定型文集
def message():
    wb = Workbook()
    ws = wb.active
    ws.title = "定型文"
    put(ws, "A1", "連絡文の定型文集(例)", TITLE)
    put(ws, "A2", "固定の文はそのまま、毎回変える所だけ 【 】 で囲んでおきます。")
    head(ws, 4, ["場面", "件名", "本文(差し替える所は【 】)", "差し替える所の数"])
    rows = [
        ("行事のお知らせ", "【行事名】のお知らせ",
         "いつもお世話になっております。\n【行事名】を【月日】【時刻】から【場所】で行います。\n持ち物は【持ち物】です。\nご不明な点は、学校までご連絡ください。"),
        ("提出物のお願い", "【提出物名】の提出について",
         "【提出物名】の提出期限は【月日】です。\nまだ提出していない場合は、【月日】までに【提出先】へお願いします。"),
        ("欠席・遅刻の確認", "【月日】のご連絡について",
         "【月日】の【欠席・遅刻】について、確認のご連絡です。\n理由や、登校の予定をお知らせください。"),
        ("面談の日程調整", "面談の日程について",
         "面談を【月日】の【時間帯】で考えています。\n都合が合わない場合は、【月日】までに、希望の日時をお知らせください。"),
        ("お礼", "【内容】のお礼",
         "【内容】につきまして、ご協力ありがとうございました。\n【ひとこと】"),
    ]
    for i in range(15):
        r = 5 + i
        if i < len(rows):
            ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"] = rows[i]
        ws[f"D{r}"] = f'=IF(C{r}="","",LEN(C{r})-LEN(SUBSTITUTE(C{r},"【","")))'
        for col in "ABC":
            ws[f"{col}{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    box(ws, "A4:D19")
    center(ws, "D5:D19")
    widths(ws, [16, 26, 60, 10])
    ws.freeze_panes = "A5"

    c = wb.create_sheet("送る前の確認")
    put(c, "A1", "送る前の確認", TITLE)
    put(c, "A3", "下書きをここに貼る", BOLD)
    c["A4"] = "例:【行事名】を3月5日10時から体育館で行います。"
    c["A4"].alignment = Alignment(wrap_text=True, vertical="top")
    c.row_dimensions[4].height = 90
    put(c, "A6", "差し替えが残っていないか", BOLD)
    c["A7"] = '=IF(A4="","",IF(ISNUMBER(SEARCH("【",A4)),"【 】が残っています。差し替えてください","OK:【 】は残っていません"))'
    c.conditional_formatting.add("A7", FormulaRule(formula=['ISNUMBER(SEARCH("【",$A$4))'], fill=RED))
    c.conditional_formatting.add("A7", FormulaRule(formula=['LEFT($A$7,2)="OK"'], fill=GREEN))
    head(c, 9, ["送る前の確認", "○"])
    checks = ["宛先は、最後に入れた", "日付・時刻・場所を、もとの資料と見比べた",
              "名前と敬称を確認した", "声に出して一度読み返した",
              "必要なら管理職や学年の先生に見てもらった"]
    for i, t in enumerate(checks):
        c[f"A{10 + i}"] = t
    box(c, "A9:B14")
    center(c, "B10:B14")
    maru_list(c, "B10:B14")
    c.conditional_formatting.add(
        "A10:B14", FormulaRule(formula=['$B10="○"'], fill=GREEN, font=Font(color="777777")))
    c["A16"], c["B16"] = "確認できた数", '=COUNTIF(B10:B14,"○")'
    c["A17"], c["B17"] = "あと", "=COUNTA(A10:A14)-B16"
    widths(c, [60, 8])
    howto(wb, [
        "連絡文の定型文集の使い方",
        "1. 「定型文」シートに、よく書く連絡文を、場面ごとに書きます。毎回変える所は 【 】 で囲みます。",
        "2. 使うときは、定型文をコピーして、【 】の中を実際の内容に差し替えます。右の「差し替える所の数」で、直す箇所の数が分かります。",
        "3. 「送る前の確認」シートに下書きを貼ると、【 】が残っていないかを確かめられます。残っていると赤になります。",
        "4. 確認の項目に ○ を付けて、送る前の習慣にします。宛先は最後に入れると、誤送信を防げます。",
        "※ 氏名・連絡先・生徒の個人情報は、定型文に書かず、送るときに入れてください。",
        "※ 本文はすべてダミーです。学校の決まりや文面に合わせて書き換えてください。",
    ])
    wb.save(OUT / "連絡文の定型文集.xlsx")


# ---------------------------------------------------------------- 週次レビュー(金曜15分)
def weekly():
    from datetime import date
    wb = Workbook()
    ws = wb.active
    ws.title = "週の記録"
    put(ws, "A1", "週次レビュー(金曜15分)(例)", TITLE)
    head(ws, 3, ["週の金曜", "できたこと", "積み残し(件数)", "気づき", "来週の山場", "月曜の最初にやること"])
    log = [
        (date(2027, 1, 8), "小テストの採点と返却", 2, "プリントの印刷は前日までに", "単元テスト", "テスト範囲の確認"),
        (date(2027, 1, 15), "提出物の点検", 1, "返却を先延ばしにしない", "面談週間", "面談の資料を並べる"),
        (date(2027, 1, 22), "面談の記録を整理", 3, "会議の前に5分で資料を確認", "学年会議", "議題の確認"),
    ]
    for i in range(30):
        r = 4 + i
        if i < len(log):
            for col, v in zip("ABCDEF", log[i]):
                ws[f"{col}{r}"] = v
        ws[f"A{r}"].number_format = "m/d"
        for col in "BDEF":
            ws[f"{col}{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    box(ws, "A3:F33")
    center(ws, "A4:A33")
    center(ws, "C4:C33")
    ws.conditional_formatting.add("C4:C33", FormulaRule(formula=['AND(C4<>"",C4>=3)'], fill=RED))
    put(ws, "H3", "集計", BOLD)
    ws["H4"], ws["I4"] = "記録した週", "=COUNT(A4:A33)"
    ws["H5"], ws["I5"] = "積み残しの合計", "=SUM(C4:C33)"
    ws["H6"], ws["I6"] = "1週あたりの積み残し", '=IF(I4=0,"",ROUND(I5/I4,1))'
    ws["H7"], ws["I7"] = "積み残し3件以上の週", '=COUNTIF(C4:C33,">=3")'
    widths(ws, [10, 24, 12, 24, 16, 24, 3, 26, 8])
    ws.freeze_panes = "B4"

    t = wb.create_sheet("15分の使い方")
    put(t, "A1", "金曜15分の使い方(例)", TITLE)
    head(t, 3, ["順", "やること", "分", "問いかけ"])
    steps = [
        (1, "振り返る", 5, "できたことは何か。積み残しは何件か。"),
        (2, "見通す", 5, "来週の山場と締切は。会議や行事は。"),
        (3, "決めておく", 5, "月曜の最初にやることを3つ決める。"),
    ]
    for i, row in enumerate(steps):
        for col, v in zip("ABCD", row):
            t[f"{col}{4 + i}"] = v
    t["B8"], t["C8"] = "合計(分)", "=SUM(C4:C6)"
    t["D8"] = '=IF(C8=15,"OK(15分)","合計が15分になっていません")'
    box(t, "A3:D6")
    center(t, "A4:C8")
    for r in range(4, 7):
        t[f"D{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    t.conditional_formatting.add("D8", FormulaRule(formula=['$C$8<>15'], fill=RED))
    widths(t, [6, 16, 8, 44])
    howto(wb, [
        "週次レビュー(金曜15分)の使い方",
        "1. 金曜に15分だけ時間を取り、「15分の使い方」の順に進めます(振り返る5分・見通す5分・決めておく5分)。",
        "2. 「週の記録」シートに、できたこと・積み残しの件数・気づき・来週の山場・月曜の最初にやることを短く書きます。",
        "3. 積み残しが3件以上の週は薄い赤になります(目安です。自分に合わせて直してください)。",
        "4. 右の集計で、記録した週の数と、積み残しの合計・平均が分かります。",
        "5. 月曜の最初にやること(3つ)を決めておくと、週の初めに迷いにくくなります。",
        "※ 生徒の氏名など個人情報は書かないでください。",
        "※ 中身はすべてダミーです。",
    ])
    wb.save(OUT / "週次レビュー.xlsx")


if __name__ == "__main__":
    submit()
    unit()
    daily()
    event()
    rubric()
    grade()
    handover()
    interview()
    message()
    weekly()
    print("書き出し:", sorted(p.name for p in OUT.glob("*.xlsx")))
