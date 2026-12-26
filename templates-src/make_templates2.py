"""配布用テンプレート(.xlsx)の追加分(第5〜53回の動画で紹介した表)。ダミーデータのみ。
使い方: python3 templates-src/make_templates2.py  → templates/ に書き出す

式は Googleスプレッドシートと新しいExcel(Microsoft 365 など)の両方で動く形にしている。
動画で紹介した FILTER の式は、xlsx に入れるとExcelで1行しか出ないことがあるため、
一覧は「名簿の補助列+INDEX/MATCH」で同じ結果を出している(使い方シートで説明)。
"""
import random
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

from make_templates import (OUT, put, head, box, widths, center, maru_list, howto,
                            RED, GREEN, BOLD, TITLE, HEAD)

NOTE_IDX = "※ 生徒の氏名は入れず、番号で管理する形にしています。氏名の扱いは学校の決まりに従ってください。"


def howto_last(wb, lines):
    """使い方シートを最後に置く(差し込み印刷で一覧を先頭にしたいとき)。"""
    howto(wb, lines)
    ws = wb["使い方"]
    wb.move_sheet(ws, offset=len(wb.sheetnames) - 1)
    wb.active = 0


# ---------------------------------------------------------------- 第6回 名簿から座席表・班・係
def meibo():
    rnd = random.Random(6)
    wb = Workbook()
    m = wb.active
    m.title = "名簿"
    head(m, 1, ["番号", "氏名", "席", "班", "係", "確認", "(班の順)", "(係の順)"])
    kakari = ["学級委員", "図書", "保健", "体育", "美化", "掲示"]
    seats = list(range(1, 31))
    rnd.shuffle(seats)
    for i in range(40):
        r = 2 + i
        if i < 30:
            seat = seats[i]
            m[f"A{r}"] = i + 1
            m[f"B{r}"] = f"生徒{chr(0x41 + i) if i < 26 else 'A' + chr(0x41 + i - 26)}"
            m[f"C{r}"] = seat
            m[f"D{r}"] = (seat - 1) // 5 + 1
            m[f"E{r}"] = kakari[i % 6]
        m[f"F{r}"] = f'=IF(C{r}="","",IF(COUNTIF(C:C,C{r})>1,"重複",""))'
        m[f"G{r}"] = f'=IF(D{r}="","",D{r}&"-"&COUNTIF(D$2:D{r},D{r}))'
        m[f"H{r}"] = f'=IF(E{r}="","",E{r}&"-"&COUNTIF(E$2:E{r},E{r}))'
    box(m, "A1:H41")
    center(m, "A2:F41")
    m.conditional_formatting.add("F2:F41", FormulaRule(formula=['$F2="重複"'], fill=RED))
    widths(m, [7, 14, 7, 7, 12, 8, 10, 10])
    for col in "GH":
        m.column_dimensions[col].hidden = True
    m.freeze_panes = "A2"

    # 座席表: 横6列×縦5列。番号の行の下に名前の行
    z = wb.create_sheet("座席表")
    put(z, "A1", "座席表(名簿の「席」の列から自動で表示)", TITLE)
    z.merge_cells("A2:F2")
    z["A2"] = "黒　板"
    z["A2"].alignment = Alignment(horizontal="center")
    z["A2"].fill = HEAD
    for row in range(5):
        nr, name_r = 4 + row * 2, 5 + row * 2
        for col in range(6):
            letter = "ABCDEF"[col]
            z[f"{letter}{nr}"] = col * 5 + row + 1
            z[f"{letter}{nr}"].font = BOLD
            z[f"{letter}{name_r}"] = (
                f'=IF({letter}{nr}="","",IFERROR(INDEX(名簿!$B:$B,MATCH({letter}{nr},名簿!$C:$C,0)),""))')
            z.row_dimensions[name_r].height = 28
    box(z, "A4:F13")
    center(z, "A4:F13")
    widths(z, [14] * 6)

    def ichiran(title, labels, key_col):
        s = wb.create_sheet(title)
        head(s, 1, labels)
        for c, _ in enumerate(labels):
            letter = "ABCDEFGH"[c]
            for k in range(10):
                r = 2 + k
                s[f"{letter}{r}"] = (
                    f'=IFERROR(INDEX(名簿!$B:$B,MATCH({letter}$1&"-"&ROWS({letter}$2:{letter}{r}),'
                    f'名簿!${key_col}:${key_col},0)),"")')
        box(s, f"A1:{'ABCDEFGH'[len(labels) - 1]}11")
        center(s, f"A2:{'ABCDEFGH'[len(labels) - 1]}11")
        widths(s, [13] * len(labels))

    ichiran("班の一覧", [1, 2, 3, 4, 5, 6], "G")
    ichiran("係の一覧", kakari, "H")
    howto(wb, [
        "名簿から座席表・班・係の一覧を作るシート(第6回)の使い方",
        "1. 名前を書くのは「名簿」シートだけです。列は 番号・氏名・席・班・係 です。中の名前(生徒A など)はすべて架空です。",
        "2. 席替えは、名簿の「席」の数字を書き換えるだけです。「座席表」シートの名前が自動で入れ替わります。",
        "3. 同じ席の番号を2人に付けると、名簿の「確認」の列に「重複」と出て、薄い赤になります。",
        "4. 「班の一覧」「係の一覧」は、1行目の見出し(班の番号・係の名前)に合う人を、名簿の順に並べます。見出しを書き換えれば、別の班や係の一覧になります。",
        "5. 座席表は横6列×縦5列(1〜30番)です。机の並びが違うときは、番号のマスを書き換えてください。番号の下のマスの式は、コピーして使えます。",
        "6. 新しい年度やクラスでは、ファイルをコピーしてから、名簿の B〜E列の中身を消して、新しい名簿を入れます(式の入った F列は消さない)。",
        "【動画の式との違い】座席表と班・係の一覧は、古いExcelでも同じように動くように、INDEX/MATCH の式にしています(班・係の一覧は、名簿の見えない列(G・H列)を使います)。座席表の式は、動画の =XLOOKUP(A4, 名簿!$C:$C, 名簿!$B:$B, \"\") と同じ結果になります。Googleスプレッドシートなら、動画の =IFERROR(FILTER(名簿!$B:$B, 名簿!$D:$D=A1), \"\") を A2 に入れても同じ一覧になります(そのときは下のマスを空けておきます)。",
        "※ 動画の XLOOKUP は、Googleスプレッドシートと、Microsoft 365 などの新しいExcelで使えます。古いExcelでは使えません。",
        "※ 名簿は個人情報です。保存場所と共有の範囲は学校や自治体のルールに従い、学校が認めていないAIや外部サービスには入れないでください。",
        "※ 配慮が必要な席は、先生が考えて決めてください。印刷の前に、人数・重複・名前の抜けを目で確認してください。",
    ])
    wb.save(OUT / "名簿から座席表と一覧.xlsx")


# ---------------------------------------------------------------- 第7回 差し込み印刷の一覧
def sashikomi():
    wb = Workbook()
    ws = wb.active
    ws.title = "一覧"
    head(ws, 1, ["組", "番号", "氏名", "面談日", "時間"])
    rows = [("1組", 1, "生徒A", date(2027, 7, 20), "15:00"),
            ("1組", 2, "生徒B", date(2027, 7, 20), "15:20"),
            ("1組", 3, "生徒C", date(2027, 7, 21), "15:00")]
    for i, row in enumerate(rows):
        r = 2 + i
        for col, v in zip("ABCDE", row):
            ws[f"{col}{r}"] = v
        ws[f"D{r}"].number_format = "yyyy/m/d"
    for r in range(2, 42):
        ws[f"E{r}"].number_format = "@"   # 時間は文字列
    widths(ws, [8, 8, 14, 14, 10])
    howto_last(wb, [
        "差し込み印刷の一覧(第7回)の使い方",
        "1. 「一覧」シートに、1人を1行で書きます。1行目は見出しのままにし、表の上や途中に空の行やタイトルを入れないでください。中の名前と日時は架空です。",
        "2. 「時間」の列は、表示形式を「文字列」にしてあります(Wordで数字に変わらないように)。",
        "3. 保存して閉じたら、Wordの「差し込み文書」→「差し込み印刷の開始」→「レター」、「宛先の選択」→「既存のリストを使用」でこのファイルを選び、シートは「一覧」を選びます。",
        "4. 同じページにある「差し込み印刷のお知らせ(文面).docx」を使うと、項目を入れた文面から始められます。",
        "5. 日付の形が変わるときは、Wordで Alt+F9 を押して { MERGEFIELD 面談日 \\@ \"M月d日\" } の形にし、もう一度 Alt+F9 で戻します(月のMは大文字)。",
        "※ 一覧と、差し込みで書き出したWordファイルは個人情報です。保存場所と共有の相手は、学校や自治体のルールに従ってください。",
        "※ 印刷した枚数と、名前と日時の組み合わせを確認し、配るときにも名前を見てください。",
    ])
    wb.save(OUT / "差し込み印刷の一覧.xlsx")


# ---------------------------------------------------------------- 第8回 小テストの結果の集計
def quiz():
    n_q = 10
    key = ["イ", "ア", "ウ", "エ", "イ", "ア", "ウ", "イ", "エ", "ア"]
    wb = Workbook()
    a = wb.create_sheet("解答", 0)
    wb.remove(wb["Sheet"])
    put(a, "A1", "正しい答えと配点", TITLE)
    head(a, 3, ["", *[f"問{i + 1}" for i in range(n_q)], "満点"])
    a["A4"], a["A5"] = "正答", "配点"
    for i in range(n_q):
        col = "BCDEFGHIJK"[i]
        a[f"{col}4"] = key[i]
        a[f"{col}5"] = 1
    a["L5"] = "=SUM(B5:K5)"
    box(a, "A3:L5")
    center(a, "A3:L5")
    widths(a, [8] + [6] * n_q + [7])

    rnd = random.Random(8)
    ans = wb.create_sheet("回答")
    put(ans, "A1", "回答(フォームの書き出しや紙の解答を、番号ごとに貼る)", TITLE)
    head(ans, 3, ["番号", *[f"問{i + 1}" for i in range(n_q)]])
    choices = ["ア", "イ", "ウ", "エ"]
    for s in range(40):
        r = 4 + s
        ans[f"A{r}"] = s + 1
        if s < 30:
            for i in range(n_q):
                col = "BCDEFGHIJK"[i]
                hit = 0.25 if i == 2 else 0.8      # 問3だけ正答が少ない例
                ans[f"{col}{r}"] = key[i] if rnd.random() < hit else rnd.choice(choices)
    box(ans, "A3:K43")
    center(ans, "A4:K43")
    widths(ans, [7] + [6] * n_q)
    ans.freeze_panes = "B4"

    sc = wb.create_sheet("採点")
    put(sc, "A1", "採点(自動。正解は配点の点数、不正解は0)", TITLE)
    head(sc, 3, ["番号", *[f"問{i + 1}" for i in range(n_q)], "合計"])
    for s in range(40):
        r = 4 + s
        sc[f"A{r}"] = f"=回答!A{r}"
        for i in range(n_q):
            col = "BCDEFGHIJK"[i]
            sc[f"{col}{r}"] = f'=IF(回答!{col}{r}="","",IF(回答!{col}{r}=解答!{col}$4,解答!{col}$5,0))'
        sc[f"L{r}"] = f'=IF(COUNT(B{r}:K{r})=0,"",SUM(B{r}:K{r}))'
    sc.conditional_formatting.add("B4:K43", FormulaRule(formula=['B4=0'], fill=RED))
    box(sc, "A3:L43")
    center(sc, "A4:L43")
    widths(sc, [7] + [6] * n_q + [7])
    sc.freeze_panes = "B4"

    sm = wb.create_sheet("集計")
    put(sm, "A1", "集計(正答率の低い問題を次の授業で取り上げる)", TITLE)
    head(sm, 3, ["", *[f"問{i + 1}" for i in range(n_q)]])
    sm["A4"], sm["A5"] = "解いた人数", "正答率(%)"
    for i in range(n_q):
        col = "BCDEFGHIJK"[i]
        sm[f"{col}4"] = f"=COUNT(採点!{col}4:{col}43)"
        sm[f"{col}5"] = (f'=IF({col}4=0,"",ROUND(COUNTIF(採点!{col}4:{col}43,">0")/{col}4*100,0))')
    sm.conditional_formatting.add("B5:K5", FormulaRule(formula=['AND(B5<>"",B5<50)'], fill=RED))
    box(sm, "A3:K5")
    center(sm, "A3:K5")
    sm["A7"], sm["B7"] = "受けた人数", '=COUNT(採点!L4:L43)'
    sm["A8"], sm["B8"] = "平均点", '=IF(B7=0,"",ROUND(AVERAGE(採点!L4:L43),1))'
    sm["A9"], sm["B9"] = "最高点", '=IF(B7=0,"",MAX(採点!L4:L43))'
    sm["A10"], sm["B10"] = "最低点", '=IF(B7=0,"",MIN(採点!L4:L43))'
    sm["A11"], sm["B11"] = "正答率が50%未満の問題数", '=COUNTIF(B5:K5,"<50")'
    widths(sm, [24] + [7] * n_q)
    howto(wb, [
        "小テストの結果の集計(第8回)の使い方",
        "このシートは、Googleフォームの自動採点を使わないとき(紙の小テストなど)や、書き出した回答を番号ごとに見直したいときの集計表です。Googleフォームそのものは、動画の手順で作ってください。",
        "1. 「解答」シートに、問1〜問10の正しい答えと配点を入れます。",
        "2. 「回答」シートに、番号ごとの答えを入れます(紙なら打ち込み、フォームなら書き出した答えの列を貼ります)。中の答えはすべてダミーです。",
        "3. 「採点」シートに、問題ごとの点数と合計が自動で出ます。不正解は薄い赤になります。",
        "4. 「集計」シートで、問題ごとの正答率・平均点などが分かります。正答率50%未満の問題は薄い赤になるので、次の授業で取り上げます。",
        "5. 答えは文字がぴったり同じときだけ正解になります(全角・半角や空白の違いでも不正解)。短い記述の問題は、不正解になった答えを必ず目で見てください。",
        "※ 解答と点数は個人情報です。見られる人を必要な人に限り、学校が認めていないAIや外部サービスには入れないでください。",
        NOTE_IDX,
    ])
    wb.save(OUT / "小テストの結果の集計.xlsx")


# ---------------------------------------------------------------- 第15回 問題バンク
def bank():
    wb = Workbook()
    b = wb.active
    b.title = "問題バンク"
    classes = ["A組", "B組", "C組"]
    head(b, 1, ["番号", "単元", "難易度", "問題文", "答え", "配点", *classes, "(A順)", "(B順)", "(C順)"])
    qs = [
        ("単元1", "基本", "3×4 を計算しなさい。", "12", 5),
        ("単元1", "基本", "15÷3 を計算しなさい。", "5", 5),
        ("単元1", "標準", "(2+3)×4 を計算しなさい。", "20", 5),
        ("単元1", "標準", "48÷(2×4) を計算しなさい。", "6", 5),
        ("単元1", "発展", "1から10までの整数の和を求めなさい。", "55", 10),
        ("単元2", "基本", "1.5+2.7 を計算しなさい。", "4.2", 5),
        ("単元2", "基本", "0.6×5 を計算しなさい。", "3", 5),
        ("単元2", "標準", "1/2+1/3 を計算しなさい。", "5/6", 5),
        ("単元2", "標準", "3/4÷3/8 を計算しなさい。", "2", 5),
        ("単元2", "発展", "0.25 を分数で表しなさい。", "1/4", 10),
        ("単元3", "基本", "1辺4cmの正方形の面積を求めなさい。", "16cm²", 5),
        ("単元3", "標準", "縦3cm、横5cmの長方形の周の長さを求めなさい。", "16cm", 5),
        ("単元3", "標準", "底辺6cm、高さ4cmの三角形の面積を求めなさい。", "12cm²", 5),
        ("単元3", "発展", "面積36cm²の正方形の1辺の長さを求めなさい。", "6cm", 10),
    ]
    marks = {"A組": {1, 2, 6, 7, 11, 3, 8, 12}, "B組": {1, 3, 4, 6, 8, 9, 12, 13},
             "C組": {3, 4, 5, 8, 9, 10, 13, 14}}
    for i in range(99):
        r = 2 + i
        if i < len(qs):
            b[f"A{r}"] = i + 1
            for col, v in zip("BCDEF", qs[i]):
                b[f"{col}{r}"] = v
            for col, c in zip("GHI", classes):
                if i + 1 in marks[c]:
                    b[f"{col}{r}"] = "○"
        for col, hcol in zip("GHI", "JKL"):
            b[f"{hcol}{r}"] = f'=IF({col}{r}="○",COUNTIF({col}$2:{col}{r},"○"),"")'
    box(b, "A1:I30")
    center(b, "A2:C100")
    center(b, "E2:I100")
    maru_list(b, "G2:I100")
    widths(b, [7, 9, 8, 44, 10, 7, 7, 7, 7, 7, 7, 7])
    for col in "JKL":
        b.column_dimensions[col].hidden = True
    b.freeze_panes = "A2"

    for c, col, hcol in zip(classes, "GHI", "JKL"):
        s = wb.create_sheet(f"{c}のテスト")
        put(s, "A1", f"{c}のテスト(問題バンクで○を付けた問題が出ます)", TITLE)
        s["A2"], s["B2"] = "問題数", f'=COUNTIF(問題バンク!{col}2:{col}100,"○")'
        s["C2"], s["D2"] = "合計点", f'=SUMIF(問題バンク!{col}2:{col}100,"○",問題バンク!F2:F100)'
        head(s, 4, ["問", "問題文", "配点", "答え(印刷しない)"])
        for k in range(30):
            r = 5 + k
            m = f"MATCH(ROWS($A$5:A{r}),問題バンク!${hcol}:${hcol},0)"
            s[f"A{r}"] = f'=IF(B{r}="","",ROWS($A$5:A{r}))'
            s[f"B{r}"] = f'=IFERROR(INDEX(問題バンク!$D:$D,{m}),"")'
            s[f"C{r}"] = f'=IFERROR(INDEX(問題バンク!$F:$F,{m}),"")'
            s[f"D{r}"] = f'=IFERROR(INDEX(問題バンク!$E:$E,{m}),"")'
        box(s, "A4:D34")
        center(s, "A5:A34")
        center(s, "C5:D34")
        widths(s, [6, 46, 7, 16])
    howto(wb, [
        "問題バンク(第15回)の使い方",
        "1. 「問題バンク」シートに、1問を1行で入れます。列は 番号・単元・難易度・問題文・答え・配点 です。番号は一度つけたら変えません。中の問題はすべてダミーです。",
        "2. 右の A組・B組・C組 の列で、そのクラスのテストに使う問題に ○ を付けます(セルを選ぶとプルダウンで選べます)。",
        "3. 「A組のテスト」などのシートに、○を付けた問題が上から順に出ます。上の行で、問題数と合計点を確かめます。",
        "4. 印刷するときは、D列(答え)を隠すか、答えだけ別に印刷して採点に使います。",
        "5. 問題は100行目まで、クラスのテストは30問まで出ます。",
        "【動画の式との違い】動画ではチェックボックスと FILTER の式でしたが、Excelでも同じように動くように、○ と見えない列(J〜L列)を使った INDEX/MATCH の式にしています。合計点は動画と同じ SUMIF です(TRUE の代わりに \"○\" で数えます)。",
        "※ 問題と答えのファイルは必要な人にだけ共有し、保管は学校の決まりに合わせてください。学年で同じテストと決まっているときは作り分けません。",
    ])
    wb.save(OUT / "問題バンク.xlsx")


# ---------------------------------------------------------------- 第16回 所見のための記録
def shoken():
    kanten = ["知識・技能", "思考・判断・表現", "主体的に学習に取り組む態度"]
    wb = Workbook()
    k = wb.active
    k.title = "記録"
    head(k, 1, ["日付", "番号", "観点", "場面", "できごと(事実を短く)"])
    sample = [
        (date(2027, 4, 12), 3, 2, "国語・話し合い", "反対の意見にも理由をつけて答えた"),
        (date(2027, 4, 12), 7, 3, "清掃", "使い終わった道具を全部そろえて片づけた"),
        (date(2027, 4, 14), 12, 1, "数学・小テスト", "前回まちがえた問題を自分で解き直していた"),
        (date(2027, 4, 15), 3, 3, "学級会", "まだ発言していない人に意見を聞いていた"),
        (date(2027, 4, 18), 20, 2, "理科・実験", "結果が予想と違った理由を2つ挙げた"),
        (date(2027, 4, 19), 7, 1, "英語・音読", "教科書の本文を手本の速さで読めた"),
        (date(2027, 4, 21), 15, 3, "係活動", "掲示物の貼り替えを声をかけられる前に始めた"),
    ]
    for i, (d, n, kk, scene, text) in enumerate(sample):
        r = 2 + i
        k[f"A{r}"], k[f"B{r}"], k[f"C{r}"], k[f"D{r}"], k[f"E{r}"] = d, n, kanten[kk - 1], scene, text
    for r in range(2, 501):
        k[f"A{r}"].number_format = "m/d"
    dv = DataValidation(type="list", formula1='"' + ",".join(kanten) + '"', allow_blank=True)
    k.add_data_validation(dv)
    dv.add("C2:C500")
    k.auto_filter.ref = "A1:E500"
    box(k, "A1:E60")
    center(k, "A2:B500")
    widths(k, [10, 10, 26, 16, 46])
    k.freeze_panes = "A2"

    m = wb.create_sheet("名簿")
    head(m, 1, ["番号", "記録の件数", *kanten])
    for i in range(40):
        r = 2 + i
        m[f"A{r}"] = i + 1
        m[f"B{r}"] = f"=COUNTIF(記録!$B$2:$B$500,A{r})"
        for col, kn in zip("CDE", kanten):
            m[f"{col}{r}"] = f'=COUNTIFS(記録!$B$2:$B$500,$A{r},記録!$C$2:$C$500,"{kn}")'
    m.conditional_formatting.add("B2:B41", FormulaRule(formula=['B2=0'], fill=RED))
    box(m, "A1:E41")
    center(m, "A2:E41")
    m.row_dimensions[1].height = 32
    widths(m, [7, 11, 12, 16, 22])
    m.freeze_panes = "A2"
    howto(wb, [
        "所見のための記録(第16回)の使い方",
        "1. 「記録」シートに、1回に1行、事実を短く書きます。列は 日付・番号・観点・場面・できごと です。生徒は名前ではなく番号で書きます。中の記録はすべて架空です。",
        "2. 観点は、セルを選ぶとプルダウンで選べます(知識・技能/思考・判断・表現/主体的に学習に取り組む態度)。",
        "3. 評価の言葉(えらい・すばらしい)より、何をしたかを書きます。",
        "4. 学期末には、見出しの ▼(フィルタ)で番号を選んで絞り込み、観点で並べ替えて読み返します。",
        "5. 「名簿」シートで、番号ごとの記録の件数と、観点ごとの件数が分かります。件数が0の番号は薄い赤になるので、記録が少ない生徒に目を向けられます。",
        "※ 番号と名前の対応は、学校で決められた名簿を使い、この表とは別の場所に置いてください。",
        "※ 生徒の記録は、外部のサービスや生成AIに入れないでください。共有・保管・処分は学校の決まりに合わせてください。",
    ])
    wb.save(OUT / "所見のための記録.xlsx")


# ---------------------------------------------------------------- 第21回 定期テストの出題表
def shutsudai():
    wb = Workbook()
    ws = wb.active
    ws.title = "出題表"
    put(ws, "A1", "定期テストの出題表(例)", TITLE)
    ws["A2"], ws["B2"] = "目標の満点", 100
    head(ws, 4, ["範囲", "知識・技能", "思考・判断・表現", "範囲の合計", "授業の時間", "配点の割合(%)", "時間の割合(%)"])
    rows = [("単元A", 15, 10, 6), ("単元B", 15, 10, 6), ("単元C", 10, 15, 5), ("単元D", 10, 15, 3)]
    for i, (name, a, b, h) in enumerate(rows):
        r = 5 + i
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"], ws[f"E{r}"] = name, a, b, h
    for r in range(5, 11):
        ws[f"D{r}"] = f'=IF(COUNT(B{r}:C{r})=0,"",SUM(B{r}:C{r}))'
        ws[f"F{r}"] = f'=IF(OR(D{r}="",$D$11=0),"",ROUND(D{r}/$D$11*100,0))'
        ws[f"G{r}"] = f'=IF(OR(E{r}="",$E$11=0),"",ROUND(E{r}/$E$11*100,0))'
    ws["A11"] = "合計"
    for col in "BCDE":
        ws[f"{col}11"] = f"=SUM({col}5:{col}10)"
    ws["A12"], ws["D12"] = "確認", '=IF(D11=B2,"OK","目標の満点と合っていません")'
    for c in ("A11", "A12"):
        ws[c].font = BOLD
    ws.conditional_formatting.add("D12", FormulaRule(formula=['$D$11<>$B$2'], fill=RED))
    ws.conditional_formatting.add(
        "F5:F10", FormulaRule(formula=['AND(F5<>"",G5<>"",ABS(F5-G5)>=10)'], fill=RED))
    box(ws, "A4:G12")
    center(ws, "B5:G12")
    ws.row_dimensions[4].height = 32
    widths(ws, [12, 12, 16, 12, 11, 13, 13])
    ws["A14"] = "※ 配点の割合と、授業の時間の割合が10ポイント以上違う範囲は、薄い赤になります(偏りの目安)。"
    ws["A15"] = "※ 範囲・観点・数字はすべて架空の例です。観点や配点は、学校の決まりに沿って決めてください。"

    p = wb.create_sheet("AIへの頼み方")
    put(p, "A1", "AIへの頼み方の型(コピーして使えます)", TITLE)
    lines = [
        "次の枠で、定期テストの設問案を作ってください。",
        "学年・教科：",
        "範囲と観点：",
        "形式・問題数・配点：",
        "難しさ・解く時間：",
        "各問に正答も付けてください。",
        "",
        "【例(架空)】",
        "学年・教科：中学2年・英語",
        "範囲と観点：単元A・知識を問う",
        "形式：選択式5問、記述式2問",
        "難しさ：基礎中心、解く時間は30分",
        "",
        "【入れないもの】教科書や問題集の文章、生徒の名前や点数",
        "【AIの案はたたき台】自分で解いて正答を確かめ、あいまいな問い・範囲外・既存の問題と似ていないかを直してから使います。",
        "使う前に、学校や教育委員会の生成AI利用のルールを確認してください。",
    ]
    for i, t in enumerate(lines):
        p[f"A{3 + i}"] = t
    widths(p, [90])
    howto(wb, [
        "定期テストの出題表(第21回)の使い方",
        "1. 「出題表」シートで、縦に範囲、横に観点を並べ、配点を入れます。範囲は6行まで入ります。",
        "2. 「範囲の合計」と下の「合計」が自動で出ます。合計が「目標の満点」と違うと、確認の欄が薄い赤になります。",
        "3. 「授業の時間」に、その範囲を扱った時間数を入れると、配点の割合と時間の割合を比べられます。10ポイント以上違うと薄い赤になります。",
        "4. 観点の列を増やすときは、C列とD列の間に列を入れ、合計の式の範囲を広げてください。",
        "5. 「AIへの頼み方」シートの型に、出題表の枠だけを書いて、AIに設問案を頼みます。",
        "※ 範囲・観点・配点はすべて架空の例です。作成途中のテストは、学校の決まりに従って保管してください。",
    ])
    wb.save(OUT / "定期テストの出題表.xlsx")


if __name__ == "__main__":
    meibo()
    sashikomi()
    quiz()
    bank()
    shoken()
    shutsudai()
    print("書き出し:", sorted(p.name for p in OUT.glob("*.xlsx")))
