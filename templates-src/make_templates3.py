"""配布用テンプレート(.xlsx)の追加分その2(第27・30・36・37・38回)。ダミーデータのみ。
使い方: python3 templates-src/make_templates3.py  → templates/ に書き出す
"""
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Alignment, PatternFill
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

from make_templates import OUT, put, head, box, widths, center, maru_list, howto, RED, GREEN, BOLD, TITLE

YELLOW = PatternFill("solid", bgColor="FFF3C4")
GRAY = PatternFill("solid", bgColor="E6E6E6")


def plist(ws, rng, items):
    dv = DataValidation(type="list", formula1='"' + ",".join(items) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(rng)


def wrap(ws, rng):
    for row in ws[rng]:
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")


def lines_sheet(wb, title, heading, lines):
    s = wb.create_sheet(title)
    put(s, "A1", heading, TITLE)
    for i, t in enumerate(lines):
        s[f"A{3 + i}"] = t
    widths(s, [90])
    return s


# ---------------------------------------------------------------- 第27回 課題ごとのAIのルール
def ai_rule():
    use = ["使わない", "条件つきで使う", "自由に使う"]
    wb = Workbook()
    ws = wb.active
    ws.title = "課題ごとのルール"
    put(ws, "A1", "課題ごとのAIのルール(例)", TITLE)
    head(ws, 3, ["番号", "課題", "伸ばしたい力", "AIが代わりにやってしまうか", "AIの使用",
                 "使ってよいこと", "禁止すること", "記録すること", "評価の視点(先に決める)"])
    rows = [
        ("学習のまとめレポート", "学んだことを自分の言葉でまとめる力", "一部", "条件つきで使う",
         "自分の文章の見直しの相談", "AIの文章をそのまま提出", "サービス名・入力した文・使った日付",
         "授業での学び/事実の誤り"),
        ("夏休みの作文", "自分の経験を書き表す力", "はい", "使わない",
         "", "AIに文章を書かせる", "", "自分の経験が書かれているか"),
        ("調べ学習の発表", "調べたことを整理して伝える力", "いいえ", "自由に使う",
         "調べ方の相談・資料の要約", "出典を確かめずに使う", "サービス名・入力した文・使った日付",
         "出典を自分で確かめたか/質問に答えられるか"),
    ]
    for i in range(20):
        r = 4 + i
        ws[f"A{r}"] = i + 1
        if i < len(rows):
            for col, v in zip("BCDEFGHI", rows[i]):
                ws[f"{col}{r}"] = v
    plist(ws, "D4:D23", ["はい", "一部", "いいえ"])
    plist(ws, "E4:E23", use)
    ws.conditional_formatting.add(
        "D4:E23", FormulaRule(formula=['AND($D4="はい",$E4="自由に使う")'], fill=GRAY))
    ws.conditional_formatting.add("E4:E23", FormulaRule(formula=['$E4="使わない"'], fill=RED))
    ws.conditional_formatting.add("E4:E23", FormulaRule(formula=['$E4="条件つきで使う"'], fill=YELLOW))
    ws.conditional_formatting.add("E4:E23", FormulaRule(formula=['$E4="自由に使う"'], fill=GREEN))
    box(ws, "A3:I23")
    center(ws, "A4:A23")
    wrap(ws, "B4:I23")
    ws.row_dimensions[3].height = 48  # 見出しが3行になる列があるため(Googleでも切れない高さ)
    widths(ws, [6, 20, 22, 17, 18, 22, 22, 22, 26])
    ws.freeze_panes = "C4"

    g = wb.create_sheet("生徒に伝える型")
    put(g, "A1", "生徒に伝える型(番号を入れると、ルールの表から文が入ります)", TITLE)
    g["A3"], g["B3"] = "課題の番号", 1
    g["B3"].fill = PatternFill("solid", fgColor="FFF3C4")
    items = [("課題", "B"), ("AIの使用", "E"), ("使ってよいこと", "F"), ("記録すること", "H"),
             ("禁止すること", "G")]
    for i, (label, col) in enumerate(items):
        r = 5 + i
        idx = f"INDEX(課題ごとのルール!${col}$4:${col}$23,MATCH($B$3,課題ごとのルール!$A$4:$A$23,0))"
        g[f"A{r}"] = label + "："
        g[f"B{r}"] = f'=IFERROR(IF({idx}="","(なし)",{idx}),"")'
    g["A10"], g["B10"] = "守れない時は：", "先生に相談する"
    g["A11"], g["B11"] = "大事なこと：", "事実は自分で確かめる。名前や住所など個人の情報は入力しない。"
    for r in range(5, 12):
        g[f"A{r}"].font = BOLD
        g[f"B{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    box(g, "A5:B11")
    widths(g, [20, 70])

    k = wb.create_sheet("AIを使ったときの記録(生徒用)")
    put(k, "A1", "AIを使ったときの記録(生徒が書く)", TITLE)
    head(k, 3, ["使った日付", "サービス名", "入力した文", "どこに使ったか", "自分で確かめたこと"])
    k["A4"], k["B4"], k["C4"], k["D4"], k["E4"] = (
        date(2027, 6, 10), "(サービス名)", "この文の分かりにくい所を教えて", "2段落目の見直し", "直した文を自分で読み返した")
    for r in range(4, 24):
        k[f"A{r}"].number_format = "m/d"
    box(k, "A3:E23")
    wrap(k, "B4:E23")
    widths(k, [12, 16, 34, 20, 26])
    howto(wb, [
        "課題ごとのAIのルール(第27回)の使い方",
        "1. 「課題ごとのルール」シートに、課題を1行ずつ書きます。基準は「その課題で伸ばしたい力を、AIが代わりにやってしまうか」です。",
        "2. 「AIの使用」は、使わない(赤)/条件つきで使う(黄)/自由に使う(緑)からプルダウンで選びます。代わりにやってしまう(はい)のに「自由に使う」にすると灰色になります(見直しの目安)。",
        "3. 「生徒に伝える型」シートで課題の番号を入れると、その課題のルールが生徒向けの文で並びます。印刷や、配布用の資料に貼って使います。",
        "4. 「AIを使ったときの記録(生徒用)」シートは、生徒が サービス名・入力した文・使った日付 を残すための型です。",
        "5. 評価の視点(自分の経験・授業での学び・事実の誤りなど)は、課題を出す前に決めておきます。判定ツールの結果だけで決めつけません。",
        "※ 学校や教育委員会の方針が先です。その範囲で課題ごとに決めてください。サービスの約款や年齢の条件も確認してください。",
        "※ 中の課題とルールはすべて架空の例です。参考: 文部科学省「初等中等教育段階における生成AIの利活用に関するガイドライン(Ver.2.0)」。",
    ])
    wb.save(OUT / "課題ごとのAIのルール.xlsx")


# ---------------------------------------------------------------- 第30回 議事録の型
def minutes():
    wb = Workbook()
    ws = wb.active
    ws.title = "議事録"
    put(ws, "A1", "議事録(例)", TITLE)
    for i, (k, v) in enumerate([("日時", "2027/5/12 15:30〜16:10"), ("場所", "会議室"),
                                ("出席者", "先生A・先生B・先生C・先生D(記号)"), ("次回の予定", "5/26 15:30〜")]):
        ws[f"A{2 + i}"], ws[f"B{2 + i}"] = k, v
        ws[f"A{2 + i}"].font = BOLD
    head(ws, 7, ["議題", "決まったこと", "理由", "担当", "期限", "済", "残り日数"])
    rows = [
        ("運動会の係分担", "係の割り振り案で進める", "昨年の分担で問題がなかった", "先生A", date(2027, 5, 19), "○"),
        ("運動会の係分担", "雨天時の連絡文を作る", "前日に判断するため", "先生B", date(2027, 5, 20), ""),
        ("学年通信", "6月号の締切を決める", "印刷の予定に合わせる", "先生C", date(2027, 5, 24), ""),
        ("備品", "要確認(数を数えてから決める)", "", "先生D", date(2027, 5, 17), ""),
    ]
    for i in range(20):
        r = 8 + i
        if i < len(rows):
            for col, v in zip("ABCDEF", rows[i]):
                if v != "":
                    ws[f"{col}{r}"] = v
        ws[f"E{r}"].number_format = "m/d"
        ws[f"G{r}"] = f'=IF(OR(E{r}="",F{r}="○"),"",E{r}-TODAY())'
    maru_list(ws, "F8:F27")
    ws.conditional_formatting.add("A8:G27", FormulaRule(formula=['$F8="○"'], fill=GRAY))
    ws.conditional_formatting.add(
        "A8:G27", FormulaRule(formula=['AND($E8<>"",$F8<>"○",$E8<TODAY())'], fill=RED))
    ws.conditional_formatting.add("B8:B27", FormulaRule(formula=['ISNUMBER(SEARCH("要確認",$B8))'], fill=YELLOW))
    box(ws, "A7:G27")
    center(ws, "D8:G27")
    wrap(ws, "A8:C27")
    widths(ws, [18, 30, 26, 10, 9, 6, 10, 3, 14, 6])
    put(ws, "I7", "まとめ", BOLD)
    ws["I8"], ws["J8"] = "決まったこと", '=COUNTA(B8:B27)'
    ws["I9"], ws["J9"] = "済", '=COUNTIF(F8:F27,"○")'
    ws["I10"], ws["J10"] = "残り", "=J8-J9"
    ws["I11"], ws["J11"] = "期限を過ぎた", '=COUNTIFS(E8:E27,"<"&TODAY(),F8:F27,"<>○")'
    ws["I12"], ws["J12"] = "要確認", '=COUNTIF(B8:B27,"*要確認*")'
    ws.freeze_panes = "A8"

    lines_sheet(wb, "AIへの頼み方", "AIで整理するときの頼み方の型(コピーして使えます)", [
        "次のメモを、決定事項・担当・期限に整理してください。",
        "決定事項を先頭に、担当と期限は表にしてください。",
        "不明な点は「要確認」としてください。",
        "(ここにメモを貼る。個人名は記号に置き換えてから)",
        "",
        "【注意】生徒や保護者の個人情報、機密にあたる内容は外部のサービスに入れません。入れる前に学校の決まりを確認します。",
        "【注意】AIの整理は、元のメモと照らして確認してから共有します。",
    ])
    howto(wb, [
        "議事録の型(第30回)の使い方",
        "1. 会議の前に、日時・場所・出席者・議題を入れておきます。出席者は記号でも構いません。",
        "2. 会議中は、発言を全部書かず、「決まったこと・担当・期限」を優先して短くメモします。迷ったら「要確認」と書きます(黄色になります)。",
        "3. 最後に、決まったこと・担当・期限を読み上げて確認します。",
        "4. その日のうちに整え、必要な人にだけ共有します。終わった項目は「済」に ○ を入れると灰色になります。期限を過ぎて済でない項目は薄い赤になります。",
        "5. 右の「まとめ」で、決まったことの数・済・残り・期限を過ぎた数・要確認の数が分かります。",
        "6. ファイルをコピーして、次の会議に使い回します。",
        "※ 録音などを使う場合は参加者に確認し、学校の決まりに従ってください。中身はすべて架空の例です。",
    ])
    wb.save(OUT / "議事録の型.xlsx")


# ---------------------------------------------------------------- 第36回 授業の振り返り
def reflection():
    wb = Workbook()
    ws = wb.active
    ws.title = "振り返りの記録"
    head(ws, 1, ["日付", "クラス", "単元", "ねらいへの届き具合(○△×)", "つまずいた所(どの場面で)",
                 "次に直すこと(1つ)", "次の授業の前に見た"])
    rows = [
        (date(2027, 5, 10), "1組", "単元A", "△", "例題のあと、練習問題の2問目で止まった", "例題と練習の間に、似た問題を1問はさむ", "○"),
        (date(2027, 5, 10), "2組", "単元A", "○", "特になし", "このまま。説明を少し短くする", "○"),
        (date(2027, 5, 11), "1組", "単元A", "○", "前回はさんだ問題で解けた", "まとめの時間を2分ふやす", ""),
        (date(2027, 5, 12), "3組", "単元A", "×", "話し合いの指示が伝わらず、始めるまでに時間がかかった", "指示を板書してから話し合わせる", ""),
    ]
    for i in range(200):
        r = 2 + i
        if i < len(rows):
            for col, v in zip("ABCDEFG", rows[i]):
                if v != "":
                    ws[f"{col}{r}"] = v
        ws[f"A{r}"].number_format = "m/d"
    plist(ws, "D2:D201", ["○", "△", "×"])
    maru_list(ws, "G2:G201")
    ws.conditional_formatting.add("D2:D201", FormulaRule(formula=['$D2="×"'], fill=RED))
    ws.conditional_formatting.add("D2:D201", FormulaRule(formula=['$D2="△"'], fill=YELLOW))
    ws.auto_filter.ref = "A1:G201"
    box(ws, "A1:G40")
    center(ws, "A2:D201")
    center(ws, "G2:G201")
    wrap(ws, "E2:F201")
    ws.row_dimensions[1].height = 48  # 見出しが3行になる列があるため
    widths(ws, [10, 11, 10, 19, 34, 32, 18])
    ws.freeze_panes = "A2"

    s = wb.create_sheet("クラスごとのまとめ")
    put(s, "A1", "クラスごとのまとめ(A列にクラス名を入れる)", TITLE)
    head(s, 3, ["クラス", "記録の数", "○", "△", "×", "○の割合(%)"])
    for i, c in enumerate(["1組", "2組", "3組", "4組", "", ""]):
        r = 4 + i
        if c:
            s[f"A{r}"] = c
        s[f"B{r}"] = f'=IF(A{r}="","",COUNTIF(振り返りの記録!$B$2:$B$201,A{r}))'
        for col, mark in zip("CDE", "○△×"):
            s[f"{col}{r}"] = (f'=IF(A{r}="","",COUNTIFS(振り返りの記録!$B$2:$B$201,$A{r},'
                              f'振り返りの記録!$D$2:$D$201,"{mark}"))')
        s[f"F{r}"] = f'=IF(OR(A{r}="",B{r}=0),"",ROUND(C{r}/B{r}*100,0))'
    box(s, "A3:F9")
    center(s, "A4:F9")
    widths(s, [14, 10, 7, 7, 7, 12])
    s["A11"] = "単元の終わりに見返して、よかった点・課題・来年へのメモを整理します。"
    s["A12"], s["A13"], s["A14"] = "よかった点：", "課題：", "来年へのメモ："
    howto(wb, [
        "授業の振り返り(第36回)の使い方",
        "1. 見る点は3つ: ねらいに届いたか(○△×)/つまずいた所(誰が、ではなく、どの場面で)/次に直すこと(1つだけ)。",
        "2. 授業の直後に1分で、「振り返りの記録」シートに1行書きます。△は黄色、×は薄い赤になります。書けない日はあきらめて、次の授業からまた始めます。",
        "3. 次の授業の前に1分見て、見たら「次の授業の前に見た」に ○ を入れます。",
        "4. 見出しの ▼(フィルタ)でクラスや単元を絞り込めます。複数のクラスで教えているなら、並べて比べます。",
        "5. 「クラスごとのまとめ」シートで、クラスごとの○△×の数が分かります。単元の終わりには、よかった点・課題・来年へのメモを書いて、プリントやスライドに反映します。",
        "※ 生徒の個人名や評価に関わることは書かない形にしています。書き方と置き場所は学校の決まりに従ってください。",
        "※ 振り返りは反省文ではありません。短く続けることを優先します。中身はすべて架空の例です。",
    ])
    wb.save(OUT / "授業の振り返り.xlsx")


# ---------------------------------------------------------------- 第37回 学期末の仕事の前倒し
def term_end():
    kinds = ["成績・評価", "書類・報告", "片づけ・引き継ぎ"]
    wb = Workbook()
    ws = wb.active
    ws.title = "書き出し"
    put(ws, "A1", "学期末の仕事の書き出し(例)", TITLE)
    head(ws, 3, ["区分", "仕事名", "締切", "かかる時間(分)", "重い", "分けた作業", "着手する日", "終わったら○", "確認"])
    rows = [
        ("成績・評価", "テストの点数を入力する", date(2027, 7, 9), 60, "", "1組・2組 / 3組・4組", date(2027, 7, 1), "○"),
        ("成績・評価", "所見の下書き", date(2027, 7, 14), 240, "○", "記録を読む / 1日5人ずつ書く", date(2027, 6, 21), ""),
        ("書類・報告", "学年会計の報告", date(2027, 7, 12), 90, "", "領収書を集める / 表に入れる / 見てもらう", date(2027, 7, 2), ""),
        ("書類・報告", "行事の反省のまとめ", date(2027, 7, 16), 45, "", "", date(2027, 7, 8), ""),
        ("片づけ・引き継ぎ", "教室の掲示物を外す", date(2027, 7, 19), 30, "", "", date(2027, 7, 15), ""),
        ("片づけ・引き継ぎ", "引き継ぎメモを書く", date(2027, 7, 20), 60, "○", "手順を書き出す / 置き場所を書く", date(2027, 7, 5), ""),
    ]
    for i in range(40):
        r = 4 + i
        if i < len(rows):
            for col, v in zip("ABCDEFGH", rows[i]):
                if v != "":
                    ws[f"{col}{r}"] = v
        ws[f"C{r}"].number_format = "m/d"
        ws[f"G{r}"].number_format = "m/d"
        ws[f"I{r}"] = (f'=IF(B{r}="","",IF(H{r}="○","済",IF(AND(G{r}<>"",C{r}<>"",G{r}>C{r}),'
                       f'"着手が締切より後",IF(C{r}="","締切を入れる",IF(C{r}<TODAY(),"締切を過ぎた",'
                       f'IF(C{r}-TODAY()<=7,"あと"&(C{r}-TODAY())&"日",""))))))')
    plist(ws, "A4:A43", kinds)
    maru_list(ws, "E4:E43")
    maru_list(ws, "H4:H43")
    ws.conditional_formatting.add("A4:I43", FormulaRule(formula=['$H4="○"'], fill=GRAY))
    ws.conditional_formatting.add(
        "I4:I43", FormulaRule(formula=['OR($I4="締切を過ぎた",$I4="着手が締切より後")'], fill=RED))
    ws.conditional_formatting.add("I4:I43", FormulaRule(formula=['LEFT($I4,2)="あと"'], fill=YELLOW))
    ws.conditional_formatting.add("E4:E43", FormulaRule(formula=['$E4="○"'], fill=YELLOW))
    box(ws, "A3:I43")
    center(ws, "C4:E43")
    center(ws, "G4:I43")
    wrap(ws, "B4:B43")
    wrap(ws, "F4:F43")
    ws.row_dimensions[3].height = 32
    widths(ws, [23, 24, 8, 11, 6, 32, 10, 10, 16])
    ws.freeze_panes = "C4"

    s = wb.create_sheet("まとめ")
    put(s, "A1", "まとめ", TITLE)
    head(s, 3, ["区分", "仕事の数", "済", "残り", "残りの時間(分)"])
    for i, k in enumerate(kinds):
        r = 4 + i
        s[f"A{r}"] = k
        s[f"B{r}"] = f"=COUNTIF(書き出し!$A$4:$A$43,A{r})"
        s[f"C{r}"] = f'=COUNTIFS(書き出し!$A$4:$A$43,A{r},書き出し!$H$4:$H$43,"○")'
        s[f"D{r}"] = f"=B{r}-C{r}"
        s[f"E{r}"] = f'=SUMIFS(書き出し!$D$4:$D$43,書き出し!$A$4:$A$43,A{r},書き出し!$H$4:$H$43,"<>○")'
    s["A7"] = "合計"
    s["A7"].font = BOLD
    for col in "BCDE":
        s[f"{col}7"] = f"=SUM({col}4:{col}6)"
    s["A9"], s["B9"] = "残りの時間(時間)", "=ROUND(E7/60,1)"
    s["A10"], s["B10"] = "締切まで7日以内で未完了", '=COUNTIF(書き出し!I4:I43,"あと*")'
    s["A11"], s["B11"] = "締切を過ぎた", '=COUNTIF(書き出し!I4:I43,"締切を過ぎた")'
    box(s, "A3:E7")
    center(s, "B4:E7")
    widths(s, [26, 10, 7, 7, 14])
    howto(wb, [
        "学期末の仕事の前倒し(第37回)の使い方",
        "1. 「書き出し」シートに、学期末の仕事を全部書き出します。区分は 成績・評価/書類・報告/片づけ・引き継ぎ からプルダウンで選びます。前の学期や前年の記録も参考にします。",
        "2. 締切(日付)と、かかる時間の見積もり(分)を入れます。重い仕事には「重い」に ○ を付けます(黄色)。",
        "3. 1回で終わる量まで小さく分けて「分けた作業」に書き、着手する日を決めます。締切の直前の週は、あえて空けておきます。",
        "4. 「確認」の列に、締切まで7日以内(黄)・締切を過ぎた(赤)・着手が締切より後(赤)が出ます。終わったら ○ を入れると灰色になります。",
        "5. 「まとめ」シートで、区分ごとの残りの数と、残りの時間の合計が分かります。",
        "※ 成績や所見など個人に関わる資料は、保存場所や持ち出しを学校の決まりに従って扱ってください。中身はすべて架空の例です。",
        "※ 一人で抱えず、手が回らないことは早めに相談してください。",
    ])
    wb.save(OUT / "学期末の仕事の前倒し.xlsx")


# ---------------------------------------------------------------- 第38回 頼まれごとの優先順位
def requests():
    wb = Workbook()
    ws = wb.active
    ws.title = "頼まれごと"
    put(ws, "A1", "頼まれごとの記録(例)", TITLE)
    head(ws, 3, ["受けた日", "頼んだ人(記号)", "何を", "いつまでに", "かかる時間の目安", "誰が決めるか",
                 "今の仕事への影響", "重要", "急ぎ", "分け方", "返事", "済"])
    rows = [
        (date(2027, 5, 10), "先生A", "学年だよりの原稿1本", date(2027, 5, 14), "30分", "学年主任", "なし", "○", "○", "", "引き受ける", "○"),
        (date(2027, 5, 11), "先生B", "研修の資料づくりの手伝い", date(2027, 6, 10), "2時間", "先生B", "週の空きコマを使う", "○", "", "", "調整して引き受ける", ""),
        (date(2027, 5, 12), "先生C", "印刷物の数の確認", date(2027, 5, 13), "10分", "先生C", "なし", "", "○", "", "引き受ける", ""),
        (date(2027, 5, 12), "先生D", "使っていない資料の整理", "", "1時間", "未定", "テスト前で時間がない", "", "", "", "今回は難しい", ""),
    ]
    for i in range(40):
        r = 4 + i
        if i < len(rows):
            for col, v in zip("ABCDEFGHIJKL", rows[i]):
                if v != "":
                    ws[f"{col}{r}"] = v
        ws[f"A{r}"].number_format = "m/d"
        ws[f"D{r}"].number_format = "m/d"
        ws[f"J{r}"] = (f'=IF(C{r}="","",IF(AND(H{r}="○",I{r}="○"),"すぐやる",IF(H{r}="○","日程に置く",'
                       f'IF(I{r}="○","短く済ます・頼む","見直す"))))')
    maru_list(ws, "H4:I43")
    maru_list(ws, "L4:L43")
    plist(ws, "K4:K43", ["引き受ける", "調整して引き受ける", "今回は難しい"])
    ws.conditional_formatting.add("A4:L43", FormulaRule(formula=['$L4="○"'], fill=GRAY))
    ws.conditional_formatting.add("J4:J43", FormulaRule(formula=['$J4="すぐやる"'], fill=RED))
    ws.conditional_formatting.add("J4:J43", FormulaRule(formula=['$J4="日程に置く"'], fill=GREEN))
    ws.conditional_formatting.add("J4:J43", FormulaRule(formula=['$J4="短く済ます・頼む"'], fill=YELLOW))
    box(ws, "A3:L43")
    center(ws, "A4:B43")
    center(ws, "D4:E43")
    center(ws, "H4:L43")
    wrap(ws, "C4:C43")
    wrap(ws, "G4:G43")
    ws.row_dimensions[3].height = 32
    widths(ws, [8, 11, 24, 10, 10, 11, 18, 6, 6, 20, 24, 5])
    ws.freeze_panes = "D4"

    s = wb.create_sheet("4つの分け方")
    put(s, "A1", "重要さと急ぎ度で4つに分ける", TITLE)
    s["B3"], s["C3"] = "急ぎ", "急ぎでない"
    s["A4"], s["A5"] = "重要", "重要でない"
    s["B4"], s["C4"] = "すぐやる", "日程に置く"
    s["B5"], s["C5"] = "短く済ます・頼む", "見直す"
    for c in ("B3", "C3", "A4", "A5"):
        s[c].font = BOLD
    box(s, "A3:C5")
    center(s, "A3:C5")
    for r in (4, 5):
        s.row_dimensions[r].height = 40
    put(s, "A7", "済でない頼まれごとの数", BOLD)
    for i, k in enumerate(["すぐやる", "日程に置く", "短く済ます・頼む", "見直す"]):
        r = 8 + i
        s[f"A{r}"] = k
        s[f"B{r}"] = f'=COUNTIFS(頼まれごと!$J$4:$J$43,A{r},頼まれごと!$L$4:$L$43,"<>○")'
    box(s, "A8:B11")
    center(s, "B8:B11")
    widths(s, [22, 18, 18])

    lines_sheet(wb, "確認の型", "頼まれたときの確認の型(コピーして使えます)", [
        "何を：",
        "いつまでに：",
        "かかる時間の目安：",
        "誰が決めるか：",
        "今の仕事への影響：",
        "",
        "【返事の3つ】そのまま引き受ける/条件を調整して引き受ける(期限の相談・量を減らす・分担の相談)/今回は難しいと伝える",
        "【断るとき】理由を短く、できることも一緒に伝える。",
        "【引き受けたら】内容と期限を書いて残し、終わったら報告する。",
    ])
    howto(wb, [
        "頼まれごとの優先順位(第38回)の使い方",
        "1. 頼まれたら、その場で即答せず、「確認の型」の5つ(何を・いつまでに・かかる時間・誰が決めるか・今の仕事への影響)を聞きます。",
        "2. 「頼まれごと」シートに1行で書き、「重要」「急ぎ」に当てはまれば ○ を付けます。",
        "3. 「分け方」の列に、すぐやる(赤)/日程に置く(緑)/短く済ます・頼む(黄)/見直す が自動で出ます。",
        "4. 返事は、引き受ける/調整して引き受ける/今回は難しい からプルダウンで選びます。終わったら「済」に ○ を入れると灰色になります。",
        "5. 「4つの分け方」シートで、済でない頼まれごとが4つのどこに何件あるか分かります。",
        "※ 校務分掌や上司からの指示は、決まりや役割に沿って確認してください。頼んだ人は記号で書く形にしています。中身はすべて架空の例です。",
    ])
    wb.save(OUT / "頼まれごとの優先順位.xlsx")


if __name__ == "__main__":
    ai_rule()
    minutes()
    reflection()
    term_end()
    requests()
    print("書き出し:", sorted(p.name for p in OUT.glob("*.xlsx")))
