// 配布用 Word の型(第7・13・26・33回)。中身はすべてダミー・空欄。
// 使い方: cd templates-src && node make_word.js  → templates/ に .docx を書き出す
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType,
  BorderStyle, HeadingLevel, LevelFormat, SimpleField, TableOfContents, Footer, PageNumber,
  VerticalAlign, ShadingType,
} = require("docx");

const OUT = path.join(__dirname, "..", "templates");
// 書体: GoogleドキュメントとWindowsのWordの両方にある BIZ UDPゴシック(英語名で入れると両方で見つかる)
const FONT = { ascii: "BIZ UDPGothic", hAnsi: "BIZ UDPGothic", eastAsia: "BIZ UDPGothic" };
const A4 = { width: 11906, height: 16838 };
const MARGIN = { top: 850, bottom: 850, left: 907, right: 907 }; // 約15〜16mm
const CONTENT_W = A4.width - MARGIN.left - MARGIN.right; // 10092
const LINE = { style: BorderStyle.SINGLE, size: 6, color: "000000" };
const THIN = { style: BorderStyle.SINGLE, size: 4, color: "808080" };
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };

const styles = {
  default: { document: { run: { font: FONT, size: 22 }, paragraph: { spacing: { line: 340 } } } },
  paragraphStyles: [
    { id: "Title", name: "Title", basedOn: "Normal", next: "Normal",
      run: { font: FONT, size: 36, bold: true },
      paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 0, after: 200 }, keepNext: true } },
    { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { font: FONT, size: 26, bold: true },
      paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 0,
        border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: "000000", space: 2 } } } },
    { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { font: FONT, size: 23, bold: true },
      paragraph: { spacing: { before: 160, after: 60 }, keepNext: true, outlineLevel: 1 } },
  ],
};
const numbering = {
  config: [
    { reference: "num", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 420, hanging: 420 } } } }] },
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "・", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 420, hanging: 420 } } } }] },
  ],
};

const P = (text, opt = {}) => new Paragraph({ children: [new TextRun({ text, ...(opt.run || {}) })], ...opt.p });
const empty = (n = 1) => Array.from({ length: n }, () => new Paragraph({ children: [] }));
const cell = (children, width, opt = {}) => new TableCell({
  children: Array.isArray(children) ? children : [children], width: { size: width, type: WidthType.DXA },
  margins: { top: 80, bottom: 80, left: 120, right: 120 }, verticalAlign: VerticalAlign.CENTER, ...opt,
});
const table = (widths, rows, borders) => new Table({
  width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows,
  borders: borders || { top: LINE, bottom: LINE, left: LINE, right: LINE, insideHorizontal: LINE, insideVertical: LINE },
});
// 書き込み用の枠(高さを決めた1マスの表)
const box = (heightTwips, children = [new Paragraph({ children: [] })]) => table([CONTENT_W], [
  new TableRow({ height: { value: heightTwips, rule: "atLeast" }, children: [new TableCell({
    children, width: { size: CONTENT_W, type: WidthType.DXA }, verticalAlign: VerticalAlign.TOP,
    margins: { top: 100, bottom: 100, left: 160, right: 160 } })] }),
]);
const pageFooter = () => ({ default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
  children: [new TextRun({ children: [PageNumber.CURRENT] })] })] }) });

async function save(doc, name) {
  const buf = await Packer.toBuffer(doc);
  fs.writeFileSync(path.join(OUT, name), buf);
  console.log("書き出し:", name);
}
const section = (children, extra = {}) => ({ properties: { page: { size: A4, margin: MARGIN } }, children, ...extra });

// ---------------------------------------------------------------- 第7回 差し込み印刷のお知らせ(文面)
function mergeLetter() {
  const mf = (name) => new SimpleField(`MERGEFIELD ${name}`, `«${name}»`);
  const w = [2400, CONTENT_W - 2400];
  const row = (k, v) => new TableRow({ children: [cell(P(k, { run: { bold: true } }), w[0]), cell(v, w[1])] });
  return new Document({
    styles, numbering,
    sections: [section([
      P("【令和〇年〇月〇日】", { p: { alignment: AlignmentType.RIGHT } }),
      new Paragraph({ children: [mf("組"), new TextRun("　"), mf("番号"), new TextRun("番　"), mf("氏名"),
        new TextRun("　さんの保護者様")] }),
      P("【学校名】　【〇年〇組担任　〇〇〇〇】", { p: { alignment: AlignmentType.RIGHT, spacing: { after: 240 } } }),
      new Paragraph({ style: "Title", children: [new TextRun("個人面談のお知らせ")] }),
      P("日頃より、本校の教育活動にご理解とご協力をいただき、ありがとうございます。"),
      P("下記の日時で個人面談を行います。お忙しいところ恐れ入りますが、よろしくお願いいたします。",
        { p: { spacing: { after: 200 } } }),
      P("記", { p: { alignment: AlignmentType.CENTER, spacing: { after: 120 } } }),
      table(w, [
        row("日にち", new Paragraph({ children: [new SimpleField('MERGEFIELD 面談日 \\@ "M月d日"', "«面談日»")] })),
        row("時間", new Paragraph({ children: [mf("時間")] })),
        row("場所", P("【〇年〇組の教室】")),
      ]),
      ...empty(),
      new Paragraph({ numbering: { reference: "bul", level: 0 }, children: [new TextRun(
        "ご都合が悪い場合は、【〇月〇日】までに【連絡帳】でお知らせください。")] }),
      new Paragraph({ numbering: { reference: "bul", level: 0 }, children: [new TextRun(
        "時間は1人【15分】の予定です。")] }),
      P("以上", { p: { alignment: AlignmentType.RIGHT, spacing: { before: 200 } } }),
    ])],
  });
}

// ---------------------------------------------------------------- 第13回 授業プリントの型
function lessonPrint() {
  const w1 = [1600, 5200, 1100, CONTENT_W - 1600 - 5200 - 1100];
  const w2 = [700, 1300, 900, 1300, 900, CONTENT_W - 700 - 1300 - 900 - 1300 - 900];
  const k = (t, w) => cell(P(t, { run: { bold: true }, p: { alignment: AlignmentType.CENTER } }), w,
    { shading: { type: ShadingType.CLEAR, fill: "EDEDED", color: "auto" } });
  const v = (w) => cell(new Paragraph({ children: [] }), w);
  const act = (n) => [
    new Paragraph({ style: "Heading2", numbering: { reference: "num", level: 0 },
      children: [new TextRun(`【活動${n}の指示を書く】`)] }),
    box(1400),
  ];
  return new Document({
    styles, numbering,
    sections: [section([
      table(w1, [new TableRow({ height: { value: 560, rule: "atLeast" }, children: [k("単元名", w1[0]), v(w1[1]),
        k("日付", w1[2]), cell(P("　　月　　日", { p: { alignment: AlignmentType.CENTER } }), w1[3])] })]),
      // 表が続くとGoogleドキュメントは1つにまとめて上の行の幅を崩すので、ごく細い行で分ける
      new Paragraph({ spacing: { before: 0, after: 0, line: 40, lineRule: "exact" }, run: { size: 2 }, children: [new TextRun({ text: "", size: 2 })] }),
      table(w2, [new TableRow({ height: { value: 560, rule: "atLeast" }, children: [k("組", w2[0]), v(w2[1]),
        k("番号", w2[2]), v(w2[3]), k("氏名", w2[4]), v(w2[5])] })]),
      new Paragraph({ style: "Heading1", children: [new TextRun("めあて")] }),
      box(900),
      new Paragraph({ style: "Heading1", children: [new TextRun("活動")] }),
      ...act(1), ...act(2), ...act(3),
      new Paragraph({ style: "Heading1", children: [new TextRun("ふりかえり")] }),
      box(1800, [P("今日わかったこと・できるようになったこと"), ...empty(2),
        P("まだよく分からないこと・次にやってみたいこと")]),
    ])],
  });
}

// ---------------------------------------------------------------- 第26回 Wordのスタイル見本
function styleSample() {
  const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
  const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
  const B = (t) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: [new TextRun(t)] });
  return new Document({
    styles, numbering,
    sections: [section([
      new Paragraph({ style: "Title", children: [new TextRun("校外学習のしおり(見本)")] }),
      P("この文書は、見出しスタイルの使い方を試すための見本です。内容はすべて架空です。",
        { p: { alignment: AlignmentType.CENTER, spacing: { after: 240 } } }),
      // 目次はページ番号まで書いておく(開くたびに「フィールドを更新しますか」と聞かれないように)。
      // 見出しを変えたら、Wordで目次を右クリック →「フィールド更新」で作り直せる。
      new TableOfContents("目次", { hyperlink: true, headingStyleRange: "1-2", beginDirty: false,
        cachedEntries: [["1. 目的", 1], ["2. 日程", 1], ["2-1 午前", 2], ["2-2 午後", 2], ["3. 持ち物", 1],
          ["4. 注意すること", 1]].map(([title, level]) => ({ title, level, page: 1 })) }),
      H1("1. 目的"),
      P("地域の施設を見学し、授業で学んだことを実際の場面で確かめる。"),
      H1("2. 日程"),
      H2("2-1 午前"),
      B("8:30 学校に集合、出発"),
      B("10:00 施設に到着、見学"),
      H2("2-2 午後"),
      B("12:00 昼食"),
      B("13:30 施設を出発"),
      B("15:00 学校に到着、解散"),
      H1("3. 持ち物"),
      B("弁当・水筒"),
      B("筆記用具・このしおり"),
      B("雨具"),
      H1("4. 注意すること"),
      P("集合時刻に遅れないようにする。体調が悪いときは、前の日までに担任に連絡する。"),
    ], { footers: pageFooter() })],
  });
}

// ---------------------------------------------------------------- 第33回 学級通信の型
function classNews() {
  const wL = 6600, wR = CONTENT_W - 6600;
  const head = table([wL, wR], [new TableRow({ children: [
    cell([P("〇年〇組　学級通信"), P("【タイトル】", { run: { size: 48, bold: true } })], wL),
    cell([P("第【〇】号", { p: { alignment: AlignmentType.RIGHT } }),
      P("【〇】月【〇】日", { p: { alignment: AlignmentType.RIGHT } }),
      P("発行：【担任名】", { p: { alignment: AlignmentType.RIGHT } })], wR),
  ] })], { top: NONE, left: NONE, right: NONE, insideVertical: NONE, insideHorizontal: NONE,
    bottom: { style: BorderStyle.DOUBLE, size: 6, color: "000000" } });
  const H1 = (t) => new Paragraph({ style: "Heading1", children: [new TextRun(t)] });
  const B = (t) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: [new TextRun(t)] });
  return new Document({
    styles, numbering,
    sections: [section([
      head,
      H1("今月のひとこと"),
      P("【今月、学級で大切にしたいことを2〜3文で書きます。例：新しい学期が始まりました。今月は「あいさつ」を合言葉にして過ごします。】"),
      H1("予定・お願い"),
      B("【〇月〇日(〇)　行事の名前　(持ち物や時間を具体的に)】"),
      B("【〇月〇日(〇)　〇〇の提出日　(何を、いつまでに、どこへ)】"),
      B("【お願い：〇〇をご用意ください。〇日までに〇〇へ出してください。】"),
      H1("学級の様子"),
      P("【見出しを先に決め、短い話を1つ書きます。できていることを具体的に書きます。特定の生徒の失敗や、生徒どうしの比較は書きません。】"),
      ...empty(2),
      new Paragraph({ border: { top: THIN }, spacing: { before: 200 }, children: [new TextRun({ text:
        "【学校からのお知らせや、連絡先などを書く欄】", size: 20 })] }),
    ])],
  });
}

(async () => {
  await save(mergeLetter(), "差し込み印刷のお知らせ(文面).docx");
  await save(lessonPrint(), "授業プリントの型.docx");
  await save(styleSample(), "Wordのスタイル見本.docx");
  await save(classNews(), "学級通信の型.docx");
})();
