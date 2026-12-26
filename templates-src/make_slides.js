// 配布用 授業スライドの型(第18回)。Googleスライドに読み込むと、レイアウトとして使える。
// 使い方: cd templates-src && node make_slides.js  → templates/授業スライドの型.pptx
// 決まり: 色は3つ(濃い文字・薄い背景・強調1色)/書体1種類/文字は4段(40・32・28・18pt)/影なし、線で区切る
const path = require("path");
const PptxGenJS = require("pptxgenjs");

const C = { text: "222222", bg: "F7F5EF", key: "2B5C8A" };
const FONT = "Noto Sans JP";
const SZ = { title: 40, head: 32, body: 28, note: 18 };
const W = 13.333, H = 7.5, M = 0.7;

const pptx = new PptxGenJS();
pptx.layout = "LAYOUT_WIDE";
pptx.title = "授業スライドの型";
pptx.theme = { headFontFace: FONT, bodyFontFace: FONT };

const num = { x: W - 1.6, y: H - 0.6, w: 1.0, h: 0.4, fontFace: FONT, fontSize: SZ.note, color: C.text, align: "right" };
const headLine = { line: { x: M, y: 1.45, w: W - 2 * M, h: 0, line: { color: C.key, width: 2 } } };
const headPh = (y = 0.5) => ({ placeholder: { options: { name: "title", type: "title", x: M, y, w: W - 2 * M, h: 0.95,
  fontFace: FONT, fontSize: SZ.head, bold: true, color: C.text, valign: "bottom", align: "left", margin: 0 }, text: "" } });
const bodyPh = (name, x, y, w, h) => ({ placeholder: { options: { name, type: "body", x, y, w, h,
  fontFace: FONT, fontSize: SZ.body, color: C.text, valign: "top", margin: 0, lineSpacingMultiple: 1.3 }, text: "" } });

pptx.defineSlideMaster({
  title: "表紙", background: { color: C.bg },
  objects: [
    { line: { x: M, y: 4.15, w: 3.0, h: 0, line: { color: C.key, width: 4 } } },
    { placeholder: { options: { name: "title", type: "title", x: M, y: 2.2, w: W - 2 * M, h: 1.8,
      fontFace: FONT, fontSize: SZ.title, bold: true, color: C.text, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    bodyPh("sub", M, 4.45, W - 2 * M, 1.2),
  ],
});
pptx.defineSlideMaster({
  title: "めあて", background: { color: C.bg },
  objects: [
    { text: { text: "めあて", options: { x: M, y: 1.0, w: 4, h: 0.6, fontFace: FONT, fontSize: SZ.head, bold: true, color: C.key, margin: 0 } } },
    { rect: { x: M, y: 1.9, w: W - 2 * M, h: 3.6, fill: { color: "FFFFFF" }, line: { color: C.key, width: 3 } } },
    { placeholder: { options: { name: "body", type: "body", x: M + 0.5, y: 2.2, w: W - 2 * M - 1.0, h: 3.0,
      fontFace: FONT, fontSize: SZ.title, bold: true, color: C.text, valign: "middle", margin: 0 }, text: "" } },
  ],
  slideNumber: num,
});
pptx.defineSlideMaster({
  title: "見出しと本文", background: { color: C.bg },
  objects: [headPh(), headLine, bodyPh("body", M, 1.8, W - 2 * M, 4.8)],
  slideNumber: num,
});
pptx.defineSlideMaster({
  title: "まとめとふりかえり", background: { color: C.bg },
  objects: [
    headPh(), headLine,
    { text: { text: "まとめ", options: { x: M, y: 1.75, w: 5.6, h: 0.6, fontFace: FONT, fontSize: SZ.body, bold: true, color: C.key, margin: 0 } } },
    { text: { text: "ふりかえり", options: { x: 7.0, y: 1.75, w: 5.6, h: 0.6, fontFace: FONT, fontSize: SZ.body, bold: true, color: C.key, margin: 0 } } },
    { line: { x: W / 2, y: 1.8, w: 0, h: 4.8, line: { color: C.key, width: 1 } } },
    bodyPh("left", M, 2.5, 5.6, 4.1),
    bodyPh("right", 7.0, 2.5, 5.6, 4.1),
  ],
  slideNumber: num,
});

const bullets = (items) => items.map((t) => ({ text: t, options: { bullet: { indent: 24 }, breakLine: true } }));
const steps = (items) => items.map((t) => ({ text: t, options: { bullet: { type: "number", indent: 32 }, breakLine: true } }));

let s = pptx.addSlide({ masterName: "表紙" });
s.addText("【単元名】", { placeholder: "title" });
s.addText("【〇年〇組　〇月〇日】", { placeholder: "sub" });

s = pptx.addSlide({ masterName: "めあて" });
s.addText("【今日のめあてを1文で書く】", { placeholder: "body" });

s = pptx.addSlide({ masterName: "見出しと本文" });
s.addText("前回の復習", { placeholder: "title" });
s.addText(bullets(["【前回の大事なことを1つ】", "【思い出してほしい言葉や式】"]), { placeholder: "body" });

s = pptx.addSlide({ masterName: "見出しと本文" });
s.addText("活動【1】【10分】", { placeholder: "title" });
s.addText(steps(["【やることを1つずつ短く】", "【何を使うか・誰とやるか】", "【終わったら何をするか】"]), { placeholder: "body" });

s = pptx.addSlide({ masterName: "まとめとふりかえり" });
s.addText("今日のまとめ", { placeholder: "title" });
s.addText("【わかったことを1〜2文で】", { placeholder: "left" });
s.addText(bullets(["【めあてに届いたか】", "【次にやってみたいこと】"]), { placeholder: "right" });

// 番号つきの行: Googleスライドは番号を字下げの始まりより少し左に描くので、
// 番号の始まりを0.1インチ右に置き、見出しの左端とそろえる(Googleスライドで撮影して確認)。
const fs = require("fs");
const JSZip = require("jszip");
const out = path.join(__dirname, "..", "templates", "授業スライドの型.pptx");
pptx.write({ outputType: "nodebuffer" }).then(async (buf) => {
  const zip = await JSZip.loadAsync(buf);
  const f = "ppt/slides/slide4.xml";
  const xml = await zip.file(f).async("string");
  const fixed = xml.split('marL="406400" indent="-406400"').join('marL="406400" indent="-304800"');
  if (fixed === xml) throw new Error("番号の行が見つからない");
  zip.file(f, fixed);
  fs.writeFileSync(out, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("書き出し:", path.basename(out));
});
