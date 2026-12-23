// 授業で使うカード素材(PNG)を作る。文字は固定、名前・学校名は入れない。
// 使い方: node roilo-src/make_cards.js  → roilo/4x3/*.png, roilo/16x9/*.png
const path = require('path');
const fs = require('fs');
const { chromium } = require(process.env.PLAYWRIGHT_PATH || 'playwright');

const OUT = path.join(__dirname, '..', 'roilo');
const SIZES = { '4x3': [1600, 1200], '16x9': [1920, 1080] };

const COLORS = { blue: '#1d5fa8', green: '#1c7c4a', orange: '#c4600a', purple: '#6b3fa0', red: '#b3261e' };

const esc = s => String(s).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));

// 1つのカード = タイトル帯 + 本文(box の並び)
const CARDS = [
  {
    file: '01_めあてとふりかえり', title: 'きょうの めあて と ふりかえり', color: 'blue',
    body: [
      { type: 'wide', label: 'きょうの めあて', hint: 'ここに めあてを 書く(テキストカードを のせる)', h: 1.2 },
      { type: 'row', items: [
        { num: '①', label: 'わかったこと', hint: '' },
        { num: '②', label: 'まだ「はてな」', hint: '' },
        { num: '③', label: 'つぎに やること', hint: '' },
      ] },
    ],
  },
  {
    file: '02_話し合いの役割', title: '話し合いの 役割', color: 'green',
    body: [
      { type: 'row', items: [
        { num: '司会', label: 'すすめる', hint: '順番を決める\n意見を引き出す' },
        { num: '書記', label: 'まとめる', hint: '出た意見を\nカードに書く' },
        { num: '発表', label: 'つたえる', hint: 'グループの答えを\nみんなに話す' },
        { num: '時計', label: '時間を見る', hint: '残り時間を\n知らせる' },
      ] },
      { type: 'wide', label: 'ルール', hint: '① 人の意見を 最後まで聞く　② ちがう意見も 大切にする　③ みんなが 1回は話す', auto: true },
    ],
  },
  {
    file: '03_発表の型', title: '発表の 型', color: 'orange',
    body: [
      { type: 'steps', items: [
        { num: '1', label: '結論', hint: '「わたしは ○○だと 思います。」' },
        { num: '2', label: '理由', hint: '「なぜなら ○○だからです。」' },
        { num: '3', label: '例', hint: '「たとえば ○○です。」' },
        { num: '4', label: 'もう一度 結論', hint: '「だから ○○だと 思います。」' },
      ] },
    ],
  },
  {
    file: '04_出す前の確認', title: '出す前に 確認', color: 'red',
    body: [
      { type: 'check', items: [
        '名前(または番号)を 決まりどおりに 書いた',
        '題名・日付が ある',
        '最後まで 書いた',
        '声に出して 読み返した',
        '出す場所(提出箱)は まちがっていない',
      ] },
    ],
  },
  {
    file: '05_AIを使ったときの記録', title: 'AIを 使ったときの 記録', color: 'purple',
    body: [
      { type: 'wide', label: '先に 確認', hint: '先生が「使っていい」と言った 課題だけ 使う。個人情報(名前・住所・電話)は 入れない。', auto: true },
      { type: 'rows', items: [
        { label: 'どの AIを 使った?', hint: '' },
        { label: 'いつ?', hint: '' },
        { label: 'なにを たのんだ?', hint: '' },
        { label: '自分で 直したところ・たしかめたこと', hint: '' },
      ] },
    ],
  },
  {
    file: '06_授業の流れ', title: '授業の 流れ', color: 'blue',
    body: [
      { type: 'steps', items: [
        { num: '導入', label: '', hint: '(　　　)分' },
        { num: '展開', label: '', hint: '(　　　)分' },
        { num: 'まとめ', label: '', hint: '(　　　)分' },
        { num: 'ふりかえり', label: '', hint: '(　　　)分' },
      ] },
    ],
  },
];

function bodyHtml(b, col) {
  const box = (inner, extra = '') => `<div class="box" style="border-color:${col};${extra}">${inner}</div>`;
  if (b.type === 'wide') {
    return `<div class="grow" style="flex:${b.auto ? '0 0 auto' : (b.h || 1)}">` +
      box(`<div class="lab" style="color:${col}">${esc(b.label)}</div><div class="hint">${esc(b.hint).replace(/\n/g, '<br>')}</div>`) + '</div>';
  }
  if (b.type === 'row') {
    return `<div class="row grow" style="flex:2">` + b.items.map(it => box(
      `<div class="num" style="background:${col}">${esc(it.num)}</div><div class="lab" style="color:${col}">${esc(it.label)}</div>` +
      (it.hint ? `<div class="hint">${esc(it.hint).replace(/\n/g, '<br>')}</div>` : '')
    )).join('') + '</div>';
  }
  if (b.type === 'steps') {
    const maxLen = Math.max(...b.items.map(it => it.num.length));
    const numW = Math.max(150, maxLen * 56 + 70);
    return `<div class="col grow" style="flex:3">` + b.items.map(it => `<div class="step">` +
      `<div class="num big" style="background:${col};width:calc(${numW}*var(--u))">${esc(it.num)}</div>` +
      `<div class="box fill" style="border-color:${col}"><div class="lab" style="color:${col}">${esc(it.label)}</div>` +
      `<div class="hint">${esc(it.hint)}</div></div></div>`).join('') + '</div>';
  }
  if (b.type === 'check') {
    return `<div class="col grow" style="flex:3">` + b.items.map(t => `<div class="step">` +
      `<div class="chk" style="border-color:${col}"></div><div class="chtext">${esc(t)}</div></div>`).join('') + '</div>';
  }
  if (b.type === 'rows') {
    return `<div class="col grow" style="flex:3">` + b.items.map(it => `<div class="step">` +
      box(`<div class="lab small" style="color:${col}">${esc(it.label)}</div>`, 'flex:1') + '</div>').join('') + '</div>';
  }
  return '';
}

function pageHtml(card, w, h) {
  const col = COLORS[card.color];
  const u = Math.min(w, h) / 1000; // 基準単位
  return `<!doctype html><html lang="ja"><head><meta charset="utf-8"><style>
  :root{--u:${u}px}
  *{box-sizing:border-box;margin:0}
  html,body{width:${w}px;height:${h}px;font-family:"Hiragino Maru Gothic ProN","Hiragino Sans","Noto Sans JP",sans-serif;color:#222;background:#fff}
  .page{width:100%;height:100%;display:flex;flex-direction:column;padding:${40*u}px ${50*u}px ${44*u}px;gap:${28*u}px}
  .title{background:${col};color:#fff;font-size:${68*u}px;font-weight:700;padding:${22*u}px ${36*u}px;border-radius:${24*u}px;letter-spacing:.04em}
  .grow{display:flex;min-height:0;gap:${26*u}px}
  .row{flex-direction:row}.col{flex-direction:column}
  .row>.box{flex:1}
  .box{border:${6*u}px solid;border-radius:${24*u}px;background:#fff;padding:${22*u}px ${26*u}px;display:flex;flex-direction:column;gap:${12*u}px;flex:1}
  .box.fill{justify-content:center}
  .num{color:#fff;font-weight:700;font-size:${46*u}px;border-radius:${16*u}px;padding:${6*u}px ${22*u}px;align-self:flex-start}
  .num.big{align-self:stretch;display:flex;align-items:center;justify-content:center;flex:none;font-size:${52*u}px;border-radius:${20*u}px}
  .lab{font-size:${54*u}px;font-weight:700}.row .lab{font-size:${44*u}px}.lab.small{font-size:${44*u}px}
  .hint{font-size:${38*u}px;color:#555;line-height:1.55}
  .step{display:flex;gap:${22*u}px;flex:1;min-height:0;align-items:stretch}
  .chk{width:${86*u}px;height:${86*u}px;border:${7*u}px solid;border-radius:${18*u}px;align-self:center;flex:none}
  .chtext{font-size:${46*u}px;font-weight:700;align-self:center;line-height:1.35}
  </style></head><body><div class="page"><div class="title">${esc(card.title)}</div>${card.body.map(b => bodyHtml(b, col)).join('')}</div></body></html>`;
}

(async () => {
  const browser = await chromium.launch();
  for (const [name, [w, h]] of Object.entries(SIZES)) {
    fs.mkdirSync(path.join(OUT, name), { recursive: true });
    const page = await browser.newPage({ viewport: { width: w, height: h } });
    for (const card of CARDS) {
      await page.setContent(pageHtml(card, w, h));
      await page.screenshot({ path: path.join(OUT, name, card.file + '.png') });
    }
    await page.close();
  }
  await browser.close();
  console.log('書き出し:', CARDS.length, '枚 ×', Object.keys(SIZES).join(' / '));
})();
