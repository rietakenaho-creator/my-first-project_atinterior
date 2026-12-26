// エルメ（L Message）設定手順書：ウォークスルー × アンケート連携（株式会社ハウスワーク様向け）
// 実行: NODE_PATH=<pptxgenjs等のnode_modules> APPLY_THEME=<apply_theme.js> node build.js
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa6");
const { applyTheme } = require(process.env.APPLY_THEME);

const OUT = path.join(__dirname, "エルメ設定手順書_ウォークスルー.pptx");
const LOGO = path.join(__dirname, "logo.png");
const RICHMENU = path.join(__dirname, "../line-richmenu/richmenu.png");

const HEX = { navy: "18243A", slate: "2C3D5B", gold: "B89B62", goldLt: "D9C394", ivory: "F6F2EA",
  white: "FFFFFF", line: "DCD3C4", sub: "5E6B80", green: "06C755" };
const THEME = {
  name: "AMANOMA", headFontFace: "Meiryo", bodyFontFace: "Meiryo",
  colors: { dk1: HEX.navy, lt1: HEX.white, dk2: HEX.sub, lt2: HEX.ivory,
    accent1: HEX.gold, accent2: HEX.slate, accent3: HEX.navy, accent4: HEX.goldLt,
    accent5: HEX.line, accent6: HEX.green, hlink: HEX.gold, folHlink: HEX.sub },
};

async function icon(name, hex, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(fa[name], { color: "#" + hex, size: String(size) }));
  return "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.title = "エルメ設定手順書｜ウォークスルー×アンケート";
  pres.author = "株式会社ハウスワーク";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  pres.defineSlideMaster({
    title: "LME_DARK", background: { color: C.text1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.0, w: 7.8, h: 2.0, fontSize: 38, bold: true,
        color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.25, w: 7.8, h: 1.4, fontSize: 18,
        color: C.accent4, valign: "top", align: "left", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "LME_CONTENT", background: { color: C.background1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 10.4, h: 0.8, fontSize: 28, bold: true,
        color: C.text1, valign: "middle", align: "left", margin: 0 }, text: "" } },
      { text: { text: "エルメ設定手順書｜ウォークスルー×アンケート", options: { x: 0.6, y: 6.95, w: 7, h: 0.3, fontSize: 10, color: C.text2, margin: 0 } } },
      { image: { path: LOGO, x: 11.85, y: 6.8, w: 0.83, h: 0.55 } },
    ],
    slideNumber: { x: 11.1, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: C.text2 },
  });

  const I = {};
  for (const [k, n, c] of [
    ["tap", "FaHandPointer", HEX.white], ["form", "FaListCheck", HEX.white], ["send", "FaPaperPlane", HEX.white],
    ["tag", "FaTags", HEX.white], ["play", "FaCirclePlay", HEX.white], ["cal", "FaCalendarCheck", HEX.white],
    ["key", "FaKey", HEX.gold], ["link", "FaLink", HEX.gold], ["img", "FaImage", HEX.gold], ["line", "FaLine", HEX.gold],
    ["bulb", "FaLightbulb", HEX.gold], ["warn", "FaTriangleExclamation", HEX.gold], ["check", "FaSquareCheck", HEX.gold],
  ]) I[k] = await icon(n, c);

  const title = (s, step, text) => s.addText(step ? [{ text: step + "　", options: { color: C.accent1 } }, { text }] : text, { placeholder: "title" });
  const check = (s) => s.addText("☐ 完了", { x: 11.45, y: 0.5, w: 1.25, h: 0.55, fontSize: 14, bold: true, color: C.text1,
    align: "center", valign: "middle", shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.1, fill: { color: C.background2 },
    line: { color: C.accent5, width: 1 }, isTextBox: true, objectName: "check" });
  const steps = (s, items, x = 0.6, y = 1.55, w = 5.9, gap = 0.85) => items.forEach((t, i) => {
    const yy = y + i * gap;
    s.addText(String(i + 1), { x, y: yy, w: 0.46, h: 0.46, shape: pres.shapes.OVAL, fill: { color: C.text1 }, color: C.accent4,
      fontSize: 15, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: `step-${i + 1}-num` });
    s.addText(t, { x: x + 0.66, y: yy - 0.14, w: w - 0.66, h: 0.74, fontSize: 15, color: C.text1, valign: "middle", margin: 0,
      isTextBox: true, objectName: `step-${i + 1}-text` });
  });
  const point = (s, text, x, y, w, h) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: C.background2 }, line: { type: "none" }, objectName: "point-box" });
    s.addImage({ data: I.bulb, x: x + 0.28, y: y + 0.28, w: 0.4, h: 0.4, objectName: "point-icon" });
    s.addText([{ text: "ポイント", options: { bold: true, color: C.accent1, breakLine: true } }, { text }],
      { x: x + 0.9, y: y + 0.12, w: w - 1.15, h: h - 0.24, fontSize: 13, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: "point-text" });
  };
  // LINEの吹き出し風カード
  const bubble = (s, text, x, y, w, h, name) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: "8CA9D3" }, line: { type: "none" }, objectName: `${name}-bg` });
    s.addText(text, { x: x + 0.25, y: y + 0.25, w: w - 0.5, h: h - 0.5, fontSize: 11.5, color: C.text1, valign: "top",
      shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.12, fill: { color: C.background1 }, margin: [10, 12, 10, 12],
      isTextBox: true, objectName: name });
  };

  // 1. 表紙
  pres.addSection({ title: "はじめに" });
  let s = pres.addSlide({ masterName: "LME_DARK", sectionTitle: "はじめに" });
  s.addText("エルメ設定手順書\nウォークスルー × アンケート", { placeholder: "title" });
  s.addText("株式会社ハウスワーク 様\nリッチメニュー右上「お部屋をウォークスルー」の仕組みづくり", { placeholder: "body" });
  s.addImage({ path: RICHMENU, x: 9.0, y: 2.1, w: 3.6, h: 3.6 * 1686 / 2500, objectName: "cover-menu" });
  s.addNotes("リッチメニュー右上をタップ→アンケートに回答→ウォークスルーのリンクが自動で届く仕組みを、エルメで設定します。");

  // 2. 仕組みの流れ
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "はじめに" });
  title(s, null, "仕組みの流れ");
  const flow = [["tap", "右上をタップ", "お部屋を\nウォークスルー"], ["form", "アンケートに回答", "4問・約1分"],
    ["send", "リンクが自動で届く", "回答後アクション"], ["tag", "タグが付く", "検討時期・土地など"],
    ["play", "ウォークスルー視聴", "AMANOMA 古河の家"], ["cal", "見学予約へ", "翌日フォロー（任意）"]];
  const fw = 1.95, fg = 0.15, fx0 = (13.333 - (flow.length * fw + (flow.length - 1) * fg)) / 2;
  flow.forEach(([ic, head, sub], i) => {
    const x = fx0 + i * (fw + fg);
    if (i < flow.length - 1) s.addShape(pres.shapes.LINE, { x: x + fw / 2 + 0.6, y: 2.75, w: fw + fg - 1.2, h: 0,
      line: { color: C.accent5, width: 2, endArrowType: "triangle" }, objectName: `flow-arrow-${i + 1}` });
    s.addShape(pres.shapes.OVAL, { x: x + fw / 2 - 0.55, y: 2.2, w: 1.1, h: 1.1, fill: { color: i === 2 ? C.accent1 : C.text1 },
      line: { type: "none" }, objectName: `flow-circle-${i + 1}` });
    s.addImage({ data: I[ic], x: x + fw / 2 - 0.25, y: 2.5, w: 0.5, h: 0.5, objectName: `flow-icon-${i + 1}` });
    s.addText(head, { x, y: 3.55, w: fw, h: 0.45, fontSize: 14, bold: true, color: C.text1, align: "center", margin: 0, isTextBox: true, objectName: `flow-head-${i + 1}` });
    s.addText(sub, { x, y: 4.0, w: fw, h: 0.65, fontSize: 12, color: C.text2, align: "center", valign: "top", margin: 0, isTextBox: true, objectName: `flow-sub-${i + 1}` });
  });
  s.addText("ウォークスルーを見たい人の検討状況がわかり、そのまま見学予約につなげられます。",
    { x: 1.2, y: 5.4, w: 10.9, h: 0.7, fontSize: 15, color: C.text1, align: "center", valign: "middle",
      shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.1, fill: { color: C.background2 }, margin: 0.1, isTextBox: true, objectName: "flow-summary" });

  // 3. 準備するもの
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "はじめに" });
  title(s, null, "事前に準備するもの");
  check(s);
  const prep = [["key", "エルメのアカウント", "LINE公式アカウントと連携済みの状態"], ["link", "ウォークスルーのURL", "Matterport（3Dウォークスルー）のリンク"],
    ["img", "リッチメニュー画像", "richmenu.png（2500×1686px）"], ["line", "各ボタンのリンク先", "会社紹介・建築実例・資料請求・見学予約"]];
  prep.forEach(([ic, head, body], i) => {
    const x = 0.6 + (i % 2) * 6.15, y = 1.6 + Math.floor(i / 2) * 2.45;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 5.95, h: 2.2, rectRadius: 0.12, fill: { color: C.background2 }, line: { type: "none" }, objectName: `prep-card-${i + 1}` });
    s.addImage({ data: I[ic], x: x + 0.4, y: y + 0.4, w: 0.55, h: 0.55, objectName: `prep-icon-${i + 1}` });
    s.addText(head, { x: x + 1.2, y: y + 0.35, w: 4.5, h: 0.65, fontSize: 18, bold: true, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: `prep-head-${i + 1}` });
    s.addText(body, { x: x + 1.2, y: y + 1.1, w: 4.5, h: 0.8, fontSize: 14, color: C.text2, valign: "top", margin: 0, isTextBox: true, objectName: `prep-body-${i + 1}` });
  });

  // 4. STEP1 回答フォーム
  pres.addSection({ title: "設定手順" });
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "設定手順" });
  title(s, "STEP 1", "回答フォーム（アンケート）を作る");
  check(s);
  const hdr = { bold: true, color: HEX.white, fill: { color: HEX.navy } };
  const qs = [
    ["Q1 家づくりの検討状況", "情報収集中／1年以内に建てたい／半年以内に建てたい", "単一選択"],
    ["Q2 土地について", "持っている／探している／まだ決めていない", "単一選択"],
    ["Q3 お住まいのエリア", "小山市／古河市／その他の栃木県／茨城県／埼玉県／その他", "単一選択"],
    ["Q4 気になること", "デザイン・間取り／予算・資金計画／土地探し／インテリア／住宅性能", "複数選択"],
  ];
  s.addTable([[{ text: "質問", options: hdr }, { text: "選択肢", options: hdr }, { text: "形式", options: hdr }],
    ...qs.map((r, i) => r.map((t, j) => ({ text: t, options: { bold: j === 0, fill: { color: i % 2 ? HEX.white : HEX.ivory } } })))],
    { x: 0.6, y: 1.5, w: 12.1, colW: [2.9, 7.7, 1.5], rowH: 0.62, fontSize: 13, color: HEX.navy, valign: "middle",
      margin: [0.04, 0.12, 0.04, 0.12], border: { type: "solid", pt: 0.75, color: HEX.line }, objectName: "question-table" });
  s.addText("フォーム名：ウォークスルー閲覧アンケート　／　すべて必須回答", { x: 0.6, y: 4.75, w: 7.5, h: 0.4, fontSize: 13, color: C.text2, margin: 0, isTextBox: true, objectName: "form-name" });
  point(s, "名前や電話番号は聞かないので、1分で気軽に答えられます。詳しい情報は見学予約のときにうかがいます。", 0.6, 5.3, 12.1, 1.2);
  s.addNotes("エルメ管理画面の回答フォームのメニューから新しいフォームを作り、表のとおりに質問を入れます。");

  // 5. STEP2 回答後アクション
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "設定手順" });
  title(s, "STEP 2", "回答後のアクションを設定する");
  check(s);
  steps(s, [
    "フォームの「回答後のアクション」を開く",
    "メッセージ送信：右のメッセージを設定（URLを入れる）",
    "タグ付与：「ウォークスルー回答済み」",
    "回答ごとのタグ：Q1・Q2の選択肢に応じて付ける",
  ]);
  s.addText([
    { text: "タグの例", options: { bold: true, color: C.accent1, breakLine: true } },
    { text: "検討時期_情報収集／検討時期_1年以内／検討時期_半年以内", options: { bullet: true, breakLine: true } },
    { text: "土地_あり／土地_探し中／土地_未定", options: { bullet: true } },
  ], { x: 0.6, y: 5.05, w: 5.9, h: 1.45, fontSize: 13, color: C.text1, valign: "top", margin: 0.12,
    shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.1, fill: { color: C.background2 }, paraSpaceAfter: 4, isTextBox: true, objectName: "tag-box" });
  bubble(s, "ご回答ありがとうございます！\nAMANOMA 古河の家を、お部屋の中を歩くようにご覧いただけます。\n\n▼お部屋をウォークスルー\nhttps://my.matterport.com/show/?m=s1J22gVPmrW&ts=2\n\n━━━━━━━━━━\n吹き抜けの開放感は、\n画面越しより、現地でこそ。\n\n古河の家 オープンルーム\n現地見学のご予約受付中\n━━━━━━━━━━\n\n▼現地見学のご予約はこちら\n（見学予約フォームのURL）\n\n画面下メニューの「見学予約」からもご予約いただけます。",
    7.0, 1.4, 5.7, 5.0, "msg-after");
  s.addText("回答後に自動で届くメッセージ", { x: 7.0, y: 6.45, w: 5.7, h: 0.3, fontSize: 11, color: C.text2, align: "center", margin: 0, isTextBox: true, objectName: "msg-caption" });

  // 6. STEP3 リッチメニュー
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "設定手順" });
  title(s, "STEP 3", "リッチメニューをエルメで設定する");
  check(s);
  const mw = 5.6, mh = mw * 1686 / 2500, mx = 0.6, my = 1.55;
  s.addImage({ path: RICHMENU, x: mx, y: my, w: mw, h: mh, objectName: "menu-image" });
  // A〜Fのエリア表示（6分割）
  "ABCDEF".split("").forEach((k, i) => {
    const cx = mx + (i % 3) * mw / 3 + 0.12, cy = my + Math.floor(i / 3) * mh / 2 + 0.12;
    s.addText(k, { x: cx, y: cy, w: 0.4, h: 0.4, shape: pres.shapes.OVAL, fill: { color: i === 2 ? C.accent1 : C.background1 },
      line: { color: C.text1, width: 1 }, color: C.text1, fontSize: 13, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: `area-${k}` });
  });
  const areas = [["A・B", "ハウスワークの家", "リンク：会社紹介ページ（同じURLを2つに）"], ["C", "お部屋をウォークスルー", "回答フォーム：ウォークスルー閲覧アンケート"],
    ["D", "建築実例", "リンク：建築実例／ROOM TOUR"], ["E", "家づくりBOOK", "リンク：資料請求フォーム"], ["F", "見学予約", "リンク：見学予約フォーム"]];
  s.addTable([[{ text: "エリア", options: hdr }, { text: "ボタン", options: hdr }, { text: "アクション", options: hdr }],
    ...areas.map((r, i) => r.map((t, j) => ({ text: t, options: { bold: j < 2, color: i === 1 ? HEX.navy : HEX.navy,
      fill: { color: i === 1 ? "F1E6CF" : (i % 2 ? HEX.white : HEX.ivory) } } })))],
    { x: 6.55, y: 1.55, w: 6.15, colW: [0.8, 2.5, 2.85], rowH: 0.55, fontSize: 12, color: HEX.navy, valign: "middle",
      margin: [0.04, 0.1, 0.04, 0.1], border: { type: "solid", pt: 0.75, color: HEX.line }, objectName: "area-table" });
  point(s, "テンプレートは大サイズの「6分割」を選びます。エルメと連携したら、リッチメニューはLINE公式アカウントの管理画面ではなく、エルメ側で管理します。", 0.6, 5.35, 12.1, 1.15);

  // 7. STEP4 フォロー配信
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "設定手順" });
  title(s, "STEP 4", "翌日のフォロー配信（任意）");
  check(s);
  steps(s, [
    "ステップ配信（シナリオ）を新しく作る",
    "開始条件：タグ「ウォークスルー回答済み」が付いたとき",
    "配信タイミング：翌日 10:00 ごろ",
    "対象を絞る場合：タグ「検討時期_1年以内」「検討時期_半年以内」",
  ]);
  point(s, "見学を前向きに考えている人にだけ送ると、しつこくならず予約につながりやすくなります。", 0.6, 5.05, 5.9, 1.4);
  bubble(s, "昨日は AMANOMA 古河の家のウォークスルーをご覧いただき、ありがとうございます。\n\n天井まで抜ける吹き抜けの高さ、2階から見下ろす開放感、窓から入るやわらかな光。\n実際に立つと、画面とはまた違う広がりを感じていただけます。\n\n━━━━━━━━━━\n古河の家 オープンルーム\n現地見学のご予約受付中\n━━━━━━━━━━\n\n▼現地見学のご予約はこちら\n（見学予約フォームのURL）\n\nご希望の日時を、このトークに送っていただくだけでもOKです。",
    7.0, 1.4, 5.7, 5.0, "msg-follow");
  s.addText("翌日に届くフォローメッセージ", { x: 7.0, y: 6.45, w: 5.7, h: 0.3, fontSize: 11, color: C.text2, align: "center", margin: 0, isTextBox: true, objectName: "follow-caption" });

  // 8. 動作確認
  pres.addSection({ title: "仕上げ" });
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "仕上げ" });
  title(s, null, "動作確認チェックリスト");
  const checks = ["自分のスマホで友だち追加し、リッチメニューが表示される", "右上をタップするとアンケートが開く",
    "回答を送ると、ウォークスルーのリンクがすぐに届く", "リンクを押すと、ウォークスルーが開く",
    "エルメの友だち詳細に、タグが付いている", "翌日、フォローメッセージが届く（STEP 4を設定した場合）"];
  checks.forEach((t, i) => {
    const y = 1.5 + i * 0.82;
    s.addImage({ data: I.check, x: 0.7, y: y + 0.06, w: 0.42, h: 0.42, objectName: `check-icon-${i + 1}` });
    s.addText(t, { x: 1.35, y, w: 11.2, h: 0.55, fontSize: 16, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: `check-text-${i + 1}` });
    s.addShape(pres.shapes.LINE, { x: 0.7, y: y + 0.7, w: 11.9, h: 0, line: { color: C.accent5, width: 0.75 }, objectName: `check-line-${i + 1}` });
  });

  // 9. 注意点
  s = pres.addSlide({ masterName: "LME_CONTENT", sectionTitle: "仕上げ" });
  title(s, null, "注意点");
  const notes = [
    ["リッチメニューの管理", "エルメ連携後は、LINE公式アカウントの管理画面でリッチメニューを作らないでください。エルメ側の設定と重なります。"],
    ["プランと機能", "回答フォームや回答後のアクション、ステップ配信は、プランによって使える範囲が違うことがあります。"],
    ["画面の名前", "エルメの画面のメニュー名は、アップデートで変わることがあります。見つからないときは、エルメのヘルプで機能名を検索してください。"],
    ["URLの更新", "ウォークスルーのURLを変えたら、STEP 2 のメッセージも忘れずに更新してください。"],
  ];
  notes.forEach(([head, body], i) => {
    const x = 0.6 + (i % 2) * 6.15, y = 1.55 + Math.floor(i / 2) * 2.5;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 5.95, h: 2.25, rectRadius: 0.12, fill: { color: C.background2 }, line: { type: "none" }, objectName: `note-card-${i + 1}` });
    s.addImage({ data: I.warn, x: x + 0.35, y: y + 0.35, w: 0.45, h: 0.45, objectName: `note-icon-${i + 1}` });
    s.addText(head, { x: x + 1.0, y: y + 0.3, w: 4.7, h: 0.55, fontSize: 17, bold: true, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: `note-head-${i + 1}` });
    s.addText(body, { x: x + 1.0, y: y + 0.95, w: 4.7, h: 1.1, fontSize: 13, color: C.text1, valign: "top", margin: 0, isTextBox: true, objectName: `note-body-${i + 1}` });
  });

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
