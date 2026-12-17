// Builds assets/FIKA_deckテンプレート.pptx — the template colleagues open in PowerPoint / Google スライド.
// It is also the worked example of every helper in brand.js.
//   node scripts/build-template.js [out.pptx]
const path = require("path");
const B = require("./brand.js");
const { C, M, CW } = B;
const OUT = process.argv[2] || path.join(__dirname, "..", "assets", "FIKA_deckテンプレート.pptx");

(async () => {
  const p = B.newDeck({ title: "FIKA deck テンプレート" });

  B.cover(p, { kicker: "FIKA 共通フォーマット｜社内・社外資料", title: "FIKA deck テンプレート",
    subtitle: "見た目はそろえる。中身の並べ方は資料ごとに決める", meta: "v3　2026年12月17日／会社概要など既存資料の書式をもとに作成" });

  // --- rules
  let s = B.slide(p, { no: "00", section: "このテンプレートの使い方", title: "そろえるのは、色・文字・ロゴ・枠の4つだけ",
    source: "出典：FIKA ロゴガイドライン（2018年5月）／会社概要など既存資料の書式" });
  [["チャコール", "1C1C1C", C.INK, "表紙・文字"], ["オレンジ", "B8602A", C.ORANGE, "強調は1枚に1か所"], ["ネイビー", "18213F", C.NAVY, "表の見出し・比較"],
   ["グリーン", "2F5240", C.GREEN, "3つ目の分類"], ["サンド", "F6EAE1", C.TINT, "結論の帯"], ["ライトグレー", "F3F3F1", C.MIST, "カードの地"]].forEach(([n, hx, col, use], i) => {
    const x = M + i * 2.08;
    s.addShape("rect", { x, y: 1.75, w: 1.9, h: 0.95, fill: { color: col }, line: { color: C.SAND, width: 0.5 }, objectName: "swatch " + n });
    B.text(s, n, { x, y: 2.78, w: 1.9, h: 0.26, fontSize: 11, bold: true });
    B.text(s, hx + "｜" + use, { x, y: 3.04, w: 1.9, h: 0.26, fontSize: 9, color: C.GREY });
  });
  [["1", "色は6色から選ぶ", "オレンジは強調だけ（数字・結論・選んだ案）。足りないときはネイビー→グリーンの順。"],
   ["2", "文字はメイリオ", "タイトル24pt、本文16pt、カード・表の中は14pt（11pt未満にしない）、出典は9pt。"],
   ["3", "ロゴは右上、形を変えない", "白い面は丸いマーク、黒い面は白い文字ロゴ。引き伸ばし・切り抜き・重ね置きをしない。"],
   ["4", "枠は動かさない", "章番号・タイトル・出典・フッター・ページ番号の位置はレイアウトのまま使う。"],
   ["5", "中身の並べ方は自由", "タイトルの下は、資料の内容に合わせて並べる。後ろの参考例は使わなくてもよい。"],
  ].forEach(([n, h, d], i) => {
    const y = 3.6 + i * 0.6;
    s.addShape("ellipse", { x: M, y: y + 0.04, w: 0.36, h: 0.36, fill: { color: C.ORANGE }, line: { type: "none" }, objectName: "rule no " + n });
    s.addText(n, { isTextBox: true, x: M, y: y + 0.04, w: 0.36, h: 0.36, fontSize: 11, bold: true, color: C.PAPER, align: "center", valign: "middle", margin: 0 });
    B.text(s, h, { x: 1.05, y, w: 3.3, h: 0.44, fontSize: 13, bold: true, valign: "middle" });
    B.text(s, d, { x: 4.4, y, w: 8.43, h: 0.44, fontSize: 12, valign: "middle" });
  });

  // --- layouts
  s = B.slide(p, { no: "00", section: "このテンプレートの使い方", title: "新しいスライドは「レイアウト」から選んで足す",
    source: "PowerPoint：ホーム ＞ 新しいスライド／Google スライド：スライド ＞ レイアウトを適用" });
  [["01 表紙", "資料名・会議名・日付", true], ["02 セクション扉", "10枚を超える資料の区切り", true], ["03 タイトルのみ", "中身を自由に並べる（基本はこれ）", false], ["04 結論＋本文", "箇条書きで説明する", false],
   ["05 結論＋自由配置", "結論の帯＋中身を自由に並べる", false], ["06 2カラム", "比較・Before／After", false], ["07 写真＋本文", "現地写真・参考事例", false], ["08 締め", "次のアクション・連絡先", true]].forEach(([n, d, dark], i) => {
    const x = M + (i % 4) * 3.11, y = 1.75 + Math.floor(i / 4) * 2.45, r = (dx, dy, w, h, c) => B.box(s, x + dx, y + dy, w, h, c);
    s.addShape("rect", { x, y, w: 2.95, h: 1.45, fill: { color: dark ? C.INK : C.MIST }, line: { type: "none" }, objectName: "layout thumb " + n });
    r(0.2, 0.25, 0.5, 0.04, C.ORANGE); r(0.2, 0.42, 1.7, 0.12, dark ? C.PAPER : C.INK);
    if (i === 3 || i === 4) r(0.2, 0.68, 2.55, 0.18, C.TINT);
    if (i === 3) { r(0.2, 1.0, 2.2, 0.07, C.GREY); r(0.2, 1.17, 1.8, 0.07, C.GREY); }
    if (i === 5) { r(0.2, 0.7, 1.2, 0.55, C.SAND); r(1.55, 0.7, 1.2, 0.55, C.SAND); }
    if (i === 6) { r(0.2, 0.7, 1.3, 0.55, C.GREY); r(1.65, 0.75, 1.1, 0.08, C.GREY); r(1.65, 0.93, 0.9, 0.08, C.GREY); }
    B.text(s, n, { x, y: y + 1.55, w: 2.95, h: 0.28, fontSize: 12, bold: true });
    B.text(s, d, { x, y: y + 1.83, w: 2.95, h: 0.28, fontSize: 10, color: C.GREY });
  });

  // --- reference examples (optional)
  B.section(p, { no: "参考", title: "並べ方の参考例", lead: "使わなくてもよい。中身の並べ方は、資料の内容と作る人の考えで決める" });

  B.bullets(p, { no: "参考", section: "結論＋本文", title: "結論を先に書き、理由は3つまでにする", source: "出典：ここに資料名と年月を書く",
    lead: { label: "結論", text: "上の帯に結論、下に理由。読む人は帯だけで判断できる。" },
    items: ["理由は3つまで。4つ以上あるときはスライドを分ける", "1行は40字以内。文末は「〜する」「〜だった」で言い切る", "数字には単位と時点を書く（例：稼働率 82％・2026年10月）"] });

  s = B.slide(p, { no: "参考", section: "カード", title: "並べて見せたいものは、同じ形のカードにそろえる",
    lead: { label: "要点", text: "カードの数は内容で決める。見出しは名詞、本文は2〜3行。" } });
  B.cards(s, [{ no: "01", heading: "見出し A", text: "説明文を2〜3行で書く。カードの中の文字は14ptを基本にする。", accent: true },
    { no: "02", heading: "見出し B", text: "行数をそろえると、高さがきれいに並ぶ。" }, { no: "03", heading: "見出し C", text: "強調したい1枚だけ、番号をオレンジにする。" }]);

  s = B.slide(p, { no: "参考", section: "比較表", title: "比較は表にして、選んだ案の列だけ色をつける", source: "出典：各社見積（2026年12月）※数字は見本",
    lead: { label: "結論", text: "B案を選ぶ。初期費用は高いが、月額と運用の手間が最も小さい。" } });
  B.table(s, { headers: ["項目", "A案", "B案（採用）", "C案"], highlight: 2, colW: [3.0, 3.11, 3.11, 3.11],
    rows: [["初期費用", "98万円", "120万円", "211万円"], ["月額", "1.5万円", "0.8万円", "2.0万円"], ["工事", "配線工事あり", "工事なし", "扉の交換あり"], ["既存システム連携", "一部のみ", "連携できる", "連携できる"]] });

  s = B.slide(p, { no: "参考", section: "数字とグラフ", title: "大事な数字は大きく、グラフは1枚に1つ", source: "出典：ここに統計名と年月を書く ※数字は見本" });
  B.stats(s, [{ value: 82, unit: "％", label: "稼働率（2026年10月）", accent: true }, { value: 148, unit: "床", label: "計画ベッド数" }, { value: 4, unit: "分", label: "駅からの徒歩時間" }]);
  s.addChart(p.charts.BAR, [{ name: "稼働率（％）", labels: ["7月", "8月", "9月", "10月", "11月", "12月"], values: [71, 78, 74, 82, 79, 76] }],
    { ...B.chartOpts("月別の稼働率（％）"), x: 4.5, y: 1.7, w: 8.33, h: 4.8, barDir: "col", dataLabelPosition: "outEnd", valAxisMinVal: 0, valAxisMaxVal: 100, showLegend: false, objectName: "sample chart" });

  B.twoCol(p, { no: "参考", section: "2カラム", title: "左右で比べるときは、同じ順番で書く",
    left: { heading: "いま", color: C.NAVY, items: ["資料ごとに色と文字が違う", "ロゴの位置と大きさがばらばら", "出典・ページ番号がないことがある"] },
    right: { heading: "これから", color: C.ORANGE, items: ["色は6色、文字はメイリオに統一", "ロゴは決まった場所（レイアウトに入っている）", "出典とページ番号の場所が決まっている"] } });

  B.photo(p, { no: "参考", section: "写真＋本文", title: "写真は1枚を大きく、何を見てほしいかを横に書く", source: "写真：撮影者／出典（CC の場合はライセンスも）",
    heading: "見てほしい点", items: ["左の枠のアイコンを押して写真を入れる。枠の形に切り抜かれる", "写真の上に文字を直接のせない。説明はこの欄に書く", "複数枚は「03 タイトルのみ」で同じ大きさに並べる"] });

  s = B.slide(p, { no: "参考", section: "流れ・スケジュール", title: "手順は左から右へ、いまいる場所だけ色を変える",
    lead: { label: "現在地", text: "ステップ2。次の会議までに候補を2つに絞る。" } });
  B.steps(s, [{ heading: "現状を調べる", when: "12月第1週", text: "既存施設の使用状況を集める" }, { heading: "候補を絞る", when: "12月第3週", text: "条件に合わない案を外す", now: true },
    { heading: "見積を取る", when: "1月第2週", text: "2社から正式な見積を取る" }, { heading: "決める", when: "1月末", text: "定例会議で決定する" }]);

  B.closing(p, { title: "Thank you", lead: "次のアクション：誰が・いつまでに・何をするかを1行で", meta: "株式会社FIKA　担当：氏名／メールアドレス" });

  console.log("written", await B.save(p, OUT));
})();
