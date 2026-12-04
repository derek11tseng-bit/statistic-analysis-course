// 第16組 結案報告 — 沿用提案版型（深棕 + 橘、Microsoft JhengHei、卡片）
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const fs = require("fs");
const SKILL = process.argv[2];
const R = JSON.parse(fs.readFileSync(process.argv[3], "utf8"));
const OUTFILE = process.argv[4];
const { applyTheme } = require(SKILL + "/scripts/apply_theme.js");

const FONT = "Microsoft JhengHei";
const THEME = {
  name: "WGM Group16", headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1: "2B211C", lt1: "FFFFFF", dk2: "3B2A22", lt2: "FBF3EC",
    accent1: "D9731A", accent2: "BD582C", accent3: "865640", accent4: "A08F84",
    accent5: "F3C9A4", accent6: "6B5B52", hlink: "D9731A", folHlink: "865640" },
};
const H = { ink: "2B211C", dark: "3B2A22", cream: "FBF3EC", line: "E8D6C6", orange: "D9731A",
  rust: "BD582C", brown: "865640", muted: "A08F84", grey: "6B5B52", peach: "F3C9A4", white: "FFFFFF" };

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.title = "懂得越多，就越相信科學嗎？結案報告";
pres.author = "第16組";
const C = pres.SchemeColor;

// ---------- layouts ----------
pres.defineSlideMaster({
  title: "CONTENT", background: { color: H.white },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 0.42, w: 11.9, h: 0.85,
      fontSize: 30, bold: true, color: C.text1, valign: "middle", align: "left", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: 12.15, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: H.muted, align: "right" },
});
pres.defineSlideMaster({ title: "DARK", background: { color: H.dark }, objects: [] });

// ---------- helpers ----------
const f1 = (x) => x.toFixed(1);
const pct = (x) => f1(x) + "%";
async function icon(Comp, color = "FFFFFF") {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
function card(slide, x, y, w, h, opts = {}) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08,
    fill: { color: opts.fill || H.cream }, line: { color: H.line, width: 0.75 },
    shadow: { type: "outer", color: "BFA898", opacity: 0.25, blur: 6, offset: 2, angle: 90 },
    objectName: opts.name || "card" });
}
async function iconCircle(slide, Comp, x, y, d = 0.6, fill = H.orange) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: "icon bg" });
  slide.addImage({ data: await icon(Comp), x: x + d * 0.24, y: y + d * 0.24, w: d * 0.52, h: d * 0.52, altText: "icon" });
}
function txt(slide, text, o) {
  slide.addText(text, Object.assign({ isTextBox: true, fontFace: FONT, color: H.ink, fontSize: 15, margin: 0, valign: "top" }, o));
}
function pill(slide, text, x, y, w, fill = H.orange) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.38, rectRadius: 0.19, fill: { color: fill }, line: { color: fill } });
  txt(slide, text, { x, y, w, h: 0.38, fontSize: 13, bold: true, color: H.white, align: "center", valign: "middle" });
}
function content(title, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(title, { placeholder: "title" });
  return s;
}
const CHART_BASE = () => ({
  catAxisLabelColor: H.grey, valAxisLabelColor: H.grey, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  dataLabelFontFace: "+mn-lt", titleFontFace: "+mn-lt", legendFontFace: "+mn-lt",
  catAxisLabelFontSize: 12, valAxisLabelFontSize: 11, dataLabelFontSize: 12, dataLabelColor: H.ink,
  valGridLine: { color: "EFE4DA", size: 0.75 }, catGridLine: { style: "none" },
  catAxisLineShow: true, catAxisLineColor: H.line, valAxisLineShow: false,
});

const TRUSTLAB = { 4: "非常信任", 3: "有些信任", 2: "不太信任", 1: "完全不信任" };
const KNOWLAB = { 4: "知道很多", 3: "知道一些", 2: "知道不多", 1: "完全不知道" };
const EDUCLAB = { 1: "小學以下", 2: "中學／部分大專", 3: "大學以上" };
const AGELAB = { 1: "15–24", 2: "25–34", 3: "35–49", 4: "50–64", 5: "65+" };
const REGZH = { "Western Europe": "西歐", "Northern America": "北美", "Northern Europe": "北歐", "Aus/NZ": "澳洲與紐西蘭",
  "Central Asia": "中亞", "Southern Europe": "南歐", "Eastern Europe": "東歐", "Southeast Asia": "東南亞", "South Asia": "南亞",
  "North Africa": "北非", "Middle East": "中東", "South America": "南美", "East Asia": "東亞", "Eastern Africa": "東非",
  "Central America and Mexico": "中美洲與墨西哥", "Western Africa": "西非", "Southern Africa": "南部非洲", "Central Africa": "中非" };
const CTRYZH = { Uzbekistan: "烏茲別克", Iceland: "冰島", Germany: "德國", Norway: "挪威", Finland: "芬蘭",
  Togo: "多哥", Botswana: "波札那", "Congo (Kinshasa)": "剛果民主共和國", Mozambique: "莫三比克", Gabon: "加彭" };

(async () => {
  const SP = R.spearman, SC = R.spearman_country, CE = R.chi_educ, AZ = R.age_z, AW = R.age_weighted;
  const CR = R.chi_region, OL = R.ologit.coef;

  // ===== 1. Title =====
  pres.addSection({ title: "開場" });
  let s = pres.addSlide({ masterName: "DARK", sectionTitle: "開場" });
  s.addShape(pres.shapes.OVAL, { x: 10.1, y: -1.6, w: 5.2, h: 5.2, fill: { color: H.rust, transparency: 55 }, line: { type: "none" } });
  s.addShape(pres.shapes.OVAL, { x: 11.0, y: 4.1, w: 4.0, h: 4.0, fill: { color: H.rust, transparency: 45 }, line: { type: "none" } });
  pill(s, "結案報告", 0.8, 1.3, 1.5);
  txt(s, "懂得越多，就越相信科學嗎？", { x: 0.8, y: 1.9, w: 10.5, h: 1.2, fontSize: 46, bold: true, color: H.white, valign: "middle" });
  txt(s, "以 Wellcome Global Monitor 2026 為資料集，\n探討個人背景、科學知識與科學信任之關聯", { x: 0.8, y: 3.25, w: 9.5, h: 1.0, fontSize: 20, color: H.peach });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.8, y: 4.75, w: 7.6, h: 0.55, rectRadius: 0.27, fill: { color: H.orange }, line: { color: H.orange } });
  txt(s, "第 16 組：張宗文  陳宇凡  洪偉翔  簡翊中  高華傲  曾得睿", { x: 0.8, y: 4.75, w: 7.6, h: 0.55, fontSize: 16, bold: true, color: H.white, align: "center", valign: "middle" });
  s.addNotes("大家好，我們是第16組。期中我們提出了「懂得越多，就越相信科學嗎？」這個問題，今天要用 Wellcome Global Monitor 2026 的個人層級原始資料，把當時規劃的五項統計分析實際跑完，向大家報告結果。報告大約十分鐘，先快速回顧資料與方法，接著依四個研究目的報告結果，最後是結論與研究限制。");

  // ===== 2. Key answer up front =====
  pres.addSection({ title: "回顧與方法" });
  s = content("先說結論：懂得越多，確實越相信科學", "回顧與方法");
  const kp = [
    [fa.FaLightbulb, "目的 1　科學知識", `ρ = ${SP.rho.toFixed(2)}`, `自評「知道很多」者 ${pct(R.trust_by_know_w[4])} 信任科學，「完全不知道」者僅 ${pct(R.trust_by_know_w[1])}`],
    [fa.FaGraduationCap, "目的 2　教育與年齡", `V = ${CE.cramers_v.toFixed(2)}`, `大學以上 ${pct(R.trust_by_educ_w[3])} vs 小學以下 ${pct(R.trust_by_educ_w[1])}；年齡差異小，且方向受樣本組成影響`],
    [fa.FaGlobeAmericas, "目的 3　地理區域", `${f1(R.regions[0].p - R.regions[R.regions.length - 1].p)} 個百分點`, `最高（${REGZH[R.regions[0].name]} ${pct(R.regions[0].p)}）與最低（${REGZH[R.regions[R.regions.length - 1].name]} ${pct(R.regions[R.regions.length - 1].p)}）區域的差距`],
    [fa.FaBalanceScale, "目的 4　綜合分析", `OR = ${OL.know_4.or.toFixed(1)}`, `控制教育、年齡、區域後，科學知識仍是效果最大的因素，區域次之`],
  ];
  for (let i = 0; i < 4; i++) {
    const x = 0.7 + (i % 2) * 6.05, y = 1.6 + Math.floor(i / 2) * 2.6;
    card(s, x, y, 5.85, 2.35, { fill: H.white });
    await iconCircle(s, kp[i][0], x + 0.35, y + 0.35, 0.62);
    txt(s, kp[i][1], { x: x + 1.15, y: y + 0.35, w: 4.4, h: 0.62, fontSize: 16, bold: true, valign: "middle" });
    txt(s, kp[i][2], { x: x + 0.35, y: y + 1.1, w: 5.2, h: 0.55, fontSize: 26, bold: true, color: H.orange, valign: "middle" });
    txt(s, kp[i][3], { x: x + 0.35, y: y + 1.65, w: 5.2, h: 0.6, fontSize: 13, color: H.grey });
  }
  s.addNotes(`先講結論。第一，自評科學知識和科學信任呈中度正相關，Spearman 相關係數 ${SP.rho.toFixed(2)}。第二，教育程度越高越信任科學，但年齡的差異很小，而且我們發現它的方向會被樣本組成扭轉，後面會說明。第三，地區差異非常大，最高和最低的區域相差約 46 個百分點。第四，把所有變數放進順序邏輯斯迴歸後，自評科學知識仍然是效果最大的因素，地理區域緊追在後。接下來逐一說明。`);

  // ===== 3. Data & processing =====
  s = content("資料與變數處理", "回顧與方法");
  const stats4 = [[R.n_raw.toLocaleString("en-US"), "原始受訪者"], [String(R.n_countries), "國家"], [R.n_trust_valid.toLocaleString("en-US"), "科學信任有效回答"], [pct(R.trust_dk_pct), "回答不知道／拒答"]];
  stats4.forEach((st, i) => {
    const x = 0.7 + i * 3.0;
    card(s, x, 1.5, 2.8, 1.35);
    txt(s, st[0], { x, y: 1.62, w: 2.8, h: 0.7, fontSize: 30, bold: true, color: H.orange, align: "center", valign: "middle" });
    txt(s, st[1], { x, y: 2.3, w: 2.8, h: 0.4, fontSize: 13, color: H.grey, align: "center" });
  });
  const hdr = (t) => ({ text: t, options: { bold: true, color: H.white, fill: { color: H.orange }, fontSize: 13 } });
  const cell = (t, b) => ({ text: t, options: { bold: !!b, fontSize: 12.5 } });
  const rows = [
    [hdr("變數"), hdr("原始題目（代碼）"), hdr("本組編碼")],
    [cell("科學信任", 1), cell("一般而言，你信任科學嗎？（WP19996）"), cell("4 等級：完全不信任 → 非常信任；二元：非常／有些信任 = 1")],
    [cell("自評科學知識", 1), cell("你個人對科學了解多少？（WP19976）"), cell("4 等級：完全不知道 → 知道很多")],
    [cell("教育程度", 1), cell("WP3117"), cell("小學以下／中學或部分大專／大學以上")],
    [cell("年齡", 1), cell("AGE_COHORT"), cell("15–24、25–34、35–49、50–64、65+")],
    [cell("地理區域", 1), cell("Global_Region（由國家衍生）"), cell("18 個 Wellcome 區域")],
  ];
  s.addTable(rows, { x: 0.7, y: 3.2, w: 11.9, colW: [2.0, 4.3, 5.6], rowH: 0.42, fontFace: FONT, color: H.ink,
    border: { type: "solid", color: H.line, pt: 0.75 }, fill: { color: H.white }, valign: "middle", margin: [0, 0.1, 0, 0.1] });
  txt(s, "處理原則：「不知道／拒答」視為遺漏值；統計檢定使用未加權樣本，描述性百分比與區域區間估計使用人口權重 PROJWT。", { x: 0.7, y: 5.95, w: 11.9, h: 0.55, fontSize: 13, color: H.grey });
  s.addNotes(`資料是 Wellcome 官網公開的 2026 年版資料集，實際調查在 2025 年進行，共 ${R.n_raw.toLocaleString("en-US")} 位受訪者、140 個國家。科學信任這題約有一成的人回答不知道或拒答，我們把它們當成遺漏值，所以有效樣本約 12.9 萬。表格是五個變數的定義，信任和知識原本是 1 代表最多，我們反轉成數字越大代表越信任、越了解。另外，統計檢定用未加權樣本；要描述「全世界有多少比例的人」時，用官方提供的人口權重。這個區分在年齡的部分會很重要。`);

  // ===== 4. Descriptive =====
  s = content("全球概況：約四分之三的人信任科學", "回顧與方法");
  card(s, 0.7, 1.5, 3.4, 4.9, { fill: H.dark });
  txt(s, pct(R.global_trust_w), { x: 0.7, y: 2.2, w: 3.4, h: 1.2, fontSize: 60, bold: true, color: H.orange, align: "center", valign: "middle" });
  txt(s, "非常或有些信任科學\n（加權，排除不知道／拒答）", { x: 0.9, y: 3.5, w: 3.0, h: 0.9, fontSize: 14, color: H.white, align: "center" });
  txt(s, "資料驗證：官方 Factsheet「非常信任」約 27%（108 國，分母含不知道）；本組同口徑以 140 國計算為 26.3%", { x: 0.95, y: 4.75, w: 2.9, h: 1.2, fontSize: 11.5, color: H.peach, align: "center" });
  const td = R.trust_dist_w, kd = R.know_dist_w;
  const ch1 = Object.assign(CHART_BASE(), { x: 4.4, y: 1.45, w: 4.1, h: 5.0, barDir: "bar", chartColors: [H.orange],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0\"%\"", valAxisHidden: true, valAxisMaxVal: 65,
    showTitle: true, title: "科學信任（加權 %）", titleColor: H.ink, titleFontSize: 14, showLegend: false, catAxisOrientation: "maxMin" });
  s.addChart(pres.charts.BAR, [{ name: "信任", labels: [4, 3, 2, 1].map((k) => TRUSTLAB[k]), values: [4, 3, 2, 1].map((k) => td[k]) }], ch1);
  const ch2 = Object.assign(CHART_BASE(), { x: 8.6, y: 1.45, w: 4.1, h: 5.0, barDir: "bar", chartColors: [H.brown],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0\"%\"", valAxisHidden: true, valAxisMaxVal: 65,
    showTitle: true, title: "自評科學知識（加權 %）", titleColor: H.ink, titleFontSize: 14, showLegend: false, catAxisOrientation: "maxMin" });
  s.addChart(pres.charts.BAR, [{ name: "知識", labels: [4, 3, 2, 1].map((k) => KNOWLAB[k]), values: [4, 3, 2, 1].map((k) => kd[k]) }], ch2);
  s.addNotes(`先看整體分布。用人口權重推估，排除不知道的人之後，全球約 ${pct(R.global_trust_w)} 的人非常或有些信任科學。我們也拿官方 Factsheet 對照：官方「非常信任」約 27%，我們算出 26.3%，數字相符，代表資料讀取和加權方式正確。右邊是自評科學知識，最多人回答「知道一些」，只有約一成多的人覺得自己知道很多。`);

  // ===== 5. Purpose 1 =====
  pres.addSection({ title: "研究結果" });
  s = content("目的 1｜自評科學知識越高，科學信任越高", "研究結果");
  const ch3 = Object.assign(CHART_BASE(), { x: 0.7, y: 1.45, w: 7.0, h: 5.0, barDir: "col", chartColors: [H.peach, H.peach, H.orange, H.orange],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0\"%\"", valAxisMinVal: 0, valAxisMaxVal: 100,
    valAxisLabelFormatCode: "0\"%\"", showTitle: true, title: "非常／有些信任科學的比例（加權）", titleColor: H.ink, titleFontSize: 14, showLegend: false });
  s.addChart(pres.charts.BAR, [{ name: "信任比例", labels: [1, 2, 3, 4].map((k) => KNOWLAB[k]), values: [1, 2, 3, 4].map((k) => R.trust_by_know_w[k]) }], ch3);
  card(s, 8.1, 1.5, 4.5, 2.35, { fill: H.white });
  txt(s, "Spearman 等級相關", { x: 8.4, y: 1.7, w: 4.0, h: 0.4, fontSize: 15, bold: true });
  txt(s, `ρ = ${SP.rho.toFixed(3)}`, { x: 8.4, y: 2.15, w: 4.0, h: 0.75, fontSize: 34, bold: true, color: H.orange, valign: "middle" });
  txt(s, `n = ${SP.n.toLocaleString("en-US")}，p < .001\n中度正相關`, { x: 8.4, y: 2.95, w: 4.0, h: 0.75, fontSize: 13, color: H.grey });
  card(s, 8.1, 4.1, 4.5, 2.35, { fill: H.white });
  txt(s, "各國分別計算", { x: 8.4, y: 4.3, w: 4.0, h: 0.4, fontSize: 15, bold: true });
  txt(s, `${SC.n_pos} / ${SC.n} 國為正相關`, { x: 8.4, y: 4.75, w: 4.0, h: 0.75, fontSize: 28, bold: true, color: H.orange, valign: "middle" });
  txt(s, `中位數 ρ = ${SC.median.toFixed(2)}（四分位 ${SC.q1.toFixed(2)}–${SC.q3.toFixed(2)}）\n關聯不是由少數國家造成`, { x: 8.4, y: 5.55, w: 4.0, h: 0.75, fontSize: 13, color: H.grey });
  s.addNotes(`第一個目的：自評科學知識和科學信任是否有關。左圖可以看到，覺得自己完全不了解科學的人，只有 ${pct(R.trust_by_know_w[1])} 信任科學；知道一些以上的人則超過 85%。因為兩個變數都是四等級的順序資料，我們用 Spearman 等級相關，ρ 等於 ${SP.rho.toFixed(2)}，屬於中度正相關，p 值小於 0.001。為了確認這不是某幾個國家拉出來的，我們也在每個國家內分別計算，${SC.n} 個國家中有 ${SC.n_pos} 個是正相關，中位數 ${SC.median.toFixed(2)}，所以這個關聯在世界各地都普遍存在。要注意這是相關，不代表因果。`);

  // ===== 6. Purpose 2a education =====
  s = content("目的 2｜教育程度越高，越信任科學", "研究結果");
  const ed = R.educ_dist_by_trust_w;
  const series = [4, 3, 2, 1].map((t) => ({ name: TRUSTLAB[t], labels: [1, 2, 3].map((e) => EDUCLAB[e]), values: [1, 2, 3].map((e) => ed[e][t]) }));
  const ch4 = Object.assign(CHART_BASE(), { x: 0.7, y: 1.45, w: 7.4, h: 5.0, barDir: "bar", barGrouping: "percentStacked",
    chartColors: [H.orange, H.peach, H.muted, H.grey], showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: "0\"%\"",
    dataLabelColor: H.white, valAxisHidden: true, showLegend: true, legendPos: "b", legendFontSize: 12, legendColor: H.ink,
    catAxisOrientation: "maxMin", showTitle: true, title: "各教育程度的科學信任分布（加權）", titleColor: H.ink, titleFontSize: 14 });
  s.addChart(pres.charts.BAR, series, ch4);
  card(s, 8.5, 1.5, 4.1, 4.95, { fill: H.white });
  txt(s, "卡方獨立性檢定", { x: 8.8, y: 1.7, w: 3.6, h: 0.4, fontSize: 15, bold: true });
  const kv = [["χ²", `${Math.round(CE.chi2).toLocaleString("en-US")}（df = ${CE.dof}）`], ["p 值", "< .001"], ["Cramér's V", CE.cramers_v.toFixed(3)], ["最小期望次數", Math.round(CE.min_expected).toLocaleString("en-US")]];
  kv.forEach((r, i) => {
    txt(s, r[0], { x: 8.8, y: 2.25 + i * 0.5, w: 1.6, h: 0.4, fontSize: 13, color: H.grey, valign: "middle" });
    txt(s, r[1], { x: 10.35, y: 2.25 + i * 0.5, w: 2.1, h: 0.4, fontSize: 14, bold: true, valign: "middle" });
  });
  txt(s, `非常／有些信任比例\n小學以下 ${pct(R.trust_by_educ_w[1])} → 大學以上 ${pct(R.trust_by_educ_w[3])}`, { x: 8.8, y: 4.4, w: 3.6, h: 0.8, fontSize: 13.5, bold: true, color: H.orange });
  txt(s, "V 約 0.18：關聯真實存在，但強度屬「弱到中等」。", { x: 8.8, y: 5.35, w: 3.6, h: 0.8, fontSize: 12.5, color: H.grey });
  s.addNotes(`第二個目的的前半：教育程度。圖上是三種教育程度的信任分布，越往大學以上，橘色「非常信任」的比例越高：小學以下只有 ${pct(R.trust_by_educ_w[1])} 信任科學，大學以上達 ${pct(R.trust_by_educ_w[3])}。卡方獨立性檢定的 χ² 約 ${Math.round(CE.chi2).toLocaleString("en-US")}，p 小於 0.001，最小期望次數也遠大於 5，符合檢定條件。不過樣本有十幾萬，幾乎任何差異都會顯著，所以我們另外看效果量 Cramér's V，約 ${CE.cramers_v.toFixed(2)}，代表關聯是弱到中等。`);

  // ===== 7. Purpose 2b age =====
  s = content("目的 2｜年齡：未加權與加權的結論方向相反", "研究結果");
  const ch5 = Object.assign(CHART_BASE(), { x: 0.7, y: 1.45, w: 6.6, h: 5.0, barDir: "col", barGrouping: "clustered",
    chartColors: [H.muted, H.orange], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", dataLabelFontSize: 10,
    valAxisMinVal: 60, valAxisMaxVal: 85, valAxisLabelFormatCode: "0\"%\"", showLegend: true, legendPos: "b", legendFontSize: 12, legendColor: H.ink,
    showTitle: true, title: "各年齡層非常／有些信任科學的比例（%）", titleColor: H.ink, titleFontSize: 14 });
  s.addChart(pres.charts.BAR, [
    { name: "未加權樣本", labels: [1, 2, 3, 4, 5].map((k) => AGELAB[k]), values: [1, 2, 3, 4, 5].map((k) => R.trust_by_age_unw[k]) },
    { name: "人口加權", labels: [1, 2, 3, 4, 5].map((k) => AGELAB[k]), values: [1, 2, 3, 4, 5].map((k) => R.trust_by_age_w[k]) }], ch5);
  card(s, 7.6, 1.5, 5.0, 2.05, { fill: H.white });
  txt(s, "兩母體比例差檢定：15–24 歲 vs 65 歲以上", { x: 7.85, y: 1.65, w: 4.6, h: 0.4, fontSize: 14, bold: true });
  txt(s, [
    { text: "未加權：", options: { bold: true } },
    { text: `${pct(AZ.p_young * 100)} vs ${pct(AZ.p_old * 100)}，z = ${AZ.z.toFixed(2)}，p < .001 → 高齡者較信任`, options: { breakLine: true } },
    { text: "加權：", options: { bold: true, color: H.orange } },
    { text: `${pct(AW.p_young * 100)} vs ${pct(AW.p_old * 100)}，z = ${AW.z.toFixed(2)}，p = ${AW.p.toFixed(3)} → 年輕人較信任`, options: { color: H.orange } },
  ], { x: 7.85, y: 2.1, w: 4.6, h: 1.35, fontSize: 13, paraSpaceAfter: 6 });
  card(s, 7.6, 3.75, 5.0, 2.35, { fill: H.cream });
  await iconCircle(s, fa.FaSearch, 7.85, 3.95, 0.5);
  txt(s, "為什麼會反轉？樣本組成", { x: 8.5, y: 3.95, w: 3.9, h: 0.5, fontSize: 14, bold: true, valign: "middle" });
  const comp = R.age_comp;
  txt(s, [
    { text: `高所得國家：樣本中 65+ 占 ${f1(comp[4].share65_sample)}%，信任 ${pct(comp[4].trust_w)}`, options: { bullet: true, breakLine: true } },
    { text: `低所得國家：樣本中 65+ 僅 ${f1(comp[1].share65_sample)}%，信任 ${pct(comp[1].trust_w)}`, options: { bullet: true, breakLine: true } },
    { text: `各國內部比較：${R.age_within_country.n_young_higher} / ${R.age_within_country.n} 國年輕人信任較高`, options: { bullet: true } },
  ], { x: 7.85, y: 4.6, w: 4.6, h: 1.7, fontSize: 12.5, paraSpaceAfter: 5 });
  s.addNotes(`年齡是這次最有意思的結果。我們原本規劃用兩母體比例差檢定比較 15 到 24 歲和 65 歲以上。如果直接用未加權樣本，65 歲以上的信任比例 ${pct(AZ.p_old * 100)}，比年輕人的 ${pct(AZ.p_young * 100)} 高，z 值 ${AZ.z.toFixed(1)}，非常顯著。但用人口權重之後方向反過來，年輕人 ${pct(AW.p_young * 100)}，高齡者 ${pct(AW.p_old * 100)}，差距只有三個百分點。原因是樣本組成：高所得國家的受訪者裡，65 歲以上占兩成多，而且這些國家本來就很信任科學；低所得國家的樣本很年輕、信任也低。直接合併就會讓「老人比較信任」的假象出現，這是辛普森悖論的例子。在各國內部比較，${R.age_within_country.n} 國中有 ${R.age_within_country.n_young_higher} 國是年輕人比較信任。所以我們的結論是：年齡差異很小，而且必須控制國家或區域才能正確解讀。`);

  // ===== 8. Purpose 3 regions (dot-whisker drawn with shapes) =====
  s = content("目的 3｜區域差異大：西歐 93.7%、中非 48.0%", "研究結果");
  const regs = R.regions;
  const px0 = 3.0, pw = 6.0, vmin = 40, vmax = 100, ry0 = 1.55, rh = 0.272;
  const X = (v) => px0 + (v - vmin) / (vmax - vmin) * pw;
  [40, 50, 60, 70, 80, 90, 100].forEach((v) => {
    s.addShape(pres.shapes.LINE, { x: X(v), y: ry0 - 0.05, w: 0, h: rh * regs.length + 0.05, line: { color: "EFE4DA", width: 0.75 } });
    txt(s, v + "%", { x: X(v) - 0.3, y: ry0 + rh * regs.length + 0.05, w: 0.6, h: 0.25, fontSize: 10, color: H.grey, align: "center" });
  });
  s.addShape(pres.shapes.LINE, { x: X(R.global_trust_w), y: ry0 - 0.05, w: 0, h: rh * regs.length + 0.05, line: { color: H.rust, width: 1.25, dashType: "dash" } });
  txt(s, `全球 ${pct(R.global_trust_w)}`, { x: X(R.global_trust_w) - 0.6, y: ry0 - 0.32, w: 1.2, h: 0.25, fontSize: 10, color: H.rust, align: "center", bold: true });
  regs.forEach((r, i) => {
    const y = ry0 + i * rh + rh / 2;
    const col = r.p >= R.global_trust_w ? H.orange : H.brown;
    txt(s, REGZH[r.name], { x: 0.7, y: y - 0.13, w: 2.2, h: 0.26, fontSize: 11.5, align: "right", valign: "middle" });
    s.addShape(pres.shapes.LINE, { x: X(r.lo), y, w: X(r.hi) - X(r.lo), h: 0, line: { color: col, width: 2 } });
    s.addShape(pres.shapes.OVAL, { x: X(r.p) - 0.07, y: y - 0.07, w: 0.14, h: 0.14, fill: { color: col }, line: { color: H.white, width: 0.5 } });
    txt(s, `${f1(r.p)}（${f1(r.lo)}–${f1(r.hi)}）`, { x: X(100) + 0.1, y: y - 0.13, w: 1.7, h: 0.26, fontSize: 10, color: H.grey, valign: "middle" });
  });
  card(s, 10.95, 1.5, 1.7, 4.95, { fill: H.cream });
  txt(s, "卡方同質性檢定", { x: 11.05, y: 1.65, w: 1.5, h: 0.6, fontSize: 12.5, bold: true, align: "center" });
  txt(s, `χ² = ${Math.round(CR.chi2).toLocaleString("en-US")}\ndf = ${CR.dof}\np < .001\n\nCramér's V\n= ${CR.cramers_v.toFixed(2)}`, { x: 11.05, y: 2.35, w: 1.5, h: 2.3, fontSize: 12, align: "center" });
  txt(s, "點：加權比例\n線：95% 信賴區間（Kish 有效樣本數）", { x: 11.0, y: 4.85, w: 1.6, h: 1.4, fontSize: 10, color: H.grey, align: "center" });
  s.addNotes(`第三個目的：地理區域。這張圖是 18 個區域的科學信任比例，點是加權後的點估計，橫線是 95% 信賴區間。因為有加權，我們用 Kish 有效樣本數計算標準誤，所以區間比直接用原始樣本數寬一些。西歐、北美、北歐都在 92% 以上；非洲幾個區域明顯偏低，中非只有 ${pct(regs[regs.length - 1].p)}，區間上限也不到 52%，跟高信任區域完全不重疊。卡方同質性檢定 χ² 約 ${Math.round(CR.chi2).toLocaleString("en-US")}，自由度 17，Cramér's V 是 ${CR.cramers_v.toFixed(2)}，比教育的 0.18 大得多，代表「住在哪裡」對信任的影響比學歷還大。`);

  // ===== 9. Countries =====
  s = content("國家層級：最高與最低相差 65 個百分點", "研究結果");
  const hi = R.country_high, lo = R.country_low;
  card(s, 0.7, 1.5, 4.9, 4.95, { fill: H.white });
  pill(s, "信任最高 5 國", 0.95, 1.7, 1.9);
  card(s, 5.85, 1.5, 4.9, 4.95, { fill: H.white });
  pill(s, "信任最低 5 國", 6.1, 1.7, 1.9, H.brown);
  const bar = (x, y, name, v, col) => {
    txt(s, name, { x, y, w: 1.9, h: 0.4, fontSize: 13.5, valign: "middle" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + 1.95, y: y + 0.08, w: 2.3 * v / 100, h: 0.26, fill: { color: col }, line: { color: col } });
    txt(s, pct(v), { x: x + 1.95 + 2.3 * v / 100 + 0.08, y, w: 0.8, h: 0.4, fontSize: 12.5, bold: true, valign: "middle" });
  };
  hi.forEach((c, i) => bar(0.95, 2.35 + i * 0.75, CTRYZH[c[0]] || c[0], c[1], H.orange));
  lo.forEach((c, i) => bar(6.1, 2.35 + i * 0.75, CTRYZH[c[0]] || c[0], c[1], H.brown));
  card(s, 11.0, 1.5, 1.6, 4.95, { fill: H.dark });
  txt(s, "台灣", { x: 11.0, y: 2.1, w: 1.6, h: 0.5, fontSize: 17, bold: true, color: H.white, align: "center" });
  txt(s, pct(R.taiwan), { x: 11.0, y: 2.7, w: 1.6, h: 0.7, fontSize: 24, bold: true, color: H.orange, align: "center", valign: "middle" });
  txt(s, `高於全球平均\n${pct(R.global_trust_w)}`, { x: 11.1, y: 3.7, w: 1.4, h: 0.9, fontSize: 12, color: H.peach, align: "center" });
  s.addNotes(`把區域再拆到國家。信任最高的是烏茲別克和北歐、德語國家，都在 96% 以上；最低的五國都在非洲，多哥只有 ${pct(lo[0][1])}，最高和最低相差約 65 個百分點。台灣是 ${pct(R.taiwan)}，高於全球平均。這些是單一國家的加權比例，每國樣本約一千人，所以國家層級的估計誤差會比區域大，排名前後幾名之間的差距不一定顯著。`);

  // ===== 10. Purpose 4 forest plot =====
  s = content("目的 4｜順序邏輯斯迴歸：同時控制後的勝算比", "研究結果");
  const items = [
    ["自評科學知識（參照：完全不知道）", null], ["知道不多", "know_2"], ["知道一些", "know_3"], ["知道很多", "know_4"],
    ["教育程度（參照：小學以下）", null], ["中學／部分大專", "educ_2"], ["大學以上", "educ_3"],
    ["年齡（參照：15–24）", null], ["25–34", "age_2"], ["35–49", "age_3"], ["50–64", "age_4"], ["65+", "age_5"],
  ];
  const fx0 = 3.6, fw = 4.6, lmin = Math.log(0.5), lmax = Math.log(10), fy0 = 1.65, fh = 0.39;
  const FX = (v) => fx0 + (Math.log(v) - lmin) / (lmax - lmin) * fw;
  [0.5, 1, 2, 5, 10].forEach((v) => {
    s.addShape(pres.shapes.LINE, { x: FX(v), y: fy0 - 0.05, w: 0, h: fh * items.length + 0.05, line: { color: v === 1 ? H.grey : "EFE4DA", width: v === 1 ? 1.25 : 0.75, dashType: v === 1 ? "dash" : "solid" } });
    txt(s, String(v), { x: FX(v) - 0.3, y: fy0 + fh * items.length + 0.05, w: 0.6, h: 0.25, fontSize: 10, color: H.grey, align: "center" });
  });
  txt(s, "勝算比 OR（對數刻度）；95% 信賴區間極窄，多數被方塊遮住", { x: fx0 - 0.8, y: fy0 + fh * items.length + 0.3, w: fw + 1.6, h: 0.25, fontSize: 10, color: H.grey, align: "center" });
  items.forEach((it, i) => {
    const y = fy0 + i * fh + fh / 2;
    if (!it[1]) { txt(s, it[0], { x: 0.7, y: y - 0.16, w: 2.85, h: 0.32, fontSize: 12, bold: true, color: H.brown, valign: "middle" }); return; }
    const c = OL[it[1]], col = c.or >= 1 ? H.orange : H.brown;
    txt(s, it[0], { x: 0.7, y: y - 0.16, w: 2.8, h: 0.32, fontSize: 12, align: "right", valign: "middle" });
    s.addShape(pres.shapes.LINE, { x: FX(c.lo), y, w: Math.max(FX(c.hi) - FX(c.lo), 0.01), h: 0, line: { color: col, width: 2 } });
    s.addShape(pres.shapes.RECTANGLE, { x: FX(c.or) - 0.07, y: y - 0.07, w: 0.14, h: 0.14, fill: { color: col }, line: { color: col } });
    txt(s, `${c.or.toFixed(2)}`, { x: FX(10) + 0.1, y: y - 0.16, w: 0.6, h: 0.32, fontSize: 11, bold: true, valign: "middle" });
  });
  card(s, 9.1, 1.5, 3.5, 4.95, { fill: H.cream });
  txt(s, "模型設定", { x: 9.35, y: 1.65, w: 3.0, h: 0.4, fontSize: 14, bold: true });
  txt(s, [
    { text: "依變數：科學信任 4 等級", options: { bullet: true, breakLine: true } },
    { text: "自變數：知識、教育、年齡、18 區域（參照：北歐）", options: { bullet: true, breakLine: true } },
    { text: `n = ${R.ologit.n.toLocaleString("en-US")}；McFadden R² = ${R.ologit.pseudo_r2.toFixed(3)}`, options: { bullet: true } },
  ], { x: 9.35, y: 2.1, w: 3.05, h: 1.9, fontSize: 12, paraSpaceAfter: 5 });
  txt(s, "解讀", { x: 9.35, y: 4.05, w: 3.0, h: 0.35, fontSize: 14, bold: true, color: H.orange });
  txt(s, `「知道很多」者落在較高信任等級的勝算是「完全不知道」者的 ${OL.know_4.or.toFixed(1)} 倍；大學以上為 ${OL.educ_3.or.toFixed(2)} 倍；年齡效果小且皆 < 1。`, { x: 9.35, y: 4.45, w: 3.05, h: 1.85, fontSize: 12 });
  s.addNotes(`第四個目的：把所有變數一起放進順序邏輯斯迴歸，看控制其他變數後誰仍然重要。圖上是勝算比和 95% 信賴區間，橫軸是對數刻度，虛線 1 代表沒有差異。自評科學知識的效果最大，而且有清楚的劑量反應關係：知道不多 ${OL.know_2.or.toFixed(1)} 倍、知道一些 ${OL.know_3.or.toFixed(1)} 倍、知道很多 ${OL.know_4.or.toFixed(1)} 倍。教育程度在控制知識後仍然顯著，大學以上是 ${OL.educ_3.or.toFixed(2)} 倍。年齡在控制區域後，所有年齡層的勝算比都略小於 1，也就是比 15 到 24 歲稍低，和前面加權後的結果一致。區域的係數沒有畫在圖上，下一頁說明。`);

  // ===== 11. Effect comparison on a common yardstick =====
  s = content("哪些因素最重要？用同一把尺比較", "研究結果");
  const mult = (o) => (o >= 1 ? o : 1 / o);
  const regMinKey = Object.keys(OL).filter((k) => k.startsWith("reg_")).reduce((a, b) => (OL[a].or < OL[b].or ? a : b));
  const eff = [
    ["自評科學知識", OL.know_4.or, "知道很多 vs 完全不知道", `ρ = ${SP.rho.toFixed(2)}`],
    ["地理區域", mult(OL[regMinKey].or), `北歐 vs ${REGZH[R.region_label[regMinKey.split("_")[1]]]}`, `V = ${CR.cramers_v.toFixed(2)}`],
    ["教育程度", OL.educ_3.or, "大學以上 vs 小學以下", `V = ${CE.cramers_v.toFixed(2)}`],
    ["年齡", Math.max(...["age_2", "age_3", "age_4", "age_5"].map((k) => mult(OL[k].or))), "最大差異年齡組 vs 15–24", `加權差 ${f1(Math.abs(AW.diff) * 100)} 個百分點`],
  ];
  const lmaxE = Math.log(eff[0][1]);
  txt(s, "迴歸中最大組間差距（倍）", { x: 4.3, y: 1.45, w: 4.0, h: 0.35, fontSize: 12, bold: true, color: H.grey });
  txt(s, "雙變數效果量", { x: 10.1, y: 1.45, w: 2.4, h: 0.35, fontSize: 12, bold: true, color: H.grey });
  eff.forEach((e, i) => {
    const y = 1.9 + i * 1.1;
    card(s, 0.7, y, 11.9, 0.92, { fill: i < 2 ? H.cream : H.white });
    txt(s, String(i + 1).padStart(2, "0"), { x: 0.95, y, w: 0.8, h: 0.92, fontSize: 26, bold: true, color: H.orange, valign: "middle" });
    txt(s, e[0], { x: 1.8, y, w: 2.4, h: 0.92, fontSize: 17, bold: true, valign: "middle" });
    s.addShape(pres.shapes.RECTANGLE, { x: 4.3, y: y + 0.24, w: Math.max(3.4 * Math.log(e[1]) / lmaxE, 0.08), h: 0.24, fill: { color: i < 2 ? H.orange : H.muted }, line: { type: "none" } });
    txt(s, `${e[1].toFixed(1)} 倍`, { x: 7.85, y: y + 0.1, w: 1.2, h: 0.5, fontSize: 15, bold: true, valign: "middle" });
    txt(s, e[2], { x: 4.3, y: y + 0.52, w: 3.6, h: 0.32, fontSize: 11, color: H.grey, valign: "middle" });
    txt(s, e[3], { x: 10.1, y, w: 2.4, h: 0.92, fontSize: 13, color: H.grey, valign: "middle" });
  });
  txt(s, "倍數 = 順序邏輯斯迴歸中勝算比（OR < 1 取倒數），長條以對數刻度繪製；所有變數同時控制。", { x: 0.7, y: 6.35, w: 11.9, h: 0.35, fontSize: 11, color: H.muted });
  s.addNotes(`雙變數的 ρ 和 V 量尺不同，不能直接比大小，所以這頁用同一把尺：迴歸裡每個因素最極端兩組之間的勝算比倍數。自評科學知識最大，知道很多和完全不知道相差 ${OL.know_4.or.toFixed(1)} 倍；地理區域緊接在後，北歐和${REGZH[R.region_label[regMinKey.split("_")[1]]]}相差 ${mult(OL[regMinKey].or).toFixed(1)} 倍，兩者是同一個等級。教育只有 ${OL.educ_3.or.toFixed(1)} 倍，年齡最小，大約 ${eff[3][1].toFixed(2)} 倍。也就是說，個人覺得自己懂多少和住在哪裡，比學歷和年齡重要得多。`);

  // ===== 12. Conclusion =====
  pres.addSection({ title: "結論" });
  s = content("結論：回答四個研究問題", "結論");
  const concl = [
    ["01", "知識與信任", "顯著中度正相關，幾乎所有國家都成立。"],
    ["02", "教育與年齡", "教育越高越信任；年齡差異小，需控制國家組成才能正確解讀。"],
    ["03", "地理區域", "區域間差距達 46 個百分點，非洲多數區域明顯低於全球平均。"],
    ["04", "主要因素", "控制其他變數後，自評知識與區域影響最大，教育次之，年齡最小。"],
  ];
  concl.forEach((c, i) => {
    const x = 0.7 + (i % 2) * 6.05, y = 1.55 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 5.85, 1.5, { fill: H.white });
    txt(s, c[0], { x: x + 0.3, y, w: 1.0, h: 1.5, fontSize: 32, bold: true, color: H.orange, valign: "middle" });
    txt(s, c[1], { x: x + 1.35, y: y + 0.25, w: 4.3, h: 0.4, fontSize: 16, bold: true });
    txt(s, c[2], { x: x + 1.35, y: y + 0.7, w: 4.3, h: 0.65, fontSize: 13.5, color: H.grey });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.7, y: 5.2, w: 11.9, h: 1.2, rectRadius: 0.08, fill: { color: H.dark }, line: { color: H.dark } });
  txt(s, "懂得越多，就越相信科學嗎？——是的；但「住在哪裡」幾乎同樣關鍵，而且這是相關，不是因果。", { x: 1.0, y: 5.2, w: 11.3, h: 1.2, fontSize: 18, bold: true, color: H.white, valign: "middle" });
  s.addNotes(`總結四個問題。第一，知識和信任是中度正相關，而且在 139 個國家都成立。第二，教育越高越信任；年齡差異很小，而且如果不考慮國家組成，會得到相反的結論。第三，區域間的差距達 46 個百分點。第四，同時控制後，自評知識和區域的效果最大且相近，教育次之，年齡最小。所以回到題目：懂得越多，確實越相信科學；但住在哪個地區幾乎一樣關鍵。而且這是橫斷面資料，只能說相關，不能說因果——也可能是信任科學的人比較願意去了解科學。`);

  // ===== 13. Limitations =====
  s = content("研究限制與未來方向", "結論");
  const lim = [
    [fa.FaUserEdit, "自評知識 ≠ 實際知識", "問卷測的是「自認為」懂多少，可能反映自信而非真實的科學素養。"],
    [fa.FaExchangeAlt, "相關不等於因果", "橫斷面資料無法區分「懂了才信」或「信了才去懂」。"],
    [fa.FaQuestionCircle, "約一成回答不知道", `${pct(R.trust_dk_pct)} 的人對信任題回答不知道或拒答，被排除可能造成偏誤。`],
    [fa.FaChartLine, "比例勝算假設", `分切點檢查顯示教育效果在低信任端較強（OR ${R.po_check[2].educ_3.toFixed(1)} → ${R.po_check[4].educ_3.toFixed(1)}），未來可改用部分比例勝算或多層次模型。`],
  ];
  for (let i = 0; i < 4; i++) {
    const x = 0.7 + (i % 2) * 6.05, y = 1.55 + Math.floor(i / 2) * 2.45;
    card(s, x, y, 5.85, 2.2);
    await iconCircle(s, lim[i][0], x + 0.3, y + 0.3, 0.6, i < 2 ? H.orange : H.rust);
    txt(s, lim[i][1], { x: x + 1.1, y: y + 0.3, w: 4.5, h: 0.6, fontSize: 16, bold: true, valign: "middle" });
    txt(s, lim[i][2], { x: x + 0.3, y: y + 1.1, w: 5.3, h: 0.95, fontSize: 13, color: H.grey });
  }
  s.addNotes(`最後是研究限制。第一，問卷測的是自評知識，可能測到的是自信，不是真正的科學素養。第二，橫斷面資料無法判斷因果方向。第三，約一成的人回答不知道，這些人可能本來就比較不信任或比較不了解科學，排除後可能讓整體信任被高估。第四，順序邏輯斯迴歸假設每個切點的效果一樣，我們用分切點的二元邏輯斯迴歸檢查，知識的效果大致穩定，但教育在低信任端的效果明顯比較大，未來可以用部分比例勝算模型，或像官方報告一樣用多層次模型處理國家差異。`);

  // ===== 14. Thanks =====
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "結論" });
  s.addShape(pres.shapes.OVAL, { x: 10.6, y: -1.4, w: 4.4, h: 4.4, fill: { color: H.rust, transparency: 55 }, line: { type: "none" } });
  s.addShape(pres.shapes.OVAL, { x: -1.4, y: 4.4, w: 4.6, h: 4.6, fill: { color: H.rust, transparency: 45 }, line: { type: "none" } });
  txt(s, "謝謝大家！", { x: 0, y: 2.4, w: 13.333, h: 1.3, fontSize: 52, bold: true, color: H.white, align: "center", valign: "middle" });
  txt(s, "歡迎提問 Q & A", { x: 0, y: 3.75, w: 13.333, h: 0.6, fontSize: 20, color: H.peach, align: "center" });
  txt(s, "資料來源：Wellcome Global Monitor 2026 Public Data Set（wellcome.org）", { x: 0, y: 6.6, w: 13.333, h: 0.4, fontSize: 11, color: H.muted, align: "center" });
  s.addNotes("以上是我們的報告，謝謝大家，歡迎提問。");

  await pres.writeFile({ fileName: OUTFILE });
  await applyTheme(OUTFILE, THEME);
  console.log("wrote", OUTFILE);
})();
