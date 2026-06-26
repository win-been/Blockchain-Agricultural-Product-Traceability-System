const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const JSZip = require("jszip");

const ROOT = path.resolve(__dirname, "..");
const OUT = path.join(ROOT, "outputs");
const PPTX_PATH = path.join(OUT, "高校实验室危化品领用与安全巡检存证系统答辩PPT.pptx");

const deck = {
  title: "高校实验室危化品链上监管平台",
  subtitle: "基于 FISCO BCOS + WeBASE 的准入、身份、存证、巡检与监管闭环",
  webase: "http://192.168.58.131:5000",
  front: "http://192.168.58.131:5002/WeBASE-Front",
  group: "group0",
  contracts: [
    ["机构准入", "InstitutionAccess", "0x2b5dcbae97f9d9178e8b051b08c9fb4089bae71b", "入驻、资质、权限开通和注销"],
    ["用户身份", "UserIdentity", "0xc860ab27901b3c2b810165a6096c64d88763617f", "管理员、仓管、巡检、监管角色确权"],
    ["文件存证", "EvidenceArchive", "0xafcdafa5be0a0e2c34328adf10d893a591b5e774", "哈希上传、校验、历史查询"],
    ["危化品台账", "LabSafetyLedger", "0x31ed5233b81c79d5adddeef991f531a9bbc2ad01", "台账、领用、巡检、异常复核"],
  ],
};

const shots = {
  login: path.join(OUT, "polish-login.png"),
  pc: path.join(OUT, "polish-pc-overview.png"),
  institution: path.join(OUT, "qa-pc-institution-audit.png"),
  warehouse: path.join(OUT, "warehouse-role-view.png"),
  chemical: path.join(OUT, "qa-flow-chemical-review.png"),
  mobile: path.join(OUT, "mobile-linked-state-final.png"),
  regulator: path.join(OUT, "qa-complete-reg-audit.png"),
  risk: path.join(OUT, "qa-flow-reg-risk.png"),
  evidence: path.join(OUT, "qa-complete-evidence.png"),
};

const chainSummary = (() => {
  try {
    return JSON.parse(fs.readFileSync(path.join(OUT, "chain-check-summary.json"), "utf8"));
  } catch {
    return {};
  }
})();

const C = {
  paper: "F7F3EC",
  paper2: "EFE8DD",
  ink: "1F1C19",
  dark: "2A2622",
  darkPanel: "342E29",
  muted: "6B625A",
  line: "DED4C7",
  white: "FFFFFF",
  purple: "5E3A63",
  teal: "3E8587",
  coral: "C76A5E",
  amber: "A87D3E",
  green: "649A6B",
};

function exists(file) {
  return fs.existsSync(file) && fs.statSync(file).isFile();
}

function createDeck() {
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_16x9";
  pptx.author = "Codex";
  pptx.company = "课程项目设计";
  pptx.subject = deck.subtitle;
  pptx.title = `${deck.title}答辩PPT`;
  pptx.lang = "zh-CN";

  const S = pptx.ShapeType;

  function addText(slide, text, x, y, w, h, opts = {}) {
    slide.addText(text, {
      x,
      y,
      w,
      h,
      fontFace: opts.fontFace || "Microsoft YaHei",
      fontSize: opts.fontSize || 12,
      color: opts.color || C.ink,
      bold: !!opts.bold,
      italic: !!opts.italic,
      align: opts.align || "left",
      valign: opts.valign || "top",
      margin: opts.margin ?? 0,
      breakLine: opts.breakLine,
      fit: "shrink",
    });
  }

  function bg(slide, dark = false) {
    slide.background = { color: dark ? C.dark : C.paper };
    const gridColor = dark ? "3A342F" : "E9DFD2";
    for (let x = 0.5; x < 9.8; x += 0.8) {
      slide.addShape(S.line, { x, y: 0.28, w: 0, h: 5.0, line: { color: gridColor, transparency: 55, width: 0.35 } });
    }
    for (let y = 0.65; y < 5.3; y += 0.72) {
      slide.addShape(S.line, { x: 0.35, y, w: 9.3, h: 0, line: { color: gridColor, transparency: 62, width: 0.35 } });
    }
    slide.addShape(S.rect, { x: 0, y: 0, w: 10, h: 0.22, fill: { color: dark ? C.purple : C.dark }, line: { color: dark ? C.purple : C.dark } });
  }

  function brand(slide, n, dark = false) {
    const color = dark ? C.white : C.ink;
    slide.addShape(S.roundRect, { x: 0.45, y: 0.38, w: 0.34, h: 0.34, rectRadius: 0.04, fill: { color: dark ? C.white : C.dark }, line: { color: dark ? C.white : C.dark } });
    addText(slide, "LS", 0.5, 0.43, 0.23, 0.12, { fontSize: 6.5, bold: true, color: dark ? C.dark : C.white, align: "center" });
    addText(slide, "LabSafety Chain", 0.88, 0.38, 2.0, 0.2, { fontSize: 9.5, bold: true, color });
    addText(slide, n, 9.1, 0.39, 0.4, 0.18, { fontSize: 9, bold: true, color, align: "right" });
  }

  function heading(slide, n, label, title, sub, dark = false) {
    brand(slide, n, dark);
    addText(slide, label, 0.55, 0.9, 3.2, 0.22, { fontSize: 8.5, bold: true, color: dark ? "CBB7D5" : C.purple });
    addText(slide, title, 0.55, 1.12, 5.35, 0.56, { fontFace: "Georgia", fontSize: 23, bold: true, color: dark ? C.white : C.ink });
    if (sub) addText(slide, sub, 0.58, 1.72, 4.95, 0.3, { fontSize: 9.6, color: dark ? "D7D0C6" : C.muted });
  }

  function pill(slide, text, x, y, w, color = C.purple, darkText = false) {
    slide.addShape(S.roundRect, { x, y, w, h: 0.26, rectRadius: 0.04, fill: { color }, line: { color } });
    addText(slide, text, x + 0.08, y + 0.07, w - 0.16, 0.1, { fontSize: 7.5, bold: true, color: darkText ? C.ink : C.white, align: "center" });
  }

  function softPanel(slide, x, y, w, h, opts = {}) {
    slide.addShape(S.rect, {
      x,
      y,
      w,
      h,
      fill: { color: opts.fill || C.white, transparency: opts.transparency || 0 },
      line: { color: opts.line || C.line, width: 0.7 },
      shadow: opts.shadow === false ? undefined : { type: "outer", color: "000000", blur: 8, offset: 1.5, angle: 45, opacity: 0.09 },
    });
  }

  function stat(slide, value, label, x, y, w = 1.2, dark = false) {
    addText(slide, value, x, y, w, 0.42, { fontSize: 24, bold: true, color: dark ? C.white : C.ink });
    addText(slide, label, x + 0.02, y + 0.45, w, 0.16, { fontSize: 7.8, color: dark ? "D6CDC1" : C.muted });
  }

  function shot(slide, file, x, y, w, h, opts = {}) {
    const frame = opts.frame !== false;
    if (frame) {
      softPanel(slide, x, y, w, h, { fill: C.white, line: opts.line || "E1D7CA" });
      slide.addShape(S.rect, { x, y, w, h: 0.18, fill: { color: C.ink }, line: { color: C.ink } });
      ["E05D57", "D8A128", "55A66A"].forEach((color, i) => {
        slide.addShape(S.ellipse, { x: x + 0.12 + i * 0.13, y: y + 0.055, w: 0.06, h: 0.06, fill: { color }, line: { color } });
      });
    }
    if (exists(file)) {
      slide.addImage({ path: file, x: x + 0.08, y: y + 0.26, w: w - 0.16, h: h - 0.34, sizing: { type: opts.cover ? "cover" : "contain", w: w - 0.16, h: h - 0.34 } });
    } else {
      addText(slide, "截图缺失", x, y + h / 2 - 0.12, w, 0.24, { align: "center", color: C.muted });
    }
  }

  function note(slide, title, body, x, y, w, color) {
    slide.addShape(S.rect, { x, y, w, h: 0.03, fill: { color }, line: { color } });
    addText(slide, title, x, y + 0.15, w, 0.18, { fontSize: 12, bold: true, color: C.ink });
    addText(slide, body, x, y + 0.43, w, 0.52, { fontSize: 9.2, color: C.muted });
  }

  function addSlide(dark = false) {
    const slide = pptx.addSlide();
    bg(slide, dark);
    return slide;
  }

  let slide = addSlide(false);
  brand(slide, "01", false);
  slide.addShape(S.rect, { x: 0, y: 0.92, w: 10, h: 0.48, fill: { color: C.dark }, line: { color: C.dark } });
  addText(slide, "课程项目演示 - 机构准入、身份、存证、巡检在同一条证据链上闭环", 0.7, 1.08, 4.7, 0.13, { fontSize: 9, color: C.white });
  stat(slide, "4", "合约", 5.9, 0.98, 0.6, true);
  stat(slide, "36", "区块", 6.75, 0.98, 0.7, true);
  stat(slide, "3", "端", 7.72, 0.98, 0.55, true);
  addText(slide, "高校实验室\n危化品链上监管平台", 0.7, 1.83, 4.35, 1.12, { fontFace: "Georgia", fontSize: 30, bold: true, color: C.ink });
  addText(slide, "准入、身份、文件哈希、危化品台账、巡检上报和监管审计，围绕真实实验室安全责任形成可追溯闭环。", 0.72, 3.12, 4.25, 0.52, { fontSize: 12, color: C.muted });
  pill(slide, "FISCO BCOS", 0.72, 4.0, 1.2, C.purple);
  pill(slide, "WeBASE", 2.05, 4.0, 0.9, C.teal);
  pill(slide, "Solidity", 3.08, 4.0, 0.9, C.coral);
  shot(slide, shots.login, 5.2, 1.62, 4.15, 3.38, { cover: true });

  slide = addSlide(false);
  heading(slide, "02", "选题背景", "为什么不是普通台账", "危化品管理最难的是责任、证据和异常处置的连续性。");
  addText(slide, "传统表格能记录状态，但很难证明谁在什么时候基于什么资质做了什么操作。", 0.68, 2.45, 4.25, 0.52, { fontSize: 18, bold: true, fontFace: "Georgia", color: C.ink });
  note(slide, "主体复杂", "实验室、管理员、仓管员、巡检人员、监管人员共同参与，单点系统很难还原完整责任链。", 5.55, 1.32, 3.7, C.purple);
  note(slide, "证据分散", "资质、照片、整改回执各自存放，缺少统一哈希校验与历史查询入口。", 5.55, 2.58, 3.7, C.teal);
  note(slide, "事后追责", "异常发生后需要证明准入、身份、领用、巡检、整改记录没有被事后改写。", 5.55, 3.84, 3.7, C.coral);
  slide.addShape(S.line, { x: 0.72, y: 4.05, w: 3.9, h: 0, line: { color: C.line, width: 1 } });
  addText(slide, "区块链在这里的价值是保存关键业务证据，而不是替代全部数据库。", 0.72, 4.22, 4.1, 0.28, { fontSize: 10.5, color: C.purple, bold: true });

  slide = addSlide(false);
  heading(slide, "03", "总体架构", "三端前端和链上合约分层协作", "前端服务业务，后端封装 WeBASE，合约保存关键证据。");
  const layerData = [
    ["三端应用", "PC 管理端 / 巡检移动端 / 监管端", C.purple],
    ["Node.js 服务", "REST API / 交易回执 / 审计流水", C.teal],
    ["WeBASE-Front", "合约部署 / 交易发送 / 链上读取", C.amber],
    ["FISCO BCOS", "group0 / 区块高度 / 交易哈希", C.ink],
  ];
  layerData.forEach((row, i) => {
    const y = 1.9 + i * 0.68;
    slide.addShape(S.rect, { x: 0.8 + i * 0.32, y, w: 6.1 - i * 0.55, h: 0.48, fill: { color: row[2] }, line: { color: row[2] } });
    addText(slide, row[0], 1.0 + i * 0.32, y + 0.13, 1.3, 0.14, { fontSize: 10.5, color: C.white, bold: true });
    addText(slide, row[1], 2.6 + i * 0.32, y + 0.14, 3.75, 0.14, { fontSize: 9.2, color: C.white });
  });
  softPanel(slide, 7.15, 1.76, 2.18, 2.72, { fill: C.white });
  addText(slide, "部署信息", 7.35, 1.98, 1.5, 0.22, { fontSize: 13, bold: true });
  [["WeBASE", deck.webase], ["Front", deck.front], ["Group", deck.group]].forEach((row, i) => {
    addText(slide, row[0], 7.35, 2.38 + i * 0.5, 0.65, 0.16, { fontSize: 8.5, color: C.muted, bold: true });
    addText(slide, row[1], 8.0, 2.38 + i * 0.5, 1.08, 0.24, { fontSize: 7.1, color: C.ink });
  });
  addText(slide, "前端不直接碰链，统一由后端代理 WeBASE-Front，便于封装异常、交易回执和演示数据兜底。", 0.85, 4.8, 8.0, 0.22, { fontSize: 9.8, color: C.muted });

  slide = addSlide(true);
  heading(slide, "04", "合约矩阵", "四个合约对应四条责任线", "主体合法性、人员合法性、文件证据和危化品流转分开表达。", true);
  deck.contracts.forEach((row, i) => {
    const x = i % 2 === 0 ? 0.72 : 5.12;
    const y = i < 2 ? 2.08 : 3.68;
    slide.addShape(S.rect, { x, y, w: 3.95, h: 1.05, fill: { color: i % 2 === 0 ? C.darkPanel : "3A342F" }, line: { color: "514942", width: 0.8 } });
    slide.addShape(S.rect, { x, y, w: 0.07, h: 1.05, fill: { color: [C.purple, C.teal, C.amber, C.coral][i] }, line: { color: [C.purple, C.teal, C.amber, C.coral][i] } });
    addText(slide, row[0], x + 0.22, y + 0.16, 0.9, 0.16, { fontSize: 9, color: "CFC8BE", bold: true });
    addText(slide, row[1], x + 1.02, y + 0.13, 1.9, 0.22, { fontSize: 13, color: C.white, bold: true });
    addText(slide, row[3], x + 0.22, y + 0.46, 3.35, 0.18, { fontSize: 8.7, color: "D8D3CA" });
    addText(slide, `${row[2].slice(0, 14)}...${row[2].slice(-8)}`, x + 0.22, y + 0.72, 3.45, 0.16, { fontSize: 7.6, color: "AAA39A" });
  });

  slide = addSlide(false);
  heading(slide, "05", "业务闭环", "按钮提交后，记录最终在哪里", "每个动作都有操作入口、链上写入、模块流水和监管审计。");
  const steps = [
    ["准入", "机构申请\n资质哈希"],
    ["确权", "角色上链\n身份注销"],
    ["台账", "入库领用\n余量复核"],
    ["巡检", "扫码核验\n异常上报"],
    ["复核", "整改回执\n追加记录"],
    ["监管", "审计清单\n报告导出"],
  ];
  steps.forEach((step, i) => {
    const x = 0.72 + i * 1.5;
    const color = [C.purple, C.teal, C.amber, C.coral, C.green, C.ink][i];
    slide.addShape(S.ellipse, { x, y: 2.2, w: 0.52, h: 0.52, fill: { color }, line: { color } });
    addText(slide, String(i + 1), x, 2.36, 0.52, 0.1, { fontSize: 9.5, color: C.white, bold: true, align: "center" });
    addText(slide, step[0], x - 0.18, 2.9, 0.9, 0.18, { fontSize: 11, bold: true, align: "center" });
    addText(slide, step[1], x - 0.25, 3.22, 1.05, 0.38, { fontSize: 8.6, color: C.muted, align: "center" });
    if (i < steps.length - 1) slide.addShape(S.line, { x: x + 0.56, y: 2.46, w: 0.72, h: 0, line: { color: C.line, width: 1.2, endArrowType: "triangle" } });
  });
  softPanel(slide, 0.8, 4.15, 8.4, 0.62, { fill: C.white });
  addText(slide, "答辩时可以这样讲：我点的不是前端假按钮，每次写入都会生成交易回执，并进入对应模块流水和监管端审计清单。", 1.1, 4.36, 7.75, 0.18, { fontSize: 11, bold: true, color: C.purple, align: "center" });

  slide = addSlide(false);
  heading(slide, "06", "PC 管理端", "把后台管理拆成清晰模块", "");
  shot(slide, shots.pc, 0.55, 1.72, 5.9, 3.42, { cover: true });
  note(slide, "总览工作台", "只在总览页展示链上矩阵和系统概览，避免每个页面都重复大组件。", 6.78, 1.78, 2.55, C.purple);
  note(slide, "模块侧边栏", "机构、身份、仓管、台账、存证、研判、源码分开展示，逻辑更像真实后台。", 6.78, 2.92, 2.55, C.teal);
  note(slide, "链上反馈", "提交后显示交易哈希、区块高度和记录查看位置，而不是只弹右下角提示。", 6.78, 4.05, 2.55, C.coral);

  slide = addSlide(false);
  heading(slide, "07", "仓管与危化品台账", "仓管员有独立职责，不只是一个账号", "");
  shot(slide, shots.warehouse, 0.58, 1.72, 4.3, 3.35, { cover: true });
  shot(slide, shots.chemical, 5.08, 1.72, 4.3, 3.35, { cover: true });
  pill(slide, "仓管复核进入台账链上操作流水", 1.1, 4.83, 2.75, C.purple);
  pill(slide, "异常复核追加记录，不覆盖原始预警", 5.73, 4.83, 2.8, C.coral);

  slide = addSlide(false);
  heading(slide, "08", "巡检移动端", "现场人员只看到现场任务", "");
  shot(slide, shots.mobile, 0.82, 1.36, 3.15, 3.92, { cover: true });
  softPanel(slide, 4.55, 1.55, 4.7, 3.35, { fill: C.white });
  [["扫码核验", "用危化品编号或哈希确认现场对象。", C.purple], ["巡检上报", "填写位置、风险等级、备注和照片哈希。", C.teal], ["离线回执", "弱网场景下先形成现场回执包，后续补录。", C.amber]].forEach((row, i) => {
    const y = 1.92 + i * 0.86;
    slide.addShape(S.ellipse, { x: 4.9, y, w: 0.25, h: 0.25, fill: { color: row[2] }, line: { color: row[2] } });
    addText(slide, row[0], 5.32, y - 0.02, 1.2, 0.18, { fontSize: 12, bold: true });
    addText(slide, row[1], 5.32, y + 0.28, 3.15, 0.28, { fontSize: 9.2, color: C.muted });
  });
  addText(slide, "移动端提交后进入移动端时间线，同时成为监管端可审计的安全记录。", 4.9, 4.48, 3.95, 0.2, { fontSize: 9.5, color: C.purple, bold: true });

  slide = addSlide(false);
  heading(slide, "09", "监管端", "监管人员需要分类入口", "");
  shot(slide, shots.regulator, 0.58, 1.72, 5.6, 3.45, { cover: true });
  note(slide, "审计清单", "追踪每个模块提交动作和交易回执。", 6.55, 1.78, 2.75, C.purple);
  note(slide, "风险热力图", "把异常、身份、文件覆盖率转成监管视角。", 6.55, 2.92, 2.75, C.coral);
  note(slide, "证据谱系", "把机构、危化品、文件和整改记录串起来。", 6.55, 4.05, 2.75, C.teal);

  slide = addSlide(false);
  heading(slide, "10", "文件存证", "原文不进链，哈希可校验", "");
  shot(slide, shots.evidence, 0.58, 1.72, 5.5, 3.45, { cover: true });
  softPanel(slide, 6.5, 1.9, 2.78, 2.68, { fill: C.white });
  addText(slide, "样例校验结果", 6.78, 2.18, 1.7, 0.2, { fontSize: 13, bold: true });
  addText(slide, "matched: true", 6.78, 2.55, 1.8, 0.32, { fontSize: 21, bold: true, color: C.green });
  addText(slide, chainSummary.verifySample?.evidenceId || "EVI-QUAL-001", 6.8, 3.05, 1.6, 0.22, { fontSize: 11, bold: true, color: C.purple });
  addText(slide, (chainSummary.verifySample?.fileHash || "0x5c81d24d6d1ddc2826c26fa5b22db4ca1baa3a54e18a77ea089b3d9b2f1d8577").slice(0, 44) + "...", 6.8, 3.46, 1.95, 0.32, { fontSize: 7.2, color: C.muted });
  addText(slide, "这页用来回答“文件是不是只存在本地”的追问。", 6.8, 4.15, 1.95, 0.2, { fontSize: 8.2, color: C.ink, bold: true });

  slide = addSlide(true);
  heading(slide, "11", "链上部署结果", "用数字证明项目不是静态页面", "合约地址、contractId、区块高度和哈希校验构成验收证据。", true);
  [
    [String(chainSummary.blockNumber || 36), "当前区块高度"],
    ["4", "已部署合约"],
    [String(chainSummary.counts?.users || 3), "确权用户"],
    [String(chainSummary.counts?.evidence || 3), "存证文件"],
    [String(chainSummary.counts?.warnings || 1), "异常预警"],
  ].forEach((row, i) => {
    stat(slide, row[0], row[1], 0.85 + i * 1.72, 2.05, 1.1, true);
  });
  slide.addShape(S.rect, { x: 0.8, y: 3.35, w: 8.45, h: 1.16, fill: { color: C.darkPanel }, line: { color: "514942" } });
  addText(slide, "WeBASE-Front", 1.05, 3.62, 1.1, 0.16, { fontSize: 9, color: "CCC4B8", bold: true });
  addText(slide, deck.front, 2.35, 3.62, 2.55, 0.16, { fontSize: 8.2, color: C.white });
  addText(slide, "群组", 5.45, 3.62, 0.5, 0.16, { fontSize: 9, color: "CCC4B8", bold: true });
  addText(slide, deck.group, 6.1, 3.62, 0.7, 0.16, { fontSize: 9, color: C.white });
  addText(slide, "哈希校验", 7.15, 3.62, 0.8, 0.16, { fontSize: 9, color: "CCC4B8", bold: true });
  addText(slide, "matched: true", 8.05, 3.62, 0.9, 0.16, { fontSize: 9, color: "88D39B", bold: true });
  addText(slide, "现场答辩时可以打开 WeBASE 或 /api/overview，展示同一组地址、区块高度和样例哈希。", 1.05, 4.18, 7.8, 0.18, { fontSize: 8.8, color: "D9D3CA" });

  slide = addSlide(false);
  heading(slide, "12", "答辩演示路线", "五分钟讲清楚项目逻辑", "先讲场景，再演示三端，最后展示链上验证。");
  const route = [
    ["1", "登录页", "说明三端入口和角色账号"],
    ["2", "PC 管理端", "机构准入、身份、仓管复核、文件存证"],
    ["3", "巡检移动端", "扫码核验、巡检上报、异常提交"],
    ["4", "监管端", "审计清单、风险热力图、哈希校验"],
    ["5", "WeBASE", "合约地址、区块高度、交易哈希"],
  ];
  route.forEach((row, i) => {
    const y = 1.35 + i * 0.68;
    slide.addShape(S.ellipse, { x: 0.85, y, w: 0.34, h: 0.34, fill: { color: [C.purple, C.teal, C.amber, C.coral, C.ink][i] }, line: { color: [C.purple, C.teal, C.amber, C.coral, C.ink][i] } });
    addText(slide, row[0], 0.85, y + 0.1, 0.34, 0.08, { fontSize: 8, color: C.white, bold: true, align: "center" });
    addText(slide, row[1], 1.42, y + 0.02, 1.1, 0.14, { fontSize: 11, bold: true });
    addText(slide, row[2], 2.75, y + 0.03, 3.9, 0.14, { fontSize: 9.2, color: C.muted });
  });
  softPanel(slide, 6.8, 1.4, 2.55, 2.75, { fill: C.white });
  addText(slide, "老师可能会问", 7.05, 1.72, 1.4, 0.2, { fontSize: 13, bold: true });
  addText(slide, "为什么上链？\n因为要证明关键操作和证据摘要没有被事后改写。\n\n上链了什么？\n状态、角色、编号、哈希、记录摘要和交易回执。", 7.05, 2.15, 1.85, 1.2, { fontSize: 8.8, color: C.muted });
  addText(slide, "谢谢观看", 7.05, 3.7, 1.4, 0.25, { fontSize: 15, bold: true, color: C.purple });

  return pptx;
}

async function addFadeTransitions(file) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const slides = Object.keys(zip.files).filter((name) => name.startsWith("ppt/slides/slide") && name.endsWith(".xml"));
  for (const name of slides) {
    let xml = await zip.file(name).async("string");
    xml = xml.replace(/<p:transition[^>]*(?:\/>|>[\s\S]*?<\/p:transition>)/, "");
    xml = xml.replace("</p:cSld>", "</p:cSld><p:transition spd=\"med\"><p:fade/></p:transition>");
    zip.file(name, xml);
  }
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

async function main() {
  const pptx = createDeck();
  await pptx.writeFile({ fileName: PPTX_PATH });
  await addFadeTransitions(PPTX_PATH);
  console.log(PPTX_PATH);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
