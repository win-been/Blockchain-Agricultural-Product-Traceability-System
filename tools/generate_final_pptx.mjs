import fs from "node:fs/promises";
import path from "node:path";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { Presentation, PresentationFile } from "file:///C:/Users/winter/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs";

const ROOT = "D:/Codex/product";
const OUT = `${ROOT}/outputs`;
const FINAL_PPTX = `${OUT}/高校实验室危化品领用与安全巡检存证系统答辩PPT.pptx`;
const PREVIEW_OUT = `${OUT}/rendered/final-ppt`;
const MONTAGE_OUT = `${OUT}/rendered/final-ppt-montage.webp`;
const PYTHON = "C:/Users/winter/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/python.exe";
const TRANSITION_SCRIPT = `${ROOT}/tools/add_ppt_transitions.py`;
const execFileAsync = promisify(execFile);

const WORKSPACE = path.join("C:/Users/winter/AppData/Local/Temp", "codex-presentations", "manual-lab-final-rewrite");
const TMP = path.join(WORKSPACE, "tmp");
const PREVIEW = path.join(TMP, "preview");
const LAYOUT = path.join(TMP, "layout");
const QA = path.join(TMP, "qa");

await fs.rm(WORKSPACE, { recursive: true, force: true });
await fs.rm(PREVIEW_OUT, { recursive: true, force: true });
await fs.mkdir(PREVIEW, { recursive: true });
await fs.mkdir(LAYOUT, { recursive: true });
await fs.mkdir(QA, { recursive: true });
await fs.mkdir(PREVIEW_OUT, { recursive: true });

await fs.writeFile(
  path.join(TMP, "source-notes.txt"),
  [
    "Source: D:/Codex/product/README.md, final project description and contract addresses.",
    "Source: D:/Codex/product/outputs/项目最终验收说明.md, final verification notes.",
    "Source: D:/Codex/product/outputs/final2-login.png, login screenshot.",
    "Source: D:/Codex/product/outputs/enhanced-final-pc.png, enhanced PC management screenshot.",
    "Source: D:/Codex/product/outputs/enhanced-final-mobile.png, enhanced mobile inspection screenshot.",
    "Source: D:/Codex/product/outputs/enhanced-final-regulator.png, enhanced regulator screenshot.",
    "Source: D:/Codex/product/outputs/chain-check-summary.json, on-chain verification result.",
    "Source: D:/Codex/product/contracts/*.sol, four smart contracts."
  ].join("\n"),
  "utf8"
);

await fs.writeFile(
  path.join(TMP, "slide-plan.txt"),
  [
    "Mode: create",
    "Audience: blockchain course design defense.",
    "Style: dark laboratory command center, slate/teal dominant with amber accent.",
    "Slides: 12 pages covering topic, architecture, contracts, advanced UI, deployment and QA.",
    "All screenshots and claims are sourced from the current project outputs."
  ].join("\n"),
  "utf8"
);

function arrayBufferFromBuffer(buffer) {
  return buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
}

async function readPng(file) {
  return arrayBufferFromBuffer(await fs.readFile(file));
}

const screenshots = {
  login: await readPng(`${OUT}/final2-login.png`),
  pc: await readPng(`${OUT}/enhanced-final-pc.png`),
  mobile: await readPng(`${OUT}/enhanced-final-mobile.png`),
  regulator: await readPng(`${OUT}/enhanced-final-regulator.png`)
};

const presentation = Presentation.create({ slideSize: { width: 1280, height: 720 } });

const C = {
  bg: "slate-950",
  bg2: "slate-900",
  ink: "slate-950",
  muted: "slate-500",
  teal: "teal-600",
  tealDark: "teal-800",
  tealLight: "teal-50",
  amber: "amber-400",
  red: "red-500",
  blue: "blue-600",
  line: "slate-200"
};

const page = { left: 64, top: 52, width: 1152, height: 616 };

function addShape(slide, geometry, position, fill = "white", lineFill = "slate-200", radius = "rounded-xl") {
  const config = {
    geometry,
    position,
    fill,
    line: { style: "solid", fill: lineFill, width: lineFill === "none" ? 0 : 1 }
  };
  if (["rect", "textbox", "roundRect"].includes(geometry)) {
    config.borderRadius = radius;
  }
  return slide.shapes.add(config);
}

function addText(slide, text, position, options = {}) {
  const box = slide.shapes.add({
    geometry: "textbox",
    position,
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 }
  });
  box.text = text;
  box.text.style = {
    fontSize: options.size ?? 24,
    bold: options.bold ?? false,
    color: options.color ?? C.ink,
    typeface: options.typeface ?? "Microsoft YaHei",
    alignment: options.alignment ?? "left"
  };
  return box;
}

function addTitle(slide, title, subtitle = "") {
  addText(slide, title, { left: page.left, top: 46, width: 820, height: 56 }, { size: 34, bold: true });
  if (subtitle) {
    addText(slide, subtitle, { left: page.left, top: 94, width: 960, height: 30 }, { size: 15, color: C.muted });
  }
}

function addFooter(slide, index) {
  addText(slide, "高校实验室危化品链上监管平台 | FISCO BCOS + WeBASE", { left: 64, top: 674, width: 760, height: 24 }, { size: 11, color: "slate-400" });
  addText(slide, String(index).padStart(2, "0"), { left: 1162, top: 670, width: 54, height: 26 }, { size: 14, bold: true, color: C.teal, alignment: "right" });
}

function addPill(slide, text, left, top, width, fill = C.tealLight, color = C.tealDark) {
  const pill = addShape(slide, "roundRect", { left, top, width, height: 30 }, fill, "teal-200", "rounded-full");
  pill.text = text;
  pill.text.style = { fontSize: 12, bold: true, color, typeface: "Microsoft YaHei", alignment: "center" };
  return pill;
}

function addBullets(slide, items, left, top, width, size = 20, gap = 45, color = C.ink) {
  items.forEach((item, i) => {
    addShape(slide, "ellipse", { left, top: top + i * gap + 8, width: 10, height: 10 }, C.teal, "none");
    addText(slide, item, { left: left + 24, top: top + i * gap, width, height: gap - 4 }, { size, color });
  });
}

function addMetric(slide, label, value, left, top, width, accent = C.teal) {
  const card = addShape(slide, "roundRect", { left, top, width, height: 112 }, "white", "slate-200", "rounded-xl");
  card.shadow = "shadow-sm";
  addText(slide, label, { left: left + 18, top: top + 18, width: width - 36, height: 24 }, { size: 13, color: C.muted });
  addText(slide, value, { left: left + 18, top: top + 46, width: width - 36, height: 44 }, { size: 34, bold: true });
  addShape(slide, "rect", { left: left + 18, top: top + 96, width: width - 36, height: 4 }, accent, "none", 2);
}

function addCard(slide, title, body, left, top, width, height, accent = C.teal) {
  const card = addShape(slide, "roundRect", { left, top, width, height }, "white", "slate-200", "rounded-xl");
  card.shadow = "shadow-sm";
  addShape(slide, "rect", { left, top, width: 5, height }, accent, "none", 0);
  addText(slide, title, { left: left + 18, top: top + 16, width: width - 36, height: 44 }, { size: 18, bold: true });
  addText(slide, body, { left: left + 18, top: top + 62, width: width - 36, height: height - 72 }, { size: 13, color: C.muted });
  return card;
}

function addScreenshot(slide, key, left, top, width, height, alt, fit = "cover") {
  slide.images.add({
    blob: screenshots[key],
    contentType: "image/png",
    alt,
    fit,
    geometry: "roundRect",
    borderRadius: "rounded-xl",
    position: { left, top, width, height }
  });
}

function coverSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = C.bg;
  addScreenshot(slide, "login", 744, 86, 420, 286, "系统登录页截图");
  addPill(slide, "FISCO BCOS + WeBASE", 76, 82, 180, "teal-900", "teal-100");
  addText(slide, "高校实验室危化品\n链上监管平台", { left: 76, top: 148, width: 600, height: 150 }, { size: 52, bold: true, color: "white" });
  addText(slide, "机构准入 · 用户身份 · 文件存证 · 危化品台账 · 智能研判 · 监管审计", { left: 80, top: 330, width: 840, height: 40 }, { size: 20, color: "slate-300" });
  addMetric(slide, "合约数量", "4", 80, 448, 180, C.teal);
  addMetric(slide, "区块高度", "24", 284, 448, 180, C.amber);
  addMetric(slide, "异常记录", "1", 488, 448, 180, C.red);
  addFooter(slide, 1);
}

function problemSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "1. 选题背景与问题定义", "从危化品安全管理切入，避免常见溯源题目重复");
  addBullets(slide, [
    "高校实验室危化品涉及入驻资质、人员角色、领用归还、巡检整改等多主体协同。",
    "传统台账依赖单方数据库或人工记录，异常补录、文件真伪和责任追溯难以核验。",
    "联盟链适合保存关键证据：交易哈希、区块高度、文件哈希、角色确权和异常闭环。",
    "项目目标是做一个可演示、可查询、可部署、可验收的课程设计系统。"
  ], 96, 170, 860, 22, 66);
  addShape(slide, "roundRect", { left: 956, top: 154, width: 216, height: 304 }, C.bg2, "slate-700", "rounded-2xl");
  addText(slide, "选题差异化", { left: 984, top: 190, width: 160, height: 34 }, { size: 24, bold: true, color: "white", alignment: "center" });
  addText(slide, "不是普通商品溯源，\n而是“准入 + 权限 + 文件 + 巡检”的监管闭环。", { left: 988, top: 248, width: 154, height: 142 }, { size: 18, color: "slate-200", alignment: "center" });
  addFooter(slide, 2);
}

function architectureSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "2. 总体架构", "前端三端入口 + Node.js 后端聚合 + WeBASE-Front + FISCO BCOS");
  const xs = [88, 358, 628, 898];
  const names = ["前端层", "服务层", "链交互层", "区块链层"];
  const bodies = ["登录页\nPC 管理端\n巡检移动端\n监管端", "Node.js 后端\n/api/overview\n合约调用封装\n源码查看", "WeBASE-Front\n编译部署\nsendTransaction\ncall 查询", "FISCO BCOS\ngroup0\n四个合约\n交易回执"];
  xs.forEach((x, i) => {
    addCard(slide, names[i], bodies[i], x, 190, 210, 270, i === 3 ? C.amber : C.teal);
    if (i < 3) addText(slide, "→", { left: x + 220, top: 292, width: 70, height: 40 }, { size: 38, bold: true, color: C.teal });
  });
  addPill(slide, "数据从链上聚合到三端页面", 438, 510, 360, "teal-50", "teal-800");
  addFooter(slide, 3);
}

function contractsSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "3. 四合约设计", "将准入、身份、文件和危化品业务拆开，便于说明和演示");
  addCard(slide, "InstitutionAccess\n机构准入合约", "企业入驻\n资质哈希上链\n权限开通 / 注销", 70, 162, 260, 210, C.teal);
  addCard(slide, "UserIdentity\n用户身份合约", "管理员、仓管员、巡检人员、监管人员身份确权\n角色上链", 362, 162, 260, 210, C.blue);
  addCard(slide, "EvidenceArchive\n文件存证合约", "通用哈希上传\n哈希校验\n历史查询", 654, 162, 260, 210, C.amber);
  addCard(slide, "LabSafetyLedger\n危化品台账合约", "危化品登记\n领用、归还、巡检、整改记录\n异常 warning=true", 946, 162, 260, 210, C.red);
  addText(slide, "四个合约均已部署到 group0，并写入种子数据。前端“合约运行矩阵”可展示合约名、地址和 contractId。", { left: 104, top: 446, width: 1040, height: 60 }, { size: 24, bold: true, alignment: "center" });
  addFooter(slide, 4);
}

function flowSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "4. 业务闭环流程", "从准入到异常整改，每一步都能留下链上证据");
  const steps = ["机构入驻", "资质上链", "角色确权", "危化品登记", "巡检/整改", "监管审计"];
  steps.forEach((step, i) => {
    const left = 72 + i * 194;
    addShape(slide, "ellipse", { left, top: 220, width: 86, height: 86 }, i === 4 ? "red-50" : "teal-50", i === 4 ? "red-300" : "teal-300");
    addText(slide, String(i + 1), { left, top: 241, width: 86, height: 42 }, { size: 34, bold: true, color: i === 4 ? C.red : C.teal, alignment: "center" });
    addText(slide, step, { left: left - 28, top: 326, width: 142, height: 34 }, { size: 18, bold: true, alignment: "center" });
    if (i < steps.length - 1) addText(slide, "→", { left: left + 96, top: 242, width: 70, height: 38 }, { size: 34, bold: true, color: "slate-400" });
  });
  addBullets(slide, ["文件只上链哈希，保留隐私与存储效率。", "异常记录进入监管端审计清单，方便答辩现场演示。", "交易回执展示区块高度、交易哈希和 Gas 信息。"], 160, 446, 880, 20, 48);
  addFooter(slide, 5);
}

function pcSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "5. PC 管理端", "管理员完成准入、身份、台账、存证、审批和风险研判");
  addScreenshot(slide, "pc", 52, 144, 738, 486, "增强版 PC 管理端截图");
  addCard(slide, "核心能力", "机构准入 / 资质上链 / 权限变更\n用户身份确权 / 角色上链\n文件哈希存证 / 合约源码查看\n证据链流图 / 风险雷达 / 审批中心 / 应急预案", 826, 154, 350, 300, C.teal);
  addMetric(slide, "风险指数", "56", 826, 486, 148, C.amber);
  addMetric(slide, "待办审批", "2", 1010, 486, 148, C.red);
  addFooter(slide, 6);
}

function mobileSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "6. 巡检移动端", "面向现场巡检人员，突出扫码核验、清单进度和快速提交");
  addScreenshot(slide, "mobile", 82, 145, 468, 484, "巡检移动端截图");
  addBullets(slide, ["扫码核验票据模拟危化品标签读取，便于演示现场确认流程。", "巡检清单显示 3/5 进度，覆盖标签、柜体、通风、温湿度和双人复核。", "支持安全巡检、归还核验、异常整改等动作。", "右侧时间线按链上记录展示领用、巡检和整改过程。"], 626, 176, 520, 21, 66);
  addMetric(slide, "清单进度", "3/5", 626, 512, 180, C.teal);
  addMetric(slide, "扫码对象", "CHEM", 846, 512, 180, C.amber);
  addFooter(slide, 7);
}

function regulatorSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "7. 监管端", "监管人员查看统计、热力图、证据谱系和审计清单");
  addScreenshot(slide, "regulator", 58, 144, 704, 482, "增强版监管端截图");
  addCard(slide, "监管视角", "准入机构：1\n确权人员：3\n存证文件：3\n异常闭环：1\n风险指数：56", 800, 154, 342, 210, C.amber);
  addCard(slide, "链上研判", "风险热力图定位高风险环节；证据谱系串联准入、身份、文件存证和巡检记录；监管报告可一键导出。", 800, 392, 342, 158, C.teal);
  addFooter(slide, 8);
}

function deploymentSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "8. WeBASE 部署结果", "真实连接老师提供的 WeBASE 地址并完成合约部署");
  addMetric(slide, "WeBASE-Front", "v3.1.1", 80, 164, 252, C.teal);
  addMetric(slide, "群组", "group0", 370, 164, 252, C.blue);
  addMetric(slide, "区块高度", "24", 660, 164, 252, C.amber);
  addMetric(slide, "合约数", "4", 950, 164, 252, C.teal);
  addCard(slide, "部署地址", "InstitutionAccess: 0x2b5d...e71b\nUserIdentity: 0xc860...617f\nEvidenceArchive: 0xafcd...e774\nLabSafetyLedger: 0x31ed...ad01", 116, 366, 1048, 142, C.teal);
  addText(slide, "地址和 contractId 已写入 data/ 部署文件，前后端启动时自动读取。", { left: 140, top: 546, width: 990, height: 40 }, { size: 22, alignment: "center" });
  addFooter(slide, 9);
}

function testingSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "9. 测试与验收", "交付前完成接口、浏览器、资源和页面检查");
  addBullets(slide, [
    "node backend/server.js --check：通过，health errors 为空。",
    "/api/overview：返回 4 个合约、1 个机构、3 个用户、3 条存证、1 条危化品、1 条异常。",
    "链上核验：EvidenceArchive.verifyHash 对资质文件哈希返回 matched=true，对应 EVI-QUAL-001。",
    "真实浏览器登录检查：PC 管理端、巡检移动端、监管端可正常切换。",
    "增强功能检查：审批按钮、应急处置单、移动端清单、监管热力图和证据谱系均通过。",
    "UI 检查：控制台无错误，无横向溢出，增强版最终截图已保存。"
  ], 110, 142, 980, 19, 48);
  addShape(slide, "roundRect", { left: 820, top: 510, width: 260, height: 72 }, "teal-50", "teal-200", "rounded-xl");
  addText(slide, "当前服务：localhost:8787", { left: 842, top: 532, width: 216, height: 28 }, { size: 18, bold: true, color: C.teal, alignment: "center" });
  addFooter(slide, 10);
}

function highlightsSlide() {
  const slide = presentation.slides.add();
  slide.background.fill = "slate-50";
  addTitle(slide, "10. 项目亮点", "比单页面/单合约 Demo 更接近完整课程项目");
  addCard(slide, "选题差异化", "高校实验室危化品安全，避开常见农产品/药品溯源题。", 82, 170, 330, 170, C.teal);
  addCard(slide, "合约拆分清楚", "准入、身份、存证、台账四个合约边界清晰，答辩时好解释。", 474, 170, 330, 170, C.blue);
  addCard(slide, "三端体验完整", "PC 管理、移动巡检、监管端各自有不同业务视角，并加入动画与贴图。", 866, 170, 330, 170, C.amber);
  addCard(slide, "智能研判增强", "风险指数、证据链流图、审批中心、巡检清单、监管热力图和报告导出，让功能不只停留在表单。", 82, 398, 526, 138, C.teal);
  addCard(slide, "可验收数据", "真实 WeBASE 地址、链上地址、交易回执、截图和验收说明均已留存。", 668, 398, 526, 138, C.blue);
  addFooter(slide, 11);
}

function summarySlide() {
  const slide = presentation.slides.add();
  slide.background.fill = C.bg;
  addPill(slide, "总结", 80, 80, 96, "teal-900", "teal-100");
  addText(slide, "完成了一个多合约、多角色、多端 UI、\n带智能研判的危化品链上监管课程项目", { left: 80, top: 150, width: 860, height: 132 }, { size: 40, bold: true, color: "white" });
  addBullets(slide, ["链上：4 个 Solidity 合约已部署到 group0。", "后端：封装 WeBASE-Front 调用并提供聚合接口。", "前端：登录页、PC 管理端、巡检移动端、监管端。", "增强：风险指数、证据谱系、审批中心、监管报告导出。", "材料：新版说明书、答辩 PPT、截图和最终验收说明。"], 106, 330, 820, 20, 43, "slate-100");
  addScreenshot(slide, "regulator", 930, 145, 250, 360, "监管端缩略截图");
  addText(slide, "Q&A", { left: 80, top: 600, width: 180, height: 60 }, { size: 44, bold: true, color: C.amber });
  addFooter(slide, 12);
}

coverSlide();
problemSlide();
architectureSlide();
contractsSlide();
flowSlide();
pcSlide();
mobileSlide();
regulatorSlide();
deploymentSlide();
testingSlide();
highlightsSlide();
summarySlide();

for (const [index, slide] of presentation.slides.items.entries()) {
  const stem = `slide-${String(index + 1).padStart(2, "0")}`;
  const png = await presentation.export({ slide, format: "png", scale: 1 });
  const pngBytes = new Uint8Array(await png.arrayBuffer());
  await fs.writeFile(path.join(PREVIEW, `${stem}.png`), pngBytes);
  await fs.writeFile(path.join(PREVIEW_OUT, `${stem}.png`), pngBytes);
  const layout = await slide.export({ format: "layout" });
  await fs.writeFile(path.join(LAYOUT, `${stem}.layout.json`), await layout.text(), "utf8");
}

const montage = await presentation.export({ format: "webp", montage: true, scale: 1 });
await fs.writeFile(path.join(PREVIEW, "deck-montage.webp"), new Uint8Array(await montage.arrayBuffer()));
await fs.writeFile(MONTAGE_OUT, new Uint8Array(await montage.arrayBuffer()));
await fs.writeFile(path.join(QA, "visual-qa.txt"), "Render complete. Review montage and individual slide PNGs before delivery.\n", "utf8");

const pptx = await PresentationFile.exportPptx(presentation);
await pptx.save(FINAL_PPTX);
await execFileAsync(PYTHON, [TRANSITION_SCRIPT, FINAL_PPTX], { windowsHide: true });

const stat = await fs.stat(FINAL_PPTX);
console.log(JSON.stringify({
  finalPptx: FINAL_PPTX,
  bytes: stat.size,
  slideCount: presentation.slides.items.length,
  workspace: WORKSPACE,
  previewDir: PREVIEW_OUT,
  montage: MONTAGE_OUT
}, null, 2));
