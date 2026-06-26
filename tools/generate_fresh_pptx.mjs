import { createRequire } from "node:module";
import fs from "node:fs";
import path from "node:path";

const require = createRequire(import.meta.url);

function loadModule(name) {
  try {
    return require(name);
  } catch (error) {
    const home = process.env.USERPROFILE || process.env.HOME;
    const runtimeNodeModules = path.join(
      home,
      ".cache",
      "codex-runtimes",
      "codex-primary-runtime",
      "dependencies",
      "node",
      "node_modules",
    );
    const pnpmNodeModules = path.join(runtimeNodeModules, ".pnpm", "node_modules");
    process.env.NODE_PATH = [process.env.NODE_PATH, runtimeNodeModules, pnpmNodeModules].filter(Boolean).join(path.delimiter);
    require("node:module").Module._initPaths();
    return require(name);
  }
}

const pptxgen = loadModule("pptxgenjs");

const ROOT = "D:/Codex/product";
const OUT = path.join(ROOT, "outputs");
const ASSETS = path.join(OUT, "fresh-assets-v2");
const PPTX_PATH = path.join(OUT, "区块链项目设计答辩PPT-15页最终优化版.pptx");

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "LabSafety Chain";
pptx.subject = "区块链项目设计答辩";
pptx.title = "高校实验室危化品链上监管平台";
pptx.company = "重庆超大城市数字化治理学院";
pptx.lang = "zh-CN";
pptx.theme = {
  headFontFace: "Microsoft YaHei",
  bodyFontFace: "Microsoft YaHei",
  lang: "zh-CN",
};
pptx.defineLayout({ name: "LAYOUT_WIDE", width: 13.333, height: 7.5 });
pptx.layout = "LAYOUT_WIDE";

const W = 13.333;
const H = 7.5;
const C = {
  ink: "0F2528",
  deep: "102A2B",
  deep2: "153C3A",
  teal: "0F766E",
  mint: "2DD4BF",
  green: "16A34A",
  lime: "A3E635",
  paper: "F7FBF8",
  paper2: "EEF7F2",
  card: "FFFFFF",
  line: "D7E5DE",
  muted: "5F706C",
  amber: "D97706",
  amber2: "F4B740",
  danger: "DC2626",
  blue: "2563EB",
};

function svgData(svg) {
  return `data:image/svg+xml;base64,${Buffer.from(svg, "utf8").toString("base64")}`;
}

function iconSvg(name, color = "FFFFFF") {
  const stroke = `#${color}`;
  const common = `fill="none" stroke="${stroke}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"`;
  const paths = {
    shield: `<path d="M12 3l7 3v5c0 5-3 8-7 10-4-2-7-5-7-10V6l7-3z"/><path d="M9 12l2 2 4-5"/>`,
    list: `<path d="M8 6h13"/><path d="M8 12h13"/><path d="M8 18h13"/><path d="M3 6h.01"/><path d="M3 12h.01"/><path d="M3 18h.01"/>`,
    warning: `<path d="M12 3l10 18H2L12 3z"/><path d="M12 9v5"/><path d="M12 17h.01"/>`,
    users: `<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>`,
    monitor: `<rect x="3" y="4" width="18" height="12" rx="2"/><path d="M8 20h8"/><path d="M12 16v4"/>`,
    server: `<rect x="3" y="4" width="18" height="6" rx="2"/><rect x="3" y="14" width="18" height="6" rx="2"/><path d="M7 7h.01"/><path d="M7 17h.01"/>`,
    link: `<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>`,
    blocks: `<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/>`,
    database: `<ellipse cx="12" cy="5" rx="8" ry="3"/><path d="M4 5v6c0 1.7 3.6 3 8 3s8-1.3 8-3V5"/><path d="M4 11v6c0 1.7 3.6 3 8 3s8-1.3 8-3v-6"/>`,
    file: `<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M9 15l2 2 4-4"/>`,
    lock: `<rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V8a4 4 0 0 1 8 0v3"/>`,
    phone: `<rect x="7" y="2" width="10" height="20" rx="2"/><path d="M12 18h.01"/>`,
    scan: `<path d="M4 7V5a1 1 0 0 1 1-1h2"/><path d="M17 4h2a1 1 0 0 1 1 1v2"/><path d="M20 17v2a1 1 0 0 1-1 1h-2"/><path d="M7 20H5a1 1 0 0 1-1-1v-2"/><path d="M7 12h10"/>`,
    search: `<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/><path d="M8 11l2 2 4-4"/>`,
    chart: `<path d="M3 3v18h18"/><path d="M7 15l3-3 3 2 5-7"/><path d="M18 7h3v3"/>`,
    code: `<path d="M16 18l6-6-6-6"/><path d="M8 6l-6 6 6 6"/><path d="M14 4l-4 16"/>`,
    check: `<circle cx="12" cy="12" r="10"/><path d="M8 12l3 3 5-6"/>`,
  };
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" ${common}>${paths[name] || paths.check}</svg>`;
}

function iconOnly(slide, name, x, y, size = 0.32, color = "FFFFFF") {
  slide.addImage({ data: svgData(iconSvg(name, color)), x, y, w: size, h: size });
}

function iconBadge(slide, name, x, y, size = 0.44, bgColor = C.teal, iconColor = "FFFFFF") {
  slide.addShape(pptx.ShapeType.ellipse, {
    x, y, w: size, h: size,
    fill: { color: bgColor },
    line: { color: bgColor, transparency: 100 },
    shadow: shadow(0.1),
  });
  const pad = size * 0.24;
  iconOnly(slide, name, x + pad, y + pad, size - pad * 2, iconColor);
}

function accentIcon(accent) {
  if (accent === C.green) return "check";
  if (accent === C.amber) return "warning";
  if (accent === C.deep) return "code";
  if (accent === C.blue) return "search";
  if (accent === C.mint) return "blocks";
  return "shield";
}

function slideMark(slide, index, dark = false) {
  const marks = {
    2: ["list", C.teal],
    3: ["shield", C.danger],
    4: ["users", C.green],
    5: ["link", C.teal],
    6: ["server", C.amber],
    7: ["blocks", C.deep],
    8: ["database", C.green],
    9: ["server", C.teal],
    10: ["lock", C.green],
    11: ["monitor", C.teal],
    12: ["code", C.amber],
    13: ["phone", C.green],
    14: ["search", C.blue],
    15: ["check", C.mint],
  };
  const item = marks[index];
  if (!item) return;
  const [name, color] = item;
  iconBadge(slide, name, 12.08, 0.36, 0.52, dark ? "FFFFFF" : color, dark ? color : "FFFFFF");
}

function asset(name) {
  return path.join(ASSETS, name);
}

function bg(slide, color = C.paper) {
  slide.background = { color };
}

function shadow(opacity = 0.13) {
  return { type: "outer", color: "000000", opacity, blur: 2.5, offset: 1.2, angle: 45 };
}

function rect(slide, x, y, w, h, fill = C.card, line = C.line, opacity = 0.1) {
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h,
    fill: { color: fill },
    line: { color: line, width: 0.8 },
    shadow: shadow(opacity),
  });
}

function title(slide, text, sub = "", dark = false) {
  slide.addText(text, {
    x: 0.62, y: 0.34, w: 9.8, h: 0.46,
    fontFace: "Microsoft YaHei",
    fontSize: 25,
    bold: true,
    color: dark ? "FFFFFF" : C.ink,
    margin: 0,
    fit: "shrink",
  });
  if (sub) {
    slide.addText(sub, {
      x: 0.64, y: 0.88, w: 10.55, h: 0.26,
      fontSize: 10.3,
      color: dark ? "CFF9EF" : C.muted,
      margin: 0,
      fit: "shrink",
    });
  }
}

function footer(slide, index, dark = false) {
  slide.addText(`区块链项目设计 · LabSafety Chain · ${String(index).padStart(2, "0")}/15`, {
    x: 0.62, y: 7.05, w: 4.4, h: 0.18,
    fontSize: 8,
    color: dark ? "A7DAD1" : C.muted,
    margin: 0,
  });
  slideMark(slide, index, dark);
}

function chip(slide, text, x, y, w, color = C.teal) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x, y, w, h: 0.3,
    rectRadius: 0.06,
    fill: { color },
    line: { color },
  });
  slide.addText(text, {
    x: x + 0.08, y: y + 0.075, w: w - 0.16, h: 0.13,
    fontSize: 8.4,
    bold: true,
    color: "FFFFFF",
    align: "center",
    margin: 0,
    fit: "shrink",
  });
}

function label(slide, text, x, y, w, color = C.teal) {
  slide.addText(text, {
    x, y, w, h: 0.26,
    fontSize: 10.4,
    bold: true,
    color,
    margin: 0,
    fit: "shrink",
  });
}

function body(slide, text, x, y, w, h, size = 12.5, color = C.ink) {
  slide.addText(text, {
    x, y, w, h,
    fontSize: size,
    color,
    margin: 0.03,
    breakLine: false,
    fit: "shrink",
    valign: "mid",
  });
}

function stat(slide, num, caption, x, y, w = 1.55, color = C.teal) {
  slide.addText(num, {
    x, y, w, h: 0.5,
    fontSize: 27,
    bold: true,
    color,
    margin: 0,
    fit: "shrink",
  });
  slide.addText(caption, {
    x, y: y + 0.55, w: w + 0.25, h: 0.23,
    fontSize: 8.8,
    color: C.muted,
    margin: 0,
    fit: "shrink",
  });
}

function shot(slide, name, x, y, w, h, mode = "cover") {
  const file = asset(name);
  rect(slide, x - 0.02, y - 0.02, w + 0.04, h + 0.04, "FFFFFF", C.line, 0.08);
  if (fs.existsSync(file)) {
    slide.addImage({ path: file, x, y, w, h, sizing: { type: mode, x, y, w, h } });
  } else {
    rect(slide, x, y, w, h, "FFF1F1", "FCA5A5", 0);
    body(slide, `截图缺失：${name}`, x + 0.18, y + 0.18, w - 0.36, 0.36, 11, C.danger);
  }
}

function phoneFrame(slide, name, x, y, w, h) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x, y, w, h,
    rectRadius: 0.16,
    fill: { color: C.deep },
    line: { color: C.deep, width: 1 },
    shadow: shadow(0.16),
  });
  const pad = 0.08;
  shot(slide, name, x + pad, y + 0.18, w - pad * 2, h - 0.34, "cover");
}

function miniCard(slide, titleText, desc, x, y, w, h, accent = C.teal) {
  rect(slide, x, y, w, h, C.card, C.line, 0.08);
  slide.addShape(pptx.ShapeType.rect, { x, y, w: 0.07, h, fill: { color: accent }, line: { color: accent } });
  iconBadge(slide, accentIcon(accent), x + w - 0.54, y + 0.18, 0.32, accent);
  label(slide, titleText, x + 0.22, y + 0.22, w - 0.82, accent);
  body(slide, desc, x + 0.22, y + 0.62, w - 0.42, h - 0.84, 11.2, C.ink);
}

function flowNode(slide, index, titleText, desc, x, y, w, h, color) {
  rect(slide, x, y, w, h, "FFFFFF", C.line, 0.08);
  slide.addShape(pptx.ShapeType.ellipse, {
    x: x + 0.18, y: y + 0.2, w: 0.38, h: 0.38,
    fill: { color },
    line: { color },
  });
  slide.addText(String(index), {
    x: x + 0.18, y: y + 0.285, w: 0.38, h: 0.12,
    fontSize: 8,
    bold: true,
    color: "FFFFFF",
    align: "center",
    margin: 0,
  });
  body(slide, titleText, x + 0.68, y + 0.18, w - 0.82, 0.28, 12.5, C.ink);
  body(slide, desc, x + 0.22, y + 0.72, w - 0.44, h - 0.92, 10.2, C.muted);
}

function addAgendaSlide() {
  const s = pptx.addSlide();
  bg(s);
  title(s, "汇报目录", "按业务问题、技术实现、三端页面和运行验证展开");
  footer(s, 2);
  const items = [
    ["01", "选题背景", "危化品管理需要可信证据链"],
    ["02", "业务需求", "机构、人员、台账、巡检、监管闭环"],
    ["03", "总体架构", "前端三端 + Node.js + WeBASE + FISCO BCOS"],
    ["04", "智能合约", "四个合约拆分职责"],
    ["05", "系统实现", "实际登录截图和运行验证"],
  ];
  items.forEach((item, i) => {
    const x = 0.85 + i * 2.48;
    miniCard(s, item[1], item[2], x, 1.65, 1.95, 3.35, [C.teal, C.green, C.amber, C.deep, C.blue][i]);
    s.addText(item[0], { x: x + 0.22, y: 4.52, w: 0.55, h: 0.35, fontSize: 20, bold: true, color: [C.teal, C.green, C.amber, C.deep, C.blue][i], margin: 0 });
  });
  chip(s, "最终交付：设计说明书 + 15页答辩PPT + 21张实际运行截图", 3.28, 5.88, 6.65, C.deep);
}

// 1 Title
{
  const s = pptx.addSlide();
  bg(s, C.deep);
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 5.5, w: W, h: 2.0, fill: { color: C.deep2 }, line: { color: C.deep2 } });
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 0.18, h: H, fill: { color: C.mint }, line: { color: C.mint } });
  s.addText("高校实验室危化品链上监管平台", {
    x: 0.75, y: 0.95, w: 6.4, h: 0.68,
    fontSize: 32,
    bold: true,
    color: "FFFFFF",
    margin: 0,
    fit: "shrink",
  });
  s.addText("基于 FISCO BCOS + WeBASE 的领用与安全巡检存证系统", {
    x: 0.78, y: 1.82, w: 6.7, h: 0.32,
    fontSize: 14.5,
    color: "CFF9EF",
    margin: 0,
    fit: "shrink",
  });
  chip(s, "4个智能合约", 0.78, 2.55, 1.25, C.teal);
  chip(s, "3端角色入口", 2.18, 2.55, 1.28, C.green);
  chip(s, "21张实际截图", 3.62, 2.55, 1.34, C.amber);
  iconBadge(s, "shield", 5.22, 2.44, 0.62, C.mint, C.deep);
  iconBadge(s, "blocks", 5.98, 2.44, 0.62, C.amber);
  iconBadge(s, "search", 6.74, 2.44, 0.62, C.green);
  shot(s, "02-login-panel.png", 7.55, 0.66, 4.9, 4.35, "cover");
  s.addText("区块链项目设计答辩 / 2026年6月", { x: 0.8, y: 6.38, w: 3.2, h: 0.24, fontSize: 10.5, color: "E9FFFA", margin: 0 });
}

addAgendaSlide();

// 3 Background
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "选题背景：危化品管理需要可信证据链", "痛点不在“能不能记录”，而在“记录能否被多方相信、复核和追责”");
  footer(s, 3);
  miniCard(s, "准入资料难复核", "机构资质、许可证、实验室授权材料分散保存，复查时缺少统一证据入口。", 0.72, 1.45, 3.55, 2.0, C.teal);
  miniCard(s, "巡检文件可替换", "巡检照片、整改回执只放本地时，监管侧无法确认文件是否被事后替换。", 4.88, 1.45, 3.55, 2.0, C.amber);
  miniCard(s, "异常闭环难追责", "仓管、巡检、监管多角色参与，异常处理需要清楚记录谁在何时提交了什么。", 9.04, 1.45, 3.55, 2.0, C.danger);
  rect(s, 0.72, 4.05, 11.87, 1.75, "EFFAF6", C.line, 0.05);
  body(s, "本系统把机构编号、用户角色、文件哈希、危化品编号、异常标记和交易回执写入联盟链；原始文件仍保存在链下。这样既避免链上存储膨胀，也能在监管复核时用哈希证明材料一致性。", 1.05, 4.42, 10.95, 0.82, 14, C.ink);
  chip(s, "链上存摘要", 1.05, 5.32, 1.25, C.teal);
  chip(s, "链下存原文", 2.5, 5.32, 1.25, C.green);
  chip(s, "监管可核验", 3.95, 5.32, 1.35, C.amber);
}

// 4 Requirements
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "业务需求：四类角色围绕危化品形成闭环", "登录后按角色锁定入口，避免管理、现场和监管工作混在同一界面");
  footer(s, 4);
  const roles = [
    ["管理员", "机构准入\n用户身份\n合约状态", C.teal],
    ["仓管员", "台账登记\n领用复核\n整改材料", C.green],
    ["巡检人员", "扫码核验\n现场清单\n异常提交", C.amber],
    ["监管人员", "审计清单\n哈希校验\n风险报告", C.blue],
  ];
  const roleIcons = ["users", "database", "scan", "search"];
  roles.forEach((role, i) => {
    const x = 0.8 + i * 3.1;
    rect(s, x, 1.38, 2.55, 3.35, "FFFFFF", C.line, 0.1);
    s.addShape(pptx.ShapeType.ellipse, { x: x + 0.88, y: 1.72, w: 0.72, h: 0.72, fill: { color: role[2] }, line: { color: role[2] } });
    iconOnly(s, roleIcons[i], x + 1.05, 1.89, 0.38, "FFFFFF");
    body(s, role[0], x + 0.44, 2.62, 1.7, 0.3, 15, C.ink);
    body(s, role[1], x + 0.56, 3.15, 1.42, 1.0, 13, C.muted);
  });
  rect(s, 0.8, 5.28, 11.75, 0.78, "F4FBF8", C.line, 0.04);
  body(s, "业务主线：机构准入 → 人员确权 → 危化品登记 → 领用/巡检 → 异常整改 → 监管复核", 1.04, 5.54, 10.85, 0.26, 14, C.ink);
}

// 5 Architecture
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "总体架构：前端三端 + Node.js 后端 + WeBASE + FISCO BCOS", "项目通过 npm start 一条命令启动，后端同时托管前端页面和 /api 接口，端口固定为 8787");
  footer(s, 5);
  const xs = [0.72, 3.85, 6.98, 10.1];
  const nodes = [
    ["前端页面", "登录页\nPC 管理端\n巡检移动端\n监管端", C.teal],
    ["Node.js 服务", "静态资源\n/api 路由\n审计日志\n超时兜底", C.green],
    ["WeBASE-Front", "合约编译\n合约部署\n交易发送\n读调用", C.amber],
    ["FISCO BCOS", "group0\n四个合约\n交易回执\n区块状态", C.deep],
  ];
  const nodeIcons = ["monitor", "server", "link", "blocks"];
  nodes.forEach((node, i) => {
    rect(s, xs[i], 1.75, 2.32, 3.25, "FFFFFF", C.line, 0.1);
    chip(s, node[0], xs[i] + 0.28, 2.12, 1.55, node[2]);
    iconBadge(s, nodeIcons[i], xs[i] + 0.9, 4.15, 0.46, node[2]);
    body(s, node[1], xs[i] + 0.34, 2.78, 1.62, 1.2, 13, C.ink);
    if (i < nodes.length - 1) {
      s.addShape(pptx.ShapeType.chevron, { x: xs[i] + 2.42, y: 3.02, w: 0.44, h: 0.54, fill: { color: C.teal }, line: { color: C.teal } });
    }
  });
  chip(s, "访问地址：http://localhost:8787", 0.88, 5.78, 2.28, C.deep);
  chip(s, "WeBASE：http://192.168.58.131:5002/WeBASE-Front", 3.42, 5.78, 3.78, C.teal);
  chip(s, "未使用 5173 / 5174", 7.45, 5.78, 1.75, C.danger);
}

// 6 Deployment
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "部署与运行：从项目目录直接启动", "迁移到另一台电脑时，复制完整项目目录并保证能访问同一套 WeBASE 虚拟机");
  footer(s, 6);
  miniCard(s, "1. 复制项目", "复制 D:\\Codex\\product 下的 backend、frontend、contracts、data、docs、package.json 和 README.md。", 0.75, 1.42, 3.75, 2.1, C.teal);
  miniCard(s, "2. 检查环境", "Node.js 版本不低于 18；新电脑网络需要能访问 192.168.58.131。", 4.78, 1.42, 3.75, 2.1, C.green);
  miniCard(s, "3. 启动项目", "在项目目录执行 npm start，浏览器打开 http://localhost:8787。", 8.81, 1.42, 3.75, 2.1, C.amber);
  rect(s, 0.75, 4.08, 11.82, 1.55, "102A2B", "102A2B", 0.08);
  body(s, "关键配置\nWEBBASE_FRONT = http://192.168.58.131:5002/WeBASE-Front\nWEBBASE_CONTRACT_PAGE = http://192.168.58.131:5002//WeBASE-Front/#/contract\nWEBASE_WEB = http://192.168.58.131:5000", 1.08, 4.35, 10.7, 0.86, 12.6, "FFFFFF");
}

// 7 Contracts
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "智能合约：按职责拆分为四个模块", "准入、身份、文件、危化品台账独立维护，再由页面和监管视图组合成业务证据链");
  footer(s, 7);
  const rows = [
    ["InstitutionAccess", "机构申请 / 资质哈希 / 权限状态", "0x2b5d...e71b", C.teal],
    ["UserIdentity", "用户注册 / 角色变更 / 账号绑定", "0xc860...617f", C.green],
    ["EvidenceArchive", "文件哈希存证 / 哈希反查 / 详情查询", "0xafcd...e774", C.amber],
    ["LabSafetyLedger", "危化品登记 / 安全记录 / 异常 warning", "0x31ed...ad01", C.deep],
  ];
  rows.forEach((r, i) => {
    const y = 1.45 + i * 1.03;
    rect(s, 0.78, y, 11.78, 0.74, i % 2 ? "F4FBF8" : "FFFFFF", C.line, 0.05);
    chip(s, r[0], 1.0, y + 0.22, 2.25, r[3]);
    body(s, r[1], 3.55, y + 0.19, 4.45, 0.28, 12.5, C.ink);
    body(s, r[2], 9.15, y + 0.19, 2.45, 0.28, 12, C.muted);
  });
  rect(s, 0.78, 5.74, 11.78, 0.52, "EFFAF6", C.line, 0.04);
  body(s, "合约页面：http://192.168.58.131:5002//WeBASE-Front/#/contract", 1.05, 5.9, 9.2, 0.2, 10.8, C.ink);
}

// 8 Data design
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "数据设计：链上存摘要，链下存原文", "文件和照片不上链，链上保存哈希、业务编号、角色账号和交易回执");
  footer(s, 8);
  rect(s, 0.78, 1.42, 5.55, 4.55, "FFFFFF", C.line, 0.1);
  rect(s, 7.0, 1.42, 5.55, 4.55, "FFFFFF", C.line, 0.1);
  label(s, "链上数据", 1.08, 1.78, 1.0, C.teal);
  body(s, "机构编号、许可证号、资质哈希\n用户编号、角色、链上账号\n文件哈希、业务类型、关联编号\n危化品编号、危险等级、状态\n安全记录摘要、warning 标记", 1.08, 2.25, 4.55, 2.45, 14, C.ink);
  label(s, "链下数据", 7.3, 1.78, 1.0, C.green);
  body(s, "资质 PDF 原文\n巡检照片和整改附件\n本地 audit-log 与 submission-log\n运行截图和课程文档\nPPT、说明书和验收材料", 7.3, 2.25, 4.55, 2.45, 14, C.ink);
  s.addShape(pptx.ShapeType.chevron, { x: 6.45, y: 3.25, w: 0.42, h: 0.52, fill: { color: C.teal }, line: { color: C.teal } });
  chip(s, "监管复核时用文件哈希反查 evidenceId", 4.55, 6.18, 3.0, C.deep);
}

// 9 Backend APIs
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "后端实现：统一封装 WeBASE 调用和页面数据聚合", "server.js 同时负责静态页面、API、合约调用、审计日志和超时兜底");
  footer(s, 9);
  const apis = [
    ["/api/health", "检查 WeBASE、群组、区块高度、合约地址"],
    ["/api/overview", "聚合链状态、机构、用户、存证、台账和审计记录"],
    ["/api/compile / deploy", "按模块编译和部署合约"],
    ["/api/evidence/verify", "监管端文件哈希校验"],
    ["/api/records", "追加领用、巡检、整改记录"],
  ];
  apis.forEach((api, i) => {
    const y = 1.38 + i * 0.75;
    rect(s, 0.78, y, 7.1, 0.54, i % 2 ? "F4FBF8" : "FFFFFF", C.line, 0.05);
    body(s, api[0], 1.0, y + 0.14, 2.18, 0.16, 11.2, C.teal);
    body(s, api[1], 3.45, y + 0.14, 4.0, 0.16, 10.8, C.ink);
  });
  rect(s, 8.35, 1.4, 3.95, 4.25, "102A2B", "102A2B", 0.08);
  label(s, "运行检查结果", 8.72, 1.8, 1.3, C.mint);
  body(s, "WeBASE-Front：v3.1.1\ngroup：group0\n区块高度：134\n合约数量：4\n端口：8787", 8.72, 2.42, 2.55, 1.7, 15, "FFFFFF");
  chip(s, "业务读链超时后显示验收样例数据", 8.72, 4.75, 2.55, C.amber);
}

// 10 Login
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "登录与角色隔离：入口先分流，页面再锁定", "实际运行截图来自 http://localhost:8787 登录页");
  footer(s, 10);
  shot(s, "01-login-home.png", 0.72, 1.25, 5.75, 3.55, "cover");
  shot(s, "02-login-panel.png", 6.95, 1.25, 5.65, 3.55, "cover");
  chip(s, "首页默认展示项目价值和三端入口", 1.0, 5.22, 2.48, C.teal);
  chip(s, "登录面板中选择 PC / 移动 / 监管", 7.2, 5.22, 2.75, C.green);
  rect(s, 0.72, 5.88, 11.88, 0.52, "EFFAF6", C.line, 0.04);
  body(s, "账号：admin、warehouse、inspector、regulator；密码统一为 123456。登录后系统只显示对应端页面。", 1.0, 6.04, 10.8, 0.2, 11.5, C.ink);
}

// 11 PC management
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "PC 管理端：准入、身份、台账和存证集中管理", "管理员视图覆盖合约状态、机构、用户、危化品台账和文件存证");
  footer(s, 11);
  shot(s, "03-pc-overview.png", 0.72, 1.22, 5.15, 4.58, "cover");
  shot(s, "04-pc-institution.png", 6.25, 1.22, 2.95, 2.05, "cover");
  shot(s, "05-pc-user.png", 9.55, 1.22, 2.95, 2.05, "cover");
  shot(s, "07-pc-chemical.png", 6.25, 3.72, 2.95, 2.05, "cover");
  shot(s, "08-pc-evidence.png", 9.55, 3.72, 2.95, 2.05, "cover");
  chip(s, "总览工作台", 0.95, 6.12, 1.08, C.teal);
  chip(s, "机构准入", 6.35, 6.12, 0.95, C.green);
  chip(s, "用户身份", 7.48, 6.12, 0.95, C.blue);
  chip(s, "台账与存证", 8.61, 6.12, 1.15, C.amber);
}

// 12 Evidence and source
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "PC 扩展能力：仓管、智能研判和合约源码", "答辩时可从业务界面直接讲到合约代码和监管证据");
  footer(s, 12);
  shot(s, "06-pc-warehouse.png", 0.72, 1.28, 3.55, 2.3, "cover");
  shot(s, "09-pc-intelligence.png", 4.9, 1.28, 3.55, 2.3, "cover");
  shot(s, "10-pc-source.png", 9.08, 1.28, 3.55, 2.3, "cover");
  miniCard(s, "仓管视图", "仓管员只看到仓库、台账和存证相关模块，避免跨角色误操作。", 0.72, 4.08, 3.55, 1.42, C.green);
  miniCard(s, "智能研判", "把异常记录、风险因子和证据链流图转化成管理动作。", 4.9, 4.08, 3.55, 1.42, C.amber);
  miniCard(s, "合约源码", "页面中可查看合约源码和模块信息，便于答辩解释链上逻辑。", 9.08, 4.08, 3.55, 1.42, C.deep);
}

// 13 Mobile workflow
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "巡检移动端：现场扫码、任务清单和异常提交", "移动端按手机尺寸截图，体现现场人员的使用路径");
  footer(s, 13);
  phoneFrame(s, "11-mobile-overview.png", 0.92, 1.15, 2.05, 4.9);
  phoneFrame(s, "12-mobile-tasks.png", 3.35, 1.15, 2.05, 4.9);
  phoneFrame(s, "13-mobile-scan.png", 5.78, 1.15, 2.05, 4.9);
  phoneFrame(s, "14-mobile-submit.png", 8.21, 1.15, 2.05, 4.9);
  phoneFrame(s, "15-mobile-offline.png", 10.64, 1.15, 2.05, 4.9);
  ["总览", "任务", "扫码", "提交", "离线"].forEach((t, i) => chip(s, t, 1.26 + i * 2.43, 6.2, 0.68, [C.teal, C.green, C.blue, C.amber, C.deep][i]));
}

// 14 Regulator
{
  const s = pptx.addSlide();
  bg(s);
  title(s, "监管端：审计、校验、风险和报告", "监管视角不是录入业务，而是根据链上证据进行复核与研判");
  footer(s, 14);
  shot(s, "16-reg-overview.png", 0.72, 1.2, 3.72, 2.08, "cover");
  shot(s, "17-reg-audit.png", 4.82, 1.2, 3.72, 2.08, "cover");
  shot(s, "18-reg-verify.png", 8.92, 1.2, 3.72, 2.08, "cover");
  shot(s, "19-reg-risk.png", 0.72, 3.72, 3.72, 2.08, "cover");
  shot(s, "20-reg-lineage.png", 4.82, 3.72, 3.72, 2.08, "cover");
  shot(s, "21-reg-report.png", 8.92, 3.72, 3.72, 2.08, "cover");
  chip(s, "总览 / 审计 / 校验 / 风险 / 谱系 / 报告", 4.28, 6.23, 4.78, C.deep);
}

// 15 Summary
{
  const s = pptx.addSlide();
  bg(s, C.deep);
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: C.deep }, line: { color: C.deep } });
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: 0.14, fill: { color: C.mint }, line: { color: C.mint } });
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 5.78, w: W, h: 1.72, fill: { color: C.deep2, transparency: 6 }, line: { color: C.deep2 } });
  title(s, "系统总结", "从链上可信记录到三端业务页面，项目已经形成可运行、可截图、可答辩的完整闭环", true);
  footer(s, 15, true);

  const stats = [
    ["4", "智能合约", "blocks", C.mint],
    ["3", "角色入口", "users", C.green],
    ["21", "实际截图", "monitor", C.amber],
    ["17", "说明书页", "file", C.blue],
    ["15", "答辩页数", "check", C.mint],
  ];
  stats.forEach((item, i) => {
    const x = 0.78 + i * 1.52;
    s.addShape(pptx.ShapeType.roundRect, {
      x, y: 1.36, w: 1.18, h: 0.82,
      rectRadius: 0.08,
      fill: { color: "173F3D" },
      line: { color: "2A5C58", width: 0.8 },
    });
    iconOnly(s, item[2], x + 0.15, 1.56, 0.28, item[3]);
    s.addText(item[0], { x: x + 0.52, y: 1.45, w: 0.42, h: 0.28, fontSize: 20, bold: true, color: "FFFFFF", align: "center", margin: 0, fit: "shrink" });
    s.addText(item[1], { x: x + 0.16, y: 1.86, w: 0.86, h: 0.16, fontSize: 8.5, color: "BFEDE6", align: "center", margin: 0, fit: "shrink" });
  });

  rect(s, 0.78, 2.45, 7.45, 2.65, "F7FBF8", C.line, 0.08);
  label(s, "交付闭环", 1.08, 2.75, 1.2, C.teal);
  const flow = [
    ["合约", "blocks", C.teal],
    ["后端", "server", C.green],
    ["前端", "monitor", C.blue],
    ["截图", "file", C.amber],
    ["文档/PPT", "check", C.deep],
  ];
  flow.forEach((item, i) => {
    const x = 1.02 + i * 1.38;
    iconBadge(s, item[1], x, 3.34, 0.58, item[2]);
    s.addText(item[0], { x: x - 0.15, y: 4.08, w: 0.88, h: 0.18, fontSize: 9.6, bold: true, color: C.ink, align: "center", margin: 0, fit: "shrink" });
    if (i < flow.length - 1) {
      s.addShape(pptx.ShapeType.chevron, { x: x + 0.74, y: 3.48, w: 0.3, h: 0.32, fill: { color: C.teal }, line: { color: C.teal } });
    }
  });
  body(s, "链上完成四个合约部署；后端统一封装 WeBASE 调用；前端提供 PC 管理、巡检移动、监管三端；截图和文档用于课程验收与答辩展示。", 1.08, 4.45, 6.65, 0.34, 10.6, C.muted);

  rect(s, 8.58, 1.36, 3.95, 3.74, "F7FBF8", C.line, 0.08);
  label(s, "答辩结论", 8.92, 1.72, 1.2, C.green);
  const checks = [
    ["能启动", "npm start 后访问 localhost:8787"],
    ["能连链", "WeBASE-Front v3.1.1 / group0"],
    ["能演示", "四类账号分别进入对应端"],
    ["能解释", "链上存摘要，链下存原文"],
  ];
  checks.forEach((item, i) => {
    const y = 2.25 + i * 0.55;
    iconBadge(s, "check", 8.92, y, 0.28, C.green);
    s.addText(item[0], { x: 9.32, y: y + 0.02, w: 0.78, h: 0.14, fontSize: 9.6, bold: true, color: C.ink, margin: 0, fit: "shrink" });
    s.addText(item[1], { x: 10.06, y: y + 0.02, w: 1.92, h: 0.14, fontSize: 8.4, color: C.muted, margin: 0, fit: "shrink" });
  });

  shot(s, "02-login-panel.png", 0.78, 5.85, 2.1, 0.92, "cover");
  shot(s, "03-pc-overview.png", 3.08, 5.85, 2.1, 0.92, "cover");
  shot(s, "20-reg-lineage.png", 5.38, 5.85, 2.1, 0.92, "cover");
  s.addText("登录入口", { x: 1.18, y: 6.86, w: 0.9, h: 0.13, fontSize: 8, color: "CFF9EF", align: "center", margin: 0 });
  s.addText("PC总览", { x: 3.65, y: 6.86, w: 0.75, h: 0.13, fontSize: 8, color: "CFF9EF", align: "center", margin: 0 });
  s.addText("监管谱系", { x: 5.92, y: 6.86, w: 0.9, h: 0.13, fontSize: 8, color: "CFF9EF", align: "center", margin: 0 });
  s.addText("谢谢观看", { x: 9.0, y: 6.08, w: 2.35, h: 0.36, fontSize: 22, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("欢迎老师批评指正", { x: 9.02, y: 6.52, w: 2.6, h: 0.2, fontSize: 10.5, color: "BFEDE6", margin: 0 });
}

await pptx.writeFile({ fileName: PPTX_PATH });
console.log(PPTX_PATH);
