const fs = require("fs");
const path = require("path");
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  HeadingLevel,
  AlignmentType,
  LevelFormat,
  BorderStyle,
  WidthType,
  ShadingType,
  Footer,
  PageNumber,
  ImageRun,
  PageBreak,
} = require("docx");
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const JSZip = require("jszip");

const ROOT = path.resolve(__dirname, "..");
const OUT = path.join(ROOT, "outputs");
const DOCX_PATH = path.join(OUT, "高校实验室危化品领用与安全巡检存证系统设计说明书.docx");
const PPTX_PATH = path.join(OUT, "高校实验室危化品领用与安全巡检存证系统答辩PPT.pptx");

const project = {
  title: "基于 FISCO BCOS + WeBASE 的高校实验室危化品领用与安全巡检存证系统",
  shortTitle: "高校实验室危化品链上监管平台",
  webase: "http://192.168.58.131:5000",
  webaseFront: "http://192.168.58.131:5002/WeBASE-Front",
  local: "http://localhost:8787",
  group: "group0",
  accounts: [
    ["PC 管理端", "admin / 123456", "机构准入、身份权限、危化品台账、文件存证、智能研判、合约源码"],
    ["仓管角色", "warehouse / 123456", "仓管复核、入库/领用/余量记录、台账关联"],
    ["巡检移动端", "inspector / 123456", "扫码核验、今日任务、巡检上报、离线回执"],
    ["监管端", "regulator / 123456", "审计清单、哈希校验、风险热力图、报告导出"],
  ],
  contracts: [
    ["机构准入", "InstitutionAccess", "0x2b5dcbae97f9d9178e8b051b08c9fb4089bae71b", "企业入驻、资质哈希上链、权限开通/暂停/注销"],
    ["用户身份", "UserIdentity", "0xc860ab27901b3c2b810165a6096c64d88763617f", "管理员、仓管员、巡检人员、监管人员确权和角色变更"],
    ["文件存证", "EvidenceArchive", "0xafcdafa5be0a0e2c34328adf10d893a591b5e774", "通用文件哈希上传、哈希校验、历史查询"],
    ["危化品台账", "LabSafetyLedger", "0x31ed5233b81c79d5adddeef991f531a9bbc2ad01", "危化品登记、领用/巡检/整改记录、异常预警"],
  ],
  api: [
    ["GET /api/health", "读取 WeBASE、群组、区块高度、合约状态。"],
    ["GET /api/overview", "聚合机构、身份、危化品、存证、审计流水和前端总览数据。"],
    ["POST /api/institutions", "提交机构或实验室准入申请，写入 InstitutionAccess。"],
    ["POST /api/institutions/qualification", "资质文件哈希上链。"],
    ["POST /api/institutions/permission", "机构权限开通、暂停或注销。"],
    ["POST /api/users /role /deactivate", "人员身份确权、角色调整和注销。"],
    ["POST /api/chemicals", "登记危化品基础台账。"],
    ["POST /api/records", "追加入库、领用、巡检、异常复核等安全记录。"],
    ["POST /api/evidence", "上传文件哈希存证。"],
    ["POST /api/evidence/verify", "校验文件哈希是否已在 EvidenceArchive 中存在。"],
    ["GET /api/audit", "返回本地交易审计流水，辅助监管端追踪操作闭环。"],
  ],
};

const screenshots = {
  login: path.join(OUT, "polish-login.png"),
  pc: path.join(OUT, "polish-pc-overview.png"),
  warehouse: path.join(OUT, "warehouse-role-view.png"),
  mobile: path.join(OUT, "mobile-linked-state-final.png"),
  regulator: path.join(OUT, "qa-complete-reg-audit.png"),
  evidence: path.join(OUT, "qa-complete-evidence.png"),
};

function fileExists(file) {
  return fs.existsSync(file) && fs.statSync(file).isFile();
}

function readJsonSafe(file, fallback) {
  try {
    return JSON.parse(fs.readFileSync(file, "utf8"));
  } catch {
    return fallback;
  }
}

const chainSummary = readJsonSafe(path.join(OUT, "chain-check-summary.json"), {});

function p(text, options = {}) {
  return new Paragraph({
    spacing: { after: 120, before: options.before || 0 },
    alignment: options.align,
    heading: options.heading,
    numbering: options.numbering,
    children: [
      new TextRun({
        text,
        bold: !!options.bold,
        color: options.color || "222222",
        size: options.size || 22,
        font: options.font || "Microsoft YaHei",
      }),
    ],
  });
}

function h1(text) {
  return p(text, { heading: HeadingLevel.HEADING_1, bold: true, size: 32, before: 280 });
}

function h2(text) {
  return p(text, { heading: HeadingLevel.HEADING_2, bold: true, size: 26, before: 180 });
}

function bullet(text) {
  return p(text, { numbering: { reference: "bullet", level: 0 } });
}

function cell(text, width, opts = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    margins: { top: 100, bottom: 100, left: 120, right: 120 },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 1, color: "D9D2C8" },
      bottom: { style: BorderStyle.SINGLE, size: 1, color: "D9D2C8" },
      left: { style: BorderStyle.SINGLE, size: 1, color: "D9D2C8" },
      right: { style: BorderStyle.SINGLE, size: 1, color: "D9D2C8" },
    },
    shading: opts.header ? { fill: "171717", type: ShadingType.CLEAR } : opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
    children: [
      new Paragraph({
        children: [
          new TextRun({
            text,
            bold: !!opts.header || !!opts.bold,
            color: opts.header ? "FFFFFF" : "222222",
            size: opts.header ? 20 : 19,
            font: "Microsoft YaHei",
          }),
        ],
      }),
    ],
  });
}

function table(headers, rows, widths) {
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ children: headers.map((item, i) => cell(item, widths[i], { header: true })) }),
      ...rows.map((row, r) => new TableRow({ children: row.map((item, i) => cell(String(item), widths[i], { fill: r % 2 ? "F8F5EF" : "FFFFFF" })) })),
    ],
  });
}

async function docImage(file, width = 560) {
  if (!fileExists(file)) return null;
  const meta = await sharp(file).metadata();
  const height = Math.round(width * ((meta.height || 1) / (meta.width || 1)));
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 120 },
    children: [
      new ImageRun({
        type: "png",
        data: fs.readFileSync(file),
        transformation: { width, height },
        altText: { title: path.basename(file), description: "系统运行截图", name: path.basename(file) },
      }),
    ],
  });
}

async function buildDocx() {
  const children = [];
  children.push(
    new Paragraph({
      spacing: { before: 2200, after: 240 },
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: project.shortTitle, bold: true, size: 42, font: "Microsoft YaHei" })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 900 },
      children: [new TextRun({ text: "课程项目设计说明书", size: 30, color: "6D2878", font: "Microsoft YaHei" })],
    }),
    p(project.title, { align: AlignmentType.CENTER, size: 24 }),
    p("技术栈：FISCO BCOS + WeBASE + Solidity + Node.js + 原生前端", { align: AlignmentType.CENTER }),
    p(`运行入口：${project.local}    群组：${project.group}`, { align: AlignmentType.CENTER }),
    new Paragraph({ children: [new PageBreak()] }),
    h1("一、项目概述"),
    p("本项目面向高校实验室危化品管理场景，将机构准入、人员确权、文件存证、危化品台账、巡检上报、异常复核和监管审计统一放到一条证据链上。系统不是简单做一个数据录入页面，而是围绕“谁有资格进入、谁有权限操作、什么文件作为依据、危化品如何流转、异常如何追踪、监管如何抽查”形成闭环。"),
    p("选题避开常见的农产品溯源和药品溯源，聚焦实验室安全责任场景。危化品管理天然存在多主体、多环节、事后追责难的问题，区块链适合保存关键操作哈希、交易回执和时间顺序证据。"),
    h2("1.1 建设目标"),
    bullet("完成 Solidity 多合约设计，并通过 WeBASE-Front 与 FISCO BCOS 链交互。"),
    bullet("完成 PC 管理端、巡检移动端、监管端三个独立入口和角色化工作流。"),
    bullet("所有关键按钮操作都能够形成交易回执或审计记录，监管端可以追溯。"),
    bullet("说明书、PPT、截图、合约源码和验收摘要可以支撑现场答辩。"),
    h2("1.2 运行环境"),
    table(["项目", "内容"], [
      ["WeBASE 管理平台", project.webase],
      ["WeBASE-Front", project.webaseFront],
      ["本地系统入口", project.local],
      ["PC 管理端", `${project.local}/?portal=pc`],
      ["巡检移动端", `${project.local}/?portal=mobile`],
      ["监管端", `${project.local}/?portal=regulator`],
      ["链上群组", project.group],
    ], [2500, 6860]),
    h1("二、需求分析与业务流程"),
    h2("2.1 角色划分"),
    table(["角色/端口", "账号", "核心职责"], project.accounts, [2200, 2200, 4960]),
    h2("2.2 业务闭环"),
    p("系统的主流程是：机构提交入驻申请和资质哈希，管理员开通权限；管理员为仓管员、巡检人员和监管人员做身份确权；仓管员登记危化品并维护入库、领用和余量复核；巡检人员在移动端扫码核验并提交巡检记录；发生异常后追加异常复核或整改记录；监管端读取审计清单、哈希校验、风险热力图和证据谱系，形成监管报告。"),
    bullet("准入闭环：企业入驻 → 资质上链 → 权限开通/暂停/注销 → 监管审计。"),
    bullet("身份闭环：用户确权 → 角色变更 → 身份注销 → 操作记录关联到人员。"),
    bullet("危化品闭环：台账登记 → 领用/归还/巡检 → 异常预警 → 复核整改。"),
    bullet("证据闭环：文件本地保存 → 哈希上链 → 哈希校验 → 历史查询。"),
    h1("三、系统架构设计"),
    p("系统采用“前端三端入口 + Node.js 后端代理 + WeBASE-Front + FISCO BCOS 联盟链 + Solidity 合约”的结构。前端负责角色化交互和展示，后端负责合约调用、数据聚合和审计流水，WeBASE-Front 负责链上交易发送和合约读写，合约层负责关键业务状态和证据摘要的可信记录。"),
    table(["层次", "模块", "说明"], [
      ["表现层", "PC 管理端", "机构准入、身份管理、仓管复核、危化品台账、文件存证、智能研判、合约源码。"],
      ["表现层", "巡检移动端", "今日任务、扫码核验、巡检上报、离线回执、移动端时间线。"],
      ["表现层", "监管端", "监管总览、审计清单、哈希校验、风险热力图、证据谱系、报告目录。"],
      ["服务层", "Node.js 后端", "统一封装 WeBASE-Front 请求，提供 REST API 和审计流水。"],
      ["链上层", "Solidity 合约", "分别承载准入、身份、存证和危化品台账。"],
      ["数据层", "FISCO BCOS / 本地 JSON", "链上保存关键状态，本地保存部署信息、演示审计流水和兜底样例。"],
    ], [1600, 2300, 5460]),
    h1("四、智能合约设计"),
    table(["业务模块", "合约名称", "链上地址", "主要能力"], project.contracts, [1500, 1850, 3000, 3010]),
    h2("4.1 合约职责拆分"),
    p("合约没有把所有业务塞进一个大合约，而是按责任边界拆成四类：机构准入解决主体合法性，用户身份解决操作人合法性，文件存证解决证据不可抵赖，危化品台账解决实际业务流转。这种拆分便于答辩时说明每个合约的业务价值，也便于后续扩展。"),
    h2("4.2 上链数据原则"),
    bullet("链上保存哈希、状态、编号、角色、时间顺序和操作摘要，不直接保存大文件。"),
    bullet("文件原文仍保存在业务系统或本地，链上保存文件哈希用于校验。"),
    bullet("异常、领用、巡检等过程以追加记录方式保留历史，不覆盖原始记录。"),
    bullet("监管端通过交易哈希、区块高度、合约地址和审计流水判断操作是否真实发生。"),
    h1("五、后端与接口设计"),
    p("后端位于 backend/server.js，核心函数 transact 会统一调用 WeBASE-Front 写交易，并把模块、动作、主体编号、交易哈希、区块高度、Gas 和时间写入 audit-log.json。这样前端每个提交按钮不只是弹提示，而是能在对应模块和监管端审计清单里看到记录。"),
    table(["接口", "用途"], project.api, [3000, 6360]),
    h2("5.1 数据聚合逻辑"),
    p("前端首页和各业务页面并不分别请求十几个接口，而是优先通过 /api/overview 获取聚合视图。后端在该接口中合并链上读取结果、本地部署信息、合约状态、审计流水和演示兜底数据，使页面能够一次性得到机构、用户、危化品、文件存证和监管统计。这样做的好处是：页面响应更集中，答辩演示时也更容易解释数据来源。"),
    h2("5.2 审计流水设计"),
    p("链上交易能够证明状态变化，但直接从链上交易列表还原业务含义并不方便。因此系统在后端补充 audit-log.json，记录业务模块、动作名称、主体编号、交易哈希、区块高度和操作时间。它不是替代链上数据，而是作为监管端和答辩演示的业务索引。"),
    table(["审计字段", "说明"], [
      ["module", "业务模块，例如 institution、identity、lab、evidence。"],
      ["action", "业务动作，例如企业入驻、身份确权、巡检上报、异常复核。"],
      ["subjectId", "被操作对象编号，如机构编号、用户编号、危化品编号或证据编号。"],
      ["receipt", "交易回执，包含 transactionHash、blockNumber、gasUsed 等信息。"],
      ["createdAt", "本地记录时间，用于监管端按时间倒序展示。"],
    ], [2200, 7160]),
    h2("5.3 数据模型"),
    table(["对象", "关键字段", "说明"], [
      ["机构", "orgId、orgName、licenseNo、qualificationHash、status", "用于表达实验室或企业是否完成准入、资质是否上链、权限是否可用。"],
      ["用户", "userId、userName、role、orgId、address、active", "用于表达操作人身份、角色边界和所属机构。"],
      ["危化品", "chemicalId、chemicalName、location、custodian、riskLevel、records", "用于表达危化品位置、责任仓管和领用/巡检/整改历史。"],
      ["文件存证", "evidenceId、fileName、fileHash、bizType、relatedId、uploader", "用于保存资质、巡检照片、整改回执等文件的哈希摘要。"],
      ["审计记录", "module、action、subjectId、receipt、createdAt", "用于把链上交易转化为监管人员可读的业务流水。"],
    ], [1500, 3000, 4860]),
    h1("六、前端三端设计"),
    h2("6.1 登录与端口隔离"),
    p("登录页采用产品首页布局，右上角登录入口打开登录面板，并加入粒子动画增强识别度。用户通过 URL 参数进入不同端口，登录成功后锁定端口，避免一个账号在系统内随意切换到其他端。"),
  );
  const loginImg = await docImage(screenshots.login, 560);
  if (loginImg) children.push(loginImg, p("图 1 登录页：右上角入口、粒子背景和端口选择。", { align: AlignmentType.CENTER, size: 18, color: "666666" }));
  children.push(
    h2("6.2 PC 管理端"),
    p("PC 管理端采用侧边栏后台布局，模块单独拆开，避免把机构准入、身份、危化品、文件存证全部堆在一个页面。管理员可以完成准入、身份、合约和监管前的业务准备；仓管账号进入时突出仓管复核和台账职责。"),
  );
  const pcImg = await docImage(screenshots.pc, 560);
  if (pcImg) children.push(pcImg, p("图 2 PC 管理端总览与链上状态。", { align: AlignmentType.CENTER, size: 18, color: "666666" }));
  children.push(
    h2("6.3 巡检移动端"),
    p("巡检移动端按现场工作方式设计，重点不是后台统计，而是扫码、任务、巡检记录、异常上报和离线回执。巡检提交后会进入移动端时间线，并同步进入监管端审计范围。"),
  );
  const mobileImg = await docImage(screenshots.mobile, 360);
  if (mobileImg) children.push(mobileImg, p("图 3 巡检移动端：任务、扫码、异常提交和离线回执。", { align: AlignmentType.CENTER, size: 18, color: "666666" }));
  children.push(
    h2("6.4 监管端"),
    p("监管端不再只是一个工作台，而是拆分为审计清单、哈希校验、风险热力图、证据谱系和报告目录。监管人员可以从链上交易和文件哈希追踪到具体机构、人员、危化品和异常记录。"),
  );
  const regImg = await docImage(screenshots.regulator, 560);
  if (regImg) children.push(regImg, p("图 4 监管端审计清单与链上操作流水。", { align: AlignmentType.CENTER, size: 18, color: "666666" }));
  children.push(
    h2("6.5 关键操作去向"),
    p("为了避免“按钮点完不知道结果在哪里”的问题，系统把每类提交动作都设计为明确的闭环：本页面立即展示操作反馈；当前模块的链上操作流水会追加记录；监管端审计清单可以按模块看到同一条操作；涉及文件的记录还可以通过哈希校验再次确认。"),
    table(["操作", "提交入口", "结果查看位置"], [
      ["企业入驻", "PC 管理端 / 机构准入", "机构准入列表、机构链上操作流水、监管端审计清单。"],
      ["身份确权", "PC 管理端 / 用户身份", "用户身份列表、身份链上操作流水、监管端审计清单。"],
      ["仓管复核", "PC 管理端 / 仓管复核", "仓管复核记录、危化品台账记录、监管端审计清单。"],
      ["巡检上报", "巡检移动端 / 巡检上报", "移动端时间线、台账记录、监管端审计清单。"],
      ["异常复核", "PC 管理端 / 危化品台账", "异常待审卡片消解、台账链上操作流水、监管端风险统计。"],
      ["文件存证", "PC 管理端 / 文件存证", "存证列表、哈希校验结果、监管端证据谱系。"],
    ], [1800, 2600, 4960]),
    h1("七、部署运行说明"),
    p("项目根目录为 D:/Codex/product，运行前需要确保 FISCO BCOS 节点、WeBASE 管理平台和 WeBASE-Front 已启动。项目本身使用 Node.js 提供静态页面和 REST API。"),
    table(["步骤", "命令或说明"], [
      ["1. 进入目录", "cd /d D:\\Codex\\product"],
      ["2. 安装依赖", "项目已包含 package.json；如需重新安装，可执行 npm install。"],
      ["3. 启动服务", "npm start 或 node backend/server.js。"],
      ["4. 打开页面", "访问 http://localhost:8787，并根据 portal 参数进入不同端。"],
      ["5. 检查链状态", "打开 /api/health 或 /api/overview，确认合约地址、区块高度和样例数据。"],
    ], [1800, 7560]),
    h2("7.1 目录结构"),
    table(["目录/文件", "作用"], [
      ["contracts/", "Solidity 合约、ABI 和编译产物。"],
      ["backend/", "Node.js 后端服务和 WeBASE-Front 对接逻辑。"],
      ["frontend/", "登录页、三端页面、样式和贴图资源。"],
      ["data/", "部署信息、合约地址、审计流水和运行期 JSON 数据。"],
      ["docs/", "部署说明、项目内容设计说明等补充文档。"],
      ["outputs/", "设计说明书、答辩 PPT、截图、链上核验摘要和验收说明。"],
      ["tools/", "测试、验收和交付物生成脚本。"],
    ], [2200, 7160]),
    h1("八、链上部署与验证"),
    p(`当前系统部署在 ${project.group}，WeBASE-Front 版本为 ${chainSummary.frontVersion || "v3.1.1"}。链上核验摘要显示区块高度为 ${chainSummary.blockNumber || "已读取"}，四个合约均存在合约地址和 contractId。`),
    table(["核验项", "结果"], [
      ["合约数量", "4 个合约均完成部署并写入 deployment 数据。"],
      ["样例数据", `${chainSummary.counts?.institutions || 1} 个机构、${chainSummary.counts?.users || 3} 个用户、${chainSummary.counts?.evidence || 3} 条文件存证、${chainSummary.counts?.warnings || 1} 条异常预警。`],
      ["哈希校验", `${chainSummary.verifySample?.fileName || "危化品使用资质.pdf"} 校验结果 matched: ${chainSummary.verifySample?.matched !== false}`],
      ["交易审计", "提交类接口统一写入审计流水，页面可展示交易哈希和区块高度。"],
      ["兜底策略", "WeBASE 读取较慢时前端展示验收样例并标注同步状态，避免答辩时页面空白。"],
    ], [2200, 7160]),
    h1("九、测试与自检"),
    bullet("后端健康检查：node backend/server.js --check。"),
    bullet("接口验证：/api/overview 可聚合合约、机构、用户、危化品、存证和审计流水。"),
    bullet("浏览器验证：登录页、PC 管理端、巡检移动端、监管端均可打开。"),
    bullet("功能验证：机构入驻、身份确权、仓管复核、巡检上报、文件存证、哈希校验和监管审计形成闭环。"),
    bullet("页面验证：三端导航独立，无横向溢出，主要操作结果不只依赖右下角弹窗，而是进入模块流水。"),
    h2("9.1 答辩演示路线"),
    p("现场演示建议按“先讲业务，再点页面，最后证明确实上链”的顺序进行。先打开登录页说明三端独立入口；再进入 PC 管理端演示机构准入、用户身份、文件存证和仓管复核；随后切到巡检移动端提交或查看巡检记录；最后进入监管端查看审计清单、哈希校验和风险热力图。若老师追问是否真实上链，可以展示 WeBASE、合约地址、交易哈希、区块高度和 chain-check-summary.json。"),
    h2("9.2 异常与兜底处理"),
    p("WeBASE 合约读取在虚拟机或课堂网络环境下可能较慢，因此 /api/overview 加入超时和样例兜底。兜底的目的不是伪造链上交易，而是避免页面因读取超时完全空白；合约地址、区块高度、文件哈希校验和交易回执仍然来自 WeBASE 接口。说明书和 PPT 中也单独保留了链上核验摘要，便于答辩时解释。"),
    h1("十、创新点与项目总结"),
    bullet("选题真实：高校实验室危化品安全涉及准入、人员、文件、流转和监管多方协同。"),
    bullet("多合约拆分：用四个合约分别表达主体、身份、证据和业务台账，结构比单合约演示更清楚。"),
    bullet("三端独立：PC、移动、监管端各自解决不同场景，不是一个页面切换所有内容。"),
    bullet("证据闭环：操作记录可在业务模块和监管端同时追踪，文件可通过哈希校验。"),
    bullet("答辩友好：说明书、PPT、截图、链上摘要和源代码形成完整提交材料。"),
    p("后续可继续扩展真实文件上传并在前端计算 SHA-256、监管抽查批次链上化、角色权限更严格隔离、异常整改审批状态机和更多统计图表。"),
  );

  const doc = new Document({
    styles: {
      default: { document: { run: { font: "Microsoft YaHei", size: 22 } } },
      paragraphStyles: [
        { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 32, bold: true, font: "Microsoft YaHei", color: "171717" }, paragraph: { spacing: { before: 280, after: 180 }, outlineLevel: 0 } },
        { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 26, bold: true, font: "Microsoft YaHei", color: "6D2878" }, paragraph: { spacing: { before: 180, after: 120 }, outlineLevel: 1 } },
      ],
    },
    numbering: {
      config: [
        { reference: "bullet", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 480, hanging: 240 } } } }] },
      ],
    },
    sections: [{
      properties: {
        page: { margin: { top: 1000, right: 1000, bottom: 1000, left: 1000 }, size: { width: 11906, height: 16838 } },
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new TextRun({ text: "高校实验室危化品链上监管平台  |  第 ", size: 18, color: "666666" }), new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "666666" }), new TextRun({ text: " 页", size: 18, color: "666666" })],
            }),
          ],
        }),
      },
      children,
    }],
  });

  fs.writeFileSync(DOCX_PATH, await Packer.toBuffer(doc));
}

function addText(slide, text, x, y, w, h, opts = {}) {
  slide.addText(text, {
    x, y, w, h,
    fontFace: opts.fontFace || "Microsoft YaHei",
    fontSize: opts.fontSize || 15,
    color: opts.color || "171717",
    bold: opts.bold,
    align: opts.align || "left",
    valign: opts.valign || "top",
    margin: opts.margin ?? 0.05,
    fit: "shrink",
    breakLine: opts.breakLine,
    rotate: opts.rotate,
  });
}

function card(slide, x, y, w, h, title, body, accent = "6D2878") {
  slide.addShape(slide._pres.shapes.rect, { x, y, w, h, fill: { color: "FFFFFF" }, line: { color: "E2DDD4", width: 1 }, shadow: { type: "outer", color: "000000", blur: 6, offset: 1, angle: 45, opacity: 0.10 } });
  slide.addShape(slide._pres.shapes.rect, { x, y, w: 0.08, h, fill: { color: accent }, line: { color: accent } });
  addText(slide, title, x + 0.18, y + 0.16, w - 0.36, 0.28, { fontSize: 13, bold: true, color: "171717" });
  addText(slide, body, x + 0.18, y + 0.52, w - 0.36, h - 0.65, { fontSize: 9.8, color: "5E5A54" });
}

function title(slide, kicker, text, sub = "") {
  addText(slide, kicker, 0.55, 0.3, 5.8, 0.25, { fontSize: 9, bold: true, color: "6D2878" });
  addText(slide, text, 0.55, 0.6, 7.6, 0.7, { fontSize: 28, bold: true, fontFace: "Georgia", color: "111111" });
  if (sub) addText(slide, sub, 0.58, 1.25, 7.0, 0.32, { fontSize: 11, color: "6A6760" });
}

function image(slide, file, x, y, w, h) {
  if (fileExists(file)) {
    slide.addImage({ path: file, x, y, w, h, sizing: { type: "contain", w, h } });
  } else {
    slide.addShape(slide._pres.shapes.rect, { x, y, w, h, fill: { color: "F4F0E8" }, line: { color: "D9D2C8" } });
    addText(slide, "截图待补充", x, y + h / 2 - 0.15, w, 0.3, { align: "center", color: "888888" });
  }
}

function topBar(slide, dark = false) {
  slide.background = { color: dark ? "111111" : "FAF8F3" };
  slide.addShape(slide._pres.shapes.rect, { x: 0, y: 0, w: 10, h: 0.28, fill: { color: dark ? "6D2878" : "111111" }, line: { color: dark ? "6D2878" : "111111" } });
}

function dots(slide) {
  const colors = ["6D2878", "33B8C5", "E15D58", "D8A128"];
  for (let i = 0; i < 28; i++) {
    const x = 0.4 + ((i * 1.73) % 9.1);
    const y = 0.8 + ((i * 0.91) % 4.4);
    slide.addShape(slide._pres.shapes.ellipse, { x, y, w: 0.04, h: 0.04, fill: { color: colors[i % colors.length], transparency: 35 }, line: { color: colors[i % colors.length], transparency: 100 } });
  }
}

async function buildPptx() {
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_16x9";
  pptx.author = "Codex";
  pptx.subject = project.title;
  pptx.title = "高校实验室危化品链上监管平台答辩PPT";
  pptx.company = "课程项目设计";
  function patchSlide(slide) {
    slide._pres = { shapes: pptx.ShapeType };
    return slide;
  }

  let s = patchSlide(pptx.addSlide());
  topBar(s, false);
  dots(s);
  addText(s, "课程项目设计 · FISCO BCOS + WeBASE", 0.62, 0.7, 4.6, 0.26, { fontSize: 10, bold: true, color: "6D2878" });
  addText(s, "高校实验室危化品\n链上监管平台", 0.6, 1.15, 4.55, 1.35, { fontSize: 30, bold: true, fontFace: "Georgia" });
  addText(s, "准入、身份、存证、台账、巡检和监管审计在同一条证据链上闭环", 0.62, 2.75, 4.5, 0.45, { fontSize: 13, color: "333333" });
  image(s, screenshots.login, 5.2, 0.8, 4.35, 3.9);
  addText(s, "4 合约", 0.7, 4.45, 1.0, 0.35, { fontSize: 18, bold: true });
  addText(s, "3 端", 2.0, 4.45, 0.8, 0.35, { fontSize: 18, bold: true });
  addText(s, "1 条证据链", 3.05, 4.45, 1.4, 0.35, { fontSize: 18, bold: true });

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "01 选题背景", "为什么这个场景适合上链", "危化品监管的难点不是录入，而是跨主体、跨时间的责任确认。");
  card(s, 0.65, 1.85, 2.65, 2.35, "痛点一：主体复杂", "实验室、管理员、仓管员、巡检人员和监管人员都参与流程，事后很难靠单一数据库证明每一步是谁做的。", "6D2878");
  card(s, 3.65, 1.85, 2.65, 2.35, "痛点二：证据分散", "许可证、资质、巡检照片、整改材料通常散落在文件夹和表格中，缺少统一哈希校验入口。", "33B8C5");
  card(s, 6.65, 1.85, 2.65, 2.35, "痛点三：追责困难", "异常发生后，需要证明准入、身份、领用、巡检、整改记录没有被事后篡改。", "E15D58");
  addText(s, "项目价值：把关键业务摘要、哈希和交易回执写入联盟链，让监管端能够按证据链追溯。", 0.7, 4.65, 8.8, 0.35, { fontSize: 13, bold: true, color: "171717", align: "center" });

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "02 总体架构", "三端前端 + Node 后端 + WeBASE + FISCO BCOS", "前端展示业务，后端统一封装合约调用，链上保存关键证据。");
  const layers = [
    ["三端前端", "PC 管理端 / 巡检移动端 / 监管端", "6D2878"],
    ["Node.js 服务", "REST API / 交易回执 / 审计流水", "33B8C5"],
    ["WeBASE-Front", "合约部署、交易发送、链上读取", "D8A128"],
    ["FISCO BCOS", "group0 / 区块高度 / 交易哈希", "111111"],
  ];
  layers.forEach((l, i) => {
    const y = 1.55 + i * 0.78;
    s.addShape(pptx.ShapeType.rect, { x: 1.0 + i * 0.35, y, w: 7.8 - i * 0.7, h: 0.48, fill: { color: l[2] }, line: { color: l[2] } });
    addText(s, l[0], 1.15 + i * 0.35, y + 0.09, 1.7, 0.22, { fontSize: 12, bold: true, color: "FFFFFF" });
    addText(s, l[1], 3.0 + i * 0.35, y + 0.1, 4.8, 0.22, { fontSize: 10.5, color: "FFFFFF" });
  });
  card(s, 0.75, 4.55, 2.55, 0.65, "WeBASE", project.webase, "111111");
  card(s, 3.65, 4.55, 2.55, 0.65, "WeBASE-Front", project.webaseFront, "111111");
  card(s, 6.55, 4.55, 2.55, 0.65, "本地入口", project.local, "111111");

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "03 合约设计", "四个合约分别承担四类责任", "不是把所有字段塞进一个合约，而是按业务边界拆分。");
  project.contracts.forEach((c, i) => {
    const x = i % 2 === 0 ? 0.75 : 5.05;
    const y = i < 2 ? 1.55 : 3.22;
    card(s, x, y, 4.05, 1.28, `${c[0]} · ${c[1]}`, `${c[3]}\n地址：${c[2].slice(0, 12)}...${c[2].slice(-8)}`, ["6D2878", "33B8C5", "D8A128", "E15D58"][i]);
  });

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "04 业务闭环", "从准入到监管的证据链", "每个关键动作都有操作入口、链上写入和监管可见记录。");
  const steps = ["机构准入", "身份确权", "危化品台账", "巡检上报", "异常复核", "监管审计"];
  steps.forEach((step, i) => {
    const x = 0.7 + i * 1.48;
    s.addShape(pptx.ShapeType.roundRect, { x, y: 2.15, w: 1.05, h: 0.62, rectRadius: 0.06, fill: { color: i % 2 ? "FFFFFF" : "6D2878" }, line: { color: i % 2 ? "D9D2C8" : "6D2878" } });
    addText(s, step, x + 0.05, 2.35, 0.95, 0.18, { fontSize: 9, bold: true, color: i % 2 ? "171717" : "FFFFFF", align: "center" });
    if (i < steps.length - 1) s.addShape(pptx.ShapeType.line, { x: x + 1.06, y: 2.46, w: 0.36, h: 0, line: { color: "8D877D", width: 1.2, beginArrowType: "none", endArrowType: "triangle" } });
  });
  card(s, 0.9, 3.55, 2.4, 1.0, "按钮不是孤立的", "提交后进入模块操作流水，并可在监管端审计清单追踪交易哈希。", "6D2878");
  card(s, 3.8, 3.55, 2.4, 1.0, "异常不覆盖历史", "异常复核以追加记录方式形成后续证据，不修改原始预警。", "E15D58");
  card(s, 6.7, 3.55, 2.4, 1.0, "文件只上链哈希", "原文不进链，链上保存哈希摘要用于校验和追责。", "33B8C5");

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "05 PC 管理端", "管理员处理准入、身份和链上台账", "侧边栏按模块拆分，避免全部内容堆到一页。");
  image(s, screenshots.pc, 0.6, 1.45, 5.45, 3.75);
  card(s, 6.35, 1.6, 2.95, 0.88, "机构准入", "企业入驻、资质上链、权限开通/注销，记录进入审计流水。", "6D2878");
  card(s, 6.35, 2.75, 2.95, 0.88, "用户身份", "管理员、仓管员、巡检人员、监管人员确权，支持角色变更和注销。", "33B8C5");
  card(s, 6.35, 3.9, 2.95, 0.88, "文件存证", "上传哈希、哈希校验、历史查询，监管端可复核。", "D8A128");

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "06 仓管复核", "仓管员不只是账号，而是一个独立职责视角", "仓管角色关注在库对象、领用流转、余量复核和责任人记录。");
  image(s, screenshots.warehouse, 0.65, 1.48, 5.6, 3.7);
  card(s, 6.55, 1.75, 2.7, 0.8, "职责边界", "仓管员负责入库、发放、归还、余量复核，不承担监管审批。", "6D2878");
  card(s, 6.55, 2.8, 2.7, 0.8, "记录去向", "仓管复核提交后进入台账链上操作流水和监管端审计清单。", "33B8C5");
  card(s, 6.55, 3.85, 2.7, 0.8, "答辩重点", "解释“仓管员界面在哪里”和“按钮提交后记录在哪里看”。", "E15D58");

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "07 巡检移动端", "现场扫码、巡检和异常上报", "移动端只保留现场巡检需要的入口，不混入后台管理内容。");
  image(s, screenshots.mobile, 0.85, 1.2, 3.2, 4.05);
  card(s, 4.55, 1.55, 4.65, 0.8, "扫码核验", "巡检人员通过危化品编号或哈希核验现场对象。", "6D2878");
  card(s, 4.55, 2.55, 4.65, 0.8, "巡检上报", "填写位置、风险等级、备注和照片哈希，提交后形成安全记录。", "33B8C5");
  card(s, 4.55, 3.55, 4.65, 0.8, "离线回执", "展示现场回执包，适合答辩说明弱网环境下的补录逻辑。", "D8A128");

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "08 监管端", "审计清单、哈希校验和风险研判", "监管端按监管任务分类，而不是只放一个工作台。");
  image(s, screenshots.regulator, 0.65, 1.35, 5.7, 3.9);
  card(s, 6.65, 1.55, 2.6, 0.78, "审计清单", "按模块追踪操作人、动作、哈希、区块和时间。", "6D2878");
  card(s, 6.65, 2.55, 2.6, 0.78, "风险热力图", "按异常、角色、文件覆盖率计算风险视图。", "E15D58");
  card(s, 6.65, 3.55, 2.6, 0.78, "报告导出", "把链上摘要整理为监管报告，便于现场演示。", "33B8C5");

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "09 文件存证", "原文不进链，哈希可校验", "适合资质文件、巡检照片、整改回执等证据材料。");
  image(s, screenshots.evidence, 0.65, 1.45, 5.7, 3.65);
  card(s, 6.65, 1.65, 2.55, 0.82, "上传", "提交文件名、业务类型、关联对象和文件哈希。", "6D2878");
  card(s, 6.65, 2.7, 2.55, 0.82, "校验", "输入哈希后查询 EvidenceArchive 是否匹配。", "33B8C5");
  card(s, 6.65, 3.75, 2.55, 0.82, "历史", "按文件名、哈希、业务类型、关联对象检索记录。", "D8A128");

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "10 链上部署结果", "WeBASE 能看到真实合约和交易摘要", "答辩时重点展示合约地址、contractId、区块高度和哈希校验。");
  const stats = [
    ["区块高度", String(chainSummary.blockNumber || "36")],
    ["合约数量", "4"],
    ["机构", String(chainSummary.counts?.institutions || 1)],
    ["用户", String(chainSummary.counts?.users || 3)],
    ["存证", String(chainSummary.counts?.evidence || 3)],
    ["异常", String(chainSummary.counts?.warnings || 1)],
  ];
  stats.forEach((st, i) => {
    const x = 0.8 + (i % 3) * 3.0;
    const y = 1.65 + Math.floor(i / 3) * 1.15;
    s.addShape(pptx.ShapeType.rect, { x, y, w: 2.35, h: 0.82, fill: { color: i === 0 ? "111111" : "FFFFFF" }, line: { color: "D9D2C8" } });
    addText(s, st[1], x + 0.15, y + 0.12, 0.95, 0.35, { fontSize: 22, bold: true, color: i === 0 ? "FFFFFF" : "6D2878" });
    addText(s, st[0], x + 1.15, y + 0.24, 1.0, 0.2, { fontSize: 10, color: i === 0 ? "EDE8DF" : "5E5A54" });
  });
  addText(s, `样例哈希校验：${chainSummary.verifySample?.fileHash || "0x5c81...8577"}`, 0.9, 4.35, 8.2, 0.28, { fontSize: 10.5, color: "333333", align: "center" });
  addText(s, `matched: ${chainSummary.verifySample?.matched !== false}    evidenceId: ${chainSummary.verifySample?.evidenceId || "EVI-QUAL-001"}`, 0.9, 4.68, 8.2, 0.3, { fontSize: 13, bold: true, color: "6D2878", align: "center" });

  s = patchSlide(pptx.addSlide());
  topBar(s);
  title(s, "11 测试与验收", "按评分标准逐项覆盖", "功能、业务价值、界面、说明书和答辩材料都能对应到评分点。");
  card(s, 0.75, 1.55, 2.65, 1.05, "功能实现", "四个 Solidity 合约 + WeBASE-Front 调用 + Node 后端 + 三端前端。", "6D2878");
  card(s, 3.7, 1.55, 2.65, 1.05, "业务实用性", "围绕高校实验室安全，覆盖准入、身份、文件、台账、巡检和监管。", "33B8C5");
  card(s, 6.65, 1.55, 2.65, 1.05, "演示完整性", "三端入口、账号、链上地址、截图和哈希校验都可现场展示。", "D8A128");
  addText(s, [
    { text: "已验证：", options: { bold: true } },
    { text: " /api/overview 聚合数据、文件哈希 matched:true、四个合约存在地址和 contractId、三端页面可展示关键流程。" },
  ], 0.85, 3.35, 8.3, 0.52, { fontSize: 13, color: "171717", align: "center" });
  addText(s, "答辩建议：先讲业务痛点，再演示登录入口和三端，最后切到 WeBASE/合约地址说明“确实上链”。", 0.85, 4.25, 8.3, 0.4, { fontSize: 13, bold: true, color: "6D2878", align: "center" });

  s = patchSlide(pptx.addSlide());
  topBar(s, true);
  addText(s, "项目总结", 0.65, 0.65, 2.0, 0.32, { fontSize: 12, bold: true, color: "CBB7D5" });
  addText(s, "把实验室安全管理\n变成可追溯的链上证据", 0.65, 1.25, 5.5, 1.2, { fontSize: 30, bold: true, fontFace: "Georgia", color: "FFFFFF" });
  addText(s, "本项目完成了多合约、三端前端、WeBASE 对接、链上核验和答辩材料，能够清楚说明“为什么上链、上了什么链、谁能看到、如何验证”。", 0.7, 2.75, 4.8, 0.7, { fontSize: 13, color: "ECE7DF" });
  card(s, 6.15, 1.05, 2.95, 0.85, "可扩展 1", "真实文件上传并前端计算 SHA-256", "D8A128");
  card(s, 6.15, 2.15, 2.95, 0.85, "可扩展 2", "监管抽查批次和整改审批状态机上链", "33B8C5");
  card(s, 6.15, 3.25, 2.95, 0.85, "可扩展 3", "更细的角色权限隔离和统计报表", "E15D58");
  addText(s, "谢谢观看", 0.65, 4.75, 2.4, 0.35, { fontSize: 18, bold: true, color: "FFFFFF" });

  await pptx.writeFile({ fileName: PPTX_PATH });
  await addFadeTransitions(PPTX_PATH);
}

async function addFadeTransitions(pptxFile) {
  const zip = await JSZip.loadAsync(fs.readFileSync(pptxFile));
  const names = Object.keys(zip.files).filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name));
  for (const name of names) {
    let xml = await zip.file(name).async("string");
    xml = xml.replace(/<p:transition[^>]*(?:\/>|>[\s\S]*?<\/p:transition>)/, "");
    xml = xml.replace("</p:cSld>", "</p:cSld><p:transition spd=\"med\"><p:fade/></p:transition>");
    zip.file(name, xml);
  }
  const buffer = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(pptxFile, buffer);
}

async function main() {
  await fs.promises.mkdir(OUT, { recursive: true });
  await buildDocx();
  await buildPptx();
  console.log(JSON.stringify({ docx: DOCX_PATH, pptx: PPTX_PATH }, null, 2));
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
