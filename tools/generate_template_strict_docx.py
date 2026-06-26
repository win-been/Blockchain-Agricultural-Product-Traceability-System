from __future__ import annotations

import json
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


ROOT = Path("D:/Codex/product")
OUT = ROOT / "outputs"
ASSETS = OUT / "fresh-assets-v2"
DOC_ASSETS = OUT / "fresh-doc-assets-v2"
DOC_ASSETS.mkdir(parents=True, exist_ok=True)

TEMPLATE = Path("D:/Downloads/Tencent-Document/QQ-Downloads/《区块链项目设计》设计说明书模板.docx")
DOCX_PATH = OUT / "区块链项目设计说明书-扩写优化版.docx"

PROJECT_TITLE = "基于 FISCO BCOS + WeBASE 的高校实验室危化品领用与安全巡检存证系统"
WEBBASE_WEB = "http://192.168.58.131:5000"
WEBBASE_FRONT = "http://192.168.58.131:5002/WeBASE-Front"
WEBBASE_CONTRACT_PAGE = "http://192.168.58.131:5002//WeBASE-Front/#/contract"
GROUP_ID = "group0"
USER = "0x7b1bb0dc2db5207bfba4409163d767dec6766ed8"
BLOCK_NUMBER = "134"


def read_json(path: Path, fallback):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return fallback


def deployments() -> dict[str, dict]:
    return {
        "InstitutionAccess": read_json(ROOT / "data/InstitutionAccess.deployment.json", {}),
        "UserIdentity": read_json(ROOT / "data/UserIdentity.deployment.json", {}),
        "EvidenceArchive": read_json(ROOT / "data/EvidenceArchive.deployment.json", {}),
        "LabSafetyLedger": read_json(ROOT / "data/deployment.json", {}),
    }


def extract_cover_logo() -> Path | None:
    if not TEMPLATE.exists():
        return None
    target = DOC_ASSETS / "template-logo.jpeg"
    with ZipFile(TEMPLATE) as archive:
        for name in ("word/media/image1.jpeg", "word/media/image1.jpg", "word/media/image1.png"):
            if name in archive.namelist():
                target.write_bytes(archive.read(name))
                return target
    return None


def clear_body(doc: Document) -> None:
    body = doc._body._element
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def set_run_font(run, east="宋体", west="Times New Roman", size=12, bold=False, color=None) -> None:
    run.font.name = west
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = color
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), west)
    r_fonts.set(qn("w:hAnsi"), west)
    r_fonts.set(qn("w:eastAsia"), east)


def set_para(paragraph, first_indent=False, before=0, after=0) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = Pt(26)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.first_line_indent = Pt(24) if first_indent else None


def add_para(doc: Document, text: str, first_indent=True, align=None, size=12, bold=False, east="宋体"):
    p = doc.add_paragraph()
    set_para(p, first_indent=first_indent)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    set_run_font(r, east=east, size=size, bold=bold)
    return p


def add_heading(doc: Document, text: str, level: int) -> None:
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    set_para(p, first_indent=False, before=6 if level == 1 else 3, after=2)
    r = p.add_run(text)
    if level == 1:
        set_run_font(r, east="黑体", size=16, bold=True)
    elif level == 2:
        set_run_font(r, east="黑体", size=14, bold=True)
    else:
        set_run_font(r, east="黑体", size=12, bold=True)


def shade_cell(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def cell_text(cell, text: str, bold=False, fill=None, align=None) -> None:
    cell.text = ""
    if fill:
        shade_cell(cell, fill)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    set_para(p, first_indent=False)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    set_run_font(r, size=10.5, bold=bold)


def add_caption(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    set_para(p, first_indent=False, before=2, after=2)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run_font(r, size=10.5, bold=True)


def add_table(doc: Document, caption: str, headers: list[str], rows: list[list[str]]) -> None:
    add_caption(doc, caption)
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for i, header in enumerate(headers):
        cell_text(table.rows[0].cells[i], header, bold=True, fill="D9EAF7", align=WD_ALIGN_PARAGRAPH.CENTER)
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cell_text(cells[i], value)
    add_para(doc, "", first_indent=False)


def add_numbered(doc: Document, items: list[str]) -> None:
    for i, item in enumerate(items, start=1):
        add_para(doc, f"（{i}）{item}")


def add_image(doc: Document, image: Path, width: float, caption: str) -> None:
    if not image.exists():
        add_para(doc, f"（截图缺失：{image.name}）")
        return
    p = doc.add_paragraph()
    set_para(p, first_indent=False, before=3, after=1)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(image), width=Inches(width))
    add_caption(doc, caption)


def configure(doc: Document) -> None:
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.8)
        section.right_margin = Cm(2.6)
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    for name, size in (("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)):
        style = styles[name]
        style.font.name = "Times New Roman"
        style.font.size = Pt(size)
        style.font.bold = True
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")


def fit_from_top(src: Path, size: tuple[int, int]) -> Image.Image:
    image = Image.open(src).convert("RGB")
    target_w, target_h = size
    scale = max(target_w / image.width, target_h / image.height)
    new_w = int(image.width * scale)
    new_h = int(image.height * scale)
    resized = image.resize((new_w, new_h), Image.Resampling.LANCZOS)
    left = max(0, (new_w - target_w) // 2)
    top = 0
    return resized.crop((left, top, left + target_w, top + target_h))


def font(size: int, bold=False):
    candidates = [
        "C:/Windows/Fonts/msyhbd.ttc" if bold else "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf" if bold else "C:/Windows/Fonts/simsun.ttc",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def make_collage(name: str, items: list[tuple[str, str]], cols: int, cell_size=(520, 330)) -> Path:
    gap = 22
    title_h = 44
    rows = (len(items) + cols - 1) // cols
    cell_w, cell_h = cell_size
    canvas = Image.new("RGB", (cols * cell_w + (cols + 1) * gap, rows * (cell_h + title_h) + (rows + 1) * gap), "#F8FAF7")
    draw = ImageDraw.Draw(canvas)
    title_font = font(24, bold=True)
    for index, (filename, label) in enumerate(items):
        row = index // cols
        col = index % cols
        x = gap + col * (cell_w + gap)
        y = gap + row * (cell_h + title_h + gap)
        draw.rounded_rectangle((x, y, x + cell_w, y + cell_h + title_h), radius=16, fill="#FFFFFF", outline="#D8E7E2", width=2)
        src = ASSETS / filename
        if src.exists():
            shot = fit_from_top(src, (cell_w - 24, cell_h - 20))
            canvas.paste(shot, (x + 12, y + 12))
        draw.text((x + 18, y + cell_h + 10), label, fill="#102A2B", font=title_font)
    target = DOC_ASSETS / name
    canvas.save(target, quality=92)
    return target


def prepare_doc_assets() -> dict[str, Path]:
    return {
        "pc_collage": make_collage(
            "pc-collage.png",
            [
                ("04-pc-institution.png", "机构准入"),
                ("05-pc-user.png", "用户身份"),
                ("07-pc-chemical.png", "危化品台账"),
                ("08-pc-evidence.png", "文件存证"),
                ("09-pc-intelligence.png", "智能研判"),
                ("10-pc-source.png", "合约源码"),
            ],
            cols=3,
            cell_size=(500, 310),
        ),
        "mobile_collage": make_collage(
            "mobile-collage.png",
            [
                ("11-mobile-overview.png", "移动端总览"),
                ("12-mobile-tasks.png", "巡检任务"),
                ("13-mobile-scan.png", "扫码核验"),
                ("14-mobile-submit.png", "异常提交"),
                ("15-mobile-offline.png", "离线回执"),
            ],
            cols=5,
            cell_size=(250, 500),
        ),
        "reg_collage": make_collage(
            "regulator-collage.png",
            [
                ("16-reg-overview.png", "监管总览"),
                ("17-reg-audit.png", "审计清单"),
                ("18-reg-verify.png", "哈希校验"),
                ("19-reg-risk.png", "风险热力"),
                ("20-reg-lineage.png", "证据谱系"),
                ("21-reg-report.png", "监管报告"),
            ],
            cols=3,
            cell_size=(500, 310),
        ),
    }


def add_cover(doc: Document) -> None:
    logo = extract_cover_logo()
    if logo:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_para(p, first_indent=False)
        p.add_run().add_picture(str(logo), width=Inches(5.35))
    add_para(doc, "《区块链项目设计》期末项目", first_indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=16, bold=True, east="黑体")
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    cell_text(table.rows[0].cells[0], "题  目", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(table.rows[0].cells[1], PROJECT_TITLE, bold=True)
    add_para(doc, "", first_indent=False)
    rows = [
        ("学  院", "重庆超大城市数字化治理学院"),
        ("年  级", "2023级"),
        ("班  级", "1班"),
        ("专  业", "区块链工程"),
        ("学号", "请填写"),
        ("姓名", "请填写"),
    ]
    info = doc.add_table(rows=len(rows), cols=2)
    info.alignment = WD_TABLE_ALIGNMENT.CENTER
    info.style = "Table Grid"
    for i, (k, v) in enumerate(rows):
        cell_text(info.rows[i].cells[0], k, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        cell_text(info.rows[i].cells[1], v, bold=True)
    add_para(doc, "", first_indent=False)
    add_para(doc, "2026年6月", first_indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True)
    doc.add_page_break()


def add_toc(doc: Document) -> None:
    add_para(doc, "目  录", first_indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=16, bold=True, east="黑体")
    lines = [
        "1 业务需求分析",
        "1.1 项目背景",
        "1.2 业务痛点与建设目标",
        "1.3 用户角色与业务流程",
        "1.4 功能需求与非功能需求",
        "2 架构设计",
        "2.1 系统总体架构",
        "2.2 部署环境与运行方式",
        "2.3 数据流与接口设计",
        "2.4 项目目录与迁移说明",
        "3 智能合约",
        "3.1 合约模块划分",
        "3.2 合约关键函数与事件",
        "3.3 链上链下数据设计",
        "4 系统实现",
        "4.1 后端服务实现",
        "4.2 前端三端实现",
        "4.3 页面运行截图",
        "4.4 运行验证结果",
        "5 系统总结",
        "5.1 项目成果",
        "5.2 不足与改进方向",
    ]
    for line in lines:
        add_para(doc, line, first_indent=False)
    doc.add_page_break()


def chapter_1(doc: Document) -> None:
    add_heading(doc, "1 业务需求分析", 1)
    add_heading(doc, "1.1 项目背景", 2)
    add_para(doc, f"本项目题目为“{PROJECT_TITLE}”。高校实验室危化品管理涉及机构准入、人员授权、入库登记、领用记录、现场巡检、异常整改和监管复核等多个环节。传统信息系统可以保存业务数据，但当数据由单一系统维护时，资质文件、巡检照片、整改回执等关键证据存在事后被替换、被遗漏或难以证明时间顺序的问题。")
    add_para(doc, "联盟链适合用于多主体协作场景下的可信存证。本项目选择 FISCO BCOS 作为底层联盟链，使用 WeBASE-Front 完成合约编译、部署和调用，通过 Node.js 后端向前端页面提供统一 API。系统不把文件原文直接写入区块链，而是将文件哈希、业务编号、操作人、时间戳、异常标记等关键摘要上链，从而兼顾可信追溯、隐私保护和演示效率。")
    add_heading(doc, "1.2 业务痛点与建设目标", 2)
    add_table(doc, "表1-1 业务痛点与系统目标", ["业务痛点", "具体表现", "本系统解决方式"], [
        ["资质难复核", "机构准入、许可证、人员身份散落在不同材料中，监管复查时需要反复对照。", "机构准入合约保存机构编号、许可证号和资质文件哈希，形成可核验准入记录。"],
        ["文件可替换", "巡检照片、整改回执如果只保存在本地目录，难以证明文件未被替换。", "文件存证合约保存文件哈希和业务关联编号，监管端输入哈希即可反查 evidenceId。"],
        ["责任边界模糊", "仓管、巡检、监管多角色参与，发生异常后难以判断是谁在何时提交记录。", "用户身份合约保存角色和链上账号，业务记录保存操作人和交易回执。"],
        ["异常闭环弱", "危化品领用、巡检、整改之间缺少统一状态链路。", "危化品台账合约记录领用、巡检、整改等安全记录，并用 warning 标记异常。"],
        ["答辩展示困难", "只展示合约地址不能说明实际业务价值。", "前端拆分 PC 管理端、巡检移动端和监管端，用真实页面串起业务闭环。"],
    ])
    add_para(doc, "系统建设目标可以概括为四点：一是实现“谁准入、谁操作、谁复核”的角色可信；二是实现“文件原文链下保存、文件哈希链上校验”的证据可信；三是实现“危化品登记、领用、巡检、整改”的过程可信；四是实现课程答辩所需的可视化演示、运行截图和验收说明。")
    add_heading(doc, "1.3 用户角色与业务流程", 2)
    add_table(doc, "表1-2 用户角色与职责", ["角色", "登录账号", "主要职责", "对应页面"], [
        ["系统管理员", "admin / 123456", "机构准入、用户身份管理、合约部署检查、全局状态总览。", "PC 管理端"],
        ["仓管员", "warehouse / 123456", "危化品入库登记、领用记录、文件存证、异常整改材料上传。", "PC 管理端仓管视图"],
        ["巡检人员", "inspector / 123456", "现场扫码核验、巡检任务执行、异常上报、离线回执提交。", "巡检移动端"],
        ["监管人员", "regulator / 123456", "审计清单查看、文件哈希校验、风险热力图、证据谱系和报告汇总。", "监管端"],
    ])
    add_para(doc, "核心业务流程如下：管理员先登记实验室或机构信息，并上传资质文件哈希；随后管理员登记用户身份和角色，仓管员登记危化品台账并提交领用或整改记录；巡检人员根据现场任务扫描危化品编号，发现异常后提交异常描述和数据哈希；监管人员在监管端查看审计清单，通过文件哈希校验和证据谱系确认记录是否真实、完整、可追溯。")
    add_heading(doc, "1.4 功能需求与非功能需求", 2)
    add_table(doc, "表1-3 功能需求", ["编号", "需求名称", "需求说明"], [
        ["F1", "登录与入口隔离", "登录页提供 PC 管理端、巡检移动端、监管端入口，登录成功后只显示对应端内容。"],
        ["F2", "机构准入管理", "支持机构申请、资质文件哈希上传、权限开通或注销，形成准入生命周期。"],
        ["F3", "用户身份管理", "支持用户注册、角色变更、停用，角色与链上账号绑定。"],
        ["F4", "危化品台账", "支持危化品登记、状态变更、领用记录、巡检记录、整改记录和异常标记。"],
        ["F5", "文件存证与校验", "支持文件哈希上传、哈希反查、业务对象关联和监管端校验。"],
        ["F6", "监管研判", "提供审计清单、风险热力、证据谱系、报告目录等监管辅助页面。"],
    ])
    add_table(doc, "表1-4 非功能需求", ["类别", "要求"], [
        ["可运行性", "项目应通过 npm start 一条命令启动，服务端口固定为 8787，不使用 5173 和 5174。"],
        ["可追溯性", "关键业务记录应保存链上交易回执、区块链账号、时间戳和文件哈希。"],
        ["可演示性", "页面应能在浏览器中稳定登录，PC、移动端、监管端均有可截图的完整业务界面。"],
        ["兼容性", "业务读链超时时应展示验收样例数据，避免答辩时因链上读取慢导致页面空白。"],
        ["安全性", "原始文件不上链，仅保存哈希和业务摘要，降低隐私泄露风险。"],
    ])


def chapter_2(doc: Document) -> None:
    add_heading(doc, "2 架构设计", 1)
    add_heading(doc, "2.1 系统总体架构", 2)
    add_para(doc, "系统采用“前端页面 + Node.js 后端 + WeBASE-Front + FISCO BCOS 智能合约”的分层结构。前端负责登录、数据录入和页面展示；后端负责静态资源托管、API 路由、WeBASE 请求封装、运行日志和演示数据兜底；WeBASE-Front 负责合约编译、部署和链上调用；FISCO BCOS 保存真实链上状态。")
    add_table(doc, "表2-1 系统架构分层", ["层次", "组成", "功能"], [
        ["表现层", "frontend/index.html、frontend/app.js、frontend/styles.css", "实现登录页、PC 管理端、巡检移动端和监管端页面。"],
        ["服务层", "backend/server.js", "监听 8787 端口，托管静态页面并提供 /api 接口。"],
        ["链交互层", "WeBASE-Front", "提供合约编译、部署、交易发送和合约读调用能力。"],
        ["合约层", "contracts/*.sol", "保存机构、用户、文件存证和危化品安全记录。"],
        ["运行数据层", "data/*.json", "保存 ABI、部署地址、contractId、审计日志和演示提交记录。"],
    ])
    add_para(doc, "该架构没有单独的前端开发服务器。运行 npm start 后，Node.js 后端会同时提供前端静态页面和后端接口，因此前后端访问地址一致，均为 http://localhost:8787。")
    add_heading(doc, "2.2 部署环境与运行方式", 2)
    add_table(doc, "表2-2 部署环境", ["项目", "内容"], [
        ["本地服务地址", "http://localhost:8787"],
        ["启动命令", "npm start"],
        ["运行检查", "npm run check"],
        ["UI 冒烟检查", "npm run ui:smoke"],
        ["WeBASE 管理平台", WEBBASE_WEB],
        ["WeBASE-Front API", WEBBASE_FRONT],
        ["WeBASE 合约页面", WEBBASE_CONTRACT_PAGE],
        ["群组", GROUP_ID],
        ["演示链上用户", USER],
    ])
    add_para(doc, "启动步骤为：进入项目目录 D:\\Codex\\product；确认 Node.js 版本不低于 18；执行 npm start；浏览器打开 http://localhost:8787；在登录页选择对应入口并输入演示账号。若迁移到另一台电脑，需要同时复制 backend、frontend、contracts、data、docs、package.json、README.md 等项目文件，并保证另一台电脑可以访问同一套 WeBASE 地址。")
    add_heading(doc, "2.3 数据流与接口设计", 2)
    add_para(doc, "页面加载后先请求 /api/overview，后端并行读取健康状态、机构、用户、文件存证、危化品和审计日志。写入类操作由前端提交到后端，后端根据模块名称、合约 ABI、部署地址和用户地址组装 WeBASE-Front 请求，再将结果返回页面并写入本地审计日志。")
    add_table(doc, "表2-3 后端主要接口", ["接口", "方法", "说明"], [
        ["/api/health", "GET", "检查 WeBASE、群组、区块高度、合约部署和合约页面地址。"],
        ["/api/overview", "GET", "聚合链状态和业务数据，供三端页面渲染。"],
        ["/api/overview/demo", "GET", "返回验收样例数据，供页面兜底展示。"],
        ["/api/compile", "POST", "按模块编译合约。"],
        ["/api/deploy", "POST", "按模块部署合约并写入 data 下的部署文件。"],
        ["/api/institutions", "POST", "提交机构准入申请。"],
        ["/api/users", "POST", "登记用户身份与角色。"],
        ["/api/evidence", "POST", "上传文件哈希存证。"],
        ["/api/evidence/verify", "POST", "校验文件哈希是否存在于链上。"],
        ["/api/chemicals", "POST", "登记危化品台账。"],
        ["/api/records", "POST", "追加领用、巡检、整改等安全记录。"],
    ])
    add_heading(doc, "2.4 项目目录与迁移说明", 2)
    add_table(doc, "表2-4 项目目录说明", ["目录或文件", "作用", "迁移要求"], [
        ["backend/", "Node.js 后端、WeBASE 配置和 API 路由。", "必须复制。"],
        ["frontend/", "登录页和三端页面代码、样式、前端素材。", "必须复制。"],
        ["contracts/", "四个 Solidity 合约和 ABI 文件。", "必须复制。"],
        ["data/", "合约部署信息、artifact、审计日志和提交记录。", "建议完整复制，避免重新部署。"],
        ["docs/", "部署说明和补充文档。", "建议复制。"],
        ["outputs/", "说明书、PPT、截图和验收材料。", "按需要复制。"],
        ["package.json", "启动脚本和 Node 版本要求。", "必须复制。"],
    ])
    add_para(doc, "如果只是把项目发到另一台电脑运行，关键是复制完整项目目录并在新电脑执行 npm start。若新电脑不能访问 192.168.58.131 这台 WeBASE 虚拟机，需要先修复网络或重新修改 backend/config.js 中的 WEBBASE_FRONT、WEBBASE_WEB、WEBASE_CONTRACT_PAGE 等地址。")


def chapter_3(doc: Document) -> None:
    data = deployments()
    add_heading(doc, "3 智能合约", 1)
    add_heading(doc, "3.1 合约模块划分", 2)
    add_para(doc, "项目按业务职责拆分为四个智能合约，而不是把所有功能集中到一个合约中。这样做可以让机构准入、用户身份、文件存证和危化品台账独立演示，也便于在监管端按业务编号、文件哈希和交易回执进行组合追溯。")
    add_table(doc, "表3-1 智能合约部署结果", ["合约", "职责", "部署地址"], [
        ["InstitutionAccess", "机构申请、资质哈希上传、权限状态变更。", data["InstitutionAccess"].get("contractAddress", "")],
        ["UserIdentity", "用户注册、角色变更、账号与人员绑定、用户停用。", data["UserIdentity"].get("contractAddress", "")],
        ["EvidenceArchive", "通用文件哈希存证、哈希校验、存证详情查询。", data["EvidenceArchive"].get("contractAddress", "")],
        ["LabSafetyLedger", "危化品登记、安全记录追加、异常 warning 标记。", data["LabSafetyLedger"].get("contractAddress", "")],
    ])
    add_heading(doc, "3.2 合约关键函数与事件", 2)
    add_table(doc, "表3-2 合约关键函数", ["合约", "函数", "说明"], [
        ["InstitutionAccess", "applyEnterprise", "提交机构准入申请，保存 orgId、orgName、licenseNo。"],
        ["InstitutionAccess", "uploadQualification", "上传资质文件哈希，并将状态更新为 QUALIFIED。"],
        ["InstitutionAccess", "changePermission", "由 owner 开通或注销机构权限。"],
        ["UserIdentity", "registerUser", "登记用户编号、姓名、角色、机构和链上账号。"],
        ["UserIdentity", "updateRole", "更新用户角色和状态。"],
        ["EvidenceArchive", "uploadEvidence", "保存 evidenceId、fileHash、bizType、relatedId。"],
        ["EvidenceArchive", "verifyHash", "通过文件哈希反查 evidenceId，供监管端核验。"],
        ["LabSafetyLedger", "registerChemical", "登记危化品名称、危险等级、实验室和责任人。"],
        ["LabSafetyLedger", "addSafetyRecord", "追加领用、巡检、整改记录，并保存 warning 标记。"],
    ])
    add_table(doc, "表3-3 合约事件", ["事件", "用途"], [
        ["EnterpriseApplied", "记录机构提交准入申请。"],
        ["QualificationUploaded", "记录机构资质哈希上传。"],
        ["PermissionChanged", "记录机构权限状态变更。"],
        ["UserRegistered / RoleChanged", "记录人员注册和角色变更。"],
        ["EvidenceUploaded", "记录文件哈希存证。"],
        ["ChemicalRegistered", "记录危化品台账创建。"],
        ["SafetyRecordAdded", "记录领用、巡检、整改和异常上报。"],
    ])
    add_heading(doc, "3.3 链上链下数据设计", 2)
    add_para(doc, "本项目采用“链上存摘要、链下存原文”的方式。链上数据用于证明关键记录的存在性、完整性和时间顺序；链下数据用于保存大文件、页面截图、课程文档和本地演示日志。")
    add_table(doc, "表3-4 链上与链下数据划分", ["数据", "处理方式", "设计原因"], [
        ["机构编号、许可证号、资质哈希", "上链", "便于监管复核机构准入记录。"],
        ["用户编号、角色、链上账号", "上链", "用于确认操作主体身份。"],
        ["文件原文、巡检照片、整改附件", "链下保存", "避免隐私泄露和链上存储膨胀。"],
        ["文件哈希、业务类型、关联编号", "上链", "用于文件一致性校验和证据关联。"],
        ["危化品编号、危险等级、状态", "上链", "保证台账核心字段可追溯。"],
        ["领用、巡检、整改记录摘要", "上链", "保证异常闭环有链上证据。"],
        ["审计日志、提交日志、页面截图", "链下保存", "用于课程验收和答辩展示。"],
    ])
    add_para(doc, "EvidenceArchive 合约通过 hashToEvidenceId 映射支持哈希反查。监管人员在页面输入文件哈希后，系统调用 verifyHash 判断是否存在匹配存证；若 matched 为 true，则返回对应 evidenceId。LabSafetyLedger 合约通过 Chemical 和 SafetyRecord 两类结构记录危化品台账和安全操作历史，其中 warning 字段用于标记异常记录，方便监管端生成风险提示。")


def chapter_4(doc: Document, prepared: dict[str, Path]) -> None:
    add_heading(doc, "4 系统实现", 1)
    add_heading(doc, "4.1 后端服务实现", 2)
    add_para(doc, "后端入口为 backend/server.js，使用原生 Node.js HTTP 服务实现。服务启动后监听 8787 端口，一方面托管 frontend 目录下的静态页面，另一方面处理 /api 开头的接口请求。后端启动时读取 data 目录下的合约 ABI 和部署信息，并根据 backend/config.js 中的 WeBASE 地址发起链上交互。")
    add_para(doc, "后端配置已设置为 WEBBASE_FRONT=http://192.168.58.131:5002/WeBASE-Front，WEBBASE_WEB=http://192.168.58.131:5000，WEBASE_CONTRACT_PAGE=http://192.168.58.131:5002//WeBASE-Front/#/contract。本轮运行检查显示 WeBASE-Front 版本为 v3.1.1，群组为 group0，区块高度为 134，四个合约均能读取到地址和 contractId。")
    add_para(doc, "考虑到 WeBASE 或链上读请求在演示环境中可能响应较慢，后端对 /api/overview 的业务读链设置了 6.5 秒超时。如果读取超时，系统返回验收样例数据并在页面标注同步状态，避免答辩时出现页面空白。")
    add_heading(doc, "4.2 前端三端实现", 2)
    add_para(doc, "前端围绕登录页、PC 管理端、巡检移动端和监管端四个部分实现。登录页右上角提供入口面板，用户选择入口并输入对应账号后，系统会根据角色锁定端类型。PC 管理端提供总览、机构准入、用户身份、仓管视图、危化品台账、文件存证、智能研判和合约源码；巡检移动端强调现场任务、扫码核验、异常提交和离线回执；监管端强调审计、校验、风险、证据谱系和报告。")
    add_table(doc, "表4-1 三端页面实现", ["端", "关键页面", "实现重点"], [
        ["登录页", "首页、登录面板", "区分 PC 管理端、巡检移动端、监管端入口。"],
        ["PC 管理端", "总览、机构、用户、台账、存证、智能研判、源码", "管理业务配置和链上状态展示。"],
        ["巡检移动端", "任务、扫码、提交、离线回执", "适配手机尺寸，模拟现场巡检工作流。"],
        ["监管端", "总览、审计、校验、风险、谱系、报告", "从链上记录生成监管证据视角。"],
    ])
    add_heading(doc, "4.3 页面运行截图", 2)
    add_para(doc, "以下截图均来自本轮实际启动项目后使用浏览器登录截取，截图目录为 outputs/fresh-assets-v2。")
    add_image(doc, ASSETS / "02-login-panel.png", 5.85, "图4-1 登录页与三端入口选择面板")
    add_image(doc, ASSETS / "03-pc-overview.png", 5.85, "图4-2 PC 管理端总览工作台")
    add_image(doc, prepared["pc_collage"], 5.95, "图4-3 PC 管理端主要功能页面")
    add_image(doc, prepared["mobile_collage"], 5.95, "图4-4 巡检移动端现场工作流页面")
    add_image(doc, prepared["reg_collage"], 5.95, "图4-5 监管端审计、校验、风险和报告页面")
    add_heading(doc, "4.4 运行验证结果", 2)
    add_table(doc, "表4-2 本轮运行验证结果", ["检查项", "结果"], [
        ["启动端口", "项目通过 npm start 启动，服务地址为 http://localhost:8787，未使用 5173 或 5174。"],
        ["WeBASE 连通性", "npm run check 可读取 WeBASE-Front v3.1.1、group0 和区块高度 134。"],
        ["合约部署", "InstitutionAccess、UserIdentity、EvidenceArchive、LabSafetyLedger 均有部署地址。"],
        ["角色登录", "admin、warehouse、inspector、regulator 四类账号均可登录对应页面。"],
        ["页面截图", "登录页、PC 管理端、移动端、监管端共截取 21 张实际运行截图。"],
        ["异常兜底", "链上业务列表读取超时后页面展示验收样例数据，不影响答辩展示。"],
    ])
    add_para(doc, "通过上述验证可以说明，项目不是仅停留在合约文件层面，而是已经形成“合约部署—后端接口—三端页面—运行截图—说明书/PPT”的完整课程设计交付链路。")


def chapter_5(doc: Document) -> None:
    add_heading(doc, "5 系统总结", 1)
    add_heading(doc, "5.1 项目成果", 2)
    add_para(doc, "本项目完成了高校实验室危化品链上监管系统的课程设计实现。系统围绕真实管理场景，完成四个 Solidity 智能合约、一个 Node.js 后端服务、登录页与三端前端页面、WeBASE 链上交互、运行截图、设计说明书和答辩 PPT。项目能够通过一条命令启动，并在浏览器中展示完整业务流程。")
    add_numbered(doc, [
        "业务上，系统覆盖机构准入、用户身份、文件存证、危化品台账、巡检异常和监管复核等关键环节。",
        "技术上，系统使用 FISCO BCOS 和 WeBASE 完成合约部署和链上调用，后端封装统一 API，前端按角色展示不同页面。",
        "数据上，系统采用链上链下结合方式，链上保存可核验证据摘要，链下保存文件原文、截图和审计日志。",
        "展示上，系统提供 PC 管理端、巡检移动端和监管端三个视角，便于答辩时说明区块链在多主体协作中的价值。",
    ])
    add_heading(doc, "5.2 不足与改进方向", 2)
    add_para(doc, "当前项目以课程设计和答辩演示为主要目标，仍存在若干可以继续完善的方向：第一，文件上传仍以哈希演示为主，后续可以接入真实文件上传、自动计算哈希和对象存储；第二，前端账号采用本地演示账号，后续可以与链上身份和真实登录鉴权结合；第三，链上事件订阅尚未单独建立索引服务，后续可以通过事件监听生成更完整的审计时间线；第四，监管报告目前以页面展示为主，后续可以增加 PDF 或 Excel 导出。")
    add_para(doc, "总体来看，本项目能够清楚体现区块链在高校实验室危化品管理中的应用价值：通过链上哈希和交易回执增强证据可信，通过角色合约明确责任主体，通过三端页面将链上记录转化为可理解、可复核、可答辩的业务闭环。")


def build() -> None:
    prepared = prepare_doc_assets()
    doc = Document(str(TEMPLATE)) if TEMPLATE.exists() else Document()
    clear_body(doc)
    configure(doc)
    add_cover(doc)
    add_toc(doc)
    chapter_1(doc)
    doc.add_page_break()
    chapter_2(doc)
    doc.add_page_break()
    chapter_3(doc)
    doc.add_page_break()
    chapter_4(doc, prepared)
    doc.add_page_break()
    chapter_5(doc)
    doc.save(DOCX_PATH)
    print(DOCX_PATH)


if __name__ == "__main__":
    build()
