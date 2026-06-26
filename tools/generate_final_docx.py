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


ROOT = Path("D:/Codex/product")
OUT = ROOT / "outputs"
ASSET_DIR = OUT / "doc-assets"
ASSET_DIR.mkdir(parents=True, exist_ok=True)

TEMPLATE = Path("D:/Downloads/Tencent-Document/QQ-Downloads/《区块链项目设计》设计说明书模板.docx")
DOCX_PATH = OUT / "高校实验室危化品领用与安全巡检存证系统设计说明书.docx"

PROJECT_TITLE = "基于 FISCO BCOS + WeBASE 的高校实验室危化品领用与安全巡检存证系统"
CHECK_BLOCK_NUMBER = "133"

COLORS = {
    "black": RGBColor(0, 0, 0),
    "muted": RGBColor(90, 90, 90),
    "header_fill": "D9EAF7",
}


def read_json(path: Path, fallback):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return fallback


def deployment_summary() -> dict[str, dict]:
    return {
        "LabSafetyLedger": read_json(ROOT / "data/deployment.json", {}),
        "InstitutionAccess": read_json(ROOT / "data/InstitutionAccess.deployment.json", {}),
        "UserIdentity": read_json(ROOT / "data/UserIdentity.deployment.json", {}),
        "EvidenceArchive": read_json(ROOT / "data/EvidenceArchive.deployment.json", {}),
    }


def first_existing(*names: str) -> Path | None:
    for name in names:
        path = OUT / name
        if path.exists():
            return path
    return None


def extract_template_logo() -> Path | None:
    if not TEMPLATE.exists():
        return None
    target = ASSET_DIR / "template-cover-logo.jpeg"
    try:
        with ZipFile(TEMPLATE) as archive:
            for name in ("word/media/image1.jpeg", "word/media/image1.jpg", "word/media/image1.png"):
                if name in archive.namelist():
                    target.write_bytes(archive.read(name))
                    return target
    except Exception:
        return None
    return None


def set_run_font(run, east: str = "宋体", west: str = "Times New Roman", size: float | None = 12,
                 bold: bool = False, color: RGBColor | None = None) -> None:
    run.font.name = west
    run.bold = bold
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), west)
    r_fonts.set(qn("w:hAnsi"), west)
    r_fonts.set(qn("w:eastAsia"), east)


def set_paragraph_format(paragraph, first_indent: bool = False, before: float = 0, after: float = 0) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = Pt(26)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    if first_indent:
        fmt.first_line_indent = Pt(24)


def add_body(doc: Document, text: str, first_indent: bool = True, align=None, bold: bool = False,
             size: float = 12, color: RGBColor | None = None):
    paragraph = doc.add_paragraph()
    set_paragraph_format(paragraph, first_indent=first_indent)
    if align is not None:
        paragraph.alignment = align
    run = paragraph.add_run(text)
    set_run_font(run, size=size, bold=bold, color=color)
    return paragraph


def add_heading(doc: Document, text: str, level: int) -> None:
    paragraph = doc.add_paragraph()
    set_paragraph_format(paragraph, first_indent=False, before=6 if level == 1 else 3)
    paragraph.style = f"Heading {level}" if level <= 3 else "Normal"
    run = paragraph.add_run(text)
    if level == 1:
        set_run_font(run, east="黑体", size=16, bold=True)
    elif level == 2:
        set_run_font(run, east="黑体", size=14, bold=True)
    else:
        set_run_font(run, east="黑体", size=12, bold=True)


def add_caption(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    set_paragraph_format(paragraph, first_indent=False)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(text)
    set_run_font(run, size=12, bold=True)


def add_bullets(doc: Document, items: list[str]) -> None:
    for index, item in enumerate(items, start=1):
        add_body(doc, f"（{index}）{item}")


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top: int = 90, start: int = 110, bottom: int = 90, end: int = 110) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for name, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{name}"))
        if node is None:
            node = OxmlElement(f"w:{name}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_cell_text(cell, text: str, bold: bool = False, fill: str | None = None, align=None) -> None:
    cell.text = ""
    if fill:
        set_cell_shading(cell, fill)
    set_cell_margins(cell)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    paragraph = cell.paragraphs[0]
    set_paragraph_format(paragraph, first_indent=False)
    if align is not None:
        paragraph.alignment = align
    run = paragraph.add_run(text)
    set_run_font(run, size=10.5, bold=bold)


def add_table(doc: Document, caption: str, headers: list[str], rows: list[list[str]]) -> None:
    add_caption(doc, caption)
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for index, header in enumerate(headers):
        set_cell_text(table.rows[0].cells[index], header, bold=True, fill=COLORS["header_fill"],
                      align=WD_ALIGN_PARAGRAPH.CENTER)
    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            set_cell_text(cells[index], value)
    spacer = doc.add_paragraph()
    set_paragraph_format(spacer, first_indent=False)


def add_picture(doc: Document, path: Path | None, width: float, caption: str) -> None:
    if not path or not path.exists():
        add_body(doc, f"（截图文件缺失：{path.name if path else '未找到'}）")
        return
    paragraph = doc.add_paragraph()
    set_paragraph_format(paragraph, first_indent=False)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    run.add_picture(str(path), width=Inches(width))
    add_caption(doc, caption)


def clear_document_body(doc: Document) -> None:
    body = doc._body._element
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def configure_document(doc: Document) -> None:
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.8)
        section.right_margin = Cm(2.6)
        section.header_distance = Cm(1.5)
        section.footer_distance = Cm(1.5)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(12)
    normal.font.color.rgb = COLORS["black"]

    for name, size in (("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)):
        style = styles[name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = COLORS["black"]

    section = doc.sections[0]
    header = section.header.paragraphs[0]
    header.text = PROJECT_TITLE
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_format(header, first_indent=False)
    set_run_font(header.runs[0], size=9, color=COLORS["muted"])

    footer = section.footer.paragraphs[0]
    footer.text = "《区块链项目设计》期末项目设计说明书"
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_format(footer, first_indent=False)
    set_run_font(footer.runs[0], size=9, color=COLORS["muted"])


def add_cover(doc: Document) -> None:
    logo = extract_template_logo()
    if logo:
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_format(paragraph, first_indent=False)
        paragraph.add_run().add_picture(str(logo), width=Inches(5.35))

    add_body(doc, "《区块链项目设计》期末项目", first_indent=False, align=WD_ALIGN_PARAGRAPH.CENTER,
             bold=True, size=16)

    title_table = doc.add_table(rows=1, cols=2)
    title_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    title_table.style = "Table Grid"
    set_cell_text(title_table.rows[0].cells[0], "题 目", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_text(title_table.rows[0].cells[1], PROJECT_TITLE, bold=True)

    doc.add_paragraph()

    info_rows = [
        ("学 院", "重庆超大城市数字化治理学院"),
        ("年 级", "2023级"),
        ("班 级", "1班"),
        ("专 业", "区块链工程"),
        ("学号", "请填写"),
        ("姓名", "请填写"),
    ]
    info_table = doc.add_table(rows=len(info_rows), cols=2)
    info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    info_table.style = "Table Grid"
    for row_index, (label, value) in enumerate(info_rows):
        set_cell_text(info_table.rows[row_index].cells[0], label, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text(info_table.rows[row_index].cells[1], value, bold=True)

    doc.add_paragraph()
    doc.add_paragraph()
    add_body(doc, "2026年6月", first_indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14)
    doc.add_page_break()


def add_toc(doc: Document) -> None:
    add_body(doc, "目 录", first_indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=16)
    for line in [
        "1 业务需求分析",
        "1.1 业务背景与场景痛点",
        "1.2 用户角色与业务流程",
        "1.3 功能需求与非功能需求",
        "2 架构设计",
        "2.1 总体架构",
        "2.2 数据流与接口设计",
        "2.3 三端界面设计",
        "3 智能合约",
        "3.1 合约拆分与部署结果",
        "3.2 核心合约设计",
        "3.3 上链数据与校验机制",
        "4 系统实现",
        "4.1 后端服务实现",
        "4.2 前端页面实现",
        "4.3 运行与测试结果",
        "5 系统总结",
    ]:
        add_body(doc, line, first_indent=False)
    doc.add_page_break()


def add_chapter_1(doc: Document) -> None:
    add_heading(doc, "1 业务需求分析", 1)
    add_heading(doc, "1.1 业务背景与场景痛点", 2)
    add_body(
        doc,
        "高校实验室危化品管理涉及实验室准入、人员授权、危化品入库、领用、巡检、异常整改和监管抽查等环节。"
        "这些环节通常由管理员、仓管员、巡检人员和监管人员共同完成，任何一方单独维护的数据库都难以证明记录没有被事后修改。"
        "本项目选择 FISCO BCOS 联盟链作为可信底座，将关键业务摘要、文件哈希和操作回执写入链上，形成可核验的证据闭环。",
    )
    add_body(
        doc,
        "与商品溯源类项目相比，本系统更关注责任边界和异常处置依据。系统不追求把所有原始文件都放到链上，"
        "而是保存机构编号、角色身份、危化品编号、业务动作、warning 标记、文件哈希和交易回执等关键证据。"
        "监管人员在需要复核时，可以通过哈希校验和审计清单确认某份资质、巡检照片或整改回执是否与链上记录一致。",
    )
    add_bullets(
        doc,
        [
            "机构资质、人员角色和危化品台账分散管理，监管抽查时需要跨系统核验。",
            "巡检照片、整改回执等文件如果只保存在本地，难以证明文件没有替换。",
            "异常记录和整改过程涉及多角色协作，需要记录操作人、时间和业务对象。",
            "课程答辩需要一个可运行、可截图、可验收的完整区块链应用，而不仅是合约代码。",
        ],
    )

    add_heading(doc, "1.2 用户角色与业务流程", 2)
    add_table(
        doc,
        "表1-1 系统角色与职责划分",
        ["角色", "主要职责", "系统入口"],
        [
            ["管理员", "机构准入、资质哈希上链、用户身份确权、合约部署与源码查看", "PC 管理端"],
            ["仓管员", "危化品登记、领用复核、异常整改记录、文件存证", "PC 管理端"],
            ["巡检人员", "扫码核验、现场巡检、异常上报、离线回执包补交", "巡检移动端"],
            ["监管人员", "审计清单查看、哈希校验、风险热力图和监管报告生成", "监管端"],
        ],
    )
    add_body(
        doc,
        "系统业务流程为：机构准入先完成实验室或企业主体建档；用户身份合约将管理员、仓管员、巡检人员和监管人员与机构绑定；"
        "仓管员登记危化品台账；巡检人员围绕具体危化品提交安全记录和异常标记；文件存证合约保存资质文件、巡检照片和整改回执的哈希；"
        "监管端再根据业务编号、文件哈希和审计回执进行复核。",
    )

    add_heading(doc, "1.3 功能需求与非功能需求", 2)
    add_table(
        doc,
        "表1-2 系统主要功能需求",
        ["模块", "功能需求"],
        [
            ["机构准入", "支持机构入驻、资质文件哈希上链、权限开通、暂停和注销。"],
            ["用户身份", "支持角色确权、角色变更、身份注销，并保留操作人和时间。"],
            ["文件存证", "支持文件哈希上传、业务类型关联、哈希校验和历史查询。"],
            ["危化品台账", "支持危化品登记、领用记录、安全巡检、异常预警和整改记录。"],
            ["智能研判", "根据链上覆盖率、warning 记录和角色完整性展示风险指数、审批中心和应急预案。"],
            ["监管审计", "提供审计清单、哈希校验、风险热力图、证据谱系和监管报告目录。"],
        ],
    )
    add_body(
        doc,
        "非功能需求包括四个方面：第一，链上数据应可追溯，关键写入操作返回交易哈希、区块号和状态；第二，系统入口按角色隔离，"
        "登录后只展示对应端的业务能力；第三，WeBASE 读取较慢时前端不能空白，后端需要提供超时保护和演示数据兜底；第四，页面需要满足课程演示，"
        "能够稳定运行、无控制台错误、无横向溢出，并保留完整截图和说明材料。",
    )


def add_chapter_2(doc: Document) -> None:
    add_heading(doc, "2 架构设计", 1)
    add_heading(doc, "2.1 总体架构", 2)
    add_body(
        doc,
        "系统采用“静态前端 + Node.js 后端 + WeBASE-Front + FISCO BCOS 合约”的分层结构。前端负责登录、业务操作和可视化展示；"
        "后端负责读取本地部署文件、封装 WeBASE-Front 请求、维护审计日志并聚合多合约查询；WeBASE-Front 负责合约编译、部署、交易发送和链上读取；"
        "FISCO BCOS group0 保存四个合约的链上状态和交易回执。",
    )
    add_table(
        doc,
        "表2-1 系统总体架构分层",
        ["层次", "组成", "作用"],
        [
            ["前端层", "frontend/index.html、frontend/app.js、frontend/styles.css", "提供登录页、PC 管理端、巡检移动端和监管端。"],
            ["服务层", "backend/server.js", "提供 API、静态资源、角色校验、审计日志、WeBASE 请求封装和聚合查询。"],
            ["链交互层", "WeBASE-Front v3.1.1", "提供合约编译、部署、trans/handle 调用、区块高度和本地账户查询。"],
            ["区块链层", "FISCO BCOS group0", "保存机构、用户、文件存证、危化品台账和安全记录。"],
            ["交付层", "outputs/、docs/、contracts/", "保存截图、设计说明书、答辩 PPT、部署说明和合约源码。"],
        ],
    )

    add_heading(doc, "2.2 数据流与接口设计", 2)
    add_body(
        doc,
        "后端 API 以 /api/overview 为核心聚合接口，页面加载时一次性获取链状态、合约部署信息、机构、用户、文件存证、危化品台账和审计记录。"
        "写入类接口根据角色进行限制，并在交易完成后追加 audit-log.json 与 submission-log.json，便于监管端形成审计清单和证据谱系。",
    )
    add_table(
        doc,
        "表2-2 后端接口设计",
        ["接口", "方法", "说明"],
        [
            ["/api/health", "GET", "检查 WeBASE-Front、群组、区块高度、本地用户和合约部署状态。"],
            ["/api/overview", "GET", "聚合链上与本地审计数据，供三端页面展示。"],
            ["/api/compile", "POST", "按模块编译 Solidity 合约。"],
            ["/api/deploy", "POST", "按模块部署合约并写入 data/ 部署文件。"],
            ["/api/institutions", "GET/POST", "查询机构列表或提交机构入驻交易。"],
            ["/api/users", "GET/POST", "查询用户列表或提交身份确权交易。"],
            ["/api/evidence", "GET/POST", "查询存证列表或上传文件哈希。"],
            ["/api/evidence/verify", "POST", "监管端校验文件哈希是否已经上链。"],
            ["/api/chemicals", "GET/POST", "查询或登记危化品台账。"],
            ["/api/records", "POST", "追加领用、巡检、整改等安全记录。"],
        ],
    )

    add_heading(doc, "2.3 三端界面设计", 2)
    add_body(
        doc,
        "前端使用一个静态页面承载三类入口。登录页右上角打开登录面板，用户选择 PC 管理端、巡检移动端或监管端并输入账号密码后，"
        "系统根据角色锁定对应端口。这样可以在同一个本地服务中展示完整业务，又避免登录后在系统内部随意跨端切换。",
    )
    add_picture(
        doc,
        first_existing("reference-style-final-login.png", "polish-login.png", "multi-login.png"),
        5.6,
        "图2-1 登录页与入口面板",
    )
    add_picture(
        doc,
        first_existing("reference-style-final-pc.png", "polish-pc-overview.png", "portal-final-pc.png"),
        5.8,
        "图2-2 PC 管理端总览与业务模块",
    )
    add_picture(
        doc,
        first_existing("mobile-linked-state-final.png", "reference-style-final-mobile.png", "portal-final-mobile.png"),
        4.2,
        "图2-3 巡检移动端现场工作流",
    )
    add_picture(
        doc,
        first_existing("reference-style-final-regulator.png", "polish-regulator.png", "portal-final-regulator.png"),
        5.8,
        "图2-4 监管端风险与审计视图",
    )

    add_heading(doc, "2.4 权限与安全设计", 2)
    add_body(
        doc,
        "系统后端根据请求头中的 X-Lab-Role 执行基础角色校验。管理员可以执行编译、部署、机构准入和身份确权；仓管员可以登记危化品和提交存证；"
        "巡检人员可以提交巡检记录和异常上报；监管人员可以执行哈希校验和查看监管视图。链上 LabSafetyLedger 合约还设置 owner 与 operators，"
        "保证只有授权操作者可以登记危化品和追加安全记录。",
    )


def add_chapter_3(doc: Document) -> None:
    deployments = deployment_summary()
    add_heading(doc, "3 智能合约", 1)
    add_heading(doc, "3.1 合约拆分与部署结果", 2)
    add_body(
        doc,
        "本项目没有把所有业务放入单一合约，而是拆分为机构准入、用户身份、文件存证和危化品台账四个合约。"
        "这种拆分方式可以让准入、身份、文件和业务记录分别查询，也方便监管端按业务编号、角色和文件哈希进行组合审计。",
    )
    add_table(
        doc,
        "表3-1 合约部署信息",
        ["合约", "职责", "链上地址", "contractId"],
        [
            [
                "InstitutionAccess",
                "机构入驻、资质哈希、权限变更",
                deployments["InstitutionAccess"].get("contractAddress", ""),
                str(deployments["InstitutionAccess"].get("contractId", "")),
            ],
            [
                "UserIdentity",
                "用户确权、角色变更、身份注销",
                deployments["UserIdentity"].get("contractAddress", ""),
                str(deployments["UserIdentity"].get("contractId", "")),
            ],
            [
                "EvidenceArchive",
                "文件哈希存证、哈希校验、存证查询",
                deployments["EvidenceArchive"].get("contractAddress", ""),
                str(deployments["EvidenceArchive"].get("contractId", "")),
            ],
            [
                "LabSafetyLedger",
                "危化品登记、安全记录、异常预警",
                deployments["LabSafetyLedger"].get("contractAddress", ""),
                str(deployments["LabSafetyLedger"].get("contractId", "")),
            ],
        ],
    )

    add_heading(doc, "3.2 核心合约设计", 2)
    add_table(
        doc,
        "表3-2 合约核心函数",
        ["合约", "核心函数", "设计说明"],
        [
            ["InstitutionAccess", "applyEnterprise、uploadQualification、changePermission、getInstitution", "记录机构基础信息、资质哈希和权限状态。"],
            ["UserIdentity", "registerUser、updateRole、deactivateUser、getUser", "绑定用户编号、姓名、角色、机构和链上账户。"],
            ["EvidenceArchive", "uploadEvidence、verifyHash、getEvidence", "按 evidenceId 保存文件哈希，并建立 hashToEvidenceId 映射用于校验。"],
            ["LabSafetyLedger", "registerChemical、addSafetyRecord、getChemical、getRecord", "保存危化品基础信息和多条安全记录，warning=true 表示异常重点。"],
        ],
    )
    add_body(
        doc,
        "LabSafetyLedger 合约使用 Chemical 结构体保存危化品编号、名称、危险等级、实验室、保管人、状态、创建时间和创建者；"
        "SafetyRecord 结构体保存动作、操作人、地点、数量、备注、数据哈希、异常标记、时间戳和提交账户。"
        "每一次领用、巡检或整改都会追加到 records 映射中，监管端可以按 chemicalId 查看完整轨迹。",
    )
    add_body(
        doc,
        "EvidenceArchive 合约不保存文件原文，只保存 evidenceId、文件名、文件哈希、业务类型、关联对象、上传人和时间戳。"
        "verifyHash 函数通过文件哈希反查 evidenceId，适合监管人员在抽查资质文件、巡检照片或整改回执时做一致性校验。",
    )

    add_heading(doc, "3.3 上链数据与校验机制", 2)
    add_body(
        doc,
        "链上只保存必要证据摘要。PDF、照片、整改单等原始文件仍保存在链下，系统计算文件哈希后上传到 EvidenceArchive。"
        "这样可以降低链上存储成本，避免把隐私文件直接公开，同时保留文件完整性校验能力。"
        "一旦文件内容被替换，重新计算得到的哈希将无法通过 /api/evidence/verify 与链上记录匹配。",
    )
    add_table(
        doc,
        "表3-3 上链数据分类",
        ["数据类型", "是否上链", "原因"],
        [
            ["机构编号、资质哈希、权限状态", "上链", "作为准入资格和监管复核依据。"],
            ["用户编号、角色、所属机构、账户", "上链", "明确操作责任边界。"],
            ["文件原文、照片原图", "不上链", "体积大且涉及隐私，链下保存即可。"],
            ["文件哈希、业务类型、关联对象", "上链", "用于证明文件未被替换。"],
            ["危化品编号、安全记录、warning 标记", "上链", "用于形成异常处置和事故追责链路。"],
        ],
    )


def add_chapter_4(doc: Document) -> None:
    add_heading(doc, "4 系统实现", 1)
    add_heading(doc, "4.1 后端服务实现", 2)
    add_body(
        doc,
        "后端使用原生 Node.js HTTP 服务实现，入口文件为 backend/server.js。服务启动后同时提供静态页面和 /api/ 接口。"
        "后端读取 data/ 目录中的合约部署文件和 ABI，根据模块名称组织 WeBASE-Front 请求，向 /contract/contractCompile、/contract/save、/contract/deploy 和 /trans/handle 发送 JSON 数据。",
    )
    add_body(
        doc,
        "为了适应演示环境中 WeBASE 读请求偶尔较慢的问题，/api/overview 对链上读取设置 6.5 秒超时。"
        "如果机构、用户、文件或危化品列表没有在限定时间内返回，后端会返回 fallback 标记和内置演示数据，页面仍能完整展示，同时合约地址、区块高度和健康检查继续来自实时 WeBASE 接口。",
    )
    add_table(
        doc,
        "表4-1 后端关键文件",
        ["文件", "作用"],
        [
            ["backend/server.js", "HTTP 服务、静态资源、API 路由、WeBASE 请求、审计日志和聚合查询。"],
            ["backend/config.js", "WeBASE Web、WeBASE-Front、群组、端口和默认用户配置。"],
            ["data/*.deployment.json", "记录各合约部署地址、contractId、部署时间和用户地址。"],
            ["data/audit-log.json", "记录交易动作、业务对象、回执、区块号和交易哈希。"],
            ["data/submission-log.json", "记录带 payload 的业务提交，供监管端证据谱系使用。"],
        ],
    )

    add_heading(doc, "4.2 前端页面实现", 2)
    add_body(
        doc,
        "前端由 frontend/index.html、frontend/app.js 和 frontend/styles.css 组成，没有引入复杂构建流程。"
        "页面启动后根据 URL 中的 portal 参数和登录角色决定展示 PC 管理端、巡检移动端或监管端。"
        "PC 管理端采用侧边栏模块化布局，巡检端采用手机工作流样式，监管端采用驾驶舱与审计清单结合的布局。",
    )
    add_table(
        doc,
        "表4-2 三端实现内容",
        ["端口", "导航模块", "实现重点"],
        [
            ["PC 管理端", "总览、机构准入、用户身份、仓管复核、危化品台账、文件存证、智能研判、合约源码", "面向管理员和仓管员，覆盖日常管理与链上操作。"],
            ["巡检移动端", "现场看板、今日任务、扫码核验、巡检上报、离线回执", "面向现场巡检，突出任务清单、异常标记和移动提交。"],
            ["监管端", "监管总览、审计清单、哈希校验、风险热力图、证据谱系、报告目录", "面向监管抽查，突出校验、追溯和报告。"],
        ],
    )

    add_heading(doc, "4.3 运行与测试结果", 2)
    add_body(
        doc,
        f"本次重写文档前已在本地运行项目。执行 npm run check 后，系统成功连接 WeBASE-Front v3.1.1，群组为 group0，"
        f"本地测试用户为 0x7b1bb0dc2db5207bfba4409163d767dec6766ed8，读取到区块高度 {CHECK_BLOCK_NUMBER}，四个合约均有链上地址和 contractId。"
        "业务聚合列表在 6.5 秒保护线内未完全返回，因此后端按设计启用了演示数据兜底，返回机构 1 条、用户 3 条、文件存证 3 条、危化品台账 1 条。",
    )
    add_body(
        doc,
        "随后使用 Playwright 冒烟脚本运行 npm run ui:smoke，管理员、仓管员、巡检人员、监管人员四个角色均可登录。"
        "检查结果显示各端导航项符合预期，浏览器控制台无 error 或 warning，请求失败列表为空，页面无横向溢出。"
        "本次没有执行会写入链上或本地审计日志的 e2e 脚本，以避免新增无关测试数据。",
    )
    add_table(
        doc,
        "表4-3 运行验证结果",
        ["检查项", "结果"],
        [
            ["本地启动", "npm start 可启动服务，默认地址 http://localhost:8787。"],
            ["链环境", "WeBASE Web 为 http://192.168.58.131:5000，WeBASE-Front 为 http://192.168.58.131:5002/WeBASE-Front。"],
            ["健康检查", f"npm run check 通过，WeBASE 版本 v3.1.1，group0 区块高度 {CHECK_BLOCK_NUMBER}。"],
            ["合约部署", "InstitutionAccess、UserIdentity、EvidenceArchive、LabSafetyLedger 四个合约均已部署。"],
            ["UI 冒烟", "admin、warehouse、inspector、regulator 四个角色通过，控制台无错误，请求无失败。"],
            ["哈希样例", "危化品使用资质.pdf 的哈希可通过 /api/evidence/verify 校验，对应 EVI-QUAL-001。"],
        ],
    )

    add_heading(doc, "4.4 部署与使用说明", 2)
    add_body(
        doc,
        "项目运行前需要 Node.js 18 或以上版本。进入项目根目录后执行 npm start 即可启动本地服务。"
        "三个入口分别为 http://localhost:8787/?portal=pc、http://localhost:8787/?portal=mobile 和 http://localhost:8787/?portal=regulator。",
    )
    add_table(
        doc,
        "表4-4 登录账号",
        ["入口", "账号", "密码"],
        [
            ["PC 管理端", "admin", "123456"],
            ["仓管角色", "warehouse", "123456"],
            ["巡检移动端", "inspector", "123456"],
            ["监管端", "regulator", "123456"],
        ],
    )


def add_chapter_5(doc: Document) -> None:
    add_heading(doc, "5 系统总结", 1)
    add_body(
        doc,
        "本项目围绕高校实验室危化品监管场景，完成了从链上合约、后端接口到三端前端页面的完整课程设计。"
        "系统通过四个 Solidity 合约划分机构准入、用户身份、文件存证和危化品台账职责，通过 Node.js 后端统一封装 WeBASE-Front 调用，"
        "通过 PC 管理端、巡检移动端和监管端展示多角色协作流程。",
    )
    add_body(
        doc,
        "项目的主要特点是把“为什么需要区块链”落到具体证据上：机构资质用哈希证明，用户角色用链上身份确认，危化品安全记录用交易回执追溯，"
        "异常整改用 warning 标记和文件存证串联，监管端再通过哈希校验、证据谱系和报告目录形成处置依据。"
        "这使系统不只是展示页面，而是能够说明链上数据如何支持责任追溯和监管复核。",
    )
    add_heading(doc, "5.1 不足与改进方向", 2)
    add_bullets(
        doc,
        [
            "当前文件只保存哈希，后续可以接入真实文件上传服务和对象存储，自动计算文件哈希。",
            "当前角色校验主要由后端完成，后续可以把更细粒度的业务权限写入合约或链上权限表。",
            "WeBASE 读请求较慢时依赖演示数据兜底，后续可以增加链上事件订阅、本地索引和增量同步。",
            "巡检移动端当前为课程演示界面，后续可以对接真实二维码、摄像头拍照和离线缓存。",
            "监管报告目录当前为页面展示，后续可以导出正式 Word 或 PDF 报告并附带交易回执清单。",
        ],
    )
    add_heading(doc, "5.2 结论", 2)
    add_body(
        doc,
        "综合运行结果和页面检查，系统已经满足区块链项目设计课程对业务分析、架构设计、智能合约、系统实现和测试验收的要求。"
        "最终交付物包括 Solidity 合约、Node.js 后端、三端前端页面、部署说明、运行截图、设计说明书和答辩 PPT，能够支撑课堂演示和期末答辩。",
    )


def build_doc() -> None:
    doc = Document(str(TEMPLATE)) if TEMPLATE.exists() else Document()
    clear_document_body(doc)
    configure_document(doc)
    add_cover(doc)
    add_toc(doc)
    add_chapter_1(doc)
    doc.add_page_break()
    add_chapter_2(doc)
    doc.add_page_break()
    add_chapter_3(doc)
    doc.add_page_break()
    add_chapter_4(doc)
    doc.add_page_break()
    add_chapter_5(doc)

    doc.save(DOCX_PATH)
    print(DOCX_PATH)


if __name__ == "__main__":
    build_doc()
