from __future__ import annotations

import shutil
import textwrap
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docx.text.paragraph import Paragraph
from PIL import Image, ImageDraw, ImageFont


ROOT = Path("D:/Codex/product")
OUT = ROOT / "outputs"
ASSETS = OUT / "fresh-assets-v2"
BUILD_ASSETS = OUT / "build-description-assets"
BUILD_ASSETS.mkdir(parents=True, exist_ok=True)

SOURCE_DOCX = OUT / "区块链项目设计说明书-目录格式版.docx"
OUTPUT_DOCX = OUT / "区块链项目设计说明书-作品搭建描述版.docx"


def font(size: int, bold: bool = False, mono: bool = False):
    candidates = []
    if mono:
        candidates.extend(["C:/Windows/Fonts/consola.ttf", "C:/Windows/Fonts/CascadiaMono.ttf"])
    candidates.extend([
        "C:/Windows/Fonts/msyhbd.ttc" if bold else "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf" if bold else "C:/Windows/Fonts/simsun.ttc",
    ])
    for candidate in candidates:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def fit_from_top(src: Path, size: tuple[int, int]) -> Image.Image:
    image = Image.open(src).convert("RGB")
    target_w, target_h = size
    scale = max(target_w / image.width, target_h / image.height)
    resized = image.resize((int(image.width * scale), int(image.height * scale)), Image.Resampling.LANCZOS)
    left = max(0, (resized.width - target_w) // 2)
    return resized.crop((left, 0, left + target_w, target_h))


def make_runtime_collage() -> Path:
    items = [
        ("02-login-panel.png", "登录与三端入口"),
        ("03-pc-overview.png", "PC管理端总览"),
        ("13-mobile-scan.png", "巡检移动端扫码"),
        ("20-reg-lineage.png", "监管端证据谱系"),
    ]
    cell_w, cell_h = 640, 360
    gap, label_h = 22, 44
    canvas = Image.new("RGB", (cell_w * 2 + gap * 3, (cell_h + label_h) * 2 + gap * 3), "#F8FAF7")
    draw = ImageDraw.Draw(canvas)
    label_font = font(24, True)
    for index, (name, label) in enumerate(items):
        row, col = divmod(index, 2)
        x = gap + col * (cell_w + gap)
        y = gap + row * (cell_h + label_h + gap)
        draw.rounded_rectangle((x, y, x + cell_w, y + cell_h + label_h), radius=16, fill="#FFFFFF", outline="#D8E7E2", width=2)
        shot = fit_from_top(ASSETS / name, (cell_w - 24, cell_h - 18))
        canvas.paste(shot, (x + 12, y + 12))
        draw.text((x + 18, y + cell_h + 8), label, fill="#102A2B", font=label_font)
    out = BUILD_ASSETS / "running-pages-collage.png"
    canvas.save(out, quality=92)
    return out


def selected_lines(path: Path, ranges: list[tuple[int, int]]) -> str:
    lines = path.read_text(encoding="utf-8").splitlines()
    output: list[str] = []
    for start, end in ranges:
        for number in range(start, min(end, len(lines)) + 1):
            output.append(f"{number:>4} | {lines[number - 1]}")
        output.append("     | ...")
    if output and output[-1].strip() == "| ...":
        output.pop()
    return "\n".join(output)


def code_image(title: str, code: str, filename: str) -> Path:
    title_font = font(28, True)
    code_font = font(20, mono=False)
    wrapped_lines: list[str] = []
    for line in code.splitlines():
        if len(line) <= 116:
            wrapped_lines.append(line)
            continue
        chunks = textwrap.wrap(line, width=116, subsequent_indent="       ")
        wrapped_lines.extend(chunks)

    width = 1650
    line_h = 31
    title_h = 64
    pad_x = 34
    pad_y = 24
    height = title_h + pad_y * 2 + line_h * len(wrapped_lines)
    image = Image.new("RGB", (width, height), "#0B1F24")
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 0, width, title_h), fill="#102A2B")
    for i, color in enumerate(["#EF4444", "#F59E0B", "#22C55E"]):
        draw.ellipse((24 + i * 28, 22, 40 + i * 28, 38), fill=color)
    draw.text((122, 17), title, fill="#E8FFFA", font=title_font)
    y = title_h + pad_y
    for line in wrapped_lines:
        draw.text((pad_x, y), line, fill="#D8F3EA", font=code_font)
        y += line_h
    out = BUILD_ASSETS / filename
    image.save(out, quality=94)
    return out


def make_code_images() -> dict[str, Path]:
    package = (ROOT / "package.json").read_text(encoding="utf-8")
    config = (ROOT / "backend/config.js").read_text(encoding="utf-8")
    startup_code = "\n".join([
        "// package.json",
        *package.splitlines()[0:15],
        "",
        "// backend/config.js",
        *config.splitlines()[0:12],
    ])
    return {
        "startup": code_image("启动脚本与 WeBASE 配置", startup_code, "code-startup-config.png"),
        "backend": code_image(
            "后端 API 路由与写链接口",
            selected_lines(ROOT / "backend/server.js", [(839, 895)]),
            "code-backend-api.png",
        ),
        "frontend": code_image(
            "前端账号、入口与角色隔离",
            selected_lines(ROOT / "frontend/app.js", [(1, 35)]),
            "code-frontend-portal.png",
        ),
        "contract": code_image(
            "LabSafetyLedger 合约结构与安全记录",
            selected_lines(ROOT / "contracts/LabSafetyLedger.sol", [(4, 30), (81, 119)]),
            "code-contract-ledger.png",
        ),
    }


def set_run_font(run, east="宋体", west="Times New Roman", size=12, bold=False) -> None:
    run.font.name = west
    run.font.size = Pt(size)
    run.bold = bold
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


def move_before(anchor, element) -> None:
    anchor._p.addprevious(element)


def insert_para(doc: Document, anchor, text: str, style: str | None = None, first_indent=True, bold=False, align=None):
    p = doc.add_paragraph()
    if style:
        p.style = style
    set_para(p, first_indent=first_indent, before=4 if style and "Heading" in style else 0, after=2)
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    east = "黑体" if style and "Heading" in style else "宋体"
    size = 14 if style == "Heading 2" else 12
    if style == "Heading 3":
        size = 12
    set_run_font(run, east=east, size=size, bold=bold or bool(style and "Heading" in style))
    move_before(anchor, p._p)
    return p


def caption(doc: Document, anchor, text: str):
    return insert_para(doc, anchor, text, first_indent=False, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)


def insert_picture(doc: Document, anchor, image: Path, width: float, caption_text: str, page_break_before=False):
    p = doc.add_paragraph()
    fmt = p.paragraph_format
    fmt.space_before = Pt(3)
    fmt.space_after = Pt(1)
    fmt.first_line_indent = None
    fmt.line_spacing = 1.0
    fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    fmt.keep_with_next = True
    fmt.page_break_before = page_break_before
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(image), width=Inches(width))
    move_before(anchor, p._p)
    caption(doc, anchor, caption_text)


def cell_text(cell, text: str, bold=False, fill=None) -> None:
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if fill:
        tc_pr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), fill)
        tc_pr.append(shd)
    p = cell.paragraphs[0]
    set_para(p, first_indent=False)
    run = p.add_run(text)
    set_run_font(run, size=10.5, bold=bold)


def insert_build_table(doc: Document, anchor):
    caption(doc, anchor, "表4-3 作品搭建结构说明")
    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for idx, header in enumerate(["层次", "项目文件", "搭建说明"]):
        cell_text(table.rows[0].cells[idx], header, bold=True, fill="D9EAF7")
    rows = [
        ["前端页面", "frontend/index.html、frontend/app.js、frontend/styles.css", "登录页与 PC 管理端、巡检移动端、监管端均由前端静态页面实现，按角色显示不同入口和菜单。"],
        ["后端服务", "backend/server.js、backend/config.js", "Node.js 服务监听 8787 端口，既托管前端页面，也提供 /api/health、/api/overview、/api/records 等接口。"],
        ["区块链合约", "contracts/*.sol、data/*.deployment.json", "FISCO BCOS 保存机构、用户、文件哈希和危化品记录；WeBASE-Front 负责合约部署与调用。"],
        ["数据存储", "data/audit-log.json、submission-log.json、链上交易", "项目没有单独 MySQL 数据库，采用链上存证加本地 JSON 日志的方式保存运行与验收数据。"],
    ]
    for row in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row):
            cell_text(cells[idx], value)
    anchor._p.addprevious(table._tbl)


def find_heading5(doc: Document):
    body_started = False
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if paragraph.style.name == "Heading 1" and text == "1 业务需求分析":
            body_started = True
        if body_started and paragraph.style.name == "Heading 1" and text.startswith("5 ") and "系统总结" in text:
            return paragraph
    raise RuntimeError("未找到“5 系统总结”标题")


def clone_paragraph_before(anchor, template) -> Paragraph:
    cloned = deepcopy(template._p)
    anchor._p.addprevious(cloned)
    return Paragraph(cloned, template._parent)


def set_toc_entry(paragraph, text: str, page: int, level: int) -> None:
    paragraph.clear()
    paragraph.style = "Heading 1"
    fmt = paragraph.paragraph_format
    fmt.left_indent = Inches(0 if level == 1 else 0.5 if level == 2 else 0.75)
    fmt.first_line_indent = None
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = Pt(22)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    run = paragraph.add_run(f"{text}\t{page}")
    set_run_font(run, size=12, bold=False)


def update_manual_toc(doc: Document) -> None:
    toc_items = [
        ("1 业务需求分析", 3, 1),
        ("1.1 项目背景", 3, 2),
        ("1.2 业务痛点与建设目标", 3, 2),
        ("1.3 用户角色与业务流程", 4, 2),
        ("1.4 功能需求与非功能需求", 5, 2),
        ("2 架构设计", 7, 1),
        ("2.1 系统总体架构", 7, 2),
        ("2.2 部署环境与运行方式", 7, 2),
        ("2.3 数据流与接口设计", 8, 2),
        ("2.4 项目目录与迁移说明", 9, 2),
        ("3 智能合约", 11, 1),
        ("3.1 合约模块划分", 11, 2),
        ("3.2 合约关键函数与事件", 11, 2),
        ("3.3 链上链下数据设计", 13, 2),
        ("4 系统实现", 14, 1),
        ("4.1 后端服务实现", 14, 2),
        ("4.2 前端三端实现", 14, 2),
        ("4.3 页面运行截图", 15, 2),
        ("4.4 运行验证结果", 15, 2),
        ("4.5 作品搭建描述", 17, 2),
        ("4.5.1 前端与页面搭建", 18, 3),
        ("4.5.2 后端接口与运行方式", 19, 3),
        ("4.5.3 区块链合约与 WeBASE 对接", 21, 3),
        ("4.5.4 数据存储说明", 22, 3),
        ("5 系统总结", 23, 1),
        ("5.1 项目成果", 23, 2),
        ("5.2 不足与改进方向", 23, 2),
    ]

    toc_title = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip().replace(" ", "") == "目录")
    body_start = next(
        i for i, p in enumerate(doc.paragraphs[toc_title + 1 :], start=toc_title + 1)
        if p.text.strip() == "1 业务需求分析"
    )
    toc_paragraphs = [
        p for p in doc.paragraphs[toc_title + 1 : body_start]
        if p.text.strip()
    ]
    anchor = doc.paragraphs[body_start - 1]
    top_template = toc_paragraphs[0]
    child_template = toc_paragraphs[1] if len(toc_paragraphs) > 1 else toc_paragraphs[0]

    while len(toc_paragraphs) < len(toc_items):
        template = child_template if len(toc_paragraphs) else top_template
        toc_paragraphs.append(clone_paragraph_before(anchor, template))

    for paragraph, (text, page, level) in zip(toc_paragraphs, toc_items):
        set_toc_entry(paragraph, text, page, level)

    for paragraph in toc_paragraphs[len(toc_items) :]:
        paragraph._element.getparent().remove(paragraph._element)


def build() -> None:
    if not SOURCE_DOCX.exists():
        candidates = sorted(OUT.glob("*说明书*.docx"), key=lambda p: p.stat().st_mtime, reverse=True)
        if not candidates:
            raise FileNotFoundError("未找到说明书 docx")
        source = candidates[0]
    else:
        source = SOURCE_DOCX
    shutil.copy2(source, OUTPUT_DOCX)

    runtime_collage = make_runtime_collage()
    code_images = make_code_images()

    doc = Document(str(OUTPUT_DOCX))
    anchor = find_heading5(doc)

    insert_para(doc, anchor, "4.5 作品搭建描述", "Heading 2", first_indent=False)
    insert_para(
        doc,
        anchor,
        "本系统采用“静态前端页面 + Node.js 后端服务 + WeBASE-Front + FISCO BCOS 智能合约”的搭建方式。运行时只需要在项目目录执行 npm start，后端会在 8787 端口同时提供前端页面和 API 接口，浏览器访问 http://localhost:8787 即可进入登录页。项目没有额外使用 MySQL 或 SQLite 数据库，关键业务证据写入区块链，本地 data 目录保存合约部署信息、审计日志和演示提交记录。",
    )
    insert_build_table(doc, anchor)
    insert_picture(doc, anchor, runtime_collage, 5.95, "图4-6 项目真实运行页面截图", page_break_before=True)

    insert_para(doc, anchor, "4.5.1 前端与页面搭建", "Heading 3", first_indent=False)
    insert_para(
        doc,
        anchor,
        "前端代码位于 frontend 目录。index.html 负责页面结构，styles.css 负责界面样式，app.js 负责登录、角色识别、接口请求和页面渲染。系统在前端定义 admin、warehouse、inspector、regulator 四类演示账号，并通过 portal 参数区分 PC 管理端、巡检移动端和监管端。登录成功后，页面会根据角色锁定对应端，避免不同角色混用功能。",
    )
    insert_picture(doc, anchor, code_images["frontend"], 5.95, "图4-7 前端角色入口与页面分流代码截图")

    insert_para(doc, anchor, "4.5.2 后端接口与运行方式", "Heading 3", first_indent=False)
    insert_para(
        doc,
        anchor,
        "后端入口为 backend/server.js，配置文件为 backend/config.js。package.json 中的 start 脚本直接执行 node backend/server.js。后端主要职责包括托管前端静态资源、读取 data 目录部署文件、封装 WeBASE-Front 请求、提供健康检查和业务接口，并在写入操作后保存审计日志。",
    )
    insert_picture(doc, anchor, code_images["startup"], 5.95, "图4-8 启动脚本与 WeBASE 配置代码截图")
    insert_picture(doc, anchor, code_images["backend"], 5.95, "图4-9 后端 API 路由与写链接口代码截图", page_break_before=True)

    insert_para(doc, anchor, "4.5.3 区块链合约与 WeBASE 对接", "Heading 3", first_indent=False)
    insert_para(
        doc,
        anchor,
        "区块链部分使用 FISCO BCOS 联盟链和 WeBASE-Front。项目中共有 InstitutionAccess、UserIdentity、EvidenceArchive、LabSafetyLedger 四个合约，其中 LabSafetyLedger 负责危化品台账和安全记录。后端通过 WeBASE-Front 的接口发送合约调用请求，链上保存危化品编号、操作类型、数据哈希、异常标记和交易回执等关键信息。",
    )
    insert_picture(doc, anchor, code_images["contract"], 5.95, "图4-10 危化品安全台账合约代码截图", page_break_before=True)

    insert_para(doc, anchor, "4.5.4 数据存储说明", "Heading 3", first_indent=False)
    insert_para(
        doc,
        anchor,
        "本作品的数据存储由两部分组成：一部分是链上数据，包括机构准入、用户角色、文件哈希、危化品台账和安全记录；另一部分是本地 JSON 文件，包括 data/deployment.json、data/*deployment.json、data/audit-log.json 和 data/submission-log.json。链上数据用于证明业务记录真实存在且不可随意篡改，本地 JSON 用于保存部署地址、contractId、审计摘要和答辩演示数据。",
    )

    update_manual_toc(doc)
    doc.save(OUTPUT_DOCX)
    print(OUTPUT_DOCX)


if __name__ == "__main__":
    build()
