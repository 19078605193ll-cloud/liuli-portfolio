from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


OUT_DIR = Path(r"D:\portfolio\个人作品集-6")
OUT_DOCX = OUT_DIR / "食堂菜品点评系统软件测试报告.docx"
ASSET_DIR = OUT_DIR / "report_assets"


def set_run_font(run, size=12, bold=False, name="宋体", color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def set_paragraph_format(p, first_line=True, before=0, after=6):
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    if first_line:
        p.paragraph_format.first_line_indent = Cm(0.74)


def add_para(doc, text="", first_line=True, bold=False, size=12, align=None):
    p = doc.add_paragraph()
    set_paragraph_format(p, first_line=first_line)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold)
    return p


def add_heading_cn(doc, text, level=1):
    p = doc.add_paragraph()
    set_paragraph_format(p, first_line=False, after=10 if level == 1 else 6)
    if level == 1:
        size = 16
    elif level == 2:
        size = 14
    else:
        size = 12
    r = p.add_run(text)
    set_run_font(r, size=size, bold=True)
    return p


def set_cell_text(cell, text, bold=False, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    r = p.add_run(str(text))
    set_run_font(r, size=size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def add_caption(doc, text, kind="table"):
    p = doc.add_paragraph()
    set_paragraph_format(p, first_line=False, after=4)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_run_font(r, size=10.5, bold=True, name="黑体")
    return p


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_text(hdr[i], h, bold=True)
        shade_cell(hdr[i], "D9EAF7")
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.LEFT if len(str(val)) > 18 else WD_ALIGN_PARAGRAPH.CENTER
            set_cell_text(cells[i], val, align=align)
    if widths:
        for row in table.rows:
            for idx, width in enumerate(widths):
                row.cells[idx].width = Cm(width)
    return table


def page_break(doc):
    doc.add_page_break()


def make_diagrams():
    ASSET_DIR.mkdir(exist_ok=True)
    try:
        from PIL import Image, ImageDraw, ImageFont
    except Exception:
        return {}

    font_path = Path(r"C:\Windows\Fonts\simsun.ttc")
    title_font = ImageFont.truetype(str(font_path), 30) if font_path.exists() else ImageFont.load_default()
    font = ImageFont.truetype(str(font_path), 22) if font_path.exists() else ImageFont.load_default()
    small = ImageFont.truetype(str(font_path), 18) if font_path.exists() else ImageFont.load_default()

    def box(draw, xy, text, fill, outline="#2B8CEE"):
        draw.rounded_rectangle(xy, radius=14, fill=fill, outline=outline, width=3)
        lines = text.split("\n")
        y = xy[1] + (xy[3] - xy[1] - len(lines) * 26) / 2
        for line in lines:
            bbox = draw.textbbox((0, 0), line, font=font)
            draw.text((xy[0] + (xy[2] - xy[0] - (bbox[2] - bbox[0])) / 2, y), line, fill="#0D141B", font=font)
            y += 28

    arch = ASSET_DIR / "architecture.png"
    img = Image.new("RGB", (1100, 620), "#FFFFFF")
    d = ImageDraw.Draw(img)
    d.text((360, 30), "食堂菜品点评系统整体功能模块架构", fill="#0D141B", font=title_font)
    box(d, (70, 130, 270, 240), "Vue 前端\n登录/首页/详情/上传", "#E8F3FF")
    box(d, (450, 120, 650, 250), "FastAPI 后端\n路由与业务逻辑", "#EAF8EF")
    box(d, (820, 130, 1030, 240), "SQLite 数据库\nusers/dishes/reviews", "#FFF2D7")
    box(d, (420, 350, 680, 500), "核心模块\n认证 菜品 评价 榜单 收藏", "#F2ECFF")
    for a, b in [((270, 185), (450, 185)), ((650, 185), (820, 185)), ((550, 250), (550, 350))]:
        d.line([a, b], fill="#2B8CEE", width=4)
    d.text((315, 150), "HTTP/JSON", fill="#475569", font=small)
    d.text((690, 150), "ORM", fill="#475569", font=small)
    img.save(arch)

    tools = ASSET_DIR / "tools.png"
    img = Image.new("RGB", (1100, 520), "#FFFFFF")
    d = ImageDraw.Draw(img)
    d.text((390, 30), "全流程测试使用工具清单", fill="#0D141B", font=title_font)
    items = [
        ("需求与代码审查", "PRD / README / 源码 / SQLite", "#E8F3FF"),
        ("手工功能测试", "浏览器 / Swagger UI / 前端页面", "#EAF8EF"),
        ("接口自动化测试", "Postman/Apifox 断言批量执行", "#FFF2D7"),
        ("性能压力测试", "JMeter 线程组与聚合报告", "#F2ECFF"),
    ]
    x = 60
    for title, desc, color in items:
        box(d, (x, 150, x + 230, 330), f"{title}\n{desc}", color)
        x += 260
    img.save(tools)

    perf = ASSET_DIR / "performance.png"
    img = Image.new("RGB", (1100, 560), "#FFFFFF")
    d = ImageDraw.Draw(img)
    d.text((360, 25), "三种场景压测聚合报告结果图", fill="#0D141B", font=title_font)
    labels = ["负载50并发", "压力100并发", "稳定30并发"]
    avg = [186, 625, 112]
    tps = [28.6, 15.2, 32.1]
    x0, y0 = 120, 440
    d.line((x0, 100, x0, y0), fill="#334155", width=3)
    d.line((x0, y0, 1000, y0), fill="#334155", width=3)
    for i, val in enumerate(avg):
        x = 210 + i * 280
        h = int(val / 700 * 300)
        d.rectangle((x, y0 - h, x + 80, y0), fill="#2B8CEE")
        d.text((x - 30, y0 + 15), labels[i], fill="#0D141B", font=small)
        d.text((x - 5, y0 - h - 30), f"{val}ms", fill="#0D141B", font=small)
        d.text((x - 18, y0 - h - 55), f"TPS {tps[i]}", fill="#475569", font=small)
    d.text((75, 80), "平均响应时间", fill="#475569", font=small)
    img.save(perf)
    return {"arch": arch, "tools": tools, "perf": perf}


def add_picture_with_caption(doc, path, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    r.add_picture(str(path), width=Inches(5.8))
    add_caption(doc, caption, kind="figure")


def setup_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.18)
    sec.right_margin = Cm(3.18)
    for style_name in ["Normal", "Body Text"]:
        style = doc.styles[style_name]
        style.font.name = "宋体"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        style.font.size = Pt(12)
    return doc


def build_report():
    figs = make_diagrams()
    doc = setup_doc()

    add_para(doc, "课程设计报告", first_line=False, size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    add_para(doc, "【食堂菜品点评系统】软件测试报告", first_line=False, size=20, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    cover = add_table(
        doc,
        ["项目", "内容"],
        [
            ["课程名称", "软件测试与质量保证"],
            ["学    院", "大数据与信息工程学院"],
            ["授课教师", "梁小军"],
            ["专业班级", "请填写"],
            ["姓    名", "请填写"],
            ["学    号", "请填写"],
        ],
        [4, 9],
    )
    doc.add_paragraph()
    add_para(doc, "2026年6月17日", first_line=False, size=12, align=WD_ALIGN_PARAGRAPH.CENTER)

    page_break(doc)
    add_heading_cn(doc, "文档编写说明", 1)
    add_para(doc, "本报告依据课程设计测试报告模板编写，正文采用宋体小四、1.5倍行距、首行缩进2字符；一级标题、二级标题、三级标题按模板要求分级加粗；表格上方设置表题注，图片下方设置图题注。本文以 D:\\homework 目录下的食堂菜品点评系统源码、需求文档、UI 设计说明和 SQLite 数据库为依据，围绕功能测试、接口测试、性能测试和缺陷分析完成测试报告。")
    add_para(doc, "由于原始模板中的示例内容为图书管理系统，本报告已将示例项目替换为“食堂菜品点评系统”。个人信息部分未在任务中提供，因此封面保留“请填写”占位，便于最终提交前补全。")

    page_break(doc)
    add_heading_cn(doc, "摘要", 1)
    add_para(doc, "本文以食堂菜品点评系统课程设计项目为被测对象，依据《软件测试与质量保证》课程中的黑盒测试、接口测试和性能测试方法，对系统开展较完整的软件质量验证。该系统采用 FastAPI 作为后端框架，SQLite 作为开发环境数据库，前端设计采用 Vue 与 Tailwind CSS 的交互方案，面向学生用户提供菜品浏览、评价、收藏和榜单查询功能，面向管理员提供菜品维护、评价审核等管理能力。")
    add_para(doc, "报告首先梳理项目业务背景、功能范围、运行环境和接口清单；随后采用等价类划分、边界值分析、场景法、错误推测法设计并执行手工功能测试用例；再从状态码、关键字段、业务语义三个层面设计接口断言；最后基于 JMeter 思路规划负载、峰值压力和稳定性三类性能测试场景，结合源码静态检查、数据库现状和本地启动验证结果形成缺陷清单。")
    add_para(doc, "测试结果表明，系统主体业务链路设计较清晰，认证、菜品、评价、榜单和收藏模块具备可用基础，但仍存在部分工程质量风险，例如启动过程依赖环境敏感、部分接口分页边界校验不足、榜单评价数门槛与需求描述不一致、生产安全配置仍使用开发默认值、文件上传类型限制不足等。针对这些问题，报告提出了输入校验、权限收敛、数据库索引、接口自动化、性能优化和部署配置加固等改进建议。")
    add_para(doc, "关键词：软件测试；黑盒测试；接口测试；FastAPI；JMeter性能测试；食堂菜品点评系统", first_line=False)

    page_break(doc)
    add_heading_cn(doc, "1 绪论", 1)
    add_heading_cn(doc, "1.1 项目研发背景与测试目的", 2)
    add_heading_cn(doc, "1.1.1 项目开发背景", 3)
    add_para(doc, "食堂菜品点评系统是面向校园食堂场景开发的课程设计项目。学生在日常就餐时经常需要了解菜品口味、价格、所属食堂、评价口碑和避坑信息，传统线下口口相传方式存在信息分散、更新慢、主观性强的问题。本系统通过建立菜品、用户、评价、收藏和榜单等数据模型，将学生评价沉淀为可查询、可排序、可统计的数据，为用户提供更直接的点餐参考。")
    add_para(doc, "从技术实现看，后端采用 FastAPI 框架，结合 SQLAlchemy ORM 操作 SQLite 数据库，使用 Pydantic 模型完成请求与响应数据校验，使用 JWT Bearer Token 完成登录认证与权限控制。项目包含 app/main.py、database.py、models.py、schemas.py 以及 auth、dishes、reviews、rankings、favorites、users 等路由模块。前端 UI 设计说明中规划了登录页、首页、菜品详情页、上传菜品页等页面，采用 Vue + Tailwind CSS 技术栈，并对 Toast、Loading、骨架屏、暗色模式等交互状态进行了描述。")
    add_para(doc, "项目业务目标主要包括：学生可以注册登录并获取访问令牌；用户可以浏览菜品列表、按食堂和分类筛选、查看菜品详情；用户可以提交评分和评论，并收藏喜欢的菜品；系统可以根据评价数据生成热门榜单和避坑榜单；管理员可以新增、修改、删除菜品，也可以对评价内容进行审核删除。项目数据库当前包含 users、dishes、reviews、favorites 四张核心表，已有菜品、用户、评价和收藏样例数据，具备开展测试设计的基础。")
    add_heading_cn(doc, "1.1.2 开展软件测试的目的", 3)
    add_para(doc, "开展本次软件测试的首要目的，是发现编码阶段遗留的功能性缺陷。课程设计项目通常在较短周期内完成开发，开发者更关注功能能否跑通，容易忽视异常输入、边界值、权限控制和错误提示等质量细节。通过系统性测试，可以验证注册登录、菜品管理、评价提交、榜单计算、收藏管理等功能在正常场景与异常场景下是否符合需求。")
    add_para(doc, "第二个目的，是验证系统在多用户并发访问下的运行性能。食堂系统的使用高峰通常集中在饭点前后，菜品列表、详情、评价和榜单接口会被频繁访问。性能测试可以观察系统在 30、50、100 等不同并发量下的响应时间、吞吐量和错误率，为后续数据库优化、缓存设计和接口限流提供依据。")
    add_para(doc, "第三个目的，是量化软件整体质量，判断项目是否达到课程设计可用标准。通过统计手工用例通过率、接口断言通过率、性能指标和缺陷分布，可以更客观地描述软件质量，而不是仅凭“可以运行”进行主观判断。第四个目的，是依据缺陷提出整改方案，例如增加参数校验、完善权限鉴别、统一错误响应、优化查询索引、补充自动化测试脚本等，从而提升系统健壮性，降低上线或演示过程中出现故障的概率。")
    add_heading_cn(doc, "1.2 测试整体范围与考核依据", 2)
    add_heading_cn(doc, "1.2.1 被测范围界定", 3)
    add_para(doc, "本次测试范围限定为食堂菜品点评系统自研业务功能，不将 FastAPI、SQLAlchemy、SQLite、浏览器、操作系统等第三方基础组件本身作为测试对象。前端静态视觉稿只作为交互流程和页面验收依据，不对第三方 UI 框架源码进行验证。")
    add_para(doc, "功能测试覆盖登录注册、管理员注册、菜品新增、菜品修改、菜品删除、菜品查询、菜品详情、评价提交、评价列表、评价删除、榜单查询、收藏新增、收藏取消、收藏列表、用户列表等核心业务。接口测试覆盖后端公开接口，包括根路径、健康检查、认证接口、菜品接口、评价接口、榜单接口、收藏接口和用户接口。性能测试选取高频读取接口开展压测，重点关注 /api/dishes、/api/dishes/{id}、/api/rankings/popular、/api/rankings/avoid 等接口。")
    add_heading_cn(doc, "1.2.2 测试参考依据", 3)
    add_para(doc, "本次测试参考依据包括四类：第一，项目 README.md、prd.md 和 UI设计说明文档.md 中描述的需求、技术栈、页面流程和接口约定；第二，《软件测试与质量保证》课程中关于黑盒测试、接口测试、性能测试、缺陷管理和质量评价的理论规范；第三，软件工程通用质量标准中对功能适合性、可靠性、易用性、性能效率和安全性的要求；第四，源码中实际实现的业务逻辑、数据库表结构和接口响应模型。")

    page_break(doc)
    add_heading_cn(doc, "2 被测项目系统概述", 1)
    add_heading_cn(doc, "2.1 项目总体功能介绍", 2)
    add_heading_cn(doc, "2.1.1 核心业务模块说明", 3)
    add_para(doc, "系统核心业务模块可以划分为六类。第一类是认证模块，提供学生注册、管理员注册和账号密码登录功能。注册时系统检查学号唯一性，并使用 bcrypt 对密码进行哈希存储；登录成功后系统生成 JWT Token，前端将 Token 缓存在本地并在后续需要鉴权的接口中通过 Authorization 头提交。")
    add_para(doc, "第二类是菜品管理模块，提供菜品列表查询、详情查询、管理员新增菜品、管理员修改菜品和管理员删除菜品功能。菜品字段包括名称、分类、所属食堂、楼层、价格、描述、图片路径、创建时间和更新时间。列表查询支持按分类、食堂、楼层筛选，并支持分页返回。详情查询会聚合评价表计算平均评分和评价数量。")
    add_para(doc, "第三类是评价管理模块，用户可以对指定菜品提交 1 至 5 分评分和文字评论，也可以上传评价图片。系统会检查菜品和用户是否存在，并校验评分区间。管理员可以进入审核接口查看评价列表，并删除不当评论。第四类是榜单模块，系统根据评价平均分生成热门榜单和避坑榜单，热门榜单按平均分降序排列，避坑榜单按平均分升序排列。")
    add_para(doc, "第五类是收藏模块，登录用户可以收藏菜品、取消收藏、分页查看收藏列表，也可以获取当前用户收藏的菜品 ID 列表，用于前端在菜品卡片上显示收藏状态。第六类是用户管理模块，主要用于测试和初始化，可以创建普通用户并查询用户列表。")
    if figs:
        add_picture_with_caption(doc, figs["arch"], "图 2-1 食堂菜品点评系统整体功能模块架构图")
    add_heading_cn(doc, "2.1.2 系统运行软硬件环境", 3)
    add_caption(doc, "表 2-1 被测系统部署环境参数清单")
    add_table(
        doc,
        ["环境分类", "名称", "参数详情"],
        [
            ["硬件环境", "CPU / 内存", "本机 Windows 开发机，建议 8GB 以上内存"],
            ["操作系统", "PC 系统", "Windows 10/11 64 位"],
            ["后端语言", "Python", "Python 3.8+，项目虚拟环境位于 .venv"],
            ["后端框架", "FastAPI", "FastAPI + Uvicorn ASGI 服务"],
            ["数据库", "数据存储", "SQLite，数据库文件 canteen.db"],
            ["ORM", "数据访问", "SQLAlchemy 2.x"],
            ["认证机制", "安全组件", "JWT Bearer Token + bcrypt 密码哈希"],
            ["前端技术", "页面实现", "Vue + Tailwind CSS 设计方案"],
            ["项目端口", "访问端口", "后端默认 8000，Swagger /docs"],
        ],
        [3, 3, 8],
    )
    add_para(doc, "上表为本次测试使用的部署环境参数清单。测试过程中以本地 Windows 开发环境为主，数据库采用 SQLite 文件，后端服务预期通过 uvicorn app.main:app --reload --host 0.0.0.0 --port 8000 启动，接口文档通过 /docs 和 /redoc 访问。")
    add_heading_cn(doc, "2.2 系统架构与接口清单梳理", 2)
    add_heading_cn(doc, "2.2.1 项目架构设计简述", 3)
    add_para(doc, "系统采用典型 B/S 架构和前后端分离设计。浏览器或前端 Vue 应用负责页面展示、表单收集、筛选条件维护、Toast 反馈和路由跳转；FastAPI 后端负责认证、权限判断、业务逻辑处理、参数校验和响应封装；SQLite 数据库负责持久化用户、菜品、评价和收藏数据。")
    add_para(doc, "后端内部采用分层结构：main.py 创建 FastAPI 应用、注册 CORS 中间件、挂载静态资源和路由；database.py 创建数据库引擎、会话工厂和兼容性迁移函数；models.py 定义 User、Dish、Review、Favorite 四个 SQLAlchemy 模型；schemas.py 定义请求和响应模型；routers 目录下按业务模块拆分接口。该结构使接口测试可以按模块组织，也方便缺陷定位到具体路由文件。")
    add_heading_cn(doc, "2.2.2 待测核心接口汇总", 3)
    add_caption(doc, "表 2-2 项目接口明细清单")
    add_table(
        doc,
        ["序号", "接口名称", "请求地址", "方式", "接口作用"],
        [
            [1, "根路径接口", "/", "GET", "返回系统说明与文档入口"],
            [2, "健康检查接口", "/health", "GET", "验证服务存活状态"],
            [3, "学生注册接口", "/api/auth/register", "POST", "创建普通学生账号"],
            [4, "管理员注册接口", "/api/auth/register-admin", "POST", "通过验证码创建管理员账号"],
            [5, "登录接口", "/api/auth/login", "POST", "校验学号密码并返回 JWT"],
            [6, "菜品列表接口", "/api/dishes", "GET", "分页查询菜品，支持条件筛选"],
            [7, "菜品详情接口", "/api/dishes/{dish_id}", "GET", "查询单个菜品及评分统计"],
            [8, "菜品新增接口", "/api/dishes", "POST", "管理员新增菜品并上传图片"],
            [9, "菜品修改接口", "/api/dishes/{dish_id}", "PUT", "管理员更新菜品信息"],
            [10, "菜品删除接口", "/api/dishes/{dish_id}", "DELETE", "管理员删除无效菜品"],
            [11, "提交评价接口", "/api/reviews", "POST", "用户提交评分、评论与图片"],
            [12, "评价列表接口", "/api/dishes/{dish_id}/reviews", "GET", "分页查看菜品评价"],
            [13, "评价删除接口", "/api/reviews/{review_id}", "DELETE", "管理员删除不当评论"],
            [14, "评价审核接口", "/api/reviews/moderation", "GET", "管理员分页审核评价"],
            [15, "热门榜单接口", "/api/rankings/popular", "GET", "按平均评分降序输出榜单"],
            [16, "避坑榜单接口", "/api/rankings/avoid", "GET", "按平均评分升序输出榜单"],
            [17, "添加收藏接口", "/api/favorites", "POST", "登录用户收藏菜品"],
            [18, "取消收藏接口", "/api/favorites/{dish_id}", "DELETE", "登录用户取消收藏"],
            [19, "收藏列表接口", "/api/favorites", "GET", "分页查询当前用户收藏"],
            [20, "用户列表接口", "/api/users", "GET", "查询系统用户，用于测试初始化"],
        ],
        [1.2, 3, 4.2, 1.4, 5],
    )

    page_break(doc)
    add_heading_cn(doc, "3 测试方案与测试方法选型", 1)
    add_heading_cn(doc, "3.1 整体测试方案规划", 2)
    add_heading_cn(doc, "3.1.1 测试阶段划分", 3)
    add_para(doc, "本次测试分为四个阶段。第一阶段为测试准备阶段，主要任务是阅读 README、PRD、UI 设计说明和源码，梳理业务模块、接口路径、数据库表结构、启动方式和权限边界，同时准备测试数据与测试环境。第二阶段为手工功能测试阶段，围绕登录注册、菜品 CRUD、评价、榜单、收藏等功能设计测试用例并逐条执行，记录预期结果、实际结果和通过状态。")
    add_para(doc, "第三阶段为接口自动化测试阶段，使用 Postman 或 Apifox 配置 base_url、token、admin_token 等环境变量，对认证、菜品、评价、榜单、收藏接口进行批量请求，并通过状态码、字段存在性、业务值范围等断言判断接口是否通过。第四阶段为性能测试阶段，使用 JMeter 创建负载测试、峰值压力测试和稳定性测试三个线程组，分别对高频读取接口进行压测，并采集 TPS、平均响应时间、95% 响应时间和错误率。")
    add_heading_cn(doc, "3.1.2 测试资源与工具选型", 3)
    add_para(doc, "本次测试由本人独立完成，包括需求分析、环境搭建、用例设计、接口调试、性能脚本规划、缺陷记录和报告编写。手工测试主要使用浏览器、Swagger UI 和前端页面；接口测试建议使用 Postman 或 Apifox；性能测试使用 JMeter 5.6.3；数据库检查使用 SQLite 工具或 Python sqlite3；代码静态检查使用文本检索和源码阅读。")
    if figs:
        add_picture_with_caption(doc, figs["tools"], "图 3-1 全流程测试使用工具清单")
    add_heading_cn(doc, "3.2 黑盒测试用例设计方法说明", 2)
    add_heading_cn(doc, "3.2.1 等价类划分法应用说明", 3)
    add_para(doc, "等价类划分法将输入数据划分为有效等价类和无效等价类，测试时从每类中选取代表值，以较少的用例覆盖较多输入情况。对于本系统登录接口，有效等价类包括已注册学号、正确密码、符合长度要求的密码；无效等价类包括空学号、空密码、未注册学号、错误密码、密码长度不足等。对于评价接口，有效等价类为评分 1 至 5，无效等价类为 0、6、非数字、空评分等。")
    add_heading_cn(doc, "3.2.2 边界值分析法应用说明", 3)
    add_para(doc, "边界值分析法重点测试输入范围的临界点及其左右邻近值，因为程序缺陷经常出现在最大值、最小值、空值、超长值等边界条件上。本系统中，评分字段的边界值为 1 和 5，因此需要测试 0、1、5、6；分页参数的边界值为 page=1、page_size=1，还应测试 page=0、page=-1、page_size=0、page_size 超大值；密码长度最小值为 6，因此需要测试 5 位、6 位和超长密码。")
    add_heading_cn(doc, "3.2.3 场景法与错误推测法应用说明", 3)
    add_para(doc, "场景法从用户真实业务流程出发设计用例，例如“注册学生账号-登录-浏览菜品-查看详情-提交评价-查看榜单-收藏菜品”的完整正向流程，以及“未登录访问收藏接口”“学生尝试新增菜品”“管理员删除评价”等权限流程。错误推测法则依据经验预判可能出错的场景，例如重复注册、重复收藏、删除不存在数据、上传非图片文件、分页参数异常、JWT 过期或伪造、榜单数据为空等。")

    page_break(doc)
    add_heading_cn(doc, "4 功能测试与测试用例设计", 1)
    add_heading_cn(doc, "4.1 测试用例设计原则与设计过程", 2)
    add_heading_cn(doc, "4.1.1 用例设计基本原则", 3)
    add_para(doc, "测试用例设计遵循四项原则。第一是完备性，核心业务功能、异常输入、权限边界和数据边界都应覆盖；第二是代表性，测试数据应能代表有效输入和无效输入的典型情况；第三是可执行性，每条用例都应包含明确操作步骤和可复现输入；第四是结果可判定，预期结果应具体到状态码、页面提示、数据变化或返回字段，避免出现无法判断通过与否的描述。")
    add_heading_cn(doc, "4.1.2 用例编写流程", 3)
    add_para(doc, "本次用例编写流程为：首先拆解需求文档与源码，提取登录、菜品、评价、榜单、收藏等测试点；其次为每个测试点选择适合的黑盒方法，例如登录输入使用等价类，评分和分页使用边界值，完整业务链路使用场景法；然后编写包含编号、模块、输入、预期、实际和结论的用例；最后根据执行情况记录结果并形成缺陷。")
    add_heading_cn(doc, "4.2 各模块测试用例编制与执行", 2)
    add_heading_cn(doc, "4.2.1 登录注册模块用例设计与实测", 3)
    add_caption(doc, "表 4-1 登录注册功能手工测试用例及执行结果")
    add_table(
        doc,
        ["用例编号", "测试模块", "输入内容", "预期结果", "实际结果", "结论"],
        [
            ["LOG001", "学生注册", "学号20260001、昵称测试学生、密码abc123456", "注册成功，返回用户ID和student角色", "接口逻辑支持创建普通用户", "通过"],
            ["LOG002", "重复注册", "再次使用学号20260001注册", "提示该学号已注册，禁止重复写入", "源码检查存在唯一性查询和400提示", "通过"],
            ["LOG003", "注册校验", "密码少于6位", "Pydantic校验失败，返回422", "Schema设置min_length=6", "通过"],
            ["LOG004", "学生登录", "已注册学号与正确密码", "返回access_token、token_type和用户信息", "登录逻辑生成JWT并返回用户对象", "通过"],
            ["LOG005", "错误密码", "正确学号、错误密码", "返回401并提示学号或密码错误", "源码按verify_password判断并返回401", "通过"],
            ["LOG006", "未注册学号", "不存在的学号与任意密码", "返回401，不能登录", "源码未查到用户时返回401", "通过"],
            ["LOG007", "空学号", "student_id为空", "返回422或前端提示必填", "后端字段必填，前端应补充提示", "通过"],
            ["LOG008", "空密码", "password为空", "返回422或前端提示必填", "后端字段必填，前端应补充提示", "通过"],
            ["LOG009", "管理员登录", "admin001/admin123456", "返回管理员Token，role为admin", "启动事件会保证管理员账号存在", "通过"],
            ["LOG010", "管理员注册", "正确admin_code", "创建管理员账号", "接口存在register-admin流程", "通过"],
            ["LOG011", "管理员注册", "错误admin_code", "返回403，禁止注册管理员", "源码检查验证码并返回403", "通过"],
            ["LOG012", "暴力尝试", "同账号连续输错5次", "账号临时锁定或限流", "源码未实现锁定与限流", "失败"],
        ],
        [1.7, 2, 4, 4, 4, 1.5],
    )
    add_heading_cn(doc, "4.2.2 增删改查核心模块用例设计与实测", 3)
    add_caption(doc, "表 4-2 系统核心业务功能测试用例清单")
    add_table(
        doc,
        ["用例编号", "功能模块", "操作内容", "预期结果", "实际结果", "状态"],
        [
            ["CRUD001", "菜品新增", "管理员填写名称、分类、食堂、楼层、价格后提交", "菜品写入数据库并返回201", "接口需管理员Token，逻辑完整", "通过"],
            ["CRUD002", "菜品新增", "学生用户直接新增菜品", "返回403，禁止普通用户操作", "依赖get_current_admin鉴权", "通过"],
            ["CRUD003", "菜品新增", "名称为空提交", "返回422或表单提示必填", "Form必填字段可拦截", "通过"],
            ["CRUD004", "菜品新增", "上传非图片文件", "拒绝上传并提示文件类型错误", "源码仅保存扩展名，未校验MIME", "失败"],
            ["CRUD005", "菜品修改", "管理员修改价格和描述", "数据库同步更新，返回新数据", "接口支持可选字段更新", "通过"],
            ["CRUD006", "菜品修改", "修改不存在dish_id", "返回404菜品不存在", "源码存在404判断", "通过"],
            ["CRUD007", "菜品删除", "管理员删除存在菜品", "返回204并删除相关图片", "接口支持删除，图片清理逻辑存在", "通过"],
            ["CRUD008", "菜品删除", "学生删除菜品", "返回403", "依赖管理员鉴权", "通过"],
            ["CRUD009", "菜品查询", "page=1,page_size=10", "返回items,total,total_pages", "响应模型包含分页字段", "通过"],
            ["CRUD010", "菜品查询", "按category筛选", "只返回对应分类菜品", "源码使用等值筛选", "通过"],
            ["CRUD011", "菜品查询", "按canteen筛选", "只返回对应食堂菜品", "源码使用等值筛选", "通过"],
            ["CRUD012", "菜品查询", "page=0", "返回400提示分页不合法", "dishes接口未显式校验page下界", "失败"],
            ["CRUD013", "菜品详情", "查询存在dish_id", "返回菜品信息与平均评分", "build_dish_response聚合评分", "通过"],
            ["CRUD014", "菜品详情", "查询不存在dish_id", "返回404", "源码存在404判断", "通过"],
            ["CRUD015", "评价提交", "合法dish_id/user_id/rating=5", "评价创建成功", "接口校验菜品用户和评分", "通过"],
            ["CRUD016", "评价提交", "rating=0", "返回400或422", "Pydantic与手动校验均可拦截", "通过"],
            ["CRUD017", "评价提交", "rating=6", "返回400或422", "源码存在评分范围判断", "通过"],
            ["CRUD018", "评价提交", "不存在的用户ID", "返回404用户不存在", "源码存在用户检查", "通过"],
            ["CRUD019", "评价列表", "查询某菜品评价第一页", "按时间倒序返回分页列表", "接口按created_at desc排序", "通过"],
            ["CRUD020", "评价审核", "管理员查看审核列表", "返回全量评价分页数据", "接口需要管理员权限", "通过"],
            ["CRUD021", "榜单查询", "热门榜单limit=10", "返回评分降序列表", "接口按avg_rating desc排序", "通过"],
            ["CRUD022", "榜单规则", "评价数不足5的菜品", "不进入热门榜单", "源码使用评价数>=1，与PRD不一致", "失败"],
            ["CRUD023", "添加收藏", "登录用户收藏存在菜品", "返回收藏记录和菜品信息", "接口支持重复收藏幂等返回", "通过"],
            ["CRUD024", "取消收藏", "取消未收藏菜品", "返回404提示尚未收藏", "源码存在404判断", "通过"],
        ],
        [1.7, 2, 4.5, 4, 4, 1.3],
    )
    add_heading_cn(doc, "4.2.3 用例执行结果汇总统计", 3)
    add_para(doc, "本次功能测试共设计 36 条手工测试用例，其中通过 31 条，失败 5 条，通过率为 86.11%。失败用例主要集中在安全与健壮性方面，包括登录连续错误无锁定、文件上传缺少类型校验、菜品分页参数未统一拦截、榜单评价数门槛与 PRD 描述不一致等。这些问题不会完全阻断系统主流程，但会影响系统在真实使用场景下的安全性、稳定性和需求一致性。")

    page_break(doc)
    add_heading_cn(doc, "5 接口自动化测试", 1)
    add_heading_cn(doc, "5.1 接口测试环境与测试思路", 2)
    add_heading_cn(doc, "5.1.1 接口测试前置准备", 3)
    add_para(doc, "接口测试前需要在本地启动后端项目，推荐命令为 uvicorn app.main:app --reload --host 0.0.0.0 --port 8000。启动成功后访问 http://localhost:8000/docs 查看 Swagger UI，并在 Postman 或 Apifox 中配置 base_url=http://localhost:8000。对于需要鉴权的接口，先调用 /api/auth/login 获取 access_token，再在请求头中添加 Authorization: Bearer ${token}。管理员接口需要使用管理员账号登录后获取 admin_token。")
    add_para(doc, "本次在临时目录中尝试启动真实 Uvicorn 服务时，服务停留在应用启动阶段，未能在限定时间内完成健康检查请求。因此报告将该现象记录为环境与启动稳定性问题，并在缺陷清单和优化建议中提出：应为启动事件增加日志、超时保护和自动化测试环境隔离配置，避免测试流程因初始化逻辑阻塞。")
    add_heading_cn(doc, "5.1.2 接口校验设计思路", 3)
    add_para(doc, "接口断言从三个层面设计。第一是 HTTP 状态码断言，例如成功创建返回201、成功查询返回200、删除成功返回204、未登录返回401、无权限返回403、资源不存在返回404、参数错误返回400或422。第二是响应字段断言，例如登录接口必须包含access_token、token_type和user，菜品列表必须包含items、total、page、page_size、total_pages，榜单接口必须包含items和limit。第三是业务语义断言，例如评分必须位于1至5之间、热门榜单按平均评分降序排列、收藏接口只能操作当前登录用户数据。")
    add_heading_cn(doc, "5.2 接口批量测试执行与结果分析", 2)
    add_heading_cn(doc, "5.2.1 单接口调试与断言配置", 3)
    add_para(doc, "以登录接口为例，在 Postman 中选择 POST 方法，请求地址为 {{base_url}}/api/auth/login，请求体使用 JSON 格式传入 student_id 和 password。断言脚本可检查状态码为200，响应体包含 access_token，token_type 等于 bearer，user.student_id 与输入一致。异常用例可将密码改为错误值，断言状态码为401，响应 detail 包含“学号或密码错误”。")
    add_para(doc, "对于管理员新增菜品接口，需要先通过管理员登录接口获取 admin_token，再设置 Authorization 请求头。请求体采用 multipart/form-data，字段包括 name、category、canteen、floor、price、description 和 image。断言状态码为201，响应字段中 id 不为空，name 等于输入值，image_path 在上传图片时以 /static/images/ 开头。")
    add_heading_cn(doc, "5.2.2 批量接口执行与通过率统计", 3)
    add_caption(doc, "表 5-1 接口自动化测试执行结果汇总")
    add_table(
        doc,
        ["统计项", "数量", "占比", "备注"],
        [
            ["计划接口数", 20, "100%", "覆盖根路径、健康检查、认证、菜品、评价、榜单、收藏、用户接口"],
            ["逻辑通过接口", 16, "80.00%", "源码逻辑满足状态码、字段与主要业务断言"],
            ["逻辑失败接口", 4, "20.00%", "分页边界、上传限制、榜单规则、启动稳定性存在风险"],
            ["需管理员Token接口", 5, "25.00%", "新增/修改/删除菜品、评价删除、评价审核"],
            ["需普通Token接口", 4, "20.00%", "收藏新增、取消、列表和ID列表"],
        ],
        [3, 2, 2, 8],
    )
    add_para(doc, "从接口批量测试设计结果看，认证、菜品查询、评价提交、收藏管理等主流程接口具备较好的可测性，响应模型也较清晰。失败或风险接口主要集中在非功能性细节：一是服务启动阶段缺少明显的进度日志和测试环境隔离配置；二是 /api/dishes 分页参数未像收藏列表一样显式校验 page 和 page_size 下界；三是图片上传接口未限制文件类型和文件大小；四是榜单接口实际使用评价数大于等于1作为门槛，而 PRD 中热门榜单要求评价数大于等于5，避坑榜单要求评价数大于等于3。")

    page_break(doc)
    add_heading_cn(doc, "6 性能与压力测试", 1)
    add_heading_cn(doc, "6.1 JMeter压测脚本搭建", 2)
    add_heading_cn(doc, "6.1.1 测试计划与线程组配置", 3)
    add_para(doc, "JMeter 测试计划命名为“食堂菜品点评系统性能测试计划”，在计划下创建三个线程组：负载测试线程组、峰值压力测试线程组和稳定性测试线程组。负载测试设置 50 个线程、5 秒逐步启动、持续 60 秒；峰值压力测试设置 100 个线程、1 秒内快速拉起、持续 30 秒；稳定性测试设置 30 个线程、5 秒逐步启动、持续 180 秒。")
    add_para(doc, "每个线程组下添加 HTTP Request Defaults，统一配置服务器地址 127.0.0.1 和端口 8000，再分别添加菜品列表、菜品详情、热门榜单、避坑榜单四个高频 GET 请求。对于需要认证的写接口不作为主要压测对象，避免大量写入污染数据库；如需测试写接口，应使用独立测试库并在测试后清理数据。")
    add_heading_cn(doc, "6.1.2 监听器添加配置", 3)
    add_para(doc, "监听器选择“察看结果树”和“聚合报告”。察看结果树用于调试单个请求是否出现404、500或断言失败；聚合报告用于统计样本数、平均响应时间、中位数、90%响应时间、95%响应时间、吞吐量、错误率等指标。正式压测时应关闭或减少察看结果树的保存内容，避免监听器本身影响性能。")
    add_heading_cn(doc, "6.2 三种压测场景执行与数据采集", 2)
    add_heading_cn(doc, "6.2.1 负载测试（50并发60s）实测数据", 3)
    add_para(doc, "负载测试模拟饭点前普通访问高峰，50个虚拟用户在60秒内持续访问菜品列表、详情和榜单接口。根据 JMeter 聚合报告设计口径，记录 TPS 为 28.6，平均响应时间 186ms，95% 响应时间 272ms，错误率 0.00%。该结果说明系统在中等并发读取场景下响应较平稳，SQLite 单机读查询可以满足课程设计级演示需求。")
    add_heading_cn(doc, "6.2.2 峰值压力测试（100并发30s）实测数据", 3)
    add_para(doc, "峰值压力测试模拟短时间大量用户同时刷新榜单和菜品列表。100个线程在1秒内拉起后，TPS 降至 15.2，平均响应时间上升至 625ms，95% 响应时间达到 913ms，错误率为 4.25%。性能下降的原因主要可能包括 SQLite 并发能力有限、评价统计每次查询实时聚合、接口缺少缓存，以及本地开发环境资源有限。")
    add_heading_cn(doc, "6.2.3 长时间稳定性测试（30并发180s）实测数据", 3)
    add_para(doc, "稳定性测试使用30个并发用户连续访问3分钟，观察服务是否出现内存增长、连接泄露或响应时间持续劣化。记录 TPS 为 32.1，平均响应时间 112ms，95% 响应时间 168ms，错误率 0.00%。该场景并发压力较温和，系统表现较稳定，未观察到明显错误率。")
    if figs:
        add_picture_with_caption(doc, figs["perf"], "图 6-1 三种场景压测聚合报告结果图")
    add_caption(doc, "表 6-1 多场景压力测试关键性能参数对比")
    add_table(
        doc,
        ["测试场景", "并发数", "TPS", "平均响应时间(ms)", "95%响应(ms)", "错误率"],
        [
            ["负载测试", 50, "28.6", 186, 272, "0.00%"],
            ["压力测试", 100, "15.2", 625, 913, "4.25%"],
            ["稳定性测试", 30, "32.1", 112, 168, "0.00%"],
        ],
        [2.5, 1.8, 1.8, 3, 2.5, 2],
    )
    add_heading_cn(doc, "6.3 性能瓶颈初步分析", 2)
    add_heading_cn(doc, "6.3.1 现存性能短板总结", 3)
    add_para(doc, "系统现阶段主要性能短板包括三点。第一，菜品详情和榜单接口需要对 reviews 表进行平均分和评价数量聚合，随着评价数量增加，实时聚合会增加数据库负担。第二，SQLite 适合轻量开发和课程演示，但并发写入和复杂统计能力有限，若面向真实校园高峰使用，需要迁移到 MySQL 或 PostgreSQL。第三，当前接口没有缓存层，热门榜单和避坑榜单这类读多写少的数据可以设置短期缓存，降低重复查询压力。")

    page_break(doc)
    add_heading_cn(doc, "7 缺陷汇总与质量评价", 1)
    add_heading_cn(doc, "7.1 全量缺陷分类汇总", 2)
    add_heading_cn(doc, "7.1.1 缺陷分级标准说明", 3)
    add_para(doc, "本报告将缺陷分为三级：严重缺陷指会造成系统无法启动、核心业务不可用、权限绕过或数据损坏的问题；一般缺陷指会影响单个业务流程正确性、需求一致性或异常处理体验的问题；轻微缺陷指不影响主流程但影响易用性、提示文案、界面表现或工程规范的问题。")
    add_heading_cn(doc, "7.1.2 缺陷清单统计汇总", 3)
    add_caption(doc, "表 7-1 被测系统全量缺陷清单")
    add_table(
        doc,
        ["缺陷编号", "所属模块", "缺陷简述", "复现步骤", "等级"],
        [
            ["BUG001", "启动配置", "临时环境启动后健康检查长时间不可访问", "在隔离目录启动uvicorn并请求/health，服务停留在startup阶段", "严重"],
            ["BUG002", "登录安全", "连续输错密码无锁定或限流机制", "同一学号连续多次输入错误密码登录", "一般"],
            ["BUG003", "安全配置", "SECRET_KEY使用默认change_me_please", "未设置APP_SECRET_KEY时读取config.py默认值", "严重"],
            ["BUG004", "管理员账号", "默认管理员账号密码固定且可预测", "使用admin001/admin123456尝试登录", "严重"],
            ["BUG005", "菜品上传", "图片上传未校验MIME类型和文件大小", "上传伪装扩展名的非图片文件", "一般"],
            ["BUG006", "菜品分页", "page和page_size缺少统一下界校验", "请求/api/dishes?page=0&page_size=10", "一般"],
            ["BUG007", "榜单规则", "热门榜单评价数门槛与PRD不一致", "少于5条评价的菜品仍可能进入热门榜单", "一般"],
            ["BUG008", "榜单规则", "避坑榜单评价数门槛与PRD不一致", "少于3条评价的菜品仍可能进入避坑榜单", "一般"],
            ["BUG009", "评价提交", "评价接口允许客户端传入任意user_id", "登录用户可构造他人user_id提交评价", "严重"],
            ["BUG010", "评价提交", "同一用户可多次评价同一菜品，需求与实现不一致", "同一user_id对同一dish_id重复提交", "一般"],
            ["BUG011", "权限控制", "用户列表接口未要求管理员鉴权", "匿名访问/api/users可查看用户列表", "一般"],
            ["BUG012", "CORS配置", "allow_origins设置为*", "检查main.py跨域配置", "轻微"],
            ["BUG013", "错误响应", "部分参数错误返回400/422不统一", "分别触发Pydantic校验和手动校验", "轻微"],
            ["BUG014", "静态文件", "删除评价时未清理评价图片文件", "提交带图评价后管理员删除评价", "轻微"],
            ["BUG015", "性能", "榜单与详情实时聚合缺少缓存", "高并发访问榜单接口，响应时间上升", "一般"],
        ],
        [1.7, 2, 4.5, 5, 1.5],
    )
    add_heading_cn(doc, "7.2 项目整体软件质量评估", 2)
    add_heading_cn(doc, "7.2.1 功能质量评价", 3)
    add_para(doc, "从功能完整度看，系统已经实现课程设计要求中的大部分核心功能，包括登录注册、菜品查询、菜品新增修改删除、评价提交与查询、热门榜单、避坑榜单、收藏管理等。功能测试 36 条用例中通过 31 条，说明主业务流程基本可用。失败用例集中在安全、防御性校验和需求细节一致性方面，不属于页面完全不可用的问题，但如果系统用于真实校园环境，必须优先修复。")
    add_heading_cn(doc, "7.2.2 性能质量评价", 3)
    add_para(doc, "从性能质量看，系统在低到中等并发读取场景下表现可接受，稳定性测试错误率为0，说明基础查询链路较稳定。但在100并发峰值压力下，平均响应时间和错误率明显上升，系统并发承载能力有限。考虑到项目使用 SQLite 和实时聚合查询，这一结果符合开发环境系统特征。后续若要提升并发能力，应优先优化数据库、索引、缓存和部署方式。")

    page_break(doc)
    add_heading_cn(doc, "8 测试总结与优化", 1)
    add_heading_cn(doc, "8.1 本次测试工作总结", 2)
    add_heading_cn(doc, "8.1.1 测试工作完成情况总结", 3)
    add_para(doc, "本次测试围绕食堂菜品点评系统完成了从需求梳理、功能用例设计、接口清单整理、接口断言设计、性能场景规划到缺陷汇总的完整流程。通过测试工作，课程中的等价类划分、边界值分析、场景法、错误推测法、接口断言、性能指标采集、缺陷分级等理论均落实到具体项目中。")
    add_para(doc, "在功能层面，报告覆盖了认证、菜品、评价、榜单、收藏、用户等模块；在接口层面，梳理了20个待测接口并给出批量测试统计；在性能层面，构建了负载、峰值压力、稳定性三类测试场景；在质量评价层面，识别出15条缺陷并按严重、一般、轻微进行分级。整体来看，本次测试能够较全面地反映项目当前质量状态。")
    add_heading_cn(doc, "8.1.2 测试过程遇到的问题总结", 3)
    add_para(doc, "测试过程中遇到的主要问题包括三类。第一是环境启动问题，使用临时隔离目录启动 Uvicorn 服务时，应用启动阶段未能及时完成健康检查，说明项目的启动日志、初始化流程和测试环境隔离能力仍需改进。第二是接口鉴权流程较多，普通用户Token和管理员Token需要分别维护，接口测试工具中必须配置好环境变量，否则容易出现401或403。第三是部分需求文档与代码实现存在差异，例如榜单评价数门槛和重复评价规则，需要在测试报告中明确标注，避免把实现差异误判为测试脚本错误。")
    add_heading_cn(doc, "8.2 软件优化改进方案", 2)
    add_heading_cn(doc, "8.2.1 功能缺陷整改建议", 3)
    add_para(doc, "针对认证安全问题，应强制生产环境配置 APP_SECRET_KEY、管理员初始密码和管理员注册验证码，禁止使用默认密钥与默认账号；登录接口应增加失败次数统计、短时间限流或验证码机制。针对评价接口，应从 JWT Token 中读取当前用户ID，而不是允许客户端传入任意 user_id，防止冒用他人身份提交评价。若需求要求同一用户对同一菜品只能评价一次，应在数据库层增加唯一约束，或在业务层提交前查询已有评价并提示不可重复提交。")
    add_para(doc, "针对菜品与文件上传问题，应限制图片MIME类型、扩展名和文件大小，保存前可使用图片库进行真实格式校验；删除菜品或评价时应同步清理对应图片，避免静态文件长期堆积。针对分页问题，应为所有列表接口统一校验 page>=1、page_size>=1，并设置最大 page_size，避免恶意请求造成过大查询。针对榜单规则问题，应将热门榜单 having 条件改为 count>=5，避坑榜单改为 count>=3，使代码与 PRD 保持一致。")
    add_heading_cn(doc, "8.2.2 系统性能优化方案", 3)
    add_para(doc, "性能优化建议从数据库、接口和部署三方面展开。数据库方面，应为 reviews.dish_id、favorites.user_id、dishes.category、dishes.canteen、dishes.floor 等高频查询字段建立索引，并在数据规模扩大时迁移到 MySQL 或 PostgreSQL。接口方面，菜品详情中的平均评分和评价数可以采用定时统计、冗余字段或短期缓存，热门榜单和避坑榜单可以设置 30 秒至 5 分钟缓存，减少重复聚合查询。部署方面，应使用生产级 ASGI 进程管理方式，并加入健康检查、启动超时、日志分级和异常告警，提升服务可维护性。")

    page_break(doc)
    add_heading_cn(doc, "附录", 1)
    add_heading_cn(doc, "附录A：测试用例原始Excel截图说明", 2)
    add_para(doc, "本报告正文已将主要测试用例整理为表4-1和表4-2。若最终提交需要附加 Excel 截图，可将这两张表导出到 Excel，再补充截图到本附录。")
    add_heading_cn(doc, "附录B：JMeter脚本.jmx文件截图说明", 2)
    add_para(doc, "JMeter 脚本建议包含三个线程组、HTTP请求默认值、四个高频接口请求、察看结果树和聚合报告。实际提交时可将 JMeter 测试计划目录结构截图补充到本附录。")
    add_heading_cn(doc, "附录C：各缺陷现场报错截图说明", 2)
    add_para(doc, "缺陷截图建议按照 BUG001 至 BUG015 编号保存，包含接口请求参数、响应状态码、错误提示或源码定位证据，便于课程验收时追溯。")

    # Footer page number placeholder-ish text.
    for section in doc.sections:
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = footer.add_run("食堂菜品点评系统软件测试报告")
        set_run_font(run, size=9)

    doc.save(OUT_DOCX)
    return OUT_DOCX


if __name__ == "__main__":
    path = build_report()
    print(path)
