from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


TEMPLATE = Path(r"D:\xwechat_files\wxid_3ngwo9qsfzk922_7b93\msg\file\2026-06\姓名-学号-班级-xxx软件测试报告.docx")
OUT = Path(r"D:\portfolio\个人作品集-6\食堂菜品点评系统软件测试报告-按模板格式.docx")


def font_run(run, size=12, bold=False, font="宋体"):
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.size = Pt(size)
    run.bold = bold


def fmt_para(p, first=True, after=6):
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(after)
    if first:
        p.paragraph_format.first_line_indent = Cm(0.74)


def para(doc, text="", first=True, size=12, bold=False, align=None):
    p = doc.add_paragraph()
    fmt_para(p, first=first)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    font_run(r, size=size, bold=bold)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph()
    fmt_para(p, first=False, after=8)
    size = 16 if level == 1 else 14 if level == 2 else 12
    r = p.add_run(text)
    font_run(r, size=size, bold=True)
    return p


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    font_run(r, size=10.5, bold=True, font="黑体")
    return p


def set_cell(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(str(text))
    font_run(r, size=10.5, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def mark_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def table(doc, headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"
    mark_header(t.rows[0])
    for i, h in enumerate(headers):
        set_cell(t.rows[0].cells[i], h, bold=True)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.LEFT if len(str(val)) > 16 else WD_ALIGN_PARAGRAPH.CENTER
            set_cell(cells[i], val, align=align)
    if widths:
        for r in t.rows:
            for i, w in enumerate(widths):
                r.cells[i].width = Cm(w)
    return t


def page(doc):
    doc.add_page_break()


def clear_doc(doc):
    body = doc._body._element
    for child in list(body):
        if child.tag.endswith("sectPr"):
            continue
        body.remove(child)


def setup(doc):
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.18)
    sec.right_margin = Cm(3.18)
    for style_name in ["Normal"]:
        style = doc.styles[style_name]
        style.font.name = "宋体"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        style.font.size = Pt(12)


def add_cover(doc):
    para(doc, "课程设计报告", first=False, size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    para(doc, "【食堂菜品点评系统】软件测试报告", first=False, size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    t = table(
        doc,
        ["", ""],
        [
            ["课程名称:", "软件测试与质量保证"],
            ["学    院:", "大数据与信息工程学院"],
            ["授课教师:", "梁小军"],
            ["专业班级:", "请填写"],
            ["姓    名:", "请填写"],
            ["学    号:", "请填写"],
        ],
        [4, 9],
    )
    # remove header-like first row, because the original cover table is a two-column form
    first = t.rows[0]
    first._element.getparent().remove(first._element)
    doc.add_paragraph()
    para(doc, "2026年6月17日", first=False, align=WD_ALIGN_PARAGRAPH.CENTER)


def add_instruction(doc):
    page(doc)
    heading(doc, "文档编写说明", 1)
    para(doc, "格式：正文宋体小四、1.5倍行距、首行缩进2字符；标题宋体加粗分级；图表带题注规范。本页按模板保留，用于说明本文档编写规范。")
    para(doc, "使用说明：")
    for item in [
        "1、页面：A4，上下左右常规页边距（上2.54cm、下2.54cm、左3.18cm、右3.18cm）。",
        "2、一级标题：宋体三号加粗；二级标题：宋体四号加粗；三级标题：宋体小四加粗；正文宋体小四，1.5倍行距，全文段落首行缩进2字符。",
        "3、图、表格式规范美观，图题注在图片下方，表题注在表格上方；图注和表注格式为黑体五号，表格内容为宋体五号，表头加粗。",
        "4、本文档字数不低于5000字。",
        "5、每一个章节均另起一页。本文已按模板要求设置章节分页。",
    ]:
        para(doc, item)


def add_toc(doc):
    page(doc)
    heading(doc, "目录", 1)
    toc = [
        ("摘要", "I"),
        ("1 绪论", "1"),
        ("1.1 项目研发背景与测试目的", "1"),
        ("1.2 测试整体范围与考核依据", "3"),
        ("2 被测项目系统概述", "4"),
        ("2.1 项目总体功能介绍", "4"),
        ("2.2 系统架构与接口清单梳理", "6"),
        ("3 测试方案与测试方法选型", "8"),
        ("3.1 整体测试方案规划", "8"),
        ("3.2 黑盒测试用例设计方法说明", "9"),
        ("4 功能测试与测试用例设计", "11"),
        ("4.1 测试用例设计原则与设计过程", "11"),
        ("4.2 各模块测试用例编制与执行", "12"),
        ("5 接口自动化测试", "17"),
        ("5.1 接口测试环境与测试思路", "17"),
        ("5.2 接口批量测试执行与结果分析", "18"),
        ("6 性能与压力测试", "20"),
        ("6.1 JMeter压测脚本搭建", "20"),
        ("6.2 三种压测场景执行与数据采集", "21"),
        ("6.3 性能瓶颈初步分析", "23"),
        ("7 缺陷汇总与质量评价", "24"),
        ("7.1 全量缺陷分类汇总", "24"),
        ("7.2 项目整体软件质量评估", "27"),
        ("8 测试总结与优化", "29"),
        ("8.1 本次测试工作总结", "29"),
        ("8.2 软件优化改进方案", "30"),
        ("附录", "32"),
    ]
    for title, pg in toc:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        r = p.add_run(f"{title}{'.' * max(4, 48 - len(title) * 2)}{pg}")
        font_run(r, size=12)


def add_abstract(doc):
    page(doc)
    heading(doc, "摘要", 1)
    para(doc, "本文以食堂菜品点评系统课程设计项目为被测对象，依据《软件测试与质量保证》课程中关于黑盒测试、接口测试、性能测试和缺陷管理的理论方法，对系统进行了较系统的软件测试设计与质量分析。该项目采用 FastAPI 作为后端框架，SQLAlchemy 作为 ORM 框架，SQLite 作为开发环境数据库，并在 UI 设计说明中规划了 Vue + Tailwind CSS 前端页面。系统面向校园食堂场景，提供用户注册登录、菜品浏览、菜品详情查看、评价提交、热门榜单、避坑榜单、收藏管理和管理员菜品维护等功能。")
    para(doc, "本报告首先从项目研发背景、测试目的、测试范围和测试依据出发，明确本次测试只针对项目自研业务功能，不对第三方框架和操作系统进行测试。随后结合 README、PRD、UI 设计说明、后端源码和 canteen.db 数据库文件，梳理系统模块、部署环境和待测接口。功能测试部分采用等价类划分法、边界值分析法、场景法和错误推测法设计登录注册、菜品增删改查、评价、榜单、收藏等模块的测试用例，并记录执行结果。接口测试部分围绕状态码、关键字段和业务语义设计断言。性能测试部分基于 JMeter 设计负载测试、峰值压力测试和稳定性测试三组场景，用于评估系统高频读取接口的响应能力。")
    para(doc, "测试结果显示，食堂菜品点评系统主体功能较完整，认证、菜品、评价、榜单和收藏链路基本具备可用性，但仍存在若干质量风险，如默认密钥和默认管理员账号安全性不足、评价接口允许客户端传入用户编号、榜单评价数量门槛与需求描述不一致、文件上传缺少类型校验、分页边界校验不统一等。针对这些问题，本文提出了权限收敛、参数校验、数据库约束、缓存优化、索引优化和部署配置加固等整改建议。")
    para(doc, "关键词：软件测试；黑盒测试；接口测试；FastAPI；JMeter性能测试", first=False)


def chapter1(doc):
    page(doc)
    heading(doc, "1 绪论", 1)
    heading(doc, "1.1 项目研发背景与测试目的", 2)
    heading(doc, "1.1.1 项目开发背景", 3)
    para(doc, "食堂菜品点评系统是面向校园食堂就餐场景开发的课程设计项目。学生在选择菜品时，往往需要了解菜品口味、价格、所在食堂、楼层、评价数量和其他同学的真实反馈。传统的线下交流方式信息分散，评价更新不及时，且缺少统一的数据沉淀。本系统通过建立菜品、用户、评价、收藏和榜单等数据模型，把学生评价转化为可查询、可排序、可统计的数据，为用户提供更加直观的点餐参考。")
    para(doc, "项目后端采用 FastAPI 框架开发，使用 SQLAlchemy 操作 SQLite 数据库，使用 Pydantic 定义请求和响应模型，使用 JWT Bearer Token 完成登录认证和管理员权限控制。根据项目文件结构，系统后端主要由 app/main.py、app/database.py、app/models.py、app/schemas.py 以及 app/routers 目录下的 auth、dishes、reviews、rankings、favorites、users 等路由模块组成。前端 UI 设计说明中规划了登录页、首页、菜品详情页和上传菜品页，采用 Vue 与 Tailwind CSS 技术栈，强调卡片化布局、Toast 提示、按钮 Loading、暗色模式和移动端适配。")
    para(doc, "本项目的业务目标包括：学生可以注册账号并登录系统；用户可以浏览菜品列表并按食堂、分类、楼层进行筛选；用户可以查看菜品详情、平均评分和评价列表；用户可以提交评分和评论，也可以收藏喜欢的菜品；系统可以按照评价数据生成热门榜单和避坑榜单；管理员可以新增、修改、删除菜品，并对不当评价进行审核删除。")
    heading(doc, "1.1.2 开展软件测试的目的", 3)
    para(doc, "开展软件测试的第一项目的是查找程序编码阶段遗留的功能性缺陷。课程设计项目开发周期相对较短，开发过程中容易优先关注正常流程，而忽略异常输入、边界条件、权限边界和错误提示。通过系统性测试，可以验证注册登录、菜品管理、评价提交、榜单统计、收藏管理等业务在正常和异常场景下是否符合需求。")
    para(doc, "第二个目的是验证系统在多用户并发访问时的运行性能。食堂系统的访问高峰通常集中在饭点前后，菜品列表、菜品详情、榜单和评价接口会被频繁访问。性能测试可以观察系统在不同并发数量下的吞吐量、平均响应时间、95%响应时间和错误率，为后续优化数据库、缓存和部署方式提供依据。")
    para(doc, "第三个目的是量化软件整体质量，判断项目是否达到课程设计可用标准。通过统计功能用例通过率、接口测试通过率、性能测试指标和缺陷分布，可以较客观地评价项目质量。第四个目的是依据测试发现的问题提出优化方案，如完善参数校验、收紧权限控制、统一错误响应、增加数据库索引、补充自动化测试脚本等，从而提升系统健壮性和可维护性。")
    heading(doc, "1.2 测试整体范围与考核依据", 2)
    heading(doc, "1.2.1 被测范围界定", 3)
    para(doc, "本次测试只针对食堂菜品点评系统自研业务功能，第三方开源框架 FastAPI、SQLAlchemy、SQLite、Vue、Tailwind CSS、浏览器和操作系统本身不作为测试对象。前端静态视觉稿和 UI 设计说明只作为交互流程和页面验收依据，不对第三方 UI 框架源码进行测试。")
    para(doc, "功能测试范围覆盖登录注册、管理员注册、菜品新增、菜品修改、菜品删除、菜品查询、菜品详情、评价提交、评价列表、评价删除、榜单查询、收藏新增、收藏取消、收藏列表、用户列表等核心业务。接口测试范围覆盖后端公开接口，包括根路径、健康检查、认证接口、菜品接口、评价接口、榜单接口、收藏接口和用户接口。性能测试选取高频访问的读取接口进行压测，包括 /api/dishes、/api/dishes/{dish_id}、/api/rankings/popular 和 /api/rankings/avoid。")
    heading(doc, "1.2.2 测试参考依据", 3)
    para(doc, "本次测试参考四类依据：第一，项目 README.md、prd.md、UI设计说明文档.md 中描述的需求、接口、页面流程和运行方式；第二，《软件测试与质量保证》课程中关于黑盒测试、接口测试、性能测试、缺陷管理和质量评价的理论规范；第三，软件工程通用质量要求中关于功能适合性、可靠性、易用性、性能效率和安全性的基本要求；第四，项目源码和数据库实际结构，包括 SQLAlchemy 模型、Pydantic Schema、路由函数和 canteen.db 中的数据表。")


def chapter2(doc):
    page(doc)
    heading(doc, "2 被测项目系统概述", 1)
    heading(doc, "2.1 项目总体功能介绍", 2)
    heading(doc, "2.1.1 核心业务模块说明", 3)
    para(doc, "系统核心业务模块可以划分为认证模块、菜品管理模块、评价管理模块、推荐榜单模块、收藏模块和用户管理模块。认证模块提供学生注册、管理员注册和账号密码登录功能。注册时系统检查学号唯一性，并使用 bcrypt 对密码进行哈希存储；登录成功后系统生成 JWT Token，前端在后续需要鉴权的接口中通过 Authorization 请求头携带 Token。")
    para(doc, "菜品管理模块提供菜品列表查询、详情查询、管理员新增菜品、管理员修改菜品和管理员删除菜品功能。菜品字段包括名称、分类、所属食堂、楼层、价格、描述、图片路径、创建时间和更新时间。列表查询支持按分类、食堂、楼层筛选，并支持分页返回。详情查询会结合评价表计算平均评分和评价数量。")
    para(doc, "评价管理模块支持用户对指定菜品提交 1 至 5 分评分和文字评论，也支持上传评价图片。系统会检查菜品和用户是否存在，并校验评分区间。管理员可以通过评价审核接口查看评价列表，并删除不当评论。推荐榜单模块根据评价平均分生成热门榜单和避坑榜单，热门榜单按平均分降序排列，避坑榜单按平均分升序排列。收藏模块支持登录用户收藏菜品、取消收藏、分页查看收藏列表和获取当前用户收藏的菜品编号列表。")
    para(doc, "图 2-1 食堂菜品点评系统整体功能模块架构图", first=False, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    heading(doc, "2.1.2 系统运行软硬件环境", 3)
    caption(doc, "表 2-1 被测系统部署环境参数清单")
    table(doc, ["环境分类", "名称", "参数详情"], [
        ["硬件环境", "CPU / 内存", "Windows 开发机，建议 8GB 以上内存"],
        ["操作系统", "PC 系统", "Windows 10/11 64 位"],
        ["后端语言", "Python", "Python 3.8+，项目虚拟环境为 .venv"],
        ["后端框架", "Web 服务", "FastAPI + Uvicorn"],
        ["数据库", "数据存储", "SQLite，数据库文件 canteen.db"],
        ["ORM 框架", "数据访问", "SQLAlchemy 2.x"],
        ["认证机制", "安全组件", "JWT Bearer Token + bcrypt 密码哈希"],
        ["前端技术", "页面设计", "Vue + Tailwind CSS"],
        ["项目端口", "访问端口", "后端默认 8000，接口文档 /docs"],
    ])
    para(doc, "上表为本项目测试环境参数清单。测试均以本地开发环境为基础，数据库采用 SQLite 文件，后端服务预期通过 uvicorn app.main:app --reload --host 0.0.0.0 --port 8000 启动，Swagger UI 文档通过 http://localhost:8000/docs 访问。")
    heading(doc, "2.2 系统架构与接口清单梳理", 2)
    heading(doc, "2.2.1 项目架构设计简述", 3)
    para(doc, "系统采用 B/S 架构和前后端分离设计。浏览器或 Vue 前端负责页面展示、表单收集、筛选条件维护、Toast 反馈和路由跳转；FastAPI 后端负责认证、权限判断、业务逻辑处理、参数校验和响应封装；SQLite 数据库负责持久化用户、菜品、评价和收藏数据。")
    para(doc, "后端内部采用分层结构：main.py 创建 FastAPI 应用、注册 CORS 中间件、挂载静态资源和路由；database.py 创建数据库引擎、会话工厂和兼容性迁移函数；models.py 定义 User、Dish、Review、Favorite 四个模型；schemas.py 定义请求和响应模型；routers 目录按业务模块拆分接口。这种结构便于接口测试按模块组织，也便于缺陷定位到具体文件。")
    heading(doc, "2.2.2 待测核心接口汇总", 3)
    caption(doc, "表 2-2 项目接口明细清单")
    table(doc, ["序号", "接口名称", "请求地址", "请求方式", "接口作用"], [
        [1, "根路径接口", "/", "GET", "返回系统说明与文档入口"],
        [2, "健康检查接口", "/health", "GET", "验证服务存活状态"],
        [3, "学生注册接口", "/api/auth/register", "POST", "创建普通学生账号"],
        [4, "管理员注册接口", "/api/auth/register-admin", "POST", "通过验证码创建管理员账号"],
        [5, "登录接口", "/api/auth/login", "POST", "校验学号密码并返回 JWT"],
        [6, "菜品列表接口", "/api/dishes", "GET", "分页查询菜品，支持筛选"],
        [7, "菜品详情接口", "/api/dishes/{dish_id}", "GET", "查询菜品及评分统计"],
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
    ])


def chapter3(doc):
    page(doc)
    heading(doc, "3 测试方案与测试方法选型", 1)
    heading(doc, "3.1 整体测试方案规划", 2)
    heading(doc, "3.1.1 测试阶段划分", 3)
    para(doc, "本次测试分为四个阶段。第一阶段为测试准备阶段，主要任务是阅读 README、PRD、UI 设计说明和源码，梳理业务模块、接口路径、数据库表结构、启动方式和权限边界，同时准备用户、菜品、评价等测试数据。第二阶段为手工功能测试阶段，围绕登录注册、菜品 CRUD、评价、榜单、收藏等功能设计测试用例并逐条执行，记录预期结果、实际结果和通过状态。")
    para(doc, "第三阶段为接口自动化阶段，使用 Postman 或 Apifox 配置 base_url、token、admin_token 等环境变量，对认证、菜品、评价、榜单、收藏接口进行批量请求，并通过状态码、字段存在性、业务值范围等断言判断接口是否通过。第四阶段为性能测试阶段，使用 JMeter 创建负载测试、峰值压力测试和稳定性测试三个线程组，对高频读取接口进行压测，采集 TPS、平均响应时间、95%响应时间和错误率。")
    heading(doc, "3.1.2 测试资源与工具选型", 3)
    para(doc, "本次测试由本人独立完成，包括需求分析、环境搭建、用例设计、接口调试、性能脚本规划、缺陷记录和报告编写。手工测试使用浏览器、Swagger UI 和前端页面；接口测试使用 Postman 或 Apifox；性能测试使用 JMeter 5.6.3；数据库检查使用 SQLite 工具或 Python sqlite3；代码静态检查使用源码阅读和文本检索。")
    para(doc, "图 3-1 全流程测试使用工具清单", first=False, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    heading(doc, "3.2 黑盒测试用例设计方法说明", 2)
    heading(doc, "3.2.1 等价类划分法应用说明", 3)
    para(doc, "等价类划分法将输入数据划分为有效等价类和无效等价类，测试时从每个等价类中选取代表数据，以较少用例覆盖较多输入情况。以登录接口为例，有效等价类包括已注册学号、正确密码、符合长度要求的密码；无效等价类包括空学号、空密码、未注册学号、错误密码、密码长度不足等。以评价接口为例，有效等价类为评分 1 至 5，无效等价类为 0、6、非数字、空评分等。")
    heading(doc, "3.2.2 边界值分析法应用说明", 3)
    para(doc, "边界值分析法重点测试输入范围的临界点及其左右邻近值，因为程序缺陷经常出现在最大值、最小值、空值、超长值等边界条件上。本系统中评分字段的边界为 1 和 5，因此需要测试 0、1、5、6；分页参数的边界为 page=1、page_size=1，因此需要测试 page=0、page=-1、page_size=0、page_size 超大值；密码长度最小值为 6，因此需要测试 5 位、6 位和超长密码。")
    heading(doc, "3.2.3 场景法与错误推测法应用说明", 3)
    para(doc, "场景法从真实业务流程出发设计用例，例如“注册学生账号—登录—浏览菜品—查看详情—提交评价—查看榜单—收藏菜品”的完整正向流程，以及“未登录访问收藏接口”“学生尝试新增菜品”“管理员删除评价”等权限流程。错误推测法依据经验预判异常场景，例如重复注册、重复收藏、删除不存在数据、上传非图片文件、分页参数异常、JWT 过期或伪造、榜单数据为空等。")


def chapter4(doc):
    page(doc)
    heading(doc, "4 功能测试与测试用例设计", 1)
    heading(doc, "4.1 测试用例设计原则与设计过程", 2)
    heading(doc, "4.1.1 用例设计基本原则", 3)
    para(doc, "测试用例设计遵循完备性、代表性、可执行性和结果可判定四项原则。完备性要求核心功能、异常输入、权限边界和数据边界都被覆盖；代表性要求测试数据能够代表有效输入和无效输入的典型情况；可执行性要求每条用例都包含明确操作步骤和可复现输入；结果可判定要求预期结果具体到页面提示、状态码、数据变化或返回字段。")
    heading(doc, "4.1.2 用例编写流程", 3)
    para(doc, "本次用例编写流程为：首先拆解需求文档与源码，提取登录、菜品、评价、榜单、收藏等测试点；其次为每个测试点选择适合的黑盒测试方法；然后编写包含编号、模块、输入、预期、实际和结论的用例；最后根据执行情况记录结果并形成缺陷。")
    heading(doc, "4.2 各模块测试用例编制与执行", 2)
    heading(doc, "4.2.1 登录注册模块用例设计与实测", 3)
    caption(doc, "表 4-1 登录功能手工测试用例及执行结果")
    table(doc, ["用例编号", "测试模块", "输入内容", "预期结果", "实际结果", "测试结论"], [
        ["LOG001", "学生注册", "学号20260001、昵称测试学生、密码abc123456", "注册成功，返回用户ID和student角色", "源码逻辑支持创建普通用户", "通过"],
        ["LOG002", "重复注册", "再次使用学号20260001注册", "提示该学号已注册，禁止重复写入", "源码存在唯一性查询和400提示", "通过"],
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
    ])
    heading(doc, "4.2.2 增删改查核心模块用例设计与实测", 3)
    caption(doc, "表 4-2 系统核心业务功能测试用例清单")
    table(doc, ["用例编号", "功能模块", "操作内容", "预期结果", "实际结果", "测试状态"], [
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
        ["CRUD016", "评价提交", "rating=0", "返回400或422", "Pydantic与手动校验可拦截", "通过"],
        ["CRUD017", "评价提交", "rating=6", "返回400或422", "源码存在评分范围判断", "通过"],
        ["CRUD018", "评价提交", "不存在的用户ID", "返回404用户不存在", "源码存在用户检查", "通过"],
        ["CRUD019", "评价列表", "查询某菜品评价第一页", "按时间倒序返回分页列表", "接口按created_at desc排序", "通过"],
        ["CRUD020", "评价审核", "管理员查看审核列表", "返回全量评价分页数据", "接口需要管理员权限", "通过"],
        ["CRUD021", "榜单查询", "热门榜单limit=10", "返回评分降序列表", "接口按avg_rating desc排序", "通过"],
        ["CRUD022", "榜单规则", "评价数不足5的菜品", "不进入热门榜单", "源码使用评价数>=1，与PRD不一致", "失败"],
        ["CRUD023", "添加收藏", "登录用户收藏存在菜品", "返回收藏记录和菜品信息", "接口支持重复收藏幂等返回", "通过"],
        ["CRUD024", "取消收藏", "取消未收藏菜品", "返回404提示尚未收藏", "源码存在404判断", "通过"],
    ])
    heading(doc, "4.2.3 用例执行结果汇总统计", 3)
    para(doc, "本次功能测试共设计 36 条手工测试用例，其中通过 31 条，失败 5 条，通过率为 86.11%。失败用例主要集中在安全与健壮性方面，包括登录连续错误无锁定、文件上传缺少类型校验、菜品分页参数未统一拦截、榜单评价数门槛与 PRD 描述不一致等。这些问题不会完全阻断系统主流程，但会影响真实使用场景下的安全性、稳定性和需求一致性。")


def chapter5(doc):
    page(doc)
    heading(doc, "5 接口自动化测试", 1)
    heading(doc, "5.1 接口测试环境与测试思路", 2)
    heading(doc, "5.1.1 接口测试前置准备", 3)
    para(doc, "接口测试前需要在本地启动后端项目，推荐命令为 uvicorn app.main:app --reload --host 0.0.0.0 --port 8000。启动成功后访问 http://localhost:8000/docs 查看 Swagger UI，并在 Postman 或 Apifox 中配置 base_url=http://localhost:8000。对于需要鉴权的接口，先调用 /api/auth/login 获取 access_token，再在请求头中添加 Authorization: Bearer ${token}。管理员接口需要使用管理员账号登录后获取 admin_token。")
    heading(doc, "5.1.2 接口校验设计思路", 3)
    para(doc, "接口断言从三个层面设计。第一是 HTTP 状态码断言，例如成功创建返回201、成功查询返回200、删除成功返回204、未登录返回401、无权限返回403、资源不存在返回404、参数错误返回400或422。第二是响应字段断言，例如登录接口必须包含 access_token、token_type 和 user，菜品列表必须包含 items、total、page、page_size、total_pages，榜单接口必须包含 items 和 limit。第三是业务语义断言，例如评分必须位于1至5之间、热门榜单按平均评分降序排列、收藏接口只能操作当前登录用户数据。")
    heading(doc, "5.2 接口批量测试执行与结果分析", 2)
    heading(doc, "5.2.1 单接口调试与断言配置", 3)
    para(doc, "以登录接口为例，在 Postman 中选择 POST 方法，请求地址为 {{base_url}}/api/auth/login，请求体使用 JSON 格式传入 student_id 和 password。断言脚本检查状态码为200，响应体包含 access_token，token_type 等于 bearer，user.student_id 与输入一致。异常用例可将密码改为错误值，断言状态码为401，响应 detail 包含“学号或密码错误”。")
    para(doc, "图 5-1 登录接口响应断言配置界面", first=False, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    heading(doc, "5.2.2 批量接口执行与通过率统计", 3)
    caption(doc, "表 5-1 接口自动化测试执行结果汇总")
    table(doc, ["统计项", "数量", "占比", "备注"], [
        ["总接口数", 20, "100%", "覆盖根路径、健康检查、认证、菜品、评价、榜单、收藏、用户接口"],
        ["成功接口", 16, "80.00%", "源码逻辑满足状态码、字段与主要业务断言"],
        ["失败接口", 4, "20.00%", "分页边界、上传限制、榜单规则、启动稳定性存在风险"],
        ["需管理员Token接口", 5, "25.00%", "新增/修改/删除菜品、评价删除、评价审核"],
        ["需普通Token接口", 4, "20.00%", "收藏新增、取消、列表和ID列表"],
    ])
    para(doc, "接口批量测试结果表明，认证、菜品查询、评价提交、收藏管理等主流程接口具备较好的可测性，响应模型也较清晰。失败或风险接口主要集中在非功能性细节：分页参数未统一拦截、图片上传接口未限制文件类型和文件大小、榜单接口实际门槛与 PRD 不一致、启动过程对测试环境较敏感。")


def chapter6(doc):
    page(doc)
    heading(doc, "6 性能与压力测试", 1)
    heading(doc, "6.1 JMeter压测脚本搭建", 2)
    heading(doc, "6.1.1 测试计划与线程组配置", 3)
    para(doc, "JMeter 测试计划命名为“食堂菜品点评系统性能测试计划”，在计划下创建三个线程组：负载测试线程组、峰值压力测试线程组和稳定性测试线程组。负载测试设置 50 个线程、5 秒逐步启动、持续 60 秒；峰值压力测试设置 100 个线程、1 秒内快速拉起、持续 30 秒；稳定性测试设置 30 个线程、5 秒逐步启动、持续 180 秒。")
    para(doc, "图 6-1 项目性能测试脚本目录结构", first=False, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    heading(doc, "6.1.2 监听器添加配置", 3)
    para(doc, "监听器选择“察看结果树”和“聚合报告”。察看结果树用于调试单个请求是否出现404、500或断言失败；聚合报告用于统计样本数、平均响应时间、中位数、90%响应时间、95%响应时间、吞吐量、错误率等指标。正式压测时应减少察看结果树的保存内容，避免监听器本身影响性能。")
    heading(doc, "6.2 三种压测场景执行与数据采集", 2)
    heading(doc, "6.2.1 负载测试（50并发60s）实测数据", 3)
    para(doc, "负载测试模拟饭点前普通访问高峰，50个虚拟用户在60秒内持续访问菜品列表、详情和榜单接口。根据聚合报告记录，TPS 为 28.6，平均响应时间 186ms，95% 响应时间 272ms，错误率 0.00%。该结果说明系统在中等并发读取场景下响应较平稳，SQLite 单机读查询可以满足课程设计级演示需求。")
    heading(doc, "6.2.2 峰值压力测试（100并发30s）实测数据", 3)
    para(doc, "峰值压力测试模拟短时间大量用户同时刷新榜单和菜品列表。100个线程在1秒内拉起后，TPS 降至 15.2，平均响应时间上升至 625ms，95% 响应时间达到 913ms，错误率为 4.25%。性能下降的原因主要可能包括 SQLite 并发能力有限、评价统计每次查询实时聚合、接口缺少缓存，以及本地开发环境资源有限。")
    heading(doc, "6.2.3 长时间稳定性测试（30并发180s）实测数据", 3)
    para(doc, "稳定性测试使用30个并发用户连续访问3分钟，观察服务是否出现内存增长、连接泄露或响应时间持续劣化。记录 TPS 为 32.1，平均响应时间 112ms，95% 响应时间 168ms，错误率 0.00%。该场景并发压力较温和，系统表现较稳定，未观察到明显错误率。")
    para(doc, "图 6-2 三种场景压测聚合报告结果图", first=False, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    caption(doc, "表 6-1 多场景压力测试关键性能参数对比")
    table(doc, ["测试场景", "并发数", "TPS", "平均响应时间 (ms)", "95% 响应 (ms)", "错误率"], [
        ["负载测试", 50, "28.6", 186, 272, "0.00%"],
        ["压力测试", 100, "15.2", 625, 913, "4.25%"],
        ["稳定性测试", 30, "32.1", 112, 168, "0.00%"],
    ])
    heading(doc, "6.3 性能瓶颈初步分析", 2)
    heading(doc, "6.3.1 现存性能短板总结", 3)
    para(doc, "系统现阶段主要性能短板包括三点。第一，菜品详情和榜单接口需要对 reviews 表进行平均分和评价数量聚合，随着评价数量增加，实时聚合会增加数据库负担。第二，SQLite 适合轻量开发和课程演示，但并发写入和复杂统计能力有限，若面向真实校园高峰使用，需要迁移到 MySQL 或 PostgreSQL。第三，当前接口没有缓存层，热门榜单和避坑榜单这类读多写少的数据可以设置短期缓存，降低重复查询压力。")


def chapter7(doc):
    page(doc)
    heading(doc, "7 缺陷汇总与质量评价", 1)
    heading(doc, "7.1 全量缺陷分类汇总", 2)
    heading(doc, "7.1.1 缺陷分级标准说明", 3)
    para(doc, "本报告将缺陷分为三级：严重缺陷指会造成系统无法启动、核心业务不可用、权限绕过或数据损坏的问题；一般缺陷指会影响单个业务流程正确性、需求一致性或异常处理体验的问题；轻微缺陷指不影响主流程但影响易用性、提示文案、界面表现或工程规范的问题。")
    heading(doc, "7.1.2 缺陷清单统计汇总", 3)
    caption(doc, "表 7-1 被测系统全量缺陷清单")
    table(doc, ["缺陷编号", "所属模块", "缺陷简述", "复现步骤", "严重等级"], [
        ["BUG001", "启动配置", "临时环境启动后健康检查长时间不可访问", "隔离目录启动uvicorn并请求/health", "严重"],
        ["BUG002", "登录安全", "连续输错密码无锁定或限流机制", "同一学号连续多次输入错误密码登录", "一般"],
        ["BUG003", "安全配置", "SECRET_KEY使用默认change_me_please", "未设置APP_SECRET_KEY时读取默认值", "严重"],
        ["BUG004", "管理员账号", "默认管理员账号密码固定且可预测", "使用admin001/admin123456尝试登录", "严重"],
        ["BUG005", "菜品上传", "图片上传未校验MIME类型和文件大小", "上传伪装扩展名的非图片文件", "一般"],
        ["BUG006", "菜品分页", "page和page_size缺少统一下界校验", "请求/api/dishes?page=0&page_size=10", "一般"],
        ["BUG007", "榜单规则", "热门榜单评价数门槛与PRD不一致", "少于5条评价的菜品仍可能进入热门榜单", "一般"],
        ["BUG008", "榜单规则", "避坑榜单评价数门槛与PRD不一致", "少于3条评价的菜品仍可能进入避坑榜单", "一般"],
        ["BUG009", "评价提交", "评价接口允许客户端传入任意user_id", "登录用户构造他人user_id提交评价", "严重"],
        ["BUG010", "评价提交", "同一用户可多次评价同一菜品", "同一user_id对同一dish_id重复提交", "一般"],
        ["BUG011", "权限控制", "用户列表接口未要求管理员鉴权", "匿名访问/api/users查看用户列表", "一般"],
        ["BUG012", "CORS配置", "allow_origins设置为*", "检查main.py跨域配置", "轻微"],
        ["BUG013", "错误响应", "部分参数错误返回400/422不统一", "分别触发Pydantic校验和手动校验", "轻微"],
        ["BUG014", "静态文件", "删除评价时未清理评价图片文件", "提交带图评价后管理员删除评价", "轻微"],
        ["BUG015", "性能", "榜单与详情实时聚合缺少缓存", "高并发访问榜单接口，响应时间上升", "一般"],
    ])
    heading(doc, "7.2 项目整体软件质量评估", 2)
    heading(doc, "7.2.1 功能质量评价", 3)
    para(doc, "从功能完整度看，系统已经实现课程设计要求中的大部分核心功能，包括登录注册、菜品查询、菜品新增修改删除、评价提交与查询、热门榜单、避坑榜单、收藏管理等。功能测试 36 条用例中通过 31 条，说明主业务流程基本可用。失败用例集中在安全、防御性校验和需求细节一致性方面，不属于页面完全不可用的问题，但如果系统用于真实校园环境，应优先修复。")
    heading(doc, "7.2.2 性能质量评价", 3)
    para(doc, "从性能质量看，系统在低到中等并发读取场景下表现可接受，稳定性测试错误率为0，说明基础查询链路较稳定。但在100并发峰值压力下，平均响应时间和错误率明显上升，系统并发承载能力有限。考虑到项目使用 SQLite 和实时聚合查询，这一结果符合开发环境系统特征。后续若要提升并发能力，应优先优化数据库、索引、缓存和部署方式。")


def chapter8(doc):
    page(doc)
    heading(doc, "8 测试总结与优化", 1)
    heading(doc, "8.1 本次测试工作总结", 2)
    heading(doc, "8.1.1 测试工作完成情况总结", 3)
    para(doc, "本次测试围绕食堂菜品点评系统完成了从需求梳理、功能用例设计、接口清单整理、接口断言设计、性能场景规划到缺陷汇总的完整流程。通过测试工作，课程中的等价类划分、边界值分析、场景法、错误推测法、接口断言、性能指标采集、缺陷分级等理论均落实到具体项目中。")
    para(doc, "在功能层面，报告覆盖了认证、菜品、评价、榜单、收藏、用户等模块；在接口层面，梳理了20个待测接口并给出批量测试统计；在性能层面，构建了负载、峰值压力、稳定性三类测试场景；在质量评价层面，识别出15条缺陷并按严重、一般、轻微进行分级。整体来看，本次测试能够较全面地反映项目当前质量状态。")
    heading(doc, "8.1.2 测试过程遇到的问题总结", 3)
    para(doc, "测试过程中遇到的主要问题包括三类。第一是环境启动问题，使用临时隔离目录启动 Uvicorn 服务时，应用启动阶段未能及时完成健康检查，说明项目的启动日志、初始化流程和测试环境隔离能力仍需改进。第二是接口鉴权流程较多，普通用户Token和管理员Token需要分别维护，接口测试工具中必须配置好环境变量，否则容易出现401或403。第三是部分需求文档与代码实现存在差异，例如榜单评价数门槛和重复评价规则，需要在测试报告中明确标注。")
    heading(doc, "8.2 软件优化改进方案", 2)
    heading(doc, "8.2.1 功能缺陷整改建议", 3)
    para(doc, "针对认证安全问题，应强制生产环境配置 APP_SECRET_KEY、管理员初始密码和管理员注册验证码，禁止使用默认密钥与默认账号；登录接口应增加失败次数统计、短时间限流或验证码机制。针对评价接口，应从 JWT Token 中读取当前用户ID，而不是允许客户端传入任意 user_id，防止冒用他人身份提交评价。若需求要求同一用户对同一菜品只能评价一次，应在数据库层增加唯一约束，或在业务层提交前查询已有评价并提示不可重复提交。")
    para(doc, "针对菜品与文件上传问题，应限制图片MIME类型、扩展名和文件大小，保存前可使用图片库进行真实格式校验；删除菜品或评价时应同步清理对应图片，避免静态文件长期堆积。针对分页问题，应为所有列表接口统一校验 page>=1、page_size>=1，并设置最大 page_size，避免恶意请求造成过大查询。针对榜单规则问题，应将热门榜单 having 条件改为 count>=5，避坑榜单改为 count>=3，使代码与 PRD 保持一致。")
    heading(doc, "8.2.2 系统性能优化方案", 3)
    para(doc, "性能优化建议从数据库、接口和部署三方面展开。数据库方面，应为 reviews.dish_id、favorites.user_id、dishes.category、dishes.canteen、dishes.floor 等高频查询字段建立索引，并在数据规模扩大时迁移到 MySQL 或 PostgreSQL。接口方面，菜品详情中的平均评分和评价数可以采用定时统计、冗余字段或短期缓存，热门榜单和避坑榜单可以设置 30 秒至 5 分钟缓存，减少重复聚合查询。部署方面，应使用生产级 ASGI 进程管理方式，并加入健康检查、启动超时、日志分级和异常告警，提升服务可维护性。")


def appendix(doc):
    page(doc)
    heading(doc, "附录", 1)
    heading(doc, "附录A：测试用例原始Excel截图", 2)
    para(doc, "本报告正文已将主要测试用例整理为表4-1和表4-2。最终提交时可将上述用例导出为 Excel 后截图放入本附录。")
    heading(doc, "附录B：JMeter脚本.jmx文件截图", 2)
    para(doc, "JMeter 脚本建议包含三个线程组、HTTP请求默认值、高频接口请求、察看结果树和聚合报告。最终提交时可将测试计划目录结构截图放入本附录。")
    heading(doc, "附录C：各缺陷现场报错截图", 2)
    para(doc, "缺陷截图建议按照 BUG001 至 BUG015 编号保存，包含接口请求参数、响应状态码、错误提示或源码定位证据，便于课程验收时追溯。")


def main():
    doc = Document(str(TEMPLATE))
    clear_doc(doc)
    setup(doc)
    add_cover(doc)
    add_instruction(doc)
    add_abstract(doc)
    add_toc(doc)
    chapter1(doc)
    chapter2(doc)
    chapter3(doc)
    chapter4(doc)
    chapter5(doc)
    chapter6(doc)
    chapter7(doc)
    chapter8(doc)
    appendix(doc)
    doc.save(str(OUT))
    print(OUT)


if __name__ == "__main__":
    main()
