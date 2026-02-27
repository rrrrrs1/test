#!/usr/bin/env python3
"""Generate a Word document about CC Remote Control (CC远程控制)."""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE


def set_cell_shading(cell, color):
    """Set cell background color."""
    from docx.oxml.ns import qn
    from lxml import etree
    shading = etree.SubElement(cell._tc.get_or_add_tcPr(), qn("w:shd"))
    shading.set(qn("w:fill"), color)
    shading.set(qn("w:val"), "clear")


def create_document():
    doc = Document()

    # ── Global style defaults ──
    style = doc.styles["Normal"]
    font = style.font
    font.name = "Microsoft YaHei"
    font.size = Pt(11)

    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.17)
        section.right_margin = Cm(3.17)

    # ══════════════════════════════════════════════════════════
    # Title Page
    # ══════════════════════════════════════════════════════════
    for _ in range(6):
        doc.add_paragraph("")

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("CC 远程控制系统")
    run.bold = True
    run.font.size = Pt(28)
    run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("技术方案与使用指南")
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x4A, 0x4A, 0x4A)

    doc.add_paragraph("")

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = meta.add_run("文档版本：V1.0\n编制日期：2026 年 2 月")
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    doc.add_page_break()

    # ══════════════════════════════════════════════════════════
    # Table of Contents (text-based)
    # ══════════════════════════════════════════════════════════
    toc_title = doc.add_heading("目  录", level=1)
    toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    toc_items = [
        "一、概述 ……………………………………………………… 3",
        "二、系统架构 ………………………………………………… 3",
        "三、核心功能说明 ………………………………………… 4",
        "四、系统环境要求 ………………………………………… 5",
        "五、安装与部署 ………………………………………… 6",
        "六、操作指南 …………………………………………… 7",
        "七、安全策略与合规 ………………………………… 9",
        "八、常见问题与排查 ……………………………… 10",
        "九、总结与展望 …………………………………… 11",
    ]
    for item in toc_items:
        p = doc.add_paragraph(item)
        p.paragraph_format.space_after = Pt(4)

    doc.add_page_break()

    # ══════════════════════════════════════════════════════════
    # 一、概述
    # ══════════════════════════════════════════════════════════
    doc.add_heading("一、概述", level=1)

    doc.add_heading("1.1 文档目的", level=2)
    doc.add_paragraph(
        '本文档旨在全面介绍 CC 远程控制系统（以下简称"CC 系统"）的技术架构、'
        '核心功能、部署方案以及日常运维操作流程，为系统管理员、运维工程师及'
        '相关技术人员提供权威的参考依据。'
    )

    doc.add_heading("1.2 适用范围", level=2)
    doc.add_paragraph(
        "本文档适用于企业内部 IT 运维团队在合法授权场景下，使用 CC 远程控制系统"
        "进行远程桌面管理、设备监控、技术支持等工作。所有使用必须符合相关法律法规"
        "及企业信息安全管理制度。"
    )

    doc.add_heading("1.3 CC 远程控制简介", level=2)
    doc.add_paragraph(
        "CC 远程控制系统是一款面向企业级 IT 运维场景的远程管理平台。它采用"
        "客户端-服务器（C/S）架构，支持跨平台远程桌面访问、文件传输、"
        "命令执行及集中化设备管理。系统设计注重安全性、稳定性与可扩展性，"
        "可满足中大型组织的运维管理需求。"
    )

    p = doc.add_paragraph("CC 远程控制系统的核心优势包括：")
    advantages = [
        "端到端加密通信，保障数据传输安全",
        "低延迟、高帧率远程桌面体验",
        "支持 Windows、macOS、Linux 等主流操作系统",
        "灵活的权限管理与审计机制",
        "支持大规模设备批量管理",
        "丰富的 API 接口，便于二次开发与系统集成",
    ]
    for adv in advantages:
        doc.add_paragraph(adv, style="List Bullet")

    # ══════════════════════════════════════════════════════════
    # 二、系统架构
    # ══════════════════════════════════════════════════════════
    doc.add_heading("二、系统架构", level=1)

    doc.add_heading("2.1 总体架构", level=2)
    doc.add_paragraph(
        "CC 远程控制系统采用分层架构设计，主要由以下组件构成："
    )

    # Architecture table
    table = doc.add_table(rows=6, cols=3)
    table.style = "Light Grid Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    headers = ["层级", "组件名称", "功能描述"]
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True

    data = [
        ("接入层", "控制端客户端", "管理员操作界面，发起远程连接与管理指令"),
        ("接入层", "被控端代理程序", "部署在目标设备上，接收并执行远程指令"),
        ("服务层", "中继/信令服务器", "负责连接协商、NAT 穿透、会话管理"),
        ("服务层", "认证与授权服务", "用户身份验证、权限管理、Token 签发"),
        ("数据层", "数据库与日志存储", "存储设备信息、操作日志、审计记录"),
    ]
    for row_idx, (tier, name, desc) in enumerate(data, start=1):
        table.rows[row_idx].cells[0].text = tier
        table.rows[row_idx].cells[1].text = name
        table.rows[row_idx].cells[2].text = desc

    doc.add_paragraph("")

    doc.add_heading("2.2 通信流程", level=2)
    doc.add_paragraph(
        "CC 系统的典型远程连接流程如下："
    )
    steps = [
        "控制端用户通过客户端登录系统，获取认证令牌（Token）。",
        "控制端选择目标被控设备，向信令服务器发起连接请求。",
        "信令服务器验证双方身份与权限，下发连接参数。",
        "系统优先尝试 P2P 直连（UDP 打洞）；若失败则通过中继服务器转发。",
        "建立端到端加密隧道（TLS 1.3 + AES-256-GCM），开始远程会话。",
        "会话过程中，所有操作均被记录至审计日志。",
    ]
    for i, step in enumerate(steps, 1):
        doc.add_paragraph(f"{i}. {step}")

    doc.add_heading("2.3 网络拓扑示意", level=2)
    doc.add_paragraph(
        "典型部署网络拓扑如下所示（文字描述）："
    )

    topo = doc.add_paragraph()
    topo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = topo.add_run(
        "┌──────────────┐     ┌──────────────────┐     ┌──────────────┐\n"
        "│  控制端客户端  │────▶│  信令/中继服务器   │◀────│  被控端代理   │\n"
        "│ (管理员 PC)   │     │  (云端/自建机房)   │     │ (目标设备)   │\n"
        "└──────────────┘     └──────────────────┘     └──────────────┘\n"
        "                           │\n"
        "                     ┌─────┴─────┐\n"
        "                     │ 认证服务器  │\n"
        "                     │ 数据库集群  │\n"
        "                     └───────────┘"
    )
    run.font.size = Pt(9)

    # ══════════════════════════════════════════════════════════
    # 三、核心功能说明
    # ══════════════════════════════════════════════════════════
    doc.add_heading("三、核心功能说明", level=1)

    doc.add_heading("3.1 远程桌面控制", level=2)
    doc.add_paragraph(
        "提供实时远程桌面访问能力，支持以下特性："
    )
    features_desktop = [
        "高清画面传输：支持自适应分辨率与帧率调节，最高支持 4K@60fps",
        "低延迟交互：优化编码算法，局域网延迟 < 20ms，广域网延迟 < 100ms",
        "多显示器支持：可查看和操作被控端的多个显示器",
        "剪贴板同步：支持文本与图片格式的双向剪贴板共享",
        "远程打印：支持将被控端文档通过控制端本地打印机输出",
    ]
    for f in features_desktop:
        doc.add_paragraph(f, style="List Bullet")

    doc.add_heading("3.2 文件传输", level=2)
    doc.add_paragraph(
        "内置高效文件传输模块，具备以下能力："
    )
    features_file = [
        "双向文件传输：支持拖拽式操作，在控制端与被控端之间传送文件",
        "断点续传：支持大文件传输中断后自动恢复",
        "批量操作：支持文件/文件夹的批量上传与下载",
        "传输加密：所有文件传输均经过 AES-256 加密保护",
        "传输速率：局域网环境下可达 100 MB/s 以上",
    ]
    for f in features_file:
        doc.add_paragraph(f, style="List Bullet")

    doc.add_heading("3.3 远程命令执行", level=2)
    doc.add_paragraph(
        "支持在被控设备上远程执行系统命令与脚本："
    )
    features_cmd = [
        "交互式终端：提供类似 SSH 的远程 Shell 体验",
        "脚本分发：支持批量向多台设备推送并执行脚本（Bash、PowerShell、Python 等）",
        "执行结果回收：实时收集命令输出与执行状态",
        "超时控制：可设置命令执行超时时间，防止任务挂起",
    ]
    for f in features_cmd:
        doc.add_paragraph(f, style="List Bullet")

    doc.add_heading("3.4 设备管理", level=2)
    doc.add_paragraph(
        "提供集中化的设备管理面板："
    )
    features_device = [
        "设备清单：自动发现与注册网络内设备，维护统一资产台账",
        "分组管理：按部门、地域、业务线等维度灵活分组",
        "状态监控：实时显示设备在线状态、CPU / 内存 / 磁盘使用率",
        "告警通知：设备离线、资源超限等异常事件自动推送告警",
        "远程重启/关机：支持对设备执行远程电源管理操作",
    ]
    for f in features_device:
        doc.add_paragraph(f, style="List Bullet")

    doc.add_heading("3.5 屏幕录制与审计", level=2)
    doc.add_paragraph(
        "为满足合规性要求，系统内置完整的操作审计能力："
    )
    features_audit = [
        "屏幕录像：可对远程会话进行全程录像，支持回放",
        "操作日志：详细记录每一次连接、命令执行、文件操作",
        "审计报告：支持按时间、用户、设备维度生成审计报告",
        "日志导出：支持将审计数据导出至 SIEM 系统进行集中分析",
    ]
    for f in features_audit:
        doc.add_paragraph(f, style="List Bullet")

    # ══════════════════════════════════════════════════════════
    # 四、系统环境要求
    # ══════════════════════════════════════════════════════════
    doc.add_heading("四、系统环境要求", level=1)

    doc.add_heading("4.1 控制端（管理员端）", level=2)

    table2 = doc.add_table(rows=6, cols=2)
    table2.style = "Light Grid Accent 1"
    table2.alignment = WD_TABLE_ALIGNMENT.CENTER

    ctrl_reqs = [
        ("项目", "要求"),
        ("操作系统", "Windows 10/11、macOS 12+、Ubuntu 20.04+"),
        ("处理器", "Intel i5 / AMD Ryzen 5 及以上"),
        ("内存", "≥ 8 GB RAM"),
        ("网络", "≥ 10 Mbps 带宽（推荐 50 Mbps 以上）"),
        ("磁盘空间", "≥ 500 MB 可用空间"),
    ]
    for row_idx, (k, v) in enumerate(ctrl_reqs):
        table2.rows[row_idx].cells[0].text = k
        table2.rows[row_idx].cells[1].text = v
        if row_idx == 0:
            for cell in table2.rows[0].cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True

    doc.add_paragraph("")

    doc.add_heading("4.2 被控端", level=2)

    table3 = doc.add_table(rows=6, cols=2)
    table3.style = "Light Grid Accent 1"
    table3.alignment = WD_TABLE_ALIGNMENT.CENTER

    agent_reqs = [
        ("项目", "要求"),
        ("操作系统", "Windows 7+、macOS 10.15+、主流 Linux 发行版"),
        ("处理器", "Intel / AMD / ARM（支持 ARM64）"),
        ("内存", "≥ 2 GB RAM"),
        ("网络", "≥ 2 Mbps 带宽"),
        ("磁盘空间", "≥ 200 MB 可用空间"),
    ]
    for row_idx, (k, v) in enumerate(agent_reqs):
        table3.rows[row_idx].cells[0].text = k
        table3.rows[row_idx].cells[1].text = v
        if row_idx == 0:
            for cell in table3.rows[0].cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True

    doc.add_paragraph("")

    doc.add_heading("4.3 服务端", level=2)

    table4 = doc.add_table(rows=6, cols=2)
    table4.style = "Light Grid Accent 1"
    table4.alignment = WD_TABLE_ALIGNMENT.CENTER

    srv_reqs = [
        ("项目", "要求"),
        ("操作系统", "CentOS 7+、Ubuntu 20.04+、Debian 11+"),
        ("处理器", "≥ 4 核 CPU"),
        ("内存", "≥ 16 GB RAM（推荐 32 GB）"),
        ("网络", "≥ 100 Mbps 带宽，需具备公网 IP 或域名"),
        ("磁盘空间", "≥ 100 GB SSD（日志存储按需扩展）"),
    ]
    for row_idx, (k, v) in enumerate(srv_reqs):
        table4.rows[row_idx].cells[0].text = k
        table4.rows[row_idx].cells[1].text = v
        if row_idx == 0:
            for cell in table4.rows[0].cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True

    # ══════════════════════════════════════════════════════════
    # 五、安装与部署
    # ══════════════════════════════════════════════════════════
    doc.add_heading("五、安装与部署", level=1)

    doc.add_heading("5.1 服务端部署", level=2)
    doc.add_paragraph("服务端推荐使用 Docker 容器化部署，步骤如下：")

    deploy_steps = [
        (
            "环境准备",
            "安装 Docker 及 Docker Compose：\n"
            "  curl -fsSL https://get.docker.com | sh\n"
            "  apt install -y docker-compose",
        ),
        (
            "获取部署包",
            "从官方仓库拉取镜像：\n"
            "  docker pull ccremote/server:latest\n"
            "  docker pull ccremote/relay:latest",
        ),
        (
            "配置参数",
            "编辑 docker-compose.yml，配置以下关键参数：\n"
            "  - 数据库连接字符串\n"
            "  - TLS 证书路径\n"
            "  - 信令服务器监听端口（默认 8443）\n"
            "  - 中继服务器端口范围（默认 10000-20000/UDP）",
        ),
        (
            "启动服务",
            "执行以下命令启动所有服务：\n"
            "  docker-compose up -d\n"
            "  docker-compose ps  # 确认所有容器运行正常",
        ),
        (
            "验证部署",
            "访问管理后台 https://<server-ip>:8443/admin\n"
            "使用初始管理员账号登录，完成初始化配置。",
        ),
    ]
    for title, detail in deploy_steps:
        doc.add_heading(title, level=3)
        doc.add_paragraph(detail)

    doc.add_heading("5.2 控制端安装", level=2)
    install_ctrl = [
        "从官方网站下载对应操作系统版本的控制端安装包。",
        "运行安装程序，按照向导完成安装。",
        "首次启动时，输入服务器地址并使用管理员分配的账号登录。",
        "完成双因素认证（2FA）绑定（推荐）。",
    ]
    for i, step in enumerate(install_ctrl, 1):
        doc.add_paragraph(f"{i}. {step}")

    doc.add_heading("5.3 被控端部署", level=2)
    install_agent = [
        "通过管理后台生成被控端安装包（可自定义配置参数）。",
        "将安装包分发至目标设备（支持 GPO、SCCM 等企业分发工具）。",
        "安装完成后，被控端代理自动注册至服务器。",
        "管理员在控制台确认设备注册，分配至对应设备组。",
    ]
    for i, step in enumerate(install_agent, 1):
        doc.add_paragraph(f"{i}. {step}")

    # ══════════════════════════════════════════════════════════
    # 六、操作指南
    # ══════════════════════════════════════════════════════════
    doc.add_heading("六、操作指南", level=1)

    doc.add_heading("6.1 建立远程连接", level=2)
    doc.add_paragraph(
        "以下为建立远程桌面连接的标准操作流程："
    )
    ops = [
        "打开控制端客户端，使用账号密码或 SSO 方式登录。",
        "在设备列表中找到目标设备（可通过搜索、筛选或分组定位）。",
        '右键点击目标设备，选择"远程桌面"。',
        "等待连接建立（通常 2-5 秒）。",
        "连接成功后，即可在控制端操作被控设备的桌面。",
        '操作完毕后，点击"断开连接"按钮结束会话。',
    ]
    for i, op in enumerate(ops, 1):
        doc.add_paragraph(f"{i}. {op}")

    doc.add_heading("6.2 文件传输操作", level=2)
    doc.add_paragraph(
        "在远程连接状态下，可通过以下方式传输文件："
    )
    file_ops = [
        '方式一：在远程桌面工具栏中点击"文件传输"按钮，打开文件管理器。',
        "方式二：直接将本地文件拖拽至远程桌面窗口中进行上传。",
        '方式三：在被控端右键文件，选择"发送至控制端"进行下载。',
    ]
    for op in file_ops:
        doc.add_paragraph(op, style="List Bullet")

    doc.add_heading("6.3 远程命令执行", level=2)
    doc.add_paragraph(
        "使用远程终端功能执行系统命令："
    )
    cmd_ops = [
        '在设备列表中右键目标设备，选择"远程终端"。',
        "系统将打开一个远程 Shell 窗口。",
        "输入需要执行的命令并按回车。",
        "命令输出将实时显示在终端窗口中。",
        "支持 Tab 自动补全与命令历史记录。",
    ]
    for i, op in enumerate(cmd_ops, 1):
        doc.add_paragraph(f"{i}. {op}")

    doc.add_heading("6.4 批量操作", level=2)
    doc.add_paragraph(
        "对多台设备执行批量操作："
    )
    batch_ops = [
        "在设备列表中勾选多台设备（或选择设备组）。",
        '点击工具栏中的"批量操作"按钮。',
        "选择操作类型：批量执行命令 / 批量文件分发 / 批量重启等。",
        "配置操作参数并确认执行。",
        '在"任务中心"查看批量任务执行进度与结果。',
    ]
    for i, op in enumerate(batch_ops, 1):
        doc.add_paragraph(f"{i}. {op}")

    # ══════════════════════════════════════════════════════════
    # 七、安全策略与合规
    # ══════════════════════════════════════════════════════════
    doc.add_heading("七、安全策略与合规", level=1)

    doc.add_heading("7.1 通信安全", level=2)
    security_comm = [
        "所有通信链路均采用 TLS 1.3 加密传输。",
        "远程桌面会话使用 AES-256-GCM 端到端加密。",
        "支持自定义 CA 证书，适配企业 PKI 体系。",
        "定期轮换会话密钥，防止密钥泄露风险。",
    ]
    for s in security_comm:
        doc.add_paragraph(s, style="List Bullet")

    doc.add_heading("7.2 身份认证与访问控制", level=2)
    security_auth = [
        "支持多种认证方式：账号密码、LDAP/AD、SSO（SAML/OAuth2）。",
        "强制双因素认证（TOTP、硬件密钥）。",
        "基于角色的访问控制（RBAC）：管理员、操作员、审计员等角色。",
        "支持 IP 白名单与时间段访问控制。",
        "会话超时自动断开，防止未授权访问。",
    ]
    for s in security_auth:
        doc.add_paragraph(s, style="List Bullet")

    doc.add_heading("7.3 审计与合规", level=2)
    security_audit = [
        "所有操作行为全量记录，包括登录、连接、命令、文件操作。",
        "支持屏幕录像与回放功能。",
        "审计日志防篡改（签名校验机制）。",
        "支持与企业 SIEM 系统（如 Splunk、ELK）集成。",
        "满足等保 2.0 三级、GDPR、SOC 2 等合规要求。",
    ]
    for s in security_audit:
        doc.add_paragraph(s, style="List Bullet")

    doc.add_heading("7.4 数据安全", level=2)
    security_data = [
        "支持敏感操作审批流程（如访问核心服务器需二次授权）。",
        "可配置文件传输黑白名单（按文件类型、大小限制）。",
        "远程桌面水印功能，防止截屏泄密。",
        "数据库加密存储，敏感字段脱敏处理。",
    ]
    for s in security_data:
        doc.add_paragraph(s, style="List Bullet")

    # ══════════════════════════════════════════════════════════
    # 八、常见问题与排查
    # ══════════════════════════════════════════════════════════
    doc.add_heading("八、常见问题与排查", level=1)

    faq_table = doc.add_table(rows=7, cols=3)
    faq_table.style = "Light Grid Accent 1"
    faq_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    faq_headers = ["序号", "问题描述", "解决方案"]
    for i, h in enumerate(faq_headers):
        cell = faq_table.rows[0].cells[i]
        cell.text = h
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True

    faqs = [
        ("1", "无法连接到被控端", "检查被控端代理是否运行；确认防火墙已放行相关端口（8443/TCP, 10000-20000/UDP）；检查网络连通性。"),
        ("2", "远程桌面画面卡顿", "降低画质设置；检查网络带宽是否充足；确认被控端 CPU 使用率是否过高。"),
        ("3", "文件传输失败", "检查磁盘剩余空间；确认文件未被其他进程锁定；查看传输日志获取详细错误信息。"),
        ("4", "登录认证失败", "确认账号密码正确；检查 LDAP/AD 连接是否正常；确认 2FA 设备时间同步。"),
        ("5", "被控端离线", "检查被控端网络连接；确认代理服务是否运行（systemctl status cc-agent）；查看代理日志。"),
        ("6", "服务器性能不足", "检查并发连接数是否超过许可限制；考虑横向扩展中继服务器节点；优化数据库查询性能。"),
    ]
    for row_idx, (num, issue, solution) in enumerate(faqs, start=1):
        faq_table.rows[row_idx].cells[0].text = num
        faq_table.rows[row_idx].cells[1].text = issue
        faq_table.rows[row_idx].cells[2].text = solution

    # ══════════════════════════════════════════════════════════
    # 九、总结与展望
    # ══════════════════════════════════════════════════════════
    doc.add_heading("九、总结与展望", level=1)

    doc.add_paragraph(
        "CC 远程控制系统作为企业级远程管理平台，在安全性、性能和可扩展性方面"
        "均达到了行业领先水平。通过本文档的指导，用户可以快速完成系统部署、"
        "熟悉日常操作流程，并建立完善的安全管理策略。"
    )

    doc.add_paragraph(
        "未来，CC 远程控制系统将持续在以下方向进行演进："
    )
    future = [
        "AI 智能运维：引入人工智能技术，实现异常检测、智能告警和自动化修复。",
        "零信任架构：深度集成零信任安全模型，提升访问控制的精细度与安全性。",
        "移动端支持：推出 iOS 和 Android 原生控制端应用，满足移动办公需求。",
        "IoT 设备管理：扩展对物联网设备的远程管理能力。",
        "混合云部署：支持公有云、私有云和混合云环境的统一管理。",
    ]
    for f in future:
        doc.add_paragraph(f, style="List Bullet")

    doc.add_paragraph("")

    # Disclaimer
    disclaimer = doc.add_paragraph()
    disclaimer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = disclaimer.add_run(
        "【免责声明】\n"
        "本文档仅供合法授权的企业 IT 运维管理使用。任何将本系统用于非法目的的行为，"
        "均由使用者自行承担法律责任。请严格遵守《中华人民共和国网络安全法》等相关法律法规。"
    )
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

    # Save
    output_path = "/home/user/test/CC远程控制系统技术方案与使用指南.docx"
    doc.save(output_path)
    print(f"Document saved to: {output_path}")
    return output_path


if __name__ == "__main__":
    create_document()
