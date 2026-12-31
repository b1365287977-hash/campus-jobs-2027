#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从 SQLite 核心数据库导出：
  1. 交互式本地/云端通用校招看板网页: docs/index.html + docs/jobs_data.js
     (内置「🤖 一键复制当前筛选企业为 Muse 自动投递指令」功能！)
  2. 多分表高亮 Excel 总库: exports/2027校招企业总库_自动更新.xlsx
  3. Muse 专属自动投递供给池: exports/muse_supply/ (同步复制到外层「Muse自动投递供给池/」)
     - 1_Muse直接复制指令_今日最高优Top30批.md
     - 2_Muse高匹配官网直投企业总池_长三角优先.csv
     - 3_Muse高匹配官网直投企业总池.json
"""
from __future__ import annotations

import csv
import datetime as dt
import json
import re
import shutil
import sqlite3
import subprocess
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
DB_PATH = ROOT / "data" / "campus_jobs.db"
DOCS_DIR = ROOT / "docs"
EXPORTS_DIR = ROOT / "exports"
MUSE_EXPORT_DIR = EXPORTS_DIR / "muse_supply"
EXCEL_NAME = "2027校招企业总库_自动更新.xlsx"

BEIJING_TZ = dt.timezone(dt.timedelta(hours=8))

RESUME_BASE = "/Users/ggsmac/Desktop/简历AI"
TRACK_TO_MUSE_META = {
    "机器视觉与AI算法": {
        "resume": f"{RESUME_BASE}/耿百川_视觉算法工程师_单页投递版.pdf",
        "role_keywords": "机器视觉 / 视觉算法 / 图像处理 / CV / 算法工程师",
    },
    "FAE与技术支持/系统集成": {
        "resume": f"{RESUME_BASE}/耿百川_视觉应用与FAE系统集成_2027届硕士.pdf",
        "role_keywords": "FAE / 现场应用工程师 / 技术支持 / 系统集成 / 集成调试 / 售后工程师",
    },
    "电气自动化与机器人控制": {
        "resume": f"{RESUME_BASE}/耿百川_电气自动化工程师_单页投递版.pdf",
        "role_keywords": "电气工程师 / 自动化工程师 / 控制工程 / 机器人 / 设备工程师 / 机电",
    },
    "半导体与高端装备制造": {
        "resume": f"{RESUME_BASE}/耿百川_电气自动化工程师_单页投递版.pdf",
        "role_keywords": "设备工程师 / 工艺工程师 / 集成调试 / 电气自动化 / 机械结构 / FAE",
    },
    "质量/采购/供应链与产品": {
        "resume": f"{RESUME_BASE}/耿百川_产品质量与采购_单页投递版.pdf",
        "role_keywords": "质量工程师 / SQE / 采购工程师 / 供应链 / 计划员 / 产品助理",
    },
}
DEFAULT_MUSE_META = {
    "resume": f"{RESUME_BASE}/耿百川_通用综合简历_单页投递版.pdf",
    "role_keywords": "研发工程师 / 技术支持 / 自动化 / 机械电子 / 管培生",
}


def classify_ats(url: str) -> tuple[str, int]:
    """识别网申系统类型并给出 Muse 网页自动填表友好度权重 (越高越适合直接网申)"""
    u = (url or "").lower()
    if "jobs.feishu.cn" in u:
        return "飞书招聘直申(极易填表)", 95
    if "mokahr.com" in u:
        return "Moka校招直申(标准易填)", 92
    if ".zhiye.com" in u:
        return "北森Beisen校招直申", 88
    if "hotjob.cn" in u or "dayee.com" in u:
        return "大易校招直申", 85
    if "iguopin.com" in u:
        return "国聘网官方直投", 82
    if "ncss.cn" in u:
        return "教育部24365直投", 80
    if "bysjy.com.cn" in u or "91job.org.cn" in u:
        return "高校就业网直投", 78
    if "mp.weixin.qq.com" in u:
        return "微信推文(需从正文进官网/邮箱)", 35
    if "docs.qq.com" in u or "feishu.cn/base" in u or "wps.cn" in u:
        return "在线收集表/文档", 60
    if u.startswith("http"):
        return "企业自建官方校招站", 86
    return "未知入口", 20


def style_sheet(ws, col_widths: list[int], freeze: str = "A2") -> None:
    header_fill = PatternFill("solid", fgColor="1E3A8A")
    header_font = Font(name="PingFang SC", bold=True, color="FFFFFF", size=11)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = freeze
    ws.auto_filter.ref = ws.dimensions
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def export_excel(conn: sqlite3.Connection, out_path: Path) -> None:
    wb = Workbook()

    tier_fills = {
        "S": PatternFill("solid", fgColor="DCFCE7"),
        "A": PatternFill("solid", fgColor="EFF6FF"),
    }
    urgent_fill = PatternFill("solid", fgColor="FEF2F2")
    body_font = Font(name="PingFang SC", size=10)
    link_font = Font(name="PingFang SC", size=10, color="1D4ED8", underline="single")

    ws1 = wb.active
    ws1.title = "1_工科高匹配优先投递池"
    headers1 = [
        "梯度", "匹配分", "企业名称", "企业性质", "所属行业", "最匹配岗位赛道",
        "地域标签", "工作城市", "代表在招岗位/批次", "最近截止日", "剩余天数",
        "网申系统类型", "官方直投/网申入口", "推荐投递简历版本", "首次发现日期", "投递进度"
    ]
    ws1.append(headers1)

    rows_sa = conn.execute(
        """
        SELECT c.tier, c.best_score, c.company_name, c.org_nature, c.industry, c.best_track,
               c.region_tag, c.cities, c.sample_roles, c.nearest_deadline, c.min_days_left,
               c.official_portal, c.first_seen_date, COALESCE(a.status, '未投递')
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        WHERE c.tier IN ('S', 'A')
        ORDER BY
            CASE WHEN c.region_tag = '长三角优先' THEN 0 ELSE 1 END,
            c.best_score DESC,
            COALESCE(c.min_days_left, 999) ASC
        """
    ).fetchall()

    for r in rows_sa:
        ats_label, _ = classify_ats(r[11])
        meta = TRACK_TO_MUSE_META.get(r[5], DEFAULT_MUSE_META)
        resume_short = Path(meta["resume"]).name
        row_vals = [
            r[0], r[1], r[2], r[3], r[4], r[5],
            r[6], r[7], r[8], r[9], r[10],
            ats_label, r[11], resume_short, r[12], r[13]
        ]
        ws1.append(row_vals)
        row_idx = ws1.max_row
        fill = tier_fills.get(r[0])
        for col_idx in range(1, len(headers1) + 1):
            c = ws1.cell(row=row_idx, column=col_idx)
            c.font = body_font
            c.alignment = Alignment(vertical="center", wrap_text=(col_idx in (8, 9)))
            if fill and col_idx <= 3:
                c.fill = fill
        url_cell = ws1.cell(row=row_idx, column=13)
        if r[11] and str(r[11]).startswith("http"):
            url_cell.hyperlink = str(r[11])
            url_cell.font = link_font

    style_sheet(ws1, [7, 8, 24, 15, 20, 22, 12, 22, 42, 13, 10, 20, 36, 30, 13, 14])

    ws2 = wb.create_sheet("2_30天内截止抢投预警")
    headers2 = [
        "剩余天数", "截止日期", "梯度", "匹配分", "企业名称", "企业性质", "所属行业",
        "匹配赛道", "工作城市", "在招岗位/项目", "直投链接", "信息来源"
    ]
    ws2.append(headers2)
    rows_exp = conn.execute(
        """
        SELECT days_left, deadline,
               CASE WHEN match_score >= 78 THEN 'S' WHEN match_score >= 66 THEN 'A' WHEN match_score >= 50 THEN 'B' ELSE 'C' END,
               match_score, company_name, org_nature, industry, matched_track,
               cities, roles_text, apply_url, source_name
        FROM recruitments
        WHERE is_active = 1 AND days_left IS NOT NULL AND days_left >= 0 AND days_left <= 30
        ORDER BY days_left ASC, match_score DESC
        """
    ).fetchall()
    for r in rows_exp:
        ws2.append(list(r))
        row_idx = ws2.max_row
        for col_idx in range(1, len(headers2) + 1):
            c = ws2.cell(row=row_idx, column=col_idx)
            c.font = body_font
            if r[0] is not None and r[0] <= 7 and col_idx <= 2:
                c.fill = urgent_fill
        uc = ws2.cell(row=row_idx, column=11)
        if r[10] and str(r[10]).startswith("http"):
            uc.hyperlink = str(r[10])
            uc.font = link_font
    style_sheet(ws2, [10, 13, 7, 8, 24, 14, 18, 20, 20, 42, 34, 22])

    ws3 = wb.create_sheet("3_全量在招校招企业总库")
    ws3.append([
        "梯度", "匹配分", "企业名称", "企业性质", "所属行业", "最匹配岗位赛道",
        "地域标签", "工作城市", "代表在招岗位/批次", "最近截止日", "剩余天数",
        "官方直投/网申入口", "多源交叉核验来源", "首次发现日期", "投递进度"
    ])
    rows_all = conn.execute(
        """
        SELECT c.tier, c.best_score, c.company_name, c.org_nature, c.industry, c.best_track,
               c.region_tag, c.cities, c.sample_roles, c.nearest_deadline, c.min_days_left,
               c.official_portal, c.sources_csv, c.first_seen_date, COALESCE(a.status, '未投递')
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        ORDER BY c.best_score DESC, c.active_job_count DESC
        """
    ).fetchall()
    for r in rows_all:
        ws3.append(list(r))
        row_idx = ws3.max_row
        uc = ws3.cell(row=row_idx, column=12)
        if r[11] and str(r[11]).startswith("http"):
            uc.hyperlink = str(r[11])
            uc.font = link_font
    style_sheet(ws3, [7, 8, 24, 15, 20, 22, 12, 22, 42, 13, 10, 34, 26, 13, 16])

    ws4 = wb.create_sheet("4_微信公众号校招推文库")
    headers4 = ["发布/收录日期", "公众号/来源主体", "相关企业", "推文标题/校招批次", "微信推文直达链接"]
    ws4.append(headers4)
    rows_wx = conn.execute(
        """
        SELECT publish_date, mp_name, extracted_companies, title, url
        FROM wechat_articles
        ORDER BY publish_date DESC, fetched_at DESC
        LIMIT 2000
        """
    ).fetchall()
    for r in rows_wx:
        ws4.append(list(r))
        row_idx = ws4.max_row
        uc = ws4.cell(row=row_idx, column=5)
        if r[4] and str(r[4]).startswith("http"):
            uc.hyperlink = str(r[4])
            uc.font = link_font
    style_sheet(ws4, [14, 24, 22, 46, 42])

    ws5 = wb.create_sheet("5_数据源运行监控")
    ws5.append(["运行时间", "原始抓取条数", "独立在招企业数", "有效在招批次/岗位", "S+A级高匹配企业", "本次新增企业", "各源明细"])
    for r in conn.execute(
        "SELECT run_time, total_raw, active_companies, active_recruitments, high_match_companies, new_companies_today, source_stats_json FROM run_logs ORDER BY id DESC LIMIT 30"
    ):
        ws5.append(list(r))
    style_sheet(ws5, [20, 14, 16, 18, 16, 14, 80])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def export_muse_supply(conn: sqlite3.Connection) -> dict[str, int]:
    """生成专门喂给 Meta Muse Agent (3路云浏览器并行网申 + 无网申邮件发送) 的双轨 Excel 与指令单"""
    MUSE_EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    cols = {r[1] for r in conn.execute("PRAGMA table_info(companies)").fetchall()}
    has_email_col = "hr_email" in cols
    email_sel = "COALESCE(c.hr_email, '')" if has_email_col else "''"

    rows = conn.execute(
        f"""
        SELECT c.company_key, c.tier, c.best_score, c.company_name, c.org_nature, c.industry,
               c.best_track, c.region_tag, c.cities, c.sample_roles, c.nearest_deadline,
               c.min_days_left, c.official_portal, COALESCE(a.status, '未投递'), {email_sel}
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        WHERE c.tier IN ('S', 'A') AND COALESCE(a.status, '未投递') = '未投递'
        """
    ).fetchall()

    direct_web_queue = []
    email_and_clue_queue = []

    for r in rows:
        portal = r[12] or ""
        hr_email = (r[14] or "").strip()
        ats_type, ats_ease = classify_ats(portal)
        meta = TRACK_TO_MUSE_META.get(r[6], DEFAULT_MUSE_META)
        resume_name = Path(meta["resume"]).name
        first_role = meta["role_keywords"].split("/")[0].strip()
        email_subject = f"应聘{first_role}-耿百川-上海第二工业大学-机械电子2027届硕士-19916922335"

        item = {
            "company_key": r[0],
            "tier": r[1],
            "match_score": r[2],
            "company_name": r[3],
            "org_nature": r[4],
            "industry": r[5],
            "target_track": r[6],
            "region_tag": r[7],
            "cities": r[8],
            "open_roles_preview": r[9],
            "deadline": r[10] or "招满为止",
            "days_left": r[11],
            "ats_platform": ats_type,
            "ats_ease_score": ats_ease,
            "direct_apply_url": portal,
            "hr_email": hr_email,
            "email_subject": email_subject,
            "search_role_keywords": meta["role_keywords"],
            "recommended_resume_path": meta["resume"],
            "recommended_resume_name": resume_name,
            "status": r[13],
        }
        if ats_ease >= 75 and not portal.startswith("mailto:"):
            direct_web_queue.append(item)
        else:
            email_and_clue_queue.append(item)
        # 若既有网申官网，同时又有实证 HR 邮箱，也额外备份进邮件池方便双保险或补发
        if hr_email and ats_ease >= 75 and not portal.startswith("mailto:"):
            em_copy = dict(item)
            em_copy["ats_platform"] = "实证HR校招邮箱(网申双保险/直发)"
            email_and_clue_queue.append(em_copy)

    def sort_web(x: dict) -> tuple:
        urgent = 0 if (x["days_left"] is not None and 0 <= x["days_left"] <= 14) else 1
        yrd = 0 if x["region_tag"] == "长三角优先" else 1
        return (urgent, yrd, -(x["match_score"] + x["ats_ease_score"] * 0.15))

    def sort_email(x: dict) -> tuple:
        has_em = 0 if x["hr_email"] else 1
        yrd = 0 if x["region_tag"] == "长三角优先" else 1
        return (has_em, yrd, -x["match_score"])

    direct_web_queue.sort(key=sort_web)
    email_and_clue_queue.sort(key=sort_email)

    def write_muse_dual_workbook(out_xlsx: Path, web_slice: list[dict], email_slice: list[dict]) -> None:
        wb = Workbook()
        bf = Font(name="PingFang SC", size=10)
        lf = Font(name="PingFang SC", size=10, color="1D4ED8", underline="single")

        # Sheet 1: 3路云浏览器并行网申队列
        ws_w = wb.active
        ws_w.title = "1_三路云浏览器并行网申队列"
        ws_w.append([
            "并发批次号(3路一组)", "分配云浏览器", "梯度", "企业名称", "网申系统",
            "官方网申直达URL", "优先搜索岗位词", "上传简历文件名",
            "工作城市", "所属行业", "截止日期", "投递状态(Muse回写)", "实际投递岗位与回执备注"
        ])
        for idx, it in enumerate(web_slice):
            batch_no = idx // 3 + 1
            lane_no = idx % 3 + 1
            ws_w.append([
                f"第{batch_no:02d}批", f"云浏览器-{lane_no}", it["tier"], it["company_name"], it["ats_platform"],
                it["direct_apply_url"], it["search_role_keywords"], it["recommended_resume_name"],
                it["cities"], it["industry"], it["deadline"], "未投递", ""
            ])
            r_i = ws_w.max_row
            for c_i in range(1, 14):
                ws_w.cell(row=r_i, column=c_i).font = bf
            if it["direct_apply_url"].startswith("http"):
                uc = ws_w.cell(row=r_i, column=6)
                uc.hyperlink = it["direct_apply_url"]
                uc.font = lf
        style_sheet(ws_w, [16, 13, 7, 24, 22, 38, 34, 32, 20, 18, 13, 16, 28])

        # Sheet 2: 无独立网申 -> HR邮箱直发 / 进推文抓邮箱发送队列
        ws_e = wb.create_sheet("2_邮件发送与无网申推文队列")
        ws_e.append([
            "序号", "邮件执行模式", "梯度", "企业名称", "HR投递邮箱(空则进推文提取)",
            "参考推文/官网线索URL", "标准求职邮件主题", "附件简历文件名",
            "工作城市", "所属行业", "在招岗位参考", "投递状态(Muse回写)", "发送回执备注"
        ])
        for idx, it in enumerate(email_slice, start=1):
            mode = "📧 直接发邮件(已有实证邮箱)" if it["hr_email"] else "🔎 云浏览器开推文提邮箱/网申"
            ref_url = "" if it["direct_apply_url"].startswith("mailto:") else it["direct_apply_url"]
            ws_e.append([
                idx, mode, it["tier"], it["company_name"], it["hr_email"],
                ref_url, it["email_subject"], it["recommended_resume_name"],
                it["cities"], it["industry"], it["open_roles_preview"], "未投递", ""
            ])
            r_i = ws_e.max_row
            for c_i in range(1, 14):
                ws_e.cell(row=r_i, column=c_i).font = bf
            if ref_url.startswith("http"):
                uc = ws_e.cell(row=r_i, column=6)
                uc.hyperlink = ref_url
                uc.font = lf
        style_sheet(ws_e, [7, 24, 7, 24, 28, 36, 44, 32, 18, 18, 32, 16, 26])

        wb.save(out_xlsx)

    # 输出 A：单次实战轻量投递包（60家网申 = 20轮×3路并行 + 30家邮件投递，拖进 Muse 零卡顿！）
    write_muse_dual_workbook(
        MUSE_EXPORT_DIR / "1_Muse单次实战投递包_网申60家+邮件30家.xlsx",
        direct_web_queue[:60],
        email_and_clue_queue[:30],
    )

    # 输出 B：全量双轨储备总表
    write_muse_dual_workbook(
        MUSE_EXPORT_DIR / "2_Muse全量双轨储备总库_网申+邮件.xlsx",
        direct_web_queue,
        email_and_clue_queue[:1500],
    )

    # 输出 C：CSV + JSON (兼容脚本/表格直读)
    csv_path = MUSE_EXPORT_DIR / "3_Muse高匹配官网直投企业总池_长三角优先.csv"
    csv_fields = [
        "priority_rank", "tier", "match_score", "company_name", "ats_platform",
        "direct_apply_url", "hr_email", "search_role_keywords", "recommended_resume_name",
        "cities", "industry", "org_nature", "deadline", "status"
    ]
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=csv_fields)
        writer.writeheader()
        for idx, it in enumerate(direct_web_queue, start=1):
            row_out = {k: it.get(k, "") for k in csv_fields}
            row_out["priority_rank"] = idx
            writer.writerow(row_out)

    # 输出 D：专门契合「Muse 3路内置云浏览器并行网申 + 无网申自动发邮件 + Excel回写」的现成指令单
    verified_email_cnt = sum(1 for x in email_and_clue_queue if x["hr_email"])
    md_lines = [
        "# 🤖 发给 Muse 的「3路云浏览器并行网申 + 邮件发送」标准作业指令",
        "",
        f"> **最新待投储备**：官网可直投高匹配企业 **{len(direct_web_queue)} 家** ｜ 邮件发送/推文寻邮队列 **{len(email_and_clue_queue)} 家**（其中已配好实证 HR 邮箱 **{verified_email_cnt} 家**）。",
        "",
        "## 使用步骤（3 步闭环，永不重投）",
        "1. 把本文件夹里的 **`1_Muse单次实战投递包_网申60家+邮件30家.xlsx`**（连同你的单页 PDF 简历，若 Muse 里已有简历则无需重传）发给 Muse；",
        "2. 复制下方代码块里的指令发给 Muse；",
        "3. Muse 投完这一批把更新好状态的 Excel 发回给你后，你只需把回传的 Excel 放进 **`Muse对账导入箱/`** 文件夹，双击 **`对账-导入Muse表格并生成下一批投递包.command`**，系统就会自动锁死已投企业并为你切出下一批全新的 90 家！",
        "",
        "```text",
        "我已上传《1_Muse单次实战投递包_网申60家+邮件30家.xlsx》。请你作为我的求职投递执行 Agent（候选人：耿百川，2027届硕士，上海第二工业大学，机械/电子信息方向，优先长三角城市），按以下双轨规则执行并实时更新 Excel 中的「投递状态(Muse回写)」和「实际投递岗位与回执备注」列：",
        "",
        "【轨一：Sheet 1（1_三路云浏览器并行网申队列）】",
        "1. 请启用你的内置云浏览器按表中的「并发批次号（第01批～第20批，每批3家）」开启 3 个并行浏览器同步推进网申。",
        "2. 打开每行的「官方网申直达URL」，在站内优先检索「优先搜索岗位词」且工作城市优先选上海/苏州/杭州/无锡/南京/常州/宁波等长三角城市。",
        "3. 上传该行指定的「上传简历文件名」对应的 PDF 简历完成网申填表（若遇必须本人处理的短信/图形验证码请提醒我介入）。",
        "4. 每完成一家，立即将表内状态更新为「已投递」（无匹配在招岗标「无匹配岗」，需验证码挂起标「待验证码」），并写明实际投递的岗位名。",
        "",
        "【轨二：Sheet 2（2_邮件发送与无网申推文队列）】",
        "1. 若「HR投递邮箱」列已有邮箱地址：请直接向该邮箱发送求职邮件，邮件主题严格使用该行的「标准求职邮件主题」，正文简明突出我 2027 届机械电子硕士在机器视觉/FAE系统集成/电气自动化方向的工程实践优势，并附上该行指定的「附件简历文件名」，发送后将状态标为「已发邮件」。",
        "2. 若「HR投递邮箱」列为空：请用云浏览器打开「参考推文/官网线索URL」阅读招聘推文正文——若正文内有网申链接则直接网申，若正文提供的是投递邮箱则按上述规范直接发求职邮件，并在备注写明提取到的邮箱或入口。",
        "",
        "全部或分阶段执行完毕后，请把回写好状态的最新 Excel 文件导出发给我对账归档。",
        "```",
        "",
    ]
    (MUSE_EXPORT_DIR / "0_发给Muse的三路并行网申+发邮件指令.md").write_text("\n".join(md_lines), encoding="utf-8")

    return {"direct_web_count": len(direct_web_queue), "wechat_clue_count": len(email_and_clue_queue)}


# 注意：使用 raw 字符串 r"""...""" 防止 Python 转义破坏 JS 字符串与正则字面量！
DASHBOARD_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>2027届校招企业情报总库 · Muse自动投递供给工作台</title>
<style>
  :root {
    --bg: #f8fafc; --card: #ffffff; --text: #0f172a; --muted: #64748b;
    --border: #e2e8f0; --primary: #1d4ed8; --primary-soft: #eff6ff;
    --green: #15803d; --green-bg: #dcfce7; --amber: #b45309; --amber-bg: #fef3c7;
    --red: #b91c1c; --red-bg: #fee2e2; --purple: #6d28d9; --purple-bg: #f3e8ff;
  }
  * { box-sizing: border-box; }
  body { margin: 0; font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; background: var(--bg); color: var(--text); }
  .wrap { max-width: 1400px; margin: 0 auto; padding: 20px 18px 60px; }
  .hero { background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%); color: #fff; border-radius: 16px; padding: 22px 26px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px; box-shadow: 0 10px 25px rgba(15,23,42,0.12); }
  .hero h1 { margin: 0 0 6px; font-size: 22px; font-weight: 700; }
  .hero p { margin: 0; font-size: 13px; color: #cbd5e1; }
  .hero-actions { display: flex; gap: 8px; flex-wrap: wrap; }
  .btn-muse { background: #10b981; color: #fff; border: none; border-radius: 8px; padding: 8px 14px; font-size: 13px; font-weight: 700; cursor: pointer; box-shadow: 0 4px 12px rgba(16,185,129,0.35); }
  .btn-muse:hover { background: #059669; }
  .btn-ghost { background: rgba(255,255,255,0.14); color: #fff; border: 1px solid rgba(255,255,255,0.24); border-radius: 8px; padding: 7px 12px; font-size: 12px; cursor: pointer; text-decoration: none; }
  .btn-ghost:hover { background: rgba(255,255,255,0.24); }
  .stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr)); gap: 12px; margin: 16px 0; }
  .stat { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 14px 16px; }
  .stat .num { font-size: 25px; font-weight: 800; color: var(--primary); }
  .stat .lbl { font-size: 12px; color: var(--muted); margin-top: 3px; }
  .panel { background: var(--card); border: 1px solid var(--border); border-radius: 14px; padding: 16px; margin-bottom: 16px; }
  .tabs { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 12px; }
  .tab { border: 1px solid var(--border); background: #fff; color: var(--text); border-radius: 999px; padding: 6px 14px; font-size: 13px; cursor: pointer; font-weight: 500; }
  .tab.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .filters { display: grid; grid-template-columns: 2fr repeat(5, 1fr); gap: 10px; }
  @media (max-width: 1024px) { .filters { grid-template-columns: 1fr 1fr; } }
  input, select { width: 100%; padding: 8px 11px; border: 1px solid var(--border); border-radius: 8px; font-size: 13px; background: #fff; }
  .table-wrap { overflow-x: auto; background: var(--card); border: 1px solid var(--border); border-radius: 14px; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th { background: #f1f5f9; text-align: left; padding: 11px 12px; font-weight: 600; color: #334155; border-bottom: 1px solid var(--border); white-space: nowrap; }
  td { padding: 11px 12px; border-bottom: 1px solid #f1f5f9; vertical-align: top; }
  tr:hover td { background: #f8fafc; }
  .badge { display: inline-block; padding: 2px 7px; border-radius: 6px; font-size: 11px; font-weight: 600; margin-right: 4px; margin-bottom: 3px; white-space: nowrap; }
  .b-S { background: var(--green-bg); color: var(--green); }
  .b-A { background: var(--primary-soft); color: var(--primary); }
  .b-B { background: #f1f5f9; color: #475569; }
  .b-C { background: #f8fafc; color: #94a3b8; }
  .b-yr { background: #ecfeff; color: #0e7490; }
  .b-ats { background: var(--purple-bg); color: var(--purple); }
  .b-urg { background: var(--red-bg); color: var(--red); }
  .b-new { background: var(--amber-bg); color: var(--amber); }
  .comp-name { font-weight: 700; font-size: 14px; color: #0f172a; margin-bottom: 4px; }
  .roles { color: #334155; max-width: 330px; line-height: 1.45; }
  .sub { font-size: 11px; color: var(--muted); margin-top: 3px; }
  .apply-btn { display: inline-block; background: var(--primary); color: #fff; text-decoration: none; padding: 5px 11px; border-radius: 7px; font-size: 12px; font-weight: 600; white-space: nowrap; }
  .apply-btn:hover { background: #1e40af; }
  .pager { display: flex; justify-content: space-between; align-items: center; padding: 12px 16px; font-size: 13px; color: var(--muted); }
  .status-sel { padding: 4px 6px; font-size: 12px; border-radius: 6px; width: auto; }
  .src-bar { font-size: 12px; color: var(--muted); display: flex; flex-wrap: wrap; gap: 10px; margin-top: 8px; }
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div>
      <h1>📡 2027届校招企业情报总库 · Muse自动投递供给池</h1>
      <p id="metaLine">正在加载数据库快照...</p>
    </div>
    <div class="hero-actions">
      <button class="btn-muse" onclick="copyMuseBatch(20)">🤖 一键复制当前前20家给 Muse 投递</button>
      <button class="btn-ghost" onclick="downloadMuseCsv()">📥 导出当前筛选为 Muse 投递表(CSV)</button>
      <button class="btn-ghost" onclick="exportProgress()">💾 备份我的投递状态</button>
      <label class="btn-ghost">📂 恢复状态<input type="file" accept=".json,.csv" style="display:none" onchange="importProgress(event)"/></label>
    </div>
  </div>

  <div class="stats" id="statsGrid"></div>

  <div class="panel">
    <div class="tabs" id="viewTabs">
      <button class="tab active" data-tab="muse">🤖 Muse官网可直投优先池</button>
      <button class="tab" data-tab="sa">🔥 S+A级工科高匹配</button>
      <button class="tab" data-tab="yrd">📍 长三角在招企业</button>
      <button class="tab" data-tab="urgent">⏰ 21天内截止预警</button>
      <button class="tab" data-tab="all">🏢 全量在招企业总库</button>
      <button class="tab" data-tab="wx">📱 微信公众号校招流</button>
      <button class="tab" data-tab="applied">✅ 已交由Muse/已投递台账</button>
    </div>
    <div class="filters" id="filterBar">
      <input type="text" id="qInput" placeholder="🔍 搜企业名称 / 岗位(视觉、FAE、自动化、半导体、采购) / 城市 / 网申系统..." oninput="resetAndRender()" />
      <select id="atsSel" onchange="resetAndRender()"><option value="">全部网申系统(ATS)</option></select>
      <select id="trackSel" onchange="resetAndRender()"><option value="">全部岗位赛道</option></select>
      <select id="indSel" onchange="resetAndRender()"><option value="">全部行业领域</option></select>
      <select id="natSel" onchange="resetAndRender()"><option value="">全部企业性质</option></select>
      <select id="statusFilter" onchange="resetAndRender()">
        <option value="">全部投递状态</option>
        <option value="未投递">仅看未投递</option>
        <option value="已交Muse投递">🤖 已交Muse投递</option>
        <option value="已投递">✅ 已投递完成</option>
        <option value="笔试/面试中">🎯 笔试/面试中</option>
        <option value="已拿Offer">🏆 已拿Offer</option>
      </select>
    </div>
    <div class="src-bar" id="srcBar"></div>
  </div>

  <div class="table-wrap">
    <table id="mainTable">
      <thead id="tHead"></thead>
      <tbody id="tBody"></tbody>
    </table>
    <div class="pager">
      <span id="pageInfo"></span>
      <div style="display:flex;gap:8px;">
        <button class="tab" onclick="changePage(-1)">上一页</button>
        <button class="tab" onclick="changePage(1)">下一页</button>
      </div>
    </div>
  </div>
</div>

<script src="jobs_data.js"></script>
<script>
const STORAGE_KEY = "campus_2027_app_status_v1";
let appMap = {};
try { appMap = JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}"); } catch(e) {}

const D = window.CAMPUS_DB_SNAPSHOT || { meta: {}, companies: [], wechat: [] };
let currentTab = "muse";
let page = 1;
const PAGE_SIZE = 50;
let lastFilteredList = [];

function getStatus(ckey) { return appMap[ckey] || "未投递"; }
function setStatus(ckey, val) {
  if (val === "未投递") delete appMap[ckey]; else appMap[ckey] = val;
  localStorage.setItem(STORAGE_KEY, JSON.stringify(appMap));
  renderStats();
}

function initFilters() {
  const atsList = [...new Set(D.companies.map(c => c.ats).filter(Boolean))];
  const tracks = [...new Set(D.companies.map(c => c.track).filter(Boolean))];
  const inds = [...new Set(D.companies.map(c => c.ind).filter(Boolean))];
  const nats = [...new Set(D.companies.map(c => c.nat).filter(Boolean))];
  const fill = (id, arr) => {
    const el = document.getElementById(id);
    arr.sort().forEach(v => { const o = document.createElement("option"); o.value = v; o.textContent = v; el.appendChild(o); });
  };
  fill("atsSel", atsList); fill("trackSel", tracks); fill("indSel", inds); fill("natSel", nats);

  document.querySelectorAll("#viewTabs .tab").forEach(btn => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#viewTabs .tab").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      currentTab = btn.dataset.tab;
      page = 1;
      render();
    });
  });

  document.getElementById("metaLine").textContent =
    `最近自动更新：${D.meta.updated_at || "-"}（北京时间）｜ 共收录 ${D.meta.total_companies || 0} 家在招企业（其中 Muse 官网可直投高匹配池 ${D.meta.muse_direct_count || 0} 家）`;

  const sb = document.getElementById("srcBar");
  (D.meta.sources || []).forEach(s => {
    const sp = document.createElement("span");
    sp.textContent = `• ${s.source}: ${s.fetched}条`;
    sb.appendChild(sp);
  });
}

function renderStats() {
  const appliedCnt = Object.values(appMap).filter(v => v !== "未投递" && v !== "忽略").length;
  const cards = [
    { num: D.meta.muse_direct_count || 0, lbl: "🤖 Muse可直投高匹配企业" },
    { num: D.meta.total_companies || 0, lbl: "🏢 在招校招企业总数" },
    { num: D.meta.sa_companies || 0, lbl: "🔥 S+A级工科对口企业" },
    { num: D.meta.yrd_companies || 0, lbl: "📍 长三角设岗企业" },
    { num: D.meta.urgent_companies || 0, lbl: "⏰ 21天内截止企业" },
    { num: appliedCnt, lbl: "✅ 已交Muse / 已投递数" }
  ];
  document.getElementById("statsGrid").innerHTML = cards.map(c =>
    `<div class="stat"><div class="num">${c.num}</div><div class="lbl">${c.lbl}</div></div>`
  ).join("");
}

function resetAndRender() { page = 1; render(); }
function changePage(delta) { page = Math.max(1, page + delta); render(); }

function esc(s) {
  return String(s || "").replace(/[&<>"']/g, m => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" }[m]));
}

function getFilteredCompanies() {
  const q = document.getElementById("qInput").value.trim().toLowerCase();
  const ats = document.getElementById("atsSel").value;
  const trk = document.getElementById("trackSel").value;
  const ind = document.getElementById("indSel").value;
  const nat = document.getElementById("natSel").value;
  const stF = document.getElementById("statusFilter").value;

  let list = D.companies.filter(c => {
    const st = getStatus(c.k);
    if (currentTab === "muse" && (!c.direct || (c.tier !== "S" && c.tier !== "A") || st !== "未投递")) return false;
    if (currentTab === "sa" && c.tier !== "S" && c.tier !== "A") return false;
    if (currentTab === "yrd" && c.reg !== "长三角优先") return false;
    if (currentTab === "urgent" && (c.days === null || c.days < 0 || c.days > 21)) return false;
    if (currentTab === "applied" && st === "未投递") return false;
    if (currentTab !== "applied" && st === "忽略") return false;
    if (ats && c.ats !== ats) return false;
    if (trk && c.track !== trk) return false;
    if (ind && c.ind !== ind) return false;
    if (nat && c.nat !== nat) return false;
    if (stF && st !== stF) return false;
    if (q && !`${c.name} ${c.ind} ${c.nat} ${c.cities} ${c.roles} ${c.src} ${c.track} ${c.ats}`.toLowerCase().includes(q)) return false;
    return true;
  });

  if (currentTab === "urgent") {
    list.sort((a, b) => (a.days ?? 999) - (b.days ?? 999) || b.score - a.score);
  }
  return list;
}

function render() {
  const q = document.getElementById("qInput").value.trim().toLowerCase();
  const thead = document.getElementById("tHead");
  const tbody = document.getElementById("tBody");

  if (currentTab === "wx") {
    thead.innerHTML = `<tr><th>发布日期</th><th>公众号 / 来源</th><th>关联企业</th><th>校招推文标题</th><th>直达阅读</th></tr>`;
    let list = D.wechat || [];
    if (q) list = list.filter(w => `${w.mp} ${w.comp} ${w.title}`.toLowerCase().includes(q));
    const total = list.length;
    const maxP = Math.max(1, Math.ceil(total / PAGE_SIZE));
    if (page > maxP) page = maxP;
    const slice = list.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);
    tbody.innerHTML = slice.map(w => `
      <tr>
        <td style="white-space:nowrap">${esc(w.date)}</td>
        <td><span class="badge b-A">${esc(w.mp)}</span></td>
        <td><b>${esc(w.comp)}</b></td>
        <td>${esc(w.title)}</td>
        <td><a class="apply-btn" href="${esc(w.url)}" target="_blank" rel="noopener">阅读推文 →</a></td>
      </tr>
    `).join("");
    document.getElementById("pageInfo").textContent = `共 ${total} 篇校招公众号推文 ｜ 第 ${page} / ${maxP} 页`;
    return;
  }

  thead.innerHTML = `<tr>
    <th>匹配度</th><th>企业与网申系统</th><th>工作城市</th><th>在招岗位 & Muse推荐简历</th>
    <th>截止预警</th><th>官网网申</th><th>投递状态</th>
  </tr>`;

  const list = getFilteredCompanies();
  lastFilteredList = list;
  const total = list.length;
  const maxP = Math.max(1, Math.ceil(total / PAGE_SIZE));
  if (page > maxP) page = maxP;
  const slice = list.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  const opts = ["未投递", "已交Muse投递", "已投递", "笔试/面试中", "已拿Offer", "忽略"];
  tbody.innerHTML = slice.map(c => {
    const st = getStatus(c.k);
    const dlBadge = (c.days !== null && c.days <= 14)
      ? `<span class="badge b-urg">🔥 剩${c.days}天 (${esc(c.dl)})</span>`
      : (c.dl ? `<span>${esc(c.dl)}</span>` : `<span class="sub">招满为止</span>`);
    return `<tr>
      <td style="white-space:nowrap">
        <span class="badge b-${c.tier}">${c.tier}级 · ${c.score}分</span>
        ${c.isNew ? '<br/><span class="badge b-new">新入库</span>' : ''}
      </td>
      <td>
        <div class="comp-name">${esc(c.name)}</div>
        <span class="badge b-ats">${esc(c.ats)}</span>
        <span class="badge b-B">${esc(c.nat)}</span>
        <span class="badge b-A">${esc(c.ind)}</span>
      </td>
      <td style="max-width:165px">
        ${c.reg === '长三角优先' ? '<span class="badge b-yr">长三角</span><br/>' : ''}
        <span>${esc(c.cities)}</span>
      </td>
      <td>
        <div class="roles">${esc(c.roles)}</div>
        <div class="sub">📄 推荐简历: <b>${esc(c.res)}</b></div>
        <div class="sub">🎯 搜岗词: ${esc(c.kws)}</div>
      </td>
      <td style="white-space:nowrap">${dlBadge}</td>
      <td style="white-space:nowrap">
        <a class="apply-btn" href="${esc(c.url)}" target="_blank" rel="noopener">直达网申 →</a>
      </td>
      <td>
        <select class="status-sel" onchange="setStatus('${esc(c.k)}', this.value)">
          ${opts.map(o => `<option value="${o}" ${st===o?'selected':''}>${o}</option>`).join("")}
        </select>
      </td>
    </tr>`;
  }).join("");

  document.getElementById("pageInfo").textContent = `当前筛选共 ${total} 家企业 ｜ 第 ${page} / ${maxP} 页（每页 ${PAGE_SIZE} 家）`;
}

function copyMuseBatch(n) {
  const batch = (lastFilteredList || []).filter(c => getStatus(c.k) === "未投递").slice(0, n);
  if (!batch.length) { alert("当前筛选列表下没有未投递企业！"); return; }
  const lines = [
    `请帮我执行以下 ${batch.length} 家 2027 届校园招聘官网自动网申投递任务（候选人：耿百川，2027届硕士，机械/电子信息，优先选上海/苏州/杭州/无锡等长三角城市岗位）：`,
    `规则：依次打开每家企业的「网申直达链接」，检索对应的「优先搜岗词」，上传指定的本地 PDF 简历填写网申；若遇登录验证码或提交前最终确认请提醒我，并汇总每家投递结果。`,
    ``
  ];
  batch.forEach((c, i) => {
    lines.push(`${i+1}. 【${c.name}】(${c.ats} | ${c.ind} | 城市:${c.cities} | 截止:${c.dl || '招满为止'})`);
    lines.push(`   - 网申直达: ${c.url}`);
    lines.push(`   - 优先搜岗词: ${c.kws}`);
    lines.push(`   - 上传简历: /Users/ggsmac/Desktop/简历AI/${c.res}`);
  });
  navigator.clipboard.writeText(lines.join("\n")).then(() => {
    if (confirm(`✅ 已将前 ${batch.length} 家企业的 Muse 完整投递指令复制到剪贴板！\n直接去 Muse 粘贴即可开投。\n\n是否顺便把这 ${batch.length} 家标记为「🤖 已交Muse投递」（下次复制自动跳过它们）？`)) {
      batch.forEach(c => { appMap[c.k] = "已交Muse投递"; });
      localStorage.setItem(STORAGE_KEY, JSON.stringify(appMap));
      renderStats(); render();
    }
  });
}

function downloadMuseCsv() {
  const list = lastFilteredList || [];
  const rows = [["序号","梯度","匹配分","企业名称","网申系统","网申直达URL","优先搜岗词","推荐本地简历路径","工作城市","行业","截止日期","当前状态"]];
  list.forEach((c, i) => {
    rows.push([i+1, c.tier, c.score, c.name, c.ats, c.url, c.kws, `/Users/ggsmac/Desktop/简历AI/${c.res}`, c.cities, c.ind, c.dl || "招满为止", getStatus(c.k)]);
  });
  const csv = "\uFEFF" + rows.map(r => r.map(x => `"${String(x ?? "").replace(/"/g, '""')}"`).join(",")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `Muse待投递企业清单_${list.length}家_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
}

function exportProgress() {
  const rows = [["企业Key","企业名称","当前状态","官网链接"]];
  D.companies.forEach(c => {
    const st = getStatus(c.k);
    if (st !== "未投递") rows.push([c.k, c.name, st, c.url]);
  });
  const csv = "\uFEFF" + rows.map(r => r.map(x => `"${String(x ?? "").replace(/"/g, '""')}"`).join(",")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `我的2027校招投递状态备份_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
}

function importProgress(ev) {
  const f = ev.target.files[0];
  if (!f) return;
  const reader = new FileReader();
  reader.onload = () => {
    const txt = reader.result || "";
    txt.split(/\r?\n/).slice(1).forEach(line => {
      const cols = line.split(",").map(s => s.replace(/^"|"$/g, ""));
      if (cols[0] && cols[2]) appMap[cols[0]] = cols[2];
    });
    localStorage.setItem(STORAGE_KEY, JSON.stringify(appMap));
    renderStats(); render();
    alert("投递状态已恢复！");
  };
  reader.readAsText(f);
}

initFilters();
renderStats();
render();
</script>
</body>
</html>
"""


def export_web_dashboard(conn: sqlite3.Connection, muse_stats: dict[str, int]) -> None:
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    log_row = conn.execute(
        "SELECT run_time, active_companies, active_recruitments, high_match_companies, new_companies_today, source_stats_json FROM run_logs ORDER BY id DESC LIMIT 1"
    ).fetchone()

    companies_rows = conn.execute(
        """
        SELECT company_key, company_name, org_nature, industry, cities, region_tag,
               official_portal, best_track, best_score, tier, active_job_count,
               nearest_deadline, min_days_left, sources_csv, sample_roles, is_new_today
        FROM companies
        ORDER BY
            CASE WHEN tier IN ('S','A') AND region_tag = '长三角优先' THEN 0
                 WHEN tier IN ('S','A') THEN 1
                 ELSE 2 END,
            best_score DESC,
            COALESCE(min_days_left, 999) ASC
        """
    ).fetchall()

    yrd_cnt = sum(1 for r in companies_rows if r[5] == "长三角优先")
    urg_cnt = sum(1 for r in companies_rows if r[12] is not None and 0 <= r[12] <= 21)

    wx_rows = conn.execute(
        """
        SELECT publish_date, mp_name, extracted_companies, title, url
        FROM wechat_articles
        ORDER BY publish_date DESC, fetched_at DESC
        LIMIT 800
        """
    ).fetchall()

    comp_list = []
    for r in companies_rows:
        ats_label, ats_ease = classify_ats(r[6])
        meta = TRACK_TO_MUSE_META.get(r[7], DEFAULT_MUSE_META)
        comp_list.append({
            "k": r[0],
            "name": r[1],
            "nat": r[2],
            "ind": r[3],
            "cities": r[4],
            "reg": r[5],
            "url": r[6],
            "track": r[7],
            "score": r[8],
            "tier": r[9],
            "cnt": r[10],
            "dl": r[11],
            "days": r[12],
            "src": r[13],
            "roles": r[14],
            "isNew": bool(r[15]),
            "ats": ats_label,
            "direct": ats_ease >= 75,
            "res": Path(meta["resume"]).name,
            "kws": meta["role_keywords"],
        })

    payload = {
        "meta": {
            "updated_at": log_row[0] if log_row else dt.datetime.now(BEIJING_TZ).strftime("%Y-%m-%d %H:%M:%S"),
            "total_companies": len(companies_rows),
            "total_recruitments": log_row[2] if log_row else 0,
            "sa_companies": log_row[3] if log_row else 0,
            "new_companies": log_row[4] if log_row else 0,
            "yrd_companies": yrd_cnt,
            "urgent_companies": urg_cnt,
            "wechat_count": len(wx_rows),
            "muse_direct_count": muse_stats.get("direct_web_count", 0),
            "sources": json.loads(log_row[5]) if (log_row and log_row[5]) else [],
        },
        "companies": comp_list,
        "wechat": [
            {"date": r[0], "mp": r[1], "comp": r[2], "title": r[3], "url": r[4]}
            for r in wx_rows
        ],
    }

    js_content = "window.CAMPUS_DB_SNAPSHOT = " + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";\n"
    (DOCS_DIR / "jobs_data.js").write_text(js_content, encoding="utf-8")
    html_file = DOCS_DIR / "index.html"
    html_file.write_text(DASHBOARD_HTML, encoding="utf-8")

    # 自检内嵌 JS 语法，彻底杜绝前端白屏
    m = re.findall(r"<script>([\s\S]*?)</script>", DASHBOARD_HTML)
    if m:
        with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as tf:
            tf.write(m[-1])
            tmp_js = Path(tf.name)
        try:
            chk = subprocess.run(["node", "--check", str(tmp_js)], capture_output=True, text=True)
            if chk.returncode != 0:
                raise RuntimeError(f"Dashboard JS syntax check failed: {chk.stderr}")
        except FileNotFoundError:
            pass
        finally:
            tmp_js.unlink(missing_ok=True)


def main() -> int:
    if not DB_PATH.exists():
        print("❌ 数据库不存在，请先运行 collect.py")
        return 1
    conn = sqlite3.connect(DB_PATH)
    excel_out = EXPORTS_DIR / EXCEL_NAME
    export_excel(conn, excel_out)
    muse_stats = export_muse_supply(conn)
    export_web_dashboard(conn, muse_stats)
    conn.close()

    outer_dir = ROOT.parent
    if outer_dir.name == "校招企业数据库系统":
        shutil.copy2(excel_out, outer_dir / EXCEL_NAME)
        outer_muse = outer_dir / "Muse自动投递供给池"
        if outer_muse.exists():
            shutil.rmtree(outer_muse)
        shutil.copytree(MUSE_EXPORT_DIR, outer_muse)

    print(f"📊 已导出 Excel 总库: {excel_out}")
    print(f"🤖 已导出 Muse 自动投递供给池 ({muse_stats['direct_web_count']} 家官网可直投高匹配企业): {MUSE_EXPORT_DIR}")
    print(f"🌐 已生成并校验交互式网页看板: {DOCS_DIR / 'index.html'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
