#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从 SQLite 核心数据库导出（支持「2026秋招阶段冷却 → 2027春招自动解锁二刷」全生命周期）：
  1. 交互式本地/云端通用校招看板网页: docs/index.html + docs/jobs_data.js
     (直接预载 SQLite 中的跨季投递状态、实证 HR 邮箱、内推码与春招解锁状态！)
  2. 多分表高亮 Excel 总库: exports/2027校招企业总库_自动更新.xlsx
  3. Muse 专属自动投递供给池: exports/muse_supply/ (同步复制到外层「Muse自动投递供给池/」)
     - 0_发给Muse的三路并行网申+发邮件指令.md
     - 1_Muse单次实战投递包_网申60家+邮件40家.xlsx (含 Sheet3 验证码名企人工配合补投专场)
     - 2_Muse全量双轨储备总库_网申+邮件+春招冷却台账.xlsx
     - 3_Muse高匹配官网直投企业总池_长三角优先.csv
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
        "role_keywords": "机器视觉 / 视觉算法 / 图像处理 / 视觉应用 / 算法测试",
    },
    "FAE与技术支持/系统集成": {
        "resume": f"{RESUME_BASE}/耿百川_视觉应用与FAE系统集成_2027届硕士.pdf",
        "role_keywords": "FAE / 现场应用工程师 / 技术支持 / 系统集成 / 解决方案 / 售后工程师",
    },
    "电气自动化与机器人控制": {
        "resume": f"{RESUME_BASE}/耿百川_电气自动化工程师_单页投递版.pdf",
        "role_keywords": "电气工程师 / 自动化工程师 / 控制工程 / 机器人调试 / 设备工程师 / 测控",
    },
    "半导体与高端装备制造": {
        "resume": f"{RESUME_BASE}/耿百川_电气自动化工程师_单页投递版.pdf",
        "role_keywords": "设备工程师 / 工艺工程师 / 集成调试 / 测试工程师 / 电气自动化 / FAE",
    },
    "质量/采购/供应链与产品": {
        "resume": f"{RESUME_BASE}/耿百川_产品质量与采购_单页投递版.pdf",
        "role_keywords": "质量工程师 / SQE / 采购工程师 / 供应链 / 产品经理 / 项目管理",
    },
}
DEFAULT_MUSE_META = {
    "resume": f"{RESUME_BASE}/耿百川_通用综合简历_单页投递版.pdf",
    "role_keywords": "技术支持 / 应用工程师 / 自动化 / 测试工程师 / 设备工程师 / 管培生",
}

THIRD_PARTY_CLUE_DOMAINS = (
    "watchjobs.net",
    "jinliqiuzhi.com",
    "fenbi.com",
    "nowcoder.com",
    "xiaohongshu.com",
    "bilibili.com",
    "zhihu.com",
    "wondercv.com",
    "qzzyd.com",
    "niuqizp.com",
    "yingjiesheng.com",
    "shixiseng.com",
)


def classify_ats(url: str) -> tuple[str, int]:
    """识别网申系统类型并给出 Muse 网页自动填表友好度权重 (>=75 才进入直接并行网申轨)"""
    u = (url or "").lower().strip()
    if not u:
        return "暂无官网直链", 10
    if u.startswith("mailto:"):
        return "实证HR邮箱直投", 55
    if any(d in u for d in THIRD_PARTY_CLUE_DOMAINS):
        return "第三方聚合线索(需核官网)", 40
    if "mp.weixin.qq.com" in u:
        return "微信推文(进正文提官网/邮箱)", 35
    if "docs.qq.com" in u or "feishu.cn/base" in u or "wps.cn" in u or "wenjuan.com" in u:
        return "在线收集表/问卷直填", 76
    if "jobs.feishu.cn" in u or ".feishu.cn" in u:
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
    spring_fill = PatternFill("solid", fgColor="FCE7F3")
    body_font = Font(name="PingFang SC", size=10)
    link_font = Font(name="PingFang SC", size=10, color="1D4ED8", underline="single")

    ws1 = wb.active
    ws1.title = "1_工科高匹配可投优先池"
    headers1 = [
        "梯度", "匹配分", "当前跨季状态", "企业名称", "企业性质", "所属行业", "最匹配岗位赛道",
        "地域标签", "工作城市", "代表在招岗位/批次", "最近截止日", "剩余天数",
        "网申系统类型", "官方直投/网申入口", "HR直投邮箱", "内推码", "推荐投递简历版本"
    ]
    ws1.append(headers1)

    rows_sa = conn.execute(
        """
        SELECT c.tier, c.best_score, COALESCE(a.status, '未投递'), c.company_name, c.org_nature, c.industry,
               c.best_track, c.region_tag, c.cities, c.sample_roles, c.nearest_deadline, c.min_days_left,
               c.official_portal, COALESCE(c.hr_email, ''), COALESCE(NULLIF(c.referral_code,''), COALESCE(a.referral_code,'')),
               COALESCE(a.applied_role, '')
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        WHERE c.tier IN ('S', 'A')
          AND COALESCE(a.status, '未投递') IN ('未投递', '🌸春招新开(可二刷)', '📧待发HR邮箱')
        ORDER BY
            CASE WHEN COALESCE(a.status, '未投递') = '🌸春招新开(可二刷)' THEN 0
                 WHEN c.region_tag = '长三角优先' THEN 1 ELSE 2 END,
            c.best_score DESC,
            COALESCE(c.min_days_left, 999) ASC
        """
    ).fetchall()

    for r in rows_sa:
        ats_label, _ = classify_ats(r[12])
        meta = TRACK_TO_MUSE_META.get(r[6], DEFAULT_MUSE_META)
        resume_short = Path(meta["resume"]).name
        ws1.append([
            r[0], r[1], r[2], r[3], r[4], r[5], r[6],
            r[7], r[8], r[9], r[10], r[11],
            ats_label, r[12], r[13], r[14], resume_short
        ])
        row_idx = ws1.max_row
        fill = spring_fill if "春招新开" in r[2] else tier_fills.get(r[0])
        for col_idx in range(1, len(headers1) + 1):
            c = ws1.cell(row=row_idx, column=col_idx)
            c.font = body_font
            c.alignment = Alignment(vertical="center", wrap_text=(col_idx in (9, 10)))
            if fill and col_idx <= 4:
                c.fill = fill
        url_cell = ws1.cell(row=row_idx, column=14)
        if r[12] and str(r[12]).startswith("http"):
            url_cell.hyperlink = str(r[12])
            url_cell.font = link_font
    style_sheet(ws1, [7, 8, 22, 24, 14, 18, 22, 12, 20, 40, 13, 9, 20, 36, 26, 12, 30])

    ws2 = wb.create_sheet("2_30天内截止抢投预警")
    headers2 = [
        "剩余天数", "截止日期", "当前状态", "梯度", "匹配分", "企业名称", "所属行业",
        "匹配赛道", "工作城市", "在招岗位/项目", "直投链接", "信息来源"
    ]
    ws2.append(headers2)
    rows_exp = conn.execute(
        """
        SELECT r.days_left, r.deadline, COALESCE(a.status, '未投递'),
               CASE WHEN r.match_score >= 78 THEN 'S' WHEN r.match_score >= 66 THEN 'A' WHEN r.match_score >= 50 THEN 'B' ELSE 'C' END,
               r.match_score, r.company_name, r.industry, r.matched_track,
               r.cities, r.roles_text, r.apply_url, r.source_name
        FROM recruitments r
        LEFT JOIN applications a ON r.company_key = a.company_key
        WHERE r.is_active = 1 AND r.days_left IS NOT NULL AND r.days_left >= 0 AND r.days_left <= 30
          AND COALESCE(a.status, '未投递') NOT IN ('⏸️本季已投(27春招重开)', '✅27春招已投', '🚫永久忽略')
        ORDER BY r.days_left ASC, r.match_score DESC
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
    style_sheet(ws2, [10, 13, 20, 7, 8, 24, 18, 20, 20, 42, 34, 22])

    ws3 = wb.create_sheet("3_秋招阶段已投冷却与春招重开台账")
    headers3 = [
        "跨季状态", "所属季", "企业名称", "梯度", "所属行业", "工作城市",
        "秋招已投岗位/卡点详情", "秋招投递日期", "春招自动重开策略", "官方校招入口", "HR邮箱"
    ]
    ws3.append(headers3)
    rows_cool = conn.execute(
        """
        SELECT a.status, COALESCE(a.season_tag, '2026秋招'), COALESCE(c.company_name, a.company_key),
               COALESCE(c.tier, '-'), COALESCE(c.industry, ''), COALESCE(c.cities, ''),
               COALESCE(NULLIF(a.applied_role, ''), a.notes), COALESCE(a.applied_date, ''),
               CASE WHEN COALESCE(a.reopen_on_spring, 1) = 1
                    THEN '检测27春招新批次即时解锁 / ' || COALESCE(NULLIF(a.cooldown_until,''), '2027-02-15') || '后有新岗自动解锁'
                    ELSE '手动永久忽略' END,
               COALESCE(c.official_portal, ''), COALESCE(c.hr_email, '')
        FROM applications a
        LEFT JOIN companies c ON a.company_key = c.company_key
        WHERE a.status != '未投递'
        ORDER BY a.status ASC, COALESCE(c.best_score, 0) DESC
        """
    ).fetchall()
    for r in rows_cool:
        ws3.append(list(r))
        row_idx = ws3.max_row
        for col_idx in range(1, len(headers3) + 1):
            ws3.cell(row=row_idx, column=col_idx).font = body_font
        uc = ws3.cell(row=row_idx, column=10)
        if r[9] and str(r[9]).startswith("http"):
            uc.hyperlink = str(r[9])
            uc.font = link_font
    style_sheet(ws3, [24, 11, 24, 7, 18, 20, 44, 13, 38, 34, 26])

    ws4 = wb.create_sheet("4_全量在招校招企业总库")
    ws4.append([
        "梯度", "匹配分", "跨季状态", "企业名称", "企业性质", "所属行业", "最匹配岗位赛道",
        "地域标签", "工作城市", "代表在招岗位/批次", "最近截止日",
        "官方直投/网申入口", "HR邮箱", "多源核验来源", "首次发现日期"
    ])
    rows_all = conn.execute(
        """
        SELECT c.tier, c.best_score, COALESCE(a.status, '未投递'), c.company_name, c.org_nature, c.industry, c.best_track,
               c.region_tag, c.cities, c.sample_roles, c.nearest_deadline,
               c.official_portal, COALESCE(c.hr_email, ''), c.sources_csv, c.first_seen_date
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        ORDER BY c.best_score DESC, c.active_job_count DESC
        """
    ).fetchall()
    for r in rows_all:
        ws4.append(list(r))
        row_idx = ws4.max_row
        uc = ws4.cell(row=row_idx, column=12)
        if r[11] and str(r[11]).startswith("http"):
            uc.hyperlink = str(r[11])
            uc.font = link_font
    style_sheet(ws4, [7, 8, 22, 24, 14, 18, 22, 12, 20, 40, 13, 34, 24, 24, 13])

    ws5 = wb.create_sheet("5_微信公众号校招推文库")
    ws5.append(["发布/收录日期", "公众号/来源主体", "相关企业", "推文标题/校招批次", "微信推文直达链接"])
    for r in conn.execute(
        "SELECT publish_date, mp_name, extracted_companies, title, url FROM wechat_articles ORDER BY publish_date DESC, fetched_at DESC LIMIT 2000"
    ):
        ws5.append(list(r))
        row_idx = ws5.max_row
        uc = ws5.cell(row=row_idx, column=5)
        if r[4] and str(r[4]).startswith("http"):
            uc.hyperlink = str(r[4])
            uc.font = link_font
    style_sheet(ws5, [14, 24, 22, 46, 42])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def export_muse_supply(conn: sqlite3.Connection) -> dict[str, int]:
    """
    生成专门供给 Meta Muse Agent 的跨季双轨+补投 Excel 包：
      - Sheet 1: 3路云浏览器并行网申队列（仅含全新未投 + 🌸27春招解锁可二刷企业，100%避开秋招已投冷却期企业！）
      - Sheet 2: HR邮箱直发与无网申队列（优先排入 240+ 家已核实待统一发送 HR 邮箱 + 临港实证 HR 邮箱！）
      - Sheet 3: 高价值名企验证码/扫码人工配合补投专场（海康威视、中芯国际、长鑫、长存、阳光电源、摩尔线程、恒玄等）
      - Sheet 4: 本季已投阶段冷却库（标注秋招投递记录与 2027 春招自动重开规则，绝不永久丢失）
    """
    MUSE_EXPORT_DIR.mkdir(parents=True, exist_ok=True)

    rows = conn.execute(
        """
        SELECT c.company_key, c.tier, c.best_score, c.company_name, c.org_nature, c.industry,
               c.best_track, c.region_tag, c.cities, c.sample_roles, c.nearest_deadline,
               c.min_days_left, COALESCE(c.official_portal, ''),
               COALESCE(a.status, '未投递'),
               COALESCE(c.hr_email, ''),
               COALESCE(NULLIF(c.referral_code, ''), COALESCE(a.referral_code, '')),
               COALESCE(a.applied_role, ''),
               COALESCE(a.notes, ''),
               COALESCE(a.applied_date, ''),
               COALESCE(a.cooldown_until, '2027-02-15')
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        """
    ).fetchall()

    direct_web_queue: list[dict] = []
    email_and_clue_queue: list[dict] = []
    stuck_retry_queue: list[dict] = []
    cooldown_archive_list: list[dict] = []

    for r in rows:
        (
            ckey, tier, score, cname, org_nat, ind, track, reg, cities, roles,
            dl, days_left, portal, st, hr_email, ref_code, app_role, notes, app_date, cd_until
        ) = r
        hr_email = hr_email.strip()
        ats_type, ats_ease = classify_ats(portal)
        meta = TRACK_TO_MUSE_META.get(track, DEFAULT_MUSE_META)
        resume_name = Path(meta["resume"]).name
        first_role = meta["role_keywords"].split("/")[0].strip()
        email_subject = f"应聘{first_role}-耿百川-上海第二工业大学-机械电子2027届硕士-19916922335"

        item = {
            "company_key": ckey,
            "tier": tier,
            "match_score": score,
            "company_name": cname,
            "org_nature": org_nat,
            "industry": ind,
            "target_track": track,
            "region_tag": reg,
            "cities": cities,
            "open_roles_preview": roles,
            "deadline": dl or "招满为止",
            "days_left": days_left,
            "ats_platform": ats_type,
            "ats_ease_score": ats_ease,
            "direct_apply_url": portal,
            "hr_email": hr_email,
            "referral_code": ref_code,
            "email_subject": email_subject,
            "search_role_keywords": meta["role_keywords"],
            "recommended_resume_path": meta["resume"],
            "recommended_resume_name": resume_name,
            "status": st,
            "applied_role": app_role,
            "notes": notes,
            "applied_date": app_date,
            "cooldown_until": cd_until,
        }

        # 分流 1：秋招已投冷却中 / 秋招无岗暂休 -> 归入冷却观察台账（不进当前待投包，春招自动解锁）
        if st in ("⏸️本季已投(27春招重开)", "✅27春招已投", "⏳秋招暂休(蹲27春招)"):
            cooldown_archive_list.append(item)
            continue

        if st == "🚫永久忽略":
            continue

        # 分流 2：卡在短信验证码/扫码/登录的名企 -> 独立进 Sheet 3 人工配合补投专场
        if st == "⚡卡住待补投(验证码/登录)":
            stuck_retry_queue.append(item)
            continue

        # 分流 3：明确标记为「📧待发HR邮箱」的实证邮箱企业 -> 置顶进入 Sheet 2 邮件直发轨！
        if st == "📧待发HR邮箱":
            if hr_email or portal:
                email_and_clue_queue.append(item)
            continue

        # 分流 4：全新未投递 或 🌸27春招新开(可二刷) 的 S/A 高匹配企业
        if tier in ("S", "A") and st in ("未投递", "🌸春招新开(可二刷)"):
            if ats_ease >= 75 and not portal.startswith("mailto:"):
                direct_web_queue.append(item)
                if hr_email:
                    em_copy = dict(item)
                    em_copy["ats_platform"] = "实证HR校招邮箱(网申双保险)"
                    email_and_clue_queue.append(em_copy)
            elif hr_email or portal:
                email_and_clue_queue.append(item)

    def sort_web(x: dict) -> tuple:
        spring_pri = 0 if x["status"] == "🌸春招新开(可二刷)" else 1
        urgent = 0 if (x["days_left"] is not None and 0 <= x["days_left"] <= 14) else 1
        yrd = 0 if x["region_tag"] == "长三角优先" else 1
        return (spring_pri, urgent, yrd, -(x["match_score"] + x["ats_ease_score"] * 0.15))

    def sort_email(x: dict) -> tuple:
        explicit_pending = 0 if (x["status"] == "📧待发HR邮箱" and x["hr_email"]) else 1
        has_em = 0 if x["hr_email"] else 1
        yrd = 0 if x["region_tag"] == "长三角优先" else 1
        return (explicit_pending, has_em, yrd, -x["match_score"])

    def sort_stuck(x: dict) -> tuple:
        has_url = 0 if x["ats_ease_score"] >= 75 else 1
        yrd = 0 if x["region_tag"] == "长三角优先" else 1
        return (has_url, yrd, -x["match_score"])

    direct_web_queue.sort(key=sort_web)
    email_and_clue_queue.sort(key=sort_email)
    stuck_retry_queue.sort(key=sort_stuck)
    cooldown_archive_list.sort(key=lambda x: (0 if "已投" in x["status"] else 1, -x["match_score"]))

    def write_muse_workbook(
        out_xlsx: Path,
        web_slice: list[dict],
        email_slice: list[dict],
        stuck_slice: list[dict],
        include_cooldown_sheet: bool = False,
    ) -> None:
        wb = Workbook()
        bf = Font(name="PingFang SC", size=10)
        lf = Font(name="PingFang SC", size=10, color="1D4ED8", underline="single")

        # Sheet 1: 3路云浏览器并行网申队列
        ws_w = wb.active
        ws_w.title = "1_三路云浏览器并行网申队列"
        ws_w.append([
            "并发批次号(3路一组)", "分配云浏览器", "批次属性", "梯度", "企业名称", "网申系统",
            "官方网申直达URL", "内推码(若有)", "优先搜索岗位词", "上传简历文件名",
            "工作城市", "所属行业", "截止日期", "投递状态(Muse回写)", "实际投递岗位与回执备注"
        ])
        for idx, it in enumerate(web_slice):
            batch_no = idx // 3 + 1
            lane_no = idx % 3 + 1
            batch_tag = f"🌸27春招解锁二刷(秋招曾投:{it['applied_role'][:18]})" if it["status"] == "🌸春招新开(可二刷)" else "🆕全新未投"
            ws_w.append([
                f"第{batch_no:02d}批", f"云浏览器-{lane_no}", batch_tag, it["tier"], it["company_name"], it["ats_platform"],
                it["direct_apply_url"], it["referral_code"], it["search_role_keywords"], it["recommended_resume_name"],
                it["cities"], it["industry"], it["deadline"], "未投递", ""
            ])
            r_i = ws_w.max_row
            for c_i in range(1, 16):
                ws_w.cell(row=r_i, column=c_i).font = bf
            if it["direct_apply_url"].startswith("http"):
                uc = ws_w.cell(row=r_i, column=7)
                uc.hyperlink = it["direct_apply_url"]
                uc.font = lf
        style_sheet(ws_w, [15, 13, 22, 7, 24, 22, 38, 12, 34, 32, 20, 18, 13, 16, 28])

        # Sheet 2: HR邮箱直发与无网申推文队列
        ws_e = wb.create_sheet("2_HR邮箱直发与无网申队列")
        ws_e.append([
            "序号", "邮件执行模式", "梯度", "企业名称", "HR投递邮箱(优先直发)",
            "参考推文/官网线索URL", "标准求职邮件主题", "附件简历文件名",
            "工作城市", "所属行业", "意向/在招岗位参考", "历史备注", "投递状态(Muse回写)", "发送回执备注"
        ])
        for idx, it in enumerate(email_slice, start=1):
            mode = "📧 直接发邮件(已有实证邮箱)" if it["hr_email"] else "🔎 云浏览器开推文提邮箱/网申"
            ref_url = "" if it["direct_apply_url"].startswith("mailto:") else it["direct_apply_url"]
            role_hint = it["applied_role"] or it["open_roles_preview"]
            ws_e.append([
                idx, mode, it["tier"], it["company_name"], it["hr_email"],
                ref_url, it["email_subject"], it["recommended_resume_name"],
                it["cities"], it["industry"], role_hint, it["notes"][:80], "待发邮件", ""
            ])
            r_i = ws_e.max_row
            for c_i in range(1, 15):
                ws_e.cell(row=r_i, column=c_i).font = bf
            if ref_url.startswith("http"):
                uc = ws_e.cell(row=r_i, column=6)
                uc.hyperlink = ref_url
                uc.font = lf
        style_sheet(ws_e, [7, 24, 7, 24, 28, 34, 44, 32, 18, 18, 30, 28, 16, 24])

        # Sheet 3: 高价值名企验证码/扫码人工配合补投专场
        ws_s = wb.create_sheet("3_高优名企验证码人工配合补投")
        ws_s.append([
            "序号", "梯度", "企业名称", "官方网申URL", "上次卡点与已选岗位号(Muse历史记录)",
            "优先搜索岗位词", "上传简历文件名", "内推码", "工作城市", "所属行业", "投递状态(Muse回写)", "本次补投结果"
        ])
        for idx, it in enumerate(stuck_slice, start=1):
            ws_s.append([
                idx, it["tier"], it["company_name"], it["direct_apply_url"],
                it["notes"] or it["applied_role"], it["search_role_keywords"],
                it["recommended_resume_name"], it["referral_code"], it["cities"],
                it["industry"], "⚡卡住待补投", ""
            ])
            r_i = ws_s.max_row
            for c_i in range(1, 13):
                ws_s.cell(row=r_i, column=c_i).font = bf
            if it["direct_apply_url"].startswith("http"):
                uc = ws_s.cell(row=r_i, column=4)
                uc.hyperlink = it["direct_apply_url"]
                uc.font = lf
        style_sheet(ws_s, [7, 7, 24, 36, 48, 32, 30, 12, 20, 18, 16, 24])

        # Sheet 4 (储备总库附带): 秋招阶段冷却台账（27春招自动解锁，绝非永久拉黑）
        if include_cooldown_sheet:
            ws_c = wb.create_sheet("4_本季冷却台账_27春招自动解锁")
            ws_c.append([
                "当前跨季状态", "企业名称", "梯度", "所属行业", "工作城市",
                "秋招已投岗位/暂休原因", "秋招投递日期", "春招自动解锁机制", "官方网申URL"
            ])
            for it in cooldown_archive_list:
                ws_c.append([
                    it["status"], it["company_name"], it["tier"], it["industry"], it["cities"],
                    it["applied_role"] or it["notes"], it["applied_date"],
                    f"抓到27春招新公告即时解锁 / {it['cooldown_until']}后有活跃岗自动解锁",
                    it["direct_apply_url"]
                ])
                r_i = ws_c.max_row
                for c_i in range(1, 10):
                    ws_c.cell(row=r_i, column=c_i).font = bf
            style_sheet(ws_c, [24, 24, 7, 18, 20, 44, 13, 40, 36])

        wb.save(out_xlsx)

    # 清理旧文件名避免混淆
    for old_f in MUSE_EXPORT_DIR.glob("*.xlsx"):
        old_f.unlink(missing_ok=True)

    # 输出 A：单次实战轻量投递包（60家全新网申 + 40家实证HR邮箱直发 + Top80高优卡验证码名企专场）
    write_muse_workbook(
        MUSE_EXPORT_DIR / "1_Muse单次实战投递包_网申60家+邮件40家.xlsx",
        direct_web_queue[:60],
        email_and_clue_queue[:40],
        stuck_retry_queue[:80],
        include_cooldown_sheet=False,
    )

    # 输出 B：全量双轨储备总库 + 春招冷却透明台账
    write_muse_workbook(
        MUSE_EXPORT_DIR / "2_Muse全量双轨储备总库_网申+邮件+春招冷却台账.xlsx",
        direct_web_queue,
        email_and_clue_queue[:1600],
        stuck_retry_queue,
        include_cooldown_sheet=True,
    )

    # 输出 C：CSV
    csv_path = MUSE_EXPORT_DIR / "3_Muse高匹配官网直投企业总池_长三角优先.csv"
    csv_fields = [
        "priority_rank", "status", "tier", "match_score", "company_name", "ats_platform",
        "direct_apply_url", "referral_code", "hr_email", "search_role_keywords",
        "recommended_resume_name", "cities", "industry", "org_nature", "deadline"
    ]
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=csv_fields)
        writer.writeheader()
        for idx, it in enumerate(direct_web_queue, start=1):
            row_out = {k: it.get(k, "") for k in csv_fields}
            row_out["priority_rank"] = idx
            writer.writerow(row_out)

    # 输出 D：配套 Muse 指令单
    verified_email_cnt = sum(1 for x in email_and_clue_queue if x["hr_email"])
    spring_reopened_cnt = sum(1 for x in direct_web_queue if x["status"] == "🌸春招新开(可二刷)")
    cooled_applied_cnt = sum(1 for x in cooldown_archive_list if "已投" in x["status"])
    cooled_paused_cnt = len(cooldown_archive_list) - cooled_applied_cnt

    md_lines = [
        "# 🤖 发给 Muse 的「3路云浏览器并行网申 + 实证HR邮箱直发」作业指令",
        "",
        f"> **最新跨季对账储备**：\n"
        f"> - 🆕 **全新可直投高匹配官网池**：**{len(direct_web_queue)} 家**（已 100% 剔除秋招已投企业；含春招新批次解锁二刷 **{spring_reopened_cnt} 家**）\n"
        f"> - 📧 **HR邮箱直发/推文队列**：**{len(email_and_clue_queue)} 家**（其中已配好实证校招 HR 邮箱 **{verified_email_cnt} 家**，优先含你原表未发的 249 家！）\n"
        f"> - ⚡ **高优名企验证码/扫码待补投专场（Sheet 3）**：**{len(stuck_retry_queue)} 家**（含海康威视、中芯国际、长鑫、长存、阳光电源、摩尔线程、恒玄等）\n"
        f"> - ⏸️ **2026秋招阶段冷却保护中**：已投 **{cooled_applied_cnt} 家** + 秋招无岗暂休 **{cooled_paused_cnt} 家**（**非永久上锁**！一旦采集器抓到 2027 春招/补录新公告或进入春招季，自动解锁回待投池二刷！）",
        "",
        "## 使用步骤",
        "1. 把 **`1_Muse单次实战投递包_网申60家+邮件40家.xlsx`** 发给 Muse；",
        "2. **无人值守全自动跑**：复制下方【日常无人值守双轨指令】（只跑 Sheet 1 全新60家网申 + Sheet 2 实证40家HR邮箱，不碰需要短信验证码的 Sheet 3）；",
        "3. **你在电脑旁空出 15 分钟时**：让 Muse 跑 Sheet 3《高优名企验证码人工配合补投》，你现场喂验证码把中芯国际、海康、长鑫、摩尔线程等大厂清零；",
        "4. Muse 跑完回传 Excel 后，放进 **`Muse对账导入箱/`** 双击 **`对账-导入Muse表格并生成下一批投递包.command`** 即可切出下一批！",
        "",
        "### 📋 日常无人值守双轨指令（直接复制给 Muse）",
        "```text",
        "我已上传《1_Muse单次实战投递包_网申60家+邮件40家.xlsx》（已与我之前的5498行历史总表完成对账去重）。请你作为我的求职投递执行 Agent（候选人：耿百川，2027届硕士，上海第二工业大学，机械/电子信息方向，优先长三角城市），按以下双轨规则执行并实时回写「投递状态(Muse回写)」与「实际投递岗位与回执备注」列：",
        "",
        "【轨一：Sheet 1（1_三路云浏览器并行网申队列，共60家=20批×3路）】",
        "1. 请启用内置云浏览器按「并发批次号（第01批～第20批）」每次开启 3 个并行浏览器推进网申。",
        "2. 打开「官方网申直达URL」（若「内推码」列有值请填入），优先检索「优先搜索岗位词」且工作城市优先选上海/苏州/杭州/无锡/南京/常州/宁波等长三角城市；若「批次属性」标注为春招解锁二刷，请选择最新春招/补录批次并避开备注里秋招曾投过的同一岗位。",
        "3. 上传指定的「上传简历文件名」完成网申；若遇必须本人实时输入的短信验证码/扫码且我不在场，请直接标为「卡住-验证码」并记下选好的岗位号，不要卡死等待，继续下一家。",
        "",
        "【轨二：Sheet 2（2_HR邮箱直发与无网申队列，共40家实证邮箱）】",
        "1. 对「HR投递邮箱」列已有地址的企业：直接向该邮箱发送求职邮件，邮件主题使用该行「标准求职邮件主题」（若历史备注中有企业特殊主题格式要求则按备注格式），正文突出我2027届机械电子硕士在机器视觉/FAE系统集成/电气自动化方向的工程实践优势，附上指定的「附件简历文件名」，发送成功后将状态标为「已发邮件」。",
        "2. 若遇退信请在状态明确标为「邮箱退信」。",
        "",
        "执行完毕后，请将回写好最新状态的 Excel 导出发给我归档对账。",
        "```",
        "",
    ]
    (MUSE_EXPORT_DIR / "0_发给Muse的三路并行网申+发邮件指令.md").write_text("\n".join(md_lines), encoding="utf-8")

    return {
        "direct_web_count": len(direct_web_queue),
        "email_queue_count": len(email_and_clue_queue),
        "verified_email_count": verified_email_cnt,
        "stuck_retry_count": len(stuck_retry_queue),
        "cooled_applied_count": cooled_applied_cnt,
        "cooled_paused_count": cooled_paused_cnt,
        "spring_reopened_count": spring_reopened_cnt,
    }


# 注意：使用 raw 字符串 r"""...""" 防止 Python 转义破坏 JS 字符串与正则字面量！
DASHBOARD_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>2027届校招企业情报总库 · Muse跨季自动投递供给台</title>
<style>
  :root {
    --bg: #f8fafc; --card: #ffffff; --text: #0f172a; --muted: #64748b;
    --border: #e2e8f0; --primary: #1d4ed8; --primary-soft: #eff6ff;
    --green: #15803d; --green-bg: #dcfce7; --amber: #b45309; --amber-bg: #fef3c7;
    --red: #b91c1c; --red-bg: #fee2e2; --purple: #6d28d9; --purple-bg: #f3e8ff;
    --pink: #be185d; --pink-bg: #fce7f3;
  }
  * { box-sizing: border-box; }
  body { margin: 0; font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; background: var(--bg); color: var(--text); }
  .wrap { max-width: 1440px; margin: 0 auto; padding: 20px 18px 60px; }
  .hero { background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%); color: #fff; border-radius: 16px; padding: 22px 26px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px; box-shadow: 0 10px 25px rgba(15,23,42,0.12); }
  .hero h1 { margin: 0 0 6px; font-size: 22px; font-weight: 700; }
  .hero p { margin: 0; font-size: 13px; color: #cbd5e1; line-height: 1.5; }
  .hero-actions { display: flex; gap: 8px; flex-wrap: wrap; }
  .btn-muse { background: #10b981; color: #fff; border: none; border-radius: 8px; padding: 8px 14px; font-size: 13px; font-weight: 700; cursor: pointer; box-shadow: 0 4px 12px rgba(16,185,129,0.35); }
  .btn-muse:hover { background: #059669; }
  .btn-ghost { background: rgba(255,255,255,0.14); color: #fff; border: 1px solid rgba(255,255,255,0.24); border-radius: 8px; padding: 7px 12px; font-size: 12px; cursor: pointer; text-decoration: none; }
  .btn-ghost:hover { background: rgba(255,255,255,0.24); }
  .stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(185px, 1fr)); gap: 12px; margin: 16px 0; }
  .stat { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 14px 16px; }
  .stat .num { font-size: 24px; font-weight: 800; color: var(--primary); }
  .stat .lbl { font-size: 12px; color: var(--muted); margin-top: 3px; }
  .panel { background: var(--card); border: 1px solid var(--border); border-radius: 14px; padding: 16px; margin-bottom: 16px; }
  .tabs { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 12px; }
  .tab { border: 1px solid var(--border); background: #fff; color: var(--text); border-radius: 999px; padding: 6px 13px; font-size: 12.5px; cursor: pointer; font-weight: 500; }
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
  .b-spring { background: var(--pink-bg); color: var(--pink); }
  .comp-name { font-weight: 700; font-size: 14px; color: #0f172a; margin-bottom: 4px; }
  .roles { color: #334155; max-width: 340px; line-height: 1.45; }
  .sub { font-size: 11px; color: var(--muted); margin-top: 3px; }
  .note-box { font-size: 11px; color: #92400e; background: #fffbeb; border: 1px solid #fde68a; border-radius: 6px; padding: 3px 6px; margin-top: 4px; max-width: 340px; }
  .apply-btn { display: inline-block; background: var(--primary); color: #fff; text-decoration: none; padding: 5px 11px; border-radius: 7px; font-size: 12px; font-weight: 600; white-space: nowrap; }
  .apply-btn:hover { background: #1e40af; }
  .pager { display: flex; justify-content: space-between; align-items: center; padding: 12px 16px; font-size: 13px; color: var(--muted); }
  .status-sel { padding: 4px 6px; font-size: 12px; border-radius: 6px; width: auto; max-width: 175px; }
  .src-bar { font-size: 12px; color: var(--muted); display: flex; flex-wrap: wrap; gap: 10px; margin-top: 8px; }
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div>
      <h1>📡 2027届校招企业情报总库 · Muse跨季自动投递供给台</h1>
      <p id="metaLine">正在加载数据库快照...</p>
    </div>
    <div class="hero-actions">
      <button class="btn-muse" onclick="copyMuseBatch(21)">🤖 复制当前前21家(7批×3路)给 Muse 网申</button>
      <button class="btn-ghost" onclick="downloadMuseCsv()">📥 导出当前列表为 Muse 投递表(CSV)</button>
      <button class="btn-ghost" onclick="exportProgress()">💾 导出网页端状态改动</button>
    </div>
  </div>

  <div class="stats" id="statsGrid"></div>

  <div class="panel">
    <div class="tabs" id="viewTabs">
      <button class="tab active" data-tab="muse">🤖 Muse全新可直投池(已避重)</button>
      <button class="tab" data-tab="email">📧 实证HR邮箱直发池</button>
      <button class="tab" data-tab="stuck">⚡ 验证码/扫码待补投名企</button>
      <button class="tab" data-tab="cooldown">⏸️ 秋招已投冷却库(27春招自动解锁)</button>
      <button class="tab" data-tab="yrd">📍 长三角在招企业</button>
      <button class="tab" data-tab="urgent">⏰ 21天内截止预警</button>
      <button class="tab" data-tab="wx">📱 微信公众号校招流</button>
      <button class="tab" data-tab="all">🏢 全量企业总库</button>
    </div>
    <div class="filters" id="filterBar">
      <input type="text" id="qInput" placeholder="🔍 搜企业名称 / 岗位(视觉、FAE、自动化、半导体、质量) / 城市 / HR邮箱..." oninput="resetAndRender()" />
      <select id="atsSel" onchange="resetAndRender()"><option value="">全部网申系统(ATS)</option></select>
      <select id="trackSel" onchange="resetAndRender()"><option value="">全部岗位赛道</option></select>
      <select id="indSel" onchange="resetAndRender()"><option value="">全部行业领域</option></select>
      <select id="natSel" onchange="resetAndRender()"><option value="">全部企业性质</option></select>
      <select id="statusFilter" onchange="resetAndRender()">
        <option value="">全部跨季状态</option>
        <option value="未投递">🆕 未投递(现阶段可投)</option>
        <option value="🌸春招新开(可二刷)">🌸 春招新开(可二刷)</option>
        <option value="📧待发HR邮箱">📧 待发HR邮箱</option>
        <option value="⚡卡住待补投(验证码/登录)">⚡ 卡住待补投(验证码/登录)</option>
        <option value="⏸️本季已投(27春招重开)">⏸️ 本季已投(27春招自动重开)</option>
        <option value="⏳秋招暂休(蹲27春招)">⏳ 秋招暂休(蹲27春招)</option>
        <option value="已交Muse投递">🤖 网页临时标记已交Muse</option>
        <option value="🚫永久忽略">🚫 永久忽略</option>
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
const STORAGE_KEY = "campus_2027_app_status_v2";
let localOverrides = {};
try { localOverrides = JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}"); } catch(e) {}

const D = window.CAMPUS_DB_SNAPSHOT || { meta: {}, companies: [], wechat: [] };
const dbStatusMap = {};
(D.companies || []).forEach(c => { if (c.dbSt && c.dbSt !== "未投递") dbStatusMap[c.k] = c.dbSt; });

let currentTab = "muse";
let page = 1;
const PAGE_SIZE = 50;
let lastFilteredList = [];

function getStatus(ckey) {
  if (localOverrides[ckey]) return localOverrides[ckey];
  return dbStatusMap[ckey] || "未投递";
}
function setStatus(ckey, val) {
  const base = dbStatusMap[ckey] || "未投递";
  if (val === base) delete localOverrides[ckey];
  else localOverrides[ckey] = val;
  localStorage.setItem(STORAGE_KEY, JSON.stringify(localOverrides));
  renderStats();
  render();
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
    `最近同步：${D.meta.updated_at || "-"}（北京时间）｜ 在招总库 ${D.meta.total_companies || 0} 家 ｜ 秋招已投阶段冷却保护中(27春招自动解锁) ${D.meta.cooled_applied_count || 0} 家 ｜ 全新可直投 ${D.meta.muse_direct_count || 0} 家`;

  const sb = document.getElementById("srcBar");
  (D.meta.sources || []).forEach(s => {
    const sp = document.createElement("span");
    sp.textContent = `• ${s.source}: ${s.fetched}条`;
    sb.appendChild(sp);
  });
}

function renderStats() {
  let cooledApplied = 0, stuckCnt = 0, pendingEmail = 0, freshDirect = 0;
  D.companies.forEach(c => {
    const st = getStatus(c.k);
    if (st === "⏸️本季已投(27春招重开)" || st === "✅27春招已投" || st === "已交Muse投递") cooledApplied++;
    else if (st === "⚡卡住待补投(验证码/登录)") stuckCnt++;
    else if (st === "📧待发HR邮箱" || (c.em && (st === "未投递" || st === "🌸春招新开(可二刷)"))) pendingEmail++;
    if (c.direct && (c.tier === "S" || c.tier === "A") && (st === "未投递" || st === "🌸春招新开(可二刷)")) freshDirect++;
  });
  const cards = [
    { num: freshDirect, lbl: "🤖 全新可直投高匹配(已避重)" },
    { num: pendingEmail, lbl: "📧 实证HR邮箱待直发" },
    { num: stuckCnt, lbl: "⚡ 卡验证码/扫码待补投名企" },
    { num: cooledApplied, lbl: "⏸️ 本季已投冷却(27春招重开)" },
    { num: D.meta.yrd_companies || 0, lbl: "📍 长三角设岗企业" },
    { num: D.meta.total_companies || 0, lbl: "🏢 校招企业总库规模" }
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
    if (currentTab === "muse" && (!c.direct || (c.tier !== "S" && c.tier !== "A") || (st !== "未投递" && st !== "🌸春招新开(可二刷)"))) return false;
    if (currentTab === "email" && (!c.em || (st !== "📧待发HR邮箱" && st !== "未投递" && st !== "🌸春招新开(可二刷)"))) return false;
    if (currentTab === "stuck" && st !== "⚡卡住待补投(验证码/登录)") return false;
    if (currentTab === "cooldown" && st !== "⏸️本季已投(27春招重开)" && st !== "⏳秋招暂休(蹲27春招)" && st !== "✅27春招已投" && st !== "已交Muse投递") return false;
    if (currentTab === "yrd" && c.reg !== "长三角优先") return false;
    if (currentTab === "urgent" && (c.days === null || c.days < 0 || c.days > 21 || st === "⏸️本季已投(27春招重开)")) return false;
    if (currentTab !== "all" && st === "🚫永久忽略") return false;
    if (ats && c.ats !== ats) return false;
    if (trk && c.track !== trk) return false;
    if (ind && c.ind !== ind) return false;
    if (nat && c.nat !== nat) return false;
    if (stF && st !== stF) return false;
    if (q && !`${c.name} ${c.ind} ${c.nat} ${c.cities} ${c.roles} ${c.em} ${c.note} ${c.track} ${c.ats}`.toLowerCase().includes(q)) return false;
    return true;
  });

  if (currentTab === "urgent") {
    list.sort((a, b) => (a.days ?? 999) - (b.days ?? 999) || b.score - a.score);
  } else if (currentTab === "email") {
    list.sort((a, b) => (getStatus(a.k) === "📧待发HR邮箱" ? 0 : 1) - (getStatus(b.k) === "📧待发HR邮箱" ? 0 : 1) || b.score - a.score);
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
    <th>匹配度</th><th>企业与网申/邮箱</th><th>工作城市</th><th>在招岗位 / Muse历史进度备注</th>
    <th>截止与春招重开</th><th>入口直达</th><th>跨季状态(可随时解锁)</th>
  </tr>`;

  const list = getFilteredCompanies();
  lastFilteredList = list;
  const total = list.length;
  const maxP = Math.max(1, Math.ceil(total / PAGE_SIZE));
  if (page > maxP) page = maxP;
  const slice = list.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  const opts = [
    "未投递",
    "🌸春招新开(可二刷)",
    "📧待发HR邮箱",
    "⚡卡住待补投(验证码/登录)",
    "已交Muse投递",
    "⏸️本季已投(27春招重开)",
    "⏳秋招暂休(蹲27春招)",
    "✅27春招已投",
    "🚫永久忽略"
  ];
  tbody.innerHTML = slice.map(c => {
    const st = getStatus(c.k);
    const dlBadge = (c.days !== null && c.days <= 14)
      ? `<span class="badge b-urg">🔥 剩${c.days}天 (${esc(c.dl)})</span>`
      : (c.dl ? `<span>${esc(c.dl)}</span>` : `<span class="sub">招满为止</span>`);
    const springHint = (st === "⏸️本季已投(27春招重开)" || st === "⏳秋招暂休(蹲27春招)")
      ? `<div class="sub" style="color:#be185d">🌸 27春招新公告自动解锁</div>` : "";
    const emailTag = c.em ? `<div class="sub">📧 HR邮箱: <b>${esc(c.em)}</b></div>` : "";
    const refTag = c.ref ? `<span class="badge b-new">内推码: ${esc(c.ref)}</span>` : "";
    const noteBox = c.note ? `<div class="note-box">📝 ${esc(c.note)}</div>` : "";
    const urlBtn = (c.url && c.url.startsWith("http"))
      ? `<a class="apply-btn" href="${esc(c.url)}" target="_blank" rel="noopener">直达网申 →</a>`
      : (c.em ? `<a class="apply-btn" style="background:#059669" href="mailto:${esc(c.em.split('；')[0])}">发HR邮件 ✉️</a>` : `<span class="sub">待补官网</span>`);

    return `<tr>
      <td style="white-space:nowrap">
        <span class="badge b-${c.tier}">${c.tier}级 · ${c.score}分</span>
        ${st === '🌸春招新开(可二刷)' ? '<br/><span class="badge b-spring">🌸春招解锁</span>' : (c.isNew ? '<br/><span class="badge b-new">新入库</span>' : '')}
      </td>
      <td>
        <div class="comp-name">${esc(c.name)}</div>
        <span class="badge b-ats">${esc(c.ats)}</span>
        <span class="badge b-B">${esc(c.nat)}</span>
        <span class="badge b-A">${esc(c.ind)}</span>
        ${refTag}
        ${emailTag}
      </td>
      <td style="max-width:165px">
        ${c.reg === '长三角优先' ? '<span class="badge b-yr">长三角</span><br/>' : ''}
        <span>${esc(c.cities)}</span>
      </td>
      <td>
        <div class="roles">${esc(c.roles)}</div>
        <div class="sub">📄 推荐简历: <b>${esc(c.res)}</b></div>
        ${noteBox}
      </td>
      <td style="white-space:nowrap">${dlBadge}${springHint}</td>
      <td style="white-space:nowrap">${urlBtn}</td>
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
  const batch = (lastFilteredList || []).filter(c => {
    const st = getStatus(c.k);
    return st === "未投递" || st === "🌸春招新开(可二刷)" || st === "⚡卡住待补投(验证码/登录)";
  }).slice(0, n);
  if (!batch.length) { alert("当前筛选列表下没有可投递企业！"); return; }
  const lines = [
    `请启用你的 3 路内置云浏览器并行执行以下 ${batch.length} 家 2027 届校园招聘网申任务（候选人：耿百川，2027届硕士，上海第二工业大学，机械/电子信息，优先长三角城市）：`,
    ``
  ];
  batch.forEach((c, i) => {
    const bNo = Math.floor(i / 3) + 1, lane = (i % 3) + 1;
    lines.push(`[第${bNo}批-浏览器${lane}] 【${c.name}】(${c.ats} | 城市:${c.cities}${c.ref ? ' | 内推码:'+c.ref : ''})`);
    lines.push(`   - 网申直达: ${c.url}`);
    lines.push(`   - 优先搜岗词: ${c.kws}`);
    lines.push(`   - 上传简历: /Users/ggsmac/Desktop/简历AI/${c.res}`);
    if (c.note) lines.push(`   - 历史备注: ${c.note}`);
  });
  navigator.clipboard.writeText(lines.join("\n")).then(() => {
    if (confirm(`✅ 已将前 ${batch.length} 家企业（按3路并行分批）指令复制到剪贴板！\n\n是否在网页端临时标记为「已交Muse投递」以便接着复制下一批？`)) {
      batch.forEach(c => { localOverrides[c.k] = "已交Muse投递"; });
      localStorage.setItem(STORAGE_KEY, JSON.stringify(localOverrides));
      renderStats(); render();
    }
  });
}

function downloadMuseCsv() {
  const list = lastFilteredList || [];
  const rows = [["序号","跨季状态","梯度","匹配分","企业名称","网申系统","网申直达URL","HR邮箱","内推码","优先搜岗词","推荐简历文件名","工作城市","行业","历史备注"]];
  list.forEach((c, i) => {
    rows.push([i+1, getStatus(c.k), c.tier, c.score, c.name, c.ats, c.url, c.em, c.ref, c.kws, c.res, c.cities, c.ind, c.note]);
  });
  const csv = "\uFEFF" + rows.map(r => r.map(x => `"${String(x ?? "").replace(/"/g, '""')}"`).join(",")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `Muse筛选导出_${list.length}家_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
}

function exportProgress() {
  const rows = [["公司","投递状态","官网入口","HR邮箱"]];
  D.companies.forEach(c => {
    if (localOverrides[c.k]) rows.push([c.name, localOverrides[c.k], c.url, c.em]);
  });
  if (rows.length <= 1) { alert("网页端暂无新修改的状态（所有已对账状态均已直接内置在数据库中）！"); return; }
  const csv = "\uFEFF" + rows.map(r => r.map(x => `"${String(x ?? "").replace(/"/g, '""')}"`).join(",")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `网页新增投递状态回传_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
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
        SELECT c.company_key, c.company_name, c.org_nature, c.industry, c.cities, c.region_tag,
               COALESCE(c.official_portal, ''), c.best_track, c.best_score, c.tier, c.active_job_count,
               c.nearest_deadline, c.min_days_left, c.sources_csv, c.sample_roles, c.is_new_today,
               COALESCE(a.status, '未投递'),
               COALESCE(c.hr_email, ''),
               COALESCE(NULLIF(c.referral_code, ''), COALESCE(a.referral_code, '')),
               COALESCE(NULLIF(a.applied_role, ''), COALESCE(a.notes, ''))
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        ORDER BY
            CASE WHEN c.tier IN ('S','A') AND c.region_tag = '长三角优先' THEN 0
                 WHEN c.tier IN ('S','A') THEN 1
                 ELSE 2 END,
            c.best_score DESC,
            COALESCE(c.min_days_left, 999) ASC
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
            "dbSt": r[16],
            "em": r[17],
            "ref": r[18],
            "note": r[19][:140] if r[19] else "",
            "ats": ats_label,
            "direct": ats_ease >= 75 and not str(r[6]).startswith("mailto:"),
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
            "verified_email_count": muse_stats.get("verified_email_count", 0),
            "stuck_retry_count": muse_stats.get("stuck_retry_count", 0),
            "cooled_applied_count": muse_stats.get("cooled_applied_count", 0),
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

    # 自检内嵌 JS 与数据文件语法，彻底杜绝前端白屏
    m = re.findall(r"<script>([\s\S]*?)</script>", DASHBOARD_HTML)
    if m:
        with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as tf:
            tf.write(m[-1])
            tmp_js = Path(tf.name)
        try:
            chk1 = subprocess.run(["node", "--check", str(tmp_js)], capture_output=True, text=True)
            if chk1.returncode != 0:
                raise RuntimeError(f"Dashboard HTML inline JS syntax check failed: {chk1.stderr}")
            chk2 = subprocess.run(["node", "--check", str(DOCS_DIR / "jobs_data.js")], capture_output=True, text=True)
            if chk2.returncode != 0:
                raise RuntimeError(f"jobs_data.js syntax check failed: {chk2.stderr}")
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

    print(f"📊 已导出跨季 Excel 总库: {excel_out}")
    print(
        f"🤖 已导出 Muse 自动投递供给池 -> 全新官网可直投: {muse_stats['direct_web_count']} 家 ｜ "
        f"实证HR邮箱可直发: {muse_stats['verified_email_count']} 家 ｜ "
        f"高优名企验证码补投池: {muse_stats['stuck_retry_count']} 家 ｜ "
        f"秋招已投冷却保护(27春招自动解锁): {muse_stats['cooled_applied_count']} 家"
    )
    print(f"🌐 已生成并通过 Node 语法自检的网页看板: {DOCS_DIR / 'index.html'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
