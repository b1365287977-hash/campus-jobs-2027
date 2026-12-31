#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Muse 历史/回执 Excel 双向对账去重 & 本地实证 HR 邮箱入库引擎

功能：
  1. 自动为 SQLite companies 表升级 hr_email 字段，并吸收本地《临港580家实习基地全量投递入口清单.md》中的实证校招 HR 邮箱与企业入口。
  2. 自动扫描「Muse对账导入箱/」下的所有 .xlsx / .csv（即 Muse 那边的简易企业投递记录表）：
     - 识别「已投递 / 已发邮件 / 完成」的企业 → 写入 applications 表永久锁定为「已投递」，后续生成的投递包自动跳过，绝不重投！
     - 识别「未投递」的新企业 / 新网申链接 / 新 HR 邮箱 → 自动补充进 companies 主库统一排期供给 Muse！
"""
from __future__ import annotations

import csv
import datetime as dt
import re
import sqlite3
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
DB_PATH = ROOT / "data" / "campus_jobs.db"
OUTER_DIR = ROOT.parent
INBOX_DIR = OUTER_DIR / "Muse对账导入箱"
LINGANG_MD = OUTER_DIR.parent / "临港580家实习基地全量投递入口清单.md"

sys.path.insert(0, str(Path(__file__).resolve().parent))
from collect import (  # noqa: E402
    BEIJING_TZ,
    classify_industry,
    classify_org_nature,
    clean_company_display,
    clean_text,
    init_db,
    normalize_company_key,
)

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
URL_RE = re.compile(r"https?://[^\s｜|）\)<>\"'，,;；]+")


def ensure_hr_email_column(conn: sqlite3.Connection) -> None:
    cols = {r[1] for r in conn.execute("PRAGMA table_info(companies)").fetchall()}
    if "hr_email" not in cols:
        conn.execute("ALTER TABLE companies ADD COLUMN hr_email TEXT DEFAULT ''")
        conn.commit()


def import_lingang_verified_emails(conn: sqlite3.Connection, today_str: str) -> tuple[int, int]:
    """从本地《临港580家实习基地全量投递入口清单.md》提取实证 HR 投递邮箱与企业网申入口"""
    if not LINGANG_MD.exists():
        return 0, 0

    txt = LINGANG_MD.read_text(encoding="utf-8", errors="ignore")
    updated_emails = 0
    added_companies = 0
    current_industry = "半导体/集成电路"
    cur = conn.cursor()

    for line in txt.splitlines():
        s = line.strip()
        if s.startswith("### "):
            current_industry = classify_industry(s)
            continue
        if not s.startswith("- ["):
            continue
        # 形如: - [ ] **#3 上海天岳半导体材料有限公司**（...） — 入口：... ｜ 公众号/邮箱：...
        m_name = re.search(r"\*\*#\d+\s+([^*]+)\*\*", s)
        if not m_name:
            continue
        comp_name = clean_company_display(m_name.group(1))
        ckey = normalize_company_key(comp_name)
        if not ckey or any(k in comp_name for k in ("小学", "中学", "幼儿园", "学校")):
            continue

        emails = EMAIL_RE.findall(s)
        urls = [u.rstrip(".,;)") for u in URL_RE.findall(s)]
        email_str = "；".join(dict.fromkeys(emails))
        best_url = next((u for u in urls if any(k in u for k in ("mokahr", "zhiye", "feishu", "hotjob", "iguopin"))), urls[0] if urls else "")

        existing = cur.execute("SELECT official_portal, hr_email, best_score FROM companies WHERE company_key = ?", (ckey,)).fetchone()
        if existing:
            old_url, old_email, old_score = existing
            new_email = old_email or email_str
            new_url = old_url if (old_url and "mp.weixin.qq.com" not in old_url) else (best_url or old_url)
            new_score = max(int(old_score or 0), 82)
            if (email_str and not old_email) or (new_url != old_url):
                cur.execute(
                    """
                    UPDATE companies
                    SET hr_email = ?, official_portal = ?, region_tag = '长三角优先',
                        best_score = ?, tier = CASE WHEN ? >= 78 THEN 'S' ELSE tier END
                    WHERE company_key = ?
                    """,
                    (new_email, new_url, new_score, new_score, ckey),
                )
                if email_str and not old_email:
                    updated_emails += 1
        elif email_str or best_url:
            portal = best_url or (f"mailto:{emails[0]}" if emails else "")
            org_nat = classify_org_nature(comp_name)
            cur.execute(
                """
                INSERT INTO companies (
                    company_key, company_name, org_nature, industry, cities,
                    region_tag, official_portal, best_track, best_score, tier,
                    active_job_count, nearest_deadline, min_days_left, sources_csv,
                    sample_roles, first_seen_date, last_seen_date, is_new_today, hr_email
                ) VALUES (?, ?, ?, ?, '上海临港', '长三角优先', ?, '电气自动化与机器人控制', 84, 'S', 1, '招满为止', NULL, '上海临港580重点企业库', '2027校招/实习(机械/电子/自动化/视觉/FAE)', ?, ?, 1, ?)
                """,
                (ckey, comp_name, org_nat, current_industry, portal, today_str, today_str, email_str),
            )
            added_companies += 1
            if email_str:
                updated_emails += 1

    # 同时从 recruitments 表里扫描隐藏邮箱补充到 companies.hr_email
    for ckey, u, roles in cur.execute("SELECT company_key, apply_url, roles_text FROM recruitments WHERE is_active = 1").fetchall():
        ems = EMAIL_RE.findall(f"{u} {roles}")
        if ems:
            cur.execute(
                "UPDATE companies SET hr_email = ? WHERE company_key = ? AND (hr_email IS NULL OR hr_email = '')",
                ("；".join(dict.fromkeys(ems)), ckey),
            )

    conn.commit()
    return added_companies, updated_emails


def is_applied_status(val: str) -> bool | None:
    """判断 Muse Excel 里的状态值：True=已投递, False=未投递, None=不明确"""
    s = clean_text(val).lower()
    if not s:
        return False
    if any(k in s for k in ("未投", "待投", "准备", "计划", "todo", "pending", "false", "否", "☐")):
        return False
    if any(k in s for k in ("已投", "已发", "已申", "完成", "成功", "面试", "笔试", "测评", "已挂", "淘汰", "offer", "applied", "sent", "done", "✓", "√", "✅", "☑")):
        return True
    if any(k in s for k in ("忽略", "放弃", "不投", "不合适", "skip")):
        return True
    return None


def _process_rows(
    rows: list[list[str]], file_label: str, conn: sqlite3.Connection, today_str: str
) -> tuple[int, int]:
    if len(rows) < 2:
        return 0, 0

    # 自动寻找表头行（前 5 行内含 企业/公司/名称/company 的那一行）
    header_idx = 0
    for idx in range(min(5, len(rows))):
        joined = " ".join(rows[idx]).lower()
        if any(k in joined for k in ("企业", "公司", "单位", "company", "name")):
            header_idx = idx
            break

    headers = [clean_text(h).lower() for h in rows[header_idx]]

    def find_col(keywords: tuple[str, ...]) -> int | None:
        for i, h in enumerate(headers):
            if any(k in h for k in keywords):
                return i
        return None

    col_comp = find_col(("企业", "公司", "单位", "company", "雇主", "名称"))
    col_status = find_col(("状态", "进度", "是否投", "投递情况", "结果", "已投", "已聊", "status"))
    col_url = find_col(("链接", "网址", "网申", "官网", "入口", "url", "link"))
    col_email = find_col(("邮箱", "邮件", "email", "mail"))
    col_role = find_col(("岗位", "职位", "方向", "role", "position", "job"))
    col_city = find_col(("城市", "地点", "地区", "city", "location"))
    col_note = find_col(("备注", "说明", "反馈", "note", "remark"))

    if col_comp is None:
        return 0, 0

    marked_applied = 0
    merged_unapplied = 0
    cur = conn.cursor()
    now_iso = dt.datetime.now(BEIJING_TZ).strftime("%Y-%m-%d %H:%M:%S")

    for r in rows[header_idx + 1 :]:
        if col_comp >= len(r):
            continue
        comp_name = clean_company_display(r[col_comp])
        if not comp_name or len(comp_name) < 2 or comp_name in ("企业名称", "公司名称"):
            continue
        ckey = normalize_company_key(comp_name)
        if not ckey:
            continue

        st_raw = r[col_status] if (col_status is not None and col_status < len(r)) else ""
        url_raw = r[col_url] if (col_url is not None and col_url < len(r)) else ""
        em_raw = r[col_email] if (col_email is not None and col_email < len(r)) else ""
        role_raw = r[col_role] if (col_role is not None and col_role < len(r)) else ""
        city_raw = r[col_city] if (col_city is not None and col_city < len(r)) else ""
        note_raw = r[col_note] if (col_note is not None and col_note < len(r)) else ""

        row_blob = " ".join(r)
        urls = URL_RE.findall(f"{url_raw} {row_blob}")
        emails = EMAIL_RE.findall(f"{em_raw} {url_raw} {row_blob}")
        best_url = urls[0].rstrip(".,;)") if urls else ""
        email_str = "；".join(dict.fromkeys(emails))

        applied_flag = is_applied_status(st_raw)
        if applied_flag is True:
            label = "忽略" if any(k in st_raw for k in ("忽略", "不投", "放弃")) else "已投递"
            cur.execute(
                """
                INSERT OR REPLACE INTO applications
                (company_key, status, applied_role, resume_version, applied_date, notes, updated_at)
                VALUES (?, ?, ?, 'Muse自动投递', ?, ?, ?)
                """,
                (ckey, label, clean_text(role_raw)[:80], today_str, f"[{file_label}] {clean_text(st_raw)} {clean_text(note_raw)}"[:160], now_iso),
            )
            marked_applied += 1
        else:
            # 未投递企业：若主库还没有或缺少邮箱/链接，补充进主库
            ex = cur.execute("SELECT official_portal, hr_email FROM companies WHERE company_key = ?", (ckey,)).fetchone()
            if ex:
                if email_str and not ex[1]:
                    cur.execute("UPDATE companies SET hr_email = ? WHERE company_key = ?", (email_str, ckey))
                if best_url and (not ex[0] or "mp.weixin.qq.com" in ex[0]) and "mp.weixin.qq.com" not in best_url:
                    cur.execute("UPDATE companies SET official_portal = ? WHERE company_key = ?", (best_url, ckey))
            elif best_url or email_str:
                portal = best_url or f"mailto:{emails[0]}"
                ind = classify_industry(f"{comp_name} {role_raw}")
                nat = classify_org_nature(comp_name)
                reg = "长三角优先" if any(c in city_raw for c in ("上海", "苏州", "杭州", "无锡", "南京", "常州", "宁波", "江苏", "浙江")) else "全国/多地"
                cur.execute(
                    """
                    INSERT INTO companies (
                        company_key, company_name, org_nature, industry, cities,
                        region_tag, official_portal, best_track, best_score, tier,
                        active_job_count, nearest_deadline, min_days_left, sources_csv,
                        sample_roles, first_seen_date, last_seen_date, is_new_today, hr_email
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, '电气自动化与机器人控制', 80, 'S', 1, '招满为止', NULL, ?, ?, ?, ?, 1, ?)
                    """,
                    (ckey, comp_name, nat, ind, clean_text(city_raw) or "全国", reg, portal, f"Muse历史表导入({file_label})", clean_text(role_raw) or "2027校招", today_str, today_str, email_str),
                )
                merged_unapplied += 1

    conn.commit()
    return marked_applied, merged_unapplied


def sync_muse_inbox(conn: sqlite3.Connection, today_str: str) -> tuple[int, int, int]:
    INBOX_DIR.mkdir(parents=True, exist_ok=True)
    files = sorted(
        p for p in INBOX_DIR.iterdir()
        if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in (".xlsx", ".csv")
    )
    total_applied = 0
    total_unapplied = 0
    for fpath in files:
        if fpath.suffix.lower() == ".xlsx":
            wb = load_workbook(fpath, read_only=True, data_only=True)
            for sname in wb.sheetnames:
                ws = wb[sname]
                rows = [[clean_text(c) for c in row] for row in ws.iter_rows(values_only=True)]
                a, u = _process_rows(rows, f"{fpath.name}#{sname}", conn, today_str)
                total_applied += a
                total_unapplied += u
            wb.close()
        elif fpath.suffix.lower() == ".csv":
            with fpath.open("r", encoding="utf-8-sig", errors="ignore") as f:
                rows = [[clean_text(c) for c in row] for row in csv.reader(f)]
                a, u = _process_rows(rows, fpath.name, conn, today_str)
                total_applied += a
                total_unapplied += u
    return len(files), total_applied, total_unapplied


def main() -> int:
    conn = sqlite3.connect(DB_PATH)
    init_db(conn)
    ensure_hr_email_column(conn)
    today_str = dt.datetime.now(BEIJING_TZ).date().isoformat()

    lg_added, lg_emails = import_lingang_verified_emails(conn, today_str)
    print(f"📧 已融合本地实证硬科技 HR 邮箱库：新增企业 {lg_added} 家，补充实证校招 HR 邮箱 {lg_emails} 家。")

    f_cnt, app_cnt, unapp_cnt = sync_muse_inbox(conn, today_str)
    if f_cnt > 0:
        print(f"🔄 已对账「Muse对账导入箱」中 {f_cnt} 份表格：锁定【已投递】企业 {app_cnt} 家（自动排除不重投），吸收【未投递】新企业 {unapp_cnt} 家！")
    else:
        print(f"📂 「Muse对账导入箱」当前暂无外部表格（你可以随时把 Muse 那份简易企业 Excel 放进 {INBOX_DIR} 再双击对账）。")

    total_locked = conn.execute("SELECT COUNT(*) FROM applications WHERE status != '未投递'").fetchone()[0]
    total_emails = conn.execute("SELECT COUNT(*) FROM companies WHERE hr_email IS NOT NULL AND hr_email != ''").fetchone()[0]
    print(f"🔒 当前主库累计已锁定【已投递/忽略】企业：{total_locked} 家 ｜ 具备明确 HR 直投邮箱企业：{total_emails} 家。")
    conn.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
