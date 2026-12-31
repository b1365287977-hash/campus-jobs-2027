#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
每日校招新增高匹配企业 & 即将截止提醒推送模块
支持：
  1. 飞书群自定义机器人 (FEISHU_WEBHOOK)
  2. 企业微信群机器人 (WECOM_WEBHOOK)
  3. 邮箱 HTML 日报 (SMTP_HOST / SMTP_USER / SMTP_PASS / MAIL_TO，默认支持 QQ邮箱 / 163邮箱 SSL 465)
未配置对应环境变量时自动静默跳过，绝不报错中断流水线。
"""
from __future__ import annotations

import email.utils
import json
import os
import smtplib
import sqlite3
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent.parent
DB_PATH = ROOT / "data" / "campus_jobs.db"


def build_digest(conn: sqlite3.Connection) -> dict:
    log = conn.execute(
        "SELECT run_time, active_companies, active_recruitments, high_match_companies, new_companies_today FROM run_logs ORDER BY id DESC LIMIT 1"
    ).fetchone()

    top_new = conn.execute(
        """
        SELECT c.tier, c.best_score, c.company_name, c.industry, c.cities, c.best_track, c.official_portal
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        WHERE c.is_new_today = 1 AND c.tier IN ('S', 'A')
          AND COALESCE(a.status, '未投递') IN ('未投递', '🌸春招新开(可二刷)')
        ORDER BY CASE WHEN c.region_tag = '长三角优先' THEN 0 ELSE 1 END, c.best_score DESC
        LIMIT 15
        """
    ).fetchall()

    if not top_new:
        top_new = conn.execute(
            """
            SELECT c.tier, c.best_score, c.company_name, c.industry, c.cities, c.best_track, c.official_portal
            FROM companies c
            LEFT JOIN applications a ON c.company_key = a.company_key
            WHERE c.tier IN ('S', 'A')
              AND COALESCE(a.status, '未投递') IN ('未投递', '🌸春招新开(可二刷)')
            ORDER BY CASE WHEN c.region_tag = '长三角优先' THEN 0 ELSE 1 END, c.best_score DESC
            LIMIT 12
            """
        ).fetchall()
        is_fallback = True
    else:
        is_fallback = False

    spring_reopened = conn.execute(
        """
        SELECT c.company_name, c.industry, c.cities, c.official_portal, COALESCE(a.applied_role, '')
        FROM applications a
        JOIN companies c ON a.company_key = c.company_key
        WHERE a.status = '🌸春招新开(可二刷)'
        ORDER BY c.best_score DESC
        LIMIT 10
        """
    ).fetchall()

    urgent = conn.execute(
        """
        SELECT c.min_days_left, c.nearest_deadline, c.company_name, c.industry, c.cities, c.official_portal
        FROM companies c
        LEFT JOIN applications a ON c.company_key = a.company_key
        WHERE c.min_days_left IS NOT NULL AND c.min_days_left >= 0 AND c.min_days_left <= 7
          AND c.tier IN ('S', 'A', 'B')
          AND COALESCE(a.status, '未投递') IN ('未投递', '🌸春招新开(可二刷)')
        ORDER BY c.min_days_left ASC, c.best_score DESC
        LIMIT 10
        """
    ).fetchall()

    return {
        "run_time": log[0] if log else "",
        "total_companies": log[1] if log else 0,
        "total_recs": log[2] if log else 0,
        "sa_companies": log[3] if log else 0,
        "new_today": log[4] if log else 0,
        "top_new": top_new,
        "is_fallback": is_fallback,
        "spring_reopened": spring_reopened,
        "urgent": urgent,
    }


def send_feishu(webhook: str, d: dict, dashboard_url: str) -> None:
    lines = [
        f"📊 在招企业总库：{d['total_companies']} 家（S/A级高匹配 {d['sa_companies']} 家｜本次新入库 {d['new_today']} 家）",
    ]
    if dashboard_url:
        lines.append(f"🌐 在线筛选看板：{dashboard_url}")
    lines.append("")
    lines.append("🔥 【重点推荐投递（长三角 & 工科高匹配）】" if d["is_fallback"] else "🆕 【今日新发现 S/A 级高匹配企业】")
    for r in d["top_new"][:12]:
        lines.append(f"• [{r[0]}级 {r[1]}分] {r[2]}（{r[3]}｜{r[4][:16]}）→ {r[6]}")

    if d["urgent"]:
        lines.append("")
        lines.append("⏰ 【7天内即将截止预警】")
        for u in d["urgent"][:8]:
            lines.append(f"• 剩{u[0]}天({u[1]})｜{u[2]}（{u[3]}）→ {u[5]}")

    payload = {
        "msg_type": "text",
        "content": {"text": f"📡 2027校招情报日报 ({d['run_time'][:16]})\n" + "\n".join(lines)},
    }
    r = requests.post(webhook, json=payload, timeout=10)
    print(f"  ✓ 飞书推送状态: HTTP {r.status_code}")


def send_wecom(webhook: str, d: dict, dashboard_url: str) -> None:
    md = [
        f"### 📡 2027校招企业情报日报 ({d['run_time'][:10]})",
        f"> 在招总企业：**{d['total_companies']}** 家 ｜ S/A高匹配：**{d['sa_companies']}** 家 ｜ 本次新增：**{d['new_today']}** 家",
    ]
    if dashboard_url:
        md.append(f"> 👉 [点击打开完整筛选看板]({dashboard_url})")
    md.append("\n**🔥 重点高匹配在招企业：**")
    for r in d["top_new"][:10]:
        md.append(f"- **[{r[0]}级]** [{r[2]}]({r[6]}) `{r[3]}` ({r[4][:14]})")
    r = requests.post(webhook, json={"msgtype": "markdown", "markdown": {"content": "\n".join(md)}}, timeout=10)
    print(f"  ✓ 企业微信推送状态: HTTP {r.status_code}")


def send_email(d: dict, dashboard_url: str) -> None:
    smtp_user = os.environ.get("SMTP_USER", "").strip()
    smtp_pass = os.environ.get("SMTP_PASS", "").strip()
    mail_to = os.environ.get("MAIL_TO", "").strip() or smtp_user
    if not (smtp_user and smtp_pass and mail_to):
        return
    smtp_host = os.environ.get("SMTP_HOST", "").strip()
    if not smtp_host:
        smtp_host = "smtp.163.com" if "@163.com" in smtp_user else "smtp.qq.com"
    smtp_port_raw = os.environ.get("SMTP_PORT", "").strip()
    smtp_port = int(smtp_port_raw) if smtp_port_raw else 465

    rows_html = "".join(
        f"<tr><td><b>{r[0]} ({r[1]})</b></td><td><b>{r[2]}</b></td><td>{r[3]}</td><td>{r[4][:20]}</td><td>{r[5]}</td><td><a href='{r[6]}'>直达网申</a></td></tr>"
        for r in d["top_new"]
    )
    urg_html = "".join(
        f"<li><b>剩 {u[0]} 天 ({u[1]})</b> — {u[2]}（{u[3]}｜{u[4][:18]}） <a href='{u[5]}'>立即抢投</a></li>"
        for u in d["urgent"]
    ) or "<li>近期暂无7天内紧急截止的高匹配企业</li>"

    dash_link = f"<p><a href='{dashboard_url}' style='background:#1d4ed8;color:#fff;padding:8px 14px;border-radius:6px;text-decoration:none;'>🌐 打开完整校招企业筛选看板</a></p>" if dashboard_url else ""

    spring_html = ""
    if d.get("spring_reopened"):
        sp_items = "".join(
            f"<li><b>{s[0]}</b>（{s[1]}｜{s[2][:18]}｜秋招曾投：{s[4][:24]}） <a href='{s[3]}'>春招二刷直投</a></li>"
            for s in d["spring_reopened"]
        )
        spring_html = f"<h3>🌸 2027春招新批次自动解锁提醒（秋招曾投企业重开！）</h3><ul style='font-size:13px;line-height:1.7;color:#be185d;'>{sp_items}</ul>"

    html_body = f"""
    <div style="font-family:-apple-system,PingFang SC,sans-serif;max-width:860px;margin:0 auto;color:#0f172a;">
      <h2>📡 2027届校招企业情报自动日报（{d['run_time'][:16]}）</h2>
      <p>当前数据库共收录 <b>{d['total_companies']}</b> 家在招企业（<b>{d['total_recs']}</b> 个批次），其中 S/A 级工科高匹配 <b>{d['sa_companies']}</b> 家，本次新增入库 <b>{d['new_today']}</b> 家（日报已自动过滤秋招阶段已投冷却中企业）。</p>
      {dash_link}
      {spring_html}
      <h3>🔥 重点未投高匹配企业（长三角 & 工科优先）</h3>
      <table border="1" cellpadding="7" cellspacing="0" style="border-collapse:collapse;width:100%;border-color:#e2e8f0;font-size:13px;">
        <tr style="background:#f1f5f9;"><th>梯度</th><th>企业</th><th>行业</th><th>城市</th><th>命中赛道</th><th>投递</th></tr>
        {rows_html}
      </table>
      <h3>⏰ 7天内即将截止预警</h3>
      <ul style="font-size:13px;line-height:1.7;">{urg_html}</ul>
    </div>
    """

    msg = MIMEMultipart("alternative")
    msg["Subject"] = f"【2027校招日报】在招{d['total_companies']}家 | 新增{d['new_today']}家 | 高匹配{d['sa_companies']}家"
    msg["From"] = email.utils.formataddr(("2027校招情报雷达", smtp_user))
    msg["To"] = mail_to
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=15) as server:
        server.login(smtp_user, smtp_pass)
        server.sendmail(smtp_user, [x.strip() for x in mail_to.split(",") if x.strip()], msg.as_string())
    print(f"  ✓ 邮件日报已发送至: {mail_to}")


def main() -> int:
    if not DB_PATH.exists():
        return 0
    conn = sqlite3.connect(DB_PATH)
    digest = build_digest(conn)
    conn.close()

    dashboard_url = os.environ.get("DASHBOARD_URL", "").strip()
    feishu = os.environ.get("FEISHU_WEBHOOK", "").strip()
    wecom = os.environ.get("WECOM_WEBHOOK", "").strip()
    smtp_user = os.environ.get("SMTP_USER", "").strip()

    if not (feishu or wecom or smtp_user):
        print("ℹ️ 未配置推送环境变量 (FEISHU_WEBHOOK / WECOM_WEBHOOK / SMTP_USER)，跳过消息通知。")
        return 0

    if feishu:
        try:
            send_feishu(feishu, digest, dashboard_url)
        except Exception as e:
            print(f"  ⚠ 飞书推送失败: {e}")
    if wecom:
        try:
            send_wecom(wecom, digest, dashboard_url)
        except Exception as e:
            print(f"  ⚠ 企微推送失败: {e}")
    if smtp_user:
        try:
            send_email(digest, dashboard_url)
        except Exception as e:
            print(f"  ⚠ 邮件推送失败: {e}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
