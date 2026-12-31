#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从 SQLite 核心数据库导出：
  1. 交互式本地/云端通用校招看板网页: docs/index.html + docs/jobs_data.js (支持按行业/赛道/长三角/截止日秒筛 + 本地投递进度标记)
  2. 多分表高亮 Excel 总库: exports/2027校招企业总库_自动更新.xlsx
"""
from __future__ import annotations

import datetime as dt
import json
import shutil
import sqlite3
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
DB_PATH = ROOT / "data" / "campus_jobs.db"
DOCS_DIR = ROOT / "docs"
EXPORTS_DIR = ROOT / "exports"
EXCEL_NAME = "2027校招企业总库_自动更新.xlsx"

BEIJING_TZ = dt.timezone(dt.timedelta(hours=8))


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

    # Sheet 1: S/A 级工科高匹配优先投递池
    ws1 = wb.active
    ws1.title = "1_工科高匹配优先投递池"
    headers1 = [
        "梯度", "匹配分", "企业名称", "企业性质", "所属行业", "最匹配岗位赛道",
        "地域标签", "工作城市", "代表在招岗位/批次", "最近截止日", "剩余天数",
        "官方直投/网申入口", "多源交叉核验来源", "首次发现日期", "投递进度(可自行填写)"
    ]
    ws1.append(headers1)

    rows_sa = conn.execute(
        """
        SELECT c.tier, c.best_score, c.company_name, c.org_nature, c.industry, c.best_track,
               c.region_tag, c.cities, c.sample_roles, c.nearest_deadline, c.min_days_left,
               c.official_portal, c.sources_csv, c.first_seen_date, COALESCE(a.status, '未投递')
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
        ws1.append(list(r))
        row_idx = ws1.max_row
        fill = tier_fills.get(r[0])
        for col_idx in range(1, len(headers1) + 1):
            c = ws1.cell(row=row_idx, column=col_idx)
            c.font = body_font
            c.alignment = Alignment(vertical="center", wrap_text=(col_idx in (8, 9)))
            if fill and col_idx <= 3:
                c.fill = fill
        url_cell = ws1.cell(row=row_idx, column=12)
        if r[11] and str(r[11]).startswith("http"):
            url_cell.hyperlink = str(r[11])
            url_cell.font = link_font

    style_sheet(ws1, [7, 8, 24, 15, 20, 22, 12, 22, 42, 13, 10, 34, 26, 13, 16])

    # Sheet 2: 30天内即将截止预警
    ws2 = wb.create_sheet("2_30天内截止抢投预警")
    headers2 = [
        "剩余天数", "截止日期", "梯度", "匹配分", "企业名称", "企业性质", "所属行业",
        "匹配赛道", "工作城市", "在招岗位/项目", "直投链接", "信息来源"
    ]
    ws2.append(headers2)
    rows_exp = conn.execute(
        """
        SELECT days_left, deadline,
               CASE WHEN match_score >= 76 THEN 'S' WHEN match_score >= 62 THEN 'A' WHEN match_score >= 48 THEN 'B' ELSE 'C' END,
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

    # Sheet 3: 全量在招校招企业主库
    ws3 = wb.create_sheet("3_全量在招校招企业总库")
    ws3.append(headers1)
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

    # Sheet 4: 微信公众号校招推文汇总 (WeWe-RSS + 公开源微信公告)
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

    # Sheet 5: 数据源采集运行日志
    ws5 = wb.create_sheet("5_数据源运行监控")
    ws5.append(["运行时间", "原始抓取条数", "独立在招企业数", "有效在招批次/岗位", "S+A级高匹配企业", "本次新增企业", "各源明细"])
    for r in conn.execute(
        "SELECT run_time, total_raw, active_companies, active_recruitments, high_match_companies, new_companies_today, source_stats_json FROM run_logs ORDER BY id DESC LIMIT 30"
    ):
        ws5.append(list(r))
    style_sheet(ws5, [20, 14, 16, 18, 16, 14, 80])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


DASHBOARD_HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>2027届校招企业情报总库 · 持续自动更新工作台</title>
<style>
  :root {
    --bg: #f8fafc; --card: #ffffff; --text: #0f172a; --muted: #64748b;
    --border: #e2e8f0; --primary: #1d4ed8; --primary-soft: #eff6ff;
    --green: #15803d; --green-bg: #dcfce7; --amber: #b45309; --amber-bg: #fef3c7;
    --red: #b91c1c; --red-bg: #fee2e2;
  }
  * { box-sizing: border-box; }
  body { margin: 0; font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; background: var(--bg); color: var(--text); }
  .wrap { max-width: 1380px; margin: 0 auto; padding: 20px 18px 60px; }
  .hero { background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%); color: #fff; border-radius: 16px; padding: 22px 26px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px; box-shadow: 0 10px 25px rgba(15,23,42,0.12); }
  .hero h1 { margin: 0 0 6px; font-size: 22px; font-weight: 700; }
  .hero p { margin: 0; font-size: 13px; color: #cbd5e1; }
  .hero-actions { display: flex; gap: 8px; flex-wrap: wrap; }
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
  .filters { display: grid; grid-template-columns: 2fr repeat(4, 1fr); gap: 10px; }
  @media (max-width: 920px) { .filters { grid-template-columns: 1fr 1fr; } }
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
  .b-urg { background: var(--red-bg); color: var(--red); }
  .b-new { background: var(--amber-bg); color: var(--amber); }
  .comp-name { font-weight: 700; font-size: 14px; color: #0f172a; margin-bottom: 4px; }
  .roles { color: #334155; max-width: 340px; line-height: 1.45; }
  .sub { font-size: 11px; color: var(--muted); margin-top: 3px; }
  .apply-btn { display: inline-block; background: var(--primary); color: #fff; text-decoration: none; padding: 5px 11px; border-radius: 7px; font-size: 12px; font-weight: 600; white-space: nowrap; }
  .apply-btn:hover { background: #1e40af; }
  .wx-link { display: inline-block; margin-top: 4px; font-size: 11px; color: #059669; text-decoration: none; }
  .pager { display: flex; justify-content: space-between; align-items: center; padding: 12px 16px; font-size: 13px; color: var(--muted); }
  .status-sel { padding: 4px 6px; font-size: 12px; border-radius: 6px; width: auto; }
  .src-bar { font-size: 12px; color: var(--muted); display: flex; flex-wrap: wrap; gap: 10px; margin-top: 8px; }
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div>
      <h1>📡 2027届校招企业情报总库（工科 & 长三角增强版）</h1>
      <p id="metaLine">正在加载数据库快照...</p>
    </div>
    <div class="hero-actions">
      <button class="btn-ghost" onclick="exportProgress()">💾 导出我的投递标记(CSV)</button>
      <label class="btn-ghost">📂 导入标记<input type="file" accept=".json,.csv" style="display:none" onchange="importProgress(event)"/></label>
    </div>
  </div>

  <div class="stats" id="statsGrid"></div>

  <div class="panel">
    <div class="tabs" id="viewTabs">
      <button class="tab active" data-tab="sa">🔥 S+A级工科高匹配</button>
      <button class="tab" data-tab="yrd">📍 长三角在招企业</button>
      <button class="tab" data-tab="urgent">⏰ 21天内截止预警</button>
      <button class="tab" data-tab="new">🆕 本次新发现企业</button>
      <button class="tab" data-tab="all">🏢 全量在招企业总库</button>
      <button class="tab" data-tab="wx">📱 微信公众号校招流</button>
      <button class="tab" data-tab="applied">✅ 我的投递台账</button>
    </div>
    <div class="filters" id="filterBar">
      <input type="text" id="qInput" placeholder="🔍 搜企业名称 / 岗位(如: 视觉、FAE、自动化、半导体、采购) / 城市 / 来源..." oninput="resetAndRender()" />
      <select id="trackSel" onchange="resetAndRender()"><option value="">全部岗位赛道</option></select>
      <select id="indSel" onchange="resetAndRender()"><option value="">全部行业领域</option></select>
      <select id="natSel" onchange="resetAndRender()"><option value="">全部企业性质</option></select>
      <select id="statusFilter" onchange="resetAndRender()">
        <option value="">全部投递状态</option>
        <option value="未投递">仅看未投递</option>
        <option value="待投递">⭐ 待投递收藏</option>
        <option value="已投递">✅ 已投递</option>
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
let currentTab = "sa";
let page = 1;
const PAGE_SIZE = 50;

function getStatus(ckey) { return appMap[ckey] || "未投递"; }
function setStatus(ckey, val) {
  if (val === "未投递") delete appMap[ckey]; else appMap[ckey] = val;
  localStorage.setItem(STORAGE_KEY, JSON.stringify(appMap));
  renderStats();
}

function initFilters() {
  const tracks = [...new Set(D.companies.map(c => c.track).filter(Boolean))];
  const inds = [...new Set(D.companies.map(c => c.ind).filter(Boolean))];
  const nats = [...new Set(D.companies.map(c => c.nat).filter(Boolean))];
  const fill = (id, arr) => {
    const el = document.getElementById(id);
    arr.sort().forEach(v => { const o = document.createElement("option"); o.value = v; o.textContent = v; el.appendChild(o); });
  };
  fill("trackSel", tracks); fill("indSel", inds); fill("natSel", nats);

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
    `最近自动采集更新：${D.meta.updated_at || "-"}（北京时间）｜ 多源交叉去重后共收录 ${D.meta.total_companies || 0} 家在招企业 / ${D.meta.total_recruitments || 0} 个有效批次`;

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
    { num: D.meta.total_companies || 0, lbl: "在招校招企业总数" },
    { num: D.meta.sa_companies || 0, lbl: "🔥 S+A级工科高匹配企业" },
    { num: D.meta.yrd_companies || 0, lbl: "📍 长三角设岗企业" },
    { num: D.meta.urgent_companies || 0, lbl: "⏰ 21天内截止企业" },
    { num: D.meta.wechat_count || 0, lbl: "📱 微信公众号校招线索" },
    { num: appliedCnt, lbl: "✅ 我已标记跟进/投递" }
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
    <th>匹配度</th><th>企业与行业性质</th><th>工作城市</th><th>在招岗位 / 校招项目</th>
    <th>截止预警</th><th>官网网申</th><th>我的投递状态</th>
  </tr>`;

  const trk = document.getElementById("trackSel").value;
  const ind = document.getElementById("indSel").value;
  const nat = document.getElementById("natSel").value;
  const stF = document.getElementById("statusFilter").value;

  let list = D.companies.filter(c => {
    const st = getStatus(c.k);
    if (currentTab === "sa" && c.tier !== "S" && c.tier !== "A") return false;
    if (currentTab === "yrd" && c.reg !== "长三角优先") return false;
    if (currentTab === "urgent" && (c.days === null || c.days < 0 || c.days > 21)) return false;
    if (currentTab === "new" && !c.isNew) return false;
    if (currentTab === "applied" && st === "未投递") return false;
    if (currentTab !== "applied" && st === "忽略") return false;
    if (trk && c.track !== trk) return false;
    if (ind && c.ind !== ind) return false;
    if (nat && c.nat !== nat) return false;
    if (stF && st !== stF) return false;
    if (q && !`${c.name} ${c.ind} ${c.nat} ${c.cities} ${c.roles} ${c.src} ${c.track}`.toLowerCase().includes(q)) return false;
    return true;
  });

  if (currentTab === "urgent") {
    list.sort((a, b) => (a.days ?? 999) - (b.days ?? 999) || b.score - a.score);
  }

  const total = list.length;
  const maxP = Math.max(1, Math.ceil(total / PAGE_SIZE));
  if (page > maxP) page = maxP;
  const slice = list.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  const opts = ["未投递", "待投递", "已投递", "笔试/面试中", "已拿Offer", "忽略"];
  tbody.innerHTML = slice.map(c => {
    const st = getStatus(c.k);
    const dlBadge = (c.days !== null && c.days <= 14)
      ? `<span class="badge b-urg">🔥 剩${c.days}天 (${esc(c.dl)})</span>`
      : (c.dl ? `<span>${esc(c.dl)}</span>` : `<span class="sub">招满为止/详见官网</span>`);
    return `<tr>
      <td style="white-space:nowrap">
        <span class="badge b-${c.tier}">${c.tier}级 · ${c.score}分</span>
        ${c.isNew ? '<br/><span class="badge b-new">新入库</span>' : ''}
      </td>
      <td>
        <div class="comp-name">${esc(c.name)}</div>
        <span class="badge b-B">${esc(c.nat)}</span>
        <span class="badge b-A">${esc(c.ind)}</span>
        <div class="sub">赛道: ${esc(c.track)}</div>
      </td>
      <td style="max-width:170px">
        ${c.reg === '长三角优先' ? '<span class="badge b-yr">长三角</span><br/>' : ''}
        <span>${esc(c.cities)}</span>
      </td>
      <td>
        <div class="roles">${esc(c.roles)}</div>
        <div class="sub">来源: ${esc(c.src)} (${c.cnt}条记录)</div>
      </td>
      <td style="white-space:nowrap">${dlBadge}</td>
      <td style="white-space:nowrap">
        <a class="apply-btn" href="${esc(c.url)}" target="_blank" rel="noopener">直达投递 →</a>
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

function exportProgress() {
  const rows = [["企业Key","企业名称","当前状态","官网链接"]];
  D.companies.forEach(c => {
    const st = getStatus(c.k);
    if (st !== "未投递") rows.push([c.k, c.name, st, c.url]);
  });
  const csv = "\uFEFF" + rows.map(r => r.map(x => `"${String(x||"").replace(/"/g,'""')}"`).join(",")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `我的2027校招投递进度_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
}

function importProgress(ev) {
  const f = ev.target.files[0];
  if (!f) return;
  const reader = new FileReader();
  reader.onload = () => {
    const txt = reader.result;
    txt.split(/\r?\n/).slice(1).forEach(line => {
      const cols = line.split(",").map(s => s.replace(/^"|"$/g, ""));
      if (cols[0] && cols[2]) appMap[cols[0]] = cols[2];
    });
    localStorage.setItem(STORAGE_KEY, JSON.stringify(appMap));
    renderStats(); render();
    alert("投递标记已恢复！");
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


def export_web_dashboard(conn: sqlite3.Connection) -> None:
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
            "sources": json.loads(log_row[5]) if (log_row and log_row[5]) else [],
        },
        "companies": [
            {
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
            }
            for r in companies_rows
        ],
        "wechat": [
            {"date": r[0], "mp": r[1], "comp": r[2], "title": r[3], "url": r[4]}
            for r in wx_rows
        ],
    }

    js_content = "window.CAMPUS_DB_SNAPSHOT = " + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";\n"
    (DOCS_DIR / "jobs_data.js").write_text(js_content, encoding="utf-8")
    (DOCS_DIR / "index.html").write_text(DASHBOARD_HTML, encoding="utf-8")


def main() -> int:
    if not DB_PATH.exists():
        print("❌ 数据库不存在，请先运行 collect.py")
        return 1
    conn = sqlite3.connect(DB_PATH)
    excel_out = EXPORTS_DIR / EXCEL_NAME
    export_excel(conn, excel_out)
    export_web_dashboard(conn)
    conn.close()

    # 若位于本地「校招企业数据库系统/campus-cloud-collector」目录，同步复制一份 Excel 到外层方便随时打开
    outer_dir = ROOT.parent
    if outer_dir.name == "校招企业数据库系统":
        shutil.copy2(excel_out, outer_dir / EXCEL_NAME)

    print(f"📊 已导出 Excel 总库: {excel_out}")
    print(f"🌐 已生成交互式网页看板: {DOCS_DIR / 'index.html'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
