#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
2027届校园招聘企业多源持续采集、归一化去重、工科画像打分与 SQLite 入库引擎
支持：本地 macOS 一键运行 & GitHub Actions 云端 24 小时定时无人值守运行

内置 9 大数据源：
  1. 秋招信库 (Chloe-s-Space / Offer先生 + 北森 zhiye.com + 飞书招聘滚动核验库)
  2. 2027校招广场飞书每日同步库 (HU-eun/campus-recruitment)
  3. 溥江 2027 校招日历直投库 (hanmin6/2027-campus-recruitment-calendar)
  4. 职引 2027 国内名企官网直投库 (476708310zhao-svg/2027-NewGrad-Jobs-China-Global)
  5. 2027 机械/半导体/自动化/机器人硬科技追踪表 (goodstudyaa/2027-mechanical-job-search)
  6. 国聘网校园招聘官方免登录签名接口 (gp-api.iguopin.com, is_graduates=True)
  7. 教育部 24365 国家大学生就业服务平台校招接口 (www.ncss.cn)
  8. 云就业全国高校联盟岗位库与校招简章库 (bysjy.com.cn) + 国资委央企招聘栏 (sasac.gov.cn)
  9. 本地 WeWe-RSS 微信公众号订阅源自动桥接 (127.0.0.1:4000 / WEWE_RSS_URL) + 可选校招雷达 MCP
"""
from __future__ import annotations

import concurrent.futures
import datetime as dt
import hashlib
import hmac
import html
import json
import os
import random
import re
import sqlite3
import string
import sys
import time
from pathlib import Path
from typing import Any
from urllib.parse import urljoin

import requests

ROOT = Path(__file__).resolve().parent.parent
CONFIG_PATH = ROOT / "config" / "profile.json"
DATA_DIR = ROOT / "data"
DB_PATH = DATA_DIR / "campus_jobs.db"

UA = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)

BEIJING_TZ = dt.timezone(dt.timedelta(hours=8))


def now_bj() -> dt.datetime:
    return dt.datetime.now(BEIJING_TZ)


def clean_text(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        val = "、".join(str(x) for x in val if x)
    s = str(val)
    s = re.sub(r"<!\[CDATA\[([\s\S]*?)\]\]>", r"\1", s)
    s = re.sub(r"<[^>]+>", " ", s)
    s = html.unescape(s)
    s = re.sub(r"\*\*|__", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def extract_md_url(cell: str) -> str:
    if not cell:
        return ""
    m = re.search(r"\(<?(https?://[^>\s\)]+)>?\)", cell)
    if m:
        return m.group(1).strip()
    m2 = re.search(r"(https?://[^\s\|<>\"']+)", cell)
    return m2.group(1).strip() if m2 else ""


def normalize_date(raw: Any, today_date: dt.date) -> tuple[str, int | None]:
    """标准化日期为 YYYY-MM-DD，并返回距离今天的剩余天数 days_left（过期为负数）"""
    s = clean_text(raw)
    if not s:
        return "", None
    if any(k in s for k in ("招满", "长期", "常年", "额满", "持续", "不限", "待定", "尽快")):
        return "招满为止", None

    m = re.search(r"(202[5-9])\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", s)
    if m:
        try:
            d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            return d.isoformat(), (d - today_date).days
        except ValueError:
            return s[:20], None

    m2 = re.search(r"(?<!\d)(\d{1,2})\s*[./月-]\s*(\d{1,2})日?(?!\d)", s)
    if m2:
        mo, da = int(m2.group(1)), int(m2.group(2))
        if 1 <= mo <= 12 and 1 <= da <= 31:
            yr = today_date.year
            if today_date.month >= 11 and mo <= 6:
                yr = today_date.year + 1
            try:
                d = dt.date(yr, mo, da)
                return d.isoformat(), (d - today_date).days
            except ValueError:
                pass
    return s[:20], None


COMPANY_STRIP_RE = re.compile(
    r"(\(急招\)|（急招）|🔥|⚡|✨|【[^】]*】|\[[^\]]*\]|"
    r"股份有限公司|有限责任公司|（集团）有限公司|\(集团\)有限公司|集团有限公司|有限公司|"
    r"校园招聘|春季校园招聘|秋季校园招聘|202[678]届.*|校招.*)"
)


def normalize_company_key(name: str) -> str:
    s = clean_text(name)
    s = re.sub(r"^\d+[\.\、\s]+", "", s)
    stripped = COMPANY_STRIP_RE.sub("", s)
    stripped = re.sub(r"[\s·•\-—_()（）<>《》\"'“”]", "", stripped).lower()
    if len(stripped) >= 2:
        return stripped
    fallback = re.sub(r"[\s·•\-—_()（）]", "", s).lower()
    return fallback[:40]


def clean_company_display(name: str) -> str:
    s = clean_text(name)
    s = re.sub(r"^\d+[\.\、\s]+", "", s)
    s = re.sub(r"(🔥|⚡|✨|\(急招\)|（急招）)", "", s).strip()
    m = re.match(r"^\[([^\]]+)\]\([^)]+\)$", s)
    if m:
        s = m.group(1).strip()
    return s[:80]


def classify_org_nature(company: str, raw_nature: str = "") -> str:
    c = f"{company} {raw_nature}"
    if any(k in c for k in ("外企", "外资", "外商", "跨国", "ASML", "博世", "西门子", "施耐德", "大陆集团", "英伟达", "微软", "特斯拉", "AMD", "英飞凌", "德州仪器")):
        return "外资/跨国企业"
    if any(k in c for k in ("研究所", "研究院", "中科院", "科学院", "事业单位", "实验室", "大学", "医院", "设计院")) and "有限公司" not in company:
        return "事业单位/科研院所"
    if any(k in c for k in (
        "央企", "国企", "国有", "中国电科", "中国电子", "航天", "航空工业", "中航", "中船",
        "中车", "中核", "中广核", "国家电网", "南方电网", "三大运营商", "中国移动", "中国电信",
        "中国联通", "中芯国际", "华虹", "中国建筑", "中铁", "中交", "中国能建", "中国电建",
        "中石化", "中石油", "中海油", "华润", "招商局", "国投", "保利", "中国兵器", "银行"
    )):
        return "央国企"
    if any(k in c for k in ("上市", "A股", "港股", "科创板", "股份")):
        return "上市/知名企业"
    return "科技/制造及民企"


def classify_industry(text: str, raw_ind: str = "") -> str:
    t = f"{raw_ind} {text}".lower()
    if any(k in t for k in ("半导体", "集成电路", "芯片", "晶圆", "光刻", "刻蚀", "封测", "微电子", "光电", "存储")):
        return "半导体/集成电路"
    if any(k in t for k in ("机器人", "自动化", "智能制造", "高端装备", "机械", "机电", "工业控制", "plc", "仪器", "激光", "3d打印", "三维")):
        return "机器人/自动化/高端装备"
    if any(k in t for k in ("汽车", "新能源", "自动驾驶", "智驾", "电池", "储能", "光伏", "风电", "车企", "动力")):
        return "汽车/新能源"
    if any(k in t for k in ("医疗器械", "医疗影像", "生物医疗", "联影", "迈瑞", "精密医疗")):
        return "医疗器械/精密仪器"
    if any(k in t for k in ("视觉", "人工智能", "大模型", "算法", "软件", "互联网", "云计算", "大数据", "游戏")) or re.search(r"(?<![a-z])ai(?![a-z])", t):
        return "AI/视觉/互联网软件"
    if any(k in t for k in ("通信", "电子", "硬件", "嵌入式", "物联网", "终端", "消费电子", "手机", "家电")):
        return "通信/电子/智能硬件"
    if any(k in t for k in ("银行", "证券", "基金", "保险", "金融")):
        return "金融/银行"
    return clean_text(raw_ind)[:20] or "综合/制造与其他"


def evaluate_record(raw: dict[str, Any], profile: dict[str, Any], today_date: dt.date) -> dict[str, Any] | None:
    company = clean_company_display(raw.get("company", ""))
    if not company or len(company) < 2 or "筛选前必看" in company:
        return None
    company_key = normalize_company_key(company)
    if not company_key:
        return None

    program_title = clean_text(raw.get("program_title", "")) or "2027届校园招聘"
    roles_text = clean_text(raw.get("roles_text", "")) or program_title
    cities = clean_text(raw.get("cities", "")) or "全国/详见公告"
    cohort = clean_text(raw.get("cohort", "")) or "2027届"
    edu = clean_text(raw.get("education", "")) or "本科/硕士及以上"
    salary = clean_text(raw.get("salary", "")) or "校招定薪/详见官网"
    written_test = clean_text(raw.get("written_test", ""))
    source_name = clean_text(raw.get("source_name", "")) or "公开校招源"
    apply_url = clean_text(raw.get("apply_url", ""))
    announcement_url = clean_text(raw.get("announcement_url", ""))
    desc = clean_text(raw.get("description", ""))

    if not apply_url and announcement_url:
        apply_url = announcement_url
    if not apply_url:
        return None

    # 排除过往届别
    combined_check = f"{program_title} {cohort} {roles_text}"
    if re.search(r"仅限202[345]届|202[345]届校招", combined_check) and "2027" not in combined_check and "2026" not in combined_check:
        return None

    # 截止日期核验（已明确过期的剔除）
    deadline_str, days_left = normalize_date(raw.get("deadline", ""), today_date)
    if days_left is not None and days_left < 0:
        return None

    pub_str, _ = normalize_date(raw.get("publish_date", ""), today_date)
    if not pub_str or pub_str == "招满为止":
        pub_str = today_date.isoformat()

    # 红线排除（仅当该记录只有单一非相关岗位，而非综合校招公告时排除）
    is_broad_campus = any(k in roles_text for k in ("等", "、", ",", "，", "多岗位", "研发类", "技术类", "工程类", "管培", "全职", "校招在招"))
    if not is_broad_campus:
        roles_lower = roles_text.lower()
        for bad in profile.get("exclude_title_keywords", []):
            if bad.lower() in roles_lower:
                return None

    org_nature = classify_org_nature(company, clean_text(raw.get("org_nature", "")))
    industry = classify_industry(f"{company} {roles_text} {desc}", clean_text(raw.get("industry", "")))

    # 地域分级
    pri_cities = profile.get("priority_cities", [])
    hit_pri_cities = [c for c in pri_cities if c in cities]
    if hit_pri_cities:
        region_tag = "长三角优先"
    elif "全国" in cities or "多地" in cities or "中国" in cities:
        region_tag = "全国/多地"
    else:
        region_tag = "其他城市"

    # 赛道匹配与工科打分 (0 - 100)
    full_blob = f"{company} {industry} {program_title} {roles_text} {desc}".lower()
    best_track = "综合校招/待筛选具体岗位"
    best_track_hits: list[str] = []
    max_track_pts = 0

    for track_name, kws in profile.get("target_tracks", {}).items():
        hits = []
        for kw in kws:
            kl = kw.lower()
            if re.fullmatch(r"[a-z0-9]+", kl):
                if re.search(rf"(?<![a-z0-9]){re.escape(kl)}(?![a-z0-9])", full_blob):
                    hits.append(kw)
            elif kl in full_blob:
                hits.append(kw)
        pts = len(hits) * 10
        if pts > max_track_pts:
            max_track_pts = pts
            best_track = track_name
            best_track_hits = hits

    score = 32
    reasons: list[str] = []

    if max_track_pts > 0:
        score += min(34, max_track_pts)
        reasons.append(f"命中【{best_track}】({ '、'.join(best_track_hits[:4]) })")
    elif industry in ("半导体/集成电路", "机器人/自动化/高端装备"):
        score += 12
        reasons.append(f"核心对口行业：{industry}")
    elif industry in ("汽车/新能源", "医疗器械/精密仪器", "通信/电子/智能硬件"):
        score += 8
        reasons.append(f"相关工科行业：{industry}")

    if region_tag == "长三角优先":
        score += 18
        reasons.append(f"长三角地域优先({ '、'.join(hit_pri_cities[:3]) })")
    elif region_tag == "全国/多地":
        score += 4
        reasons.append("全国/多地设岗")

    if industry in ("半导体/集成电路", "机器人/自动化/高端装备"):
        score += 8
    elif industry in ("汽车/新能源", "医疗器械/精密仪器", "通信/电子/智能硬件"):
        score += 5
    elif industry == "AI/视觉/互联网软件" and max_track_pts > 0:
        score += 5

    if org_nature in ("央国企", "外资/跨国企业", "事业单位/科研院所", "上市/知名企业"):
        score += 4
        reasons.append(org_nature)

    if "2027" in f"{cohort} {program_title}":
        score += 3
    if days_left is not None and 0 <= days_left <= 14:
        score += 3
        reasons.append(f"剩{days_left}天截止")

    score = max(25, min(99, score))

    # 生成稳定去重 ID：同一公司 + 相似岗位/项目归并
    role_sig = re.sub(r"[\s·•\-—_()（）]", "", roles_text.lower())[:36]
    rec_id = hashlib.sha1(f"{company_key}|{role_sig}".encode("utf-8")).hexdigest()[:16]

    return {
        "rec_id": rec_id,
        "company_key": company_key,
        "company_name": company,
        "program_title": program_title[:120],
        "roles_text": roles_text[:300],
        "cities": cities[:120],
        "region_tag": region_tag,
        "cohort": cohort[:40],
        "org_nature": org_nature,
        "industry": industry,
        "matched_track": best_track,
        "match_score": score,
        "match_reasons": "；".join(reasons) if reasons else "公开在招校招企业",
        "education": edu[:40],
        "salary": salary[:60],
        "written_test": written_test[:30],
        "publish_date": pub_str,
        "deadline": deadline_str,
        "days_left": days_left,
        "apply_url": apply_url,
        "announcement_url": announcement_url,
        "source_name": source_name,
    }


# ==============================================================================
# 9 大采集适配器
# ==============================================================================

def fetch_source_chloe() -> tuple[str, list[dict[str, Any]], str]:
    """数据源 1: 秋招信库 (Offer先生 + 北森/飞书招聘核验库)"""
    items: list[dict[str, Any]] = []
    try:
        r = requests.get("https://jobs.adenxie.com.cn/jobs.json", headers={"User-Agent": UA}, timeout=20)
        r.raise_for_status()
        data = r.json()
        for j in data.get("jobs", []):
            apply_u = j.get("applyUrl") or j.get("sourceUrl") or j.get("announcementUrl") or ""
            items.append({
                "company": j.get("company", ""),
                "program_title": j.get("program") or j.get("batch") or "2027届校园招聘",
                "roles_text": j.get("title", ""),
                "cities": "、".join(j.get("cities") or []),
                "cohort": j.get("cohort") or "2027届",
                "industry": j.get("industry") or "",
                "publish_date": (j.get("updatedAt") or "")[:10],
                "deadline": j.get("deadline") or "",
                "apply_url": apply_u,
                "announcement_url": j.get("announcementUrl") or "",
                "source_name": "秋招信库(北森/飞书核验)",
            })
        return "秋招信库(Offer先生+北森/飞书核验)", items, "ok"
    except Exception as e:
        return "秋招信库(Offer先生+北森/飞书核验)", items, f"error: {e}"


def fetch_source_hueun() -> tuple[str, list[dict[str, Any]], str]:
    """数据源 2: 2027校招飞书多维表同步广场 (HU-eun/campus-recruitment)"""
    items: list[dict[str, Any]] = []
    url = "https://raw.githubusercontent.com/HU-eun/campus-recruitment/HEAD/data/all-data.js"
    try:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=25)
        r.raise_for_status()
        txt = r.text
        l_idx = txt.find("[")
        if l_idx == -1:
            raise ValueError("JSON array not found in all-data.js")
        arr, _ = json.JSONDecoder().raw_decode(txt, l_idx)
        for row in arr:
            comp = clean_text(row.get("公司名称"))
            if not comp or "筛选前必看" in comp:
                continue
            cohorts = clean_text(row.get("招聘对象"))
            if cohorts and not any(k in cohorts for k in ("2027", "2026", "27", "26", "实习", "应届")):
                continue
            items.append({
                "company": comp,
                "program_title": clean_text(row.get("批次")) or "2027届校招/实习",
                "roles_text": clean_text(row.get("招聘岗位")),
                "cities": clean_text(row.get("工作地点")) or clean_text(row.get("工作地点文本")),
                "cohort": cohorts or "2027届",
                "org_nature": clean_text(row.get("企业性质")),
                "industry": clean_text(row.get("行业大类")),
                "written_test": clean_text(row.get("是否需要笔试")),
                "publish_date": clean_text(row.get("更新时间")),
                "deadline": clean_text(row.get("截止时间")),
                "apply_url": clean_text(row.get("投递方式")) or clean_text(row.get("官方公告")),
                "announcement_url": clean_text(row.get("官方公告")),
                "source_name": "飞书2027校招同步广场",
            })
        return "飞书2027校招同步广场(HU-eun)", items, "ok"
    except Exception as e:
        return "飞书2027校招同步广场(HU-eun)", items, f"error: {e}"


def _parse_markdown_tables(md_text: str, source_label: str) -> list[dict[str, Any]]:
    """通用表头感知型 Markdown 校招表格解析器"""
    results: list[dict[str, Any]] = []
    lines = md_text.splitlines()
    headers: list[str] = []
    for line in lines:
        s = line.strip()
        if not s.startswith("|") or s.count("|") < 3:
            headers = []
            continue
        cells = [c.strip() for c in s.strip("|").split("|")]
        if all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
            continue
        if not headers:
            if any(any(k in c for k in ("企业", "公司")) for c in cells):
                headers = cells
            continue

        row_map = {headers[i]: cells[i] for i in range(min(len(headers), len(cells)))}
        company = ""
        roles = ""
        batch = ""
        cities = ""
        deadline = ""
        salary = ""
        industry = ""
        apply_url = ""

        for h, val in row_map.items():
            u = extract_md_url(val)
            if any(k in h for k in ("企业", "公司")):
                company = val
                if u and not apply_url:
                    apply_url = u
            elif any(k in h for k in ("官网", "直投", "投递", "链接", "入口")):
                if u:
                    apply_url = u
            elif any(k in h for k in ("岗位", "方向", "职位")):
                roles = val
            elif any(k in h for k in ("批次", "项目")):
                batch = val
            elif any(k in h for k in ("城市", "地点", "市场")):
                cities = val
            elif "截止" in h:
                deadline = val
            elif any(k in h for k in ("薪", "待遇", "总包")):
                salary = val
            elif any(k in h for k in ("行业", "赛道")):
                industry = val

        if not apply_url:
            for val in cells:
                u = extract_md_url(val)
                if u:
                    apply_url = u
                    break

        if company and apply_url:
            # 若批次列里带了日期（如 "2027 届校园招聘 · 2026-12-31"），辅助提取截止日
            if not deadline and "202" in batch:
                m_dl = re.search(r"(202[678]-\d{2}-\d{2})", batch)
                if m_dl and ("截止" in md_text[:300] or "截止" in batch):
                    deadline = m_dl.group(1)
            results.append({
                "company": company,
                "program_title": clean_text(batch) or "2027届官网直投",
                "roles_text": clean_text(roles) or clean_text(batch) or "2027届校园招聘",
                "cities": clean_text(cities),
                "industry": clean_text(industry),
                "salary": clean_text(salary),
                "deadline": clean_text(deadline),
                "apply_url": apply_url,
                "source_name": source_label,
            })
    return results


def fetch_source_markdown_repos() -> tuple[str, list[dict[str, Any]], str]:
    """数据源 3/4/5: 溥江校招日历 + 职引直投库 + 2027机械/半导体/自动化投递指南"""
    repos = [
        ("溥江2027校招日历", "https://raw.githubusercontent.com/hanmin6/2027-campus-recruitment-calendar/HEAD/README.md"),
        ("职引2027官网直投库", "https://raw.githubusercontent.com/476708310zhao-svg/2027-NewGrad-Jobs-China-Global/HEAD/docs/domestic.md"),
        ("2027工科硬科技校招表", "https://raw.githubusercontent.com/goodstudyaa/2027-mechanical-job-search/HEAD/2027%E6%9C%BA%E6%A2%B0%E4%B8%93%E4%B8%9A%E6%A0%A1%E6%8B%9B%E6%8A%95%E9%80%92%E6%8C%87%E5%8D%97.md"),
    ]
    all_items: list[dict[str, Any]] = []
    errs: list[str] = []
    for label, url in repos:
        try:
            r = requests.get(url, headers={"User-Agent": UA}, timeout=18)
            r.raise_for_status()
            parsed = _parse_markdown_tables(r.text, label)
            all_items.extend(parsed)
        except Exception as e:
            errs.append(f"{label}:{e}")
    status = "ok" if not errs else ("partial: " + "; ".join(errs) if all_items else "error: " + "; ".join(errs))
    return "GitHub三大直投名录(溥江+职引+工科硬科技)", all_items, status


def _igp_headers(method: str, path: str) -> dict[str, str]:
    mb = "cu4&dYe*feF8t$E9m"
    ts = int(time.time())
    nonce = "".join(random.choices(string.ascii_lowercase + string.digits, k=8))
    joined = "|".join([str(ts), nonce, method.upper(), path, "pc"])
    day = dt.datetime.fromtimestamp(ts).strftime("%Y%m%d")
    inner = hmac.new(mb.encode(), f"{day}:{ts // 180}".encode(), hashlib.sha256).hexdigest()
    sign = hmac.new(inner.encode(), joined.encode(), hashlib.sha256).hexdigest()
    return {
        "User-Agent": UA,
        "Content-Type": "application/json",
        "Accept": "application/json",
        "Origin": "https://www.iguopin.com",
        "Referer": "https://www.iguopin.com/job",
        "Device": "pc",
        "Version": "5.2.300",
        "Subsite": "iguopin",
        "Sign": sign,
        "T": str(ts),
        "Nonce": nonce,
    }


def fetch_source_iguopin(keywords: list[str]) -> tuple[str, list[dict[str, Any]], str]:
    """数据源 6: 国聘网官方校招免登录 API (央国企+科研院所主力)"""
    items: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    path = "/api/jobs/v3/list"
    ok_cnt = 0
    for kw in keywords[:14]:
        try:
            payload = json.dumps({
                "search": {
                    "page": 1,
                    "page_size": 25,
                    "keyword": kw,
                    "with_offline": True,
                    "is_graduates": True,
                }
            }).encode("utf-8")
            r = requests.post(
                "https://gp-api.iguopin.com" + path,
                data=payload,
                headers=_igp_headers("POST", path),
                timeout=12,
            )
            if r.status_code != 200:
                continue
            data = (r.json() or {}).get("data") or {}
            rows = data.get("list") or data.get("rows") or []
            ok_cnt += 1
            for row in rows:
                jid = str(row.get("job_id") or row.get("id") or "")
                if not jid or jid in seen_ids:
                    continue
                if not (row.get("is_graduates") is True or "校园" in str(row.get("recruitment_type_cn", "")) or "应届" in str(row.get("experience_cn", ""))):
                    continue
                seen_ids.add(jid)
                dists = row.get("district_list") or []
                cities = [str(d.get("area_cn", "")).replace("中国-", "") for d in dists if isinstance(d, dict) and d.get("area_cn")]
                lo, hi = row.get("min_wage"), row.get("max_wage")
                unit = row.get("wage_unit_cn") or "元/月"
                sal = f"{lo}-{hi}{unit}" if (lo and hi) else "校招定薪"
                items.append({
                    "company": row.get("company_name") or "",
                    "program_title": "国聘网2027校园招聘",
                    "roles_text": row.get("job_name") or "",
                    "cities": "、".join(cities[:4]) or clean_text(row.get("address")),
                    "cohort": "2027届应届生",
                    "org_nature": "央国企",
                    "industry": clean_text(row.get("industry_cn")),
                    "education": clean_text(row.get("education_cn")),
                    "salary": sal,
                    "publish_date": str(row.get("refresh_time") or row.get("start_time") or "")[:10],
                    "deadline": str(row.get("end_time") or "")[:10],
                    "description": clean_text(row.get("contents"))[:400],
                    "apply_url": f"https://www.iguopin.com/job-detail?id={jid}",
                    "source_name": "国聘网官方校招",
                })
            time.sleep(0.35)
        except Exception:
            continue
    status = "ok" if ok_cnt > 0 else "warning: 0 queries succeeded"
    return "国聘网官方校招API(央国企/院所)", items, status


def fetch_source_ncss(keywords: list[str]) -> tuple[str, list[dict[str, Any]], str]:
    """数据源 7: 教育部 24365 国家大学生就业服务平台"""
    items: list[dict[str, Any]] = []
    seen: set[str] = set()
    ok_cnt = 0
    for kw in keywords[:12]:
        try:
            r = requests.get(
                "https://www.ncss.cn/student/jobs/jobslist/ajax/",
                params={"jobName": kw, "limit": 25, "offset": 1},
                headers={"User-Agent": UA, "Referer": "https://www.ncss.cn/student/jobs/index.html"},
                timeout=10,
            )
            if r.status_code != 200:
                continue
            rows = ((r.json() or {}).get("data") or {}).get("list") or []
            ok_cnt += 1
            for row in rows:
                jid = str(row.get("jobId") or "")
                if not jid or jid in seen:
                    continue
                seen.add(jid)
                ts = row.get("updateDate") or row.get("publishDate")
                pub = ""
                if ts:
                    try:
                        pub = dt.datetime.fromtimestamp(int(ts) / 1000, BEIJING_TZ).strftime("%Y-%m-%d")
                    except Exception:
                        pub = ""
                lo, hi = row.get("lowMonthPay"), row.get("highMonthPay")
                sal = f"{lo}-{hi}K/月" if (lo or hi) else "详见24365官网"
                items.append({
                    "company": row.get("recName") or "",
                    "program_title": f"教育部24365校招 ({row.get('sourcesNameCh') or '官方认证'})",
                    "roles_text": row.get("jobName") or "",
                    "cities": row.get("areaCodeName") or "全国",
                    "cohort": "2027届校招",
                    "org_nature": row.get("recProperty") or "",
                    "education": row.get("degreeName") or "",
                    "salary": sal,
                    "publish_date": pub,
                    "description": clean_text(row.get("major")),
                    "apply_url": f"https://www.ncss.cn/student/jobs/{jid}/detail.html",
                    "source_name": "国家24365大学生就业平台",
                })
            time.sleep(0.2)
        except Exception:
            continue
    status = "ok" if ok_cnt > 0 else "warning: ncss unreachable or login-gated"
    return "教育部24365大学生就业平台", items, status


def fetch_source_universities_and_sasac(keywords: list[str]) -> tuple[str, list[dict[str, Any]], str]:
    """数据源 8: 云就业全国高校联盟岗位与简章库 + 长三角高校91job + 国资委央企专栏"""
    items: list[dict[str, Any]] = []
    seen: set[str] = set()
    ok_cnt = 0

    # 8a. 云就业高校联盟 (岗位库 + 在线招聘简章)
    for kw in keywords[:12]:
        try:
            r = requests.get(
                "https://ncwu.bysjy.com.cn/module/getjobs",
                params={"keyword": kw, "start": 0, "count": 25},
                headers={"User-Agent": UA},
                timeout=9,
            )
            if r.status_code == 200:
                ok_cnt += 1
                for row in (r.json() or {}).get("data") or []:
                    pid = str(row.get("publish_id") or "")
                    if not pid or row.get("overdue") or f"j-{pid}" in seen:
                        continue
                    seen.add(f"j-{pid}")
                    items.append({
                        "company": row.get("company_name") or "",
                        "program_title": "高校云就业联盟校招",
                        "roles_text": row.get("job_name") or "",
                        "cities": row.get("city_name") or "",
                        "org_nature": row.get("company_property") or "",
                        "industry": row.get("industry_category") or "",
                        "education": row.get("degree_require") or "",
                        "salary": row.get("salary") or "",
                        "publish_date": str(row.get("publish_time") or "")[:10],
                        "deadline": str(row.get("end_time") or "")[:10],
                        "description": clean_text(row.get("about_major")),
                        "apply_url": f"https://ncwu.bysjy.com.cn/detail/job?id={pid}",
                        "source_name": "云就业全国高校联盟",
                    })
        except Exception:
            pass

        try:
            r2 = requests.get(
                "https://ncwu.bysjy.com.cn/module/getonlines",
                params={"keyword": kw, "start": 0, "count": 15},
                headers={"User-Agent": UA},
                timeout=9,
            )
            if r2.status_code == 200:
                ok_cnt += 1
                for row in (r2.json() or {}).get("data") or []:
                    rid = str(row.get("recruitment_id") or "")
                    if not rid or f"o-{rid}" in seen:
                        continue
                    seen.add(f"o-{rid}")
                    items.append({
                        "company": row.get("company_name") or "",
                        "program_title": clean_text(row.get("title")) or "高校在线招聘简章",
                        "roles_text": clean_text(row.get("job_recruitment")) or clean_text(row.get("title")),
                        "cities": clean_text(row.get("work_city")),
                        "publish_date": str(row.get("create_time") or "")[:10],
                        "description": clean_text(row.get("professionals")),
                        "apply_url": f"https://ncwu.bysjy.com.cn/detail/online?id={rid}",
                        "source_name": "高校就业网招聘简章",
                    })
        except Exception:
            pass
        time.sleep(0.15)

    # 8b. 国务院国资委央企招聘公告栏
    try:
        sasac_url = "http://www.sasac.gov.cn/n2588035/n2588325/n2588350/index.html"
        rs = requests.get(sasac_url, headers={"User-Agent": UA}, timeout=9)
        if rs.status_code == 200:
            rs.encoding = rs.apparent_encoding or "utf-8"
            ok_cnt += 1
            for href, title in re.findall(r'<a[^>]+href="([^"]+content\.html)"[^>]*title="([^"]+)"', rs.text):
                t = clean_text(title)
                if not any(k in t for k in ("2027", "校招", "校园", "应届", "毕业生")):
                    continue
                comp = re.sub(r"(202\d.*|校园招聘.*|公开招聘.*|招聘.*)$", "", t).strip() or t[:16]
                items.append({
                    "company": comp,
                    "program_title": t,
                    "roles_text": t,
                    "cities": "全国/多地",
                    "org_nature": "央国企",
                    "apply_url": urljoin(sasac_url, href),
                    "source_name": "国务院国资委央企专栏",
                })
    except Exception:
        pass

    status = "ok" if ok_cnt > 0 else "warning: 0 university endpoints responded"
    return "高校就业联盟+国资委央企专栏", items, status


def fetch_source_wewe_rss_and_mcp(
    profile: dict[str, Any], conn: sqlite3.Connection
) -> tuple[str, list[dict[str, Any]], str]:
    """数据源 9: 本地 WeWe-RSS 微信公众号订阅流自动解析 + 可选 XJRadar API"""
    items: list[dict[str, Any]] = []
    notes: list[str] = []

    wewe_cfg = profile.get("wewe_rss", {})
    base_url = os.environ.get("WEWE_RSS_URL", wewe_cfg.get("base_url", "http://127.0.0.1:4000")).rstrip("/")
    inc_re = re.compile(wewe_cfg.get("include_regex", "校招|春招|秋招|补录|2027|应届|实习|宣讲|招聘"), re.I)
    exc_re = re.compile(wewe_cfg.get("exclude_regex", "仅限社招"), re.I)

    try:
        r = requests.get(f"{base_url}/feeds/all.json?limit=200", timeout=3.5)
        if r.status_code == 200:
            feed = r.json()
            entries = feed.get("items") or []
            wx_count = 0
            cur = conn.cursor()
            for ent in entries:
                title = clean_text(ent.get("title"))
                link = clean_text(ent.get("url") or ent.get("id"))
                content_html = ent.get("content_html") or ent.get("summary") or ""
                content_txt = clean_text(content_html)
                mp_name = clean_text((ent.get("author") or {}).get("name") or feed.get("title") or "微信公众号")
                pub_date = clean_text(ent.get("date_published") or "")[:10]

                if not title or not link:
                    continue
                if not inc_re.search(f"{title} {content_txt[:200]}") or exc_re.search(title):
                    continue

                # 从公众号标题提取企业名（例如 "【海康威视招聘】2027届春招正式启动！" 或 "中微公司2027校园招聘"）
                comp_guess = re.sub(r"招聘$", "", mp_name) if "招聘" in mp_name else ""
                if not comp_guess or comp_guess in ("Offer先生", "应届生求职网", "大同学吧", "国聘", "牛客网", "微信公众号"):
                    m_c = re.match(r"^(?:【([^】]{2,20})】|([^｜|:：！!，,\s]{2,18}?)(?:202[678]|春招|秋招|校园招聘|校招|补录|空中宣讲))", title)
                    comp_guess = (m_c.group(1) or m_c.group(2)) if m_c else mp_name

                # 提取正文中的官网网申直链（若有），否则直接用微信推文链接作为直达入口
                ext_urls = [
                    u for u in re.findall(r"https?://[a-zA-Z0-9._/\-?=&%]+", content_html)
                    if not any(skip in u for skip in ("mmbiz.qpic.cn", "wx.qlogo.cn", "res.wx.qq.com", "w3.org"))
                ]
                apply_u = ext_urls[0] if ext_urls else link

                art_id = hashlib.sha1(link.encode("utf-8")).hexdigest()[:16]
                cur.execute(
                    """
                    INSERT OR REPLACE INTO wechat_articles
                    (article_id, mp_name, title, url, publish_date, extracted_companies, fetched_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (art_id, mp_name, title, link, pub_date, comp_guess, now_bj().isoformat()),
                )
                items.append({
                    "company": comp_guess,
                    "program_title": title,
                    "roles_text": title,
                    "cities": content_txt[:80],
                    "publish_date": pub_date,
                    "description": content_txt[:400],
                    "apply_url": apply_u,
                    "announcement_url": link,
                    "source_name": f"微信公众号({mp_name})",
                })
                wx_count += 1
            conn.commit()
            notes.append(f"WeWe-RSS已接入({wx_count}篇校招推文)")
        else:
            notes.append(f"WeWe-RSS HTTP {r.status_code}")
    except Exception:
        notes.append("WeWe-RSS未启动(云端或未开4000端口自动跳过)")

    # 可选：若配置了 XJRADAR_API_KEY，则同步拉取央国企校招雷达 MCP
    xj_key = os.environ.get("XJRADAR_API_KEY", "").strip()
    if xj_key:
        xj_cnt = 0
        for city in ["上海", "江苏", "浙江", None]:
            try:
                r = requests.post(
                    "https://mcp.xjradar.com/mcp",
                    headers={
                        "Content-Type": "application/json",
                        "Accept": "application/json, text/event-stream",
                        "X-API-Key": xj_key,
                    },
                    json={
                        "jsonrpc": "2.0",
                        "id": 10,
                        "method": "tools/call",
                        "params": {
                            "name": "search_jobs",
                            "arguments": {"city": city, "only_open": True, "limit": 50},
                        },
                    },
                    timeout=10,
                )
                for line in r.text.splitlines():
                    if line.startswith("data:"):
                        payload = json.loads(line[5:].strip())
                        sc = ((payload.get("result") or {}).get("structuredContent")) or {}
                        for row in sc.get("items") or sc.get("jobs") or []:
                            items.append({
                                "company": row.get("company") or row.get("org_name") or "",
                                "program_title": row.get("title") or "央国企校招",
                                "roles_text": row.get("title") or "",
                                "cities": row.get("city") or "",
                                "org_nature": row.get("org_nature") or "央国企",
                                "deadline": row.get("deadline") or "",
                                "apply_url": row.get("source_url") or "",
                                "source_name": "校招雷达央国企MCP",
                            })
                            xj_cnt += 1
            except Exception:
                pass
        notes.append(f"校招雷达MCP({xj_cnt}条)")

    return "微信公众号(WeWe-RSS)+扩展源", items, " | ".join(notes)


# ==============================================================================
# SQLite 初始化与增量归并入库
# ==============================================================================

def init_db(conn: sqlite3.Connection) -> None:
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS companies (
            company_key TEXT PRIMARY KEY,
            company_name TEXT NOT NULL,
            org_nature TEXT,
            industry TEXT,
            cities TEXT,
            region_tag TEXT,
            official_portal TEXT,
            best_track TEXT,
            best_score INTEGER DEFAULT 0,
            tier TEXT DEFAULT 'B',
            active_job_count INTEGER DEFAULT 0,
            nearest_deadline TEXT,
            min_days_left INTEGER,
            sources_csv TEXT,
            sample_roles TEXT,
            first_seen_date TEXT,
            last_seen_date TEXT,
            is_new_today INTEGER DEFAULT 0,
            hr_email TEXT DEFAULT '',
            referral_code TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS recruitments (
            rec_id TEXT PRIMARY KEY,
            company_key TEXT NOT NULL,
            company_name TEXT NOT NULL,
            program_title TEXT,
            roles_text TEXT,
            cities TEXT,
            region_tag TEXT,
            cohort TEXT,
            org_nature TEXT,
            industry TEXT,
            matched_track TEXT,
            match_score INTEGER DEFAULT 0,
            match_reasons TEXT,
            education TEXT,
            salary TEXT,
            written_test TEXT,
            publish_date TEXT,
            deadline TEXT,
            days_left INTEGER,
            apply_url TEXT,
            announcement_url TEXT,
            source_name TEXT,
            is_active INTEGER DEFAULT 1,
            is_new_today INTEGER DEFAULT 0,
            first_seen_date TEXT,
            updated_at TEXT
        );

        CREATE INDEX IF NOT EXISTS idx_rec_company ON recruitments(company_key);
        CREATE INDEX IF NOT EXISTS idx_rec_score ON recruitments(match_score DESC);

        CREATE TABLE IF NOT EXISTS applications (
            company_key TEXT PRIMARY KEY,
            status TEXT DEFAULT '未投递',
            season_tag TEXT DEFAULT '',
            applied_role TEXT DEFAULT '',
            resume_version TEXT DEFAULT '',
            applied_date TEXT DEFAULT '',
            cooldown_until TEXT DEFAULT '',
            reopen_on_spring INTEGER DEFAULT 1,
            referral_code TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            updated_at TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS wechat_articles (
            article_id TEXT PRIMARY KEY,
            mp_name TEXT,
            title TEXT,
            url TEXT,
            publish_date TEXT,
            extracted_companies TEXT,
            fetched_at TEXT
        );

        CREATE TABLE IF NOT EXISTS run_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            run_time TEXT,
            total_raw INTEGER,
            active_companies INTEGER,
            active_recruitments INTEGER,
            high_match_companies INTEGER,
            new_companies_today INTEGER,
            source_stats_json TEXT
        );
        """
    )
    # 平滑升级既有 SQLite 表结构，绝不丢失历史字段
    comp_cols = {r[1] for r in conn.execute("PRAGMA table_info(companies)").fetchall()}
    for col_name, col_def in [("hr_email", "TEXT DEFAULT ''"), ("referral_code", "TEXT DEFAULT ''")]:
        if col_name not in comp_cols:
            conn.execute(f"ALTER TABLE companies ADD COLUMN {col_name} {col_def}")

    app_cols = {r[1] for r in conn.execute("PRAGMA table_info(applications)").fetchall()}
    for col_name, col_def in [
        ("season_tag", "TEXT DEFAULT ''"),
        ("cooldown_until", "TEXT DEFAULT ''"),
        ("reopen_on_spring", "INTEGER DEFAULT 1"),
        ("referral_code", "TEXT DEFAULT ''"),
    ]:
        if col_name not in app_cols:
            conn.execute(f"ALTER TABLE applications ADD COLUMN {col_name} {col_def}")

    conn.commit()


SPRING_BATCH_RE = re.compile(r"(2027|27届).{0,10}(春招|春季|春补)|(春招|春季校园招聘|春季校招|春季补录|春补)")


def auto_reopen_spring_applications(conn: sqlite3.Connection, today_str: str) -> int:
    """
    阶段性冷却与 2027 春招自动重开引擎：
      - 秋招已投或秋招暂休的企业并非永久锁死（reopen_on_spring = 1）。
      - 触发条件 A（任意日期实时触发）：采集器抓到了该企业晚于秋招投递日新发布的「2027春招/春季补录」在招公告；
      - 触发条件 B（春招季到期触发）：当前日期 >= cooldown_until（默认 2027-02-15）且该企业在主库有最新活跃在招校招岗位。
      满足任一条件即自动将状态切换为「🌸春招新开(可二刷)」，重新纳入 Muse 待投供给池！
    """
    cur = conn.cursor()
    candidates = cur.execute(
        """
        SELECT a.company_key, a.status, a.applied_date, a.cooldown_until, a.notes
        FROM applications a
        WHERE COALESCE(a.reopen_on_spring, 1) = 1
          AND a.status IN ('⏸️本季已投(27春招重开)', '⏳秋招暂休(蹲27春招)', '已投递')
        """
    ).fetchall()

    unlocked = 0
    now_iso = now_bj().strftime("%Y-%m-%d %H:%M:%S")

    for ckey, st, app_date, cooldown_until, notes in candidates:
        base_date = app_date if (app_date and app_date.startswith("202")) else "2026-12-31"
        cd_date = cooldown_until if (cooldown_until and cooldown_until.startswith("202")) else "2027-02-15"

        recs = cur.execute(
            """
            SELECT program_title, roles_text, publish_date, updated_at
            FROM recruitments
            WHERE company_key = ? AND is_active = 1
            """,
            (ckey,),
        ).fetchall()
        if not recs:
            continue

        spring_hit_title = ""
        for p_title, r_text, pub_date, _ in recs:
            blob = f"{p_title or ''} {r_text or ''}"
            if SPRING_BATCH_RE.search(blob) and (pub_date or "") > base_date:
                spring_hit_title = (p_title or r_text or "2027春招新批次")[:40]
                break

        season_expired_reopen = (
            today_str >= cd_date
            and any((r[2] or "") >= cd_date for r in recs)
        )

        if spring_hit_title or season_expired_reopen:
            reason = f"检测到新发春招批次({spring_hit_title})" if spring_hit_title else f"春招季冷却期满({cd_date})且有新活跃岗"
            new_note = f"[🌸{today_str}自动解锁:{reason}] {notes or ''}".strip()[:240]
            cur.execute(
                """
                UPDATE applications
                SET status = '🌸春招新开(可二刷)', updated_at = ?, notes = ?
                WHERE company_key = ?
                """,
                (now_iso, new_note, ckey),
            )
            unlocked += 1

    if unlocked:
        conn.commit()
    return unlocked


def score_to_tier(score: int) -> str:
    if score >= 78:
        return "S"
    if score >= 66:
        return "A"
    if score >= 50:
        return "B"
    return "C"


def main() -> int:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    profile = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    now = now_bj()
    today_date = now.date()
    today_str = today_date.isoformat()

    conn = sqlite3.connect(DB_PATH)
    init_db(conn)

    # 读取已有企业 key 集合，用于准确识别「今日首次新发现企业」
    existing_companies: dict[str, str] = dict(
        conn.execute("SELECT company_key, first_seen_date FROM companies").fetchall()
    )
    existing_recs: dict[str, str] = dict(
        conn.execute("SELECT rec_id, first_seen_date FROM recruitments").fetchall()
    )

    api_keywords = profile.get("search_keywords_api", [])
    print(f"🚀 [{now.strftime('%Y-%m-%d %H:%M:%S')}] 开始执行 2027 校招多源并发采集...")

    source_stats: list[dict[str, Any]] = []
    raw_pool: list[dict[str, Any]] = []

    # 并发抓取网络公开源
    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
        futures = [
            pool.submit(fetch_source_chloe),
            pool.submit(fetch_source_hueun),
            pool.submit(fetch_source_markdown_repos),
            pool.submit(fetch_source_iguopin, api_keywords),
            pool.submit(fetch_source_ncss, api_keywords),
            pool.submit(fetch_source_universities_and_sasac, api_keywords),
        ]
        for fut in concurrent.futures.as_completed(futures):
            s_name, items, st = fut.result()
            print(f"  ✓ {s_name}: 抓回 {len(items)} 条 ({st})")
            source_stats.append({"source": s_name, "fetched": len(items), "status": st})
            raw_pool.extend(items)

    # 本地 WeWe-RSS + 扩展源（传入 SQLite 连接直接持久化微信推文）
    s_wx, wx_items, st_wx = fetch_source_wewe_rss_and_mcp(profile, conn)
    print(f"  ✓ {s_wx}: 抓回 {len(wx_items)} 条 ({st_wx})")
    source_stats.append({"source": s_wx, "fetched": len(wx_items), "status": st_wx})
    raw_pool.extend(wx_items)

    # 顺带提取公开源中附带的微信公众号推文链接 (mp.weixin.qq.com) 存入 wechat_articles 方便集中查阅
    cur = conn.cursor()
    for r_item in raw_pool:
        ann = clean_text(r_item.get("announcement_url", ""))
        app = clean_text(r_item.get("apply_url", ""))
        wx_u = ann if "mp.weixin.qq.com" in ann else (app if "mp.weixin.qq.com" in app else "")
        if wx_u:
            aid = hashlib.sha1(wx_u.encode("utf-8")).hexdigest()[:16]
            cur.execute(
                """
                INSERT OR IGNORE INTO wechat_articles
                (article_id, mp_name, title, url, publish_date, extracted_companies, fetched_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    aid,
                    clean_company_display(r_item.get("company", "")) + "(校招推文)",
                    clean_text(r_item.get("program_title")) or clean_text(r_item.get("roles_text")),
                    wx_u,
                    clean_text(r_item.get("publish_date"))[:10] or today_str,
                    clean_company_display(r_item.get("company", "")),
                    now.isoformat(),
                ),
            )

    # 清洗、打分、去重合并
    dedup_recs: dict[str, dict[str, Any]] = {}
    for raw in raw_pool:
        ev = evaluate_record(raw, profile, today_date)
        if not ev:
            continue
        rid = ev["rec_id"]
        prev = dedup_recs.get(rid)
        if not prev:
            dedup_recs[rid] = ev
        else:
            # 保留分数更高、带明确截止日期或非微信直投官网链接的版本
            if ev["match_score"] > prev["match_score"]:
                prev["match_score"] = ev["match_score"]
                prev["matched_track"] = ev["matched_track"]
                prev["match_reasons"] = ev["match_reasons"]
            if not prev["deadline"] and ev["deadline"]:
                prev["deadline"] = ev["deadline"]
                prev["days_left"] = ev["days_left"]
            if "mp.weixin.qq.com" in prev["apply_url"] and "mp.weixin.qq.com" not in ev["apply_url"]:
                prev["announcement_url"] = prev["announcement_url"] or prev["apply_url"]
                prev["apply_url"] = ev["apply_url"]
            if ev["source_name"] not in prev["source_name"]:
                prev["source_name"] = f"{prev['source_name']}, {ev['source_name']}"[:120]

    # 先将历史超过截止日的记录置为 inactive
    cur.execute("UPDATE recruitments SET is_active = 0 WHERE deadline LIKE '202%' AND deadline < ?", (today_str,))

    # 写入 recruitments
    now_iso = now.strftime("%Y-%m-%d %H:%M:%S")
    for rid, rec in dedup_recs.items():
        first_seen = existing_recs.get(rid, today_str)
        is_new = 1 if first_seen == today_str and rid not in existing_recs else 0
        cur.execute(
            """
            INSERT OR REPLACE INTO recruitments (
                rec_id, company_key, company_name, program_title, roles_text,
                cities, region_tag, cohort, org_nature, industry,
                matched_track, match_score, match_reasons, education, salary,
                written_test, publish_date, deadline, days_left, apply_url,
                announcement_url, source_name, is_active, is_new_today,
                first_seen_date, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?)
            """,
            (
                rid, rec["company_key"], rec["company_name"], rec["program_title"], rec["roles_text"],
                rec["cities"], rec["region_tag"], rec["cohort"], rec["org_nature"], rec["industry"],
                rec["matched_track"], rec["match_score"], rec["match_reasons"], rec["education"], rec["salary"],
                rec["written_test"], rec["publish_date"], rec["deadline"], rec["days_left"], rec["apply_url"],
                rec["announcement_url"], rec["source_name"], is_new,
                first_seen, now_iso,
            ),
        )

    # 聚合更新 companies 主表（按企业归一化归并所有在招岗位）
    active_rows = cur.execute(
        """
        SELECT company_key, company_name, org_nature, industry, cities, region_tag,
               matched_track, match_score, deadline, days_left, apply_url, source_name, roles_text
        FROM recruitments
        WHERE is_active = 1
        ORDER BY match_score DESC
        """
    ).fetchall()

    comp_groups: dict[str, list[sqlite3.Row | tuple]] = {}
    for row in active_rows:
        comp_groups.setdefault(row[0], []).append(row)

    new_company_cnt = 0
    high_match_cnt = 0

    for ckey, rows in comp_groups.items():
        top = rows[0]
        # 选最长且规范的企业全称
        best_name = max((r[1] for r in rows), key=lambda x: len(x) if len(x) <= 28 else 0) or top[1]
        org_nature = top[2]
        industry = next((r[3] for r in rows if r[3] and "综合" not in r[3]), top[3])

        city_tokens: list[str] = []
        for r in rows:
            for tok in re.split(r"[、,，/\s]+", r[4] or ""):
                tok = tok.strip()
                if tok and tok not in city_tokens:
                    city_tokens.append(tok)
        cities_merged = "、".join(city_tokens[:8]) or "全国"
        region_tag = "长三角优先" if any(r[5] == "长三角优先" for r in rows) else top[5]

        # 优先选非微信推文的官网直申链接作为企业主门户
        portal = next((r[10] for r in rows if r[10] and "mp.weixin.qq.com" not in r[10]), top[10])
        best_track = top[6]
        best_score = int(top[7])
        tier = score_to_tier(best_score)
        if tier in ("S", "A"):
            high_match_cnt += 1

        valid_dls = [(r[8], r[9]) for r in rows if r[9] is not None and r[9] >= 0]
        if valid_dls:
            nearest_dl, min_days = min(valid_dls, key=lambda x: x[1])
        else:
            nearest_dl = next((r[8] for r in rows if r[8]), "")
            min_days = None

        src_set: list[str] = []
        role_samples: list[str] = []
        for r in rows:
            for s_part in (r[11] or "").split(","):
                sp = s_part.strip()
                if sp and sp not in src_set:
                    src_set.append(sp)
            rt = r[12] or ""
            if rt and rt not in role_samples:
                role_samples.append(rt[:60])

        first_seen = existing_companies.get(ckey, today_str)
        is_new_comp = 1 if (ckey not in existing_companies) else 0
        if is_new_comp:
            new_company_cnt += 1

        cur.execute(
            """
            INSERT INTO companies (
                company_key, company_name, org_nature, industry, cities,
                region_tag, official_portal, best_track, best_score, tier,
                active_job_count, nearest_deadline, min_days_left, sources_csv,
                sample_roles, first_seen_date, last_seen_date, is_new_today
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(company_key) DO UPDATE SET
                company_name = excluded.company_name,
                org_nature = excluded.org_nature,
                industry = excluded.industry,
                cities = excluded.cities,
                region_tag = excluded.region_tag,
                official_portal = CASE
                    WHEN excluded.official_portal != '' AND excluded.official_portal NOT LIKE '%mp.weixin.qq.com%'
                    THEN excluded.official_portal
                    ELSE COALESCE(NULLIF(companies.official_portal, ''), excluded.official_portal)
                END,
                best_track = excluded.best_track,
                best_score = MAX(companies.best_score, excluded.best_score),
                tier = CASE WHEN MAX(companies.best_score, excluded.best_score) >= 78 THEN 'S'
                            WHEN MAX(companies.best_score, excluded.best_score) >= 66 THEN 'A'
                            ELSE excluded.tier END,
                active_job_count = excluded.active_job_count,
                nearest_deadline = excluded.nearest_deadline,
                min_days_left = excluded.min_days_left,
                sources_csv = excluded.sources_csv,
                sample_roles = excluded.sample_roles,
                last_seen_date = excluded.last_seen_date,
                is_new_today = excluded.is_new_today
            """,
            (
                ckey, best_name, org_nature, industry, cities_merged[:120],
                region_tag, portal, best_track, best_score, tier,
                len(rows), nearest_dl, min_days, " / ".join(src_set[:5]),
                " ｜ ".join(role_samples[:3])[:240], first_seen, today_str, is_new_comp,
            ),
        )

    unlocked_spring_cnt = auto_reopen_spring_applications(conn, today_str)
    if unlocked_spring_cnt:
        print(f"🌸 检测到 2027 春招新批次，已自动将 {unlocked_spring_cnt} 家秋招阶段暂缓企业解锁为【🌸春招新开(可二刷)】！")

    active_comp_total = len(comp_groups)
    active_rec_total = len(active_rows)

    cur.execute(
        """
        INSERT INTO run_logs (
            run_time, total_raw, active_companies, active_recruitments,
            high_match_companies, new_companies_today, source_stats_json
        ) VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            now_iso,
            len(raw_pool),
            active_comp_total,
            active_rec_total,
            high_match_cnt,
            new_company_cnt,
            json.dumps(source_stats, ensure_ascii=False),
        ),
    )
    conn.commit()
    conn.close()

    print(
        f"\n✅ 入库完成！原始抓取 {len(raw_pool)} 条 → 去重后有效在招批次/岗位 {active_rec_total} 条，"
        f"归并独立在招企业 {active_comp_total} 家（其中 S/A 级工科高匹配企业 {high_match_cnt} 家，本次新入库 {new_company_cnt} 家）。"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
