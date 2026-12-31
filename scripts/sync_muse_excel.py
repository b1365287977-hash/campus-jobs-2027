#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Muse 历史/回执 Excel 双向对账、阶段性冷却（秋招暂缓 → 27春招自动解锁）& 实证 HR 邮箱入库引擎

核心设计原则（响应秋招收尾 → 2027春招开启的跨季周期）：
  1. 绝不把秋招已投或秋招无岗企业“永久上锁拉黑”！
     - 秋招已投递（网申/邮箱已发） → 标记为「⏸️本季已投(27春招重开)」，设置季节标签 `2026秋招` 与春招冷却期（默认至 2027-02-15，且一旦采集器抓到新发布的 2027 春招/补录公告立即提前自动解锁为「🌸春招新开(可二刷)」）。
     - 卡在短信验证码/扫码/登录卡/上传中断的高价值企业 → 标记为「⚡卡住待补投(验证码/登录)」，保留 Muse 原表选好的岗位号与卡点说明，单独导出到投递包 Sheet 3 供本人在场时配合清零，不阻塞日常全自动批次。
     - 已收集到实证 HR 邮箱但待统一发送的企业 → 标记为「📧待发HR邮箱」，将实证邮箱写入主库 `companies.hr_email` 并优先排入 Muse 邮件直发轨（同时自动剔除已知退信失效邮箱）。
     - 秋招无岗/已截止 → 标记为「⏳秋招暂休(蹲27春招)」，春招出新岗后自动唤醒；若原表仅因“当时没找到官方入口”或“岗位列留空误标初筛剔除”（如西门子、恩智浦、英飞凌、安川电机、大族激光等），而主库已抓到真实官网直投入口，则自动抢救恢复为「未投递」！
  2. 支持多格式自适应解析：同时兼容 Muse 原始《1048家企业清单-含投递岗位-2026.xlsx》（含 5498 行主表特殊分栏行 + 315 行 HR 邮箱分表）以及后续回传的《1_Muse单次实战投递包》与任意 CSV/Excel 台账。
"""
from __future__ import annotations

import collections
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
    auto_reopen_spring_applications,
    classify_industry,
    classify_org_nature,
    clean_company_display,
    clean_text,
    init_db,
    normalize_company_key,
)

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
URL_RE = re.compile(r"https?://[a-zA-Z0-9._~:/?#\[\]@!$&'*+,;=%-]+")
DATE_RE = re.compile(r"(202[5-9]-\d{2}-\d{2})")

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

OFFICIAL_ATS_DOMAINS = (
    "jobs.feishu.cn",
    "mokahr.com",
    ".zhiye.com",
    "hotjob.cn",
    "dayee.com",
    "iguopin.com",
    "ncss.cn",
    "bysjy.com.cn",
    "91job.org.cn",
)

CATEGORY_COL_B_LABELS = {
    "工业视觉", "芯片边缘", "具身智能", "智驾安防", "医疗硬件",
    "AI应用/解决方案", "AI应用/交付", "AI应用", "AI解决方案", "AI应用/语音", "AI应用/安防",
    "医疗", "消费电子", "家电", "国企研究院", "检测认证",
    "半导体", "机器人", "汽车", "新能源",
}
HEADER_SKIP_COL_B = {"#", "方向", "序号", "公司", "企业", "企业名称", "公司名称", "单位名称"}

CITY_PREFIX_RE = re.compile(
    r"^(上海市?|北京市?|深圳市?|杭州市?|苏州市?|无锡市?|南京市?|常州市?|宁波市?|嘉兴市?|南通市?|合肥市?|武汉市?|成都市?|西安市?|广州市?|东莞市?|青岛市?|广东省?|江苏省?|浙江省?)"
)

HARD_TECH_INDUSTRIES = {
    "半导体/集成电路",
    "机器人/自动化/高端装备",
    "汽车/新能源",
    "医疗器械/精密仪器",
    "AI/视觉/互联网软件",
    "通信/电子/智能硬件",
}

STATUS_PRIORITY = {
    "未投递": 0,
    "⏳秋招暂休(蹲27春招)": 1,
    "⚡卡住待补投(验证码/登录)": 2,
    "📧待发HR邮箱": 3,
    "⏸️本季已投(27春招重开)": 4,
    "🌸春招新开(可二刷)": 5,
    "✅27春招已投": 6,
    "🚫永久忽略": 7,
}


def is_official_direct_url(url: str) -> bool:
    u = (url or "").lower().strip()
    if not u.startswith("http"):
        return False
    if "mp.weixin.qq.com" in u:
        return False
    if any(d in u for d in THIRD_PARTY_CLUE_DOMAINS):
        return False
    return True


def pick_best_url(urls: list[str]) -> str:
    cleaned = [u.rstrip(".,;；）)") for u in urls if u]
    for u in cleaned:
        if any(d in u.lower() for d in OFFICIAL_ATS_DOMAINS):
            return u
    for u in cleaned:
        if is_official_direct_url(u):
            return u
    return cleaned[0] if cleaned else ""


def extract_company_aliases(raw_name: str) -> tuple[str, list[str]]:
    """
    从带括号注释或英文后缀的名称中提取规范展示名与候选匹配 key 列表。
    例如：
      - '摩尔线程（Moore Threads，GPU算力）' -> display='摩尔线程', keys=['摩尔线程', ...]
      - '木蚁机器人（上海木蚁机器人科技有限公司，Mooe Robot）' -> keys 含 '木蚁机器人', '上海木蚁机器人科技', '木蚁机器人科技'
      - '海康机器人（HIKROBOT）' -> keys 含 '海康机器人'
      - '英飞凌中国' -> keys 含 '英飞凌中国', '英飞凌'
    """
    s = clean_company_display(raw_name)
    if not s:
        return "", []

    candidates: list[str] = []

    # 1. 提取括号前的核心主体名（但保留纯地域/所号如 '中国电科50所' 或 '亘芯悦（无锡）' 的主干）
    base_before_paren = re.split(r"[（(]", s, maxsplit=1)[0].strip()
    # 若存在双语并列如 '光轮智能 Lightwheel' 或 '大疆DJI'，也提取纯中文核心前缀（>=2汉字）
    cjk_prefix_m = re.match(r"^([\u4e00-\u9fff]{2,20})(?:\s+[A-Za-z]|[A-Za-z]{3,})", base_before_paren)

    display_name = s
    if len(s) > 22 and len(base_before_paren) >= 2:
        display_name = base_before_paren

    raw_forms = [s]
    if len(base_before_paren) >= 2:
        raw_forms.append(base_before_paren)
    if cjk_prefix_m:
        raw_forms.append(cjk_prefix_m.group(1))

    # 2. 提取括号内的有效公司全称或简称（如 '（艾罗能源）' 或 '（上海木蚁机器人科技有限公司...）'）
    for paren_txt in re.findall(r"[（(]([^）)]+)[）)]", s):
        for seg in re.split(r"[，,、/；;]", paren_txt):
            seg = seg.strip()
            if "有限公司" in seg or "股份" in seg or "集团" in seg:
                raw_forms.append(seg)
            elif re.fullmatch(r"[\u4e00-\u9fff]{3,10}", seg) and not any(
                w in seg for w in (
                    "待核", "校招", "总部", "优先", "方向", "冲刺", "保底", "稳妥",
                    "专精特新", "小巨人", "特殊普通合伙", "临港新片区", "农村商业银行", "高新技术",
                )
            ):
                raw_forms.append(seg)

    # 3. 处理末尾 '中国' 别名与长行业尾缀（如 归创通桥医疗科技 -> 归创通桥，杭州海康威视数字技术 -> 海康威视）
    for form in list(raw_forms):
        if form.endswith("中国") and len(form) >= 4:
            raw_forms.append(form[:-2].strip())

    INDUSTRY_TAIL_RE = re.compile(
        r"(医疗科技|数字技术|智能科技|信息科技|网络科技|电子科技|光电科技|生物科技|半导体科技|自动化设备|智能装备)$"
    )
    for form in raw_forms:
        k = normalize_company_key(form)
        if k and len(k) >= 2 and k not in candidates:
            candidates.append(k)
        # 去掉省市前缀的派生 key（仅当剩余核 >= 4 字符时启用，防止短名误撞）
        stripped_city = CITY_PREFIX_RE.sub("", k)
        if stripped_city != k and len(stripped_city) >= 4 and stripped_city not in candidates:
            candidates.append(stripped_city)
        # 去掉尾部通用行业后缀（仅当剩余品牌字号 >= 4 字符时启用，如 海康威视、归创通桥）
        brand_core = INDUSTRY_TAIL_RE.sub("", stripped_city)
        if brand_core != stripped_city and len(brand_core) >= 4 and brand_core not in candidates:
            candidates.append(brand_core)

    return display_name, candidates


class CompanyResolver:
    """在主库 12,000+ 企业中快速定位与归并同主体企业 key（防止 '海康机器人' 与 '杭州海康机器人' 漏锁重投）"""

    def __init__(self, conn: sqlite3.Connection) -> None:
        self.conn = conn
        self.exact_keys: dict[str, tuple[str, str, str]] = {}  # key -> (name, portal, tier)
        self.alias_to_keys: dict[str, list[str]] = collections.defaultdict(list)
        self.reload()

    def reload(self) -> None:
        self.exact_keys.clear()
        self.alias_to_keys.clear()
        rows = self.conn.execute(
            "SELECT company_key, company_name, COALESCE(official_portal, ''), COALESCE(tier, 'B') FROM companies"
        ).fetchall()
        for ckey, cname, portal, tier in rows:
            self.exact_keys[ckey] = (cname, portal, tier)
            _, aliases = extract_company_aliases(cname)
            for al in [ckey, *aliases]:
                if ckey not in self.alias_to_keys[al]:
                    self.alias_to_keys[al].append(ckey)

    def resolve_keys(self, raw_name: str) -> tuple[str, str, list[str]]:
        """返回 (display_name, primary_key, all_matched_db_keys)"""
        disp, aliases = extract_company_aliases(raw_name)
        if not aliases:
            fallback = normalize_company_key(raw_name)
            return disp or clean_text(raw_name), fallback, ([fallback] if fallback else [])

        matched_db_keys: list[str] = []
        for al in aliases:
            if al in self.exact_keys and al not in matched_db_keys:
                matched_db_keys.append(al)
        for al in aliases:
            for db_k in self.alias_to_keys.get(al, []):
                # 安全校验：防止过短别名把不同科研所/子公司误并
                if len(al) >= 3 and db_k not in matched_db_keys:
                    matched_db_keys.append(db_k)

        primary_key = matched_db_keys[0] if matched_db_keys else aliases[0]
        return disp, primary_key, (matched_db_keys if matched_db_keys else [primary_key])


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
        best_url = pick_best_url(urls)

        existing = cur.execute(
            "SELECT official_portal, hr_email, best_score FROM companies WHERE company_key = ?",
            (ckey,),
        ).fetchone()
        if existing:
            old_url, old_email, old_score = existing
            new_email = old_email or email_str
            new_url = old_url if is_official_direct_url(old_url) else (best_url or old_url)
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

    # 从 recruitments 表补充隐藏邮箱
    for ckey, u, roles in cur.execute("SELECT company_key, apply_url, roles_text FROM recruitments WHERE is_active = 1").fetchall():
        ems = EMAIL_RE.findall(f"{u} {roles}")
        if ems:
            cur.execute(
                "UPDATE companies SET hr_email = ? WHERE company_key = ? AND (hr_email IS NULL OR hr_email = '')",
                ("；".join(dict.fromkeys(ems)), ckey),
            )

    conn.commit()
    return added_companies, updated_emails


def upsert_application_seasonal(
    cur: sqlite3.Cursor,
    ckey: str,
    new_status: str,
    season_tag: str,
    role_str: str,
    app_date: str,
    cooldown_until: str,
    reopen_on_spring: int,
    referral_code: str,
    notes_str: str,
    now_iso: str,
) -> bool:
    """
    智能跨季状态写入：
      - 若数据库该企业已处于更新的春季状态（如 `🌸春招新开(可二刷)` 或 `✅27春招已投`），重跑旧的 2026 秋招基准表时绝不倒退覆盖！
      - 同一季节内按状态优先级（已投递 > 待发HR邮箱 > 卡住待补投 > 秋招暂休 > 未投递）合并。
    """
    ex = cur.execute(
        "SELECT status, season_tag, applied_date, referral_code, notes FROM applications WHERE company_key = ?",
        (ckey,),
    ).fetchone()

    if ex:
        old_st, old_season, old_date, old_ref, old_notes = ex
        # 保护春招已解锁或春招新投递记录不被旧秋招表回滚
        if old_st in ("🌸春招新开(可二刷)", "✅27春招已投") and season_tag == "2026秋招":
            return False
        if old_st == "🚫永久忽略" and new_status != "🚫永久忽略":
            return False
        # 同季内低优先级状态不覆盖高优先级状态（例如主表某重复行是未投递，另一行已是已投递）
        if old_season == season_tag and STATUS_PRIORITY.get(new_status, 0) < STATUS_PRIORITY.get(old_st, 0):
            if referral_code and not old_ref:
                cur.execute("UPDATE applications SET referral_code = ? WHERE company_key = ?", (referral_code, ckey))
            return False

    cur.execute(
        """
        INSERT INTO applications (
            company_key, status, season_tag, applied_role, resume_version,
            applied_date, cooldown_until, reopen_on_spring, referral_code, notes, updated_at
        ) VALUES (?, ?, ?, ?, 'Muse自动投递', ?, ?, ?, ?, ?, ?)
        ON CONFLICT(company_key) DO UPDATE SET
            status = excluded.status,
            season_tag = excluded.season_tag,
            applied_role = CASE WHEN excluded.applied_role != '' THEN excluded.applied_role ELSE applications.applied_role END,
            applied_date = CASE WHEN excluded.applied_date != '' THEN excluded.applied_date ELSE applications.applied_date END,
            cooldown_until = excluded.cooldown_until,
            reopen_on_spring = excluded.reopen_on_spring,
            referral_code = CASE WHEN excluded.referral_code != '' THEN excluded.referral_code ELSE applications.referral_code END,
            notes = CASE WHEN excluded.notes != '' THEN excluded.notes ELSE applications.notes END,
            updated_at = excluded.updated_at
        """,
        (
            ckey,
            new_status,
            season_tag,
            role_str[:100],
            app_date,
            cooldown_until,
            reopen_on_spring,
            referral_code[:40],
            notes_str[:240],
            now_iso,
        ),
    )
    return True


def classify_muse_row_status(
    st_j: str,
    st_k: str,
    prog_l: str,
    screen_n: str,
    reason_o: str,
    comp_name: str,
    has_db_official_url: bool,
    db_tier: str,
    today_str: str,
) -> tuple[str, str, int]:
    """
    将 Muse 表格中的复杂状态精准映射为跨季生命周期状态：
    返回: (canonical_status, season_tag, reopen_on_spring)
    """
    s_main = clean_text(st_k or st_j)
    s_both = f"{clean_text(st_k)} {clean_text(st_j)}".strip()
    l_txt = clean_text(prog_l)
    o_txt = clean_text(reason_o)
    is_spring_now = today_str >= "2027-02-05"
    cur_season = "2027春招" if is_spring_now else "2026秋招"

    if "永久忽略" in s_both:
        return "🚫永久忽略", cur_season, 0

    # 1. 明确已完成投递（网申已投 / 邮件已发，且不含“未投/退信”）
    if (
        any(k in s_both for k in ("已投递", "已邮箱投递", "已发邮件", "已发送", "已投1", "已投2", "已投3", "已申", "提交未核验"))
        and not any(bad in s_both for bad in ("未投", "退信"))
    ):
        target_st = "✅27春招已投" if is_spring_now else "⏸️本季已投(27春招重开)"
        return target_st, cur_season, 1

    # 2. 明确待发 HR 邮箱
    if any(k in s_both for k in ("待统一发送", "登记待统一发送", "待发HR邮箱", "待发邮件")) or (
        s_main in ("待发送", "待确认", "待统一发送前确认")
    ):
        return "📧待发HR邮箱", cur_season, 1

    # 3. 邮箱退信或硬门槛不符 -> 暂缓并标记原因
    if any(k in s_both for k in ("退信", "已过期未发送", "CET6门槛", "户籍不符", "用户认为不匹配", "仅C核心岗")):
        return "⏳秋招暂休(蹲27春招)", "2026秋招", 1

    # 4. 卡在短信/邮箱验证码、微信扫码、登录卡、上传失败、签字表的高价值待补投企业
    stuck_kws = (
        "验证码", "扫码", "微信授权", "QQ登录", "登录", "上传", "签名", "签字",
        "证件号", "平台故障", "系统故障", "超时", "连接被拒", "WAF", "403", "405",
        "拦截", "数据库报错", "保存密码", "运行中无确认结果",
    )
    if any(k in s_both for k in stuck_kws):
        return "⚡卡住待补投(验证码/登录)", cur_season, 1

    if "准备中" in s_both:
        # 区分「真卡在验证码/登录/填表」与「进去发现0岗/无匹配岗/要求东南亚双语或CET6」
        if any(k in l_txt for k in ("0岗", "无符合岗", "无匹配岗", "东南亚国籍", "硕博CET6")):
            return "⏳秋招暂休(蹲27春招)", "2026秋招", 1
        return "⚡卡住待补投(验证码/登录)", cur_season, 1

    # 5. 当时未找到官方入口 -> 若我们 9 大源主库已经抓到了真实官方直投入口，直接抢救激活为「未投递」！
    if any(k in s_both for k in ("无官方入口", "无入口", "无校招入口", "官网不可达", "邮箱未核实", "邮箱待核实", "邮箱脱敏")):
        if has_db_official_url:
            return "未投递", cur_season, 1
        return "⏳秋招暂休(蹲27春招)", "2026秋招", 1

    # 6. 秋招明确无岗 / 已截止 / 志愿已满 -> 阶段暂休，蹲 2027 春招重开
    if any(k in s_both for k in (
        "无岗已截止", "校招无岗", "校招无岗位", "无岗位", "无校招岗", "无匹配校招岗",
        "无2027", "公告未出", "校招已截止", "岗位暂停", "志愿已满", "已处理未投上",
        "未投递-跳过", "跳过-用户", "跳过",
    )):
        return "⏳秋招暂休(蹲27春招)", "2026秋招", 1

    # 7. 原表「初筛剔除」智能甄别：抢救因首选岗留空被误杀的西门子/恩智浦/英飞凌/安川电机/大族激光等硬科技企业！
    if "初筛剔除" in s_both or "剔除" in clean_text(screen_n):
        false_kill_reason = ("未识别到理工" in o_txt or "未识别到技术" in o_txt or "未识别到理工" in l_txt or not o_txt)
        ind_guess = classify_industry(comp_name)
        if false_kill_reason and (db_tier in ("S", "A") or ind_guess in HARD_TECH_INDUSTRIES):
            return "未投递", cur_season, 1
        return "⏳秋招暂休(蹲27春招)", "2026秋招", 1

    return "未投递", cur_season, 1


def parse_quirky_muse_main_row(r: list[str]) -> dict[str, str] | None:
    """精准解析《500家企业清单》5498 行（含分类名占 B 列、管道符挤在 E 列等特殊批次）"""
    b = clean_text(r[1]) if len(r) > 1 else ""
    c = clean_text(r[2]) if len(r) > 2 else ""
    e = clean_text(r[4]) if len(r) > 4 else ""
    f = clean_text(r[5]) if len(r) > 5 else ""
    g = clean_text(r[6]) if len(r) > 6 else ""
    h = clean_text(r[7]) if len(r) > 7 else ""
    i = clean_text(r[8]) if len(r) > 8 else ""
    j = clean_text(r[9]) if len(r) > 9 else ""
    k = clean_text(r[10]) if len(r) > 10 else ""
    l = clean_text(r[11]) if len(r) > 11 else ""
    m = clean_text(r[12]) if len(r) > 12 else ""
    n = clean_text(r[13]) if len(r) > 13 else ""
    o = clean_text(r[14]) if len(r) > 14 else ""

    if not b and not e:
        return None
    if b in HEADER_SKIP_COL_B:
        return None
    if "|" in e and any(e.startswith(hdr) for hdr in ("公司 |", "企业 |", "方向 |")):
        return None

    comp_raw = b
    city_raw = c
    role_raw = e

    if "|" in e:
        parts = [p.strip() for p in e.split("|")]
        if b in CATEGORY_COL_B_LABELS or f in ("AI领域", "医疗消费国企"):
            if len(parts) >= 2 and parts[0] == b:
                # 形如: B='医疗', E='医疗 | 归创通桥医疗科技 | 杭州余杭'
                comp_raw = parts[1]
                city_raw = city_raw or (parts[2] if len(parts) >= 3 else "")
                role_raw = parts[3] if len(parts) >= 4 else b
            else:
                # 形如: B='工业视觉', E='海康机器人（HIKROBOT） | 杭州/苏州... | 视觉应用工程师'
                comp_raw = parts[0]
                city_raw = city_raw or (parts[1] if len(parts) >= 2 else "")
                role_raw = " | ".join(parts[2:]) if len(parts) >= 3 else b
        else:
            # B 列本身就是公司名（如 '埃夫特智能机器人' 或 'MiniMax（稀宇科技）' 或 '盛剑科技'）
            if parts[0].startswith(b[:2]) or b.startswith(parts[0][:2]):
                # 形如: '盛剑科技 | 上海嘉定 | 测试工程师' 或 'MiniMax | https://... | 上海'
                for p in parts[1:]:
                    if not city_raw and any(ct in p for ct in ("上海", "苏州", "杭州", "无锡", "南京", "常州", "宁波", "北京", "深圳", "广州", "合肥", "武汉", "成都", "全国", "浙江", "江苏")):
                        if not p.startswith("http") and len(p) <= 35:
                            city_raw = p
                    elif not p.startswith("http") and p not in ("P0", "P1", "P2", "P3"):
                        role_raw = p
            else:
                # 形如: '芜湖、上海、杭州 | P0 | 27届实习生...'
                if not city_raw and len(parts[0]) <= 40:
                    city_raw = parts[0]
                non_pri = [p for p in parts[1:] if p not in ("P0", "P1", "P2", "P3")]
                if non_pri:
                    role_raw = " | ".join(non_pri)

    if not comp_raw or comp_raw in HEADER_SKIP_COL_B:
        return None

    ref_code = "" if h in ("未确认", "无", "待核验", "未查到", "-", "—") else h
    dl_raw = "" if g in ("未确认", "待核验", "未查到", "-", "—") else g

    date_m = DATE_RE.search(f"{m} {k} {l}")
    app_date = date_m.group(1) if date_m else ""

    # 优先从「入口(F)」与「首选岗(E)」提取官方网申链接，避免将「证据(I)」里的高校二手通知当成主入口
    entry_urls = URL_RE.findall(f"{f} {e}")
    evidence_urls = URL_RE.findall(i)
    best_entry_url = pick_best_url(entry_urls) or pick_best_url([u for u in evidence_urls if any(d in u.lower() for d in OFFICIAL_ATS_DOMAINS)])
    blob_emails = EMAIL_RE.findall(f"{f} {e} {i} {l}")

    return {
        "company": comp_raw,
        "city": city_raw,
        "role": role_raw,
        "deadline": dl_raw,
        "referral_code": ref_code,
        "st_j": j,
        "st_k": k,
        "prog_l": l,
        "app_date": app_date,
        "screen_n": n,
        "reason_o": o,
        "best_url": best_entry_url,
        "emails": list(dict.fromkeys(blob_emails)),
    }


def process_muse_workbook_or_rows(
    rows: list[list[str]],
    file_label: str,
    conn: sqlite3.Connection,
    resolver: CompanyResolver,
    today_str: str,
    stats: collections.Counter,
) -> None:
    if len(rows) < 2:
        return

    header_idx = 0
    for idx in range(min(5, len(rows))):
        joined = " ".join(rows[idx]).lower()
        if any(k in joined for k in ("企业", "公司", "单位", "company", "hr邮箱")):
            header_idx = idx
            break

    headers = [clean_text(h) for h in rows[header_idx]]
    h_lower = [h.lower() for h in headers]
    cur = conn.cursor()
    now_iso = dt.datetime.now(BEIJING_TZ).strftime("%Y-%m-%d %H:%M:%S")
    default_cooldown = "2027-02-15"

    # 模式 A：识别为 Muse 5498 行主表结构（含 序号, 公司, 地点, 优先级, 首选岗, 入口...）
    is_muse_5498_schema = (
        len(headers) >= 11
        and headers[1] == "公司"
        and "首选岗" in headers[4]
        and "投递状态" in headers[10]
    )

    if is_muse_5498_schema:
        for r in rows[header_idx + 1 :]:
            parsed = parse_quirky_muse_main_row(r)
            if not parsed:
                continue
            disp_name, primary_key, target_keys = resolver.resolve_keys(parsed["company"])
            if not primary_key:
                continue

            # 检查主库是否已有真实官方网申入口
            has_db_official = False
            best_db_tier = "B"
            for tk in target_keys:
                info = resolver.exact_keys.get(tk)
                if info:
                    if is_official_direct_url(info[1]):
                        has_db_official = True
                    if info[2] in ("S", "A"):
                        best_db_tier = info[2]

            canon_st, season_tag, reopen_flag = classify_muse_row_status(
                parsed["st_j"],
                parsed["st_k"],
                parsed["prog_l"],
                parsed["screen_n"],
                parsed["reason_o"],
                disp_name,
                has_db_official,
                best_db_tier,
                today_str,
            )

            email_str = "；".join(parsed["emails"])
            best_url = parsed["best_url"]
            ref_code = parsed["referral_code"]

            # 补充邮箱、内推码、官方直投链接到 companies 主表（若主库尚无该企业且该行有真实入口/邮箱/待发状态，则新入库）
            any_in_db = any(tk in resolver.exact_keys for tk in target_keys)
            if any_in_db:
                for tk in target_keys:
                    if tk not in resolver.exact_keys:
                        continue
                    if email_str and "退信" not in parsed["st_k"]:
                        cur.execute(
                            "UPDATE companies SET hr_email = ? WHERE company_key = ? AND (hr_email IS NULL OR hr_email = '')",
                            (email_str, tk),
                        )
                    if ref_code:
                        cur.execute(
                            "UPDATE companies SET referral_code = ? WHERE company_key = ? AND (referral_code IS NULL OR referral_code = '')",
                            (ref_code, tk),
                        )
                    if is_official_direct_url(best_url) and not is_official_direct_url(resolver.exact_keys[tk][1]):
                        cur.execute("UPDATE companies SET official_portal = ? WHERE company_key = ?", (best_url, tk))
            elif is_official_direct_url(best_url) or email_str or canon_st in ("⚡卡住待补投(验证码/登录)", "📧待发HR邮箱"):
                portal = best_url or (f"mailto:{parsed['emails'][0]}" if parsed["emails"] else "")
                if portal:
                    ind = classify_industry(f"{disp_name} {parsed['role']}")
                    nat = classify_org_nature(disp_name)
                    city_txt = parsed["city"] or "全国"
                    reg = "长三角优先" if any(c in city_txt for c in ("上海", "苏州", "杭州", "无锡", "南京", "常州", "宁波", "嘉兴", "南通", "昆山", "江苏", "浙江")) else "全国/多地"
                    cur.execute(
                        """
                        INSERT OR IGNORE INTO companies (
                            company_key, company_name, org_nature, industry, cities,
                            region_tag, official_portal, best_track, best_score, tier,
                            active_job_count, nearest_deadline, min_days_left, sources_csv,
                            sample_roles, first_seen_date, last_seen_date, is_new_today, hr_email, referral_code
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, 'FAE与技术支持/系统集成', 80, 'S', 1, ?, NULL, ?, ?, ?, ?, 0, ?, ?)
                        """,
                        (
                            primary_key, disp_name, nat, ind, city_txt[:100],
                            reg, portal, parsed["deadline"][:20] or "招满为止",
                            f"Muse台账融合({file_label})", (parsed["role"] or "2027校招")[:200],
                            today_str, today_str, email_str, ref_code,
                        ),
                    )
                    resolver.exact_keys[primary_key] = (disp_name, portal, "S")
                    stats["added_companies_from_muse"] += 1

            # 写入跨季投递状态（未投递状态若无内推码备注则无需写冗余行，但若有被抢救说明或非未投递则精准落库）
            if canon_st != "未投递":
                app_dt = parsed["app_date"] or ("2026-12-31" if "已投" in canon_st or "本季已投" in canon_st else "")
                note_parts = [p for p in (parsed["st_k"], parsed["prog_l"]) if p and p != canon_st]
                note_full = f"[{file_label}] " + "｜".join(note_parts)
                applied_role_val = parsed["prog_l"] if "已投" in canon_st else parsed["role"]
                for tk in target_keys:
                    wrote = upsert_application_seasonal(
                        cur, tk, canon_st, season_tag, applied_role_val,
                        app_dt, default_cooldown, reopen_flag, ref_code, note_full, now_iso,
                    )
                    if wrote and tk == target_keys[0]:
                        stats[canon_st] += 1
            else:
                stats["未投递_保持激活"] += 1
                if "初筛剔除" in f"{parsed['st_k']} {parsed['st_j']}" or "无入口" in parsed["st_k"] or "无官方入口" in parsed["st_k"]:
                    stats["智能抢救误杀或补齐入口企业"] += 1

        conn.commit()
        return

    # 模式 B：Muse《HR邮箱待统一发送》分表 或 新版《1_Muse单次实战投递包》回传表 或 任意通用对账表
    def find_col(keywords: tuple[str, ...]) -> int | None:
        for i, h in enumerate(h_lower):
            if any(k in h for k in keywords):
                return i
        return None

    col_comp = find_col(("企业名称", "公司", "企业", "单位", "company", "名称"))
    col_status = find_col(("发送状态", "投递状态", "状态", "进度", "结果", "status"))
    col_url = find_col(("直达url", "参考推文", "链接", "网址", "网申", "官网", "入口", "url"))
    col_email = find_col(("hr投递邮箱", "hr邮箱", "邮箱", "邮件", "email"))
    col_role = find_col(("实际投递岗位", "意向岗位", "在招岗位", "优先搜索岗位", "岗位", "职位", "role"))
    col_city = find_col(("工作城市", "地点", "城市", "地区", "city"))
    col_note = find_col(("回执备注", "来源/备注", "备注", "说明", "note"))
    col_date = find_col(("投递日期", "记录日期", "日期", "date"))

    if col_comp is None:
        return

    for r in rows[header_idx + 1 :]:
        if col_comp >= len(r):
            continue
        raw_comp = clean_text(r[col_comp])
        if not raw_comp or raw_comp in HEADER_SKIP_COL_B:
            continue

        disp_name, primary_key, target_keys = resolver.resolve_keys(raw_comp)
        if not primary_key:
            continue

        st_raw = clean_text(r[col_status]) if (col_status is not None and col_status < len(r)) else ""
        url_raw = clean_text(r[col_url]) if (col_url is not None and col_url < len(r)) else ""
        em_raw = clean_text(r[col_email]) if (col_email is not None and col_email < len(r)) else ""
        role_raw = clean_text(r[col_role]) if (col_role is not None and col_role < len(r)) else ""
        city_raw = clean_text(r[col_city]) if (col_city is not None and col_city < len(r)) else ""
        note_raw = clean_text(r[col_note]) if (col_note is not None and col_note < len(r)) else ""
        dt_raw = clean_text(r[col_date]) if (col_date is not None and col_date < len(r)) else ""

        row_blob = " ".join(r)
        urls = URL_RE.findall(f"{url_raw} {row_blob}")
        emails = EMAIL_RE.findall(f"{em_raw} {url_raw} {row_blob}")
        best_url = pick_best_url(urls)
        email_str = "；".join(dict.fromkeys(emails))
        is_bounced = "退信" in st_raw or "退信" in note_raw

        has_db_official = any(
            (tk in resolver.exact_keys and is_official_direct_url(resolver.exact_keys[tk][1]))
            for tk in target_keys
        )
        canon_st, season_tag, reopen_flag = classify_muse_row_status(
            "", st_raw, note_raw, "", "", disp_name, has_db_official, "A", today_str
        )

        # 若为退信邮箱，从主库清理该退信地址避免二次退信
        if is_bounced and emails:
            for tk in target_keys:
                cur.execute("UPDATE companies SET hr_email = '' WHERE company_key = ? AND hr_email LIKE ?", (tk, f"%{emails[0]}%"))
            stats["屏蔽失效退信邮箱"] += 1

        any_in_db = any(tk in resolver.exact_keys for tk in target_keys)
        if any_in_db:
            for tk in target_keys:
                if tk not in resolver.exact_keys:
                    continue
                if email_str and not is_bounced:
                    cur.execute(
                        "UPDATE companies SET hr_email = ? WHERE company_key = ? AND (hr_email IS NULL OR hr_email = '')",
                        (email_str, tk),
                    )
                if is_official_direct_url(best_url) and not is_official_direct_url(resolver.exact_keys[tk][1]):
                    cur.execute("UPDATE companies SET official_portal = ? WHERE company_key = ?", (best_url, tk))
        elif (email_str and not is_bounced) or is_official_direct_url(best_url):
            portal = best_url or f"mailto:{emails[0]}"
            ind = classify_industry(f"{disp_name} {role_raw}")
            nat = classify_org_nature(disp_name)
            reg = "长三角优先" if any(c in city_raw for c in ("上海", "苏州", "杭州", "无锡", "南京", "常州", "宁波", "嘉兴", "南通", "昆山", "太仓", "宜兴", "江苏", "浙江")) else "全国/多地"
            cur.execute(
                """
                INSERT OR IGNORE INTO companies (
                    company_key, company_name, org_nature, industry, cities,
                    region_tag, official_portal, best_track, best_score, tier,
                    active_job_count, nearest_deadline, min_days_left, sources_csv,
                    sample_roles, first_seen_date, last_seen_date, is_new_today, hr_email
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 'FAE与技术支持/系统集成', 82, 'S', 1, '招满为止', NULL, ?, ?, ?, ?, 1, ?)
                """,
                (
                    primary_key, disp_name, nat, ind, city_raw or "全国", reg, portal,
                    f"Muse实证邮箱库({file_label})", (role_raw or "2027校招")[:200],
                    today_str, today_str, email_str,
                ),
            )
            resolver.exact_keys[primary_key] = (disp_name, portal, "S")
            stats["added_companies_from_muse"] += 1

        if canon_st != "未投递":
            dm = DATE_RE.search(f"{st_raw} {dt_raw}")
            app_dt = dm.group(1) if dm else (today_str if "已投" in canon_st else "")
            note_full = f"[{file_label}] {st_raw} {note_raw}".strip()
            for tk in target_keys:
                wrote = upsert_application_seasonal(
                    cur, tk, canon_st, season_tag, role_raw,
                    app_dt, default_cooldown, reopen_flag, "", note_full, now_iso,
                )
                if wrote and tk == target_keys[0]:
                    stats[canon_st] += 1

    conn.commit()


def sync_muse_inbox(conn: sqlite3.Connection, today_str: str) -> tuple[int, collections.Counter]:
    INBOX_DIR.mkdir(parents=True, exist_ok=True)
    files = sorted(
        p for p in INBOX_DIR.iterdir()
        if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in (".xlsx", ".csv")
    )
    stats: collections.Counter = collections.Counter()
    if not files:
        return 0, stats

    resolver = CompanyResolver(conn)
    for fpath in files:
        if fpath.suffix.lower() == ".xlsx":
            wb = load_workbook(fpath, read_only=True, data_only=True)
            for sname in wb.sheetnames:
                ws = wb[sname]
                rows = [[clean_text(c) for c in row] for row in ws.iter_rows(values_only=True)]
                process_muse_workbook_or_rows(rows, f"{fpath.name}#{sname}", conn, resolver, today_str, stats)
            wb.close()
        elif fpath.suffix.lower() == ".csv":
            with fpath.open("r", encoding="utf-8-sig", errors="ignore") as f:
                rows = [[clean_text(c) for c in row] for row in csv.reader(f)]
                process_muse_workbook_or_rows(rows, fpath.name, conn, resolver, today_str, stats)

    return len(files), stats


def main() -> int:
    conn = sqlite3.connect(DB_PATH)
    init_db(conn)
    today_str = dt.datetime.now(BEIJING_TZ).date().isoformat()

    # 清理早期旧版纯状态名（把可能残留的裸 '已投递' 规范升级为跨季冷却状态）
    conn.execute(
        """
        UPDATE applications
        SET status = '⏸️本季已投(27春招重开)',
            season_tag = CASE WHEN season_tag = '' OR season_tag IS NULL THEN '2026秋招' ELSE season_tag END,
            cooldown_until = CASE WHEN cooldown_until = '' OR cooldown_until IS NULL THEN '2027-02-15' ELSE cooldown_until END,
            reopen_on_spring = 1
        WHERE status = '已投递'
        """
    )
    conn.commit()

    lg_added, lg_emails = import_lingang_verified_emails(conn, today_str)
    print(f"📧 已融合本地实证硬科技 HR 邮箱库：新增企业 {lg_added} 家，补充实证校招 HR 邮箱 {lg_emails} 家。")

    f_cnt, stats = sync_muse_inbox(conn, today_str)
    if f_cnt > 0:
        print(
            f"🔄 已完成「Muse对账导入箱」{f_cnt} 份台账跨季对账：\n"
            f"   • ⏸️ 本季已投(现阶段暂缓，27春招自动重开): {stats['⏸️本季已投(27春招重开)']} 家\n"
            f"   • 📧 待发实证HR邮箱(已推入Muse邮件直发轨): {stats['📧待发HR邮箱']} 家\n"
            f"   • ⚡ 卡住待补投(验证码/登录/扫码独立成表): {stats['⚡卡住待补投(验证码/登录)']} 家\n"
            f"   • ⏳ 秋招无岗/截止暂休(蹲27春招自动唤醒): {stats['⏳秋招暂休(蹲27春招)']} 家\n"
            f"   • 🛟 智能抢救原表误杀/主库补齐官方入口企业: {stats['智能抢救误杀或补齐入口企业']} 家\n"
            f"   • ➕ 从Muse台账反哺主库新增实证入口/邮箱企业: {stats['added_companies_from_muse']} 家"
        )
    else:
        print("📂 当前为云端或导入箱无新增文件，直接沿用 SQLite 主库已持久化的跨季投递台账。")

    unlocked = auto_reopen_spring_applications(conn, today_str)
    if unlocked:
        print(f"🌸 春招雷达触发：已自动将 {unlocked} 家秋招暂缓企业解锁为【🌸春招新开(可二刷)】！")

    summary = dict(conn.execute("SELECT status, COUNT(*) FROM applications GROUP BY status").fetchall())
    total_emails = conn.execute("SELECT COUNT(*) FROM companies WHERE hr_email IS NOT NULL AND hr_email != ''").fetchone()[0]
    print(f"📊 当前主库跨季状态分布：{summary} ｜ 具备实证 HR 直投邮箱企业：{total_emails} 家。")
    conn.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
