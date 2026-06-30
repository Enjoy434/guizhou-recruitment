#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
贵州招聘信息每日自动采集脚本 v3.3
三层策略（适配 API Key 配额，~30次/天）：
  Layer 1: 5个省级大类搜索
  Layer 2: 9个地级行政区搜索
  Layer 3: 习水专项搜索（人才引进/企业/教师医疗等）
搜索 -> 评分排序 -> 取前12个URL -> 逐条提取全文 -> 验证 -> 入库
每天下午18:00运行
"""

import json
import os
import re
import sys
import time
import subprocess
import datetime
import shutil
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("请先安装 openpyxl: pip install openpyxl")
    sys.exit(1)

# ========== 配置 ==========
TVLY_PATH = "tvly"
OUTPUT_DIR = Path(__file__).parent
EXCEL_PATH = OUTPUT_DIR / "贵州招聘信息汇总.xlsx"
JSON_DIR = OUTPUT_DIR / "search_temp"
JSON_DIR.mkdir(parents=True, exist_ok=True)

MAX_EXTRACTS = 18   # 每次最多提取几个URL（含习水专属）
XISHUI_SLOTS = 5      # 习水专属提取名额

# Layer 1: 省级大类搜索
SEARCH_QUERIES = [
    {"category": "人才引进", "query": "贵州 人才引进 高层次 急需紧缺 公告 2026 报名", "max_results": 5},
    {"category": "应届大学生", "query": "贵州 应届生 校招 校园招聘 2026届 公告", "max_results": 5},
    {"category": "公务员考试", "query": "贵州省 公务员 招录 选调生 招考 公告 2026", "max_results": 5},
    {"category": "事业单位", "query": "贵州省 事业单位 公开招聘 工作人员 简章 报名 2026", "max_results": 5},
    {"category": "企业招聘", "query": "贵州 国企 名企 社招 招聘公告 茅台 磷化 2026", "max_results": 5},
]

# Layer 2: 9个地级行政区通用搜索
CITY_SEARCHES = [
    ("贵阳", "贵阳市 招聘 事业单位 国企 2026 公告"),
    ("遵义", "遵义市 招聘 事业单位 国企 2026 公告"),
    ("毕节", "毕节市 招聘 事业单位 国企 2026 公告"),
    ("铜仁", "铜仁市 招聘 事业单位 国企 2026 公告"),
    ("六盘水", "六盘水市 招聘 事业单位 国企 2026 公告"),
    ("安顺", "安顺市 招聘 事业单位 国企 2026 公告"),
    ("黔东南", "黔东南州 凯里 招聘 事业单位 2026 公告"),
    ("黔南", "黔南州 都匀 招聘 事业单位 2026 公告"),
    ("黔西南", "黔西南州 兴义 招聘 事业单位 2026 公告"),
]

# Layer 3: 习水专项搜索（精确到县，限定可靠源）
XISHUI_SEARCHES = [
    ("习水-综合", "习水县 招聘 事业单位 国企 公务员 2026 公告"),
    ("习水-教师医疗", "习水县 教师 医院 卫生院 招聘 2026 公告"),
    ("习水-人才引进", "习水县 人才引进 高层次 2026"),
    ("习水-企业", "习水县 习酒 茅台 企业 招聘 2026"),
]

# 习水专用源搜索（直接在可靠招聘网上搜）
XISHUI_DOMAIN_SEARCHES = [
    ("习水-鸿途教育", "习水县 招聘", ["gz.qcstudy.com"]),
    ("习水-163贵州", "习水县 招聘 2026", ["gzdysx.com"]),
]

GUIZHOU_MARKERS = [
    "贵州省", "贵州省政府", "贵阳", "遵义", "毕节", "铜仁", "六盘水", "安顺",
    "黔东南", "黔南", "黔西南", "黔东南州", "黔南州", "黔西南州",
    "仁怀", "习水", "盘州", "凯里", "都匀", "兴义", "清镇",
    "威宁", "大方", "织金", "黔西", "福泉", "镇远", "黎平",
    "赤水", "桐梓", "正安", "湄潭", "余庆", "思南", "德江",
    "贵安新区", "花溪", "观山湖", "南明", "云岩", "乌当", "白云",
    "贵州桥梁", "贵州茅台", "贵州银行", "贵旅", "贵州电网", "贵州高速",
    "贵州农发", "贵州烟草", "贵州磷化", "贵州大学", "贵州师大",
    # 拼音/英文辅助（URL识别）
    "/zunyi/", "/guiyang/", "/bijie/", "/tongren/", "/anshun/",
    "gzdysx", "qcstudy", "guizhou", "gzrsksw", "gzu521",
]

NON_RECRUITMENT_TITLE_KW = [
    # 面试相关
    "面试公告", "面试通知", "面试成绩", "面试人员名单", "面试名单",
    "面试有关事宜", "重新面试", "面试时间",
    # 体检相关
    "体检公告", "体检通知", "体检结果", "进入体检", "体检有关事宜",
    # 成绩/公示
    "成绩公示", "成绩查询", "笔试成绩", "总成绩",
    "拟聘用", "拟录用", "拟聘人员", "录用公示", "聘用公示",
    "拟聘用人员公示", "拟录用人员公示", "拟聘公示",
    # 考察/审查
    "考察公告", "考察名单", "资格复审", "递补公告",
    "资格审查合格", "资格审查通过",
    # 考前/温馨提示
    "温馨提示", "考前提示", "笔试考前",
    # 其他非招聘
    "报名人数统计", "报名情况公告", "取消岗位", "核减岗位",
]

RECRUITMENT_POSITIVE = [
    "招聘公告", "公开招聘", "招聘简章", "校园招聘", "社会招聘",
    "人才引进", "引才公告", "招录公告", "招聘工作人员", "招聘计划",
    "招聘岗位", "招聘对象", "招聘条件", "招考公告", "招考简章",
    "报名时间", "报名方式", "岗位及要求", "招录计划", "招聘信息",
    "公开招聘工作人员", "急需紧缺人才引进",
]


def tvly_api(query_or_url, mode="search", max_results=5, domains=None):
    """统一API调用，自动处理限流重试"""
    safe_name = re.sub(r'[^\w]', '_', query_or_url)[:50]
    date_str = datetime.date.today().strftime('%Y%m%d')
    output_file = JSON_DIR / f"{mode}_{safe_name}_{date_str}.json"

    if mode == "search":
        cmd = [
            TVLY_PATH, "search", query_or_url,
            "--depth", "advanced",
            "--max-results", str(max_results),
            "--time-range", "week",
            "--country", "China",
            "-o", str(output_file),
        ]
        if domains:
            cmd.extend(["--include-domains", ",".join(domains)])
    else:  # extract
        cmd = [
            TVLY_PATH, "extract", query_or_url,
            "--json", "-o", str(output_file),
        ]

    for attempt in range(3):
        try:
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            if result.returncode == 0 and output_file.exists():
                data = read_json_file(output_file)
                if "error" in data:
                    err = str(data.get("error", ""))
                    if "cap_reached" in err or "rate" in err.lower():
                        wait = 60 * (attempt + 1)
                        print(f"    [限流] 等待{wait}秒...")
                        sys.stdout.flush()
                        time.sleep(wait)
                        continue
                return data
        except Exception as e:
            print(f"    API异常: {e}")
            if attempt < 2:
                time.sleep(5)
    return None


def read_json_file(filepath):
    """智能读取JSON文件，自动检测UTF-8/GBK编码"""
    with open(filepath, "rb") as f:
        raw = f.read()
    try:
        return json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        pass
    try:
        return json.loads(raw.decode("gbk"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        pass
    try:
        return json.loads(raw.decode("gb2312"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        pass
    return json.loads(raw.decode("utf-8", errors="replace"))


def is_guizhou(title, content, url=""):
    text = (title or "") + " " + (content or "")[:5000] + " " + (url or "")
    return any(m in text for m in GUIZHOU_MARKERS)


def is_recruitment(title, content):
    t = (title or "").strip()
    body = (content or "")[:5000]
    
    # 标题含排除词 → 直接跳过
    for kw in NON_RECRUITMENT_TITLE_KW:
        if kw in t:
            return False
    
    # 正向匹配优先：有正向关键词就通过
    if any(kw in body for kw in RECRUITMENT_POSITIVE):
        return True
    
    # 无正向词时，检查报名时间 + 排除词不超过1个
    if ("报名时间" in body or "报名方式" in body):
        neg = sum(1 for kw in NON_RECRUITMENT_TITLE_KW if kw in body)
        if neg <= 1:
            return True
    
    return False


def extract_dates(text):
    if not text:
        return "", ""
    today = datetime.date.today()
    patterns = [
        (r'报名时间[：:\s]*(\d{4})年(\d{1,2})月(\d{1,2})日.*?[至\-~—].*?(\d{4})年(\d{1,2})月(\d{1,2})日', 'full'),
        (r'报名时间[：:\s]*(\d{1,2})月(\d{1,2})日.*?[至\-~—].*?(\d{1,2})月(\d{1,2})日', 'range'),
        (r'网上报名时间[：:\s]*(\d{1,2})月(\d{1,2})日.*?[至\-~—].*?(\d{1,2})月(\d{1,2})日', 'range'),
        (r'报名[时期间][：:\s]*(\d{1,2})月(\d{1,2})日.*?[至\-~—].*?(\d{1,2})月(\d{1,2})日', 'range'),
        (r'报名截止[时日期间][：:\s]*(\d{4})年(\d{1,2})月(\d{1,2})日', 'deadline'),
        (r'报名截止[时日期间][：:\s]*(\d{1,2})月(\d{1,2})日', 'deadline_short'),
        (r'即日起[至\-~—]*\s*(\d{1,2})月(\d{1,2})日', 'from_today_short'),
    ]
    for pattern, ptype in patterns:
        match = re.search(pattern, text)
        if match:
            try:
                g = match.groups()
                if ptype == 'full':
                    return f"{g[0]}-{g[1]:0>2}-{g[2]:0>2}", f"{g[3]}-{g[4]:0>2}-{g[5]:0>2}"
                elif ptype == 'range':
                    return f"{today.year}-{g[0]:0>2}-{g[1]:0>2}", f"{today.year}-{g[2]:0>2}-{g[3]:0>2}"
                elif ptype == 'deadline':
                    return "", f"{g[0]}-{g[1]:0>2}-{g[2]:0>2}"
                elif ptype == 'deadline_short':
                    return "", f"{today.year}-{g[0]:0>2}-{g[1]:0>2}"
                elif ptype == 'from_today_short':
                    return str(today), f"{today.year}-{g[0]:0>2}-{g[1]:0>2}"
            except (ValueError, IndexError):
                continue
    return "", ""


def extract_name(title, content):
    name = (title or "").strip()
    name = re.sub(r'[_|｜\-—].*$', '', name).strip()
    name = re.sub(r'【.*?】', '', name).strip()
    name = re.sub(r'^\d{4}年?\s*', '', name).strip()
    if not name or len(name) < 4:
        if content:
            first = content.strip().split("\n")[0]
            first = re.sub(r'^#+\s*', '', first).strip()
            if len(first) >= 4:
                name = first
    return name[:60] if name and len(name) >= 4 else ""


def extract_location(title, content):
    text = (title or "") + " " + (content or "")[:5000]
    locs = []
    priority = ["贵阳", "遵义", "毕节", "铜仁", "六盘水", "安顺",
                "黔东南", "黔南", "黔西南", "仁怀", "习水", "盘州",
                "凯里", "都匀", "兴义", "清镇", "威宁", "大方",
                "织金", "黔西", "福泉", "赤水", "贵安新区", "花溪", "观山湖"]
    for loc in priority:
        if loc in text and loc not in locs:
            locs.append(loc)
    return "、".join(locs[:3]) if locs else "贵州"


def safe_print(*args, **kwargs):
    """安全打印，自动处理终端编码问题"""
    try:
        print(*args, **kwargs)
    except UnicodeEncodeError:
        safe_args = []
        for a in args:
            if isinstance(a, str):
                safe_args.append(a.encode(sys.stdout.encoding or 'utf-8', errors='replace').decode(sys.stdout.encoding or 'utf-8', errors='replace'))
            else:
                safe_args.append(a)
        print(*safe_args, **kwargs)


def should_skip_url(url):
    path = url.split("//")[-1] if "//" in url else url
    parts = path.split("/")
    if len(parts) <= 1 or (len(parts) == 2 and parts[1] == ""):
        return True
    if any(kw in url for kw in ["/search?", "/list/", "/tag/", "/category/"]):
        return True
    return False


# ========== Excel ==========

def load_workbook():
    if EXCEL_PATH.exists():
        return openpyxl.load_workbook(EXCEL_PATH)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "贵州招聘信息"
    headers = ["序号", "类别", "企业/考试名称", "工作/考试地点", "开始时间", "结束时间", "来源链接", "采集时间"]
    thin = Border(left=Side(style="thin"), right=Side(style="thin"),
                  top=Side(style="thin"), bottom=Side(style="thin"))
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
        c.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin
    for i, w in enumerate([6, 10, 40, 16, 14, 14, 55, 12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    return wb


def get_existing_urls(ws):
    existing = set()
    for row in range(2, ws.max_row + 1):
        u = ws.cell(row=row, column=7).value
        if u:
            existing.add(u.strip())
    return existing


def append_record(ws, record, existing_urls):
    url = record["来源链接"].strip()
    if url in existing_urls:
        return False
    next_row = ws.max_row + 1
    colors = {"人才引进": "E2EFDA", "应届大学生": "D9E2F3",
              "公务员考试": "FCE4D6", "事业单位": "FFF2CC", "企业招聘": "E4DFEC",
              "习水招聘": "F8D7DA",
              "贵阳": "E8F0FE", "遵义": "FFF3E0", "毕节": "E8F5E9",
              "铜仁": "F3E5F5", "六盘水": "E0F2F1", "安顺": "F9FBE7",
              "黔东南": "FCE4EC", "黔南": "E1F5FE", "黔西南": "F1F8E9"}
    fill = colors.get(record["类别"], "FFFFFF")
    thin = Border(left=Side(style="thin"), right=Side(style="thin"),
                  top=Side(style="thin"), bottom=Side(style="thin"))
    values = [next_row - 1, record["类别"], record["企业/考试名称"],
              record["工作/考试地点"], record["开始时间"], record["结束时间"],
              record["来源链接"], record["采集时间"]]
    for col, val in enumerate(values, 1):
        c = ws.cell(row=next_row, column=col, value=val)
        c.font = Font(name="微软雅黑", size=10)
        c.border = thin
        c.alignment = Alignment(vertical="center", wrap_text=True)
        if col in (1, 2, 8):
            c.alignment = Alignment(horizontal="center", vertical="center")
        if col not in (1, 2):
            c.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    existing_urls.add(url)
    return True


# ========== 主流程 ==========

def main():
    # 强制 UTF-8 输出，忽略终端编码不支持的字符
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except:
        pass
    
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print("=" * 60)
    print(f"  贵州招聘信息采集 v3.2 - {now}")
    print(f"  策略: 轻量搜索 -> 排序筛选 -> 按需提取 -> 验证入库")
    print("=" * 60)
    sys.stdout.flush()

    wb = load_workbook()
    ws = wb.active
    existing_urls = get_existing_urls(ws)
    print(f"\n[Excel] 已有 {len(existing_urls)} 条记录")

    # ===== Phase 1: 轻量搜索（不带全文） =====
    all_candidates = []  # [(score, url, title, category), ...]
    seen_urls = set()

    for sq in SEARCH_QUERIES:
        cat = sq["category"]
        q = sq["query"]
        print(f"\n[搜索] {cat}: {q[:45]}...")
        sys.stdout.flush()

        data = tvly_api(q, "search", sq["max_results"])
        if not data or "results" not in data:
            print(f"  -> 无结果")
            continue

        results = data["results"]
        added = 0
        for r in results:
            url = r.get("url", "")
            title = r.get("title", "")
            score = r.get("score", 0)
            if not url or url in seen_urls or url in existing_urls:
                continue
            if should_skip_url(url):
                continue
            # 快速过滤非贵州
            if not any(m in (title + url) for m in GUIZHOU_MARKERS[:10]):
                continue
            seen_urls.add(url)
            all_candidates.append((score, url, title, cat))
            added += 1
        print(f"  -> {added} 条候选")
        time.sleep(2)  # 搜索间延迟

    # ===== Phase 1b: 9个地级行政区搜索 =====
    for city, query in CITY_SEARCHES:
        print(f"\n[搜索] {city}市/州: {query[:40]}...")
        sys.stdout.flush()
        data = tvly_api(query, "search", 3)
        if not data or "results" not in data:
            print(f"  -> 无结果")
            continue
        added = 0
        for r in data["results"]:
            url = r.get("url", "")
            title = r.get("title", "")
            score = r.get("score", 0)
            if not url or url in seen_urls or url in existing_urls:
                continue
            if should_skip_url(url):
                continue
            if not any(m in (title + url) for m in GUIZHOU_MARKERS[:10]):
                continue
            seen_urls.add(url)
            all_candidates.append((score, url, title, city))
            added += 1
        print(f"  -> {added} 条候选")
        time.sleep(1.5)

    # ===== Phase 1c: 习水专项搜索 =====
    for label, query in XISHUI_SEARCHES:
        print(f"\n[搜索] {label}: {query[:40]}...")
        sys.stdout.flush()
        data = tvly_api(query, "search", 4)
        if not data or "results" not in data:
            print(f"  -> 无结果")
            continue
        added = 0
        for r in data["results"]:
            url = r.get("url", "")
            title = r.get("title", "")
            score = r.get("score", 0)
            if not url or url in seen_urls or url in existing_urls:
                continue
            if should_skip_url(url):
                continue
            seen_urls.add(url)
            all_candidates.append((score + 0.05, url, title, "习水招聘"))
            added += 1
        print(f"  -> {added} 条候选")
        time.sleep(1.5)

    # ===== Phase 1d: 习水专用源搜索 =====
    for label, query, domains in XISHUI_DOMAIN_SEARCHES:
        print(f"\n[搜索] {label}: {query[:40]}...")
        sys.stdout.flush()
        data = tvly_api(query, "search", 5, domains)
        if not data or "results" not in data:
            print(f"  -> 无结果")
            continue
        added = 0
        for r in data["results"]:
            url = r.get("url", "")
            title = r.get("title", "")
            score = r.get("score", 0)
            if not url or url in seen_urls or url in existing_urls:
                continue
            if should_skip_url(url):
                continue
            seen_urls.add(url)
            all_candidates.append((score + 0.05, url, title, "习水招聘"))
            added += 1
        print(f"  -> {added} 条候选")
        time.sleep(1.5)

    print(f"\n[筛选] 共 {len(all_candidates)} 个候选URL")

    if not all_candidates:
        print("  无候选URL，结束")
        return

    # 按评分排序，习水专属名额 + 全局名额
    all_candidates.sort(key=lambda x: x[0], reverse=True)
    xishui_candidates = [(s, u, t, c) for s, u, t, c in all_candidates if c == "习水招聘"]
    other_candidates = [(s, u, t, c) for s, u, t, c in all_candidates if c != "习水招聘"]
    
    # 全局取(总数-习水名额)个，习水单独取
    global_slots = MAX_EXTRACTS - XISHUI_SLOTS
    top_global = other_candidates[:global_slots]
    top_xishui = xishui_candidates[:XISHUI_SLOTS]
    
    # 合并去重
    seen_top = set()
    top_urls = []
    for item in top_xishui + top_global:
        if item[1] not in seen_top:
            seen_top.add(item[1])
            top_urls.append(item)
    
    print(f"  -> 全局 {len(top_global)} 个 + 习水 {len(top_xishui)} 个 = 共 {len(top_urls)} 个待提取")

    # ===== Phase 2: 逐条提取 + 验证 + 入库 =====
    total_new = 0
    for i, (score, url, _, cat) in enumerate(top_urls):
        print(f"\n[{i+1}/{len(top_urls)}] 提取: {url[:70]}...")
        sys.stdout.flush()

        data = tvly_api(url, "extract")
        if not data or "results" not in data or not data["results"]:
            print(f"    [跳过] 提取失败")
            continue

        r = data["results"][0]
        title = r.get("title", "")
        content = r.get("raw_content", "") or ""

        # ===== 公众号原文追踪 =====
        wx_urls = re.findall(r'https?://mp\.weixin\.qq\.com/s/[^\s"\'<>)]+', content)
        if wx_urls and url not in existing_urls:
            wx_url = wx_urls[0]
            wx_data = tvly_api(wx_url, "extract")
            if wx_data and "results" in wx_data and wx_data["results"]:
                wx_r = wx_data["results"][0]
                wx_t = wx_r.get("title") or ""
                wx_c = wx_r.get("raw_content") or ""
                if wx_c and len(wx_c) > 150:
                    print(f"    [公众号] 追踪到原文")
                    if wx_t and (not title or len(wx_t) > len(title)):
                        title = wx_t
                    content = wx_c
                time.sleep(1.5)

        if len(content) < 150:
            print(f"    [跳过] 内容不足({len(content)}字符)")
            continue

        if not is_guizhou(title, content, url):
            print(f"    [跳过] 非贵州")
            continue

        if not is_recruitment(title, content):
            print(f"    [跳过] 非招聘(面试/体检/公示)")
            continue

        name = extract_name(title, content)
        if not name:
            print(f"    [跳过] 无法提取名称")
            continue

        location = extract_location(title, content)
        start_date, end_date = extract_dates(content)

        record = {
            "类别": cat,
            "企业/考试名称": name,
            "工作/考试地点": location,
            "开始时间": start_date,
            "结束时间": end_date,
            "来源链接": url,
            "采集时间": datetime.date.today().strftime("%Y-%m-%d"),
        }

        if append_record(ws, record, existing_urls):
            total_new += 1
            print(f"    [入库] {name[:45]} | {location} | {start_date}~{end_date}")
        else:
            print(f"    [重复] 跳过")

        time.sleep(3)  # 提取间延迟

    # ===== 保存 =====
    if total_new > 0:
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=1, value=row - 1)
        ws.auto_filter.ref = f"A1:H{ws.max_row}"
        wb.save(EXCEL_PATH)
        desktop = Path.home() / "Desktop" / "贵州招聘信息汇总.xlsx"
        try:
            shutil.copy(EXCEL_PATH, desktop)
            print(f"\n[同步] 已复制到桌面")
        except:
            pass

    print(f"\n{'='*60}")
    print(f"  采集完成！新增 {total_new} 条，累计 {ws.max_row-1} 条")
    print(f"  Excel: {EXCEL_PATH}")
    print(f"{'='*60}")
    sys.stdout.flush()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import traceback
        print(f"\n[FATAL] {e}")
        traceback.print_exc()
        sys.stdout.flush()
        sys.exit(1)
