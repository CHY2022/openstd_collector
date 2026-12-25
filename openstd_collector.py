#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全国标准信息公共服务平台 国家标准清单采集导出工具
=========================================================================
采集来源: https://openstd.samr.gov.cn/bzgk/std/std_list_type
输出:     与附件格式一致的 17 列 Excel 清单（.xlsx）

功能:
  * 服务端渲染列表页, 支持每页 10/25/50/100 条(本程序默认 100 条/页)
  * 自动解析总条数与总页数, 逐页采集
  * 逐条进入详情页补全 CCS / ICS / 归口部门 / 主管部门
  * 断点续传: 缓存已抓内容, 中断后再次运行自动接着抓
  * 多线程加速详情页抓取

用法示例:
  python openstd_collector.py                  # 采集【推荐性国家标准】全部
  python openstd_collector.py --category 1     # 采集【强制性国家标准】
  python openstd_collector.py --category 3     # 采集【指导性技术文件】
  python openstd_collector.py --pages 5        # 仅采集前 5 页(快速试跑)
  python openstd_collector.py --no-detail      # 不抓详情页(更快, 缺 CCS/ICS/归口/主管)
  python openstd_collector.py --threads 24     # 详情页并发线程数
  python openstd_collector.py --fresh          # 清空缓存, 从头重新采集
"""

import argparse
import html as htmllib
import json
import math
import os
import re
import sys
import threading
import time

try:
    import requests
except ImportError:
    print("缺少依赖 requests, 请先执行:  pip install -r requirements.txt")
    sys.exit(1)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("缺少依赖 openpyxl, 请先执行:  pip install -r requirements.txt")
    sys.exit(1)


# ------------------------------------------------------------------ 常量
BASE_URL = "https://openstd.samr.gov.cn"
LIST_URL = BASE_URL + "/bzgk/std/std_list_type"
DETAIL_URL = BASE_URL + "/bzgk/std/newGbInfo"

CATEGORIES = {
    "1": ("强制性国家标准", "强制性", "强制性国家标准"),
    "2": ("推荐性国家标准", "推荐性", "推荐性国家标准"),
    "3": ("指导性技术文件", "指导性", "指导性技术文件"),
}

SOURCE_NAME = "全国标准信息公共服务平台"

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36")

# 附件要求的 17 列顺序
COLUMNS = [
    "标准号", "标准名称", "标准层级", "状态", "性质", "标准类别",
    "发布日期", "实施日期", "归口单位", "执行单位", "主管部门",
    "全部代替标准", "被代替标准", "中国标准分类号", "国际标准分类号",
    "来源", "详情链接",
]

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.path.join(THIS_DIR, "cache")

# ------------------------------------------------------------------ 正则
ROW_RE = re.compile(r"<tr>\s*<td>\s*(\d+)\s*</td>([\s\S]*?)</tr>")
TD_RE = re.compile(r"<td[^>]*>([\s\S]*?)</td>")
HCNO_RE = re.compile(r"showInfo\('([^']+)'\)")
DATE_RE = re.compile(r"(\d{4}-\d{2}-\d{2})")
TAG_RE = re.compile(r"<[^>]+>")

_thread_local = threading.local()
_print_lock = threading.Lock()


def log(msg):
    with _print_lock:
        print(msg, flush=True)


# ------------------------------------------------------------------ HTTP
def new_session():
    s = requests.Session()
    s.headers.update({
        "User-Agent": UA,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
        "Referer": LIST_URL,
    })
    return s


def get_session():
    """每个线程独立 session, 避免多线程共用连接池出问题。"""
    if not hasattr(_thread_local, "s"):
        _thread_local.s = new_session()
    return _thread_local.s


def atomic_dump(obj, path):
    """原子写入 JSON: 先写临时文件再替换, 避免中断破坏缓存。"""
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False)
    os.replace(tmp, path)


def http_get(url, params=None, retries=5, timeout=30):
    """带重试的 GET, 返回 utf-8 文本。"""
    session = get_session()
    last_err = None
    for i in range(retries):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                r.encoding = "utf-8"
                return r.text
            last_err = "HTTP %s" % r.status_code
        except Exception as e:  # noqa
            last_err = str(e)
        time.sleep(1.0 * (i + 1))
    raise RuntimeError("请求失败 %s : %s" % (url, last_err))


# ------------------------------------------------------------------ 解析
def strip_tags(html_text):
    t = re.sub(r"<script[\s\S]*?</script>", "", html_text)
    t = re.sub(r"<style[\s\S]*?</style>", "", t)
    t = TAG_RE.sub("|", t)
    t = t.replace("&nbsp;", " ").replace("&amp;", "&")
    t = re.sub(r"[|\s]+", "|", t)
    return t


def parse_total(html_text):
    """解析列表页 '共 63077 条标准'。"""
    t = strip_tags(html_text)
    m = re.search(r"共\|\s*(\d+)\s*\|?条标准", t)
    if m:
        return int(m.group(1))
    m = re.search(r"(\d+)\s*\|?条标准", t)
    if m:
        return int(m.group(1))
    return None


def parse_list_page(html_text):
    """解析一页列表, 返回行字典列表。"""
    rows = []
    for m in ROW_RE.finditer(html_text):
        body = m.group(2)
        tds = TD_RE.findall(body)
        if len(tds) < 7:
            continue
        code = htmllib.unescape(TAG_RE.sub("", tds[0])).strip()
        if not code:
            continue
        hm = HCNO_RE.search(tds[0])
        hcno = hm.group(1) if hm else ""
        name = htmllib.unescape(TAG_RE.sub("", tds[2])).strip()
        status = htmllib.unescape(TAG_RE.sub("", tds[3])).strip()
        pm = DATE_RE.search(tds[4])
        im = DATE_RE.search(tds[5])
        rows.append({
            "hcno": hcno,
            "code": code,
            "name": name,
            "status": status,
            "publish": pm.group(1) if pm else "",
            "implement": im.group(1) if im else "",
        })
    return rows


def parse_detail(html_text):
    """解析详情页扩展字段。"""
    t = strip_tags(html_text)

    def grab(pat):
        mm = re.search(pat, t)
        return mm.group(1).strip() if mm else ""

    return {
        "ccs": grab(r"中国标准分类号（CCS）\|\s*([^|]*?)\s*\|"),
        "ics": grab(r"国际标准分类号（ICS）\|\s*([^|]*?)\s*\|"),
        "dept": grab(r"主管部门\|\s*([^|]*?)\s*\|"),
        "gk": grab(r"归口部门\|\s*([^|]*?)\s*\|"),
    }


# ------------------------------------------------------------------ 采集
def collect_list(session, category, page_size, max_pages, list_cache):
    if os.path.exists(list_cache):
        with open(list_cache, encoding="utf-8") as f:
            cache = json.load(f)
        rows = cache.get("rows", [])
        done_pages = set(cache.get("pages", []))
        total = cache.get("total")
        log("[列表] 读取缓存: 已抓 %d 条 / %d 页" % (len(rows), len(done_pages)))
    else:
        rows, done_pages, total = [], set(), None

    if total is None:
        html_text = http_get(LIST_URL, params={
            "p.p1": category, "p.p90": "circulation_date",
            "p.p91": "desc", "page": 1, "pageSize": page_size})
        total = parse_total(html_text)

    if max_pages > 0:
        total_pages = max_pages
    elif total:
        total_pages = math.ceil(total / page_size)
    else:
        total_pages = 0

    log("[列表] 该类标准共 %s 条, 每页 %d 条, 计划采集 %d 页"
        % (total, page_size, total_pages))

    for page in range(1, total_pages + 1):
        if page in done_pages:
            continue
        page_rows = []
        for attempt in range(4):
            try:
                html_text = http_get(LIST_URL, params={
                    "p.p1": category, "p.p90": "circulation_date",
                    "p.p91": "desc", "page": page, "pageSize": page_size})
                page_rows = parse_list_page(html_text)
                break
            except Exception as e:  # noqa
                log("[列表] 第 %d 页第 %d 次失败: %s" % (page, attempt + 1, e))
                time.sleep(2)
        rows.extend(page_rows)
        done_pages.add(page)
        with open(list_cache, "w", encoding="utf-8") as f:
            json.dump({"rows": rows, "pages": sorted(done_pages), "total": total},
                      f, ensure_ascii=False)
        if page % 10 == 0 or page == total_pages:
            log("[列表] 进度 %d/%d 页, 累计 %d 条" % (page, total_pages, len(rows)))
        if not page_rows and max_pages == 0:
            log("[列表] 第 %d 页无数据, 提前结束" % page)
            break

    # 按 hcno 去重(保序)
    seen = set()
    uniq = []
    for r in rows:
        key = r.get("hcno") or r.get("code")
        if key in seen:
            continue
        seen.add(key)
        uniq.append(r)
    return uniq, total


def collect_details(rows, detail_cache, threads, delay):
    if os.path.exists(detail_cache):
        with open(detail_cache, encoding="utf-8") as f:
            details = json.load(f)
    else:
        details = {}

    todo = [r["hcno"] for r in rows if r.get("hcno") and r["hcno"] not in details]
    if not todo:
        log("[详情] 缓存已覆盖全部 %d 条" % len(rows))
        return details

    log("[详情] 待抓取 %d 条, 并发 %d 线程" % (len(todo), threads))
    lock = threading.Lock()
    counter = {"done": 0}

    def worker(hcno):
        try:
            html_text = http_get(DETAIL_URL, params={"hcno": hcno}, retries=4)
            info = parse_detail(html_text)
        except Exception:  # noqa
            info = {"ccs": "", "ics": "", "dept": "", "gk": ""}
        if delay:
            time.sleep(delay)
        with lock:
            details[hcno] = info
            counter["done"] += 1
            if counter["done"] % 500 == 0:
                with open(detail_cache, "w", encoding="utf-8") as f:
                    json.dump(details, f, ensure_ascii=False)
                log("[详情] 进度 %d/%d" % (counter["done"], len(todo)))

    from concurrent.futures import ThreadPoolExecutor, as_completed
    with ThreadPoolExecutor(max_workers=threads) as ex:
        futs = [ex.submit(worker, h) for h in todo]
        for _ in as_completed(futs):
            pass

    with open(detail_cache, "w", encoding="utf-8") as f:
        json.dump(details, f, ensure_ascii=False)
    log("[详情] 完成, 缓存共 %d 条" % len(details))
    return details


# ------------------------------------------------------------------ 导出
def export_xlsx(rows, details, category, out_path):
    cat_name, nature, category_kind = CATEGORIES[category]

    wb = Workbook()
    ws = wb.active
    ws.title = cat_name

    head_font = Font(bold=True, color="FFFFFF", size=11)
    head_fill = PatternFill("solid", fgColor="4472C4")
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center", wrap_text=False)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(COLUMNS)
    for c in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = center
        cell.border = border
    ws.freeze_panes = "A2"

    for r in rows:
        d = details.get(r.get("hcno", ""), {})
        link = ("%s?hcno=%s" % (DETAIL_URL, r["hcno"])) if r.get("hcno") else ""
        ws.append([
            r.get("code", ""),            # 标准号
            r.get("name", ""),            # 标准名称
            "国家标准",                    # 标准层级
            r.get("status", ""),          # 状态
            nature,                       # 性质
            category_kind,                # 标准类别
            r.get("publish", ""),         # 发布日期
            r.get("implement", ""),       # 实施日期
            d.get("gk", ""),              # 归口单位
            "",                           # 执行单位(平台未提供)
            d.get("dept", ""),            # 主管部门
            "",                           # 全部代替标准(平台未提供)
            "",                           # 被代替标准(平台未提供)
            d.get("ccs", ""),             # 中国标准分类号
            d.get("ics", ""),             # 国际标准分类号
            SOURCE_NAME,                  # 来源
            link,                         # 详情链接
        ])

    widths = [22, 48, 12, 10, 8, 16, 12, 12, 26, 14, 26, 16, 16, 16, 16, 24, 46]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row,
                            min_col=1, max_col=len(COLUMNS)):
        for cell in row:
            cell.border = border
            cell.alignment = left
        row[0].alignment = left
        row[2].alignment = center
        row[3].alignment = center

    wb.save(out_path)
    log("[导出] 已写入 %s  (%d 行数据)" % (out_path, len(rows)))


# ------------------------------------------------------------------ 主流程
def parse_args():
    ap = argparse.ArgumentParser(
        description="全国标准信息公共服务平台 国家标准清单采集导出工具")
    ap.add_argument("--category", default="2", choices=["1", "2", "3"],
                    help="1=强制性国家标准 2=推荐性国家标准 3=指导性技术文件")
    ap.add_argument("--pages", type=int, default=0,
                    help="仅采集前 N 页(调试用), 0=全部")
    ap.add_argument("--page-size", type=int, default=100,
                    help="每页条数(10/25/50/100), 默认 100")
    ap.add_argument("--threads", type=int, default=16, help="详情页并发线程数")
    ap.add_argument("--delay", type=float, default=0.0, help="每次详情请求后的延时(秒)")
    ap.add_argument("--no-detail", action="store_true", help="跳过详情页抓取")
    ap.add_argument("--fresh", action="store_true", help="清空缓存重新采集")
    ap.add_argument("--out", default="", help="输出文件名")
    return ap.parse_args()


def main():
    args = parse_args()
    os.makedirs(CACHE_DIR, exist_ok=True)
    cat_name = CATEGORIES[args.category][0]

    log("=" * 68)
    log("  全国标准信息公共服务平台  ——  %s  清单采集" % cat_name)
    log("=" * 68)

    list_cache = os.path.join(CACHE_DIR, "list_%s.json" % args.category)
    detail_cache = os.path.join(CACHE_DIR, "detail_%s.json" % args.category)
    if args.fresh:
        for f in (list_cache, detail_cache):
            if os.path.exists(f):
                os.remove(f)
        log("[缓存] 已清空")

    session = new_session()

    try:
        rows, total = collect_list(session, args.category, args.page_size,
                                   args.pages, list_cache)
        log("[列表] 采集完成, 去重后 %d 条" % len(rows))

        if args.no_detail:
            details = {}
        else:
            details = collect_details(rows, detail_cache, args.threads, args.delay)
    except KeyboardInterrupt:
        log("\n[中断] 已保存缓存, 下次运行可继续。")
        return

    out_path = args.out or os.path.join(
        THIS_DIR, "%s清单.xlsx" % cat_name)
    if not os.path.isabs(out_path):
        out_path = os.path.join(THIS_DIR, out_path)
    export_xlsx(rows, details, args.category, out_path)

    log("-" * 68)
    log("全部完成! 文件位置: %s" % out_path)


if __name__ == "__main__":
    main()
