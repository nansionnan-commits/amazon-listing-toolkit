# -*- coding: utf-8 -*-
"""
search_core.py —— 亚马逊关键词批量搜索（前台真实搜索结果页）
==========================================================
原理：用调试端口的 Edge/Chrome 打开前台搜索页，读渲染后的 DOM，
      取「总结果数 + 首页商品（ASIN/标题/价格/FBA或FBM/配送文案/主图）」，
      汇总成两份 Excel（汇总 + 明细）。

不依赖 playwright，只依赖 cdp.py。
"""

import json
import os
import re
import time
import urllib.parse
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import cdp

SITES = {
    "com": "www.amazon.com",
    "ca": "www.amazon.ca",
    "au": "www.amazon.com.au",
    "mx": "www.amazon.com.mx",
    "uk": "www.amazon.co.uk",
    "de": "www.amazon.de",
    "fr": "www.amazon.fr",
    "it": "www.amazon.it",
    "es": "www.amazon.es",
    "jp": "www.amazon.co.jp",
}


EXTRACT_JS = r"""
(function() {
    let infoText = '';
    const infoBar = document.querySelector('[data-component-type="s-result-info-bar"]');
    if (infoBar) infoText = infoBar.textContent.trim().replace(/\s+/g, ' ');

    let total = 0, isOver = false;
    let m = infoText.match(/over\s+([\d.,\s]+)\s*(?:results?|résultats?|Ergebnisse|risultati|resultados|件)/i);
    if (m) { total = parseInt(m[1].replace(/[^\d]/g, ''), 10); isOver = true; }
    if (!total) {
        m = infoText.match(/([\d.,\s]+)\s*(?:results?|résultats?|Ergebnisse|risultati|resultados|件)/i);
        if (m) total = parseInt(m[1].replace(/[^\d]/g, ''), 10);
    }
    if (!total) {
        m = infoText.match(/of\s+(?:over\s+)?([\d.,\s]+)/i);
        if (m) total = parseInt(m[1].replace(/[^\d]/g, ''), 10);
    }

    const products = [];
    document.querySelectorAll('div[data-component-type="s-search-result"]').forEach(card => {
        const asin = card.getAttribute('data-asin') || '';
        if (!asin) return;

        let title = '';
        const t = card.querySelector('h2 a span') || card.querySelector('h2 span') || card.querySelector('h2');
        if (t) title = t.textContent.trim();

        let imgUrl = '';
        const im = card.querySelector('img.s-image');
        if (im) imgUrl = im.src;

        let price = '';
        const pm = card.querySelector('span.a-price span.a-offscreen')
                || card.querySelector('span.a-price-whole');
        if (pm) price = pm.textContent.trim();

        let delivery = '';
        const db = card.querySelector('.udm-delivery-block')
                || card.querySelector('[data-cy="delivery-recipe"]')
                || card.querySelector('.a-row.a-size-base.a-color-secondary');
        if (db) {
            const clone = db.cloneNode(true);
            clone.querySelectorAll('script, style').forEach(s => s.remove());
            delivery = clone.textContent.trim().replace(/\s+/g, ' ').substring(0, 220);
        }

        // 搜索卡片没有 Prime 徽标、也没有 Ships from/Sold by，只能按配送报价粗判：
        // 付运费($x.xx delivery) -> 多为自发货 FBM；免费配送/Join Prime -> 多为 FBA
        let hay = delivery.replace(/on\s*\$[\d.,]+\s*of\s*items\s+shipped\s+by\s+amazon/gi, ' ');
        hay = hay.replace(/items\s+shipped\s+by\s+amazon/gi, ' ');
        let kind = '未知';
        const paid = /\$\s*[\d.,]+\s*(delivery|shipping)/i.test(hay);
        const free = /free\s+(delivery|shipping)/i.test(hay);
        const primePrompt = /join\s+prime|prime\s+members/i.test(hay);
        if (paid && !free) kind = 'FBM';
        else if (free || primePrompt) kind = 'FBA';
        products.push({
            asin, title, imgUrl, price,
            fulfillment: kind,
            delivery
        });
    });

    return JSON.stringify({infoText, total, isOver, count: products.length, products});
})()
"""


def read_keywords(text):
    """按行切分并去重（大小写不敏感，保留第一次出现的写法）。"""
    out, seen = [], set()
    for line in (text or "").replace("\r", "\n").split("\n"):
        kw = line.strip()
        if not kw:
            continue
        k = kw.lower()
        if k in seen:
            continue
        seen.add(k)
        out.append(kw)
    return out


def _new_page(port, site, log=print):
    host = SITES.get(site, SITES["com"])
    return cdp.new_tab(port, f"https://{host}/")


def search_one(page, keyword, site="com", log=print, settle=4.0):
    host = SITES.get(site, SITES["com"])
    url = f"https://{host}/s?k={urllib.parse.quote(keyword)}"
    page.goto(url, timeout=35)
    # 等结果网格出现（最多 8 秒）
    page.wait_for_selector('div[data-component-type="s-search-result"], [data-component-type="s-result-info-bar"]',
                           timeout=8000)
    time.sleep(settle)
    raw = page.evaluate(EXTRACT_JS)
    if not raw:
        return None
    data = json.loads(raw)
    prods = data.get("products", [])
    fba = sum(1 for p in prods if p["fulfillment"] == "FBA")
    fbm = sum(1 for p in prods if p["fulfillment"] == "FBM")
    unknown = len(prods) - fba - fbm
    return {
        "keyword": keyword,
        "url": url,
        "total": data.get("total", 0),
        "is_over": data.get("isOver", False),
        "page_count": len(prods),
        "fba": fba,
        "fbm": fbm,
        "unknown": unknown,
        "pct": round(fba / len(prods) * 100) if prods else 0,
        "products": prods,
    }


# ------------------------------------------------------------------ Excel 输出
HEAD_FILL = PatternFill("solid", start_color="FF9900", end_color="FF9900")
HEAD_FONT = Font(bold=True, color="FFFFFF", size=11)
THIN = Border(*[Side(style="thin")] * 4)
CENTER = Alignment(horizontal="center", vertical="center")


def export(results, out_dir, site="com"):
    os.makedirs(out_dir, exist_ok=True)
    wb = openpyxl.Workbook()

    # ---- sheet1 汇总
    ws1 = wb.active
    ws1.title = "汇总"
    heads = ["关键词", "总结果数", "首页商品", "FBA(推断)", "FBM(推断)", "待核验", "FBA占比"]
    for c, h in enumerate(heads, 1):
        cell = ws1.cell(row=1, column=c, value=h)
        cell.fill, cell.font, cell.alignment, cell.border = HEAD_FILL, HEAD_FONT, CENTER, THIN

    r = 2
    for it in results:
        total = f"{it['total']:,}+" if it["is_over"] else (f"{it['total']:,}" if it["total"] else "—")
        ws1.cell(row=r, column=1, value=it["keyword"]).border = THIN
        ws1.cell(row=r, column=2, value=total).border = THIN
        ws1.cell(row=r, column=3, value=it["page_count"]).border = THIN
        ws1.cell(row=r, column=4, value=it["fba"]).border = THIN
        ws1.cell(row=r, column=5, value=it["fbm"]).border = THIN
        ws1.cell(row=r, column=6, value=it.get("unknown", 0)).border = THIN
        pc = ws1.cell(row=r, column=7, value=f"{it['pct']}%")
        pc.border, pc.alignment = THIN, CENTER
        if it["pct"] >= 80:
            pc.font = Font(bold=True, color="C00000")
        r += 1

    for col, w in zip("ABCDEFG", (38, 12, 12, 11, 11, 10, 11)):
        ws1.column_dimensions[col].width = w
    ws1.freeze_panes = "A2"

    # ---- sheet2 明细
    ws2 = wb.create_sheet("明细")
    heads2 = ["关键词", "总结果数", "首页商品", "排名", "ASIN", "标题", "价格",
              "配送方式(推断)", "配送信息", "主图URL", "商品链接"]
    for c, h in enumerate(heads2, 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.fill, cell.font, cell.alignment, cell.border = HEAD_FILL, HEAD_FONT, CENTER, THIN

    r = 2
    for it in results:
        total = f"{it['total']:,}+" if it["is_over"] else (f"{it['total']:,}" if it["total"] else "—")
        host = SITES.get(site, SITES["com"])
        for idx, p in enumerate(it["products"], 1):
            vals = [it["keyword"], total, it["page_count"], idx, p["asin"], p["title"],
                    p["price"], p["fulfillment"], p["delivery"], p["imgUrl"],
                    f"https://{host}/dp/{p['asin']}"]
            for c, v in enumerate(vals, 1):
                cell = ws2.cell(row=r, column=c, value=v)
                cell.border = THIN
            r += 1

    widths = [30, 11, 10, 6, 13, 60, 11, 10, 46, 44, 34]
    for i, w in enumerate(widths, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"

    now = datetime.now()
    safe_kw = re.sub(r'[\\/:*?"<>|]', "-", results[0]["keyword"]) if results else "结果"
    safe_kw = safe_kw[:40]
    name = f"{now:%Y%m%d}-前台搜索-{safe_kw}-{now:%H点%M分%S秒}.xlsx"
    path = os.path.join(out_dir, name)
    wb.save(path)
    return path


def run(keywords, site="com", port=9222, out_dir=None, log=print, settle=4.0):
    """批量跑关键词，返回 (结果列表, excel 路径)。"""
    if not cdp.port_alive(port):
        log("调试浏览器没开，无法搜索。请先点「启动浏览器」。")
        return [], None
    results = []
    page = None
    try:
        page = _new_page(port, site, log=log)
        for i, kw in enumerate(keywords, 1):
            log(f"[{i}/{len(keywords)}] {kw}")
            try:
                it = search_one(page, kw, site=site, log=log, settle=settle)
            except Exception as e:  # noqa
                log(f"    失败：{repr(e)[:120]}")
                it = None
            if not it:
                log("    没取到结果，跳过")
                continue
            log(f"    总结果 {it['total']}{'+' if it['is_over'] else ''}｜首页 {it['page_count']}"
                f"｜FBA {it['fba']}｜FBM {it['fbm']}｜待核验 {it.get('unknown', 0)}｜FBA占比 {it['pct']}%")
            results.append(it)
            time.sleep(1.2)
    finally:
        if page is not None:
            cdp.close_tab(port, page.target_id)
            page.close()
    if not results:
        return [], None
    path = export(results, out_dir or os.path.join(os.getcwd(), "抓取结果"), site=site)
    log(f"已保存：{path}")
    return results, path