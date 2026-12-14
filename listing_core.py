# -*- coding: utf-8 -*-
"""
亚马逊 Listing 批量抓取工具（美国站为主，可切换站点）
=====================================================
抓取字段：
  标题 / 品牌 / 亮点(bullet 顶部标语) / 五点描述 / 产品描述(长描) /
  全部变体：变体名称、变体 ASIN、价格、配送时间、运费 /
  （可选扩展）主图、副图、A+、视频链接

输入：
  - asins.txt（每行一个 ASIN，或一条完整亚马逊商品链接）
  - 命令行直接传：python amazon_listing_scraper.py B0XXXXXXXX https://www.amazon.com/...

输出（在 output 目录下）：
  - listing_结果.xlsx      结构化表格，每个变体一行
  - listing_结果.csv       同上，CSV 备份
  - listing_文案.txt       纯文本分块，方便直接复制文案
  - 可选：图片/视频素材清单 assets_清单.csv

作者备注：本工具仅用于个人竞品调研与 Listing 文案参考，请遵守目标站点规则与 robots 协议。
"""

import os
import re
import sys
import csv
import time
import json
import random
import hashlib
import argparse
from datetime import datetime

import requests
import cloudscraper
from bs4 import BeautifulSoup

# 浏览器渲染通道：自研 CDP 客户端（不依赖 playwright / selenium，打包更小更稳）
try:
    import cdp
    import browser as _browser_mod
    _PLAYWRIGHT_OK = True
except Exception:  # noqa
    _PLAYWRIGHT_OK = False


def app_dir():
    """程序所在目录。打包成 exe 后取 exe 所在目录，避免写进临时解压目录。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


# ----------------------------------------------------------------------------
# 基础配置
# ----------------------------------------------------------------------------
BASE_DIR = app_dir()
OUTPUT_DIR = os.path.join(BASE_DIR, "抓取结果")
ASIN_RE = re.compile(r"\bB0[A-Z0-9]{8}\b")

# 站点域名映射（需要其他站点在这里加一行即可）
SITE_HOSTS = {
    "com": "www.amazon.com",
    "ca": "www.amazon.ca",
    "au": "www.amazon.com.au",
    "mx": "www.amazon.com.mx",
    "br": "www.amazon.com.br",
    "uk": "www.amazon.co.uk",
    "de": "www.amazon.de",
    "fr": "www.amazon.fr",
    "it": "www.amazon.it",
    "es": "www.amazon.es",
    "nl": "www.amazon.nl",
    "se": "www.amazon.se",
    "pl": "www.amazon.pl",
    "jp": "www.amazon.co.jp",
    "in": "www.amazon.in",
    "sg": "www.amazon.sg",
    "ae": "www.amazon.ae",
    "sa": "www.amazon.sa",
}

# 站点中文/英文别名，便于人肉输入
SITE_ALIASES = {
    "美国": "com", "us": "com", "usa": "com", "美国站": "com",
    "加拿大": "ca", "加国": "ca", "ca站": "ca",
    "澳洲": "au", "澳大利亚": "au", "au站": "au",
    "墨西哥": "mx", "墨西": "mx", "mx站": "mx",
    "巴西": "br", "br站": "br",
    "英国": "uk", "英": "uk", "uk站": "uk", "gb": "uk",
    "德国": "de", "de站": "de",
    "法国": "fr", "fr站": "fr",
    "意大利": "it", "it站": "it",
    "西班牙": "es", "es站": "es",
    "荷兰": "nl", "nl站": "nl",
    "瑞典": "se", "se站": "se",
    "波兰": "pl", "pl站": "pl",
    "日本": "jp", "日": "jp", "jp站": "jp",
    "印度": "in", "in站": "in",
    "新加坡": "sg", "sg站": "sg",
    "阿联酋": "ae", "ae站": "ae",
    "沙特": "sa", "sa站": "sa",
}

DEFAULT_HEADERS = {
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
}

# 桌面端 UA 池，避免单一指纹被识别
UA_POOL = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:133.0) Gecko/20100101 Firefox/133.0",
]


# ----------------------------------------------------------------------------
# 工具函数
# ----------------------------------------------------------------------------
def clean_text(text):
    """清理空白字符、换行，保留单空格。"""
    if text is None:
        return ""
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def extract_asin(raw):
    """从 ASIN 或链接中提取单个 10 位 ASIN（取第一个）。"""
    raw = raw.strip()
    if not raw:
        return None
    m = ASIN_RE.search(raw)
    return m.group(0) if m else None


def extract_asins(raw):
    """从一段文本里提取所有 ASIN；支持同一行用逗号、空格、分号、竖线等分隔。"""
    if not raw:
        return []
    return ASIN_RE.findall(raw)


def build_url(asin, site="com"):
    host = SITE_HOSTS.get(site, SITE_HOSTS["com"])
    return f"https://{host}/dp/{asin}"


def detect_site_from_url(text):
    """从亚马逊链接里识别站点代码；识别不出返回 None。"""
    if not text:
        return None
    low = text.lower()
    # 长域名优先，避免 amazon.com.mx 被 amazon.com 抢先匹配
    for code, host in sorted(SITE_HOSTS.items(), key=lambda kv: -len(kv[1])):
        if host in low:
            return code
    return None


def detect_site_from_word(token):
    """从单独一个词里识别站点（支持 us/ca/美国/加拿大 等写法）。"""
    if not token:
        return None
    t = token.strip().strip(",;|，；").lower()
    if t in SITE_HOSTS:
        return t
    if t in SITE_ALIASES:
        return SITE_ALIASES[t]
    for alias, code in SITE_ALIASES.items():
        if alias.isascii():
            continue
        if alias in token:
            return code
    return None


def parse_input_lines(raw, default_site="com"):
    """
    解析多行输入，同一行支持多个 ASIN（逗号/空格/分号/竖线分隔）：
      B0AAAAAAAA,B0BBBBBBBB,B0CCCCCCCC   → 一行多个，全部按默认站点
      B0XXXXXXXX               → 用默认站点
      B0XXXXXXXX, CA           → 站点标识就近归属前一个 ASIN
      B0XXXXXXXX 加拿大          → 中文站点名
      https://www.amazon.ca/dp/B0XXXXXXXX  → 自动按域名识别站点
    返回 [{"asin":..., "site":..., "raw":...}]，按 (asin, site) 去重保序。
    """
    items, seen = [], set()
    for line in (raw or "").splitlines():
        line = line.strip()
        if not line:
            continue
        line_site = detect_site_from_url(line)
        parts = [p for p in re.split(r"[,;|，；、\t ]+", line) if p]
        found = []  # [[asin, site_or_None], ...]
        for part in parts:
            asins = ASIN_RE.findall(part.upper())
            if asins:
                for a in asins:
                    found.append([a, line_site])
                continue
            s = detect_site_from_word(part)
            if s and found and not found[-1][1]:
                found[-1][1] = s   # 站点词归属紧邻的上一个 ASIN

        for asin, site in found:
            site = site or default_site
            key = (asin, site)
            if key in seen:
                continue
            seen.add(key)
            items.append({"asin": asin, "site": site, "raw": line})
    return items


def parse_fulfillment(soup, html=""):
    """
    判定 FBA / FBM。
    依据详情页配送文案：出现 "Shipped by Amazon" / "Ships from Amazon" /
    "Sold by Amazon" 判 FBA；出现 "Ships from and sold by <第三方卖家>" 判 FBM。
    返回 (配送方式, 证据文本)
    """
    text = ""
    node = soup.select_one(
        "#fulfillerInfoFeatureGroup, #merchant-info, #tabular-buybox, "
        "#buybox, #rightCol, #deliveryBlockMessage"
    )
    if node:
        text = clean_text(node.get_text(" ", strip=True))
    if not text and html:
        raw = re.sub(r"<[^>]+>", " ", html)
        text = clean_text(raw)
    low = text.lower()

    # 去掉「满 $25 由 Amazon 配送免运费」这类通用话术，否则会把所有商品误判成 FBA
    text = re.sub(r"on\s*\$\s*[\d.,]+\s*of\s*items\s+shipped\s+by\s+amazon", " ", text, flags=re.I)
    text = re.sub(r"items\s+shipped\s+by\s+amazon", " ", text, flags=re.I)
    text = re.sub(r"\s+", " ", text)

    fba_pat = re.compile(
        r"(shipped\s+by\s+amazon|ships\s+from\s+amazon|sold\s+by\s+amazon|"
        r"fulfilled\s+by\s+amazon|sold\s+by\s+and\s+fulfilled\s+by\s+amazon)",
        re.I,
    )
    fbm_pat = re.compile(r"ships\s+from\s+and\s+sold\s+by\s+([^.|]{1,60})", re.I)

    m_fbm = fbm_pat.search(text)
    if m_fbm:
        seller = clean_text(m_fbm.group(1))
        if "amazon" in seller.lower():
            return "FBA", clean_text(m_fbm.group(0))[:120]
        return "FBM", f"{clean_text(m_fbm.group(0))[:120]}"

    if fba_pat.search(text):
        m = fba_pat.search(text)
        start = max(0, m.start() - 20)
        return "FBA", clean_text(text[start:m.end() + 40])[:120]

    # 第三方卖家（FBM）常见提示：不享受免邮、需另付运费
    fbm_hint = re.search(
        r"(not eligible for (free |prime )?delivery|shipping fee may apply|"
        r"this item cannot be shipped to|sold by [a-z0-9])",
        text, re.I,
    )
    if fbm_hint:
        return "FBM", clean_text(text[max(0, fbm_hint.start() - 20):fbm_hint.end() + 40])[:120]

    # 兜底：用配送报价推断。付运费（$x.xx delivery）多为第三方自发货；
    # 全程免费配送（FREE Shipping / FREE delivery）多为 Amazon 配送。
    pay = re.search(r"\$\s*[\d.,]+\s*(?:delivery|shipping)", text, re.I)
    free = re.search(r"free\s+(?:shipping|delivery)", text, re.I)
    if pay and not free:
        return "FBM", clean_text(text[max(0, pay.start() - 20):pay.end() + 20])[:120]
    if free:
        return "FBA", clean_text(text[max(0, free.start() - 20):free.end() + 20])[:120]

    return "未知", ""


def parse_availability(soup):
    """库存状态：有货 / 缺货 / 空。缺货时页面没有购买框，配送信息自然抓不到。"""
    node = soup.select_one("#availability, #outOfStock")
    txt = clean_text(node.get_text(" ", strip=True)) if node else ""
    if re.search(r"currently unavailable|out of stock|temporarily out of stock", txt, re.I):
        return "缺货"
    if re.search(r"in stock", txt, re.I):
        return "有货"
    return ""


def make_scraper():
    """创建带浏览器指纹的请求会话。"""
    scraper = cloudscraper.create_scraper(
        browser={"browser": "chrome", "platform": "windows", "mobile": False},
        delay=10,
    )
    scraper.headers.update(DEFAULT_HEADERS)
    scraper.headers["User-Agent"] = random.choice(UA_POOL)
    return scraper


def fetch_page(scraper, url, retries=3, pause=(2.0, 4.5)):
    """请求页面，带重试与随机停顿；返回 HTML 文本，失败返回 None。"""
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            resp = scraper.get(url, timeout=25)
            # 被机器人拦截 / 验证页
            if resp.status_code in (503, 502, 429):
                last_err = f"HTTP {resp.status_code}（限流/拦截）"
                time.sleep(random.uniform(*pause) * attempt)
                continue
            if resp.status_code != 200:
                last_err = f"HTTP {resp.status_code}"
                time.sleep(random.uniform(*pause))
                continue
            html = resp.text
            if self_test_blocked(html):
                last_err = "页面出现机器人校验/验证码"
                time.sleep(random.uniform(*pause) * attempt)
                continue
            return html
        except Exception as e:  # noqa
            last_err = str(e)
            time.sleep(random.uniform(*pause))
    print(f"  [静态通道] {last_err}，改用浏览器渲染… -> {url}")
    return None


def self_test_blocked(html):
    """判断是否为反爬拦截页。"""
    if not html:
        return True
    markers = [
        "Enter the characters you see below",
        "api-services-support@amazon.com",
        "/errors/validateCaptcha",
        "Type the characters you see in this image",
        "To discuss automated access",
    ]
    low = html[:6000].lower()
    return any(m.lower() in low for m in markers)


# ----------------------------------------------------------------------------
# 页面字段解析
# ----------------------------------------------------------------------------
def parse_title(soup):
    node = soup.select_one("#productTitle")
    return clean_text(node.get_text(" ", strip=True)) if node else ""


def parse_brand(soup):
    # 优先取商品详情表里的 Brand / Brand Name（最准）
    for th in soup.select("th"):
        label = clean_text(th.get_text())
        if label.lower() in ("brand", "brand name"):
            nxt = th.find_next_sibling("td")
            if nxt:
                val = clean_text(nxt.get_text(" ", strip=True))
                if val:
                    return val
    # 兜底：byline 区块，去掉 “Visit the XXX Store” 这类前缀
    node = soup.select_one("#bylineInfo")
    if node:
        txt = clean_text(node.get_text(" ", strip=True))
        txt = re.sub(r"^Brand:\s*", "", txt, flags=re.I)
        txt = re.sub(r"^Visit the\s+", "", txt, flags=re.I)
        txt = re.sub(r"\s+Store$", "", txt, flags=re.I)
        return clean_text(txt)
    return ""


def parse_bullets(soup):
    """五点描述；返回 list[str]。"""
    bullets = []
    for li in soup.select("#feature-bullets ul li"):
        txt = clean_text(li.get_text(" ", strip=True))
        # 去掉 “Make sure this fits” 那类非五点提示
        if not txt:
            continue
        if txt.lower().startswith("make sure this fits"):
            continue
        # 去掉被隐藏的提示行（带 a-text-normal 以外说明的）
        if "a-size-base" in (li.get("class") or []):
            pass
        bullets.append(txt)
    # 去重保序
    seen, out = set(), []
    for b in bullets:
        if b not in seen:
            seen.add(b)
            out.append(b)
    return out


def parse_description(soup):
    """长描：优先 productDescription，其次 A+ 描述块；返回纯文本，去重。"""
    parts = []
    seen_norm = set()

    def add(t):
        t = clean_text(t)
        if not t:
            return
        key = re.sub(r"\s+", "", t).lower()
        if key in seen_norm:
            return
        # 与已有段落互为包含关系时不重复追加
        for existing in parts:
            ek = re.sub(r"\s+", "", existing).lower()
            if key in ek or ek in key:
                return
        seen_norm.add(key)
        parts.append(t)

    node = soup.select_one("#productDescription")
    if node:
        add(node.get_text(" ", strip=True))
    for mod in soup.select("#productDescription_feature_div, #desc-bullets, #bookDescription_feature_div"):
        add(mod.get_text(" ", strip=True))
    return "\n".join(parts)


def parse_highlights(soup):
    """
    商品亮点 / 规格要点：
    1) 顶部 quick facts 区块（部分类目有）
    2) 商品详情规格（Product Dimensions / Material / 排名等）
    返回 "键: 值" 行数组。
    """
    highlights = []

    def _norm(t):
        t = (t or "").replace("\u200f", "").replace("\u200e", "")
        return clean_text(t)

    # 1) 顶部 quick facts
    for sel in ["#feature-summary", "#ddmReveal_feature_div .a-column", ".a-section .feature"]:
        for node in soup.select(sel):
            t = _norm(node.get_text(" ", strip=True))
            if not t or t in highlights:
                continue
            if any(t.count(sep) >= 2 for sep in ("–", "—", "›", "»", ">")):
                continue
            highlights.append(t)

    # 2) 商品详情规格（detailBullets / 技术规格表）
    containers = [
        soup.select_one("#detailBullets_feature_div"),
        soup.select_one("#productDetails_techSpec_section_1"),
        soup.select_one("#productDetails_detailBullets_sections1"),
    ]
    for box in containers:
        if not box:
            continue
        for li in box.select("li"):
            t = _norm(li.get_text(" ", strip=True))
            if not t:
                continue
            if ":" not in t:
                continue
            k, v = t.split(":", 1)
            k, v = clean_text(k), clean_text(v)
            if not k or not v:
                continue
            line = f"{k}: {v[:160]}"
            if line not in highlights:
                highlights.append(line)
        for tr in box.select("tr"):
            cells = [_norm(c.get_text(" ", strip=True)) for c in tr.select("th, td")]
            cells = [c for c in cells if c]
            if len(cells) >= 2:
                line = f"{cells[0].rstrip(':')}: {' '.join(cells[1:])[:160]}"
                if line not in highlights:
                    highlights.append(line)

    return highlights


def _to_price_value(price_text):
    """从价格文本中解析数值；失败返回 None。"""
    if not price_text:
        return None
    m = re.search(r"([0-9]+(?:[.,][0-9]{1,2})?)", price_text)
    if m:
        try:
            return float(m.group(1).replace(",", ""))
        except ValueError:
            return None
    return None


def parse_price(soup):
    """解析主商品购买框价格，排除推荐位卡片；返回 价格文本 与 数值。"""
    price_text = ""
    # 主商品购买框内的价格选择器（优先级从高到低）
    main_selectors = [
        "#corePriceDisplay_desktop_feature_div .a-offscreen",
        "#corePrice_desktop .a-offscreen",
        "#corePrice_feature_div .a-offscreen",
        "#priceblock_ourprice",
        "#priceblock_dealprice",
        "#priceblock_saleprice",
        "#price_inside_buybox",
        "#buybox .a-price .a-offscreen",
        "#rightCol .a-price .a-offscreen",
    ]
    for sel in main_selectors:
        node = soup.select_one(sel)
        if node:
            price_text = clean_text(node.get_text(" ", strip=True))
            if price_text:
                break

    # 兜底：整页第一个不在推荐卡片(CardInstance)内的价格
    if not price_text:
        for off in soup.select(".a-price .a-offscreen"):
            anc = off.find_parent(attrs={"id": True})
            anc_id = anc.get("id", "") if anc else ""
            if anc_id.startswith("CardInstance"):
                continue
            txt = clean_text(off.get_text(" ", strip=True))
            if txt:
                price_text = txt
                break

    return price_text, _to_price_value(price_text)


def parse_delivery(soup):
    """配送时间、运费金额、运费原文说明。返回 (delivery_date, shipping_fee, shipping_raw)。"""
    delivery_date = ""
    shipping_fee = ""
    shipping_raw = ""

    # 送达日期：覆盖常见与新版节点（排除只显示配送地址的那一行）
    date_node = soup.select_one(
        "#deliveryBlockMessage, #ddmDeliveryMessage, #dynamicDeliveryMessage, "
        "#deliveryDateLabel_feature_div, .a-section .delivery-date"
    )
    if date_node:
        delivery_date = clean_text(date_node.get_text(" ", strip=True))
    # 只写了「Deliver to xxx 邮编」的是地址行，不是送达时间
    if delivery_date and re.fullmatch(r"(?i)deliver to[^,]{0,60}\d{5}\W*", delivery_date.strip()):
        delivery_date = ""
    if delivery_date and re.search(r"(?i)^deliver to\b", delivery_date) and not re.search(r"\d{4}|\b(Mon|Tue|Wed|Thu|Fri|Sat|Sun)\b", delivery_date):
        delivery_date = ""

    # 运费节点：区分“免运费”与“具体运费金额”
    ship_node = soup.select_one(
        "#shippingMessage_feature_div, #mir-layout-DELIVERY_BLOCK .a-color-base, "
        "#fulfillerInfoFeatureGroup, #shipmessage, .shipping-message-placeholder"
    )
    ship_text = clean_text(ship_node.get_text(" ", strip=True)) if ship_node else ""
    if not ship_text:
        right = soup.select_one("#rightCol, #corePrice_desktop, #buybox") or soup
        ship_text = clean_text(right.get_text(" ", strip=True))

    # 运费原文说明：尽量保留前台完整提示句，不截断
    src = ship_text or ""
    m_raw = re.search(r"[^.]{0,60}shipping\s*fee[^.]{0,140}", src, re.I)
    if m_raw:
        shipping_raw = clean_text(m_raw.group(0)).strip(" ,;|")
    else:
        m_raw2 = re.search(r"[^.|]{0,40}(?:FREE\s+(?:Shipping|delivery)|\$\s?[0-9.,]+\s*(?:shipping|delivery))[^.|]{0,100}", src, re.I)
        if m_raw2:
            shipping_raw = clean_text(m_raw2.group(0)).strip(" ,;|")

    # 运费金额：优先取快递实际报价金额
    fee_m = re.search(r"\$\s?[0-9.,]+\s*(?:shipping|Shipping|delivery|Delivery)", ship_text)
    if fee_m:
        shipping_fee = clean_text(fee_m.group(0))
    elif re.search(r"FREE\s+(Shipping|delivery)", ship_text, re.I):
        shipping_fee = "FREE Shipping"
    elif re.search(r"shipping\s*fee", ship_text, re.I):
        # 完整句子，不再截到 30 字
        m2 = re.search(r"(?:Shipping\s*fee|shipping\s*fee)[^.]{0,160}", ship_text, re.I)
        if m2:
            shipping_fee = clean_text(m2.group(0)).strip(" ,;")
    elif re.search(r"no\s+shipping\s+(fee|cost)|free\s+delivery", ship_text, re.I):
        shipping_fee = "无运费（免费配送）"

    # 配送日期兜底：匹配 “Delivery <星期, 月 日>” / “Get it <星期, 月 日>”
    if not delivery_date:
        right = soup.select_one("#rightCol, #buybox") or soup
        body = clean_text(right.get_text(" ", strip=True))
        m = re.search(r"(?:Delivery|Get it|Arrive)\s+([A-Z][a-z]{2,8},\s+[A-Z][a-z]{2,8}\s+\d{1,2})", body)
        if m:
            delivery_date = clean_text(m.group(0))

    return delivery_date, shipping_fee, shipping_raw


def _extract_json_object(text, start_key):
    """从含 start_key 的脚本文本里，配对大括号抽出紧随其后的 JSON 对象字符串。"""
    idx = text.find(start_key)
    if idx < 0:
        return None
    colon = text.find("{", idx)
    if colon < 0:
        return None
    depth = 0
    in_str = False
    esc = False
    for i in range(colon, len(text)):
        ch = text[i]
        if in_str:
            if esc:
                esc = False
            elif ch == "\\":
                esc = True
            elif ch == '"':
                in_str = False
            continue
        if ch == '"':
            in_str = True
        elif ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return text[colon:i + 1]
    return None


def parse_variants(soup, html, current_asin):
    """
    解析全部变体。优先解析页面内嵌的 dimensionValuesDisplayData（ASIN -> 维度值数组），
    再用 variationDisplayLabels 还原维度名；DOM 选择器作为兜底。
    返回 list[dict]：asin / 名称 / 维度 / 价格文本 / 价格数值。
    """
    variants = []
    seen = set()

    # ---- 方式一：内嵌 JSON：dimensionValuesDisplayData ----
    dim_labels = {}
    labels_blob = _extract_json_object(html, "variationDisplayLabels")
    if labels_blob:
        try:
            labels_obj = json.loads(labels_blob)
            dim_labels = {k: clean_text(v) for k, v in labels_obj.items()}
        except (json.JSONDecodeError, ValueError):
            dim_labels = {}

    dim_blob = _extract_json_object(html, "dimensionValuesDisplayData")
    if dim_blob:
        try:
            dim_obj = json.loads(dim_blob)
            # 推断维度顺序：键为 size_name / package_size_name / color_name 等
            dim_keys = [k for k in dim_labels]
            for asin, values in dim_obj.items():
                if not re.fullmatch(r"B0[A-Z0-9]{8}", asin):
                    continue
                if asin in seen:
                    continue
                values = values if isinstance(values, list) else [str(values)]
                # 拼接变体名称：各维度值用 " / " 连接
                name_parts = [clean_text(str(v)) for v in values if clean_text(str(v))]
                name = " / ".join(name_parts)
                # 维度名拼接
                dim_names = [dim_labels.get(k, k) for k in dim_keys[:len(values)]]
                dimension = " / ".join([d for d in dim_names if d])
                variants.append({"asin": asin, "name": name, "dimension": dimension,
                                 "price_text": "", "price_value": None,
                                 "delivery": "", "shipping": ""})
                seen.add(asin)
        except (json.JSONDecodeError, ValueError, TypeError):
            pass

    # ---- 方式二：DOM twister 选择器兜底 ----
    if not variants:
        for group in soup.select("#variation_color_name, #variation_size_name, "
                                  "#variation_style_name, #variation_pattern_name"):
            label_node = group.select_one(".a-form-label")
            group_label = clean_text(label_node.get_text(" ", strip=True)) if label_node else ""
            for opt in group.select("li, option"):
                asin = opt.get("data-asin") or opt.get("data-defaultasin") or ""
                name = clean_text(opt.get("title") or opt.get("aria-label") or
                                  opt.get_text(" ", strip=True))
                if not asin or not name or asin in seen:
                    continue
                variants.append({"asin": asin, "name": name, "dimension": group_label.replace(":", ""),
                                 "price_text": "", "price_value": None,
                                 "delivery": "", "shipping": ""})
                seen.add(asin)

    # ---- 变体价格：静态页通常只有当前项价格；其余需选中后异步加载 ----
    price_map = dict(re.findall(r'"(B0[A-Z0-9]{8})"[^{}]*?"price"\s*:\s*"?([0-9][0-9.,]*)', html))
    for v in variants:
        if v["asin"] in price_map:
            pv = price_map[v["asin"]]
            v["price_text"] = f"${pv}"
            try:
                v["price_value"] = float(pv.replace(",", ""))
            except ValueError:
                v["price_value"] = None

    # 当前商品自身作为一条保底变体
    if not variants:
        variants.append({"asin": current_asin, "name": "（单商品/未识别到变体）", "dimension": "",
                         "price_text": "", "price_value": None,
                         "delivery": "", "shipping": ""})
    return variants


def _loose_json_loads(blob):
    """宽松解析：兼容 A.$.parseJSON('...') 包裹、initial 字段、转义引号。"""
    if not blob:
        return None
    s = blob.strip()
    # 去掉 parseJSON('...') 包裹
    m = re.search(r"parseJSON\(\s*'(.*)'\s*\)", s, re.S)
    if m:
        s = m.group(1)
        s = s.replace("\\'", "'").replace("\\\\", "\\")
    try:
        return json.loads(s)
    except (json.JSONDecodeError, ValueError, TypeError):
        return None


def _unwrap_initial(obj):
    """若对象形如 {'initial': ...}，取出 initial 内容。"""
    if isinstance(obj, dict) and set(obj.keys()) == {"initial"}:
        return obj["initial"]
    return obj


def _extract_nonempty_objects(text, start_key):
    """抽取 start_key 后所有候选 JSON 对象；跳过 {'initial': '{}'} 这类空占位。"""
    results = []
    pos = 0
    while True:
        idx = text.find('"' + start_key + '"', pos)
        if idx < 0:
            idx = text.find(start_key, pos)
        if idx < 0:
            break
        colon = text.find("{", idx)
        if colon < 0:
            break
        depth = 0
        in_str = False
        esc = False
        end = None
        for i in range(colon, len(text)):
            ch = text[i]
            if in_str:
                if esc:
                    esc = False
                elif ch == "\\":
                    esc = True
                elif ch == '"':
                    in_str = False
                continue
            if ch == '"':
                in_str = True
            elif ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    end = i + 1
                    break
        if end is None:
            break
        results.append(text[colon:end])
        pos = end
    # 解析后过滤空 initial 占位
    nonempty = []
    for blob in results:
        obj = _unwrap_initial(_loose_json_loads(blob))
        if obj:
            nonempty.append(obj)
    return nonempty


def parse_variant_images(html):
    """
    解析每个变体自己的主图：colorToAsin(维度值->ASIN) × colorImages(维度值->图组)。
    返回 {变体ASIN: 主图URL}；拿不到的变体不在表中（调用方回退父商品主图）。
    """
    out = {}
    ct_list = _extract_nonempty_objects(html, "colorToAsin")
    ci_list = _extract_nonempty_objects(html, "colorImages")
    if not ct_list or not ci_list:
        return out
    color_to_asin = ct_list[0]
    color_images = ci_list[0]
    if not isinstance(color_to_asin, dict) or not isinstance(color_images, dict):
        return out

    for color, info in color_to_asin.items():
        asin = info.get("asin") if isinstance(info, dict) else info
        if not asin or not re.fullmatch(r"B0[A-Z0-9]{8}", str(asin)):
            continue
        imgs = color_images.get(color)
        if not isinstance(imgs, list) or not imgs:
            continue
        first = imgs[0]
        url = first.get("hiRes") or first.get("large") or first.get("thumb") or ""
        if url:
            out[str(asin)] = url
    return out


APLUS_URL_RE = re.compile(r"(aplus-media-library|/images/S/aplus|aplus.*(sprite|module))", re.I)


def _clean_img_url(u, strip_size=True):
    """清洗图片链接：还原转义、补全协议；strip_size=True 时去掉尺寸后缀取原图。"""
    if not u:
        return ""
    u = u.replace("\\u0026", "&").replace("\\/", "/")
    u = re.split(r"[\s\"']", u)[0]
    if u.startswith("//"):
        u = "https:" + u
    if strip_size:
        u = re.sub(r"\._[A-Za-z0-9_,]+_\.", ".", u)
    return u


def _img_key(url):
    """同一张图的不同尺寸共享同一个 key，用于去重。"""
    m = re.search(r"/images/I/([^./]+)", url)
    if m:
        return m.group(1)
    m = re.search(r"/images/S/([^./]+)", url)
    return m.group(1) if m else url


def parse_images(soup, html):
    """
    主图 + 副图清单（第一张固定为主图），严格按详情页图库的槽位取图：
      - 槽位来源：#altImages 里的 imageThumbnail（视频/播放按钮槽位会被排除）
      - 高清来源：页面 "hiRes" 列表（只认 /images/I/，A+ 的 /images/S/aplus 一律排除）
      - 两者按下标一一对应，所以不会把 A+ 图、重复图混进副图
    返回 list[str]。
    """
    # 1) 图库槽位（顺序即页面顺序）
    thumbs = []
    for li in soup.select("#altImages li"):
        cls = " ".join(li.get("class") or [])
        if "imageThumbnail" not in cls:
            continue          # 跳过视频块、播放按钮等非图片槽位
        img = li.select_one("img")
        if not img:
            continue
        u = _clean_img_url(img.get("src") or "", strip_size=False)
        if u:
            thumbs.append(u)

    # 2) 与槽位同下标的高清图
    hires = [_clean_img_url(u, strip_size=False)
             for u in re.findall(r'"hiRes"\s*:\s*"([^"]+)"', html)]
    hires = [u for u in hires if "/images/I/" in u]

    out = []
    if thumbs:
        for i, t in enumerate(thumbs):
            u = hires[i] if i < len(hires) else re.sub(r"\._[A-Za-z0-9_,]+_\.", "._AC_SL1500_.", t)
            u = _clean_img_url(u, strip_size=False)
            if u:
                out.append(u)
    else:
        # 3) 兜底：没有缩略图槽位时，用主图 + hiRes 列表（仍然只认 /images/I/）
        main = soup.select_one("#landingImage, #imgBlkFront, #main-image-container img, #imgTagWrapperId img")
        if main:
            u = _clean_img_url(main.get("data-old-hires") or main.get("src") or "", strip_size=False)
            if u:
                out.append(u)
        out.extend(hires)

    # 4) 最后兜底：og:image（几乎每页都有，保证至少能拿到主图）
    if not out:
        for sel in ('meta[property="og:image"]', 'meta[name="og:image"]'):
            node = soup.select_one(sel)
            if node and node.get("content"):
                u = _clean_img_url(node["content"], strip_size=False)
                if u and "grey-pixel" not in u:
                    out.append(u)
                    break

    # 5) 最后兜底二：直接扫 HTML 里的 /images/I/ 图池
    #    （亚马逊新模板有的页面既没有 #altImages 也没有 hiRes，全是 JS 后填的，
    #      这时只能从 HTML 里捞图，按出现顺序取，避免整份素材只剩 A+）
    if not out:
        for m in re.findall(r'https://m\.media-amazon\.com/images/I/[A-Za-z0-9%\-_,.]+\.(?:jpg|jpeg|png)', html):
            u = _clean_img_url(m, strip_size=False)
            if u and "grey-pixel" not in u:
                out.append(u)
            if len(out) >= 12:
                break

    # 按图片 ID 去重保序
    res, seen = [], set()
    for u in out:
        k = _img_key(u)
        if k in seen:
            continue
        seen.add(k)
        res.append(u)
    return res[:20]


def parse_videos(html, soup=None):
    """商品主图库的视频（可下载的 mp4 直链）。
    亚马逊商品视频有三种形态：
      1. .../<uuid>/default.jobtemplate.mp4          → 原始 mp4，优先用这个
      2. .../<uuid>/videopreview.jobtemplate.mp4     → 342x192 小预览，作为兜底
      3. .../<uuid>/default.jobtemplate.hls.m3u8     → 只能流播放（见 parse_video_hls）
    品牌广告位的 al-na 视频属于「别的商品/店铺宣传」，一律不收。"""
    def _dedup(seq):
        seen, out = set(), []
        for u in seq:
            if u and u not in seen:
                seen.add(u)
                out.append(u)
        return out

    base = r"https://m\.media-amazon\.com/images/S/vse-vms-transcoding-artifact[^\"\s\\,]+?/"
    # 原始 mp4 要多一段清晰度后缀才是真能下载的：default.jobtemplate.mp4.480.mp4
    # 同一个视频可能有多个清晰度，按 id 取最高档
    best = {}
    order = []
    for m in re.finditer(
            base + r"(default\.jobtemplate\.mp4)\.(\d+)\.mp4", html):
        url, q = m.group(0), int(m.group(2))
        vid = url.split("/")[-2] if "/" in url else url
        if vid not in best:
            best[vid] = (q, url)
            order.append(vid)
        elif q > best[vid][0]:
            best[vid] = (q, url)
    if best:
        return _dedup([best[v][1] for v in order])[:8]

    preview = re.findall(base + r"videopreview\.jobtemplate\.mp4\.default\.mp4", html)
    if preview:
        return _dedup(preview)[:8]

    # 老版本页面直接给 mp4 的情况（排除缩略图与 al-na 广告位）
    direct = re.findall(r"https://m\.media-amazon\.com/images/S/[^\"\s\\,]+?\.mp4(?=/|$)", html)
    return _dedup([u for u in direct if "/r/" not in u and "al-na-" not in u
                   and not u.endswith("default.jobtemplate.mp4")])[:8]


def parse_video_hls(html):
    """只能流播放的 HLS 地址（.m3u8）：没法直接存成 mp4，单独记成清单给用户。"""
    urls = []
    for m in re.findall(r"https://m\.media-amazon\.com/images/S/vse-vms-transcoding-artifact[^\"\s\\,]+?\.m3u8", html):
        if "gandalf_preview" in m:
            continue
        if m not in urls:
            urls.append(m)
    return urls


def parse_aplus(soup, html, aplus_images=None):
    """是否真的含 A+ 图文：有 A+ 图片，或 A+ 容器里确有文本/图片内容。
    仅靠 html 里出现 "aplus" 字样会误判（页面导航配置里就带这些 id）。"""
    imgs = aplus_images if aplus_images is not None else parse_aplus_images(soup, html)
    if imgs:
        return True
    for sel in ("#aplus", "#aplus_feature_div", "#aplus3p_feature_div",
                "#aplusBrandStory_feature_div", "#aplusSustainabilityStory_feature_div"):
        node = soup.select_one(sel)
        if node and (len(node.get_text(strip=True)) > 20 or node.select_one("img")):
            return True
    return False


def parse_aplus_images(soup, html):
    """A+ 图文模块里的图片链接清单（按页面出现顺序，去重，最多 30 张）。"""
    urls = []

    def add(u, aplus_only=False):
        if not u:
            return
        u = u.replace("\\u0026", "&").split(" ")[0].strip()
        # 去掉尺寸后缀，拿原图
        u = re.sub(r"\._[A-Za-z0-9_,]+_\.", ".", u)
        if u.startswith("//"):
            u = "https:" + u
        if u.startswith("/"):
            u = "https://m.media-amazon.com" + u
        if "m.media-amazon.com" not in u and "images-amazon.com" not in u:
            return
        if "grey-pixel" in u or "transparent-pixel" in u or "spacer" in u.lower():
            return
        # A+ 图只认 A+ 图床：/images/S/aplus* 或 aplus-media-library。
        # 否则页面里别的模块（推荐位、评论图、变体图）的图片会被误当成 A+
        if aplus_only and not ("/images/S/aplus" in u or "aplus-media-library" in u
                               or "aplus" in u.lower()):
            return
        if u not in urls:
            urls.append(u)

    # 1) 首选：页面上真正渲染出来的 A+ 模块里的 <img>（顺序与页面一致）
    selectors = [
        "#aplus img", "#aplus_feature_div img", "#aplus3p_feature_div img",
        "#aplusBrandStory_feature_div img", "#aplus-module img",
        ".aplus-v2 img", ".aplus-module img", "#aplusSustainabilityStory_feature_div img",
        "#aplusStandardComparisonChart_feature_div img",
    ]
    for img in soup.select(", ".join(selectors)):
        for attr in ("src", "data-src", "data-a-hires", "srcset"):
            val = img.get(attr)
            if val:
                add(val.split(",")[-1].strip().split(" ")[0], aplus_only=True)
                break
    if urls:
        return urls[:60]

    # 2) 兜底：整页里 A+ 专用图床的直链（A+ 图一定走 aplus 图床，别处不会）
    for m in re.findall(
        r'https://(?:m\.media-amazon\.com|images-na\.ssl-images-amazon\.com|images-eu\.ssl-images-amazon\.com)'
        r'/images/S/aplus[^"\'\\ ]+',
        html,
    ):
        add(m)

    return urls[:60]


# ----------------------------------------------------------------------------
# 浏览器渲染通道（CDP 连接本机已开的调试浏览器，复用登录态与 10001 邮编）
# ----------------------------------------------------------------------------
_BROWSER_STATE = {"playwright": None, "browser": None, "context": None, "cdp_url": None}


def _interstitial(page):
    """是否为「继续购物/验证码」拦截页（不是商品页本身）。"""
    try:
        js = ("(() => { const b=document.body; if(!b) return 'blank';"
              "const t=b.innerText.slice(0,400);"
              "if(/Click the button below to continue shopping/i.test(t)) return 'continue';"
              "if(/Enter the characters you see below|Type the characters you see/i.test(t)) return 'captcha';"
              "if(document.querySelector('form[action*=\"validateCaptcha\"]')) return 'captcha';"
              "return ''; })()")
        return bool(page.evaluate(js))
    except Exception:  # noqa
        return False


def _ensure_browser(cdp_url="http://localhost:9222"):
    """惰性连接本机已开的调试浏览器（自研 CDP 客户端）。"""
    if not _PLAYWRIGHT_OK:
        print("  [提示] CDP 模块缺失，浏览器通道不可用。")
        return False
    if _BROWSER_STATE["context"] is not None and _BROWSER_STATE["cdp_url"] == cdp_url:
        return True
    try:
        port = _port_from_url(cdp_url)
    except Exception:  # noqa
        port = 9222
    if not cdp.port_alive(port):
        print(f"  [提示] 调试端口 {port} 没开，请先点「启动抓取浏览器」。")
        return False
    try:
        _BROWSER_STATE.update(context=_browser_mod.Context(port), cdp_url=cdp_url, port=port)
        return True
    except Exception as e:  # noqa
        print(f"  [提示] 无法连接调试浏览器 {cdp_url}：{repr(e)[:120]}")
        return False


def _port_from_url(cdp_url):
    tail = cdp_url.rstrip("/").rsplit(":", 1)[-1]
    return int(tail) if tail.isdigit() else 9222


def close_browser():
    """断开调试连接（不关闭本机浏览器窗口）。"""
    try:
        if _BROWSER_STATE.get("context"):
            _BROWSER_STATE["context"].close()
    except Exception:  # noqa
        pass
    finally:
        _BROWSER_STATE.update(playwright=None, browser=None, context=None, cdp_url=None)


def _read_current_zip(page):
    """读取页面当前配送邮编；读不到返回空字符串。"""
    try:
        js = r"""
        (() => {
          const n = document.querySelector('#glow-ingress-line2, #nav-global-location-popover-link');
          return n ? n.innerText.trim().replace(/\s+/g,' ') : '';
        })()
        """
        return clean_text(page.evaluate(js) or "")
    except Exception:  # noqa
        return ""


def _post_zip(page, zip_code):
    """调用地址变更接口设置邮编，返回 (是否成功, 响应文本)。"""
    js = r"""
    async (zip) => {
      const body = new URLSearchParams();
      body.set('zipCode', zip);
      body.set('locationType','LOCATION_INPUT');
      body.set('storeContext','generic');
      body.set('deviceType','web');
      body.set('pageType','Detail');
      body.set('actionSource','glow');
      const r = await fetch('/gp/delivery/ajax/address-change.html', {
        method:'POST',
        headers:{'Content-Type':'application/x-www-form-urlencoded','Accept':'application/json'},
        body: body.toString(), credentials:'include'
      });
      const t = await r.text();
      let ok = false, resp = {};
      try { resp = JSON.parse(t); ok = !!resp.successful || !!resp.isAddressUpdated; } catch(e) {}
      return JSON.stringify({status:r.status, ok:ok, resp:t.slice(0,200)});
    }
    """
    out = page.evaluate(js, zip_code)
    info = json.loads(out) if out else {}
    return bool(info.get("ok")), info.get("status"), info.get("resp", "")


def ensure_zip_code(page, zip_code="10001", site="com"):
    """
    校验/设置配送邮编。美国站默认目标 10001（纽约）。
    先读页面当前邮编；不一致时通过地址变更接口 POST 设置，必要时刷新页面生效；
    返回 (是否已就位, 当前邮编文本)。
    """
    if site != "com":
        return True, _read_current_zip(page)
    current = _read_current_zip(page)
    if zip_code in current:
        return True, current

    try:
        for attempt in (1, 2):
            ok, status, resp = _post_zip(page, zip_code)
            if not ok:
                print(f"  [提示] 邮编自动设置未成功（HTTP {status}），请在浏览器界面手动设为 {zip_code}。")
                return False, current
            time.sleep(1.0)
            current = _read_current_zip(page)
            if zip_code in current:
                return True, current
            # 首次 POST 后页面仍显示旧地区：刷新一次让地址生效，再重试
            if attempt == 1:
                page.reload(wait_until="domcontentloaded", timeout=20000)
                time.sleep(1.2)
        return zip_code in current, current
    except Exception as e:  # noqa
        print(f"  [提示] 邮编设置异常：{repr(e)[:100]}，请手动设为 {zip_code}。")
        return False, current


def fetch_html_via_browser(url, wait_seconds=3.0, cdp_url="http://localhost:9222",
                           zip_code="10001", site="com", ensure_zip=True):
    """连接本机调试浏览器渲染页面，等待异步脚本执行后返回 HTML；失败返回 None。"""
    if not _ensure_browser(cdp_url):
        return None
    context = _BROWSER_STATE["context"]
    page = None
    try:
        page = context.new_page()
        page.goto(url, wait_until="domcontentloaded", timeout=25000)
        # 先处理「继续购物 / 验证码」拦截页：自动刷新两次，仍拦着就等用户手动过一下
        if _interstitial(page):
            for _ in range(2):
                time.sleep(1.5)
                page.reload(timeout=20000, wait_until="domcontentloaded")
                if not _interstitial(page):
                    break
        if _interstitial(page):
            print("  [需要人工] 浏览器里出现了「继续购物/验证码」页面，请在浏览器窗口点一下通过，最多等 90 秒…")
            deadline = time.time() + 90
            while time.time() < deadline:
                time.sleep(2)
                try:
                    page.reload(timeout=20000, wait_until="domcontentloaded")
                except Exception:  # noqa
                    pass
                if not _interstitial(page):
                    print("  [需要人工] 已通过验证，继续抓取。")
                    break
            else:
                print("  [需要人工] 仍未通过，跳过这个商品。可在浏览器里手动处理后重试。")
                return None
        # 抓取前校验/设置配送邮编（美国站默认 10001）
        if ensure_zip:
            ok, ztxt = ensure_zip_code(page, zip_code=zip_code, site=site)
            if ok:
                print(f"  [邮编] 配送地址：{ztxt}")
            else:
                print(f"  [邮编] 当前：{ztxt}（未确认是 {zip_code}）")
        # 等待价格/配送区块异步出现
        try:
            page.wait_for_selector("#corePrice_desktop, #corePriceDisplay_desktop_feature_div, "
                                    "#priceblock_ourprice, #dynamicDeliveryMessage, #deliveryBlockMessage",
                                    timeout=6000)
        except Exception:
            pass
        # 触发懒加载区块（配送方式/运费/送达日期常在滚动后才补）
        try:
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            time.sleep(0.7)
            page.evaluate("window.scrollTo(0, 0)")
        except Exception:  # noqa
            pass
        # 轮询等「送达日期/运费」真正出现，最多 10 秒
        deadline = time.time() + 10
        probe = ("#mir-layout-DELIVERY_BLOCK, #deliveryBlockMessage, "
                 "#fulfillerInfoFeatureGroup, #tabular-buybox, #merchant-info")
        while time.time() < deadline:
            try:
                txt = page.eval_on_selector(probe, "el => el.innerText") or ""
            except Exception:  # noqa
                txt = ""
            if re.search(r"(FREE|\$)\s*[\d,.]|delivery\s+(Mon|Tue|Wed|Thu|Fri|Sat|Sun|"
                         r"Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)|"
                         r"Ships?\s+from|Sold\s+by", txt, re.I):
                break
            time.sleep(0.8)
        time.sleep(wait_seconds)
        return page.content()
    except Exception as e:  # noqa
        print(f"  [提示] 浏览器页面加载失败：{repr(e)[:120]}")
        return None
    finally:
        try:
            if page is not None:
                page.close()
        except Exception:  # noqa
            pass


def launch_debug_browser(cdp_port=9222, profile=None, url="https://www.amazon.com/", log=print):
    """以调试端口启动本机 Edge/Chrome（自动定位安装位置）。返回是否在线。"""
    if not _PLAYWRIGHT_OK:
        log("浏览器模块缺失，无法启动。")
        return False
    if cdp.port_alive(cdp_port):
        log(f"调试浏览器已在线（端口 {cdp_port}）。")
        return True
    ok = _browser_mod.launch(cdp_port, profile or _browser_mod.default_profile(), url, log=log)
    if ok:
        log(f"调试浏览器已就绪（端口 {cdp_port}）。")
    return ok


# ----------------------------------------------------------------------------
# 单商品主流程
# ----------------------------------------------------------------------------
def scrape_one(scraper, asin, site="com", grab_media=False, use_browser=False,
               browser_fallback=False, cdp_url="http://localhost:9222", zip_code="10001",
               ensure_zip=True):
    url = build_url(asin, site)
    print(f"-> 抓取 {asin}  {url}")
    result = {
        "asin": asin,
        "site": site,
        "url": url,
        "title": "", "brand": "", "highlights": "", "bullets": "",
        "description": "", "delivery": "", "shipping": "", "shipping_raw": "",
        "availability": "",
        "fulfillment": "", "fulfillment_evidence": "",
        "price_text": "", "price_value": None,
        "status": "ok",
        "variants": [],
        "images": [], "videos": [], "has_aplus": False, "aplus_images": [],
    }

    html = None
    # 通道一：静态请求
    static_html = fetch_page(scraper, url)
    # 通道二：浏览器渲染（显式 --browser，或静态失败后兜底）
    browser_html = None
    if use_browser or (browser_fallback and not static_html):
        browser_html = fetch_html_via_browser(url, cdp_url=cdp_url, zip_code=zip_code,
                                              site=site, ensure_zip=ensure_zip)

    # 优先用浏览器渲染后的 HTML（异步字段更全），其次静态
    html = browser_html or static_html
    if not html:
        result["status"] = "抓取失败（被拦截或页面不存在）"
        return result

    soup = BeautifulSoup(html, "lxml")
    result["title"] = parse_title(soup)
    result["brand"] = parse_brand(soup)
    bullets = parse_bullets(soup)
    result["bullets"] = "\n".join(bullets)
    result["highlights"] = "\n".join(parse_highlights(soup))
    result["description"] = parse_description(soup)
    result["price_text"], result["price_value"] = parse_price(soup)
    result["delivery"], result["shipping"], result["shipping_raw"] = parse_delivery(soup)
    result["fulfillment"], result["fulfillment_evidence"] = parse_fulfillment(soup, html)
    result["aplus_images"] = parse_aplus_images(soup, html)
    result["has_aplus"] = parse_aplus(soup, html, result["aplus_images"])
    result["availability"] = parse_availability(soup)
    if result["availability"] == "缺货" and result["fulfillment"] in ("", "未知"):
        result["fulfillment"] = "无购买框（缺货）"
    if not result["availability"] and result["fulfillment"] in ("FBA", "FBM"):
        result["availability"] = "有货"

    # 若浏览器通道补到了价格/配送，合并回静态解析结果（静态有值则保留静态）
    if browser_html and static_html and browser_html != static_html:
        bsoup = BeautifulSoup(browser_html, "lxml")
        b_price, b_pval = parse_price(bsoup)
        b_del, b_ship, b_raw = parse_delivery(bsoup)
        b_ff, b_ff_ev = parse_fulfillment(bsoup, browser_html)
        if not result["price_text"] and b_price:
            result["price_text"], result["price_value"] = b_price, b_pval
        if not result["delivery"] and b_del:
            result["delivery"] = b_del
        if not result["shipping"] and b_ship:
            result["shipping"] = b_ship
        if not result.get("shipping_raw") and b_raw:
            result["shipping_raw"] = b_raw
        if (not result["fulfillment"] or result["fulfillment"] == "未知") and b_ff:
            result["fulfillment"], result["fulfillment_evidence"] = b_ff, b_ff_ev

    variants = parse_variants(soup, html, asin)
    variant_image_map = parse_variant_images(html)
    result["variant_images"] = variant_image_map
    # 回填主商品价格/配送到首条
    for v in variants:
        if v["asin"] == asin:
            v["price_text"] = result["price_text"]
            v["price_value"] = result["price_value"]
            v["delivery"] = result["delivery"]
            v["shipping"] = result["shipping"]
        else:
            v.setdefault("delivery", "")
            v.setdefault("shipping", "")
    result["variants"] = variants

    if grab_media:
        result["images"] = parse_images(soup, html)
        result["videos"] = parse_videos(html, soup)
        result["video_hls"] = parse_video_hls(html)

    if not result["title"]:
        if re.search(r"Page Not Found|Looking for something\?|Sorry!\s*We couldn|dogs of Amazon", html or "", re.I):
            result["status"] = "商品不存在（链接失效或 ASIN 有误）"
        else:
            result["status"] = "页面可打开，但未解析到标题（可能是变体父商品/异常页）"
    return result


# ----------------------------------------------------------------------------
# 导出
# ----------------------------------------------------------------------------
CSV_COLUMNS = [
    "主图", "素材文件夹", "ASIN", "站点", "变体ASIN", "变体名称", "变体维度", "价格", "价格数值",
    "配送方式", "库存状态", "配送时间", "运费", "运费说明", "标题", "品牌", "亮点", "五点描述", "长描",
    "是否含A+", "A+图片数量", "主副图数量", "视频数量", "商品链接", "状态",
]


def rows_from_result(res, media_map=None):
    rows = []
    media_map = media_map or {}
    for v in res["variants"]:
        v_asin = v.get("asin", "")
        m = media_map.get(res["asin"], {})
        main_img = m.get("variant_main", {}).get(v_asin, "")
        rows.append({
            "主图": "",  # 该列在 Excel 里只放嵌入图片，不写路径文字
            "素材文件夹": m.get("folder", ""),  # 该商品全部图片/视频/A+ 的落地目录
            "__img": main_img,
            "ASIN": res["asin"],
            "站点": res.get("site", ""),
            "变体ASIN": v_asin,
            "变体名称": v.get("name", ""),
            "变体维度": v.get("dimension", ""),
            "价格": v.get("price_text") or res["price_text"],
            "价格数值": v.get("price_value") if v.get("price_value") is not None else res["price_value"],
            "配送方式": res.get("fulfillment", ""),
            "库存状态": res.get("availability", ""),
            "配送时间": v.get("delivery") or res["delivery"],
            "运费": v.get("shipping") or res["shipping"],
            "运费说明": res.get("shipping_raw", ""),
            "标题": res["title"],
            "品牌": res["brand"],
            "亮点": res["highlights"],
            "五点描述": res["bullets"],
            "长描": res["description"],
            "是否含A+": "是" if res["has_aplus"] else "否",
            "A+图片数量": len(m.get("aplus", [])),
            "主副图数量": len([x for x in (m.get("images") or res["images"]) if x]),
            "视频数量": len(res["videos"]),
            "商品链接": res["url"],
            "状态": res["status"],
        })
    return rows


def export_csv(results, path, media_map=None):
    rows = []
    for res in results:
        rows.extend(rows_from_result(res, media_map))
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    return len(rows)


def export_xlsx(results, path, media_map=None, embed_images=True, thumb_size=90):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.drawing.image import Image as XLImage
    from PIL import Image as PILImage
    import io

    wb = Workbook()
    ws = wb.active
    ws.title = "Listing抓取结果"
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    ws.append(CSV_COLUMNS)
    for c in ws[1]:
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    total = 0
    row_idx = 1
    for res in results:
        for row in rows_from_result(res, media_map):
            row_idx += 1
            ws.append([row[k] for k in CSV_COLUMNS])
            total += 1
            # 嵌入变体专属主图到“主图”列（A 列）
            img_path = row.get("__img", "")
            if embed_images and img_path and os.path.exists(img_path):
                try:
                    pil = PILImage.open(img_path).convert("RGB")
                    pil.thumbnail((thumb_size, thumb_size))
                    buf = io.BytesIO()
                    pil.save(buf, format="JPEG", quality=85)
                    buf.seek(0)
                    xl_img = XLImage(buf)
                    xl_img.width = thumb_size
                    xl_img.height = thumb_size
                    ws.add_image(xl_img, f"A{row_idx}")
                    # 行高匹配缩略图
                    ws.row_dimensions[row_idx].height = thumb_size * 0.78
                except Exception:  # noqa
                    pass

    # 列宽（主图列留宽放缩略图，素材文件夹列放完整路径）
    widths = [16, 62, 12, 8, 12, 22, 10, 10, 8, 10, 10, 34, 14, 46, 12, 45, 12, 30, 55, 55, 8, 10, 10, 8, 32, 20][:len(CSV_COLUMNS)]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "B2"
    wb.save(path)
    return total


def export_text(results, path):
    lines = []
    lines.append(f"亚马逊 Listing 文案抓取记录  生成时间：{datetime.now():%Y-%m-%d %H:%M:%S}")
    lines.append("=" * 80)
    for idx, res in enumerate(results, start=1):
        lines.append("")
        lines.append(f"【{idx}】ASIN: {res['asin']}")
        lines.append(f"链接: {res['url']}")
        lines.append(f"状态: {res['status']}")
        lines.append("-" * 60)
        lines.append(f"标题: {res['title']}")
        lines.append(f"品牌: {res['brand']}")
        if res["highlights"]:
            lines.append(f"亮点:\n{res['highlights']}")
        lines.append("五点描述:")
        for i, b in enumerate([x for x in res["bullets"].split("\n") if x], start=1):
            lines.append(f"  {i}. {b}")
        lines.append("长描:")
        lines.append(res["description"] or "（无）")
        lines.append("变体:")
        for v in res["variants"]:
            price = v.get("price_text") or res["price_text"]
            lines.append(f"  - {v.get('name','')} | ASIN {v.get('asin','')} | {price} | "
                         f"配送: {v.get('delivery') or res['delivery']} | 运费: {v.get('shipping') or res['shipping']}")
        if res["images"]:
            lines.append(f"图片({len(res['images'])}):")
            for img in res["images"]:
                lines.append(f"  {img}")
        if res["videos"]:
            lines.append(f"视频({len(res['videos'])}):")
            for vd in res["videos"]:
                lines.append(f"  {vd}")
        lines.append("=" * 80)
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def export_assets(results, path):
    """图片/视频素材清单（扩展用）。"""
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["ASIN", "类型", "链接"])
        for res in results:
            for img in res["images"]:
                w.writerow([res["asin"], "图片", img])
            for vd in res["videos"]:
                w.writerow([res["asin"], "视频", vd])


# ----------------------------------------------------------------------------
# 媒体下载（图片/视频落盘）与可读文件名
# ----------------------------------------------------------------------------
def safe_filename(text, max_len=60, fallback="item"):
    """把标题/名称清洗成可做文件名的安全字符串。"""
    if not text:
        return fallback
    text = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", text)
    text = re.sub(r"\s+", " ", text).strip(" ._-")
    if len(text) > max_len:
        text = text[:max_len].rstrip(" ._-")
    return text or fallback


def _download_file(url, dest_path, scraper=None, timeout=(6, 25)):
    """下载单个文件到本地，返回是否成功（过小的错误页视为失败）。
    媒体直链（图片/CDN 视频）不走 cloudscraper，直接用 requests，避免卡在挑战页。"""
    headers = {
        "User-Agent": random.choice(UA_POOL),
        "Referer": "https://www.amazon.com/",
        "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
    }
    try:
        resp = requests.get(url, timeout=timeout, headers=headers, stream=True)
        if resp.status_code != 200:
            return False
        # 单个文件超过 120MB（基本是误抓的长视频）直接放弃，避免整批卡死
        cl = int(resp.headers.get("Content-Length") or 0)
        if cl > 120 * 1024 * 1024:
            return False
        # 硬性总时长上限：亚马逊偶尔会「一字节一字节地滴」，读超时永远不触发
        started = time.time()
        chunks = []
        for chunk in resp.iter_content(65536):
            if not chunk:
                continue
            chunks.append(chunk)
            if time.time() - started > 90:
                return False
        content = b"".join(chunks)
        if content and len(content) > 1024:
            with open(dest_path, "wb") as f:
                f.write(content)
            return True
    except Exception:  # noqa
        return False
    return False


def download_media(results, media_dir, scraper=None, log=print):
    """
    把每个商品的图片、视频下载到 media_dir/<品牌_标题_ASIN>/ 下。
    每个变体下载自己的专属主图（variant_images 映射）；拿不到专属图的变体回退商品主图。
    返回 {asin: {"images": [本地路径...], "videos": [本地路径...], "variant_main": {变体ASIN: 本地路径}}}
    """
    import shutil

    url_cache = {}  # 同一个 URL 只真正下载一次，后续直接本地复制

    def fetch(url, dest):
        if not url:
            return False
        hit = url_cache.get(url)
        if hit and os.path.exists(hit):
            if not os.path.exists(dest):
                try:
                    shutil.copy2(hit, dest)
                except Exception:  # noqa
                    return False
            return True
        if _download_file(url, dest, scraper):
            url_cache[url] = dest
            return True
        return False

    media_map = {}
    for res in results:
        asin = res["asin"]
        # 标题截短但必须保住 ASIN，避免同一商品的多个变体撞目录
        base = safe_filename(f"{res['brand']}_{res['title']}", 55, "")
        folder_name = f"{base}_{asin}" if base else asin
        item_dir = os.path.join(media_dir, folder_name)
        os.makedirs(item_dir, exist_ok=True)
        images, videos = [], []
        variant_main = {}

        # 商品主图 + 副图：下载后按文件内容 MD5 去重，与主图相同的副图直接丢弃
        images = []
        parent_main = ""
        seen_hash = {}
        sub_no = 0
        main_done = False
        raw_urls = [u for u in res.get("images", []) if u]
        for idx, img_url in enumerate(raw_urls):
            tmp = os.path.join(item_dir, f"__tmp{idx:02d}.jpg")
            if not fetch(img_url, tmp):
                continue
            try:
                with open(tmp, "rb") as f:
                    h = hashlib.md5(f.read()).hexdigest()
            except Exception:  # noqa
                h = ""
            if not main_done:
                dest = os.path.join(item_dir, "01_主图.jpg")
                try:
                    os.replace(tmp, dest)
                except Exception:  # noqa
                    continue
                images.insert(0, dest)
                parent_main = dest
                main_done = True
                if h:
                    seen_hash[h] = dest
                continue
            if h and h in seen_hash:
                try:
                    os.remove(tmp)
                except Exception:  # noqa
                    pass
                continue
            sub_no += 1
            dest = os.path.join(item_dir, f"{sub_no+1:02d}_副图{sub_no}.jpg")
            try:
                os.replace(tmp, dest)
            except Exception:  # noqa
                continue
            images.append(dest)
            if h:
                seen_hash[h] = dest

        # 每个变体下载自己的专属主图
        variant_img_urls = res.get("variant_images", {}) or {}
        vdir = os.path.join(item_dir, "变体主图")
        for v in res["variants"]:
            v_asin = v.get("asin", "")
            v_name = safe_filename(v.get("name", ""), 40, v_asin)
            v_url = variant_img_urls.get(v_asin)
            if v_url:
                os.makedirs(vdir, exist_ok=True)
                vdest = os.path.join(vdir, f"{v_asin}_{v_name}.jpg")
                if fetch(v_url, vdest):
                    variant_main[v_asin] = vdest
                    continue
            # 无专属图：回退商品主图
            variant_main[v_asin] = parent_main

        # 视频（只下画廊里的，命名从 01 连续，最多 8 个）
        v_no = 0
        for vd_url in res.get("videos", [])[:8]:
            if vd_url.startswith("amazon-video://"):
                continue
            v_no += 1
            dest = os.path.join(item_dir, f"视频{v_no:02d}.mp4")
            if fetch(vd_url, dest):
                videos.append(dest)
            else:
                videos.append("")

        # 只能在线播放的 HLS 视频（.m3u8）无法直接存成 mp4，单独写清单方便后续用工具下载
        hls = res.get("video_hls", []) or []
        if hls:
            with open(os.path.join(item_dir, "视频链接_HLS.txt"), "w", encoding="utf-8") as f:
                f.write("\n".join(hls))
            log(f"  [视频] {asin} 另有 {len(hls)} 个在线播放视频（.m3u8），已写入 视频链接_HLS.txt")

        # A+ 图文素材
        aplus_local = []
        aplus_urls = res.get("aplus_images", []) or []
        if aplus_urls:
            adir = os.path.join(item_dir, "A+图片")
            os.makedirs(adir, exist_ok=True)
            for idx, a_url in enumerate(aplus_urls):
                adest = os.path.join(adir, f"A+{idx+1:02d}.jpg")
                if fetch(a_url, adest):
                    aplus_local.append(adest)

        media_map[asin] = {"images": images, "videos": videos, "variant_main": variant_main,
                           "aplus": aplus_local, "folder": item_dir}
        log(f"  [媒体] {asin} 图片 {len([x for x in images if x])} 张 / 视频 {len([x for x in videos if x])} 个 / A+ {len(aplus_local)} 张 -> {item_dir}")
        # 抓取失败的 ASIN 不留空文件夹
        if not images and not videos and not aplus_local:
            try:
                os.rmdir(item_dir)
            except Exception:  # noqa
                pass
    return media_map


def load_inputs(cli_args, input_file, default_site="com"):
    """把命令行参数与清单文件合起来，按行解析出 (asin, site)。"""
    lines = []
    for a in cli_args:
        lines.append(a)
    if input_file and os.path.exists(input_file):
        with open(input_file, "r", encoding="utf-8-sig") as f:
            lines.append(f.read())
    return parse_input_lines("\n".join(lines), default_site=default_site)


# ----------------------------------------------------------------------------
# 入口
# ----------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="亚马逊 Listing 批量抓取工具")
    parser.add_argument("links", nargs="*", help="ASIN 或商品链接（可多个）")
    parser.add_argument("-f", "--file", default=os.path.join(BASE_DIR, "asins.txt"),
                        help="ASIN/链接清单文件，每行一个")
    parser.add_argument("-s", "--site", default="com", help="站点：com/ca/au/mx/de/uk，默认 com")
    parser.add_argument("--media", action="store_true", help="扩展抓取主副图与视频清单")
    parser.add_argument("--browser", action="store_true", help="连接本机调试浏览器渲染抓取（价格/配送/运费更全）")
    parser.add_argument("--browser-fallback", action="store_true", help="静态抓取失败时自动改用浏览器兜底")
    parser.add_argument("--cdp", default="http://localhost:9222", help="调试浏览器 CDP 地址，默认 http://localhost:9222")
    parser.add_argument("--zip", default="10001", help="美国站配送邮编，默认 10001（纽约）")
    parser.add_argument("--no-zip-set", action="store_true", help="不自动设置邮编，仅读取当前地址")
    parser.add_argument("--delay", type=float, default=3.0, help="每个商品之间停顿秒数，默认 3")
    parser.add_argument("--launch-browser", action="store_true", help="自动以调试端口启动 Edge/Chrome（供 --browser 使用）")
    parser.add_argument("--cdp-port", type=int, default=9222, help="调试端口，默认 9222")
    parser.add_argument("--json-out", default="", help="把结构化结果另存为 JSON（给 agent / 程序调用）")
    parser.add_argument("--quiet", action="store_true", help="少打印日志")
    args = parser.parse_args()

    log = (lambda *a, **k: None) if args.quiet else print
    if args.launch_browser:
        launch_debug_browser(cdp_port=args.cdp_port, log=log)

    items = load_inputs(args.links, args.file, default_site=args.site)
    if not items:
        print("未找到 ASIN。请在 asins.txt 中填写，或命令行传入链接/ASIN。")
        print("示例：python listing_core.py B0XXXXXXXX")
        sys.exit(1)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    log(f"共 {len(items)} 个任务：{[i['asin'] + '/' + i['site'] for i in items]}")
    scraper = make_scraper()
    results = []

    try:
        for i, item in enumerate(items):
            res = scrape_one(scraper, item["asin"], site=item["site"], grab_media=args.media,
                             use_browser=args.browser, browser_fallback=args.browser_fallback,
                             cdp_url=args.cdp, zip_code=args.zip, ensure_zip=not args.no_zip_set)
            results.append(res)
            if i < len(items) - 1:
                time.sleep(args.delay + random.uniform(0, 1.5))
    finally:
        close_browser()

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    # 可读文件名：抓取时间_商品数
    n_asin = len(results)
    base_name = f"亚马逊Listing抓取_{stamp}_{n_asin}个商品"
    csv_path = os.path.join(OUTPUT_DIR, f"{base_name}.csv")
    xlsx_path = os.path.join(OUTPUT_DIR, f"{base_name}.xlsx")
    txt_path = os.path.join(OUTPUT_DIR, f"{base_name}_文案.txt")

    # 下载图片/视频到本地（--media 时执行），并建立变体主图映射
    media_map = {}
    if args.media:
        media_dir = os.path.join(OUTPUT_DIR, f"{base_name}_媒体素材")
        media_map = download_media(results, media_dir, scraper=scraper, log=log)

    n_rows = export_csv(results, csv_path, media_map)
    export_xlsx(results, xlsx_path, media_map=media_map, embed_images=args.media)
    export_text(results, txt_path)
    if args.media:
        asset_path = os.path.join(OUTPUT_DIR, f"{base_name}_素材清单.csv")
        export_assets(results, asset_path)
        print(f"素材清单: {asset_path}")
        print(f"媒体文件夹: {os.path.join(OUTPUT_DIR, f'{base_name}_媒体素材')}")

    ok = sum(1 for r in results if r["status"] == "ok")
    log("\n========== 完成 ==========")
    log(f"商品数: {len(results)}  成功: {ok}  变体总行数: {n_rows}")
    log(f"表格(Excel): {xlsx_path}")
    log(f"表格(CSV) : {csv_path}")
    log(f"文案(TXT) : {txt_path}")

    # 结构化输出：给 agent / 其它程序调用
    payload = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "count": len(results),
        "ok": ok,
        "rows": n_rows,
        "xlsx": xlsx_path,
        "csv": csv_path,
        "txt": txt_path,
        "media_dir": media_dir if args.media else "",
        "items": [
            {
                "asin": r["asin"], "site": r["site"], "status": r["status"],
                "title": r["title"], "brand": r["brand"],
                "price": r["price_text"], "price_value": r["price_value"],
                "fulfillment": r["fulfillment"],
                "availability": r.get("availability", ""),
                "delivery": r["delivery"], "shipping": r["shipping"],
                "shipping_note": r.get("shipping_raw", ""),
                "bullets": r["bullets"].split("\n") if r["bullets"] else [],
                "highlights": r["highlights"].split("\n") if r["highlights"] else [],
                "description": r["description"],
                "variants": r["variants"],
                "has_aplus": r["has_aplus"],
                "images_count": len(r["images"]),
                "videos_count": len(r["videos"]),
                "aplus_count": len(r.get("aplus_images", [])),
                "url": r["url"],
            }
            for r in results
        ],
    }
    if args.json_out:
        with open(args.json_out, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        log(f"JSON     : {args.json_out}")


if __name__ == "__main__":
    main()
