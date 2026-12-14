# -*- coding: utf-8 -*-
"""
亚马逊工具箱 · 单文件版
=======================
一个 exe 里装两个工具：
  ① 批量搜索关键词   —— 抓前台搜索结果数 + 首页商品 + FBA/FBM
  ② 批量抓取 Listing —— 抓标题/五点/价格/配送/运费/变体 + 主图副图视频A+ 图

用法：
  双击 exe 直接开界面；
  命令行（给 Agent 或批处理调用）：
     AmazonToolkit.exe --cli search  -k "dog bed,cat tree" --site com --json-out out.json
     AmazonToolkit.exe --cli listing B0XXXXXXXX,B0YYYYYYYY --site com --media --json-out out.json
     AmazonToolkit.exe --selftest
"""

import os
import sys
import json
import queue
import threading
import time
import traceback
from datetime import datetime

APP_NAME = "亚马逊工具箱"
APP_VER = "1.0"


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = app_dir()
OUTPUT_ROOT = os.path.join(BASE_DIR, "抓取结果")
CDP_PORT = 9222
START_TAB = 1

SITE_LABELS = [
    ("美国站 amazon.com", "com"),
    ("加拿大站 amazon.ca", "ca"),
    ("澳洲站 amazon.com.au", "au"),
    ("墨西哥站 amazon.com.mx", "mx"),
    ("英国站 amazon.co.uk", "uk"),
    ("德国站 amazon.de", "de"),
    ("法国站 amazon.fr", "fr"),
    ("意大利站 amazon.it", "it"),
    ("西班牙站 amazon.es", "es"),
    ("日本站 amazon.co.jp", "jp"),
]


# ============================================================ 命令行模式
def _cli_out_stream():
    """窗口版 exe 没有控制台，把输出兜到日志文件，供 Agent 读取。"""
    os.makedirs(OUTPUT_ROOT, exist_ok=True)
    path = os.path.join(OUTPUT_ROOT, f"运行日志_{datetime.now():%Y%m%d_%H%M%S}.txt")
    return open(path, "w", encoding="utf-8"), path


def cli_main(argv):
    import argparse
    import cdp
    import browser
    import search_core
    import listing_core as core

    p = argparse.ArgumentParser(prog="AmazonToolkit", add_help=True)
    p.add_argument("--cli", choices=["search", "listing"], help="命令行子模式")
    p.add_argument("targets", nargs="*", help="关键词或 ASIN（也可用 -k / -f 传入）")
    p.add_argument("-k", "--keywords", default="", help="关键词，逗号分隔")
    p.add_argument("-f", "--file", default="", help="清单文件（每行一个，支持一行逗号多个）")
    p.add_argument("-s", "--site", default="com", help="站点代码，默认 com")
    p.add_argument("--site-label", default=None, help="站点中文名，如 美国站")
    p.add_argument("--media", action="store_true", help="Listing 模式下载主图/副图/视频/A+")
    p.add_argument("--zip", default="10001", help="美国站配送邮编")
    p.add_argument("--no-browser", action="store_true", help="不用渲染浏览器（价格运费会缺）")
    p.add_argument("--json-out", default="", help="结构化结果 JSON 路径")
    p.add_argument("--selftest", action="store_true", help="只做环境自检")
    p.add_argument("--port", type=int, default=CDP_PORT)
    p.add_argument("--browser-path", default="",
                   help="手动指定浏览器 exe（找不到 Edge/Chrome 时用），会记住到配置文件")
    args = p.parse_args(argv)

    stream, log_path = _cli_out_stream()

    def log(msg):
        s = str(msg)
        stream.write(s + "\n")
        stream.flush()
        try:
            if sys.stdout is not None:  # 有控制台时同时打屏（不走 print，避免钩子递归）
                sys.stdout.write(s + "\n")
                sys.stdout.flush()
        except Exception:  # noqa
            pass

    # 核心模块内部用的是 print，这里一并导入日志文件，方便排查
    import builtins

    def _hooked_print(*a, **k):
        try:
            log(" ".join(str(x) for x in a))
        except Exception:  # noqa
            pass

    builtins.print = _hooked_print

    # 站点解析（允许 --site-label "美国站"）
    site = args.site
    if args.site_label:
        label = args.site_label
        for lb, code in SITE_LABELS:
            if label and (label in lb or lb.startswith(label)):
                site = code
                break

    report = {"generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
              "mode": args.cli, "site": site, "ok": False, "log": log_path}

    # 手动指定浏览器（优先于自动查找），并记住到配置文件
    if args.browser_path:
        if os.path.exists(args.browser_path):
            browser.set_browser_path(args.browser_path)
            log(f"已记住浏览器：{args.browser_path}")
        else:
            log(f"--browser-path 指向的文件不存在：{args.browser_path}")

    try:
        if args.selftest:
            exe = browser.find_browser_exe()
            mods = {}
            for name in ("cdp", "websocket", "bs4", "lxml", "openpyxl", "PIL", "cloudscraper", "requests"):
                try:
                    __import__(name)
                    mods[name] = "ok"
                except Exception as e:  # noqa
                    mods[name] = f"缺失: {repr(e)[:60]}"
            report.update({
                "ok": True,
                "frozen": getattr(sys, "frozen", False),
                "app_dir": BASE_DIR,
                "output_dir": OUTPUT_ROOT,
                "writable": _writable(OUTPUT_ROOT),
                "browser": exe,
                "browser_found": bool(exe),
                "browser_source": "用户指定" if browser.configured_browser() else "自动查找",
                "config": browser.config_path(),
                "port_alive": cdp.port_alive(args.port),
                "browser_channel_ok": bool(getattr(core, "_PLAYWRIGHT_OK", False)),
                "modules": mods,
                "python": sys.version,
            })
            log(json.dumps(report, ensure_ascii=False, indent=2))
            return 0

        if not args.cli:
            log("缺少 --cli search|listing")
            return 2

        # 浏览器：除非明确要求不用，都先确保调试端口在线
        if not args.no_browser:
            if not cdp.port_alive(args.port):
                log(f"启动调试浏览器（端口 {args.port}）…")
                if not browser.launch(args.port, url="https://www.amazon.com/", log=log):
                    log("浏览器启动失败：没找到 Edge/Chrome。")
            else:
                log(f"调试浏览器已在线（端口 {args.port}）")

        if args.cli == "search":
            kws = search_core.read_keywords(args.keywords.replace(",", "\n"))
            kws += [t for t in args.targets if t.strip()]
            if args.file and os.path.exists(args.file):
                with open(args.file, encoding="utf-8-sig") as f:
                    kws += search_core.read_keywords(f.read())
            kws = search_core.read_keywords("\n".join(kws))
            if not kws:
                log("没有可用关键词。")
                return 2
            log(f"关键词 {len(kws)} 个，站点 {site}")
            results, xlsx = search_core.run(kws, site=site, port=args.port,
                                            out_dir=OUTPUT_ROOT, log=log)
            report.update({"ok": bool(results), "count": len(results),
                           "xlsx": xlsx,
                           "items": [{"keyword": r["keyword"], "total": r["total"],
                                      "is_over": r["is_over"], "page": r["page_count"],
                                      "fba": r["fba"], "fbm": r["fbm"], "unknown": r.get("unknown", 0), "pct": r["pct"],
                                      "products": r["products"]} for r in results]})

        else:  # listing
            raw = "\n".join(args.targets)
            if args.file and os.path.exists(args.file):
                with open(args.file, encoding="utf-8-sig") as f:
                    raw += "\n" + f.read()
            items = core.parse_input_lines(raw, default_site=site)
            if not items:
                log("没有可用 ASIN。")
                return 2
            log(f"任务 {len(items)} 个，站点默认 {site}")

            os.makedirs(OUTPUT_ROOT, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            base = f"Listing抓取_{stamp}_{len(items)}个商品"
            scraper = core.make_scraper()
            results, media_map = [], {}
            use_browser = not args.no_browser
            for i, item in enumerate(items, 1):
                log(f"→ [{i}/{len(items)}] {item['asin']} 站点={item['site']}")
                try:
                    res = core.scrape_one(scraper, item["asin"], site=item["site"],
                                          grab_media=args.media, use_browser=use_browser,
                                          browser_fallback=use_browser,
                                          cdp_url=f"http://localhost:{args.port}",
                                          zip_code=args.zip, ensure_zip=True)
                except Exception:  # noqa
                    log(traceback.format_exc())
                    continue
                results.append(res)
                log(f"   {res.get('status')} | 价格 {res.get('price_text') or '—'} | "
                    f"{res.get('fulfillment')} | 运费 {res.get('shipping') or '—'}")
            if use_browser:
                core.close_browser()

            if results:
                if args.media:
                    media_map = core.download_media(
                        results, os.path.join(OUTPUT_ROOT, base + "_媒体素材"),
                        scraper=scraper, log=log)
                xlsx = os.path.join(OUTPUT_ROOT, base + ".xlsx")
                core.export_csv(results, os.path.join(OUTPUT_ROOT, base + ".csv"), media_map)
                core.export_xlsx(results, xlsx, media_map=media_map, embed_images=args.media)
                core.export_text(results, os.path.join(OUTPUT_ROOT, base + "_文案.txt"))
                report.update({"ok": True, "count": len(results), "xlsx": xlsx,
                               "media_dir": os.path.join(OUTPUT_ROOT, base + "_媒体素材")
                               if args.media else "",
                               "items": [{"asin": r.get("asin"), "site": r.get("site"),
                                          "status": r.get("status"), "title": r.get("title"),
                                          "brand": r.get("brand"), "price": r.get("price_text"),
                                          "price_value": r.get("price_value"),
                                          "fulfillment": r.get("fulfillment"),
                                          "availability": r.get("availability"),
                                          "delivery": r.get("delivery"),
                                          "shipping": r.get("shipping"),
                                          "shipping_note": r.get("shipping_raw"),
                                          "variants": len(r.get("variants") or []),
                                          "images": r.get("images_count"),
                                          "videos": r.get("videos_count"),
                                          "aplus": r.get("aplus_count"),
                                          "url": r.get("url")} for r in results]})

    except Exception:  # noqa
        report["error"] = traceback.format_exc()
        log(report["error"])

    log("\n===== 结果摘要 =====")
    log(json.dumps({k: v for k, v in report.items() if k != "items"}, ensure_ascii=False, indent=2))
    if args.json_out:
        path = args.json_out
        if not os.path.isabs(path):
            path = os.path.join(BASE_DIR, path)
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        log(f"JSON: {path}")
    stream.close()
    return 0 if report.get("ok") else 1


def _writable(path):
    try:
        os.makedirs(path, exist_ok=True)
        probe = os.path.join(path, ".write_test")
        with open(probe, "w") as f:
            f.write("1")
        os.remove(probe)
        return True
    except Exception:  # noqa
        return False


# ============================================================ 图形界面
def gui_main():
    import tkinter as tk
    from tkinter import ttk, messagebox, scrolledtext

    import cdp
    import browser
    import search_core
    import listing_core as core

    try:  # 高 DPI 下字不糊
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa
        pass

    FONT = ("Microsoft YaHei UI", 10)
    MONO = ("Consolas", 10)
    BG = "#f7f8fa"

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title(f"{APP_NAME} v{APP_VER}")
            self.geometry("1100x820")
            self.minsize(980, 720)
            self.configure(bg=BG)
            self.logq = queue.Queue()
            self.busy = False
            self.last_dir = OUTPUT_ROOT
            self._style()
            self._build()
            self._install_print_hook()
            self.after(120, self._drain_log)
            self.after(300, self._refresh_browser_state)

        # ---------------------------------------------------------- 外观
        def _style(self):
            st = ttk.Style(self)
            try:
                st.theme_use("clam")
            except Exception:  # noqa
                pass
            st.configure("TLabel", font=FONT, background=BG)
            st.configure("TLabelframe", background=BG)
            st.configure("TLabelframe.Label", font=("Microsoft YaHei UI", 10, "bold"),
                         foreground="#1f4e78", background=BG)
            st.configure("TFrame", background=BG)
            st.configure("TNotebook", background=BG)
            st.configure("TNotebook.Tab", font=("Microsoft YaHei UI", 10), padding=(18, 8))
            # 选中的标签页：深蓝底白字；未选中：浅灰底深灰字。对比拉满，一眼能看出在哪一页
            st.map("TNotebook.Tab",
                   background=[("selected", "#1f4e78"), ("active", "#d9e4ee"), ("!selected", "#e9eef3")],
                   foreground=[("selected", "#ffffff"), ("active", "#1f4e78"), ("!selected", "#6b7885")],
                   font=[("selected", ("Microsoft YaHei UI", 10, "bold"))])
            st.configure("Big.TButton", font=("Microsoft YaHei UI", 11, "bold"), padding=(14, 7))
            st.configure("TButton", font=FONT, padding=(10, 5))
            st.configure("TCheckbutton", background=BG, font=FONT)

        def _build(self):
            # 顶部
            head = tk.Frame(self, bg="#1f4e78", height=52)
            head.pack(fill="x")
            head.pack_propagate(False)
            tk.Label(head, text=f"  {APP_NAME}", bg="#1f4e78", fg="white",
                     font=("Microsoft YaHei UI", 14, "bold")).pack(side="left", pady=10)
            tk.Label(head, text="关键词批量搜索 + Listing 批量抓取",
                     bg="#1f4e78", fg="#c9dced", font=("Microsoft YaHei UI", 9)).pack(side="left", padx=10)

            self.lbl_browser = tk.Label(head, text="● 浏览器未启动", bg="#1f4e78", fg="#ff9a9a",
                                        font=("Microsoft YaHei UI", 9))
            self.lbl_browser.pack(side="right", padx=(0, 14))
            ttk.Button(head, text="启动抓取浏览器", command=self.on_launch).pack(side="right", padx=6, pady=9)
            ttk.Button(head, text="指定浏览器", command=self.on_pick_browser).pack(side="right", padx=6, pady=9)
            ttk.Button(head, text="重置浏览器", command=self.on_reset_browser).pack(side="right", padx=6, pady=9)

            # 标签页
            self.nb = ttk.Notebook(self)
            self.nb.pack(fill="both", expand=True, padx=10, pady=(8, 4))
            self.tab_search = ttk.Frame(self.nb)
            self.tab_list = ttk.Frame(self.nb)
            self.nb.add(self.tab_search, text="① 批量搜索关键词")
            self.nb.add(self.tab_list, text="② 批量抓取 Listing")
            self._build_search(self.tab_search)
            self._build_listing(self.tab_list)
            # 命令行 --ui-tab 2 可直接开在第二个标签页（做截图/脚本演示用）
            if START_TAB == 2:
                self.nb.select(self.tab_list)

            # 日志
            frm = ttk.LabelFrame(self, text="运行日志")
            frm.pack(fill="both", expand=True, padx=10, pady=(0, 4))
            self.txt_log = scrolledtext.ScrolledText(frm, height=8, font=MONO, wrap="word",
                                                     background="#1e1e1e", foreground="#d4d4d4",
                                                     insertbackground="white", relief="flat")
            self.txt_log.pack(fill="both", expand=True, padx=8, pady=6)
            self.txt_log.configure(state="disabled")

            # 底栏
            bar = tk.Frame(self, bg=BG)
            bar.pack(fill="x", padx=10, pady=(0, 8))
            ttk.Button(bar, text="打开结果文件夹", command=self.open_output).pack(side="left")
            ttk.Button(bar, text="使用说明", command=self.show_help).pack(side="left", padx=8)
            self.lbl_status = tk.Label(bar, text="就绪", bg=BG, fg="#1f4e78", font=FONT)
            self.lbl_status.pack(side="right")

        # ---------------------------------------------------- 标签①搜索
        def _build_search(self, root):
            pad = {"padx": 12, "pady": 6}
            box = ttk.LabelFrame(root, text="关键词（每行一个；也可一行用逗号隔开）")
            box.pack(fill="both", expand=True, **pad)
            ttk.Label(box, text="例：dog bed, cat tree, pet water fountain    ← 直接用英文逗号分行",
                      foreground="#666").pack(anchor="w", padx=10, pady=(6, 0))
            self.txt_kw = tk.Text(box, height=10, font=MONO, wrap="word", relief="solid", bd=1)
            self.txt_kw.pack(fill="both", expand=True, padx=10, pady=6)

            opt = ttk.Frame(box)
            opt.pack(fill="x", padx=10, pady=(0, 8))
            ttk.Label(opt, text="站点：").pack(side="left")
            self.var_site_s = tk.StringVar(value=SITE_LABELS[0][0])
            ttk.Combobox(opt, textvariable=self.var_site_s, state="readonly", width=20,
                         values=[lb for lb, _ in SITE_LABELS]).pack(side="left", padx=(0, 14))
            self.btn_search = ttk.Button(opt, text="开始搜索", style="Big.TButton",
                                         command=self.on_search)
            self.btn_search.pack(side="left")
            ttk.Label(opt, text="每个词约 5~8 秒", foreground="#888").pack(side="left", padx=10)

        # --------------------------------------------------- 标签②Listing
        def _build_listing(self, root):
            pad = {"padx": 12, "pady": 6}
            box = ttk.LabelFrame(root, text="ASIN 或商品链接（每行一个，也支持一行多个）")
            box.pack(fill="both", expand=True, **pad)
            ttk.Label(box, text="例：B0HRVM4CFN,B0HRFMC2HM,B0HRK4Y43R    B07BGLT25K, ca    B07BGLT25K 加拿大",
                      foreground="#666").pack(anchor="w", padx=10, pady=(6, 0))
            self.txt_asin = tk.Text(box, height=10, font=MONO, wrap="none", relief="solid", bd=1)
            self.txt_asin.pack(fill="both", expand=True, padx=10, pady=6)

            opt = ttk.LabelFrame(root, text="选项")
            opt.pack(fill="x", **pad)
            r1 = ttk.Frame(opt)
            r1.pack(fill="x", padx=10, pady=6)
            ttk.Label(r1, text="默认站点：").pack(side="left")
            self.var_site_l = tk.StringVar(value=SITE_LABELS[0][0])
            ttk.Combobox(r1, textvariable=self.var_site_l, state="readonly", width=20,
                         values=[lb for lb, _ in SITE_LABELS]).pack(side="left", padx=(0, 14))
            ttk.Label(r1, text="美国站邮编：").pack(side="left")
            self.var_zip = tk.StringVar(value="10001")
            ttk.Entry(r1, textvariable=self.var_zip, width=8).pack(side="left", padx=(0, 14))
            ttk.Label(r1, text="间隔秒：").pack(side="left")
            self.var_delay = tk.StringVar(value="3")
            ttk.Entry(r1, textvariable=self.var_delay, width=5).pack(side="left")

            r2 = ttk.Frame(opt)
            r2.pack(fill="x", padx=10, pady=(0, 8))
            self.var_browser = tk.BooleanVar(value=True)
            tk.Checkbutton(r2, text="用浏览器渲染抓（价格/运费完整，推荐）",
                           variable=self.var_browser, bg=BG, activebackground=BG,
                           font=FONT, anchor="w", highlightthickness=0, bd=0).pack(side="left", padx=(0, 16))
            self.var_media = tk.BooleanVar(value=True)
            tk.Checkbutton(r2, text="下载主图/副图/视频/A+图", variable=self.var_media,
                           bg=BG, activebackground=BG, font=FONT, anchor="w",
                           highlightthickness=0, bd=0).pack(side="left", padx=(0, 16))
            self.btn_list = ttk.Button(r2, text="开始抓取", style="Big.TButton",
                                       command=self.on_listing)
            self.btn_list.pack(side="left")

        # ------------------------------------------------------- 通用
        def log(self, msg):
            self.logq.put(str(msg))

        def _install_print_hook(self):
            """把核心模块里的 print 也导到界面日志。"""
            import builtins
            real = builtins.print

            def hooked(*a, **k):
                try:
                    self.log(" ".join(str(x) for x in a))
                except Exception:  # noqa
                    pass
                try:
                    real(*a, **k)
                except Exception:  # noqa
                    pass

            builtins.print = hooked

        def _drain_log(self):
            try:
                while True:
                    msg = self.logq.get_nowait()
                    self.txt_log.configure(state="normal")
                    self.txt_log.insert("end", msg + "\n")
                    self.txt_log.see("end")
                    self.txt_log.configure(state="disabled")
            except queue.Empty:
                pass
            self.after(120, self._drain_log)

        def status(self, text, color="#1f4e78"):
            self.after(0, lambda: self.lbl_status.configure(text=text, fg=color))

        def _refresh_browser_state(self):
            alive = cdp.port_alive(CDP_PORT, timeout=1)
            if alive:
                self.lbl_browser.configure(text="● 抓取浏览器已连接", fg="#9be89b")
            else:
                exe = browser.find_browser_exe()
                if exe:
                    self.lbl_browser.configure(text="● 浏览器未启动", fg="#ff9a9a")
                else:
                    self.lbl_browser.configure(text="● 没找到浏览器，点「指定浏览器」", fg="#ffb300")
            self.after(3000, self._refresh_browser_state)

        def on_pick_browser(self):
            """手动指定浏览器 exe，路径记到 %LOCALAPPDATA%\\AmazonToolkit\\config.json"""
            from tkinter import filedialog
            cur = browser.find_browser_exe() or ""
            path = filedialog.askopenfilename(
                title="选择 Edge 或 Chrome 的 exe（例如 msedge.exe / chrome.exe）",
                initialdir=os.path.dirname(cur) if cur else "C:\\Program Files",
                filetypes=[("浏览器程序", "*.exe"), ("所有文件", "*.*")])
            if not path:
                return
            if not os.path.exists(path):
                self.log(f"路径不存在：{path}")
                return
            browser.set_browser_path(path)
            warn = "" if browser.looks_like_browser(path) else "（注意：这个文件名不像 Chromium 系浏览器，可能启不了调试端口）"
            self.log(f"已记住浏览器：{path}{warn}")
            self.log(f"配置文件：{browser.config_path()}")
            threading.Thread(target=self.ensure_browser, daemon=True).start()

        def on_reset_browser(self):
            """清掉手动指定的浏览器路径，回到自动查找。"""
            browser.set_browser_path("")
            exe = browser.find_browser_exe()
            self.log("已清除手动指定的浏览器路径。")
            if exe:
                self.log(f"自动查找到：{exe}")
            else:
                self.log("自动查找也没找到 Edge / Chrome，请点「指定浏览器」手动选一个。")

        def set_busy(self, busy):
            state = "disabled" if busy else "normal"
            for w in (self.btn_search, self.btn_list):
                self.after(0, lambda w=w: w.configure(state=state))

        def ensure_browser(self, quiet=False):
            if cdp.port_alive(CDP_PORT):
                if not quiet:
                    self.log("抓取浏览器在线，可直接开始。")
                return True
            self.log("正在启动抓取浏览器…（首次会弹出一个浏览器窗口，属正常）")
            ok = browser.launch(CDP_PORT, url="https://www.amazon.com/", log=self.log)
            if ok:
                self.log("浏览器已就绪。若美国站价格或运费不准，请在浏览器里把配送地址改成 10001 一次，之后会记住。")
            else:
                self.log("没找到 Edge / Chrome。点右上角「指定浏览器」手动选中你的浏览器 exe 即可。")
            return ok

        def on_launch(self):
            threading.Thread(target=self.ensure_browser, daemon=True).start()

        def current_site(self, var):
            label = var.get()
            for lb, code in SITE_LABELS:
                if lb == label:
                    return code
            return "com"

        # ---------------------------------------------------- 搜索动作
        def on_search(self):
            if self.busy:
                return
            kws = search_core.read_keywords(self.txt_kw.get("1.0", "end"))
            if not kws:
                messagebox.showwarning("提示", "请先输入关键词，每行一个。")
                return
            site = self.current_site(self.var_site_s)
            self.busy = True
            self.set_busy(True)
            self.status("搜索中…")
            self.log("")
            self.log(f"===== 开始搜索：{len(kws)} 个关键词，站点 {site} =====")
            threading.Thread(target=self._run_search, args=(kws, site), daemon=True).start()

        def _run_search(self, kws, site):
            try:
                if not self.ensure_browser(quiet=True):
                    self.status("浏览器不可用", "#c00000")
                    return
                results, xlsx = search_core.run(kws, site=site, port=CDP_PORT,
                                                out_dir=OUTPUT_ROOT, log=self.log)
                if xlsx:
                    self.last_dir = os.path.dirname(xlsx)
                    self.log(f"\\n完成：{len(results)} 个关键词，结果已存到 {xlsx}")
                    self.status(f"完成 · {len(results)} 个关键词")
                else:
                    self.status("没取到结果", "#c00000")
            except Exception:
                self.log(traceback.format_exc())
                self.status("出错", "#c00000")
            finally:
                self.busy = False
                self.set_busy(False)

        # --------------------------------------------------- Listing 动作
        def on_listing(self):
            if self.busy:
                return
            default_site = self.current_site(self.var_site_l)
            items = core.parse_input_lines(self.txt_asin.get("1.0", "end"), default_site=default_site)
            if not items:
                messagebox.showwarning("提示", "请先粘贴 ASIN 或商品链接。")
                return
            self.busy = True
            self.set_busy(True)
            self.status("抓取中…")
            self.log("")
            self.log(f"===== 开始抓取：{len(items)} 个商品 =====")
            threading.Thread(target=self._run_listing, args=(items,), daemon=True).start()

        def _run_listing(self, items):
            use_browser = self.var_browser.get()
            try:
                if use_browser and not self.ensure_browser(quiet=True):
                    self.log("浏览器没起来，改为静态抓取，价格/运费可能缺失。")
                zip_code = self.var_zip.get().strip() or "10001"
                try:
                    delay = float(self.var_delay.get())
                except ValueError:
                    delay = 3.0
                scraper = core.make_scraper()
                results = []
                total = len(items)
                for i, item in enumerate(items, 1):
                    self.log(f"→ [{i}/{total}] {item['asin']}  站点={item['site']}")
                    try:
                        res = core.scrape_one(scraper, item["asin"], site=item["site"],
                                              grab_media=False, use_browser=use_browser,
                                              browser_fallback=use_browser,
                                              cdp_url=f"http://localhost:{CDP_PORT}",
                                              zip_code=zip_code, ensure_zip=True)
                    except Exception:
                        self.log(traceback.format_exc())
                        continue
                    results.append(res)
                    self.log(f"   {res.get('status')}｜{res.get('price_text') or '—'}｜"
                             f"{res.get('fulfillment')}｜运费 {res.get('shipping') or '—'}")
                    if i < total:
                        time.sleep(delay)
                if use_browser:
                    core.close_browser()

                if not results:
                    self.status("全部失败", "#c00000")
                    return
                self._export(results, self.var_media.get())
                ok = sum(1 for r in results if r.get("status") == "ok")
                self.log("")
                self.log(f"===== 完成：{len(results)} 个商品，成功 {ok} 个 =====")
                self.status(f"完成 · 成功 {ok}/{len(results)}")
            except Exception:
                self.log(traceback.format_exc())
                self.status("出错", "#c00000")
            finally:
                self.busy = False
                self.set_busy(False)

        def _export(self, results, grab_media):
            os.makedirs(OUTPUT_ROOT, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            base = f"Listing抓取_{stamp}_{len(results)}个商品"
            media_dir = os.path.join(OUTPUT_ROOT, base + "_媒体素材")
            self.log("正在生成 Excel…")
            media_map = {}
            if grab_media:
                self.log("正在下载图片/视频/A+（体积较大，请稍等）…")
                media_map = core.download_media(results, media_dir,
                                                scraper=core.make_scraper(), log=self.log)
            xlsx = os.path.join(OUTPUT_ROOT, base + ".xlsx")
            core.export_csv(results, os.path.join(OUTPUT_ROOT, base + ".csv"), media_map)
            core.export_xlsx(results, xlsx, media_map=media_map, embed_images=grab_media)
            core.export_text(results, os.path.join(OUTPUT_ROOT, base + "_文案.txt"))
            self.last_dir = OUTPUT_ROOT
            self.log(f"Excel：{xlsx}")
            if grab_media:
                self.log(f"素材：{media_dir}")

        # ------------------------------------------------------- 其它
        def open_output(self):
            os.makedirs(OUTPUT_ROOT, exist_ok=True)
            try:
                os.startfile(OUTPUT_ROOT)
            except Exception:  # noqa
                messagebox.showinfo("结果文件夹", OUTPUT_ROOT)

        def show_help(self):
            messagebox.showinfo("使用说明", (
                "① 批量搜索关键词\n"
                "   一行一个关键词，点「开始搜索」。\n"
                "   输出：总结果数、首页商品、FBA/FBM、FBA占比。\n\n"
                "② 批量抓取 Listing\n"
                "   粘贴 ASIN 或商品链接，一行多个用逗号隔开。\n"
                "   勾选「下载主图副图视频A+」会多花时间，但素材更全。\n\n"
                "浏览器：点右上角「启动抓取浏览器」，会打开一个专用窗口。\n"
                "  第一次用美国站，请在这个窗口里把配送地址设为 10001，之后会记住。\n\n"
                f"结果都在：{OUTPUT_ROOT}"
            ))

    App().mainloop()
    return 0


def main():
    global START_TAB
    argv = sys.argv[1:]
    if "--ui-tab" in argv:
        i = argv.index("--ui-tab")
        try:
            START_TAB = int(argv[i + 1])
        except Exception:  # noqa
            START_TAB = 1
        argv = argv[:i] + argv[i + 2:]
    if argv and (argv[0] in ("--cli", "--selftest") or "--cli" in argv or "--selftest" in argv):
        return cli_main(argv)
    return gui_main()


if __name__ == "__main__":
    sys.exit(main())