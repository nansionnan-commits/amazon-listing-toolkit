# -*- coding: utf-8 -*-
"""
browser.py —— 浏览器发现与启动（通用 Windows 适配）
==================================================
不同电脑上 Edge / Chrome 的安装位置五花八门：
  标准 64 位、Program Files (x86) 32 位、仅当前用户安装（AppData）、免安装绿色版……
这里按「注册表 -> 常见路径 -> PATH 搜索」三级兜底，覆盖绝大多数 Windows 10/11。
"""

import os
import shutil
import subprocess
import sys
import time

import cdp

CREATE_NO_WINDOW = 0x08000000


# ---------------------------------------------------------------- 手工指定路径
def config_path():
    """配置文件位置：%LOCALAPPDATA%\\AmazonToolkit\\config.json"""
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    d = os.path.join(base, "AmazonToolkit")
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:  # noqa
        pass
    return os.path.join(d, "config.json")


def load_config():
    try:
        import json
        with open(config_path(), "r", encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:  # noqa
        return {}


def save_config(cfg):
    try:
        import json
        with open(config_path(), "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        return True
    except Exception:  # noqa
        return False


def set_browser_path(path):
    """记住用户手动指定的浏览器 exe；传空字符串则清除。"""
    cfg = load_config()
    cfg["browser_exe"] = (path or "").strip()
    return save_config(cfg)


def configured_browser():
    p = (load_config().get("browser_exe") or "").strip()
    return p if p and os.path.exists(p) else None


def looks_like_browser(path):
    """粗校验：是不是 Chromium 系浏览器的 exe（不做硬性限制，只用于提示）。"""
    name = os.path.basename(path or "").lower()
    known = ("msedge.exe", "chrome.exe", "chromium.exe", "brave.exe",
             "opera.exe", "vivaldi.exe", "thorium.exe")
    return name in known


def _reg_paths():
    """从注册表读 App Paths / StartMenuInternet，拿到真实 exe 路径。"""
    out = []
    try:
        import winreg
    except Exception:  # noqa
        return out
    keys = [
        (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe", ""),
        (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe", ""),
        (r"SOFTWARE\Clients\StartMenuInternet\Microsoft Edge\shell\open\command", ""),
        (r"SOFTWARE\Clients\StartMenuInternet\Google Chrome\shell\open\command", ""),
    ]
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for key, _ in keys:
            try:
                with winreg.OpenKey(hive, key) as k:
                    val, _t = winreg.QueryValueEx(k, "" if "App Paths" in key else None)
                    if not val:
                        continue
                    if val.strip().startswith('"'):
                        val = val.split('"')[1]
                    else:
                        val = val.split(" --")[0].strip()
                    if val.lower().endswith(".exe") and os.path.exists(val):
                        out.append(val)
            except Exception:  # noqa
                continue
    return out


def _known_paths():
    la = os.environ.get("LOCALAPPDATA", "")
    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    return [
        os.path.join(pf, r"Microsoft\Edge\Application\msedge.exe"),
        os.path.join(pf86, r"Microsoft\Edge\Application\msedge.exe"),
        os.path.join(la, r"Microsoft\Edge\Application\msedge.exe"),
        r"C:\Program Files\Edge\App\msedge.exe",
        os.path.join(pf, r"Google\Chrome\Application\chrome.exe"),
        os.path.join(pf86, r"Google\Chrome\Application\chrome.exe"),
        os.path.join(la, r"Google\Chrome\Application\chrome.exe"),
    ]


def find_browser_exe():
    """返回可用的 Edge / Chrome 可执行文件路径；都找不到返回 None。

    优先级：用户手动指定的路径 -> 注册表 -> 常见安装路径 -> PATH。
    """
    p = configured_browser()
    if p:
        return p
    for p in _reg_paths():
        if p and os.path.exists(p):
            return p
    for p in _known_paths():
        if p and os.path.exists(p):
            return p
    for name in ("msedge", "chrome", "msedge.exe", "chrome.exe"):
        p = shutil.which(name)
        if p:
            return p
    return None


def default_profile():
    """调试用浏览器配置目录：放用户本地数据区，避免写 C 盘根目录（无权限时失败）。"""
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    p = os.path.join(base, "AmazonToolkit", "profile")
    os.makedirs(p, exist_ok=True)
    return p


def launch(port=9222, profile=None, url="https://www.amazon.com/", log=print):
    """以调试端口启动浏览器；已在运行则直接返回 True。"""
    if cdp.port_alive(port):
        return True
    exe = find_browser_exe()
    if not exe:
        log("没找到 Edge 或 Chrome。请点界面上的「指定浏览器」手动选中你的浏览器 exe，")
        log("或者命令行加参数 --browser-path \"D:\\某处\\chrome.exe\"。")
        return False
    profile = profile or default_profile()
    try:
        os.makedirs(profile, exist_ok=True)
    except Exception:  # noqa
        pass
    args = [exe,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile}",
            "--no-first-run",
            "--no-default-browser-check",
            "--lang=en-US",
            "--accept-lang=en-US,en",
            "--disable-features=Translate",
            "--remote-allow-origins=*",
            url]
    try:
        kw = {}
        if os.name == "nt":
            kw["creationflags"] = CREATE_NO_WINDOW
        subprocess.Popen(args, **kw)
    except Exception as e:  # noqa
        log(f"启动浏览器失败：{e}")
        return False
    for _ in range(25):
        time.sleep(0.6)
        if cdp.port_alive(port):
            return True
    return False


class Context:
    """对外表现成 playwright 的 BrowserContext（只有 new_page / close 两个能力）。"""

    def __init__(self, port=9222):
        self.port = port
        self._pages = []

    def new_page(self, url="about:blank"):
        pg = cdp.new_tab(self.port, url)
        self._pages.append(pg)
        return pg

    def close(self):
        for pg in self._pages:
            try:
                cdp.close_tab(self.port, pg.target_id)
            except Exception:  # noqa
                pass
        self._pages = []