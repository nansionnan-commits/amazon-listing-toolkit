# -*- coding: utf-8 -*-
"""
cdp.py —— 极简 Chrome DevTools Protocol 客户端
==============================================
用途：不依赖 playwright / selenium，直接 WebSocket 连本机 Edge/Chrome 的调试端口，
      完成「开新标签 -> 打开网址 -> 读渲染后 HTML / 执行 JS -> 关标签」。

只实现本项目用到的能力，体积小、打包稳。
"""

import json
import time
import urllib.request
import uuid

import websocket


class CDPError(Exception):
    pass


def list_targets(port=9222, timeout=3):
    with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8", "ignore"))


def version_info(port=9222, timeout=3):
    with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8", "ignore"))


def port_alive(port=9222, timeout=2):
    try:
        version_info(port, timeout)
        return True
    except Exception:  # noqa
        return False


class _WS:
    """一条 websocket 通道，自动跳过事件消息，只返回匹配 id 的响应。"""

    def __init__(self, url, timeout=30):
        try:
            self.ws = websocket.create_connection(url, timeout=timeout,
                                                  suppress_origin=True)
        except TypeError:  # 老版本 websocket-client 没有 suppress_origin
            self.ws = websocket.create_connection(url, timeout=timeout)
        self.mid = 0
        self.closed = False

    def send(self, method, params=None, timeout=30):
        self.mid += 1
        mid = self.mid
        payload = {"id": mid, "method": method}
        if params:
            payload["params"] = params
        self.ws.send(json.dumps(payload))
        deadline = time.time() + timeout
        while True:
            left = deadline - time.time()
            if left <= 0:
                raise CDPError(f"等待 {method} 响应超时")
            try:
                self.ws.settimeout(max(1.0, left))
            except Exception:  # noqa
                pass
            raw = self.ws.recv()
            if not raw:
                raise CDPError("连接被关闭")
            try:
                msg = json.loads(raw)
            except Exception:  # noqa
                continue
            if msg.get("id") == mid:
                if "error" in msg:
                    raise CDPError(f"{method} 失败: {msg['error']}")
                return msg.get("result", {})
            # 其它是事件，丢弃

    def close(self):
        if self.closed:
            return
        self.closed = True
        try:
            self.ws.close()
        except Exception:  # noqa
            pass


class Page:
    """一个浏览器标签页的轻量封装，方法名故意对齐 playwright 的常用子集。"""

    def __init__(self, port=9222, target_id=None, ws_url=None, timeout=30):
        self.port = port
        self.target_id = target_id
        self._ws = _WS(ws_url, timeout=timeout) if ws_url else None
        if self._ws:
            try:
                self._ws.send("Page.enable", timeout=10)
            except Exception:  # noqa
                pass

    # ------------------------------------------------------------------ 基础
    def send(self, method, params=None, timeout=30):
        if not self._ws:
            raise CDPError("页面未连接")
        return self._ws.send(method, params, timeout=timeout)

    def evaluate(self, expression, arg=None, timeout=30):
        """expression 可以是表达式，也可以是 (x)=>... 形式的函数；arg 会作为参数传入。"""
        expr = expression
        if arg is not None:
            expr = "(%s)(%s)" % (expression, json.dumps(arg, ensure_ascii=False))
        r = self.send("Runtime.evaluate", {
            "expression": expr,
            "returnByValue": True,
            "awaitPromise": True,
        }, timeout=timeout)
        res = r.get("result", {})
        if res.get("subtype") == "error":
            raise CDPError(res.get("description", "JS 执行出错"))
        return res.get("value")

    # ------------------------------------------------------------------ 导航
    def goto(self, url, timeout=30, wait_until="domcontentloaded"):
        self.send("Page.navigate", {"url": url}, timeout=15)
        deadline = time.time() + timeout
        want = "interactive" if wait_until == "domcontentloaded" else "complete"
        while time.time() < deadline:
            try:
                state = self.evaluate("document.readyState", timeout=5)
            except Exception:  # noqa
                state = None
            if state == "complete":
                return True
            if state == "interactive" and want == "interactive":
                return True
            time.sleep(0.3)
        return False

    def reload(self, timeout=25, wait_until="domcontentloaded"):
        self.send("Page.reload", {}, timeout=10)
        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                if self.evaluate("document.readyState", timeout=5) == "complete":
                    return True
            except Exception:  # noqa
                pass
            time.sleep(0.3)
        return False

    def content(self, timeout=40):
        return self.evaluate("document.documentElement.outerHTML", timeout=timeout)

    # ------------------------------------------------------------------ 选择器
    def wait_for_selector(self, selector, timeout=6000):
        js = ("(() => { const s=%s; return !!(s && document.querySelector(s)); })()"
              % json.dumps(selector))
        deadline = time.time() + timeout / 1000.0
        while time.time() < deadline:
            try:
                if self.evaluate(js, timeout=8):
                    return True
            except Exception:  # noqa
                pass
            time.sleep(0.25)
        return False

    def eval_on_selector(self, selector, func):
        js = ("(() => { const el = document.querySelector(%s);"
              "if (!el) return null; return (%s)(el); })()"
              % (json.dumps(selector), func))
        return self.evaluate(js)

    def close(self):
        if self._ws:
            self._ws.close()


# --------------------------------------------------------------------- 标签管理
def _browser_ws(port=9222):
    """拿浏览器级别的 websocket 地址（用于建 / 关标签）。"""
    info = version_info(port)
    return info.get("webSocketDebuggerUrl")


def new_tab(port=9222, url="about:blank", timeout=25):
    """新建标签并连上，返回 Page。"""
    ws_browser = _browser_ws(port)
    if not ws_browser:
        raise CDPError("调试端口未提供 webSocketDebuggerUrl")
    bws = _WS(ws_browser, timeout=15)
    try:
        r = bws.send("Target.createTarget", {"url": url}, timeout=15)
    finally:
        bws.close()
    target_id = r.get("targetId")
    if not target_id:
        raise CDPError("创建标签失败")
    # 轮询拿到该标签的 ws 地址
    deadline = time.time() + timeout
    while time.time() < deadline:
        for t in list_targets(port):
            if t.get("id") == target_id:
                ws_url = t.get("webSocketDebuggerUrl")
                if ws_url:
                    return Page(port=port, target_id=target_id, ws_url=ws_url)
        time.sleep(0.25)
    raise CDPError("标签创建后拿不到调试地址")


def close_tab(port=9222, target_id=None):
    if not target_id:
        return
    try:
        ws_browser = _browser_ws(port)
        bws = _WS(ws_browser, timeout=10)
        try:
            bws.send("Target.closeTarget", {"targetId": target_id}, timeout=10)
        finally:
            bws.close()
    except Exception:  # noqa
        pass


def find_amazon_tab(port=9222, host="amazon."):
    """找一个已经打开的亚马逊标签（复用用户已登录的窗口）。"""
    for t in list_targets(port):
        if t.get("type") == "page" and host in (t.get("url") or ""):
            if t.get("webSocketDebuggerUrl"):
                return Page(port=port, target_id=t.get("id"),
                            ws_url=t["webSocketDebuggerUrl"])
    return None