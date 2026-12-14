# 亚马逊 Listing 工具箱（Amazon Listing Toolkit）

一个 Windows 单文件 exe，同时干两件事：**批量搜索关键词** 和 **批量抓取 Listing 详情（含图/视频/A+）**。
双击就能用，也能被 Agent 用命令行调用。不需要装 Python。

面向亚马逊卖家/运营的日常选品与竞品分析场景：不用一条条点开链接截图存图，跑一遍拿到 Excel。

---

## 它解决什么问题

做亚马逊 FBM/铺货的时候，两件最耗时间的活：

1. **看一个关键词下有多少竞争、都是谁在卖、谁走 FBA 谁走 FBM。**
2. **把竞品的标题、五点、价格、运费、主图副图视频 A+ 图全部扒下来存好。**

这两个程序原来各是一个俄罗斯方块拼起来的脚本，必须在一台装了 Python + playwright + 一堆依赖的机器上跑。
现在合并成**一个 39 MB 的独立 exe**：拷过去双击即可，浏览器渲染通道自己实现，不依赖 playwright。

---

## 两个功能

### ① 批量搜索关键词

输入关键词列表，输出每个词在美国站/加拿大站等 10 个站点的：

- 搜索结果总数（竞争度）
- 首页 48 个商品的 ASIN / 标题 / 价格 / 配送方式
- FBA / FBM / 待核验 的分布和占比

一个 Excel，两个 sheet：**汇总**（按关键词）+ **明细**（按商品）。

### ② 批量抓取 Listing

输入 ASIN 或商品链接，输出 25 列表格：

标题、五点描述、价格、配送方式、运费、库存状态、变体、评分、评论数、卖家、类目、尺寸重量……外加

- `_文案.txt`：标题 + 五点 + 描述，纯文本，直接能拿去改写
- `_媒体素材\`：主图、副图、视频、A+ 图，按类别分好文件夹

---

## 快速开始（普通用户）

1. 打开 [**Releases**](https://github.com/nansionnan-commits/amazon-listing-toolkit/releases)，下载最新版 `AmazonToolkit_v1.0.1.exe`
2. 下载完可以随手改名成 `亚马逊工具箱.exe`，放到任意文件夹，双击
3. 点右上角 **「启动抓取浏览器」**，会弹出一个专用 Edge 窗口（和你日常用的 Edge 互不干扰）
4. 在这个窗口里选一个标签页干活

首次运行的两个小坑：

- 亚马逊可能弹「继续购物 / 验证码」，在那个窗口点一下就行，之后配置会记住
- 想拿美国站价格和运费，配送地址需要是 10001（纽约）——程序会自动设，失败的话手动改一次
- 机器上没有 Edge/Chrome（绿色版系统、被卸载过）？点右上角「指定浏览器」手动选 exe，见下一节
- 指定错了、或者把浏览器删了想恢复自动查找？点右上角 **「重置浏览器」**，一键回到自动查找状态

结果落在 exe 同目录的 `抓取结果\`。

---

## 浏览器找不到怎么办？（绿色版 Windows / 被卸载过 Edge）

程序按三级顺序找浏览器：**用户手动指定 → 注册表 `App Paths`/`StartMenuInternet` → 常见安装路径 → `PATH`**。

如果都找不到，界面右上角状态灯会变成黄色 `● 没找到浏览器，点「指定浏览器」`，这时：

1. 点右上角 **「指定浏览器」**，在弹出的文件框里选中你的浏览器 exe（`msedge.exe` / `chrome.exe` / `brave.exe` 都行）
2. 选完会立刻尝试启动，路径会记到 `%LOCALAPPDATA%\AmazonToolkit\config.json`，**下次不用再选**
3. 选错了、或者想回到自动查找：点旁边的 **「重置浏览器」**，配置清空、状态灯恢复自动检测

命令行/Agent 等价的写法：

```powershell
Start-Process -FilePath $exe -Wait -ArgumentList '--browser-path','D:\Portable\chrome.exe'
```

注意：必须是 **Chromium 内核**的浏览器（支持 `--remote-debugging-port`）。Firefox、IE 不行。
绿色版/便携版只要 exe 路径对就能用，程序会自己建独立的 profile 目录，不碰你日常浏览器的数据。

---

**① 批量搜索关键词**——一行一个关键词，选站点，点开始。右上角是浏览器连接状态灯。

![批量搜索关键词](docs/ui-tab1.png)

**② 批量抓取 Listing**——粘贴 ASIN 或链接，一行一个或逗号隔开；可选默认站点、收货邮编、抓取间隔，两个勾选项控制渲染通道和素材下载。

![批量抓取 Listing](docs/ui-tab2.png)

---

## 素材文件夹长什么样（v1.0.1 起的规则）

勾了「下载主图/副图/视频/A+图」之后，每个 ASIN 一个文件夹，命名固定如下：

```
KOMUEE_KOMUEE 10 Packs 30 oz Glass Meal Prep Containers_B08X4615SC\
├─ 01_主图.jpg            商品主图（第一张，原图，不压缩）
├─ 02_副图1.jpg           副图，按页面顺序编号，与主图重复的自动丢掉（MD5 去重）
├─ 03_副图2.jpg …
├─ 视频01.mp4             主图库里的商品视频（原始 mp4，不是 342x192 的预览片）
├─ 视频链接_HLS.txt       只能在线流播的视频地址（.m3u8），需要的话可用 ffmpeg 另行下载
├─ A+图片\                只收 A+ 图文模块里的图（A+ 专用图床），不会混进副图/推荐位图
│   ├─ A+01.jpg …
└─ 变体主图\              每个变体各自的专属主图，文件名带变体 ASIN
    └─ B09RW2PNL9_White.jpg
```

三条判定规则（v1.0.0 在这里出过错，v1.0.1 已修）：

| 类别 | 只认什么 | 排除什么 |
| --- | --- | --- |
| 主图 / 副图 | 主图库 `#imageBlock` 里的图（副图再走 MD5 去重） | 推荐位、评论图、A+ 图 |
| 视频 | `vse-vms-transcoding-artifact/<id>/default.jobtemplate.mp4`（原始 mp4） | 342x192 预览片、品牌广告位 `al-na-*` 视频、缩略图 JPG |
| A+ 图 | 页面上真正渲染出来的 A+ 模块里的图（A+ 专用图床 `aplus-media-library`） | 全页 `"imageUrl"` 扫描（会把副图、推荐位一起抓进来） |

---

## 命令行 / Agent 调用

exe 是 windowed 程序（没有黑框框），所以**结果靠 JSON 文件回传，不靠 stdout**。

```powershell
$exe = "C:\path\to\亚马逊工具箱.exe"

# 环境自检：确认浏览器通道是否可用
Start-Process -FilePath $exe -Wait -ArgumentList '--selftest'

# 批量搜索
Start-Process -FilePath $exe -Wait -ArgumentList '--cli','search','-k','dog bed,cat tree','--site','com','--json-out','search.json'

# 批量抓 Listing（含素材）
Start-Process -FilePath $exe -Wait -ArgumentList '--cli','listing','B0GVJXC8GW,B0HRK4Y43R','--site','com','--media','--json-out','out.json'

# 从文件读 ASIN（一行一个，支持一行逗号多个）
Start-Process -FilePath $exe -Wait -ArgumentList '--cli','listing','-f','asins.txt','--site','com','--json-out','out.json'
```

参数：

| 参数 | 说明 |
| --- | --- |
| `--cli search\|listing` | 必填，选择模式 |
| `-k` | 关键词，英文逗号分隔 |
| `-f` | 从文件读 ASIN/关键词 |
| `--site` | `com` `ca` `co.uk` `de` `fr` `it` `es` `co.jp` `com.au` `com.mx` |
| `--media` | 下载主图/副图/视频/A+ 图 |
| `--zip` | 收货邮编，默认 `10001` |
| `--no-browser` | 强制走静态 HTTP 通道（快，但拿不到价格运费） |
| `--json-out` | 结构化结果写到哪，相对路径以 exe 所在目录为基准 |
| `--port` | 调试端口，默认 `9222` |
| `--browser-path` | 手动指定浏览器 exe（找不到 Edge/Chrome 时用），会记住到配置文件 |
| `--selftest` | 只做环境体检 |
| `--ui-tab 2` | 启动界面时直接停在第二个标签页（做截图/演示用） |

**判断成败看 `items[].status`，不要看退出码。** 缺货、404 也算"任务跑完了"，退出码不可靠。

返回 JSON 顶层字段：`ok` / `generated_at` / `log`（本次运行日志路径）/ `frozen` / `app_dir` / `output_dir` / `writable` / `browser_found` / `browser_channel_ok` / `items[]`。

Agent 接入的完整提示词模板见 [`给Agent的提示词.md`](给Agent的提示词.md)。

---

## 从源码跑 / 自己打包

```powershell
pip install requests beautifulsoup4 lxml openpyxl Pillow cloudscraper websocket-client pyinstaller

# 直接用 Python 跑（调试方便，有控制台）
python amz_tool.py

# 打成单文件 exe
python -m PyInstaller --noconfirm --onefile --windowed --name AmazonToolkit `
  --icon app.ico --hidden-import lxml.etree --hidden-import websocket `
  --exclude-module playwright amz_tool.py
```

> `--hidden-import websocket` **不能省**。少了它，打包后的 exe 在 `import websocket` 时静默失败、退回静态通道，
> 表现是"价格空的、运费拿不到"，而且不报错。

图标由 `make_icon.py` 生成（`app.ico` 是二进制，不入库）。

---

## 技术选择：为什么不用 playwright

原版两个脚本都用 `playwright.connect_over_cdp()` 连一个调试模式的浏览器。打包时这是个灾难：

- playwright 自带 Node 驱动，onefile 模式下极易崩
- 体积直接顶到 100 MB+
- 出问题时错误信息被埋在 Node 子进程里，完全不知道发生了什么

所以这里自己写了个极简 CDP 客户端（`cdp.py`，约 250 行）：用 `websocket-client` 直连调试端口，
实现 `Page.goto / content / evaluate / eval_on_selector / wait_for_selector / reload / close`，
接口故意对齐 playwright 的常用子集，让 `listing_core.py` 的改造是**最小侵入**的。

`browser.py` 负责找浏览器：注册表 `App Paths` + `StartMenuInternet` → 常见安装路径（含 `%LOCALAPPDATA%` 用户级安装）→ `PATH`。
没有硬编码任何盘符路径。

结果：39 MB、启动 3~5 秒、打包后浏览器通道稳定可用。

---

## 已知限制（如实说明）

1. **FBA/FBM 是推断值，不是官方字段。** 搜索页不显示 Prime 徽标和 Ships from。
   规则：配送文案写了具体运费（`$4.99 delivery`）→ FBM；写免费配送或 Join Prime → FBA；都没写 → 「待核验」。
   实测 `personalized necklace` 能分出 26 FBA / 22 FBM，区分度有效，但**自发货却包邮的卖家会被误判成 FBA**。
   要 100% 准确只能逐个进详情页，速度慢 10 倍以上。
2. **必须串行。** 两个任务同时跑会抢同一个调试端口（9222），必挂。单次建议 ≤ 20 个 ASIN。
3. **首次运行要人工过一次验证码。** 全新浏览器身份，亚马逊会拦一次；程序自动重试，仍拦着会等你 90 秒。
4. **杀软可能误报。** PyInstaller onefile 的通病。介意的话用 `--onedir` 打包，文件夹形式误报少。
5. **亚马逊改版就会失效。** 所有选择器依赖页面结构，改版后需要重新适配——所以才带 `--selftest` 和完整日志。
6. **只支持 Windows 10/11**，且需要 Edge 或 Chrome（实在没有就用「指定浏览器」指一个 Chromium 内核的，或 `--no-browser` 走静态通道）。
7. **部分视频拿不到 mp4。** 亚马逊越来越多的商品视频只提供 HLS 流（`.m3u8`），要落地成 mp4 得靠 ffmpeg。程序会把能直接下的 mp4 下下来，剩下的地址写进 `视频链接_HLS.txt`。
8. **A+ 图数量会很多。** 长图文 A+ 页面单商品可能 40~60 张（含分隔线、小图标），这是页面真实内容，不是重复抓。

---

## 目录结构

```
amz_tool.py       主程序：tkinter GUI + CLI 入口
cdp.py            极简 Chrome DevTools Protocol 客户端（替代 playwright）
browser.py        浏览器发现与启动、Context 适配层
search_core.py    关键词搜索：SITES / EXTRACT_JS / 导出
listing_core.py   Listing 抓取：详情解析 / 媒体下载 / 25 列 Excel
make_icon.py      生成 app.ico
使用说明.md        面向普通用户的手册
给Agent的提示词.md  面向 Agent 的调用模板
```

运行时产物（不入库）：

```
抓取结果\
  Listing抓取_<时间>_<N>个商品.xlsx / .csv / _文案.txt
  <时间>-前台搜索-<关键词>.xlsx
  Listing抓取_..._媒体素材\<ASIN>_<标题>\01_主图 / 02~N_副图 / 视频 / A+图
  运行日志_<时间>.txt
```

---

## 免责声明

仅供个人学习与自建店铺运营数据分析使用。请自行遵守亚马逊的服务条款与当地法律，
控制抓取频率，不要用于批量爬取他人数据或商业转售。使用风险自负。

## License

MIT