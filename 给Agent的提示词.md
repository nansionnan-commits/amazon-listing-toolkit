# 给 Agent 用的提示词模板

把下面整段复制给你的 Agent（WorkBuddy / Claude Code / Cursor / 自己写的脚本 Agent 都可以）。
它讲的是怎么用命令行调这个 exe，不需要看源码、不需要装 Python。

---

## 直接复制这段

```
你要用我电脑上的一个工具跑亚马逊数据，路径是：
<改成你的实际路径>\亚马逊工具箱.exe

它是单文件 exe，没有控制台窗口，所以一律用「命令行 + JSON 输出文件」的方式调用，
不要靠看屏幕或猜退出码判断成功与否。

【任务一：抓 Listing 详情】
  $exe = "<改成你的实际路径>\亚马逊工具箱.exe"
  Start-Process -FilePath $exe -Wait -ArgumentList '--cli','listing','B0GVJXC8GW,B0HRK4Y43R','--site','com','--media','--json-out','out.json'

参数含义：
  --cli listing     固定，表示跑 Listing 抓取
  后面那个参数      ASIN 列表，英文逗号分隔，单次不要超过 20 个
  --site com        站点：com / ca / co.uk / de / fr / it / es / co.jp / com.au / com.mx
  --media           顺便下载主图、副图、视频、A+ 图（慢，但一次拿全）
  --json-out out.json  结构化结果写到 exe 同目录的 out.json（相对路径以 exe 所在目录为基准）
  --zip 10001       可选，改收货邮编，默认 10001（纽约），影响价格和运费

【任务二：批量搜索关键词】
  Start-Process -FilePath $exe -Wait -ArgumentList '--cli','search','-k','dog bed,cat tree','--site','com','--json-out','out.json'
  -k 后面是关键词，英文逗号分隔；结果含每个词的搜索结果总数 + 首页商品 + FBA/FBM 推断。

【任务三：先体检，确认环境没问题】
  Start-Process -FilePath $exe -Wait -ArgumentList '--selftest'
  会打印一段 JSON：browser_channel_ok 为 true 才说明能走浏览器通道（能拿到价格/运费）；
  为 false 说明本机没找到 Edge/Chrome，或被杀软拦了。

【怎么判断成功】
读 json_out 指向的文件，看：
  ok: true/false
  items[i].status: "ok" 才算这个 ASIN 成功，失败会带 error 字段
  退出码不可靠（windowed exe），不要只看退出码。

【产物在哪】
exe 同目录的「抓取结果」文件夹：
  Listing抓取_<时间>_<N>个商品.xlsx   主交付表
  Listing抓取_<时间>_<N>个商品.csv
  Listing抓取_<时间>_<N>个商品_文案.txt  标题/五点/描述纯文本
  运行日志_<时间>.txt                  完整运行日志，出问题先看这个
  加了 --media 时，每个 ASIN 一个媒体文件夹（主图/副图/视频/A+图 分好类）

【硬性注意】
1. 必须串行，一次只跑一个任务。两个任务同时跑会抢同一个调试浏览器端口（9222），必挂。
2. 单个 exe 启动约 3~5 秒，首次运行要在弹出的 Edge 窗口里点一次「继续购物」过亚马逊人机校验，之后 profile 会记住。
3. 抓取期间会自己开一个 Edge 窗口，不要手动关它。
4. 亚马逊改版会导致解析失效，报错就看 运行日志_*.txt 里的 traceback。
```

---

## 一句话版本（懒得写长文时用）

```
用 <你的路径>\亚马逊工具箱.exe 抓亚马逊数据。
用法：Start-Process -FilePath "<exe路径>" -Wait -ArgumentList '--cli','listing','<ASIN逗号分隔>','--site','com','--media','--json-out','out.json'
结果读 out.json（看 items[].status），表格在 exe 同目录「抓取结果」里。单次最多 20 个 ASIN，只能串行跑。
```