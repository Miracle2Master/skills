---
name: web-page-reader
description: |
  联网搜索与网页正文提取的唯一入口。凡是"搜索"或"读取网页"的需求，一律直接使用本技能，
  不要先用内置 WebSearch / WebFetch 试探，也不要自己临时拼 curl 或写解析脚本。
  触发词：搜索、搜一下、帮我搜、搜索一下、查一下、查一查、查资料、查信息、帮我找、找找看、
  网上有没有、网上查、最新消息、了解一下、看看是什么情况、是什么、怎么样、难度如何、待遇如何、
  新闻、资讯、资料、查证、核实、网上说什么；以及访问网站、打开网页、打开链接、读取这个网页、
  读取在线文档、抓取页面、爬取内容、提取网页正文、总结这篇文章、看看这个页面。
  两个脚本：search_web.py（搜索，必应/搜狗/百度 curl 直连）、fetch_web.py（单页正文提取）。
  内置 WebSearch 对中文查询经常返回空、WebFetch 常报域名不安全，本技能就是替代方案。
license: MIT
metadata:
  author: user
  version: "2.1.0"
---

# Web Reader / Searcher — 联网检索与正文提取

## 使用规则（最重要，先看这条）

**搜索和读取网页，直接走本技能，不要先用内置工具试。**

| 需求 | 直接执行 |
|------|----------|
| 任何搜索类需求 | `search_web.py`，不要先调内置 `WebSearch` |
| 任何读取网页需求 | `fetch_web.py`，不要先调内置 `WebFetch` |

只有在用户明确要求"用内置搜索"、或本技能脚本本身报错时，才考虑其他手段。
历史上多次因为先用内置工具、失败后才想起本技能，白白浪费多轮。

## 为什么本技能优先

内置工具有两个已知缺陷：

| 内置工具 | 缺陷 | 实测表现 |
|----------|------|----------|
| `WebSearch` | 中文查询经常返回完全空的结果 | 搜「中储粮 2026 招聘 笔试 难度」，连续 4 次返回空 |
| `WebFetch` | 域名安全校验拦截国内站点 | 抓 `www.sinograin.com.cn` 报 `Unable to verify if domain ... is safe to fetch` |


## 一、搜索：search_web.py

```bash
"C:/Users/lenovo/.workbuddy/binaries/python/versions/3.13.12/python.exe" -I \
  "<SKILL_DIR>/scripts/search_web.py" "<查询词>" --engine all --top 10
```

输出：`SEARCH_OK query_len=10 results=15 engines=bing:8,sogou:0,baidu:7 out=<路径>`
然后**用 Read 工具读 `out=` 指向的 `results.txt`**。

| 参数 | 说明 |
|------|------|
| `<query>` | 查询词，中文直接传，脚本会做 URL 编码 |
| `--engine` | `bing`（默认，最稳）/ `sogou` / `baidu` / `all`（三引擎合并去重） |
| `--top <n>` | 每个引擎取前 N 条，默认 10 |
| `--out <dir>` | 输出目录，默认 `%TEMP%/web_search_<时间戳>` |
| `--timeout <sec>` | 单次请求超时，默认 25 |
| `--site <domain>` | 限定站点，如 `zhihu.com`、`gov.cn` |
| `--exclude "a,b"` | 手动排除词，逗号分隔 |
| `--auto-exclude` | 默认开启，自动套用内置排除词 |

**内置排除词（解决中文检索的词义污染）**：搜「中储粮」时，搜索引擎会把「中储股份」「中储智运」「中储发展」「中储物流」等**完全不同的公司**混进来。脚本默认自动加 `-中储股份 -中储智运 ...`，并在本地再过滤一遍标题/摘要/URL 命中排除词的条目。实测：不过滤时前 6 条有 5 条是错的公司，过滤后 8 条全部命中。需要扩充时改脚本里的 `DEFAULT_EXCLUDE` 字典。

**反爬识别**：百度/搜狗经常返回 HTTP 200 但内容是验证码页。脚本会识别（检测「百度安全验证」等特征），在 `engines=` 摘要里标 `captcha`，并在 `results.txt` 顶部写一句提醒，**不会把"被拦截"误报成"没有结果"**。

结果文件按条列出标题、链接、来源引擎、摘要。**摘要只是片段，需要正文时必须再用 fetch_web.py 抓那个链接。**

## 二、抓取正文：fetch_web.py

```bash
"C:/Users/lenovo/.workbuddy/binaries/python/versions/3.13.12/python.exe" -I \
  "<SKILL_DIR>/scripts/fetch_web.py" "<URL>"
```

输出：`FETCH_OK status=200 bytes=81767 enc=utf-8 chars=7333 truncated=no text=<路径>`
然后**用 Read 工具读 `text=` 指向的 `text.txt`**。

| 参数 | 说明 |
|------|------|
| `<url>` | 必填，**加引号**，避免 `?`/`&` 被 shell 解析 |
| `--out <dir>` | 输出目录，默认 `%TEMP%/web_fetch_<时间戳>` |
| `--max-chars <n>` | 正文截断长度，默认 200000 |
| `--timeout <sec>` | 请求超时，默认 30 |

同目录还会存 `page.html`（原始 HTML），只在需要核对结构时才看。

## 三、标准工作流

**「帮我搜一下 X 的情况」** → 两步：

1. `search_web.py "X" --engine all` → 读 `results.txt` 拿到候选链接
2. 挑 1-3 个最相关的，逐个 `fetch_web.py "<url>"` → 读 `text.txt` 拿正文
3. 基于正文回答，并在末尾列出用到的链接

**只问「有哪些说法/有没有这回事」** → 第 1 步的摘要就够，不必抓正文。

**用户直接给了 URL** → 跳过搜索，直接 `fetch_web.py`。

## 尺寸与性能

- 典型页面 5-50 KB 正文，抓 3 个页面完全在上下文承受范围内
- 超大页面（>200000 字符）会被截断，产物里会标 `truncated=yes`；此时用 `--max-chars` 调大，或只读文件的前半部分
- 搜索结果 `results.txt` 通常 5-15 KB，很小

## 关键约束（都是踩过的坑）

1. **Windows 控制台是 GBK**：脚本只写 UTF-8 文件，**绝不 print 中文正文**；读取一律用 Read 工具，不要用 `cat`/`Get-Content` 管道打印。
2. **`python` 是微软商店占位符**：直接执行会 exit 49，必须用上面的绝对路径。
3. **全程绝对路径**：不要 `cd` 到临时目录再执行，Git Bash 里工作目录会被重置。
4. **脚本与下载物分离**：下载结果进独立临时目录，脚本留在 skill 的 `scripts/` 下，以参数传路径。
5. **不要伪造内容**：403/401/需登录时如实报告，不得编造页面内容。
6. **搜狗解析依赖页面结构**：当前 `sogou:0` 是正常现象（结构变了或反爬），bing + baidu 通常够用，不必纠结。

## 站点类型适配（fetch_web.py）

| 站点类型 | 表现 | 应对 |
|----------|------|------|
| 静态站（VuePress / Hexo / Hugo / 博客园等） | 正文完整 | 直接可用 |
| 微信公众号 / 简书等内容站 | 多半可用 | 检查 `chars` 是否正常 |
| SPA / JS 渲染（React、Vue 客户端渲染） | 正文可能为空或只有骨架 | `chars` < 500 时说明需要浏览器渲染，如实告知 |
| 需登录 / 付费墙 | 401 / 403 或登录页 | 如实告知无法绕过 |
| Cloudflare 等反爬 | 403 或挑战页 | 如实报告状态码 |

正文容器识别顺序：`theme-hope-content`、`vp-doc`、`markdown-body`、`entry-content`、
`post-content`、`article-content`、`rich_media_content`、`article`、`main` 等，
取可见文本最多的那个区块，导航/侧栏自然被排除。

## 失败处理

| 情况 | 应对 |
|------|------|
| `SEARCH_OK ... results=0` | 换 `--engine baidu` 或换查询词；仍为 0 就如实告知搜不到 |
| `FETCH_FAIL` | 报告状态码与 err，不重复重试同一地址 |
| 403 / 401 / 429 | 说明原因，询问是否有其他来源 |
| `chars` < 500 | 提示需 JS 渲染，询问是否换方式 |
| 编码乱码 | 脚本按 meta charset → utf-8 → gb18030 依次尝试 |

## 典型用法

用户：「帮我搜一下中储粮的招聘难度」

1. `search_web.py "中储粮 笔试 考什么 难度" --engine all --top 10`
2. Read `results.txt`，挑出知乎、搜狐等 2-3 个链接
3. 对其中 1-2 个跑 `fetch_web.py "<url>"`
4. Read `text.txt`，综合成回答，末尾附链接

