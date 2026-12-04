---
name: power-trading-downloader
description: 接管已登录的浏览器，在各省电力交易平台批量下载交易附件文件（如「年度及月度双边协商电力交易」「月度分时段电力交易成交情况」）。当用户要求从电力交易中心网站按文件名关键词搜索并下载申报/成交情况类文件、且强调保留登录态避免重新认证时使用。通过 CDP 调试端口接管现有浏览器（含 UKey 专用浏览器），适配 iframe 内菜单/搜索/弹窗/附件按钮，支持全分页遍历与逐条下载；下载后自动把附件渲染成图片集中到「图片」文件夹（文件名沿用源文件，便于核对）；并能从 PDF 图片版表格中提取数据按月汇总为 Excel。
agent_created: true
---

# 电力交易平台附件批量下载

## 用途

接管用户**已经登录**的电力交易平台浏览器（如山西电力交易中心 `pmos.sx.sgcc.com.cn`），
在指定栏目按标题关键词搜索，逐个打开详情弹窗并下载附件。

核心是**复用现有登录态**——不新开干净浏览器、不重新输入账号密码。

已于 2026-12 在山西平台实测通过：一次下载 10 个 PDF，成功率 100%。

## 关键原则

1. **必须先接管已登录浏览器，绝不重新登录。** 重新认证会触发账号密码/UKey 验证，用户明确禁止。
2. **优先查找 UKey 专用浏览器的 CDP 端口。** 电力交易平台的登录会话常在 UKey 浏览器里，它自带调试端口（实测端口 49886），不是普通的 9222。查找方法见第 1 步。
3. **下载范围全部分页。** 带 `--all-pages`。
4. **保存目录运行时指定。** 每次向用户确认 `--out-dir`，不要预设固定目录。
5. **不要强杀浏览器进程。** 会丢失会话 Cookie；必须先温和关闭。

## 前置条件

```bash
python -m pip install playwright
```

无需 `playwright install`（接管现有浏览器）。

## 完整流程

### 第 0 步：确认参数

向用户确认三项（缺失时询问，不要臆测）：

| 参数 | 说明 | 示例 |
|------|------|------|
| 关键词 | 标题包含字段 | `年度及月度双边协商电力交易` |
| 保存目录 | 本地绝对路径 | `D:/下载/山西双边协商` |
| 省份（可选） | 用于子目录归档 | `山西` |

### 第 1 步：找到已登录浏览器的 CDP 端口

**优先场景：UKey 专用浏览器（实测就是这个）**

电力交易平台常通过 UKey 客户端启动专用浏览器，它自带调试端口和独立 profile，
登录态就在里面，**无需重启、无需重新登录**。查找方法：

```powershell
# 列出 chrome 进程的完整命令行，找 --remote-debugging-port=xxxxx
Get-CimInstance Win32_Process -Filter "name='chrome.exe'" |
  Select-Object ProcessId, CommandLine | Format-List
```

实测样例（据此确定端口与 profile）：
```
... --user-data-dir=C:\Users\...\Roaming\LingFeng\ukey-plain-browser-profiles\PHBSX-...
    --remote-debugging-port=49886
    --proxy-server=127.0.0.1:49887 ...
```

找到端口后用 `browser_cdp.py` 验证并列出标签页：

```bash
python scripts/browser_cdp.py status --port 49886
python scripts/browser_cdp.py tabs --port 49886
```

看到 `pmos.sx.sgcc.com.cn/#/dashboard` 标签页即说明接管到了已登录会话。若页面是 `#/outNet`
（公开门户，显示「登录/注册」）说明未登录，需让用户先在接管的浏览器里登录一次。

**备用场景：普通浏览器没有调试端口**

```bash
# 1a. 温和关闭（保留会话 Cookie），切勿强杀
python scripts/browser_cdp.py close --browser chrome

# 1b. Chrome 136+ 禁止默认 profile 开调试端口，须用独立目录
#     PowerShell: robocopy "$env:LOCALAPPDATA\Google\Chrome\User Data" "D:\WorkBuddyData\chrome-cdp-profile" /E

# 1c. 以调试端口启动（用独立配置目录）
python scripts/browser_cdp.py launch --browser chrome \
  --profile "D:\WorkBuddyData\chrome-cdp-profile" \
  --url "https://pmos.sx.sgcc.com.cn/"

python scripts/browser_cdp.py status
```

**踩坑提醒**：
- 强杀进程（`Stop-Process -Force`）会丢会话 Cookie，导致重新登录。`close` 命令优先 CDP/窗口消息温和关闭。
- Chrome 136+ 默认 profile 无法开调试端口，必须先复制到独立目录。

**已知平台域名**：山西 `pmos.sx.sgcc.com.cn`（不是 sxpec）、河南 `pmos.ha.sgcc.com.cn`、
福建 `pmos.fj.sgcc.com.cn`、全国 `pmos.sgcc.com.cn`。

### 第 2 步：（可选）dry-run 预览

```bash
python scripts/download_trades.py --port 49886 \
  --keyword "年度及月度双边协商电力交易" \
  --out-dir "D:/下载/山西双边协商" \
  --province 山西 \
  --all-pages --dry-run
```

确认命中的标题和附件名正确后再正式下载。

### 第 3 步：执行下载

```bash
python scripts/download_trades.py --port 49886 \
  --keyword "年度及月度双边协商电力交易" \
  --out-dir "D:/下载/山西双边协商" \
  --province 山西 \
  --all-pages
```

脚本内部流程（实测 DOM 结构）：

1. CDP 连接指定端口，接管目标标签页
2. 定位内容 iframe：`pxf-settlement-outnetpub`（菜单/列表/弹窗都在这里）
3. 若已在目标栏目（搜索框可见）则跳过导航；否则依次点 `市场运营` → `交易组织及出清` → `中长期交易申报及成交情况`
4. 在 `input[placeholder="请输入标题"]` 填关键词，点「查 询」按钮（文字含空格）
5. 遍历 `tr` 行，点击标题 `span.hoverStyle` 打开详情弹窗 `.el-dialog`
6. 弹窗内附件是 `button.el-button--text`（不是 `<a>`），文字即文件名（含 .pdf 等扩展名）
7. `expect_download` 捕获并保存到 `--out-dir`，同名自动加序号
8. **下载成功后自动渲染图片**：在下载目录的「图片」子文件夹生成 PNG，文件名沿用源文件名（多页加 `_p1/_p2`），方便逐月核对查找（可用 `--no-render` 关闭）
9. 翻页直到最后一页（`--max-pages` 默认 200）

### 第 4 步：验证与汇报

验证下载文件有效性（PDF 应以 `%PDF` 开头）：

```bash
head -c 8 "文件名.pdf"
```

以结论式汇报：成功 N 个、失败 M 个、保存目录。不罗列中间推导。

## 场景 B：图片版表格 PDF → 按月汇总（如「月度分时段电力交易成交情况」）

有些条目（如「月度分时段电力交易成交情况」）用户看到的是**图片样式的表格**，
希望把每张表的数字抄下来按月汇总。实测这类附件仍是 **文字版 PDF**（含 Font/ToUnicode），
用 `pdfplumber` 直接提取表格比 OCR 更准、更快，不必截图识别。

### 流程

```bash
# 1. 下载全部 PDF（年份/月份齐全，实测平台返回 2022-2026 共 60+ 个月）
python scripts/download_trades.py --port 49886 \
  --keyword "月度分时段电力交易成交情况" \
  --out-dir "D:/下载/山西分时段" \
  --province 山西 --all-pages

# 2. 提取表格并按月汇总（可指定年份）
python scripts/extract_timeslot_tables.py \
  --pdf-dir "D:/下载/山西分时段/山西" \
  --out "D:/下载/山西分时段/月度分时段汇总.xlsx" \
  --csv "D:/下载/山西分时段/月度分时段汇总.csv" \
  --years 2024 2025 2026
```

### 输出表结构

每月一行，字段固定为：
`年月 | 集中竞价电量 | 集中竞价均价 | 滚动撮合电量 | 滚动撮合均价 | 合计电量 | 合计均价 | 最低价 | 最高价 | 来源文件`

单位：电量亿千瓦时、价格元/兆瓦时。

### 实测结果（2026-12）
- 下载 61 个 PDF（2022-2026 每年 12 个月齐全，2026年12月有一个重复副本）
- 提取 2024-2026 共 36 条汇总记录，数据与原 PDF 完全一致
- 脚本自动跳过 `_2` 重复副本；解析失败的月份会列出原因
- 依赖：`pip install pdfplumber openpyxl`

### 注意
- 若某 PDF 确为纯图片（无文字层），`extract_tables()` 返回空，脚本会跳过并列出该文件名；
  这时才需要改为 OCR 方案（对图片调用视觉模型读表）。
- 表格行名含换行（如「2022年10月月度分时段\n电力交易（集中竞价）」），
  脚本用 `re.sub(r"\s+", "", name)` 去掉空白后按「集中竞价/滚动撮合/合计」匹配。

## 场景 C：下载附件渲染成图片文件夹（便于核对查找）

用户要求「每次下载后把照片/图片放到一个文件夹，图片命名按下载文件名来」时使用。
下载脚本**默认已自动渲染**（场景 A 第 8 步），图片落在下载目录下的「图片」子文件夹，
文件名与源文件一致。若需要对**已下载好的历史文件**补渲染，或自定义输出目录/清晰度，用独立脚本：

```bash
# 对整个下载目录补渲染（默认输出到 <下载目录>/图片）
python scripts/render_attachments.py --src-dir "D:/下载/山西" --zoom 2.0

# 自定义图片目录、只渲染第一页
python scripts/render_attachments.py --src-dir "D:/下载/山西" \
  --out-dir "D:/下载/山西/图片核对" --first-page-only

# 下载时禁用自动渲染
python scripts/download_trades.py ... --no-render
```

命名规则：
- 单页 PDF：`源文件名.pdf` → `源文件名.png`
- 多页 PDF：`源文件名.pdf` → `源文件名_p1.png`、`_p2.png` …
- 图片文件（jpg/bmp/webp 等）统一转为 PNG，文件名不变
- 自动跳过下载去重产生的 `_2`、`_3` 副本

清晰度：`--zoom` 默认 2.0（约 3368×2382，表格文字清晰）；需要更高精度用 2.5。
依赖：`pip install pymupdf` 或 `pip install pypdfium2`（二选一，脚本自动检测），`pip install pillow`。

实测（2026-12）：双边协商 10 个 PDF → 40 张图；分时段 60 个 PDF → 60 张图，全部成功。

## 参数速查

- `--port`（默认 9222；UKey 浏览器实测 49886）
- `--keyword`（必填）：标题搜索关键词
- `--out-dir`（必填）：保存目录
- `--province`：省份名，作为子目录
- `--url-hint`（默认 `pmos.sx.sgcc.com.cn`）：目标标签页 URL 关键词
- `--menu-path`：自定义菜单路径，用 `>` 分隔
- `--all-pages` / `--max-pages`（默认 200）
- `--dry-run`：只预览不下载
- `--no-render`：下载后不生成图片（默认自动生成到「图片」子目录）
- `--image-dir`：自定义图片输出目录（默认下载目录下的「图片」）
- `--zoom`：PDF 渲染倍数（默认 2.0）

## 故障排查

| 现象 | 原因 | 处理 |
|------|------|------|
| 查询按钮点击被弹窗拦截（重复出现） | 弹窗 headerbtn 不可见，遮罩点击也不关 | 脚本已改为：点弹窗内部获焦点后按 Escape；若仍失败先手动关弹窗 |
| 提取表格时某月无数据 | PDF 是纯图片无文字层，或版式不同 | 脚本会列出跳过文件；纯图片需用 OCR 方案 |
| 无法连接 CDP | 端口错，或浏览器未带调试端口 | 用第 1 步查 UKey 浏览器真实端口 |
| 端口连上但没有 dashboard 标签 | 会话未登录 | 让用户在接管浏览器里登录一次 |
| 未找到内容 iframe | 页面未加载完或改版 | 等页面加载完；检查 `pxf-settlement-outnetpub` 是否仍在 |
| 未找到菜单项 | 菜单已折叠/重复点击 | 脚本已做幂等（搜索框可见则跳过导航）；必要时刷新页面 |
| 查询按钮点击被弹窗拦截 | 上次详情弹窗未关闭 | 关闭所有 `.el-dialog` 后重试（脚本已自动关闭） |
| 下载失败 | 附件按钮被遮挡/超时 | 确认弹窗正常打开；增大 `expect_download` 超时 |

## 资源

- `scripts/browser_cdp.py`：浏览器发现、CDP 状态/标签页检查、温和关闭、以调试端口启动
- `scripts/download_trades.py`：CDP 接管 → iframe 定位 → 菜单导航 → 搜索 → 分页 → 弹窗 → 附件下载主流程
- `scripts/extract_timeslot_tables.py`：分时段 PDF 表格提取与按月汇总（Excel/CSV）
- `scripts/render_attachments.py`：附件批量渲染为图片（集中文件夹、沿用源文件名），供历史文件补渲染或自定义输出
