# 电力交易平台附件批量下载与汇总

通过 CDP 接管**已登录**的电力交易平台浏览器，按标题关键词批量下载交易附件，
并支持 PDF 表格提取汇总、附件渲染图片供核对。

已在山西电力交易中心（`pmos.sx.sgcc.com.cn`）实测通过。

## 核心原则

1. **复用现有登录态**——绝不重新登录，避免账号密码 / UKey 二次认证。
2. **优先接管 UKey 专用浏览器**——登录会话通常在它里面，自带 CDP 端口（实测 49886）。
3. **文件夹结构**：下载文件按省份归档，图片统一放 `图片/` 子目录，文件名沿用源文件。

## 目录结构

```
power-trading-downloader/
├── SKILL.md                        # 完整流程文档（菜单路径、DOM 结构、故障排查）
├── README.md                       # 本文件
└── scripts/
    ├── browser_cdp.py              # 浏览器发现 / CDP 状态 / 温和关闭 / 调试端口启动
    ├── download_trades.py          # 主流程：接管 → iframe → 菜单 → 搜索 → 分页 → 下载 → 渲染图片
    ├── extract_timeslot_tables.py  # 分时段 PDF 表格提取 → 按月汇总 Excel/CSV
    └── render_attachments.py       # 附件批量渲染为图片（历史文件补渲染用）
```

## 快速开始

### 1. 依赖

```bash
pip install -r requirements.txt
```

### 2. 找到已登录浏览器的 CDP 端口

```powershell
Get-CimInstance Win32_Process -Filter "name='chrome.exe'" |
  Select-Object ProcessId, CommandLine | Format-List
```

找命令行里的 `--remote-debugging-port=xxxxx`（实测 UKey 浏览器为 49886）。

### 3. 下载附件（自动渲染图片）

```bash
python scripts/download_trades.py \
  --port 49886 \
  --keyword "年度及月度双边协商电力交易" \
  --out-dir "D:/下载/山西" \
  --province 山西 \
  --all-pages
```

下载后自动生成 `D:/下载/山西/图片/`，图片名与源文件名一致。

### 4. 分时段表格按月汇总

```bash
python scripts/download_trades.py --port 49886 \
  --keyword "月度分时段电力交易成交情况" \
  --out-dir "D:/下载/山西分时段" --province 山西 --all-pages

python scripts/extract_timeslot_tables.py \
  --pdf-dir "D:/下载/山西分时段/山西" \
  --out "D:/下载/山西分时段/汇总.xlsx" \
  --years 2024 2025 2026
```

详细流程、参数、DOM 结构与故障排查见 [SKILL.md](SKILL.md)。

## 共创指南

- **新增省份支持**：各省份菜单结构类似，若栏目名不同，用 `--menu-path "A > B > C"` 自定义；
  若 DOM 结构差异大，在 `download_trades.py` 中增加对应适配分支并补实测记录。
- **新增附件类型**：在 `render_attachments.py` 的 `IMAGE_EXTS` / `render_one()` 中扩展。
- **提交规范**：改动脚本后请同步更新 `SKILL.md` 对应章节，并在 PR 中说明实测平台与结果。
- 重要：涉及登录态的操作不可想当然，**任何 DOM 改动都需在实际登录页面验证**。
