# Amazon Haul Product Scraper 新手教程

本教程说明如何从零开始使用本项目：用浏览器批量打开 Excel 里的 Amazon 商品链接，并把标题、价格、图片、评价摘要等信息导出为 CSV。

---

## 项目是做什么的

- **输入**：一个 Excel 表格（`.xlsx`），里面包含 Amazon 商品链接（含 `amazon.` 且带 `/dp/` 或 `/gp/product/`）。
- **过程**：用 **Google Chrome** 通过 **Playwright** 访问每个链接，解析页面 HTML。
- **输出**：同目录下的 **`抓取结果.csv`**（UTF-8，带 BOM，方便 Excel 直接打开不乱码）。

可选组件：

- **`StartPanelApp.cmd`**：双击启动图形小面板，一键装依赖并启动抓取脚本。
- **`openurl_scrape_browser.py`**：核心脚本，也可单独在命令行运行。

---

## 环境要求

| 项目 | 说明 |
|------|------|
| 操作系统 | 面板脚本面向 **Windows**；抓取脚本在 macOS/Linux 上也可运行（需自行安装 Chrome 并可能调整路径）。 |
| Python | 已安装 **Python 3**，且 `python` 命令可用。 |
| 浏览器 | **Google Chrome**，默认检查路径：`C:\Program Files\Google\Chrome\Application\chrome.exe`。 |
| 网络 | 能正常访问 Amazon；若站点要求登录或验证码，需在浏览器里人工处理。 |

可选：若目录中有 **`VC_redist.x64.exe`**，面板里「一键初始化」会尝试静默安装（部分环境运行 Playwright 需要）。

---

## 推荐流程：用图形面板（Windows）

### 1. 准备 Excel

1. 在 **`OpenURL` 项目文件夹**（与 `openurl_scrape_browser.py` 同级）放入 Excel。
2. 建议命名为 **`产品链接.xlsx`**（若有多份 xlsx，会优先用这个文件名；否则用目录里找到的第一份）。
3. 在任意单元格里粘贴 **完整商品链接**，例如：  
   `https://www.amazon.com/dp/B0XXXXXXXXX`  
   脚本会扫描整张表，自动收集所有符合条件的链接并去重。

### 2. 第一次：初始化

1. 双击 **`双击启动.cmd`**（或在资源管理器地址栏输入 `cmd` 后执行：`python OpenURLLauncherApp.py`）。
2. 在窗口中点击 **「一键初始化」**，等待日志结束。初始化会：
   - 检查 Chrome、Python；
   - `pip install playwright openpyxl beautifulsoup4`；
   - `playwright install chromium`；
   - 若存在则安装 VC 运行库。
3. 看到 **Initialization complete** 弹窗即表示依赖就绪。

### 3. 开始抓取

1. 点击 **「开始抓取」**。会新开一个 **控制台窗口** 运行 `openurl_scrape_browser.py`。
2. 默认会弹出 **Chrome**。请按控制台提示：
   - 如需则 **登录 Amazon**；
   - 如出现验证码则 **手动完成**；
   - 脚本会自动尝试使用 `openurl_scrape_browser.py` 里 **`TARGET_POSTAL_CODE`**（默认 `33101`）设置配送区域；若要改邮编，请编辑该常量或命令行加 `--postal`。
3. 在控制台 **按回车** 后，脚本会按 Excel 里的链接依次访问并写入 **`抓取结果.csv`**。
4. 抓取结束后，控制台会打印输出文件路径；用 Excel 或 WPS 打开 **`抓取结果.csv`** 即可。

### 4. 面板其他按钮

- **检查 Chrome**：确认默认路径下是否已安装 Chrome。
- 若提示「上次未正常关闭」，可按提示结束旧进程后再开面板。

---

## 进阶：命令行直接运行

在项目目录打开终端（PowerShell 或 CMD），先保证已执行过初始化里的 pip / playwright 安装，然后：

```bash
python openurl_scrape_browser.py
```

常用参数：

| 参数 | 含义 |
|------|------|
| `--input` | 指定输入 xlsx 的完整路径。 |
| `--output` | 指定输出 csv 路径。 |
| `--postal` | 邮编，默认脚本内为 `33101`。 |
| `--headless` | 无界面模式（此时不会有人工登录步骤，适合已能匿名稳定访问的场景）。 |
| `--chrome` | 指定 Chrome 可执行文件路径。 |
| `--wait-ms` | 打开商品页后再等待的毫秒数，默认 `3500`，页面慢时可加大。 |

示例：

```bash
python openurl_scrape_browser.py --input "D:\data\我的链接.xlsx" --output "D:\data\结果.csv" --postal 10001
```

---

## 输出 CSV 里有哪些列

与脚本中 `FIELDS` 一致，主要包括：

- **产品URL**、**产品名**、**变体ASIN**、**Product_details**
- **颜色**、**尺码**、**价格**、**主图**、**其它图片URL**
- **评分**、**评分数量**、**评价_评分摘要**、**评价_内容摘录**
- **配送信息**、**卖家信息**

若某条链接触发 Amazon 反爬提示页或抓取异常，对应行会有说明性文字（例如评价摘录列），便于你重试或人工处理。

---

## 常见问题

**1. 提示找不到 Chrome**  
安装 Chrome，或命令行使用 `--chrome "你的chrome.exe路径"`。面板目前固定检查上述 Windows 默认路径。

**2. 未找到 xlsx**  
把 `.xlsx` 放在脚本同目录，或用 `--input` 指定绝对路径。

**3. 打开的是验证页/空白**  
先在有界面模式下登录并完成验证，再按回车继续；或减少频率、换网络/IP，遵守站点条款。

**4. 价格/配送和网页不一致**  
尝试设置正确的 **`--postal`**，并在浏览器里确认收货地址与站点（如 amazon.com）一致。

**5. 依赖安装失败**  
检查网络与 pip 源；可手动执行：  
`python -m pip install playwright openpyxl beautifulsoup4`  
`python -m playwright install chromium`

---

## 合规与使用建议

- Amazon 对自动化访问有规则与限制，**仅将本工具用于你有权访问的数据**，避免高频抓取影响服务或违反法律/用户协议。
- 页面结构会随时间变化，若大量字段为空，可能需要更新脚本里的选择器逻辑。

---

## 文件一览（核心）

| 文件 | 作用 |
|------|------|
| `StartPanelApp.cmd` | 启动图形面板 |
| `OpenURLLauncherApp.py` | 初始化依赖、启动抓取 |
| `openurl_scrape_browser.py` | 读取 xlsx、控制浏览器、写出 csv |

按顺序完成：**安装 Python + Chrome → 一键初始化 → 准备 Excel → 开始抓取 → 查看 `抓取结果.csv`**，即可完成第一次使用。
