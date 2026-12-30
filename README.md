# 底稿资料整理工具

**Working Paper Organization Tool**

面向审计底稿的资料批量整理工具：Excel 自动排版，图片与 PDF 转换为 A4，Word 原样复制，并保持原文件夹层级和自然顺序。

## 功能概览

- **Excel 自动排版**：读取 `.xls` / `.xlsx`，输出 `原名称-已排版.xlsx`。包含去底色、统一字体与边框、金额/百分比格式、A4 打印布局、表头重复、行高与文字遮挡处理等规则。
- **图片转 PDF**：支持 `.jpg` / `.jpeg` / `.png` / `.bmp` / `.tif` / `.tiff` / `.webp` / `.gif`，逐张放入 A4 竖向页面，输出 `原名称-已排版.pdf`。
- **PDF 转 A4**：将源 PDF 的每一页放入 A4 竖向页面，输出 `原名称-已排版.pdf`。
- **Word 不转换**：`.doc` / `.docx` / `.docm` / `.dot` / `.dotx` / `.rtf` / `.odt` 原样复制，保持原文件名。
- **保留目录结构**：文件夹输入时按原目录层级镜像输出；文件和文件夹使用自然排序。
- **默认输出位置**：未指定输出目录时，自动生成 `{输入目录}-已排版/`，不修改原文件。
- **横向内容处理**：横向图片和 PDF 页面默认顺时针旋转 90° 后放入 A4 竖向页面，可用 `--no-rotate` 关闭。
- **图形界面**：提供 Windows 单文件版，包含圆角卡片界面、实时日志、进度条和独立说明弹窗。
- **检查更新**：Windows 图形界面可从 GitHub Releases 检查新版本，启动后自动静默检查（24 小时一次），也可在侧栏手动检查。
- **安全处理**：不覆盖原文件；重名时自动追加 `_2`、`_3`；跳过隐藏文件、`~$` 临时文件和已有的 `-已排版` 输出文件。

## 下载与使用

### Windows 图形界面（免安装）

从 [Releases](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/latest) 下载 `Working-Paper-Organization-Tool-v*.exe`，双击运行即可，不需要安装 Python 或其它依赖。
各版本的变更、验证和发布信息见 [CHANGELOG.md](CHANGELOG.md)。

界面操作：

1. 点击“选择文件”或“选择文件夹”，指定要整理的资料。
2. 输出目录可留空，默认输出到输入目录同级的 `-已排版` 目录。
3. 按需勾选“横向图片 / PDF 顺时针旋转 90°”或“仅预览（不写入文件）”。
4. 点击“开始整理”，日志会实时显示处理进度。
5. 完成后可点击“打开输出目录”。

侧栏的“转换规则”和“关于工具”会打开独立弹窗，不会切换当前工作台。

侧栏的“检查更新”会查询 GitHub 上的最新正式版本：有新版本时显示版本号和更新说明。更新包与 `SHA256SUMS.txt` 的 GitHub 下载地址会自动加上 `https://gh-proxy.org/` 加速前缀（“前往下载”打开的链接同样加速），以改善国内网络直连下载；版本检查接口和 Release 页面地址保持不变。Windows 打包版可直接“下载并安装”：更新包下载到 `%TEMP%\WorkingPaperTool\updates\`，显示进度并支持取消；下载后校验文件大小，若发布页提供 `SHA256SUMS.txt` 或资产 digest 则同时校验 SHA256；校验通过后由临时脚本等待当前程序退出、重试替换 exe 并重新启动。安装前会再次确认，不会静默自动安装。若程序目录不可写（例如安装在 `Program Files` 下），可选择另存更新文件到其他位置，程序不会强行提权。源码运行或非 Windows 环境只提供“前往下载”打开浏览器；自动检查发现新版本时还可以选择跳过该版本。没有新版本或检查失败时会给出提示。启动后约 2 秒会静默检查一次，失败不打扰，24 小时内不重复检查。检查状态保存在 `%APPDATA%\WorkingPaperTool\update_state.json`，不会上传任何本地信息。

图形界面源码位于 [gui_app.py](gui_app.py)。无界面自检命令：

```bash
底稿资料整理.exe --selftest <输入> <输出目录> <日志文件>
```

### 命令行（单文件版）

```bash
python3 底稿资料整理.py <目标文件或文件夹> [-o 输出目录] [选项]
```

支持一次传入多个目标：

```bash
python3 底稿资料整理.py "资料A" "资料B" -o "输出目录"
```

常用选项：

| 选项 | 说明 |
|---|---|
| `-o, --output DIR` | 指定输出根目录；未指定时默认使用 `{输入目录}-已排版` |
| `--no-rotate` | 不把横向图片 / PDF 顺时针旋转 90° |
| `--max-image-px N` | 图片最长边像素上限，默认 `3000` |
| `--margin MM` | PDF 页边距，单位毫米，默认 `12` |
| `--dry-run` | 只列出处理计划，不写入文件 |
| `-q, --quiet` | 只输出错误与最终汇总 |
| `--version` | 显示版本号 |

示例：

```bash
# 处理整个文件夹
python3 底稿资料整理.py "审计资料" -o "审计资料-已排版"

# 只预览处理计划
python3 底稿资料整理.py "审计资料" --dry-run

# 保留横向页面方向
python3 底稿资料整理.py "审计资料" --no-rotate

# 指定 PDF 页边距和图片尺寸上限
python3 底稿资料整理.py "审计资料" --margin 15 --max-image-px 2500
```

## 处理规则

| 输入类型 | 支持扩展名 | 输出 | 说明 |
|---|---|---|---|
| Excel | `.xls`、`.xlsx` | `原名称-已排版.xlsx` | 自动排版；`.xls` 输入也会输出 `.xlsx` |
| 图片 | `.jpg`、`.jpeg`、`.png`、`.bmp`、`.tif`、`.tiff`、`.webp`、`.gif` | `原名称-已排版.pdf` | 一张图片输出一页 A4 竖向 PDF |
| PDF | `.pdf` | `原名称-已排版.pdf` | 源 PDF 每页放入一页 A4 竖向页面 |
| Word | `.doc`、`.docx`、`.docm`、`.dot`、`.dotx`、`.rtf`、`.odt` | 保持原文件名 | 不转换，原样复制 |
| 其他 | — | — | 跳过并在汇总中报告 |

补充规则：

- 输出文件保持源文件的相对目录结构，文件和目录按自然顺序处理（例如 `2` 排在 `10` 前面）。
- 输出目录不能与输入目录相同。
- 目标位置已有同名文件时，自动追加 `_2`、`_3` 等序号，不静默覆盖。
- 隐藏文件、`~$` 开头的临时文件、名称以 `-已排版` 结尾的旧输出文件会被跳过。
- 扩展名为 `.xls`、实际内容为 xlsx（ZIP 容器）的文件会自动按 xlsx 处理。
- Windows 上替换文件或清理临时文件遇到杀毒/索引短暂占用时会自动重试。
- Excel 排版细节和规则说明见 [src/excel_formatter/README.md](src/excel_formatter/README.md)。

## 安装与依赖

### 运行源码

建议使用 Python 3.10 或更高版本：

```bash
python3 -m pip install lxml pymupdf pillow xlrd xlwt
```

依赖用途：

- `lxml`：读写 Excel OOXML 结构
- `PyMuPDF`：PDF 页面生成与读取
- `Pillow`：图片方向、格式转换和缩放
- `xlrd` / `xlwt`：旧版 `.xls` 读取与转换

也可以把依赖安装到项目根目录的 `.pylibs/`，程序会自动识别：

```bash
python3 -m pip install --target .pylibs lxml pymupdf pillow xlrd xlwt
```

`.pylibs/` 属于本地依赖目录，不纳入 Git 仓库。

## 开发

### 从源码运行

```bash
# 使用开发入口，自动加入 src 和可选的 .pylibs
python3 开发入口.py <目标文件或文件夹> [选项]

# 或者直接以模块方式运行
PYTHONPATH=src python3 -m organizer <目标文件或文件夹> [选项]
```

### 项目结构

```text
.
├── 底稿资料整理.py          # 单文件构建产物，可直接运行
├── 开发入口.py              # 源码开发入口
├── gui_app.py               # Windows 图形界面入口
├── icon/                    # 程序图标
├── src/
│   ├── excel_formatter/     # Excel 排版引擎
│   └── organizer/           # 扫描、命名、转换器、调度、CLI
│       └── converters/      # Excel / 图片 / PDF 转换器
├── tools/
│   ├── build_single_file.py # 拼装根目录单文件
│   ├── merge_excel.py       # 压平 Excel 引擎
│   ├── merge_organizer.py   # 压平整理器
│   └── header_section.py    # 单文件头部
├── tests/
│   ├── excel/               # Excel 引擎测试
│   ├── organizer/           # 整理器测试
│   └── test_build.py        # 构建链冒烟测试
├── 界面预览.png
├── 弹窗预览.png
├── CHANGELOG.md             # 版本变更与发布记录
├── README.md
└── .gitignore
```

`dist/`、`build/`、`.pylibs/` 和 `*.spec` 为本地构建或依赖产物，已通过 `.gitignore` 排除。

应用版本号统一维护在 [src/organizer/version.py](src/organizer/version.py) 的 `APP_VERSION`，图形界面、命令行 `--version` 和发布流程都从这里读取；升级版本时只需修改这一处。

### 构建单文件版

```bash
python3 tools/build_single_file.py
```

命令会从 `src/` 重新生成根目录的 `底稿资料整理.py`。

### 重新打包 Windows 图形界面

在 Windows 上安装 PyInstaller 和运行依赖后，在项目根目录执行：

```bash
python -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "底稿资料整理" ^
  --icon "icon/icon.ico" ^
  --add-data "icon/icon.png;." ^
  --paths src ^
  --hidden-import xlrd ^
  --hidden-import xlrd.compdoc ^
  --hidden-import xlrd.biffh ^
  --hidden-import xlrd.formula ^
  --hidden-import xlwt ^
  --hidden-import fitz ^
  --hidden-import lxml.etree ^
  gui_app.py
```

构建产物位于 `dist/底稿资料整理.exe`。Git 仓库不提交该文件，发布时作为 Release 附件上传。

发布新版本时请保持以下约定，检查更新功能依赖它们：

- 先更新 `src/organizer/version.py` 中的 `APP_VERSION`；
- 创建形如 `vX.Y.Z` 的 Git tag 和 Release（不要勾选 prerelease 或 draft）；
- 将附件命名为 `Working-Paper-Organization-Tool-vX.Y.Z.exe`；
- 可选：附加 `SHA256SUMS.txt`（每行 `<sha256>  <附件文件名>`），客户端会优先用它校验下载文件；也可在资产中提供 `sha256:<hex>` 的 digest；
- 在 Release 正文中填写更新说明，客户端会直接展示。
- 同步在 `CHANGELOG.md` 顶部新增版本记录，填写变更、验证和发布信息。

## 测试

```bash
PYTHONPATH=src python3 -m unittest discover -s tests -t . -p 'test_*.py'
```

当前测试覆盖 Excel 排版规则、整理器扫描与命名、CLI、图片/PDF 转换、更新检查/下载/校验/自替换脚本和构建链。Excel 端到端测试依赖本地 `测试文件/` 样例目录（样例不随仓库分发）；缺少样例时相关用例会自动跳过，其余单元测试仍会执行。

## 参考与说明

- Excel 排版逻辑参考 [Excel-Report-Formatting-Tool](https://github.com/Maritnbk/Excel-Report-Formatting-Tool)。
- 图片/PDF 转换与整理流程参考 [Audit-Working-Paper-Organization-Tool](https://github.com/Maritnbk/Audit-Working-Paper-Organization-Tool)。
- 本工具不修改源文件；PDF/图片转换不包含 OCR，Word 文件只做原样复制。
