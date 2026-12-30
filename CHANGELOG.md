# 更新日志（CHANGELOG）

> 项目：`Maritnbk/Working-Paper-Organization-Tool`
> 说明：按版本倒序记录已发布版本的改进、验证结果和发布信息，方便后续项目维护与改进。
> 来源：各版本发布记录、提交说明和测试结果；v1.1.0 之前的版本未纳入本文件。

## 版本概览

| 版本 | 日期 | 主题 |
|---|---|---|
| v1.4.1 | 2026-12-30 | 应用内更新多线程 Range 下载、分片超时续传与随机退避 |
| v1.4.0 | 2026-12-30 | Windows 打包体积与启动优化、版本号 1.4.0 |
| v1.3.0 | 2026-12-30 | 底稿目录序号/索引号格式修复、隐藏工作表保持隐藏 |
| v1.2.2 | 2026-12-30 | GitHub 下载链接增加 `gh-proxy.org` 加速 |
| v1.2.1 | 2026-12-29 | 修复应用内更新后 PyInstaller 环境变量继承导致的重启失败 |
| v1.2.0 | 2026-12-29 | 应用内下载、校验与自替换 |
| v1.1.0 | 2026-12-29 | 检查更新、版本提示与下载入口 |

---

## [v1.4.1] - 2026-12-30

本版本改进应用内更新下载：多线程 Range 分片、分片超时自动续传与随机退避；版本号由 `1.4.0` 升为 `1.4.1`。

### 变更

- 更新包下载改为多线程 Range 分片并行下载，默认及上限 32 线程（更新弹窗可选 1–32）；按文件大小切分分片，逐片校验 `206` 与 `Content-Range`，服务器不支持 Range 或返回不匹配时自动回退单线程整文件下载。
- 下载进度改为线程安全汇总并限制回调频率，新增平均下载速度显示；保留取消、文件大小校验和 SHA256 校验。
- 单个分片连接超时、中断或遇到可重试 HTTP 状态（408 / 425 / 429 / 500 / 502 / 503 / 504）时，从该分片已下载位置续传重试；连续失败最多重试 4 次，期间有进展会重置计数；重试间隔从 0.5s 起指数退避、上限 5s，并叠加 50%–100% 随机抖动，避免多个分片同时重试；全部尝试失败才终止并释放资源。
- 取消与整体失败的中止检查细化到 0.1s 等待步进，取消仍可及时响应。
- README 更新下载行为说明；单文件脚本 `底稿资料整理.py` 从 `src/` 重新生成并更新版本号。
- 应用版本号更新为 1.4.1。

### 验证

- 更新模块下载相关测试 23 项全部通过，覆盖分片切分、线程数上限、Range 回退、大小/SHA 校验、取消、超时续传和随机退避；Linux 下完整 updater 套件另有 1 项因缺少 lxml 失败，Windows 下通过。
- Windows 全量测试：126 个，13 跳过，1 个既有平台断言失败（`test_image_landscape_rotated_to_a4_portrait` 的文件权限断言，Windows 返回 0o666 而非 0o644，与 v1.4.0 基线一致）。
- 32 线程应用层实测完整下载 v1.4.0 更新包（36 次请求，含 4 次超时续传/重试），最终大小与 SHA256 均校验通过；32 并发裸请求未触发 429/403。
- 打包版 `--selftest`：xlsx / xls / png / webp / pdf / docx 六个合成样本全部成功，0 失败；`1.4.1` 版本标记已写入 exe。

### 发布信息

- Git：分支 `main`，tag `v1.4.1`。
- 附件：`Working-Paper-Organization-Tool-v1.4.1.exe`，37,632,255 bytes，SHA256 `eb20b149ce1256dc7ec93531861f7be5e1f75e266c2ac409054268cfa7d521ea`；另附 `SHA256SUMS.txt`。
- [Release v1.4.1](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.4.1)

## [v1.4.0] - 2026-12-30

本版本包含 Windows 打包体积优化、启动期懒加载、品牌图标优化和版本号提升；版本号由 `1.3.0` 升为 `1.4.0`。

### 变更

- 新增 `tools/build_windows.py`，固化 PyInstaller 参数、hidden-import 和 excludes，排除 pandas / numpy、Pillow AVIF / FreeType 扩展、lxml 未用子模块等。
- 新增 `requirements-build.txt`，锁定 pymupdf 1.28.2、pillow 12.3.0、lxml 6.1.1、xlrd 1.2.0、xlwt 1.3.0、pyinstaller 6.22.3、hooks-contrib 2026.10、openpyxl 3.1.5。
- `icon/icon.png` 从 1330×1182（1,151,580 bytes）等比压缩为 256×228（39,133 bytes）；新增 `icon/brand.png`（40×37，2,121 bytes）。
- `organizer.cli` 改为在 `_run_cli()` / `_selftest()` 内首次使用时导入，窗口显示前不再加载 `pipeline → excel_formatter → lxml/xlrd/xlwt`。
- `organizer.updater` 改为通过 `_updater()` 懒加载，首次检查/下载更新时才导入 `ssl`；`RELEASES_PAGE_URL` 通过 `_releases_page_url()` 懒取。
- 圆角控件保留阶段 1 的 Pillow 抗锯齿实现；曾尝试启动期改用 Canvas `_round_rect` 回退，但因实际观感不可接受已回退。侧栏品牌图标改用预渲染 `brand.png` + `tk.PhotoImage`。
- `gui_app.py` 增加 `WPO_STARTUP_TRACE` 启动计时和 `heavy_modules_before_idle` / `lazy_modules_before_idle` 诊断行（默认关闭）。
- README 更新依赖安装与 Windows 打包说明；单文件脚本 `底稿资料整理.py` 从 `src/` 重新生成并更新版本号。
- 应用版本号更新为 1.4.0。

### 验证

- 单文件 exe：70,968,739 → 37,623,289 bytes（−47.0%）。
- 热启动（桌面同目录，5 次）：中位数 3,192.7 ms；阶段 1 同期 3,227.7 ms（−1.1%，噪声内）。内部 `first_idle` 中位数 359.0 ms（阶段 1 同期 533.2 ms，−32.7%）。
- Windows 全量测试：118 个，13 跳过，1 个既有平台断言失败（与基线一致）。
- 打包版 `--selftest`：xlsx / xls / png / webp / pdf / docx 六个合成样本全部成功，0 失败；输出隐藏表保留、PDF 为 A4。

### 发布信息

- Git：分支 `main`，tag `v1.4.0`。
- 附件：`Working-Paper-Organization-Tool-v1.4.0.exe`，37,623,289 bytes，SHA256 `4dea79086a89fda553d1e1ea171454a0448efe341b7ae5530f5c6aa9ac8e555b`；另附 `SHA256SUMS.txt`。
- [Release v1.4.0](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.4.0)

## [v1.3.0] - 2026-12-30

本版本包含底稿目录格式修复和隐藏工作表修复，版本号由 `1.2.2` 升为 `1.3.0`。

### 修复

- **底稿目录序号、索引号被误格式化为金额**
  - 表头识别不再让隐藏标记行（如 `calction`）抢占可见表头；优先使用可见行，只有不存在可见候选时才回退到包含隐藏行的范围。
  - 数字格式识别补充非金额关键词：`索引号`、`索引`、`页码`、`页次`。
  - 输出中 `序号` 保留原格式（如 `0_ `），`索引号` 保持 `General`，不再显示为 `1.00`、`1,000.00`。
- **原始文件中的隐藏工作表在输出中保持隐藏**
  - 修复输出工作簿的活动标签可能指向隐藏工作表的问题；始终确保 `activeTab` 落在可见工作表上。
  - 原始文件的 `hidden` / `veryHidden` 状态在 `xls` 转 `xlsx` 及排版输出过程中保留，不因排版而显示。
  - 测试文件输出中 `dxnsjtempsheet`、`永久性档案清单` 保持隐藏，`审计底稿目录` 为可见且活动表。

### 验证与发布

- 全量测试：`Ran 118 tests`，`OK (skipped=13)`。
- 使用指定 `.xls` 重新生成输出并核验：
  - `审计底稿目录`：`C7=0`、`C8=1`、`C9=2`、`C94=87`，格式均为 `0_ `；`F8=1000`、`F94=6900`，格式均为 `General`。
  - 隐藏表 `永久性档案清单`：`C7=0`，格式 `0_ `。
- 已重新生成单文件 `底稿资料整理.py`。
- 使用 Windows Python 3.14.5、PyInstaller 6.22.3 构建单文件 exe；打包版 `--selftest` 通过，并已用真实 `.xls` 验证格式与隐藏工作表状态。
- Git：提交 `c8d2e2d`，分支 `main`，tag `v1.3.0`。
- 附件：`Working-Paper-Organization-Tool-v1.3.0.exe`，70,968,739 bytes，SHA256 `65ea5047fa5884f0073c32fbf10c2d5ea476ea61b419c8057fa091abc0cf9117`；另附 `SHA256SUMS.txt`。
- [Release v1.3.0](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.3.0)

### 相关文件

- `src/excel_formatter/analysis.py`
- `src/excel_formatter/formatter.py`
- `src/excel_formatter/rules.py`
- `tests/excel/test_formatter.py`

---

## [v1.2.2] - 2026-12-30

### 新增

- 更新包下载增加 GitHub 加速前缀 `https://gh-proxy.org/`，缓解国内网络直连 GitHub 下载不稳定、易中断的问题。
  - 仅处理 GitHub 下载域名；`api.github.com` 版本检查接口和 Release 页面地址保持直连。
  - `exe` 更新包与 `SHA256SUMS.txt` 下载自动使用加速地址；已带前缀的地址不重复拼接。
  - 浏览器“前往下载”同样使用加速后的下载地址。

### 验证与发布

- 更新单元测试新增 6 个用例，覆盖地址加前缀、非 GitHub 地址不变、幂等、`build_result` 输出以及 exe/校验文件请求地址。
- 全量测试：`Ran 114 tests`，`OK (skipped=13)`。
- 加速下载链接实测返回 `HTTP/2 200`，`content-length` 与 Release 附件大小一致。
- 使用 Windows Python 3.14.5、PyInstaller 6.22.3 构建单文件 exe，`--selftest` 通过；已发布正式 Release。
- Git：提交 `a14cdf1`，分支 `main`，tag `v1.2.2`。
- 附件：`Working-Paper-Organization-Tool-v1.2.2.exe`，70,968,311 bytes，SHA256 `c646e621faceff14294afdff6032829303d66b931a3d646de5b49fcfec295bb9`；另附 `SHA256SUMS.txt`。
- [Release v1.2.2](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.2.2)

---

## [v1.2.1] - 2026-12-29

### 修复

- **修复应用内更新后重启报 Python DLL 加载失败**
  - 根因：PyInstaller onefile 父进程向子进程传递 `_PYI_APPLICATION_HOME_DIR`、`_PYI_PARENT_PROCESS_LEVEL` 等环境变量；旧程序启动更新脚本后，新 exe 继承这些变量并复用旧进程的 `_MEI` 临时目录，旧进程退出清理目录后新进程找不到 Python DLL。
  - 修复：启动更新脚本前从子进程环境副本中移除 `_MEIPASS`、`_MEIPASS2`、`_PYI_APPLICATION_HOME_DIR`、`_PYI_ARCHIVE_FILE`、`_PYI_PARENT_PROCESS_LEVEL`、`_PYI_SPLASH_IPC`，并增加单元测试。
- 同步发布修复版；修复提交为 `6b24f8a`，正式发布提交为 `7f84768`，tag `v1.2.1`。
- 修复后重新构建 `1.1.9` 测试版（SHA256 `65ea5d2ab886dad503ff392473c5ee6959fe0a9932bae2b18ba64ca32684249e`）用于再次验证。
- 附件：`Working-Paper-Organization-Tool-v1.2.1.exe`，70,967,805 bytes，SHA256 `0d7ef3fa98f9bb74a6cb6805e0708fda10dd0c4ef2b0e2f1aa437077c2e66efc`；另附 `SHA256SUMS.txt`。
- [Release v1.2.1](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.2.1)

### 注意

- `v1.2.0` 发布包中的更新器仍包含该问题，因此从 `v1.2.0` 通过应用内更新到 `v1.2.1` 仍可能触发重启错误。`v1.2.0` 用户需手动下载并安装一次 `v1.2.1`，之后的新版本更新才使用修复后的逻辑。

---

## [v1.2.0] - 2026-12-29

### 新增

- **应用内下载、校验与自替换（P1）**
  - 下载目录为 `%TEMP%\WorkingPaperTool\updates\`，先写入 `.part` 临时文件，完成后原子替换为目标文件。
  - 分块大小 `64 KB`，下载超时 `30.0` 秒；支持进度显示和取消。
  - 校验文件大小和 SHA256：支持 Release 资产自带摘要及 `SHA256SUMS.txt`；两者同时存在时检查一致性。
  - 下载失败、取消或校验失败时清理 `.part` 文件。
  - 下载成功后需用户二次确认，不静默安装。
  - 仅在 Windows 且 PyInstaller 冻结运行时启用应用内安装；源码运行或非 Windows 环境只打开下载页。
  - 当前 exe 所在目录不可写时，允许另存更新文件或打开目录，不强行提权。
- 自替换脚本 `build_update_script()`：
  - 脚本内容仅使用 ASCII 字符，中文或含空格路径通过环境变量传入并加双引号。
  - 通过 `tasklist` 查询进程 PID，最多重试 30 次复制替换 exe，以应对杀毒软件或文件索引短暂占用。
  - 替换成功后启动新 exe 并删除脚本自身；使用 `DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP` 启动。

### 修复

- **detached 进程中的任务列表管道挂起**
  - 将 `tasklist | findstr` 改为先输出到临时文件再检索，避免 detached `cmd` 进程中管道等待挂起。
  - 同时为 `subprocess.Popen` 指定 `cwd`，避免从 UNC 路径启动 `cmd` 时出现当前目录不支持的问题。

### 发布信息

- Git：提交 `3e4642b`、`3e863d5`，tag `v1.2.0`。
- 附件：`Working-Paper-Organization-Tool-v1.2.0.exe`，70,967,444 bytes，SHA256 `f08ccff725b42949965ed2f479b8e03a9a3b46edc26bb9aa29f11fa7d7995fce`；另附 `SHA256SUMS.txt`。
- [Release v1.2.0](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.2.0)

### 已知问题

- 应用内更新到后续版本时可能因 PyInstaller 环境变量继承导致重启失败，已在 `v1.2.1` 修复。

---

## [v1.1.0] - 2026-12-29

### 新增

- **检查更新、提示与下载入口（P0）**
  - 新增 `src/organizer/updater.py`，仅依赖标准库，不导入 tkinter。
  - 查询 GitHub Releases 最新正式版本：
    `https://api.github.com/repos/Maritnbk/Working-Paper-Organization-Tool/releases/latest`
  - 版本号解析与比较支持 `v1.2.3`、`1.2.3`，忽略 `-beta`、`+build` 后缀，按数字三元组比较。
  - 请求超时 `8.0` 秒，响应体上限 `1 MB`；HTTP 403/429、404、SSL、超时、断网、JSON 解析失败等转换为中文错误。
  - 从 Release 资产中选择更新包：优先匹配 `Working-Paper-Organization-Tool-v<版本>.exe`，否则取第一个 `.exe`；没有 exe 时回退到 Release 页面。
- **GUI 接入**
  - 侧栏新增“检查更新”入口。
  - 启动后约 2 秒自动检查一次；自动检查间隔 24 小时，手动检查不受缓存限制。
  - 网络请求在后台线程执行，通过 `queue.Queue` 返回结果；手动检查防止重复点击。
  - 有新版本时显示“发现新版本”弹窗；手动检查失败给出错误并允许打开 Releases 页面，自动检查失败不打扰用户。
  - 自动检查支持“跳过此版本”，手动检查仍会显示该版本。
- **本地状态**
  - 状态文件：Windows `%APPDATA%\WorkingPaperTool\update_state.json`，其他平台 `~/.working_paper_tool/update_state.json`。
  - 字段包括 `last_checked_at`、`skipped_version`；状态写入采用临时文件加 `os.replace`，状态损坏或读写失败不影响启动，不记录用户资料或本地文件路径。
- **版本号统一**
  - 新增 `src/organizer/version.py`，`APP_VERSION` 作为 GUI、CLI 和发布流程的唯一版本号来源。
  - `gui_app.py`、`src/organizer/cli.py` 的 `--version` 统一读取该常量；`tools/merge_organizer.py` 在单文件拼接顺序中加入 `version`、`updater`。

### 发布信息

- Git：提交 `b57976f`，tag `v1.1.0`。
- 附件：`Working-Paper-Organization-Tool-v1.1.0.exe`，70,950,708 bytes，SHA256 `f9aa6da5754e486c26172ee88d2e0eab8d422ff779abe996f73c6fabb1daf8bb`。
- [Release v1.1.0](https://github.com/Maritnbk/Working-Paper-Organization-Tool/releases/tag/v1.1.0)

---

## 说明

- 应用内安装仅支持 Windows + PyInstaller 打包版，且安装前需要用户确认；未实现静默安装、更新回滚、增量更新和代码签名。
- 更新检查接口为 `api.github.com`；`v1.2.2` 起下载链接支持 `gh-proxy.org` 加速。
- 本文件随仓库维护，后续版本变更直接在本文件顶部新增记录。

## 维护约定

- 发布新版本时，在“版本概览”顶部新增一行，并在正文顶部新增对应版本章节。
- 每个版本至少记录：主要变更、验证结果、发布信息（提交、tag、附件、大小、SHA256 和 Release 链接）。
- 发布前可暂记在“未发布”章节；正式发布后改为版本号和日期。
- 过程文档不再单独保存，实施细节、测试数据和发布结果统一归档到本文件。
