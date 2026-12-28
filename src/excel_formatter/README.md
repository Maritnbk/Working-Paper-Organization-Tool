# Excel 报表排版工具（Python 版）

参考 [quanfanpro-code/excel-report-formatter](https://github.com/quanfanpro-code/excel-report-formatter) 的规则，
用纯 Python 重写的命令行排版器。**不依赖 Excel、不依赖 .NET**，直接读写 OOXML 部件，
把花花绿绿的草稿表整理成黑白素雅、A4 一页宽、可直接打印或导出 PDF 的正式报告附表。
同时支持旧版 `.xls`：内部先转成 `.xlsx` 排版，**直接输出 `.xlsx`**，不再额外转回 `.xls`。

## 一键排版做哪几件事

| 项目 | 处理方式 |
|---|---|
| 底纹 | 清空全部 fill（含表格样式条纹、条件格式色阶），只留 `none` / `gray125` |
| 字体颜色 | 所有字体色统一 `FF000000` 纯黑，含富文本 run 与条件格式 `dxf` |
| 字体 | 中西文统一：中文 宋体、西文 Times New Roman（theme 与显式字体都改） |
| 边框 | 原有边框统一黑色细实线；原本没画线的地方不加线 |
| 金额格式 | `#,##0.00;-#,##0.00` + 右对齐，自动跳过序号/编码/年份/日期等非金额列 |
| 百分比 | 已缩放百分号 → `0.00%`；文字百分号保留原口径 |
| 零值 | 每张表（含隐藏表）关闭"显示零值"，不改数值与公式 |
| 纸张 | A4（paperSize=9），按内容宽度自动选横向/竖向（阈值 70%） |
| 缩放 | `fitToWidth=1`；短表（高度 ≤115% 一页）收进一页，长表自然分页 |
| 打印区域 | 无手工打印区域时按数据边界生成；有图表则保留默认范围 |
| 重复表头 | 自动识别真表头行设为 `Print_Titles`，跳过合并大标题与说明行 |
| 页边距 | 上 2.0 / 下 3.0 / 左 1.5 / 右 1.5 cm，页眉页脚 0.8 cm |
| 页脚 | 不再自动生成页码；已有页眉页脚保留文案并去色统一字体 |
| 视图 | 打开即分页预览，水平居中，不打印网格线 |
| 安全 | 只改副本、不碰原表；成品前逐项校验工作簿完整性 |

隐藏工作表（例如审计底稿里默认隐藏的“底稿目录”）同样执行完整排版，并保留原来的隐藏状态；取消隐藏后即可看到整理后的版式。

## 安装与运行

依赖 `lxml`、`xlrd`、`xlwt`（本项目 `vendor/` 目录已自带，也可自行 `pip install lxml xlrd xlwt`）。

### 打包 Windows exe

仓库不提交打包产物。在 Windows 上执行 `powershell.exe -NoProfile -ExecutionPolicy Bypass -File build_windows.ps1`
即可生成 `dist/Excel报表排版工具.exe`（需要 Windows 侧已安装 `lxml` 和 `pyinstaller`）。

### exe 首次运行被 SmartScreen 拦住

双击 `dist/Excel报表排版工具.exe` 时可能出现蓝色窗口「Windows 已保护你的电脑」，提示
「Microsoft Defender SmartScreen 阻止了无法识别的应用启动 / 发布者：发布者未知」。

这**不是病毒告警**，是两条与内容无关的原因叠加：

1. 这个 exe **没有代码签名证书**（`Get-AuthenticodeSignature` 返回 `NotSigned`），所以「发行者」是未知；
2. 它来自 WSL 的 `\\wsl.localhost\...` 网络位置，或者被标记过「来自网络」（Mark-of-the-Web），
   SmartScreen 对没有下载信誉的未签名程序一律先拦。

放行办法（任选其一）：

- 弹窗里点「更多信息」→「仍要运行」；或
- 先把 exe 复制到本地磁盘（如 `D:\Tools\`），右键 → 属性 → 勾选「解除锁定」→ 确定；
- 命令行：`Unblock-File .\Excel报表排版工具.exe`。

要给整个团队免掉这一步，只能购买代码签名证书（OV/EV）并加签名，自签名证书对别人的电脑无效。

```bash
# 目录模式（默认不递归）
PYTHONPATH=vendor:. python -m excel_formatter "测试文件" -o out

# 递归处理子目录
PYTHONPATH=vendor:. python -m excel_formatter "测试文件" -r -o out

# 单个/多个文件，留空 -o 则与原文件同目录并追加"_已排版"
PYTHONPATH=vendor:. python -m excel_formatter "测试文件/4104 应收账款.xlsx"

# 只做数字格式 / 只做边框
PYTHONPATH=vendor:. python -m excel_formatter "测试文件" -o out --modes number
PYTHONPATH=vendor:. python -m excel_formatter "测试文件" -o out --modes border

# 只输出汇总
PYTHONPATH=vendor:. python -m excel_formatter "测试文件" -o out -q
```

退出码：`0` 全部成功、`1` 有文件失败、`2` 参数或安全规则错误。

### 命令行参数

```
targets               待处理的 xlsx / xls 文件，或包含 xlsx / xls 的目录
-o, --output          输出目录；缺省时与原文件同目录，文件名追加"_已排版"
-r, --recursive       目录模式下递归处理子目录
--modes               处理类型，逗号分隔：number（数字格式）、border（边框）、none
-q, --quiet           只输出汇总，不逐条打印
--version             显示版本
```

## 作为库调用

```python
from excel_formatter import format_file, plan_batch, run_batch, BatchRequest, InputMode

# 单文件
result = format_file("测试文件/4104 应收账款.xlsx", "out/4104 应收账款_已排版.xlsx")
print(result.sheet_count, result.formatted_cell_count, result.border_touched_count)

# 批处理（progress 回调签名为 (序号, 总数, 消息)）
plan = plan_batch(BatchRequest(InputMode.FOLDER, selected_folder="测试文件",
                               output_root_directory="out", include_subfolders=True))
summary = run_batch(plan, progress=lambda i, total, msg: print("[%d/%d] %s" % (i, total, msg)))
print(summary.completion_message)
```

## 安全规则

- 输出路径与源工作簿相同 → 拒绝
- 输出目录等于源文件所在目录 → 拒绝
- 批处理中某个输出路径会覆盖另一个源文件 → 拒绝
- 同目录已存在 `_已排版` 成品 → 自动顺延为 `_已排版_2`，不静默覆盖
- 文件夹递归扫描时跳过输出目录自身，以及源目录中散落的 `_已排版` 旧成品
- `~$` 开头的 Excel 锁文件、`.xlsm` 自动跳过并在日志中报告

注意：直接调用 `format_file()` 时若目标文件已存在会抛 `FormattingError`；
避让重名是 `plan_batch()` 的职责，批处理走规划器即可。

## 目录结构

```
excel_formatter/
  rules.py          排版规则常量与格式识别（日期/百分比/隐藏/缩放逗号/金额列名）
  ooxml.py          OOXML 底层工具：命名空间、列号换算、XML 读写、有序插入
  package.py        xlsx 包结构读写与校验（OLE2 加密/旧格式识别）
  theme.py          theme 字体改写
  styles.py         全局样式与条件格式 dxf 改写、富文本 run 改写
  analysis.py       表头与列分析（多级表头、序号列、金额列排除）
  number_format.py  单元格数字格式改写与样式复用
  layout.py         A4 版面分析、列宽保护、打印布局改写
  printer_settings.py  同步 printerSettings 中 DEVMODE 的打印方向与纸张
  row_height.py        按换行数自动调高行高，避免文字被上下截断
  text_block.py        说明块合并与加高，避免长文本被合并区截断
  text_overflow.py     横向遮挡处理：文字比列宽且右邻有内容时，先拓列再换行
  xls_support.py       .xls 读取转 .xlsx，以及显式 .xlsx -> .xls 转换（xlrd / xlwt）
  planner.py        批处理规划与安全校验
  validator.py      成品工作簿完整性校验
  formatter.py      单文件/批处理编排
  cli.py            命令行入口
  gui.py            tkinter 图形界面（exe 入口）
tests/test_formatter.py   37 个单元与集成测试
tests/test_text_block.py  8 个说明块排版测试
tests/test_text_overflow.py  7 个横向遮挡测试
vendor/             lxml（Linux 预编译）、xlrd、xlwt
```

> 测试样例 `测试文件/`（32 个真实底稿）含客户数据，**不随仓库分发**；本地放入同名目录后相关测试会自动运行。

## 测试

```bash
PYTHONPATH=vendor:. python -m unittest discover -s tests -v
```

覆盖规则识别、批处理规划、样式改写、A4 版面、打印方向同步、说明块排版、横向遮挡处理、安全拒绝、`.xls` 输入直接输出 `.xlsx`，以及全部 32 个样例文件的端到端排版与完整性校验（共 53 个测试）。

没有 `测试文件/` 目录时，依赖样例的用例会自动跳过，其余单元测试照常运行。

## 与参考实现的差异

- 参考项目是 Windows WPF 桌面程序，本版为命令行 + 可导入库 + tkinter 图形界面（打包成单文件 exe）。
- 参考项目的 `ColumnAnalysisResult` / `HeaderBlock` 等类型按 Python dataclass 重建，行为对齐但非逐行翻译。
- 已对齐参考项目全部测试用例的期望值（A4 方向 6 组、列宽保护、规则识别 60+ 例、样式改写、数字格式改写、
  表头分析 4 例、批处理规划 6 例、页眉页脚颜色码 5 例）。
- **补上了参考项目未处理的一处**：参考实现只改 worksheet 的 `pageSetup@orientation`，不动
  `xl/printerSettings/*.bin` 里的 DEVMODE。Excel 打印与分页预览以 DEVMODE 为准，两边不一致时宽表会按
  错误方向分页——表现为内容被拦腰切断或整表竖向。本版在 `printer_settings.py` 里同步
  `dmOrientation`/`dmPaperSize`，并由校验器把关（原件 333 张表零冲突，成品同样零冲突）。
- **补上了参考项目未处理的第二处**：参考实现只读取行高用于分页测量，从不写回。底稿里大量行被固定成
  14.25，一旦单元格开了自动换行、文字超出一行，就会像 4103「检查情况表」G13 那样被相邻行遮住。
  本版在 `row_height.py` 里按实际换行数调高行高：只增不减，跳过隐藏行与合并区被覆盖的单元格，
  合并区按锚点用合计宽度计算；目标高度超过 Excel 单行上限（409）时放弃调整，避免把近三千字的
  批注块硬撑到上限、破坏后续分页。全量 32 个样例：遮挡单元格 2025 → 10，新增 0。

## 版面方向阈值说明（有意行为，非缺陷）

- 判向规则沿用参考项目：`横向可用宽 / 表格宽` ≥ `PORTRAIT_SCALE_THRESHOLD`（0.70）即用纵向，否则横向。
- 因此「横向 100% 放得下、纵向需缩到 71%~74%」的表仍会被判成纵向。当前全库 237 张可见表中有 4 张落在
  该区间：`4205 应付职工薪酬/分配情况检查表`（74.2%）、`4206 应交税费/城市维护建设税测算表`（72.2%）、
  `4303 盈余公积/明细表`（71.4%）、`EA-货币资金-电霸天下2025/开户信息核对`（71.4%）。
- 已评估过收紧规则（横向放得下且纵向仅此一页时转横向）：截图口径下 3 张可提升到 100%，但会偏离参考项目
  行为，经确认后**保持 0.70 不变**。若日后要提高可读性，改 `rules.PORTRAIT_SCALE_THRESHOLD` 或在此处
  加「横向 100% 且不增页则转横向」的分支即可，注意 `分配情况检查表` 横向会由 1 页变多页。

## 第三处补齐：说明块文字遮挡（`text_block.py`）

底稿的「重分类分录」「审计标识说明」这类长文本，习惯放进一个窄列的单元格里，靠右侧大片空白横向显示。
不开自动换行时 Excel 能溢出到右边，一旦开了 `wrapText`，文字就被压在 8 个字符宽的一列里，再被固定行高
截掉——`4104 应收账款 / 审定表` 的 `B26:Z30` 就是这样：5 行合计 75pt，实际需要约 705pt，只能看到前五行。

`text_block.fit_text_blocks` 在 `number_format` / `layout.widen_columns` 之后、`row_height.autofit_rows`
之前运行，规则如下：

- 只看「整行只有这一个非空单元格、开了换行、含 ≥5 个换行符」的块，表头和数据行不碰。
- 已经是跨列合并区（如 `B26:Z30`）的：只重算行高，不动合并结构。
- 未合并的：按本行 `spans` 合并到表格最右列（没有 `spans` 时用 `cols` 定义或整表最右列兜底），
  行高不够时向下占用「非隐藏、无内容、没有别的合并区」的空行。
- **行高只增不减**：差额只补给还有余量的行（单行上限 409pt）。容量不够时整块跳过，而不是强行压缩，
  避免把原作者调过的高行改矮。
- 全量 32 个样例：20 个说明块全部放得下，行高减少 0 处，`mergeCells` 零增删，`validate` 32/32 通过。

打印验证（Excel 16.0 导出 PDF 实测）：跨页的合并块会被 Excel 拆到后续页继续打印，文字不会丢。
`4104 应收账款` 原件 15 页、成品 9 页——说明块虽然变高，但版面缩放与打印区域带来的收益更大，总页数反而减少。

实现上还留了个兜底：若某个块需要的总高超过「合并行数 × 409pt」，整块跳过而不是硬压，避免把一行撑到
不合理的高度。

## 第四处补齐：横向文字遮挡（`text_overflow.py`）

`text_block.py` 管的是「上下截断」，这一处管「左右截断」。Excel 的规则是：单元格不开自动换行时文字可以
往右溢出，但**右邻单元格只要有内容就会被切掉**。底稿里常见「列被手工压窄 + 右邻是数据列」的组合，
`4104 应收账款 / 明细表` 就是典型：B 列（客户名称）被压到 16.3 个字符，29 行「\应收账款\客户:…」全被
右边的「关联方」列切断。

`text_overflow.fit_overflowing_text` 在 `number_format` / `layout.widen_columns` 之后、`text_block` 之前运行：

- 只处理**确实会被截断**的单元格：文字宽度 > 列宽，且右邻单元格有内容。右邻为空时 Excel 允许溢出，
  不动。
- 先按内容拓列，但**最多拓到 `rules.COLUMN_TEXT_WIDTH_CAP`（40 个字符）**，避免一个超长名称把整张表撑宽。
- 拓到上限仍放不下的，给该单元格打开 `wrapText`，行高交给 `row_height.autofit_rows` 按行数加高。
- 跳过：已开自动换行的单元格（Excel 自己会折行）、合并区（交给 `text_block`）、隐藏行列、
  以及**纯数字字符串**（`532006.80000000005` 这类原始浮点串属于数字格式问题，不该为它撑宽整列）。
- 全量 32 个样例实测：21 张表 30 列被拓宽（多数 +1~2 个字符），12 个单元格改为换行；
  这些表的内容宽度都远小于 A4 横向可用宽，打印缩放比例没有变化。

## 许可

本项目参考 [quanfanpro-code/excel-report-formatter](https://github.com/quanfanpro-code/excel-report-formatter)（AGPL-3.0）的规则实现，按 AGPL-3.0 协议发布，详见 [LICENSE](LICENSE)。
