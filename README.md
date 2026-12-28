# 底稿资料整理工具

把指定文件/文件夹中的 Excel、图片、PDF 转换排版，Word 原样复制，并保持原目录层级与自然顺序。

## 使用（单文件）

```bash
python3 底稿资料整理.py <目标文件或文件夹> [-o 输出目录] [选项]
```

- 默认输出到 `{输入目录}-已排版/`，可用 `-o` 指定。
- Excel（.xls/.xlsx）输出 `原名称-已排版.xlsx`；
- 图片（jpg/jpeg/png/bmp/tif/tiff/webp/gif）逐张输出 `原名称-已排版.pdf`；
- PDF 逐页放入 A4 竖向输出 `原名称-已排版.pdf`；
- Word（doc/docx/docm/dot/dotx/rtf/odt）不转换，原样复制并保持原名；
- 其它类型跳过并在汇总中报告；
- 横向图片/PDF 默认顺时针旋转 90°，可用 `--no-rotate` 关闭；
- `--dry-run` 只列出计划，不写文件；`-q` 只输出错误与汇总。

依赖：lxml、PyMuPDF、Pillow、xlrd、xlwt（可放在脚本同目录 `.pylibs/` 免安装）。

兼容性说明：
- 扩展名为 `.xls`、实际内容为 xlsx（ZIP 容器）的文件会自动按 xlsx 处理；
- Windows 上文件替换/临时文件清理遇到杀毒或索引短暂占用时会自动重试；
- `.pylibs/` 为 Linux 构建时，Windows 会自动跳过它并改用系统已安装依赖。

## Windows 图形界面（免安装）

Windows 单文件版可从本仓库的 Releases 下载（本地构建产物位于 `dist/底稿资料整理.exe`，不纳入 Git 仓库），双击即可使用，不需要安装 Python 或其它依赖：

- 选择单个文件或文件夹，输出目录留空时自动使用默认的 `-已排版` 目录；
- 可勾选“横向图片 / PDF 顺时针旋转 90°”和“仅预览（不写入文件）”；
- 运行日志实时显示，完成后可直接打开输出目录；
- 程序图标来自 `icon/icon.png`，exe 使用多尺寸 `icon/icon.ico`。

图形界面源码在 `gui_app.py`，无界面自检：

```bash
底稿资料整理.exe --selftest <输入> <输出目录> <日志文件>
```

## 重新打包 Windows 应用

在 Windows 的 Python 环境中安装 PyInstaller 和运行依赖后，在项目根目录执行：

```bash
python -m PyInstaller --noconfirm --clean --onefile --windowed --name "底稿资料整理" --icon "icon/icon.ico" --add-data "icon/icon.png;." --paths src --hidden-import xlrd --hidden-import xlrd.compdoc --hidden-import xlrd.biffh --hidden-import xlrd.formula --hidden-import xlwt --hidden-import fitz --hidden-import lxml.etree gui_app.py
```

## 开发

```bash
# 直接运行源码包（自动把 src 和 .pylibs 加入路径）
python3 开发入口.py <目标文件或文件夹> [选项]

# 或
PYTHONPATH=src:.pylibs python3 -m organizer <目标文件或文件夹> [选项]
```

目录结构：

```
src/
  excel_formatter/   # Excel 排版引擎（原 refs/excel 迁入）
  organizer/         # 整理器：扫描、命名、转换器、调度、CLI
    config.py        # 常量与扩展名
    naming.py        # 自然排序、输出命名与去重
    fs.py            # 权限放宽、原子复制
    scanner.py       # 扫描输入与输出规划
    pipeline.py      # 任务执行与统计
    cli.py           # 命令行入口
    converters/
      excel.py       # 调用 excel_formatter
      pdf.py         # PDF 转 A4
      image.py       # 图片转 A4 PDF
tools/
  header_section.py      # 单文件头部
  merge_excel.py         # 压平 src/excel_formatter
  merge_organizer.py     # 压平 src/organizer
  build_single_file.py   # 拼装根目录 底稿资料整理.py
gui_app.py               # Windows 图形界面入口（PyInstaller 打包入口）
tests/
  excel/             # Excel 引擎测试
  organizer/         # 整理器测试
  test_build.py      # 构建链冒烟测试
```

## 构建单文件

```bash
python3 tools/build_single_file.py
```

会从源码重新生成根目录的 `底稿资料整理.py`。

## 运行测试

```bash
PYTHONPATH=src:.pylibs python3 -m unittest discover -s tests -t . -p 'test_*.py'
```

Excel 测试依赖 `测试文件/` 样例（不随仓库分发），缺少时相关用例自动跳过。
