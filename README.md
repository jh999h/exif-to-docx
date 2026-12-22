# 照片 EXIF 信息整理器

把照片里的信息（拍摄时间、相机、镜头、焦距、光圈、快门、ISO、GPS……）整理成一份
**Word / Excel / PDF / CSV / JSON 报告**：每张照片一行，Word、Excel、PDF 里还会嵌入缩略图。

不需要会编程。最简单的用法：打开程序 → 选择照片或文件夹 → 点开始 → 打开报告。

当前版本：**2.8.8**（Windows 桌面程序 + 命令行工具）

---

## 功能概览

### 报告内容（列可以自己勾选）

| 列 | 说明 |
| --- | --- |
| 缩略图 | 按原图比例缩放，竖构图不会被压扁；RAW 用相机内嵌预览，不会全黑 |
| 照片名称 / 所在文件夹 | 文件夹列便于区分同名文件 |
| 拍摄日期 | 统一成 `2023-05-12 10:23:45` |
| 快门数 | 需要 ExifTool 才能读尼康等相机的 MakerNote |
| 厂商 | 自动规范成品牌名：`NIKON CORPORATION` → `Nikon`、`Apple` → `Apple`；认不出的厂商只去掉公司后缀，不改写大小写 |
| 相机名称 / 镜头名称 | 厂商与机型重复时会自动合并 |
| 焦距 / 等效焦距 / 光圈 / 曝光时间 / ISO | 例如 `24-70mm`、`f/2.8`、`1/250 s`、`400` |
| 尺寸 / 文件大小 | 例如 `6000×4000`、`8.4 MB` |
| GPS 纬度 / 经度 / 地图 | 地图列是国内可直接打开的**高德地图**超链接（可切换百度 / OpenStreetMap），坐标自动纠偏 |

默认勾选：缩略图、照片名称、拍摄日期、快门数、厂商、相机名称、镜头名称、焦距、GPS 纬度、GPS 经度、地图。
`--fields all` 或界面里“全选”可以导出全部 18 列。

### 五种输出格式

| 格式 | 特点 |
| --- | --- |
| `.docx` | A4 横向、固定列宽（按内容分配，短值不会被折断）、表头每页重复；顶部有生成时间、照片数量、相机分布统计；可选按日期分组 |
| `.xlsx` | `照片信息` + `汇总`（按厂商 / 相机 / 镜头 / 日期统计 + 失败清单）两张表；冻结表头、自动筛选、日期是真实日期 |
| `.pdf` | A4 横向、表头每页重复、页脚带页码；中文用系统字体（微软雅黑 → 黑体 → 等线 → 宋体），都没有时回退 reportlab 内置 CJK 字体；手机、平板、别人的电脑都能直接打开 |
| `.csv` | 带 BOM，双击直接用 Excel 打开；对 `=`、`+`、`@` 开头的字段做了公式注入防护 |
| `.json` | 给脚本或其它程序用，含照片列表、字段名、失败清单 |

### 界面

- **输出格式拨盘**：相机模式转盘风格（AUTO=PDF、P=Word、S=Excel、A=CSV、M=JSON），支持拖动（带松手惯性）、滚轮、方向键和数字键，带真机录音的咔哒声
- **深浅主题**：浅色 / 深色 / 跟随系统，切换时有渐变过渡
- **字段抽屉**：右侧滑出，勾选要导出的列；“生成缩略图”开关与“缩略图”列联动
- **日志区可折叠**：显示处理进度、当前照片和失败清单
- **拖放**：把照片或文件夹直接拖进窗口（多选时取它们的公共文件夹）
- **停止**：真正中断任务并清理临时文件
- **增量模式**：跳过大小和修改时间都没变的照片，复用上次的读取结果（报告仍含全部照片）
- 完成后一键**打开报告 / 打开文件夹**；自动记住上次的输入、输出和选项
- 快捷键：`Ctrl+Enter` 开始、`Esc` 停止、`Ctrl+L` 展开 / 收起日志
- 读取失败的照片单独列出，不打断其它照片

### 关于 GPS 坐标：为什么报告里的数字和地图链接不一样？

照片 EXIF 里存的是 **WGS-84**（GPS 卫星原始坐标，国际通用），报告里的“GPS 纬度 / 经度”两列就是原值。
国内地图用的是加密偏移后的 **GCJ-02**（“火星坐标”），百度还在此基础上再偏一次（BD-09）。
把 WGS-84 的数值直接丢给高德，位置会偏 **300~700 米**。所以生成报告时程序会自动换算：
**报告里显示原值，地图链接里用换算后的坐标**（境外照片不做换算）。

---

## 快速开始

### 直接用 EXE

`dist\exif_to_docx.exe` —— **就这一个文件**，拷到哪儿都能用：

- **ExifTool 已经打进包里了**（源文件在 `vendor\exiftool\`），不用再单独准备 `exiftool.exe` 和 `exiftool_files\`；
- 运行时会在**它自己所在的目录**解压出一个临时文件夹（约 170 MB），退出时自动删除。
  所以它必须放在**可写**的位置 —— 只读盘、光盘、`C:\Program Files\` 下面会起不来；
- 启动时多花 1～2 秒解压（SSD 上；机械盘会更久）；运行期间旁边会出现一个 `_MEIxxxxxx` 文件夹，
  正常退出自动删除，被强制结束而残留时手动删掉即可。

用法：

1. 双击 `exif_to_docx.exe`。
2. 点“选择照片”或“选择文件夹”（也可以直接把文件/文件夹拖进窗口）。
3. 点“选择输出路径”，在文件名最后选择 `.docx`、`.xlsx`、`.pdf`、`.csv` 或 `.json`（也可以转一下输出格式拨盘）。
4. 点“开始生成报告”，等进度条走完。
5. 点“打开报告”查看结果。

处理很多照片时会显示：已处理多少张、预计剩余时间、当前正在处理的照片。

### 从源码运行

需要先安装 Python（<https://www.python.org/downloads/>，安装时勾选 **Add Python to PATH**）。

```powershell
python -m pip install -r requirements.txt
python exif_to_docx.py            # 打开图形界面
python exif_to_docx.py --selftest # 自检：自己生成示例照片并跑通五种格式
```

---

## 支持的照片格式

```text
.jpg  .jpeg  .tif  .tiff  .png  .webp
.heic .heif  .nef  .nrw  .cr2  .cr3  .arw
.raf  .orf  .rw2  .dng  .pef  .srw
```

选择文件夹时默认会扫描子文件夹（界面上可以关掉，命令行用 `--no-recursive`）。

**HEIC/HEIF（iPhone 照片）**：要显示缩略图需要下面任一个条件，否则缩略图列会显示“无预览”，
但拍摄时间等文字信息仍然能读出来：

- 安装可选依赖：`python -m pip install pillow-heif`（已写进 `requirements.txt`，EXE 里也已带上），或
- 使用自带 HEIC 解码的 FFmpeg，或
- 放一个 `exiftool.exe`（会尝试读取照片里相机生成的内嵌预览图）

---

## 命令行用法

```powershell
# 整个文件夹 -> Word
python exif_to_docx.py "C:\照片" -o "C:\输出\报告.docx"

# 生成 Excel（只按拍摄时间排序、按日期分组）
python exif_to_docx.py "C:\照片" -o 报告.xlsx --sort date --group-by-date

# 只导出部分列，速度最快（不生成缩略图）
python exif_to_docx.py "C:\照片" -o 照片.csv --fields 文件名,拍摄日期,ISO --no-thumbnail

# 生成 PDF：手机、平板、别人的电脑都能直接打开，不用装 Office
python exif_to_docx.py "C:\照片" -o 报告.pdf

# 也可以只写 -f 指定格式，输出路径的后缀会自动跟着变
python exif_to_docx.py "C:\照片" -o 报告 -f pdf

# 大目录：多线程生成缩略图
python exif_to_docx.py "C:\照片" -o 报告.docx --workers 8 --quiet

# “地图”列改用百度地图（默认是高德）
python exif_to_docx.py "C:\照片" -o 报告.xlsx --map baidu
```

常用参数：

| 参数 | 作用 |
| --- | --- |
| `-o, --output` | 输出路径，后缀决定格式（`.docx/.xlsx/.pdf/.csv/.json`） |
| `-f, --format` | 强制输出格式（`docx` / `xlsx` / `pdf` / `csv` / `json`） |
| `--fields` | 要导出的列，逗号分隔，支持中文列名或 `all` / `default` |
| `--no-thumbnail` | 不生成缩略图，快很多 |
| `--thumbnail-size` / `--quality` | 缩略图尺寸（默认 `640x480`）和 JPEG 质量（默认 82） |
| `--sort name\|date\|camera\|none` | 排序方式（默认文件名） |
| `--map amap\|baidu\|osm` | “地图”列用哪家地图，默认 `amap`（高德，国内直连） |
| `--group-by-date` | 按日期插入分组标题（Word / Excel） |
| `--incremental` | 增量：跳过大小/修改时间都没变的照片 |
| `--no-recursive` | 不进入子文件夹 |
| `--workers N` | 缩略图线程数，0 = 自动 |
| `--portrait` | Word 用纵向页面（默认横向） |
| `--quiet` / `--version` / `--selftest` | 安静模式 / 版本 / 自检 |

退出码：`0` 成功，`1` 出错或有照片读取失败，`2` 被取消。

不带任何参数运行就是图形界面。

---

## 可选组件（不装也能用）

| 组件 | 作用 | 怎么装 |
| --- | --- | --- |
| **ExifTool** | 读尼康等相机的**快门数**、RAW/HEIC 内嵌预览图；让 GPS、镜头信息更完整 | 从 <https://exiftool.org/> 下载 Windows 版，把 `exiftool.exe`（以及 `exiftool_files` 文件夹）放到程序或 exe 同一个文件夹；从源码运行时项目自带的 `vendor\exiftool\` 会被优先使用 |
| **FFmpeg** | 更快地生成缩略图，并自动处理照片方向 | 下载后把 `ffmpeg.exe` 放进 PATH 或程序同目录 |
| **pillow-heif** | 让 HEIC/HEIF 也能出缩略图 | `python -m pip install pillow-heif` |

程序界面底部会显示当前是否找到 ExifTool / FFmpeg。都没有时缩略图会用 Pillow 生成，只是慢一点。

---

## 常见问题

**双击没反应 / 一闪而过**
程序会把未处理的错误写进日志：`%LOCALAPPDATA%\exif_to_docx\logs\latest.log`，崩溃报告在
`%LOCALAPPDATA%\exif_to_docx\crash-reports\crash-日期_时间.txt`（含系统环境快照）。
也可以在该文件夹打开终端，运行 `exif_to_docx.exe --selftest`，自检结果会写到
`%LOCALAPPDATA%\exif_to_docx\selftest_log.txt`。

**为什么有照片显示“读取失败”**
常见原因：文件损坏、扩展名和真实内容不符（例如把视频改名成 `.jpg`）、文件被其它程序占用或没有读取权限。
失败清单会显示在界面日志里，Excel 报告的“汇总”表里也会列出文件名和原因。

**GPS 是空的**
照片里本来就没有定位信息（拍摄时没开定位；或者照片被微信/聊天软件转发过）。程序只能读照片里实际存在的信息。

**焦距、快门数显示“未找到”**
不是所有相机/照片都会记录这些字段。手机照片通常没有快门数；部分相机把快门数放在 MakerNote 里，需要 ExifTool。

**处理 1000 张照片要多久**
读取 EXIF 用的是“一次 ExifTool 进程读一批照片”（`-@` 参数文件），照片越多优势越大；缩略图才是主要耗时。
字段里不勾“缩略图”列、或者输出的是 CSV/JSON 时，程序会自动跳过缩略图生成。
运行日志里还会记录分段耗时、来源盘类型（例如“USB 外接 · 机械盘”）和峰值内存，方便排查慢在哪。

**报告里的图片会不会变形**
不会。缩略图按原比例缩放，Word / Excel / PDF 里也按真实比例放置。

**临时文件**
缩略图和 ExifTool 的参数文件都放在系统临时目录，任务结束、取消或失败时都会自动清理，不会残留在输出目录里。

**增量缓存放在哪**
`%LOCALAPPDATA%\exif_to_docx\cache\`。删掉它不影响使用，只是下次要重新读取。

---

## 打包成 EXE

```powershell
build_windows.bat            # 单文件版 dist\exif_to_docx.exe（默认，约 80 MB）
build_windows.bat onedir     # 文件夹版 dist\exif_to_docx\exif_to_docx.exe（启动快，文件多）
```

脚本会依次：安装依赖 → 生成图标 → 打包 → 用 `--selftest` 自检。
**ExifTool 会自动打进包里**（打包时从 `vendor\exiftool\` 收进去）。

⚠️ `vendor\` 是**源文件目录**，不是产物 —— 别把它当垃圾清理掉，否则下次打包 ExifTool 就进不去了。`dist\` 才是产物目录。
修改 `build_windows.bat` 时请保持 **GBK / ANSI 编码**（脚本开头有 `chcp 936`）。

| | 单文件版（默认） | 文件夹版（onedir） |
| --- | --- | --- |
| 产物 | 一个 exe | 一个目录（近 1800 个文件） |
| 启动 | 慢 1～2 秒（要先解压） | 几乎瞬时 |
| 临时文件 | 在 exe 所在目录解压约 170 MB，退出时自动删 | 不写 |
| 要求 | 所在目录**必须可写** | 无 |

单文件版默认解压到 exe 所在目录（用来规避 `%TEMP%` 建不了目录的环境）；想指定别处：

```powershell
set EXIF_RUNTIME_TMPDIR=D:\runtime        # "." 表示 exe 所在目录（默认）
build_windows.bat
```

---

## 测试

```powershell
python -m unittest discover -s tests -v
```

150 个用例，覆盖：数值格式化、缩略图不重名与方向、Word 表格与图片比例、字段选择、排序分组、
地图链接、Excel / CSV / JSON 结构、批量读取、取消处理、临时目录清理、命令行参数、拨盘交互，
以及图形界面（离屏运行，自动跳过缺失的依赖）。

---

## 项目结构

| 文件 | 作用 |
| --- | --- |
| `exif_to_docx.py` | 统一入口：带参数走命令行，不带参数打开界面；含 `--selftest` |
| `exif_to_docx_gui.py` | PyQt6 图形界面（主窗口、主题切换、面板动画、设置持久化） |
| `exif_core.py` | EXIF 读取（批量）、字段格式化、Word 报告、取数入口 `cell_value()` |
| `pdf_report.py` | PDF 报告（reportlab，A4 横向、表头每页重复、中文字体多级回退） |
| `xlsx_report.py` | Excel 报告（照片信息 + 汇总） |
| `data_report.py` | CSV / JSON 导出 |
| `ffmpeg_thumbnail.py` | 缩略图：ExifTool 内嵌预览 → FFmpeg → Pillow（HEIC 走 pillow-heif） |
| `format_dial.py` | 输出格式拨盘控件（纯 QPainter 矢量绘制，带松手惯性） |
| `dial_sound.py` | 拨盘“咔哒”声（`QSoundEffect`） |
| `theme.py` | 主题 token / QSS 模板 / 颜色插值 |
| `field_dialog.py` | 报告字段勾选：纯控件 `FieldSelector` + 弹窗包装 |
| `report_worker.py` | 后台生成报告的 worker（QThread） |
| `geo.py` | 坐标换算（WGS-84 ↔ GCJ-02 ↔ BD-09）与地图链接 |
| `run_log.py` | 运行日志：`latest.log` / `debug.log`（轮转）/ 按日期归档，含参数脱敏 |
| `perf_stats.py` | 运行统计：分段耗时、来源盘类型、峰值内存 |
| `process_utils.py` | 共享工具：查找 exe、隐藏黑窗、UTF-8 解码、临时目录、崩溃报告 |
| `tests/` | 自动化测试（150 个） |
| `tools/make_icon.py` | 从 `assets/icon-source.png` 合成多尺寸 ico |
| `tools/shot_window.py` | 给 pywebview 实验窗口截图的辅助脚本 |
| `build.spec` / `build_windows.bat` | 打包配置与脚本 |
| `assets/` | 图标源图、ico、版本信息、拨盘音效 |
| `vendor/exiftool/` | 打包用的 ExifTool 源文件（别删） |
| `photos/`、`IMG_4981.JPG` | 示例照片；`IMG_4981.JPG` 是确认拨盘档位顺序用的真机照片 |
| `experiments/` | 实验代码（pywebview 界面复刻），不影响主程序 |
| `LICENSE` | 许可证全文（GNU GPL v2） |
| `requirements.txt` | Python 依赖清单 |

---

## 数据与日志位置

| 内容 | 位置 |
| --- | --- |
| 运行日志 | `%LOCALAPPDATA%\exif_to_docx\logs\`：`latest.log`（本次运行）、`debug.log`（含 DEBUG，旧文件轮转为 `debug.1.log`…）、`YYYY-MM-DD.log`（按日期归档） |
| 崩溃报告 | `%LOCALAPPDATA%\exif_to_docx\crash-reports\crash-YYYY-MM-DD_HH.MM.SS.txt`（含环境快照） |
| 自检日志 | `%LOCALAPPDATA%\exif_to_docx\selftest_log.txt`（无控制台时写入） |
| 增量缓存 | `%LOCALAPPDATA%\exif_to_docx\cache\` |
| 界面设置 | 自动保存（输入、输出、字段、主题、拨盘音效等），下次启动恢复 |

日志目录不可写时会退回系统临时目录；界面里的“日志”按钮可以直接打开日志目录。

---

## 许可证

本项目以 **GNU General Public License v2**（GPL v2，或你选择的任何更高版本）发布，
全文见 [LICENSE](LICENSE)。

分发修改后的版本或打包后的 EXE 时，需要同时提供对应的源代码，并保持相同的许可证。

第三方组件：

- **PyQt6**（界面）：GPL v3（或商业授权）。本项目以 GPL v2-or-later 发布，按 GPL v3 第 13 条“与 GPL v3 组合”的规定可以一起分发；如果你将来想改成**纯 GPL v2**（不带 "or later"），就必须换掉 PyQt6（例如改用 LGPL 的 PySide6，或买 PyQt6 商业授权）。
- **ExifTool**（`vendor/exiftool/`，打进 EXE）：Artistic License / GPL 双许可，可任选其一。
- 其余 Python 依赖（python-docx、openpyxl、reportlab、Pillow 等）各自保留原许可证。

---

## 版本亮点（摘要）

| 版本 | 主要内容 |
| --- | --- |
| 2.0 | 初版：Word / Excel 报告、缩略图、字段勾选、地图链接、CSV / JSON、停止 / 拖放 / 记住设置、`--selftest`、打包脚本 |
| 2.1 | 厂商列（品牌名规范化）；安全加固：CSV / Excel 公式注入防护、控制字符清理、junction 循环、外部工具查找顺序；相对路径批量读取修复 |
| 2.2 | PDF 输出 |
| 2.3 | 输出格式拨盘 |
| 2.4 | HEIC / HEIF 缩略图修复 |
| 2.5 – 2.6 | 运行日志（`latest` / `debug` 轮转 / 按日期归档、参数脱敏）、崩溃报告（每次一个文件） |
| 2.7 | 运行统计（分段耗时、来源盘类型、峰值内存）；ExifTool 内置进单文件 exe；拨盘换成相机档位与真机音效 |
| 2.8.0 – 2.8.8 | WinUI 3 风格界面 + 深浅主题（渐变过渡）、拨盘惯性、档位顺序修正、来源盘探测、模块拆分、字段抽屉与日志折叠、崩溃环境快照、快捷键与多文件拖放、增量模式、Word 列宽按内容分配 |
