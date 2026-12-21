# 照片 EXIF 信息整理器

把照片里的信息（拍摄时间、相机、镜头、焦距、光圈、快门、ISO、GPS……）整理成
**一个 Word / Excel / CSV / JSON 文件**，每张照片一行，Word 和 Excel 里还会插入缩略图。

不需要会编程。最简单的用法：打开程序 → 选择照片或文件夹 → 点开始 → 打开报告。

---

## 目录

| 用法篇 | 版本历史（按时间倒序看也行） |
| --- | --- |
| [一、能做什么](#一能做什么) | [十一、这一版改了什么](#十一这一版改了什么相对最初版本) |
| [二、最简单的用法：直接打开 EXE](#二最简单的用法直接打开-exe) | [十二、2.1.0 改了什么](#十二210-改了什么相对-200) |
| [三、支持哪些照片](#三支持哪些照片) | [十三、2.2.0 新增：PDF 输出](#十三220-新增pdf-输出) |
| [四、没有 EXE 时怎么运行源码](#四没有-exe-时怎么运行源码) | [十四、2.3.0 新增：格式拨盘](#十四230-新增格式拨盘) |
| [五、命令行用法](#五命令行用法) | [十五、2.4.0：HEIC / HEIF 缩略图修好了](#十五240-heic--heif-缩略图修好了) |
| [六、可选组件（不装也能用）](#六可选组件不装也能用) | [十六、2.5.0 运行日志](#十六250-运行日志260-另有补充) |
| [七、常见问题](#七常见问题) | [十七、2.7.0：运行统计](#十七270运行统计外加删掉三处多余的磁盘调用) |
| [八、如何重新打包成 EXE](#八如何重新打包成-exe) | [十八、2.7.0 打包与依赖清理](#十八270-打包与依赖清理2026-10-10) |
| [九、跑测试](#九跑测试) | [十九、那个"每次系统调用 0.1 秒"的谜底](#十九那个每次系统调用-01-秒的谜底2026-10-10) |
| [十、项目文件说明](#十项目文件说明) | [二十、2.7.0 收尾：ExifTool 进包](#二十270-收尾exiftool-进包只留单文件版2026-10-10-深夜) |
| | [二十一、2.7.0 收尾之二：档位与音效](#二十一270-收尾之二档位换成相机档音效换成真机录音2026-10-12) |
| | [二十二、内存占用实测](#二十二内存占用实测这个项目不吃内存2026-10-12) |
| | [二十三、界面换 WinUI 3 风格](#二十三界面换-winui-3-风格--深浅两套主题2026-10-12) |
| | [二十四、2.8.x 总览](#二十四280--284拨盘惯性--主题渐变--档位顺序修正--物理盘探测--模块拆分--环境快照2026-10-13) |

> 想快速上手看 **一、二**；遇到问题看 **七**；想改代码先看 **十、十七、二十四**。

---

## 一、能做什么

**报告内容（列可以自己勾选）**

| 列 | 说明 |
| --- | --- |
| 缩略图 | 按原图比例缩放，竖构图不会被压扁；RAW 用相机内嵌预览，不会全黑 |
| 照片名称 / 所在文件夹 | 文件夹列便于区分同名文件 |
| 拍摄日期 | 统一成 `2023-05-12 10:23:45` |
| 快门数 | 需要 ExifTool 才能读尼康等相机的 MakerNote |
| 厂商 | 自动规范成品牌名：EXIF 里的 `NIKON CORPORATION` → `Nikon`、`Apple` → `Apple`；认不出的厂商只去掉公司后缀，不改写大小写 |
| 相机名称 / 镜头名称 | 厂商与机型重复时会自动合并 |
| 焦距 / 等效焦距 / 光圈 / 曝光时间 / ISO | 例如 `24-70mm`、`f/2.8`、`1/250 s`、`400` |
| 尺寸 / 文件大小 | 例如 `6000×4000`、`8.4 MB` |
| GPS 纬度 / 经度 / 地图 | 地图列是国内可直接打开的**高德地图**超链接，点一下就能看拍摄地点（坐标会自动纠偏，见下面说明） |

**五种输出格式**

- **`.docx`**：A4 横向、固定列宽、表头每页重复；顶部有生成时间、照片数量、相机分布统计；可选按日期分组
- **`.xlsx`**：`照片信息` + `汇总`（按厂商 / 相机 / 镜头 / 日期统计+失败清单）两张表；冻结表头、自动筛选、日期是可排序的真实日期
- **`.pdf`**：同样一张表、A4 横向、**表头每页重复**、页脚带页码；中文用系统字体（微软雅黑 → 黑体 → 等线），都没有时回退 reportlab 内置 CJK 字体。**手机、平板、别人的电脑都能直接打开**，不依赖 Office
- **`.csv`**：带 BOM，双击直接用 Excel 打开，适合再做数据透视
- **`.json`**：给脚本或其它程序用

**界面**

- 支持把照片/文件夹**直接拖进窗口**
- **停止**按钮：真能中断，并清理临时文件
- 完成后一键**打开报告 / 打开文件夹**
- 自动记住上次的输入、输出和选项
- 可选“地图”用哪家（高德 / 百度 / OpenStreetMap），默认高德
- 读取失败的照片单独列出（不打断其它照片）

### 关于 GPS 坐标：为什么报告里的数字和地图链接不一样？

照片 EXIF 里存的是 **WGS-84**（GPS 卫星原始坐标，国际通用），所以报告里的
“GPS 纬度 / 经度”两列就是原值。而国内地图用的是加密偏移后的 **GCJ-02**（俗称“火星坐标”，
高德/腾讯/苹果地图在中国大陆用的就是它），百度还在此基础上再偏一次（BD-09）。

把 WGS-84 的数值直接丢给高德，位置会偏 **300~700 米**。所以生成报告时程序会自动换算：
**报告里显示原值，地图链接里用换算后的坐标**，点开就是准确位置。
（境外照片不做换算 —— GCJ-02 只在中国大陆生效。）

---

## 二、最简单的用法：直接打开 EXE

`dist\exif_to_docx.exe` —— **就这一个文件**，拷到哪儿都能用：

- **ExifTool 已经打进包里了**（源文件在 `vendor\exiftool\`，打包时收进去），
  不用再单独准备 `exiftool.exe` 和 `exiftool_files\`；
- 运行时会在**它自己所在的目录**解压出一个临时文件夹（约 170 MB），退出时自动删除。
  所以它必须放在**可写**的位置 —— 只读盘、光盘、`C:\Program Files\` 下面会起不来；
- 启动时多花 1～2 秒解压（SSD 上；放在机械盘上会更久）。

> 2.7.0 之前有两个版本（单文件 + onedir 文件夹版）。**现在只出单文件版**，
> 见第二十节。想要旧的文件夹版，`build_windows.bat onedir` 还能打出来。

用法：

1. 双击上面任意一个 exe。
2. 点“选择照片”或“选择文件夹”（也可以直接把文件夹拖进窗口）。
3. 点“选择输出路径”，在文件名最后选择 `.docx`、`.xlsx`、`.pdf`、`.csv` 或 `.json`。
4. 点“开始生成报告”，等进度条走完。
5. 点“打开报告”查看结果。

处理很多照片时会显示：已处理多少张、预计剩余时间、当前正在处理的照片。

> 单文件版已经把 ExifTool 打进包里，不用再单独拷 `exiftool.exe` / `exiftool_files\`。
> 从源码自己打包（`build_windows.bat`）时，`vendor\exiftool\` 必须保留 —— 打包脚本会把它收进去。
>
> 单文件版要求 **exe 所在目录可写**（桌面、文档、U 盘都行）。不要放在
> `C:\Program Files` 这类需要管理员权限的目录；如果放在只读位置，它会启动失败。
> 运行期间旁边会出现一个 `_MEIxxxxxx` 文件夹，正常退出会自动删除；
> 万一程序被强制结束而残留，手动删掉即可（不影响使用）。
>
> 早期版本的单文件版是解压到系统临时目录的，在被其它程序启动、或有安全策略的电脑上
> 会报 “Could not create temporary directory!”。现在改成解压到自身目录，就没有这个问题了。

---

## 三、支持哪些照片

```text
.jpg  .jpeg  .tif  .tiff  .png  .webp
.heic .heif  .nef  .nrw  .cr2  .cr3  .arw
.raf  .orf  .rw2  .dng  .pef  .srw
```

选择文件夹时默认会扫描子文件夹（界面上可以关掉）。

**HEIC/HEIF（iPhone 照片）**：要显示缩略图需要下面任一个条件，否则缩略图列会显示“无预览”，
但拍摄时间等文字信息仍然能读出来：

- 安装可选依赖：`python -m pip install pillow-heif`，或
- 使用自带 HEIC 解码的 FFmpeg，或
- 放一个 `exiftool.exe`（会尝试读取照片里相机生成的内嵌预览图）

---

## 四、没有 EXE 时怎么运行源码

需要先安装 Python（<https://www.python.org/downloads/>，安装时勾选 **Add Python to PATH**）。

```powershell
python -m pip install -r requirements.txt
python exif_to_docx.py            # 打开图形界面
```

想确认环境是否正常，可以跑自检（会自己生成示例照片并跑通五种格式）：

```powershell
python exif_to_docx.py --selftest
```

---

## 五、命令行用法

```powershell
# 整个文件夹 -> Word
python exif_to_docx.py "C:\照片" -o "C:\输出\报告.docx"

# 生成 Excel（只按拍摄时间排序、按日期分组）
python exif_to_docx.py "C:\照片" -o 报告.xlsx --sort date --group-by-date

# 只导出部分列，速度最快（不生成缩略图）
python exif_to_docx.py "C:\照片" -o 照片.csv --fields 文件名,拍摄日期,ISO --no-thumbnail

# 生成 PDF：手机、平板、别人的电脑都能直接打开，不用装 Office
python exif_to_docx.py "C:\照片" -o 报告.pdf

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
| `--thumbnail-size` / `--quality` | 缩略图尺寸（默认 `640x480`）和 JPEG 质量 |
| `--sort name\|date\|camera\|none` | 排序方式 |
| `--map amap\|baidu\|osm` | “地图”列用哪家地图，默认 `amap`（高德，国内直连） |
| `--group-by-date` | Word/Excel 里按日期插入分组标题 |
| `--no-recursive` | 不进入子文件夹 |
| `--workers N` | 缩略图线程数，0 = 自动 |
| `--portrait` | Word 用纵向页面（默认横向） |
| `--quiet` / `--version` / `--selftest` | 安静模式 / 版本 / 自检 |

退出码：`0` 成功，`1` 出错或有照片读取失败，`2` 被取消。

不带任何参数运行就是图形界面。

---

## 六、可选组件（不装也能用）

| 组件 | 作用 | 怎么装 |
| --- | --- | --- |
| **ExifTool** | 读尼康等相机的**快门数**、RAW/HEIC 内嵌预览图；让 GPS、镜头信息更完整 | 从 <https://exiftool.org/> 下载 Windows 版，把 `exiftool.exe`（以及 `exiftool_files` 文件夹）放到程序或 exe 同一个文件夹 |
| **FFmpeg** | 更快地生成缩略图，并自动处理照片方向 | 下载后把 `ffmpeg.exe` 放进 PATH 或程序同目录 |
| **pillow-heif** | 让 HEIC/HEIF 也能出缩略图 | `python -m pip install pillow-heif` |

程序界面底部会显示当前是否找到 ExifTool / FFmpeg。都没有时缩略图会用 Pillow 生成，只是慢一点。

---

## 七、常见问题

**双击没反应 / 一闪而过**
程序会把未处理的错误写进日志：
`%LOCALAPPDATA%\exif_to_docx\exif_to_docx_error.log`。
也可以在该文件夹打开终端，运行 `exif_to_docx.exe --selftest`，自检结果会写到
`%LOCALAPPDATA%\exif_to_docx\selftest_log.txt`。

**为什么有照片显示“读取失败”**
常见原因：文件损坏、扩展名和真实内容不符（例如把视频改名成 `.jpg`）、
文件被其它程序占用或没有读取权限。失败清单会显示在界面日志里，
Excel 报告的“汇总”表里也会列出文件名和原因。

**GPS 是空的**
照片里本来就没有定位信息（拍摄时没开定位；或者照片被微信/聊天软件转发过）。
程序只能读照片里实际存在的信息。

**焦距、快门数显示“未找到”**
不是所有相机/照片都会记录这些字段。手机照片通常没有快门数；
部分相机把快门数放在 MakerNote 里，需要安装 ExifTool。

**处理 1000 张照片要多久**
读取 EXIF 用的是“一次 ExifTool 进程读一批照片”（`-@` 参数文件），
实测 6 张从 0.81 秒降到 0.14 秒，照片越多优势越大；缩略图才是主要耗时，
不想要缩略图就用 `--no-thumbnail`。

程序也不会白干活：**字段里不勾“缩略图”列、或者输出的是 CSV/JSON 时，它会自动跳过
缩略图生成**（实测你那份 598 张的照片目录：不要缩略图 7 秒，要缩略图 41 秒）。
界面上“生成缩略图”开关和字段里的“缩略图”列是联动的，开关状态永远和实际行为一致。

**报告里的图片会不会变形**
不会。缩略图按原比例缩放，Word/Excel 里也按真实比例放置
（旧版本会把竖构图强行压成 4:3，已修复）。

**临时文件**
缩略图和使用 ExifTool 时的参数文件都放在系统临时目录（或用户目录下的
`.exif_report_cache`），任务结束、取消或失败时都会自动清理，不会残留在输出目录里。

---

## 八、如何重新打包成 EXE

```powershell
build_windows.bat            # 单文件版 dist\exif_to_docx.exe（默认，约 78 MB）
build_windows.bat onedir     # 文件夹版 dist\exif_to_docx\exif_to_docx.exe（启动快，文件多）
```

脚本会依次：安装依赖 → 生成图标 → 打包 → 用 `--selftest` 自检。

**ExifTool 会自动打进包里**（打包时从 `vendor\exiftool\` 收进去），所以不再需要手动把
`exiftool.exe` / `exiftool_files\` 放到打包结果旁边。

⚠️ `vendor\` 是**源文件目录**，不是产物 —— 别把它当垃圾清理掉，否则下次打包 ExifTool
就进不去了。`dist\` 才是产物目录。

两种打包的区别：

| | 单文件版（默认） | 文件夹版（onedir） |
| --- | --- | --- |
| 产物 | 一个 exe | 一个目录（近 1800 个文件） |
| 启动 | 慢 1～2 秒（要先解压） | 几乎瞬时 |
| 临时文件 | 在 exe 所在目录解压约 170 MB，退出时自动删 | 不写 |
| 要求 | 所在目录**必须可写** | 无 |

单文件版的解压位置一般不用改（默认就是 exe 所在目录，用来规避 `%TEMP%` 建不了目录的
环境）；想指定别处：

```powershell
set EXIF_BUILD_ONEFILE=1
set EXIF_RUNTIME_TMPDIR=D:\runtime        # "." 表示 exe 所在目录（默认）
build_windows.bat
```

> 早先的单文件版用系统临时目录（`%TEMP%`）。在“被别的程序启动的子进程”这类环境里
> （某些编辑器/自动化工具拉起的终端、公司安全策略、杀软拦截），Windows 会拒绝
> PyInstaller 在临时目录里建目录，于是报 `Could not create temporary directory!`。
> 现在默认解压到 exe 自身目录，就绕开了这个限制。

---

## 九、跑测试

```powershell
python -m unittest discover -s tests -v
```

150 个用例，覆盖：数值格式化、缩略图不重名与方向、Word 表格与图片比例、
字段选择、排序分组、地图链接、Excel/CSV/JSON 结构、批量读取、
取消处理、临时目录清理、命令行参数、拨盘交互，以及图形界面（离屏运行，自动跳过缺失的依赖）。

---

## 十、项目文件说明

| 文件 | 作用 |
| --- | --- |
| `exif_to_docx.py` | 统一入口：带参数走命令行，不带参数打开界面；含 `--selftest` |
| `exif_to_docx_gui.py` | PyQt6 图形界面 |
| `exif_core.py` | EXIF 读取（批量）、字段格式化、Word 报告、取数入口 `cell_value()` |
| `pdf_report.py` | PDF 报告（reportlab，A4 横向、表头每页重复、中文字体多级回退） |
| `xlsx_report.py` | Excel 报告（照片信息 + 汇总） |
| `data_report.py` | CSV / JSON 导出 |
| `ffmpeg_thumbnail.py` | 缩略图：ExifTool 内嵌预览 → FFmpeg → Pillow（HEIC 走 pillow-heif） |
| `format_dial.py` | 输出格式拨盘控件（纯 QPainter 矢量绘制，无图片素材） |
| `dial_sound.py` | 拨盘"咔哒"声：程序合成 wav + `QSoundEffect` 播放 |
| `run_log.py` | 运行日志：`latest.log` / `debug.log`（轮转）/ 按日期归档，含参数脱敏 |
| `perf_stats.py` | 运行统计：分段耗时、来源盘类型、峰值内存（在 `build_report()` 里统一收口） |
| `theme.py` | 主题 token / QSS 模板 / 颜色插值（2.8.3 从 gui 拆出来的） |
| `field_dialog.py` | 报告字段勾选：纯控件 `FieldSelector` + 弹窗包装（2.8.3 拆出来的） |
| `report_worker.py` | 后台生成报告的 worker（QThread，2.8.3 拆出来的） |
| `geo.py` | 坐标换算（WGS-84 ↔ GCJ-02）与地图链接 |
| `process_utils.py` | 共享工具：查找 exe、隐藏黑窗、UTF-8 解码、临时目录、崩溃报告 |
| `tests/` | 自动化测试（150 个） |
| `tools/make_icon.py` | 从 `assets/icon-source.png` 合成多尺寸 ico |
| `build.spec` / `build_windows.bat` | 打包配置与脚本 |
| `assets/` | 图标源图、ico、版本信息 |
| `requirements.txt` | Python 依赖清单 |

---

## 十一、这一版改了什么（相对最初版本）

**修掉的问题**

1. 子目录里同名照片会互相覆盖缩略图，导致报告里出现同一张图 —— 缩略图现在用唯一文件名
2. 竖构图和 RAW 预览被强行压成 4:3 —— 现在按真实比例放置
3. `.thumb_cache` 清理失败会导致报告根本没保存 —— 改用私有临时目录，保存与清理顺序修正
4. EXIF 方向被 FFmpeg 应用两次，竖照片反而变横 —— 改为只缩放，方向交给 FFmpeg/Pillow
5. 中文 Windows 下用 GBK 解码 ExifTool/FFmpeg 的 UTF-8 输出，抛 `UnicodeDecodeError` —— 显式按 UTF-8 解码
6. Word 表格列宽/字体不受控、表头不跨页重复、中文回落到主题字体 —— 固定列宽 + `w:eastAsia` + 表头重复
7. 损坏文件被当作“正常但没信息” —— 现在会明确列为读取失败
8. 重复代码（`external_path`、两套 `find_exiftool`）合并到 `process_utils.py`
9. FFmpeg 生成的缩略图缺少 JFIF 段时（真实相机直出的 JPEG 就会这样），Word 会把整份报告
   判为“无法识别的图片”而失败 —— 现在校验图片头部、必要时重新编码，并加了回归测试；
   单张图片插入失败也只会退化成“无预览”，不再中断整份报告

**新增**

停止按钮、打开报告/文件夹、拖拽、记住设置、字段勾选、排序与按日期分组、
7 个新字段、地图超链接、CSV/JSON、Excel 汇总表、失败清单、崩溃日志、
`--selftest` 自检、33 个自动化测试、程序图标、单文件/文件夹两种打包方式。

**性能**

EXIF 从“每张照片起一个 ExifTool 进程”改为“一次读一批”，6 张照片 0.81s → 0.14s；
缩略图改并行自适应线程数；缩略图输出 JPEG 而不是 PNG，报告体积明显变小。

---

## 十二、2.1.0 改了什么（相对 2.0.0）

**新增**

- **厂商列**：可以单独插入厂商名，不再只有“相机名称”里混着的公司全称。
  EXIF 里的 `NIKON CORPORATION` 会显示成 `Nikon`，`OLYMPUS IMAGING CORP.` 成 `Olympus`，
  覆盖尼康/佳能/索尼/富士/奥林巴斯/松下/宾得/理光/徕卡/哈苏/适马/柯达/大疆/GoPro、
  Apple/三星/华为/小米/OPPO/vivo/一加/荣耀/Google/摩托罗拉等约 50 家。
  查不到的厂商只去掉公司后缀，**不改写大小写**（免得把 `DJI` 猜成 `Dji`）。
  字段名认 `厂商` / `品牌` / `制造商` / `make` / `manufacturer` / `brand`；
  CSV/JSON 里是 `make` 键；Excel 汇总表多了一段“按厂商”统计。
  “相机名称”列也跟着变干净了（`Nikon Z 6` 而不是 `NIKON CORPORATION Z 6`）。

**修复**

1. 命令行传**相对路径**（如 `python exif_to_docx.py photos -o 报告.docx`）时，
   ExifTool 的批量结果会因为路径形式不一致而**全部匹配不上**，程序以为没读到，
   于是逐张退回 ExifRead —— 批量加速、快门数、RAW/HEIC 内嵌预览全部失效，
   焦距还会被错误解析成 `24-1mm`。现在比较前会先把路径绝对化。
2. ExifRead 把焦距写成 `[24, 1]`（分子、分母）时被当成“24 到 1mm”的焦段范围 ——
   现在按分数求值，`[24, 1, 70, 1, 28, 10, 28, 10]`（LensInfo）也能正确得出 `24-70mm`。
3. `build_windows.bat` 的几处问题：单文件版现在会设置 `EXIF_RUNTIME_TMPDIR`，
   否则打出来的包仍旧解压到 `%TEMP%`，在受限环境里会报
   `Could not create temporary directory!`；自检失败会真正报错而不是照样打印“打包完成”；
   脚本存成 GBK + `chcp 936`，修掉中文提示乱码；自检改用 `start /wait`。

**安全加固（代码自查后修掉）**

1. **CSV / Excel 公式注入（CWE-1236）**：文件名或 EXIF 字段以 `=`、`+`、`@` 开头时，
   以前会被原样写进 CSV 和 xlsx，Excel 打开就按公式执行 —— `=cmd|'/c calc'!A1`
   这类 DDE 载荷可以借此在别人机器上拉起命令。现在 CSV 会给这类字段加前导单引号，
   xlsx 强制按字符串存储（不是公式节点）。负经纬度这种正常数据不会被误加引号。
2. **控制字符导致整份报告失败**：EXIF 字段里夹带控制字符（损坏或被编辑过的文件可能有）时，
   python-docx 会抛 `ValueError`、openpyxl 会抛 `IllegalCharacterError`，
   结果是**整个报告生成失败**，而不是那一张降级。现在统一替换成 `�`（`\t \n \r` 保留）。
3. **目录 junction 循环**：递归扫描原本用 `Path.glob("**/*")`，而它不认 Windows junction
   （只认符号链接），一个指回自身的 junction 会让同一批照片被反复扫描到路径长度上限。
   现在遍历时跳过符号链接和 junction。
4. **外部工具查找顺序（CWE-426）**：以前先查 `PATH` 再找程序同目录，PATH 里的同名程序会被优先执行；
   现在随程序分发的 ExifTool / FFmpeg 优先，只有找不到时才回退 `PATH`。

---

## 十三、2.2.0 新增：PDF 输出

给报告加了 **`.pdf`** 格式：和 docx 一样是一张表、A4 横向、**表头每页重复**、页脚带页码。

**为什么加**：PDF 是通用格式——手机、平板、别人的电脑都能直接打开，不像 docx/xlsx 要求对方装 Office。
实测 40 张照片自动分成 3 页、每页表头都在；6 张照片的报告 66 KB。

**实现要点**（`pdf_report.py`）：

- reportlab 的 `SimpleDocTemplate` 流式排版，自动分页；`Table(repeatRows=1)` 让表头每页重复
- **中文字体多级回退**：微软雅黑 → 黑体 → 等线 → 宋体 → reportlab 内置 CID 字体 `STSong-Light`，
  保证任何机器都能出中文（本机命中微软雅黑）
- 列宽按 `FIELD_WIDTHS` 比例分配，和 Word / Excel 共用同一套权重
- 字段多时自动缩小字号（≤10 列 8.5pt / ≤14 列 7pt / 更多 5.8pt），避免挤爆页面
- 缩略图直接嵌入
- PDF 是固定版式：单元格长文本按列宽**截断**以保持行高整齐，不像 Word 表格那样换行撑高

**用法**：改后缀即可

```powershell
python exif_to_docx.py "C:\照片" -o 报告.pdf
```

`--selftest` 现在覆盖五种格式。新增依赖 **reportlab**（已写进 `requirements.txt`）。

**安全修复（本轮自查发现）**

1. **不可见字符伪装**：`non_empty()` 原本只清理 C0 控制字符，**双向文本控制符和零宽字符
   会原样进报告** —— `photo\u202egnp.exe` 在 Word / Excel / 编辑器里会渲染成
   `photoexe.png`（RLO 让其后的文字反向显示），肉眼分辨不出。
2. **更严重的是**：`cell_value()` 对 `name` / `folder` 两个字段**直接返回原文**，绕过了
   全部清理；而它是 docx / xlsx / csv / json / pdf 五种格式的**唯一取数入口**，
   所以文件名——攻击者最容易控制的东西——必然带着不可见字符进报告。
   （PDF 之前"碰巧"没中招：微软雅黑没有这些字形、reportlab 用 `?` 顶替了。但这是运气。）

   修法：新增 `INVISIBLE_DIRECTION_CHARS` 清理 `U+200B`、`U+202A-202E`、`U+2060`、
   `U+2066-2069`、`U+FEFF`，**保留** ZWJ / ZWNJ（emoji 序列和部分语言需要）；
   并抽出 `clean_text()` 给文件名 / 路径用（它不像 `non_empty` 那样过滤占位值、不 strip）。
   验证：恶意文件名在四种格式里残留的不可见字符全为 **0**。

3. **同时确认没有问题的**：reportlab 的 `Paragraph` 虽然按迷你 XML 解析，但所有输出都过
   `escape()`。实测在 EXIF 里塞 `<img src="file:///C:/Windows/win.ini">` 和
   `<a href="http://evil.example">` 后，PDF 的**嵌入图片数 = 0、链接数 = 0**，
   标签被当作普通文字显示。
   `summary_line`（取自已清理的 fields）、`_unreadable_reason`（固定字符串）、
   字体路径（硬编码）、缩略图路径（内部生成）也都检查过。

---

## 十四、2.3.0 新增：格式拨盘

输出格式不再从下拉框里选，而是一个**可以拨的转盘**（相机模式转盘那种感觉）：

- 五档，整圈均分、每档 72°。盘内字母借用**尼康 D5300 的模式转盘**，顺序照转盘的
  **顺时针物理排列**（从 AUTO 逆时针数是 P）：

  | 盘内字母（顺时针→） | M | A | S | P | AUTO |
  | --- | --- | --- | --- | --- | --- |
  | 输出格式 | JSON | CSV | Excel | Word | PDF |

- 深色盘体 + 径向渐变，当前档用**尼康黄**扇形高亮
- **盘面转、标记不动**（2.7.0 改成跟真相机一致）：刻度和字母印在盘面上一起转，
  那根指针**固定在左侧（9 点方向）**当"机身标记"—— D5300 的实物转盘就是缺口在左边。
  字母沿半径方向印（字顶朝盘外），所以**哪一档转到标记位置，那一档的字就是正的**
  （见第二十一节）
- **拨动时有咔哒声**（2.7.0 换成真机录音，见第二十一节）：转动经过档位是较轻的
  过档声，吸附到位是较实的咔哒声
- 四种操作方式：**拖拽旋转 / 点击档位 / 滚轮 / 方向键**（也可按数字键 1-5 直选）
- 松手一定**吸附**到最近的档位 —— 这是"多段开关"和"连续滑杆"的本质区别
- 和输出路径框**双向同步**：拨盘换档会改路径后缀，手改路径也会让拨盘跟过去

**实现要点**

| 文件 | 作用 |
| --- | --- |
| `format_dial.py` | 控件本体，纯 `QPainter` 矢量绘制，无图片素材 |
| `dial_sound.py` | 用标准库 `wave` + `array` **程序合成**咔哒声，`QSoundEffect` 播放 |
| `exif_to_docx_gui.py` | 接线：创建拨盘、后缀联动、音效开关、设置持久化 |

几个踩过的坑（都是靠截图发现的，读代码看不出来）：

1. **文字全是方块**：Qt6 起不再附带字体，实测在某些环境里它连系统字体都枚举不到
   （`QFontDatabase.families()` 返回空列表）。修法是 `resolve_ui_font()` 多级回退，
   最后一层直接把 `C:\Windows\Fonts\msyh.ttc` 注册进 Qt。
2. **黄扇形和指针指向相反方向**：`QPainter.drawPie` 按**逆时针**解释角度，而控件的
   角度是屏幕坐标下的顺时针，差一个正负号。
3. **当前档的字母看不清**：字母画在**内盘**（深色）上，而高亮扇形只在**外环**，
   所以给当前档用深色会落到深色底上。改成一律白色。
4. **输入框文字也是方块**：只给拨盘设字体不够，要在 `main()` 里设**应用级字体**
   （`app.setFont`），否则会出现"标签正常但输入框是方块"的局部失效。
5. **打包版里拨盘没声音（最隐蔽的一个）**：`build.spec` 为了瘦身把
   `PyQt6.QtMultimedia` 列进了 `excludes`，而 Qt 的插件是**运行时按需加载**的、
   静态分析看不到，PyInstaller 也不会主动收集 `plugins/multimedia/`。
   结果是 `QSoundEffect` **静默失效**——不报错，只是没声。
   修法：从 `excludes` 移除 `PyQt6.QtMultimedia`、加
   `hiddenimports=["PyQt6.QtMultimedia"]`、并用
   `collect_data_files("PyQt6", includes=["Qt6/plugins/multimedia/*"])` 显式收集插件。
   **代价**：单文件版 51.6 → 61.1 MB。**教训**：凡是"按需加载"的资源
   （插件、数据文件、字体），改了相关功能后都要**回到打包产物里验证一遍**，
   不能只看源码能不能跑。

音效可以关：界面上的"拨盘咔哒声"复选框，状态会记住。

---

## 十五、2.4.0：HEIC / HEIF 缩略图修好了

iPhone 默认拍 HEIC，而这类照片在报告里**一直显示"无预览"**——即使装了
`pillow-heif` 也没用。根因是个分类错误：

`ffmpeg_thumbnail.py` 里有一份 `RAW_PREVIEW_EXTENSIONS`，含义是"**只信相机写入的
内嵌预览**，不要交给通用解码器"（通用解码器解 RAW 常得到全黑假预览）。
问题是 `.heic` / `.heif` **也被列在了里面** —— 可 HEIC 并不是原始格式，它是标准
图像容器，装了 `pillow-heif` 就能正确解码。

后果是 `generate_thumbnail()` 走到那一步就直接 `return None`，
**永远到不了 FFmpeg / Pillow 那两条路**。两处设计互相打架：
注释写着"HEIC 需要可选依赖 pillow-heif"，代码却把它挡在门外。

**修法**

1. 把 `.heic` / `.heif` 从 `RAW_PREVIEW_EXTENSIONS` 移出，单独建 `HEIF_EXTENSIONS`
2. ExifTool 内嵌预览那一步仍然覆盖 HEIC（`RAW | HEIF`），相机写了预览就优先用
3. `generate_thumbnail()` 给 HEIC 单独一条分支：直接走 Pillow + `pillow-heif`
   （FFmpeg 能否解 HEIC 取决于编译选项，而 `pillow-heif` 装上就稳定可用）
4. `ensure_docx_compatible()` 补一次 `register_heif_support()`——
   HEIC 缩略图要在这里重新编码成 JPEG 才能嵌进 Word

`pillow-heif` 现在是**常规依赖**（不再注释掉），打包会一并带上。

**验证**：1 张 HEIC → 报告里嵌入了 `word/media/image1.jpg`（6175 字节）；
新增 3 个回归测试，全量 **81 绿**。

---

## 十六、2.5.0 运行日志（2.6.0 另有补充）

以前只有**崩溃日志**（`exif_to_docx_error.log`），正常跑完什么都不留 ——
界面上那一片处理信息关掉窗口就没了，用户来问"刚才失败了"时无从查起。

现在按 Minecraft 那套约定记三层日志：

```
%LOCALAPPDATA%\exif_to_docx\logs\
    latest.log          本次运行（INFO 及以上），每次启动重写
    debug.log           本次运行（含 DEBUG 细节），每次启动重写
    2026-10-08.log      按日期归档（追加），保留最近 14 天
```

**三个文件的分工**：

| 文件 | 为什么需要它 |
| --- | --- |
| `latest.log` | 永远只有**当前这次**运行，不会被历史淹没——看"刚出的问题"最省事 |
| `debug.log` | 默认就开着。用户报障时**不需要**"先开调试模式再复现一遍" |
| `<日期>.log` | 回溯"上周三那次到底怎么了" |

**实现要点**（`run_log.py`）

- 三类记录都走标准库 `logging`，各自一个 `FileHandler`；`latest`/`debug` 用 `mode="w"`，日期文件用 `mode="a"`
- **幂等**：重复 `setup_logging()` 会先摘掉旧 handler。否则一条日志会被写好几遍
- **失败绝不影响主流程**：日志目录建不出来就返回 `None`，报告照常生成
- 启动时清理超过 14 天的日期归档，避免无限增长
- **界面同步落盘**：GUI 新增 `append_log()`，日志区里出现的每一行同时写进文件
- 界面加了 **"打开日志"** 按钮，直接跳到日志目录

**命令行**：`--quiet` 时日志仍照常写文件，只是不往 stderr 重复输出。

**测试**：新增 8 个用例（三文件齐全、DEBUG 只进 debug.log、幂等性、
latest 每次重写、日期文件追加、清理旧归档、目录不可用不抛异常、tail 读取），
全量 **89 绿**。

### 2.6.0 补充：跟 Minecraft 学了三招

翻了一遍真实的 `.minecraft\logs`（812 个文件、146 MB）当参考，挑出三条值得抄的：

**① 崩溃报告每次一个文件**

Minecraft 用的是 `crash-reports\crash-2026-04-21_16.13.48-client.txt`。我原来
把所有崩溃**追加**到 `exif_to_docx_error.log` 一个文件里 —— 崩几次之后分不清
哪段是哪次，也没法单独删掉某一次。现在改成：

```
%LOCALAPPDATA%\exif_to_docx\crash-reports\
    crash-2026-10-08_22.47.57.txt
```

文件名里的**冒号换成点**（Windows 不允许 `:`），只保留最近 20 份。

**② `debug.log` 轮转**

Minecraft 保留 `debug-1.log.gz` 到 `debug-5.log.gz`。我原来是每次启动直接重写
`debug.log` —— 意味着**上一次的调试信息永久丢失**。而用户报障的典型场景恰恰是
"上次那样操作就出错了，这次重现不出来"，这时候上一次的 debug 日志就是唯一线索。

现在重写前会依次后移：`debug.log` → `debug.1.log` → … → `debug.5.log`（超出删除）。

**③ 凭证脱敏（这条最关键）**

Minecraft 的启动参数里，`--accessToken` 被打成 `????????`，但 `--username`
照常显示 —— 取舍很准：认得出是谁，但拿不到凭证。

我原来把完整命令行原样写进日志。现在这工具还不吃密钥，**但哪天支持云端/API，
`--api-key` 就会落进日志，而用户报障时很可能直接把日志发出来**。所以加了
`run_log.redact()`：

```
--api-key sk-abc123456789   →  --api-key ********
['--api-key', 'sk-xxx']     →  ['--api-key', '********']     （list 的 repr）
https://host/path?key=abc   →  https://host/path?key=********（URL query）
F:\exif to docx\photos      →  不变（不误伤路径）
--fields 文件名,厂商         →  不变
```

**测试**：新增 9 个用例（脱敏各写法 + 不误伤路径、轮转份数与顺序、
崩溃报告独立文件/脱敏/清理），全量 **98 绿**。

## 十七、2.7.0：运行统计（外加删掉三处多余的磁盘调用）

### 起因：一台 2014 年的 Surface Pro 3

用户拿微软 Surface Pro 3（i3-4020Y 双核 1.5GHz / 4GB 内存 / 64GB SSD）跑这个
程序测性能：**928 张照片，12 分 32 秒**。而日志里只有“每张照片一行”的进度 ——
看不出时间花在哪一段，只能靠推理。这就是要补的东西。

同一份报告在本机（6 张照片）只要 0.4 秒。照片数放大 150 倍、耗时放大近 1900 倍，
说明开销**基本与文件数成正比**，而不是与像素数成正比；那类开销就是路径解析、
`stat`、逐个文件的系统调用。这台机器上单次文件系统调用约 0.1 秒（机械硬盘级别的
延迟），几百次就是分钟级。

### 补上的统计

新建 `perf_stats.py`，报告完成后往日志里写五行：

```
运行统计：6 张 / 1.4 MB，来源 F:\（本地磁盘），缩略图并发 6 线程
  读取信息：0.2 秒（ExifTool 1 块命中 6 张 0.2 秒；ExifRead 回退 0 张 0.0 秒）
  生成缩略图：0.1 秒（6 张）
  写入报告：0.1 秒
  合计：0.4 秒，峰值内存 44 MB，系统可用 11939 MB / 共 31898 MB
```

（Surface Pro 3 上那一次的读取段和写入段都是分钟级 —— 752 秒里约 500 秒花在
“读取信息”、约 197 秒花在“写入报告”。）

各项的用处：

- **分段耗时**：读取信息 / 生成缩略图 / 写入报告三段。写入段是“总时长 − 另外
  两段”倒推的，所以三段相加**正好等于**总时长（有用例守住这一点）；
- **ExifTool 分块命中数与 ExifRead 回退数**：回退多说明批量读取没生效（通常是
  路径没对齐），这是以前最难从日志里看出来的问题；
- **来源盘类型**：`GetDriveTypeW`，可移动磁盘与网络驱动器是慢盘的头号嫌疑；
- **峰值内存 + 系统可用内存**：`GetProcessMemoryInfo` / `GlobalMemoryStatusEx`，
  4GB 机器上“峰值多少”和“还剩多少”同样重要。

统计在 `build_report()` 里统一收口，五种输出格式都自动带上；CLI 写进
`latest.log`，GUI 同时在日志区显示。所有取值失败时返回空值，**绝不让统计影响
报告生成**。

### 顺手删掉三处多余的磁盘调用

分析日志时在代码里找到三处“同一件事做两遍”：

1. `collect_fields()` 里有一行
   `lookup = {_normalize_path(photo): photo for photo in photos}` ——
   **算完从来没有被用过**，纯粹浪费（每张照片一次 `resolve()`）；
2. 查表时又一次 `_normalize_path(photo)`，而 `extract_with_exiftool_chunk()`
   内部还第三次 `Path(photo).resolve()` —— 每张照片**三次路径解析**。现在只算
   一次（`_absolute_paths()`），ExifTool 参数与查表共用；ExifTool 回传的
   `SourceFile` 改用轻量的 `_path_key()`（只折叠大小写和分隔符，不再解析路径）；
3. `_iter_photo_paths()` 里的 `candidate.is_file()` 又是一次 `stat` —— 而
   `os.walk()` 返回的 `filenames` 本来就只有非目录项。改成 `os.scandir()` 递归，
   用 `DirEntry` 在枚举目录时就拿到的类型信息，**每张照片省一次系统调用**。

在这台机器上，三项合计每张照片约 4 次系统调用、928 张就是 **6 分钟量级**。

### 顺带留下的约定

- 新增 `log\<设备名>\` 目录约定：跨设备测性能的日志集中放这里；
- ~~新增项目级 `AGENTS.md`~~ —— **该文件已于 2026-10-10 删除**（原因见第十八节）。
  它当年记下的这几条开发机坑位保留在这里，别再弄丢了：PowerShell 是 **5.1** 不是 pwsh 7、
  直接调 `python` 有时解析不到（要用绝对路径）、`2>&1` 抓不到 Python 的 traceback
  （先重定向到文件再读）、控件的视觉问题**只能靠截图发现**（读代码看不出来）。

**测试**：新增 6 个用例（统计被填充、三段相加等于总时长、缩略图未启用时的措辞、
统计文本覆盖每个阶段、取不到内存信息也不抛异常、扫描不把目录当照片）。

另外补了 2 个用例盯住**拨盘音效的临时目录复用**：原先 `dial_sound` 用的是
`tempfile.mkdtemp()` —— 它只创建、不清理，于是每跑一次 GUI 测试（每构造一次
`DialSound`）就往 `%TEMP%` 里留一个 `exif_dial_sound_xxxx`，**实测攒了 87 个**。
改成按进程 PID 复用同一个目录，并注册 `atexit` 在退出时删掉。

全量 **106 绿**。

## 十八、2.7.0 打包与依赖清理（2026-10-10）

### 打包时抓到两个疏漏

1. **`assets/version_info.txt` 还停在 2.6.0.0** —— 上一版把 `APP_VERSION` 改成 2.7.0
   时漏了这个文件。它是 PyInstaller 的 `--version-file`，后果是 **exe 的右键属性里显示
   2.6.0.0**，跟程序标题栏的 2.7.0 对不上。已同步到 2.7.0.0。
2. **`tests/test_logging.py` 泄漏文件句柄** —— `tearDown` 里直接
   `.handlers.clear()`，绕过了 `close()`。`FileHandler` 不关就一直占着句柄，
   每轮测试报 5 条 `ResourceWarning: unclosed file`，Windows 上还会让临时目录偶发删不掉。
   加了个 `_detach_handlers()` 走 remove + close，警告归零。

### 构建日志里为什么冒出 torch / ultralytics / cv2

PyInstaller 的日志里出现了 `hook-torch.py`、`hook-cv2.py`、`hook-ultralytics.py`、
`hook-torchvision.py`。这几样跟本项目毫无关系，而 torch 是 GB 级的，看着很吓人。

查下来是这样：**这台机器的 Python 环境里装着一整套 OCR 工具链** ——
`cnocr`、`cnstd`、`easyocr`、`rapidocr`，以及它们拖来的 `torch` / `torchvision` /
`opencv` / `pytorch-lightning` / `torchmetrics`，装于 2026-06-05。其中
**`cnstd`（中文场景文字检测）依赖 `ultralytics`**，这就是它出现在依赖图里的原因。

PyInstaller 的 hook 会调用 `collect_submodules()`，那是**真的去 import 这些包**来枚举
子模块（日志里能看到它在跑 `torch.distributed`，还报了 DeprecationWarning），
于是整棵依赖树被走了一遍。

**但项目本身从没碰过它们。** import 全部项目模块后，`sys.modules` 里只有 `numpy`
（还是间接被拉进来的）；而项目用到的 7 个包，没有一个是依赖它们的：

| 项目依赖 | 它依赖什么 |
| --- | --- |
| `pillow-heif` | `pillow>=11.1.0` |
| `python-docx` | `lxml`、`typing_extensions` |
| `openpyxl` | `et-xmlfile` |
| `reportlab` | `pillow`、`charset-normalizer` |
| `PyQt6` | `PyQt6-sip`、`PyQt6-Qt6` |
| `Pillow` / `ExifRead` | （无） |

**实际危害只有一样：白烧构建时间。** 包里只漏进一个 37 KB 的
`torchvision-0.27.0.dist-info\` 元数据残渣。

### 两手处理

**一、`build.spec` 的 `excludes` 里加上** `torch` / `torchvision` / `torchaudio` /
`ultralytics` / `cv2` / `opencv`。就算以后环境里再有这些东西，也不会被卷进来。

**二、把环境里那套用不上的卸掉**（用户确认是"之前闲的没事装的"）：**16 个包、约 700 MB** ——
`torch` 498 MB、`opencv-python` + `opencv-python-headless` 109 MB、`scikit-image` 23 MB、
`rapidocr` 17 MB、`easyocr` 15 MB、`torchvision` 14 MB，以及 `huggingface-hub` /
`onnx` / `ultralytics` / `ultralytics-thop` / `torchmetrics` / `pytorch-lightning` /
`lightning-utilities` / `cnstd` / `cnocr`。
`numpy` / `pandas` / `scipy` / `matplotlib` / `seaborn` **特意留着** ——
通用科学计算工具，而且 `numpy` 还被 13 个包依赖着。

卸载前后都验过：`pip check` → `No broken requirements found`；项目测试 → **106 全绿**。
包清单备份在 `C:\Users\18329\pip-freeze-backup-20261010.txt`（134 个包），
真要装回去照着跑一遍即可。

### 效果

| | 构建耗时 | 体积 | 文件数 |
| --- | --- | --- | --- |
| onedir | 172 s → **47 s** | 213.29 → **210.19 MB** | 1849 → **1795** |
| onefile | 144 s → **45 s** | 67.41 → **65.97 MB** | 359 → **305** |

构建快了约 **3.6 倍**，两个产物各少 54 个文件。

### 教训：拿子串匹配验证关键资源不可靠

单文件版没有 `_internal` 目录可查，我是直接读 exe 内部归档来验的。第一遍用了过滤条件
`'qtmultimedia.dll' in name` —— 屏幕上**一个都没有**，差一点就得出"QtMultimedia 没打进包"
的结论。真实文件名是 `qt6multimedia.dll`，中间多个 `6`，而且 `.pyd` 也没覆盖到。
换成宽松条件重查，四个文件一个不少。

**验关键文件要用目录名，或者直接拿完整清单对比，别用想当然的子串。**

## 十九、那个"每次系统调用 0.1 秒"的谜底（2026-10-10）

第十七节留了个悬念：Surface Pro 3 上 928 张照片跑 752 秒，推算下来**每次文件系统调用
约 0.1 秒** —— 可那是一台 64GB **SSD** 的机器，不该这么慢。当时的结论停在"慢盘"，
没找到根源。

现在找到了：**照片根本不在 SSD 上，在一块 USB 硬盘盒里的机械硬盘上。**

### 那块盘

`WDC WD5000AAKX-001CA0`（WD Blue 500GB，2010～2012 年前后的型号），透过 USB 桥接芯片
外接。在开发机上它是 **H 盘**；项目本身在 **F 盘**（`WDC WDS500G2B0C` = WD Blue
SN550 500GB NVMe）。

### 0.1 秒是怎么攒出来的

| 来源 | 量级 |
| --- | --- |
| 机械盘随机寻道（7200 RPM，随机 4K 约 100–200 IOPS） | 5–10 ms |
| USB 桥接：SATA 命令翻译成 USB 批量传输 | +3–10 ms（SATA 直连只要 1 ms 量级） |
| 偶尔摸到坏道，固件重试 | 偶发数百 ms |

单次 I/O 就这么被抬到 0.1 秒。**这不是程序写得烂，是物理极限。**

至于"为什么台式机上没看出来"：这台是 Ryzen 7 9700X（8 核 16 线程），
它能在等 I/O 的间隙把 CPU 的活干完；i3-4020Y 是 2013 年的双核 1.5GHz 15W 低压 U，
只能干等。**同一个瓶颈，在有余量的机器上被吸收，在没有余量的机器上原形毕露。**

### 从 CrystalDiskInfo 读到的 SMART

`C:\Program Files\CrystalDiskInfo\Smart\` 下已经存着这台机器所有盘的历史快照：
`Smart.ini` 是完整属性表，`05.csv` / `C5.csv` 等是趋势曲线。读出来是这样：

| 属性 | H 盘（USB 机械） | F 盘（NVMe SSD） |
| --- | --- | --- |
| HealthStatus | **2**（另外 6 块盘都是 1） | 1 |
| 05 重映射扇区数 | **13** | 12 |
| C5 待映射扇区数 | **0** | — |
| C6 无法修正扇区 | **0** | — |
| `00` Critical Warning | — | 0 |
| `0D` 介质与数据完整性错误 | — | 0 |
| 温度 | 29°C | 39°C（峰值 42°C） |
| Life（剩余寿命） | — | **88（七个月 0 变化）** |

**H 盘：有旧伤，但当前稳定。** 13 个扇区被固件重映射过（说明历史上确实出过坏道），
但**待映射 0、无法修正 0**；而且 8 月 3 日和 10 月 5 日两次快照都是 13 ——
**两个月零增长**。它的 HealthStatus 是 7 块盘里唯一的 2。

**F 盘：很健康。** NVMe 的四项错误计数（`00` / `0C` / `0D` / `0E`）全是 0，
`Life=88` 七个月一动不动。顺带记一笔：**NVMe 没有"重映射扇区"这个概念**，
`ReallocatedSectorsCount=12` 是 CrystalDiskInfo 为了界面统一做的字段映射，
真正的介质错误计数（`0D`）是 0。

### 由此得出的做法

- **别再拿那块 USB 机械盘当工作盘** —— 照片先拷到本地 SSD 再跑，能直接消掉绝大部分
  卡顿，一行代码都不用改；
- **备份照做，但不必恐慌**：13 个重映射说明它消耗过备用扇区，但当前没有活跃坏道、
  也没有扩散迹象；
- **盯两个数**：`C5 待映射` 一旦 > 0，或者 `05 重映射` 继续往上走，那就是该换盘的信号；
- **C7（UDMA CRC 错误）如果开始涨，先换 USB 线** —— 那多半是线材或桥接芯片的问题，
  不是盘的问题。

### 一条盲区，以及它后来怎么被补上的（2.8.2）

`perf_stats.describe_drive()` 当初用的是 `GetDriveTypeW`，而 **USB 硬盘盒里的硬盘返回
`DRIVE_FIXED`**（只有 U 盘才返回 `DRIVE_REMOVABLE`），所以日志里写的是"本地磁盘" ——
跟内置 NVMe 一模一样的说法。这次"一直没看出是这块盘在拖累"，盲区就在这里。

**2.8.2 已经补上**：现在会打开卷句柄读 `BusType` 与设备型号，日志变成

```
运行统计：928 张 / 1.2 GB，来源 H:\（USB 外接 · WDC WD5000AAKX-001CA0），缩略图并发 8 线程
```

做法与实测结论见第二十四节第 6 小节；要点是**普通权限（非管理员）也能读** ——
卷句柄用 `dwDesiredAccess=0` 打开即可（用 `GENERIC_READ` 反而会被系统拒掉）。

## 二十、2.7.0 收尾：ExifTool 进包，只留单文件版（2026-10-10 深夜）

用户决定**放弃 onedir，只保留单文件版**，并且要求 ExifTool 也打进包里 ——
这样分发时才是真的一个文件。顺带固定打包输出到 `dist\`、解压继续规避 `%TEMP%`。

### 改了什么

- **`build.spec` 默认单文件**（`EXIF_BUILD_ONEFILE` 默认 `1`，要 onedir 就设 `0`）；
  `runtime_tmpdir` 默认 `"."`（解压到 exe 所在目录，规避 `%TEMP%`）；
- **ExifTool 随包分发**：`datas` 里加入 `vendor/exiftool/exiftool.exe` 和
  `vendor/exiftool/exiftool_files\`；
- **源文件搬到 `vendor\exiftool\`**：原先 ExifTool 是放在 `dist\` 里的，而 `dist\` 是
  产物目录 —— 哪天清理 dist 就会把源一起清掉（那天差一点真发生）。现在源在 `vendor\`、
  产物在 `dist\`，各归各位；
- **`build_windows.bat` 默认单文件**，去掉了"复制 ExifTool 到打包结果旁边"那一步
  （用不着了），顺手把里面一处 `del /q` 改成改名（遵守"删除送回收站"的纪律）；
- **`process_utils._LOCAL_SUBDIRECTORIES` 加上 `vendor\exiftool`** —— 源码运行和测试
  也得能找到 ExifTool。原先它只在 `dist\` 里找，而 `dist\` 是产物目录；清理 dist 之后
  源码环境立刻找不到 ExifTool，HEIC 那个用例直接摔在 ExifRead 的解析断言上
  （`exifread/core/heic.py` 的 `assert ... == b"Exif\x00\x00"`）。这个坑当天就踩了一次。

产物 **78.04 MB**，比原来的 66 MB 多 12 MB —— 44.5 MB 的 ExifTool 压缩后大约就是这个量。

### 踩到的坑：PyInstaller 把 Perl 的 DLL 收到了根目录

第一版打出来，程序能启动、自检也能过，但**所有照片都回退到 ExifRead**，运行统计写着：

```
读取信息：0.1 秒（ExifTool 1 块命中 0 张 0.1 秒；ExifRead 回退 6 张 0.0 秒）
```

ExifTool 明明被找到了（日志里路径正确，指向 `_MEI…\exiftool.exe`），却一张都没读到。

**排查过程**（每一步都排除了一个想当然的猜测，值得记下来）：

1. `exif_core.py` 里失败是**静默 `return {}`** 的 —— 什么都看不到。**先补上日志**，
   才拿到真正的原因：
   ```
   returncode=255，stderr=Can't locate strict.pm in @INC (you may need to install
   the strict module) (@INC contains:) at …\exiftool_files\exiftool.pl line 10.
   ```
   **`@INC contains:` 是空的** —— Perl 的模块搜索路径压根没设起来；
2. 怀疑解压不完整 → 启动 GUI 把 `_MEI` 目录整个复制出来，发现文件**齐全**，
   `lib\strict.pm` 在，直接跑 `perl.exe` 拿到的 `@INC` 也**正确**；
3. 对比哈希 → `exiftool.exe` 和 `exiftool.pl` 与源文件**逐字节相同**；
4. 把解压目录里的 exiftool 单独抽到干净目录 → **能跑**。说明问题出在 `_MEI` 根目录
   **多出来的东西**上；
5. 三步对照定位：干净目录 `13.59` ✓ → 往里放一份 `perl532.dll` → **报错** ✗ →
   移走 → `13.59` ✓。

**根因**：PyInstaller 看到 `datas` 里有个 `exiftool.exe`，就顺手分析了它的依赖，把
`perl532.dll` / `libgcc_s_seh-1.dll` / `libstdc++-6.dll` / `libwinpthread-1.dll` 也收进了
`_MEIPASS` **根目录**（重名的还加了哈希后缀，如 `libgcc_s_seh-1-7579db3c….dll`）。

而 `perl.exe` 其实在 `exiftool_files\` 里，**旁边就有正确的那一份** —— 但根目录那份会被
抢先加载，由它推导出的 Perl 库路径是错的，于是 `@INC` 变成空的。

**修法**：在 spec 里过滤 `a.binaries`，把**根目录**的那几份摘掉。

```python
def _is_exiftool_runtime_dll(entry) -> bool:
    dest = str(entry[0]).replace("/", "\\")
    if "\\" in dest:            # exiftool_files\ 里的必须留着
        return False
    base = re.sub(r"-[0-9a-f]{16,}(?=\.dll$)", "", dest.lower())
    return base in _EXIFTOOL_RUNTIME_DLLS
```

**第一次还修错了**：用 `Path(dest).name` 判断，把目录信息丢了，于是
`exiftool_files\perl532.dll` 也被删掉 —— launcher 立刻报
`Could not find …\exiftool_files\perl5*.dll`。
**判断"在不在子目录里"必须看完整路径，不能用 `Path(...).name`。**

修好后运行统计变成：

```
读取信息：0.4 秒（ExifTool 1 块命中 6 张 0.4 秒；ExifRead 回退 0 张 0.0 秒）
```

### 顺带补上的一个缺陷

`extract_with_exiftool_chunk()` 原本失败时**静默 `return {}`** ——
"ExifTool 没起来""返回码非零""输出为空"三种情况在日志里长得一模一样。
现在会明确写进 `debug.log`（含 returncode、stdout 字节数、stderr 前 400 字）。

**没有这行日志，这次的坑至少要多花一倍时间。**

### 最终验证

把 exe 单独复制到一个**只有它一个文件**的干净目录，跑一次报告：

```
退出码: 0
ExifTool：C:\Users\…\Temp\exif_single_test\_MEI64762\exiftool.exe
读取信息：0.4 秒（ExifTool 1 块命中 6 张 0.4 秒；ExifRead 回退 0 张 0.0 秒）
```

跑完目录里只剩 exe 和生成的报告，`_MEI` 已自动清理。**这才叫单文件。**

`dist\` 现在的内容：

```
dist\
  exif_to_docx.exe      78.04 MB   ← 唯一的产物
```

## 二十一、2.7.0 收尾之二：档位换成相机档、音效换成真机录音（2026-10-12）

用户提了两件事：拨盘上的字母要**像相机模式转盘**（P / S / A / M / AUTO），
以及**音效换成他自己拿 iPhone 录的 D5300 转盘声**。

### 档位映射

> ⚠️ **本节结论已被推翻**（2026-10-12 修正）：当时把顺序排反了，
> 正确顺序见下面的「更正」，也见第二十四节第 5 小节。

| 盘内字母（顺时针→） | M | A | S | P | AUTO |
| --- | --- | --- | --- | --- | --- |
| 输出格式 | JSON | CSV | Excel | Word | PDF |

**顺序是照真机顺时针排的**，不是随便定的。用户对着真机验证过：

- 从 **AUTO 逆时针**拨 → **P**（等价于 `P → AUTO` 是顺时针）
- 从 **AUTO 顺时针**拨 → 自动（闪光灯关闭）〔不在我们这 5 档里〕

因为 `P S A M` 在盘上是**逆时针**排列的，所以顺时针排过来就是 `M → A → S → P → AUTO`。
说明书「模式拨盘」那页的示意图也一致（AUTO 在左，顺时针依次 M、A、S、P）。

> **一开始我把顺序排反了**（写成 AUTO → P → S → A → M），是用户对着真机纠正的。
> 改法就是把这 5 项在 `DIAL_FORMATS` 里倒过来 —— 数组下标递增 = 顺时针，
> 所以**数组顺序必须等于顺时针物理顺序**。
>
> 连带的两个坑：默认档位不能再写 `self._index = 0`（那会变成 M），
> 改成查找 `AUTO` 的下标；测试里 4 处断言也要跟着更新。

#### 更正（2026-10-12，依据用户拍的真机照片）

上面这段**整体是反的**。错因是拿说明书那张"解释模式分类"的示意图当了依据 ——
那张图只是四个方框指向圆盘不同区域，并不反映真实排布。

用户拍了一张真机顶视图（项目根目录 `IMG_4981.JPG`），照片里一眼可辨：

- **AUTO 在盘面正下方**（6 点方向，带绿色相机图标）；
- 从 AUTO **顺时针**依次是 **P → S → A → M**，再往上才是
  EFFECTS / 闪光灯禁止自动 / SCENE（这三档本项目不用）。

所以正确顺序是 **`AUTO → P → S → A → M`**（对到输出格式：PDF → Word → Excel → CSV → JSON），
`DIAL_FORMATS` **又一次被倒了过来**（2.8.1 修正）。教训：
**说明书示意图 ≠ 实物依据，实物照片才是。**

改这个顺序连带要动的地方（这次又踩了一遍，全靠测试守住）：

1. `format_dial.py` 的 `DIAL_FORMATS` 本身；
2. `tests/test_gui.py` 里 **4 处硬编码断言** —— `test_five_formats_in_order` /
   `test_commit_wraps_around` / `test_signal_only_on_real_change` /
   `test_keyboard_switching`（它们的写死值是"下标 → 后缀"的映射，顺序一变全错）；
3. 实验目录里那两份"刻意跟主项目保持一致"的副本：
   `experiments\pywebview_shell\app.py` 的 `_FALLBACK_FORMATS` 和 `web\app.js` 的 `DEMO_FORMATS`。

好在**默认档位是按字母查 `AUTO` 的下标**（`next(... if item[0] == "AUTO")`），
不是写死 0 或 4，所以那一处不用动 —— 当初为这个改法留的余地这回真派上用场了。

### 盘面转，而不是指针转

原来是指针转、盘面不动。真相机正好相反：**盘面转，机身上有个固定标记**。现在照做：

```python
MARK_ANGLE = 180.0                # 机身标记固定在**左侧**（9 点方向）
spin = MARK_ANGLE - self._angle   # 把当前档转到标记位置
painter.rotate(spin)              # 刻度和字母整块盘面一起转
```

指针角度写死 `MARK_ANGLE`，不再跟着档位跑 —— 盘面转到位，当前档永远落在那里。

> **标记为什么在左边**：一开始按"指针在上方"做的，用户对着真机指出不对。
> 翻说明书「模式拨盘」那页的实物图确认了 —— **缺口（标记）画在 `AUTO` 的左边**。
> 那张图是说明书 PDF 第 25 页（书内第 3 页），渲染出来放大就能看到。

**关键细节：字母必须沿半径方向印**（字顶朝盘外），不能水平正立地跟着盘面转 ——
否则转到标记位置的那个字是歪的。做法是画每个字之前先 `translate` 到它的位置，
再 `rotate(angle - MARK_ANGLE)`：

```
最终朝向 = spin + (angle - MARK_ANGLE)
         = (MARK_ANGLE - angle) + (angle - MARK_ANGLE) = 0      ← 恒为正立
```

改完之后，每个档位转到标记位置时那个字母正好是正的，其余字母像相机一样沿圆周印着。

### 音效：iPhone 录音 → ffmpeg 裁成两声

源文件是 `模式拨盘 iPhone录制版.m4a`（1.024 秒，ALAC 48kHz 立体声），
用户用 iPhone 粗剪过。先用 ffmpeg 找出有声的那一段：

```powershell
ffmpeg -i 源.m4a -af "silencedetect=noise=-35dB:d=0.03" -f null -
# 0~0.525 静音 / 0.525~0.634 有声 / 0.634~1.0 静音  → 就一声咔哒
```

然后裁出两声：

```powershell
# 吸附声：150ms，增益 +16.5dB（原始峰值只有 -19.6 dBFS，太轻）
ffmpeg -ss 0.513 -t 0.150 -i 源.m4a -af "volume=6.7,afade=t=in:st=0:d=0.002,afade=t=out:st=0.120:d=0.030" -ac 1 -ar 44100 -c:a pcm_s16le assets/dial_detent.wav

# 过档声：同一段取前 22ms，高通 600Hz 让它更脆，压到 -8.8 dBFS
ffmpeg -ss 0.5135 -t 0.022 -i 源.m4a -af "highpass=f=600,volume=5.5,afade=t=in:st=0:d=0.0008,afade=t=out:st=0.008:d=0.013" -ac 1 -ar 44100 -c:a pcm_s16le assets/dial_pass.wav
```

峰值：吸附 **-2.2 dBFS**（150 ms）、过档 **-8.8 dBFS**（22 ms）—— 过档声低 6.6 dB，
转快时听得见但不会喧宾夺主。

**录音里 50 ms 处那个二次峰特意保留着**（转盘的第二声 / 房间回响），比合成音有质感。

### 录音只当"音源"，不当"唯一素材"

`dial_sound.py` 改成**优先用 `assets/dial_*.wav`，找不到才回退到程序合成**。
查找走 `process_utils.search_directories()`（跟图标同一套逻辑），所以源码运行和
打包运行都能命中 —— 万一哪天 `assets/` 里少了文件，拨盘也不会哑掉。

顺带给 `DialSound` 补了日志：**构造失败、以及实际用了哪种音源，都会写进 `debug.log`**。
打包版"拨盘不响"曾经是彻头彻尾的静默失败（就是 `QtMultimedia` 被 excludes 掉那回），
跟 ExifTool 那个坑一模一样 —— 当时要是有这行日志，能省一半排查时间。

**测试**：4 处断言写死了旧的档位顺序，已更新；并额外守住"盘内字母必须是
AUTO / P / S / A / M"。**106 全绿。**

## 二十二、内存占用实测：这个项目不吃内存（2026-10-12）

起因是用户想看看内存占用，考虑为此装 Visual Studio 的性能分析器。实测下来结论很明确：
**没必要装。**

### 怎么测的

用**硬链接**造了 300 张和 1000 张的测试集（同盘硬链接，不额外占空间），
跑报告的同时每 100 ms 采一次进程的 `WorkingSetSize`：

| 规模 | 耗时 | 起始 | 峰值 | 结束 |
| --- | --- | --- | --- | --- |
| 300 张 | 6.9 s | 16 MB | 57 MB | 57 MB |
| 1000 张 | 20.4 s | 18 MB | **68 MB** | 67 MB |

**照片数翻了 3.3 倍，内存只涨 11 MB。** 曲线从 52 MB 缓慢爬到 59 MB，到第 19 秒
才跳到 68 MB —— 那正是"写入报告"阶段，python-docx 在把 1000 张缩略图打包进 docx。
**没有泄漏、没有堆积**，说明缩略图是生成后立刻写进文档的，不在内存里攒着。

### 那 61 MB 基础开销花在哪

| 导入 | 累计 | 增量 |
| --- | --- | --- |
| Python 解释器启动 | 19.7 MB | — |
| `PIL.Image` | 22.7 MB | +3.0 |
| `exifread` | 23.8 MB | +1.1 |
| `docx` | 31.9 MB | +8.1 |
| `openpyxl` | 46.9 MB | **+14.9** |
| `reportlab.pdfgen` | 46.9 MB | +0.0（延迟加载） |
| `PyQt6.QtWidgets` | 57.2 MB | +10.3 |
| `PyQt6.QtMultimedia` | 59.4 MB | +2.2 |
| `pillow_heif` | 61.4 MB | +1.9 |

**内存几乎全是"导入库"的固定开销，跟处理多少张照片无关。** 按每张约 18 KB 外推，
一万张也就 230 MB 上下 —— 在 32 GB 的机器上完全不值一提。

### 顺带确认：`perf_stats` 报的是真峰值

`memory_usage_mb()` 返回 `(WorkingSetSize, PeakWorkingSetSize)`，`fill_memory()`
取的是**第二个**（内核记录的精确峰值）。所以日志里那句"峰值内存 72 MB"比我
100 ms 采样到的 68 MB 更准 —— 采样会漏掉瞬时尖峰。

### 一个看见了但没动的点

`openpyxl` 独占 **14.9 MB**，却只在输出 Excel 时才用得到。改成按需导入（挪进
`xlsx_report.py` 内部）能省下它和一点启动时间。**但 15 MB 对这台机器收益太小，
不值得为它改代码** —— 记在这里，将来真需要再说。

### 由此推开：这个项目该用什么工具

- **CPU 时间**：干净，没什么可分析的
- **内存**：见上，更没什么可分析的
- **真正的瓶颈永远是磁盘 I/O** —— 那要用 Process Monitor（看每一次文件调用），
  而不是 Visual Studio 的性能分析器（那是给 .NET / C++ 解决 CPU 热点和内存泄漏的）

## 二十三、界面换 WinUI 3 风格 + 深浅两套主题（2026-10-12）

功能早就够了，但界面一直是"功能都有、美观垃圾桶"的自嘲状态。用户对比了
**WinUI 3 Gallery**（微软官方示例库）之后决定：**先做静态改造，动效以后再说**。

### 怎么"看"到 WinUI 3 Gallery 的

它是 Store 应用（`Microsoft.WinUI3ControlsGallery`），值得记一笔的是**怎么把它的每一页
自动截下来**：

1. **`AppId` 要从清单读**：`(Get-AppxPackage <名字> | Get-AppxPackageManifest).Package.Applications.Application.Id`
   —— 别猜 `App`，也别用 `$apps[0]`（那是 XML 节点，`[0]` 索引的是子元素，会取到空）
2. **启动**：`explorer.exe "shell:appsFolder\<PackageFamily>!<AppId>"`（比 `Start-Process` 稳）
3. **截窗口而不是截桌面**：`PrintWindow` + **`PW_RENDERFULLCONTENT (2)`** ——
   这个标志对 WinUI 3 是**必须**的，不加会截出黑图
4. **遍历**：UIA 枚举 `ListItem`，用 `ClassName == 'Microsoft.UI.Xaml.Controls.NavigationViewItem'`
   区分导航项和内容卡片，**跳掉带 `ExpandCollapsePattern` 的**（那是分组标题，点它只会折叠），
   剩下 124 页逐个 `ScrollIntoView()` + `Select()` + 截图

图片留在 `output/winui3_gallery/pages/`（124 张，约 30 MB）。

### 从 Gallery 读到的三条规范

| 维度 | WinUI 3 的做法 |
| --- | --- |
| **配色** | **语义化**（`Text/Primary`、`Secondary`、`Tertiary`、`Disabled`），配 Brush 资源名；层次靠灰度，不靠色相 |
| **材质** | 分三层：Mica（不透明，采样壁纸，**性能好**）/ Mica Alt / Desktop Acrylic（半透明实时模糊，**性能差**）。要求 Win 11 build 22000+ |
| **动效** | **隐式过渡** —— 属性一变，动画自动发生。**这正是 Qt 的短板**：QSS 没有 `transition`，每条都得手写 `QPropertyAnimation` |

### 静态改造做了什么

**配色**（`THEME_LIGHT` / `THEME_DARK` 两张 token 表 + 一个 `build_style_sheet()`）：

- 窗口底从 `#f5f7fb`（偏蓝的"工程灰"）改成 **`#F3F3F3`**（中性灰）——原来那套是通用后台管理系统的味道
- 卡片圆角 14px → **8px**，按钮圆角 8px → **4px**（WinUI 的规矩：控件圆角比容器小）
- **输入框改成下划线式**（浅填充 + 底部强调线，聚焦变 accent 并加粗）——整套样式里最有辨识度的一处
- 进度条 10px → **4px**
- accent 从"工程师蓝" `#2563eb` 换成 WinUI 的 **`#005FB8`**

**布局**：一张卡拆成**三张**（文件 / 输出格式 / 选项）。

- 原来从"输入"到"选项"全挤在一张卡里，找东西只能读标签
- "输出格式"那块原来拨盘右边三行字**顶对齐**、下面拖一大片空白 → 改成**相对拨盘垂直居中**，
  并把「当前格式」提成 15pt 加粗大字
- "选项"行统一 `AlignVCenter`（原来标签和复选框基线不齐）

### 深浅模式

**两条必须遵守的规矩**（不遵守会很难看）：

1. **深色下 accent 要变亮，而且文字从白改黑** —— 深色背景上继续用 `#005FB8`，按钮会整个陷进背景；
   亮蓝配白字又晃眼。所以 accent `#005FB8` → **`#60CDFF`**，`on_accent` 白 → **黑**
2. **拨盘要单独适配** —— 它是**自绘**的，QSS 管不到。深色窗口底 `#202020` 上，
   原来的深灰盘面 `#334155` 会糊进背景，所以：

   | token | 浅色 | 深色 | 为什么 |
   | --- | --- | --- | --- |
   | `plate`（内盘） | `#334155` | **`#46566E`** | 提亮两档才浮得出来 |
   | `ring`（外环） | `#1E293B` | **`#5A6D88`** | 给盘一圈边界 |
   | `tick_on`（当前档刻度线） | `#1E293B` | **`#FFE100`** | 深盘上画深线等于看不见，改用尼康黄 |

   → 见 `format_dial.py` 的 `DIAL_PALETTE` + `set_dark()`

**切换方式**：标题行右侧的「主题」下拉框，三档 **跟随系统 / 浅色 / 深色**，存进 `QSettings`。
「跟随系统」读注册表 `HKCU\...\Themes\Personalize\AppsUseLightTheme`（`0` = 深色），
读不到就退回浅色（宁可错成浅色）。

切换**实时生效，不用重启**：`MainWindow.apply_theme()` 同时做两件事 ——
铺 QSS（`app.setStyleSheet`）+ 通知拨盘 `set_dark()`。启动也走这同一条路径
（在 `__init__` 末尾调用），所以不会出现"启动时"和"切换后"外观不一致。

**踩的坑**：主题开关一开始塞在「选项」卡片里，结果**把那一行挤爆了**——
"报告字段…"文字被截断、排序和地图的下拉框全被压窄。挪到标题行右侧就解决了
（那里本来就空着，而且更显眼）。

## 二十四、2.8.0 → 2.8.8：拨盘惯性 + 主题渐变 + 档位顺序修正 + 物理盘探测 + 模块拆分 + 环境快照

0.11 / 0.13 节讨论界面时，把"松手惯性"和"主题渐变"都标成了**可选**
（理由是"QSS 没有 `transition`，要手写属性插值，成本偏高"）。这一版把两件都补上了，
另外把"要不要换掉 Qt"那个实验也做完了。测试 106 → **115 全绿**。

### 1. 拨盘的松手惯性

真机的模式转盘在手指离开之后**还会凭惯性滑一点**，最后被弹簧卡进档位；原来是松手即吸附。
现在分两段模拟（常量全在 `format_dial.py` 顶部，想调手感改那几个数就行）：

| 常量 | 值 | 作用 |
| --- | --- | --- |
| `FLING_DAMPING` | `2.6` | 滑行阶段角速度的指数衰减系数（1/秒） |
| `FLING_MIN_SPEED` | `70°/s` | 低于它就转入"收尾"，开始往档位里吸 |
| `FLING_MAX_SPEED` | `1440°/s` | 速度上限（每秒四圈），防止甩飞 |
| `FLING_START_SPEED` | `60°/s` | 低于它不算"甩"：直接吸附，保留轻点档位的手感 |
| `FLING_SAMPLE_WINDOW` | `0.12s` | 估算松手速度用的时间窗 |
| `SNAP_DURATION` | `0.14s` | 收尾吸附时长（ease-out cubic） |

- **速度怎么算**：取最近 120 ms 的**平均**角速度，而不是最后两个鼠标事件的瞬时值 ——
  后者只要抖一下就会变成一个荒唐的大速度。
- **咔哒声的时机**：滑行途中跨过档位响**过档声**（还加了 45 ms 最小间隔，快甩时不会卡壳），
  真正被吸进档位那一刻才响**吸附声**。
- ⚠️ **惯性不能破坏"多段开关"的本质**：不管怎么甩，最后必须精确停在档位角上。
  测试 `test_fling_always_lands_on_a_detent` 盯着这条（实测残差 `0.000000`）。
- 实测手感：**600°/s 滑约 2.8 档、1200°/s 滑约 6 档**（近一圈）。
- **重新按住 / 滚轮 / 方向键 / 数字键**都会先刹住惯性，不会出现"手按住了它还在自己转"。
- **可测试性**：物理做成 `_advance_inertia(dt)`，测试直接喂 dt **同步推进**，
  不 sleep 等定时器 —— 又快又稳（`tests/test_gui.py` 的 `_spin_down()`）。

### 2. 主题切换的渐变过渡

QSS **没有** CSS 那种 `transition`，所以只能自己按帧插值：

1. `blend_color()` / `blend_tokens()` 把两组 token 逐通道混合（`#RRGGBB` → 三个整数插值）；
2. 一个 16 ms 的 `QTimer` 推 `THEME_TRANSITION_MS = 180`（约 11 帧），缓动是 ease-out；
3. 每帧铺一次 `app.setStyleSheet(build_style_sheet(中间态 token))`。

**拨盘必须跟着走同一条曲线**：它是 `QPainter` 自绘的，QSS 管不到 ——
`FormatDial.set_theme_mix(mix)` 收一个 0（浅色盘）到 1（深色盘）的连续值，
主窗口每帧喂给它。少做这一步，就会"整个界面在渐变、只有拨盘啪地跳过去"，比不做还扎眼。

- **连点两下切换**：新过渡从**当前实际颜色**起步（记的是 `_theme_now`，不是"上一个主题"），
  所以不会闪回起点；
- **启动仍然立即生效**（`apply_theme(animate=False)`）—— 开机第一眼不该先看一段变色动画；
- ⚠️ 中间帧也必须能拼出完整 QSS：测试 `test_blend_tokens_makes_a_usable_middle_theme`
  逐帧校验每个 token 都是合法的 `#RRGGBB`。

### 3. 顺带做完的实验：pywebview 空壳

详见 **`experiments\pywebview_shell\README.md`**（纯新建，**没动一个字节的现有代码**）。
一句话结论：**HTML/CSS 能 1:1 复刻 WinUI 3 观感，动效还是白送的；
但不建议为了观感整体重写** —— 会多一层前后端 IPC、打包链路要重建，
而且多一个 **WebView2 运行时依赖**，直接影响"单个 exe 拷到哪儿都能跑"这个定位。

顺带产出 `tools\shot_window.py`：抓任意窗口的截图工具
（`PrintWindow` 抓 WebView2 只能得到黑图，得用 `ImageGrab` + 临时 `TOPMOST` 置顶）。

### 4. 测试

`106 → 115`，新增的 9 个：
- 惯性 5 个：甩得越快滑得越远 / 怎么甩都精确落档且滑行途中不发信号 /
  重新按住能刹住 / 速度估计算法（含跨 0° 走最短路径）/ 盘面颜色插值；
- 主题过渡 4 个：颜色混合 / 中间帧能拼出合法 QSS /
  切换是过渡而非跳变（半路确实停在中间色）/ 半路再切从当前色接着走。

### 5. 2.8.1：档位顺序修正（依据真机照片）

2.8.0 打包出来的当天就发现**拨盘的档位顺序是反的**。用户拍了一张真机顶视图
（项目根目录 `IMG_4981.JPG`）：照片里 **AUTO 在盘面正下方**，从它**顺时针**依次是
**P → S → A → M**；而代码里当时是 `M → A → S → P → AUTO` —— 顺时针方向整个反了。

| | 顺时针（真机 / 修正后） |
| --- | --- |
| 盘内字母 | AUTO → P → S → A → M |
| 输出格式 | PDF → Word → Excel → CSV → JSON |

- **错因**：早先（第二十一节）拿说明书那张"解释模式分类"的示意图当了依据，
  而那张图只是四个方框指向圆盘不同区域，**并不反映真实排布**；
- **改法**：`DIAL_FORMATS` 倒过来，连带更新 `tests/test_gui.py` 里 4 处硬编码断言
  （细节见第二十一节末尾的「更正」）；
- **为什么单独发 2.8.1**：2.8.0 的单文件版已经打出来、用户也测过了，
  行为改了就该换版本号 —— 免得"同样是 2.8.0、exe 属性也一样，但拨盘顺序不同"；
- ✅ **手感与观感没变**：变的是档位在盘面上的方位，惯性与主题过渡一行没动；
- 测试仍然 **115 全绿**。

### 6. 2.8.2：来源盘探测（"USB 外接 · 机械盘"）

第二十节记下的那条盲区终于补上了：`describe_drive()` 原来只用 `GetDriveTypeW`，
而 **USB 硬盘盒里的机械盘会被报成 `DRIVE_FIXED`（本地磁盘）** —— 日志里跟内置 NVMe
长得一模一样，"一直没看出是这块盘在拖累"就栽在这儿。

现在打开**卷句柄**发 `IOCTL_STORAGE_QUERY_PROPERTY`，读三样：

| 读什么 | 从哪来 | 怎么用 |
| --- | --- | --- |
| 总线类型 | `STORAGE_DEVICE_DESCRIPTOR.BusType` | 是 `USB` → 写成"USB 外接" |
| 介质 | `StorageDeviceSeekPenaltyProperty` | 有寻道代价 → "机械盘"，否则 "固态盘" |
| 型号 | `VendorId + ProductId` | 介质读不到时的退路（`WDC WD5000AAKX-001CA0`） |

效果（本机实测输出）：

```
运行统计：928 张 / 1.2 GB，来源 H:\（USB 外接 · WDC WD5000AAKX-001CA0），缩略图并发 8 线程
```

**实测记下的四条**（2026-10-12，本机、**普通权限、非管理员**）：

1. 卷句柄用 **`dwDesiredAccess=0`**（只查属性）就能打开；改 `GENERIC_READ` 打开
   `\\.\C:` / `\\.\F:` 会被系统直接拒掉 —— 这条决定了实现**不需要向用户要管理员权限**；
2. `BusType` 与型号都读得到，**`H:` 那块 USB 硬盘盒如实报 `USB`**，
   型号拼出来正是 `WDC WD5000AAKX-001CA0`（2010 年那块 WD Blue）；
3. `seek-penalty` 在 NVMe 上能读（→"固态盘"），但 **USB 桥接的盘读不到** ——
   所以介质判断做成"能读就用、读不到退回型号"。顺带一个坑：
   `DEVICE_SEEK_PENALTY_DESCRIPTOR` 的 `Version` / `Size` **必须由调用者预填**，
   全零缓冲区会被驱动直接拒掉（一开始就是"查询失败"）；
4. 输出缓冲区要给足（1 KB）：`STORAGE_DEVICE_DESCRIPTOR` 末尾是变长数组，
   只给结构体的 `sizeof` 会被写越界 —— 实测直接 `ACCESS_VIOLATION 0xC0000005`。

组合规则抽成了纯函数 `compose_drive_description()`，因此能**脱离真实硬件测试**
（真实总线/介质/型号取决于这台机器插了什么盘，但组合规则到哪台机器都一样）。
测试 115 → **118 全绿**。

### 7. 2.8.3：拆分模块 + 两处界面调整

**① 把 `exif_to_docx_gui.py` 拆开** —— 它当时 1082 行，一个文件里塞了四件事：

| 模块 | 行数 | 装什么 |
| --- | --- | --- |
| `theme.py` | 211 | 深浅两套 token、QSS 模板、颜色插值、系统深浅判断 |
| `field_dialog.py` | 56 | 报告字段勾选（`FieldSelector` 纯控件 + `FieldDialog` 弹窗） |
| `report_worker.py` | 65 | 后台生成报告的 worker |
| `exif_to_docx_gui.py` | 818 | **只剩主窗口 + 入口**（原 1082） |

拆法是**纯搬移**：一个脚本按锚点切段落、补 import，一行逻辑没改 ——
所以"118 个测试还全绿"就能证明没拆坏。拆完在 gui 里**重新导出**一遍，
于是 `gui.THEME_DARK`、`gui.FieldDialog`、`gui.blend_color` 这些老写法照旧可用，
测试和外部调用一行都不用改。

**② "报告字段…"从模态弹窗改成右侧抽屉**

弹窗会把主界面整个盖住，而勾字段的人恰恰需要"对着主界面比"—— 少了哪一列、
缩略图要不要留，得能同时看见那张卡。现在的抽屉是**浮层**：不占布局、贴在右边缘。

> ⚠️ **第一版做错了**：把抽屉塞进 `QHBoxLayout`，结果 900px 宽的窗口一展开就把
> 主内容挤变形 —— "生成缩略图"被截成"生成缩略"、拨盘也被压小。
> 抽屉必须是浮层（`setParent(container)` + 自己算位置，见 `_position_fields_panel`）。

**③ 日志区从常驻改成可折叠**

它原来常驻占满下半屏，可实际上只有跑报告时才有东西看，平时就是块占地方的黑框。
现在默认收起、按钮行多了个"日志"开关，展开高度 170px；状态记进 `QSettings`，
下次启动保持原样。折叠用 180 ms 的 `maximumHeight` 动画（跟主题过渡同长），
免得高度突变把整个窗口顶一下。

**④ 两个踩出来的坑**（都在测试里现形，值得记）

1. **`isVisible()` 不能用来判断"我展开了没"** —— 它要求**所有祖先都可见**，
   而测试里窗口从来没 `show()` 过，永远返回 False。判据改用目标状态
   （`_fields_panel_target` / `_log_target`），顺带好处是动画进行中点第二下也算得准；
2. **悬空动画会让进程直接崩**：窗口关了但动画还在事件队列里排着下一帧，
   下一次 `processEvents()` 就是 `ACCESS_VIOLATION 0xC0000005`。
   修法是 `closeEvent` 里调 `_stop_panel_animations()`。
   ⚠️ 这症状极具迷惑性：它崩在**别的测试**里，看起来像那个测试挂了。

测试 118 → **122 全绿**（新增 4 个：抽屉开关、勾选应用、日志折叠、日志按钮）。

### 8. 2.8.4：环境快照（抄 MC 的 Details）

崩溃报告和启动日志里现在会写一段"这是跑在什么机器上"。灵感来自 Minecraft 的
`crash-reports`：那边开头永远先列 Java 版本、显卡、内存插槽频率……

⚠️ **清单刻意比 MC 短得多**：MC 吃 GPU 和内存带宽，所以它要写显卡型号和显存；
本程序的瓶颈**只有磁盘 I/O**（见第十九节），写显卡纯属占地方。这里只留
"真会影响本程序行为"的几项：

| 项 | 为什么值得记 |
| --- | --- |
| 程序版本 + 打包/源码运行 | 报障第一问 |
| Python 版本 + 架构 | 3.14 的行为跟老版本有差 |
| 操作系统（`platform.platform()`） | Qt 的字体/DPI/主题都跟它有关 |
| CPU 型号 + 物理核 / 逻辑线程 | 决定缩略图并发合不合理（现在还写死 6/8 线程） |
| 内存总量 / 当前可用 | 4GB 机器上这是硬约束（Surface Pro 3 那次就卡在这） |
| 分辨率 / DPI / 缩放 / 字体 | 界面错位、方块字那两个坑都跟它有关（**仅 GUI**） |

**不写**：显卡、显存、内存插槽、主板、虚拟内存 —— 与本程序无关。

崩溃报告现在长这样：

```
EXIF 照片信息整理器 2.8.4
------------------------------------------------------------
环境：
  程序：EXIF 照片信息整理器 2.8.4（打包运行）
  Python：3.14.5（AMD64）
  操作系统：Windows-11-10.0.26340-SP0
  CPU：AMD Ryzen 7 9700X 8-Core Processor（8 核 16 线程）
  内存：共 31.2 GB（可用 9.0 GB）
------------------------------------------------------------

参数：['照片', '-o', '报告.docx']
Traceback (most recent call last):
...
```

启动日志只打**一行**（`环境：程序 … · Python … · 操作系统 …`），不刷屏；
GUI 再加一行 `显示：1920×1080 · 96 DPI · 缩放 100% · 字体 Microsoft YaHei`。

**两个实现上的取舍**：

1. **CPU 型号走注册表**（`HKLM\HARDWARE\DESCRIPTION\System\CentralProcessor\0` 的
   `ProcessorNameString`），比 `platform.processor()` 准 —— 后者在 Windows 上
   有时只给个空串；
2. **物理核数用 `GetLogicalProcessorInformationEx(RelationProcessorCore)`** 数记录条数：
   `os.cpu_count()` 给的是**逻辑线程数**，两个一起看才知道有没有超线程
   （本机 8 核 16 线程，只写线程数会让人以为并发开小了）。

> ⚠️ 踩了个小坑：`process_utils.py` 里加了 `ctypes` 调用却**忘了 `import ctypes`**，
> 而异常被 `except` 吞掉 → 物理核数静默变成 0，输出写成"16 逻辑处理器"。
> **"静默兜底"会掩盖 bug** —— 这类地方必须真把输出打出来看一眼，不能只看"没报错"。

测试 122 → **125 全绿**（新增 3 个：崩溃报告带环境段、一行版够短、取不到也不抛）。

### 9. 2.8.6：快捷键 + 多文件拖放 + 增量模式 + 拨盘鼠标测试

**① 快捷键**：`Ctrl+Enter` 开始、`Esc` 停止、`Ctrl+L` 收起/展开日志。
挂在窗口上（对话框是独立窗口，不会抢 `Esc` —— 弹窗里 `Esc` 仍是"取消"）。

**② 拖多个文件 / 文件夹**：源输入框只能装一个路径，所以多选时退到**它们的公共父目录** ——
"拖一叠照片进来"就处理整个文件夹，符合直觉；拖单张仍是单张。
（旧接口 `_dropped_path` 保留，测试还在用。）

**③ 增量模式**（CLI `--incremental` / 界面上的「增量」勾选框）

这是这一批里**唯一能改变使用体验**的改动：同一批照片换格式、改字段、重跑几遍是常态，
以前每次都全量重读；现在按 **(路径, 大小, 修改时间)** 判断，没变的直接复用上次的
EXIF 字段和缩略图。

- 缓存位置：`%LOCALAPPDATA%\exif_to_docx\cache\`（`index.json` + `thumbs/`）；
- **报告内容完全不受影响** —— 仍然包含全部照片，只是省掉重复读取；
- **失效规则很直白**：大小或修改时间变了就重读；照片改名 = 新条目（旧条目在写回索引时
  连同缩略图一起清掉）；缓存目录不可用 → 自动退回普通模式，**不报错**；
- 统计里会多一项 `增量命中 N 张`，日志里也能看到"N 张命中缓存，M 张需要重读"。

⚠️ **这是整个项目唯一带持久状态的功能**，所以测试守着三条底线：
第二次跑必须命中、改了文件必须重读、缓存目录不可用时不能崩。
（写测试时撞了一次：几个测试共用类级临时目录 + 同一个缓存目录，状态互相污染，
"第一次跑"居然命中 7 张。改成每个测试一个缓存子目录。）

**④ 拨盘的真实鼠标交互测试**

之前只测内部方法（`_advance_inertia` / `_estimate_velocity` / `_commit`），
而"按下 → 拖动 → 松手"这段把三者串起来的地方**没有测试**，改坏了不会红。
现在用 `QMouseEvent` + `QApplication.sendEvent` 走真实事件入口 ——
`QTest.mouseMove` 在 offscreen 平台下不保证真的发 move，所以没用它。

**⑤ README 加目录**：1300 行、二十四章，查东西只能翻；顶部加了锚点目录 + "从哪看起"。

测试 128 → **131 全绿**。

### 10. 2.8.7：修掉增量缓存写错目录（归档前体检发现的）

`cache_directory()` 里原本写的是 `log_directory().parent / "cache"`，而
`log_directory()` 返回的是 `...\exif_to_docx`（**不含** `logs`）——
于是缓存落到了 **`%LOCALAPPDATA%\cache`**，那是 **Qt 自己的着色器缓存目录**
（实测里面躺着 `qtshadercache-*`）。

后果不严重（只是多塞了一个 `index.json`，没覆盖 Qt 的东西），但很脏：
往别人家的目录里写文件。

改成 `log_directory() / "cache"` → `%LOCALAPPDATA%\exif_to_docx\cache`；
并加了测试 `test_cache_directory_lives_under_the_app_folder` 守死这条路径
（断言"父目录不能是 `%LOCALAPPDATA%` 本身"）。

> 教训：**"路径对了"要拿真实的返回值验一遍**，别拿函数名的直觉去拼。
> 我以为 `log_directory()` 是 `...\logs`，其实它返回的就是 `...\exif_to_docx`。

测试 131 → **132 全绿**。

### 11. 2.8.8：Word 表格列宽按内容分配（`18m m` / `80 0` 被折断）

用户把字段全开（18 列）生成 Word，发现表格里的短值被拆开：
`18mm` → `18m / m`、`27mm` → `27m / m`、`ISO 800` → `80 / 0`，表头也成了
`快门 / 数`、`IS / O`、`光 / 圈`。

**不是数据错，是列宽算错了**：老版 `column_widths()` 只按 `FIELD_WIDTHS` 权重分，
18 列全开时 ISO 列只剩 **436 twips**（约 0.30 in），扣掉 Word 默认单元格左右
内边距 108×2 twips 后内容区只有约 11pt —— 9pt 的「800」宽约 15.8pt，于是断行；
「18mm」宽约 27.3pt，而焦距列内容区只有约 22pt，同样断行。

**2.8.8 的改法**：

1. **按内容量列宽**（`column_widths(..., rows=...)`）：用真实字体（微软雅黑，粗体
   表头用雅黑粗体）量每列最长的「不可断词」—— `18mm`、`800`、`2010-01-01`、
   `4608×3072`、`未找到` —— 先给每列留够，再把富余宽度按原权重分；
2. **压小单元格左右内边距**：写入 `<w:tblCellMar>`，左右各 **45 twips**（Word 默认 108）；
3. **放不下时自动降字号**（`fit_table_layout()`）：9pt → 8.5pt → …（最低 7pt）。
   18 列全开时会选 **8.5pt**，而不是把字切断；默认 11 列仍是 9pt；
4. 表头也整行量宽（粗体），不再出现 `快门数` 被折成两行。

**关于「缩略图那一列是空的」**：拿用户那份 `dsc 001.docx` 查过 ——
`word/media/image1.jpg`（640×427，24 KB）在包里，`document.xml` 里 `drawing` 就在
第一行第一列单元格中；用你机器上的 Word 导成 PDF 看，图是正常显示的。
所以这份文件里图**已经塞进去了**；修完列宽后缩略图列还宽了一点（0.94in 左右）。
如果 Word 里仍显示空白，检查 Word「选项 → 高级 → 显示文档内容 → 显示图片框」是否勾选。

**验证**：用 `C:\Users\18329\Pictures\DSC_0001.JPG` 重新生成字段全开的报告并用 Word
导成 PDF 目检：`18mm`、`27mm`、`800`、`f/3.5`、`1/50 s`、日期、`4608×3072` 全部完整，
表头全在一行，缩略图正常显示。

测试 132 → **134 全绿**（新增 `test_dense_table_keeps_values_and_headers_whole`、
`test_default_table_keeps_normal_font_size`）。
