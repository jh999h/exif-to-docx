# pywebview 空壳实验：把"文件选择 + 拨盘"两屏用 HTML/CSS 复刻一遍

> 这是会话摘要 **0.13 节**留下的那个待办实验：**纯新建，不动现有 PyQt6 代码**。
> 目的只有一个 —— 回答"要不要把整个界面迁到 pywebview"，而要回答它得先有两组硬数据：
> **观感能到什么程度**、**要付多少工作量**。

---

## 一、结论摘要（先看这个）

| 问题 | 结论 |
| --- | --- |
| 观感能复刻 WinUI 3 吗 | **能，而且几乎 1:1**。四张截图（`output\shell_01..04*.png`）跟主项目那套 token 是同一份配色与圆角规范 |
| 动效呢 | **CSS 一行搞定**。主题渐变、两屏滑动、悬停缩放、列表入场全是 `transition`/`@keyframes`；主项目为"主题渐变"写的 11 帧插值 + 定时器 + 颜色混合函数，在这里是 `* { transition: background-color .18s }` |
| 工作量 | 两屏 **1606 行**（app.py 252 / index.html 151 / style.css 307 / dial.js 568 / app.js 328）。其中**自绘拨盘 568 行 ↔ 主项目 `format_dial.py` 583 行，几乎是 1:1 搬家** |
| 值不值得整体迁 | **不建议为了观感整体重写**。收益主要在动效与布局自由度，代价是"多一层 IPC + 打包链路重建 + WebView2 运行时依赖"，见第六节 |
| 最大的坑 | **js_api 对象上不能挂带反向引用的属性**（第 4.3 节）—— 它让 JS 侧 api 整个变空，而报错长得像 COM 故障 |

---

## 二、怎么跑

```powershell
# 需要 pywebview（已装：6.2.1 + pythonnet 3.2.1；WebView2 运行时用系统自带的）
python experiments\pywebview_shell\app.py
python experiments\pywebview_shell\app.py --debug              # 开 F12
python experiments\pywebview_shell\app.py --import-formats     # 顺带验证"能不能复用主项目逻辑"
python experiments\pywebview_shell\minimal_ipc.py              # 最小 IPC 复现（排查桥接用）
```

窗口起来后：拖照片 / 点按钮选 → "下一步"→ 拨盘选格式；右上角切深浅主题（看渐变）。
诊断信息写在 `app.log`（Python 侧）和页面里的 `#probe` 元素（前端进度，Python 用 `evaluate_js` 回读）。

### 截图对照

| 文件 | 内容 |
| --- | --- |
| `output\shell_01_light_source.png` | 浅色 · 第一屏（拖放区 + 已选文件列表） |
| `output\shell_02_light_format.png` | 浅色 · 第二屏（拨盘） |
| `output\shell_03_dark_source.png` | 深色 · 第一屏 |
| `output\shell_04_dark_format.png` | 深色 · 第二屏 |
| `output\shell_05_real_window.png` | **pywebview 真实窗口**（含 Windows 原生标题栏；路径是 Python 返回的真实值，证明 IPC 通了） |

前四张用无头 Edge 截（`--headless=new --user-data-dir=... --screenshot=...`，页面支持
`?theme=light|dark&still=1` 与 `#format`）；最后一张是真实窗口。

---

## 三、观感：能到哪一步

**能做到的（都在这两屏里）**：

- 语义化配色、卡片/按钮圆角、下划线式输入框、`accent` 只出现在主操作与聚焦态 —— 与主项目 0.11 节那套 WinUI 3 规范是同一份 token（`style.css` 顶部的变量名故意和 `THEME_LIGHT`/`THEME_DARK` 一一对应）
- **深色下 accent 变亮 + 文字改黑**这条硬规矩照做，深色截图里主按钮是亮蓝底黑字
- 动效是"白送"的：
  - 主题切换：`* { transition: background-color .18s ... }`（**主项目为此写了约 40 行 Python**）
  - 两屏切换：`transform: translateX()` 过渡 + 缓动曲线
  - 拖放区悬停：`scale(1.012)`；文件列表逐条入场：`@keyframes row-in`
- 拨盘观感：跟 Qt 版**肉眼难分**（同一套几何：`MARK_ANGLE=180` 标记在左、盘面转、字母沿半径、尼康黄扇形只留外环）

**做不到 / 要额外做的**：

- **原生标题栏与内容区不匹配**：`shell_05_real_window.png` 里，系统标题栏是浅色、内容区是深色。
  要 1:1（WinUI 的 Mica + 深色标题栏）必须 `frameless=True` + 自绘标题栏，
  拖动/双击最大化/缩放边框/贴边分屏都得自己实现 —— **这部分工作量本次没有实测**，只能确定它不小。
- Qt 那边有个反直觉的优势：**原生控件的手感**（输入框右键菜单、输入法、系统缩放）是免费的；
  搬到 Web 之后这些要靠浏览器默认行为，大体没问题，但属于"不再由你控制"。

---

## 四、踩到的坑（这部分最值钱）

### 4.1 `file://` 下 `localStorage` 直接抛 SecurityError

第一版页面用 `file://` 加载，`initBody()` 第一行就是 `localStorage.getItem(...)` →
Chromium 抛 `SecurityError` → **整个初始化静悄悄停在第一行**（界面上什么都不显示，Python 侧一无所知）。
修法：`storeGet`/`storeSet` 包 `try/catch`。

### 4.2 `http_server=True` 换来的更大坑

为了绕开 4.1 改用 pywebview 内置 http 服务 → 窗口里是**空白页**，连
`window.events.loaded` 都不触发（Python 侧什么都收不到）。
退回 `file://` + 前端容错即可。**结论：别为了 localStorage 去开 http_server。**

### 4.3 ⚠️ 最隐蔽的一个：js_api 对象上的属性会让 pywebview 递归到死

**症状**：`window.pywebview.api` 存在，但**一个方法都没有**，前端报
`api.log is not a function`（改名后 `api.report_log is not a function`）；
同时窗口"起来了但什么都不发生"，日志里冒 `Windows fatal exception: code 0x8001010d`（COM STA 故障）。
看着像 WebView2/COM 环境坏了，其实不是。

**根因**（靠 `faulthandler` 导出线程栈才看到，见 `app.py` 的 `EXIF_SHELL_DUMP`）：

```
Thread-7 (generate_js_object):
  webview/util.py:196 get_functions
  webview/util.py:206 get_functions     ← 自己递归自己
  webview/util.py:206 get_functions
  webview/util.py:206 get_functions
  ...
Current thread: webview/platforms/winforms.py:808 create
```

pywebview 生成 JS 侧 api 时会用 `util.get_functions()` 遍历 api 实例，
而且**会递归进它的属性**。我在 `Api.__init__` 里写了 `self.window = None`、
后面又 `api.window = window` —— Window 对象内部有反向引用，于是成环、无限递归。

**修法**：属性名带下划线（`self._window`），pywebview 会跳过下划线开头的名字。
**教训**：给 js_api 对象加属性之前先想一下"它会不会指回自己"。

### 4.4 `log` 这个名字在 JS 桥接层被占了

`Api.log()` 在 Python 侧完全正常，前端就是 `api.log is not a function`。
用最小复现把 JS 侧真实方法名列出来，一眼就看清了：

```
api 方法：dial_formats,ping,report_log      ← 没有 log
✓ ping → "pong（Python 回的）"
✓ report_log → null
✗ log 不是函数
```

**结论**：`log`（以及大概率的其它常见名）不要用作 js_api 方法名。
**顺带一个方法论收益**：那 8 行"把 `Object.keys(window.pywebview.api)` 报回来"的最小复现，
比盯着窗口猜半小时都管用。

### 4.5 杂项（都花过时间，记下来省下次）

- **pywebview 会接管 `sys.stdout`**：`sys.stdout = open(logfile)` 之后再 `print` 是**丢的**，
  日志文件一直是空。诊断信息必须自己 `open/append` 写文件（`app.py` 的 `note()`）。
- **`window.events.loaded` 挂了之后自己的 daemon 线程不再被调度**（怀疑与 .NET 侧长期占 GIL 有关）。
  改用官方推荐的 `webview.start(func)`，由 pywebview 自己拉起回调，可靠。
- **截图很难**：`PrintWindow` 对 WebView2 是黑图（硬件合成）；
  `ImageGrab` 需要窗口真在前台，而 `SetForegroundWindow` 常被 Windows 的前台锁定策略拒掉 ——
  用 `SetWindowPos(HWND_TOPMOST)` 临时置顶（**ctypes 必须声明 `argtypes`**，否则 `-1` 会被当 32 位 int 传丢）。
- **无头 Edge 截图**：必须给独立 `--user-data-dir`，而且**一个 PowerShell 进程里只能成功跑一次**，之后就静默失败。
- **主题会闪**：主题必须在 `<head>` 的内联脚本里就定下来，否则先按浅色渲染再过渡到深色（FOUC）。
  Qt"建控件时就定颜色"的模型里不存在这个问题。

---

## 五、工作量：数字与对照

| 实验文件 | 行数 | 对应主项目的什么 |
| --- | --- | --- |
| `web/dial.js` | **568** | `format_dial.py`（**583 行**）—— 自绘拨盘，**几乎 1:1** |
| `web/style.css` | 307 | `exif_to_docx_gui.py` 里的 `build_style_sheet()`（约 100 行 QSS） |
| `web/index.html` | 151 | 界面结构（Qt 里是 Python 代码搭出来的） |
| `web/app.js` | 328 | 交互 + IPC 调用 —— **Qt 版没有对应物**（同进程直接函数调用，不需要这层） |
| `app.py` | 252 | 入口 + 原生对话框 + js_api 包装 —— 一部分是新成本 |
| **合计** | **1606** | 只做了**两屏**；主项目 `exif_to_docx_gui.py` 是 1012 行（**完整**界面：三张卡 + 日志区 + 进度条 + 字段对话框 + 线程与设置持久化） |

几条比数字更重要的观察：

1. **自绘控件是"平移"，不是"重写"**：568 ↔ 583 行，坑也几乎一样
   （Canvas 的弧角是顺时针、Qt 的 `drawPie` 是逆时针，两边都得处理一次）。
2. **CSS 比 QSS 写得多，但表达力强得多**：QSS 没有 `transition`、没有 `@keyframes`、
   没有 `transform`、没有伪元素 —— 动效与布局自由度就是从这里来的。
3. **多出来的固定成本是 IPC 层**：`app.js` 328 行里有一半在"把状态搬到另一端"，
   加上这次 4 个坑里有 3 个出在通信/加载层。
4. **前端能脱离 Python 单独调试**（`DEMO_API` 垫片 + 无头 Edge 截图），
   这是实打实的开发体验收益，也是这次能快速定位观感问题的手段。
5. 注释占比较大（文件里到处是踩坑记录），**净代码量估计要打七折**再看。

---

## 六、迁移建议

**先说结论：观感这条路是通的，但不建议为了观感整体重写。**

理由按权重排：

1. **分发方式会变**。现在是一个 78 MB 单文件 exe，拷到任何 Windows 上就能跑。
   换成 pywebview 之后多一个**硬依赖 WebView2 运行时**（Win11 自带；Win10 需要装 Evergreen Runtime，
   虽然装了新版 Edge 的机器一般都有）。这会直接影响"发给朋友就行"这个使用方式。
   *（打包体积/兼容性本次**未实测**。）*
2. **重写范围是"全部界面"**，不是这两屏：三张卡的布局、日志区、进度条、字段勾选对话框、
   拖放、设置持久化、线程与取消 —— 都要重来一遍，还要重新设计 IPC 契约。
3. **收益主要是动效**。而主项目 0.11 节已经把**静态**观感做到位了（WinUI 3 规范 + 深浅主题），
   动效当初被判断为"单页表单没有可动的对象"。
4. **自绘控件的成本没变**：拨盘这种 Canvas 自绘拿不到 CSS 过渡，
   迁移时那套插值还得手写（除非改成 SVG/DOM —— 那等于把拨盘重画一遍，换来"白拿过渡"）。

**如果哪天真要做，建议这样切**（风险最低）：

- 不要动主界面。先拿**新增的、独立的**小界面试水 —— 比如"报告预览窗口"
  （现在只有 Word/PDF 本体，没有预览），用 WebView 做一个只读的预览页。
  这样 IPC 契约极小、坏了不影响主流程，却能拿到成熟的动效与排版能力。
- 真要迁主界面时，第一件事是**把业务逻辑与界面彻底分离**
  （`exif_core` 已经分得不错了，但主题/QSS/拨盘配色还是耦合在 GUI 里），
  否则会被 4.3 那类"界面库与 .NET/PyQt 抢进程"的问题反复咬。
- 打包链路要单独立项验证：PyInstaller + pywebview + pythonnet + WebView2 是四层依赖，
  跟现在"PyInstaller + PyQt6"完全不是一回事。

**仍然推荐保留的东西**：这套 HTML/CSS 前端可以直接当**设计稿**用 ——
它证明了目标观感是可达的，也把那套 token 序列化成了一份可执行的规范。

---

## 七、本次未实测的部分（如实标注）

- **文件拖放能否拿到真实路径**：代码走的是 `File.path`（HTML5 拖放），
  需要人手动拖一次才能确认；没实测就不断言。
- **自绘标题栏 / Mica**（`frameless=True` 那条路）：工作量只做了定性估计。
- **打包**（PyInstaller 收 pywebview + pythonnet + WebView2）、体积、首次启动耗时。
- **拨盘音效**：`app.log` 显示已加载真机录音（`音效用真机录音`），
  但"听起来对不对"要人耳判断。
- **无头 Edge 与 WebView2 的渲染差异**：截图用的是同版本系列的 Edge 无头模式，
  真实窗口的观感以 `shell_05_real_window.png` 为准。
