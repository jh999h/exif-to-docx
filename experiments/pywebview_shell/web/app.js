/* ============================================================================
   前端交互：两屏切换、文件选择、主题切换、IPC 调用。

   前后端通信就一个通道：``pywebview.api.xxx()``，每次调用都是一趟跨语言 IPC，
   而且**全是异步的**（返回 Promise）。对比现在 PyQt6 那版：所有东西都在一个进程里，
   直接函数调用、共享对象，没有序列化、没有 socket。

   这里是本实验要量化的第二个成本点：**通信层的代码量**。
   这一屏真正用到的只有 4 个后端方法（pick_photos / pick_folder / pick_output /
   sound_urls），每个都是一层薄包装 —— 复杂业务下这层会显著变厚。
   ========================================================================== */

(function () {
    "use strict";

    const THEME_KEY = "pywebview-shell-theme";

    // 浏览器里直接打开（或用无头 Edge 截图）时没有 pywebview，
    // 用这个垫片顶上 —— 前端能**脱离 Python 单独调试**，是 web 方案实打实的好处之一：
    // 改一行 CSS 刷新就能看，不用重跑整个应用。
    const DEMO_FORMATS = [
        { abbr: "AUTO", short: "PDF", full: "PDF 文档", suffix: ".pdf" },
        { abbr: "P", short: "Word", full: "Word 文档", suffix: ".docx" },
        { abbr: "S", short: "Excel", full: "Excel 工作簿", suffix: ".xlsx" },
        { abbr: "A", short: "CSV", full: "CSV 表格", suffix: ".csv" },
        { abbr: "M", short: "JSON", full: "JSON 数据", suffix: ".json" },
    ];

    const DEMO_API = {
        dial_formats: async () => DEMO_FORMATS,
        sound_urls: async () => ({}),
        report_env: async () => ({
            python: "—（浏览器模式）",
            system: navigator.userAgent.slice(0, 48),
            webview2: "—",
            formats_from: "前端内置副本",
        }),
        sample_photos: async () => [
            "F:\\photos\\IMG_0000.jpg", "F:\\photos\\IMG_0001.jpg", "F:\\photos\\IMG_0002.jpg",
            "F:\\photos\\IMG_0003.jpg", "F:\\photos\\IMG_0004.jpg", "F:\\photos\\IMG_0005.jpg",
        ],
        pick_photos: async () => [],
        pick_folder: async () => "",
        pick_output: async () => "",
        report_log: (message) => console.log("[演示]", message),
    };

    function resolveApi() {
        const real = window.pywebview && window.pywebview.api;
        if (real) {
            // 探针：这一步能到 Python，说明"JS → Python"这一向是通的
            try { real.report_log("前端已连上 pywebview 后端"); } catch (error) { /* 忽略 */ }
            return real;
        }
        return DEMO_API;
    }

    const $ = (id) => document.getElementById(id);

    // 进度探针：Python 侧会反向读它，用来定位"前端走到哪一步就停了"
    function setProbe(text) {
        const box = $("probe");
        if (box) box.textContent = text;
    }

    let dial = null;
    let selected = [];

    /* ------------------------------------------------------------ 报错上报 */

    // 前后端分离最烦的一点：JS 里的异常默认只出现在 F12 里，Python 侧一片安静。
    // 所以这里把错误顺手转发给 Python 终端 —— 上一版就是靠它才定位到
    // "file:// 下 localStorage 被拒" 那个静默失败。
    function reportError(error) {
        const message = (error && (error.message || error.reason)) || String(error);
        toast("出错了：" + message, 6000);
        try { window.pywebview.api.report_log("JS 错误：" + message); } catch (ignored) { /* 还没连上 */ }
    }

    window.addEventListener("error", (event) => reportError(event.message));
    window.addEventListener("unhandledrejection", (event) => reportError(event.reason));

    // file:// 加载时 Chromium 会直接抛 SecurityError，包一层免得整段初始化挂掉
    function storeGet(key) {
        try { return localStorage.getItem(key); } catch (error) { return null; }
    }
    function storeSet(key, value) {
        try { localStorage.setItem(key, value); } catch (error) { /* 存不住就算了 */ }
    }

    /* ------------------------------------------------------------ 小工具 */

    let toastTimer = null;
    function toast(message, milliseconds) {
        const box = $("toast");
        box.textContent = message;
        box.classList.add("is-on");
        clearTimeout(toastTimer);
        toastTimer = setTimeout(() => box.classList.remove("is-on"), milliseconds || 2400);
    }

    function humanSize(bytes) {
        if (!bytes && bytes !== 0) return "";
        if (bytes < 1024) return bytes + " B";
        if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + " KB";
        return (bytes / 1024 / 1024).toFixed(1) + " MB";
    }

    function baseName(path) {
        const parts = String(path).split(/[\\/]/);
        return parts[parts.length - 1] || path;
    }

    /* ------------------------------------------------------------ 两屏切换 */

    const SCREENS = ["screen-source", "screen-format"];
    let currentScreen = SCREENS[0];

    function showScreen(id) {
        const target = SCREENS.indexOf(id);
        SCREENS.forEach((name, index) => {
            const section = $(name);
            const active = name === id;
            section.classList.toggle("is-active", active);
            if (!active) {
                // 退出方向：目标屏在自己右边就往左退，否则往右退
                section.classList.toggle("is-before", target > index);
            }
        });
        currentScreen = id;
    }

    /* ------------------------------------------------------------ 选择文件 */

    function setSelection(paths) {
        selected = paths.slice();
        const list = $("file-list");
        list.innerHTML = "";
        selected.slice(0, 200).forEach((path) => {
            const row = document.createElement("li");
            const name = document.createElement("span");
            name.className = "name";
            name.textContent = baseName(path);
            const size = document.createElement("span");
            size.className = "size";
            size.textContent = /[\\/]$/.test(path) ? "文件夹" : "";
            row.append(name, size);
            list.append(row);
        });

        const summary = $("picked-summary");
        if (selected.length === 1 && /[\\/]$/.test(selected[0])) {
            summary.textContent = "已选择文件夹：" + selected[0];
        } else if (selected.length) {
            summary.textContent = `已选择 ${selected.length} 个文件`;
        } else {
            summary.textContent = "还没有选择任何文件";
        }
        $("source-path").value = selected[0] || "";
        $("btn-next").disabled = selected.length === 0;
        $("btn-generate").disabled = selected.length === 0;
        $("source-hint").textContent = selected.length
            ? "共 " + selected.length + " 项，可以进入下一步了"
            : "选好后进入下一步挑输出格式";
    }

    /* ------------------------------------------------------------ 主题 */

    function prefersDark() {
        return window.matchMedia("(prefers-color-scheme: dark)").matches;
    }

    function applyTheme(mode, animate) {
        const dark = mode === "dark" || (mode === "system" && prefersDark());
        document.documentElement.dataset.theme = dark ? "dark" : "light";
        document.documentElement.dataset.themeMode = mode;
        if (dial) dial.setTheme(dark, animate !== false);
    }

    /* ------------------------------------------------------------ 初始化 */

    async function init() {
        try {
            await initBody();
        } catch (error) {
            reportError(error);
        }
    }

    async function initBody() {
        const api = resolveApi();
        setProbe("0 已连上后端，正在调 api.log");
        await api.report_log("initBody 开始（下一步要取档位定义）");
        setProbe("1 取档位定义/音效/环境信息…");

        // 主题先落地（用 localStorage 记住，不用麻烦 Python）
        // ?theme=dark 可以直接指定 —— 无头截图两种配色都靠它
        const savedMode = new URLSearchParams(location.search).get("theme")
            || storeGet(THEME_KEY) || "system";
        $("theme-select").value = savedMode;
        applyTheme(savedMode, false);
        $("theme-select").addEventListener("change", (event) => {
            storeSet(THEME_KEY, event.target.value);
            applyTheme(event.target.value, true);        // ← 一处调用，全界面 + 拨盘一起渐变
        });
        window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", () => {
            if ($("theme-select").value === "system") applyTheme("system", true);
        });

        // 后端数据：档位定义、音效素材、环境信息
        const [formats, sounds, env] = await Promise.all([
            api.dial_formats(),
            api.sound_urls(),
            api.report_env(),
        ]);

        const sound = new ClickSound(sounds);
        setProbe("2 建拨盘…");
        dial = new FormatDial($("dial"), {
            formats: formats,
            sound: sound,
            onChange: (format) => {
                $("dial-value").textContent = format.full;
                $("dial-suffix").textContent = format.suffix;
                if (!$("output-path").value) {
                    $("output-path").value = "output\\exif_report" + format.suffix;
                } else {
                    $("output-path").value = $("output-path").value.replace(/\.[^.\\/]+$/, format.suffix);
                }
            },
        });
        // 初始档位（AUTO = PDF）同步到界面
        const initial = dial.currentFormat();
        $("dial-value").textContent = initial.full;
        $("dial-suffix").textContent = initial.suffix;
        $("output-path").value = "output\\exif_report" + initial.suffix;
        dial.setTheme(document.documentElement.dataset.theme === "dark", false);

        $("dial-sound").addEventListener("change", (event) => { sound.muted = !event.target.checked; });

        $("app-version").textContent = "pywebview 空壳 · v0.1";
        $("env-hint").textContent =
            `Python ${env.python} · WebView2 ${env.webview2 || "?"} · 档位来自 ${env.formats_from}` +
            ` · 音效${sound.usesRecording ? "用真机录音" : "为合成音"}`;

        // ---- 文件选择：按钮走原生对话框 ----
        $("btn-pick-photos").addEventListener("click", async () => {
            const paths = await api.pick_photos();
            if (paths.length) setSelection(paths);
        });
        $("btn-pick-folder").addEventListener("click", async () => {
            const folder = await api.pick_folder();
            if (folder) setSelection([folder.replace(/[\\/]?$/, "\\")]);
        });
        $("file-input").addEventListener("change", (event) => {
            const paths = Array.from(event.target.files).map((file) => file.path).filter(Boolean);
            if (paths.length) setSelection(paths);
            else toast("这个环境没给出文件路径，请用「选择照片」按钮");
        });

        // ---- 拖放 ----
        const dropZone = $("drop-zone");
        const highlight = (on) => dropZone.classList.toggle("is-over", on);
        ["dragenter", "dragover"].forEach((type) => {
            window.addEventListener(type, (event) => {
                event.preventDefault();
                highlight(true);
            });
        });
        ["dragleave", "drop"].forEach((type) => {
            window.addEventListener(type, (event) => {
                event.preventDefault();
                if (type === "dragleave" && event.relatedTarget) return;
                highlight(false);
            });
        });
        window.addEventListener("drop", (event) => {
            const files = Array.from((event.dataTransfer && event.dataTransfer.files) || []);
            const paths = files.map((file) => file.path).filter(Boolean);
            api.report_log("drop: " + files.length + " 个文件，拿到路径 " + paths.length + " 个");
            if (!paths.length) {
                toast("WebView2 没把文件路径交出来 —— 这条得记进实验结论");
                return;
            }
            if (currentScreen !== "screen-source") showScreen("screen-source");
            setSelection(paths);
        });

        // ---- 导航与按钮 ----
        // 第二屏的键盘操作：不抢焦点（抢了会画出一圈焦点框），直接在 document 上接，
        // 同时避开输入框/下拉框，免得在里面打字也被拨盘抢走
        document.addEventListener("keydown", (event) => {
            if (currentScreen !== "screen-format" || !dial) return;
            if (event.target.closest("input, select, textarea")) return;
            dial.handleKey(event);
        });
        $("btn-next").addEventListener("click", () => showScreen("screen-format"));
        $("btn-back").addEventListener("click", () => showScreen("screen-source"));
        $("btn-pick-output").addEventListener("click", async () => {
            const suffix = dial.currentFormat().suffix;
            const path = await api.pick_output(suffix);
            if (path) $("output-path").value = path;
        });
        $("btn-generate").addEventListener("click", () => {
            toast("实验里不真生成报告 —— 那部分（exif_core.build_report）本来就能原样复用", 4200);
        });

        // ---- 一进来就给点样本，方便直接看观感 ----
        const samples = await api.sample_photos();
        if (samples.length) {
            setSelection(samples.slice(0, 12));
            if (window.pywebview && window.pywebview.api) {
                toast(`photos\\ 里有 ${samples.length} 张现成照片，已替你选上前 12 张`, 3200);
            }
        }

        // 地址栏带 #format 就直接开第二屏 —— 截图和分享调试状态都用得上
        if (location.hash === "#format") showScreen("screen-format");

        // 把"到底跑起来没有"写进日志：前后端分离之后，Python 侧看不到 JS 的状态，
        // 没有这行就只能靠人盯着窗口判断（这一步踩过：初始化静默失败过两次）。
        api.report_log(`初始化完成：档位 ${formats.length} 个（${formats.map((f) => f.abbr).join("/")}）、`
            + `默认 ${dial.currentFormat().short}、音效 ${sound.usesRecording ? "真机录音" : "合成音"}、`
            + `主题 ${document.documentElement.dataset.theme}、样本 ${samples.length} 项`);
    }

    // 启动：**先等真后端**，等不到才退回演示垫片。
    //
    // 一开始是"监听 pywebviewready + 300 ms 兜底"，结果真后端还没注入就先用垫片跑完了
    // —— 界面看着正常，其实一次 IPC 都没发生（日志里什么都没）。这类静默失败
    // 正是前后端分离多出来的成本，宁可显式等 3 秒。
    let started = false;
    function start() {
        if (started) return;
        started = true;
        init();
    }

    window.addEventListener("pywebviewready", start);
    (async function waitForBackend() {
        const deadline = Date.now() + 3000;
        while (Date.now() < deadline) {
            if (window.pywebview && window.pywebview.api) break;
            await new Promise((resolve) => setTimeout(resolve, 50));
        }
        if (!(window.pywebview && window.pywebview.api)) {
            console.warn("[实验] 没等到 pywebview 后端，改用演示垫片");
        }
        start();
    })();
})();
