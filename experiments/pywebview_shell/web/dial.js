/* ============================================================================
   输出格式拨盘 —— Canvas 版，**刻意与 format_dial.py 同构**。

   为什么放着 SVG 不写、非要照抄 QPainter 的 Canvas 画法？
   因为这正是实验要量的一件事：**把现有自绘控件搬过来要费多少工**。
   几何、常量、手感全部一一对应（连命名都对得上），所以两边的行数和坑可以直接比。

   对照表（Python → JS）：

       MARK_ANGLE = 180.0            盘面转、机身标记固定在左侧（9 点方向）
       _angle_for(i) = -90 + i*step  数组下标递增 = 顺时针
       _active_index_for()           round((angle+90)/step)
       FLING_DAMPING 2.6 …           松手惯性：指数衰减滑行 + ease-out 吸附
       _draw_sector()                外环扇形（内盘之后盖上去，黄色只留在外环）
       字母沿半径印                   translate → rotate(angle - MARK_ANGLE) → 画字

   ⚠️ 唯一"Web 特有"的一段是 setTheme()：Canvas 跟 QPainter 一样**拿不到 CSS 的
      transition**（CSS 变量在过渡中的中间值，Canvas 是读不到的），所以主题渐变
      这里也得手写插值 —— 跟主项目那 11 帧插值的工作量一模一样。
      想白拿过渡只有一条路：把拨盘改用 SVG/DOM 画，颜色写进 CSS。见 README 的评估。
   ========================================================================== */

(function (global) {
    "use strict";

    const MARK_ANGLE = 180.0;          // 机身标记：左侧
    const FLING_DAMPING = 2.6;
    const FLING_MIN_SPEED = 70.0;
    const FLING_MAX_SPEED = 1440.0;
    const FLING_START_SPEED = 60.0;
    const FLING_SAMPLE_WINDOW = 0.12;
    const SNAP_DURATION = 0.14;
    const PASS_SOUND_MIN_INTERVAL = 0.045;

    const PALETTE = {
        light: { plate: "#334155", ring: "#1E293B", tickOn: "#1E293B" },
        dark:  { plate: "#46566E", ring: "#5A6D88", tickOn: "#FFE100" },
    };
    const NIKON = "#FFE100";
    const WHITE = "#FFFFFF";
    const HALO = "rgba(255, 225, 0, 0.275)";

    const RAD = Math.PI / 180;

    /* ------------------------------------------------------------ 颜色小工具 */

    function parseHex(text) {
        const value = String(text || "").replace("#", "");
        if (value.length !== 6) return null;
        const num = parseInt(value, 16);
        if (Number.isNaN(num)) return null;
        return [(num >> 16) & 255, (num >> 8) & 255, num & 255];
    }

    // 与 exif_to_docx_gui.blend_color 同一个算法（四舍五入到整数）
    function mixHex(start, end, progress) {
        const a = parseHex(start);
        const b = parseHex(end);
        if (!a || !b) return start;
        const t = Math.max(0, Math.min(1, progress));
        const parts = a.map((value, i) => Math.round(value + (b[i] - value) * t));
        return "#" + parts.map((v) => v.toString(16).padStart(2, "0")).join("");
    }

    // 从 start 转到 end 的最短角差（带符号，-180..180），对应 shortest_delta()
    function shortestDelta(start, end) {
        return ((end - start + 180) % 360 + 360) % 360 - 180;
    }

    /* ------------------------------------------------------------ 音效 */

    function ClickSound(urls) {
        this.muted = false;
        this.effects = {};
        Object.keys(urls || {}).forEach((name) => {
            const audio = new Audio(urls[name]);
            audio.preload = "auto";
            this.effects[name] = audio;
        });
        this.usesRecording = Object.keys(this.effects).length > 0;
        this._ctx = null;
    }

    ClickSound.prototype.play = function (kind) {
        if (this.muted) return;
        const effect = this.effects[kind];
        if (effect) {
            try { effect.currentTime = 0; effect.play(); } catch (error) { /* 忽略 */ }
            return;
        }
        this._synth(kind);                       // 没有录音素材就现场合成一个
    };

    ClickSound.prototype._synth = function (kind) {
        try {
            const Ctor = global.AudioContext || global.webkitAudioContext;
            if (!Ctor) return;
            this._ctx = this._ctx || new Ctor();
            const ctx = this._ctx;
            const duration = kind === "detent" ? 0.026 : 0.012;
            const count = Math.max(1, Math.floor(ctx.sampleRate * duration));
            const buffer = ctx.createBuffer(1, count, ctx.sampleRate);
            const data = buffer.getChannelData(0);
            const decay = kind === "detent" ? 9 : 16;
            const noise = kind === "detent" ? 0.85 : 0.55;
            for (let i = 0; i < count; i += 1) {
                const envelope = Math.exp(-(i / count) * decay);
                data[i] = (Math.random() * 2 - 1) * noise * envelope;
            }
            const source = ctx.createBufferSource();
            source.buffer = buffer;
            const gain = ctx.createGain();
            gain.gain.value = 0.35;
            source.connect(gain).connect(ctx.destination);
            source.start();
        } catch (error) { /* 没音频设备就算了 */ }
    };

    /* ------------------------------------------------------------ 拨盘 */

    function FormatDial(canvas, options) {
        this.canvas = canvas;
        this.ctx = canvas.getContext("2d");
        this.formats = (options && options.formats) || [];
        this.onChange = (options && options.onChange) || function () {};
        this.sound = (options && options.sound) || new ClickSound({});
        this.step = 360 / this.formats.length;

        let start = this.formats.findIndex((item) => item.abbr === "AUTO");
        if (start < 0) start = this.formats.length - 1;
        this.index = start;
        this.angle = this.angleFor(start);

        this.mix = 0;                    // 0 = 浅色盘面，1 = 深色盘面
        this.mixFrom = 0;
        this.mixTo = 0;
        this.mixStartedAt = 0;
        this.mixAnimating = false;

        this.phase = null;               // null / "glide" / "snap"
        this.velocity = 0;
        this.snapFrom = 0;
        this.snapTo = 0;
        this.snapElapsed = 0;
        this.snapIndex = 0;
        this.dragging = false;
        this.dragFromAngle = 0;
        this.dragFromValue = 0;
        this.hoverIndex = null;
        this.samples = [];
        this.lastPassSound = 0;
        this.lastTick = 0;
        this.rafId = null;

        this._bind();
        this.resize();
        this.draw();
    }

    FormatDial.prototype.angleFor = function (index) {
        return -90 + index * this.step;
    };

    FormatDial.prototype.activeIndexFor = function (angle) {
        const offset = ((angle + 90) % 360 + 360) % 360;
        return Math.round(offset / this.step) % this.formats.length;
    };

    FormatDial.prototype.currentFormat = function () {
        return this.formats[this.index];
    };

    FormatDial.prototype.setMuted = function (muted) {
        this.sound.muted = !!muted;
    };

    /* ------------------------------------------------------------ 主题 */

    // 对应 Python 的 set_theme_mix()：mix=0 浅色盘、1 深色盘，中间值是过渡帧
    FormatDial.prototype.setTheme = function (dark, animate) {
        const target = dark ? 1 : 0;
        if (this.mix === target && !this.mixAnimating) return;
        if (!animate) {
            this.mixAnimating = false;
            this.mix = target;
            this.draw();
            return;
        }
        this.mixFrom = this.mix;
        this.mixTo = target;
        this.mixStartedAt = performance.now();
        this.mixAnimating = true;
        this._ensureLoop();
    };

    FormatDial.prototype._advanceTheme = function (now) {
        const progress = Math.min(1, (now - this.mixStartedAt) / 180);   // 180 ms，同主项目
        const eased = 1 - Math.pow(1 - progress, 2);                     // ease-out
        this.mix = this.mixFrom + (this.mixTo - this.mixFrom) * eased;
        if (progress >= 1) {
            this.mix = this.mixTo;
            this.mixAnimating = false;
            return false;
        }
        return true;
    };

    FormatDial.prototype.colors = function () {
        const light = PALETTE.light;
        const dark = PALETTE.dark;
        return {
            plate: mixHex(light.plate, dark.plate, this.mix),
            ring: mixHex(light.ring, dark.ring, this.mix),
            tickOn: mixHex(light.tickOn, dark.tickOn, this.mix),
        };
    };

    /* ------------------------------------------------------------ 绘制 */

    FormatDial.prototype.resize = function () {
        const dpr = global.devicePixelRatio || 1;
        const width = this.canvas.clientWidth || 260;
        const height = this.canvas.clientHeight || 260;
        if (this.canvas.width !== Math.round(width * dpr)) {
            this.canvas.width = Math.round(width * dpr);
            this.canvas.height = Math.round(height * dpr);
        }
        return { width: width, height: height, dpr: dpr };
    };

    FormatDial.prototype.draw = function () {
        const ctx = this.ctx;
        const size = this.resize();
        const width = size.width;
        const height = size.height;
        ctx.setTransform(size.dpr, 0, 0, size.dpr, 0, 0);
        ctx.clearRect(0, 0, width, height);

        const cx = width / 2;
        const cy = height / 2;
        const radius = Math.min(width, height) / 2 - 2;
        const plateR = radius;
        const faceR = radius - Math.max(9, radius * 0.16);
        const colors = this.colors();

        // 盘体：外环 + 内盘（内盘用径向渐变做出一点凹陷感）
        ctx.beginPath();
        ctx.arc(cx, cy, plateR, 0, Math.PI * 2);
        ctx.fillStyle = colors.ring;
        ctx.fill();

        const gradient = ctx.createRadialGradient(cx, cy, 0, cx, cy, faceR);
        gradient.addColorStop(0, shade(colors.plate, 1.12));
        gradient.addColorStop(1, shade(colors.plate, 0.88));
        ctx.beginPath();
        ctx.arc(cx, cy, faceR, 0, Math.PI * 2);
        ctx.fillStyle = gradient;
        ctx.fill();

        // 盘面转、标记不动：spin 把"当前档"转到机身标记（左侧）
        const spin = MARK_ANGLE - this.angle;

        // 悬浮提示（属于盘面，跟着一起转）
        if (this.hoverIndex !== null && !this.dragging) {
            ctx.save();
            ctx.translate(cx, cy);
            ctx.rotate(spin * RAD);
            ctx.translate(-cx, -cy);
            this.drawSector(cx, cy, plateR, this.angleFor(this.hoverIndex), HALO);
            ctx.restore();
        }

        // 当前档：尼康黄扇形，永远落在机身标记处
        this.drawSector(cx, cy, plateR, MARK_ANGLE, NIKON);

        // 内盘再盖一层，让黄色只留在外环
        ctx.beginPath();
        ctx.arc(cx, cy, faceR, 0, Math.PI * 2);
        ctx.fillStyle = gradient;
        ctx.fill();

        // 刻度 + 缩写（整块盘面一起转）
        const fontSize = Math.max(7, radius * 0.17);
        ctx.font = "bold " + fontSize + "px 'Microsoft YaHei UI', 'Segoe UI', sans-serif";
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";

        ctx.save();
        ctx.translate(cx, cy);
        ctx.rotate(spin * RAD);
        ctx.translate(-cx, -cy);

        const tickWidth = Math.max(1.6, radius * 0.022);
        const textR = faceR - Math.max(13, radius * 0.3);
        for (let i = 0; i < this.formats.length; i += 1) {
            const angle = this.angleFor(i);
            const radians = angle * RAD;
            const active = i === this.index;

            const r1 = faceR - 1;
            const r2 = faceR - Math.max(5, radius * 0.09);
            ctx.beginPath();
            ctx.moveTo(cx + r1 * Math.cos(radians), cy + r1 * Math.sin(radians));
            ctx.lineTo(cx + r2 * Math.cos(radians), cy + r2 * Math.sin(radians));
            ctx.lineWidth = tickWidth;
            ctx.lineCap = "round";
            ctx.strokeStyle = active ? colors.tickOn : WHITE;
            ctx.stroke();

            // 字母沿半径方向印：最终朝向 = spin + (angle - MARK_ANGLE) = 0，永远正立
            ctx.save();
            ctx.translate(cx + textR * Math.cos(radians), cy + textR * Math.sin(radians));
            ctx.rotate((angle - MARK_ANGLE) * RAD);
            ctx.fillStyle = WHITE;
            ctx.fillText(this.formats[i].abbr, 0, 0);
            ctx.restore();
        }
        ctx.restore();

        // 机身标记（固定在左侧）+ 轴心
        const markRad = MARK_ANGLE * RAD;
        const tip = faceR - Math.max(20, radius * 0.42);
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.lineTo(cx + tip * Math.cos(markRad), cy + tip * Math.sin(markRad));
        ctx.lineWidth = Math.max(2, radius * 0.028);
        ctx.lineCap = "round";
        ctx.strokeStyle = WHITE;
        ctx.stroke();

        const hub = Math.max(3.5, radius * 0.09);
        ctx.beginPath();
        ctx.arc(cx, cy, hub, 0, Math.PI * 2);
        ctx.fillStyle = WHITE;
        ctx.fill();
        ctx.beginPath();
        ctx.arc(cx, cy, hub * 0.42, 0, Math.PI * 2);
        ctx.fillStyle = shade(colors.plate, 0.67);
        ctx.fill();

        if (document.activeElement === this.canvas) {
            ctx.beginPath();
            ctx.arc(cx, cy, plateR - 1, 0, Math.PI * 2);
            ctx.setLineDash([4, 4]);
            ctx.lineWidth = 2;
            ctx.strokeStyle = NIKON;
            ctx.stroke();
            ctx.setLineDash([]);
        }
    };

    // 外环扇形。Canvas 的弧角是"屏幕坐标顺时针"，与控件角度同向，所以不用像
    // Qt 的 drawPie 那样取负号（那边是逆时针，见 format_dial.py 的注释）。
    FormatDial.prototype.drawSector = function (cx, cy, plateR, angle, color) {
        const inset = 3;
        const half = (this.step / 2 - inset) * RAD;
        const center = angle * RAD;
        this.ctx.beginPath();
        this.ctx.moveTo(cx, cy);
        this.ctx.arc(cx, cy, plateR, center - half, center + half);
        this.ctx.closePath();
        this.ctx.fillStyle = color;
        this.ctx.fill();
    };

    function shade(hex, factor) {
        const rgb = parseHex(hex) || [0, 0, 0];
        const parts = rgb.map((value) => Math.min(255, Math.max(0, Math.round(value * factor))));
        return "#" + parts.map((v) => v.toString(16).padStart(2, "0")).join("");
    }

    /* ------------------------------------------------------------ 交互 */

    FormatDial.prototype._bind = function () {
        const self = this;
        const canvas = this.canvas;

        canvas.addEventListener("pointerdown", function (event) {
            if (event.button !== 0) return;
            canvas.focus();
            canvas.setPointerCapture(event.pointerId);
            self.stopInertia();
            const point = self.pointOf(event);
            const dx = point.x - canvas.clientWidth / 2;
            const dy = point.y - canvas.clientHeight / 2;
            const radius = Math.min(canvas.clientWidth, canvas.clientHeight) / 2 - 2;
            if (Math.hypot(dx, dy) < radius * 0.35) {
                self.commit(self.index + 1, true);      // 点轴心：像按一下旋钮
                return;
            }
            self.dragging = true;
            self.dragFromAngle = self.pointerAngle(point);
            self.dragFromValue = self.angle;
            self.samples = [[performance.now() / 1000, self.angle]];
        });

        canvas.addEventListener("pointermove", function (event) {
            const point = self.pointOf(event);
            if (self.dragging) {
                let delta = self.pointerAngle(point) - self.dragFromAngle;
                while (delta > 180) delta -= 360;
                while (delta < -180) delta += 360;
                self.applyAngle(self.dragFromValue + delta, true);
                self.samples.push([performance.now() / 1000, self.angle]);
                if (self.samples.length > 32) self.samples.splice(0, self.samples.length - 32);
                return;
            }
            const dx = point.x - canvas.clientWidth / 2;
            const dy = point.y - canvas.clientHeight / 2;
            const radius = Math.min(canvas.clientWidth, canvas.clientHeight) / 2 - 2;
            const previous = self.hoverIndex;
            self.hoverIndex = Math.hypot(dx, dy) <= radius
                ? self.activeIndexFor(self.pointerAngle(point)) : null;
            if (previous !== self.hoverIndex) self.draw();
        });

        canvas.addEventListener("pointerup", function (event) {
            if (!self.dragging) return;
            self.dragging = false;
            const velocity = self.estimateVelocity();
            self.samples = [];
            if (Math.abs(velocity) >= FLING_START_SPEED) {
                self.fling(velocity);
                return;
            }
            self.commit(self.activeIndexFor(self.pointerAngle(self.pointOf(event))), true);
        });

        canvas.addEventListener("pointercancel", function () { self.dragging = false; });
        canvas.addEventListener("pointerleave", function () {
            if (self.hoverIndex !== null) { self.hoverIndex = null; self.draw(); }
        });

        canvas.addEventListener("wheel", function (event) {
            if (!event.deltaY) return;
            event.preventDefault();
            self.haltInertia();
            self.commit(self.index + (event.deltaY > 0 ? 1 : -1), true);
        }, { passive: false });

        canvas.addEventListener("keydown", function (event) { self.handleKey(event); });
    };

    // 键盘操作抽成方法：这样"第二屏激活时在 document 上接键盘"也能复用，
    // 不必去抢 canvas 的焦点（抢了会画出一圈焦点框，很难看）。
    FormatDial.prototype.handleKey = function (event) {
        const key = event.key;
        const jump = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 };
        if (key in jump) {
            this.haltInertia();
            this.commit(this.index + jump[key], true);
        } else if (key === "Home") {
            this.haltInertia();
            this.commit(0, true);
        } else if (key === "End") {
            this.haltInertia();
            this.commit(this.formats.length - 1, true);
        } else if (/^[1-9]$/.test(key)) {
            const index = Number(key) - 1;
            if (index >= this.formats.length) return false;
            this.haltInertia();
            this.commit(index, true);
        } else {
            return false;
        }
        event.preventDefault();
        return true;
    };

    FormatDial.prototype.pointOf = function (event) {
        const rect = this.canvas.getBoundingClientRect();
        return { x: event.clientX - rect.left, y: event.clientY - rect.top };
    };

    FormatDial.prototype.pointerAngle = function (point) {
        const cx = this.canvas.clientWidth / 2;
        const cy = this.canvas.clientHeight / 2;
        return Math.atan2(point.y - cy, point.x - cx) / RAD;
    };

    FormatDial.prototype.applyAngle = function (angle, audible) {
        const before = this.activeIndexFor(this.angle);
        this.angle = ((angle % 360) + 360) % 360;
        const after = this.activeIndexFor(this.angle);
        if (audible && before !== after) {
            const now = performance.now() / 1000;
            if (now - this.lastPassSound >= PASS_SOUND_MIN_INTERVAL) {
                this.lastPassSound = now;
                this.sound.play("pass");
            }
        }
        this.draw();
    };

    FormatDial.prototype.commit = function (index, audible) {
        const count = this.formats.length;
        index = ((index % count) + count) % count;
        const changed = index !== this.index;
        this.index = index;
        this.angle = this.angleFor(index);
        this.draw();
        if (audible) this.sound.play("detent");
        this.canvas.setAttribute("aria-valuenow", String(index));
        if (changed) this.onChange(this.formats[index]);
    };

    /* ------------------------------------------------------------ 惯性 */

    FormatDial.prototype.haltInertia = function () {
        this.phase = null;
        this.velocity = 0;
        this._ensureLoop();     // 主题插值可能还在跑，别把 rAF 一起掐掉
    };

    FormatDial.prototype.stopInertia = function () {
        if (this.phase === null) return;
        this.haltInertia();
        this.commit(this.activeIndexFor(this.angle), false);
    };

    FormatDial.prototype.fling = function (velocity) {
        this.velocity = Math.max(-FLING_MAX_SPEED, Math.min(FLING_MAX_SPEED, velocity));
        this.phase = "glide";
        this._ensureLoop();
    };

    FormatDial.prototype._ensureLoop = function () {
        if (this.rafId === null && (this.phase !== null || this.mixAnimating)) {
            this.lastTick = performance.now();
            this.rafId = requestAnimationFrame(this._loop.bind(this));
        }
    };

    FormatDial.prototype._loop = function (now) {
        this.rafId = null;
        const dt = Math.min(0.05, Math.max(0, (now - this.lastTick) / 1000));
        this.lastTick = now;

        if (this.mixAnimating) this._advanceTheme(now);
        if (this.phase !== null) this.advance(dt);
        this.draw();                       // 惯性推进和主题插值都在这里落笔

        if (this.phase !== null || this.mixAnimating) {
            this.rafId = requestAnimationFrame(this._loop.bind(this));
        }
    };

    // 与 Python 的 _advance_inertia() 一一对应
    FormatDial.prototype.advance = function (dt) {
        if (this.phase === null || dt <= 0) return false;
        if (this.phase === "glide") {
            this.velocity *= Math.exp(-FLING_DAMPING * dt);
            this.applyAngle(this.angle + this.velocity * dt, true);
            if (Math.abs(this.velocity) <= FLING_MIN_SPEED) {
                this.snapIndex = this.activeIndexFor(this.angle);
                this.snapFrom = this.angle;
                this.snapTo = this.angleFor(this.snapIndex);
                this.snapElapsed = 0;
                this.phase = "snap";
            }
            return true;
        }
        this.snapElapsed += dt;
        const progress = Math.min(1, this.snapElapsed / SNAP_DURATION);
        const eased = 1 - Math.pow(1 - progress, 3);
        this.applyAngle(this.snapFrom + shortestDelta(this.snapFrom, this.snapTo) * eased, false);
        if (progress >= 1) {
            const index = this.snapIndex;
            this.phase = null;
            this.velocity = 0;
            this.commit(index, true);
            return false;
        }
        return true;
    };

    FormatDial.prototype.estimateVelocity = function () {
        const samples = this.samples;
        if (samples.length < 2) return 0;
        const last = samples[samples.length - 1];
        let first = samples[0];
        for (let i = 0; i < samples.length; i += 1) {
            if (last[0] - samples[i][0] <= FLING_SAMPLE_WINDOW) { first = samples[i]; break; }
        }
        const elapsed = last[0] - first[0];
        if (elapsed < 0.001) return 0;
        return shortestDelta(first[1], last[1]) / elapsed;
    };

    global.FormatDial = FormatDial;
    global.ClickSound = ClickSound;
    global.__dialInternals = { mixHex: mixHex, shortestDelta: shortestDelta };
})(window);
