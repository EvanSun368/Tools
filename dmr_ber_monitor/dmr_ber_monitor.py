#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DMR Radio 误码率（BER）长时间监测与统计 CLI 工具

支持双模式采集（非侵入式，无需修改 PC 软件）：
  1. Windows 控件文本读取（Win32 WM_GETTEXT，零依赖；若安装了 uiautomation 则自动增强）
  2. 屏幕区域 OCR 识别（Pillow ImageGrab + Windows 内置 Windows.Media.Ocr，零额外模型依赖）
  - auto 模式（默认）：优先尝试控件文本读取，无法读取或解析失败时自动回退到该控件区域 OCR。

功能：
  - 交互式拾取目标控件 / 框选屏幕区域 / 从窗口列表选择 / 复用上次配置
  - 定时采集，实时显示当前值与累计均值/最大/最小/超限统计
  - 每条记录立即写入 CSV（utf-8-sig，兼容 Excel）并 flush，防长时间测试中断丢失
  - 退出时（Ctrl+C 或达到时长）输出完整统计汇总（分位值、零误码率、区间分布、超限连续段）
  - 支持 --summary <csv> 对已有日志文件重新生成统计报告
"""

import argparse
import csv
import ctypes
from ctypes import wintypes
import json
import math
import os
import re
import statistics
import sys
import time
from datetime import datetime
from typing import Dict, List, Optional, Tuple

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(SCRIPT_DIR, "ber_logs")
LAST_CONFIG_PATH = os.path.join(LOG_DIR, "last_config.json")

# Win32 常量
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
GW_CHILD = 5

user32 = None
if sys.platform == "win32":
    user32 = ctypes.windll.user32


def enable_dpi_awareness() -> None:
    """开启高 DPI 感知，确保鼠标坐标、窗口矩形与 ImageGrab 截图像素一致。"""
    if sys.platform != "win32":
        return
    try:
        # DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = -4
        user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
        return
    except Exception:
        pass
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        return
    except Exception:
        pass
    try:
        user32.SetProcessDPIAware()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Win32 / UIA 控件读取
# ---------------------------------------------------------------------------

def get_cursor_pos() -> Tuple[int, int]:
    pt = wintypes.POINT()
    user32.GetCursorPos(ctypes.byref(pt))
    return pt.x, pt.y


def get_window_from_point(x: int, y: int) -> int:
    pt = wintypes.POINT(x, y)
    return int(user32.WindowFromPoint(pt))


def get_window_rect(hwnd: int) -> Tuple[int, int, int, int]:
    rect = wintypes.RECT()
    if not user32.GetWindowRect(wintypes.HWND(hwnd), ctypes.byref(rect)):
        raise RuntimeError(f"无法获取窗口句柄 0x{hwnd:X} 的位置")
    return rect.left, rect.top, rect.right, rect.bottom


def get_window_class(hwnd: int) -> str:
    buf = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(wintypes.HWND(hwnd), buf, 256)
    return buf.value


def get_win32_text(hwnd: int) -> str:
    """使用 WM_GETTEXT 读取 Win32 控件文本（支持跨进程标准控件）。"""
    if not hwnd or not user32.IsWindow(wintypes.HWND(hwnd)):
        raise RuntimeError("目标窗口句柄无效或已关闭")
    length = user32.SendMessageW(wintypes.HWND(hwnd), WM_GETTEXTLENGTH, 0, 0)
    if length < 0:
        return ""
    buf_len = max(length + 2, 256)
    buf = ctypes.create_unicode_buffer(buf_len)
    copied = user32.SendMessageW(wintypes.HWND(hwnd), WM_GETTEXT, buf_len, buf)
    if copied <= 0:
        return ""
    return buf.value.strip()


def get_top_window_title(hwnd: int) -> str:
    root = user32.GetAncestor(wintypes.HWND(hwnd), 2)  # GA_ROOT = 2
    if not root:
        root = hwnd
    try:
        return get_win32_text(int(root))
    except Exception:
        return ""


def is_window_valid(hwnd: int) -> bool:
    return bool(hwnd and user32 and user32.IsWindow(wintypes.HWND(hwnd)))


def list_visible_windows(keyword: str = "") -> List[Tuple[int, str, str]]:
    """枚举可见顶层窗口，返回 [(hwnd, title, class_name), ...]。"""
    results: List[Tuple[int, str, str]] = []
    kw = keyword.strip().lower()

    WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def callback(hwnd, _lparam):
        if user32.IsWindowVisible(hwnd):
            length = user32.GetWindowTextLengthW(hwnd)
            if length > 0:
                buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buf, length + 1)
                title = buf.value.strip()
                if title and (not kw or kw in title.lower()):
                    cls = get_window_class(int(hwnd))
                    results.append((int(hwnd), title, cls))
        return True

    user32.EnumWindows(WNDENUMPROC(callback), 0)
    return results


def list_child_controls(parent_hwnd: int) -> List[Tuple[int, str, str, Tuple[int, int, int, int]]]:
    """枚举父窗口下的子控件，返回 [(hwnd, class_name, text, rect), ...]。"""
    results: List[Tuple[int, str, str, Tuple[int, int, int, int]]] = []
    WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def callback(hwnd, _lparam):
        if user32.IsWindowVisible(hwnd):
            h = int(hwnd)
            try:
                text = get_win32_text(h)
            except Exception:
                text = ""
            try:
                rect = get_window_rect(h)
            except Exception:
                rect = (0, 0, 0, 0)
            cls = get_window_class(h)
            if text or (rect[2] - rect[0] > 0 and rect[3] - rect[1] > 0):
                results.append((h, cls, text, rect))
        return True

    user32.EnumChildWindows(wintypes.HWND(parent_hwnd), WNDENUMPROC(callback), 0)
    return results


class UIAReader:
    """可选的 UI Automation 读取器（若安装了 uiautomation 包则启用）。"""

    def __init__(self) -> None:
        self.available = False
        self._auto = None
        try:
            import uiautomation as auto  # type: ignore

            self._auto = auto
            self.available = True
        except ImportError:
            pass

    def read_from_point(self, x: int, y: int) -> str:
        if not self.available:
            return ""
        ctrl = self._auto.ControlFromPoint(x, y)
        if not ctrl:
            return ""
        try:
            vp = ctrl.GetValuePattern()
            if vp and vp.Value:
                return str(vp.Value).strip()
        except Exception:
            pass
        name = getattr(ctrl, "Name", "") or ""
        return str(name).strip()

    def read_from_hwnd(self, hwnd: int) -> str:
        if not self.available or not hwnd:
            return ""
        ctrl = self._auto.ControlFromHandle(hwnd)
        if not ctrl:
            return ""
        try:
            vp = ctrl.GetValuePattern()
            if vp and vp.Value:
                return str(vp.Value).strip()
        except Exception:
            pass
        name = getattr(ctrl, "Name", "") or ""
        return str(name).strip()


# ---------------------------------------------------------------------------
# 屏幕截图 OCR（ddddocr）
# ---------------------------------------------------------------------------

class ScreenOCR:
    """基于 Pillow ImageGrab + Windows 内置 OCR（Windows.Media.Ocr）的屏幕区域识别器（懒加载）。"""

    def __init__(self) -> None:
        self._ocr_proc = None
        self._ocr_script_path: Optional[str] = None
        self._ocr_tmpdir = None
        self._frame_idx = 0
        self._Image = None
        self._ImageGrab = None
        self._ImageOps = None

    _PS_WORKER = r"""
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::InputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine,Windows.Media.Ocr,ContentType=WindowsRuntime]
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
function Await($op, $type) {
    $task = $asTaskGeneric.MakeGenericMethod($type).Invoke($null, @($op))
    $task.Wait(-1) | Out-Null
    return $task.Result
}
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if ($null -eq $engine) {
    Write-Output "ERR:NO_ENGINE"
    exit 1
}
Write-Output "READY"
while ($true) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line -or $line -eq "QUIT") { break }
    $path = $line.Trim()
    if (-not $path) { continue }
    try {
        $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])
        $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $bitmap = $null
        try {
            $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
            $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
            $txt = ($result.Text -replace "`r|`n", " ").Trim()
            Write-Output ("OK:" + $txt)
        } finally {
            if ($null -ne $bitmap) { $bitmap.Dispose() }
            $stream.Dispose()
        }
    } catch {
        $msg = ($_.Exception.Message -replace "`r|`n", " ").Trim()
        Write-Output ("ERR:" + $msg)
    }
}
"""

    def _ensure_init(self) -> None:
        if self._ocr_proc is not None and self._ocr_proc.poll() is None:
            return
        try:
            from PIL import Image, ImageGrab, ImageOps
        except ImportError as exc:
            raise RuntimeError("缺少 Pillow 依赖，请执行: py -m pip install Pillow") from exc

        import subprocess
        import tempfile

        self._Image = Image
        self._ImageGrab = ImageGrab
        self._ImageOps = ImageOps

        self.close()
        self._ocr_tmpdir = tempfile.TemporaryDirectory(prefix="dmr_ber_ocr_")
        self._ocr_script_path = os.path.join(self._ocr_tmpdir.name, "ocr_worker.ps1")
        with open(self._ocr_script_path, "w", encoding="utf-8-sig") as f:
            f.write(self._PS_WORKER)

        self._ocr_proc = subprocess.Popen(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", self._ocr_script_path],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            bufsize=1,
        )
        ready = self._ocr_proc.stdout.readline().strip()
        if ready != "READY":
            err = self._ocr_proc.stderr.read().strip() if self._ocr_proc.stderr else ""
            self.close()
            raise RuntimeError(f"初始化 Windows OCR 失败: {ready or err}")

    def close(self) -> None:
        if self._ocr_proc is not None:
            try:
                if self._ocr_proc.poll() is None and self._ocr_proc.stdin:
                    self._ocr_proc.stdin.write("QUIT\n")
                    self._ocr_proc.stdin.flush()
                    self._ocr_proc.wait(timeout=2)
            except Exception:
                try:
                    self._ocr_proc.kill()
                except Exception:
                    pass
            self._ocr_proc = None
        if self._ocr_tmpdir is not None:
            try:
                self._ocr_tmpdir.cleanup()
            except Exception:
                pass
            self._ocr_tmpdir = None

    def preprocess(self, img):
        """对小尺寸/深色背景截图做灰度、反色、放大与留白预处理，提高数字识别率。"""
        gray = img.convert("L")
        # 若整体偏暗（深底浅字），反色为白底黑字
        pixels = gray.get_flattened_data() if hasattr(gray, "get_flattened_data") else gray.getdata()
        stat_mean = sum(pixels) / max(gray.width * gray.height, 1)
        if stat_mean < 120:
            gray = self._ImageOps.invert(gray)
        # 自动拉伸对比度
        gray = self._ImageOps.autocontrast(gray, cutoff=1)
        # 高度过小时放大到至少 96px，提升 Windows OCR 对小字号小数点与 0.00% 的识别率
        if gray.height < 96 and gray.height > 0:
            scale = min(max(2, round(96 / gray.height)), 4)
            resample = getattr(self._Image, "Resampling", self._Image).LANCZOS
            gray = gray.resize((gray.width * scale, gray.height * scale), resample)
        # 添加白边防止贴边字符被裁切
        gray = self._ImageOps.expand(gray, border=24, fill=255)
        return gray

    def read_bbox(self, bbox: Tuple[int, int, int, int]) -> str:
        self._ensure_init()
        x1, y1, x2, y2 = bbox
        left, right = min(x1, x2), max(x1, x2)
        top, bottom = min(y1, y2), max(y1, y2)
        if right - left < 2 or bottom - top < 2:
            raise RuntimeError(f"OCR 区域过小: {bbox}")

        img = self._ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)
        return self.recognize_image(img)

    def recognize_image(self, img) -> str:
        self._ensure_init()
        processed = self.preprocess(img)
        # 轮换文件名避免 WinRT 解码器句柄短时占用冲突
        self._frame_idx = (self._frame_idx + 1) % 8
        img_path = os.path.join(self._ocr_tmpdir.name, f"frame_{self._frame_idx}.png")
        processed.save(img_path, format="PNG")

        self._ocr_proc.stdin.write(img_path + "\n")
        self._ocr_proc.stdin.flush()
        line = self._ocr_proc.stdout.readline().strip()
        if line.startswith("OK:"):
            return line[3:].strip()
        raise RuntimeError(f"OCR 识别失败: {line}")


# ---------------------------------------------------------------------------
# 误码率文本解析
# ---------------------------------------------------------------------------

_DEFAULT_BER_PATTERN = re.compile(
    r"([+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)\s*(%)?"
)


def clean_ocr_numeric_text(text: str) -> str:
    """仅对明显数字 OCR 混淆字符及全角标点做保守修正，不影响原始文本记录。"""
    s = text.strip()
    s = (
        s.replace("％", "%")
        .replace("．", ".")
        .replace("·", ".")
        .replace("・", ".")
        .replace("。", ".")
        .replace("，", ".")
        .replace("：", ":")
        .replace("Ø", "0")
        .replace("ø", "0")
    )
    # 合并数字间被 Windows 中文 OCR 插入的空格（例如 "0 . 12 %" -> "0.12%"）
    s = re.sub(r"(?<=\d)\s*\.\s*(?=\d)", ".", s)
    s = re.sub(r"(?<=\d)\s+(?=%)", "", s)
    s = re.sub(r"(?<=\d),(?=\d)", ".", s)
    # 常见数字混淆: 仅在数字邻近语境替换
    s = re.sub(r"(?<=\d)[Oo](?=[\d.%])", "0", s)
    s = re.sub(r"(?<=[.%])[Oo](?=\d)", "0", s)
    s = re.sub(r"(?<=\d)[Il|](?=[\d.%])", "1", s)
    return s


def parse_ber(
    raw_text: str,
    regex_str: Optional[str] = None,
    unit_hint: str = "auto",
    is_ocr: bool = False,
) -> Optional[Tuple[float, str, float]]:
    """
    从文本解析误码率数值。

    返回 (value, unit, ber_pct):
      - value: 原始解析值
      - unit: '%' 或 'ratio'
      - ber_pct: 统一换算后的百分比值（如 0.12% -> 0.12；ratio 0.0012 -> 0.12）
    """
    if not raw_text:
        return None

    candidate = clean_ocr_numeric_text(raw_text) if is_ocr else raw_text.strip()

    if regex_str:
        m = re.search(regex_str, candidate)
        if not m:
            return None
        num_str = m.group(1) if m.lastindex and m.lastindex >= 1 else m.group(0)
        # 检查捕获组后是否紧跟 %
        end_pos = m.end(1) if m.lastindex and m.lastindex >= 1 else m.end(0)
        has_pct = candidate[end_pos:end_pos + 3].lstrip().startswith("%")
        try:
            value = float(num_str)
        except ValueError:
            return None
    else:
        m = _DEFAULT_BER_PATTERN.search(candidate)
        if not m:
            return None
        try:
            value = float(m.group(1))
        except ValueError:
            return None
        has_pct = bool(m.group(2))

    if math.isnan(value) or math.isinf(value):
        return None

    if unit_hint == "percent":
        unit = "%"
        ber_pct = value
    elif unit_hint == "ratio":
        unit = "ratio"
        ber_pct = value * 100.0
    else:
        # auto
        if has_pct:
            unit = "%"
            ber_pct = value
        else:
            unit = "ratio"
            ber_pct = value * 100.0 if 0 < abs(value) <= 1.0 and "e-" in candidate.lower() else value
            # 若无 % 且不是科学计数法，按 percent 记录避免误乘 100
            if not ("e-" in candidate.lower() or "e+" in candidate.lower()):
                unit = "%"
                ber_pct = value

    return value, unit, ber_pct


# ---------------------------------------------------------------------------
# 统计与汇总报告
# ---------------------------------------------------------------------------

def percentile(sorted_vals: List[float], p: float) -> float:
    if not sorted_vals:
        return 0.0
    if len(sorted_vals) == 1:
        return sorted_vals[0]
    k = (len(sorted_vals) - 1) * (p / 100.0)
    f = math.floor(k)
    c = math.ceil(k)
    if f == c:
        return sorted_vals[int(k)]
    return sorted_vals[f] * (c - k) + sorted_vals[c] * (k - f)


def compute_stats(
    values: List[float],
    threshold: Optional[float] = None,
    total_rows: int = 0,
    read_errors: int = 0,
    parse_errors: int = 0,
    elapsed_s: float = 0.0,
) -> Dict:
    n = len(values)
    result: Dict = {
        "total_rows": total_rows or (n + read_errors + parse_errors),
        "valid": n,
        "read_errors": read_errors,
        "parse_errors": parse_errors,
        "elapsed_s": elapsed_s,
    }
    if n == 0:
        return result

    sv = sorted(values)
    zero_count = sum(1 for v in values if v == 0.0)
    result.update({
        "min": sv[0],
        "max": sv[-1],
        "mean": statistics.fmean(values),
        "median": statistics.median(sv),
        "stdev": statistics.stdev(values) if n >= 2 else 0.0,
        "p95": percentile(sv, 95),
        "p99": percentile(sv, 99),
        "zero_count": zero_count,
        "zero_ratio": zero_count / n * 100.0,
    })

    # 区间分布（百分比）
    buckets = [
        ("= 0%", lambda v: v == 0.0),
        ("(0, 0.5%]", lambda v: 0.0 < v <= 0.5),
        ("(0.5, 1%]", lambda v: 0.5 < v <= 1.0),
        ("(1, 5%]", lambda v: 1.0 < v <= 5.0),
        ("> 5%", lambda v: v > 5.0),
    ]
    result["buckets"] = [
        (label, sum(1 for v in values if pred(v)))
        for label, pred in buckets
    ]

    if threshold is not None:
        over = 0
        streak = 0
        max_streak = 0
        for v in values:
            if v > threshold:
                over += 1
                streak += 1
                if streak > max_streak:
                    max_streak = streak
            else:
                streak = 0
        result["threshold"] = threshold
        result["over_count"] = over
        result["over_ratio"] = over / n * 100.0
        result["max_streak"] = max_streak

    return result


def format_duration(seconds: float) -> str:
    sec = int(max(seconds, 0))
    h, rem = divmod(sec, 3600)
    m, s = divmod(rem, 60)
    if h > 0:
        return f"{h}h {m:02d}m {s:02d}s"
    if m > 0:
        return f"{m}m {s:02d}s"
    return f"{seconds:.1f}s"


def print_summary(stats: Dict, title: str = "BER 统计汇总") -> None:
    print()
    print("=" * 60)
    print(f"  {title}")
    print("=" * 60)
    print(f"  监测时长     : {format_duration(stats['elapsed_s'])}")
    print(
        f"  采样总数     : {stats['total_rows']}  "
        f"(有效 {stats['valid']}, 解析失败 {stats['parse_errors']}, 读取错误 {stats['read_errors']})"
    )
    if stats["total_rows"] > 0:
        print(f"  有效率       : {stats['valid'] / stats['total_rows'] * 100.0:.2f}%")

    if stats["valid"] == 0:
        print("  暂无有效 BER 样本。")
        print("=" * 60)
        return

    print("-" * 60)
    print(f"  最小值 (Min) : {stats['min']:.4f}%")
    print(f"  最大值 (Max) : {stats['max']:.4f}%")
    print(f"  平均值 (Avg) : {stats['mean']:.4f}%")
    print(f"  中位数 (Med) : {stats['median']:.4f}%")
    print(f"  标准差 (Std) : {stats['stdev']:.4f}%")
    print(f"  P95 / P99    : {stats['p95']:.4f}% / {stats['p99']:.4f}%")
    print(f"  零误码次数   : {stats['zero_count']} ({stats['zero_ratio']:.2f}%)")

    if "threshold" in stats:
        print("-" * 60)
        print(f"  告警阈值     : > {stats['threshold']:.4f}%")
        print(
            f"  超限次数     : {stats['over_count']} ({stats['over_ratio']:.2f}%)"
        )
        print(f"  最长连续超限 : {stats['max_streak']} 次")

    print("-" * 60)
    print("  区间分布:")
    total = stats["valid"]
    for label, count in stats["buckets"]:
        pct = count / total * 100.0
        bar_len = int(round(pct / 5.0))
        bar = "#" * bar_len
        print(f"    {label:<10} : {count:>6} ({pct:>6.2f}%) {bar}")
    print("=" * 60)


def summarize_csv(csv_path: str, threshold: Optional[float] = None) -> int:
    if not os.path.isfile(csv_path):
        print(f"[错误] 文件不存在: {csv_path}")
        return 1

    values: List[float] = []
    total_rows = 0
    read_errors = 0
    parse_errors = 0
    max_elapsed = 0.0

    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            total_rows += 1
            try:
                el = float(row.get("elapsed_s") or 0.0)
                if el > max_elapsed:
                    max_elapsed = el
            except ValueError:
                pass
            status = (row.get("status") or "").strip().upper()
            if status == "READ_ERR":
                read_errors += 1
            elif status == "PARSE_ERR":
                parse_errors += 1
            elif status == "OK":
                try:
                    values.append(float(row["ber_pct"]))
                except (KeyError, TypeError, ValueError):
                    parse_errors += 1

    stats = compute_stats(
        values=values,
        threshold=threshold,
        total_rows=total_rows,
        read_errors=read_errors,
        parse_errors=parse_errors,
        elapsed_s=max_elapsed,
    )
    print_summary(stats, title=f"BER 统计汇总 - {os.path.basename(csv_path)}")
    return 0


# ---------------------------------------------------------------------------
# 配置保存 / 加载
# ---------------------------------------------------------------------------

def save_last_config(cfg: Dict) -> None:
    os.makedirs(LOG_DIR, exist_ok=True)
    with open(LAST_CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def load_last_config() -> Optional[Dict]:
    if not os.path.isfile(LAST_CONFIG_PATH):
        return None
    try:
        with open(LAST_CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# 交互式目标拾取与配置
# ---------------------------------------------------------------------------

def parse_bbox(text: str) -> Tuple[int, int, int, int]:
    parts = [p.strip() for p in text.replace("，", ",").split(",")]
    if len(parts) != 4:
        raise ValueError("bbox 必须是 4 个整数: x1,y1,x2,y2")
    x1, y1, x2, y2 = (int(p) for p in parts)
    return min(x1, x2), min(y1, y2), max(x1, x2), max(y2, y1)


def prompt_float(label: str, default: Optional[float] = None) -> Optional[float]:
    hint = f" [{default}]" if default is not None else " [留空跳过]"
    while True:
        s = input(f"{label}{hint}: ").strip()
        if not s:
            return default
        try:
            return float(s)
        except ValueError:
            print("  请输入合法数字。")


def prompt_yes_no(label: str, default: bool = False) -> bool:
    hint = "Y/n" if default else "y/N"
    s = input(f"{label} ({hint}): ").strip().lower()
    if not s:
        return default
    return s in ("y", "yes", "1", "是")


def interactive_pick_control(ocr: ScreenOCR, uia: UIAReader) -> Dict:
    print("\n[拾取控件模式]")
    print("请将鼠标悬停在 PC 软件显示误码率的控件/文字上，然后切回此窗口按回车（输入任意内容后回车亦可）...")
    print("提示：也可以直接输入倒计时秒数（如 3），按回车后在倒计时结束前将鼠标移到目标控件上。")
    user_in = input("准备就绪后按回车（推荐输入 3 后切到目标窗口）: ").strip()
    delay = 3
    if user_in.isdigit():
        delay = max(1, min(int(user_in), 15))
    else:
        delay = 0

    if delay > 0:
        for i in range(delay, 0, -1):
            print(f"  {i} 秒后抓取鼠标位置...")
            time.sleep(1)

    x, y = get_cursor_pos()
    hwnd = get_window_from_point(x, y)
    if not hwnd:
        raise RuntimeError("未检测到鼠标下的窗口控件")
    rect = get_window_rect(hwnd)
    cls = get_window_class(hwnd)
    title = get_top_window_title(hwnd)
    print(f"  抓取坐标: ({x}, {y})")
    print(f"  目标窗口: {title}")
    print(f"  目标控件: HWND=0x{hwnd:X}, Class={cls}, Rect={rect}")

    # 试读 Win32 文本
    win32_text = ""
    try:
        win32_text = get_win32_text(hwnd)
    except Exception:
        pass
    print(f"  Win32 试读: {win32_text!r}")

    # 试读 UIA 文本
    uia_text = ""
    if uia.available:
        try:
            uia_text = uia.read_from_hwnd(hwnd) or uia.read_from_point(x, y)
        except Exception:
            pass
        print(f"  UIA   试读: {uia_text!r}")

    # 决定推荐模式
    if win32_text and parse_ber(win32_text) is not None:
        print("  -> Win32 控件文本可读且包含数值，使用 auto（优先 Win32，失败回退 OCR）")
    elif uia_text and parse_ber(uia_text) is not None:
        print("  -> UIA 控件文本可读且包含数值，使用 auto（优先 UIA，失败回退 OCR）")
    else:
        print("  -> 控件文本暂未读到有效数值，将测试该控件区域的 OCR 识别...")
        try:
            ocr_text = ocr.read_bbox(rect)
            parsed = parse_ber(ocr_text, is_ocr=True)
            print(f"  OCR   试读: {ocr_text!r} -> 解析: {parsed}")
        except Exception as exc:
            print(f"  OCR 试读失败: {exc}")

    return {
        "mode": "auto",
        "hwnd": hwnd,
        "window_title": title,
        "class_name": cls,
        "bbox": list(rect),
    }


def interactive_pick_bbox(ocr: ScreenOCR) -> Dict:
    print("\n[屏幕区域 OCR 模式]")
    print("方式 A: 直接输入左上/右下坐标，例如 100,200,260,240")
    print("方式 B: 直接按回车，使用鼠标分两步拾取左上角和右下角")
    raw = input("请输入坐标或直接回车使用鼠标拾取: ").strip()

    if raw:
        bbox = parse_bbox(raw)
    else:
        print("  第 1 步: 请输入倒计时秒数（默认 3），在倒计时内把鼠标移到误码率区域【左上角】")
        s1 = input("  倒计时秒数 [3]: ").strip()
        d1 = int(s1) if s1.isdigit() else 3
        for i in range(max(1, d1), 0, -1):
            print(f"    {i}...")
            time.sleep(1)
        x1, y1 = get_cursor_pos()
        print(f"  已记录左上角: ({x1}, {y1})")

        print("  第 2 步: 请输入倒计时秒数（默认 3），在倒计时内把鼠标移到误码率区域【右下角】")
        s2 = input("  倒计时秒数 [3]: ").strip()
        d2 = int(s2) if s2.isdigit() else 3
        for i in range(max(1, d2), 0, -1):
            print(f"    {i}...")
            time.sleep(1)
        x2, y2 = get_cursor_pos()
        print(f"  已记录右下角: ({x2}, {y2})")
        bbox = (min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2))

    print(f"  已选定 OCR 区域: {bbox}")
    try:
        ocr_text = ocr.read_bbox(bbox)
        parsed = parse_ber(ocr_text, is_ocr=True)
        print(f"  OCR 试读结果: {ocr_text!r} -> 解析: {parsed}")
    except Exception as exc:
        print(f"  [警告] OCR 试读失败: {exc}")

    return {
        "mode": "ocr",
        "hwnd": None,
        "window_title": "",
        "class_name": "",
        "bbox": list(bbox),
    }


def interactive_pick_from_list() -> Dict:
    print("\n[从窗口列表选择控件]")
    kw = input("输入窗口标题关键字过滤（留空列出全部）: ").strip()
    windows = list_visible_windows(kw)
    if not windows:
        raise RuntimeError("未找到匹配的可见窗口")

    for idx, (hwnd, title, cls) in enumerate(windows[:40], 1):
        print(f"  {idx:>2}. [0x{hwnd:X}] {title} ({cls})")
    if len(windows) > 40:
        print(f"  ... 共 {len(windows)} 个窗口，仅显示前 40 个，建议加关键字过滤")

    choice = int(input("选择目标窗口编号: ").strip())
    if choice < 1 or choice > len(windows):
        raise ValueError("无效窗口编号")
    parent_hwnd, parent_title, _ = windows[choice - 1]

    children = list_child_controls(parent_hwnd)
    if not children:
        raise RuntimeError("该窗口下未枚举到 Win32 子控件，请改用【屏幕区域 OCR 模式】")

    print(f"\n窗口 [{parent_title}] 下的子控件:")
    for idx, (ch, cls, text, rect) in enumerate(children[:80], 1):
        disp = text.replace("\r", " ").replace("\n", " ")
        if len(disp) > 40:
            disp = disp[:37] + "..."
        print(f"  {idx:>2}. [0x{ch:X}] {cls:<18} text={disp!r:<42} rect={rect}")
    if len(children) > 80:
        print(f"  ... 共 {len(children)} 个子控件，仅显示前 80 个")

    c_idx = int(input("选择目标控件编号: ").strip())
    if c_idx < 1 or c_idx > len(children):
        raise ValueError("无效控件编号")
    hwnd, cls, text, rect = children[c_idx - 1]
    print(f"  已选定: HWND=0x{hwnd:X}, Class={cls}, text={text!r}, rect={rect}")

    return {
        "mode": "auto",
        "hwnd": hwnd,
        "window_title": parent_title,
        "class_name": cls,
        "bbox": list(rect),
    }


def interactive_wizard(ocr: ScreenOCR, uia: UIAReader) -> Dict:
    print("=" * 60)
    print("  DMR Radio 误码率（BER）长时间监测工具")
    print("=" * 60)
    last_cfg = load_last_config()
    if not uia.available:
        print("  提示: 未安装 uiautomation，控件模式使用内置 Win32 读取；读不到时自动回退 OCR。")

    print("\n请选择采集目标方式:")
    print("  1. 鼠标拾取控件（推荐：自动 Win32 控件文本 + OCR 双模式）")
    print("  2. 手动框选屏幕区域（OCR 模式，兼容所有软件）")
    print("  3. 从窗口列表选择 Win32 子控件")
    if last_cfg:
        desc = last_cfg.get("window_title") or f"OCR {last_cfg.get('bbox')}"
        print(f"  4. 使用上次配置直接开始 ({last_cfg.get('mode')}: {desc})")

    sel = input("\n请输入编号 [1]: ").strip() or "1"
    if sel == "1":
        cfg = interactive_pick_control(ocr, uia)
    elif sel == "2":
        cfg = interactive_pick_bbox(ocr)
    elif sel == "3":
        cfg = interactive_pick_from_list()
    elif sel == "4" and last_cfg:
        cfg = dict(last_cfg)
        print(f"  已加载上次配置: {cfg}")
    else:
        raise ValueError("无效选择")

    interval = prompt_float("\n采样间隔（秒）", cfg.get("interval", 1.0))
    cfg["interval"] = max(0.1, float(interval or 1.0))

    duration = prompt_float("总监测时长（秒，0 表示不限直到 Ctrl+C）", cfg.get("duration", 0.0))
    cfg["duration"] = max(0.0, float(duration or 0.0))

    threshold = prompt_float("告警阈值（%，如 1 或 5）", cfg.get("threshold"))
    cfg["threshold"] = threshold

    regex_in = input(
        f"自定义提取正则（留空使用默认数字/%匹配）[{cfg.get('regex') or ''}]: "
    ).strip()
    if regex_in:
        re.compile(regex_in)  # 校验正则合法性
        cfg["regex"] = regex_in
    elif "regex" not in cfg:
        cfg["regex"] = None

    cfg["only_changed"] = prompt_yes_no(
        "是否仅在数值变化时记录（避免高频轮询产生大量重复值）",
        bool(cfg.get("only_changed", False)),
    )
    cfg["unit"] = cfg.get("unit", "auto")
    return cfg


# ---------------------------------------------------------------------------
# 单次读取与主循环
# ---------------------------------------------------------------------------

def read_sample(
    cfg: Dict,
    ocr: ScreenOCR,
    uia: UIAReader,
) -> Tuple[str, str, bool]:
    """
    执行一次读取，返回 (actual_mode, raw_text, is_ocr)。
    抛出异常表示本次读取失败。
    """
    mode = cfg.get("mode", "auto")
    hwnd = cfg.get("hwnd")
    bbox = tuple(cfg["bbox"]) if cfg.get("bbox") else None

    def current_bbox() -> Optional[Tuple[int, int, int, int]]:
        if hwnd and is_window_valid(hwnd):
            try:
                return get_window_rect(hwnd)
            except Exception:
                pass
        return bbox

    if mode == "win32":
        return "win32", get_win32_text(hwnd), False

    if mode == "uia":
        if not uia.available:
            raise RuntimeError("未安装 uiautomation 包")
        text = uia.read_from_hwnd(hwnd)
        return "uia", text, False

    if mode == "ocr":
        rect = current_bbox()
        if not rect:
            raise RuntimeError("未指定 OCR 区域 bbox")
        return "ocr", ocr.read_bbox(rect), True

    # auto 模式: 优先 Win32 -> UIA -> OCR 回退
    win32_err = None
    if hwnd:
        if is_window_valid(hwnd):
            try:
                txt = get_win32_text(hwnd)
                if txt and parse_ber(txt, cfg.get("regex"), cfg.get("unit", "auto"), is_ocr=False) is not None:
                    return "win32", txt, False
            except Exception as exc:
                win32_err = exc

            if uia.available:
                try:
                    txt = uia.read_from_hwnd(hwnd)
                    if txt and parse_ber(txt, cfg.get("regex"), cfg.get("unit", "auto"), is_ocr=False) is not None:
                        return "uia", txt, False
                except Exception:
                    pass

    rect = current_bbox()
    if rect:
        txt = ocr.read_bbox(rect)
        return "ocr_fallback" if hwnd else "ocr", txt, True

    if win32_err:
        raise win32_err
    raise RuntimeError("无可用控件句柄或 OCR 区域")


def run_monitor(cfg: Dict, out_path: Optional[str] = None, save_cfg: bool = True) -> int:
    os.makedirs(LOG_DIR, exist_ok=True)
    if save_cfg:
        save_last_config(cfg)

    if not out_path:
        ts_name = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = os.path.join(LOG_DIR, f"ber_{ts_name}.csv")
    else:
        parent = os.path.dirname(os.path.abspath(out_path))
        if parent:
            os.makedirs(parent, exist_ok=True)

    ocr = ScreenOCR()
    uia = UIAReader()

    interval = float(cfg.get("interval", 1.0))
    duration = float(cfg.get("duration", 0.0))
    threshold = cfg.get("threshold")
    regex_str = cfg.get("regex")
    unit_hint = cfg.get("unit", "auto")
    only_changed = bool(cfg.get("only_changed", False))

    print("\n" + "-" * 60)
    print(f"  开始监测 (按 Ctrl+C 结束并输出统计汇总)")
    print(f"  采集模式 : {cfg.get('mode')}  | 间隔: {interval:.2f}s"
          + (f"  | 时长: {format_duration(duration)}" if duration > 0 else "  | 时长: 不限"))
    if cfg.get("hwnd"):
        print(f"  目标句柄 : 0x{int(cfg['hwnd']):X} ({cfg.get('class_name', '')})")
    if cfg.get("bbox"):
        print(f"  屏幕区域 : {tuple(cfg['bbox'])}")
    if threshold is not None:
        print(f"  告警阈值 : > {threshold:.4f}%")
    if regex_str:
        print(f"  提取正则 : {regex_str}")
    print(f"  仅变化记 : {'是' if only_changed else '否'}")
    print(f"  日志文件 : {out_path}")
    print("-" * 60)

    values: List[float] = []
    running_sum = 0.0
    running_min: Optional[float] = None
    running_max: Optional[float] = None
    over_count = 0
    total_rows = 0
    read_errors = 0
    parse_errors = 0
    last_raw: Optional[str] = None
    last_ber: Optional[float] = None

    start_mono = time.monotonic()
    next_tick = start_mono

    csv_headers = [
        "timestamp",
        "elapsed_s",
        "mode",
        "raw_text",
        "value",
        "unit",
        "ber_pct",
        "over_threshold",
        "status",
    ]

    with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(csv_headers)
        f.flush()

        try:
            while True:
                now_mono = time.monotonic()
                elapsed = now_mono - start_mono
                if duration > 0 and elapsed >= duration:
                    print(f"\n[信息] 已达到设定时长 {format_duration(duration)}，停止监测。")
                    break

                ts_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
                try:
                    actual_mode, raw_text, is_ocr = read_sample(cfg, ocr, uia)
                except Exception as exc:
                    read_errors += 1
                    total_rows += 1
                    err_msg = str(exc).replace("\r", " ").replace("\n", " ")
                    writer.writerow([ts_str, f"{elapsed:.2f}", cfg.get("mode", ""), err_msg, "", "", "", "", "READ_ERR"])
                    f.flush()
                    print(f"[{ts_str}] #{total_rows} READ_ERR: {err_msg}")
                else:
                    parsed = parse_ber(raw_text, regex_str=regex_str, unit_hint=unit_hint, is_ocr=is_ocr)
                    if parsed is None:
                        parse_errors += 1
                        total_rows += 1
                        writer.writerow([ts_str, f"{elapsed:.2f}", actual_mode, raw_text, "", "", "", "", "PARSE_ERR"])
                        f.flush()
                        print(f"[{ts_str}] #{total_rows} [{actual_mode}] PARSE_ERR raw={raw_text!r}")
                    else:
                        value, unit, ber_pct = parsed
                        if only_changed and last_ber is not None and ber_pct == last_ber and raw_text == last_raw:
                            pass
                        else:
                            last_raw = raw_text
                            last_ber = ber_pct
                            total_rows += 1
                            values.append(ber_pct)
                            running_sum += ber_pct
                            running_min = ber_pct if running_min is None else min(running_min, ber_pct)
                            running_max = ber_pct if running_max is None else max(running_max, ber_pct)

                            is_over = (threshold is not None and ber_pct > threshold)
                            if is_over:
                                over_count += 1
                            over_flag = "" if threshold is None else ("1" if is_over else "0")

                            writer.writerow([
                                ts_str,
                                f"{elapsed:.2f}",
                                actual_mode,
                                raw_text,
                                f"{value:.6g}",
                                unit,
                                f"{ber_pct:.6f}",
                                over_flag,
                                "OK",
                            ])
                            f.flush()

                            avg = running_sum / len(values)
                            flag_str = " [OVER!]" if is_over else ""
                            extra = f" | over={over_count}" if threshold is not None else ""
                            print(
                                f"[{ts_str}] #{len(values):<5} [{actual_mode:<12}] "
                                f"BER={ber_pct:>7.4f}%{flag_str} | "
                                f"avg={avg:.4f}% min={running_min:.4f}% max={running_max:.4f}%{extra} "
                                f"| raw={raw_text!r}"
                            )

                next_tick += interval
                sleep_s = next_tick - time.monotonic()
                if sleep_s > 0:
                    time.sleep(sleep_s)
                else:
                    # 若单次 OCR 耗时超过间隔，对齐到当前时刻避免连发积压
                    next_tick = time.monotonic()

        except KeyboardInterrupt:
            print("\n[信息] 收到 Ctrl+C，正在保存日志并计算统计汇总...")
        finally:
            ocr.close()

    total_elapsed = time.monotonic() - start_mono
    stats = compute_stats(
        values=values,
        threshold=threshold,
        total_rows=total_rows,
        read_errors=read_errors,
        parse_errors=parse_errors,
        elapsed_s=total_elapsed,
    )
    print_summary(stats)
    print(f"  CSV 已保存至: {out_path}\n")
    return 0


# ---------------------------------------------------------------------------
# 命令行入口
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="DMR Radio 误码率（BER）长时间监测与统计工具（Win32 控件 + 区域 OCR 双模式）"
    )
    p.add_argument(
        "--mode",
        choices=["auto", "win32", "uia", "ocr"],
        help="采集模式（auto=优先控件文本，失败回退 OCR）",
    )
    p.add_argument(
        "--hwnd",
        type=lambda s: int(s, 0),
        help="目标控件窗口句柄（支持十进制或 0x 十六进制）",
    )
    p.add_argument(
        "--bbox",
        help="OCR 屏幕区域: x1,y1,x2,y2",
    )
    p.add_argument(
        "--interval",
        type=float,
        default=1.0,
        help="采样间隔秒数（默认 1.0）",
    )
    p.add_argument(
        "--duration",
        type=float,
        default=0.0,
        help="总监测时长秒数（默认 0，不限直到 Ctrl+C）",
    )
    p.add_argument(
        "--threshold",
        type=float,
        help="误码率告警阈值（%%），例如 1 或 5",
    )
    p.add_argument(
        "--regex",
        help="自定义提取数值的正则表达式（优先取第 1 个捕获组）",
    )
    p.add_argument(
        "--unit",
        choices=["auto", "percent", "ratio"],
        default="auto",
        help="数值单位（percent=已是百分比，ratio=小数比例需乘100，默认 auto）",
    )
    p.add_argument(
        "--only-changed",
        action="store_true",
        help="仅在数值或文本变化时记录一行",
    )
    p.add_argument(
        "--out",
        help="指定输出 CSV 文件路径（默认 ber_logs/ber_YYYYMMDD_HHMMSS.csv）",
    )
    p.add_argument(
        "--no-save-config",
        action="store_true",
        help="不覆盖 ber_logs/last_config.json",
    )
    p.add_argument(
        "--summary",
        metavar="CSV_FILE",
        help="仅对已有 CSV 日志文件生成统计汇总并退出",
    )
    p.add_argument(
        "--cli",
        action="store_true",
        help="使用命令行交互向导（无参数运行默认启动 GUI 界面）",
    )
    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    if args.summary:
        return summarize_csv(args.summary, threshold=args.threshold)

    if sys.platform != "win32":
        print("[错误] 本工具依赖 Windows 窗口/截图接口，仅支持 Windows 运行。")
        return 1

    enable_dpi_awareness()

    has_target = bool(args.hwnd or args.bbox)
    if not has_target and not args.cli:
        gui_path = os.path.join(SCRIPT_DIR, "dmr_ber_monitor_gui.py")
        if os.path.isfile(gui_path):
            if SCRIPT_DIR not in sys.path:
                sys.path.insert(0, SCRIPT_DIR)
            import dmr_ber_monitor_gui

            return dmr_ber_monitor_gui.main()

    if has_target:
        mode = args.mode
        if not mode:
            mode = "auto" if args.hwnd else "ocr"
        if args.regex:
            re.compile(args.regex)
        bbox = list(parse_bbox(args.bbox)) if args.bbox else None
        cfg: Dict = {
            "mode": mode,
            "hwnd": args.hwnd,
            "window_title": get_top_window_title(args.hwnd) if args.hwnd and is_window_valid(args.hwnd) else "",
            "class_name": get_window_class(args.hwnd) if args.hwnd and is_window_valid(args.hwnd) else "",
            "bbox": bbox,
            "interval": max(0.1, args.interval),
            "duration": max(0.0, args.duration),
            "threshold": args.threshold,
            "regex": args.regex,
            "unit": args.unit,
            "only_changed": args.only_changed,
        }
        return run_monitor(cfg, out_path=args.out, save_cfg=not args.no_save_config)

    # 交互式向导
    ocr = ScreenOCR()
    uia = UIAReader()
    try:
        cfg = interactive_wizard(ocr, uia)
    except (KeyboardInterrupt, EOFError):
        print("\n已取消。")
        return 0
    except Exception as exc:
        print(f"\n[错误] {exc}")
        return 1
    finally:
        ocr.close()

    return run_monitor(cfg, out_path=args.out, save_cfg=not args.no_save_config)


if __name__ == "__main__":
    raise SystemExit(main())
