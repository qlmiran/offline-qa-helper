# -*- coding: utf-8 -*-
"""
Portable Offline QA Helper (Windows 10/11 x64).
- Auto RAM check via GlobalMemoryStatusEx
- Single-start local llama-server.exe (strict CPU mode)
- Global hotkeys via Windows RegisterHotKey (no third-party keyboard hooks)
- Hybrid input: clipboard text first, fallback to calibrated OCR (Tesseract)
- Ultra-compact, non-focus-stealing, click-through tkinter overlay
"""

from __future__ import annotations

import atexit
import ctypes
import ctypes.wintypes as wintypes
import json
import logging
import os
import queue
import socket
import subprocess
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

from PIL import Image, ImageChops, ImageFilter, ImageGrab, ImageOps, ImageStat
import pytesseract

from engine import BookIndex, EngineResult, LocalLLMClient, QAEngine, parse_question_and_options

ROOT_DIR = Path(__file__).resolve().parent.parent
APP_DIR = ROOT_DIR / "app"
DATA_DIR = ROOT_DIR / "data"
OCR_DIR = ROOT_DIR / "ocr"
LLM_DIR = ROOT_DIR / "llm"
TMP_DIR = ROOT_DIR / "tmp"
CONFIG_PATH = APP_DIR / "config.json"

TMP_DIR.mkdir(parents=True, exist_ok=True)
logging.basicConfig(
    filename=str(TMP_DIR / "app.log"),
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    encoding="utf-8",
)
logger = logging.getLogger("qa_main")


class MEMORYSTATUSEX(ctypes.Structure):
    _fields_ = [
        ("dwLength", wintypes.DWORD),
        ("dwMemoryLoad", wintypes.DWORD),
        ("ullTotalPhys", ctypes.c_uint64),
        ("ullAvailPhys", ctypes.c_uint64),
        ("ullTotalPageFile", ctypes.c_uint64),
        ("ullAvailPageFile", ctypes.c_uint64),
        ("ullTotalVirtual", ctypes.c_uint64),
        ("ullAvailVirtual", ctypes.c_uint64),
        ("ullAvailExtendedVirtual", ctypes.c_uint64),
    ]


def get_available_ram_gb() -> float:
    stat = MEMORYSTATUSEX()
    stat.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
    ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat))
    return stat.ullAvailPhys / (1024 ** 3)


MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
MOD_NOREPEAT = 0x4000
WM_HOTKEY = 0x0312
WM_QUIT = 0x0012

VK_MAP = {
    "F1": 0x70, "F2": 0x71, "F3": 0x72, "F4": 0x73,
    "F5": 0x74, "F6": 0x75, "F7": 0x76, "F8": 0x77,
    "F9": 0x78, "F10": 0x79, "F11": 0x7A, "F12": 0x7B,
}


def parse_hotkey(spec: str) -> Tuple[int, int]:
    parts = [p.strip().upper() for p in spec.split("+") if p.strip()]
    mods = MOD_NOREPEAT
    vk = 0
    for p in parts:
        if p in {"CTRL", "CONTROL"}:
            mods |= MOD_CONTROL
        elif p == "SHIFT":
            mods |= MOD_SHIFT
        elif p == "ALT":
            mods |= MOD_ALT
        elif p in VK_MAP:
            vk = VK_MAP[p]
        elif len(p) == 1:
            vk = ord(p)
    return mods, vk


GWL_EXSTYLE = -20
WS_EX_LAYERED = 0x00080000
WS_EX_TRANSPARENT = 0x00000020
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_NOACTIVATE = 0x08000000


def compute_overlay_position(
    ov: Dict[str, Any], w: int, h: int, sw: int, sh: int
) -> Tuple[int, int]:
    if ov.get("custom_x") is not None and ov.get("custom_y") is not None:
        x, y = int(ov["custom_x"]), int(ov["custom_y"])
    else:
        pos = ov.get("position", "bottom_left")
        ox = int(ov.get("offset_x", 8))
        oy = int(ov.get("offset_y", 48))
        if pos == "top_left":
            x, y = ox, oy
        elif pos == "top_right":
            x, y = sw - w - ox, oy
        elif pos == "bottom_right":
            x, y = sw - w - ox, sh - h - oy
        else:
            x, y = ox, sh - h - oy

    x = max(0, min(x, max(0, sw - w)))
    y = max(0, min(y, max(0, sh - h)))
    return x, y


def resolve_capture_bbox(
    cap: Dict[str, Any], cur_sw: int, cur_sh: int
) -> Optional[Tuple[int, int, int, int]]:
    region = cap.get("region")
    if not (isinstance(region, list) and len(region) == 4):
        return None
    x1, y1, x2, y2 = [float(v) for v in region]
    reg_screen = cap.get("region_screen")
    if (
        isinstance(reg_screen, list)
        and len(reg_screen) == 2
        and reg_screen[0]
        and reg_screen[1]
        and float(reg_screen[0]) > 0
        and float(reg_screen[1]) > 0
    ):
        orig_sw, orig_sh = float(reg_screen[0]), float(reg_screen[1])
        if int(orig_sw) != int(cur_sw) or int(orig_sh) != int(cur_sh):
            sx = cur_sw / orig_sw
            sy = cur_sh / orig_sh
            x1, x2 = x1 * sx, x2 * sx
            y1, y2 = y1 * sy, y2 * sy
            logger.info(
                "Scaled capture region from %dx%d to %dx%d: [%d, %d, %d, %d]",
                int(orig_sw), int(orig_sh), cur_sw, cur_sh,
                int(round(x1)), int(round(y1)), int(round(x2)), int(round(y2)),
            )

    ix1 = max(0, min(cur_sw - 1, int(round(x1))))
    iy1 = max(0, min(cur_sh - 1, int(round(y1))))
    ix2 = max(ix1 + 1, min(cur_sw, int(round(x2))))
    iy2 = max(iy1 + 1, min(cur_sh, int(round(y2))))
    return (ix1, iy1, ix2, iy2)


def _strip_red_radio_pixels(img):
    rgb = img.convert("RGB")
    r, g, b = rgb.split()
    max_gb = ImageChops.lighter(g, b)
    diff = ImageChops.subtract(r, max_gb)
    mask_r = r.point(lambda v: 255 if v > 110 else 0)
    mask_d = diff.point(lambda v: 255 if v > 45 else 0)
    red_mask = ImageChops.darker(mask_r, mask_d)
    white_fill = Image.new("RGB", rgb.size, (245, 245, 245))
    rgb.paste(white_fill, mask=red_mask)
    return rgb


def prepare_ocr_image(img, scale: float = 2.0):
    img = _strip_red_radio_pixels(img)
    if scale > 1.0 and max(img.width, img.height) < 2400:
        target_w = min(2400, int(round(img.width * scale)))
        target_h = min(2400, int(round(img.height * scale)))
        resampling = getattr(Image, "Resampling", Image).LANCZOS
        img = img.resize((target_w, target_h), resampling)
    gray = ImageOps.grayscale(img)
    mean_lum = ImageStat.Stat(gray).mean[0]
    if mean_lum < 118.0:
        logger.info("Dark capture detected (mean=%.1f); inverted for OCR.", mean_lum)
        gray = ImageOps.invert(gray)
    gray = ImageOps.autocontrast(gray, cutoff=1)
    gray = gray.filter(ImageFilter.SHARPEN)
    return gray


def apply_overlay_styles(tk_root: tk.Tk) -> None:
    try:
        tk_root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(tk_root.winfo_id())
        if not hwnd:
            hwnd = tk_root.winfo_id()
        style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        new_style = style | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_LAYERED | WS_EX_TRANSPARENT
        ctypes.windll.user32.SetWindowLongW(hwnd, GWL_EXSTYLE, new_style)
    except Exception as e:
        logger.warning("Failed to apply Win32 overlay styles: %s", e)


def _is_port_free(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind((host, port))
            return True
        except OSError:
            return False


def pick_available_port(host: str, preferred_port: int) -> int:
    if _is_port_free(host, preferred_port):
        return preferred_port
    for candidate in range(preferred_port + 1, preferred_port + 50):
        if _is_port_free(host, candidate):
            logger.warning(
                "Port %d on %s is busy; switching to free port %d.",
                preferred_port, host, candidate,
            )
            return candidate
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((host, 0))
        port = int(s.getsockname()[1])
        logger.warning(
            "Ports %d..%d busy on %s; using OS-assigned port %d.",
            preferred_port, preferred_port + 49, host, port,
        )
        return port


class LlamaServerManager:
    def __init__(self, llm_cfg: Dict[str, Any]):
        self.cfg = llm_cfg
        self.proc: Optional[subprocess.Popen] = None
        self._lock = threading.Lock()
        self._stop_event = threading.Event()
        self.client = LocalLLMClient(
            host=llm_cfg.get("host", "127.0.0.1"),
            port=int(llm_cfg.get("port", 8080)),
            timeout_sec=int(llm_cfg.get("timeout_sec", 90)),
        )
        atexit.register(self.stop)

    def _pick_model(self) -> Optional[Path]:
        if not self.cfg.get("enabled", True):
            logger.info("LLM disabled in config.")
            return None

        avail_gb = get_available_ram_gb()
        t4 = float(self.cfg.get("ram_threshold_4b_gb", 3.5))
        t17 = float(self.cfg.get("ram_threshold_1_7b_gb", 2.0))
        models_dir = LLM_DIR / "models"
        m4 = models_dir / self.cfg.get("model_4b", "Qwen3-4B-Q4_K_M.gguf")
        m17 = models_dir / self.cfg.get("model_1_7b", "Qwen3-1.7B-Q4_K_M.gguf")

        logger.info("Available RAM: %.2f GB (thresholds: 4B=%.1f, 1.7B=%.1f)", avail_gb, t4, t17)
        if avail_gb >= t4 and m4.exists():
            logger.info("Selected LLM model: %s", m4.name)
            return m4
        if avail_gb >= t17 and m17.exists():
            logger.info("Selected LLM model: %s", m17.name)
            return m17
        if avail_gb < t17:
            logger.info("Not enough free RAM for LLM; running in fast base/OCR mode.")
        else:
            logger.info("No suitable GGUF model files found in %s; running in fast base/OCR mode.", models_dir)
        return None

    def start(self) -> Optional[LocalLLMClient]:
        server_exe = LLM_DIR / "llama-server.exe"
        if not server_exe.exists():
            logger.info("llama-server.exe not found in %s; LLM disabled.", LLM_DIR)
            return None

        model_path = self._pick_model()
        if model_path is None:
            return None

        host = str(self.cfg.get("host", "127.0.0.1"))
        preferred_port = int(self.cfg.get("port", 8080))
        port = pick_available_port(host, preferred_port)
        self.client = LocalLLMClient(
            host=host,
            port=port,
            timeout_sec=int(self.cfg.get("timeout_sec", 90)),
        )

        base_args = [
            str(server_exe),
            "-m", str(model_path),
            "--device", "none",
            "-ngl", "0",
            "--host", host,
            "--port", str(port),
            "-c", str(int(self.cfg.get("context_size", 2048))),
            "-np", str(int(self.cfg.get("parallel_slots", 1))),
        ]

        attempts = []
        reasoning = str(self.cfg.get("reasoning", "off")).lower()
        if reasoning == "off":
            attempts.append(base_args + ["--reasoning", "off"])
        attempts.append(base_args)

        creationflags = 0x08000000  # CREATE_NO_WINDOW
        timeout = int(self.cfg.get("startup_timeout_sec", 120))
        sub_env = os.environ.copy()
        for proxy_key in (
            "HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY",
            "http_proxy", "https_proxy", "all_proxy",
        ):
            sub_env.pop(proxy_key, None)

        for cmd in attempts:
            if self._stop_event.is_set():
                return None
            logger.info("Starting llama-server: %s", " ".join(cmd))
            try:
                with open(TMP_DIR / "llama_server.log", "w", encoding="utf-8") as log_f:
                    proc = subprocess.Popen(
                        cmd,
                        cwd=str(LLM_DIR),
                        env=sub_env,
                        stdout=log_f,
                        stderr=subprocess.STDOUT,
                        creationflags=creationflags,
                    )
                with self._lock:
                    if self._stop_event.is_set():
                        self.proc = proc
                        break
                    self.proc = proc
            except Exception as e:
                logger.error("Failed to spawn llama-server: %s", e)
                return None

            deadline = time.time() + timeout
            last_logged_err = ""
            while time.time() < deadline:
                if self._stop_event.is_set():
                    self._terminate_proc()
                    return None
                if proc.poll() is not None:
                    logger.warning("llama-server exited early with code %s", proc.returncode)
                    break
                if self.client.is_healthy():
                    if self._stop_event.is_set():
                        self._terminate_proc()
                        return None
                    logger.info("llama-server is ready (%s on %s:%d).", model_path.name, host, port)
                    return self.client
                err = self.client.last_health_error
                if err and err != last_logged_err:
                    logger.info("llama-server healthcheck (%s:%d): %s", host, port, err)
                    last_logged_err = err
                time.sleep(0.5)
            else:
                logger.warning(
                    "llama-server startup timed out after %ds (last healthcheck error: %s)",
                    timeout, self.client.last_health_error or "none",
                )

            self._terminate_proc()

        if self._stop_event.is_set():
            self._terminate_proc()
            return None

        logger.warning("Could not start llama-server; falling back to no-LLM mode.")
        return None

    def _terminate_proc(self) -> None:
        with self._lock:
            proc = self.proc
            self.proc = None

        if proc is None:
            return

        if proc.poll() is None:
            try:
                subprocess.run(
                    ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=0x08000000,
                    timeout=5,
                )
            except Exception:
                pass

            if proc.poll() is None:
                try:
                    proc.terminate()
                    proc.wait(timeout=5)
                except Exception:
                    try:
                        proc.kill()
                        proc.wait(timeout=5)
                    except Exception:
                        pass
            else:
                try:
                    proc.wait(timeout=5)
                except Exception:
                    pass

    def stop(self) -> None:
        self._stop_event.set()
        self._terminate_proc()


class PortableQAApp:
    def __init__(self) -> None:
        self.config = self._load_config()
        self.ui_queue: queue.Queue = queue.Queue()
        self.busy_lock = threading.Lock()
        self.is_busy = False
        self.last_text: str = ""
        self.last_clipboard_seen: str = ""
        self.hide_after_id: Optional[str] = None
        self.stop_event = threading.Event()
        self._shutting_down = False
        self._hotkey_thread: Optional[threading.Thread] = None
        self._hotkey_tid: Optional[int] = None

        tess_exe = OCR_DIR / "tesseract.exe"
        if tess_exe.exists():
            pytesseract.pytesseract.tesseract_cmd = str(tess_exe)
        os.environ["TESSDATA_PREFIX"] = str(OCR_DIR / "tessdata")

        qa_path = DATA_DIR / "qa.json"
        self.qa_items = []
        if qa_path.exists():
            try:
                self.qa_items = json.loads(qa_path.read_text(encoding="utf-8"))
                logger.info("Loaded %d QA items.", len(self.qa_items))
            except Exception as e:
                logger.error("Failed to parse qa.json: %s", e)

        self.book_index = BookIndex(DATA_DIR / "books")
        chunks_n = self.book_index.load()
        logger.info("Indexed %d book chunks.", chunks_n)

        self.llm_mgr = LlamaServerManager(self.config.get("llm", {}))
        self.engine = QAEngine(self.qa_items, self.book_index, None, self.config)
        threading.Thread(target=self._init_llm_bg, daemon=True).start()

        self.root = tk.Tk()
        self._build_overlay()

    def _load_config(self) -> Dict[str, Any]:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))

    def _save_config(self) -> None:
        CONFIG_PATH.write_text(
            json.dumps(self.config, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def _init_llm_bg(self) -> None:
        client = self.llm_mgr.start()
        if client is not None:
            self.engine.llm_client = client

    def _build_overlay(self) -> None:
        ov = self.config.get("overlay", {})
        self.root.overrideredirect(True)
        self.root.attributes("-topmost", True)
        self.root.attributes("-alpha", float(ov.get("alpha", 0.60)))
        bg = ov.get("bg_color", "#1a1a1a")
        self.root.configure(bg=bg)

        self.label = tk.Label(
            self.root,
            text="",
            font=(ov.get("font_family", "Segoe UI"), int(ov.get("font_size", 8))),
            bg=bg,
            fg=ov.get("fg_color", "#cbd5e1"),
            anchor="w",
            justify="left",
            padx=4,
            pady=1,
            bd=0,
            highlightthickness=0,
        )
        self.label.pack()
        self.root.withdraw()
        apply_overlay_styles(self.root)

    def _position_overlay(self) -> None:
        ov = self.config.get("overlay", {})
        self.root.update_idletasks()
        w = self.label.winfo_reqwidth()
        h = self.label.winfo_reqheight()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x, y = compute_overlay_position(ov, w, h, sw, sh)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def _cancel_hide_timer(self) -> None:
        if self.hide_after_id is not None:
            try:
                self.root.after_cancel(self.hide_after_id)
            except Exception:
                pass
            self.hide_after_id = None

    def _hide_overlay(self) -> None:
        self._cancel_hide_timer()
        self.root.withdraw()

    def _show_overlay(self, text: str, muted: bool = False, ms: Optional[int] = None) -> None:
        ov = self.config.get("overlay", {})
        self._cancel_hide_timer()

        fg = ov.get("muted_fg", "#94a3b8") if muted else ov.get("fg_color", "#cbd5e1")
        self.label.config(text=text, fg=fg)
        self._position_overlay()
        self.root.deiconify()
        apply_overlay_styles(self.root)

        duration = int(ms if ms is not None else ov.get("display_ms", 30000))
        if duration > 0:
            self.hide_after_id = self.root.after(duration, self._hide_overlay)

    def _toggle_last(self) -> None:
        if self.root.state() == "normal":
            self._hide_overlay()
        elif self.last_text:
            self._show_overlay(self.last_text, muted=self.last_text.startswith("?"))

    def _read_clipboard_safe(self) -> str:
        try:
            return str(self.root.clipboard_get() or "").strip()
        except Exception:
            return ""

    def _ocr_capture(self, cur_sw: int, cur_sh: int, hid_overlay: bool = False) -> str:
        if hid_overlay:
            time.sleep(0.05)
        cap = self.config.get("capture", {})
        bbox = resolve_capture_bbox(cap, cur_sw, cur_sh)
        img = ImageGrab.grab(bbox=bbox)
        scale = float(cap.get("ocr_scale", 2.0))
        gray = prepare_ocr_image(img, scale=scale)
        lang = cap.get("ocr_lang", "rus+eng")
        return pytesseract.image_to_string(gray, lang=lang, config="--psm 6")

    def _trigger_analyze(self) -> None:
        with self.busy_lock:
            if self.is_busy:
                return
            self.is_busy = True

        cap = self.config.get("capture", {})
        clip_text = ""
        if cap.get("use_clipboard_first", True):
            raw_clip = self._read_clipboard_safe()
            max_clip_chars = int(cap.get("clipboard_max_chars", 1500))
            if raw_clip and len(raw_clip) > max_clip_chars:
                logger.info(
                    "Clipboard text too long (%d chars > %d); skipping clipboard and using OCR.",
                    len(raw_clip),
                    max_clip_chars,
                )
            else:
                lines = [ln for ln in raw_clip.splitlines() if ln.strip()]
                if (
                    raw_clip
                    and raw_clip != self.last_clipboard_seen
                    and len(lines) >= int(cap.get("clipboard_min_lines", 2))
                ):
                    clip_text = raw_clip
                    self.last_clipboard_seen = raw_clip

        hid_overlay = False
        if not clip_text and self.root.state() == "normal":
            self._hide_overlay()
            self.root.update()
            hid_overlay = True
        elif clip_text and self.config.get("overlay", {}).get("show_tiny_dot_while_busy", False):
            self._show_overlay("·", muted=True, ms=0)

        cur_sw = self.root.winfo_screenwidth()
        cur_sh = self.root.winfo_screenheight()
        threading.Thread(
            target=self._analyze_worker,
            args=(clip_text, cur_sw, cur_sh, hid_overlay),
            daemon=True,
        ).start()

    def _analyze_worker(
        self, clip_text: str, cur_sw: int, cur_sh: int, hid_overlay: bool = False
    ) -> None:
        try:
            if clip_text:
                raw_text = clip_text
                logger.info("Analyzing clipboard text (%d chars).", len(raw_text))
            else:
                raw_text = self._ocr_capture(cur_sw, cur_sh, hid_overlay=hid_overlay)
                logger.info("Analyzing OCR text (%d chars).", len(raw_text))

            pq, popts = parse_question_and_options(raw_text)
            opts_preview = " | ".join(o[:25] for o in popts[:6])
            diag = f"Parsed Q={pq[:70]!r} opts({len(popts)})=[{opts_preview}]"
            logger.info("%s", diag[:220])

            res: EngineResult = self.engine.analyze_raw_text(raw_text)
            mode = self.config.get("overlay", {}).get("display_mode", "micro")
            out_text = res.format_overlay(mode=mode)
            logger.info("Result: %s (%s)", out_text, res.debug_info)
            self.ui_queue.put(("show", out_text, res.status != "ok"))
        except Exception as e:
            logger.exception("Analyze worker failed: %s", e)
            self.ui_queue.put(("show", "?т", True))
        finally:
            with self.busy_lock:
                self.is_busy = False

    def _start_calibration(self) -> None:
        cal = tk.Toplevel(self.root)
        cal.attributes("-fullscreen", True)
        cal.attributes("-alpha", 0.01)
        cal.attributes("-topmost", True)
        cal.configure(bg="white", cursor="crosshair")
        cal.focus_force()

        pts = []
        drag_start = [None]

        def close_cal(_event=None):
            try:
                cal.destroy()
            except Exception:
                pass

        def finish_region(p1, p2):
            x1, y1 = min(p1[0], p2[0]), min(p1[1], p2[1])
            x2, y2 = max(p1[0], p2[0]), max(p1[1], p2[1])
            if (x2 - x1) >= 40 and (y2 - y1) >= 40:
                sw = self.root.winfo_screenwidth()
                sh = self.root.winfo_screenheight()
                self.config["capture"]["region"] = [x1, y1, x2, y2]
                self.config["capture"]["region_screen"] = [sw, sh]
                self._save_config()
                logger.info("Saved capture region: %s (screen %dx%d)", [x1, y1, x2, y2], sw, sh)
            close_cal()

        def on_press(event):
            drag_start[0] = (event.x_root, event.y_root)

        def on_release(event):
            start = drag_start[0]
            drag_start[0] = None
            end = (event.x_root, event.y_root)
            if start is not None and abs(end[0] - start[0]) >= 40 and abs(end[1] - start[1]) >= 40:
                finish_region(start, end)
                return
            pts.append(start if start is not None else end)
            if len(pts) == 2:
                finish_region(pts[0], pts[1])

        cal.bind("<ButtonPress-1>", on_press)
        cal.bind("<ButtonRelease-1>", on_release)
        cal.bind("<Button-3>", close_cal)
        cal.bind("<Escape>", close_cal)

    def _hotkey_loop(self) -> None:
        self._hotkey_tid = ctypes.windll.kernel32.GetCurrentThreadId()
        user32 = ctypes.windll.user32
        hk = self.config.get("hotkeys", {})
        bindings = [
            (1, hk.get("analyze", "F8"), "analyze"),
            (2, hk.get("calibrate", "F7"), "calibrate"),
            (3, hk.get("toggle_last", "F9"), "toggle"),
            (4, hk.get("quit", "Ctrl+Shift+Q"), "quit"),
        ]
        id_to_action = {}
        for hk_id, spec, action in bindings:
            mods, vk = parse_hotkey(spec)
            if vk and user32.RegisterHotKey(None, hk_id, mods, vk):
                id_to_action[hk_id] = action
                logger.info("Registered hotkey %s -> %s", spec, action)
            else:
                logger.warning("Failed to register hotkey %s", spec)

        msg = wintypes.MSG()
        try:
            while not self.stop_event.is_set():
                res = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
                if res <= 0:
                    break
                if msg.message == WM_HOTKEY:
                    action = id_to_action.get(msg.wParam)
                    if action:
                        self.ui_queue.put((action,))
        finally:
            for hk_id in id_to_action:
                user32.UnregisterHotKey(None, hk_id)

    def _poll_queue(self) -> None:
        try:
            while True:
                item = self.ui_queue.get_nowait()
                cmd = item[0]
                if cmd == "analyze":
                    self._trigger_analyze()
                elif cmd == "calibrate":
                    self._start_calibration()
                elif cmd == "toggle":
                    self._toggle_last()
                elif cmd == "show":
                    _, text, muted = item
                    self.last_text = text
                    self._show_overlay(text, muted=muted)
                elif cmd == "quit":
                    self.shutdown()
                    return
        except queue.Empty:
            pass
        if not self.stop_event.is_set():
            self.root.after(100, self._poll_queue)

    def shutdown(self) -> None:
        if self._shutting_down:
            return
        self._shutting_down = True
        logger.info("Shutting down QA helper.")
        self.stop_event.set()
        self._cancel_hide_timer()

        if self._hotkey_tid:
            try:
                ctypes.windll.user32.PostThreadMessageW(self._hotkey_tid, WM_QUIT, 0, 0)
            except Exception:
                pass
        if self._hotkey_thread is not None and self._hotkey_thread.is_alive():
            self._hotkey_thread.join(timeout=1.0)

        self.llm_mgr.stop()

        try:
            self.root.quit()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

        logging.shutdown()

    def run(self) -> None:
        self._hotkey_thread = threading.Thread(target=self._hotkey_loop, daemon=True)
        self._hotkey_thread.start()
        self.root.after(100, self._poll_queue)
        print("QA Helper running. Hotkeys: F8=Analyze, F7=Calibrate, F9=Toggle, Ctrl+Shift+Q=Quit")
        try:
            self.root.mainloop()
        finally:
            self.shutdown()


if __name__ == "__main__":
    app = PortableQAApp()
    app.run()
