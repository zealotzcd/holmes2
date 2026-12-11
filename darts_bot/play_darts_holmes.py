import argparse
import ctypes
import math
import os
import subprocess
import sys
import time
from dataclasses import dataclass
from typing import Optional, Tuple

import numpy as np
from PIL import Image, ImageGrab
import win32api
import win32con
import win32gui
import win32process

# Enable Per-Monitor DPI Awareness so window coordinates match ImageGrab pixels 1:1
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# Standard dartboard clockwise segment order starting from top (12 o'clock)
SEGMENTS = [20, 1, 18, 4, 13, 6, 10, 15, 2, 17, 3, 19, 7, 16, 8, 11, 14, 9, 12, 5]

# Normalized proportions measured from HOLMES2 (used as fallback & relative ratios)
DEFAULT_BULL_NX = 0.31347
DEFAULT_BULL_NY = 0.40877
DEFAULT_RX_DOUBLE_NORM = 0.19303
DEFAULT_RY_DOUBLE_NORM = 0.25713
RATIO_TRIPLE_TO_DOUBLE = 0.6166
RATIO_OUTER_BULL_TO_DOUBLE = 0.080
RATIO_INNER_BULL_TO_DOUBLE = 0.032

# Power bar normalized inner region inside game viewport
DEFAULT_BAR_NX1 = 0.0175
DEFAULT_BAR_NX2 = 0.0265
DEFAULT_BAR_NY1 = 0.2500
DEFAULT_BAR_NY2 = 0.5600

# Linear physics mapping from recorded HOLMES2 throws:
# land_y_norm = Y_INTERCEPT + Y_SLOPE * bar_fill
# Measured: fill=0.9163 -> y=0.0970; fill=0.5463 -> y=0.3490
# Slope = -0.6811, Intercept = 0.7211
Y_SLOPE = -0.6811
Y_INTERCEPT = 0.7211

VK_TOGGLE = win32con.VK_F8  # F8: Start / Pause
VK_QUIT = win32con.VK_F9    # F9: Exit


# ---------------- SendInput (Hardware Scan Code for DOSBox-X SDL2) ----------------
PUL = ctypes.POINTER(ctypes.c_ulong)


class KeyBdInput(ctypes.Structure):
    _fields_ = [
        ("wVk", ctypes.c_ushort),
        ("wScan", ctypes.c_ushort),
        ("dwFlags", ctypes.c_ulong),
        ("time", ctypes.c_ulong),
        ("dwExtraInfo", PUL),
    ]


class HardwareInput(ctypes.Structure):
    _fields_ = [
        ("uMsg", ctypes.c_ulong),
        ("wParamL", ctypes.c_short),
        ("wParamH", ctypes.c_ushort),
    ]


class MouseInput(ctypes.Structure):
    _fields_ = [
        ("dx", ctypes.c_long),
        ("dy", ctypes.c_long),
        ("mouseData", ctypes.c_ulong),
        ("dwFlags", ctypes.c_ulong),
        ("time", ctypes.c_ulong),
        ("dwExtraInfo", PUL),
    ]


class Input_I(ctypes.Union):
    _fields_ = [("ki", KeyBdInput), ("mi", MouseInput), ("hi", HardwareInput)]


class Input(ctypes.Structure):
    _fields_ = [("type", ctypes.c_ulong), ("ii", Input_I)]


KEYEVENTF_SCANCODE = 0x0008
KEYEVENTF_KEYUP = 0x0002
SCAN_SPACE = 0x39


def press_space(hold_s: float = 0.035):
    extra = ctypes.c_ulong(0)
    ii_down = Input_I()
    ii_down.ki = KeyBdInput(0, SCAN_SPACE, KEYEVENTF_SCANCODE, 0, ctypes.pointer(extra))
    x_down = Input(ctypes.c_ulong(1), ii_down)

    ii_up = Input_I()
    ii_up.ki = KeyBdInput(0, SCAN_SPACE, KEYEVENTF_SCANCODE | KEYEVENTF_KEYUP, 0, ctypes.pointer(extra))
    x_up = Input(ctypes.c_ulong(1), ii_up)

    ctypes.windll.user32.SendInput(1, ctypes.pointer(x_down), ctypes.sizeof(x_down))
    time.sleep(hold_s)
    ctypes.windll.user32.SendInput(1, ctypes.pointer(x_up), ctypes.sizeof(x_up))


def is_pressed(vk: int) -> bool:
    return (win32api.GetAsyncKeyState(vk) & 0x8000) != 0


# ---------------- Window & Viewport Calibration ----------------
@dataclass
class Calibration:
    hwnd: int
    client_bbox: Tuple[int, int, int, int]
    # Game viewport inside screen coordinates (black bars stripped)
    gx: int
    gy: int
    gw: int
    gh: int
    # Bullseye & double-ring radii in normalized game viewport coords (0..1)
    cx: float
    cy: float
    rx_double: float
    ry_double: float
    # Power bar inner region in screen coordinates
    bar_bbox: Tuple[int, int, int, int]
    # Hand X-axis ROI in screen coordinates
    hand_bbox: Tuple[int, int, int, int]
    hand_x_norm_start: float
    hand_x_norm_end: float


def get_dosbox_pids():
    pids = set()
    try:
        out = subprocess.check_output(
            ["tasklist", "/FO", "CSV", "/NH"],
            text=True,
            encoding="gbk",
            errors="ignore",
        )
        for line in out.splitlines():
            parts = [p.strip('"') for p in line.split('","')]
            if len(parts) >= 2 and "dosbox" in parts[0].lower():
                try:
                    pids.add(int(parts[1]))
                except ValueError:
                    pass
    except Exception:
        pass
    return pids


def find_dosbox_window():
    dosbox_pids = get_dosbox_pids()
    candidates = []

    def cb(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return True
        title = win32gui.GetWindowText(hwnd) or ""
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        rect = win32gui.GetWindowRect(hwnd)
        w, h = rect[2] - rect[0], rect[3] - rect[1]
        if w < 100 or h < 100:
            return True
        if pid in dosbox_pids or "dosbox" in title.lower():
            candidates.append((hwnd, pid, title, w * h))
        return True

    win32gui.EnumWindows(cb, None)
    if not candidates:
        return None
    candidates.sort(key=lambda x: x[3], reverse=True)
    return candidates[0]


def get_client_bbox(hwnd: int) -> Tuple[int, int, int, int]:
    left, top, right, bottom = win32gui.GetClientRect(hwnd)
    pt_tl = win32gui.ClientToScreen(hwnd, (left, top))
    pt_br = win32gui.ClientToScreen(hwnd, (right, bottom))
    return (pt_tl[0], pt_tl[1], pt_br[0], pt_br[1])


def grab_rgb(bbox: Tuple[int, int, int, int]) -> np.ndarray:
    return np.array(ImageGrab.grab(bbox=bbox, all_screens=True).convert("RGB"))


def strip_black_bars(img: np.ndarray) -> Tuple[int, int, int, int]:
    """Detect non-black game viewport inside DOSBox client image."""
    gray = img.max(axis=2)
    row_active = (gray > 12).mean(axis=1) > 0.05
    col_active = (gray > 12).mean(axis=0) > 0.05
    ys = np.where(row_active)[0]
    xs = np.where(col_active)[0]
    if len(xs) < 100 or len(ys) < 100:
        return 0, 0, img.shape[1], img.shape[0]
    x1, x2 = int(xs[0]), int(xs[-1]) + 1
    y1, y2 = int(ys[0]), int(ys[-1]) + 1
    return x1, y1, x2 - x1, y2 - y1


def calibrate_window(hwnd: int) -> Calibration:
    cbbox = get_client_bbox(hwnd)
    full_img = grab_rgb(cbbox)
    ox, oy, gw, gh = strip_black_bars(full_img)
    gx, gy = cbbox[0] + ox, cbbox[1] + oy
    game_img = full_img[oy:oy + gh, ox:ox + gw]

    # 1. Detect bullseye center dynamically (bright red dot near expected location)
    cx, cy = DEFAULT_BULL_NX, DEFAULT_BULL_NY
    sy1, sy2 = int(0.35 * gh), int(0.47 * gh)
    sx1, sx2 = int(0.25 * gw), int(0.38 * gw)
    patch = game_img[sy1:sy2, sx1:sx2]
    red_mask = (patch[:, :, 0] > 140) & (patch[:, :, 1] < 65) & (patch[:, :, 2] < 65)
    rys, rxs = np.where(red_mask)
    if len(rxs) >= 15:
        cy = (sy1 + float(rys.mean())) / gh
        cx = (sx1 + float(rxs.mean())) / gw

    # 2. Detect ry_double dynamically along vertical column above bullseye (20 segment)
    ry_double = DEFAULT_RY_DOUBLE_NORM
    col_x = int(round(cx * gw))
    if 0 <= col_x < gw:
        col = game_img[:int(cy * gh), max(0, col_x - 1):min(gw, col_x + 2)].mean(axis=1)
        is_red = (col[:, 0] > 125) & (col[:, 1] < 75) & (col[:, 2] < 75)
        red_ys = np.where(is_red)[0]
        if len(red_ys) > 0:
            splits = np.where(np.diff(red_ys) > 3)[0] + 1
            groups = np.split(red_ys, splits)
            # Topmost red band above bullseye near r_y in [0.22..0.29] is D20
            for g in groups:
                r_cand = cy - float(g.mean()) / gh
                if 0.22 <= r_cand <= 0.29:
                    ry_double = r_cand
                    break

    # 3. Detect rx_double dynamically along horizontal row right of bullseye (6 segment)
    rx_double = DEFAULT_RX_DOUBLE_NORM
    row_y = int(round(cy * gh))
    if 0 <= row_y < gh:
        row = game_img[max(0, row_y - 1):min(gh, row_y + 2), int(cx * gw):].mean(axis=0)
        is_green = (row[:, 1] > 85) & (row[:, 0] < 75) & (row[:, 2] < 75)
        green_xs = np.where(is_green)[0]
        if len(green_xs) > 0:
            splits = np.where(np.diff(green_xs) > 3)[0] + 1
            groups = np.split(green_xs, splits)
            for g in reversed(groups):
                r_cand = float(g.mean()) / gw
                if 0.16 <= r_cand <= 0.23:
                    rx_double = r_cand
                    break

    # 4. Power bar inner bbox in screen coordinates
    bar_bbox = (
        gx + int(DEFAULT_BAR_NX1 * gw),
        gy + int(DEFAULT_BAR_NY1 * gh),
        gx + int(DEFAULT_BAR_NX2 * gw),
        gy + int(DEFAULT_BAR_NY2 * gh),
    )

    # 5. Hand ROI at bottom of board (narrow vertical strip for 150+ FPS capture)
    hx1_n, hx2_n = 0.06, 0.58
    hand_bbox = (
        gx + int(hx1_n * gw),
        gy + int(0.75 * gh),
        gx + int(hx2_n * gw),
        gy + int(0.92 * gh),
    )

    return Calibration(
        hwnd=hwnd,
        client_bbox=cbbox,
        gx=gx,
        gy=gy,
        gw=gw,
        gh=gh,
        cx=cx,
        cy=cy,
        rx_double=rx_double,
        ry_double=ry_double,
        bar_bbox=bar_bbox,
        hand_bbox=hand_bbox,
        hand_x_norm_start=hx1_n,
        hand_x_norm_end=hx2_n,
    )


# ---------------- Board Geometry & 301 Strategy ----------------
def target_to_norm_xy(cal: Calibration, target: str) -> Tuple[float, float]:
    """Convert target like 'T20', 'D16', 'S5', 'DBULL', 'SBULL' to normalized (x, y)."""
    target = target.upper()
    if target == "DBULL":
        return cal.cx, cal.cy
    if target == "SBULL":
        # Aim right below inner bull inside outer bull
        return cal.cx, cal.cy + cal.ry_double * 0.055

    ring = target[0]
    seg = int(target[1:])
    idx = SEGMENTS.index(seg)
    # 20 is at -90 deg (top), clockwise +18 deg per segment
    angle = math.radians(idx * 18.0 - 90.0)

    if ring == "D":
        r_ratio = 1.000
    elif ring == "T":
        r_ratio = RATIO_TRIPLE_TO_DOUBLE
    elif ring == "S":
        # Fat outer single bed (between triple and double, very forgiving!)
        r_ratio = 0.81
    else:
        raise ValueError(f"Unknown target: {target}")

    tx = cal.cx + cal.rx_double * r_ratio * math.cos(angle)
    ty = cal.cy + cal.ry_double * r_ratio * math.sin(angle)
    return tx, ty


def score_from_norm_xy(cal: Calibration, nx: float, ny: float) -> Tuple[int, str, bool]:
    """Compute (points, label, is_double) from normalized landing coordinates."""
    dx = (nx - cal.cx) / cal.rx_double
    dy = (ny - cal.cy) / cal.ry_double
    r = math.hypot(dx, dy)

    if r <= RATIO_INNER_BULL_TO_DOUBLE * 1.25:
        return 50, "DBULL", True
    if r <= RATIO_OUTER_BULL_TO_DOUBLE * 1.15:
        return 25, "SBULL", False
    if r > 1.05:
        return 0, "MISS", False

    # Angle clockwise from 12 o'clock (-90 deg)
    ang_deg = (math.degrees(math.atan2(dy, dx)) + 90.0) % 360.0
    seg_idx = int(((ang_deg + 9.0) % 360.0) // 18.0)
    seg = SEGMENTS[seg_idx]

    if 0.975 <= r <= 1.025:
        return seg * 2, f"D{seg}", True
    if abs(r - RATIO_TRIPLE_TO_DOUBLE) <= 0.022:
        return seg * 3, f"T{seg}", False
    return seg, f"S{seg}", False


# Embedded 12x16 bitmaps of HOLMES2 chalkboard white chalk digits 0-9
_PACKED_DIGIT_TEMPLATES = {
    "0": "07c1fe3cf387787707f07e07e07e07e07e0fe0ef1e7fc7f8",
    "1": "07f3ff3fc07c07c07c3fc3fc3e03e03e03e0fe0fe0f80f80",
    "2": "1fe3fe78e00e01e01c03c0780601c03c0380780780ffffff",
    "3": "3fc7fe7be01c0781f81fe01e00f00700f00e01e03c1f8fc0",
    "4": "306306706706606e0ec0feffffe33c00c03c03c03c038038",
    "5": "3ff3ff3807807807f83fc03e01e00e00e01e03c0787f8fc0",
    "6": "01e03e07c0f00e01c03c07f07fe7fff07e03e0679e7fc180",
    "7": "ffffffe0f00f00e00e01e01e01c03c038038038078060060",
    "8": "1ff1cf1c71cf1fe1fc0781f81fc79e71ef0ee0ef1efbe7fc",
    "9": "1fe3fe707e07e06e3effc7fc1fc0380780f01e01e03c0700",
}

_DIGIT_TEMPLATES = {
    k: np.array([int(c) for c in f"{int(h, 16):0192b}"], dtype=np.uint8).reshape(16, 12)
    for k, h in _PACKED_DIGIT_TEMPLATES.items()
}


def read_score_roi(game_img: np.ndarray, nx1: float, nx2: float) -> Optional[int]:
    """OCR a white chalk score from a normalized horizontal ROI on the chalkboard."""
    h, w, _ = game_img.shape
    crop = game_img[int(0.150 * h):int(0.182 * h), int(nx1 * w):int(nx2 * w)]
    mask = (crop[:, :, 0] > 160) & (crop[:, :, 1] > 160) & (crop[:, :, 2] > 160)
    cols = np.where(mask.any(axis=0))[0]
    if len(cols) == 0:
        return None

    splits = np.where(np.diff(cols) > 1)[0] + 1
    groups = np.split(cols, splits)
    digits_str = ""
    min_conf = 1.0

    for g in groups:
        c1, c2 = int(g[0]), int(g[-1]) + 1
        sub = mask[:, c1:c2]
        rows = np.where(sub.any(axis=1))[0]
        if len(rows) < 6 or (c2 - c1) < 3:
            continue
        r1, r2 = int(rows[0]), int(rows[-1]) + 1
        box = sub[r1:r2, :].astype(np.uint8) * 255
        pil_img = Image.fromarray(box).resize((12, 16), Image.BILINEAR)
        arr = (np.array(pil_img) > 100).astype(np.uint8)

        best_d, best_sc = None, -1.0
        for d_char, tmpl in _DIGIT_TEMPLATES.items():
            inter = int(np.logical_and(arr, tmpl).sum())
            union = int(np.logical_or(arr, tmpl).sum())
            sc = inter / max(1, union)
            if sc > best_sc:
                best_sc = sc
                best_d = d_char
        if best_d is None:
            return None
        min_conf = min(min_conf, best_sc)
        digits_str += best_d

    if not digits_str or min_conf < 0.45:
        return None
    val = int(digits_str)
    return val if 0 <= val <= 999 else None


def read_holmes_score(game_img: np.ndarray) -> Optional[int]:
    """OCR Holmes's actual score directly from the chalkboard."""
    return read_score_roi(game_img, 0.690, 0.770)


def read_opp_score(game_img: np.ndarray) -> Optional[int]:
    """OCR Opponent's actual score directly from the chalkboard."""
    return read_score_roi(game_img, 0.810, 0.890)


# Normalized row centers for Cricket chalkboard: 20, 19, 18, 17, 16, 15, Bull
_CRICKET_ROW_Y = {
    20: 0.1995,
    19: 0.2357,
    18: 0.2732,
    17: 0.3108,
    16: 0.3484,
    15: 0.3859,
    25: 0.4249,
}


def _classify_cricket_cell(cell_rgb: np.ndarray) -> int:
    """Classify a Cricket mark cell into 0 (empty), 1 (/), 2 (X), or 3 (circled X)."""
    white = (cell_rgb[:, :, 0] > 155) & (cell_rgb[:, :, 1] > 155) & (cell_rgb[:, :, 2] > 155)
    density = float(white.mean())
    # Measured densities in 0.032 x 0.031 cell: empty=0.000, /=0.050, X=0.111, circled_X=0.211
    if density < 0.015:
        return 0
    if density < 0.080:
        return 1
    if density < 0.155:
        return 2
    return 3


def read_cricket_board(game_img: np.ndarray) -> Tuple[Optional[int], Optional[int], dict, dict]:
    """Read (holmes_score, opp_score, holmes_marks, opp_marks) from the Cricket chalkboard."""
    h, w, _ = game_img.shape
    h_score = read_holmes_score(game_img)
    o_score = read_opp_score(game_img)
    h_marks = {}
    o_marks = {}
    half_h = 0.0155
    for k, cy in _CRICKET_ROW_Y.items():
        y1 = int((cy - half_h) * h)
        y2 = int((cy + half_h) * h)
        h_cell = game_img[y1:y2, int(0.722 * w):int(0.754 * w)]
        o_cell = game_img[y1:y2, int(0.848 * w):int(0.880 * w)]
        h_marks[k] = _classify_cricket_cell(h_cell)
        o_marks[k] = _classify_cricket_cell(o_cell)
    return h_score, o_score, h_marks, o_marks


# Build exact Double-Out checkout tables (1, 2, and 3 darts)
_ALL_DOUBLES = [(f"D{n}", n * 2) for n in (20, 16, 18, 10, 8, 12, 14, 6, 4, 2, 19, 17, 15, 13, 11, 9, 7, 5, 3, 1)] + [("DBULL", 50)]
_DOUBLE_MAP = {pts: name for name, pts in _ALL_DOUBLES}

# Ordered list of all non-finish darts, prioritizing T20 (max score), then singles for clean setups, then other triples
_SCORING_DARTS = (
    [("T20", 60)]
    + [(f"S{n}", n) for n in range(20, 0, -1)]
    + [("SBULL", 25)]
    + [(f"T{n}", n * 3) for n in range(19, 0, -1)]
    + [("DBULL", 50)]
    + [(f"D{n}", n * 2) for n in range(20, 0, -1)]
)

# Favorite finish doubles priority (lower index = easier/preferred)
_FAV_DOUBLES = [40, 32, 36, 16, 20, 24, 8, 12, 4, 50, 28, 18, 10, 6, 2, 38, 34, 30, 26, 22, 14]


def _double_rank(pts: int) -> int:
    try:
        return _FAV_DOUBLES.index(pts)
    except ValueError:
        return 99


_TARGET_POINTS = {
    "T20": 60,
    "DBULL": 50,
    "SBULL": 25,
}


# All valid single-dart Straight-Out finishes (prefer wide Singles 1..20 first!)
_SINGLE_FINISHING_MAP = {n: f"S{n}" for n in range(1, 21)}
_ONE_DART_FINISH_MAP = {}
for n in range(1, 21):
    _ONE_DART_FINISH_MAP[n] = f"S{n}"
_ONE_DART_FINISH_MAP[25] = "SBULL"
_ONE_DART_FINISH_MAP[50] = "DBULL"
for n in range(11, 21):
    if n * 2 not in _ONE_DART_FINISH_MAP:
        _ONE_DART_FINISH_MAP[n * 2] = f"D{n}"
for n in range(7, 21):
    if n * 3 not in _ONE_DART_FINISH_MAP:
        _ONE_DART_FINISH_MAP[n * 3] = f"T{n}"


def choose_301_target(remaining: int, darts_left: int, power_target: str = "T20") -> str:
    """
    Straight-Out Strategy (wide Single-zone priority for finishing!):
      1. If remaining can be finished purely with 1x Singles (S1..S20) in <= darts_left darts:
         - 1..20 (darts_left >= 1): S{remaining}
         - 21..40 (darts_left >= 2): S{remaining - 20} -> leaves S20 (center, zero horizontal bust risk)
         - 41..60 (darts_left >= 3): S20 -> leaves 21..40 (2 Singles)
      2. Else if finishable in <= darts_left darts using a high dart + Single(s), prioritize leaving a Single!
      3. Else (non-finishing round): throw user's chosen `power_target` (T20 / DBULL / SBULL).
    """
    power_pts = _TARGET_POINTS.get(power_target, 60)

    # 1. Pure 1x Single finish (1, 2, or 3 darts) — widest & safest target!
    if 1 <= remaining <= 20:
        return f"S{remaining}"
    if darts_left >= 2 and 21 <= remaining <= 40:
        # First dart leaves S20 (20) for the last dart; no single on board can bust Dart 1
        return f"S{remaining - 20}"
    if darts_left >= 3 and 41 <= remaining <= 60:
        return "S20"

    # 2. 1-dart non-single finish (when only 1 dart left and remaining > 20)
    if darts_left == 1 and remaining in _ONE_DART_FINISH_MAP:
        return _ONE_DART_FINISH_MAP[remaining]

    # 3. 2-dart finish (darts_left >= 2, remaining > 40): prefer leaving a wide Single (1..20)!
    if darts_left >= 2:
        # 3a. Try user's power_target first if it leaves a 1-dart Single (1..20)
        if 1 <= remaining - power_pts <= 20:
            return power_target
        # 3b. Any scoring dart that leaves a 1-dart Single (1..20), preferring T20/DBULL/SBULL/Triples
        best_2_single = None
        for name, pts in _SCORING_DARTS:
            rem2 = remaining - pts
            if 1 <= rem2 <= 20:
                is_pref = 0 if name == power_target else 1
                # Prefer leaving S20..S16 (large singles whose neighbors won't bust)
                leave_penalty = 0 if rem2 >= 16 else (20 - rem2)
                rank = (is_pref, leave_penalty, -pts)
                if best_2_single is None or rank < best_2_single[0]:
                    best_2_single = (rank, name)
        if best_2_single is not None:
            return best_2_single[1]
        # 3c. Fallback: any 2-dart finish into _ONE_DART_FINISH_MAP (e.g. T20 + DBULL = 110)
        if (remaining - power_pts) in _ONE_DART_FINISH_MAP:
            return power_target
        for name, pts in _SCORING_DARTS:
            if (remaining - pts) in _ONE_DART_FINISH_MAP:
                return name

    # 4. 3-dart finish (darts_left >= 3, 61 <= remaining <= 180):
    if darts_left >= 3 and remaining <= 180:
        # Prefer power_target if remaining - power_pts <= 40 (leaves 2 pure Singles!)
        if 1 <= remaining - power_pts <= 40:
            return power_target
        # Otherwise prefer power_target if remaining - power_pts can still finish in 2 darts
        if remaining - power_pts <= 120:
            rem1 = remaining - power_pts
            if rem1 >= 1 and (rem1 <= 40 or any((rem1 - p2) in _ONE_DART_FINISH_MAP for _, p2 in _SCORING_DARTS)):
                return power_target
        # Try high triples / DBULL to leave a 2-dart finish (preferring <= 40 pure Singles)
        for first_name, first_pts in [("T20", 60), ("T19", 57), ("T18", 54), ("DBULL", 50), ("T17", 51)]:
            rem1 = remaining - first_pts
            if 1 <= rem1 <= 40:
                return first_name
        for first_name, first_pts in [("T20", 60), ("T19", 57), ("T18", 54), ("DBULL", 50), ("T17", 51)]:
            rem1 = remaining - first_pts
            if rem1 >= 1 and any((rem1 - p2) in _ONE_DART_FINISH_MAP for _, p2 in _SCORING_DARTS):
                return first_name

    # 5. Non-finishing round -> throw user's chosen power_target (without busting)!
    if remaining - power_pts >= 1:
        return power_target
    if remaining - 25 >= 1:
        return "SBULL"
    return f"S{min(20, max(1, remaining))}"


CRICKET_ORDER = [20, 19, 18, 17, 16, 15, 25]


def _aim_to_close(num: int, cur_marks: int) -> str:
    """Best dart to advance/close a Cricket number."""
    if num == 25:
        return "DBULL"
    need = 3 - cur_marks
    return f"T{num}" if need >= 2 else f"S{num}"


def _aim_to_score(num: int) -> str:
    """Best dart to rack up points on an open Cricket number."""
    return "DBULL" if num == 25 else f"T{num}"


def choose_cricket_target(
    h_marks: dict,
    o_marks: dict,
    h_score: int = 0,
    o_score: int = 0,
) -> str:
    """
    Pro Cricket (米老鼠) strategy using live chalkboard state:
      1. If behind on points (h_score < o_score):
         - Score on the highest-value number we have closed that opponent hasn't closed yet.
         - Otherwise, close the highest-value number neither has closed yet (to unlock scoring).
      2. If ahead or tied (h_score >= o_score):
         - First close any high-value number opponent already closed (stop opponent from scoring!).
         - Otherwise close remaining unclosed numbers in order 20 -> 19 -> 18 -> 17 -> 16 -> 15 -> Bull.
    """
    # Score order by point value: Bull (25) > 20 > 19 > 18 > 17 > 16 > 15
    score_priority = [20, 19, 18, 17, 16, 15, 25]

    if h_score < o_score:
        # 1a. Attack an open number we already closed (prefer T20=60 over DBULL=50!)
        for num in score_priority:
            if h_marks[num] >= 3 and o_marks[num] < 3:
                return _aim_to_score(num)
        # 1b. No scoring number open -> close highest number opponent hasn't closed yet
        for num in score_priority:
            if h_marks[num] < 3 and o_marks[num] < 3:
                return _aim_to_close(num, h_marks[num])

    # Ahead or tied (or no opponent-open numbers left):
    # 2a. Defense: close any number opponent has already closed so they can't score on us
    for num in score_priority:
        if o_marks[num] >= 3 and h_marks[num] < 3:
            return _aim_to_close(num, h_marks[num])

    # 2b. Close our remaining unclosed numbers in descending order
    for num in CRICKET_ORDER:
        if h_marks[num] < 3:
            return _aim_to_close(num, h_marks[num])

    # 2c. All 7 closed on our side (fallback if somehow still playing)
    for num in score_priority:
        if o_marks[num] < 3:
            return _aim_to_score(num)
    return "T20"


def update_cricket_marks(marks: dict, label: str) -> int:
    """Update Holmes's Cricket marks from a dart landing label. Returns marks gained."""
    if label == "DBULL":
        marks[25] += 2
        return 2
    if label == "SBULL":
        marks[25] += 1
        return 1
    if len(label) >= 2 and label[0] in ("S", "D", "T") and label[1:].isdigit():
        num = int(label[1:])
        if num in marks:
            mult = {"S": 1, "D": 2, "T": 3}[label[0]]
            marks[num] += mult
            return mult
    return 0


def format_cricket_marks(marks: dict) -> str:
    parts = []
    for k in CRICKET_ORDER:
        name = "B" if k == 25 else str(k)
        parts.append(f"{name}:{min(3, marks[k])}/3")
    return " ".join(parts)


# ---------------- Vision Helpers ----------------
def get_bar_fill(cal: Calibration) -> float:
    bar = grab_rgb(cal.bar_bbox)
    is_red = (bar[:, :, 0] > 150) & (bar[:, :, 1] < 70) & (bar[:, :, 2] < 70)
    row_red = is_red.mean(axis=1) > 0.5
    return float(row_red.sum()) / max(1, len(row_red))


def get_tray_colors(cal: Calibration, game_img: np.ndarray) -> Tuple[int, int]:
    """Return (blue_pixels, red_pixels) in the bottom-right dart tray."""
    h, w, _ = game_img.shape
    tray = game_img[int(0.82 * h):int(0.99 * h), int(0.60 * w):int(0.97 * w)]
    r = tray[:, :, 0].astype(np.int16)
    g = tray[:, :, 1].astype(np.int16)
    b = tray[:, :, 2].astype(np.int16)
    blue_px = int(((b - r > 30) & (b - g > 20) & (b > 70)).sum())
    # Bright red dart flights (exclude brown wood wall/barrels)
    red_px = int(((r - g > 75) & (r - b > 75) & (r > 140)).sum())
    return blue_px, red_px


def detect_hand_blue_x(cal: Calibration, hand_img: np.ndarray) -> Optional[float]:
    """Detect blue dart flights in Holmes's moving hand and return normalized X."""
    r = hand_img[:, :, 0].astype(np.int16)
    g = hand_img[:, :, 1].astype(np.int16)
    b = hand_img[:, :, 2].astype(np.int16)
    blue = (b - r > 28) & (b - g > 12) & (b > 65)
    cnt = int(blue.sum())
    if cnt < 40:
        return None
    _, xs = np.where(blue)
    frac = float(xs.mean()) / hand_img.shape[1]
    return cal.hand_x_norm_start + frac * (cal.hand_x_norm_end - cal.hand_x_norm_start)


def is_dartboard_screen(cal: Calibration, game_img: np.ndarray) -> bool:
    """Return True if the dartboard screen is still active (red bullseye + green outer bull present)."""
    h, w, _ = game_img.shape
    cx_i, cy_i = int(round(cal.cx * w)), int(round(cal.cy * h))
    r_box = max(12, int(0.035 * h))
    y1, y2 = max(0, cy_i - r_box), min(h, cy_i + r_box)
    x1, x2 = max(0, cx_i - r_box), min(w, cx_i + r_box)
    patch = game_img[y1:y2, x1:x2]
    if patch.size == 0:
        return False
    red_px = int(((patch[:, :, 0] > 135) & (patch[:, :, 1] < 70) & (patch[:, :, 2] < 70)).sum())
    green_px = int(((patch[:, :, 1] > 85) & (patch[:, :, 0] < 75) & (patch[:, :, 2] < 75)).sum())
    return red_px >= 10 and green_px >= 20


def wait_for_dart_landed(cal: Calibration, min_wait: float = 1.65, max_wait: float = 3.2) -> np.ndarray:
    """Wait until the parabolic dart flight finishes and the board pixels become completely static."""
    time.sleep(min_wait)
    t0 = time.perf_counter()
    bbox = (cal.gx, cal.gy, cal.gx + cal.gw, cal.gy + cal.gh)
    prev = grab_rgb(bbox)
    h, w, _ = prev.shape
    x1, x2, y1, y2 = int(0.04 * w), int(0.58 * w), int(0.02 * h), int(0.77 * h)
    prev_b = prev[y1:y2, x1:x2].astype(np.int16)

    while time.perf_counter() - t0 < (max_wait - min_wait):
        time.sleep(0.15)
        cur = grab_rgb(bbox)
        cur_b = cur[y1:y2, x1:x2].astype(np.int16)
        changed = int((np.abs(cur_b - prev_b).sum(axis=2) > 50).sum())
        if changed < 15:
            return cur
        prev = cur
        prev_b = cur_b
    return prev


def find_new_dart_landing(
    cal: Calibration, before_game: np.ndarray, after_game: np.ndarray
) -> Optional[Tuple[float, float]]:
    """Diff board region before vs after throw to find the newly landed dart tip."""
    h, w, _ = before_game.shape
    x1, x2 = int(0.04 * w), int(0.58 * w)
    y1, y2 = int(0.02 * h), int(0.77 * h)
    b_crop = before_game[y1:y2, x1:x2].astype(np.int16)
    a_crop = after_game[y1:y2, x1:x2].astype(np.int16)
    diff = np.abs(a_crop - b_crop).sum(axis=2) > 95
    ys, xs = np.where(diff)
    if len(xs) < 40 or len(xs) > 3500:
        return None
    land_x = (x1 + float(xs.mean())) / w
    # Dart tip is at the bottom of the stuck dart sprite
    land_y = (y1 + float(np.percentile(ys, 97))) / h
    return land_x, land_y


# ---------------- Core Auto-Throw Routine ----------------
def throw_one_dart(
    cal: Calibration,
    target_x: float,
    target_y: float,
    x_bias: float,
    y_fill_bias: float,
) -> Tuple[bool, float, float]:
    """
    Execute one full dart throw:
      1. Press SPACE to start hand moving right
      2. Track hand X at high FPS -> press SPACE at target_x
      3. Track power bar fill at high FPS -> press SPACE at target_fill
    Returns (success, used_x, used_fill).
    """
    target_fill = (target_y - Y_INTERCEPT) / Y_SLOPE + y_fill_bias
    target_fill = max(0.05, min(0.96, target_fill))
    adj_target_x = target_x + x_bias

    # Step 1: Start hand moving
    press_space(0.035)

    # Step 2: Wait for hand to appear and track X at high FPS
    t_start = time.perf_counter()
    prev_x = None
    prev_t = None
    vx_est = 0.235  # norm width / sec (from recording)
    locked_x = adj_target_x

    # Wait for hand to appear (timeout 2.5s)
    while time.perf_counter() - t_start < 2.5:
        if is_pressed(VK_QUIT):
            return False, 0.0, 0.0
        now = time.perf_counter()
        hx = detect_hand_blue_x(cal, grab_rgb(cal.hand_bbox))
        if hx is not None:
            if prev_x is not None and (now - prev_t) > 0.005:
                dx = hx - prev_x
                if dx > 0.001:
                    inst_v = dx / (now - prev_t)
                    if 0.08 < inst_v < 0.80:
                        vx_est = 0.7 * vx_est + 0.3 * inst_v
            prev_x = hx
            prev_t = now

            # Lead compensation (~35ms capture + key registration latency)
            lead_x = vx_est * 0.035
            if hx >= adj_target_x - lead_x:
                press_space(0.035)
                locked_x = hx
                break
        time.sleep(0.002)
    else:
        print("  [警告] 等待手部出现超时！")
        return False, 0.0, 0.0

    # Step 3: Wait for power bar to start rising and lock Y at target_fill
    t_bar_start = time.perf_counter()
    prev_f = 0.0
    prev_ft = t_bar_start
    vf_est = 0.90  # fill / sec (from recording)
    locked_fill = target_fill

    # Brief pause so DOSBox registers X-stop before reading bar
    time.sleep(0.05)

    while time.perf_counter() - t_bar_start < 3.0:
        if is_pressed(VK_QUIT):
            return False, locked_x, 0.0
        now = time.perf_counter()
        fill = get_bar_fill(cal)
        if fill > 0.01:
            if prev_f > 0.01 and (now - prev_ft) > 0.005:
                df = fill - prev_f
                if df > 0.005:
                    inst_vf = df / (now - prev_ft)
                    if 0.25 < inst_vf < 3.0:
                        vf_est = 0.7 * vf_est + 0.3 * inst_vf
            prev_f = fill
            prev_ft = now

            # Lead compensation (~40ms for bar step + SendInput)
            lead_f = vf_est * 0.040
            if fill >= target_fill - lead_f:
                press_space(0.035)
                locked_fill = fill
                break
        time.sleep(0.002)
    else:
        print("  [警告] 等待力度条超时！")
        return False, locked_x, 0.0

    return True, locked_x, locked_fill


# ---------------- Main Match Loop (301 / 501 / Cricket) ----------------
def main():
    parser = argparse.ArgumentParser(description="HOLMES2 Auto Darts Bot (301 / 501 / Cricket)")
    parser.add_argument("--mode", choices=["301", "501", "cricket"], default=None)
    parser.add_argument("--target", choices=["T20", "DBULL", "SBULL"], default=None)
    args = parser.parse_args()

    mode = args.mode
    if mode is None:
        print("=" * 60)
        print("  HOLMES2 (玫瑰纹身) 飞镖自动脚本 (自适应窗口校准)")
        print("=" * 60)
        print("请选择游戏模式：")
        print("  [1] 301 (减分赛，刷分 + 最后一轮精准结镖)")
        print("  [2] 501 (减分赛，刷分 + 最后一轮精准结镖)")
        print("  [3] Cricket (米老鼠，20~15 + 红心极速关门)")
        ch = input("请输入选项 (1/2/3，默认 1): ").strip()
        mode = {"1": "301", "2": "501", "3": "cricket"}.get(ch, "301")

    power_target = args.target
    if mode in ("301", "501") and power_target is None:
        print()
        print("请选择每轮刷分主攻目标：")
        print("  [1] 3倍20分 (T20 = 60分，单轮最高 180)")
        print("  [2] 牛眼x2 / 内红心 (DBULL = 50分，单轮最高 150，容错高)")
        print("  [3] 牛眼 / 外红心 (SBULL = 25分，单轮最高 75)")
        tch = input("请输入选项 (1/2/3，默认 1): ").strip()
        power_target = {"1": "T20", "2": "DBULL", "3": "SBULL"}.get(tch, "T20")
    elif power_target is None:
        power_target = "T20"

    target_desc = {
        "T20": "3倍20分 (T20=60)",
        "DBULL": "牛眼x2/内红心 (DBULL=50)",
        "SBULL": "牛眼/外红心 (SBULL=25)",
    }[power_target]
    mode_label = {"301": "301 减分赛", "501": "501 减分赛", "cricket": "Cricket 米老鼠"}[mode]
    print("=" * 60)
    print(f"  HOLMES2 飞镖自动脚本 - 当前模式: {mode_label}")
    print("=" * 60)

    win = find_dosbox_window()
    if not win:
        print("[错误] 未找到正在运行的 DOSBox 窗口，请先打开游戏并保持可见。")
        input("按回车键退出...")
        return

    hwnd, pid, title, _ = win
    print(f"[已找到窗口] PID={pid} | {title}")
    if mode in ("301", "501"):
        print(f"[策略] 非结镖轮 3 镖主攻 {target_desc}，最后一轮直接读取黑板实际剩余分数精准结镖！")
    else:
        print("[策略] 按 T20 -> T19 -> T18 -> T17 -> T16 -> T15 -> 红心 顺序极速全关！")
    print()
    print("使用说明：")
    print("  1. 切回 DOSBox-X 游戏窗口（确保在福尔摩斯蓝色回合）")
    print("  2. 按 [F8] 启动自动投镖（运行中再按 [F8] 可暂停/恢复）")
    print("  3. 按 [F9] 随时强制停止退出")
    print()
    print("等待按下 [F8] 启动...")

    while not is_pressed(VK_TOGGLE):
        if is_pressed(VK_QUIT):
            return
        time.sleep(0.02)
    while is_pressed(VK_TOGGLE):
        time.sleep(0.02)

    # Bring DOSBox to foreground
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    time.sleep(0.15)

    cal = calibrate_window(hwnd)
    init_game = grab_rgb((cal.gx, cal.gy, cal.gx + cal.gw, cal.gy + cal.gh))

    default_score = 501 if mode == "501" else 301
    if mode in ("301", "501"):
        ocr_init = read_holmes_score(init_game)
        remaining = ocr_init if ocr_init is not None else default_score
        extra_info = f"| 黑板读取福尔摩斯当前分数={remaining}"
        h_score, o_score = 0, 0
        h_marks = {k: 0 for k in CRICKET_ORDER}
        o_marks = {k: 0 for k in CRICKET_ORDER}
    else:
        remaining = 0
        hs, os_, h_marks, o_marks = read_cricket_board(init_game)
        h_score = hs if hs is not None else 0
        o_score = os_ if os_ is not None else 0
        extra_info = f"| Cricket 黑板: 我方={h_score} 对手={o_score} | 我方[{format_cricket_marks(h_marks)}]"

    print(
        f"[校准完成] 画面=({cal.gx},{cal.gy},{cal.gw}x{cal.gh}) "
        f"红心=({cal.cx:.4f},{cal.cy:.4f}) "
        f"双倍环半径=({cal.rx_double:.4f},{cal.ry_double:.4f}) "
        f"{extra_info}"
    )

    # Adaptive calibration offsets (pre-tuned to HOLMES2 center, gentle 0.10 smoothing to avoid chasing RNG scatter)
    x_bias = -0.0063
    y_fill_bias = 0.0200
    paused = False
    round_num = 1
    last_cbbox = cal.client_bbox

    while not is_pressed(VK_QUIT):
        # Toggle pause with F8
        if is_pressed(VK_TOGGLE):
            paused = not paused
            print("\n>>> [已暂停] 按 [F8] 继续，按 [F9] 退出" if paused else "\n>>> [继续运行]")
            while is_pressed(VK_TOGGLE):
                time.sleep(0.02)
            time.sleep(0.2)

        if paused:
            time.sleep(0.05)
            continue

        # Auto-recalibrate if user manually resized or moved DOSBox window
        cur_cbbox = get_client_bbox(hwnd)
        if cur_cbbox != last_cbbox:
            print("[检测到窗口移动/缩放] 正在重新校准...")
            time.sleep(0.2)
            cal = calibrate_window(hwnd)
            last_cbbox = cal.client_bbox
            print(
                f"[重新校准完成] 画面=({cal.gx},{cal.gy},{cal.gw}x{cal.gh}) "
                f"红心=({cal.cx:.4f},{cal.cy:.4f}) "
                f"双倍环=({cal.rx_double:.4f},{cal.ry_double:.4f})"
            )

        game_img = grab_rgb((cal.gx, cal.gy, cal.gx + cal.gw, cal.gy + cal.gh))
        if not is_dartboard_screen(cal, game_img):
            time.sleep(0.4)
            check2 = grab_rgb((cal.gx, cal.gy, cal.gx + cal.gw, cal.gy + cal.gh))
            if not is_dartboard_screen(cal, check2):
                print("\n>>> 检测到已退出飞镖画面（比赛结束），脚本自动停止！")
                return
            continue

        blue_px, red_px = get_tray_colors(cal, game_img)
        bar_fill = get_bar_fill(cal)

        # Wait while it's Opponent's turn (red darts in tray)
        if red_px > 250 and blue_px < 100:
            time.sleep(0.2)
            continue

        # Holmes's turn detected (blue darts in tray & bar empty -> ready to start round/dart)
        if blue_px > 250 and bar_fill < 0.03:
            round_start_score = remaining
            if mode in ("301", "501"):
                print(f"\n========== 第 {round_num} 轮开始 ({mode_label} | 当前剩余 {remaining} 分) ==========")
            else:
                hs, os_, h_marks, o_marks = read_cricket_board(game_img)
                if hs is not None:
                    h_score = hs
                if os_ is not None:
                    o_score = os_
                print(
                    f"\n========== 第 {round_num} 轮开始 (Cricket | 比分 {h_score}:{o_score}) ==========\n"
                    f"  我方: {format_cricket_marks(h_marks)}\n"
                    f"  对手: {format_cricket_marks(o_marks)}"
                )

            for dart_i in range(1, 4):
                if is_pressed(VK_QUIT):
                    break

                # Re-check window size before each dart
                cur_cbbox = get_client_bbox(hwnd)
                if cur_cbbox != last_cbbox:
                    cal = calibrate_window(hwnd)
                    last_cbbox = cal.client_bbox

                # Wait until power bar is empty (ready for dart_i)
                t_wait = time.perf_counter()
                while get_bar_fill(cal) > 0.03 and time.perf_counter() - t_wait < 4.0:
                    if is_pressed(VK_QUIT):
                        break
                    time.sleep(0.05)

                before_game = grab_rgb((cal.gx, cal.gy, cal.gx + cal.gw, cal.gy + cal.gh))
                darts_left = 4 - dart_i

                if mode in ("301", "501"):
                    ocr_before = read_holmes_score(before_game)
                    if ocr_before is not None:
                        remaining = ocr_before
                        if dart_i == 1:
                            round_start_score = remaining
                    if remaining == 0:
                        print(f"\n>>> 黑板显示福尔摩斯已归零获胜！脚本自动停止。")
                        return
                    target = choose_301_target(remaining, darts_left, power_target)
                    status_str = f"黑板实际剩余={remaining}"
                else:
                    hs, os_, h_marks, o_marks = read_cricket_board(before_game)
                    if hs is not None:
                        h_score = hs
                    if os_ is not None:
                        o_score = os_
                    if all(m >= 3 for m in h_marks.values()) and h_score >= o_score:
                        print(f"\n>>> Cricket 已全关且比分领先 ({h_score}:{o_score}) 获胜！脚本自动停止。")
                        return
                    target = choose_cricket_target(h_marks, o_marks, h_score, o_score)
                    status_str = f"比分={h_score}:{o_score} | 我方[{format_cricket_marks(h_marks)}]"

                tx, ty = target_to_norm_xy(cal, target)
                print(
                    f"  [飞镖 #{dart_i}] {status_str} -> 目标={target} "
                    f"(x={tx:.4f}, y={ty:.4f}) | 偏移=(dx={x_bias:+.4f}, df={y_fill_bias:+.4f})"
                )

                ok, used_x, used_f = throw_one_dart(cal, tx, ty, x_bias, y_fill_bias)
                if not ok:
                    break

                # Wait until parabolic flight finishes and board is completely static
                after_game = wait_for_dart_landed(cal)
                if not is_dartboard_screen(cal, after_game):
                    print("\n>>> 飞镖落地后画面已切出（比赛胜利/结束），脚本自动停止！")
                    return
                landing = find_new_dart_landing(cal, before_game, after_game)

                busted = False
                won = False
                if landing is not None:
                    lx, ly = landing
                    pts, label, is_dbl = score_from_norm_xy(cal, lx, ly)
                    err_x = lx - tx
                    err_y = ly - ty
                    print(
                        f"    -> 实际落点: {label} ({pts}分) "
                        f"pos=({lx:.4f},{ly:.4f}) 偏差=(dx={err_x:+.4f}, dy={err_y:+.4f})"
                    )

                    # Gentle adaptive smoothing (0.10) to track drift without chasing built-in RNG scatter
                    if abs(err_x) < 0.08:
                        x_bias = max(-0.05, min(0.05, x_bias - 0.10 * err_x))
                    if abs(err_y) < 0.16:
                        # Y_SLOPE is negative: if landed too low (err_y > 0), need MORE fill (+)
                        err_fill = err_y / Y_SLOPE
                        y_fill_bias = max(-0.14, min(0.14, y_fill_bias - 0.10 * err_fill))

                    if mode in ("301", "501"):
                        new_rem = remaining - pts
                        if new_rem == 0:
                            remaining = 0
                            won = True
                        elif new_rem < 0:
                            busted = True
                            remaining = round_start_score
                        else:
                            remaining = new_rem
                    else:
                        gained = update_cricket_marks(h_marks, label)
                        print(f"    -> 预计进度 (+{gained}): {format_cricket_marks(h_marks)}")
                        if all(m >= 3 for m in h_marks.values()) and h_score >= o_score:
                            won = True
                else:
                    print("    -> [提示] 未检测到新飞镖落点（可能脱靶或遮挡）。")

                # Wait briefly for "得 X 点 / 按任一键" prompt, then press SPACE to advance
                time.sleep(0.55)
                pre_space = grab_rgb((cal.gx, cal.gy, cal.gx + cal.gw, cal.gy + cal.gh))
                if not is_dartboard_screen(cal, pre_space):
                    print("\n>>> 画面已切出（比赛胜利/结束），脚本自动停止！")
                    return
                press_space(0.04)
                time.sleep(0.55)

                post_game = grab_rgb((cal.gx, cal.gy, cal.gx + cal.gw, cal.gy + cal.gh))
                if not is_dartboard_screen(cal, post_game):
                    print("\n>>> 画面已切出（比赛胜利/结束），脚本自动停止！")
                    return

                if mode in ("301", "501"):
                    # Sync with real chalkboard score after advancing
                    ocr_post = read_holmes_score(post_game)
                    if ocr_post is not None:
                        if ocr_post == 0:
                            won = True
                        elif ocr_post == round_start_score and remaining != round_start_score:
                            busted = True
                        remaining = ocr_post
                        print(f"    -> 黑板确认剩余分数: {remaining}")

                    if won:
                        print(f"\n>>> {mode} 已归零获胜！脚本自动停止。")
                        return
                    if busted:
                        print(f"    -> [爆镖 BUST] 本轮结束，剩余分数保持 {remaining}")
                        break
                else:
                    hs, os_, h_marks, o_marks = read_cricket_board(post_game)
                    if hs is not None:
                        h_score = hs
                    if os_ is not None:
                        o_score = os_
                    print(f"    -> 黑板确认: 比分={h_score}:{o_score} | 我方[{format_cricket_marks(h_marks)}]")
                    if won or (all(m >= 3 for m in h_marks.values()) and h_score >= o_score):
                        print(f"\n>>> Cricket 已全关且比分领先 ({h_score}:{o_score}) 获胜！脚本自动停止。")
                        return

            round_num += 1
            print(f"========== 第 {round_num - 1} 轮结束，等待对手投镖... ==========")
            time.sleep(0.8)
            continue

        # If blue darts are visible AND bar is still red -> waiting on "按任一键" after a dart
        if blue_px > 250 and bar_fill >= 0.03:
            time.sleep(0.4)
            press_space(0.04)
            time.sleep(0.4)
            continue

        time.sleep(0.1)

    print("\n>>> 已按下 [F9]，脚本退出。")


if __name__ == "__main__":
    main()
