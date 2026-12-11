import ctypes
import json
import os
import shutil
import subprocess
import time
from PIL import ImageGrab
import win32api
import win32con
import win32gui
import win32process

# Enable DPI awareness so window coordinates match ImageGrab pixels 1:1
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(BASE_DIR, "capture")

# Keys to monitor (VK code -> name)
MONITOR_KEYS = {
    0x01: "MOUSE_LEFT",
    0x02: "MOUSE_RIGHT",
    0x20: "SPACE",
    0x0D: "ENTER",
    0x1B: "ESC",
    0x25: "LEFT",
    0x26: "UP",
    0x27: "RIGHT",
    0x28: "DOWN",
    0x11: "CTRL",
    0x10: "SHIFT",
}
for code in range(0x30, 0x3A):  # 0-9
    MONITOR_KEYS[code] = chr(code)
for code in range(0x41, 0x5B):  # A-Z
    MONITOR_KEYS[code] = chr(code)

VK_START = win32con.VK_F8   # F8 to start recording
VK_STOP = win32con.VK_F9    # F9 to stop recording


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
    # Pick the largest matching window
    candidates.sort(key=lambda x: x[3], reverse=True)
    return candidates[0]


def get_client_bbox(hwnd):
    left, top, right, bottom = win32gui.GetClientRect(hwnd)
    pt_tl = win32gui.ClientToScreen(hwnd, (left, top))
    pt_br = win32gui.ClientToScreen(hwnd, (right, bottom))
    return (pt_tl[0], pt_tl[1], pt_br[0], pt_br[1])


def is_pressed(vk):
    return (win32api.GetAsyncKeyState(vk) & 0x8000) != 0


def main():
    print("=" * 55)
    print("  DOSBox 飞镖过程录制器 (画面 + 按键时间戳)")
    print("=" * 55)

    win = find_dosbox_window()
    if not win:
        print("[错误] 未找到正在运行的 DOSBox 窗口，请先打开 DOSBox 并保持可见（不要最小化）。")
        input("按回车键退出...")
        return

    hwnd, pid, title, _ = win
    bbox = get_client_bbox(hwnd)
    print(f"[已找到窗口] PID={pid} | 标题={title!r}")
    print(f"[窗口客户区] {bbox} (宽={bbox[2]-bbox[0]}, 高={bbox[3]-bbox[1]})")
    print()
    print("操作说明：")
    print("  1. 切换到 DOSBox 飞镖游戏画面（不要遮挡窗口）")
    print("  2. 按 [F8] 开始录制，然后正常打完 1 轮（3 镖）")
    print("  3. 打完后按 [F9] 停止录制（最长自动录制 60 秒）")
    print()
    print("等待按下 [F8] 开始录制...")

    while not is_pressed(VK_START):
        time.sleep(0.02)
    while is_pressed(VK_START):
        time.sleep(0.02)

    if os.path.exists(OUT_DIR):
        shutil.rmtree(OUT_DIR)
    os.makedirs(OUT_DIR, exist_ok=True)

    print(">>> 正在录制！请打飞镖，结束后按 [F9] 停止...")

    t0 = time.perf_counter()
    prev_keys = {vk: is_pressed(vk) for vk in MONITOR_KEYS}
    events = []
    frames = []
    frame_idx = 0
    last_periodic_save = -1.0
    max_duration = 60.0

    def save_frame(reason, elapsed_ms):
        nonlocal frame_idx
        cur_bbox = get_client_bbox(hwnd)
        if cur_bbox[2] <= cur_bbox[0] or cur_bbox[3] <= cur_bbox[1]:
            return None
        img = ImageGrab.grab(bbox=cur_bbox, all_screens=True)
        fname = f"frame_{frame_idx:04d}_{int(elapsed_ms):06d}ms_{reason}.png"
        fpath = os.path.join(OUT_DIR, fname)
        img.save(fpath)
        frame_idx += 1
        info = {
            "file": fname,
            "time_ms": round(elapsed_ms, 1),
            "reason": reason,
            "size": [img.width, img.height],
        }
        frames.append(info)
        return fname

    # Save initial frame
    save_frame("start", 0.0)
    last_periodic_save = 0.0

    try:
        while True:
            now = time.perf_counter()
            elapsed = now - t0
            elapsed_ms = elapsed * 1000.0

            if is_pressed(VK_STOP) or elapsed >= max_duration:
                break

            # Detect key press edges
            for vk, name in MONITOR_KEYS.items():
                down = is_pressed(vk)
                if down and not prev_keys[vk]:
                    fname = save_frame(f"key_{name}", elapsed_ms)
                    ev = {
                        "time_ms": round(elapsed_ms, 1),
                        "type": "key_down",
                        "key": name,
                        "frame": fname,
                    }
                    events.append(ev)
                    print(f"  [{elapsed_ms:7.1f} ms] 检测到按键: {name} -> {fname}")
                prev_keys[vk] = down

            # Periodic capture (~120ms interval -> ~8 FPS, enough to track motion smoothly)
            if elapsed - last_periodic_save >= 0.12:
                save_frame("tick", elapsed_ms)
                last_periodic_save = elapsed

            time.sleep(0.01)
    except KeyboardInterrupt:
        pass

    final_ms = (time.perf_counter() - t0) * 1000.0
    save_frame("end", final_ms)

    meta = {
        "window_title": title,
        "pid": pid,
        "client_bbox": list(get_client_bbox(hwnd)),
        "duration_ms": round(final_ms, 1),
        "total_frames": len(frames),
        "events": events,
        "frames": frames,
    }
    meta_path = os.path.join(OUT_DIR, "session.json")
    with open(meta_path, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    print()
    print(f">>> 录制结束！共保存 {len(frames)} 帧截图，记录 {len(events)} 次按键事件。")
    print(f">>> 数据已保存到: {OUT_DIR}")
    print("录制已完成，可查看 capture/ 目录下的截图与 session.json。")
    input("按回车键退出...")


if __name__ == "__main__":
    main()
