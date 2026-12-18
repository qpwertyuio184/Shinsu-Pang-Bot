"""Shared helpers for independent board and fever calibration tools."""

import json
import os
import tempfile
import time

import cv2
import mss
import numpy as np
import win32api
import win32con
import win32gui


WINDOW_HINT = "도깨비"
GRID_SIZE = 7
CONFIG_PATH = os.path.join(os.path.dirname(__file__), "config.json")
LEGACY_CONFIG_PATH = os.path.join(os.path.dirname(__file__), "grid_config.json")
GUIDE_WINDOW_NAME = "Match-3 Region Calibration"
CROSSHAIR_COLOR = (0, 255, 120)
SELECTION_COLOR = (0, 230, 255)


def load_config():
    config = {}
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, encoding="utf-8") as config_file:
            loaded = json.load(config_file)
        if not isinstance(loaded, dict):
            raise ValueError("config.json must contain a JSON object")
        config.update(loaded)

    if os.path.exists(LEGACY_CONFIG_PATH):
        with open(LEGACY_CONFIG_PATH, encoding="utf-8") as config_file:
            legacy = json.load(config_file)
        if isinstance(legacy, dict):
            if "board_rect" not in config:
                config["board_rect"] = legacy.get("board", legacy)

    if "board_rect" not in config and isinstance(config.get("board"), dict):
        config["board_rect"] = config["board"]
    config.setdefault("window_title_hint", WINDOW_HINT)
    config.setdefault("grid_size", GRID_SIZE)
    return config


def save_region_rect(key, first_point, second_point, window_rect):
    if key not in ("board_rect", "fever_ocr_rect", "moves_ocr_rect"):
        raise ValueError(f"Unsupported region key: {key}")
    first_x, first_y = first_point
    second_x, second_y = second_point
    if second_x <= first_x or second_y <= first_y:
        raise ValueError("Click the top-left corner first, then the bottom-right corner")

    window_left, window_top, window_right, window_bottom = window_rect
    window_width = window_right - window_left
    window_height = window_bottom - window_top
    if window_width <= 0 or window_height <= 0:
        raise ValueError("The game window has invalid dimensions")
    region = {
        "left_pct": round((first_x - window_left) / window_width, 6),
        "top_pct": round((first_y - window_top) / window_height, 6),
        "right_pct": round((second_x - window_left) / window_width, 6),
        "bottom_pct": round((second_y - window_top) / window_height, 6),
    }

    config = load_config()
    config[key] = region
    directory = os.path.dirname(CONFIG_PATH)
    file_descriptor, temp_path = tempfile.mkstemp(prefix="config_", suffix=".json", dir=directory)
    try:
        with os.fdopen(file_descriptor, "w", encoding="utf-8") as config_file:
            json.dump(config, config_file, ensure_ascii=False, indent=2)
            config_file.write("\n")
        os.replace(temp_path, CONFIG_PATH)
    finally:
        if os.path.exists(temp_path):
            os.remove(temp_path)
    return region


def find_game_window(title_hint):
    matches = []
    normalized_hint = title_hint.replace(" ", "").casefold()

    def collect(hwnd, _):
        title = win32gui.GetWindowText(hwnd)
        if not title or not win32gui.IsWindowVisible(hwnd):
            return
        if normalized_hint not in title.replace(" ", "").casefold():
            return
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        if right > left and bottom > top:
            matches.append((hwnd, title, (left, top, right, bottom)))

    win32gui.EnumWindows(collect, None)
    matches.sort(key=lambda entry: ("런처" in entry[1], -(entry[2][2] - entry[2][0]) * (entry[2][3] - entry[2][1])) )
    return matches[0] if matches else None


def wait_for_foreground(hwnd, timeout=30):
    try:
        win32gui.SetForegroundWindow(hwnd)
    except win32gui.error:
        pass
    if win32gui.GetForegroundWindow() == hwnd:
        return True
    print("게임 창을 화면 앞으로 가져와 주세요. 30초 동안 기다립니다.")
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if win32gui.GetForegroundWindow() == hwnd:
            return True
        time.sleep(0.2)
    return False


def monitor_for_rect(sct, window_rect):
    left, top, right, bottom = window_rect
    center_x, center_y = (left + right) // 2, (top + bottom) // 2
    for monitor in sct.monitors[1:]:
        if (
            monitor["left"] <= center_x < monitor["left"] + monitor["width"]
            and monitor["top"] <= center_y < monitor["top"] + monitor["height"]
        ):
            return monitor
    return sct.monitors[1]


def draw_crosshair_guides(canvas, cursor, selection_start=None):
    height, width = canvas.shape[:2]
    cursor_x = min(max(int(cursor[0]), 0), width - 1)
    cursor_y = min(max(int(cursor[1]), 0), height - 1)
    if selection_start is not None:
        start_x = min(max(int(selection_start[0]), 0), width - 1)
        start_y = min(max(int(selection_start[1]), 0), height - 1)
        cv2.rectangle(canvas, (start_x, start_y), (cursor_x, cursor_y), SELECTION_COLOR, 1, cv2.LINE_8)
        cv2.circle(canvas, (start_x, start_y), 4, SELECTION_COLOR, 1, cv2.LINE_8)
    cv2.line(canvas, (0, cursor_y), (width - 1, cursor_y), CROSSHAIR_COLOR, 1, cv2.LINE_8)
    cv2.line(canvas, (cursor_x, 0), (cursor_x, height - 1), CROSSHAIR_COLOR, 1, cv2.LINE_8)
    return canvas


def calibrate_region(region_key, title):
    config = load_config()
    game_window = find_game_window(config.get("window_title_hint", WINDOW_HINT))
    if not game_window:
        raise RuntimeError(f"Game window containing '{WINDOW_HINT}' was not found")
    hwnd, game_title, window_rect = game_window
    if not wait_for_foreground(hwnd):
        raise RuntimeError("The game window did not become foreground")

    with mss.MSS() as sct:
        monitor = monitor_for_rect(sct, window_rect)
        raw_screen = np.asarray(sct.grab(monitor))
    screen = cv2.cvtColor(raw_screen, cv2.COLOR_BGRA2BGR)
    source_height, source_width = screen.shape[:2]
    display_width = monitor["width"]
    display_height = monitor["height"]
    preview_size = (display_width, display_height)
    preview_scale_x = source_width / display_width
    preview_scale_y = source_height / display_height
    window_name = f"{GUIDE_WINDOW_NAME} - {title}"
    points = []
    labels = ["좌상단 모서리", "우하단 모서리"]
    window_state = {"cancel": False}

    def preview_to_screen(x, y):
        return (
            monitor["left"] + int(x * preview_scale_x),
            monitor["top"] + int(y * preview_scale_y),
        )

    def screen_to_preview(point):
        return (
            int((point[0] - monitor["left"]) / preview_scale_x),
            int((point[1] - monitor["top"]) / preview_scale_y),
        )

    def on_mouse(event, x, y, _flags, _param):
        if event == cv2.EVENT_LBUTTONDOWN and len(points) < 2:
            points.append(preview_to_screen(x, y))

    cv2.namedWindow(window_name, cv2.WINDOW_NORMAL)
    cv2.moveWindow(window_name, monitor["left"], monitor["top"])
    cv2.resizeWindow(window_name, *preview_size)
    try:
        cv2.setWindowProperty(window_name, cv2.WND_PROP_FULLSCREEN, cv2.WINDOW_FULLSCREEN)
        cv2.setWindowProperty(window_name, cv2.WND_PROP_TOPMOST, 1)
    except cv2.error:
        pass
    cv2.setMouseCallback(window_name, on_mouse)

    print(f"대상 게임: {game_title}")
    print(f"{title}: {labels[0]}를 클릭한 뒤 {labels[1]}를 클릭하세요. 취소: q")
    try:
        while len(points) < 2 and not window_state["cancel"]:
            canvas = cv2.resize(screen, preview_size, interpolation=cv2.INTER_AREA if source_width > display_width else cv2.INTER_LINEAR)
            cursor_x, cursor_y = win32api.GetCursorPos()
            cursor = screen_to_preview((cursor_x, cursor_y))
            cursor_x = min(max(cursor[0], 0), display_width - 1)
            cursor_y = min(max(cursor[1], 0), display_height - 1)
            first_preview = screen_to_preview(points[0]) if points else None
            draw_crosshair_guides(canvas, (cursor_x, cursor_y), first_preview)
            stage = labels[len(points)]
            cv2.putText(canvas, f"{title}: {stage}  |  q: cancel", (20, 32), cv2.FONT_HERSHEY_SIMPLEX, 0.7, CROSSHAIR_COLOR, 1, cv2.LINE_AA)
            cv2.imshow(window_name, canvas)
            if cv2.waitKey(16) & 0xFF == ord("q"):
                window_state["cancel"] = True
    finally:
        cv2.destroyWindow(window_name)

    if window_state["cancel"]:
        print("Calibration canceled; config.json was not changed.")
        return None

    region = save_region_rect(region_key, points[0], points[1], window_rect)
    print(f"Saved {region_key} to config.json: {region}")
    return region