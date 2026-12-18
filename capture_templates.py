"""Capture named 7x7 block templates by clicking cells in a board preview."""

import glob
import os
import time

import cv2
import mss
import numpy as np
import win32api
import win32con
import win32gui

from guide import GRID_SIZE, WINDOW_HINT, crop_percent, find_game_window, load_config, wait_for_foreground


TEMPLATE_DIR = os.path.join(os.path.dirname(__file__), "templates")
WINDOW_NAME = "Capture Match-3 Templates"
KEY_LABELS = {
    ord("1"): ("red", "red"),
    ord("2"): ("yellow", "yellow"),
    ord("3"): ("cyan", "cyan"),
    ord("4"): ("navy", "navy"),
    ord("5"): ("white", "white"),
    ord("6"): ("bomb", "BOMB"),
    ord("7"): ("line", "LINE"),
    ord("8"): ("rainbow", "RAINBOW"),
}


def next_template_path(name):
    os.makedirs(TEMPLATE_DIR, exist_ok=True)
    candidate = os.path.join(TEMPLATE_DIR, f"{name}.png")
    if not os.path.exists(candidate):
        return candidate
    index = 1
    while True:
        candidate = os.path.join(TEMPLATE_DIR, f"{name}_{index}.png")
        if not os.path.exists(candidate):
            return candidate
        index += 1


def active_template_type(selected):
    for key_code, (template_name, display_name) in KEY_LABELS.items():
        if win32api.GetAsyncKeyState(key_code) & 0x8000:
            if key_code == ord("7"):
                if win32api.GetAsyncKeyState(win32con.VK_SHIFT) & 0x8000:
                    return "line_h", "LINE_H"
                if win32api.GetAsyncKeyState(win32con.VK_CONTROL) & 0x8000:
                    return "line_v", "LINE_V"
            return template_name, display_name
    return selected


def main():
    config = load_config()
    window = find_game_window(config.get("window_title_hint", WINDOW_HINT))
    if not window:
        raise RuntimeError("Game window not found; start the game first")
    hwnd, title, window_rect = window
    if not wait_for_foreground(hwnd):
        raise RuntimeError("Bring the game window to the foreground and retry")

    left, top, right, bottom = window_rect
    with mss.MSS() as sct:
        frame = np.asarray(sct.grab({
            "left": left,
            "top": top,
            "width": right - left,
            "height": bottom - top,
        }))
    screenshot = cv2.cvtColor(frame, cv2.COLOR_BGRA2BGR)
    board_image = crop_percent(screenshot, window_rect, config["board_rect"])
    display_height, display_width = board_image.shape[:2]
    header_height = 54
    scale = min(1050 / display_width, 850 / (display_height + header_height), 1.0)
    preview_size = (int(display_width * scale), int((display_height + header_height) * scale))
    selected = [KEY_LABELS[ord("1")]]
    message = ["숫자키를 누른 채 칸 클릭 | Shift+7: 가로줄 | Ctrl+7: 세로줄"]
    cell_width = display_width / GRID_SIZE
    cell_height = display_height / GRID_SIZE

    def on_click(event, x, y, _flags, _param):
        if event != cv2.EVENT_LBUTTONDOWN:
            return
        image_x = int(x / scale)
        image_y = int(y / scale) - header_height
        if image_y < 0 or image_x < 0 or image_x >= display_width or image_y >= display_height:
            return
        row = min(GRID_SIZE - 1, int(image_y / cell_height))
        col = min(GRID_SIZE - 1, int(image_x / cell_width))
        template_name, display_name = active_template_type(selected[0])
        y0, y1 = int(row * cell_height), int((row + 1) * cell_height)
        x0, x1 = int(col * cell_width), int((col + 1) * cell_width)
        cell = board_image[y0:y1, x0:x1]
        margin_y = max(1, int(cell.shape[0] * 0.05))
        margin_x = max(1, int(cell.shape[1] * 0.05))
        template = cell[margin_y:-margin_y, margin_x:-margin_x]
        path = next_template_path(template_name)
        if cv2.imwrite(path, template):
            message[0] = f"Saved {os.path.basename(path)} from row {row + 1}, col {col + 1}"
            print(message[0])

    cv2.namedWindow(WINDOW_NAME, cv2.WINDOW_NORMAL)
    cv2.resizeWindow(WINDOW_NAME, *preview_size)
    try:
        cv2.setWindowProperty(WINDOW_NAME, cv2.WND_PROP_TOPMOST, 1)
    except cv2.error:
        pass
    cv2.setMouseCallback(WINDOW_NAME, on_click)
    cv_hwnd = win32gui.FindWindow(None, WINDOW_NAME)
    if cv_hwnd:
        screen_width = win32api.GetSystemMetrics(0)
        win32gui.SetWindowPos(
            cv_hwnd,
            win32con.HWND_TOPMOST,
            max(0, screen_width - preview_size[0] - 10),
            70,
            preview_size[0],
            preview_size[1],
            win32con.SWP_SHOWWINDOW,
        )

    print(f"Template capture source: {title}")
    print("Choose a class with 1-8, then click a cell. Repeated samples get _1, _2, ... suffixes.")
    print("For directional lines, hold Shift+7 for LINE_H or Ctrl+7 for LINE_V. Press q to quit.")
    while True:
        selected_key = cv2.waitKey(1) & 0xFF
        if selected_key in KEY_LABELS:
            selected[0] = KEY_LABELS[selected_key]
        if selected_key == ord("q"):
            break

        header = np.zeros((header_height, display_width, 3), dtype=np.uint8)
        header[:] = (26, 34, 39)
        preview = np.vstack((header, board_image.copy()))
        cv2.putText(preview, message[0][:95], (10, 20), cv2.FONT_HERSHEY_SIMPLEX, 0.48, (245, 245, 245), 1, cv2.LINE_AA)
        selected_text = f"Selected: {selected[0][1]} ({selected[0][0]}) | saved: {len(glob.glob(os.path.join(TEMPLATE_DIR, '*.png')))}"
        cv2.putText(preview, selected_text, (10, 43), cv2.FONT_HERSHEY_SIMPLEX, 0.48, (115, 230, 255), 1, cv2.LINE_AA)
        if scale < 1:
            preview = cv2.resize(preview, preview_size, interpolation=cv2.INTER_AREA)
        cv2.imshow(WINDOW_NAME, preview)
        time.sleep(0.01)

    cv2.destroyAllWindows()


if __name__ == "__main__":
    main()