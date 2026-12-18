"""Real-time, read-only move guidance for a calibrated 7x7 match-3 board."""

import glob
import importlib
import multiprocessing
import os
import re
import time
import zlib
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from threading import Lock

import cv2
import mss
import numpy as np
from PIL import Image, ImageDraw, ImageFont
import win32api
import win32con
import win32gui
from calibration_common import load_config as load_shared_config


GRID_SIZE = 7
COLOR_NAMES = ["red", "yellow", "cyan", "navy", "white"]
WINDOW_HINT = "도깨비"
PREVIEW_NAME = "7x7 Match-3 Guide"
LOCK_MIN_TEMPLATE_SCORE = 0.38
WHITE_MIN_TEMPLATE_SCORE = 0.72
LOCK_MIN_CHANGED_CELLS = 3
FRAME_CONFIRM_DELAY = 0.15
FRAME_CONFIRM_COUNT = 3
SCAN_INTERVAL = 0.15
THINK_TIME = 5.0
MAX_THINK_TIME = 10.0
TOP_CANDIDATES = 10
FIRST_CANDIDATES = 8
SECOND_CANDIDATES = 6
DEEP_STATE_LIMIT = 8
DEEP_ACTION_LIMIT = 5
DEEP_SAMPLES = 10
SAMPLES = 6
MCTS_MAX_DEPTH = 15
MCTS_PUCT = 1.414
MCTS_PRIOR_WEIGHT = 0.35
MCTS_DISCOUNT = 0.35
MCTS_TARGET_ROLLOUTS = 40
MCTS_MIN_ROOT_VISITS = 8
GUIDE_DEBUG = os.environ.get("GUIDE_DEBUG", "0").lower() not in ("0", "false", "no", "off")
REFILL_MIN_SAMPLES = 30
REFILL_EMA_ALPHA = 0.10
REFILL_PROB_MIN = 0.05
REFILL_PROB_MAX = 0.35
SETUP_FIVE_BONUS = 900.0
SETUP_CROSS_BONUS = 650.0
EARLY_SPECIAL_BONUS = 180.0
NEAR_FEVER_BREAKTHROUGH_BONUS = 900.0
PROCESS_WORKERS = max(1, (os.cpu_count() or 1) - 2)
GAME_POINTS_PER_GEM = 20
FEVER_MULTIPLIER = 5.0
LOWER_ROW_BONUS = 3.0
SPECIAL_CENTER_WEIGHT = 25.0
SPECIAL_SYNERGY_WEIGHT = 40.0
FEVER_GAUGE_WEIGHT = 4.0
SPECIAL_ENDGAME_WEIGHT = 50.0
FEVER_SPECIAL_BONUS = 400.0
NORMAL_SPECIAL_CLICK_PENALTY = -5000.0
THIRD_MOVE_DISCOUNT = 0.65
TRIMMED_MEAN_TOP_FRACTION = 0.10
LOWER_ROW_POTENTIAL_WEIGHT = 0.35
CASCADE_POTENTIAL_WEIGHT = 0.20
POTENTIAL_MAX = 1000.0
SPECIAL_LINE_H = "LINE_H"
SPECIAL_LINE_V = "LINE_V"
SPECIAL_RAINBOW = "RAINBOW"
SPECIAL_BOMB = "BOMB"
MIN_TEMPLATE_SCORE = 0.38
AUTO_MATCH_THRESHOLD = 0.68
AUTO_MATCH_SCALES = (0.75, 0.875, 1.0, 1.125, 1.25)
_REFILL_WEIGHTS = [0.20] * len(COLOR_NAMES)
_REFILL_OBSERVED_COUNT = 0
_REFILL_LOCK = Lock()
RAINBOW_BORDER_PERCENT = 0.15
RAINBOW_MAGENTA_H_MIN = 135
RAINBOW_MAGENTA_H_MAX = 170
RAINBOW_MAGENTA_S_MIN = 90
RAINBOW_MAGENTA_V_MIN = 160
RAINBOW_MAGENTA_MIN_PIXELS = 15
TEMPLATE_DIR = os.path.join(os.path.dirname(__file__), "templates")
HISTORY_DIR = os.path.join(os.path.dirname(__file__), "history")
ADJACENT_SWAPS = tuple(
    ((row, col), (next_row, next_col))
    for row in range(GRID_SIZE)
    for col in range(GRID_SIZE)
    for next_row, next_col in ((row, col + 1), (row + 1, col))
    if next_row < GRID_SIZE and next_col < GRID_SIZE
)
GEM_VALUES = (
    "",
    "unknown",
    *COLOR_NAMES,
    "LINE",
    SPECIAL_LINE_H,
    SPECIAL_LINE_V,
    SPECIAL_BOMB,
    SPECIAL_RAINBOW,
    *(f"RAINBOW:{color}" for color in COLOR_NAMES),
)
GEM_TO_INT8 = {gem: index for index, gem in enumerate(GEM_VALUES)}
INT8_TO_GEM = {index: gem for gem, index in GEM_TO_INT8.items()}
INT8_TO_GEM[-1] = "unknown"


@dataclass(frozen=True)
class Pattern:
    color: str
    cells: frozenset
    kind: str
    anchor: tuple


@dataclass(frozen=True)
class Action:
    kind: str
    source: tuple
    target: tuple = None


@dataclass
class Recommendation:
    action: Action
    score: float
    patterns: list
    label: str
    cascades: float = 0.0
    alternative: str = "없음"
    actual_score: float = 0.0
    potential: float = 0.0
    depth: int = 0
    elapsed: float = 0.0
    sample_count: int = 0
    completed_moves: int = 0
    exhaustive_moves: int = 0
    exhaustive_complete: bool = False
    sample_stage_complete: bool = False
    rollout_count: int = 0


def _debug_print(tag, **fields):
    if not GUIDE_DEBUG:
        return
    values = " ".join(
        f"{key}={value}"
        for key, value in fields.items()
    )
    print(f"[GUIDE_DEBUG] {tag} {values}", flush=True)


def board_to_int8(board):
    values = (GEM_TO_INT8.get(gem, -1) for row in board for gem in row)
    return np.fromiter(values, dtype=np.int8, count=GRID_SIZE * GRID_SIZE).reshape((GRID_SIZE, GRID_SIZE))


def board_from_int8(encoded):
    values = np.frombuffer(encoded, dtype=np.int8).reshape((GRID_SIZE, GRID_SIZE))
    return [[INT8_TO_GEM.get(int(value), "unknown") for value in row] for row in values]


def load_config():
    config = load_shared_config()
    if "board_rect" not in config:
        raise ValueError("config.json needs board_rect; run calibrate_board.py")
    return config


def find_game_window(title_hint):
    matches = []
    normalized_hint = title_hint.replace(" ", "").casefold()

    def collect(hwnd, _):
        title = win32gui.GetWindowText(hwnd)
        if not title or not win32gui.IsWindowVisible(hwnd):
            return
        normalized_title = title.replace(" ", "").casefold()
        if normalized_hint in normalized_title:
            left, top, right, bottom = win32gui.GetWindowRect(hwnd)
            if right > left and bottom > top:
                matches.append((hwnd, title, (left, top, right, bottom)))

    win32gui.EnumWindows(collect, None)
    if not matches:
        return None
    matches.sort(key=lambda item: ("런처" in item[1], -(item[2][2] - item[2][0]) * (item[2][3] - item[2][1])))
    return matches[0]


def screen_rect(window_rect, percentages):
    left, top, right, bottom = window_rect
    width, height = right - left, bottom - top
    return (
        int(left + width * percentages["left_pct"]),
        int(top + height * percentages["top_pct"]),
        int(left + width * percentages["right_pct"]),
        int(top + height * percentages["bottom_pct"]),
    )


def capture_frame(sct, window_rect):
    left, top, right, bottom = window_rect
    capture = np.asarray(sct.grab({
        "left": left,
        "top": top,
        "width": right - left,
        "height": bottom - top,
    }))
    return cv2.cvtColor(capture, cv2.COLOR_BGRA2BGR)


def wait_for_foreground(hwnd, timeout=30):
    try:
        win32gui.SetForegroundWindow(hwnd)
    except win32gui.error:
        pass
    if win32gui.GetForegroundWindow() != hwnd:
        print("게임 창을 화면 앞으로 가져와 주세요. 캡처를 기다리는 중입니다...")
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            if win32gui.GetForegroundWindow() == hwnd:
                return True
            time.sleep(0.2)
        return False
    return True


def crop_percent(frame, window_rect, percentages):
    frame_left, frame_top, _, _ = window_rect
    left, top, right, bottom = screen_rect(window_rect, percentages)
    return frame[top - frame_top:bottom - frame_top, left - frame_left:right - frame_left]


@lru_cache(maxsize=64)
def base_color(gem):
    if not gem:
        return ""
    if gem == "unknown":
        return ""
    if gem in ("LINE", SPECIAL_LINE_H, SPECIAL_LINE_V, SPECIAL_BOMB, SPECIAL_RAINBOW) or gem.startswith("RAINBOW:"):
        return "special"
    return gem


def template_kind(filename):
    stem = Path(filename).stem.lower()
    for template_name, kind in (
        ("line_h", SPECIAL_LINE_H),
        ("line_v", SPECIAL_LINE_V),
        ("rainbow", SPECIAL_RAINBOW),
        ("bomb", SPECIAL_BOMB),
        ("line", "LINE"),
        ("red", "red"),
        ("yellow", "yellow"),
        ("cyan", "cyan"),
        ("navy", "navy"),
        ("white", "white"),
    ):
        if stem == template_name or stem.startswith(template_name + "_"):
            return kind
    return None


def load_templates(template_dir=TEMPLATE_DIR):
    templates = []
    for filename in sorted(glob.glob(os.path.join(template_dir, "*.png"))):
        kind = template_kind(filename)
        if kind == SPECIAL_RAINBOW:
            continue
        image = cv2.imread(filename, cv2.IMREAD_GRAYSCALE)
        if kind and image is not None and image.size:
            templates.append((kind, image))
    if not templates:
        raise FileNotFoundError(f"No usable PNG templates in {template_dir}; run capture_templates.py")
    return templates


def _find_template_peaks(frame_gray, templates):
    detections = []
    for kind, template in templates:
        if kind not in COLOR_NAMES or float(np.std(template)) < 1.0:
            continue
        for scale in AUTO_MATCH_SCALES:
            width = max(3, int(round(template.shape[1] * scale)))
            height = max(3, int(round(template.shape[0] * scale)))
            if width > frame_gray.shape[1] or height > frame_gray.shape[0]:
                continue
            resized = cv2.resize(template, (width, height), interpolation=cv2.INTER_AREA if scale < 1 else cv2.INTER_LINEAR)
            if float(np.std(resized)) < 1.0:
                continue
            scores = cv2.matchTemplate(frame_gray, resized, cv2.TM_CCOEFF_NORMED)
            kernel_width = max(3, int(width * 0.65) | 1)
            kernel_height = max(3, int(height * 0.65) | 1)
            local_max = cv2.dilate(scores, np.ones((kernel_height, kernel_width), dtype=np.uint8))
            peak_y, peak_x = np.where((scores >= AUTO_MATCH_THRESHOLD) & (scores >= local_max - 1e-6))
            if peak_x.size == 0:
                continue
            peak_scores = scores[peak_y, peak_x]
            best_indices = np.argsort(peak_scores)[-30:][::-1]
            for index in best_indices:
                x, y = int(peak_x[index]), int(peak_y[index])
                score = float(peak_scores[index])
                center_x, center_y = x + width / 2, y + height / 2
                if any(
                    (center_x - item[0]) ** 2 + (center_y - item[1]) ** 2
                    < (min(width, height, item[3], item[4]) * 0.55) ** 2
                    for item in detections
                ):
                    continue
                detections.append((center_x, center_y, score, width, height, kind))
    detections.sort(key=lambda item: item[2], reverse=True)
    return detections[:300]


def _axis_grid_fits(detections, axis, expected_step, frame_size):
    coordinates = sorted(item[axis] for item in detections)
    if len(coordinates) < 7 or expected_step <= 0:
        return []

    cluster_tolerance = max(2.0, expected_step * 0.16)
    clusters = []
    for coordinate in coordinates:
        if clusters and coordinate - clusters[-1][0] <= cluster_tolerance:
            center, count = clusters[-1]
            clusters[-1] = ((center * count + coordinate) / (count + 1), count + 1)
        else:
            clusters.append((coordinate, 1))
    if len(clusters) < 7:
        return []

    minimum_step = expected_step * 0.72
    maximum_step = expected_step * 1.28
    step_candidates = {
        round(expected_step * factor, 2)
        for factor in (0.8, 0.85, 0.9, 0.95, 1.0, 1.05, 1.1, 1.15, 1.2)
    }
    for left_index, (left, _left_count) in enumerate(clusters):
        for right, _right_count in clusters[left_index + 1:]:
            distance = right - left
            for intervals in range(1, GRID_SIZE):
                step = distance / intervals
                if minimum_step <= step <= maximum_step:
                    step_candidates.add(round(step, 2))

    ranked = {}
    cluster_centers = np.asarray([item[0] for item in clusters], dtype=np.float32)
    cluster_counts = np.asarray([item[1] for item in clusters], dtype=np.float32)
    for step in step_candidates:
        if not minimum_step <= step <= maximum_step:
            continue
        for center in cluster_centers:
            for index in range(GRID_SIZE):
                origin = float(center - index * step)
                if origin < 0 or origin + (GRID_SIZE - 1) * step >= frame_size:
                    continue
                nearest = np.rint((cluster_centers - origin) / step).astype(int)
                residuals = np.abs(cluster_centers - (origin + nearest * step))
                aligned = (nearest >= 0) & (nearest < GRID_SIZE) & (residuals <= step * 0.22)
                occupancy = np.zeros(GRID_SIZE, dtype=np.float32)
                np.add.at(occupancy, nearest[aligned], cluster_counts[aligned])
                coverage = int(np.count_nonzero(occupancy))
                density = float(np.minimum(occupancy, GRID_SIZE).sum())
                if coverage < 5:
                    continue
                mean_error = float(np.mean(residuals[aligned])) if np.any(aligned) else step
                score = coverage * 100 + density * 2 - mean_error / step * 20
                key = (round(origin, 1), round(step, 1))
                if key not in ranked or score > ranked[key][2]:
                    ranked[key] = (origin, step, score, coverage)
    return sorted(ranked.values(), key=lambda item: item[2], reverse=True)[:8]


def auto_detect_board(frame, templates):
    if frame.size == 0:
        return None
    frame_height, frame_width = frame.shape[:2]
    frame_gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
    detections = _find_template_peaks(frame_gray, templates)
    if len(detections) < 16:
        return None

    expected_step_x = float(np.median([item[3] for item in detections])) / 0.9
    expected_step_y = float(np.median([item[4] for item in detections])) / 0.9
    x_fits = _axis_grid_fits(detections, 0, expected_step_x, frame_width)
    y_fits = _axis_grid_fits(detections, 1, expected_step_y, frame_height)
    best = None
    for origin_x, step_x, score_x, _coverage_x in x_fits:
        for origin_y, step_y, score_y, _coverage_y in y_fits:
            cells = {}
            for center_x, center_y, score, _width, _height, _kind in detections:
                col = int(round((center_x - origin_x) / step_x))
                row = int(round((center_y - origin_y) / step_y))
                if not (0 <= row < GRID_SIZE and 0 <= col < GRID_SIZE):
                    continue
                if abs(center_x - (origin_x + col * step_x)) > step_x * 0.22:
                    continue
                if abs(center_y - (origin_y + row * step_y)) > step_y * 0.22:
                    continue
                cells[(row, col)] = max(score, cells.get((row, col), 0.0))
            rows = {row for row, _col in cells}
            cols = {col for _row, col in cells}
            if len(cells) < 16 or len(rows) < 5 or len(cols) < 5:
                continue
            confidence = sum(cells.values()) + len(cells) * 2 + (score_x + score_y) * 0.02
            if best is None or confidence > best[0]:
                left = max(0, int(round(origin_x - step_x / 2)))
                top = max(0, int(round(origin_y - step_y / 2)))
                right = min(frame_width, int(round(origin_x + (GRID_SIZE - 0.5) * step_x)))
                bottom = min(frame_height, int(round(origin_y + (GRID_SIZE - 0.5) * step_y)))
                best = (confidence, (left, top, right, bottom))
    return best[1] if best else None


def _percentages_to_rect(percentages, frame_shape):
    if not isinstance(percentages, dict):
        return None
    try:
        values = [float(percentages[key]) for key in ("left_pct", "top_pct", "right_pct", "bottom_pct")]
    except (KeyError, TypeError, ValueError):
        return None
    if not all(0 <= value <= 1 for value in values):
        return None
    height, width = frame_shape[:2]
    rect = screen_rect((0, 0, width, height), percentages)
    return rect if rect[2] > rect[0] and rect[3] > rect[1] else None


def _rect_to_percentages(rect, frame_shape):
    height, width = frame_shape[:2]
    left, top, right, bottom = rect
    return {
        "left_pct": left / width,
        "top_pct": top / height,
        "right_pct": right / width,
        "bottom_pct": bottom / height,
    }


def resolve_regions(frame, window_rect, templates, fallback_config):
    board_rect = auto_detect_board(frame, templates)
    board_source = "AUTO"
    if board_rect is None:
        board_rect = _percentages_to_rect(fallback_config.get("board_rect"), frame.shape)
        board_source = "수동"
    if board_rect is None:
        raise RuntimeError("보드 자동 탐색에 실패했고 config.json에 board_rect 백업도 없습니다.")

    fever_ocr_rect = _percentages_to_rect(fallback_config.get("fever_ocr_rect"), frame.shape)
    if fever_ocr_rect is None:
        raise RuntimeError("config.json에 fever_ocr_rect가 없습니다. calibrate_fever.py로 OCR 영역을 지정하세요.")

    moves_ocr_rect = _percentages_to_rect(fallback_config.get("moves_ocr_rect"), frame.shape)
    if moves_ocr_rect is None:
        raise RuntimeError("config.json에 moves_ocr_rect가 없습니다. calibrate_moves.py로 남은 이동 횟수 OCR 영역을 지정하세요.")

    calibration = dict(fallback_config)
    calibration.pop("fever_rect", None)
    calibration["board_rect"] = _rect_to_percentages(board_rect, frame.shape)
    calibration["fever_ocr_rect"] = _rect_to_percentages(fever_ocr_rect, frame.shape)
    calibration["moves_ocr_rect"] = _rect_to_percentages(moves_ocr_rect, frame.shape)
    window_left, window_top, _window_right, _window_bottom = window_rect
    board_label = f"{board_source} B({window_left + board_rect[0]},{window_top + board_rect[1]} {board_rect[2] - board_rect[0]}x{board_rect[3] - board_rect[1]})"
    fever_label = f"수동 OCR({window_left + fever_ocr_rect[0]},{window_top + fever_ocr_rect[1]} {fever_ocr_rect[2] - fever_ocr_rect[0]}x{fever_ocr_rect[3] - fever_ocr_rect[1]})"
    moves_label = f"수동 이동 OCR({window_left + moves_ocr_rect[0]},{window_top + moves_ocr_rect[1]} {moves_ocr_rect[2] - moves_ocr_rect[0]}x{moves_ocr_rect[3] - moves_ocr_rect[1]})"
    return calibration, board_rect, fever_ocr_rect, f"영역 {board_label} {fever_label} {moves_label}"


def _rainbow_border_magenta_count(cell_image):
    hsv = cv2.cvtColor(cell_image, cv2.COLOR_BGR2HSV)
    height, width = hsv.shape[:2]
    border = max(1, int(min(height, width) * RAINBOW_BORDER_PERCENT))
    hue = hsv[:, :, 0]
    saturation = hsv[:, :, 1]
    value = hsv[:, :, 2]
    mask = np.zeros((height, width), dtype=bool)
    mask[:border, :] = True
    mask[-border:, :] = True
    mask[:, :border] = True
    mask[:, -border:] = True
    magenta = (
        (hue >= RAINBOW_MAGENTA_H_MIN)
        & (hue <= RAINBOW_MAGENTA_H_MAX)
        & (saturation >= RAINBOW_MAGENTA_S_MIN)
        & (value >= RAINBOW_MAGENTA_V_MIN)
    )
    return int(np.count_nonzero(mask & magenta))


def _match_normal_colors(gray, templates):
    scores = {}
    for kind, template in templates:
        if kind not in COLOR_NAMES:
            continue
        if template.shape != gray.shape:
            interpolation = cv2.INTER_AREA if template.shape[0] > gray.shape[0] else cv2.INTER_LINEAR
            resized = cv2.resize(template, (gray.shape[1], gray.shape[0]), interpolation=interpolation)
        else:
            resized = template
        if float(np.std(resized)) < 1.0 or float(np.std(gray)) < 1.0:
            score = -1.0
        else:
            score = float(cv2.matchTemplate(gray, resized, cv2.TM_CCOEFF_NORMED)[0, 0])
        scores[kind] = max(score, scores.get(kind, -1.0))
    return sorted(scores.items(), key=lambda item: item[1], reverse=True)


def _rainbow_original_color(cell_image, templates):
    height, width = cell_image.shape[:2]
    aggregated = {}
    for inset in (0.15, 0.20, 0.25, 0.30):
        h0, h1 = int(height * inset), int(height * (1 - inset))
        w0, w1 = int(width * inset), int(width * (1 - inset))
        if h1 <= h0 or w1 <= w0:
            continue
        gray = cv2.cvtColor(cell_image[h0:h1, w0:w1], cv2.COLOR_BGR2GRAY)
        for color, score in _match_normal_colors(gray, templates):
            aggregated[color] = max(score, aggregated.get(color, -1.0))
    if not aggregated:
        return None
    ranked = sorted(aggregated.items(), key=lambda item: item[1], reverse=True)
    return ranked[0][0]


def classify_cell(cell_image, templates):
    height, width = cell_image.shape[:2]
    x0, x1 = int(width * 0.05), max(int(width * 0.95), 1)
    y0, y1 = int(height * 0.05), max(int(height * 0.95), 1)
    cropped = cell_image[y0:y1, x0:x1]
    gray = cv2.cvtColor(cropped, cv2.COLOR_BGR2GRAY)
    scores = {}
    for kind, template in templates:
        if kind in (SPECIAL_RAINBOW,) or kind.startswith("RAINBOW:"):
            continue
        if template.shape != gray.shape:
            interpolation = cv2.INTER_AREA if template.shape[0] > gray.shape[0] else cv2.INTER_LINEAR
            resized = cv2.resize(template, (gray.shape[1], gray.shape[0]), interpolation=interpolation)
        else:
            resized = template
        if float(np.std(resized)) < 1.0 or float(np.std(gray)) < 1.0:
            score = -1.0
        else:
            result = cv2.matchTemplate(gray, resized, cv2.TM_CCOEFF_NORMED)
            score = float(result[0, 0])
        scores[kind] = max(score, scores.get(kind, -1.0))

    best_kind, best_score = max(scores.items(), key=lambda item: item[1], default=("unknown", -1.0))
    if best_kind not in COLOR_NAMES:
        if best_score < MIN_TEMPLATE_SCORE:
            return "unknown", max(0.0, best_score)
        return best_kind, best_score

    if best_kind == "white" and best_score < WHITE_MIN_TEMPLATE_SCORE:
        return "unknown", max(0.0, best_score)

    magenta_count = _rainbow_border_magenta_count(cell_image)
    if magenta_count >= RAINBOW_MAGENTA_MIN_PIXELS:
        return f"RAINBOW:{best_kind}", best_score
    if best_score < MIN_TEMPLATE_SCORE:
        return "unknown", max(0.0, best_score)
    return best_kind, best_score


def classify_board(board_image, templates):
    board_height, board_width = board_image.shape[:2]
    cell_height = board_height / GRID_SIZE
    cell_width = board_width / GRID_SIZE
    board = [["unknown" for _ in range(GRID_SIZE)] for _ in range(GRID_SIZE)]
    confidence = [[0.0 for _ in range(GRID_SIZE)] for _ in range(GRID_SIZE)]

    for row in range(GRID_SIZE):
        for col in range(GRID_SIZE):
            y0, y1 = int(row * cell_height), int((row + 1) * cell_height)
            x0, x1 = int(col * cell_width), int((col + 1) * cell_width)
            board[row][col], confidence[row][col] = classify_cell(
                board_image[y0:y1, x0:x1], templates
            )
    return board, confidence


def board_change_count(previous_board, candidate_board):
    if previous_board is None:
        return GRID_SIZE * GRID_SIZE
    return sum(
        previous_board[row][col] != candidate_board[row][col]
        for row in range(GRID_SIZE)
        for col in range(GRID_SIZE)
    )


def two_frame_match_decision(first_board, first_confidence, second_board, second_confidence):
    minimum_score = min(
        min(min(row) for row in first_confidence),
        min(min(row) for row in second_confidence),
    )
    boards_match = first_board == second_board
    return boards_match and minimum_score >= LOCK_MIN_TEMPLATE_SCORE, minimum_score


def three_frame_match_decision(frames):
    if len(frames) < FRAME_CONFIRM_COUNT:
        return False, 0.0
    first_board = frames[0]["board"]
    boards_match = all(frame["board"] == first_board for frame in frames[:FRAME_CONFIRM_COUNT])
    minimum_score = min(frame["minimum_score"] for frame in frames[:FRAME_CONFIRM_COUNT])
    return boards_match and minimum_score >= LOCK_MIN_TEMPLATE_SCORE, minimum_score


def board_lock_decision(candidate_board, confidence, locked_board):
    minimum_score = min(min(row) for row in confidence)
    changed_cells = board_change_count(locked_board, candidate_board)
    high_confidence = minimum_score >= LOCK_MIN_TEMPLATE_SCORE
    board_changed = locked_board is None or changed_cells >= LOCK_MIN_CHANGED_CELLS
    return high_confidence and board_changed, changed_cells, minimum_score


def _find_patterns_uncached(board):
    lines = []
    for row in range(GRID_SIZE):
        col = 0
        while col < GRID_SIZE:
            color = base_color(board[row][col])
            if not color or color == "special":
                col += 1
                continue
            end = col + 1
            while end < GRID_SIZE and base_color(board[row][end]) == color:
                end += 1
            if end - col >= 3:
                lines.append((color, frozenset((row, c) for c in range(col, end)), "h"))
            col = end

    for col in range(GRID_SIZE):
        row = 0
        while row < GRID_SIZE:
            color = base_color(board[row][col])
            if not color or color == "special":
                row += 1
                continue
            end = row + 1
            while end < GRID_SIZE and base_color(board[end][col]) == color:
                end += 1
            if end - row >= 3:
                lines.append((color, frozenset((r, col) for r in range(row, end)), "v"))
            row = end

    squares = []
    for row in range(GRID_SIZE - 1):
        for col in range(GRID_SIZE - 1):
            color = base_color(board[row][col])
            if color and color != "special" and all(
                base_color(board[r][c]) == color
                for r, c in ((row, col + 1), (row + 1, col), (row + 1, col + 1))
            ):
                squares.append((color, frozenset({(row, col), (row, col + 1), (row + 1, col), (row + 1, col + 1)})))

    patterns = []
    handled = set()
    for color in {item[0] for item in lines} | {item[0] for item in squares}:
        color_lines = [item for item in lines if item[0] == color]
        color_squares = [item for item in squares if item[0] == color]
        components = []
        for _, cells, direction in color_lines:
            components.append({"cells": set(cells), "directions": {direction}, "line_lengths": [len(cells)], "square": False})
        for _, cells in color_squares:
            components.append({"cells": set(cells), "directions": set(), "line_lengths": [], "square": True})

        while components:
            current = components.pop()
            changed = True
            while changed:
                changed = False
                remaining = []
                for other in components:
                    if current["cells"] & other["cells"]:
                        current["cells"].update(other["cells"])
                        current["directions"].update(other["directions"])
                        current["line_lengths"].extend(other["line_lengths"])
                        current["square"] = current["square"] or other["square"]
                        changed = True
                    else:
                        remaining.append(other)
                components = remaining

            cells = frozenset(current["cells"])
            key = (color, cells)
            if key in handled:
                continue
            handled.add(key)
            intersects = len(current["directions"]) > 1
            if any(length >= 5 for length in current["line_lengths"]):
                kind = "five"
            elif intersects:
                kind = "cross"
            elif any(length >= 4 for length in current["line_lengths"]):
                kind = "four"
            elif current["square"]:
                kind = "square"
            else:
                kind = "three"
            anchor = min(cells, key=lambda cell: (abs(cell[0] - GRID_SIZE // 2) + abs(cell[1] - GRID_SIZE // 2), cell))
            patterns.append(Pattern(color, cells, kind, anchor))
    return patterns


@lru_cache(maxsize=16384)
def _find_patterns_cached(board_bytes):
    return tuple(_find_patterns_uncached(board_from_int8(board_bytes)))


def find_patterns(board):
    board_bytes = board_to_int8(board).tobytes()
    return list(_find_patterns_cached(board_bytes))


def is_special(gem):
    return gem in ("LINE", SPECIAL_LINE_H, SPECIAL_LINE_V, SPECIAL_RAINBOW, SPECIAL_BOMB) or gem.startswith("RAINBOW:")


def special_cells(board, seed_cells):
    pending = list(seed_cells)
    removed = set()
    while pending:
        row, col = pending.pop()
        if not (0 <= row < GRID_SIZE and 0 <= col < GRID_SIZE) or (row, col) in removed:
            continue
        gem = board[row][col]
        removed.add((row, col))
        if not is_special(gem):
            continue
        if gem in ("LINE", SPECIAL_LINE_H):
            pending.extend((row, c) for c in range(GRID_SIZE))
        elif gem == SPECIAL_LINE_V:
            pending.extend((r, col) for r in range(GRID_SIZE))
        elif is_rainbow(gem):
            target_color = gem.split(":", 1)[1] if gem.startswith("RAINBOW:") else dominant_board_color(board)
            pending.extend(
                (r, c)
                for r in range(GRID_SIZE)
                for c in range(GRID_SIZE)
                if base_color(board[r][c]) == target_color
            )
        elif gem == SPECIAL_BOMB:
            pending.extend(
                (r, c)
                for r in range(max(0, row - 1), min(GRID_SIZE, row + 2))
                for c in range(max(0, col - 1), min(GRID_SIZE, col + 2))
            )
    return removed


def dominant_board_color(board):
    counts = {}
    for row in board:
        for gem in row:
            color = base_color(gem)
            if color and color != "special":
                counts[color] = counts.get(color, 0) + 1
    return max(counts, key=counts.get) if counts else None


def is_rainbow(gem):
    return gem == SPECIAL_RAINBOW or gem.startswith("RAINBOW:")


def is_valid_swap(board, source, target):
    source_gem = board[source[0]][source[1]]
    target_gem = board[target[0]][target[1]]
    if is_rainbow(source_gem) or is_rainbow(target_gem):
        return False
    if is_special(source_gem) and is_special(target_gem):
        return False

    source_color = base_color(target_gem)
    target_color = base_color(source_gem)

    def color_at(row, col):
        if (row, col) == source:
            return source_color
        if (row, col) == target:
            return target_color
        return base_color(board[row][col])

    for row, col in (source, target):
        color = color_at(row, col)
        if not color or color == "special":
            continue
        horizontal = 1
        for step in (-1, 1):
            next_col = col + step
            while 0 <= next_col < GRID_SIZE and color_at(row, next_col) == color:
                horizontal += 1
                next_col += step
        if horizontal >= 3:
            return True

        vertical = 1
        for step in (-1, 1):
            next_row = row + step
            while 0 <= next_row < GRID_SIZE and color_at(next_row, col) == color:
                vertical += 1
                next_row += step
        if vertical >= 3:
            return True

        for top in (row - 1, row):
            for left in (col - 1, col):
                if 0 <= top < GRID_SIZE - 1 and 0 <= left < GRID_SIZE - 1:
                    if all(
                        color_at(r, c) == color
                        for r, c in ((top, left), (top, left + 1), (top + 1, left), (top + 1, left + 1))
                    ):
                        return True
    return False


def get_valid_moves(board):
    actions = []
    for row in range(GRID_SIZE):
        for col in range(GRID_SIZE):
            if board[row][col] in ("LINE", SPECIAL_LINE_H, SPECIAL_LINE_V, SPECIAL_BOMB) or is_rainbow(board[row][col]):
                actions.append(Action("CLICK", (row, col)))
            for next_row, next_col in ((row, col + 1), (row + 1, col)):
                if next_row >= GRID_SIZE or next_col >= GRID_SIZE:
                    continue
                if board[row][col] and board[next_row][next_col] and is_valid_swap(
                    board,
                    (row, col),
                    (next_row, next_col),
                ):
                    actions.append(Action("swap", (row, col), (next_row, next_col)))
    return actions


def format_action(action):
    row, col = action.source
    if action.kind == "CLICK":
        return f"클릭 {row + 1}행 {col + 1}열"
    target_row, target_col = action.target
    return f"{row + 1},{col + 1}→{target_row + 1},{target_col + 1}"


def _initialize_search_worker():
    cv2.setNumThreads(1)


def _flat_board_to_grid(flat_board):
    return [
        [INT8_TO_GEM.get(int(flat_board[row * GRID_SIZE + col]), "unknown") for col in range(GRID_SIZE)]
        for row in range(GRID_SIZE)
    ]


def _flat_board_bytes(flat_board):
    return np.asarray(flat_board, dtype=np.int8).tobytes()


def _flat_apply_gravity(flat_board):
    empty_value = GEM_TO_INT8[""]
    for col in range(GRID_SIZE):
        write_row = GRID_SIZE - 1
        for row in range(GRID_SIZE - 1, -1, -1):
            value = flat_board[row * GRID_SIZE + col]
            if value != empty_value:
                flat_board[write_row * GRID_SIZE + col] = value
                write_row -= 1
        while write_row >= 0:
            flat_board[write_row * GRID_SIZE + col] = empty_value
            write_row -= 1


def _refill_weights_snapshot():
    with _REFILL_LOCK:
        return tuple(_REFILL_WEIGHTS)


def _observe_refill_distribution(previous_board, next_board):
    color_index = {color: index for index, color in enumerate(COLOR_NAMES)}
    observed = [0] * len(COLOR_NAMES)
    for row in range(2):
        for col in range(GRID_SIZE):
            previous_color = previous_board[row][col]
            next_color = next_board[row][col]
            if previous_color != next_color and next_color in color_index:
                observed[color_index[next_color]] += 1

    observed_count = sum(observed)
    if observed_count == 0:
        return

    global _REFILL_OBSERVED_COUNT
    with _REFILL_LOCK:
        _REFILL_OBSERVED_COUNT += observed_count
        if _REFILL_OBSERVED_COUNT < REFILL_MIN_SAMPLES:
            return
        observed_weights = np.asarray(observed, dtype=float) / observed_count
        ema_weights = (
            (1.0 - REFILL_EMA_ALPHA) * np.asarray(_REFILL_WEIGHTS, dtype=float)
            + REFILL_EMA_ALPHA * observed_weights
        )
        clamped = np.clip(ema_weights, REFILL_PROB_MIN, REFILL_PROB_MAX)
        _REFILL_WEIGHTS[:] = (clamped / clamped.sum()).tolist()


def _flat_refill(flat_board, rng):
    empty_value = GEM_TO_INT8[""]
    color_values = [GEM_TO_INT8[color] for color in COLOR_NAMES]
    weights = _refill_weights_snapshot()
    for col in range(GRID_SIZE):
        empty_rows = []
        for row in range(GRID_SIZE):
            if flat_board[row * GRID_SIZE + col] != empty_value:
                break
            empty_rows.append(row)
        if empty_rows:
            replacements = rng.choice(color_values, size=len(empty_rows), p=weights)
            for row, value in zip(empty_rows, replacements):
                flat_board[row * GRID_SIZE + col] = int(value)


@lru_cache(maxsize=8192)
def _flat_patterns_cached(board_bytes):
    grid = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    return tuple(find_patterns(grid))


def _flat_patterns(flat_board):
    return list(_flat_patterns_cached(_flat_board_bytes(flat_board)))


def _count_normal_removed(flat_board, clear):
    return sum(
        not is_special(INT8_TO_GEM.get(flat_board[row * GRID_SIZE + col], "unknown"))
        for row, col in clear
    )


def _calculate_clear_score(removed_count, clear_round, fever_active):
    cascade_multiplier = 1.0 + 0.5 * min(clear_round, 3)
    fever_multiplier = FEVER_MULTIPLIER if fever_active > 0 else 1.0
    return removed_count * GAME_POINTS_PER_GEM * cascade_multiplier * fever_multiplier


def _trimmed_mean(values, top_fraction=TRIMMED_MEAN_TOP_FRACTION):
    ordered = sorted(float(value) for value in values)
    if not ordered:
        return 0.0
    trim_count = min(len(ordered) - 1, int(np.ceil(len(ordered) * top_fraction)))
    kept = ordered[:-trim_count] if trim_count else ordered
    return sum(kept) / len(kept)


def _candidate_tiebreak(candidate):
    return (
        candidate["lower_bonus"] * LOWER_ROW_POTENTIAL_WEIGHT
        + candidate["cascades"] * CASCADE_POTENTIAL_WEIGHT
    )


@lru_cache(maxsize=4096)
def _setup_bonus(board_bytes):
    board = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    best_bonus = 0.0
    for action in get_valid_moves(board):
        if action.kind != "swap":
            continue
        swapped = [row[:] for row in board]
        source_row, source_col = action.source
        target_row, target_col = action.target
        swapped[source_row][source_col], swapped[target_row][target_col] = (
            swapped[target_row][target_col],
            swapped[source_row][source_col],
        )
        for pattern in find_patterns(swapped):
            if pattern.kind == "five":
                best_bonus = max(best_bonus, SETUP_FIVE_BONUS)
            elif pattern.kind == "cross":
                best_bonus = max(best_bonus, SETUP_CROSS_BONUS)
    return best_bonus


@lru_cache(maxsize=32768)
def _cheap_setup_bonus(board_bytes):
    board = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    best_bonus = 0.0
    for action in get_valid_moves(board)[:3]:
        if action.kind != "swap":
            continue
        swapped = [row[:] for row in board]
        source_row, source_col = action.source
        target_row, target_col = action.target
        swapped[source_row][source_col], swapped[target_row][target_col] = (
            swapped[target_row][target_col],
            swapped[source_row][source_col],
        )
        for pattern in find_patterns(swapped):
            if pattern.kind == "five":
                best_bonus = max(best_bonus, SETUP_FIVE_BONUS)
            elif pattern.kind == "cross":
                best_bonus = max(best_bonus, SETUP_CROSS_BONUS)
    return best_bonus


def _gauge_strategy_bonus(gauge, fever_turns, cascades, lower_bonus, created_specials, setup_bonus, breakthrough):
    if fever_turns > 0:
        return setup_bonus * 0.35 + created_specials * 90.0 + cascades * 70.0
    if gauge <= 35:
        return created_specials * EARLY_SPECIAL_BONUS + lower_bonus * 0.8 + setup_bonus * 0.45
    if gauge <= 49:
        return (
            breakthrough * NEAR_FEVER_BREAKTHROUGH_BONUS
            + cascades * 140.0
            + setup_bonus * 0.65
        )
    return 0.0


def _lower_row_bonus(flat_board, clear):
    return sum(
        (row + 1) * LOWER_ROW_BONUS
        for row, col in clear
        if not is_special(INT8_TO_GEM.get(flat_board[row * GRID_SIZE + col], "unknown"))
    )


def _simulate_flat_action(board_bytes, action, fever_gauge, fever_turns, rng):
    flat_board = np.frombuffer(board_bytes, dtype=np.int8).astype(int).tolist()
    if action.kind == "swap":
        source_index = action.source[0] * GRID_SIZE + action.source[1]
        target_index = action.target[0] * GRID_SIZE + action.target[1]
        if not is_valid_swap(_flat_board_to_grid(flat_board), action.source, action.target):
            return None
        flat_board[source_index], flat_board[target_index] = flat_board[target_index], flat_board[source_index]
        patterns = _flat_patterns(flat_board)
        if not patterns:
            return None
        clear = set().union(*(pattern.cells for pattern in patterns))
        special_kind = ""
    elif action.kind == "CLICK":
        row, col = action.source
        gem = INT8_TO_GEM.get(flat_board[row * GRID_SIZE + col], "unknown")
        if not is_special(gem):
            return None
        patterns = []
        clear = special_cells(_flat_board_to_grid(flat_board), {action.source})
        special_kind = gem
    else:
        return None

    initial_patterns = patterns[:]
    score = 0.0
    cascades = 0
    removed_total = 0
    lower_row_score = 0.0
    activated_specials = 0
    created_specials = 0
    gauge = max(0, min(50, int(fever_gauge)))
    fever_active = max(0, int(fever_turns))
    fever_started = fever_active == 0 and gauge >= 50
    if fever_started:
        gauge = 0
    clear_round = 0

    while clear and clear_round < 12:
        cascade_multiplier = 1.0 + 0.5 * min(clear_round, 3)
        fever_multiplier = FEVER_MULTIPLIER if fever_active > 0 else 1.0
        removed_count = _count_normal_removed(flat_board, clear)
        removed_total += removed_count
        lower_row_score += _lower_row_bonus(flat_board, clear)
        activated_specials += sum(
            is_special(INT8_TO_GEM.get(flat_board[row * GRID_SIZE + col], "unknown"))
            for row, col in clear
        )
        score += _calculate_clear_score(removed_count, clear_round, fever_active)
        if clear_round:
            cascades += 1

        placements = {}
        for pattern in patterns:
            if pattern.kind == "five":
                placements[pattern.anchor] = f"RAINBOW:{pattern.color}"
            elif pattern.kind == "cross":
                placements[pattern.anchor] = SPECIAL_BOMB
            elif pattern.kind == "four":
                placement_candidates = [
                    cell
                    for cell in pattern.cells
                    if sum(
                        1
                        for other_row, other_col in pattern.cells
                        if other_row == cell[0] or other_col == cell[1]
                    ) >= 4
                ]
                row, col = placement_candidates[0] if placement_candidates else pattern.anchor
                horizontal = sum(1 for match_row, _ in pattern.cells if match_row == row) >= 4
                placements[(row, col)] = SPECIAL_LINE_H if horizontal else SPECIAL_LINE_V
        created_specials += len(placements)

        for row, col in clear:
            flat_board[row * GRID_SIZE + col] = GEM_TO_INT8[""]
        for (row, col), special in placements.items():
            flat_board[row * GRID_SIZE + col] = GEM_TO_INT8[special]

        _flat_apply_gravity(flat_board)
        _flat_refill(flat_board, rng)

        if fever_active == 0 and not fever_started:
            gauge += removed_count
            if gauge >= 50:
                gauge = 0
                fever_started = True

        clear_round += 1
        patterns = _flat_patterns(flat_board)
        clear = set().union(*(pattern.cells for pattern in patterns)) if patterns else set()

    next_fever = max(0, fever_active - 1) if fever_active else (5 if fever_started else 0)
    kind = special_kind or (initial_patterns[0].kind if initial_patterns else "")
    return (
        _flat_board_bytes(flat_board),
        score,
        cascades,
        removed_total,
        gauge,
        next_fever,
        kind,
        lower_row_score,
        activated_specials,
        created_specials,
    )


@lru_cache(maxsize=4096)
def _expectimax_actions(board_bytes):
    grid = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    return tuple(get_valid_moves(grid))


def _check_search_deadline(deadline_ns, stop_event=None):
    if stop_event is not None and stop_event.is_set():
        raise TimeoutError("expectimax stopped")
    if time.monotonic_ns() >= deadline_ns:
        raise TimeoutError("expectimax deadline reached")


def _search_seed(board_bytes, gauge, turns, depth, action=None):
    seed_data = bytearray(board_bytes)
    seed_data.extend((gauge, turns, depth & 0xFF))
    if action is not None:
        seed_data.extend(action.kind.encode("ascii"))
        for position in (action.source, action.target):
            if position is not None:
                seed_data.extend(position)
    return zlib.crc32(seed_data)


@lru_cache(maxsize=8192)
def _special_synergy_count(board_bytes):
    board = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    specials = [
        (row, col, board[row][col])
        for row in range(GRID_SIZE)
        for col in range(GRID_SIZE)
        if is_special(board[row][col])
    ]
    synergy_count = 0
    for row, col, gem in specials:
        if gem == SPECIAL_BOMB:
            triggered = {
                (other_row, other_col)
                for other_row in range(max(0, row - 1), min(GRID_SIZE, row + 2))
                for other_col in range(max(0, col - 1), min(GRID_SIZE, col + 2))
            }
        elif gem in ("LINE", SPECIAL_LINE_H):
            triggered = {(row, other_col) for other_col in range(GRID_SIZE)}
        elif gem == SPECIAL_LINE_V:
            triggered = {(other_row, col) for other_row in range(GRID_SIZE)}
        elif is_rainbow(gem):
            color = gem.split(":", 1)[1] if gem.startswith("RAINBOW:") else dominant_board_color(board)
            triggered = {
                (other_row, other_col)
                for other_row in range(GRID_SIZE)
                for other_col in range(GRID_SIZE)
                if base_color(board[other_row][other_col]) == color
            }
        else:
            triggered = set()
        synergy_count += sum(
            1
            for other_row, other_col, _other_gem in specials
            if (other_row, other_col) in triggered and (other_row, other_col) != (row, col)
        )
    return synergy_count


@lru_cache(maxsize=8192)
def _board_potential(board_bytes, fever_gauge, fever_turns):
    board = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    centrality = 0.0
    special_count = 0
    for row in range(GRID_SIZE):
        for col in range(GRID_SIZE):
            if is_special(board[row][col]):
                special_count += 1
                distance = abs(row - GRID_SIZE // 2) + abs(col - GRID_SIZE // 2)
                centrality += max(0, 5 - distance) * SPECIAL_CENTER_WEIGHT
    synergy = min(20, _special_synergy_count(board_bytes)) * SPECIAL_SYNERGY_WEIGHT
    gauge_value = 0.0 if fever_turns else min(50, fever_gauge) * FEVER_GAUGE_WEIGHT
    return min(POTENTIAL_MAX, centrality + synergy + gauge_value), special_count


@lru_cache(maxsize=8192)
def _special_management_bonus(action, board_bytes, fever_turns, moves_left, activated_specials):
    board = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    special_count = sum(is_special(gem) for row in board for gem in row)
    synergy_bonus = min(200.0, max(0, activated_specials - 1) * SPECIAL_SYNERGY_WEIGHT)
    endgame = moves_left is not None and moves_left <= special_count + 1
    if action.kind == "CLICK" and fever_turns > 0:
        return synergy_bonus + FEVER_SPECIAL_BONUS
    if action.kind == "CLICK" and endgame:
        return synergy_bonus + SPECIAL_ENDGAME_WEIGHT
    if (
        action.kind == "CLICK"
        and fever_turns == 0
        and moves_left is not None
        and moves_left > special_count + 1
    ):
        return synergy_bonus + NORMAL_SPECIAL_CLICK_PENALTY
    return synergy_bonus


def _expectimax_label(action, kind, fever_turns):
    if action.kind == "CLICK":
        return "특수 블록 제자리 클릭"
    if kind == "five":
        label = "5개 직선: RAINBOW 생성"
    elif kind == "cross":
        label = "교차 매치: BOMB 생성"
    elif kind == "four":
        label = "4개 직선: LINE 생성"
    elif kind == "square":
        label = "2x2 사각형 매치"
    else:
        label = "3매치 및 연쇄"
    return f"피버 중: {label}" if fever_turns else label


def _legacy_find_best_action(
    board,
    fever_turns=0,
    fever_ratio=0.0,
    moves_left=None,
    process_pool=None,
    progress_callback=None,
    fever_gauge=0,
    stop_event=None,
):
    started = time.monotonic()
    deadline_ns = time.monotonic_ns() + int(THINK_TIME * 1_000_000_000)
    board_bytes = board_to_int8(board).tobytes()
    gauge = max(0, min(50, int(fever_gauge or 0)))
    turns = max(0, min(5, int(fever_turns or 0)))
    first_actions = _expectimax_actions(board_bytes)
    if not first_actions:
        if progress_callback:
            progress_callback(0, time.monotonic() - started, False)
        return None

    exhaustive_candidates = []
    exhaustive_complete = True
    best_fallback = None
    for first_index, first_action in enumerate(first_actions):
        try:
            if best_fallback is not None:
                _check_search_deadline(deadline_ns, stop_event)
            first_rng = np.random.default_rng(
                _search_seed(board_bytes, gauge, turns, 1, first_action)
            )
            first_results = [
                _simulate_flat_action(board_bytes, first_action, gauge, turns, first_rng)
                for _ in range(SAMPLES)
            ]
            first_results = [result for result in first_results if result is not None]
            if not first_results:
                continue

            first_score = sum(result[1] for result in first_results) / len(first_results)
            fallback_result = max(first_results, key=lambda result: result[1])
            fallback_candidate = {
                "action": first_action,
                "score": first_score + _special_management_bonus(
                    first_action,
                    board_bytes,
                    turns,
                    moves_left,
                    fallback_result[8],
                ),
                "first_score": first_score,
                "cascades": sum(result[2] for result in first_results) / len(first_results),
                "lower_bonus": sum(result[7] for result in first_results) / len(first_results),
                "activated": sum(result[8] for result in first_results) / len(first_results),
                "state": (fallback_result[0], fallback_result[4], fallback_result[5], fallback_result[6]),
            }
            if best_fallback is None or fallback_candidate["score"] > best_fallback["score"]:
                best_fallback = fallback_candidate
            best_two_for_first = None
            best_two_value = float("-inf")
            best_two_first_score = first_score
            best_two_cascades = 0.0
            best_two_lower_bonus = 0.0
            best_two_activated = 0
            for first_result in first_results:
                first_board, first_turn_score, first_cascades, _removed, first_gauge, first_turns, first_kind, first_lower, first_activated, _created = first_result
                first_special_bonus = _special_management_bonus(
                    first_action,
                    board_bytes,
                    first_turns,
                    moves_left,
                    first_activated,
                )
                second_actions = _expectimax_actions(first_board)
                if not second_actions:
                    first_value = first_turn_score + first_special_bonus
                    if first_value > best_two_value:
                        best_two_value = first_value
                        best_two_for_first = (first_board, first_gauge, first_turns, first_kind)
                        best_two_first_score = first_turn_score
                        best_two_cascades = first_cascades
                        best_two_lower_bonus = first_lower
                        best_two_activated = first_activated
                    continue

                for second_index, second_action in enumerate(second_actions):
                    _check_search_deadline(deadline_ns, stop_event)
                    second_rng = np.random.default_rng(
                        _search_seed(first_board, first_gauge, first_turns, 2, second_action)
                        ^ first_index
                        ^ second_index
                    )
                    second_results = [
                        _simulate_flat_action(first_board, second_action, first_gauge, first_turns, second_rng)
                        for _ in range(SAMPLES)
                    ]
                    second_results = [result for result in second_results if result is not None]
                    if not second_results:
                        continue
                    second_score = sum(result[1] for result in second_results) / len(second_results)
                    second_special_bonus = sum(
                        _special_management_bonus(
                            second_action,
                            first_board,
                            result[5],
                            None if moves_left is None else max(0, moves_left - 1),
                            result[8],
                        )
                        for result in second_results
                    ) / len(second_results)
                    combined_score = first_turn_score + first_special_bonus + second_score + second_special_bonus
                    if combined_score > best_two_value:
                        best_result = max(second_results, key=lambda result: result[1])
                        best_two_value = combined_score
                        best_two_for_first = (
                            best_result[0],
                            best_result[4],
                            best_result[5],
                            best_result[6],
                        )
                        best_two_first_score = first_turn_score
                        best_two_cascades = first_cascades + sum(result[2] for result in second_results) / len(second_results)
                        best_two_lower_bonus = first_lower + sum(result[7] for result in second_results) / len(second_results)
                        best_two_activated = first_activated + sum(result[8] for result in second_results) / len(second_results)

            if best_two_for_first is None:
                first_result = max(first_results, key=lambda result: result[1])
                best_two_value = first_score
                best_two_for_first = (first_result[0], first_result[4], first_result[5], first_result[6])
                best_two_first_score = first_result[1]
                best_two_cascades = first_result[2]
                best_two_lower_bonus = first_result[7]
                best_two_activated = first_result[8]

            candidate = {
                "action": first_action,
                "score": best_two_value,
                "first_score": best_two_first_score,
                "cascades": best_two_cascades,
                "lower_bonus": best_two_lower_bonus,
                "activated": best_two_activated,
                "state": best_two_for_first,
            }
            exhaustive_candidates.append(candidate)
            if best_fallback is None or candidate["score"] > best_fallback["score"]:
                best_fallback = candidate
            if progress_callback:
                progress_callback(1, time.monotonic() - started, True)
        except TimeoutError:
            exhaustive_complete = False
            break

    if not exhaustive_candidates and best_fallback is not None:
        exhaustive_candidates.append(best_fallback)
        exhaustive_complete = False
    if not exhaustive_candidates:
        if progress_callback:
            progress_callback(0, time.monotonic() - started, False)
        return None

    exhaustive_candidates.sort(key=lambda candidate: candidate["score"], reverse=True)
    shortlist = exhaustive_candidates[:TOP_CANDIDATES]
    best_candidate = best_fallback or shortlist[0]
    best_depth = 2 if exhaustive_complete else 1
    best_total = best_candidate["score"]
    best_action = best_candidate["action"]
    immediate_score = best_candidate["first_score"]
    expected_cascades = best_candidate["cascades"]
    kind = best_candidate["state"][3]
    best_alternative = (
        f"{format_action(shortlist[1]['action'])} ({shortlist[1]['score']:.0f})"
        if len(shortlist) > 1
        else "없음"
    )

    if exhaustive_complete:
        if progress_callback:
            progress_callback(2, time.monotonic() - started, True)
        candidate_stats = {candidate["action"]: {"sum": 0.0, "count": 0} for candidate in shortlist}
        seed_round = 0
        while True:
            try:
                _check_search_deadline(deadline_ns, stop_event)
            except TimeoutError:
                break
            pass_results = {}
            pass_complete = True
            for candidate in shortlist:
                try:
                    _check_search_deadline(deadline_ns, stop_event)
                    state_board, state_gauge, state_turns, _state_kind = candidate["state"]
                    third_actions = _expectimax_actions(state_board)
                    best_third = None
                    for third_index, third_action in enumerate(third_actions):
                        _check_search_deadline(deadline_ns, stop_event)
                        third_rng = np.random.default_rng(
                            _search_seed(state_board, state_gauge, state_turns, 3, third_action)
                            ^ zlib.crc32(seed_round.to_bytes(8, "little"))
                            ^ third_index
                        )
                        sample_values = []
                        sample_data = []
                        for _ in range(SAMPLES):
                            result = _simulate_flat_action(
                                state_board,
                                third_action,
                                state_gauge,
                                state_turns,
                                third_rng,
                            )
                            if result is None:
                                continue
                            next_board, score, cascade_count, _removed, next_gauge, next_turns, _kind, lower_bonus, activated, _created = result
                            potential, _special_count = _board_potential(next_board, next_gauge, next_turns)
                            special_bonus = _special_management_bonus(
                                third_action,
                                state_board,
                                next_turns,
                                None if moves_left is None else max(0, moves_left - 2),
                                activated,
                            )
                            sample_values.append(
                                candidate["score"]
                                + score
                                + candidate["lower_bonus"]
                                + lower_bonus
                                + potential
                                + special_bonus
                            )
                            sample_data.append((score, cascade_count, lower_bonus, activated, _kind))
                        if not sample_values:
                            continue
                        expected_value = sum(sample_values) / len(sample_values)
                        if best_third is None or expected_value > best_third[0]:
                            best_third = (expected_value, sample_data)
                    if best_third is None:
                        potential, _special_count = _board_potential(state_board, state_gauge, state_turns)
                        best_third = (candidate["score"] + candidate["lower_bonus"] + potential, [])
                    pass_results[candidate["action"]] = best_third
                    if progress_callback:
                        progress_callback(3, time.monotonic() - started, True)
                except TimeoutError:
                    pass_complete = False
                    break
            if not pass_complete or len(pass_results) != len(shortlist):
                break

            for action, (value, sample_data) in pass_results.items():
                stats = candidate_stats[action]
                stats["sum"] += value
                stats["count"] += 1
                stats["last_data"] = sample_data
            ranked = sorted(
                shortlist,
                key=lambda candidate: candidate_stats[candidate["action"]]["sum"]
                / candidate_stats[candidate["action"]]["count"],
                reverse=True,
            )
            best_candidate = ranked[0]
            best_total = candidate_stats[best_candidate["action"]]["sum"] / candidate_stats[best_candidate["action"]]["count"]
            best_action = best_candidate["action"]
            best_depth = 3
            best_alternative = (
                f"{format_action(ranked[1]['action'])} ({candidate_stats[ranked[1]['action']]['sum'] / candidate_stats[ranked[1]['action']]['count']:.0f})"
                if len(ranked) > 1
                else "없음"
            )
            data = candidate_stats[best_action].get("last_data", [])
            if data:
                immediate_score = best_candidate["first_score"]
                expected_cascades = best_candidate["cascades"] + sum(item[1] for item in data) / len(data)
                kind = best_candidate["state"][3]
            seed_round += 1

    recommendation_grid = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    if best_action.kind == "swap":
        source_row, source_col = best_action.source
        target_row, target_col = best_action.target
        recommendation_grid[source_row][source_col], recommendation_grid[target_row][target_col] = (
            recommendation_grid[target_row][target_col],
            recommendation_grid[source_row][source_col],
        )
        recommendation_patterns = find_patterns(recommendation_grid)
    else:
        recommendation_patterns = []
    if progress_callback:
        progress_callback(best_depth, time.monotonic() - started, False)
    return Recommendation(
        action=best_action,
        score=best_total,
        patterns=recommendation_patterns,
        label=_expectimax_label(best_action, kind, turns),
        cascades=expected_cascades,
        alternative=best_alternative,
        actual_score=immediate_score,
        depth=best_depth,
        elapsed=time.monotonic() - started,
    )


def find_best_action(
    board,
    fever_turns=0,
    fever_ratio=0.0,
    moves_left=None,
    process_pool=None,
    progress_callback=None,
    fever_gauge=0,
    stop_event=None,
):
    started = time.monotonic()
    deadline_ns = time.monotonic_ns() + int(THINK_TIME * 1_000_000_000)
    board_bytes = board_to_int8(board).tobytes()
    gauge = max(0, min(50, int(fever_gauge or 0)))
    turns = max(0, min(5, int(fever_turns or 0)))
    first_actions = _expectimax_actions(board_bytes)
    if not first_actions:
        if progress_callback:
            progress_callback(0, time.monotonic() - started, False)
        return None

    candidates = []
    first_depth_complete = False
    second_depth_complete = False
    exhausted_first_moves = len(first_actions)
    exhausted_second_moves = 0
    sample_count = 0
    stopped = False

    for first_index, first_action in enumerate(first_actions):
        try:
            _check_search_deadline(deadline_ns, stop_event)
        except TimeoutError:
            stopped = True
            break

        first_rng = np.random.default_rng(_search_seed(board_bytes, gauge, turns, 1, first_action))
        first_results = [
            _simulate_flat_action(board_bytes, first_action, gauge, turns, first_rng)
            for _ in range(SAMPLES)
        ]
        first_results = [result for result in first_results if result is not None]
        if not first_results:
            continue

        first_sample_values = []
        first_scores = []
        first_cascades = []
        first_lower = []
        first_activated = []
        second_cascades = []
        second_lower = []
        state_pool = []

        for first_result in first_results:
            first_board, first_score, first_cascade, _removed, first_gauge, first_turns, first_kind, first_lower_bonus, first_activated_count, _created = first_result
            first_scores.append(first_score)
            first_cascades.append(first_cascade)
            first_lower.append(first_lower_bonus)
            first_activated.append(first_activated_count)
            second_actions = _expectimax_actions(first_board)
            exhausted_second_moves += len(second_actions)

            best_second_mean = 0.0
            best_second_potential = 0.0
            best_second_cascade = 0.0
            best_second_lower_bonus = 0.0
            best_second_data = []
            if not second_actions:
                potential, _special_count = _board_potential(first_board, first_gauge, first_turns)
                best_second_mean = 0.0
                best_second_potential = potential
                best_second_data = [(first_board, first_gauge, first_turns, first_kind)]
            else:
                for second_index, second_action in enumerate(second_actions):
                    try:
                        _check_search_deadline(deadline_ns, stop_event)
                    except TimeoutError:
                        stopped = True
                        break
                    second_rng = np.random.default_rng(
                        _search_seed(first_board, first_gauge, first_turns, 2, second_action)
                        ^ zlib.crc32(first_index.to_bytes(8, "little"))
                        ^ zlib.crc32(second_index.to_bytes(8, "little"))
                    )
                    second_results = []
                    for _ in range(SAMPLES):
                        sample_count += 1
                        result = _simulate_flat_action(
                            first_board,
                            second_action,
                            first_gauge,
                            first_turns,
                            second_rng,
                        )
                        if result is not None:
                            second_results.append(result)
                    if not second_results:
                        continue
                    second_mean = sum(result[1] for result in second_results) / len(second_results)
                    second_potential = sum(
                        _board_potential(result[0], result[4], result[5])[0]
                        for result in second_results
                    ) / len(second_results)
                    if second_mean > best_second_mean or not best_second_data:
                        best_second_mean = second_mean
                        best_second_potential = second_potential
                        best_second_cascade = sum(result[2] for result in second_results) / len(second_results)
                        best_second_lower_bonus = sum(result[7] for result in second_results) / len(second_results)
                        best_second_data = [
                            (result[0], result[4], result[5], result[6])
                            for result in second_results
                        ]
                if stopped:
                    break

            state_pool.extend(best_second_data)
            first_sample_values.append(first_score + best_second_mean)
            second_cascades.append(best_second_cascade)
            second_lower.append(best_second_lower_bonus)

        if stopped:
            break

        if not first_sample_values:
            continue
        second_mean = sum(first_sample_values) / len(first_sample_values)
        immediate_mean = sum(first_scores) / len(first_scores)
        potential_mean = sum(
            _board_potential(state[0], state[1], state[2])[0]
            for state in state_pool
        ) / len(state_pool) if state_pool else 0.0
        candidate = {
            "action": first_action,
            "score": second_mean,
            "first_score": immediate_mean,
            "cascades": sum(first_cascades + second_cascades) / len(first_cascades),
            "lower_bonus": sum(first_lower + second_lower) / len(first_lower),
            "activated": sum(first_activated) / len(first_activated),
            "potential": potential_mean,
            "states": state_pool[:96],
            "first_kind": first_results[0][6],
        }
        candidates.append(candidate)
        if progress_callback:
            progress_callback(1, time.monotonic() - started, True)

    if candidates:
        second_depth_complete = len(candidates) == exhausted_first_moves and not stopped
        first_depth_complete = len(candidates) > 0

    if not candidates:
        if progress_callback:
            progress_callback(0, time.monotonic() - started, False)
        return None

    candidates.sort(
        key=lambda item: (item["score"], item["potential"], _candidate_tiebreak(item)),
        reverse=True,
    )
    shortlisted = candidates[:TOP_CANDIDATES]
    best_depth = 2 if second_depth_complete else (1 if first_depth_complete else 0)
    best_candidate = shortlisted[0]
    best_total = best_candidate["score"]
    best_action = best_candidate["action"]
    immediate_score = best_candidate["first_score"]
    expected_cascades = best_candidate["cascades"]
    kind = best_candidate["first_kind"]
    expected_potential = best_candidate["potential"]

    third_complete = False
    if second_depth_complete:
        if progress_callback:
            progress_callback(2, time.monotonic() - started, True)
        third_values = {}
        third_potentials = {}
        for candidate in shortlisted:
            try:
                _check_search_deadline(deadline_ns, stop_event)
            except TimeoutError:
                stopped = True
                break

            states = candidate["states"]
            if not states:
                third_values[candidate["action"]] = candidate["score"]
                third_potentials[candidate["action"]] = candidate["potential"]
                continue

            best_third_mean = -1.0
            best_third_potential = 0.0
            third_actions_by_key = {}
            for state in states:
                for third_action in _expectimax_actions(state[0]):
                    third_key = (
                        third_action.kind,
                        tuple(third_action.source),
                        None if third_action.target is None else tuple(third_action.target),
                    )
                    third_actions_by_key.setdefault(third_key, third_action)
            for third_index, third_action in enumerate(third_actions_by_key.values()):
                try:
                    _check_search_deadline(deadline_ns, stop_event)
                except TimeoutError:
                    stopped = True
                    break

                all_state_scores = []
                all_state_potentials = []
                for state_index, state in enumerate(states):
                    state_board, state_gauge, state_turns, _state_kind = state
                    third_rng = np.random.default_rng(
                        _search_seed(state_board, state_gauge, state_turns, 3, third_action)
                        ^ zlib.crc32((state_index + 1).to_bytes(8, "little"))
                        ^ zlib.crc32(third_index.to_bytes(8, "little"))
                    )
                    state_results = []
                    for _ in range(SAMPLES):
                        sample_count += 1
                        result = _simulate_flat_action(
                            state_board,
                            third_action,
                            state_gauge,
                            state_turns,
                            third_rng,
                        )
                        if result is not None:
                            state_results.append(result)
                    if not state_results:
                        continue
                    all_state_scores.extend(result[1] for result in state_results)
                    all_state_potentials.append(sum(
                        _board_potential(result[0], result[4], result[5])[0]
                        for result in state_results
                    ) / len(state_results))

                if not all_state_scores:
                    continue
                third_mean = _trimmed_mean(all_state_scores)
                third_potential = sum(all_state_potentials) / len(all_state_potentials)
                if third_mean > best_third_mean:
                    best_third_mean = third_mean
                    best_third_potential = third_potential
            if stopped:
                break
            if best_third_mean >= 0:
                third_values[candidate["action"]] = (
                    candidate["score"] + best_third_mean * THIRD_MOVE_DISCOUNT
                )
                third_potentials[candidate["action"]] = candidate["potential"] + best_third_potential

        if not stopped and len(third_values) == len(shortlisted):
            third_complete = True
            ranked = sorted(
                shortlisted,
                key=lambda item: (
                    third_values[item["action"]],
                    third_potentials[item["action"]],
                    _candidate_tiebreak(item),
                ),
                reverse=True,
            )
            best_candidate = ranked[0]
            best_action = best_candidate["action"]
            best_total = third_values[best_action]
            expected_potential = third_potentials[best_action]
            immediate_score = best_candidate["first_score"]
            kind = best_candidate["first_kind"]
            best_depth = 3
            best_alternative = (
                f"{format_action(ranked[1]['action'])} ({third_values[ranked[1]['action']]:.0f})"
                if len(ranked) > 1
                else "없음"
            )
            if progress_callback:
                progress_callback(3, time.monotonic() - started, True)
        else:
            best_alternative = (
                f"{format_action(shortlisted[1]['action'])} ({shortlisted[1]['score']:.0f})"
                if len(shortlisted) > 1
                else "없음"
            )
    else:
        best_alternative = (
            f"{format_action(shortlisted[1]['action'])} ({shortlisted[1]['score']:.0f})"
            if len(shortlisted) > 1
            else "없음"
        )

    recommendation_grid = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    if best_action.kind == "swap":
        source_row, source_col = best_action.source
        target_row, target_col = best_action.target
        recommendation_grid[source_row][source_col], recommendation_grid[target_row][target_col] = (
            recommendation_grid[target_row][target_col],
            recommendation_grid[source_row][source_col],
        )
        recommendation_patterns = find_patterns(recommendation_grid)
    else:
        recommendation_patterns = []

    elapsed = time.monotonic() - started
    if progress_callback:
        progress_callback(best_depth, elapsed, False)
    return Recommendation(
        action=best_action,
        score=best_total,
        patterns=recommendation_patterns,
        label=_expectimax_label(best_action, kind, turns),
        cascades=expected_cascades,
        alternative=best_alternative,
        actual_score=immediate_score,
        potential=expected_potential,
        depth=best_depth,
        elapsed=elapsed,
        sample_count=sample_count,
        completed_moves=best_depth,
        exhaustive_moves=exhausted_first_moves,
        exhaustive_complete=second_depth_complete,
        sample_stage_complete=third_complete,
    )


def _select_mcts_root_candidates(candidates, deep_values, deep_potentials, limit=5):
    ranked = sorted(
        candidates,
        key=lambda item: (
            deep_values.get(item["action"], item["score"]),
            deep_potentials.get(item["action"], item["potential"]),
            item["first_score"],
        ),
        reverse=True,
    )
    selected = []
    seen_actions = set()

    def add_candidate(candidate):
        action = candidate["action"]
        if action not in seen_actions:
            selected.append(candidate)
            seen_actions.add(action)

    for metric in ("first_score", "setup", "breakthrough", "created", "lower_bonus"):
        if not candidates:
            break
        add_candidate(max(candidates, key=lambda item: float(item.get(metric, 0.0))))

    for candidate in ranked:
        if len(selected) >= limit:
            break
        add_candidate(candidate)
    return selected[:limit]


def _find_best_action_fast(
    board,
    fever_turns=0,
    fever_ratio=0.0,
    moves_left=None,
    process_pool=None,
    progress_callback=None,
    fever_gauge=0,
    stop_event=None,
):
    started = time.monotonic()
    started_ns = time.monotonic_ns()
    deep_deadline_ns = started_ns + int(3.4 * 1_000_000_000)
    deadline_ns = deep_deadline_ns
    board_bytes = board_to_int8(board).tobytes()
    gauge = max(0, min(50, int(fever_gauge or 0)))
    turns = max(0, min(5, int(fever_turns or 0)))
    _debug_print(
        "SEARCH_START",
        gauge=gauge,
        fever_turns=turns,
        moves_left=moves_left,
        target_seconds=THINK_TIME,
        max_seconds=MAX_THINK_TIME,
    )
    first_actions = _expectimax_actions(board_bytes)
    if not first_actions:
        if progress_callback:
            progress_callback(0, time.monotonic() - started, False)
        return None

    cache = {}
    sample_count = 0
    rollout_count = 0
    stopped = False

    def cache_key_for(state_board, action, state_gauge, state_turns, seed, sample_limit):
        action_key = (
            action.kind,
            tuple(action.source),
            None if action.target is None else tuple(action.target),
        )
        return (state_board, action_key, state_gauge, state_turns, seed, sample_limit)

    def cached_samples(
        state_board,
        action,
        state_gauge,
        state_turns,
        seed,
        sample_limit=SAMPLES,
    ):
        nonlocal sample_count
        cache_key = cache_key_for(
            state_board,
            action,
            state_gauge,
            state_turns,
            seed,
            sample_limit,
        )
        if cache_key in cache:
            return cache[cache_key]
        rng = np.random.default_rng(seed)
        results = []
        for _ in range(sample_limit):
            result = _simulate_flat_action(
                state_board,
                action,
                state_gauge,
                state_turns,
                rng,
            )
            if result is not None:
                results.append(result)
        cache[cache_key] = results
        sample_count += len(results)
        return results

    first_candidates = []
    for first_index, first_action in enumerate(first_actions):
        try:
            _check_search_deadline(deadline_ns, stop_event)
        except TimeoutError:
            stopped = True
            break
        seed = _search_seed(board_bytes, gauge, turns, 1, first_action) ^ zlib.crc32(first_index.to_bytes(8, "little"))
        results = cached_samples(board_bytes, first_action, gauge, turns, seed)
        if not results:
            continue
        first_score = sum(result[1] for result in results) / len(results)
        special_bonus = sum(
            _special_management_bonus(
                first_action,
                board_bytes,
                turns,
                moves_left,
                result[8],
            )
            for result in results
        ) / len(results)
        cascades = sum(result[2] for result in results) / len(results)
        lower_bonus = sum(result[7] for result in results) / len(results)
        created_specials = sum(result[9] for result in results) / len(results)
        setup_bonus = sum(_setup_bonus(result[0]) for result in results) / len(results)
        breakthrough = sum(
            1.0
            for result in results
            if gauge <= 49 and turns == 0 and result[5] > 0
        ) / len(results)
        strategy_score = first_score + special_bonus + _gauge_strategy_bonus(
            gauge,
            turns,
            cascades,
            lower_bonus,
            created_specials,
            setup_bonus,
            breakthrough,
        )
        first_kind = results[0][6]
        first_candidates.append({
            "action": first_action,
            "first_score": first_score,
            "first_results": results,
            "potential": sum(
                _board_potential(result[0], result[4], result[5])[0]
                for result in results
            ) / len(results),
            "cascades": cascades,
            "lower_bonus": lower_bonus,
            "activated": sum(result[8] for result in results) / len(results),
            "special_bonus": special_bonus,
            "created": created_specials,
            "setup": setup_bonus,
            "breakthrough": breakthrough,
            "strategy": strategy_score,
            "plain": cascades == 0.0 and created_specials == 0.0 and setup_bonus == 0.0 and first_kind not in ("five", "cross", "four", "square"),
            "first_kind": first_kind,
        })
        if progress_callback:
            progress_callback(1, time.monotonic() - started, True)

    if not first_candidates:
        if progress_callback:
            progress_callback(0, time.monotonic() - started, False)
        return None

    first_candidates.sort(
        key=lambda item: (item["strategy"], item["first_score"], item["potential"]),
        reverse=True,
    )
    _debug_print(
        "FIRST_CANDIDATES",
        ranked=[
            {
                "action": str(item["action"]),
                "strategy": round(item["strategy"], 3),
                "first_score": round(item["first_score"], 3),
                "potential": round(item["potential"], 3),
                "cascades": round(item["cascades"], 3),
                "lower": round(item["lower_bonus"], 3),
                "created": round(item["created"], 3),
                "setup": round(item["setup"], 3),
                "breakthrough": round(item["breakthrough"], 3),
            }
            for item in first_candidates
        ],
    )
    plain_candidates = [item for item in first_candidates if item["plain"]]
    core_candidates = [item for item in first_candidates if not item["plain"]]
    plain_keep_count = (len(plain_candidates) + 1) // 2
    first_shortlist = sorted(
        core_candidates + plain_candidates[:plain_keep_count],
        key=lambda item: (item["strategy"], item["first_score"], item["potential"]),
        reverse=True,
    )[:FIRST_CANDIDATES]

    second_candidates = []
    for first_index, first_candidate in enumerate(first_shortlist):
        try:
            _check_search_deadline(deadline_ns, stop_event)
        except TimeoutError:
            stopped = True
            break
        second_values = []
        state_pool = []
        second_cascades = []
        second_lower = []
        for first_result in first_candidate["first_results"]:
            first_board, _first_score, _cascade, _removed, first_gauge, first_turns, _kind, _lower, _activated, _created = first_result
            second_actions = _expectimax_actions(first_board)
            best_second_mean = -1.0
            best_second_results = []
            best_second_potential = 0.0
            for second_index, second_action in enumerate(second_actions):
                try:
                    _check_search_deadline(deadline_ns, stop_event)
                except TimeoutError:
                    stopped = True
                    break
                seed = (
                    _search_seed(first_board, first_gauge, first_turns, 2, second_action)
                    ^ zlib.crc32(first_index.to_bytes(8, "little"))
                    ^ zlib.crc32(second_index.to_bytes(8, "little"))
                )
                results = cached_samples(first_board, second_action, first_gauge, first_turns, seed)
                if not results:
                    continue
                mean = sum(
                    result[1]
                    + _special_management_bonus(
                        second_action,
                        first_board,
                        first_turns,
                        None if moves_left is None else max(0, moves_left - 1),
                        result[8],
                    )
                    for result in results
                ) / len(results)
                if mean > best_second_mean:
                    best_second_mean = mean
                    best_second_results = results
                    best_second_potential = sum(
                        _board_potential(result[0], result[4], result[5])[0]
                        for result in results
                    ) / len(results)
            if stopped:
                break
            if best_second_results:
                second_values.append(best_second_mean)
                state_pool.extend(
                    (result[0], result[4], result[5], result[6])
                    for result in best_second_results
                )
                second_cascades.append(sum(result[2] for result in best_second_results) / len(best_second_results))
                second_lower.append(sum(result[7] for result in best_second_results) / len(best_second_results))
        if stopped:
            break
        if not second_values:
            continue
        second_candidates.append({
            "action": first_candidate["action"],
            "score": (
                first_candidate["first_score"]
                + first_candidate["special_bonus"]
                + sum(second_values) / len(second_values)
            ),
            "first_score": first_candidate["first_score"],
            "potential": first_candidate["potential"] + sum(
                _board_potential(state[0], state[1], state[2])[0]
                for state in state_pool
            ) / len(state_pool) if state_pool else first_candidate["potential"],
            "states": state_pool[:DEEP_STATE_LIMIT],
            "cascades": first_candidate["cascades"] + sum(second_cascades) / len(second_cascades),
            "lower_bonus": first_candidate["lower_bonus"] + sum(second_lower) / len(second_lower),
            "setup": first_candidate["setup"],
            "created": first_candidate["created"],
            "breakthrough": first_candidate["breakthrough"],
            "strategy": first_candidate["strategy"],
            "first_kind": first_candidate["first_kind"],
        })
        if progress_callback:
            progress_callback(2, time.monotonic() - started, True)

    if not second_candidates:
        best_candidate = first_shortlist[0]
        return Recommendation(
            action=best_candidate["action"],
            score=best_candidate["first_score"],
            patterns=[],
            label=_expectimax_label(best_candidate["action"], best_candidate["first_kind"], turns),
            cascades=best_candidate["cascades"],
            alternative="없음",
            actual_score=best_candidate["first_score"],
            potential=best_candidate["potential"],
            depth=1,
            elapsed=time.monotonic() - started,
            sample_count=sample_count,
            completed_moves=1,
            exhaustive_moves=len(first_actions),
            exhaustive_complete=False,
            sample_stage_complete=False,
        )

    second_candidates.sort(
        key=lambda item: (item["strategy"], item["score"], item["potential"], item["lower_bonus"]),
        reverse=True,
    )
    deep_candidates = second_candidates[:SECOND_CANDIDATES]
    best_depth = 2
    third_complete = False
    deep_values = {}
    deep_potentials = {}
    deep_depths = {}

    for candidate_index, candidate in enumerate(deep_candidates):
        top_candidate = candidate_index < 3
        deep_sample_limit = DEEP_SAMPLES * 2 if top_candidate else DEEP_SAMPLES
        try:
            _check_search_deadline(deadline_ns, stop_event)
        except TimeoutError:
            stopped = True
            break
        states = candidate["states"]
        if not states:
            deep_values[candidate["action"]] = candidate["score"]
            deep_potentials[candidate["action"]] = candidate["potential"]
            continue

        third_state_results = []
        third_potential = 0.0
        third_cascades = 0.0
        for state_index, state in enumerate(states):
            best_mean = -1.0
            best_results = []
            third_actions = sorted(
                _expectimax_actions(state[0]),
                key=lambda action: _cheap_action_prior(
                    state[0],
                    action,
                    state[1],
                    state[2],
                    max(0, (moves_left if moves_left is not None else 15) - 3),
                ),
                reverse=True,
            )[:DEEP_ACTION_LIMIT]
            for third_index, third_action in enumerate(third_actions):
                try:
                    _check_search_deadline(deadline_ns, stop_event)
                except TimeoutError:
                    stopped = True
                    break
                seed = (
                    _search_seed(state[0], state[1], state[2], 3, third_action)
                    ^ zlib.crc32(state_index.to_bytes(8, "little"))
                    ^ zlib.crc32(third_index.to_bytes(8, "little"))
                )
                results = cached_samples(
                    state[0],
                    third_action,
                    state[1],
                    state[2],
                    seed,
                    deep_sample_limit,
                )
                if not results:
                    continue
                scores = [result[1] for result in results]
                mean = sum(scores) / len(scores) if top_candidate else _trimmed_mean(scores)
                if mean > best_mean:
                    best_mean = mean
                    best_results = results
            if stopped:
                break
            if best_results:
                third_state_results.append(best_results)
                third_potential += sum(
                    _board_potential(result[0], result[4], result[5])[0]
                    for result in best_results
                ) / len(best_results)
                third_cascades += sum(result[2] for result in best_results) / len(best_results)
        if stopped:
            break
        if not third_state_results:
            continue
        third_complete = True
        deep_depths[candidate["action"]] = 3
        third_means = []
        for results in third_state_results:
            scores = [result[1] for result in results]
            third_means.append(
                sum(scores) / len(scores) if top_candidate else _trimmed_mean(scores)
            )
        third_mean = sum(third_means) / len(third_means)

        fourth_state_pool = []
        for state_results in third_state_results:
            best_result = max(state_results, key=lambda result: result[1])
            fourth_state_pool.append((best_result[0], best_result[4], best_result[5], best_result[6]))
        candidate["mcts_states"] = fourth_state_pool

        fourth_means = []
        fourth_potential = 0.0
        fourth_cascades = 0.0
        for state_index, state in enumerate(fourth_state_pool):
            fourth_actions = sorted(
                _expectimax_actions(state[0]),
                key=lambda action: _cheap_action_prior(
                    state[0],
                    action,
                    state[1],
                    state[2],
                    max(0, (moves_left if moves_left is not None else 15) - 4),
                ),
                reverse=True,
            )[:DEEP_ACTION_LIMIT]
            best_mean = -1.0
            best_results = []
            for fourth_index, fourth_action in enumerate(fourth_actions):
                try:
                    _check_search_deadline(deadline_ns, stop_event)
                except TimeoutError:
                    stopped = True
                    break
                seed = (
                    _search_seed(state[0], state[1], state[2], 4, fourth_action)
                    ^ zlib.crc32(state_index.to_bytes(8, "little"))
                    ^ zlib.crc32(fourth_index.to_bytes(8, "little"))
                )
                results = cached_samples(
                    state[0],
                    fourth_action,
                    state[1],
                    state[2],
                    seed,
                    deep_sample_limit,
                )
                if not results:
                    continue
                scores = [result[1] for result in results]
                mean = sum(scores) / len(scores) if top_candidate else _trimmed_mean(scores)
                if mean > best_mean:
                    best_mean = mean
                    best_results = results
            if stopped:
                break
            if best_results:
                fourth_means.append(best_mean)
                fourth_potential += sum(
                    _board_potential(result[0], result[4], result[5])[0]
                    for result in best_results
                ) / len(best_results)
                fourth_cascades += sum(result[2] for result in best_results) / len(best_results)
        if stopped:
            break
        if fourth_means:
            deep_depths[candidate["action"]] = 4
            fourth_mean = sum(fourth_means) / len(fourth_means)
            deep_values[candidate["action"]] = (
                candidate["score"]
                + third_mean * THIRD_MOVE_DISCOUNT
                + fourth_mean * THIRD_MOVE_DISCOUNT * THIRD_MOVE_DISCOUNT
            )
            deep_potentials[candidate["action"]] = (
                candidate["potential"]
                + third_potential / len(third_state_results)
                + fourth_potential / len(fourth_means)
            )
        else:
            deep_values[candidate["action"]] = candidate["score"] + third_mean * THIRD_MOVE_DISCOUNT
            deep_potentials[candidate["action"]] = candidate["potential"] + third_potential / len(third_state_results)

    target_deadline_ns = started_ns + int(THINK_TIME * 1_000_000_000)
    max_deadline_ns = started_ns + int(MAX_THINK_TIME * 1_000_000_000)
    stopped = False
    mcts_roots = []
    selected_mcts_candidates = _select_mcts_root_candidates(
        deep_candidates,
        deep_values,
        deep_potentials,
    )
    _debug_print(
        "MCTS_ROOTS",
        roots=[
            {
                "action": str(item["action"]),
                "deep_value": round(deep_values.get(item["action"], item["score"]), 3),
                "potential": round(deep_potentials.get(item["action"], item["potential"]), 3),
                "first_score": round(item["first_score"], 3),
                "setup": round(item["setup"], 3),
                "breakthrough": round(item["breakthrough"], 3),
                "created": round(item["created"], 3),
                "lower": round(item["lower_bonus"], 3),
            }
            for item in selected_mcts_candidates
        ],
    )
    for candidate in selected_mcts_candidates:
        mcts_states = candidate.get("mcts_states") or candidate.get("states")
        if mcts_states:
            mcts_roots.append((candidate["action"], mcts_states[0][:3]))
    if mcts_roots:
        mcts_rewards, rollout_count = _mcts_run(
            mcts_roots,
            target_deadline_ns,
            max_deadline_ns,
            stop_event,
            max(0, (moves_left if moves_left is not None else 15) - 4),
        )
        for action, reward in mcts_rewards.items():
            if action in deep_values:
                deep_values[action] += reward * MCTS_DISCOUNT

    if deep_values:
        ranked = sorted(
            deep_candidates,
            key=lambda item: (
                deep_values.get(item["action"], item["score"]),
                deep_potentials.get(item["action"], item["potential"]),
                item["lower_bonus"],
            ),
            reverse=True,
        )
        _debug_print(
            "FINAL_RANKING",
            ranked=[
                {
                    "action": str(item["action"]),
                    "deep_value": round(deep_values.get(item["action"], item["score"]), 3),
                    "potential": round(deep_potentials.get(item["action"], item["potential"]), 3),
                    "first_score": round(item["first_score"], 3),
                    "setup": round(item["setup"], 3),
                    "breakthrough": round(item["breakthrough"], 3),
                    "created": round(item["created"], 3),
                    "lower": round(item["lower_bonus"], 3),
                    "depth": deep_depths.get(item["action"], 2),
                }
                for item in ranked
            ],
        )
        best_candidate = ranked[0]
        best_action = best_candidate["action"]
        best_total = deep_values.get(best_action, best_candidate["score"])
        expected_potential = deep_potentials.get(best_action, best_candidate["potential"])
        best_depth = deep_depths.get(best_action, 2)
        best_alternative = (
            f"{format_action(ranked[1]['action'])} ({deep_values.get(ranked[1]['action'], ranked[1]['score']):.0f})"
            if len(ranked) > 1
            else "없음"
        )
    else:
        best_candidate = second_candidates[0]
        best_action = best_candidate["action"]
        best_total = best_candidate["score"]
        expected_potential = best_candidate["potential"]
        best_alternative = "없음"

    recommendation_grid = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    recommendation_patterns = []
    if best_action.kind == "swap":
        source_row, source_col = best_action.source
        target_row, target_col = best_action.target
        recommendation_grid[source_row][source_col], recommendation_grid[target_row][target_col] = (
            recommendation_grid[target_row][target_col],
            recommendation_grid[source_row][source_col],
        )
        recommendation_patterns = find_patterns(recommendation_grid)

    elapsed = time.monotonic() - started
    if progress_callback:
        progress_callback(best_depth, elapsed, False)
    return Recommendation(
        action=best_action,
        score=best_total,
        patterns=recommendation_patterns,
        label=_expectimax_label(best_action, best_candidate["first_kind"], turns),
        cascades=best_candidate.get("cascades", 0.0),
        alternative=best_alternative,
        actual_score=best_candidate["first_score"],
        potential=expected_potential,
        depth=best_depth,
        elapsed=elapsed,
        sample_count=sample_count,
        completed_moves=best_depth,
        exhaustive_moves=len(first_actions),
        exhaustive_complete=True,
        sample_stage_complete=third_complete,
        rollout_count=rollout_count,
    )


def _leaf_value_components(board_bytes, fever_gauge, fever_turns):
    board = _flat_board_to_grid(np.frombuffer(board_bytes, dtype=np.int8))
    special_cells_list = [
        (row, col, board[row][col])
        for row in range(GRID_SIZE)
        for col in range(GRID_SIZE)
        if is_special(board[row][col])
    ]
    special_count = len(special_cells_list)
    special_component = min(1.0, special_count / 5.0)

    special_interaction = 0.0
    for index, (row, col, _gem) in enumerate(special_cells_list):
        for other_row, other_col, _other_gem in special_cells_list[index + 1:]:
            distance = abs(row - other_row) + abs(col - other_col)
            if distance == 1:
                special_interaction += 1.0
            elif distance <= 2:
                special_interaction += 0.35
    interaction_component = min(
        1.0,
        (special_interaction / 6.0 + min(1.0, _special_synergy_count(board_bytes) / 20.0)) / 2.0,
    )

    fever_timing_component = 0.0
    preserved_special_component = 0.0
    if fever_turns == 0:
        fever_timing_component = min(1.0, max(0.0, fever_gauge - 39) / 10.0)
    else:
        preserved_special_component = min(1.0, special_count / 5.0)

    lower_pair_count = 0
    liquidity_pair_count = 0
    for row in range(GRID_SIZE):
        for col in range(GRID_SIZE):
            color = base_color(board[row][col])
            if col + 1 < GRID_SIZE and color and color == base_color(board[row][col + 1]):
                liquidity_pair_count += 1
                if row >= 4:
                    lower_pair_count += 1
            if row + 1 < GRID_SIZE and color and color == base_color(board[row + 1][col]):
                liquidity_pair_count += 1
                if row >= 4:
                    lower_pair_count += 1

    setup_component = min(1.0, _cheap_setup_bonus(board_bytes) / SETUP_FIVE_BONUS)
    immediate_match_component = min(1.0, len(_expectimax_actions(board_bytes)) / 20.0)
    lower_component = min(1.0, lower_pair_count / 12.0)
    liquidity_component = min(1.0, liquidity_pair_count / 49.0)

    components = {
        "special": special_component,
        "interaction": interaction_component,
        "fever_timing": fever_timing_component,
        "preserved_special": preserved_special_component,
        "lower_pair": lower_component,
        "setup": setup_component,
        "immediate_match": immediate_match_component,
        "liquidity": liquidity_component,
    }
    normalized_value = (
        special_component * 0.12
        + interaction_component * 0.15
        + fever_timing_component * 0.12
        + preserved_special_component * 0.15
        + lower_component * 0.12
        + setup_component * 0.12
        + immediate_match_component * 0.10
        + liquidity_component * 0.12
    )
    components["total"] = normalized_value * 120.0
    return components


def _leaf_value_function(board_bytes, fever_gauge, fever_turns):
    return _leaf_value_components(board_bytes, fever_gauge, fever_turns)["total"]


@lru_cache(maxsize=32768)
def _cheap_action_prior(state_board, action, state_gauge, state_turns, moves_left):
    board = _flat_board_to_grid(np.frombuffer(state_board, dtype=np.int8))
    if action.kind == "CLICK":
        return _special_management_bonus(
            action,
            state_board,
            state_turns,
            moves_left,
            0,
        )

    source_row, source_col = action.source
    target_row, target_col = action.target
    swapped = [row[:] for row in board]
    swapped[source_row][source_col], swapped[target_row][target_col] = (
        swapped[target_row][target_col],
        swapped[source_row][source_col],
    )
    pattern_value = 0.0
    for pattern in find_patterns(swapped):
        pattern_value += {
            "five": 900.0,
            "cross": 650.0,
            "four": 320.0,
            "square": 220.0,
            "three": 100.0,
        }.get(pattern.kind, 0.0)
    lower = (source_row + target_row + 2) * LOWER_ROW_BONUS
    fever = 0.0
    if state_turns == 0 and state_gauge >= 40:
        fever = (state_gauge - 39) * 35.0
    setup = _cheap_setup_bonus(state_board) * 0.10
    return pattern_value + lower + fever + setup


def _action_policy_value(state_board, action, state_gauge, state_turns, moves_left, rng):
    result = _simulate_flat_action(
        state_board,
        action,
        state_gauge,
        state_turns,
        rng,
    )
    if result is None:
        return None, float("-inf")
    setup = _cheap_setup_bonus(result[0])
    special_bonus = _special_management_bonus(
        action,
        state_board,
        state_turns,
        moves_left,
        result[8],
    )
    breakthrough = 0.0
    if state_turns == 0 and state_gauge >= 40 and result[5] > 0:
        breakthrough = NEAR_FEVER_BREAKTHROUGH_BONUS * 0.10
    value = (
        result[1]
        + special_bonus
        + setup * MCTS_PRIOR_WEIGHT
        + result[7] * 0.25
        + result[2] * 70.0
        + result[9] * 100.0
        + breakthrough
    )
    return result, value


def _policy_action_result(state_board, state_gauge, state_turns, moves_left, rng):
    actions = _expectimax_actions(state_board)
    actions = sorted(
        actions,
        key=lambda action: _cheap_action_prior(
            state_board,
            action,
            state_gauge,
            state_turns,
            moves_left,
        ),
        reverse=True,
    )[:3]
    best_action = None
    best_result = None
    best_value = float("-inf")
    for action in actions:
        result, value = _action_policy_value(
            state_board,
            action,
            state_gauge,
            state_turns,
            moves_left,
            rng,
        )
        if result is not None and value > best_value:
            best_value = value
            best_action = action
            best_result = result
    return best_action, best_result, best_value


def _mcts_rollout_once(state, rng, moves_left, deadline_ns=None, trace=None):
    state_board, state_gauge, state_turns = state
    score = 0.0
    remaining_moves = max(0, moves_left)
    for _depth in range(MCTS_MAX_DEPTH):
        if remaining_moves <= 0:
            break
        if deadline_ns is not None and time.monotonic_ns() >= deadline_ns:
            break
        action, result, policy_value = _policy_action_result(
            state_board,
            state_gauge,
            state_turns,
            remaining_moves,
            rng,
        )
        if result is None:
            break
        state_board, score_delta, cascades, removed, state_gauge, state_turns = result[:6]
        score += score_delta
        remaining_moves -= 1
        if trace is not None:
            trace.append({
                "depth": _depth + 1,
                "action": str(action),
                "policy_value": round(policy_value, 3),
                "score_delta": round(score_delta, 3),
                "cascades": cascades,
                "removed": removed,
                "gauge": state_gauge,
                "turns": state_turns,
            })
    leaf_components = _leaf_value_components(state_board, state_gauge, state_turns)
    if trace is not None:
        trace.append({"leaf": leaf_components})
    return score + leaf_components["total"]


def _mcts_converged(roots, rollout_count, target_rollouts):
    if rollout_count < target_rollouts:
        return False
    return all(root["visits"] >= MCTS_MIN_ROOT_VISITS for root in roots)


def _mcts_run(
    root_states,
    target_deadline_ns,
    max_deadline_ns,
    stop_event,
    moves_left,
    target_rollouts=MCTS_TARGET_ROLLOUTS,
):
    mcts_started_ns = time.monotonic_ns()
    seed_bytes = int(moves_left).to_bytes(4, "little", signed=False)
    rng = np.random.default_rng(zlib.crc32(b"mcts" + seed_bytes))
    roots = []
    for candidate_action, state in root_states:
        actions = sorted(
            _expectimax_actions(state[0]),
            key=lambda action: _cheap_action_prior(
                state[0],
                action,
                state[1],
                state[2],
                moves_left,
            ),
            reverse=True,
        )[:12]
        prior_values = {}
        for action in actions:
            prior_values[action] = max(
                0.01,
                _cheap_action_prior(
                    state[0],
                    action,
                    state[1],
                    state[2],
                    moves_left,
                ),
            )
        prior_total = sum(prior_values.values())
        children = {
            action: {
                "visits": 0,
                "value": 0.0,
                "prior": prior_values[action] / prior_total,
            }
            for action in actions
        }
        roots.append({
            "action": candidate_action,
            "state": state,
            "children": children,
            "visits": 0,
        })

    _debug_print(
        "MCTS_START",
        roots=[
            {
                "root_action": str(root["action"]),
                "state_gauge": root["state"][1],
                "state_turns": root["state"][2],
                "children": [
                    {
                        "action": str(action),
                        "prior": round(child["prior"], 4),
                    }
                    for action, child in root["children"].items()
                ],
            }
            for root in roots
        ],
        target_rollouts=target_rollouts,
        moves_left=moves_left,
    )

    rollout_count = 0
    stop_reason = "max_deadline"
    while time.monotonic_ns() < max_deadline_ns:
        if stop_event is not None and stop_event.is_set():
            stop_reason = "stop_event"
            break
        for root in roots:
            now_ns = time.monotonic_ns()
            if now_ns >= max_deadline_ns:
                break
            if now_ns >= target_deadline_ns and _mcts_converged(
                roots,
                rollout_count,
                target_rollouts,
            ):
                stop_reason = "target_converged"
                break
            children = root["children"]
            if not children:
                continue
            parent_visits = root["visits"]
            unvisited = [action for action, child in children.items() if child["visits"] == 0]
            if unvisited:
                action = max(
                    unvisited,
                    key=lambda candidate_action: children[candidate_action]["prior"],
                )
            else:
                sqrt_parent = np.sqrt(max(1, parent_visits))
                action = max(
                    children,
                    key=lambda candidate_action: (
                        children[candidate_action]["value"] / children[candidate_action]["visits"]
                        + MCTS_PUCT
                        * children[candidate_action]["prior"]
                        * sqrt_parent
                        / (1 + children[candidate_action]["visits"])
                    ),
                )
            result = _simulate_flat_action(
                root["state"][0],
                action,
                root["state"][1],
                root["state"][2],
                rng,
            )
            if result is None:
                continue
            next_state = (result[0], result[4], result[5])
            rollout_trace = [] if GUIDE_DEBUG else None
            rollout_total = _mcts_rollout_once(
                next_state,
                rng,
                max(0, moves_left - 5),
                max_deadline_ns,
                rollout_trace,
            )
            reward = result[1] + rollout_total
            _debug_print(
                "MCTS_ROLLOUT",
                root_action=str(root["action"]),
                rollout=rollout_count + 1,
                selected_action=str(action),
                immediate_score=round(result[1], 3),
                rollout_score=round(rollout_total, 3),
                reward=round(reward, 3),
                trace=rollout_trace,
            )
            child = children[action]
            child["visits"] += 1
            child["value"] += reward
            root["visits"] += 1
            rollout_count += 1
        now_ns = time.monotonic_ns()
        if now_ns >= target_deadline_ns and _mcts_converged(
            roots,
            rollout_count,
            target_rollouts,
        ):
            stop_reason = "target_converged"
            break

    rewards = {}
    for root in roots:
        children = root["children"]
        visited = [child for child in children.values() if child["visits"] > 0]
        rewards[root["action"]] = (
            sum(child["value"] for child in visited) / sum(child["visits"] for child in visited)
            if visited else 0.0
        )
    _debug_print(
        "MCTS_SUMMARY",
        elapsed=round((time.monotonic_ns() - mcts_started_ns) / 1_000_000_000, 3),
        rollout_count=rollout_count,
        stop_reason=stop_reason,
        roots=[
            {
                "action": str(root["action"]),
                "visits": root["visits"],
                "reward": round(rewards[root["action"]], 3),
                "children": [
                    {
                        "action": str(action),
                        "visits": child["visits"],
                        "average": round(
                            child["value"] / child["visits"] if child["visits"] else 0.0,
                            3,
                        ),
                        "prior": round(child["prior"], 4),
                    }
                    for action, child in root["children"].items()
                ],
            }
            for root in roots
        ],
    )
    return rewards, rollout_count


def create_ocr_reader():
    try:
        easyocr = importlib.import_module("easyocr")
    except ImportError as error:
        raise RuntimeError("OCR dependency missing. Install it with: pip install easyocr") from error
    return easyocr.Reader(["ko", "en"], gpu=False, verbose=False)


def parse_fever_ocr_text(text):
    normalized = re.sub(r"\s+", " ", text).strip()
    gauge_matches = list(re.finditer(r"(\d+)\s*/\s*(\d+)", normalized))
    gauge_current = None
    gauge_total = None
    if gauge_matches:
        gauge_match = gauge_matches[-1]
        gauge_current = int(gauge_match.group(1))
        gauge_total = int(gauge_match.group(2))

    fever_marker = re.search(r"피버|FEVER|동안|5배", normalized, re.IGNORECASE)
    fever_left = 0
    if fever_marker:
        fever_numbers = [int(number) for number in re.findall(r"\d+", normalized)]
        fever_candidates = [number for number in fever_numbers if 1 <= number <= 5]
        fever_left = fever_candidates[0] if fever_candidates else 0
    elif gauge_current is not None and gauge_current >= 50:
        prefix_match = re.search(r"(\d+)\s*[:|]\s*(\d+)\s*/\s*(\d+)", normalized)
        if prefix_match:
            prefix_number = int(prefix_match.group(1))
            fever_left = 5 if prefix_number == 6 else prefix_number
        else:
            number_matches = re.findall(r"\d+", normalized)
            if number_matches:
                prefix_number = int(number_matches[0])
                if prefix_number == 6:
                    fever_left = 5
                elif 1 <= prefix_number <= 5:
                    fever_left = prefix_number

    gauge_pct = round(gauge_current * 100 / gauge_total) if gauge_current is not None and gauge_total else None
    return fever_left, gauge_current, gauge_total, gauge_pct, normalized


def normalize_fever_state(fever_left, gauge_current, gauge_total):
    gauge_below = gauge_current is not None and gauge_current < 50
    gauge_full = gauge_current is not None and gauge_current >= 50
    if gauge_below:
        return 0, False
    if fever_left > 0:
        return fever_left, True
    return (5 if gauge_full else fever_left), gauge_full


def confirm_fever_ocr_state(history, parsed):
    fever_left, gauge_current, gauge_total, gauge_pct, normalized = parsed
    if gauge_current is None:
        history.clear()
        return None
    key = (fever_left, gauge_current, gauge_total)
    history.append(key)
    if len(history) > 3:
        history.pop(0)
    if len(history) == 3 and all(item == key for item in history):
        history.clear()
        return parsed
    return None


def normalize_moves_state(moves_left, moves_total):
    if moves_left is None:
        return 30, 50
    if moves_total is None:
        return moves_left, 50
    return moves_left, moves_total


def extract_white_text(image):
    hsv = cv2.cvtColor(image, cv2.COLOR_BGR2HSV)
    saturation = hsv[:, :, 1]
    value = hsv[:, :, 2]
    white_mask = (saturation <= 65) & (value >= 200)
    white_text = np.where(white_mask, 255, 0).astype(np.uint8)
    return cv2.dilate(white_text, np.ones((3, 3), dtype=np.uint8), iterations=1)


def read_moves_ocr(reader, image):
    if image.size == 0:
        return None, None, ""

    height, width = image.shape[:2]
    white_text = extract_white_text(image)
    enlarged = cv2.resize(white_text, (width * 3, height * 3), interpolation=cv2.INTER_CUBIC)
    results = reader.readtext(
        enlarged,
        detail=0,
        paragraph=False,
        allowlist="0123456789/",
    )
    text = " ".join(str(result) for result in results)
    normalized = re.sub(r"\s+", " ", text).strip()
    numbers = [int(number) for number in re.findall(r"\d+", normalized)]
    if len(numbers) < 2:
        print(f"moves OCR raw text: {normalized or '<empty>'}")
        return None, None, normalized
    return numbers[0], 50, normalized


def _ocr_fever_count(reader, count_crop):
    if count_crop.size == 0:
        return None
    hsv = cv2.cvtColor(count_crop, cv2.COLOR_BGR2HSV)
    value = hsv[:, :, 2]
    masks = []
    _, binary_mask = cv2.threshold(value, 175, 255, cv2.THRESH_BINARY)
    masks.append(binary_mask)
    _, otsu_mask = cv2.threshold(
        value,
        0,
        255,
        cv2.THRESH_BINARY + cv2.THRESH_OTSU,
    )
    masks.append(otsu_mask)
    masks.append(cv2.adaptiveThreshold(
        value,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY,
        15,
        3,
    ))

    votes = {count: 0.0 for count in range(1, 6)}
    for mask in masks:
        enlarged = cv2.resize(
            mask,
            (mask.shape[1] * 8, mask.shape[0] * 8),
            interpolation=cv2.INTER_CUBIC,
        )
        results = reader.readtext(
            enlarged,
            detail=1,
            paragraph=False,
            allowlist="12345",
        )
        for _box, text, confidence in results:
            digits = [int(digit) for digit in str(text) if digit in "12345"]
            if digits:
                votes[digits[-1]] += float(confidence)

    best_count = max(votes, key=votes.get)
    return best_count if votes[best_count] > 0.0 else None


def read_fever_ocr(reader, image):
    if image.size == 0:
        return parse_fever_ocr_text("")

    height, width = image.shape[:2]
    hsv = cv2.cvtColor(image, cv2.COLOR_BGR2HSV)
    value = hsv[:, :, 2]
    _, value_text = cv2.threshold(value, 175, 255, cv2.THRESH_BINARY)
    enlarged = cv2.resize(
        value_text,
        (int(width * 2.5), int(height * 2.5)),
        interpolation=cv2.INTER_CUBIC,
    )
    results = reader.readtext(enlarged, detail=0, paragraph=False)
    text = " ".join(str(result) for result in results)
    parsed = parse_fever_ocr_text(text)

    count_crop = image[:, int(width * 0.39):int(width * 0.43)]
    fever_left = _ocr_fever_count(reader, count_crop)
    if fever_left is not None:
        parsed = (fever_left, *parsed[1:])
    return parsed


def draw_dotted_rect(image, top_left, bottom_right, color, thickness=2, dash=6):
    x1, y1 = top_left
    x2, y2 = bottom_right
    for start in range(x1, x2, dash * 2):
        cv2.line(image, (start, y1), (min(start + dash, x2), y1), color, thickness)
        cv2.line(image, (start, y2), (min(start + dash, x2), y2), color, thickness)
    for start in range(y1, y2, dash * 2):
        cv2.line(image, (x1, start), (x1, min(start + dash, y2)), color, thickness)
        cv2.line(image, (x2, start), (x2, min(start + dash, y2)), color, thickness)


def save_preview_image(display, recommendation, sequence):
    os.makedirs(HISTORY_DIR, exist_ok=True)
    timestamp = time.strftime("%Y%m%d_%H%M%S")
    filename = f"{timestamp}_{sequence:03d}_{recommendation.score:.0f}.png"
    path = os.path.join(HISTORY_DIR, filename)
    if not cv2.imwrite(path, display):
        raise OSError(f"Failed to save preview image: {path}")
    return path


def progress_ui_state(progress):
    state = progress.get("state", "WAITING")
    depth = int(progress.get("depth", 0))
    elapsed = float(progress.get("elapsed", 0.0))
    started_at = progress.get("started_at")
    rollout_count = int(progress.get("rollout_count", 0))
    if state == "THINKING":
        if started_at is not None:
            elapsed = max(elapsed, time.monotonic() - started_at)
        return (
            min(0.99, elapsed / THINK_TIME),
            f"계산 중... [{elapsed:.1f}s / 목표 {THINK_TIME:.1f}s | 최대 {MAX_THINK_TIME:.1f}s]",
        )
    if state == "DONE":
        return (
            1.0,
            f"계산 완료! [탐색 표본 {rollout_count}회 | {elapsed:.1f}s / 최대 {MAX_THINK_TIME:.1f}s]",
        )
    return 0.0, "보드 안정화 대기중..."


def draw_guide(
    board_image,
    board,
    confidence,
    recommendation,
    fever_left,
    fever_active,
    gauge_pct,
    gauge_current,
    gauge_total,
    moves_left,
    moves_total,
    status,
    region_summary="",
    search_progress=None,
):
    cell_h = board_image.shape[0] / GRID_SIZE
    cell_w = board_image.shape[1] / GRID_SIZE
    header = np.zeros((220, board_image.shape[1], 3), dtype=np.uint8)
    header[:] = (28, 35, 38)
    label = recommendation.label if recommendation else "추천 행동 없음"
    summary = "추천 수 확정" if recommendation else "예상 점수 대기"
    alternative = f"2순위: {recommendation.alternative}" if recommendation else "2순위: 없음"
    gauge_text = (
        f"{gauge_pct}% ({gauge_current}/{gauge_total})"
        if gauge_pct is not None and gauge_current is not None and gauge_total is not None
        else "판독 대기"
    )
    if fever_active:
        fever_text = f"FEVER {fever_left}/5 발동! (점수 5배) | 게이지 {gauge_text}"
    else:
        fever_text = f"FEVER 0/5 | 게이지 {gauge_text}"
    actual_score = recommendation.actual_score if recommendation else 0.0
    progress = search_progress or {}
    progress_fraction, progress_label = progress_ui_state(progress)
    moves_text = (
        f"남은 횟수: {moves_left}/{moves_total}"
        if moves_left is not None and moves_total is not None
        else "남은 횟수: 판독 대기"
    )
    display = np.vstack((header, board_image.copy()))
    offset_y = header.shape[0]
    cell_labels = []
    cell_colors = {
        "red": (40, 50, 255),
        "yellow": (0, 220, 255),
        "cyan": (255, 220, 0),
        "navy": (210, 80, 45),
        "white": (245, 245, 245),
        "LINE": (0, 235, 145),
        SPECIAL_LINE_H: (0, 235, 145),
        SPECIAL_LINE_V: (0, 235, 145),
        SPECIAL_RAINBOW: (220, 95, 255),
        SPECIAL_BOMB: (40, 70, 255),
        "unknown": (150, 150, 150),
    }
    cell_names = {
        "red": "R",
        "yellow": "Y",
        "cyan": "C",
        "navy": "N",
        "white": "W",
        "LINE": "LINE",
        SPECIAL_LINE_H: "LINE_H",
        SPECIAL_LINE_V: "LINE_V",
        SPECIAL_RAINBOW: "RAINBOW",
        SPECIAL_BOMB: "BOMB",
        "unknown": "??",
    }

    for row in range(GRID_SIZE):
        for col in range(GRID_SIZE):
            x1, y1 = int(col * cell_w), int(row * cell_h) + offset_y
            x2, y2 = int((col + 1) * cell_w), int((row + 1) * cell_h) + offset_y
            gem = board[row][col]
            if gem.startswith("RAINBOW:"):
                gem = SPECIAL_RAINBOW
            text = cell_names.get(gem, "??")
            border = cell_colors.get(gem, (150, 150, 150))
            cv2.rectangle(display, (x1 + 3, y1 + 3), (x2 - 3, y2 - 3), border, 1)
            cell_labels.append((f"{text} {confidence[row][col]:.2f}", x1 + 5, y1 + 3))

    rgb_image = Image.fromarray(cv2.cvtColor(display, cv2.COLOR_BGR2RGB))
    text_draw = ImageDraw.Draw(rgb_image)
    try:
        font_path = "C:/Windows/Fonts/malgun.ttf"
        header_font = ImageFont.truetype(font_path, 19)
        cell_font = ImageFont.truetype(font_path, 13)
    except OSError:
        header_font = ImageFont.load_default()
        cell_font = ImageFont.load_default()
    text_draw.text((12, 5), label[:48], font=header_font, fill=(245, 245, 245))
    text_draw.text((12, 29), summary[:75], font=cell_font, fill=(255, 215, 120))
    text_draw.text((12, 51), alternative[:75], font=cell_font, fill=(175, 220, 245))
    text_draw.text((12, 78), fever_text[:80], font=cell_font, fill=(100, 230, 255))
    text_draw.text((12, 101), moves_text[:80], font=cell_font, fill=(255, 180, 100))
    text_draw.text((12, 124), f"실제 점수 예측값: {actual_score:.0f}점", font=cell_font, fill=(180, 255, 170))
    text_draw.text((12, 147), status[:85], font=cell_font, fill=(200, 220, 220))
    text_draw.text((12, 168), region_summary[:85], font=cell_font, fill=(160, 230, 190))
    text_draw.text((12, 188), progress_label, font=cell_font, fill=(255, 220, 130))
    for text, x, y in cell_labels:
        text_draw.text((x, y), text, font=cell_font, fill=(255, 255, 255))
    display = cv2.cvtColor(np.asarray(rgb_image), cv2.COLOR_RGB2BGR)
    bar_left, bar_top = 12, 207
    bar_right = max(bar_left + 1, display.shape[1] - 12)
    cv2.rectangle(display, (bar_left, bar_top), (bar_right, bar_top + 8), (90, 100, 105), 1)
    fill_right = bar_left + int((bar_right - bar_left) * progress_fraction)
    if fill_right > bar_left:
        cv2.rectangle(display, (bar_left + 1, bar_top + 1), (fill_right, bar_top + 7), (80, 220, 130), -1)

    if recommendation:
        for pattern in recommendation.patterns:
            for row, col in pattern.cells:
                x1, y1 = int(col * cell_w) + 2, int(row * cell_h) + offset_y + 2
                x2, y2 = int((col + 1) * cell_w) - 2, int((row + 1) * cell_h) + offset_y - 2
                draw_dotted_rect(display, (x1, y1), (x2, y2), (255, 255, 0), 2)

        source_row, source_col = recommendation.action.source
        source_center = (int((source_col + 0.5) * cell_w), int((source_row + 0.5) * cell_h) + offset_y)
        if recommendation.action.kind == "CLICK":
            cv2.circle(display, source_center, int(min(cell_w, cell_h) * 0.43), (0, 130, 255), 4)
            cv2.circle(display, source_center, int(min(cell_w, cell_h) * 0.25), (0, 220, 255), 2)
            rgb_image = Image.fromarray(cv2.cvtColor(display, cv2.COLOR_BGR2RGB))
            text_draw = ImageDraw.Draw(rgb_image)
            text_draw.text((source_center[0] - 15, source_center[1] - 46), "클릭!", font=cell_font, fill=(255, 190, 0))
            display = cv2.cvtColor(np.asarray(rgb_image), cv2.COLOR_RGB2BGR)
        elif recommendation.action.target:
            target_row, target_col = recommendation.action.target
            target_center = (int((target_col + 0.5) * cell_w), int((target_row + 0.5) * cell_h) + offset_y)
            cv2.circle(display, source_center, max(8, int(min(cell_w, cell_h) * 0.16)), (0, 255, 255), 3)
            cv2.arrowedLine(display, source_center, target_center, (0, 255, 255), 4, tipLength=0.25)

    return display


def make_topmost(window_name):
    try:
        cv2.setWindowProperty(window_name, cv2.WND_PROP_TOPMOST, 1)
    except cv2.error:
        pass
    hwnd = win32gui.FindWindow(None, window_name)
    if hwnd:
        screen_width = win32api.GetSystemMetrics(0)
        screen_height = win32api.GetSystemMetrics(1)
        width, height = 580, 700
        win32gui.SetWindowPos(hwnd, win32con.HWND_TOPMOST, 10, max(0, screen_height - height - 10), width, min(height, screen_height - 100), win32con.SWP_SHOWWINDOW)


def main():
    fallback_calibration = load_shared_config()
    templates = load_templates()
    ocr_reader = create_ocr_reader()
    title_hint = fallback_calibration.get("window_title_hint", WINDOW_HINT)
    window = find_game_window(title_hint)
    if not window:
        raise RuntimeError(f"Game window containing '{title_hint}' was not found")
    hwnd, title, window_rect = window
    if not wait_for_foreground(hwnd):
        raise RuntimeError("The game window is covered or not in the foreground; bring it forward and restart the guide")

    print(f"Read-only guide attached to: {title}")
    print("Play in the game yourself. Press r to refresh the board, a to re-detect regions; press q in either window to quit.")
    cv2.namedWindow(PREVIEW_NAME, cv2.WINDOW_NORMAL)
    cv2.resizeWindow(PREVIEW_NAME, 580, 700)
    recommendation = None
    fever_left = 0
    fever_active = False
    fever_ocr_history = []
    gauge_pct = None
    gauge_current = None
    gauge_total = None
    moves_left = None
    moves_total = None
    last_moves_text = "이동 OCR 대기"
    last_ratio = 0.0
    last_ocr_text = "OCR 대기"
    last_status = "확정 보드 대기"
    board = [["unknown" for _ in range(GRID_SIZE)] for _ in range(GRID_SIZE)]
    confidence = [[0.0 for _ in range(GRID_SIZE)] for _ in range(GRID_SIZE)]
    locked_board = None
    locked_confidence = None
    locked_board_image = None
    topmost_set = False
    a_was_down = False
    r_was_down = False
    s_was_down = False
    search_manager = multiprocessing.Manager()
    search_stop_event = search_manager.Event()
    process_pool = ProcessPoolExecutor(
        max_workers=PROCESS_WORKERS,
        initializer=_initialize_search_worker,
    )
    search_thread_pool = ThreadPoolExecutor(max_workers=1, thread_name_prefix="deep-search")
    search_progress_lock = Lock()
    search_progress_state = {
        "active": False,
        "state": "WAITING",
        "depth": 0,
        "elapsed": 0.0,
        "started_at": None,
        "rollout_count": 0,
    }
    search_future = None
    search_future_generation = None
    pending_search = None
    search_generation = 0
    pending_confirmation = None
    history_sequence = 0
    history_save_pending = False

    def submit_search(request):
        generation, search_board, search_fever, search_ratio, search_moves, search_gauge = request
        search_stop_event.clear()

        def update_progress(depth, elapsed, active):
            with search_progress_lock:
                if generation == search_generation:
                    search_progress_state.update(
                        active=active,
                        state="THINKING",
                        depth=depth,
                        elapsed=elapsed,
                    )

        def run_search():
            result = _find_best_action_fast(
                search_board,
                search_fever,
                search_ratio,
                search_moves,
                process_pool,
                update_progress,
                search_gauge,
                search_stop_event,
            )
            with search_progress_lock:
                if generation == search_generation:
                    search_progress_state["active"] = False
            return generation, result

        return search_thread_pool.submit(run_search)

    with mss.MSS() as sct:
        initial_frame = capture_frame(sct, window_rect)
        calibration, board_region, fever_region, region_summary = resolve_regions(
            initial_frame, window_rect, templates, fallback_calibration
        )
        print(region_summary)
        last_frame = initial_frame
        last_scan_at = time.monotonic()
        while True:
            now = time.monotonic()
            scan_due = now - last_scan_at >= SCAN_INTERVAL
            thinking = search_future is not None and not search_future.done()
            if scan_due and not thinking:
                frame = capture_frame(sct, window_rect)
                last_frame = frame
                last_scan_at = now
                scan_allowed = True
            else:
                frame = last_frame
                scan_allowed = False

            if scan_allowed:
                fever_ocr_image = crop_percent(
                    frame,
                    window_rect,
                    calibration["fever_ocr_rect"],
                )
                parsed_fever = read_fever_ocr(ocr_reader, fever_ocr_image)
                confirmed_fever = confirm_fever_ocr_state(
                    fever_ocr_history,
                    parsed_fever,
                )
                if confirmed_fever is not None:
                    fever_left, gauge_current, gauge_total, gauge_pct, last_ocr_text = confirmed_fever
                    fever_left, gauge_full = normalize_fever_state(
                        fever_left,
                        gauge_current,
                        gauge_total,
                    )
                    fever_active = fever_left > 0

            frames_match = False
            confirmation_waiting = False
            if not scan_allowed:
                candidate_board = board
                candidate_confidence = confidence
                candidate_image = (
                    locked_board_image
                    if locked_board_image is not None
                    else crop_percent(frame, window_rect, calibration["board_rect"])
                )
                candidate_frame = frame
                first_minimum_score = 1.0
                second_minimum_score = 1.0
            elif pending_confirmation is None:
                board_image = crop_percent(frame, window_rect, calibration["board_rect"])
                first_board, first_confidence = classify_board(board_image, templates)
                first_minimum_score = min(min(row) for row in first_confidence)
                candidate_board = first_board
                candidate_confidence = first_confidence
                candidate_image = board_image
                candidate_frame = frame
                second_minimum_score = first_minimum_score
                if first_minimum_score >= LOCK_MIN_TEMPLATE_SCORE:
                    pending_confirmation = {
                        "captured_at": time.monotonic(),
                        "frames": [{
                            "board": first_board,
                            "confidence": first_confidence,
                            "image": board_image,
                            "frame": frame,
                            "minimum_score": first_minimum_score,
                        }],
                    }
                    confirmation_waiting = True
            else:
                first_frame = pending_confirmation["frames"][0]
                first_board = first_frame["board"]
                first_confidence = first_frame["confidence"]
                first_minimum_score = first_frame["minimum_score"]
                candidate_board = first_board
                candidate_confidence = first_confidence
                candidate_image = first_frame["image"]
                candidate_frame = first_frame["frame"]
                second_minimum_score = first_minimum_score
                if time.monotonic() - pending_confirmation["captured_at"] >= FRAME_CONFIRM_DELAY:
                    current_frame = frame
                    current_board_image = crop_percent(current_frame, window_rect, calibration["board_rect"])
                    current_board, current_confidence = classify_board(current_board_image, templates)
                    current_minimum_score = min(min(row) for row in current_confidence)
                    current_frame_data = {
                        "board": current_board,
                        "confidence": current_confidence,
                        "image": current_board_image,
                        "frame": current_frame,
                        "minimum_score": current_minimum_score,
                    }
                    pending_frames = pending_confirmation["frames"] + [current_frame_data]
                    frames_match, second_minimum_score = three_frame_match_decision(pending_frames)
                    candidate_board = current_board
                    candidate_confidence = current_confidence
                    candidate_image = current_board_image
                    candidate_frame = current_frame
                    second_minimum_score = current_minimum_score
                    if frames_match:
                        pending_confirmation = None
                    elif all(
                        frame_data["board"] == current_board
                        for frame_data in pending_frames
                    ) and current_minimum_score >= LOCK_MIN_TEMPLATE_SCORE:
                        pending_confirmation = {
                            "captured_at": time.monotonic(),
                            "frames": pending_frames,
                        }
                        confirmation_waiting = True
                    else:
                        pending_confirmation = None
                        if current_minimum_score >= LOCK_MIN_TEMPLATE_SCORE:
                            pending_confirmation = {
                                "captured_at": time.monotonic(),
                                "frames": [current_frame_data],
                            }
                            confirmation_waiting = True
                else:
                    confirmation_waiting = True

            should_lock, changed_cells, minimum_score = board_lock_decision(
                candidate_board,
                candidate_confidence,
                locked_board,
            )
            should_lock = should_lock and frames_match

            if should_lock:
                moves_ocr_image = crop_percent(
                    candidate_frame,
                    window_rect,
                    calibration["moves_ocr_rect"],
                )
                moves_left, moves_total, last_moves_text = read_moves_ocr(
                    ocr_reader,
                    moves_ocr_image,
                )
                if moves_left is None:
                    last_moves_text = "OCR 실패: 안전값 30/50"
                moves_left, moves_total = normalize_moves_state(moves_left, moves_total)
                last_ratio = gauge_pct / 100 if gauge_pct is not None else 0.0
                if locked_board is not None:
                    _observe_refill_distribution(locked_board, candidate_board)
                locked_board = [row[:] for row in candidate_board]
                locked_confidence = [row[:] for row in candidate_confidence]
                locked_board_image = candidate_image.copy()
                board = locked_board
                confidence = locked_confidence
                search_generation += 1
                pending_search = (
                    search_generation,
                    [row[:] for row in locked_board],
                    fever_left,
                    last_ratio,
                    moves_left,
                    gauge_current or 0,
                )
                recommendation = None
                with search_progress_lock:
                    search_progress_state.update(
                        active=True,
                        state="THINKING",
                        depth=0,
                        elapsed=0.0,
                        started_at=time.monotonic(),
                        rollout_count=0,
                    )
                moves_status = f"남은 횟수: {moves_left}/{moves_total}" if moves_left is not None and moves_total is not None else "남은 횟수: 판독 대기"
                last_status = f"LOCK | {changed_cells}칸 변경 | OCR: {last_ocr_text or '인식 텍스트 없음'} | {moves_status}"
            elif locked_board is not None:
                board = locked_board
                confidence = locked_confidence
                if confirmation_waiting:
                    last_status = "잠금 유지 | 2프레임 확인 대기"
                elif first_minimum_score < LOCK_MIN_TEMPLATE_SCORE:
                    last_status = f"잠금 유지 | 첫 프레임 유사도 {first_minimum_score:.2f}"
                elif second_minimum_score < LOCK_MIN_TEMPLATE_SCORE:
                    last_status = f"잠금 유지 | 두 번째 프레임 유사도 {second_minimum_score:.2f}"
                elif not frames_match:
                    last_status = "잠금 유지 | 2프레임 보드 불일치"
                else:
                    last_status = f"잠금 유지 | 후보 {minimum_score:.2f} | {changed_cells}칸 차이"
            else:
                board = candidate_board
                confidence = candidate_confidence
                if confirmation_waiting:
                    last_status = "대기 | 2프레임 확인 중"
                elif first_minimum_score < LOCK_MIN_TEMPLATE_SCORE:
                    last_status = f"대기 | 첫 프레임 유사도 {first_minimum_score:.2f}"
                elif second_minimum_score < LOCK_MIN_TEMPLATE_SCORE:
                    last_status = f"대기 | 두 번째 프레임 유사도 {second_minimum_score:.2f}"
                elif not frames_match:
                    last_status = "대기 | 2프레임 보드 불일치"
                else:
                    last_status = f"대기 | {changed_cells}칸 차이 (필요 {LOCK_MIN_CHANGED_CELLS})"

            if search_future is not None and search_future.done():
                try:
                    completed_generation, completed_recommendation = search_future.result()
                    if completed_generation == search_generation:
                        recommendation = completed_recommendation
                        history_save_pending = True
                        with search_progress_lock:
                            search_progress_state.update(
                                active=False,
                                state="DONE",
                                depth=recommendation.depth,
                                elapsed=recommendation.elapsed,
                                rollout_count=recommendation.rollout_count,
                            )
                        if search_stop_event.is_set():
                            last_status = (
                                "탐색 중단 | "
                                f"완료 깊이 {recommendation.depth}수 | "
                                f"첫수 전수 {recommendation.exhaustive_moves}개"
                            )
                        else:
                            last_status = (
                                "탐색 완료 | "
                                f"완료 깊이 {recommendation.depth}수 | "
                                f"표본 {recommendation.sample_count}회"
                            )
                        print(
                            f"추천 수: {format_action(recommendation.action)} | "
                            f"실제 기대점수 {recommendation.score:.0f} | "
                            f"완료 깊이 {recommendation.depth}수 | "
                            f"탐색 표본 {recommendation.rollout_count}회 | "
                            f"경과 {recommendation.elapsed:.2f}s"
                        )
                except Exception as error:
                    last_status = f"탐색 오류: {error}"
                    print(last_status)
                search_future = None
                search_future_generation = None

            if search_future is None and pending_search is not None:
                request = pending_search
                pending_search = None
                search_future_generation = request[0]
                with search_progress_lock:
                    search_progress_state.update(
                        active=True,
                        state="THINKING",
                        depth=0,
                        elapsed=0.0,
                        started_at=time.monotonic(),
                        rollout_count=0,
                    )
                search_future = submit_search(request)

            with search_progress_lock:
                current_search_progress = dict(search_progress_state)

            preview_image = locked_board_image if locked_board_image is not None else candidate_image
            display = draw_guide(
                preview_image,
                board,
                confidence,
                recommendation,
                fever_left,
                fever_active,
                gauge_pct,
                gauge_current,
                gauge_total,
                moves_left,
                moves_total,
                last_status,
                region_summary,
                current_search_progress,
            )
            preview_scale = min(560 / display.shape[1], 660 / display.shape[0], 1.0)
            if preview_scale < 1:
                display = cv2.resize(display, (int(display.shape[1] * preview_scale), int(display.shape[0] * preview_scale)), interpolation=cv2.INTER_AREA)
            if history_save_pending and recommendation is not None:
                history_sequence += 1
                try:
                    saved_path = save_preview_image(display, recommendation, history_sequence)
                    print(f"미리보기 저장: {saved_path}")
                except OSError as error:
                    print(error)
                history_save_pending = False
            cv2.imshow(PREVIEW_NAME, display)
            if not topmost_set:
                make_topmost(PREVIEW_NAME)
                topmost_set = True
            key = cv2.waitKey(33) & 0xFF
            if key == ord("q") or win32api.GetAsyncKeyState(ord("Q")) & 0x8000:
                search_stop_event.set()
                break
            s_down = bool(win32api.GetAsyncKeyState(ord("S")) & 0x8000)
            s_event = key in (ord("s"), ord("S"))
            s_pressed = (s_down or s_event) and not s_was_down
            s_was_down = s_down or s_event
            if s_pressed and search_future is not None and not search_future.done():
                search_stop_event.set()
                last_status = "중단 요청 | 완료된 최선 깊이 결과 확정 중"
            r_down = bool(win32api.GetAsyncKeyState(ord("R")) & 0x8000)
            r_event = key in (ord("r"), ord("R"))
            r_pressed = (r_down or r_event) and not r_was_down
            r_was_down = r_down or r_event
            if r_pressed:
                search_stop_event.set()
                search_generation += 1
                pending_search = None
                pending_confirmation = None
                with search_progress_lock:
                    search_progress_state.update(
                        active=False,
                        state="WAITING",
                        depth=0,
                        elapsed=0.0,
                        started_at=None,
                        rollout_count=0,
                    )
                locked_board = None
                locked_confidence = None
                locked_board_image = None
                recommendation = None
                history_save_pending = False
                fever_left = 0
                fever_active = False
                fever_ocr_history.clear()
                gauge_pct = None
                gauge_current = None
                gauge_total = None
                moves_left = None
                moves_total = None
                last_moves_text = "이동 OCR 대기"
                last_ratio = 0.0
                last_ocr_text = "OCR 대기"
                last_status = "새로고침 | 보드 재인식 시작"
                print("r 키: 잠금 보드 초기화 후 즉시 재캡처")
                continue
            a_down = bool(win32api.GetAsyncKeyState(ord("A")) & 0x8000)
            a_event = key in (ord("a"), ord("A"))
            a_pressed = (a_down or a_event) and not a_was_down
            a_was_down = a_down or a_event
            if a_pressed:
                search_stop_event.set()
                preview_hwnd = win32gui.FindWindow(None, PREVIEW_NAME)
                if preview_hwnd:
                    win32gui.ShowWindow(preview_hwnd, win32con.SW_HIDE)
                try:
                    refreshed_window = find_game_window(title_hint)
                    if not refreshed_window:
                        raise RuntimeError(f"Game window containing '{title_hint}' was not found")
                    refreshed_hwnd, refreshed_title, refreshed_rect = refreshed_window
                    if not wait_for_foreground(refreshed_hwnd, timeout=5):
                        raise RuntimeError("The game window did not become foreground for re-detection")
                    refreshed_frame = capture_frame(sct, refreshed_rect)
                    refreshed_calibration, refreshed_board, refreshed_fever, refreshed_summary = resolve_regions(
                        refreshed_frame,
                        refreshed_rect,
                        templates,
                        fallback_calibration,
                    )
                    hwnd, title, window_rect = refreshed_hwnd, refreshed_title, refreshed_rect
                    calibration = refreshed_calibration
                    board_region, fever_region = refreshed_board, refreshed_fever
                    region_summary = refreshed_summary
                    search_generation += 1
                    pending_search = None
                    pending_confirmation = None
                    with search_progress_lock:
                        search_progress_state.update(
                            active=False,
                            state="WAITING",
                            depth=0,
                            elapsed=0.0,
                            started_at=None,
                            rollout_count=0,
                        )
                    locked_board = None
                    locked_confidence = None
                    locked_board_image = None
                    recommendation = None
                    fever_left = 0
                    fever_active = False
                    fever_ocr_history.clear()
                    gauge_pct = None
                    gauge_current = None
                    gauge_total = None
                    moves_left = None
                    moves_total = None
                    last_moves_text = "이동 OCR 대기"
                    last_ratio = 0.0
                    last_ocr_text = "OCR 대기"
                    last_status = "영역 재탐색 완료 | 새 보드 인식 대기"
                    print(region_summary)
                except (RuntimeError, ValueError, cv2.error) as error:
                    last_status = f"자동 재탐색 실패: {error}"
                    print(last_status)
                finally:
                    if preview_hwnd:
                        win32gui.ShowWindow(preview_hwnd, win32con.SW_SHOW)
                        make_topmost(PREVIEW_NAME)
    search_stop_event.set()
    search_thread_pool.shutdown(wait=True, cancel_futures=True)
    process_pool.shutdown(wait=True, cancel_futures=True)
    search_manager.shutdown()

    cv2.destroyAllWindows()


if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()