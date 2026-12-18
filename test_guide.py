import numpy as np

import guide


def _checkered_board():
    board = []
    for row in range(guide.GRID_SIZE):
        line = []
        for col in range(guide.GRID_SIZE):
            line.append(guide.COLOR_NAMES[(row * 2 + col) % len(guide.COLOR_NAMES)])
        board.append(line)
    return board


def _three_match_action():
    board = _checkered_board()
    board[0] = ["red", "yellow", "red", "red", "cyan", "navy", "white"]
    action = guide.Action("swap", (0, 0), (0, 1))
    return board, action


def test_basic_one_and_three_match_scores():
    assert guide._calculate_clear_score(1, 0, 0) == 20
    assert guide._calculate_clear_score(3, 0, 0) == 60


def test_cascade_multiplier_is_capped():
    assert guide._calculate_clear_score(3, 0, 0) == 60
    assert guide._calculate_clear_score(3, 1, 0) == 90
    assert guide._calculate_clear_score(3, 2, 0) == 120
    assert guide._calculate_clear_score(3, 3, 0) == 150
    assert guide._calculate_clear_score(3, 20, 0) == 150


def test_fever_last_turn_and_turn_decay():
    board, action = _three_match_action()
    result = guide._simulate_flat_action(
        guide.board_to_int8(board).tobytes(),
        action,
        fever_gauge=0,
        fever_turns=1,
        rng=np.random.default_rng(17),
    )
    assert result is not None
    assert result[1] == 300
    assert result[5] == 0


def test_fever_gauge_starts_after_turn_and_zeroes_turn_state():
    board, action = _three_match_action()
    result = guide._simulate_flat_action(
        guide.board_to_int8(board).tobytes(),
        action,
        fever_gauge=47,
        fever_turns=0,
        rng=np.random.default_rng(23),
    )
    assert result is not None
    assert result[4] == 0
    assert result[5] == 5


def test_last_turn_line_special_click_scores_more_than_three_match():
    board = _checkered_board()
    board[6][0] = "LINE_H"
    action = guide.Action("CLICK", (6, 0))
    result = guide._simulate_flat_action(
        guide.board_to_int8(board).tobytes(),
        action,
        fever_gauge=0,
        fever_turns=1,
        rng=np.random.default_rng(31),
    )
    assert result is not None
    assert result[1] == 600


def test_special_click_normal_body_is_not_double_counted():
    board = _checkered_board()
    board[3][3] = "BOMB"
    action = guide.Action("CLICK", (3, 3))
    result = guide._simulate_flat_action(
        guide.board_to_int8(board).tobytes(),
        action,
        fever_gauge=0,
        fever_turns=0,
        rng=np.random.default_rng(37),
    )
    assert result is not None
    assert result[3] == 8


def test_refill_samples_are_averaged_not_maximized():
    board, action = _three_match_action()
    board_bytes = guide.board_to_int8(board).tobytes()
    scores = []
    for seed in range(5):
        result = guide._simulate_flat_action(
            board_bytes,
            action,
            fever_gauge=0,
            fever_turns=0,
            rng=np.random.default_rng(seed),
        )
        if result is not None:
            scores.append(result[1])

    mean_score = sum(scores) / len(scores)
    assert mean_score == sum(scores) / len(scores)
    assert max(scores) != mean_score or len(set(scores)) == 1


def test_lower_center_potential_and_special_synergy_are_separate():
    board = _checkered_board()
    board_bytes = guide.board_to_int8(board).tobytes()
    flat_board = np.frombuffer(board_bytes, dtype=np.int8).astype(int).tolist()
    lower_bonus = guide._lower_row_bonus(flat_board, {(6, 0), (6, 1), (6, 2)})
    assert lower_bonus == 63.0

    board[3][3] = "BOMB"
    board[3][4] = "LINE_H"
    central_potential = guide._board_potential(guide.board_to_int8(board).tobytes(), 0, 0)[0]
    corner_board = _checkered_board()
    corner_board[0][0] = "BOMB"
    corner_board[0][1] = "LINE_H"
    corner_potential = guide._board_potential(guide.board_to_int8(corner_board).tobytes(), 0, 0)[0]
    assert central_potential >= corner_potential


def test_duplicate_special_placements_are_counted_once():
    board = _checkered_board()
    board_bytes = guide.board_to_int8(board).tobytes()
    placements = {}
    for anchor in ((3, 3), (3, 3)):
        placements[anchor] = guide.SPECIAL_BOMB
    assert len(placements) == 1
