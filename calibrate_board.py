"""Set only the game board rectangle in config.json."""

from calibration_common import calibrate_region


def main():
    return calibrate_region("board_rect", "7x7 보드 영역")


if __name__ == "__main__":
    main()