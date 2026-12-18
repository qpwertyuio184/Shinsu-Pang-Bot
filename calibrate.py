"""Backward-compatible runner for both independent calibration tools."""

from calibrate_board import main as calibrate_board
from calibrate_fever import main as calibrate_fever
from calibrate_moves import main as calibrate_moves


def main():
    if calibrate_board() is None:
        return
    calibrate_fever()
    calibrate_moves()


if __name__ == "__main__":
    main()