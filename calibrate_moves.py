"""Set the on-screen remaining-moves text rectangle for OCR in config.json."""

from calibration_common import calibrate_region


def main():
    return calibrate_region("moves_ocr_rect", "남은 이동 횟수 OCR 영역")


if __name__ == "__main__":
    main()
