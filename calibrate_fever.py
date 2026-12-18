"""Set the on-screen fever text rectangle for OCR in config.json."""

from calibration_common import calibrate_region


def main():
    return calibrate_region("fever_ocr_rect", "피버 정보 OCR 영역")


if __name__ == "__main__":
    main()