"""PyInstaller 실행 파일의 시작점. 인자 없이 실행하면 웹 화면이 열린다."""
import sys

from xlsxmasker.cli import main



def _utf8_output():
    # Windows에서 출력을 파일·파이프로 돌리면 기본 인코딩(cp949 등)이 한글·기호를
    # 못 쓰는 경우가 있어 UTF-8로 고정한다.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


if __name__ == "__main__":
    _utf8_output()
    sys.exit(main())
