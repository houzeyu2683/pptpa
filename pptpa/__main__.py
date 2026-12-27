import argparse
from pathlib import Path

from dotenv import load_dotenv


def main():
    ap = argparse.ArgumentParser(prog="pptpa", description="用對話修改 PPT 文字，保留原本的樣式")
    ap.add_argument("file", nargs="?", type=Path, help=".pptx 檔案；省略時使用 PowerPoint 目前開著的簡報")
    args = ap.parse_args()
    load_dotenv(Path(__file__).resolve().parent.parent / ".env")
    from .tui import PptApp
    PptApp(args.file).run()


if __name__ == "__main__":
    main()
