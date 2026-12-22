"""允许通过 python -m excel_column_extractor 运行。"""

from .cli import main

if __name__ == "__main__":
    raise SystemExit(main())
