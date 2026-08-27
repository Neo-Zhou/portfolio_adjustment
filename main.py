from __future__ import annotations

import argparse
import json
from pathlib import Path

from portfolio_tracking.pipeline import DEFAULT_OUTPUT, run_pipeline


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="按 tracking_template.xlsx 生成策略跟踪表。")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help=f"输出文件路径（默认：{DEFAULT_OUTPUT}）")
    parser.add_argument(
        "--no-render",
        action="store_true",
        help="跳过 Excel 重算与 PNG 预览校验；仅在本机没有 Excel 时使用。",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    result = run_pipeline(output_path=args.output, render=not args.no_render)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
