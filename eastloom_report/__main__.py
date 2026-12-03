"""东织AI / Eastloommind — https://eastloommind.com/ — local CLI."""

import argparse
from pathlib import Path
import sys

from . import __version__
from .core import build_summary
from .reports import ReviewError, check_review, write_reports
from .xlsx import InputError


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="东织AI / Eastloommind 离线Excel经营日报示例")
    parser.add_argument("--version", action="version", version=f"Eastloommind {__version__}")
    commands = parser.add_subparsers(dest="command", required=True)
    generate = commands.add_parser("generate", help="生成待人工复核的经营日报草稿")
    generate.add_argument("--input", required=True, type=Path)
    generate.add_argument("--date", required=True, help="目标业务日期YYYY-MM-DD")
    generate.add_argument("--output-dir", required=True, type=Path)
    review = commands.add_parser("check-review", help="核验人工复核及来源绑定，生成责任留痕记录")
    review.add_argument("--input", required=True, type=Path)
    review.add_argument("--report-dir", required=True, type=Path)
    review.add_argument("--review-file", type=Path, help="默认读取报告目录内review.json")
    arguments = parser.parse_args(argv)
    try:
        if arguments.command == "generate":
            summary = build_summary(arguments.input, arguments.date)
            write_reports(summary, arguments.output_dir)
            if summary["issues"]:
                print(f'草稿已生成；异常{len(summary["issues"])}行。校验通过行小计，非完整经营结果；待人工复核。')
                return 2
            print("草稿已生成；数据校验通过，待人工复核。")
            return 0
        check_review(arguments.input, arguments.report_dir, arguments.review_file)
        print("复核核验通过，已生成review-record.json；仅作人工责任留痕，不是身份验证。")
        return 0
    except InputError as error:
        print(f"输入错误：{error}", file=sys.stderr)
        return 1
    except ReviewError as error:
        print(f"复核未通过：{error}", file=sys.stderr)
        return 1
    except OSError:
        print("文件操作失败：请检查输入、输出目录及权限。", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
