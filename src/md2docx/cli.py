"""命令行入口。"""

import argparse
import sys

from .converter import md_to_docx


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        description='将 Markdown 文件转换为格式化的 Word 公文文档（GB/T 9704-2012 风格）。',
    )
    parser.add_argument(
        'input',
        help='输入的 Markdown 文件路径',
    )
    parser.add_argument(
        '-t', '--template',
        default='公文',
        help='样式模板（默认：公文）',
    )
    parser.add_argument(
        '-o', '--output',
        help='输出的 .docx 文件路径（默认为输入文件名 + .docx）',
    )
    parser.add_argument(
        '--version',
        action='version',
        version='md2docx 0.1.0',
    )

    args = parser.parse_args(argv)

    input_path = args.input
    if args.output:
        output_path = args.output
    else:
        output_path = input_path.rsplit('.', 1)[0] + '.docx'

    try:
        with open(input_path, 'r', encoding='utf-8') as f:
            markdown_text = f.read()
    except FileNotFoundError:
        print(f'错误：找不到文件 "{input_path}"', file=sys.stderr)
        sys.exit(1)
    except UnicodeDecodeError:
        print(f'错误：文件编码不是 UTF-8，请确认文件编码', file=sys.stderr)
        sys.exit(1)

    try:
        md_to_docx(markdown_text, output_path, template=args.template)
    except Exception as e:
        print(f'错误：转换失败 — {e}', file=sys.stderr)
        sys.exit(1)

    print(f'✓ 已生成：{output_path}')
