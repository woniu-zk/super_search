"""
批量搜索替换工具
递归遍历指定目录，查找并替换文件中的目标字符串。
支持文件后缀过滤、二进制文件检测和异常处理。
"""

import os
import sys
import argparse


def is_binary(file_path: str, chunk_size: int = 8192) -> bool:
    """检测文件是否为二进制文件（通过检查是否含有 null 字节）。"""
    try:
        with open(file_path, "rb") as f:
            chunk = f.read(chunk_size)
            return b"\x00" in chunk
    except (OSError, IOError):
        return True


def search_replace_in_file(
    file_path: str, target: str, replacement: str, encoding: str = "utf-8"
) -> bool:
    """
    在单个文件中搜索并替换字符串。
    返回 True 表示文件被修改，False 表示未修改。
    """
    if is_binary(file_path):
        return False

    try:
        with open(file_path, "r", encoding=encoding, errors="replace") as f:
            content = f.read()
    except PermissionError:
        print(f"  [跳过] 权限不足，无法读取: {file_path}")
        return False
    except OSError as e:
        print(f"  [跳过] 读取失败: {file_path} ({e})")
        return False

    if target not in content:
        return False

    new_content = content.replace(target, replacement)

    try:
        with open(file_path, "w", encoding=encoding, newline="") as f:
            f.write(new_content)
    except PermissionError:
        print(f"  [跳过] 权限不足，无法写入: {file_path}")
        return False
    except OSError as e:
        print(f"  [跳过] 写入失败: {file_path} ({e})")
        return False

    return True


def batch_replace(
    directory: str,
    target: str,
    replacement: str,
    extensions: list[str] | None = None,
    encoding: str = "utf-8",
) -> list[str]:
    """
    递归遍历目录，对匹配后缀的文件执行搜索替换。

    Args:
        directory: 要遍历的根目录
        target: 要查找的字符串
        replacement: 替换后的字符串
        extensions: 文件后缀过滤列表，如 ['.txt', '.md']，None 表示不过滤
        encoding: 文件编码，默认 utf-8

    Returns:
        被修改的文件路径列表
    """
    if not os.path.isdir(directory):
        print(f"错误: 目录不存在 - {directory}")
        return []

    modified_files = []

    for root, _dirs, files in os.walk(directory):
        for filename in files:
            # 后缀过滤
            if extensions:
                _, ext = os.path.splitext(filename)
                if ext.lower() not in extensions:
                    continue

            file_path = os.path.join(root, filename)

            try:
                if search_replace_in_file(file_path, target, replacement, encoding):
                    modified_files.append(file_path)
                    print(f"  [已修改] {file_path}")
            except Exception as e:
                print(f"  [错误] 处理文件时出错: {file_path} ({e})")

    return modified_files


def main():
    parser = argparse.ArgumentParser(
        description="递归遍历目录，批量搜索替换文件中的字符串"
    )
    parser.add_argument("directory", help="要遍历的目标目录")
    parser.add_argument("target", help="要查找的字符串")
    parser.add_argument("replacement", help="替换后的字符串")
    parser.add_argument(
        "-e",
        "--extensions",
        nargs="+",
        default=None,
        help="文件后缀过滤，如: .txt .md .py",
    )
    parser.add_argument(
        "--encoding", default="utf-8", help="文件编码 (默认: utf-8)"
    )

    args = parser.parse_args()

    # 规范化后缀格式，确保以 . 开头
    extensions = None
    if args.extensions:
        extensions = [
            ext if ext.startswith(".") else f".{ext}" for ext in args.extensions
        ]

    print(f"目标目录: {args.directory}")
    print(f"查找: '{args.target}'")
    print(f"替换为: '{args.replacement}'")
    print(f"后缀过滤: {extensions if extensions else '全部文件'}")
    print(f"编码: {args.encoding}")
    print("-" * 50)

    modified = batch_replace(
        args.directory, args.target, args.replacement, extensions, args.encoding
    )

    print("-" * 50)
    print(f"完成! 共修改 {len(modified)} 个文件。")

    return 0 if modified or True else 1


if __name__ == "__main__":
    sys.exit(main())
