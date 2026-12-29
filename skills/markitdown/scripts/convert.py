# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "markitdown[all]",
# ]
# ///
"""
markitdown 文件转录 CLI 脚本
适用环境: uv run (Python >=3.11 / markitdown[all])
支持将 Word, Excel, PowerPoint, PDF, HTML, CSV, EPUB, 音频等文件快速转换为 Markdown。
支持单文件转换及目录批量转换模式。
"""

import argparse
import os
import sys
from pathlib import Path
from typing import List, Optional

# Ensure standard UTF-8 console output on Windows
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
if sys.stderr and hasattr(sys.stderr, "reconfigure"):
    try:
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

SUPPORTED_EXTENSIONS = {
    ".docx", ".doc", ".pptx", ".ppt", ".xlsx", ".xls",
    ".pdf", ".html", ".htm", ".xhtml", ".csv", ".tsv",
    ".epub", ".zip", ".json", ".xml", ".ipynb", ".msg",
    ".mp3", ".wav", ".m4a", ".aac"
}


def path_key(path: Path) -> str:
    """按实际目标路径比较，兼容 Windows 大小写与符号链接。"""
    return os.path.normcase(str(path.resolve()))


def file_identity(path: Path) -> Optional[tuple[int, int]]:
    """检测硬链接别名；不依赖同一文件只有一个名称。"""
    if not path.is_file():
        return None
    info = path.stat()
    return (info.st_dev, info.st_ino) if info.st_ino else None


def validate_outputs(plan: List[tuple[Path, Path]], force: bool = False) -> None:
    """整批写入前检查；--force 只允许覆盖旧输出，不放行多对一或源文件覆盖。"""
    seen = {}
    source_keys = {path_key(src) for src, _ in plan}
    source_ids = {identity for src, _ in plan if (identity := file_identity(src)) is not None}
    output_ids = set()
    for src, target in plan:
        key = path_key(target)
        if key in seen:
            raise ValueError(f"输出重名：{seen[key]} 与 {src} 都将写入 {target}；请分开转换并指定不同输出名")
        identity = file_identity(target)
        if identity is not None and identity in output_ids:
            raise ValueError(f"输出目标指向同一文件：{target}")
        seen[key] = src
        if identity is not None:
            output_ids.add(identity)
        if key in source_keys or (identity is not None and identity in source_ids):
            raise ValueError(f"输出路径指向输入源文件，禁止覆盖：{target}")
        if target.is_dir():
            raise ValueError(f"输出路径是目录，请指定 Markdown 文件：{target}")
        if target.exists() and not force:
            raise ValueError(f"输出文件已存在：{target}；确认可覆盖后再使用 --force")


def convert_single_file(
    src_file: Path,
    dst_file: Optional[Path] = None,
    md_instance=None,
    keep_data_uris: bool = False,
    force: bool = False,
    enable_plugins: bool = False,
) -> bool:
    """转换单个文件为 Markdown。"""
    if not src_file.is_file():
        print(f"[ERROR] 目标文件不存在: {src_file.resolve()}", file=sys.stderr)
        return False

    print(f"[INFO] 正在转录文件: {src_file.name} (大小: {src_file.stat().st_size} 字节)")

    try:
        target_path = dst_file if dst_file is not None else src_file.with_suffix(".md")
        validate_outputs([(src_file, target_path)], force=force)
        if md_instance is None:
            from markitdown import MarkItDown
            md_instance = MarkItDown(enable_plugins=enable_plugins)

        kwargs = {}
        if keep_data_uris:
            kwargs["keep_data_uris"] = True

        result = md_instance.convert(str(src_file.resolve()), **kwargs)
        content = result.text_content

        target_path.parent.mkdir(parents=True, exist_ok=True)
        # 独占创建还可防止预检后其他进程新建的文件被误覆盖。
        with target_path.open("w" if force else "x", encoding="utf-8", newline="\n") as handle:
            handle.write(content)
        print(f"[INFO] 转换完成，已写入: {target_path.resolve()}")
        return True

    except Exception as e:
        print(f"[ERROR] 转录失败 ({src_file.name}): {e}", file=sys.stderr)
        return False


def convert_directory(
    src_dir: Path,
    dst_dir: Optional[Path] = None,
    recursive: bool = False,
    enable_plugins: bool = False,
    keep_data_uris: bool = False,
    force: bool = False,
) -> int:
    """批量转换目录下的支持文件。"""
    pattern = "**/*" if recursive else "*"
    files_to_convert: List[Path] = sorted(
        f for f in src_dir.glob(pattern)
        if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS
    )

    if not files_to_convert:
        print(f"[WARN] 目录未找到支持的文档格式文件: {src_dir.resolve()}")
        return 0

    print(f"[INFO] 找到 {len(files_to_convert)} 个待转录文件，先检查输出冲突...")
    success_count = 0
    fail_count = 0

    target_root = dst_dir if dst_dir is not None else src_dir
    plan = []
    for src_file in files_to_convert:
        if dst_dir is not None:
            if recursive:
                rel_path = src_file.relative_to(src_dir)
                out_file = target_root / rel_path.with_suffix(".md")
            else:
                out_file = target_root / f"{src_file.stem}.md"
        else:
            out_file = src_file.with_suffix(".md")
        plan.append((src_file, out_file))

    try:
        validate_outputs(plan, force=force)
        from markitdown import MarkItDown
        md = MarkItDown(enable_plugins=enable_plugins)
    except Exception as exc:
        print(f"[ERROR] 批量转录未开始：{exc}", file=sys.stderr)
        return 1

    for src_file, out_file in plan:
        if convert_single_file(src_file, out_file, md_instance=md, keep_data_uris=keep_data_uris, force=force):
            success_count += 1
        else:
            fail_count += 1

    print(f"[INFO] 批量转录完成: 成功 {success_count} 个，失败 {fail_count} 个")
    return 0 if fail_count == 0 else 1


def main():
    parser = argparse.ArgumentParser(
        description="基于 Microsoft MarkItDown 的多格式文件/目录转录为 Markdown 工具"
    )
    parser.add_argument(
        "--input", "-i",
        required=True,
        help="输入源文件或目录路径 (支持 Word/Excel/PPT/PDF/HTML/CSV/EPUB 等)"
    )
    parser.add_argument(
        "--output", "-o",
        required=False,
        default=None,
        help="输出 Markdown 文件或输出目录路径 (默认与输入同名/同目录)"
    )
    parser.add_argument(
        "--recursive", "-r",
        action="store_true",
        help="当输入为目录时，是否递归处理子目录"
    )
    parser.add_argument(
        "--plugins", "-p",
        action="store_true",
        help="启用第三方插件（如 OCR 插件等）"
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="确认后覆盖已存在的输出；不允许多源重名或覆盖输入源文件"
    )
    parser.add_argument(
        "--keep-data-uris",
        action="store_true",
        help="保留内嵌 base64 图片/数据 URI (默认截断以节省空间)"
    )

    args = parser.parse_args()
    src = Path(args.input)

    if not src.exists():
        print(f"[ERROR] 输入路径不存在: {src.resolve()}", file=sys.stderr)
        sys.exit(1)

    if src.is_dir():
        dst = Path(args.output) if args.output else None
        code = convert_directory(
            src_dir=src,
            dst_dir=dst,
            recursive=args.recursive,
            enable_plugins=args.plugins,
            keep_data_uris=args.keep_data_uris,
            force=args.force,
        )
        sys.exit(code)
    else:
        dst = Path(args.output) if args.output else None
        ok = convert_single_file(
            src_file=src,
            dst_file=dst,
            keep_data_uris=args.keep_data_uris,
            force=args.force,
            enable_plugins=args.plugins,
        )
        sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
