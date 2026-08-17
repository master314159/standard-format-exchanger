import argparse
import sys

from .models import DocumentType
from .processor import process_batch
from .profile import load_builtin_profile, load_profile


def run_cli(argv=None):
    parser = argparse.ArgumentParser(description="离线公文格式整理器")
    parser.add_argument("files", nargs="+", help="要处理的 DOCX、DOC 或 WPS 文件")
    parser.add_argument("--profile", help="自定义格式方案 JSON")
    parser.add_argument("--document-type", choices=[item.value for item in DocumentType], help="覆盖自动识别文种")
    parser.add_argument("--clean-metadata", action="store_true", help="清理个人元数据")
    args = parser.parse_args(argv)
    profile = load_profile(args.profile) if args.profile else load_builtin_profile()
    items = [{"path": path, "document_type": args.document_type} for path in args.files]
    results = process_batch(items, profile, clean_metadata=args.clean_metadata)
    for result in results:
        if result.success:
            print("成功：%s" % result.output_path)
        else:
            print("失败：%s：%s" % (result.source_path, result.error_message), file=sys.stderr)
    return 0 if all(result.success for result in results) else 2
