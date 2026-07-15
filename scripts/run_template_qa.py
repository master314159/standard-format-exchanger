import os
import sys
from pathlib import Path


PROJECT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT / "src"))

from gongwen_formatter.processor import process_file  # noqa: E402
from gongwen_formatter.profile import load_founder_profile  # noqa: E402
from gongwen_formatter.profile_store import ProfileStore  # noqa: E402


def main():
    qa = PROJECT / "qa" / "template-import-v1.4.0"
    os.environ["GONGWEN_LICENSED_FONT_PACK"] = str(PROJECT / ".build" / "licensed-fonts")
    store = ProfileStore()
    template = qa / "标准公文格式说明_测试样稿.docx"
    target = qa / "待整理文档_模板测试.docx"
    profile, analysis = store.create_from_template(
        template,
        "qa_standard_sample",
        "标准格式说明—测试模板",
        load_founder_profile(),
    )
    package = qa / "标准格式说明_测试模板.gfp"
    store.export_package(profile, package)
    result = process_file(target, profile, stamp="pipeline-result-exact")
    if not result.success:
        raise RuntimeError(result.error_message)
    print("profile=%s" % profile.profile_id)
    print("roles=%s" % ",".join(sorted(role.value for role in analysis.samples)))
    print("package=%s" % package)
    print("output=%s" % result.output_path)
    print("report=%s" % result.report_path)


if __name__ == "__main__":
    main()
