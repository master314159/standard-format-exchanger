"""Run the release-gate batch test: 49 valid DOCX files plus one broken file."""

import json
import shutil
import sys
import tempfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from docx import Document

from gongwen_formatter.processor import process_batch
from gongwen_formatter.profile import load_builtin_profile


def create_sample(path):
    document = Document()
    document.add_paragraph("关于离线批量整理压力测试的通知")
    document.add_paragraph("各部门：")
    document.add_paragraph("现开展批量整理压力测试，请按要求执行。")
    document.add_paragraph("一、测试要求")
    document.add_paragraph("这是用于验证单份失败不影响其余任务的正文。")
    document.add_paragraph("示例单位办公室")
    document.add_paragraph("2026年7月14日")
    document.save(str(path))


def main():
    with tempfile.TemporaryDirectory(prefix="gongwen-batch-50-") as temporary:
        root = Path(temporary)
        seed = root / "seed.docx"
        create_sample(seed)
        inputs = []
        for index in range(1, 50):
            path = root / ("sample-%02d.docx" % index)
            shutil.copy2(str(seed), str(path))
            inputs.append(path)
        broken = root / "broken.docx"
        broken.write_bytes(b"not a valid docx package")
        inputs.insert(23, broken)

        results = process_batch(inputs, load_builtin_profile(), stamp="batch-50-release-gate")
        successful = [item for item in results if item.success]
        failed = [item for item in results if not item.success]
        summary = root / "公文格式整理结果" / "batch-50-release-gate" / "批量处理汇总.html"
        outputs = [item.output_path for item in successful]
        passed = (
            len(results) == 50
            and len(successful) == 49
            and len(failed) == 1
            and failed[0].source_path == broken.resolve()
            and summary.is_file()
            and len(set(outputs)) == 49
            and all(path.is_file() for path in outputs)
        )
        print(
            json.dumps(
                {
                    "passed": passed,
                    "total": len(results),
                    "successful": len(successful),
                    "failed": len(failed),
                    "summary_exists": summary.is_file(),
                    "unique_outputs": len(set(outputs)),
                },
                ensure_ascii=False,
            )
        )
        if not passed:
            raise SystemExit(1)


if __name__ == "__main__":
    main()
