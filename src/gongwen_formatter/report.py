import html
from pathlib import Path

from .models import Severity


REPORT_CSS = """
body{font-family:'Microsoft YaHei','SimSun',sans-serif;background:#f4f6f8;color:#17202a;margin:0}
.wrap{max-width:980px;margin:32px auto;padding:0 20px}.card{background:#fff;border:1px solid #dfe4e8;border-radius:10px;padding:22px;margin-bottom:18px}
h1{font-size:24px;margin:0 0 8px}h2{font-size:18px;margin:0 0 14px}.muted{color:#65737e}.ok{color:#1b7f45}.bad{color:#b42318}
.summary{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px}.metric{background:#f7f9fb;border-radius:8px;padding:13px}.metric b{display:block;font-size:20px}
table{width:100%;border-collapse:collapse;font-size:14px}th,td{border-bottom:1px solid #e8ecef;text-align:left;padding:10px 8px;vertical-align:top}th{background:#f7f9fb}
.sev-info{color:#3266a8}.sev-warning{color:#a15c00}.sev-error{color:#b42318}.yes{color:#1b7f45}.no{color:#65737e}code{word-break:break-all}
"""


def _e(value):
    return html.escape(str(value or ""))


def _finding_rows(findings):
    rows = []
    labels = {Severity.INFO: "信息", Severity.WARNING: "提示", Severity.ERROR: "错误"}
    for item in findings:
        location = "第 %d 段" % (item.paragraph_index + 1) if item.paragraph_index is not None else "文档"
        rows.append(
            "<tr><td class='sev-%s'>%s</td><td>%s</td><td>%s</td><td>%s</td><td class='%s'>%s</td></tr>"
            % (
                item.severity.value,
                _e(labels[item.severity]),
                _e(location),
                _e(item.message),
                _e(item.excerpt),
                "yes" if item.applied else "no",
                "已修改" if item.applied else "未修改",
            )
        )
    if not rows:
        return "<tr><td colspan='5' class='muted'>没有记录</td></tr>"
    return "".join(rows)


def write_document_report(path, result, profile_name, protected_features=None):
    path = Path(path)
    protected = "、".join(protected_features or []) or "无"
    status = "处理完成" if result.success else "处理失败"
    status_class = "ok" if result.success else "bad"
    output = str(result.output_path) if result.output_path else "未生成"
    error = ""
    if not result.success:
        error = "<div class='card'><h2>失败原因</h2><p class='bad'>%s：%s</p></div>" % (_e(result.error_code), _e(result.error_message))
    document = """<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'><title>公文格式检查报告</title><style>%s</style></head>
<body><div class='wrap'><div class='card'><h1>公文格式检查报告</h1><p class='%s'>%s</p><p class='muted'>本报告完全在本地生成，不包含整篇正文。</p></div>
<div class='card'><div class='summary'>
<div class='metric'><span>识别文种</span><b>%s</b><small>置信度 %.0f%%</small></div>
<div class='metric'><span>已执行修改</span><b>%d</b></div><div class='metric'><span>提示数量</span><b>%d</b></div>
<div class='metric'><span>格式方案</span><b style='font-size:15px'>%s</b></div></div></div>
<div class='card'><h2>文件信息</h2><p><b>原文件：</b><code>%s</code></p><p><b>源文件 SHA-256：</b><code>%s</code></p><p><b>输出文件：</b><code>%s</code></p><p><b>受保护内容：</b>%s</p></div>
%s<div class='card'><h2>处理记录</h2><table><thead><tr><th>级别</th><th>位置</th><th>说明</th><th>短文本定位</th><th>状态</th></tr></thead><tbody>%s</tbody></table></div>
</div></body></html>""" % (
        REPORT_CSS,
        status_class,
        status,
        _e(result.document_type.value),
        result.document_type_confidence * 100,
        result.changed_count,
        result.warning_count,
        _e(profile_name),
        _e(result.source_path),
        _e(result.source_sha256),
        _e(output),
        _e(protected),
        error,
        _finding_rows(result.findings),
    )
    path.write_text(document, encoding="utf-8")
    return path


def write_batch_report(path, results):
    path = Path(path)
    rows = []
    for result in results:
        rows.append(
            "<tr><td>%s</td><td class='%s'>%s</td><td>%s</td><td>%d</td><td>%d</td><td>%s</td></tr>"
            % (
                _e(result.source_path.name),
                "ok" if result.success else "bad",
                "成功" if result.success else "失败",
                _e(result.document_type.value),
                result.changed_count,
                result.warning_count,
                _e(result.output_path or result.error_message),
            )
        )
    success_count = sum(1 for result in results if result.success)
    document = """<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'><title>批量处理汇总</title><style>%s</style></head>
<body><div class='wrap'><div class='card'><h1>批量处理汇总</h1><p>成功 <b class='ok'>%d</b> 份，失败 <b class='bad'>%d</b> 份，共 %d 份。</p></div>
<div class='card'><table><thead><tr><th>文件</th><th>结果</th><th>文种</th><th>修改</th><th>提示</th><th>输出或原因</th></tr></thead><tbody>%s</tbody></table></div></div></body></html>""" % (
        REPORT_CSS,
        success_count,
        len(results) - success_count,
        len(results),
        "".join(rows),
    )
    path.write_text(document, encoding="utf-8")
    return path

