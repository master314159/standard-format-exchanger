import os
import tempfile
import time
import uuid
from pathlib import Path

from .analyzer import analyze_document, apply_document_type_override
from .font_embedder import embed_fonts, prepare_font_plan
from .formatter import format_document
from .legacy_converter import LegacyConversionError, convert_legacy_to_docx, is_legacy_document
from .metadata import scrub_metadata
from .models import DocumentType, Finding, ProcessingResult, Severity
from .report import write_batch_report, write_document_report
from .security import DocumentSecurityError, inspect_docx, sha256_file, validate_generated_docx


def batch_timestamp():
    return time.strftime("%Y%m%d-%H%M%S")


def output_directory(source_path, stamp):
    source_path = Path(source_path).resolve()
    target = source_path.parent / "公文格式整理结果" / stamp
    target.mkdir(parents=True, exist_ok=True)
    return target


def unique_output_path(directory, stem, suffix):
    candidate = directory / (stem + suffix)
    index = 2
    while candidate.exists():
        candidate = directory / ("%s_%d%s" % (stem, index, suffix))
        index += 1
    return candidate


def _failure_result(source_path, source_hash, code, message, doc_type=DocumentType.GENERIC, confidence=0.0, findings=None):
    return ProcessingResult(
        False,
        Path(source_path),
        source_hash,
        document_type=doc_type,
        document_type_confidence=confidence,
        findings=list(findings or []) + [Finding(Severity.ERROR, code, message)],
        error_code=code,
        error_message=message,
    )


def analyze_input_document(source_path):
    """Analyze DOCX directly or a read-only WPS/Word conversion of DOC/WPS."""
    source_path = Path(source_path).resolve()
    converted = None
    try:
        working_path = source_path
        if is_legacy_document(source_path):
            conversion = convert_legacy_to_docx(source_path)
            converted = conversion.path
            working_path = converted
        inspection = inspect_docx(working_path)
        analysis = analyze_document(working_path, inspection)
        analysis.source_path = source_path
        if converted is not None:
            analysis.findings.insert(
                0,
                Finding(
                    Severity.INFO,
                    "legacy_preview_converted",
                    "已通过本机 WPS/Word 只读转换后进行结构分析；最终输出将统一为 DOCX",
                    applied=False,
                ),
            )
        return analysis
    finally:
        if converted and converted.exists():
            try:
                converted.unlink()
            except OSError:
                pass


def process_file(source_path, profile, stamp=None, document_type_override=None, clean_metadata=False, cached_analysis=None):
    source_path = Path(source_path).resolve()
    stamp = stamp or batch_timestamp()
    target_dir = output_directory(source_path, stamp)
    report_path = unique_output_path(target_dir, source_path.stem + "_检查报告", ".html")
    source_hash = ""
    temporary = None
    converted = None
    conversion_finding = None
    analysis = cached_analysis
    try:
        source_hash = sha256_file(source_path)
        working_path = source_path
        if is_legacy_document(source_path):
            conversion = convert_legacy_to_docx(source_path)
            converted = conversion.path
            working_path = converted
            conversion_finding = Finding(
                Severity.INFO,
                "legacy_document_converted",
                "已通过本机 %s 安全只读转换 %s；宏自动化已禁用，最终统一输出 DOCX"
                % (conversion.provider, source_path.suffix.lower()),
                old_value=source_path.suffix.lower(),
                new_value=".docx",
                applied=True,
            )
        inspection = inspect_docx(working_path)
        if not converted:
            source_hash = inspection.source_sha256
        if analysis is None:
            analysis = analyze_document(working_path, inspection)
        else:
            # Cached UI analysis is supplemented by current security findings through a fresh pass.
            analysis = analyze_document(working_path, inspection)
        analysis.source_path = source_path
        apply_document_type_override(analysis, document_type_override)
        font_plan = prepare_font_plan(profile)
        output_path = unique_output_path(target_dir, source_path.stem + "_已规范", ".docx")
        fd, temporary = tempfile.mkstemp(prefix=".gongwen-", suffix=".docx", dir=str(target_dir))
        os.close(fd)

        findings = format_document(working_path, temporary, analysis, profile, font_plan, inspection)
        if conversion_finding is not None:
            findings.insert(0, conversion_finding)
        template_source = getattr(profile, "template_source", {}) or {}
        if template_source:
            findings.insert(
                0,
                Finding(
                    Severity.INFO,
                    "standard_template_used",
                    "已采用标准样稿模板：%s（源文件 SHA-256 %s）"
                    % (
                        template_source.get("source_name", "未命名样稿"),
                        str(template_source.get("source_sha256", ""))[:16] or "未记录",
                    ),
                    applied=True,
                ),
            )
            for warning in reversed(template_source.get("warnings", [])):
                findings.insert(
                    1,
                    Finding(Severity.WARNING, "standard_template_warning", str(warning), applied=False),
                )
        findings.extend(embed_fonts(temporary, font_plan))
        if clean_metadata:
            scrub_metadata(temporary)
            findings.append(Finding(Severity.INFO, "metadata_scrubbed", "已清理作者、最后修改者、自定义属性和修订会话标识", applied=True))
        validate_generated_docx(temporary)
        if sha256_file(source_path) != source_hash:
            raise DocumentSecurityError("source_changed", "处理期间原文件发生变化，已停止交付")
        os.replace(temporary, str(output_path))
        temporary = None
        result = ProcessingResult(
            True,
            source_path,
            source_hash,
            output_path=output_path,
            report_path=report_path,
            document_type=analysis.document_type,
            document_type_confidence=analysis.document_type_confidence,
            findings=findings,
        )
        write_document_report(report_path, result, profile.name, analysis.protected_features)
        return result
    except DocumentSecurityError as exc:
        result = _failure_result(source_path, source_hash, exc.code, str(exc), findings=analysis.findings if analysis else None)
    except LegacyConversionError as exc:
        result = _failure_result(source_path, source_hash, "legacy_conversion_failed", str(exc), findings=analysis.findings if analysis else None)
    except Exception as exc:
        result = _failure_result(source_path, source_hash, "processing_failed", str(exc), findings=analysis.findings if analysis else None)
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)
        if converted and converted.exists():
            try:
                converted.unlink()
            except OSError:
                pass

    result.report_path = report_path
    write_document_report(report_path, result, profile.name, analysis.protected_features if analysis else [])
    return result


def process_batch(items, profile, stamp=None, clean_metadata=False):
    stamp = stamp or batch_timestamp()
    results = []
    for item in items:
        if isinstance(item, dict):
            path = item["path"]
            override = item.get("document_type")
            cached = item.get("analysis")
        else:
            path, override, cached = item, None, None
        results.append(process_file(path, profile, stamp, override, clean_metadata, cached))
    if results:
        summary_dir = output_directory(results[0].source_path, stamp)
        write_batch_report(summary_dir / "批量处理汇总.html", results)
    return results
