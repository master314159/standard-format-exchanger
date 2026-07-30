import os
import tempfile
from dataclasses import dataclass
from pathlib import Path


MAX_LEGACY_INPUT_BYTES = 100 * 1024 * 1024
LEGACY_EXTENSIONS = (".doc", ".wps")
AUTOMATION_SECURITY_FORCE_DISABLE = 3
DOCX_FILE_FORMAT = 16


class LegacyConversionError(ValueError):
    pass


@dataclass
class LegacyConversionResult:
    path: Path
    provider: str


def is_legacy_document(path):
    return Path(path).suffix.lower() in LEGACY_EXTENSIONS


def validate_legacy_input(path):
    path = Path(path).resolve()
    if path.suffix.lower() not in LEGACY_EXTENSIONS:
        raise LegacyConversionError("只允许转换普通 .doc 或 .wps 文件")
    if not path.is_file():
        raise LegacyConversionError("文件不存在")
    if path.stat().st_size > MAX_LEGACY_INPUT_BYTES:
        raise LegacyConversionError("旧格式文件超过 100 MB 上限")
    if path.stat().st_size < 8:
        raise LegacyConversionError("旧格式文件为空或已损坏")
    return path


def _load_com_runtime():
    if os.name != "nt":
        raise LegacyConversionError(".doc/.wps 转换只支持 Windows")
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise LegacyConversionError("程序未包含 WPS/Word 转换组件，请使用 DOCX 或重新构建便携版") from exc
    return pythoncom, win32com.client


def _quiet_application(app):
    for name, value in (
        ("Visible", False),
        ("DisplayAlerts", 0),
        ("AutomationSecurity", AUTOMATION_SECURITY_FORCE_DISABLE),
    ):
        try:
            setattr(app, name, value)
        except Exception:
            pass
    try:
        app.Options.UpdateLinksAtOpen = False
    except Exception:
        pass
    try:
        app.Options.SaveNormalPrompt = False
    except Exception:
        pass


def _close_document(document):
    if document is None:
        return
    try:
        document.Close(SaveChanges=False)
    except Exception:
        try:
            document.Close(False)
        except Exception:
            pass


def _quit_application(app):
    if app is None:
        return
    try:
        app.Quit()
    except Exception:
        pass


def _open_read_only(app, source):
    try:
        return app.Documents.Open(
            str(source),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Revert=False,
            Visible=False,
            OpenAndRepair=True,
            NoEncodingDialog=True,
        )
    except Exception:
        # Old WPS and Word 2003 expose fewer named arguments.  These four
        # positional arguments still request no conversion prompt, read-only
        # access and no recent-file entry.
        return app.Documents.Open(str(source), False, True, False)


def _save_as_docx(document, destination):
    save_as_2 = getattr(document, "SaveAs2", None)
    if callable(save_as_2):
        try:
            save_as_2(str(destination), FileFormat=DOCX_FILE_FORMAT)
            return
        except Exception:
            pass
    save_as = getattr(document, "SaveAs", None)
    if not callable(save_as):
        raise LegacyConversionError("当前 WPS/Word 不支持保存为 DOCX")
    try:
        save_as(str(destination), FileFormat=DOCX_FILE_FORMAT)
    except TypeError:
        save_as(str(destination), DOCX_FILE_FORMAT)


def _create_application(client, prog_id):
    dispatch_ex = getattr(client, "DispatchEx", None)
    if callable(dispatch_ex):
        return dispatch_ex(prog_id)
    return client.Dispatch(prog_id)


def convert_legacy_to_docx(source, destination=None, app_factory=None):
    source = validate_legacy_input(source)
    owns_destination = destination is None
    if destination is None:
        fd, destination = tempfile.mkstemp(prefix="gongwen-legacy-", suffix=".docx")
        os.close(fd)
    destination = Path(destination).resolve()
    destination.parent.mkdir(parents=True, exist_ok=True)

    pythoncom = None
    client = None
    if app_factory is None:
        pythoncom, client = _load_com_runtime()
        app_factory = lambda prog_id: _create_application(client, prog_id)

    candidates = (
        ("Kwps.Application", "WPS"),
        ("wps.Application", "WPS"),
        ("Word.Application", "Microsoft Word"),
    )
    errors = []
    if pythoncom is not None:
        pythoncom.CoInitialize()
    try:
        for prog_id, provider in candidates:
            app = None
            document = None
            try:
                app = app_factory(prog_id)
                _quiet_application(app)
                document = _open_read_only(app, source)
                _save_as_docx(document, destination)
                if not destination.is_file() or destination.stat().st_size < 4:
                    raise LegacyConversionError("转换程序没有生成有效文件")
                return LegacyConversionResult(destination, provider)
            except Exception as exc:
                errors.append("%s：%s" % (provider, exc))
            finally:
                _close_document(document)
                _quit_application(app)
    finally:
        if pythoncom is not None:
            pythoncom.CoUninitialize()

    if owns_destination and destination.exists():
        try:
            destination.unlink()
        except OSError:
            pass
    raise LegacyConversionError(
        "无法通过 WPS 或 Microsoft Word 转换旧格式；请确认 WPS/Word 已正确注册。%s"
        % ("；".join(errors[:3]) if errors else "")
    )
