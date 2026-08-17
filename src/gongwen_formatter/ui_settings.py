import hashlib
import hmac
import json
import os
import tempfile
from pathlib import Path


DEFAULT_PERSONAL_NOTE = "欢迎大家悄悄的用，请勿转发和传播，感谢反馈bug及优化建议"
ADMIN_PASSWORD_SHA256 = "b7d6086019f8f79dbcb61a9022f79d7b9dd940e3d8150627929a3ecb3a786d69"
SETTINGS_FILENAME = "ui-settings.json"
MAX_NOTE_LENGTH = 200


def verify_admin_password(password):
    digest = hashlib.sha256(str(password or "").encode("utf-8")).hexdigest()
    return hmac.compare_digest(digest, ADMIN_PASSWORD_SHA256)


def load_personal_note(root):
    path = Path(root) / SETTINGS_FILENAME
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        value = str(data.get("personal_note", "")).strip()
        if value and len(value) <= MAX_NOTE_LENGTH:
            return value
    except (OSError, ValueError, TypeError):
        pass
    return DEFAULT_PERSONAL_NOTE


def save_personal_note(root, value):
    root = Path(root)
    root.mkdir(parents=True, exist_ok=True)
    value = str(value or "").strip() or DEFAULT_PERSONAL_NOTE
    if len(value) > MAX_NOTE_LENGTH:
        raise ValueError("留言不能超过 %d 个字符" % MAX_NOTE_LENGTH)
    payload = {"schema_version": 1, "personal_note": value}
    fd, temporary = tempfile.mkstemp(prefix=".ui-settings-", suffix=".json", dir=str(root))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=2)
        os.replace(temporary, str(root / SETTINGS_FILENAME))
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
    return value
