from __future__ import annotations

import re
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

_SENSITIVE_KEY = re.compile(
    r"(?:pass(?:word|wd)?|pwd|secret|token|api[_-]?key|access[_-]?key|signature|sig|credential|auth|user\s*id|uid)",
    re.IGNORECASE,
)
_INLINE_SECRET = re.compile(
    r"(?P<key>pass(?:word|wd)?|pwd|secret|token|api[_-]?key|access[_-]?key|signature|credential|auth)"
    r"(?P<sep>\s*[=:]\s*)"
    r"(?P<value>[^;&\s]+)",
    re.IGNORECASE,
)


def redact_external_target(target: str | None) -> tuple[str | None, bool]:
    """Redact common credentials while retaining useful dependency identity."""

    if not target:
        return target, False
    original = target
    try:
        parsed = urlsplit(target)
        netloc = parsed.netloc
        if "@" in netloc:
            userinfo, host = netloc.rsplit("@", 1)
            username = userinfo.split(":", 1)[0]
            netloc = f"{username}:<redacted>@{host}" if username else f"<redacted>@{host}"
        query_items = []
        for key, value in parse_qsl(parsed.query, keep_blank_values=True):
            query_items.append((key, "<redacted>" if _SENSITIVE_KEY.search(key) else value))
        query = urlencode(query_items, doseq=True, safe="<>")
        target = urlunsplit((parsed.scheme, netloc, parsed.path, query, parsed.fragment))
    except ValueError:
        target = original
    target = _INLINE_SECRET.sub(
        lambda match: f"{match.group('key')}{match.group('sep')}<redacted>", target
    )
    return target, target != original


def redact_connection_string(value: str | None) -> tuple[str | None, bool]:
    """Redact secrets from OLE DB/ODBC-style semicolon connection strings.

    The output keeps server, database, provider, and command identity whenever
    possible so dependency analysis remains useful.
    """

    if not value:
        return value, False
    original = value
    pieces: list[str] = []
    for piece in value.split(";"):
        if "=" not in piece:
            pieces.append(_INLINE_SECRET.sub(r"\g<key>\g<sep><redacted>", piece))
            continue
        key, item_value = piece.split("=", 1)
        normalized = key.strip()
        if _SENSITIVE_KEY.search(normalized):
            pieces.append(f"{key}=<redacted>")
        else:
            pieces.append(f"{key}={item_value}")
    redacted = ";".join(pieces)
    redacted = _INLINE_SECRET.sub(
        lambda match: f"{match.group('key')}{match.group('sep')}<redacted>", redacted
    )
    return redacted, redacted != original
