from __future__ import annotations


class ExcelWikiError(Exception):
    """Base class for stable, user-facing errors."""

    code = "EXCEL_WIKI_ERROR"

    def __init__(self, message: str, *, details: dict | None = None) -> None:
        super().__init__(message)
        self.message = message
        self.details = details or {}

    def as_dict(self) -> dict:
        return {"code": self.code, "message": self.message, "details": self.details}


class InvalidPackageError(ExcelWikiError):
    code = "INVALID_ZIP_PACKAGE"


class EncryptedPackageError(ExcelWikiError):
    code = "ENCRYPTED_PACKAGE"


class UnsupportedFormatError(ExcelWikiError):
    code = "UNSUPPORTED_FORMAT"


class ResourceLimitError(ExcelWikiError):
    code = "RESOURCE_LIMIT_EXCEEDED"


class XMLSecurityError(ExcelWikiError):
    code = "XML_SECURITY_LIMIT"


class XMLParseError(ExcelWikiError):
    code = "XML_PARSE_ERROR"


class MissingPartError(ExcelWikiError):
    code = "MISSING_REQUIRED_PART"


class OutputExistsError(ExcelWikiError):
    code = "OUTPUT_ALREADY_EXISTS"


class InvalidConfigurationError(ExcelWikiError):
    code = "INVALID_STEERING_CONFIGURATION"
