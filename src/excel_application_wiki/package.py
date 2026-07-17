from __future__ import annotations

import hashlib
import posixpath
import zipfile
from pathlib import Path, PurePosixPath
from typing import BinaryIO

from .exceptions import (
    EncryptedPackageError,
    InvalidPackageError,
    MissingPartError,
    ResourceLimitError,
    UnsupportedFormatError,
)
from .models import Diagnostic, PackageLimits, Relationship
from .namespaces import relationship_kind
from .xmlutil import local_name, parse_xml_bytes

CONTENT_TYPES_PART = "/[Content_Types].xml"
ROOT_RELS_PART = "/_rels/.rels"


class OOXMLPackage:
    """Safe, read-only access to an OPC/OOXML ZIP package."""

    def __init__(
        self,
        path: str | Path,
        *,
        limits: PackageLimits | None = None,
        diagnostics: list[Diagnostic] | None = None,
    ) -> None:
        self.path = Path(path)
        self.limits = limits or PackageLimits()
        self.diagnostics = diagnostics if diagnostics is not None else []
        self._zip: zipfile.ZipFile | None = None
        self._infos: dict[str, zipfile.ZipInfo] = {}
        self._content_defaults: dict[str, str] = {}
        self._content_overrides: dict[str, str] = {}
        self._relationship_cache: dict[str, list[Relationship]] = {}

    def __enter__(self) -> OOXMLPackage:
        self.open()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()

    def open(self) -> None:
        if self._zip is not None:
            return
        if not self.path.exists() or not self.path.is_file():
            raise InvalidPackageError(f"Workbook does not exist: {self.path}")
        suffix = self.path.suffix.lower()
        if suffix == ".xls":
            raise UnsupportedFormatError("Binary .xls files are not OOXML packages.")
        if suffix == ".xlsb":
            raise UnsupportedFormatError("Binary .xlsb cell records are not supported by this XML parser.")
        try:
            zf = zipfile.ZipFile(self.path, "r")
        except zipfile.BadZipFile as exc:
            # Password-encrypted OOXML is often an OLE compound file, not a ZIP.
            with self.path.open("rb") as stream:
                header = stream.read(8)
            if header == bytes.fromhex("D0CF11E0A1B11AE1"):
                raise EncryptedPackageError(
                    "The file is an OLE compound package, commonly indicating an encrypted OOXML workbook."
                ) from exc
            raise InvalidPackageError(f"Not a valid OOXML ZIP package: {exc}") from exc
        self._zip = zf
        try:
            self._validate_zip()
            self._parse_content_types()
        except Exception:
            self.close()
            raise

    def close(self) -> None:
        if self._zip is not None:
            self._zip.close()
            self._zip = None

    @property
    def zip(self) -> zipfile.ZipFile:
        if self._zip is None:
            self.open()
        assert self._zip is not None
        return self._zip

    @staticmethod
    def to_part_uri(name: str) -> str:
        return "/" + name.lstrip("/")

    @staticmethod
    def to_zip_name(part_uri: str) -> str:
        return part_uri.lstrip("/")

    def _validate_zip(self) -> None:
        infos = self.zip.infolist()
        if len(infos) > self.limits.max_zip_entries:
            raise ResourceLimitError(
                f"ZIP entry count {len(infos)} exceeds limit {self.limits.max_zip_entries}."
            )
        total = 0
        seen: set[str] = set()
        for info in infos:
            if info.is_dir():
                continue
            name = info.filename
            normalized = self._validate_zip_name(name)
            if normalized in seen:
                raise InvalidPackageError(
                    f"Duplicate ZIP part name is not allowed: {normalized}",
                    details={"part": normalized},
                )
            seen.add(normalized)
            if info.flag_bits & 0x1:
                raise EncryptedPackageError(
                    f"Encrypted ZIP entry is not supported: {normalized}",
                    details={"part": normalized},
                )
            if info.file_size > self.limits.max_single_part_bytes:
                raise ResourceLimitError(
                    f"Part {normalized} exceeds single-part size limit.",
                    details={"part": normalized, "size": info.file_size},
                )
            total += info.file_size
            if total > self.limits.max_total_uncompressed_bytes:
                raise ResourceLimitError(
                    "Total uncompressed package size exceeds the configured limit.",
                    details={"total": total},
                )
            if (
                info.file_size >= self.limits.compression_ratio_min_bytes
                and info.compress_size > 0
                and info.file_size / info.compress_size > self.limits.max_compression_ratio
            ):
                raise ResourceLimitError(
                    f"Suspicious compression ratio for part {normalized}.",
                    details={
                        "part": normalized,
                        "compressed": info.compress_size,
                        "uncompressed": info.file_size,
                    },
                )
            self._infos[self.to_part_uri(normalized)] = info
        if CONTENT_TYPES_PART not in self._infos:
            raise MissingPartError("[Content_Types].xml is missing from the package.")

    @staticmethod
    def _validate_zip_name(name: str) -> str:
        if "\\" in name:
            raise InvalidPackageError(f"Backslashes are not allowed in OPC part names: {name}")
        pure = PurePosixPath(name)
        if pure.is_absolute() or any(part in {"..", ""} for part in pure.parts):
            raise InvalidPackageError(f"Unsafe OPC part name: {name}")
        normalized = posixpath.normpath(name)
        if normalized.startswith("../") or normalized == "..":
            raise InvalidPackageError(f"Unsafe OPC part name: {name}")
        return normalized

    def has_part(self, part_uri: str) -> bool:
        return self.to_part_uri(part_uri) in self._infos

    def part_info(self, part_uri: str) -> zipfile.ZipInfo:
        uri = self.to_part_uri(part_uri)
        try:
            return self._infos[uri]
        except KeyError as exc:
            raise MissingPartError(f"Part not found: {uri}", details={"part": uri}) from exc

    def open_part(self, part_uri: str) -> BinaryIO:
        info = self.part_info(part_uri)
        if info.file_size > self.limits.max_xml_part_bytes and info.filename.lower().endswith(".xml"):
            raise ResourceLimitError(
                f"XML part exceeds configured parse limit: {part_uri}",
                details={"part": part_uri, "size": info.file_size},
            )
        return self.zip.open(info, "r")

    def read_part(self, part_uri: str, *, max_bytes: int | None = None) -> bytes:
        info = self.part_info(part_uri)
        limit = max_bytes if max_bytes is not None else self.limits.max_single_part_bytes
        if info.file_size > limit:
            raise ResourceLimitError(
                f"Part exceeds read limit: {part_uri}",
                details={"part": part_uri, "size": info.file_size, "limit": limit},
            )
        with self.zip.open(info, "r") as stream:
            data = stream.read(limit + 1)
        if len(data) > limit:
            raise ResourceLimitError(
                f"Part exceeded read limit while streaming: {part_uri}",
                details={"part": part_uri, "limit": limit},
            )
        return data

    def parse_xml(self, part_uri: str):
        return parse_xml_bytes(
            self.read_part(part_uri, max_bytes=self.limits.max_xml_part_bytes),
            part=self.to_part_uri(part_uri),
        )

    def _parse_content_types(self) -> None:
        root = self.parse_xml(CONTENT_TYPES_PART)
        for child in root:
            name = local_name(child.tag)
            if name == "Default":
                extension = child.attrib.get("Extension", "").lower()
                content_type = child.attrib.get("ContentType")
                if extension and content_type:
                    self._content_defaults[extension] = content_type
            elif name == "Override":
                part_name = child.attrib.get("PartName")
                content_type = child.attrib.get("ContentType")
                if part_name and content_type:
                    self._content_overrides[self.to_part_uri(part_name)] = content_type

    def content_type(self, part_uri: str) -> str | None:
        uri = self.to_part_uri(part_uri)
        if uri in self._content_overrides:
            return self._content_overrides[uri]
        suffix = PurePosixPath(uri).suffix.lower().lstrip(".")
        return self._content_defaults.get(suffix)

    def list_parts(self, *, include_hashes: bool = False) -> list[dict]:
        parts: list[dict] = []
        for uri in sorted(self._infos):
            info = self._infos[uri]
            record = {
                "uri": uri,
                "content_type": self.content_type(uri),
                "compressed_size": info.compress_size,
                "uncompressed_size": info.file_size,
                "crc32": f"{info.CRC:08x}",
            }
            if include_hashes:
                record["sha256"] = hashlib.sha256(self.read_part(uri)).hexdigest()
            parts.append(record)
        return parts

    @staticmethod
    def relationships_part_for(source_part: str) -> str:
        source = source_part or "/"
        if source == "/":
            return ROOT_RELS_PART
        source = "/" + source.lstrip("/")
        directory = posixpath.dirname(source)
        filename = posixpath.basename(source)
        return posixpath.join(directory, "_rels", filename + ".rels")

    @staticmethod
    def source_part_for_relationships_part(rels_part: str) -> str | None:
        rels = "/" + rels_part.lstrip("/")
        if rels == ROOT_RELS_PART:
            return "/"
        directory = posixpath.dirname(rels)
        filename = posixpath.basename(rels)
        if not directory.endswith("/_rels") or not filename.endswith(".rels"):
            return None
        source_dir = directory[: -len("/_rels")]
        source_name = filename[: -len(".rels")]
        return posixpath.join(source_dir, source_name)

    @staticmethod
    def resolve_target(source_part: str, target: str) -> str:
        if target.startswith("/"):
            candidate = posixpath.normpath(target)
        else:
            base = "/" if source_part == "/" else posixpath.dirname(source_part)
            candidate = posixpath.normpath(posixpath.join(base, target))
        if not candidate.startswith("/"):
            candidate = "/" + candidate
        if candidate == "/.." or candidate.startswith("/../"):
            raise InvalidPackageError(
                f"Relationship target escapes package root: {target}",
                details={"source": source_part, "target": target},
            )
        return candidate

    def relationships(self, source_part: str = "/") -> list[Relationship]:
        source = source_part if source_part == "/" else self.to_part_uri(source_part)
        if source in self._relationship_cache:
            return self._relationship_cache[source]
        rels_part = self.relationships_part_for(source)
        if not self.has_part(rels_part):
            self._relationship_cache[source] = []
            return []
        root = self.parse_xml(rels_part)
        relationships: list[Relationship] = []
        seen_ids: set[str] = set()
        for child in root:
            if local_name(child.tag) != "Relationship":
                continue
            rel_id = child.attrib.get("Id", "")
            rel_type = child.attrib.get("Type", "")
            target = child.attrib.get("Target", "")
            target_mode = child.attrib.get("TargetMode", "Internal")
            if rel_id in seen_ids:
                self.diagnostics.append(
                    Diagnostic(
                        "error",
                        "DUPLICATE_RELATIONSHIP_ID",
                        f"Duplicate relationship id {rel_id!r}.",
                        part=rels_part,
                        location={"source": source},
                    )
                )
            seen_ids.add(rel_id)
            resolved = None
            if target_mode.lower() != "external":
                resolved = self.resolve_target(source, target)
                if not self.has_part(resolved):
                    self.diagnostics.append(
                        Diagnostic(
                            "warning",
                            "BROKEN_RELATIONSHIP",
                            f"Relationship {rel_id} points to a missing part.",
                            part=rels_part,
                            location={"source": source, "target": resolved},
                        )
                    )
            relationships.append(
                Relationship(
                    source=source,
                    id=rel_id,
                    type=rel_type,
                    target=target,
                    target_mode=target_mode,
                    resolved_target=resolved,
                )
            )
        self._relationship_cache[source] = relationships
        return relationships

    def all_relationships(self) -> list[Relationship]:
        result: list[Relationship] = []
        for uri in sorted(self._infos):
            if not uri.endswith(".rels"):
                continue
            source = self.source_part_for_relationships_part(uri)
            if source is not None:
                result.extend(self.relationships(source))
        return result

    def relationship_by_id(self, source_part: str, rel_id: str) -> Relationship | None:
        for relationship in self.relationships(source_part):
            if relationship.id == rel_id:
                return relationship
        return None

    def find_relationship(self, source_part: str, kind: str) -> Relationship | None:
        for relationship in self.relationships(source_part):
            if relationship_kind(relationship.type) == kind:
                return relationship
        return None

    def find_relationships(self, source_part: str, kind: str) -> list[Relationship]:
        return [
            relationship
            for relationship in self.relationships(source_part)
            if relationship_kind(relationship.type) == kind
        ]

    def office_document_part(self) -> str:
        relationship = self.find_relationship("/", "office_document")
        if relationship is None or relationship.resolved_target is None:
            raise MissingPartError("The package has no officeDocument relationship.")
        return relationship.resolved_target

    def source_metadata(self) -> dict:
        stat = self.path.stat()
        sha256 = hashlib.sha256()
        with self.path.open("rb") as stream:
            while chunk := stream.read(1024 * 1024):
                sha256.update(chunk)
        suffix = self.path.suffix.lower()
        workbook_type = {
            ".xlsx": "xlsx",
            ".xlsm": "xlsm",
            ".xltx": "xltx",
            ".xltm": "xltm",
        }.get(suffix, "ooxml")
        return {
            "filename": self.path.name,
            "size": stat.st_size,
            "sha256": sha256.hexdigest(),
            "workbook_type": workbook_type,
        }
