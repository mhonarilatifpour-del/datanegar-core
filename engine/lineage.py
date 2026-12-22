"""Stable, dependency-free provenance primitives for Dadenegar records.

This module deliberately keeps lineage separate from customer columns and pandas
DataFrame.attrs. Integrations can maintain a mapping from row identity to
RecordLineage without polluting user data.
"""
from __future__ import annotations

from dataclasses import dataclass
import hashlib
import json
from pathlib import PurePath
from typing import Iterable
from uuid import uuid4


def _stable_json(value: object) -> str:
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


@dataclass(frozen=True, slots=True)
class SourceReference:
    """One physical record origin inside a particular file and worksheet."""

    source_id: str
    file_name: str
    file_hash: str
    sheet_name: str | None
    source_row_number: int

    def __post_init__(self) -> None:
        if not self.source_id or not self.file_name or not self.file_hash:
            raise ValueError("source_id, file_name and file_hash are required")
        if self.source_row_number < 1:
            raise ValueError("source_row_number must be a positive, 1-based row number")

    @classmethod
    def from_file(
        cls,
        file_name: str,
        file_bytes: bytes,
        source_row_number: int,
        sheet_name: str | None = None,
    ) -> "SourceReference":
        """Build a stable source identity from content hash and sheet name."""
        digest = hashlib.sha256(file_bytes).hexdigest()
        identity = hashlib.sha256(
            _stable_json({"file_hash": digest, "sheet_name": sheet_name}).encode("utf-8")
        ).hexdigest()
        return cls(
            source_id=f"src_{identity[:24]}",
            file_name=PurePath(file_name).name,
            file_hash=digest,
            sheet_name=sheet_name,
            source_row_number=source_row_number,
        )

    @classmethod
    def from_file_hash(
        cls,
        file_name: str,
        file_hash: str,
        source_row_number: int,
        sheet_name: str | None = None,
    ) -> "SourceReference":
        """Build a source reference when the caller has already streamed the file hash."""
        if len(file_hash) != 64 or any(c not in "0123456789abcdef" for c in file_hash.lower()):
            raise ValueError("file_hash must be a 64-character SHA-256 hex digest")
        identity = hashlib.sha256(
            _stable_json({"file_hash": file_hash.lower(), "sheet_name": sheet_name}).encode("utf-8")
        ).hexdigest()
        return cls(
            source_id=f"src_{identity[:24]}",
            file_name=PurePath(file_name).name,
            file_hash=file_hash.lower(),
            sheet_name=sheet_name,
            source_row_number=source_row_number,
        )

    def to_dict(self) -> dict:
        return {
            "source_id": self.source_id,
            "file_name": self.file_name,
            "file_hash": self.file_hash,
            "sheet_name": self.sheet_name,
            "source_row_number": self.source_row_number,
        }

    @classmethod
    def from_dict(cls, value: dict) -> "SourceReference":
        return cls(
            source_id=str(value["source_id"]),
            file_name=str(value["file_name"]),
            file_hash=str(value["file_hash"]),
            sheet_name=value.get("sheet_name"),
            source_row_number=int(value["source_row_number"]),
        )


@dataclass(frozen=True, slots=True)
class RecordLineage:
    """The record identity and all physical origins contributing to it."""

    record_id: str
    source_refs: tuple[SourceReference, ...]

    def __post_init__(self) -> None:
        if not self.record_id:
            raise ValueError("record_id is required")
        if not self.source_refs:
            raise ValueError("source_refs must contain at least one source")
        # A repeated reference adds no provenance information.
        unique = tuple(dict.fromkeys(self.source_refs))
        if unique != self.source_refs:
            object.__setattr__(self, "source_refs", unique)

    @classmethod
    def from_source(cls, source: SourceReference, record_id: str | None = None) -> "RecordLineage":
        return cls(record_id=record_id or f"rec_{uuid4().hex}", source_refs=(source,))

    @classmethod
    def merge(
        cls,
        *lineages: "RecordLineage",
        record_id: str | None = None,
    ) -> "RecordLineage":
        """Create a derived record (for example, a join) with all parent origins."""
        if not lineages:
            raise ValueError("at least one lineage is required")
        refs = tuple(dict.fromkeys(ref for item in lineages for ref in item.source_refs))
        return cls(record_id=record_id or f"rec_{uuid4().hex}", source_refs=refs)

    def to_dict(self) -> dict:
        return {
            "record_id": self.record_id,
            "source_refs": [ref.to_dict() for ref in self.source_refs],
        }

    @classmethod
    def from_dict(cls, value: dict) -> "RecordLineage":
        return cls(
            record_id=str(value["record_id"]),
            source_refs=tuple(SourceReference.from_dict(x) for x in value["source_refs"]),
        )


def lineage_index(items: Iterable[RecordLineage]) -> dict[str, RecordLineage]:
    """Build a validated record-id index; duplicate IDs are rejected."""
    result: dict[str, RecordLineage] = {}
    for item in items:
        if item.record_id in result:
            raise ValueError(f"duplicate record_id: {item.record_id}")
        result[item.record_id] = item
    return result
