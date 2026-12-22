import os
import sys

import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "engine"))
from lineage import RecordLineage, SourceReference, lineage_index


def test_source_reference_identity_uses_content_and_sheet():
    payload = b"example workbook bytes"
    first = SourceReference.from_file("incoming/orders.xlsx", payload, 7, "Orders")
    same = SourceReference.from_file("orders.xlsx", payload, 19, "Orders")
    other_sheet = SourceReference.from_file("orders.xlsx", payload, 7, "Archive")
    changed_file = SourceReference.from_file("orders.xlsx", payload + b"!", 7, "Orders")

    assert first.source_id == same.source_id
    assert first.file_hash == same.file_hash
    assert first.source_id != other_sheet.source_id
    assert first.source_id != changed_file.source_id
    assert first.file_name == "orders.xlsx"
    assert first.source_row_number == 7


def test_source_reference_requires_positive_physical_row():
    with pytest.raises(ValueError):
        SourceReference("src_x", "a.csv", "hash", None, 0)


def test_lineage_merge_preserves_both_origins_and_deduplicates():
    left_source = SourceReference.from_file("left.csv", b"left", 3)
    right_source = SourceReference.from_file("right.csv", b"right", 8)
    left = RecordLineage.from_source(left_source, "rec_left")
    right = RecordLineage.from_source(right_source, "rec_right")

    merged = RecordLineage.merge(left, right, left, record_id="rec_joined")

    assert merged.record_id == "rec_joined"
    assert merged.source_refs == (left_source, right_source)


def test_lineage_round_trip_serialization():
    source = SourceReference.from_file("data.xlsx", b"book", 12, "Sheet 1")
    original = RecordLineage.from_source(source, "rec_123")

    assert RecordLineage.from_dict(original.to_dict()) == original


def test_lineage_index_rejects_duplicate_record_ids():
    source = SourceReference.from_file("data.csv", b"data", 2)
    item = RecordLineage.from_source(source, "rec_same")

    with pytest.raises(ValueError, match="duplicate record_id"):
        lineage_index([item, item])


def test_source_reference_can_use_streamed_sha256():
    import hashlib

    payload = b"streamed file contents"
    digest = hashlib.sha256(payload).hexdigest()
    from_bytes = SourceReference.from_file("folder/data.csv", payload, 4, "data")
    from_digest = SourceReference.from_file_hash("data.csv", digest, 4, "data")

    assert from_digest == from_bytes


def test_process_preserves_lineage_for_kept_and_removed_rows():
    import pandas as pd
    import engine as E

    sources = [
        SourceReference.from_file("data.csv", b"same file", 2),
        SourceReference.from_file("data.csv", b"same file", 3),
        SourceReference.from_file("data.csv", b"same file", 4),
    ]
    lineages = [
        RecordLineage.from_source(source, f"rec_{i}")
        for i, source in enumerate(sources)
    ]
    frame = pd.DataFrame({"value": ["A", "A", ""]}, index=[2, 3, 4], dtype=str)
    frame.attrs["record_lineage"] = lineages

    result = E.process(frame, [E.ColumnSpec("value")], E.Options(remove_empty_rows=True, remove_duplicates=True))

    assert [x.record_id for x in result.clean.attrs["record_lineage"]] == ["rec_0"]
    assert [x.record_id for x in result.removed.attrs["record_lineage"]] == ["rec_2", "rec_1"]
