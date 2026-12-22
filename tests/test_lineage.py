import pytest

from engine.lineage import RecordLineage, SourceReference, lineage_index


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
