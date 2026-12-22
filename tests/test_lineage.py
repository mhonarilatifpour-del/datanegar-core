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


def test_stack_preserves_lineage_in_input_row_order():
    import pandas as pd
    import engine as E

    left = pd.DataFrame({"key": ["a", "b"]}, index=[10, 20])
    right = pd.DataFrame({"key": ["c"]}, index=[30])
    left.attrs["record_lineage"] = [
        RecordLineage.from_source(SourceReference.from_file("left.csv", b"left", 2), "left_1"),
        RecordLineage.from_source(SourceReference.from_file("left.csv", b"left", 3), "left_2"),
    ]
    right.attrs["record_lineage"] = [
        RecordLineage.from_source(SourceReference.from_file("right.csv", b"right", 2), "right_1")
    ]

    combined, _ = E.stack({"left": left, "right": right})

    assert [item.record_id for item in combined.attrs["record_lineage"]] == [
        "left_1", "left_2", "right_1"
    ]


def test_stack_rejects_partial_lineage_inputs():
    import pandas as pd
    import engine as E

    with_lineage = pd.DataFrame({"key": ["a"]})
    without_lineage = pd.DataFrame({"key": ["b"]})
    with_lineage.attrs["record_lineage"] = [
        RecordLineage.from_source(SourceReference.from_file("a.csv", b"a", 2), "a_1")
    ]

    with pytest.raises(E.DataNegarError, match="اطلاعات منشأ"):
        E.stack({"known": with_lineage, "unknown": without_lineage})


def test_join_keeps_separate_left_and_right_lineage():
    import pandas as pd
    import engine as E

    left = pd.DataFrame({"key": ["x", "y"], "left_value": [1, 2]})
    right = pd.DataFrame({"key": ["x", "z"], "right_value": [3, 4]})
    left_refs = [
        RecordLineage.from_source(SourceReference.from_file("left.csv", b"left", 2), "L1"),
        RecordLineage.from_source(SourceReference.from_file("left.csv", b"left", 3), "L2"),
    ]
    right_refs = [
        RecordLineage.from_source(SourceReference.from_file("right.csv", b"right", 2), "R1"),
        RecordLineage.from_source(SourceReference.from_file("right.csv", b"right", 3), "R2"),
    ]
    left.attrs["record_lineage"] = left_refs
    right.attrs["record_lineage"] = right_refs

    result = E.join(left, right, "key", how="outer", on_duplicate_keys="allow")
    rows = result.merged

    matched = rows[rows["key"] == "x"].iloc[0]
    left_only = rows[rows["key"] == "y"].iloc[0]
    right_only = rows[rows["key"] == "z"].iloc[0]
    assert matched["left_value"] == 1 and matched["right_value"] == 3
    assert matched is not None
    idx_match = rows.index[rows["key"] == "x"][0]
    idx_left = rows.index[rows["key"] == "y"][0]
    idx_right = rows.index[rows["key"] == "z"][0]
    assert rows.attrs["left_record_lineage"][idx_match].record_id == "L1"
    assert rows.attrs["right_record_lineage"][idx_match].record_id == "R1"
    assert rows.attrs["record_lineage"][idx_match].source_refs == (left_refs[0].source_refs[0], right_refs[0].source_refs[0])
    assert rows.attrs["left_record_lineage"][idx_left].record_id == "L2"
    assert rows.attrs["right_record_lineage"][idx_left] is None
    assert rows.attrs["left_record_lineage"][idx_right] is None
    assert rows.attrs["right_record_lineage"][idx_right].record_id == "R2"
    assert result.unmatched_left.attrs["record_lineage"][0].record_id == "L2"
    assert result.unmatched_right.attrs["record_lineage"][0].record_id == "R2"


def test_csv_export_contains_lineage_without_overwriting_data_columns(tmp_path):
    import pandas as pd
    import csv
    import json
    import engine as E
    from export import write_csv

    frame = pd.DataFrame({"value": ["kept"]}, index=[2])
    source = SourceReference.from_file("input.csv", b"input", 2, "SheetA")
    frame.attrs["record_lineage"] = [RecordLineage.from_source(source, "record_1")]
    result = E.process(frame, [E.ColumnSpec("value")], E.Options())
    target = tmp_path / "out.csv"

    write_csv(result, str(target))
    with target.open(encoding="utf-8-sig", newline="") as stream:
        row = next(csv.DictReader(stream))

    assert row["value"] == "kept"
    assert row["شناسه رکورد"] == "record_1"
    provenance = json.loads(row["منشأ ردیف (JSON)"])
    assert provenance[0]["file_name"] == "input.csv"
    assert provenance[0]["source_row_number"] == 2


def test_xlsx_export_writes_separate_lineage_sheet(tmp_path):
    import pandas as pd
    from openpyxl import load_workbook
    import engine as E
    from export import write_xlsx

    frame = pd.DataFrame({"value": ["kept"]}, index=[2])
    source = SourceReference.from_file("input.xlsx", b"workbook", 2, "Data")
    frame.attrs["record_lineage"] = [RecordLineage.from_source(source, "record_x")]
    result = E.process(frame, [E.ColumnSpec("value")], E.Options())
    target = tmp_path / "out.xlsx"

    write_xlsx(result, str(target))
    workbook = load_workbook(target, data_only=True)

    assert "منشأ ردیف‌ها" in workbook.sheetnames
    sheet = workbook["منشأ ردیف‌ها"]
    assert sheet["A2"].value == 1
    assert sheet["B2"].value == "record_x"
    assert sheet["D2"].value == "input.xlsx"


def test_pipeline_preserves_lineage_across_pre_clean_and_post_clean_transforms():
    import pandas as pd
    import engine as E
    import pipeline as P

    frame = pd.DataFrame({"value": [" alpha ", "beta"]})
    refs = [
        RecordLineage.from_source(SourceReference.from_file("pipe.csv", b"pipe", 2), "p1"),
        RecordLineage.from_source(SourceReference.from_file("pipe.csv", b"pipe", 3), "p2"),
    ]
    frame.attrs["record_lineage"] = refs
    specs = [E.ColumnSpec("value")]
    options = E.Options()
    pipe = P.make_pipeline(
        specs,
        options,
        pre=[{"op": "regex_replace", "column": "value", "pattern": "^ ", "replacement": ""}],
        post=[{"op": "combine_columns", "columns": ["value"], "new_name": "combined", "sep": " "}],
    )

    run = P.run_pipeline(frame, pipe)

    assert run.result.clean["combined"].tolist() == ["alpha", "beta"]
    assert [item.record_id for item in run.result.clean.attrs["record_lineage"]] == ["p1", "p2"]


def test_pipeline_lineage_tracks_rows_removed_by_clean_step():
    import pandas as pd
    import engine as E
    import pipeline as P

    frame = pd.DataFrame({"value": ["keep", ""]})
    frame.attrs["record_lineage"] = [
        RecordLineage.from_source(SourceReference.from_file("pipe.csv", b"pipe", 2), "keep"),
        RecordLineage.from_source(SourceReference.from_file("pipe.csv", b"pipe", 3), "remove"),
    ]
    pipe = P.make_pipeline(
        [E.ColumnSpec("value")],
        E.Options(remove_empty_rows=True),
    )

    run = P.run_pipeline(frame, pipe)

    assert [item.record_id for item in run.result.clean.attrs["record_lineage"]] == ["keep"]
    assert [item.record_id for item in run.result.removed.attrs["record_lineage"]] == ["remove"]


def test_preview_slices_lineage_to_preview_rows():
    import pandas as pd
    import engine as E
    import pipeline as P

    frame = pd.DataFrame({"value": [f"v{i}" for i in range(8)]})
    frame.attrs["record_lineage"] = [
        RecordLineage.from_source(SourceReference.from_file("preview.csv", b"preview", i + 2), f"pv{i}")
        for i in range(len(frame))
    ]
    pipe = P.make_pipeline([E.ColumnSpec("value")], E.Options())
    preview = P.preview(frame, pipe, n=3)

    assert len(preview["before"]) == 3
    assert len(preview["after"]) == 3
    assert [item.record_id for item in preview["after"].attrs["record_lineage"]] == ["pv0", "pv1", "pv2"]
