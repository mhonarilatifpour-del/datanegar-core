"""Saved pipelines: an ordered list of steps that can be stored as JSON and replayed on next quarter's file.

  steps before "clean" work on raw text, "clean" is the standard engine (rules R02-R13), steps after work on clean values.
  Quality numbers are measured at the "clean" step.  The original data is never modified.
"""
from __future__ import annotations

import difflib
from dataclasses import dataclass

import pandas as pd

import engine as E

TRANSFORM_OPS = ("split_column", "combine_columns", "regex_replace", "replace_values")
VERSION = 2


def make_pipeline(specs, opt, pre=(), post=(), expects=None) -> dict:
    cfg = E.config_to_dict(specs, opt)
    clean = {"op": "clean", "options": cfg["options"], "columns": cfg["columns"]}
    return {"version": VERSION, "expects_columns": list(expects if expects is not None else [s.name for s in specs]),
            "steps": [*pre, clean, *post]}


def validate_pipeline_dict(pipe: dict):
    if not isinstance(pipe, dict) or pipe.get("version") != VERSION or not isinstance(pipe.get("steps"), list):
        raise E.DataNegarError("BAD_PIPELINE", "فایل Pipeline معتبر نیست یا نسخهٔ آن پشتیبانی نمی‌شود.")
    ops = [st.get("op") for st in pipe["steps"]]
    if ops.count("clean") != 1:
        raise E.DataNegarError("BAD_PIPELINE", "هر Pipeline باید دقیقاً یک مرحلهٔ «clean» داشته باشد.")
    for st in pipe["steps"]:
        if st.get("op") not in TRANSFORM_OPS + ("clean",):
            raise E.DataNegarError("BAD_PIPELINE", f"مرحلهٔ ناشناخته: {st.get('op')}")


def check_columns(df: pd.DataFrame, pipe: dict, column_map: dict | None = None):
    """Return (missing, extra, hints).  hints suggests the closest new name for every missing column."""
    cols = [column_map.get(c, c) for c in df.columns] if column_map else list(df.columns)
    expects = pipe.get("expects_columns", [])
    missing = [c for c in expects if c not in cols]
    extra = [c for c in cols if c not in expects]
    hints = {m: difflib.get_close_matches(m, extra, n=1, cutoff=0.5) for m in missing}
    return missing, extra, {k: v[0] for k, v in hints.items() if v}


@dataclass
class PipelineRun:
    result: E.Result
    step_log: list
    transform_changes: pd.DataFrame
    warnings: list


def run_pipeline(df: pd.DataFrame, pipe: dict, column_map: dict | None = None) -> PipelineRun:
    validate_pipeline_dict(pipe)
    attrs = dict(df.attrs)
    if column_map:
        df = df.rename(columns=column_map)
        df.attrs.update(attrs)
    missing, extra, hints = check_columns(df, pipe)
    if missing:
        detail = "؛ ".join(f"«{m}»" + (f" (شبیه‌ترین: «{hints[m]}»)" if m in hints else "") for m in missing)
        raise E.DataNegarError("PIPELINE_COLUMNS", f"ستون‌های موردانتظار در فایل جدید نیست: {detail}. "
                               "نام ستون‌ها را با گزینهٔ نگاشت (column_map) تطبیق دهید.")
    warnings = [f"ستون جدید که در Pipeline نبود و بدون نوع (متنی) پردازش شد: «{c}»" for c in extra]
    cur, log, extra_changes, res = df, [], [], None
    for i, st in enumerate(pipe["steps"], 1):
        op, rows_in = st["op"], len(cur)
        # Every currently supported pre/post transform is row-preserving.
        # Keep the row-aligned lineage explicitly instead of relying on pandas attrs propagation.
        step_lineage = (getattr(cur, "attrs", None) or {}).get("record_lineage")
        if step_lineage is not None and len(step_lineage) != rows_in:
            raise E.DataNegarError("BAD_LINEAGE", "تعداد اطلاعات منشأ با ردیف‌های Pipeline برابر نیست.")
        detail = ""
        if op == "clean":
            specs, opt = E.config_from_dict({"options": st["options"], "columns": st["columns"]})
            res = E.process(cur, specs, opt)
            cur = res.clean
            clean_attrs = dict(res.clean.attrs)
            detail = f"امتیاز کیفیت {res.quality_before['score']} ← {res.quality_after['score']}"
        elif op == "split_column":
            cur = E.split_column(cur, st["column"], st["sep"], st["new_names"], st.get("maxsplit"))
            detail = "ستون‌های جدید: " + "، ".join(st["new_names"])
        elif op == "combine_columns":
            cur = E.combine_columns(cur, st["columns"], st["new_name"], st.get("sep", " "))
            detail = "ستون جدید: " + st["new_name"]
        elif op == "regex_replace":
            cur, lg = E.regex_replace(cur, st["column"], st["pattern"], st["replacement"])
            extra_changes.append((res is None, lg))
            detail = f"{len(lg)} سلول تغییر کرد"
        elif op == "replace_values":
            cur, lg = E.replace_values(cur, st["column"], st["mapping"])
            extra_changes.append((res is None, lg))
            detail = f"{len(lg)} سلول تغییر کرد"
        if op != "clean" and step_lineage is not None:
            if len(cur) != rows_in:
                raise E.DataNegarError("BAD_LINEAGE", "تبدیل Pipeline تعداد ردیف‌ها را بدون قرارداد انتقال منشأ تغییر داده است.")
            cur.attrs["record_lineage"] = step_lineage
        log.append({"step": i, "op": op, "rows_in": rows_in, "rows_out": len(cur), "detail": detail})
    dup_labels = bool(clean_attrs.get("duplicate_index_labels"))
    sp = clean_attrs.get("source_positions")
    cols5 = ["ردیف", "ستون", "قاعده", "قبل", "بعد"]
    parts = []
    for is_pre, lg in extra_changes:
        lg = lg.copy()
        if dup_labels:        # row labels are ambiguous: report the physical (1-based) source position instead
            lg["موقعیت ردیف"] = [p + 1 if is_pre or not sp or p >= len(sp) else sp[p] for p in lg["_pos"]]
        parts.append(lg.drop(columns="_pos"))
    tc = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame(columns=cols5 + (["موقعیت ردیف"] if dup_labels else []))
    # a step before "clean" that changed raw text is part of the story too; steps after must show in the exported data
    res.clean = cur
    final_lineage = (getattr(cur, "attrs", None) or {}).get("record_lineage")
    if final_lineage is not None and len(final_lineage) != len(cur):
        raise E.DataNegarError("BAD_LINEAGE", "اطلاعات منشأ خروجی نهایی Pipeline با تعداد ردیف‌ها سازگار نیست.")
    if len(tc):
        res.changes = pd.concat([res.changes, tc], ignore_index=True)
        for rule in tc["قاعده"]:
            res.rule_counts[rule] = res.rule_counts.get(rule, 0) + 1
    return PipelineRun(res, log, tc, warnings)


def preview(df: pd.DataFrame, pipe: dict, n: int = 20, column_map: dict | None = None) -> dict:
    """Draft mode: run the pipeline on the first n data rows only and show before / after side by side."""
    head = df.head(n).copy()
    # DataFrame.attrs are copied wholesale by pandas; row-aligned metadata
    # must be sliced with the preview rows rather than retaining full-file refs.
    refs = (getattr(df, "attrs", None) or {}).get("record_lineage")
    if refs is not None:
        if len(refs) != len(df):
            raise E.DataNegarError("BAD_LINEAGE", "اطلاعات منشأ ورودی پیش‌نمایش با تعداد ردیف‌ها سازگار نیست.")
        head.attrs["record_lineage"] = list(refs[:len(head)])
    run = run_pipeline(head, pipe, column_map)
    return {"before": head, "after": run.result.clean, "changes": run.result.changes, "flags": run.result.flags,
            "note": f"پیش‌نمایش فقط {len(head)} ردیف اول است؛ تکراری‌ها و امتیاز کیفیت کل فایل را نشان نمی‌دهد."}
