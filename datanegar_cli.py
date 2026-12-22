"""DataNegar command-line interface: the stable JSON contract between any front-end and the engine.

  datanegar_cli.py inspect FILE
  datanegar_cli.py preview FILE [--pipeline P.json] [--rows 20]
  datanegar_cli.py clean   FILE --out DIR [--sheet S] [--pipeline P.json | --config C.json] [--rename OLD=NEW ...]
                           [--remove-empty] [--remove-duplicates] [--min-score 90] [--no-highlight]
  datanegar_cli.py suggest FILE --column NAME [--sheet S] [--fuzzy 0.9] [--no-cities]

Every command prints ONE JSON object.  Exit codes: 0 ok | 2 handled error (message_fa) | 3 quality gate failed | 1 internal.
"""
import argparse, copy, datetime as dt, hashlib, json, os, sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "engine"))
import engine as E, export as X, pipeline as PL, suggest as SG  # noqa: E402

VERSION = "0.3.3"


def emit(obj, code=0):
    print(json.dumps(obj, ensure_ascii=False, default=str))
    sys.exit(code)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def read(a):
    return E.read_file(a.file, csv_mode="lenient" if getattr(a, "lenient_csv", False) else "strict")


def load_table(a):
    grids = read(a)
    kind = E.read_file.last_kind
    name = a.sheet
    if name:
        if name not in grids:
            raise E.DataNegarError("NO_SHEET", f"برگهٔ «{name}» در فایل نیست. برگه‌ها: {', '.join(grids)}")
    else:
        name = next((n for n, g in grids.items() if any(any(c.strip() for c in r) for r in g)), next(iter(grids)))
    df, hdr = E.table_from_grid(grids[name], strict_width=kind == "csv")
    from lineage import RecordLineage, SourceReference
    file_hash = sha256(a.file)
    df.attrs["record_lineage"] = [
        RecordLineage.from_source(
            SourceReference.from_file_hash(
                os.path.basename(a.file), file_hash, int(source_row), name
            )
        )
        for source_row in df.index
    ]
    return df, name, hdr


def parse_rename(items):
    out = {}
    for it in items or []:
        if "=" not in it:
            raise E.DataNegarError("BAD_ARG", f"قالب --rename باید OLD=NEW باشد، نه «{it}».")
        old, new = it.split("=", 1)
        out[old] = new
    return out


def get_pipeline(a, df):
    if getattr(a, "pipeline", None):
        with open(a.pipeline, encoding="utf-8") as f:
            pipe = json.load(f)
    else:
        if getattr(a, "config", None):
            with open(a.config, encoding="utf-8") as f:
                specs, opt = E.config_from_dict(json.load(f))
        else:
            specs, opt = E.infer_specs(df), E.Options()
        pipe = PL.make_pipeline(specs, opt, expects=list(df.columns))
    pipe = copy.deepcopy(pipe)
    PL.validate_pipeline_dict(pipe)
    for st in pipe["steps"]:
        if st["op"] == "clean":
            if getattr(a, "remove_empty", False):
                st["options"]["remove_empty_rows"] = True
            if getattr(a, "remove_duplicates", False):
                st["options"]["remove_duplicates"] = True
    return pipe


def cmd_inspect(a):
    grids = read(a)
    kind = E.read_file.last_kind
    sheets = []
    for name, g in grids.items():
        if not g:
            sheets.append({"name": name, "rows": 0})
            continue
        df, h = E.table_from_grid(g, strict_width=kind == "csv")
        sheets.append({"name": name, "rows": len(df), "header_row": h + 1,
                       "columns": [{"name": s.name, "type": s.type} for s in E.infer_specs(df)],
                       "ragged_rows": len(df.attrs.get("ragged", {}))})
    emit({"ok": True, "version": VERSION, "kind": kind, "encoding": E.read_file.last_encoding, "sheets": sheets,
          "read_warnings": E.read_file.last_warnings})


def cmd_preview(a):
    df, sheet, _ = load_table(a)
    pv = PL.preview(df, get_pipeline(a, df), a.rows, parse_rename(a.rename))
    rec = lambda d: [{"row": int(i), **{k: str(v) for k, v in r.items()}} for i, r in d.iterrows()]
    emit({"ok": True, "version": VERSION, "sheet": sheet, "before": rec(pv["before"]), "after": rec(pv["after"]),
          "changed_cells": len(pv["changes"]), "flags": pv["flags"].astype(str).to_dict("records"), "note": pv["note"]})


def cmd_clean(a):
    before = sha256(a.file)
    df, sheet, hdr = load_table(a)
    read_warnings = list(E.read_file.last_warnings)
    pipe = get_pipeline(a, df)
    run = PL.run_pipeline(df, pipe, parse_rename(a.rename))
    res = run.result
    base = os.path.splitext(os.path.basename(a.file))[0]
    files = X.write_all(res, a.out, base, os.path.basename(a.file), highlight=not a.no_highlight)
    files["pipeline"] = os.path.join(a.out, f"{base}_pipeline.json")
    with open(files["pipeline"], "w", encoding="utf-8") as f:
        json.dump(pipe, f, ensure_ascii=False, indent=1)
    clean_step = next(s for s in pipe["steps"] if s["op"] == "clean")
    files["config"] = os.path.join(a.out, f"{base}_config.json")
    with open(files["config"], "w", encoding="utf-8") as f:
        json.dump({"version": 1, "options": clean_step["options"], "columns": clean_step["columns"]}, f, ensure_ascii=False, indent=1)
    flags = res.flags["نوع"].value_counts().to_dict() if len(res.flags) else {}
    qa, qb = res.quality_after, res.quality_before
    summary = {"ok": True, "version": VERSION, "sheet": sheet, "header_row": hdr + 1,
               "rows_in": res.source_rows, "rows_out": len(res.clean), "cells_changed": len(res.changes),
               "removed_rows": len(res.removed), "duplicates_found": len(res.duplicates), "flags": flags,
               "quality_before": {k: qb[k] for k in ("score", "completeness", "validity", "uniqueness", "consistency")},
               "quality_after": {k: qa[k] for k in ("score", "completeness", "validity", "uniqueness", "consistency", "rows_usable")},
               "steps": run.step_log, "warnings": run.warnings + read_warnings, "files": files}
    log = {"time": dt.datetime.now().isoformat(timespec="seconds"), "engine": VERSION, "input": os.path.basename(a.file),
           "input_sha256": before, "pipeline_sha256": hashlib.sha256(json.dumps(pipe, sort_keys=True, ensure_ascii=False).encode()).hexdigest(),
           "summary": {k: v for k, v in summary.items() if k != "files"}}
    with open(os.path.join(a.out, f"{base}_run_log.json"), "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1, default=str)
    assert sha256(a.file) == before, "input file was modified"       # the original is never touched
    if a.min_score is not None and qa["score"] < a.min_score:
        summary.update(ok=False, code="QUALITY_GATE",
                       message_fa=f"امتیاز کیفیت ({qa['score']}) از حداقل تعیین‌شده ({a.min_score}) کمتر است؛ خروجی برای بازبینی ذخیره شد.")
        emit(summary, 3)
    emit(summary)


def cmd_suggest(a):
    df, sheet, _ = load_table(a)
    if a.column not in df.columns:
        raise E.DataNegarError("NO_COLUMN", f"ستون «{a.column}» در فایل نیست. ستون‌ها: {', '.join(df.columns)}")
    counts = {}
    for v in df[a.column]:
        c = E.clean_cell(v, E.ColumnSpec(a.column, "text"), E.Options())
        if c.status == "ok":
            counts[c.value] = counts.get(c.value, 0) + 1
    try:
        groups = SG.suggest_groups(counts, None if a.no_cities else SG.CITY_ALIASES, a.fuzzy)
    except ValueError as ex:
        raise E.DataNegarError("TOO_MANY_VALUES", str(ex))
    emit({"ok": True, "version": VERSION, "column": a.column, "unique_values": len(counts), "groups": groups,
          "replacements_if_all_accepted": SG.replacements_from_groups(groups),
          "note": "این‌ها فقط پیشنهادند؛ تا تأیید نکنید چیزی تغییر نمی‌کند."})


def main():
    ap = argparse.ArgumentParser(prog="datanegar")
    sub = ap.add_subparsers(dest="cmd", required=True)
    i = sub.add_parser("inspect"); i.add_argument("file"); i.add_argument("--lenient-csv", action="store_true"); i.set_defaults(fn=cmd_inspect)
    pv = sub.add_parser("preview"); pv.add_argument("file"); pv.add_argument("--sheet"); pv.add_argument("--pipeline")
    pv.add_argument("--config"); pv.add_argument("--rows", type=int, default=20); pv.add_argument("--rename", action="append")
    pv.add_argument("--lenient-csv", action="store_true"); pv.set_defaults(fn=cmd_preview)
    c = sub.add_parser("clean"); c.add_argument("file"); c.add_argument("--out", required=True)
    c.add_argument("--sheet"); c.add_argument("--pipeline"); c.add_argument("--config"); c.add_argument("--rename", action="append")
    c.add_argument("--remove-empty", action="store_true"); c.add_argument("--remove-duplicates", action="store_true")
    c.add_argument("--min-score", type=float); c.add_argument("--no-highlight", action="store_true")
    c.add_argument("--lenient-csv", action="store_true"); c.set_defaults(fn=cmd_clean)
    s = sub.add_parser("suggest"); s.add_argument("file"); s.add_argument("--column", required=True); s.add_argument("--sheet")
    s.add_argument("--fuzzy", type=float, default=0.9); s.add_argument("--no-cities", action="store_true")
    s.add_argument("--lenient-csv", action="store_true"); s.set_defaults(fn=cmd_suggest)
    a = ap.parse_args()
    try:
        a.fn(a)
    except E.DataNegarError as ex:
        emit({"ok": False, "code": ex.code, "message_fa": ex.message_fa}, 2)
    except SystemExit:
        raise
    except Exception as ex:  # never leak paths or stack traces to the user
        emit({"ok": False, "code": "INTERNAL", "message_fa": "خطای داخلی رخ داد؛ فایل را دوباره بررسی کنید یا گزارش دهید.",
              "detail": type(ex).__name__}, 1)


if __name__ == "__main__":
    main()
