"""End-to-end demo of the v0.3 workflow:
   suggest name groups -> user accepts -> build + save a pipeline -> run it -> merge with customers -> outputs."""
import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "engine"))
import engine as E, export as X, pipeline as PL, suggest as SG

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "samples", "data")
OUT = os.environ.get("DN_OUT", os.path.join(HERE, "output"))
os.makedirs(OUT, exist_ok=True)

df, hdr = E.table_from_grid(E.read_file(os.path.join(DATA, "orders_messy.xlsx"))["سفارش‌ها"])
specs = E.infer_specs(df)

# 1) suggestions (nothing is applied yet)
counts = {}
for v in df["شهر"]:
    c = E.clean_cell(v, E.ColumnSpec("شهر"), E.Options())
    if c.status == "ok":
        counts[c.value] = counts.get(c.value, 0) + 1
groups = SG.suggest_groups(counts, SG.CITY_ALIASES)
print("suggested groups:", [(g["canonical"], len(g["members"])) for g in groups])
json.dump(groups, open(os.path.join(OUT, "city_suggestions.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# 2) the user accepts them all -> pipeline (saved as JSON so next quarter is one command)
opt = E.Options(checks=[("مبلغ کل", "تعداد", "قیمت واحد (تومان)")])
# the mapping lives in the column spec, i.e. INSIDE the cleaning step, so duplicates are detected AFTER names are unified
for sp in specs:
    if sp.name == "شهر":
        sp.replacements = SG.replacements_from_groups(groups)
pipe = PL.make_pipeline(specs, opt, expects=list(df.columns))
json.dump(pipe, open(os.path.join(OUT, "orders_pipeline.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# 3) run it (nothing removed: duplicates stay grey so the customer can see them)
run = PL.run_pipeline(df, pipe)
print([f"{s['op']}: {s['detail']}" for s in run.step_log])
print(X.write_all(run.result, OUT, "orders", "orders_messy.xlsx"))

# 4) merge with customers
cdf, _ = E.table_from_grid(E.read_file(os.path.join(DATA, "customers_messy.xlsx"))["مشتریان"])
cres = E.process(cdf, E.infer_specs(cdf))
import copy
pipe2 = copy.deepcopy(pipe)                       # same pipeline, but now the user confirms removal of empty rows and duplicates
for st in pipe2["steps"]:
    if st["op"] == "clean":
        st["options"].update(remove_empty_rows=True, remove_duplicates=True)
ded = PL.run_pipeline(df, pipe2).result.clean
jr = E.join(ded, cres.clean, "موبایل", "شماره همراه", "left", ["phone"])
print("join counts:", jr.counts)
jr.merged.to_csv(os.path.join(OUT, "orders_with_customers.csv"), index=False, encoding="utf-8-sig")
jr.unmatched_left.to_csv(os.path.join(OUT, "orders_unmatched.csv"), index=False, encoding="utf-8-sig")
