"""Suggest groups of values that probably mean the same thing (Persian/English city names, typos, spacing).

Suggestions only: nothing is changed until the user accepts a group and it is turned into replacements."""
from __future__ import annotations

import difflib
import re

from persian import clean_spaces, unify_letters, to_en_digits

CITY_ALIASES = {
    "تهران": ["Tehran", "Teheran", "طهران"], "مشهد": ["Mashhad", "Mashad", "Meshed"],
    "اصفهان": ["Isfahan", "Esfahan", "Ispahan"], "شیراز": ["Shiraz"], "تبریز": ["Tabriz"], "کرج": ["Karaj"],
    "اهواز": ["Ahvaz", "Ahwaz"], "قم": ["Qom", "Ghom", "Qum"], "کرمانشاه": ["Kermanshah"],
    "ارومیه": ["Urmia", "Orumiyeh", "Oroomieh", "Uromiyeh", "رضائیه"], "رشت": ["Rasht"], "زاهدان": ["Zahedan"],
    "کرمان": ["Kerman"], "همدان": ["Hamadan", "Hamedan"], "یزد": ["Yazd"], "اردبیل": ["Ardabil"],
    "بندرعباس": ["Bandar Abbas", "Bandarabbas"], "اراک": ["Arak"], "زنجان": ["Zanjan"], "سنندج": ["Sanandaj"],
    "قزوین": ["Qazvin", "Ghazvin"], "خرم‌آباد": ["Khorramabad", "Khorram Abad"], "گرگان": ["Gorgan"], "ساری": ["Sari"],
    "بجنورد": ["Bojnord", "Bojnurd"], "بیرجند": ["Birjand"], "ایلام": ["Ilam"], "بوشهر": ["Bushehr", "Bushire"],
    "سمنان": ["Semnan"], "شهرکرد": ["Shahrekord", "Shahr-e Kord", "شهر کرد"], "یاسوج": ["Yasuj", "Yasooj"],
}
_STRIP = re.compile(r"[\s\-_'’`.،,/\u200c]+")


def skeleton(s: str) -> str:
    """Comparison key: ignores case, spaces, ZWNJ, punctuation, Arabic/Persian letter variants and digit styles."""
    return _STRIP.sub("", to_en_digits(unify_letters(clean_spaces(s)))).casefold()


def _digits(s: str) -> str:
    return "".join(re.findall(r"\d", s))


def alias_lookup(aliases: dict) -> dict:
    out = {}
    for canon, variants in aliases.items():
        for v in [canon, *variants]:
            out[skeleton(v)] = canon
    return out


def suggest_groups(counts: dict, aliases: dict | None = None, fuzzy: float = 0.9, min_len: int = 5, max_unique: int = 5000):
    """counts = {value: how many rows}.  Returns a list of suggested groups, biggest first."""
    counts = {v: c for v, c in counts.items() if v.strip()}
    if len(counts) > max_unique:
        raise ValueError(f"بیش از {max_unique} مقدار متفاوت؛ این ستون برای ادغام نام‌ها مناسب نیست.")
    look = alias_lookup(aliases) if aliases else {}
    by_key: dict = {}
    for v, c in counts.items():
        by_key.setdefault(skeleton(v), []).append((v, c))

    # 1) same skeleton, 2) same alias canonical
    groups: dict = {}          # key -> {"canon", "members", "reason", "conf"}
    for key, members in by_key.items():
        canon = look.get(key)
        gid = ("alias", canon) if canon else ("key", key)
        g = groups.setdefault(gid, {"canonical": canon, "members": [], "reasons": set(), "conf": 1.0})
        g["members"] += members
        if canon:
            g["reasons"].add("نام شناخته‌شدهٔ شهر/استان" if skeleton(canon) != key or len(members) == 1 else "حروف/فاصله")
        if len(members) > 1:
            g["reasons"].add("فاصله، حروف یا ارقام متفاوت")

    # 2b) typos of a known name (اصفاهان -> اصفهان): unexplained keys close to a canonical alias name
    if aliases:
        canon_sk = {skeleton(c): c for c in aliases}
        for gid in [g for g in groups if g[0] == "key" and len(g[1]) >= min_len]:
            key = gid[1]
            cands = [(difflib.SequenceMatcher(None, key, ck).ratio(), c) for ck, c in canon_sk.items()
                     if ck[0] == key[0] and abs(len(ck) - len(key)) <= 2 and _digits(ck) == _digits(key)]
            ratio, canon = max(cands, default=(0, None))
            if canon and ratio >= fuzzy:
                g = groups.setdefault(("alias", canon), {"canonical": canon, "members": [], "reasons": set(), "conf": 1.0})
                g["members"] += groups.pop(gid)["members"]
                g["reasons"].add("املای مشابهِ نام شناخته‌شده")
                g["conf"] = min(g["conf"], round(ratio, 3))

    # 3) fuzzy merge of the groups that no alias explained
    keys = [gid for gid in groups if gid[0] == "key" and len(gid[1]) >= min_len]
    parent = {k: k for k in keys}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    best = {}
    for i, a in enumerate(keys):
        for b in keys[i + 1:]:
            ka, kb = a[1], b[1]
            if abs(len(ka) - len(kb)) > 2 or ka[0] != kb[0] or _digits(ka) != _digits(kb):
                continue
            sm = difflib.SequenceMatcher(None, ka, kb)
            if sm.real_quick_ratio() < fuzzy or sm.quick_ratio() < fuzzy:
                continue
            r = sm.ratio()
            if r >= fuzzy:
                ra, rb = find(a), find(b)
                if ra != rb:
                    parent[rb] = ra
                best[ra] = min(best.get(ra, 1.0), r)
    merged: dict = {}
    for gid, g in groups.items():
        root = find(gid) if gid in parent else gid
        m = merged.setdefault(root, {"canonical": g["canonical"], "members": [], "reasons": set(), "conf": 1.0})
        m["members"] += g["members"]
        m["reasons"] |= g["reasons"]
        if g["canonical"]:
            m["canonical"] = g["canonical"]
        if root != gid:
            m["reasons"].add("املای مشابه")
            m["conf"] = min(m["conf"], round(best.get(root, fuzzy), 3))

    out = []
    for g in merged.values():
        members = sorted(g["members"], key=lambda t: (-t[1], len(t[0]), t[0]))
        canon = g["canonical"] or members[0][0]
        distinct = {v for v, _ in members}
        if len(distinct) < 2 and (g["canonical"] is None or canon in distinct):
            continue
        out.append({"canonical": canon, "reason": " + ".join(sorted(g["reasons"])) or "شباهت",
                    "confidence": g["conf"], "total_rows": sum(c for _, c in members),
                    "members": [{"value": v, "count": c} for v, c in members]})
    out.sort(key=lambda g: -g["total_rows"])
    for i, g in enumerate(out, 1):
        g["id"] = i
    return out


def replacements_from_groups(groups, accept=None) -> dict:
    """Turn accepted groups (all by default) into {canonical: [variants]} for ColumnSpec.replacements."""
    mapping = {}
    for g in groups:
        if accept is not None and g["id"] not in accept:
            continue
        variants = [m["value"] for m in g["members"] if m["value"] != g["canonical"]]
        if variants:
            mapping[g["canonical"]] = variants
    return mapping
