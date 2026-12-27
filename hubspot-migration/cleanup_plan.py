"""Final cleanup action per row of the reviewed 'HubSpot Cleanup' tab (proposal + team review notes).

Usage: python3 cleanup_plan.py <cleanup tab values.json> <out.json>
Writes {"column_J": [[text], ...], "extra_rows": [[...], ...], "plan": [...]} . No HubSpot writes.
"""
import json, re, sys

sys.path.insert(0, __import__("os").path.dirname(__file__))
from audit import CFG  # customer-specific settings live in the config file (see audit.CONFIG_PATH)

EXECUTION_RULES = CFG["cleanup"]["execution_rules"]   # order + guards the cleanup run must follow
BY_ID = CFG["cleanup"]["by_id"]                       # company id -> final action (team-reviewed)
EXTRA = CFG["cleanup"]["extra_rows"]                  # rows added after the review (creates, fixes)

def main(src, out):
    vals = json.load(open(src))["values"]
    col = [["Final action (after team)"]]
    plan = []
    for r in vals[1:]:
        r = r + [""] * 10
        obj, rid, prop, tim = r[0], r[1].strip(), r[4], r[8].strip()
        if rid in BY_ID and obj == "Company":
            a = BY_ID[rid]
        elif "," in rid and prop == "Merge before import" and tim and not tim.lower().startswith("ok"):
            a = "Do not merge as a group (team). Each record has its own row above."
        elif obj == "Store" and tim.lower().startswith("keep"):
            a = "Keep (no change)."
        elif obj == "Entity" and "Not the same entity" in tim:
            a = "Import creates a new Entity (not the same)."
        elif tim.lower().startswith("ok") or not tim:
            a = prop + (" (team: ok)" if tim else "")
        else:
            a = "?? check team's note"
        col.append([a])
        plan.append({"object": obj, "record_id": rid, "name": r[2], "action": a})
    for e in EXTRA:
        plan.append({"object": e[0], "record_id": e[1], "name": e[2], "action": e[9]})
    json.dump({"column_J": col, "extra_rows": EXTRA, "plan": plan}, open(out, "w"), indent=1, ensure_ascii=False)
    import collections
    print(len(col) - 1, collections.Counter(x[0][:40] for x in col[1:]).most_common(12))


if __name__ == "__main__":
    main(*sys.argv[1:3])


def merge_map(values):
    """{merged company id: company id that remains} from the reviewed Cleanup tab (col J = final action)."""
    out = {}
    for r in values[1:]:
        r = r + [""] * 12
        obj, rid, why, final = r[0], r[1].strip(), r[3], r[9]
        if obj != "Company" or not rid.isdigit():
            continue
        if final.startswith("Merge into the parent group company"):
            ids = re.findall(r"\[(\d+)\]", why.split("parent group company:")[-1])
            if len(set(ids)) == 1:
                out[rid] = ids[0]
            continue
        m = re.search(r"[Mm]erge into (?!the new company)[^\[]*\[(\d+)\]", final)
        if m and m.group(1) != rid:
            out[rid] = m.group(1)
    for k in list(out):  # follow chains A -> B -> C
        seen = {k}
        while out[k] in out and out[k] not in seen:
            seen.add(out[k])
            out[k] = out[out[k]]
    return out
