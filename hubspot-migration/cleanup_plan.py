"""Final cleanup action per row of the reviewed 'HubSpot Cleanup' tab (proposal + Tim's notes, 22 Dec).

Usage: python3 cleanup_plan.py <cleanup tab values.json> <out.json>
Writes {"column_J": [[text], ...], "extra_rows": [[...], ...], "plan": [...]} . No HubSpot writes.
"""
import json, re, sys

REASSOC = "Do not merge. Move each contact / deal to the right company (tab 'Contact Re-association'), then archive this empty record."
BY_ID = {
    "33070064914": "Merge into Guernsey Holdings [30632000875] (Tim). ZBCM stores also link to Guernsey Holdings.",
    "61882344825": "Merge into Sagani Group [43848427011] (ZBCV / CVHZ group).",
    "58566263875": "1 yahoo contact, unknown. Move the contact as the 'Contact Re-association' tab says (or team decides), then archive.",
    "63041825404": "1 contact (gabeherman.zaxbys@gmail.com), unknown. Team decides the contact; then archive this record.",
    "61748084288": "Merge into Hudson Restaurant Group [37885681477] (HRG; contact hrghampton@gmail.com).",
    "22307476763": "Q1: rename to '1788 Chicken'; merge 1788 Chicken [30660696464] and the Credit to CTC companies into it.",
    "16828885838": "Merge into Hudson Restaurant Group [37885681477] (ZBOL, Tim). The entity 'Chesapeake Bay Foods, Inc.' of the ZB - Dickie Jones stores is still created as an Entity.",
    "35655611833": "Split: deal 'Huntersville_44301' + contact -> Ahmed Alsheikh Group; deal 'Lakeland_09701, Mulberry_09702' -> DWA Foods, Inc [54220616096]. Then archive. Two Entities: 'Double A Foods' (ZBAL) and 'Double A Foods, Inc.' (ZBMR).",
    "37057816429": "Merge into The JASZ Group Inc [57248652061] (Tim).",
    "49162225042": "Move Ahmed Alsheikh's contact to Ahmed Alsheikh Group first, then merge into DWA Foods, Inc [54220616096] (Tim: ok).",
    "57020845180": "Do not merge. Axiom Hosts is Brad Haller's group company: the ZB-Brad Haller stores link here.",
    "36250514749": "Rename to 'Bowe Business Group'. Culver's Franchising System stores do NOT link here (they link to Culver Franchising System LLC [57247864671]).",
    "57248544091": REASSOC + " Culvers Powell and Jim Wolfer Group get new companies.",
    "54967405686": "Rename to 'Steel City Eateries'. Joe McCarty Group stores (entity Steel City Eateries, LLC) link here.",
    "57771502508": "Move franchisee contacts out (tab 'Contact Re-association'), then merge into Culver Franchising System LLC [57247864671] (corporate).",
    "60372638089": "Move franchisee contacts out (tab 'Contact Re-association'), then merge into Culver Franchising System LLC [57247864671] (corporate).",
    "60866875534": REASSOC,
    "61618832668": REASSOC,
}
for i in ("30629871981", "60381049375", "57673905449", "57248721751", "30658380828", "58100627872"):
    BY_ID[i] = REASSOC
AHMED = ("35655611700", "35642534699", "35655610647", "35655602064", "35655611541", "37095450895")
for i in AHMED:
    BY_ID[i] = "Merge into the new company 'Ahmed Alsheikh Group' (created first; ZBAL stores link there). Not Skye Foods."
for i in ("52448618804", "52448309657", "52447783001", "52448432794", "52417872949"):
    BY_ID[i] = "Merge into zaxbysfl.com [60187695232] (Adam Feasel's company; rename it to 'Adam Feasel Group'). Not ZZZ East."

EXTRA = [
    ["Company", "(new)", "Ahmed Alsheikh Group", "Tim: Ahmed Alsheikh (ZBAL) needs his own parent company", "Create", "", "", "Tim follow-up", "",
     "Create, then merge Ahmed's 6 companies into it and move his contact from Skye Foods."],
    ["Company", "44115978670", "Hazelhurst JR Camp INC", "Tim (row 52): also merging into The JASZ Group Inc", "Merge", "", "", "Tim follow-up", "",
     "Merge into The JASZ Group Inc [57248652061]."],
    ["Company", "60187695232", "zaxbysfl.com", "Tim: Adam Feasel's company (domain as name)", "Rename", "", "", "Tim follow-up", "",
     "Rename to 'Adam Feasel Group'; ZB - Adam Feasel stores link here."],
    ["Company", "30632152723", "Farris & Associates Inc.", "Tim: domain wrongly set to zaxbys.com; holds Brad Haller's contact", "Fix", "", "", "Tim follow-up", "",
     "Clear the domain zaxbys.com; move brad.haller@zaxbys.com to Axiom Hosts [57020845180]."],
    ["Company", "57248723073", "ZZZ East dba Zaxby’s", "Tim: mixed record (domain zaxbys.com, ~8 franchisee domains)", "Clean", "", "", "Tim follow-up", "",
     "Move contacts / deals of other franchisees out (tab 'Contact Re-association'); clear domain zaxbys.com. Keep the record for the ZZZ stores."],
    ["Company", "16824621973", "Zaxby's Franchising", "Corporate Zaxby's company (domain zaxbysfranchising.com)", "Keep", "", "", "Tim follow-up", "",
     "Receives the corporate @zaxbys.com staff and store mailboxes of stores not in BerryBoard (tab 'Contact Re-association')."],
]


def main(src, out):
    vals = json.load(open(src))["values"]
    col = [["Final action (after Tim)"]]
    plan = []
    for r in vals[1:]:
        r = r + [""] * 10
        obj, rid, prop, tim = r[0], r[1].strip(), r[4], r[8].strip()
        if rid in BY_ID and obj == "Company":
            a = BY_ID[rid]
        elif "," in rid and prop == "Merge before import" and tim and not tim.lower().startswith("ok"):
            a = "Do not merge as a group (Tim). Each record has its own row above."
        elif obj == "Store" and tim.lower().startswith("keep"):
            a = "Keep (no change)."
        elif obj == "Entity" and "Not the same entity" in tim:
            a = "Import creates a new Entity (not the same)."
        elif tim.lower().startswith("ok") or not tim:
            a = prop + (" (Tim: ok)" if tim else "")
        else:
            a = "?? check Tim's note"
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
