"""Undo a logged run, newest change first.

Usage: python3 revert.py <run log .jsonl> [--dry-run] [--only=<seq>,<seq>...]

Reads the JSONL written by cleanup_run.py run (and later import_stores.py) and undoes every change whose result is ok:
  update (field)        -> write the "before" value back
  move association      -> put the record back on the source company with its old labels; take it off the target
                           unless it was already on the target before
  remove association    -> put the record back on the source company with its old labels
  create                -> archive the created record
  archive               -> cannot be restored by API: listed with the snapshot file (restore in HubSpot > Recycle bin,
                           possible for 90 days)
  merge                 -> HubSpot cannot undo a merge: listed with the snapshot file that holds the merged record
Each undo is logged to <log>.revert.jsonl. With --dry-run nothing is written to HubSpot.
"""
import json, sys, time, os

sys.path.insert(0, os.path.dirname(__file__))
from cleanup_run import call, STORE, CFG

OBJ = {"Contact": "contacts", "Deal": "deals", "Company": "companies", "Store": STORE, "Entity": CFG["hubspot"]["entity_object"]}


def live(cid):
    """Companies get a new id when merged; old ids redirect. Use the live one."""
    try:
        return str(call("GET", f"/crm/v3/objects/companies/{cid}?properties=name")["id"])
    except Exception:
        return cid


def main(path, dry, only):
    entries = [json.loads(l) for l in open(path)]
    entries = [e for e in entries if e["result"] == "ok" and (not only or e["seq"] in only)]
    out = open(path.replace(".jsonl", "") + ".revert.jsonl", "a") if not dry else None
    manual = []
    for e in reversed(entries):
        o, rid, act, b, a = OBJ[e["object"]], e["record_id"], e["action"], e["before"], e["after"]
        steps = []
        if act == "update" and e["field"] == "properties":
            steps.append(("PATCH", f"/crm/v3/objects/{o}/{rid}", {"properties": {k: ("" if v is None else v) for k, v in b.items()}}))
        elif act == "associate":
            tid = a["to_id"]
            if a["to_object"] == "companies" and not dry:
                tid = live(tid)
            steps.append(("DELETE", f"/crm/v4/objects/{o}/{rid}/associations/{a['to_object']}/{tid}", None))
        elif act == "unassociate":
            tid = b["to_id"]
            if b["to_object"] == "companies" and not dry:
                tid = live(tid)
            if b.get("types"):
                steps.append(("PUT", f"/crm/v4/objects/{o}/{rid}/associations/{b['to_object']}/{tid}", b["types"]))
            else:
                steps.append(("PUT", f"/crm/v4/objects/{o}/{rid}/associations/default/{b['to_object']}/{tid}", None))
        elif act == "update":
            steps.append(("PATCH", f"/crm/v3/objects/{o}/{live(rid) if o == 'companies' and not dry else rid}", {"properties": {e["field"]: b or ""}}))
        elif act in ("move association", "remove association"):
            src = live(b["source"]) if not dry else b["source"]
            steps.append(("PUT", f"/crm/v4/objects/{o}/{rid}/associations/companies/{src}", b["source_types"]))
            if act == "move association":
                if b.get("target_types"):
                    steps.append(("PUT", f"/crm/v4/objects/{o}/{rid}/associations/companies/{live(b['target']) if not dry else b['target']}", b["target_types"]))
                else:
                    steps.append(("DELETE", f"/crm/v4/objects/{o}/{rid}/associations/companies/{live(b['target']) if not dry else b['target']}", None))
        elif act == "create":
            steps.append(("DELETE", f"/crm/v3/objects/{o}/{rid}", None))
        elif act in ("archive", "merge"):
            manual.append(f"seq {e['seq']}: {act} {e['object']} {rid} ({(b or {}).get('name')}) - snapshot {(b or {}).get('snapshot')}")
            continue
        else:
            continue
        for m, p, body in steps:
            print(("DRY " if dry else "") + f"seq {e['seq']}: {m} {p}")
            if not dry:
                res = "ok"
                try:
                    call(m, p, body)
                except Exception as ex:
                    res = f"error: {str(ex)[:300]}"
                    print("  ", res)
                out.write(json.dumps(dict(seq=e["seq"], ts=time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
                                          method=m, path=p, body=body, result=res)) + "\n")
                time.sleep(0.08)
    if manual:
        print("\nNot reversible by API (restore by hand from the snapshot / recycle bin):")
        print("\n".join(manual))


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    args = sys.argv[2:]
    only = set()
    for x in args:
        if x.startswith("--only="):
            only = {int(v) for v in x[7:].split(",")}
    main(sys.argv[1], "--dry-run" in args, only)
