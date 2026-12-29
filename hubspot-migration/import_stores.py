"""Import stores into HubSpot from the audit's import export (<audit>.import.json).

Usage:
  python3 import_stores.py plan <import.json> <out_dir> [--only=<file with one acronym per line>]
      Dry run: reads HubSpot (live ids, existing records) and writes <out_dir>/import_plan.json + import_dry_run.xlsx.
  python3 import_stores.py run <import_plan.json> <run_id> <out_dir> [--max-errors=5]
      Writes what the plan says. Logs one JSONL line per change (<out_dir>/<run_id>.jsonl); safe to re-run
      (finds what an earlier run created). Undo with revert.py.
  python3 import_stores.py pick-pilot <import.json> <out file> [--n=50]
      Picks pilot stores by rule so every case is covered.

Per store, in order: Company (existing, live id after merges | find-or-create the new one | none when pending sales)
-> Entity (existing | find-or-create, linked to the Company) -> Store (update changed fields only | create)
-> links Store-Entity, Store-Company, Entity-Company, Store-contacts (contacts created when new; a new contact or one
with no company is also linked to the Company). Never writes parent_company_name (a HubSpot workflow fills it).
On an existing store only empty fields are filled (values HubSpot already has are kept and listed in the plan),
and links to a different Company / Entity are removed (logged, revertible).
"""
import collections, json, os, re, sys, time

sys.path.insert(0, os.path.dirname(__file__))
from cleanup_run import call, CFG, STORE
from audit import norm

ENT = CFG["hubspot"]["entity_object"]
OBJ_OF = {"Company": "companies", "Entity": ENT, "Store": STORE, "Contact": "contacts"}
# HubSpot-only Store properties: kept in HubSpot as a record, never imported from or synced back to BBC
# (team decision, 29 Dec 2026; see README).
HUBSPOT_ONLY = {"drive_thru_order_lane_type", "drive_thru_queue_lane_type", "drive_thru_production_lane_type"}
NEVER = {"parent_company_name"} | HUBSPOT_ONLY


# ------------------------------------------------------------------ HubSpot helpers
def search_eq(obj, prop, value, props=("hs_object_id",)):
    r = call("POST", f"/crm/v3/objects/{obj}/search", {"limit": 10, "properties": list(props),
             "filterGroups": [{"filters": [{"propertyName": prop, "operator": "EQ", "value": value}]}]})
    time.sleep(0.11)  # search API: ~10 requests / second
    return r.get("results", [])


def live_company(cid, cache={}):
    if cid not in cache:
        try:
            cache[cid] = str(call("GET", f"/crm/v3/objects/companies/{cid}?properties=name")["id"])
        except RuntimeError:
            cache[cid] = None
    return cache[cid]


def assoc_ids(frm, fid, to):
    r = call("GET", f"/crm/v4/objects/{frm}/{fid}/associations/{to}?limit=500")
    return [str(x["toObjectId"]) for x in r.get("results", [])]


def created_in_logs(out_dir):
    """Records created by earlier import runs: {("Company", name_lower) | ("Entity", name_lower) | ("Store", acr) | ("Contact", email): id}."""
    m = {}
    for f in sorted(os.listdir(out_dir)):
        if f.startswith("import-") and f.endswith(".jsonl") and ".revert" not in f:
            rv = os.path.join(out_dir, f[:-6] + ".revert.jsonl")
            undone = {json.loads(l)["seq"] for l in open(rv) if json.loads(l)["result"] == "ok"} if os.path.exists(rv) else set()
            for line in open(os.path.join(out_dir, f)):
                e = json.loads(line)
                if e["action"] == "create" and e["result"] == "ok" and e["seq"] not in undone:
                    m[(e["object"], e["after"]["key"])] = e["record_id"]
    return m


# ------------------------------------------------------------------ plan (read-only)
def plan(import_path, out_dir, only=None):
    rows = json.load(open(import_path))
    if only:
        want = {x.split("\t")[0].strip().upper() for x in open(only) if x.strip()}
        rows = [r for r in rows if r["acronym"].upper() in want]
        missing = want - {r["acronym"].upper() for r in rows}
        if missing:
            print("not in the import (skipped by the audit?):", sorted(missing))
    prev = created_in_logs(out_dir)
    comp_new, ent_new, ops = {}, {}, []
    for r in rows:
        p = {"row": r["row"], "acronym": r["acronym"], "brand": r["brand"], "status": r["status"], "notes": []}
        # company
        c = r["company"]
        if c["pending"]:
            p["company"] = {"mode": "none (waiting for sales)"}
        elif c["id"]:
            lid = live_company(c["id"])
            p["company"] = {"mode": "existing", "id": lid, "audit_id": c["id"]} if lid else {"mode": "ERROR: company not found", "audit_id": c["id"]}
            if lid and lid != c["id"]:
                p["notes"].append(f"company {c['id']} was merged; live id {lid}")
        else:
            k = norm(c["new_name"])
            if k not in comp_new:
                hit = prev.get(("Company", k)) or [x["id"] for x in search_eq("companies", "name", c["new_name"])]
                comp_new[k] = hit if isinstance(hit, str) else (hit[0] if len(hit) == 1 else None)
                if isinstance(hit, list) and len(hit) > 1:
                    p["notes"].append(f"{len(hit)} companies named '{c['new_name']}' exist: using {hit[0]}")
                    comp_new[k] = hit[0]
            p["company"] = {"mode": "existing (found by name)", "id": comp_new[k], "name": c["new_name"]} if comp_new[k] \
                else {"mode": "create", "name": c["new_name"]}
        # entity
        e = r["entity"]
        if not e:
            p["entity"] = {"mode": "none (no entity name in the sheet)"}
        elif e["id"]:
            p["entity"] = {"mode": "existing", "id": e["id"], "name": e["name"]}
        else:
            k = norm(e["name"])
            if k not in ent_new:
                hit = prev.get(("Entity", k)) or [x["id"] for x in search_eq(ENT, "entity_name", e["name"])]
                ent_new[k] = hit if isinstance(hit, str) else (hit[0] if hit else None)
            p["entity"] = {"mode": "existing (found by name)", "id": ent_new[k], "name": e["name"]} if ent_new[k] \
                else {"mode": "create", "name": e["name"]}
        # store
        if r["action"] == "UPDATE":
            p["store"] = {"mode": "update", "id": r["store_id"]}
        else:
            hit = prev.get(("Store", r["acronym"].upper())) or [x["id"] for x in search_eq(STORE, "store_acronym", r["acronym"])]
            if isinstance(hit, str) or hit:
                sid = hit if isinstance(hit, str) else hit[0]
                p["store"] = {"mode": "update (already in HubSpot)", "id": sid}
                p["notes"].append("store already exists (earlier run?): fields updated, nothing created")
            else:
                p["store"] = {"mode": "create"}
        p["props"] = {k: v for k, v in r["props"].items() if k not in NEVER}
        p["kept"] = {}
        if p["store"]["mode"].startswith("update"):
            # existing store: fill empty fields only; a value HubSpot already has is kept and listed
            cur = call("POST", f"/crm/v3/objects/{STORE}/batch/read",
                       {"inputs": [{"id": p["store"]["id"]}], "properties": list(p["props"])})["results"][0]["properties"]
            for k in list(p["props"]):
                if (cur.get(k) or "") != "" and str(cur[k]) != str(p["props"][k]):
                    p["kept"][k] = {"hubspot": cur[k], "sheet": p["props"].pop(k)}
            if p["kept"]:
                p["notes"].append("keeps HubSpot value for: " + ", ".join(f"{k} ('{v['hubspot']}' vs sheet '{v['sheet']}')" for k, v in p["kept"].items()))
        p["contacts"] = r["contacts"]
        p["flags"] = r["flags"]
        ops.append(p)
    # an entity planned as new whose name (normalized) another store already maps to an existing entity:
    # use that entity, so the import never creates a second one with the same name
    known = {}
    for o in ops:
        if o["entity"]["mode"].startswith("existing"):
            known.setdefault(norm(o["entity"]["name"]), o["entity"]["id"])
    for o in ops:
        if o["entity"]["mode"] == "create" and norm(o["entity"]["name"]) in known:
            o["entity"] = {"mode": "existing (same name as another store's entity)", "id": known[norm(o["entity"]["name"])], "name": o["entity"]["name"]}
            o["notes"].append("entity: same name as an existing entity used by another store")
    json.dump({"source": import_path, "stores": ops}, open(f"{out_dir}/import_plan.json", "w"), indent=1, ensure_ascii=False)
    write_xlsx(ops, f"{out_dir}/import_dry_run.xlsx")
    cnt = lambda key: collections.Counter(o[key]["mode"].split(" (")[0] for o in ops)
    print("stores:", len(ops), dict(cnt("store")))
    print("companies:", dict(cnt("company")), "| distinct new:", len({norm(o["company"]["name"]) for o in ops if o["company"]["mode"] == "create"}))
    print("entities:", dict(cnt("entity")), "| distinct new:", len({norm(o["entity"]["name"]) for o in ops if o["entity"]["mode"] == "create"}))
    cs = [c for o in ops for c in o["contacts"]]
    print("contact links:", len(cs), "| new contacts:", len({c["email"] for c in cs if not c["id"]}))
    errs = [o["acronym"] for o in ops if o["company"]["mode"].startswith("ERROR")]
    if errs:
        print("ERRORS:", errs)


def write_xlsx(ops, path):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Import dry run"
    ws.append(["Sheet row", "Berry Acronym", "Brand", "Status", "Store", "Store ID", "Company", "Company ID / new name",
               "Entity", "Entity ID / name", "POC", "Escalation", "Fields written", "Notes"])
    for o in ops:
        con = {c["role"]: f"{c['email']} ({'existing ' + c['id'] if c['id'] else 'NEW'})" for c in o["contacts"]}
        ws.append([o["row"], o["acronym"], o["brand"], o["status"], o["store"]["mode"], o["store"].get("id", ""),
                   o["company"]["mode"], o["company"].get("id") or o["company"].get("name", ""),
                   o["entity"]["mode"], f"{o['entity'].get('id') or ''} {o['entity'].get('name', '')}".strip(),
                   con.get("poc", ""), con.get("escalation", ""), len(o["props"]), "; ".join(o["notes"])])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1240E0")
    for i, w in enumerate([8, 12, 14, 14, 22, 14, 22, 34, 22, 40, 34, 34, 8, 50], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:N{ws.max_row}"
    ws2 = wb.create_sheet("Fields")
    keys = sorted({k for o in ops for k in o["props"]})
    ws2.append(["Berry Acronym"] + keys)
    for o in ops:
        ws2.append([o["acronym"]] + [o["props"].get(k, "") for k in keys])
    for c in ws2[1]:
        c.font = Font(bold=True)
    ws2.freeze_panes = "B2"
    wb.save(path)


# ------------------------------------------------------------------ run (writes)
def run(plan_path, run_id, out_dir, max_errors=5):
    ops = json.load(open(plan_path))["stores"]
    log_path = f"{out_dir}/{run_id}.jsonl"
    prev = created_in_logs(out_dir)
    done = set()
    if os.path.exists(log_path):
        for line in open(log_path):
            e = json.loads(line)
            if e["action"] == "store done":
                done.add(e["berry_acronym"])
    log = open(log_path, "a")
    seq = [sum(1 for _ in open(log_path))] if os.path.exists(log_path) else [0]
    errors = 0

    def write(obj, rid, acr, action, field, before, after, reason, result="ok"):
        seq[0] += 1
        log.write(json.dumps(dict(run_id=run_id, ts=time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()), seq=seq[0],
                                  target="hubspot", object=obj, record_id=str(rid), berry_acronym=acr, field=field,
                                  action=action, before=before, after=after, reason=reason, result=result),
                             ensure_ascii=False) + "\n")
        log.flush()

    def find_or_create(kind, key, name_prop, name, extra_props, acr):
        k = (kind, key)
        if k in prev:
            return prev[k]
        hits = search_eq(OBJ_OF[kind], name_prop, name)
        if hits:
            prev[k] = hits[0]["id"]
            return prev[k]
        r = call("POST", f"/crm/v3/objects/{OBJ_OF[kind]}", {"properties": {name_prop: name, **extra_props}})
        prev[k] = r["id"]
        write(kind, r["id"], acr, "create", "", None, {"key": key, name_prop: name, **extra_props}, f"new {kind.lower()} for {acr}")
        return r["id"]

    def link(frm_kind, fid, to_kind, tid, acr, existing=None):
        existing = existing if existing is not None else assoc_ids(OBJ_OF[frm_kind], fid, OBJ_OF[to_kind])
        if str(tid) in existing:
            return False
        call("PUT", f"/crm/v4/objects/{OBJ_OF[frm_kind]}/{fid}/associations/default/{OBJ_OF[to_kind]}/{tid}")
        write(frm_kind, fid, acr, "associate", f"{to_kind} association", {"to_object": OBJ_OF[to_kind], "to_id": None},
              {"to_object": OBJ_OF[to_kind], "to_id": str(tid)}, f"{frm_kind} -> {to_kind}")
        return True

    def unlink(frm_kind, fid, to_kind, tid, acr, why):
        tp = call("GET", f"/crm/v4/objects/{OBJ_OF[frm_kind]}/{fid}/associations/{OBJ_OF[to_kind]}?limit=500")
        types = next(([{"associationCategory": t["category"], "associationTypeId": t["typeId"]} for t in x["associationTypes"]]
                      for x in tp.get("results", []) if str(x["toObjectId"]) == str(tid)), [])
        call("DELETE", f"/crm/v4/objects/{OBJ_OF[frm_kind]}/{fid}/associations/{OBJ_OF[to_kind]}/{tid}")
        write(frm_kind, fid, acr, "unassociate", f"{to_kind} association", {"to_object": OBJ_OF[to_kind], "to_id": str(tid), "types": types},
              {"to_object": OBJ_OF[to_kind], "to_id": None}, why)

    todo = [o for o in ops if o["acronym"] not in done]
    print(f"{len(todo)} stores to import; {len(done)} already done in this run", flush=True)
    for n, o in enumerate(todo, 1):
        acr = o["acronym"]
        try:
            # company
            cm = o["company"]
            if cm["mode"].startswith("existing"):
                cid = live_company(cm["id"]) if cm["mode"] == "existing" else cm["id"]
            elif cm["mode"] == "create":
                cid = find_or_create("Company", norm(cm["name"]), "name", cm["name"], {}, acr)
            else:
                cid = None
            # entity
            em = o["entity"]
            if em["mode"].startswith("existing"):
                eid = em["id"]
            elif em["mode"] == "create":
                eid = find_or_create("Entity", norm(em["name"]), "entity_name", em["name"], {}, acr)
            else:
                eid = None
            if eid and cid:
                link("Entity", eid, "Company", cid, acr)
            # store
            props = o["props"]
            assert not NEVER & set(props), f"{acr}: plan writes a protected property {NEVER & set(props)}"
            sm = o["store"]
            if sm["mode"] == "create" and ("Store", acr.upper()) not in prev:
                r = call("POST", f"/crm/v3/objects/{STORE}", {"properties": props})
                sid = r["id"]
                prev[("Store", acr.upper())] = sid
                write("Store", sid, acr, "create", "", None, {"key": acr.upper(), **props}, f"sheet row {o['row']}")
            else:
                sid = sm.get("id") or prev[("Store", acr.upper())]
                cur = call("POST", f"/crm/v3/objects/{STORE}/batch/read", {"inputs": [{"id": sid}], "properties": list(props)})["results"][0]["properties"]
                change = {k: v for k, v in props.items() if str(cur.get(k) or "") != str(v)}
                if change:
                    call("PATCH", f"/crm/v3/objects/{STORE}/{sid}", {"properties": change})
                    write("Store", sid, acr, "update", "properties", {k: cur.get(k) for k in change}, change, f"sheet row {o['row']}")
                # an existing store linked to another company / entity: remove those links
                for kind, want in (("Company", cid), ("Entity", eid)):
                    if want:
                        for other in assoc_ids(STORE, sid, OBJ_OF[kind]):
                            if other != str(want):
                                unlink("Store", sid, kind, other, acr, f"store belongs to {kind.lower()} {want}")
            if eid:
                link("Store", sid, "Entity", eid, acr)
            if cid:
                link("Store", sid, "Company", cid, acr)
            # contacts
            linked = assoc_ids(STORE, sid, "contacts")
            for c in o["contacts"]:
                ctid = c["id"]
                if not ctid:
                    ctid = prev.get(("Contact", c["email"].lower()))
                if not ctid:
                    hits = search_eq("contacts", "email", c["email"])
                    ctid = hits[0]["id"] if hits else None
                if not ctid:
                    first, _, last = (c["name"] or "").strip().partition(" ")
                    r = call("POST", "/crm/v3/objects/contacts", {"properties": {"email": c["email"], "firstname": first, "lastname": last}})
                    ctid = r["id"]
                    prev[("Contact", c["email"].lower())] = ctid
                    write("Contact", ctid, acr, "create", "", None, {"key": c["email"].lower(), "email": c["email"], "firstname": first, "lastname": last},
                          f"{c['role']} contact of {acr}")
                if link("Store", sid, "Contact", ctid, acr, linked):
                    linked.append(str(ctid))
                if cid and not assoc_ids("contacts", ctid, "companies"):
                    link("Contact", ctid, "Company", cid, acr, [])
            write("Store", sid, acr, "store done", "", None, {"company": cid, "entity": eid}, f"sheet row {o['row']}")
        except Exception as ex:
            errors += 1
            write("Store", o["store"].get("id", ""), acr, "error", "", None, None, f"sheet row {o['row']}", f"error: {str(ex)[:300]}")
            print("ERROR", acr, str(ex)[:250], flush=True)
            if errors >= max_errors:
                print(f"stopped after {errors} errors", flush=True)
                break
        if n % 10 == 0:
            print("..", n, flush=True)
    log.close()
    res = collections.Counter(json.loads(l)["action"] for l in open(log_path))
    print("log:", log_path, dict(res), flush=True)


# ------------------------------------------------------------------ pilot pick
def pick_pilot(import_path, out, n=50):
    rows = json.load(open(import_path))
    by = {r["acronym"]: r for r in rows}
    chosen = []

    def take(pred, k, why):
        got = 0
        for r in rows:
            if got >= k or len(chosen) >= n:
                break
            if r["acronym"] not in [c[0] for c in chosen] and pred(r):
                chosen.append((r["acronym"], why))
                got += 1

    fl = lambda code: (lambda r: code in r["flags"])
    take(lambda r: r["action"] == "UPDATE", 3, "updates an existing store")
    take(lambda r: r["company"]["new_name"] and r["entity"] and not r["entity"]["id"], 5, "new company + new entity")
    take(fl("COMPANY_MERGE_SURVIVOR"), 2, "company came out of a cleanup merge")
    take(fl("COMPANY_PENDING"), 1, "group waiting for sales (no company link)")
    take(fl("DUPLICATE_ROW_KEPT"), 2, "merged duplicate (initial Sales Order Date)")
    for r in rows:  # 2 store-transfer pairs
        if len([c for c in chosen if c[1].startswith("store transfer")]) >= 4:
            break
        if r["status"] == "Store Transfer" and r["props"].get("store_transfer_new_store_acronym", "").upper() in {k.upper() for k in by}:
            new = next(k for k in by if k.upper() == r["props"]["store_transfer_new_store_acronym"].upper())
            for a in (r["acronym"], new):
                if a not in [c[0] for c in chosen]:
                    chosen.append((a, "store transfer pair"))
    take(lambda r: r["status"] == "Churn", 2, "churned store")
    take(lambda r: r["status"] in ("Cancelled", "Canceled"), 1, "cancelled store")
    take(lambda r: r["group"].startswith("split :: "), 3, "store split from its group (team decision)")
    must = CFG.get("pilot", {}).get("must_include", [])
    take(lambda r: r["acronym"] in must, len(must), "value fixed by the team")
    take(lambda r: any(c["id"] is None for c in r["contacts"]), 3, "creates a new contact")
    target = collections.Counter(CFG.get("pilot", {}).get("brand_targets", {}))
    for b in collections.Counter(r["brand"] for r in rows):
        target.setdefault(b, 1)
    groups = {by[a]["group"] for a, _ in chosen}
    for b, k in target.most_common():
        cand = [r for r in rows if r["brand"] == b and r["status"] == "Active" and r["acronym"] not in [c[0] for c in chosen]]
        need = max(0, k - sum(1 for a, _ in chosen if by[a]["brand"] == b))
        step = max(1, len(cand) // max(need, 1))
        for r in cand[::step] + cand:  # spread over the sheet, one store per group first
            if need <= 0 or len(chosen) >= n:
                break
            if r["group"] not in groups and r["acronym"] not in [c[0] for c in chosen]:
                chosen.append((r["acronym"], f"{b} active store"))
                groups.add(r["group"])
                need -= 1
    take(lambda r: r["status"] == "Active" and r["group"] not in groups, n - len(chosen), "active store")
    with open(out, "w") as f:
        for a, why in chosen[:n]:
            f.write(f"{a}\t{why}\n")
    print(len(chosen[:n]), "pilot stores ->", out)
    print(collections.Counter(by[a]["brand"] for a, _ in chosen[:n]))
    print(collections.Counter(w for _, w in chosen[:n]))


if __name__ == "__main__":
    a = sys.argv[1:]
    kw = dict(x.lstrip("-").split("=", 1) for x in a if x.startswith("--"))
    pos = [x for x in a if not x.startswith("--")]
    if pos[:1] == ["plan"] and len(pos) == 3:
        plan(pos[1], pos[2], kw.get("only"))
    elif pos[:1] == ["run"] and len(pos) == 4:
        run(pos[1], pos[2], pos[3], int(kw.get("max-errors", 5)))
    elif pos[:1] == ["pick-pilot"] and len(pos) == 3:
        pick_pilot(pos[1], pos[2], int(kw.get("n", 50)))
    else:
        sys.exit(__doc__)
