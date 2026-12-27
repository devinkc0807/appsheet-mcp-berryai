"""HubSpot cleanup run, built from the reviewed 'HubSpot Cleanup' and 'Contact Re-association' tabs.

Usage:
  python3 cleanup_run.py plan <cleanup_tab.json> <reassoc_tab.json> <hubspot_snapshot.json> <out_dir>
      Dry run. Reads the live HubSpot state of every record involved (read-only) and writes
      <out_dir>/cleanup_plan.json and <out_dir>/cleanup_dry_run.xlsx. Nothing is written to HubSpot.
  python3 cleanup_run.py run <cleanup_plan.json> <run_id> <out_dir> [--steps=1-7] [--max-errors=5]
      Runs the WILL RUN actions of an approved plan. Snapshots every record first, logs one JSONL line per change
      (<out_dir>/<run_id>.jsonl) and can be resumed. Undo with revert.py.

Order and guards follow CFG["cleanup"]["execution_rules"]:
  1 create  -> 2 fix domains -> 3 move / remove contacts and deals -> 4 merge -> 5 archive emptied companies
  -> 6 rename -> 7 archive test stores.
  - A merge or archive is skipped while the company still holds a contact / deal that is unresolved
    (team has not answered) or deferred (its target company is only created by the store import).
  - Companies listed in CFG["cleanup"]["pending_company_ids"] (waiting for sales) are not merged, renamed or archived.
  - Rows in CFG["cleanup"]["new_candidates"] are shown as NEEDS OK and only run when "approved" is true.
Customer-specific settings come from the config file (see audit.CONFIG_PATH).
"""
import collections, json, os, re, sys, time, urllib.error, urllib.request

sys.path.insert(0, os.path.dirname(__file__))
from audit import CFG, person_from_label

API = "https://api.hubapi.com"
STORE = CFG["hubspot"]["store_object"]
CL = CFG["cleanup"]
PENDING_IDS = CL.get("pending_company_ids", {})
NEW_CANDIDATES = CL.get("new_candidates", [])
CREATED = CL.get("created_companies", {})  # name -> id, filled after the create step ran


def call(method, path, body=None):
    for attempt in range(6):
        req = urllib.request.Request(API + path, method=method,
                                     data=json.dumps(body).encode() if body is not None else None,
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                txt = r.read()
                return json.loads(txt) if txt else {}
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503) and attempt < 5:
                time.sleep(2 ** attempt)
                continue
            raise RuntimeError(f"{method} {path}: {e.code} {e.read()[:300]}")


def batch_read(obj, ids, props):
    out = {}
    ids = sorted(set(ids))
    for i in range(0, len(ids), 100):
        r = call("POST", f"/crm/v3/objects/{obj}/batch/read", {"inputs": [{"id": x} for x in ids[i:i + 100]], "properties": props})
        for x in r.get("results", []):
            out[x["id"]] = x
    return out


def assoc_batch(frm, to, ids):
    out = {}
    ids = sorted(set(ids))
    for i in range(0, len(ids), 100):
        r = call("POST", f"/crm/v4/associations/{frm}/{to}/batch/read", {"inputs": [{"id": x} for x in ids[i:i + 100]]})
        for a in r.get("results", []):
            out[str(a["from"]["id"])] = [str(t["toObjectId"]) for t in a.get("to", [])]
    return out


def group_name(label):
    """Company name for a parent label: '<prefix> - First Last' -> 'First Last Group'; '(empty) :: X (Y)' -> 'X'."""
    label = label.strip()
    if " :: " in label:
        label = label.split(" :: ", 1)[1]
    label = re.sub(r"\s*\([A-Z]{1,4}\)$", "", label).strip()
    pn = person_from_label(label)
    m = re.match(CFG["brands"]["person_label_prefix_regex"], label)
    if (pn or m) and not label.endswith("Group"):
        person = m.group(1).strip() if m else f"{pn[0]} {pn[1]}"
        return f"{person} Group"
    return label


def ids_in(s):
    return re.findall(r"\[(\d+)\]", s or "")


def plan(cleanup_path, reassoc_path, snap_path, out_dir):
    cl = json.load(open(cleanup_path))["values"]
    ra = json.load(open(reassoc_path))["values"]
    snap = json.load(open(snap_path))
    comp = {c["id"]: c["properties"] for c in snap["companies"]}
    cname = lambda i: (comp.get(i, {}).get("name") or f"(no name; {comp.get(i, {}).get('domain')})").strip()
    acts = []
    create_names = {(r + [""] * 10)[2] for r in cl[1:] if (r + [""] * 10)[0] == "Company" and (r + [""] * 10)[9].startswith("Create")}

    def add(step, obj, rid, action, target="", detail="", source="", status="WILL RUN", **kw):
        acts.append(dict(step=step, object=obj, id=rid, action=action, target=target, detail=detail, source=source,
                         status=status, **kw))

    # ---- contact / deal moves (Contact Re-association; team column M wins over our column I/J)
    unresolved = collections.defaultdict(list)  # company id -> reasons it must stay
    moves = []
    for n, r in enumerate(ra[1:], 2):
        r = r + [""] * 14
        obj, rid, label, now_id, ours, ours_id, team = r[0], r[1], r[2] or r[3], r[5], r[8], r[9], r[12].strip()
        if obj not in ("Contact", "Deal") or not rid.isdigit():
            continue
        src = f"Contact Re-association row {n}"
        if team:
            if re.match(r"(?i)keep\b", team) or "stays" in team.lower():
                continue
            if "remove" in team.lower() and not ids_in(team.split("(")[0]):
                moves.append(("remove", obj, rid, label, now_id, "", f"team: {team[:120]}", src))
                continue
            tid = (ids_in(team) or [""])[0]
            if tid:
                moves.append(("move", obj, rid, label, now_id, tid, f"team: {team[:120]}", src))
                continue
            unresolved[now_id].append(f"{obj} {rid} ({label}): team note not understood")
            add("3 move", obj, rid, "-", "", f"team note not understood: {team[:120]}", src, "SKIPPED: unclear team note", label=label, now=now_id)
            continue
        if ours.startswith("(stays"):
            continue
        if ours.startswith("??"):
            unresolved[now_id].append(f"{obj} {rid} ({label}): waiting for the team")
            add("3 move", obj, rid, "-", "", "waiting for the team (no answer yet)", src, "SKIPPED: waiting for the team", label=label, now=now_id)
            continue
        if ours_id.isdigit():
            moves.append(("move", obj, rid, label, now_id, ours_id, ours, src))
        elif ours_id.startswith("NEW"):
            if ours in CREATED or ours in create_names:
                moves.append(("move", obj, rid, label, now_id, "NEW:" + ours, f"to new company '{ours}' (created in step 1)", src))
            else:
                unresolved[now_id].append(f"{obj} {rid} ({label}): target '{ours}' is created by the store import")
                add("3 move", obj, rid, "-", "NEW:" + ours, f"target company '{ours}' is created by the store import", src,
                    "DEFERRED: after the store import", label=label, now=now_id)

    # ---- cleanup tab
    merges, archives, renames, domain_fixes, creates, deletes = [], [], [], [], [], []
    for n, r in enumerate(cl[1:], 2):
        r = r + [""] * 11
        obj, rid, name, why, final = r[0], r[1].strip(), r[2], r[3], r[9]
        src = f"HubSpot Cleanup row {n}"
        if obj == "Store" and final.startswith("Delete"):
            deletes.append((rid, name, src))
        elif obj == "Company" and final.startswith("Create"):
            creates.append((name, src))
        elif obj == "Company" and rid.isdigit():
            if final.startswith("Merge into the parent group company") or re.search(r"[Mm]erge into (?!the new company)[^\[]*\[\d+\]", final):
                pass  # merge targets come from the resolved merge map below
            elif final.startswith("Merge into the new company"):
                tgt = re.search(r"new company '([^']+)'", final).group(1)
                merges.append((rid, "NEW:" + tgt, final, src))
            m = re.match(r"(?i)(?:Q1: )?rename (?:it )?to '([^']+)'", final)
            if m:
                renames.append((rid, m.group(1), final, src))
            elif final.startswith("Rename to the real group name"):
                gs = re.findall(r"([^;:]+?) \((\d+) stores\)", why.split("used as parent for:")[-1])
                if gs:
                    gs.sort(key=lambda x: -int(x[1]))
                    nm = group_name(gs[0][0])
                    tie = len(gs) > 1 and gs[0][1] == gs[1][1]
                    renames.append((rid, nm, ("CHECK NAME: groups tie; " if tie else "") + "group(s): " + "; ".join(f"{a} ({b})" for a, b in gs), src))
            if re.search(r"(?i)clear (?:the )?domain", final):
                domain_fixes.append((rid, final, src))
            if re.search(r"(?i)then archive|archive this empty record", final):
                archives.append((rid, final, src))
        elif obj == "Company" and "," in rid and final.startswith("Merge before import"):
            ids = [x.strip() for x in rid.split(",")]
            # survivor: the one the merge map already merges others into, else the one with a domain and most contacts
            ms = CFG["merge_survivor"]
            surv = next((i for i in ids if i in ms.values()), None) or max(
                ids, key=lambda i: (bool(comp.get(i, {}).get("domain")), int(comp.get(i, {}).get("num_associated_contacts") or 0)))
            for i in ids:
                if i != surv and i not in ms:
                    merges.append((i, surv, f"same name as [{surv}] ({name})", src))
    for a, b in CFG["merge_survivor"].items():
        merges.append((a, b, "reviewed cleanup (merge map)", "HubSpot Cleanup (col J)"))
    for c in NEW_CANDIDATES:
        merges.append((c["id"], c["target"], c["why"], "new since the 21 Dec review", ))

    # ---- live state of every record involved (read-only)
    cids = {x for m in moves for x in (m[4], m[5]) if x.isdigit()} | {x for m in merges for x in m[:2] if x.isdigit()}
    cids |= {x[0] for x in archives + renames + domain_fixes} | set(PENDING_IDS)
    live = batch_read("companies", list(cids), ["name", "domain", "num_associated_contacts", "num_associated_deals"])
    cont_ids = [m[2] for m in moves if m[1] == "Contact"]
    deal_ids = [m[2] for m in moves if m[1] == "Deal"]
    c_assoc = assoc_batch("contacts", "companies", cont_ids)
    d_assoc = assoc_batch("deals", "companies", deal_ids)
    st_live = batch_read(STORE, [d[0] for d in deletes], ["store_acronym", "store_name"])
    lname = lambda i: (live.get(i, {}).get("properties", {}).get("name") or cname(i)) if i.isdigit() else i[4:] + " (new)"

    def gone(i):
        return i.isdigit() and (i not in live or live[i]["id"] != i)

    # step 1 create
    for name, src in creates:
        st = "DONE (exists)" if name in CREATED else "WILL RUN"
        add("1 create", "Company", "(new)", "create company", "", f"name '{name}'", src, st, name=name)
    # step 2 domains
    for rid, final, src in domain_fixes:
        add("2 fix domain", "Company", rid, "clear domain", "", f"domain now '{live.get(rid, {}).get('properties', {}).get('domain')}'; {final[:100]}",
            src, "SKIPPED: record not found" if gone(rid) else "WILL RUN", name=lname(rid))
    # step 3 moves
    for kind, obj, rid, label, now_id, tid, why, src in moves:
        cur = (c_assoc if obj == "Contact" else d_assoc).get(rid, [])
        st = "WILL RUN"
        if now_id not in cur:
            st = "SKIPPED: no longer on that company" if cur else "SKIPPED: record has no company now"
        elif tid and tid.isdigit() and gone(tid):
            st = "SKIPPED: target company not found"
        add("3 " + kind, obj, rid, "remove from company" if kind == "remove" else "move to company", tid,
            f"{why}", src, st, name=label, now=now_id, now_name=lname(now_id), target_name=lname(tid) if tid else "")
    # step 4 merges
    seen = set()
    for a, b, why, src in merges:
        if a in seen or a == b:
            continue
        seen.add(a)
        st = "WILL RUN"
        if any(c["id"] == a for c in NEW_CANDIDATES):
            st = "WILL RUN" if next(c for c in NEW_CANDIDATES if c["id"] == a).get("approved") else "NEEDS OK"
        if a in PENDING_IDS or b in PENDING_IDS:
            st = f"SKIPPED: waiting for sales ({PENDING_IDS.get(a) or PENDING_IDS.get(b)})"
        elif unresolved.get(a):
            st = f"SKIPPED: {len(unresolved[a])} contact(s)/deal(s) not resolved yet"
        elif gone(a):
            st = "SKIPPED: already merged / not found"
        elif b.isdigit() and gone(b):
            st = "SKIPPED: target not found"
        p = live.get(a, {}).get("properties", {})
        add("4 merge", "Company", a, "merge into", b, f"{why} | {p.get('num_associated_contacts') or 0} contacts, "
            f"{p.get('num_associated_deals') or 0} deals move with it", src, st, name=lname(a), target_name=lname(b))
    # step 5 archives
    for rid, final, src in archives:
        st = "WILL RUN"
        if rid in PENDING_IDS:
            st = f"SKIPPED: waiting for sales ({PENDING_IDS[rid]})"
        elif unresolved.get(rid):
            st = f"SKIPPED until later: {len(unresolved[rid])} contact(s)/deal(s) still here"
        elif gone(rid):
            st = "SKIPPED: not found"
        add("5 archive", "Company", rid, "archive (empty after moves)", "", "; ".join(unresolved.get(rid, [])[:3]), src, st, name=lname(rid))
    # step 6 renames
    ro = CL.get("rename_overrides", {})
    renames = [(rid, ro[rid], f"name set in review (was suggested '{new}')", src) if rid in ro else (rid, new, why, src)
               for rid, new, why, src in renames]
    for rid, new, why, src in renames:
        st = "WILL RUN"
        if rid in PENDING_IDS:
            st = f"SKIPPED: waiting for sales ({PENDING_IDS[rid]})"
        elif gone(rid):
            st = "SKIPPED: not found (merged?)"
        elif why.startswith("CHECK NAME"):
            st = "NEEDS OK (name)"
        add("6 rename", "Company", rid, "rename", "", f"'{lname(rid)}' -> '{new}' | {why[:110]}", src, st, name=lname(rid), new_name=new)
    # step 7 delete test stores
    for rid, name, src in deletes:
        add("7 archive store", "Store", rid, "archive test store (restorable 90 days)", "", name, src,
            "WILL RUN" if rid in st_live else "SKIPPED: not found", name=name)

    seen_keys, uniq = set(), []
    for a in acts:  # a company can sit on several review rows: keep the first action per (step, record)
        k = (a["step"], a["object"], a["id"], a["target"]) if a["id"] != "(new)" else (a["step"], a.get("name"))
        if a["step"].startswith(("5", "6", "1", "2")) and k in seen_keys:
            continue
        seen_keys.add(k)
        uniq.append(a)
    acts[:] = uniq
    order = {s: i for i, s in enumerate(["1 create", "2 fix domain", "3 move", "3 remove", "4 merge", "5 archive", "6 rename", "7 archive store"])}
    acts.sort(key=lambda a: order[a["step"]])
    for i, a in enumerate(acts, 1):
        a["seq"] = i
    json.dump({"actions": acts, "unresolved": unresolved}, open(f"{out_dir}/cleanup_plan.json", "w"), indent=1)
    write_xlsx(acts, f"{out_dir}/cleanup_dry_run.xlsx")
    c = collections.Counter((a["step"], a["status"].split(":")[0]) for a in acts)
    for k in sorted(c, key=lambda k: (order[k[0]], k[1])):
        print(k, c[k])


def write_xlsx(acts, path):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cleanup dry run"
    hdr = ["Seq", "Step", "Status", "Object", "Record ID", "Name (live)", "Action", "Target ID", "Target name", "Details", "Source", "OK?"]
    ws.append(hdr)
    fills = {"WILL": "E2EFDA", "SKIP": "EEEEEE", "DEFE": "FFF2CC", "NEED": "FCE5CD", "DONE": "DDEBF7"}
    for a in acts:
        ws.append([a["seq"], a["step"], a["status"], a["object"], a["id"], a.get("name", ""), a["action"], a["target"],
                   a.get("target_name", ""), a["detail"], a["source"], ""])
        ws.cell(ws.max_row, 3).fill = PatternFill("solid", fgColor=fills.get(a["status"][:4], "FFFFFF"))
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1240E0")
    for i, w in enumerate([6, 14, 34, 9, 14, 34, 24, 16, 30, 70, 26, 12], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=c.column in (6, 9, 10))
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:L{ws.max_row}"
    wb.save(path)


# ------------------------------------------------------------------ run (writes to HubSpot)
PRIMARY = {"contacts": 1, "deals": 5}  # HUBSPOT_DEFINED "primary company" association type ids
OBJ = {"Contact": "contacts", "Deal": "deals"}


def assoc_types(frm, ids):
    """{id: {company_id: [type dicts]}} via v4 batch read (keeps labels for revert)."""
    out = {}
    ids = sorted(set(ids))
    for i in range(0, len(ids), 100):
        r = call("POST", f"/crm/v4/associations/{frm}/companies/batch/read", {"inputs": [{"id": x} for x in ids[i:i + 100]]})
        for a in r.get("results", []):
            out[str(a["from"]["id"])] = {str(t["toObjectId"]): [{"associationCategory": x["category"], "associationTypeId": x["typeId"]}
                                                               for x in t.get("associationTypes", [])] for t in a.get("to", [])}
    return out


def company_full(ids):
    """Snapshot companies: all properties + associated contact, deal, store and entity ids."""
    ids = sorted(set(ids))
    out = {i: {"properties": x["properties"]} for i, x in batch_read("companies", ids, ALL_COMPANY_PROPS()).items()}
    for to in ("contacts", "deals", STORE, CFG["hubspot"]["entity_object"]):
        for i, lst in assoc_batch("companies", to, list(out)).items():
            out[i].setdefault("associations", {})[to] = lst
    for i in ids:
        out.setdefault(i, {"error": "not found"})
    return out


_ACP = []
def ALL_COMPANY_PROPS():
    if not _ACP:
        _ACP.extend(p["name"] for p in call("GET", "/crm/v3/properties/companies")["results"])
    return _ACP


def run(plan_path, run_id, out_dir, steps="1-7", max_errors=5):
    lo, hi = (int(x) for x in steps.split("-")) if "-" in steps else (int(steps), int(steps))
    acts = [a for a in json.load(open(plan_path))["actions"] if a["status"] == "WILL RUN" and lo <= int(a["step"][0]) <= hi]
    log_path = f"{out_dir}/{run_id}.jsonl"
    done, created = set(), dict(CREATED)
    if os.path.exists(log_path):
        for line in open(log_path):
            e = json.loads(line)
            if e["result"] == "ok":
                done.add(e["seq"])
                if e["action"] == "create":
                    created[e["after"]["name"]] = e["record_id"]
    acts = [a for a in acts if a["seq"] not in done]
    print(f"{len(acts)} actions to run (steps {steps}); {len(done)} already done in this run", flush=True)
    if not acts:
        return

    # snapshot of everything this stage touches
    comp_ids = set()
    for a in acts:
        if a["object"] == "Company" and a["id"].isdigit():
            comp_ids.add(a["id"])
        for k in ("target", "now"):
            if str(a.get(k) or "").isdigit():
                comp_ids.add(str(a[k]))
    rec = {o: [a["id"] for a in acts if a["object"] == O] for O, o in OBJ.items()}
    snap = {"run_id": run_id, "steps": steps, "ts": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
            "companies": company_full(comp_ids),
            "contact_companies": assoc_types("contacts", rec["contacts"]) if rec["contacts"] else {},
            "deal_companies": assoc_types("deals", rec["deals"]) if rec["deals"] else {},
            "stores": batch_read(STORE, [a["id"] for a in acts if a["object"] == "Store"], ["store_acronym", "store_name", "rest_id"])}
    snap_path = f"{out_dir}/{run_id}.snapshot.steps{steps}.{time.strftime('%H%M%S')}.json"
    json.dump(snap, open(snap_path, "w"), indent=1)
    print("snapshot:", snap_path, len(snap["companies"]), "companies", flush=True)

    log = open(log_path, "a")
    errors = 0

    def write(a, action, field, before, after, result, record_id=None):
        e = dict(run_id=run_id, ts=time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()), seq=a["seq"], target="hubspot",
                 object=a["object"], record_id=str(record_id or a["id"]), berry_acronym="", field=field, action=action,
                 before=before, after=after, reason=f"{a['step']} | {a['source']} | {a['detail'][:200]}", result=result)
        log.write(json.dumps(e, ensure_ascii=False) + "\n")
        log.flush()

    def resolve(t):
        if t.startswith("NEW:"):
            if t[4:] not in created:
                raise RuntimeError(f"new company '{t[4:]}' not created yet")
            return created[t[4:]]
        return t

    def current(cid):
        """A merge gives the result a NEW id; old ids redirect. Return the live id of a company."""
        return str(call("GET", f"/crm/v3/objects/companies/{cid}?properties=name")["id"])

    for a in acts:
        step = a["step"]
        try:
            if step == "1 create":
                r = call("POST", "/crm/v3/objects/companies", {"properties": {"name": a["name"]}})
                created[a["name"]] = r["id"]
                write(a, "create", "", None, {"name": a["name"]}, "ok", r["id"])
            elif step == "2 fix domain":
                cur = call("GET", f"/crm/v3/objects/companies/{a['id']}?properties=domain")["properties"].get("domain")
                call("PATCH", f"/crm/v3/objects/companies/{a['id']}", {"properties": {"domain": ""}})
                write(a, "update", "domain", cur, "", "ok")
            elif step in ("3 move", "3 remove"):
                o = OBJ[a["object"]]
                src = a["now"]
                cur = (snap["contact_companies"] if o == "contacts" else snap["deal_companies"]).get(a["id"], {})
                if src not in cur:
                    write(a, "skip", "company association", sorted(cur), None, "skipped: no longer on source company")
                    continue
                before = {"source": src, "source_types": cur[src]}
                if step == "3 move":
                    tgt = resolve(a["target"])
                    before["target"] = tgt
                    before["target_types"] = cur.get(tgt, [])
                    call("PUT", f"/crm/v4/objects/{o}/{a['id']}/associations/default/companies/{tgt}")
                    if any(t["associationTypeId"] == PRIMARY[o] for t in cur[src]):
                        call("PUT", f"/crm/v4/objects/{o}/{a['id']}/associations/companies/{tgt}",
                             [{"associationCategory": "HUBSPOT_DEFINED", "associationTypeId": PRIMARY[o]}])
                call("DELETE", f"/crm/v4/objects/{o}/{a['id']}/associations/companies/{src}")
                after = {"source": None}
                if step == "3 move":
                    after["target"] = before["target"]
                write(a, "move association" if step == "3 move" else "remove association", "company association", before, after, "ok")
            elif step == "4 merge":
                tgt, src = current(resolve(a["target"])), current(a["id"])
                if tgt == src:
                    write(a, "skip", "company", None, {"live_id": tgt}, "skipped: already the same company")
                    continue
                r = call("POST", "/crm/v3/objects/companies/merge", {"primaryObjectId": tgt, "objectIdToMerge": src})
                write(a, "merge", "company", {"merged_id": a["id"], "merged_live_id": src, "name": a.get("name"),
                                              "snapshot": snap_path},
                      {"survivor_id": a["target"], "survivor_live_id_before": tgt, "new_id": str(r.get("id", ""))}, "ok")
            elif step == "5 archive":
                call("DELETE", f"/crm/v3/objects/companies/{current(a['id'])}")
                write(a, "archive", "company", {"name": a.get("name"), "snapshot": snap_path}, "archived", "ok")
            elif step == "6 rename":
                r = call("GET", f"/crm/v3/objects/companies/{a['id']}?properties=name")
                live, cur = str(r["id"]), r["properties"].get("name")
                call("PATCH", f"/crm/v3/objects/companies/{live}", {"properties": {"name": a["new_name"]}})
                write(a, "update", "name", cur, a["new_name"], "ok", live)
            elif step == "7 archive store":
                call("DELETE", f"/crm/v3/objects/{STORE}/{a['id']}")
                write(a, "archive", "store", {"name": a.get("name"), "snapshot": snap_path}, "archived", "ok")
        except Exception as ex:
            errors += 1
            write(a, a["action"], "", None, None, f"error: {str(ex)[:300]}")
            print("ERROR", a["seq"], a["step"], a["id"], str(ex)[:200], flush=True)
            if errors >= max_errors:
                print(f"stopped after {errors} errors", flush=True)
                break
        time.sleep(0.08)
        if a["seq"] % 100 == 0:
            print("..", a["seq"], flush=True)
    log.close()
    res = collections.Counter(json.loads(l)["result"].split(":")[0] for l in open(log_path))
    print("log:", log_path, dict(res), "created:", created, flush=True)


if __name__ == "__main__":
    if len(sys.argv) == 6 and sys.argv[1] == "plan":
        plan(*sys.argv[2:6])
    elif len(sys.argv) >= 5 and sys.argv[1] == "run":
        kw = dict(a.lstrip("-").split("=", 1) for a in sys.argv[5:])
        run(sys.argv[2], sys.argv[3], sys.argv[4], kw.get("steps", "1-7"), int(kw.get("max-errors", 5)))
    else:
        sys.exit(__doc__)
