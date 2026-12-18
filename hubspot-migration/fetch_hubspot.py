"""Snapshot the HubSpot records the audit matches against (read-only).

Usage: python3 fetch_hubspot.py <source_values.json> <out_dir>
Auth: the environment's proxy injects the HubSpot token for api.hubapi.com.
"""
import json, re, sys, time, urllib.request, urllib.error

API = "https://api.hubapi.com"
STORE, ENTITY = "2-69802933", "2-69802926"


def call(method, path, body=None):
    for attempt in range(6):
        req = urllib.request.Request(API + path, method=method,
                                     data=json.dumps(body).encode() if body is not None else None,
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503) and attempt < 5:
                time.sleep(2 ** attempt); continue
            raise RuntimeError(f"{method} {path}: {e.code} {e.read()[:300]}")


def list_all(obj, props, assoc=()):
    out, after = [], None
    while True:
        q = f"/crm/v3/objects/{obj}?limit=100&archived=false&properties={','.join(props)}"
        if assoc: q += "&associations=" + ",".join(assoc)
        if after: q += f"&after={after}"
        d = call("GET", q)
        out += d["results"]
        after = d.get("paging", {}).get("next", {}).get("after")
        if not after: return out


def batch(path, inputs, extra, size=100):
    out = []
    for i in range(0, len(inputs), size):
        d = call("POST", path, {"inputs": inputs[i:i + size], **extra})
        out += d.get("results", [])
    return out


def main(src, outdir):
    rows = json.load(open(src))["values"]
    emails = set()
    for r in rows:
        for idx in (14, 16):  # POC Email (O), Escalation Email (Q)
            if idx < len(r):
                emails |= {e.lower() for e in re.findall(r"[\w.+'-]+@[\w-]+(?:\.[\w-]+)+", r[idx])}
    snap = {}
    snap["stores"] = list_all(STORE, ["rest_id", "store_acronym", "store_name", "brand", "national_store_number",
                                      "entity_name", "parent_company_name", "berry_parent_company_name",
                                      "store_address", "hs_createdate"], ("companies", ENTITY, "contacts"))
    snap["entities"] = list_all(ENTITY, ["entity_name", "parent_company_name", "brands", "hs_createdate"],
                                ("companies", STORE))
    snap["companies"] = list_all("companies", ["name", "domain", "lifecyclestage", "createdate",
                                               "hs_parent_company_id", "num_associated_contacts", "trade_names"])
    contacts = batch("/crm/v3/objects/contacts/batch/read", [{"id": e} for e in sorted(emails)],
                     {"idProperty": "email", "properties": ["email", "firstname", "lastname", "associatedcompanyid",
                                                            "hs_additional_emails"]})
    ids = [{"id": c["id"]} for c in contacts]
    assoc = batch("/crm/v4/associations/contacts/companies/batch/read", ids, {})
    amap = {a["from"]["id"]: [t["toObjectId"] for t in a.get("to", [])] for a in assoc}
    for c in contacts:
        c["company_ids"] = [str(x) for x in amap.get(c["id"], [])]
    snap["contacts"] = contacts
    snap["source_email_count"] = len(emails)
    sys.path.insert(0, __import__("os").path.dirname(__file__))
    from audit import person_from_label
    owners = {}
    labels = sorted({r[6].strip() for r in rows if len(r) > 6 and r[6].strip()})
    for g in labels:
        pn = person_from_label(g)
        if not pn:
            continue
        d = call("POST", "/crm/v3/objects/contacts/search", {"limit": 10, "properties": ["email", "firstname", "lastname"],
                 "filterGroups": [{"filters": [{"propertyName": "firstname", "operator": "EQ", "value": pn[0]},
                                               {"propertyName": "lastname", "operator": "EQ", "value": pn[1]}]}]})
        res = d.get("results", [])
        if res:
            a = batch("/crm/v4/associations/contacts/companies/batch/read", [{"id": c["id"]} for c in res], {})
            am = {x["from"]["id"]: [str(t["toObjectId"]) for t in x.get("to", [])] for x in a}
            for c in res:
                c["company_ids"] = am.get(c["id"], [])
            owners[g] = res
        time.sleep(0.15)
    snap["owner_contacts"] = owners
    snap["store_properties"] = call("GET", f"/crm/v3/properties/{STORE}")["results"]
    json.dump(snap, open(f"{outdir}/hubspot_snapshot.json", "w"))
    print({k: len(v) if isinstance(v, list) else v for k, v in snap.items()})


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
