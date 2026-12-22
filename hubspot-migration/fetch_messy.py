"""Read-only: fetch contacts and deals of the companies the team marked as 'mess', for re-association.

Usage: python3 fetch_messy.py <outdir> <company id> [<company id> ...]  ->  <outdir>/messy_companies.json
"""
import json, sys, time, urllib.request

API = "https://api.hubapi.com"


def call(method, path, body=None):
    for attempt in range(5):
        req = urllib.request.Request(API + path, method=method, data=json.dumps(body).encode() if body else None,
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code == 429 or e.code >= 500:
                time.sleep(2 ** attempt)
                continue
            raise
    raise RuntimeError(path)


def assoc(cid, to):
    out, after = [], None
    while True:
        r = call("GET", f"/crm/v4/objects/companies/{cid}/associations/{to}?limit=500" + (f"&after={after}" if after else ""))
        out += [str(x["toObjectId"]) for x in r.get("results", [])]
        after = r.get("paging", {}).get("next", {}).get("after")
        if not after:
            return out


def batch_read(obj, ids, props, assocs=()):
    res = []
    for i in range(0, len(ids), 100):
        r = call("POST", f"/crm/v3/objects/{obj}/batch/read",
                 {"inputs": [{"id": x} for x in ids[i:i + 100]], "properties": props})
        res += r["results"]
    return res


def main(outdir, cids):
    data = {}
    for cid in cids:
        con = assoc(cid, "contacts")
        deals = assoc(cid, "deals")
        contacts = batch_read("contacts", con, ["email", "firstname", "lastname", "company", "jobtitle", "associatedcompanyid"])
        for c in contacts:  # all companies of each contact
            c["company_ids"] = [str(x["toObjectId"]) for x in call("GET", f"/crm/v4/objects/contacts/{c['id']}/associations/companies?limit=100").get("results", [])]
        data[cid] = {"contacts": contacts,
                     "deals": batch_read("deals", deals, ["dealname", "dealstage", "amount", "closedate"])}
        print(cid, len(contacts), "contacts", len(deals), "deals", flush=True)
    json.dump(data, open(f"{outdir}/messy_companies.json", "w"), indent=1)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2:])
