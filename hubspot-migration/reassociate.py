"""Plan (no writes): where each contact / deal of a mixed-up company should go.

Usage: python3 reassociate.py <v2 data folder> <messy_companies.json> <out.xlsx>
Rules, first hit wins:
  1. email is a POC / escalation email of a store in the sheet  -> that store's group company
  2. store-number email (hopemills11701@zaxbys.com) or deal name with a store number -> that store's group company
  3. contact name = the person in a group label ("ZB - Ahmed Alsheikh")          -> that group company
  4. email domain = domain of one other (clean) company                          -> that company
  5. deal name contains a sheet entity name ("ZB: MFAC LLC| ...")                -> that entity's group company
  6. corporate email (@zaxbys.com, @zaxbysfranchising.com, @culvers.com), no store -> the brand's corporate company
  7. nothing found -> stays where it is; team decides
"""
import collections, contextlib, io, json, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
sys.path.insert(0, __import__("os").path.dirname(__file__))
import audit

ISP = {"twcbc.com", "sc.twcbc.com", "comcastbiz.net", "culversco.comcastbiz.net", "att.net", "bellsouth.net", "charter.net",
       "spectrum.net", "verizon.net", "windstream.net", "frontier.com", "earthlink.net"}
# domains whose company has no domain set in HubSpot (from Tim's notes / store data)
DOMAIN_HINTS = {"jaszportal.com": "57248652061", "hooverfoods.com": "37885681477", "saganigroup.com": "43848427011",
                "thesaganigroup.com": "43848427011"}
CORPORATE = {"zaxbys.store": ("16824621973", "Zaxby's Franchising"), "zaxbys.com": ("16824621973", "Zaxby's Franchising"), "zaxbysfranchising.com": ("16824621973", "Zaxby's Franchising"),
             "culvers.com": ("57247864671", "Culver Franchising System LLC")}
LABEL = {"30629871981": "Zaxbys (mixed)", "60381049375": "Zaxbys (mixed)", "57673905449": "Zaxbys (mixed)",
         "57248721751": "Zaxbys (mixed, 535 contacts)", "30658380828": "Zaxbys (mixed, MFAC deals)", "58100627872": "Zaxbys (mixed)"}


def main(folder, messy_path, out):
    cap = {}
    audit.write_xlsx = lambda rows, *a, **k: cap.update(rows=rows)
    with contextlib.redirect_stdout(io.StringIO()):
        audit.main(f"{folder}/sheet_values.json", f"{folder}/sheet_format.json", f"{folder}/hubspot_snapshot.json",
                   f"{folder}/ai_suggestions.json", "/dev/null")
    snap = json.load(open(f"{folder}/hubspot_snapshot.json"))
    comp = {c["id"]: c["properties"] for c in snap["companies"]}
    messy = json.load(open(messy_path))
    cname = lambda i: (comp.get(i, {}).get("name") or f"(no name; {comp.get(i, {}).get('domain')})").strip()

    def target(r):
        if r.company_id:
            return r.company_id, cname(r.company_id)
        m = re.match(r"CREATE '(.*)' \|", r.company_match or "")
        return "NEW", m.group(1) if m else r.g("G")

    rows = [r for r in cap["rows"] if r.action != "SKIP"]
    by_email, by_num, by_person, by_entity = {}, collections.defaultdict(list), {}, {}
    for r in rows:
        t = target(r)
        for L in ("O", "Q"):
            for em in audit.emails_in(r.g(L)):
                by_email.setdefault(em.lower(), (t, r))
        m = re.search(r"_0*([0-9][0-9a-z]*)$", r.g("H").lower())
        if m:
            by_num[m.group(1)].append((t, r))
        pn = audit.person_from_label(r.g("G"))
        if pn:
            by_person.setdefault(f"{pn[0]} {pn[1]}".lower(), (t, r))
        if r.g("F") and len(audit.norm(r.g("F"))) > 3:
            by_entity.setdefault(audit.norm(r.g("F")), (t, r))
    by_domain = collections.defaultdict(set)
    for i, p in comp.items():
        if p.get("domain") and i not in messy:
            by_domain[p["domain"].lower().removeprefix("www.")].add(i)

    def store_num(text):
        hits = []
        for m in re.finditer(r"(?:_|[a-z])0*([0-9]{3,}[0-9a-z]*)\b", text.lower()):
            hits += by_num.get(m.group(1), [])
        return hits

    out_rows = []
    for cid, d in messy.items():
        for c in d["contacts"]:
            p = c["properties"]
            em = (p.get("email") or "").lower()
            dom = em.split("@")[-1] if "@" in em else ""
            name = " ".join(x for x in (p.get("firstname"), p.get("lastname")) if x)
            t, how, ev = None, "", ""
            if em in by_email:
                (t, r), how = by_email[em], "1. POC / escalation email of a store"
                ev = f"{r.g('C')} ({r.g('G') or r.g('F')})"
            if not t and "@" in em:
                h = store_num(em.split("@")[0])
                if len({x[0] for x in h}) == 1:
                    t, how, ev = h[0][0], "2. store number in the email", f"{h[0][1].g('C')} {h[0][1].g('H')}"
            if not t and name.lower() in by_person:
                (t, r), how, ev = by_person[name.lower()], "3. contact is the person in the group label", r.g("G")
            if not t and dom and dom not in audit.FREE_MAIL and dom not in CORPORATE and dom not in ISP:
                ids = {DOMAIN_HINTS[dom]} if dom in DOMAIN_HINTS else by_domain.get(dom, set())
                if len(ids) == 1:
                    i = next(iter(ids))
                    t, how, ev = (i, cname(i)), "4. email domain = company domain", dom
            if not t and dom in CORPORATE:
                t, how, ev = CORPORATE[dom], "6. corporate email / store mailbox of a store not in the sheet", dom
            out_rows.append(["Contact", c["id"], em, name, p.get("jobtitle") or "", cid, LABEL.get(cid, cname(cid)),
                             len(c.get("company_ids", [])), t, how, ev])
        for x in d["deals"]:
            dn = x["properties"].get("dealname") or ""
            t, how, ev = None, "", ""
            h = store_num(dn)
            ts = {y[0][1] for y in h}
            if len(ts) == 1:
                t, how, ev = h[0][0], "2. store number in the deal name", ", ".join(sorted({y[1].g("C") for y in h}))
            elif len(ts) > 1:
                how, ev = "split: stores of different groups", "; ".join(f"{y[1].g('C')} -> {y[0][1]}" for y in h)
            if not t and not how:
                for en, (tt, r) in by_entity.items():
                    if re.search(rf"\b{re.escape(en)}\b", audit.norm(dn)):
                        t, how, ev = tt, "5. entity name in the deal name", r.g("F")
                        break
            out_rows.append(["Deal", x["id"], dn, "", "", cid, LABEL.get(cid, cname(cid)), "", t, how, ev])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Contact Re-association"
    ws.append(["Object", "Record ID", "Email / Deal name", "Name", "Job title", "Now in company ID", "Now in company",
               "# companies of contact", "Move to company", "Move to company ID", "How we know", "Evidence", "Team check"])
    for c in ws[1]:
        c.fill, c.font = PatternFill("solid", fgColor="1F4E78"), Font(color="FFFFFF", bold=True)
    stats = collections.Counter()
    for o, rid, em, nm, jt, cid, cl, nco, t, how, ev in out_rows:
        if t and t[0] == cid:
            mv, mid = "(stays: already the right company)", cid
        elif t:
            mv, mid = t[1], t[0] if t[0] != "NEW" else "NEW (created by import)"
        else:
            mv, mid, how = "?? team decides (stays for now)", "", how or "7. nothing found"
        stats[how.split(".")[0] if how[:1].isdigit() else how] += 1
        ws.append([o, rid, em, nm, jt, cid, cl, nco, mv, mid, how, ev, ""])
        if not t:
            ws.cell(ws.max_row, 9).fill = PatternFill("solid", fgColor="FFF2CC")
        ws.cell(ws.max_row, 13).fill = PatternFill("solid", fgColor="E2EFDA")
    for i, w in enumerate([8, 14, 40, 22, 26, 14, 26, 10, 34, 22, 36, 36, 24], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:M{ws.max_row}"
    wb.save(out)
    print(len(out_rows), dict(stats))
    print(collections.Counter(r[8][1] if r[8] else "??" for r in out_rows).most_common(25))


if __name__ == "__main__":
    main(*sys.argv[1:4])
