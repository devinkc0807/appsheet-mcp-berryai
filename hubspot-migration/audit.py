"""Pre-import audit: BerryBoard Config "Berry AI Stores Information" -> HubSpot Stores.

Read-only. Builds an .xlsx for the team to review; nothing is written to HubSpot.

Usage:
  python3 audit.py <source_values.json> <source_format.json> <hubspot_snapshot.json> <ai_suggestions.json|-> <out.xlsx>

source_values.json  : Sheets values.get of 'Berry AI Stores Information'!A4:DP<last>
source_format.json  : Sheets spreadsheets.get (grid data) of the same range, fields
                      userEnteredFormat.textFormat.strikethrough, textFormatRuns, hyperlink, chipRuns
hubspot_snapshot.json: output of fetch_hubspot.py
"""
import collections, datetime, difflib, json, re, sys, urllib.parse

FIRST_ROW = 4  # sheet row of values[0]

HEADERS = None  # filled from source header row (row 3) constant below


def col_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def col_letter(i):
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


# ---------------------------------------------------------------- field map
# letter -> (hubspot property, type, extra)
FIELDS = {
    "B": ("country", "enum", {"USA": "US", "TW": "TW", "Mexico": "MX"}),
    "C": ("store_acronym", "key", None),
    "E": ("brand", "enum", None),
    "F": ("entity_name", "text", None),
    "G": ("berry_parent_company_name", "text", None),
    "H": ("national_store_number", "text", None),  # also rest_id
    "I": ("store_name", "text", None),
    "J": ("google_maps_link", "url", None),
    "K": ("store_address", "text", None),
    "L": ("store_opening_type", "enum", None),
    "N": ("primary_contact_name", "text", None),
    "O": ("primary_contact_email", "email", None),
    "P": ("escalation_contact_name", "text", None),
    "Q": ("escalation_contact_email", "email", None),
    "S": ("state", "state", None),
    "T": ("sales_order_signed_date", "date", None),
    "U": ("has_dt_timer", "bool", None),
    "V": ("drive_thru_timer_segments", "enum", None),
    "W": ("drive_thru_lane_layout_code", "text", None),
    "AA": ("purchased_line_busting", "bool", None),
    "AB": ("purchased_pull_forward", "bool", None),
    "AC": ("purchased_curbside_tracking", "bool", None),
    "AD": ("purchased_escape_door_tracking", "bool", None),
    "AE": ("purchased_counter_timer", "bool", None),
    "AG": ("purchased_security_camera", "bool", None),
    "AH": ("purchased_loss_prevention", "bool", None),
    "AJ": ("drive_thru_average_ticket_price_lost_per_car_usd", "number", None),
    "AK": ("counter_average_ticket_price_lost_per_guest_usd", "number", None),
    "AO": ("iana_timezone", "enum", {"America/Kentucky/Louisville": "America/New_York", "America/Boise": "America/Denver",
                                     "America/Tijuana": "America/Los_Angeles"}),
    "AS": ("business_hours_monday", "text", None),
    "AT": ("business_hours_tuesday", "text", None),
    "AU": ("business_hours_wednesday", "text", None),
    "AV": ("business_hours_thursday", "text", None),
    "AW": ("business_hours_friday", "text", None),
    "AX": ("business_hours_saturday", "text", None),
    "AY": ("business_hours_sunday", "text", None),
    "BA": ("drive_thru_cameras_installed_count", "number", None),
    "BB": ("counter_cameras_installed_count", "number", None),
    "BC": ("hardware_used", "text", None),
    "BE": ("site_survey_date", "date", None),
    "BF": ("site_survey_time", "text", None),
    "BG": ("site_survey_calendar_event", "text", None),
    "BH": ("expected_installation_date", "date", None),
    "BI": ("actual_installation_date", "date", None),
    "BJ": ("installation_calendar_event", "text", None),
    "BK": ("installation_vendor", "enum", {"Zutek/Marathon": None, "WS (Self) -> OnePoint": "OnePoint",
                                           "WS (Self)": "Self", "Honorbuilt": "HonorBuilt",
                                           "Self Install": "Self", "Self-install": "Self", "Self-Install": "Self",
                                           "Zitek": "Zutek"}),
    "BL": ("installation_work_order_number", "text", None),
    "BM": ("site_survey_invoice_number", "text", None),
    "BN": ("installation_invoice_number", "text", None),
    "BO": ("installation_technician_name", "text", None),
    "BP": ("installation_deliverables", "text", None),
    "BX": ("dt_early_pickup_window_go_live_date", "date", None),
    "BY": ("dt_timer_go_live_date", "date", None),
    "BZ": ("dt_line_busting_go_live_date", "date", None),
    "CA": ("counter_timer_go_live_date", "date", None),
    "CF": ("license_status_dt_timer", "enum", None),
    "CI": ("counter_timer_churn_date", "date", None),
    "CJ": ("counter_timer_service_shutdown_date", "date", None),
    "CK": ("dt_timer_churn_date", "date", None),
    "CL": ("dt_timer_service_shutdown_date", "date", None),
    "CM": ("security_camera_churn_date", "date", None),
    "CN": ("security_camera_service_shutdown_date", "date", None),
    "CO": ("loss_prevention_churn_date", "date", None),
    "CP": ("loss_prevention_service_shutdown_date", "date", None),
    "CR": ("pm_ready_date", "date", None),
    "CS": ("jira_issue_key", "text", None),
    "CT": ("installation_guide_link", "url", None),
    "CU": ("hardware_order_link", "url", None),
    "CV": ("tracking_number", "text", None),
    "CW": ("hardware_delivery_eta", "date", None),
    "CX": ("number_of_berrys_security_cameras", "number", None),
    "DA": ("store_transfer_store_end_date", "date", None),
    "DB": ("store_transfer_new_store_acronym", "text", None),
    "DC": ("purchased_ai_loss_prevention", "bool", None),
    "DG": ("install_preference", "enum", None),
    "DH": ("number_of_monitors_purchased", "number", None),
    "DJ": ("purchased_3pd", "bool", None),
    "DL": ("number_of_existing_security_cameras", "number", None),
    "DM": ("total_exterior_security_cameras", "number", None),
    "DN": ("total_interior_security_cameras", "number", None),
    "DO": ("number_of_walk_in_cooler_or_freezer_security_cameras", "number", None),
}

EMPTY = {"", "-", "N/A", "NA", "n/a", "na", "None", "none", "--"}

US_STATES = {
    "alabama": "AL", "alaska": "AK", "arizona": "AZ", "arkansas": "AR", "california": "CA", "colorado": "CO",
    "connecticut": "CT", "delaware": "DE", "florida": "FL", "georgia": "GA", "hawaii": "HI", "idaho": "ID",
    "illinois": "IL", "indiana": "IN", "iowa": "IA", "kansas": "KS", "kentucky": "KY", "louisiana": "LA",
    "maine": "ME", "maryland": "MD", "massachusetts": "MA", "michigan": "MI", "minnesota": "MN",
    "mississippi": "MS", "missouri": "MO", "montana": "MT", "nebraska": "NE", "nevada": "NV",
    "new hampshire": "NH", "new jersey": "NJ", "new mexico": "NM", "new york": "NY", "north carolina": "NC",
    "north dakota": "ND", "ohio": "OH", "oklahoma": "OK", "oregon": "OR", "pennsylvania": "PA",
    "rhode island": "RI", "south carolina": "SC", "south dakota": "SD", "tennessee": "TN", "texas": "TX",
    "utah": "UT", "vermont": "VT", "virginia": "VA", "washington": "WA", "west virginia": "WV",
    "wisconsin": "WI", "wyoming": "WY", "district of columbia": "DC",
}
STATE_CODES = set(US_STATES.values())

FREE_MAIL = {"gmail.com", "yahoo.com", "outlook.com", "hotmail.com", "aol.com", "icloud.com", "live.com",
             "msn.com", "comcast.net", "att.net", "me.com", "ymail.com", "protonmail.com", "bellsouth.net",
             "charter.net", "sbcglobal.net", "verizon.net", "cox.net", "mac.com", "rocketmail.com",
             "googlemail.com", "earthlink.net", "frontier.com", "windstream.net", "q.com", "mail.com"}
# Franchisor / brand-corporate domains: shared by many franchisee groups, never a company key.
FRANCHISOR_DOMAINS = {"zaxbys.com", "1788chicken.com", "culvers.com", "chick-fil-a.com", "cfacorp.com",
                      "littlecaesars.com", "lcecorp.com", "mcd.com", "us.mcd.com", "mcdonalds.com", "bk.com",
                      "rbi.com", "wendys.com", "dunkinbrands.com", "inspirebrands.com", "berry-ai.com",
                      "berryai.com", "hueymagoos.com", "zaxbysfranchising.com"}
BRAND_WORDS = {"zaxbys", "zaxby", "culvers", "culver", "franchising", "franchise", "system", "systems",
               "little", "caesars", "chickfila", "chick", "fil", "a", "cfa", "mcdonalds", "burger", "king",
               "wendys", "corporate", "corp", "hq", "huey", "magoos", "dunkin", "brands", "inc", "llc", "the",
               "fsrg", "chicken", "fingers", "buffalo", "wings"}
BRAND_KEYWORDS = {"Zaxby's": ["zaxby"], "Culver's": ["culver"], "Little Caesars": ["little caesar"],
                  "Portillos": ["portillo"], "Wendy's": ["wendy"], "Dairi-O": ["dairi"],
                  "Burger King": ["burger king"], "Scooter's Coffee": ["scooter"], "Five Guys": ["five guys"],
                  "Chick-Fil-A": ["chick-fil-a", "chick fil a"], "Taco Casa": ["taco casa"],
                  "McDonald's": ["mcdonald"], "Dunkin": ["dunkin"], "El Pollo Loco": ["pollo loco"],
                  "Carl's Jr": ["carl"], "7 Brew": ["7 brew"], "Huey Magoo's": ["huey magoo"]}

LEGAL = r"\b(llc|l l c|inc|incorporated|co|corp|corporation|ltd|limited|company|the|dba|pllc|lp|llp)\b"
PREFIX = r"^(zb|hm|cv|cfa|lc|zaxbys|zaxby|culvers|culver)\s*[-–:]\s*"


def norm(name):
    n = (name or "").lower().replace("&", " and ").replace("’", "'")
    n = re.sub(r"[^a-z0-9 ]", " ", n.replace("'", ""))
    n = re.sub(LEGAL, " ", n)
    return " ".join(n.split())


def norm_loose(name):
    n = (name or "").lower().replace("’", "'").replace("'", "")
    n = re.sub(PREFIX, "", n.strip())
    n = norm(n)
    n = re.sub(r"\b(group|holdings|holding|enterprises|enterprise|management|mgmt|restaurants|restaurant|"
               r"foods|food|hospitality|ventures|partners|operations)\b", " ", n)
    return " ".join(n.split())


PLACEHOLDER_PARENTS = {"", "zaxby's (zb)", "zaxbys (zb)", "zaxby's", "culver's", "n/a", "-"}


def is_placeholder_parent(g):
    g = g.strip().lower().replace("’", "'")
    return g in PLACEHOLDER_PARENTS or bool(re.fullmatch(r"[\d\s_\-]+", g))


def person_from_label(g):
    """'ZB - Chris Andrews' / 'Zaxbys - Taylor Perry' / 'Guy Hollis Group' -> ('Chris', 'Andrews')."""
    g = g.strip().replace("’", "'")
    m = re.match(r"^(?:ZB|HM|CV|Zaxby'?s|Culver'?s)\s*[-–:]\s*(.+)$", g, re.I)
    if m:
        name = m.group(1)
    else:
        m = re.match(r"^(.+?)\s+Group$", g)
        if not m:
            return None
        name = m.group(1)
    parts = [x for x in re.split(r"\s+", name.strip()) if not re.fullmatch(r"[A-Z]\.?", x)]
    if len(parts) != 2 or not all(re.fullmatch(r"[A-Za-z][A-Za-z'.-]+", x) for x in parts):
        return None
    return parts[0], parts[1]


def emails_in(s):
    return [e.lower() for e in re.findall(r"[\w.+'-]+@[\w-]+(?:\.[\w-]+)+", s or "")]


def domain_of(e):
    return e.split("@", 1)[1].lower()


def is_empty(v):
    return v.strip() in EMPTY


def rest_id_of(nsn):
    """Rest ID = National Store Number without leading zeros when it is a plain number ('0568' -> '568')."""
    s = nsn.strip()
    return (s.lstrip("0") or "0") if s.isdigit() else s


# Companies the team must confirm before any store is linked to them: normalized name -> reason
CONFIRM_COMPANIES = {}

# Parent group (normalized col G) -> (HubSpot company id, why). Proposed fixes for known mis-matches.
COMPANY_OVERRIDES = {
    "credit to ctc alabama": ("22307476763",
                              "HubSpot company 'Zaxbys' [22307476763] has domain 1788chicken.com and 144 contacts, incl. "
                              "this group's POCs: it is really the 1788 Chicken / Credit to CTC group, misnamed. "
                              "Rename it to '1788 Chicken' and merge '1788 Chicken' [30660696464] into it."),
}

# Tim's review of the HubSpot Cleanup tab (22 Dec): which company each group really belongs to.
# Value "NEW:<name>" = create a new company (do not use the record the matcher found).
TIM_GROUP_OVERRIDES = {
    "zaxbys chris moore": ("30632000875", "Tim: Zelmo Pie (ZBCM entity) belongs to Guernsey Holdings."),
    "zb ahmed alsheikh": ("NEW:Ahmed Alsheikh Group", "Tim: Ahmed Alsheikh (ZBAL) is not Skye Foods (Michael Richter); own parent company."),
    "zb dawn sellers": ("57248652061", "Tim: Folkston JRCAMP and Hazelhurst JR Camp go into The JASZ Group Inc."),
    "zb adam feasel": ("60187695232", "Tim: Adam Feasel's entities belong to zaxbysfl.com, not ZZZ East (a mixed record)."),
    "zb brad haller": ("57020845180", "Tim: Axiom Hosts, LLC is Brad Haller's company, not Farris & Associates."),
    "culvers franchising system": ("57247864671", "Tim: not bowebusinessgroup.com. Linked to Culver's corporate (Culver Franchising System LLC)."),
    "joe mccarty group": ("54967405686", "Tim: 'Culvers' [54967405686] is Steel City Eateries (this group's entity); rename it."),
    "culvers powell": ("NEW:Culvers Powell", "Tim: culversmarshfield.com is a mixed record; do not use it."),
    "jim wolfer group": ("NEW:Jim Wolfer Group", "Tim: culversmarshfield.com is a mixed record; do not use it."),
    # Team review of Parent Company Mapping (23 Dec)
    "zb sam mahalingam": ("36570325647", "Team: NC Chicks III merges into NC Chicks V; link to the surviving record."),
    "code five enterprises": ("30632000875", "Team: POC is Chris Moore, same as ZBCM -> Guernsey Holdings."),
    "1zaxaz": ("NEW:1ZAXAZ LLC", "Team: POC @zaxbysaz.com (AZ), not ZZZ East."),
    "david thomas group": ("NEW:David Thomas Group", "Team: Champlain Farms is an unrelated owner-name match."),
    "zb adam faust": ("NEW:Adam Faust Group", "Team: GCT is an unrelated real estate firm (owner-name match)."),
}

# Planned cleanup merges (HubSpot Cleanup tab, col J): merged company id -> company that remains. See cleanup_plan.py.
_mm = __import__("os").path.join(__import__("os").path.dirname(__file__), "merge_map.json")
MERGE_SURVIVOR = json.load(open(_mm)) if __import__("os").path.exists(_mm) else {}

# Team (23 Dec): the 19 "Culver's Franchising System" stores are split per store. Only 4 are corporate.
ROW_GROUP_SPLIT = {
    **{a: ("57247864671", "Team: corporate store -> Culver Franchising System LLC.") for a in ("CV1", "CV10", "CV14", "CV18")},
    **{a: ("36250514749", "Team: POC @bowebusinessgroup.com -> Bowe Business Group.") for a in ("CV2", "CV4", "CV17")},
    "CV19": ("39119680588", "Team: POC @unionpacificholdings.com -> Union Pacific Holdings."),
    "CV6": ("36257588998", "Team: POC @meyerfoodsmc.com -> Meyer Foods Group."),
    "CV5": ("36253845417", "Team: POC @mphdining.com -> MPH Group (KCMO3)."),
    "CV9": ("36258456403", "Team: POC @teamculvers.com."),
    **{a: ("NEW:", "Team: franchisee with no group in HubSpot -> new company named after its entity.")
       for a in ("CV3", "CV7", "CV8", "CV11", "CV12", "CV13", "CV15", "CV16")},
}

# Store acronym -> (state, why): states filled by AI where the sheet has none.
# Team answers (Team Review tab, Devin + James, 21 Dec). Re-applied on every run so they are never lost.
DECISION_ANSWERS = {
    "Q1": "Agree with proposal",
    "Q2": "Import all the stores. But please provide the list for all the non-active stores, Tim will update the licence status after import.",
    "Q3": "Import all but exclude the TW stores. There shoud not have the store without region info (TIm already filled in).",
}
EXCLUDE_REGIONS = {"TW"}  # Q3
# acronym -> (answer as written by the team, {column letter: new value})
ROW_ANSWERS = {
    **{a: (a, {"H": a}) for a in ("SPD1", "RFB1", "WKW1", "WKP1", "WS3", "WS4", "WS5", "WS6", "WS7", "WS8", "WS9",
                                  "DCJ1", "SPL3", "SD1", "LC1", "SPL62", "FGHP1", "FGHP2")},
    "ZB97": ("ZB97 should be Athens_001055", {"H": "Athens_001055"}),
    "ZB151": ("ZB97 should be Athens_001055", {}),
    "ZBME5": ("ZBME5 was transferred to ZBSJ14, Berryboard Config not updated yet", {"CF": "Store Transfer", "DB": "ZBSJ14"}),
    "ZBSJ14": ("ZBME5 was transferred to ZBSJ14, Berryboard Config not updated yet", {}),
    "PO11": ("Use address TX", {"S": "TX"}),
    **{a: ("yes", {}) for a in ("ZB147", "ZB148", "ZB149", "ZB150")},
    "ZBMR7": ("updated. https://maps.app.goo.gl/TcKSTG4VfLrEzk97A", {}),
    "CVCB7": ("updated. https://maps.app.goo.gl/etEm1Tm8d5yuUMW56", {}),
    "CVUI2": ("updated. https://maps.app.goo.gl/VsEZbFLkb1yRtVdh8", {}),
    "ZBJJ2": ("updated. https://maps.app.goo.gl/d1WUPuB65eCuFr1X9", {}),
    "ZBCT101": ("Address is correct. But I don't know why it refer to Chipotle. -> Slack: import the link as is.", {}),
    "ZBOL14": ("I think it should be a new store. -> Slack: create a new store; link imported as is.", {}),
}

AI_STATE = {
    "ZBFM2": ("NC", "address says 'SPRING LAKE, NC' (ZIP '2839' is cut off)"),
    "ZBCW2": ("FL", "address cell holds only the brand name; Jax Zax LLC is registered at 13972 Beach Blvd, "
                    "Jacksonville, FL 32224 (naicslist.com) — address can be filled the same way"),
}


DATE_WORDS = {"self", "pending", "reschedule", "unknown", "cancelled", "canceled", "signed", "tbd", "x", "done", "n/a", "self-install",
              "self install", "on hold", "nso"}


def auto_date(v):
    """'24/11/12' (YY/MM/DD) -> '2024-11-12'; Excel serial '46182' -> date. None if not recognised."""
    s = v.strip().split(" ")[0]
    m = re.fullmatch(r"(2[0-9])/(\d{1,2})/(\d{1,2})", s)
    if m and 1 <= int(m.group(2)) <= 12 and 1 <= int(m.group(3)) <= 31:
        return f"20{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.fullmatch(r"(20\d\d)/(\d{2})(\d{2})", s)  # 2024/1025 -> 2024-10-25
    if m and 1 <= int(m.group(2)) <= 12 and 1 <= int(m.group(3)) <= 31:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    m = re.fullmatch(r"(20\d\d)/(\d)(\d)(\d)", s)  # 2025/711 -> 2025-07-11 only when one reading is valid
    if m:
        a = (int(m.group(2)), int(m.group(3) + m.group(4)))
        b = (int(m.group(2) + m.group(3)), int(m.group(4)))
        ok = [x for x in (a, b) if 1 <= x[0] <= 12 and 1 <= x[1] <= 31]
        if len(ok) == 1:
            return f"{m.group(1)}-{ok[0][0]:02d}-{ok[0][1]:02d}"
    m = re.fullmatch(r"0?2?(\d\d)?(0\d|1\d|2[0-7])/(\d{1,2})/(\d{1,2})", s)  # 0225/2/18 -> 2025-02-18
    if m and s[:4] not in [str(y) for y in range(2019, 2028)] and 1 <= int(m.group(3)) <= 12 and 1 <= int(m.group(4)) <= 31:
        yy = int(m.group(2))
        if 19 <= yy <= 27:
            return f"20{yy}-{int(m.group(3)):02d}-{int(m.group(4)):02d}"
    if re.fullmatch(r"4[3-7]\d{3}", s):
        return str(datetime.date(1899, 12, 30) + datetime.timedelta(days=int(s)))
    return None


def parse_date(v):
    v = v.strip().split(" ")[0]
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%m/%d/%Y", "%Y.%m.%d", "%m/%d/%y", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.datetime.strptime(v, fmt).date()
        except ValueError:
            pass
    return None


def parse_bool(v):
    s = v.strip().upper()
    if s in ("TRUE", "YES", "Y", "V"):
        return True
    if s in ("FALSE", "NO", "N", "X"):
        return False
    return None


def parse_number(v):
    s = v.strip().replace(",", "").replace("$", "")
    try:
        return float(s)
    except ValueError:
        return None


def parse_address(addr):
    """Return (state_code, zip, problems) from a free-text US address."""
    addr = re.sub(r"[\u00a0\u2000-\u200b\u202f\n\r\t]+", " ", addr)
    a = re.sub(r"[,\s]*(United States( of America)?|USA|US|U\.S\.A?\.?)\s*$", "", addr.strip(), flags=re.I)
    problems = []
    m = re.search(r"(\d{5})(?:-\d{4})?\s*\.?\s*$", a)
    zip5 = m.group(1) if m else None
    head = a[:m.start()] if m else a
    head = head.rstrip(" ,.")
    st = None
    m2 = re.search(r"\b([A-Za-z]{2})$", head)
    if m2 and m2.group(1).upper() in STATE_CODES:
        st = m2.group(1).upper()
    else:
        low = head.lower()
        for name, code in sorted(US_STATES.items(), key=lambda x: -len(x[0])):
            if low.endswith(name):
                st = code
                break
        if not st:
            for typo, code in (("arizone", "AZ"),):
                if low.endswith(typo):
                    st = code
                    problems.append(f"state typo '{head.split()[-1]}'")
    if not zip5:
        problems.append("no ZIP")
    if not st:
        problems.append("no state")
    if re.fullmatch(r"[\d.\-() ]{10,}", a):
        problems.append("looks like a phone number, not an address")
    return st, zip5, problems


def maps_target(url):
    """Extract what a Google Maps URL points at: ('address'|'place'|'unknown', text)."""
    u = urllib.parse.unquote_plus(url)
    m = re.search(r"/maps/(?:place|search)/([^/@?]+)", u)
    if m:
        seg = m.group(1).strip()
    else:
        q = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
        seg = (q.get("query") or q.get("q") or [""])[0]
    seg = seg.replace("美國", "").strip(" ,")
    if not seg or seg.lower().startswith("http"):
        return "unknown", ""
    return ("address" if re.match(r"^[A-Z]?\d", seg) else "place"), seg


# ---------------------------------------------------------------- flags
LEVEL_ORDER = {"SKIP": 4, "TEAM": 3, "INFO": 1, "OK": 0}
# SKIP = not imported (test / duplicate / empty). TEAM = only a human can supply the value. INFO = handled automatically.
FLAG_DEFS = {
    # code: (level, meaning)
    "TEST_STRIKETHROUGH": ("SKIP", "Row is struck through in the source sheet: test / removed store. Do not import."),
    "STRUCK_VALUE": ("INFO", "One cell is struck through: that value is not imported (left empty)."),
    "TEST_INTERNAL": ("SKIP", "Internal / demo row (PREVIEW*, HQ*, Berry Preview brand or Berry AI entity). Do not import as a customer store."),
    "REGION_EXCLUDED": ("SKIP", "Store in a region the team decided not to import (Q3: TW)."),
    "TEAM_ANSWERED": ("INFO", "The team answered this row in Team Review; the answer is applied (see reason)."),
    "EMPTY_ROW": ("SKIP", "No Berry Acronym (the unique key). Cannot import."),
    "DUP_ACRONYM": ("TEAM", "Berry Acronym is on more than one row and the rows could not be merged automatically. Say which row is right."),
    "DUP_BRANCH_ID": ("INFO", "Same BerryBoard Branch ID on another row with a different acronym. Both are imported (one per acronym)."),
    "REST_ID_MISSING": ("TEAM", "National Store Number (= Rest ID, required in HubSpot) is empty, '-' or N/A. Fill it in BerryBoard Config."),
    "SAME_STORE_NUMBER": ("TEAM", "Same Brand + store number as another row (not a Store Transfer pair). Team: two real stores, or a duplicate?"),
    "STORE_TRANSFER_PAIR": ("INFO", "Same Brand + National Store Number as another row; one of them is a Store Transfer. Expected: imported as 2 Store records (one per acronym)."),
    "STORE_NAME_SUSPECT": ("INFO", "Store Name looked wrong (a number or empty); replaced by the city when it could be found, see reason."),
    "STORE_NUMBER_SUSPECT": ("TEAM", "National Store Number has no digits (e.g. a city name). Fill the real store number in BerryBoard Config."),
    "BRAND_INVALID": ("TEAM", "Brand is not one of the HubSpot Brand options."),
    "COUNTRY_INVALID": ("INFO", "Region is empty or unknown; set to US when the address has a US state, else left empty."),
    "STATE_FROM_ADDRESS": ("INFO", "State column is empty; state will be taken from the address."),
    "STATE_NORMALIZED": ("INFO", "State written as a full name; will be converted to the 2-letter code."),
    "STATE_CONFLICT": ("TEAM", "State column and the state in the address disagree. Team: which one is right?"),
    "STATE_MISSING": ("INFO", "US store with no state anywhere: State left empty."),
    "ADDRESS_INCOMPLETE": ("INFO", "Address is missing a ZIP, a state, or looks invalid. Imported as is (team decision)."),
    "ADDRESS_MISSING": ("INFO", "Store Address is empty."),
    "MAPS_LINK_MISSING": ("INFO", "No Google Maps URL (empty or plain text without a link)."),
    "MAPS_LINK_MISMATCH": ("INFO", "Google Maps link and Store Address differ (ZIP / number). Both imported as is; the address is the source."),
    "MAPS_LINK_OTHER_PLACE": ("TEAM", "Google Maps link points to another business. Team: fix the link (or confirm it)."),
    "EMAIL_INVALID": ("INFO", "Contact email cell has no valid email (e.g. 'TBD'): no contact created for it."),
    "MULTI_EMAIL": ("INFO", "Several emails in one cell: the first one becomes the contact."),
    "POC_MISSING": ("INFO", "No POC email: no primary contact will be created or linked."),
    "VALUE_INVALID": ("INFO", "A value does not fit its HubSpot field (date, number, yes/no, dropdown or URL): left empty on import."),
    "VALUE_AUTOFIX": ("INFO", "Value converted automatically on import (date format, typo, vendor/timezone alias). See reason."),
    "VALUE_DROPPED": ("INFO", "A status word or unsupported value in a typed field (e.g. 'Self' / 'Pending' in a date column) is left empty on import."),
    "VALUE_TYPO": ("INFO", "A value has a likely typo; suggested fix given."),
    "DATE_OUT_OF_RANGE": ("INFO", "Date outside 2019-2027 and not fixable: left empty."),
    "STATUS_MISSING": ("INFO", "Location Status is empty: imported empty."),
    "CHURN_DATE_BUT_ACTIVE": ("INFO", "Status is Active but a DT churn/shutdown cell is filled: status imported as is."),
    "TRANSFER_NO_NEW_ACRONYM": ("INFO", "Status is Store Transfer but 'New Store Berry Acronym' is empty."),
    "TRANSFER_TARGET_UNKNOWN": ("INFO", "'New Store Berry Acronym' does not exist in the sheet: imported as is."),
    "EXISTS_IN_HUBSPOT": ("INFO", "This store already exists in HubSpot: it will be UPDATED, not created."),
    "EXISTS_DIFFERENT": ("INFO", "Store exists in HubSpot with different values: the sheet value overwrites HubSpot."),
    "POSSIBLE_EXISTING": ("INFO", "A HubSpot store without an acronym has the same store number and entity: probably the same store. Will be updated (and given the acronym) unless rejected."),
    "ENTITY_MISSING": ("INFO", "Corporation Name (entity) is empty and could not be derived: store imported without an Entity."),
    "ENTITY_FUZZY": ("INFO", "Entity name is very close to an existing HubSpot Entity: a new Entity is created; pair listed in 'HubSpot Cleanup' to check."),
    "ENTITY_PARENT_SPLIT": ("INFO", "The same entity name appears under different Parent Company names in the sheet."),
    "ENTITY_COMPANY_CONFLICT": ("INFO", "Existing HubSpot Entity is linked to a different company than the one matched for this row."),
    "PARENT_PLACEHOLDER": ("INFO", "Parent Company Name is empty or a placeholder like \"Zaxby's (ZB)\": the real franchisee group is unknown. Matched per entity instead."),
    "COMPANY_AI_MATCH": ("INFO", "No direct match; an AI web lookup found the group's name/domain and it matches an existing HubSpot company. Confirm."),
    "COMPANY_NOT_FOUND": ("INFO", "No existing HubSpot company for the parent group: a new company is created with the Parent Company Name (col G), or the entity name when col G is empty."),
    "ZAXBYS_CORPORATE": ("TEAM", "Corporation Name 'Zaxbys Company Restaurants' with parent \"Zaxby's (ZB)\". Team: link to Company \"Zaxby's (ZB)\" (proposal) or another company?"),
    "ZAXBYS_PATTERN_BREAK": ("INFO", "Zaxby's row where only one of Corporation Name / Parent Company is \"Zaxby's (ZB)\": handled automatically (see reason)."),
    "COMPANY_LOOSE_MATCH": ("INFO", "Company matched only on a loose name (prefix / 'Group' etc. removed). Confirm."),
    "COMPANY_AMBIGUOUS": ("INFO", "More than one existing HubSpot company fits (duplicates in HubSpot). Pick one; the others should be merged."),
    "COMPANY_CONFLICT": ("INFO", "Different matching methods point to different companies (e.g., name vs contact email domain)."),
    "ENTITY_IS_COMPANY": ("INFO", "HubSpot already has a Company with this legal entity's name (entity-level company). Decide how it relates to the parent group company."),
    "COMPANY_NAME_BAD": ("INFO", "Matched HubSpot company has no name or is named like a domain (e.g. 'zaxmail.com')."),
    "COMPANY_OVERRIDE": ("INFO", "Parent company set by an explicit rule (see Team Review / reason)."),
    "DUPLICATE_ROW_SKIPPED": ("SKIP", "Duplicate of another row (same acronym + branch ID); this row is not imported."),
    "DUPLICATE_ROW_KEPT": ("INFO", "Duplicate rows merged into this one: kept the latest, blanks filled from the dropped row."),
    "STATE_AI_FILLED": ("INFO", "State was missing; filled by AI from the address / public records (see reason)."),
    "COMPANY_CONFIRM": ("INFO", "Matched company is on the team's to-confirm list (see reason)."),
    "PARENT_IS_ENTITY_COMPANY": ("INFO", "The company proposed as parent group is actually one of the legal entities (an LLC that is also a store's Corporation Name)."),
    "COMPANY_IS_FRANCHISOR": ("INFO", "Parent Company Name is the franchisor itself (corporate store): linked to the franchisor company."),
    "PARENT_LABEL_IS_PERSON": ("INFO", "Parent Company Name is an internal label (e.g., 'ZB - Name'), not a legal company name."),
    "CONTACT_EXISTS": ("INFO", "POC / escalation email already exists as a HubSpot contact: it will be linked, not created."),
    "CONTACT_NEW": ("INFO", "POC / escalation email not in HubSpot: a new contact will be created."),
    "CONTACT_OTHER_COMPANY": ("INFO", "Existing contact is linked to a different company than this store's company."),
    "CONTACT_NAME_DIFF": ("INFO", "Existing contact's name in HubSpot differs from the name in the sheet."),
    "CONTACT_NAME_IN_EMAIL_CELL": ("INFO", "Name cell contains an email: the email column is used."),
    "COMPANY_MERGE_SURVIVOR": ("INFO", "The matched company is merged into another company during the cleanup: the store links to the company that remains."),
    "ENTITY_FROM_PARENT": ("INFO", "Corporation Name was only the brand name; the legal entity is taken from the Parent Company Name column."),
    "ENTITY_AUTOFILLED": ("INFO", "Corporation Name was empty: filled from other rows with the same POC email, or \"Zaxby's (ZB)\" for Zaxby's corporate rows."),
    "COMPANY_FRANCHISOR_SKIPPED": ("INFO", "A brand-named HubSpot company (e.g. 'Culvers') matched: not used, the group gets its own company."),
}


class Row:
    def __init__(self, num, vals, fmt):
        self.num, self.v, self.fmt = num, vals, fmt
        self.flags = collections.OrderedDict()  # code -> [reasons]
        self.fixes = []
        self.store_match = self.entity_match = self.company_match = ""
        self.poc_match = self.esc_match = ""
        self.action = ""
        self.company_id = None

    def g(self, letter):
        i = col_idx(letter)
        return self.v[i].strip() if i < len(self.v) else ""

    def flag(self, code, reason="", fix=None):
        self.flags.setdefault(code, [])
        if reason:
            self.flags[code].append(reason)
        if fix:
            self.fixes.append(fix)

    @property
    def level(self):
        lv = "OK"
        for c in self.flags:
            l = FLAG_DEFS[c][0]
            if LEVEL_ORDER[l] > LEVEL_ORDER[lv]:
                lv = l
        return lv

    @property
    def excluded(self):
        return any(c in self.flags for c in ("TEST_STRIKETHROUGH", "TEST_INTERNAL", "EMPTY_ROW", "DUPLICATE_ROW_SKIPPED", "REGION_EXCLUDED"))


def cell_link(fmt_cell, text):
    if text.strip().lower().startswith(("http://", "https://")):
        return text.strip()
    if fmt_cell:
        if fmt_cell.get("hyperlink"):
            return fmt_cell["hyperlink"]
        for cr in fmt_cell.get("chipRuns", []) or []:
            uri = cr.get("chip", {}).get("richLinkProperties", {}).get("uri")
            if uri:
                return uri
    return ""


def main(values_path, fmt_path, snap_path, ai_path, out_path):
    values = json.load(open(values_path))["values"]
    fmt_rows = json.load(open(fmt_path))["content"]["sheets"][0]["data"][0]["rowData"]
    snap = json.load(open(snap_path))
    ai = json.load(open(ai_path)) if ai_path != "-" else {}
    ncols = 120
    rows = []
    for i, v in enumerate(values):
        v = [str(x) for x in v] + [""] * (ncols - len(v))
        f = (fmt_rows[i].get("values") if i < len(fmt_rows) else None) or []
        rows.append(Row(FIRST_ROW + i, v[:ncols], f))
    # ignore empty rows and formula leftovers below the data (no acronym, only e.g. '#N/A' / Branch ID / 'Pending')
    rows = [r for r in rows if any(x.strip() for x in r.v)
            and (r.g("C") or sum(1 for x in r.v if x.strip() and x.strip() != "#N/A") > 3)]

    # De-duplicate rows with the same acronym AND branch ID: keep the row with the latest Sales Order Date
    # (later in the sheet on a tie), fill its blank cells from the dropped row(s).
    dup_groups = collections.defaultdict(list)
    for r in rows:
        if r.g("C"):
            dup_groups[r.g("C").upper()].append(r)
    for grp in dup_groups.values():
        if len(grp) < 2:
            continue
        keep = max(grp, key=lambda x: (parse_date(x.g("T")) or datetime.date.min, x.num))
        for other in grp:
            if other is keep:
                continue
            diffs = [f"{col_letter(j)} '{other.v[j][:25]}' vs '{keep.v[j][:25]}'" for j in range(ncols)
                     if j > 0 and other.v[j].strip() and keep.v[j].strip() and other.v[j].strip() != keep.v[j].strip()]
            filled = [col_letter(j) for j in range(ncols) if other.v[j].strip() and not keep.v[j].strip()]
            for j in range(ncols):
                if other.v[j].strip() and not keep.v[j].strip():
                    keep.v[j] = other.v[j]
            other.dropped = True
            other.flag("DUPLICATE_ROW_SKIPPED", f"same acronym as row {keep.num}, which is kept (latest sales order)")
            keep.flag("DUPLICATE_ROW_KEPT", f"row {other.num} dropped; filled from it: {', '.join(filled) or 'nothing'}"
                      + (f"; it had different values: {'; '.join(diffs[:8])}" if diffs else ""))

    # Team answers: change source values before the checks run
    for r in rows:
        ans = ROW_ANSWERS.get(r.g("C").upper())
        if ans and not getattr(r, "dropped", False):
            for letter, val in ans[1].items():
                old = r.g(letter)
                r.v[col_idx(letter)] = val
                r.flag("TEAM_ANSWERED", f"{letter} '{old}' -> '{val}'")
            r.team_answer = ans[0]
        if r.g("B") in EXCLUDE_REGIONS:
            r.flag("REGION_EXCLUDED", f"Region {r.g('B')} (team decision Q3)")

    # Empty Corporation Name: Zaxby's corporate rows -> "Zaxby's (ZB)"; else the one entity used by other rows
    # with the same POC email.
    ent_by_email = collections.defaultdict(set)
    for r in rows:
        if r.g("F") and not getattr(r, "dropped", False):
            for em in emails_in(r.g("O")):
                ent_by_email[em].add(r.g("F"))
    fi = col_idx("F")
    for r in rows:
        if r.g("F") or getattr(r, "dropped", False) or not r.g("C"):
            continue
        if r.g("E") == "Zaxby's" and norm(r.g("G")) == "zaxbys zb":
            r.v[fi] = "Zaxby's (ZB)"
            r.flag("ENTITY_AUTOFILLED", "-> Zaxby's (ZB) (parent is Zaxby's (ZB))")
            continue
        ents = set()
        for em in emails_in(r.g("O")):
            ents |= ent_by_email.get(em, set())
        if len(ents) == 1:
            r.v[fi] = ents.pop()
            r.flag("ENTITY_AUTOFILLED", f"-> {r.v[fi]} (same POC email as other rows)")

    props = {p["name"]: p for p in snap["store_properties"]}
    options = {n: [o["value"] for o in p.get("options", [])] for n, p in props.items()}
    companies = {c["id"]: c["properties"] for c in snap["companies"]}
    stores = snap["stores"]
    entities = snap["entities"]
    contacts = {c["properties"]["email"].lower(): c for c in snap["contacts"] if c["properties"].get("email")}
    owner_contacts = snap.get("owner_contacts", {})

    def cname(cid):
        c = companies.get(str(cid))
        if c is None:
            return f"(company {cid} not in snapshot)"
        return c.get("name") or f"(no name; domain {c.get('domain')})"

    def is_franchisor(cid):
        c = companies.get(str(cid)) or {}
        toks = set(norm(c.get("name")).split())
        return bool(toks) and toks <= BRAND_WORDS

    comp_by_norm = collections.defaultdict(set)
    comp_by_loose = collections.defaultdict(set)
    comp_by_domain = collections.defaultdict(set)
    for cid, c in companies.items():
        if c.get("name"):
            comp_by_norm[norm(c["name"])].add(cid)
            comp_by_loose[norm_loose(c["name"])].add(cid)
        if c.get("domain"):
            comp_by_domain[c["domain"].lower().removeprefix("www.")].add(cid)

    ent_by_norm = collections.defaultdict(list)
    for e in entities:
        ent_by_norm[norm(e["properties"].get("entity_name"))].append(e)
    ent_names = list(ent_by_norm)

    store_by_acr = collections.defaultdict(list)
    store_no_acr = []
    for s in stores:
        a = (s["properties"].get("store_acronym") or "").strip()
        if a and a.upper() not in ("N/A",):
            store_by_acr[a.upper()].append(s)
        else:
            store_no_acr.append(s)

    # ---------------- row-level checks
    acr_count = collections.Counter(r.g("C").upper() for r in rows if r.g("C") and not getattr(r, "dropped", False))
    branch_rows = collections.defaultdict(list)
    for r in rows:
        if r.g("AN") and not getattr(r, "dropped", False):
            branch_rows[r.g("AN")].append(r)
    nsn_rows = collections.defaultdict(list)
    for r in rows:
        if not is_empty(r.g("H")) and not getattr(r, "dropped", False):
            nsn_rows[(r.g("E"), r.g("H").lstrip("0") or "0")].append(r)
    all_acr = {r.g("C").upper() for r in rows}

    for r in rows:
        acr = r.g("C")
        if getattr(r, "dropped", False):
            continue
        # strikethrough
        struck = []
        for j, c in enumerate(r.fmt):
            full = c.get("userEnteredFormat", {}).get("textFormat", {}).get("strikethrough")
            part = any(t.get("format", {}).get("strikethrough") for t in c.get("textFormatRuns", []) or [])
            if (full or part) and j < ncols and r.v[j].strip():
                struck.append((j, "full" if full else "part"))
        if any(j == col_idx("C") for j, _ in struck) or len(struck) >= 5:
            r.flag("TEST_STRIKETHROUGH", f"{len(struck)} struck-through cells incl. acronym" if any(
                j == col_idx("C") for j, _ in struck) else f"{len(struck)} struck-through cells",
                   "Exclude from import (test/removed).")
        else:
            for j, kind in struck:
                r.flag("STRUCK_VALUE", f"{col_letter(j)} ({HEADERS[j]}) is {'partly ' if kind == 'part' else ''}struck through: '{r.v[j][:60]}' -> not imported")
        blob = " ".join([acr, r.g("E"), r.g("F"), r.g("G")]).lower()
        if (re.match(r"^(preview|hq)", acr.lower()) or r.g("E") == "Berry Preview"
                or norm(r.g("F")) in ("berry ai", "berryai") or "test" in acr.lower()):
            r.flag("TEST_INTERNAL", f"acronym '{acr}', brand '{r.g('E')}', entity '{r.g('F')}'",
                   "Exclude (internal/demo).")
        if not acr:
            r.flag("EMPTY_ROW", "Berry Acronym is empty", "Fill the acronym or delete the row.")
            continue
        if acr_count[acr.upper()] > 1 and not getattr(r, "dropped", False):
            others = [o.num for o in rows if o.g("C").upper() == acr.upper() and o is not r]
            r.flag("DUP_ACRONYM", f"'{acr}' also on row(s) {others}", "Keep one row; delete or re-key the others.")
        if r.g("AN") and len(branch_rows[r.g("AN")]) > 1 and not getattr(r, "dropped", False):
            others = [o.num for o in branch_rows[r.g("AN")] if o is not r]
            r.flag("DUP_BRANCH_ID", f"Branch ID {r.g('AN')} also on row(s) {others}")
        nsn = r.g("H")
        if is_empty(nsn):
            r.flag("REST_ID_MISSING", f"National Store Number = '{nsn}'", "Fill the store number (Rest ID is required).")
        else:
            grp = nsn_rows[(r.g("E"), nsn.lstrip("0") or "0")]
            if len(grp) > 1:
                others = [o for o in grp if o is not r]
                statuses = {o.g("CF") for o in grp}
                txt = ", ".join(f"row {o.num} {o.g('C')} ({o.g('CF') or 'no status'})" for o in others)
                if "Store Transfer" in statuses:
                    r.flag("STORE_TRANSFER_PAIR", f"same store number as {txt}")
                else:
                    r.flag("SAME_STORE_NUMBER", f"same {r.g('E')} store number '{nsn}' as {txt}")
            if not re.search(r"\d", nsn):
                r.flag("STORE_NUMBER_SUSPECT", f"National Store Number '{nsn}' has no digits", "Fill the real store number.")
        name = r.g("I")
        nsn_tail = re.sub(r"^.*_", "", nsn)
        city = nsn.split("_")[0].title() if "_" in nsn and re.fullmatch(r"[A-Za-z .'-]+", nsn.split("_")[0]) else ""
        if (name and re.fullmatch(r"[\d_\-]+", name)) or not name:
            if city:
                r.v[col_idx("I")] = city
                r.flag("STORE_NAME_SUSPECT", f"Store Name '{name}' -> '{city}' (from store number '{nsn}')")
            else:
                r.flag("STORE_NAME_SUSPECT", f"Store Name '{name}': imported as is")
        # brand / country
        if r.g("E") not in options.get("brand", []):
            r.flag("BRAND_INVALID", f"Brand '{r.g('E')}' not in HubSpot options")
        region = r.g("B")
        country = FIELDS["B"][2].get(region)
        if not country and parse_address(r.g("K"))[0]:
            country = "US"
            r.flag("VALUE_AUTOFIX", f"Region '{region}' -> US (address has a US state)")
        elif not country:
            r.flag("COUNTRY_INVALID", f"Region '{region}'")
        # address & state
        addr, st_col = r.g("K"), r.g("S")
        st_addr, zip5, probs = (None, None, [])
        if country == "US":
            if is_empty(addr):
                r.flag("ADDRESS_MISSING", "", "Fill the store address.")
            else:
                st_addr, zip5, probs = parse_address(addr)
                if probs:
                    r.flag("ADDRESS_INCOMPLETE", f"'{addr}': " + ", ".join(probs),
                           "Write the full address: street, city, ST ZIP.")
            st_norm = None
            if st_col:
                st_norm = st_col.upper() if st_col.upper() in STATE_CODES else US_STATES.get(st_col.lower())
                if st_norm and st_col.upper() not in STATE_CODES:
                    r.flag("STATE_NORMALIZED", f"'{st_col}' -> {st_norm}")
                if not st_norm:
                    r.flag("VALUE_INVALID", f"State '{st_col}' is not a US state")
            if st_norm and st_addr and st_norm != st_addr:
                r.flag("STATE_CONFLICT", f"State column {st_norm} vs address {st_addr}")
            elif not st_norm and st_addr:
                r.flag("STATE_FROM_ADDRESS", f"-> {st_addr}")
            elif not st_norm and not st_addr and acr.upper() in AI_STATE:
                st, why = AI_STATE[acr.upper()]
                r.flag("STATE_AI_FILLED", f"-> {st}: {why}")
            elif not st_norm and not st_addr:
                r.flag("STATE_MISSING", "", "Fill State.")
        # maps link
        jf = r.fmt[col_idx("J")] if col_idx("J") < len(r.fmt) else {}
        url = cell_link(jf, r.g("J"))
        if not url:
            r.flag("MAPS_LINK_MISSING", f"cell text: '{r.g('J')[:60]}'" if r.g("J") else "empty")
        else:
            kind, target = maps_target(url)
            if kind == "address" and not is_empty(addr):
                num_link = re.match(r"\d+", re.sub(r"^[A-Z]", "", target))
                num_addr = re.match(r"\s*[A-Z]?(\d+)", addr)
                zip_link = re.findall(r"\b\d{5}\b", target)
                bad = []
                if num_link and num_addr and num_link.group(0) != num_addr.group(1):
                    bad.append("street number")
                if zip_link and zip5 and zip_link[-1] != zip5:
                    bad.append("ZIP")
                if bad:
                    r.flag("MAPS_LINK_MISMATCH", f"link '{target}' vs address '{addr}' ({', '.join(bad)} differ)")
            elif kind == "place":
                kws = BRAND_KEYWORDS.get(r.g("E"), [])
                if kws and not any(k in target.lower() for k in kws):
                    r.flag("MAPS_LINK_OTHER_PLACE", f"link points to '{target}'")
        # emails
        for letter, label in (("O", "POC"), ("Q", "Escalation")):
            raw = r.g(letter)
            if is_empty(raw):
                if letter == "O":
                    r.flag("POC_MISSING")
                continue
            em = emails_in(raw)
            if not em:
                r.flag("EMAIL_INVALID", f"{label} email '{raw[:60]}'")
            elif len(set(em)) > 1:
                r.flag("MULTI_EMAIL", f"{label} email cell has {len(set(em))} emails: {raw[:90]}")
        for letter in ("N", "P"):
            if "@" in r.g(letter):
                r.flag("CONTACT_NAME_IN_EMAIL_CELL", f"{col_letter(col_idx(letter))} (name) contains an email: '{r.g(letter)[:60]}'")
        # typed fields
        for letter, (prop, typ, extra) in FIELDS.items():
            raw = r.g(letter)
            if typ in ("key", "text", "email", "state") or is_empty(raw):
                continue
            label = f"{letter} {HEADERS[col_idx(letter)].splitlines()[0][:40]}"
            if typ == "date":
                d = parse_date(raw)
                fixed = auto_date(raw) if not d else None
                if fixed:
                    r.flag("VALUE_AUTOFIX", f"{label}: '{raw}' -> {fixed}")
                elif not d and raw.strip().lower() in DATE_WORDS:
                    r.flag("VALUE_DROPPED", f"{label}: '{raw}' is a status word, date left empty")
                elif not d:
                    r.flag("VALUE_INVALID", f"{label}: '{raw[:50]}' is not a date")
                elif not (2019 <= d.year <= 2027):
                    fixed = auto_date(raw)
                    if fixed:
                        r.flag("VALUE_AUTOFIX", f"{label}: '{raw}' -> {fixed}")
                    else:
                        r.flag("DATE_OUT_OF_RANGE", f"{label}: {raw} (left empty)")
            elif typ == "bool":
                if parse_bool(raw) is None:
                    if raw.upper() in ("FASLE", "FLASE", "FALES"):
                        r.flag("VALUE_AUTOFIX", f"{label}: '{raw}' -> FALSE")
                    elif raw.upper() in ("TURE", "TRUEE"):
                        r.flag("VALUE_AUTOFIX", f"{label}: '{raw}' -> TRUE")
                    else:
                        r.flag("VALUE_INVALID", f"{label}: '{raw[:70]}' is not TRUE/FALSE")
            elif typ == "number":
                n = parse_number(raw)
                if n is None:
                    r.flag("VALUE_INVALID", f"{label}: '{raw[:50]}' is not a number")
                elif n < 0:
                    r.flag("VALUE_INVALID", f"{label}: negative value {raw}")
            elif typ == "url":
                f_ = r.fmt[col_idx(letter)] if col_idx(letter) < len(r.fmt) else {}
                if not cell_link(f_, raw) and letter != "J":
                    r.flag("VALUE_INVALID", f"{label}: '{raw[:50]}' is not a URL (HubSpot requires http/https)")
            elif typ == "enum":
                val = raw
                if extra and raw in extra:
                    val = extra[raw]
                    if val is None:
                        r.flag("VALUE_INVALID", f"{label}: '{raw}' needs a team decision (two vendors?)")
                        continue
                    if letter != "B":
                        r.flag("VALUE_AUTOFIX", f"{label}: '{raw}' -> {val}")
                if letter == "B":
                    continue
                if letter == "AO" and val.startswith("Asia/"):
                    r.flag("VALUE_DROPPED", f"{label}: '{raw}' (non-US timezone not in HubSpot options) left empty")
                    continue
                if val not in options.get(prop, []):
                    r.flag("VALUE_INVALID", f"{label}: '{raw}' is not a HubSpot option ({', '.join(options.get(prop, [])[:12])})")
        # status logic
        status = r.g("CF")
        if not status:
            r.flag("STATUS_MISSING")
        if status == "Active" and (not is_empty(r.g("CK")) or not is_empty(r.g("CL"))):
            r.flag("CHURN_DATE_BUT_ACTIVE", f"DT churn '{r.g('CK')}', shutdown '{r.g('CL')}'")
        if status == "Store Transfer":
            new = r.g("DB")
            if is_empty(new):
                r.flag("TRANSFER_NO_NEW_ACRONYM")
            elif new.upper() not in all_acr:
                r.flag("TRANSFER_TARGET_UNKNOWN", f"'{new}'")

    # same store number only matters when the other row is imported too
    for r in rows:
        if "SAME_STORE_NUMBER" in r.flags and not r.excluded:
            others = [o for o in nsn_rows[(r.g("E"), r.g("H").lstrip("0") or "0")] if o is not r and not o.excluded]
            if not others:
                del r.flags["SAME_STORE_NUMBER"]
    # ---------------- HubSpot store match
    used_store_ids = set()
    for r in rows:
        if r.excluded or not r.g("C"):
            r.action = "SKIP"
            continue
        hits = store_by_acr.get(r.g("C").upper(), [])
        if hits:
            s = hits[0]
            used_store_ids.add(s["id"])
            p = s["properties"]
            r.store_match = f"{s['id']} (by acronym)" + (f" +{len(hits) - 1} duplicate(s) in HubSpot!" if len(hits) > 1 else "")
            r.action = f"UPDATE {s['id']}"
            r.flag("EXISTS_IN_HUBSPOT", f"Store {s['id']} created {p.get('hs_createdate', '')[:10]}")
            diffs = []
            if (p.get("rest_id") or "") != rest_id_of(r.g("H")):
                diffs.append(f"Rest ID HubSpot '{p.get('rest_id')}' vs will import '{rest_id_of(r.g('H'))}'")
            if norm(p.get("entity_name")) != norm(r.g("F")):
                diffs.append(f"Entity HubSpot '{p.get('entity_name')}' vs sheet '{r.g('F')}'")
            hs_name = p.get("store_name") or ""
            if hs_name and r.g("I") and r.g("I").lower() not in hs_name.lower():
                diffs.append(f"Store Name HubSpot '{hs_name}' vs sheet '{r.g('I')}'")
            if diffs:
                r.flag("EXISTS_DIFFERENT", "; ".join(diffs) + " -> sheet value wins")
            continue
        cand = []
        for s in store_no_acr:
            p = s["properties"]
            same_num = (p.get("rest_id") or "").lstrip("0") == r.g("H").lstrip("0") and r.g("H")
            same_ent = norm(p.get("entity_name")) == norm(r.g("F")) and r.g("F")
            if same_num and same_ent:
                cand.append(s)
        if cand:
            s = cand[0]
            used_store_ids.add(s["id"])
            r.store_match = f"{s['id']} (no acronym in HubSpot; same store number + entity)"
            r.action = f"UPDATE {s['id']}"
            r.flag("POSSIBLE_EXISTING", f"HubSpot store {s['id']} '{s['properties'].get('store_name')}'")
        else:
            r.store_match = "none"
            r.action = "CREATE"

    # ---------------- entity match
    ent_parents = collections.defaultdict(set)
    for r in rows:
        if not r.excluded and r.g("F"):
            ent_parents[norm(r.g("F"))].add(r.g("G"))
    for r in rows:
        if r.action == "SKIP":
            continue
        en = r.g("F")
        if not en:
            r.flag("ENTITY_MISSING")
            r.entity_match = "—"
            continue
        if len(ent_parents[norm(en)]) > 1:
            r.flag("ENTITY_PARENT_SPLIT", f"'{en}' is under parents: {sorted(ent_parents[norm(en)])}")
        hits = ent_by_norm.get(norm(en))
        if hits:
            e = hits[0]
            r.entity_match = f"{e['properties']['entity_name']} [{e['id']}] (exact)"
            r._entity = e
        else:
            close = difflib.get_close_matches(norm(en), ent_names, n=1, cutoff=0.9)
            if close:
                e = ent_by_norm[close[0]][0]
                r.entity_match = f"NEW? close to '{e['properties']['entity_name']}' [{e['id']}]"
                r.flag("ENTITY_FUZZY", f"sheet '{en}' vs HubSpot '{e['properties']['entity_name']}'")
            else:
                r.entity_match = "NEW (create)"
            r._entity = None

    # ---------------- company match (per row, then group view)
    all_entities_norm = {norm(x.g("F")) for x in rows if x.g("F")}
    for r in rows:
        if r.g("F") and set(norm(r.g("F")).split()) <= BRAND_WORDS and r.g("G") and not is_placeholder_parent(r.g("G")) \
                and norm(r.g("F")) != norm(r.g("G")) and re.search(LEGAL, r.g("G").lower()):
            # Corporation Name is only the brand ("Zaxby's") and the legal entity sits in the parent column (ZBGH32)
            r.flag("ENTITY_FROM_PARENT", f"Corporation Name '{r.g('F')}' is the brand; entity = '{r.g('G')}'")
            r.v[col_idx("F")] = r.g("G")
        brand_only = set(norm(r.g("F")).split()) <= BRAND_WORDS
        r._entity_companies = set(comp_by_norm.get(norm(r.g("F")), set())) if r.g("F") and not brand_only else set()

    def company_candidates(r):
        cands = collections.OrderedDict()  # method -> set(ids)
        e = getattr(r, "_entity", None)
        if e:
            ids = {str(a["id"]) for a in e.get("associations", {}).get("companies", {}).get("results", [])}
            if ids:
                cands["existing Entity's company"] = ids
        cids = set()
        ent_n = norm(r.g("F"))
        if set(ent_n.split()) <= BRAND_WORDS:
            ent_n = ""  # a brand name is not a legal entity: never treat brand-named companies as this entity
        for letter in ("O", "Q"):
            for em in emails_in(r.g(letter)):
                c = contacts.get(em)
                if c:
                    for x in c["company_ids"]:
                        if x not in companies or is_franchisor(x):
                            continue
                        if ent_n and norm(companies[x].get("name")) == ent_n:
                            r._entity_companies.add(x)  # a Company that is really this legal entity
                            continue
                        cids.add(x)
        if cids:
            cands["POC/escalation contact's company"] = cids
        dids = set()
        for letter in ("O", "Q"):
            for em in emails_in(r.g(letter)):
                d = domain_of(em)
                if d in FREE_MAIL or d in FRANCHISOR_DOMAINS:
                    continue
                dids |= comp_by_domain.get(d, set())
        if dids:
            cands["email domain"] = dids
        g = r.g("G")
        oc = set()
        for c in owner_contacts.get(g, []):
            oc |= {x for x in c["company_ids"] if x in companies and not is_franchisor(x)
                   and norm(companies[x].get("name")) != norm(r.g("F"))}
        if oc:
            cands["owner contact (name in parent label)"] = oc
        if g and not is_placeholder_parent(g):
            n = comp_by_norm.get(norm(g))
            if n:
                cands["name (exact)"] = set(n)
            else:
                l = comp_by_loose.get(norm_loose(g)) if norm_loose(g) else None
                if l and len(norm_loose(g)) >= 4:
                    cands["name (loose)"] = set(l)
        return cands

    def gkey(r):
        if r.g("C") in ROW_GROUP_SPLIT:
            return "split :: " + r.g("C")
        if r.g("E") == "Zaxby's" and is_placeholder_parent(r.g("G")) and norm(r.g("F")) in ("zaxbys zb", "zaxbys restaurants"):
            return "Zaxby's (ZB) :: Zaxby's (ZB)"
        if is_placeholder_parent(r.g("G")):
            return f"{r.g('G') or '(empty)'} :: {r.g('F') or 'store ' + r.g('C')}"
        return norm(r.g("G"))

    label_votes = collections.defaultdict(collections.Counter)
    for r in rows:
        label_votes[gkey(r)][r.g("G") if not is_placeholder_parent(r.g("G")) else gkey(r)] += 1
    group_label = {k: v.most_common(1)[0][0] for k, v in label_votes.items()}

    group_rows = collections.defaultdict(list)
    for r in rows:
        if r.action != "SKIP":
            group_rows[gkey(r)].append(r)

    group_result = {}
    merged_from = {}
    forced_new = {}
    group_franchisor_skipped = {}
    for g, grs in group_rows.items():
        votes = collections.Counter()
        methods = collections.defaultdict(set)
        for r in grs:
            for m, ids in company_candidates(r).items():
                for i in ids:
                    votes[i] += 1
                    methods[i].add(m)
        prio = ["existing Entity's company", "name (exact)", "owner contact (name in parent label)",
                "POC/escalation contact's company", "email domain", "name (loose)"]
        chosen, how = None, ""
        for m in prio:
            ids = [i for i in votes if m in methods[i]]
            if ids:
                ids.sort(key=lambda i: (-votes[i], -len(methods[i])))
                chosen, how = ids[0], m
                break
        if not chosen:
            sug = ai.get(group_label[g]) or {}
            hit = set()
            dom = (sug.get("domain") or "").lower().removeprefix("www.")
            if dom and dom not in FRANCHISOR_DOMAINS:
                hit |= comp_by_domain.get(dom, set())
            if sug.get("suggestion"):
                hit |= comp_by_norm.get(norm(sug["suggestion"]), set())
            hit = {i for i in hit if not is_franchisor(i)}
            if hit and sug.get("confidence") in ("high", "medium"):
                chosen, how = sorted(hit)[0], "AI web lookup -> existing company"
                for i in hit:
                    votes[i] += 1
                    methods[i].add(how)
        if chosen and is_franchisor(chosen) and not set(norm(group_label[g]).split()) <= BRAND_WORDS:
            group_franchisor_skipped[g] = chosen
            chosen, how = None, ""
        ov = TIM_GROUP_OVERRIDES.get(g)
        if g.startswith("split :: "):
            cid, why = ROW_GROUP_SPLIT[g[9:]]
            ov = (cid + (grs[0].g("F") if cid == "NEW:" else ""), why)
            TIM_GROUP_OVERRIDES[g] = ov
        if ov:
            cid, why = ov
            if cid.startswith("NEW:"):
                forced_new[g] = cid[4:]
                chosen, how = None, ""
            else:
                chosen, how = cid, "override (Tim, cleanup review)"
                votes[cid] += 1
                methods[cid].add(how)
        if g in COMPANY_OVERRIDES:
            cid, why = COMPANY_OVERRIDES[g]
            chosen, how = cid, "override (see Team Review)"
            votes[cid] += 1
            methods[cid].add(how)
        if chosen in MERGE_SURVIVOR:
            merged_from[g] = chosen
            chosen = MERGE_SURVIVOR[chosen]
            votes[chosen] += 1
            methods[chosen].add(how)
        group_result[g] = (chosen, how, votes, methods)

    def new_company_name(r):
        g = r.g("G")
        if gkey(r) == "Zaxby's (ZB) :: Zaxby's (ZB)":
            return "Zaxby's (ZB)"
        if gkey(r) in forced_new:
            return forced_new[gkey(r)]
        if is_placeholder_parent(g):
            return r.g("F") or r.g("C")
        pn = person_from_label(g)
        if re.match(PREFIX, g.lower()) and pn:
            return f"{pn[0]} {pn[1]} Group"
        return group_label[gkey(r)] or r.g("F") or r.g("C")

    # A group not found in HubSpot whose entity sits under another parent that was found -> use that company.
    ent_company = collections.defaultdict(set)
    for g, grs in group_rows.items():
        if group_result[g][0]:
            for r in grs:
                if r.g("F"):
                    ent_company[norm(r.g("F"))].add(group_result[g][0])
    for g, grs in group_rows.items():
        chosen, how, votes, methods = group_result[g]
        if chosen or g in forced_new:
            continue
        found = set()
        for r in grs:
            found |= ent_company.get(norm(r.g("F")), set())
        if len(found) == 1:
            cid = found.pop()
            how = "same entity under another parent name"
            votes[cid] += 1
            methods[cid].add(how)
            group_result[g] = (cid, how, votes, methods)

    for r in rows:
        if r.action == "SKIP":
            continue
        g = r.g("G")
        chosen, how, votes, methods = group_result[gkey(r)]
        if is_placeholder_parent(g):
            r.flag("PARENT_PLACEHOLDER", f"Parent Company Name is '{g}'")
        zb = lambda s: norm(s) in ("zaxbys zb",)
        if r.g("E") == "Zaxby's" and zb(r.g("F")) != zb(g) and "ENTITY_AUTOFILLED" not in r.flags:
            if norm(r.g("F")) == "zaxbys restaurants":
                r.flag("ZAXBYS_CORPORATE", "proposal: Entity 'Zaxbys Company Restaurants' under Company \"Zaxby's (ZB)\"")
            else:
                r.flag("ZAXBYS_PATTERN_BREAK", f"Corporation Name '{r.g('F')}' / Parent Company Name '{g}' -> "
                       + (f"Entity '{r.g('F')}' gets its own Company" if r.g("F") else ""))
        if re.match(PREFIX, g.lower()) or re.match(r"^[A-Z][a-z]+ [A-Z][a-z]+ Group$", g):
            r.flag("PARENT_LABEL_IS_PERSON", f"'{g}'")
        if gkey(r) in group_franchisor_skipped:
            r.flag("COMPANY_FRANCHISOR_SKIPPED", f"'{cname(group_franchisor_skipped[gkey(r)])}' [{group_franchisor_skipped[gkey(r)]}]")
        if not chosen:
            sug = ai.get(group_label[gkey(r)])
            new_name = new_company_name(r)
            r.company_match = f"CREATE '{new_name}'" + (
                f" | AI suggests: {sug.get('suggestion')} ({sug.get('domain') or 'no domain'}, {sug.get('confidence')})"
                if sug and sug.get("suggestion") else " | AI: nothing found")
            r.flag("COMPANY_NOT_FOUND", f"will create '{new_name}'")
            continue
        r.company_id = chosen
        r.company_match = f"{cname(chosen)} [{chosen}] via {how}"
        if gkey(r) in merged_from:
            m = merged_from[gkey(r)]
            r.flag("COMPANY_MERGE_SURVIVOR", f"'{cname(m)}' [{m}] is merged into '{cname(chosen)}' [{chosen}] in the cleanup")
        others = [i for i in votes if i != chosen]
        if how == "name (loose)":
            r.flag("COMPANY_LOOSE_MATCH", f"'{g}' ~ '{cname(chosen)}'")
        if how.startswith("AI"):
            s = ai.get(group_label[gkey(r)]) or {}
            r.flag("COMPANY_AI_MATCH", f"AI: '{s.get('suggestion')}' ({s.get('domain')}, {s.get('confidence')}) = HubSpot '{cname(chosen)}'",
                   )
        same_name = [i for i in comp_by_norm.get(norm(cname(chosen)), set()) if i != chosen]
        if same_name:
            r.flag("COMPANY_AMBIGUOUS", f"'{cname(chosen)}' exists {len(same_name) + 1}x in HubSpot: "
                   + ", ".join(f"{i}" for i in [chosen] + same_name))
        strong = {"existing Entity's company", "name (exact)"}
        conflict = [i for i in others if norm(cname(i)) != norm(cname(chosen)) and methods[i] & strong]
        if conflict:
            r.flag("COMPANY_CONFLICT", "other candidates: " + "; ".join(
                f"{cname(i)} [{i}] via {', '.join(sorted(methods[i]))}" for i in conflict[:4]))
        if how.startswith("override"):
            r.flag("COMPANY_OVERRIDE", (TIM_GROUP_OVERRIDES.get(gkey(r)) or COMPANY_OVERRIDES[gkey(r)])[1])
        conf = CONFIRM_COMPANIES.get(norm(cname(chosen)))
        if conf:
            r.flag("COMPANY_CONFIRM", f"'{cname(chosen)}': {conf}")
        if norm(cname(chosen)) in all_entities_norm and norm(cname(chosen)) != norm(g):
            r.flag("PARENT_IS_ENTITY_COMPANY", f"proposed parent '{cname(chosen)}' is itself one of the legal entities (col F) in the sheet",
)
        if is_franchisor(chosen) and not how.startswith("override") and r.g("E") in ("Zaxby's", "Culver's", "Little Caesars", "Chick-Fil-A", "Wendy's", "McDonald's", "Burger King"):
            r.flag("COMPANY_IS_FRANCHISOR", f"'{cname(chosen)}'")
        ec = [i for i in r._entity_companies if i != chosen]
        if ec:
            r.flag("ENTITY_IS_COMPANY", "HubSpot Company " + ", ".join(f"'{cname(i)}' [{i}]" for i in ec)
                   + f" has this entity's name; in the new model '{r.g('F')}' is an Entity under '{cname(chosen)}'",
)
        if not companies.get(chosen, {}).get("name") or re.fullmatch(r"[\w-]+(\.[\w-]+)+", cname(chosen)):
            r.flag("COMPANY_NAME_BAD", f"matched company is named '{cname(chosen)}' -> renamed to '{group_label[gkey(r)]}' in cleanup")
        e = getattr(r, "_entity", None)
        if e:
            eids = {str(a["id"]) for a in e.get("associations", {}).get("companies", {}).get("results", [])}
            if eids and chosen not in eids:
                r.flag("ENTITY_COMPANY_CONFLICT", f"Entity linked to {', '.join(cname(i) for i in eids)}")

    # ---------------- contacts
    for r in rows:
        if r.action == "SKIP":
            continue
        for letter, name_letter, attr in (("O", "N", "poc_match"), ("Q", "P", "esc_match")):
            em = emails_in(r.g(letter))
            if not em:
                continue
            c = contacts.get(em[0])
            if not c:
                setattr(r, attr, f"NEW {em[0]}")
                r.flag("CONTACT_NEW", em[0])
                continue
            p = c["properties"]
            setattr(r, attr, f"{c['id']} {p.get('firstname') or ''} {p.get('lastname') or ''}".strip())
            r.flag("CONTACT_EXISTS", em[0])
            cids = [x for x in c["company_ids"] if x in companies]
            if r.company_id and cids and r.company_id not in cids and not (set(cids) & r._entity_companies):
                r.flag("CONTACT_OTHER_COMPANY", f"{em[0]} is linked to {', '.join(cname(x) for x in cids[:3])}")
            sheet_name = norm(r.g(name_letter))
            hs_name = norm(f"{p.get('firstname') or ''} {p.get('lastname') or ''}")
            if sheet_name and hs_name and difflib.SequenceMatcher(None, sheet_name, hs_name).ratio() < 0.6:
                r.flag("CONTACT_NAME_DIFF", f"{em[0]}: sheet '{r.g(name_letter)}' vs HubSpot '{p.get('firstname')} {p.get('lastname')}'")

    # rows the team answered: their open questions are closed
    for r in rows:
        if getattr(r, "team_answer", None):
            closed = [c for c in r.flags if FLAG_DEFS[c][0] == "TEAM"]
            for c in closed:
                del r.flags[c]
            r.flag("TEAM_ANSWERED", f"answer: {r.team_answer}" + (f" (closes {', '.join(closed)})" if closed else ""))

    global group_label_g
    group_label_g = group_label
    write_xlsx(rows, out_path, group_rows, group_result, cname, companies, stores, used_store_ids, entities, ai)


# ---------------------------------------------------------------- output
def write_xlsx(rows, out_path, group_rows, group_result, cname, companies, stores, used_store_ids, entities, ai):
    group_label = group_label_g
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    fills = {"SKIP": PatternFill("solid", fgColor="D9D9D9"), "TEAM": PatternFill("solid", fgColor="FCE8B2"),
             "INFO": PatternFill("solid", fgColor="D9EAF7"), "OK": PatternFill("solid", fgColor="D9EAD3")}
    head_fill = PatternFill("solid", fgColor="434343")
    head_font = Font(bold=True, color="FFFFFF")
    team_fill = PatternFill("solid", fgColor="FFF2CC")
    wb = Workbook()

    # README
    ws = wb.active
    ws.title = "README"
    counts = collections.Counter(r.level for r in rows)
    lines = [
        ["HubSpot import pre-check: Berry AI Stores Information -> HubSpot Stores"],
        [f"Generated {datetime.date.today()} from BerryBoard Config (read-only). Nothing has been imported."],
        [""],
        ["How to use"],
        ["0. Tab 'Team Review' is the only to-do: rows where we need a value only the team knows (e.g. the store number)."],
        ["1. Tab 'Audit': one row per source row. Flag columns on the left, the original data on the right."],
        ["2. Flag Level: TEAM = needs a value from the team; SKIP = not imported (test, internal, duplicate, empty); INFO = handled automatically (see Reason); OK = nothing found."],
        ["3. Tabs 'Parent Company Mapping' and 'HubSpot Cleanup' show what the import will link to and what we fix in HubSpot first. For reference only."],
        ["4. Tab 'Flag Summary': count per flag code, with what is done automatically."],
        [""],
        ["Matching rules (in order)"],
        ["Store: Berry Acronym (unique key) -> for HubSpot stores without acronym: same store number + entity -> else create. Rest ID = National Store Number without leading zeros ('0568' -> '568'); National Store Number keeps the original value."],
        ["Entity (= Corporation Name): exact normalized name (LLC/Inc./punctuation ignored) -> ≥90% similar = flagged, not merged -> else create."],
        ["Company (= Parent group): existing Entity's company -> exact company name -> owner contact (name in parent label) -> company of an existing POC/escalation contact -> company email domain -> loose name -> AI lookup landing on an existing company -> otherwise CREATE a new company named after the Parent Company Name."],
        ["   Email domains of free mail (gmail, yahoo, ...) and franchisors (zaxbys.com, 1788chicken.com, culvers.com, ...) are never used to match a company."],
        ["Contact: POC / escalation email looked up in HubSpot; found = linked; not found = created; then associated to the Store and the Company."],
        [""],
        ["Totals"],
        [f"Rows: {len(rows)}"],
    ] + [[f"{k}: {counts.get(k, 0)}"] for k in ("TEAM", "SKIP", "INFO", "OK")] + [
        [f"Planned actions: CREATE {sum(r.action == 'CREATE' for r in rows)}, UPDATE {sum(r.action.startswith('UPDATE') for r in rows)}, SKIP {sum(r.action == 'SKIP' for r in rows)}"],
    ]
    for l in lines:
        ws.append(l)
    for i in (1, 4, 12, 19):
        ws.cell(i, 1).font = Font(bold=True, size=13 if i == 1 else 11)
    ws.column_dimensions["A"].width = 160

    # Audit
    ws = wb.create_sheet("Audit")
    flag_cols = ["Source Row", "Flag Level", "Flag Codes", "Reason", "Suggested Fix", "HubSpot Action",
                 "Store Match (HubSpot)", "Entity Match", "Company Match", "POC Contact", "Escalation Contact",
                 "Team Decision", "Team Notes"]
    ws.append(flag_cols + [h.replace("\n", " ") for h in HEADERS])
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in rows:
        reasons = []
        for code, rs in r.flags.items():
            if FLAG_DEFS[code][0] in ("SKIP", "TEAM"):
                reasons.append(f"[{code}] " + (" | ".join(rs) if rs else FLAG_DEFS[code][1]))
        info = [c for c in r.flags if FLAG_DEFS[c][0] == "INFO"]
        codes = sorted(r.flags, key=lambda c: -LEVEL_ORDER[FLAG_DEFS[c][0]])
        vals = [r.num, r.level, ", ".join(codes), "\n".join(reasons) or "\n".join(f"[{c}] " + " | ".join(r.flags[c]) for c in info if r.flags[c])[:1500],
                "\n".join(dict.fromkeys(r.fixes)), r.action, r.store_match, r.entity_match, r.company_match,
                r.poc_match, r.esc_match, "", ""]
        ws.append(vals + [safe(x) for x in r.v])
        ws.cell(ws.max_row, 2).fill = fills[r.level]
        ws.cell(ws.max_row, 12).fill = team_fill
        ws.cell(ws.max_row, 13).fill = team_fill
    widths = [8, 10, 30, 60, 40, 16, 26, 34, 40, 26, 26, 22, 30]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for i in range(len(flag_cols) + 1, len(flag_cols) + len(HEADERS) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 16
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    dv = DataValidation(type="list", formula1='"Fixed in source sheet,Do not import,Discuss"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"L2:L{ws.max_row}")
    for row in ws.iter_rows(min_row=2, max_col=11):
        for c in row:
            c.alignment = Alignment(wrap_text=False, vertical="top")

    # Parent Company Mapping
    ws = wb.create_sheet("Parent Company Mapping")
    ws.append(["Review? (team)", "Parent Company Name (col G)", "Brand(s)", "# Stores", "Entities (col F)", "Proposed HubSpot Company",
               "Company ID", "Matched via", "Other candidates", "AI suggestion (not verified)", "AI domain / confidence / source",
               "Flag", "Team Decision", "Correct Company (if different)", "Team Notes"])
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
    _weak = lambda g: group_result[g][1] in ("owner contact (name in parent label)", "POC/escalation contact's company",
                                             "email domain") or group_result[g][1].startswith("override (Tim")
    for g, grs in sorted(group_rows.items(), key=lambda x: (not _weak(x[0]), -len(x[1]))):
        chosen, how, votes, methods = group_result[g]
        others = [i for i in votes if i != chosen]
        sug = ai.get(group_label[g]) or {}
        if not chosen:
            flag = "NOT FOUND"
        elif how.startswith("AI"):
            flag = "CHECK"
        elif norm(cname(chosen)) in CONFIRM_COMPANIES:
            flag = "CONFIRM"
        elif not companies.get(chosen, {}).get("name") or re.fullmatch(r"[\w-]+(\.[\w-]+)+", cname(chosen)):
            flag = "BAD COMPANY NAME"
        elif how == "name (loose)" or [i for i in others if norm(cname(i)) != norm(cname(chosen))]:
            flag = "CHECK"
        elif len(companies_named(cname(chosen), companies)) > 1:
            flag = "DUPLICATE IN HUBSPOT"
        else:
            flag = "OK"
        weak = how in ("owner contact (name in parent label)", "POC/escalation contact's company", "email domain")
        review = ("YES: matched via a contact / domain (check)" if weak else
                  "YES: changed by Tim (confirm)" if how.startswith("override (Tim") else "")
        ws.append([review, group_label[g] or "(empty)", ", ".join(sorted({r.g("E") for r in grs})), len(grs),
                   "; ".join(sorted({r.g("F") for r in grs}))[:500],
                   cname(chosen) if chosen else "— create new —", chosen or "", how,
                   "; ".join(f"{cname(i)} [{i}] ({', '.join(sorted(methods[i]))})" for i in others[:5]),
                   (sug.get("suggestion", "") + (f" — {sug['note']}" if sug.get("note") else "")) if sug else "",
                   " | ".join(x for x in (sug.get("domain"), sug.get("confidence"), sug.get("source")) if x) if sug else "",
                   flag, "", "", ""])
        ws.cell(ws.max_row, 12).fill = fills["OK"] if flag == "OK" else fills["INFO"]
        if review:
            ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor="FCE5CD")
        for col in (13, 14, 15):
            ws.cell(ws.max_row, col).fill = team_fill
    for i, w in enumerate([30, 34, 16, 9, 50, 34, 14, 30, 50, 40, 40, 20, 22, 30, 30], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:O{ws.max_row}"
    dv2 = DataValidation(type="list", formula1='"Approve,Use other company,Create new company,Discuss"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add(f"M2:M{ws.max_row}")

    # HubSpot cleanup
    ws = wb.create_sheet("HubSpot Cleanup")
    ws.append(["Object", "Record ID", "Name", "Why", "Proposed action", "Team Decision", "Team Notes"])
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
    for s in stores:
        p = s["properties"]
        nm = f"{p.get('store_acronym') or ''} {p.get('store_name') or ''}".strip()
        if re.search(r"TEST|TST", f"{p.get('store_acronym')} {p.get('store_name')} {p.get('entity_name')}", re.I):
            ws.append(["Store", s["id"], nm, "Test record", "Delete", "", ""])
        elif s["id"] not in used_store_ids:
            ws.append(["Store", s["id"], nm, "In HubSpot but no matching row in the sheet", "Check", "", ""])
    for e in entities:
        n = e["properties"].get("entity_name") or ""
        stores_n = len(e.get("associations", {}).get("p6913731_stores", {}).get("results", []))
        comps = e.get("associations", {}).get("companies", {}).get("results", [])
        if re.search(r"\bTEST\b", n):
            ws.append(["Entity", e["id"], n, "Test record", "Delete", "", ""])
        if len(comps) > 1:
            ws.append(["Entity", e["id"], n, f"Linked to {len(comps)} companies: " + ", ".join(f"{cname(c['id'])} [{c['id']}]" for c in comps), "Keep one", "", ""])
    for cid, c in companies.items():
        if re.match(r"^TEST\b", c.get("name") or ""):
            ws.append(["Company", cid, c.get("name"), "Test record", "Delete", "", ""])
    # badly named companies the import would link to
    bad = collections.defaultdict(list)
    for g, (chosen, how, votes, methods) in group_result.items():
        if chosen and (not companies.get(chosen, {}).get("name")
                       or re.fullmatch(r"[\w-]+(\.[\w-]+)+", cname(chosen))):
            bad[chosen].append(f"{group_label[g]} ({len(group_rows[g])} stores)")
    for cid, gs in bad.items():
        ws.append(["Company", cid, cname(cid), "Company has no name / is named like a domain; used as parent for: " + "; ".join(gs),
                   "Rename to the real group name", "", ""])
    for g, (cid, why) in COMPANY_OVERRIDES.items():
        ws.append(["Company", cid, cname(cid), why, "Rename + merge before import", "", ""])
    for cid, c in companies.items():
        if norm(c.get("name")) in ("zaxbys", "culvers") and cid not in {v[0] for v in COMPANY_OVERRIDES.values()}:
            ws.append(["Company", cid, c.get("name"), f"Named like the brand (domain {c.get('domain')}, {c.get('num_associated_contacts')} contacts): "
                       "may be a franchisee group under the brand name (like 1788 Chicken)", "Check", "", ""])
    for cid, c in companies.items():
        if norm(c.get("name")) in CONFIRM_COMPANIES:
            ws.append(["Company", cid, c.get("name"), CONFIRM_COMPANIES[norm(c.get("name"))], "Confirm with team", "", ""])
    # duplicate companies that the import would touch
    seen = set()
    for g, (chosen, how, votes, methods) in group_result.items():
        for cid in ([chosen] if chosen else []) + list(votes):
            same = [i for i in companies_named(cname(cid), companies) if i not in {v[0] for v in COMPANY_OVERRIDES.values()}]
            key = tuple(sorted(same))
            if len(same) > 1 and key not in seen:
                seen.add(key)
                ws.append(["Company", ", ".join(key), cname(cid),
                           f"{len(same)} companies with the same name; domains: " + ", ".join(str(companies[i].get('domain')) for i in key),
                           "Merge before import", "", ""])
    llc = collections.defaultdict(set)
    for r in rows:
        if r.action != "SKIP" and r.company_id:
            for i in getattr(r, "_entity_companies", set()):
                if i != r.company_id:
                    llc[i].add(r.company_id)
    for cid, parents in llc.items():
        ws.append(["Company", cid, cname(cid), "Named like a legal entity (LLC), which becomes an Entity in the new model; "
                   "parent group company: " + ", ".join(f"{cname(x)} [{x}]" for x in parents),
                   "Merge into the parent group company", "", ""])
    for r in rows:
        if "ENTITY_FUZZY" in r.flags:
            ws.append(["Entity", "", r.g("F"), f"Row {r.g('C')}: " + "; ".join(r.flags["ENTITY_FUZZY"]),
                       "Check: same entity? (import creates a new one)", "", ""])
    orange = PatternFill("solid", fgColor="FCE5CD")
    ws.cell(1, 8, "Related bullet in Team Review").fill, ws.cell(1, 8).font = head_fill, head_font
    for row in range(2, ws.max_row + 1):
        act, obj = ws.cell(row, 5).value, ws.cell(row, 1).value
        b = {"Merge into the parent group company": "1. LLC-named company -> becomes an Entity, merged into the group company",
             "Rename to the real group name": "2. Company with no name / domain as name -> renamed to the group name",
             "Merge before import": "3. Companies with the same name -> merged",
             "Rename + merge before import": "Q1 (1788 Chicken)"}.get(act)
        if act == "Check" and obj == "Company":
            b = "3. Brand-named company (Culvers / Zaxbys) -> not used as a franchisee parent"
        ws.cell(row, 8, b or "Other (test records, stores to check)")
        if b and b[0] in "123":
            for col in range(1, 9):
                ws.cell(row, col).fill = orange
    ws.auto_filter.ref = f"A1:H{ws.max_row}"
    for i, w in enumerate([10, 30, 40, 80, 20, 20, 30, 60], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Team Review: only what we cannot decide ourselves
    ws = wb.create_sheet("Team Review", 1)
    team = [r for r in rows if r.level == "TEAM" or (getattr(r, "team_answer", None) and r.action != "SKIP")]
    fc = collections.Counter(c for r in rows for c in r.flags)
    n = lambda *codes: sum(1 for r in rows if any(c in r.flags for c in codes))
    conf_rows = [r for r in rows if "COMPANY_OVERRIDE" in r.flags]
    new_groups = sum(1 for g, v in group_result.items() if not v[0])
    n_open = sum(1 for r in team if r.level == "TEAM")
    ws.append([f"TEAM REVIEW: 3 decisions (answered) + {len(team)} stores: {len(team) - n_open} answered, {n_open} still open. "
               "Fix values in BerryBoard Config (or write in 'Answer'). Everything else is handled automatically (list at the bottom)."])
    ws.append([])
    ws.append(["A. Decisions for the team", "", "", "", "", "", "Proposal", "Answer"])
    for c in ws[ws.max_row]:
        c.fill, c.font = head_fill, head_font
    imported = [r for r in rows if r.action != "SKIP"]
    stc = collections.Counter(r.g("CF") or "no status" for r in imported)
    rgc = collections.Counter(r.g("B") or "no region" for r in imported)
    for q, prop in [
        ("Q1. Which HubSpot company is the parent of the 1788 Chicken stores?\n"
         f"Facts: {len(conf_rows)} stores in the sheet have the parent \"Credit to CTC\". Their POC emails end in @1788chicken.com.\n"
         "HubSpot has 2 companies for this group:\n"
         "- Company A: \"Zaxbys\" [22307476763]. Domain 1788chicken.com. 144 contacts. The name is wrong.\n"
         "- Company B: \"1788 Chicken\" [30660696464]. No domain. 2 contacts.\n"
         "Example: store ZBCT18 (Hattiesburg, MS) has the POC louie@1788chicken.com. In HubSpot, this contact is in Company A.\n"
         "Tell us: (1) Which company do we keep? (2) What is the correct name of this company?",
         "Keep Company A. Change its name to \"1788 Chicken\". Merge Company B into Company A. Link the stores to Company A."),
        ("Q2. Do we import stores that are not active?\n"
         "Stores in the sheet, by Location Status (test rows not counted): "
         + ", ".join(f"{k} {v}" for k, v in stc.most_common()) + ".\n"
         "Example: store SPL2 (Little Caesars, Providence, UT) has the status Churn. Do we put it in HubSpot?\n"
         "Tell us for each status: import, or do not import. (Churn? Store Transfer? Cancelled?)",
         "Import all stores. Keep the status in the field Location Status. Then you can filter churned stores in HubSpot."),
        ("Q3. Do we import stores outside the USA?\n"
         "Stores in the sheet, by region: " + ", ".join(f"{k} {v}" for k, v in rgc.most_common()) + ".\n"
         "Example: store MD1 (McDonald's Taiwan, 重北一) is in Taiwan. It has the status Churn.\n"
         "Tell us: import, or do not import.",
         "Import. Set the field Country to TW or MX."),
    ]:
        ws.append([q, "", "", "", "", "", prop, DECISION_ANSWERS.get(q[:2], "")])
        ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=6)
        ws.row_dimensions[ws.max_row].height = 15 * (q.count("\n") + 2)
        for c in ws[ws.max_row]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(ws.max_row, 8).fill = team_fill
    ws.append([])
    ws.append(["B. Rows: Sheet Row", "Berry Acronym", "Brand", "Store Name", "Store Address", "Corporation Name", "What we need", "Answer"])
    hdr = ws.max_row
    for c in ws[hdr]:
        c.fill, c.font = head_fill, head_font
    for r in sorted(team, key=lambda x: x.num):
        need = []
        for code in r.flags:
            if FLAG_DEFS[code][0] == "TEAM":
                need.append({"REST_ID_MISSING": "National Store Number (Rest ID)",
                             "STORE_NUMBER_SUSPECT": f"Real National Store Number (now '{r.g('H')}')",
                             "DUP_ACRONYM": "Which row is right (acronym used twice)",
                             "SAME_STORE_NUMBER": "Two real stores, or a duplicate? " + "; ".join(r.flags.get("SAME_STORE_NUMBER", [])),
                             "STATE_CONFLICT": "Which state is right? " + "; ".join(r.flags.get("STATE_CONFLICT", [])),
                             "MAPS_LINK_OTHER_PLACE": "Correct Google Maps link? " + "; ".join(r.flags.get("MAPS_LINK_OTHER_PLACE", [])),
                             "ZAXBYS_CORPORATE": "Corporate store: link to Company \"Zaxby's (ZB)\"? (proposal)",
                             "BRAND_INVALID": f"Brand ('{r.g('E')}' is not a HubSpot option)"}.get(code, code))
        if not need and getattr(r, "team_answer", None):
            need = ["(answered) " + "; ".join(x for x in r.flags.get("TEAM_ANSWERED", []) if not x.startswith("answer:"))]
        ws.append([r.num, r.g("C"), r.g("E"), r.g("I"), r.g("K"), r.g("F"), "; ".join(need), getattr(r, "team_answer", "") or ""])
        ws.cell(ws.max_row, 8).fill = team_fill
    ws.append([])
    ws.append(["Decided automatically (no action needed; tell us if any of these is wrong)"])
    dec_hdr = ws.max_row
    decided = [
        f"Test / strikethrough / internal (PREVIEW, HQ, Berry AI) and empty rows are not imported: {n('TEST_STRIKETHROUGH', 'TEST_INTERNAL', 'EMPTY_ROW')} rows.",
        f"Rows with the same Berry Acronym are merged (latest Sales Order Date kept, blanks filled from the other row): {n('DUPLICATE_ROW_SKIPPED')} rows dropped.",
        "Addresses are imported as is. Missing state is taken from the address, or filled by AI (ZBFM2 NC, ZBCW2 FL) (a State column that disagrees with the address is in the table above).",
        f"Values that do not fit a HubSpot field ('TBD' emails, text in a number/date field, unknown dropdown values) are left empty; clear date typos are fixed (e.g. 2024/1025 -> 2024-10-25): {n('VALUE_INVALID', 'DATE_OUT_OF_RANGE', 'EMAIL_INVALID')} rows with an empty field, {n('VALUE_AUTOFIX')} rows auto-fixed.",
        "Google Maps links with a different ZIP than the address are imported as is (links pointing to another business are in the table above).",
        f"Stores already in HubSpot are updated; when values differ, the sheet wins (e.g. Rest ID '0832' -> '832'): {n('EXISTS_IN_HUBSPOT', 'POSSIBLE_EXISTING')} stores.",
        f"Store Transfer pairs (old + new acronym, same store number) are imported as two Stores: {n('STORE_TRANSFER_PAIR')} rows.",
        "Corporation Name and Parent both \"Zaxby's (ZB)\": one Entity + one Company \"Zaxby's (ZB)\" (decided by Devin).",
        "Companies named after a single LLC become Entities and are merged into their parent group company (list in 'HubSpot Cleanup').",
        "Companies with no name or a domain as name are renamed to the group name (list in 'HubSpot Cleanup').",
        "Brand-named companies ('Culvers', 'Zaxbys') are never used as a franchisee's parent; duplicates with the same name are merged (list in 'HubSpot Cleanup').",
        f"Parent groups not found in HubSpot get a new company named after Parent Company Name (or the entity when empty): {new_groups} new companies.",
        f"Empty Corporation Name filled from other rows with the same POC email: {n('ENTITY_AUTOFILLED')} rows. Store Name that is only a number is replaced by the city from the store number.",
        "POC / escalation emails: existing contact linked, otherwise a new contact is created; both linked to the Store and the Company.",
    ]
    for d in decided:
        ws.append(["• " + d])
    for c in (ws.cell(1, 1), ws.cell(dec_hdr, 1)):
        c.font = Font(bold=True, size=12)
    for i, w in enumerate([10, 16, 14, 22, 45, 32, 38, 30], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=hdr, max_row=hdr + len(team)):  # rows table
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    # Flag summary
    ws = wb.create_sheet("Flag Summary")
    ws.append(["Flag Code", "Level", "# Rows", "Meaning"])
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
    fc = collections.Counter(c for r in rows for c in r.flags)
    for code, (lvl, meaning) in sorted(FLAG_DEFS.items(), key=lambda x: (-LEVEL_ORDER[x[1][0]], -fc[x[0]])):
        ws.append([code, lvl, fc.get(code, 0), meaning])
        ws.cell(ws.max_row, 2).fill = fills[lvl]
    for i, w in enumerate([28, 10, 8, 120], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    wb.move_sheet("Flag Summary", offset=0)
    wb.save(out_path)
    print("levels", dict(counts))
    print("flags", fc.most_common())
    print("actions", collections.Counter(r.action.split()[0] for r in rows))
    print("groups", collections.Counter(("found" if v[0] else "not found") for v in group_result.values()))


def companies_named(name, companies):
    n = norm(name)
    return [i for i, c in companies.items() if norm(c.get("name")) == n] if n else []


def safe(x):
    x = str(x)
    return "'" + x if x[:1] in ("=", "+") else x


HEADERS = ["Number", "Region", "Berry Acronym", "Group", "Brand Name", "Corporation Name", "BerryBoard Parent Company Name", "National Store Number", "Store Name", "Google Maps Link", "Store Address", "Whether it is a new store opening(X/V)", "Is the store's loop timer broken?(-/V)", "POC Name", "POC Email", "Escalation Name", "Escalation Email", "DT Available", "State", "Sales Order Date", "Has Drive-thru Timer", "metric_settings.\ndrivethru_qop_combination", "metric_settings.drivethru_lane_type", "Queue Lane Type", "Order Lane Type", "Production Lane Type", "line_busting", "pull_forward", "curbside", "escape_door", "Has Counter Timer", "Need POS API Data", "Security Camera", "Loss Prevention", "metric_settings.\ndrivethru_count_type", "revenue_lost_per_car", "revenue_lost_per_guest", "Corp ID", "Brand ID\n(prod bbb)", "Branch ID", "Timezone", "TZ", "metric_settings.agg", "DT Queuing Count Maximum", "Business Hour\nMon", "Business Hour\nTue", "Business Hour\nWed", "Business Hour\nThu", "Business Hour\nFri", "Business Hour\nSat", "Business Hour\nSun", "Business Hour\nOthers", "# of DT Cameras Installed", "# of CT Cameras Installed", "Hardware\nUsed", "Wifi Dongle", "Site Survey Date", "Site Survey Time", "Site Survey Calendar Event", "Expected Installation Date", "Actual Installation Date", "Installation Calendar Event", "Installation Vendor", "Work Order", "Site Survey Invoice", "Installation Invoice", "Installation Technician", "Deliverables", "Berryboard set up done (already open the ticket to the SW team - the date when the ticket was filed)", "Berryboard set up done", "System setup done\n(including video recording setup)", "camera checked done", "camera zoom-in done", "SW DT realtime dashboard backend setup", "Responsible ML Engineer", "DT - early window time go live date", "DT-System go live date", "DT-Line Busting go live date", "CJ-System go live date", "DT- Sales Order Date(T) to go live(BT) ", "DT- Sales Order Date(T) to install date(BD)", "DT- install date(BD) to go live(BT) ", "Location on SmartSheet? (Zaxbys Only)", "Location Status", "Start time of data availability\n(local date)", "data delay (in days)", "Churn - Counter Timer Churn Date", "Churn - Counter Timer Service Shutdown Date", "Churn - Drive-thru Timer Churn Date", "Churn - Counter Timer Service Shutdown Date", "Churn - Security Churn Date", "Churn - Security Service Shutdown Date", "Churn - Loss Prevention Churn Date", "Churn - Loss Prevention Service Shutdown Date", "Jira PM Ready", "PM Ready Date", "Jira Issue Key", "Installation Guide Link", "Hardware Order Link", "Tracking Number", "Hardware Delivery ETA", "Number of Security Cameras", "Product", "Updated Hardware Warranty Notes", "Transferred Store End Date", "New Store Berry Acronym", "AI Loss Prevention", "Security Camera service scope", "Days of Storage", "Special requirements for camera specs(if needed)", "Install Preference", "Monitors ", "Deployment Group", "3PD", "Sales Order Provided Date", "How many Existing Security Cameras? (if applicable)", "How many Exterior Security Cameras? (if applicable)", "Number of Interior Cameras (calculated)", "How many Walk-In Cooler/Freezer Security Cameras? (if applicable)", "(col DP)"]

if __name__ == "__main__":
    main(*sys.argv[1:6])
