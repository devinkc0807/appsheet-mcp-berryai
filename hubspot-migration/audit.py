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
    return g.strip().lower().replace("’", "'") in PLACEHOLDER_PARENTS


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
                              "Rename it, merge '1788 Chicken' [30660696464] into it."),
}

# Store acronym -> (state, why): states filled by AI where the sheet has none.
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
LEVEL_ORDER = {"BLOCKER": 3, "REVIEW": 2, "INFO": 1, "OK": 0}
FLAG_DEFS = {
    # code: (level, meaning)
    "TEST_STRIKETHROUGH": ("BLOCKER", "Row is struck through in the source sheet: test / removed store. Do not import."),
    "STRUCK_VALUE": ("REVIEW", "One cell (or part of it) is struck through: confirm whether that value should be deleted."),
    "TEST_INTERNAL": ("BLOCKER", "Internal / demo row (PREVIEW*, HQ*, Berry Preview brand or Berry AI entity). Do not import as a customer store."),
    "EMPTY_ROW": ("BLOCKER", "No Berry Acronym (the unique key). Cannot import."),
    "DUP_ACRONYM": ("BLOCKER", "Berry Acronym appears on more than one row. The key must be unique: keep one row."),
    "DUP_BRANCH_ID": ("REVIEW", "Same BerryBoard Branch ID on another row (likely a copy-pasted row)."),
    "REST_ID_MISSING": ("BLOCKER", "National Store Number (= Rest ID, required in HubSpot) is empty, '-' or N/A."),
    "SAME_STORE_NUMBER": ("REVIEW", "Same Brand + National Store Number on another row, and it is not an old/new Store Transfer pair."),
    "STORE_TRANSFER_PAIR": ("INFO", "Same Brand + National Store Number as another row; one of them is a Store Transfer. Expected: imported as 2 Store records (one per acronym)."),
    "STORE_NAME_SUSPECT": ("REVIEW", "Store Name looks wrong (a number, equal to the store number, or a brand name). Possibly swapped with National Store Number."),
    "STORE_NUMBER_SUSPECT": ("REVIEW", "National Store Number has no digits: possibly swapped with Store Name."),
    "BRAND_INVALID": ("BLOCKER", "Brand is not one of the HubSpot Brand options."),
    "COUNTRY_INVALID": ("REVIEW", "Region cannot be mapped to a HubSpot Country (US/TW/MX)."),
    "STATE_FROM_ADDRESS": ("INFO", "State column is empty; state will be taken from the address."),
    "STATE_NORMALIZED": ("INFO", "State written as a full name; will be converted to the 2-letter code."),
    "STATE_CONFLICT": ("REVIEW", "State column and the state in the address disagree."),
    "STATE_MISSING": ("REVIEW", "US store with no state in the State column or the address."),
    "ADDRESS_INCOMPLETE": ("INFO", "Address is missing a ZIP, a state, or looks invalid. Imported as is (team decision)."),
    "ADDRESS_MISSING": ("INFO", "Store Address is empty."),
    "MAPS_LINK_MISSING": ("INFO", "No Google Maps URL (empty or plain text without a link)."),
    "MAPS_LINK_MISMATCH": ("REVIEW", "Google Maps link points to a different address than Store Address."),
    "MAPS_LINK_OTHER_PLACE": ("REVIEW", "Google Maps link points to a business that is not this brand."),
    "EMAIL_INVALID": ("REVIEW", "Contact email cell does not contain a valid email."),
    "MULTI_EMAIL": ("REVIEW", "Several emails in one cell: only the first becomes the contact email; confirm which one."),
    "POC_MISSING": ("INFO", "No POC email: no primary contact will be created or linked."),
    "VALUE_INVALID": ("REVIEW", "A value cannot be stored in its HubSpot field type (date, number, yes/no, dropdown or URL). See reason."),
    "VALUE_AUTOFIX": ("INFO", "Value converted automatically on import (date format, typo, vendor/timezone alias). See reason."),
    "VALUE_DROPPED": ("INFO", "A status word or unsupported value in a typed field (e.g. 'Self' / 'Pending' in a date column) is left empty on import."),
    "VALUE_TYPO": ("INFO", "A value has a likely typo; suggested fix given."),
    "DATE_OUT_OF_RANGE": ("REVIEW", "Date is outside 2019-2027: likely a typo."),
    "STATUS_MISSING": ("REVIEW", "Location Status (License Status - DT Timer) is empty."),
    "CHURN_DATE_BUT_ACTIVE": ("REVIEW", "Status is Active but a DT churn/shutdown date is filled."),
    "TRANSFER_NO_NEW_ACRONYM": ("INFO", "Status is Store Transfer but 'New Store Berry Acronym' is empty."),
    "TRANSFER_TARGET_UNKNOWN": ("REVIEW", "'New Store Berry Acronym' does not exist in the sheet."),
    "EXISTS_IN_HUBSPOT": ("INFO", "This store already exists in HubSpot: it will be UPDATED, not created."),
    "EXISTS_DIFFERENT": ("REVIEW", "Store exists in HubSpot but key values differ (see reason). Decide which one is right."),
    "POSSIBLE_EXISTING": ("INFO", "A HubSpot store without an acronym has the same store number and entity: probably the same store. Will be updated (and given the acronym) unless rejected."),
    "ENTITY_MISSING": ("REVIEW", "Corporation Name (entity) is empty: the store cannot be linked to an Entity."),
    "ENTITY_FUZZY": ("REVIEW", "Entity name is very close to an existing HubSpot Entity but not identical. Same entity?"),
    "ENTITY_PARENT_SPLIT": ("INFO", "The same entity name appears under different Parent Company names in the sheet."),
    "ENTITY_COMPANY_CONFLICT": ("INFO", "Existing HubSpot Entity is linked to a different company than the one matched for this row."),
    "PARENT_PLACEHOLDER": ("INFO", "Parent Company Name is empty or a placeholder like \"Zaxby's (ZB)\": the real franchisee group is unknown. Matched per entity instead."),
    "COMPANY_AI_MATCH": ("INFO", "No direct match; an AI web lookup found the group's name/domain and it matches an existing HubSpot company. Confirm."),
    "COMPANY_NOT_FOUND": ("INFO", "No existing HubSpot company for the parent group: a new company is created with the Parent Company Name (col G), or the entity name when col G is empty."),
    "ZAXBYS_PATTERN_BREAK": ("REVIEW", "Zaxby's row where only one of Corporation Name / Parent Company Name is \"Zaxby's (ZB)\" (the usual pattern is both or neither)."),
    "COMPANY_LOOSE_MATCH": ("INFO", "Company matched only on a loose name (prefix / 'Group' etc. removed). Confirm."),
    "COMPANY_AMBIGUOUS": ("INFO", "More than one existing HubSpot company fits (duplicates in HubSpot). Pick one; the others should be merged."),
    "COMPANY_CONFLICT": ("INFO", "Different matching methods point to different companies (e.g., name vs contact email domain)."),
    "ENTITY_IS_COMPANY": ("INFO", "HubSpot already has a Company with this legal entity's name (entity-level company). Decide how it relates to the parent group company."),
    "COMPANY_NAME_BAD": ("INFO", "Matched HubSpot company has no name or is named like a domain (e.g. 'zaxmail.com')."),
    "COMPANY_OVERRIDE": ("INFO", "Parent company set by an explicit rule (see Team Review / reason)."),
    "DUPLICATE_ROW_SKIPPED": ("INFO", "Duplicate of another row (same acronym + branch ID); this row is not imported."),
    "DUPLICATE_ROW_KEPT": ("INFO", "Duplicate rows merged into this one: kept the latest, blanks filled from the dropped row."),
    "STATE_AI_FILLED": ("INFO", "State was missing; filled by AI from the address / public records (see reason)."),
    "COMPANY_CONFIRM": ("INFO", "Matched company is on the team's to-confirm list (see reason)."),
    "PARENT_IS_ENTITY_COMPANY": ("INFO", "The company proposed as parent group is actually one of the legal entities (an LLC that is also a store's Corporation Name)."),
    "COMPANY_IS_FRANCHISOR": ("REVIEW", "Matched company is the franchisor / brand HQ, not the franchisee group."),
    "PARENT_LABEL_IS_PERSON": ("INFO", "Parent Company Name is an internal label (e.g., 'ZB - Name'), not a legal company name."),
    "CONTACT_EXISTS": ("INFO", "POC / escalation email already exists as a HubSpot contact: it will be linked, not created."),
    "CONTACT_NEW": ("INFO", "POC / escalation email not in HubSpot: a new contact will be created."),
    "CONTACT_OTHER_COMPANY": ("INFO", "Existing contact is linked to a different company than this store's company."),
    "CONTACT_NAME_DIFF": ("INFO", "Existing contact's name in HubSpot differs from the name in the sheet."),
    "CONTACT_NAME_IN_EMAIL_CELL": ("REVIEW", "Name/email columns look swapped or mixed."),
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
        return any(c in self.flags for c in ("TEST_STRIKETHROUGH", "TEST_INTERNAL", "EMPTY_ROW", "DUPLICATE_ROW_SKIPPED"))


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
    rows = [r for r in rows if any(x.strip() for x in r.v)]

    # De-duplicate rows with the same acronym AND branch ID: keep the row with the latest Sales Order Date
    # (later in the sheet on a tie), fill its blank cells from the dropped row(s).
    dup_groups = collections.defaultdict(list)
    for r in rows:
        if r.g("C") and r.g("AN"):
            dup_groups[(r.g("C").upper(), r.g("AN"))].append(r)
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
            other.flag("DUPLICATE_ROW_SKIPPED", f"same acronym + branch ID as row {keep.num}, which is kept (latest sales order)")
            keep.flag("DUPLICATE_ROW_KEPT", f"row {other.num} dropped; filled from it: {', '.join(filled) or 'nothing'}"
                      + (f"; it had different values: {'; '.join(diffs[:8])}" if diffs else ""))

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
                r.flag("STRUCK_VALUE", f"{col_letter(j)} ({HEADERS[j]}) is {'partly ' if kind == 'part' else ''}struck through: '{r.v[j][:60]}'",
                       f"Delete struck value in {col_letter(j)}?")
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
                    r.flag("SAME_STORE_NUMBER", f"same {r.g('E')} store number '{nsn}' as {txt}",
                           "Check whether this is a duplicate row or a wrong store number.")
            if not re.search(r"\d", nsn):
                r.flag("STORE_NUMBER_SUSPECT", f"National Store Number '{nsn}' has no digits")
        name = r.g("I")
        nsn_tail = re.sub(r"^.*_", "", nsn)
        if name and (re.fullmatch(r"[\d_\-]+", name) or name == nsn or name == nsn_tail):
            r.flag("STORE_NAME_SUSPECT", f"Store Name '{name}' (store number '{nsn}')",
                   "Set Store Name to the location/city name.")
        if not name:
            r.flag("STORE_NAME_SUSPECT", "Store Name is empty", "Fill Store Name.")
        # brand / country
        if r.g("E") not in options.get("brand", []):
            r.flag("BRAND_INVALID", f"Brand '{r.g('E')}' not in HubSpot options")
        region = r.g("B")
        country = FIELDS["B"][2].get(region)
        if not country:
            r.flag("COUNTRY_INVALID", f"Region '{region}'", "Set Region to USA / TW / Mexico.")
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
                    r.flag("MAPS_LINK_MISMATCH", f"link '{target}' vs address '{addr}' ({', '.join(bad)} differ)",
                           "Fix the Google Maps link or the address.")
            elif kind == "place":
                kws = BRAND_KEYWORDS.get(r.g("E"), [])
                if kws and not any(k in target.lower() for k in kws):
                    r.flag("MAPS_LINK_OTHER_PLACE", f"link points to '{target}'", "Fix the Google Maps link.")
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
                    r.flag("DATE_OUT_OF_RANGE", f"{label}: {raw}")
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
                r.flag("EXISTS_DIFFERENT", "; ".join(diffs),
                       "Decide: overwrite HubSpot with the sheet value, or fix the sheet.")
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
        r._entity_companies = set(comp_by_norm.get(norm(r.g("F")), set())) if r.g("F") else set()

    def company_candidates(r):
        cands = collections.OrderedDict()  # method -> set(ids)
        e = getattr(r, "_entity", None)
        if e:
            ids = {str(a["id"]) for a in e.get("associations", {}).get("companies", {}).get("results", [])}
            if ids:
                cands["existing Entity's company"] = ids
        cids = set()
        ent_n = norm(r.g("F"))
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
        if g in COMPANY_OVERRIDES:
            cid, why = COMPANY_OVERRIDES[g]
            chosen, how = cid, "override (see Team Review)"
            votes[cid] += 1
            methods[cid].add(how)
        group_result[g] = (chosen, how, votes, methods)

    for r in rows:
        if r.action == "SKIP":
            continue
        g = r.g("G")
        chosen, how, votes, methods = group_result[gkey(r)]
        if is_placeholder_parent(g):
            r.flag("PARENT_PLACEHOLDER", f"Parent Company Name is '{g}'")
        zb = lambda s: norm(s) in ("zaxbys zb",)
        if r.g("E") == "Zaxby's" and zb(r.g("F")) != zb(g):
            r.flag("ZAXBYS_PATTERN_BREAK", f"Corporation Name '{r.g('F')}' / Parent Company Name '{g}'",
                   "Fill both with the real entity/group, or both with \"Zaxby's (ZB)\".")
        if re.match(PREFIX, g.lower()) or re.match(r"^[A-Z][a-z]+ [A-Z][a-z]+ Group$", g):
            r.flag("PARENT_LABEL_IS_PERSON", f"'{g}'")
        if not chosen:
            sug = ai.get(group_label[gkey(r)])
            new_name = r.g("F") if is_placeholder_parent(g) and r.g("F") else (group_label[gkey(r)] or r.g("F") or r.g("C"))
            r.company_match = f"CREATE '{new_name}'" + (
                f" | AI suggests: {sug.get('suggestion')} ({sug.get('domain') or 'no domain'}, {sug.get('confidence')})"
                if sug and sug.get("suggestion") else " | AI: nothing found")
            r.flag("COMPANY_NOT_FOUND", f"will create '{new_name}'")
            continue
        r.company_id = chosen
        r.company_match = f"{cname(chosen)} [{chosen}] via {how}"
        others = [i for i in votes if i != chosen]
        if how == "name (loose)":
            r.flag("COMPANY_LOOSE_MATCH", f"'{g}' ~ '{cname(chosen)}'")
        if how.startswith("AI"):
            s = ai.get(group_label[gkey(r)]) or {}
            r.flag("COMPANY_AI_MATCH", f"AI: '{s.get('suggestion')}' ({s.get('domain')}, {s.get('confidence')}) = HubSpot '{cname(chosen)}'",
                   "Confirm the AI match on 'Parent Company Mapping'.")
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
            r.flag("COMPANY_OVERRIDE", COMPANY_OVERRIDES[gkey(r)][1])
        conf = CONFIRM_COMPANIES.get(norm(cname(chosen)))
        if conf:
            r.flag("COMPANY_CONFIRM", f"'{cname(chosen)}': {conf}", "Team: confirm or pick the right company.")
        if norm(cname(chosen)) in all_entities_norm and norm(cname(chosen)) != norm(g):
            r.flag("PARENT_IS_ENTITY_COMPANY", f"proposed parent '{cname(chosen)}' is itself one of the legal entities (col F) in the sheet",
                   "Pick/create a group-level company for this parent instead.")
        if is_franchisor(chosen) and not how.startswith("override") and r.g("E") in ("Zaxby's", "Culver's", "Little Caesars", "Chick-Fil-A", "Wendy's", "McDonald's", "Burger King"):
            r.flag("COMPANY_IS_FRANCHISOR", f"'{cname(chosen)}'")
        ec = [i for i in r._entity_companies if i != chosen]
        if ec:
            r.flag("ENTITY_IS_COMPANY", "HubSpot Company " + ", ".join(f"'{cname(i)}' [{i}]" for i in ec)
                   + f" has this entity's name; in the new model '{r.g('F')}' is an Entity under '{cname(chosen)}'",
                   "Decide: keep that Company (link the Entity to it) or merge it into the parent company.")
        if not companies.get(chosen, {}).get("name") or re.fullmatch(r"[\w-]+(\.[\w-]+)+", cname(chosen)):
            r.flag("COMPANY_NAME_BAD", f"matched company is named '{cname(chosen)}'", "Rename the HubSpot company to its legal/group name.")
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

    fills = {"BLOCKER": PatternFill("solid", fgColor="F4C7C3"), "REVIEW": PatternFill("solid", fgColor="FCE8B2"),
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
        ["0. Start with tab 'Team Review': 5 group decisions + the short list of rows that need a human."],
        ["1. Tab 'Audit': one row per source row. Flag columns are on the left, the original data on the right."],
        ["2. Flag Level: BLOCKER = cannot import as-is; REVIEW = team must decide; INFO = handled automatically (auto-fix, auto-match or create new), no action needed; OK = nothing found."],
        ["3. Fill 'Team Decision' (dropdown) and 'Team Notes' for BLOCKER and REVIEW rows. Fix source data in BerryBoard Config when the decision is 'Fix in source sheet'."],
        ["4. Tab 'Parent Company Mapping': one line per Parent Company Name. Decide here which HubSpot company each group links to (once, not per store)."],
        ["5. Tab 'HubSpot Cleanup': records already in HubSpot that should be deleted/merged before the import."],
        ["6. Tab 'Flag Summary': count per flag code, with its meaning."],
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
    ] + [[f"{k}: {counts.get(k, 0)}"] for k in ("BLOCKER", "REVIEW", "INFO", "OK")] + [
        [f"Planned actions: CREATE {sum(r.action == 'CREATE' for r in rows)}, UPDATE {sum(r.action.startswith('UPDATE') for r in rows)}, SKIP {sum(r.action == 'SKIP' for r in rows)}"],
    ]
    for l in lines:
        ws.append(l)
    for i in (1, 4, 13, 20):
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
            if FLAG_DEFS[code][0] in ("BLOCKER", "REVIEW"):
                reasons.append(f"[{code}] " + (" | ".join(rs) if rs else FLAG_DEFS[code][1]))
        info = [c for c in r.flags if FLAG_DEFS[c][0] == "INFO"]
        codes = sorted(r.flags, key=lambda c: -LEVEL_ORDER[FLAG_DEFS[c][0]])
        vals = [r.num, r.level, ", ".join(codes), "\n".join(reasons) or ("INFO only: " + ", ".join(info) if info else ""),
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
    dv = DataValidation(type="list", formula1='"Approve as-is,Apply suggested fix,Fix in source sheet,Exclude (test/invalid),Discuss"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"L2:L{ws.max_row}")
    for row in ws.iter_rows(min_row=2, max_col=11):
        for c in row:
            c.alignment = Alignment(wrap_text=False, vertical="top")

    # Parent Company Mapping
    ws = wb.create_sheet("Parent Company Mapping")
    ws.append(["Parent Company Name (col G)", "Brand(s)", "# Stores", "Entities (col F)", "Proposed HubSpot Company",
               "Company ID", "Matched via", "Other candidates", "AI suggestion (not verified)", "AI domain / confidence / source",
               "Flag", "Team Decision", "Correct Company (if different)", "Team Notes"])
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
    for g, grs in sorted(group_rows.items(), key=lambda x: -len(x[1])):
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
        ws.append([group_label[g] or "(empty)", ", ".join(sorted({r.g("E") for r in grs})), len(grs),
                   "; ".join(sorted({r.g("F") for r in grs}))[:500],
                   cname(chosen) if chosen else "— create new —", chosen or "", how,
                   "; ".join(f"{cname(i)} [{i}] ({', '.join(sorted(methods[i]))})" for i in others[:5]),
                   (sug.get("suggestion", "") + (f" — {sug['note']}" if sug.get("note") else "")) if sug else "",
                   " | ".join(x for x in (sug.get("domain"), sug.get("confidence"), sug.get("source")) if x) if sug else "",
                   flag, "", "", ""])
        ws.cell(ws.max_row, 11).fill = {"OK": fills["OK"], "CHECK": fills["REVIEW"], "NOT FOUND": fills["REVIEW"],
                                        "DUPLICATE IN HUBSPOT": fills["REVIEW"], "BAD COMPANY NAME": fills["REVIEW"], "CONFIRM": fills["REVIEW"]}[flag]
        for col in (12, 13, 14):
            ws.cell(ws.max_row, col).fill = team_fill
    for i, w in enumerate([34, 16, 9, 50, 34, 14, 30, 50, 40, 40, 20, 22, 30, 30], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:N{ws.max_row}"
    dv2 = DataValidation(type="list", formula1='"Approve,Use other company,Create new company,Discuss"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add(f"L2:L{ws.max_row}")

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
    for i, w in enumerate([10, 30, 40, 80, 20, 20, 30], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Team Review: the short list
    ws = wb.create_sheet("Team Review", 1)
    act = [r for r in rows if r.level in ("BLOCKER", "REVIEW")]
    fc = collections.Counter(c for r in rows for c in r.flags)
    def n_with(*codes):
        return sum(1 for r in rows if any(c in r.flags for c in codes))
    zb_rows = [r for r in rows if r.action != "SKIP" and norm(r.g("F")) == "zaxbys zb" and norm(r.g("G")) == "zaxbys zb"]
    conf_rows = [r for r in rows if "COMPANY_OVERRIDE" in r.flags]
    new_groups = sum(1 for g, v in group_result.items() if not v[0])
    ws.append(["TEAM REVIEW — only what needs a human. Everything else is handled automatically (see INFO in the Audit tab)."])
    ws.append(["Decided (Devin, 18 Dec): test/strikethrough rows are not imported; incomplete addresses are imported as is; "
               "duplicate rows (same acronym + branch ID) are merged automatically; missing states filled by AI."])
    ws.append([f"{len(act)} rows need a look ({sum(r.level == 'BLOCKER' for r in rows)} BLOCKER, {sum(r.level == 'REVIEW' for r in rows)} REVIEW) + {5} group decisions below."])
    ws.append([])
    ws.append(["A. Group decisions (one answer each)", "", "Default if no answer", "Team Decision"])
    decisions = [
        ("D1", f"{len(zb_rows)} Zaxby's stores have Corporation Name AND Parent Company = \"Zaxby's (ZB)\": one Entity + one Company \"Zaxby's (ZB)\".",
         "DECIDED (Devin, 18 Dec): yes"),
        ("D2", f"{len(conf_rows)} stores (parent \"Credit to CTC Alabama\", entities 1788/1796 Chicken LLC + Credit to CTC * LLC). "
               "HubSpot company 'Zaxbys' [22307476763] (domain 1788chicken.com, 144 contacts incl. this group's POCs) is really this group. "
               "Proposal: rename it to the group name, merge '1788 Chicken' [30660696464] into it, link these stores to it. What name should the company have?",
         "Rename + merge, link stores to it"),
        ("D3", f"{n_with('ENTITY_IS_COMPANY', 'PARENT_IS_ENTITY_COMPANY')} stores: HubSpot already has a Company per LLC (e.g. NC Chicks LLC … NC Chicks V LLC). Merge those into one group company later?",
         "Import now; LLC-level companies listed in 'HubSpot Cleanup' for a later merge"),
        ("D4", "Companies with no name or a domain as name (e.g. 'missmgmtinc.com') are used as parent. Rename them (list in 'HubSpot Cleanup')?",
         "Rename before import"),
        ("D5", f"{new_groups} parent groups are not in HubSpot and will be created as new companies (name = Parent Company Name, or the entity when empty). List: 'Parent Company Mapping', flag NOT FOUND.",
         "Create"),
    ]
    for d in decisions:
        ws.append([f"{d[0]}. {d[1]}", "", d[2], ""])
        ws.cell(ws.max_row, 4).fill = team_fill
    ws.append([])
    ws.append(["B. Row issues (fix in BerryBoard Config, or answer in the Audit tab 'Team Decision')", "Level", "# Rows", "What to do", "Rows (sheet row: acronym)"])
    hdr = ws.max_row
    for code, (lvl, meaning) in sorted(FLAG_DEFS.items(), key=lambda x: (-LEVEL_ORDER[x[1][0]], -fc[x[0]])):
        if lvl not in ("BLOCKER", "REVIEW") or not fc.get(code):
            continue
        rl = [f"{r.num}: {r.g('C') or '—'}" for r in rows if code in r.flags]
        ws.append([code, lvl, len(rl), meaning, ", ".join(rl)[:4000]])
        ws.cell(ws.max_row, 2).fill = fills[lvl]
    for c in ws[4] + ws[hdr]:
        c.font = Font(bold=True)
    ws.cell(1, 1).font = Font(bold=True, size=13)
    for i, w in enumerate([70, 10, 22, 70, 90], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=4):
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
