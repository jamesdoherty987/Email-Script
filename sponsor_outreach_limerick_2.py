"""Student Padel League - Limerick round 2 (April 2027) sponsorship outreach.

Recipients = companies that got a round-1 proposal (generated_proposals_limerick_1/)
and are in sponsors.csv, minus the exclusion list, test rows and known bounces.

Usage:
  python sponsor_outreach_limerick_2.py --preview        # sample proposals + emails, one per category
  python sponsor_outreach_limerick_2.py --list           # print who would be emailed
  python sponsor_outreach_limerick_2.py                  # build every proposal, send nothing
  python sponsor_outreach_limerick_2.py --send           # build and SEND (needs the flag; .env is ignored)
  python sponsor_outreach_limerick_2.py --send --test-to you@example.com --limit 2
"""

import argparse
import base64
import csv
import logging
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import resend
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from dotenv import load_dotenv

# ============================================================
# SETTINGS - edit these before sending
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

CSV_FILE = BASE_DIR / "sponsors.csv"
LOGO_FILE = BASE_DIR / "logo.png"
ROUND1_DIR = BASE_DIR / "generated_proposals_limerick_1"
ROUND1_LOG = BASE_DIR / "outreach_log.csv"
OUTPUT_DIR = BASE_DIR / "generated_proposals_limerick_2"
PREVIEW_DIR = BASE_DIR / "preview_limerick_2"
LOG_FILE = BASE_DIR / "outreach_log_limerick_2.csv"
DEBUG_LOG_FILE = BASE_DIR / "outreach_debug_limerick_2.log"

YOUR_EMAIL = os.getenv("YOUR_EMAIL", "")
YOUR_NAME = os.getenv("YOUR_NAME", "")
YOUR_PHONE = os.getenv("YOUR_PHONE", "")
YOUR_WEBSITE = os.getenv("YOUR_WEBSITE", "https://www.studentpadel.ie")
FROM_EMAIL = os.getenv("FROM_EMAIL", f"Student Padel League <{YOUR_EMAIL}>")
RESEND_API_KEY = os.getenv("RESEND_API_KEY", "").strip()
SEND_DELAY_SECONDS = float(os.getenv("SEND_DELAY_SECONDS", "1.5"))

EVENT_NAME = "Student Padel League - Limerick Open 2"
EVENT_DATE = "April 2027 (date to be confirmed)"
EVENT_VENUE = "Padel LK, Limerick"
MAX_TEAMS = 36          # planned, not confirmed - wording says "around"
MAX_PLAYERS = 72
TEAMS_TEXT = f"around {MAX_TEAMS} teams (about {MAX_PLAYERS} university students)"
WEBSITE_DISPLAY = "www.studentpadel.ie"

# Round-1 recap shown in the proposal. Fill in real figures; leave a line out by
# setting it to "".
ROUND1_RECAP = [
    "Our posts about the first event got around 100,000 views across our social channels",
]

# Never email these (exact sponsors.csv company names).
EXCLUDED_COMPANIES = {
    "ARAN Accounting",
    "Cobi Sports",
    "Torpey",
    "Red Hen Bar",
    "Mike O'Connells Menswear",
    "Collins Bar Dooradoyle",
    "Padel LK",  # the venue - handle directly, not with a sponsor pitch
    # "GetSet" - no matching company in sponsors.csv
}
EXCLUDED_STATUSES = {"TEST"}

ACCENT = RGBColor(0x0B, 0x6E, 0x4F)   # padel-court green
BLACK = RGBColor(0, 0, 0)
GREY = RGBColor(0x55, 0x55, 0x55)

# Partnership levels. No prices on purpose: companies reply and we agree figures
# then. The highlighted level is picked from sponsorship_amount in sponsors.csv.
PACKAGES = [
    ("Headline Partner", "One only", [
        "Event named \"Limerick Open, presented by <you>\"",
        "Largest logo on banners, website, socials and player bibs",
        "Stand or display area at the venue on the day",
        "Present the trophies and feature in the winners' photos",
    ]),
    ("Gold Partner", "Up to 3", [
        "Logo on court-side banner, website and all event graphics",
        "Two dedicated social media features",
        "Stand or sampling table on the day",
        "Your offer included in the player welcome pack",
    ]),
    ("Silver Partner", "Up to 6", [
        "Logo on sponsor board and website",
        "One dedicated social media feature",
        "Your student offer shared with every registered player",
    ]),
    ("Prize Partner", "Open", [
        "Your prize named in the prize-giving and results posts",
        "Logo on the sponsor board",
        "Thank-you feature on our social channels",
    ]),
]

# ============================================================
# INDUSTRY CATEGORIES - what makes each email/proposal fit the company
# ============================================================
# Each category: keywords (matched against the company name, case-insensitive),
# then copy used in the email and proposal. First match wins.

CATEGORIES = [
    ("health", {
        "keywords": ["physio", "dental", "pharmacy", "optician", "specsavers", "osteo", "sports therapy",
                     "sports medicine", "endodontic", "healthstore", "pharmacia", "prescription", "nutrition"],
        "label": "Health / physio / pharmacy / dental",
        "pitch": "We'd love {company} to be our official health and recovery partner, with your name on the injury-prevention and recovery tips we share with every player.",
        "hook": "because a sports event is a natural fit for a health and wellbeing business",
        "why": ("Padel is fast and physical, and students who play regularly want trusted local advice on "
                "injury, recovery and general health. Partnering positions {company} as the go-to local "
                "practice for a young, active audience."),
        "ideas": [
            "Recognition as the event's official health or recovery partner",
            "Treatment or product vouchers as prizes",
            "A short injury-prevention tip or video shared with all players",
        ],
    }),
    ("sports_club", {
        "keywords": ["gaa", "rfc", " fc", "golf club", "tennis club", "munster rugby", "treaty united",
                     "thomond park", "limerick races", "sports partnership", "karate"],
        "label": "Sports club / sporting organisation",
        "pitch": "We'd be glad to share your membership drives and events with our players, and an exhibition match or team from you on the day would be great.",
        "hook": "as a fellow part of Limerick's sporting community",
        "why": ("Padel is one of the fastest-growing sports in Ireland, and many of our players also play "
                "GAA, rugby, soccer and racquet sports. A partnership is a natural way to reach young, "
                "active people and show {company} backing a new sport in the city."),
        "ideas": [
            "Cross-promotion: we share your membership drives, fixtures and events with our players",
            "A {company} team or exhibition match on the day",
            "Co-branded social content about multi-sport students in Limerick",
        ],
    }),
    ("sports_retail", {
        "keywords": ["sport", "jbr", "decathlon", "elverys", "titan", "raw cycles", "gym+coffee", "adrenalin"],
        "label": "Sports retail / equipment",
        "pitch": "Kit or equipment prizes for the winners, plus a student discount code for every player, would put {company} in front of people buying their first padel gear.",
        "hook": "because our players are exactly the people who buy rackets, shoes and sportswear",
        "why": ("Every one of our {players} or so players needs a racket, shoes, balls and kit, and many are "
                "new to padel and buying their first set-up. {company} can be the name they see "
                "on court and the first place they think of when they buy."),
        "ideas": [
            "Kit or equipment prizes for the winning and runner-up teams",
            "A student discount code in the player welcome pack, with redemptions you can track",
            "Product display or racket demo table at the venue",
        ],
    }),
    ("creative", {
        "keywords": ["print", "design", "media", "marketing", "photography", "studio gbm", "docucentre",
                     "live95", "denote", "kincora", "bazinga", "morning star", "mcgarry"],
        "label": "Media / print / design / photography",
        "pitch": "An in-kind partnership (banners, print, design, photos or coverage) would put your work in front of every player and supporter, with full credit.",
        "hook": "because your work could help shape how the event looks and is shared",
        "why": ("We need banners, graphics, photos and coverage, and an in-kind partnership showcases "
                "{company}'s work to every player, supporter and follower who sees it."),
        "ideas": [
            "In-kind partnership: banners, printing, design, photography or coverage",
            "Credit as an official partner on every piece you produce",
            "Featured shout-out in our event recap and results posts",
        ],
    }),
    ("fitness", {
        "keywords": ["gym", "fitness", "crossfit", "yoga", "pilates", "studio", "climbing", "hot rooms",
                     "health club", "leisure club", "slideby", "dance", "fit 100", "sweat box", "matchbox"],
        "label": "Gym / fitness / studio",
        "pitch": "Trial or class passes in the player welcome pack would reach active students right when they're choosing where to train.",
        "hook": "because our players are active students looking for somewhere to train",
        "why": ("Our players are active university students, many of whom will be choosing a gym, "
                "class or studio membership for the rest of the year. Sponsoring puts {company} in front "
                "of them at the moment they are thinking about training."),
        "ideas": [
            "Free trial passes or class passes in the player welcome pack",
            "A {company} warm-up or recovery session on the day",
            "Membership prizes for the winners and a student-rate offer for all players",
        ],
    }),
    ("student_accom", {
        "keywords": ["student accommodation", "campus accommodation", "courtbrack", "city campus",
                     "punchs residence", "park view hall", "brookfield hall"],
        "label": "Student accommodation",
        "pitch": "Sharing your booking offer with every registered player reaches students just as they're deciding where to live next year.",
        "hook": "because our players are the students choosing where to live next year",
        "why": ("Our league is made up of university students, many of whom will be booking accommodation "
                "for next academic year around the time of the event. It is a direct way for {company} "
                "to reach them in a positive, social setting."),
        "ideas": [
            "A {company} residents' team or residents' discount on entry",
            "Your booking offer shared with all registered players",
            "Prize for the winning team plus logo on all event graphics",
        ],
    }),
    ("hotel", {
        "keywords": ["hotel", "b&b", "bed & breakfast", "glamping", "lodge", "travelodge", "country house",
                     "cottage", "caravan", "adare manor", "pery square", "radisson", "savoy"],
        "label": "Hotel / accommodation",
        "pitch": "A stay, spa or dining experience as the headline prize would get {company} talked about and shared by players and their families.",
        "hook": "because a stay or dining experience makes a standout prize",
        "why": ("A night away, spa visit or meal for two is the kind of prize that gets talked and posted "
                "about. It introduces {company} to students and their families, many of whom visit "
                "Limerick throughout the year."),
        "ideas": [
            "A stay, spa or dining experience as the headline prize",
            "Recognition as the event's official hospitality partner",
            "Your offer for visiting families and graduation season shared with players",
        ],
    }),
    ("beauty", {
        "keywords": ["barber", "hair", "beauty", "spa", "salon", "tattoo", "skincare", "base colour",
                     "color couture", "visage", "curlz", "ravens", "seventh heaven"],
        "label": "Hair / beauty / barber / tattoo",
        "pitch": "Service vouchers for the winners and a student discount for every player would introduce {company} to a big group of local students.",
        "hook": "because students are some of your most regular customers",
        "why": ("Students book haircuts, treatments and appointments all year round. A partnership puts "
                "{company} in front of a large, local student group that is looking for a go-to place."),
        "ideas": [
            "Service vouchers as prizes for the winning teams",
            "A student discount shared with all registered players",
            "Social feature introducing {company} to our followers",
        ],
    }),
    ("nightlife", {
        "keywords": [" bar", "pub", "nightclub", "nancy blake", "dolans", "katie dalys", "cask", "bedford",
                     "curragower", "jerry flannerys", "top house", "old quarter", "westward ho", "fennessy",
                     "flannery's", "mick's local", "foley's", "locke bar", "lucky lane", "the commercial",
                     "sherwood inn", "cornstore"],
        "label": "Bar / pub / nightlife",
        "pitch": "We'd love {company} to be the official after-party venue, with players and supporters heading to you after the prize-giving.",
        "hook": "because every tournament needs a place for the post-event celebrations",
        "why": ("After the final, our players and supporters go out together. {company} can be the official "
                "after-party venue, bringing a large student group through the door on the night."),
        "ideas": [
            "Official after-party venue, with players directed to you after the prize-giving",
            "Food or drink vouchers for the winning teams",
            "A student night offer shared with all registered players",
        ],
    }),
    ("food", {
        "keywords": ["restaurant", "cafe", "café", "caffe", "coffee", "bakery", "pizza", "burger", "kitchen",
                     "bistro", "eatery", "cake", "butcher", "foods", "mushroom", "farm", "cuisine", "thai",
                     "chinese", "wok", "cookies", "zambrero", "catering", "spitjack", "coqbull", "doh",
                     "buttery", "copper and spice", "la cucina", "finnegans", "hamptons", "eatwise",
                     "sodalicious", "rift", "lava", "marco polo", "delish", "zest", "1826", "blue door",
                     "poppy cup", "101 limerick", "bella italia", "story", "eats of eden", "raasta", "bambu",
                     "eleven14", "milk market", "tuscany", "hook & ladder", "terrace", "freddy", "canteen",
                     "nature's hand", "wildberry", "bean a t", "spruce", "chapter 21", "javinos", "harpers",
                     "workshop", "sweet'n'green", "aces", "henry's", "dan cronin", "unicorn", "bobby byrnes",
                     "reardon"],
        "label": "Food / café / restaurant",
        "pitch": "Meal or coffee vouchers for the winners and a student offer for every player would bring a hungry crowd to {company}.",
        "hook": "because hungry students after a day of padel are a great audience for food",
        "why": ("Players spend the whole day at the venue and finish hungry. {company} can feed them, give "
                "away vouchers, or offer a student deal that brings them back to you long after the event."),
        "ideas": [
            "Meal or coffee vouchers as prizes for the winners",
            "Food or refreshments at the venue, with your branding",
            "A student offer shared with every player and their supporters",
        ],
    }),
    ("motoring", {
        "keywords": ["garage", "tyre", "motor", "auto", "toyota", "bmw", "audi", "car ", "cars", "valeting",
                     "taxi", "cabs", "driving school", "zweton", "sheils", "frank hogan", "lyons",
                     "leonards", "f&g", "fota", "conlans"],
        "label": "Motoring / transport",
        "pitch": "A student discount shared with every player, plus a prize for the winners, would introduce {company} to students just as many are learning to drive or buying a first car.",
        "hook": "because many students are buying their first car or learning to drive",
        "why": ("University is when many people book driving lessons, buy their first car or need their "
                "first service and set of tyres. Sponsoring introduces {company} to that audience early."),
        "ideas": [
            "A student discount on lessons, servicing or tyres shared with all players",
            "Logo on the court-side banner and event graphics",
            "A prize for the winners, such as a free service, valet or lessons",
        ],
    }),
    ("professional", {
        "keywords": ["solicitor", "accountant", "accounting", "audit", "tax", "insurance", "financial",
                     "finance", "auctioneer", "estate agent", "real estate", "llp", "consult", "architect",
                     "engineer", "ifac", "fdc", "cornmarket", "clarative", "holmes o'malley", "o'connor murphy",
                     "somers", "diarmuid keane", "punch", "dra ", "sherry fitzgerald", "o'donnell+co"],
        "label": "Professional services",
        "pitch": "Sharing your graduate and internship opportunities with our players, alongside your logo at the event, is a low-cost way to build your name with future graduates.",
        "hook": "as a way to connect with Limerick's next generation of graduates and clients",
        "why": ("Our players are business, law, engineering and science students, many of whom will be "
                "looking for internships, graduate roles and professional advice soon. Sponsoring is a "
                "low-cost way for {company} to build its name and graduate-recruitment profile with them."),
        "ideas": [
            "Recognition as an official community partner of the league",
            "Your graduate or internship programme shared with all players",
            "Logo on the court-side banner, website and results posts",
        ],
    }),
    ("trades", {
        "keywords": ["construction", "building", "builders", "electrical", "plumb", "heating", "boilertech",
                     "pinnacle", "bce", "packaging", "machinery", "pmc"],
        "label": "Construction / trades",
        "pitch": "Sharing your apprenticeship and graduate opportunities with our players, alongside your logo at the event, is a simple way to back local student sport.",
        "hook": "as a way to support local student sport and build your name in the community",
        "why": ("Supporting a student sports event is a visible, positive way for {company} to back the local "
                "community, and a direct line to engineering, construction and apprenticeship students."),
        "ideas": [
            "Recognition as an official community partner of the league",
            "Your apprenticeship or graduate opportunities shared with players",
            "Logo on the court-side banner, website and results posts",
        ],
    }),
    ("retail", {
        "keywords": ["flower", "florist", "floralia", "boutique", "menswear", "jewellers", "booksellers",
                     "furniture", "computers", "shopping centre", "dry cleaners", "rocknshop", "lingerie",
                     "allens", "o'mahony", "every blooming", "arramount", "pressed flowers"],
        "label": "Retail",
        "pitch": "Gift vouchers for the winners and a student discount for every player would give a big group of local students a reason to visit {company}.",
        "hook": "because students are a loyal local customer base",
        "why": ("Students in Limerick shop locally all year round. A partnership introduces {company} to a "
                "large group of them, with an offer that gives them a reason to visit."),
        "ideas": [
            "Gift vouchers or products as prizes for the winners",
            "A student discount shared with all registered players",
            "Logo on the sponsor board and a social feature",
        ],
    }),
    ("community", {
        "keywords": ["chamber", "council", "school of music", "heritage", "greenway", "music"],
        "label": "Community / civic",
        "pitch": "Your support, and help promoting the event, would help us keep building a new student sporting event in Limerick.",
        "hook": "because the league brings students and the city together",
        "why": ("The league brings students from Limerick's universities together and is building a new "
                "sporting event for the city. Support from {company} would help it grow and stay in Limerick."),
        "ideas": [
            "Recognition as a community partner of the league",
            "Help promoting the event to students and the wider city",
            "Logo on the sponsor board, website and results posts",
        ],
    }),
]

GENERAL = {
    "label": "General",
    "pitch": "Vouchers or prizes for the winners and a student offer for every player would introduce {company} to a big group of local students.",
    "hook": "as a way to reach a large group of local university students",
    "why": ("Our players are university students who live, eat, shop and socialise in Limerick. A "
            "partnership introduces {company} to them in a positive, memorable setting."),
    "ideas": [
        "Vouchers, products or prizes for the winning teams",
        "A student offer shared with all registered players",
        "Logo on the sponsor board, website and results posts",
    ],
}


# Companies the keyword rules get wrong.
CATEGORY_OVERRIDES = {
    "Ampersand Café @ Decathlon": "food",
    "Zest Cafe Pery Square": "food",
    "Carey Audit Tax Advisory": "professional",
    "Barnagh Greenway Hub": "food",
    "Fordes Courtyard": "food",
    "Flanagan's on the Lake": "food",
}


def categorise(company):
    if company in CATEGORY_OVERRIDES:
        key = CATEGORY_OVERRIDES[company]
        return key, dict(CATEGORIES)[key]
    name = f" {company.lower()} "
    for key, cat in CATEGORIES:
        if any(k in name for k in cat["keywords"]):
            return key, cat
    return "general", GENERAL


# ============================================================
# LOGGING / HELPERS
# ============================================================

def setup_logging():
    logger = logging.getLogger("outreach2")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()
    fmt = logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s", datefmt="%H:%M:%S")
    console = logging.StreamHandler(sys.stdout)
    console.setLevel(logging.INFO)
    console.setFormatter(fmt)
    logger.addHandler(console)
    fh = logging.FileHandler(DEBUG_LOG_FILE, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)
    logger.addHandler(fh)
    return logger


log = setup_logging()
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def clean_filename(name):
    name = re.sub(r'[<>:"/\\|?*]', "", name)
    name = re.sub(r"\s+", "_", name.strip())
    return name[:100] or "sponsor"


def value(row, key, default=""):
    return (row.get(key) or default).strip()


def round1_bounced_emails():
    if not ROUND1_LOG.exists():
        return set()
    with ROUND1_LOG.open(newline="", encoding="utf-8-sig") as f:
        return {r["email"].strip().lower() for r in csv.DictReader(f)
                if (r.get("status") or "").strip().upper() == "BOUNCED"}


def already_sent_round2():
    """Emails and companies already SENT in round 2 (read from the round-2 log)."""
    emails, companies = set(), set()
    if not LOG_FILE.exists():
        return emails, companies
    with LOG_FILE.open(newline="", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            if (r.get("status") or "").strip().upper() == "SENT":
                emails.add(r["email"].strip().lower())
                companies.add(r["company"].strip().lower())
    return emails, companies


def append_log_rows(rows):
    columns = ["date", "company", "email", "category", "status", "details"]
    write_header = not LOG_FILE.exists() or LOG_FILE.stat().st_size == 0
    with LOG_FILE.open("a", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=columns)
        if write_header:
            w.writeheader()
        w.writerows(rows)


def suggested_package(amount_text):
    """Pick the package that matches the ask used in round 1."""
    numbers = [int(n.replace(",", "")) for n in re.findall(r"\d[\d,]*", amount_text or "")]
    top = max(numbers) if numbers else 0
    if top >= 1000:
        return "Gold Partner"
    if top >= 500:
        return "Gold Partner" if min(numbers) >= 500 else "Silver Partner"
    if top >= 250:
        return "Silver Partner"
    return "Prize Partner"


def load_recipients():
    with CSV_FILE.open(newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    round1_files = {p.name for p in ROUND1_DIR.glob("*.docx")}
    bounced = round1_bounced_emails()
    recipients, skipped = [], []
    for row in rows:
        company, email = value(row, "company"), value(row, "email")
        reason = None
        if company in EXCLUDED_COMPANIES:
            reason = "excluded by you"
        elif value(row, "contact_status").upper() in EXCLUDED_STATUSES:
            reason = "test row"
        elif clean_filename(company) + "_Sponsorship_Proposal.docx" not in round1_files:
            reason = "no round-1 proposal"
        elif not EMAIL_RE.match(email):
            reason = "invalid email"
        elif email.lower() in bounced:
            reason = "bounced in round 1"
        if reason:
            skipped.append((company, email, reason))
        else:
            recipients.append(row)
    return recipients, skipped


# ============================================================
# PROPOSAL DOCUMENT
# ============================================================

def shade(cell, hex_fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text.upper())
    r.bold = True
    r.font.size = Pt(11.5)
    r.font.color.rgb = ACCENT
    return p


def para(doc, text, bold_prefix=None, size=10, color=BLACK):
    p = doc.add_paragraph()
    if bold_prefix:
        b = p.add_run(bold_prefix)
        b.bold = True
        b.font.size = Pt(size)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.color.rgb = color
    return p


def bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.add_run(text).font.size = Pt(10)
    return p


SPONSOR_ASK = "€200–€1,000"


def create_proposal(row, out_dir):
    company = value(row, "company")
    cat_key, cat = categorise(company)

    doc = Document()
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Inches(0.7), Inches(0.7)
    sec.left_margin = sec.right_margin = Inches(0.9)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(6)

    if LOGO_FILE.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(LOGO_FILE), width=Inches(1.3))

    for text, size, bold, color in [
        ("Student Padel League - Limerick Open", 20, True, BLACK),
        (f"Sponsorship proposal for {company}", 12.5, True, ACCENT),
        (f"April 2027  |  {EVENT_VENUE}  |  {WEBSITE_DISPLAY}", 9.5, False, GREY),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.bold, r.font.size, r.font.color.rgb = bold, Pt(size), color

    heading(doc, "The event")
    para(doc, ("Last November we ran our first Student Padel League Limerick Open at Padel LK, and our "
               "posts about it got around 100,000 views. This April we're back with around 36 teams "
               "(about 72 university students)."))

    heading(doc, f"Why {company}")
    para(doc, cat["why"].format(company=company, players=MAX_PLAYERS, teams=MAX_TEAMS))

    heading(doc, "What we're looking for")
    para(doc, (f"Sponsorship of {SPONSOR_ASK}, ideally in cash to help cover court hire. "
               "We're happy to discuss an amount or mix that suits you."))

    heading(doc, "What you get")
    for b in [
        "Your logo on our event banner, website and social media",
        "Shout-outs to our audience before, during and after the event",
        "Your offer or promotion shared with every player",
        "Photos from the day to use in your own marketing",
    ]:
        bullet(doc, b)

    heading(doc, "Get involved")
    para(doc, "Just reply to the email, or contact:")
    para(doc, f"{YOUR_NAME}  |  {YOUR_EMAIL}  |  {YOUR_PHONE}  |  {WEBSITE_DISPLAY}")

    out_dir.mkdir(exist_ok=True)
    path = out_dir / f"{clean_filename(company)}_Sponsorship_Proposal_April_2027.docx"
    doc.save(path)
    return path, cat_key


# ============================================================
# EMAIL
# ============================================================

def build_email(row):
    company = value(row, "company")
    contact = value(row, "contact_name")
    greeting = f"Hi {contact}," if contact else f"Hi {company} team,"

    subject = f"{company} x Student Padel League, Limerick (April 2027)"
    body = f"""{greeting}

I'm {YOUR_NAME} from the Student Padel League. Last November we ran our first Limerick Open at Padel LK, and our posts about it got around 100,000 views. We're running it again in April 2027 with {TEAMS_TEXT}, and I'd love {company} to get involved.

We're looking for sponsorship of {SPONSOR_ASK}, ideally cash to help cover court hire, but we're happy to discuss what suits you. In return you'd get your logo at the event and on our socials, and promotion to all our players.

I've attached a short proposal. Would you be open to a quick chat?

Kind regards,
{YOUR_NAME}
Student Padel League
{YOUR_EMAIL}
{YOUR_PHONE}
{WEBSITE_DISPLAY}
"""
    return subject, body


def send_via_resend(to_email, subject, body, proposal_path):
    resend.api_key = RESEND_API_KEY
    result = resend.Emails.send({
        "from": FROM_EMAIL,
        "to": [to_email],
        "reply_to": YOUR_EMAIL,
        "subject": subject,
        "text": body,
        "attachments": [{
            "filename": proposal_path.name,
            "content": base64.b64encode(proposal_path.read_bytes()).decode("utf-8"),
        }],
    })
    return result.get("id", "") if isinstance(result, dict) else getattr(result, "id", str(result))


# ============================================================
# MAIN
# ============================================================

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--preview", action="store_true", help="one sample proposal + email per category")
    ap.add_argument("--list", action="store_true", help="print recipients and skipped companies")
    ap.add_argument("--send", action="store_true", help="actually send emails")
    ap.add_argument("--test-to", help="send every email to this address instead of the company")
    ap.add_argument("--limit", type=int, default=0, help="stop after this many sends")
    args = ap.parse_args()

    recipients, skipped = load_recipients()
    log.info("Recipients: %s | skipped: %s", len(recipients), len(skipped))

    if args.list:
        for company, email, reason in skipped:
            print(f"SKIP  {company} <{email}>: {reason}")
        for row in recipients:
            print(f"SEND  [{categorise(row['company'])[0]}] {row['company']} <{row['email']}>")
        return

    if args.preview:
        seen = {}
        for row in recipients:
            key = categorise(row["company"])[0]
            seen.setdefault(key, row)
        out = []
        for key, row in seen.items():
            path, _ = create_proposal(row, PREVIEW_DIR)
            subject, body = build_email(row)
            out.append(f"=== [{key}] {row['company']} <{row['email']}>\nFile: {path.name}\n"
                       f"Subject: {subject}\n\n{body}")
        (PREVIEW_DIR / "emails.txt").write_text("\n\n".join(out), encoding="utf-8")
        log.info("Wrote %s previews to %s", len(seen), PREVIEW_DIR)
        return

    if args.send and not RESEND_API_KEY:
        raise RuntimeError("RESEND_API_KEY is not set in .env")

    sent_emails, sent_companies = already_sent_round2()
    log.info("Already sent in round 2 (will skip): %s", len(sent_emails))
    sent_count = 0
    for i, row in enumerate(recipients, 1):
        company, email = value(row, "company"), value(row, "email")
        if not args.test_to and (email.lower() in sent_emails or company.lower() in sent_companies):
            continue
        path, cat_key = create_proposal(row, OUTPUT_DIR)
        if not args.send:
            continue
        if args.limit and sent_count >= args.limit:
            break
        to = args.test_to or email
        subject, body = build_email(row)
        try:
            try:
                msg_id = send_via_resend(to, subject, body, path)
            except Exception as err:
                if "rate limit" not in str(err).lower() or "quota" in str(err).lower():
                    raise
                time.sleep(5)  # per-second rate limit: wait and retry once
                msg_id = send_via_resend(to, subject, body, path)
        except Exception as err:
            log.error("[%s/%s] %s: %s", i, len(recipients), company, err)
            if "quota" in str(err).lower():
                log.warning("Resend daily quota reached. Run the same command tomorrow; "
                            "everyone already sent is skipped.")
                break
            append_log_rows([{"date": datetime.now().isoformat(timespec="seconds"), "company": company,
                              "email": to, "category": cat_key, "status": "ERROR", "details": str(err)}])
            continue
        sent_count += 1
        log.info("[%s/%s] SENT %s <%s>", i, len(recipients), company, to)
        if not args.test_to:
            append_log_rows([{"date": datetime.now().isoformat(timespec="seconds"), "company": company,
                              "email": email, "category": cat_key, "status": "SENT", "details": msg_id}])
        time.sleep(SEND_DELAY_SECONDS)

    log.info("Done. Sent %s. Proposals in %s", sent_count, OUTPUT_DIR)


if __name__ == "__main__":
    main()
