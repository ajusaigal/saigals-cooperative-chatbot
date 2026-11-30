"""Saigals Cooperative Society public demonstration."""
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from hashlib import sha256
from html import escape

import streamlit as st

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from zipfile import BadZipFile
from lxml import html, etree

def html_atm_workbook(path):
    # Read cell text only. HTML and scripts are never displayed or executed.
    text = path.read_bytes()
    source = html.fromstring(text)
    for element in source.xpath(".//script | .//style"):
        element.drop_tree()
    for table in source.iter("table"):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "ATM Directory"
        found_header = False
        for row in table.iter("tr"):
            cells = [" ".join(cell.text_content().split()) for cell in row if cell.tag in {"td", "th"}]
            if {"ATM ID", "District", "Locality"} <= set(cells):
                if not found_header:
                    sheet.append(cells)
                    found_header = True
                continue
            if found_header and cells:
                # Force literal data, including cell values that begin with "=".
                sheet.append(cells)
                for cell in sheet[sheet.max_row]:
                    if cell.value is not None:
                        cell.data_type = "s"
        if found_header:
            converted = path.with_name(path.name + ".xlsx")
            workbook.save(converted)
            workbook.close()
            return converted
        workbook.close()
    raise ValueError("HTML needs a table with ATM ID, District and Locality headers.")

import re
import unicodedata
from dataclasses import dataclass
import fitz
from openpyxl import load_workbook

def normalize(text):
    return " ".join(re.sub(r"[^\w\u0D00-\u0D7F]+", " ",
                          unicodedata.normalize("NFC", str(text).replace("_", " ")).casefold()).split())

def read_atms(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook["ATM Directory"]
        rows = sheet.values
        headers = [str(value or "").strip() for value in next(rows)]
        required = {"ATM ID", "District", "Locality"}
        if not required.issubset(headers):
            raise ValueError("ATM Directory must include ATM ID, District and Locality columns.")
        return [dict(zip(headers, row)) for row in rows
                if row[headers.index("ATM ID")]]
    finally:
        workbook.close()

@dataclass
class Passage:
    source: Path
    page: int
    heading: str
    body: str

OCR_SCANNED_PAGES = True

def index_pdfs(paths, ocr=OCR_SCANNED_PAGES):
    import shutil
    import subprocess

    engine = shutil.which("tesseract") if ocr else None
    languages = []
    if engine:
        check = subprocess.run([engine, "--list-langs"], capture_output=True, text=True)
        languages = [lang for lang in ("eng", "mal") if lang in check.stdout.splitlines()]
    passages, notices, issues = [], [], {}
    for path in sorted(paths):
        print(f"Indexing {path.name}", flush=True)
        try:
            with fitz.open(path) as pdf:
                if pdf.needs_pass:
                    issues[path] = "Password required. Upload an unlocked copy provided by the document owner."
                    continue
                if not pdf.permissions & fitz.PDF_PERM_COPY:
                    issues[path] = "Text extraction is restricted. You can preview this PDF. Ask the owner for a searchable copy."
                    continue
                if not len(pdf):
                    issues[path] = "This PDF has no pages."
                    continue
                before = len(passages)
                for page in pdf:
                    page_text = page.get_text(sort=True)
                    unmapped = sum(
                        unicodedata.category(char) == "Co" or char == "�" for char in page_text
                    )
                    if languages and (sum(char.isalpha() for char in page_text) < 40 or unmapped >= 5):
                        try:
                            image = page.get_pixmap(dpi=200, colorspace=fitz.csGRAY, alpha=False)
                            result = subprocess.run(
                                [engine, "stdin", "stdout", "-l", "+".join(languages)],
                                input=image.tobytes("png"), capture_output=True, timeout=40, check=True,
                            )
                            page_text += "\n" + result.stdout.decode("utf-8", errors="replace")
                        except (RuntimeError, ValueError, OSError, subprocess.SubprocessError):
                            notices.append(f"{path.name}, page {page.number + 1}: OCR could not finish.")
                    lines = [line.strip() for line in page_text.splitlines() if line.strip()]
                    if not lines:
                        continue
                    # Sample PDFs use section headings on separate lines.
                    clean = [line for line in lines if not re.match(
                        r"CO-OPERATIVE SOCIETY CHATBOT DEMO|FICTIONAL TEST DOCUMENT|For chatbot testing only|Page \d+(?: of \d+)?$",
                        line, re.I)]
                    passages.append(Passage(path, page.number+1, clean[0] if clean else path.stem,
                                            "\n".join(clean[1:]) or "\n".join(lines)))
                if len(passages) == before:
                    issues[path] = "No searchable text was found. Try a clearer scan or a searchable PDF."
        except (ValueError, RuntimeError) as error:
            issues[path] = "Could not read the PDF. Open it on your laptop and upload a valid copy."
    return passages, notices, issues

VOCABULARY = {
    "അംഗത്വം": "membership", "അംഗമാകാൻ": "membership",
    "രേഖകൾ": "documents", "വായ്പ": "loan", "പരാതി": "grievance",
    "എടിഎം": "atm", "പരവൂർ": "paravur", "കൊല്ലം": "kollam",
    "ആലപ്പുഴ": "alappuzha", "റാംപ്": "ramp", "സർക്കുലർ": "circular",
}
STOP = set("a an the of in on for to can i my me do what does how is with are it from need about show tell please".split())

def words(text):
    return {VOCABULARY.get(word, word) for word in normalize(text).split()} - STOP


from difflib import SequenceMatcher

# Local aliases complement the approximate spelling and sound matching.
PLACE_ALIASES = {
    "കൊട്ടാരക്കര": "kottarakkara", "കോട്ടാരക്കര": "kottarakkara",
    "കൊട്ടാരകര": "kottarakkara", "കൊട്ടാരക്കരയിൽ": "kottarakkara", "കൊട്ടാരകരയിൽ": "kottarakkara", "കോട്ടാരകര": "kottarakkara",
    "kollm": "kollam", "കൊല്ലത്ത്": "kollam", "കൊല്ലത്തിൽ": "kollam",
    "കൊല്ലം": "kollam", "പരവൂർ": "paravur", "ചാത്തന്നൂർ": "chathannoor",
    "ആലപ്പുഴ": "alappuzha", "ചേർത്തല": "cherthala",
    "ആറ്റിങ്ങൽ": "attingal", "നെയ്യാറ്റിൻകര": "neyyattinkara",
    "കായംകുളം": "kayamkulam", "പാലാ": "pala", "പാല": "pala",
    "ആലുവ": "aluva", "ഇരിങ്ങാലക്കുട": "irinjalakuda",
    "തിരുവനന്തപുരം": "thiruvananthapuram", "കോട്ടയം": "kottayam",
    "എറണാകുളം": "ernakulam", "തൃശ്ശൂർ": "thrissur",
}
ATM_FILLER = set(("atm atms list listings all find locate nearest near nearby where available "
                  "location locations machine machines ramp access cash deposit withdrawal "
                  "details directory show give tell me the in at around with a an of for to "
                  "is are there can i get any which please pin code district locality "
                  "my place would iwould like know want about looking lookingfor could you us am live help search "
                  "എന്റെ എനിക്ക് വേണം സ്ഥലം സമീപം അടുത്തുള്ള അറിയണം തരുമോ "
                  "എടിഎം എടിഎമ്മുകൾ ലിസ്റ്റ് പട്ടിക എല്ലാ എവിടെ എവിടെയാണ് അടുത്ത് കാണിക്കൂ "
                  "ഉണ്ടോ കിട്ടുമോ വിവരങ്ങൾ റാംപ് സൗകര്യം ജില്ലയിൽ സ്ഥലത്ത്").split())

def sound_key(value):
    # Approximate phonetic key for Roman spellings of Kerala place names.
    value = re.sub(r"[^a-z]", "", value)
    for old, new in (("th","t"), ("dh","d"), ("ph","f"), ("kh","k"), ("zh","l"), ("w","v")):
        value = value.replace(old, new)
    value = re.sub(r"(.)\1+", r"\1", value)
    return re.sub("[aeiou]", "", value)

def find_atms(question, atms):
    text = normalize(question.replace("\u200c", "").replace("\u200d", ""))
    query = [PLACE_ALIASES.get(word, word) for word in text.split()]
    pool = {field: {normalize(row[field]) for row in atms if row.get(field)}
            for field in ("Locality", "District", "PIN Code")}
    terms = [word for word in query if word not in ATM_FILLER]
    query_text = " " + " ".join(terms) + " "
    matches = {field: {name for name in names if f" {name} " in query_text}
               for field, names in pool.items()}
    matched_words = {word for names in matches.values() for name in names for word in name.split()}

    # Resolve one residual place name. Refuse low-confidence or tied matches.
    remainder = " ".join(word for word in terms if word not in matched_words)
    if remainder:
        candidates = {}
        compact = remainder.replace(" ", "")
        for field in ("Locality", "District"):
            for name in pool[field]:
                target = name.replace(" ", "")
                ratio = SequenceMatcher(None, compact, target, autojunk=False).ratio()
                spoken = len(sound_key(compact)) >= 3 and sound_key(compact) == sound_key(target)
                if len(compact) >= 5 and (ratio >= .84 or spoken and ratio >= .68) and compact[:1] == target[:1]:
                    candidates[name] = ratio + (.12 if spoken else 0)
        ranked = sorted(candidates, key=lambda name: (-candidates[name], name))
        ambiguous = not ranked or (len(ranked) > 1 and candidates[ranked[0]] - candidates[ranked[1]] < .06)
        if ambiguous and not any(matches.values()):
            return []
        for field in ("Locality", "District"):
            if not ambiguous and ranked[0] in pool[field]:
                matches[field].add(ranked[0])

    facilities = []
    if set(query) & {"ramp", "റാംപ്"}:
        facilities.append("Ramp Access")
    if {"cash", "deposit"} <= set(query):
        facilities.append("Cash Deposit")
    return [row for row in atms
            if all(not values or normalize(row.get(field, "")) in values for field, values in matches.items())
            and all(normalize(row.get(field, "")) == "yes" for field in facilities)]


DOCUMENT_TERMS = {
    "pdf", "pdfs", "find", "open", "download", "get", "give", "list", "want",
    "file", "files", "related", "page", "pages", "no", "number", "as", "per",
    "തരൂ", "വേണം", "കാണിക്കുക", "പേജ്", "പിഡിഎഫ്", "ഏത്", "എന്താണ്",
}

MALAYALAM_CHILLUS = dict(zip("ണനരലളക", "ൺൻർൽൾൿ"))

def normalize_pdf_text(text):
    # Older Malayalam PDFs use a consonant, virama and joiner for chillu letters.
    text = re.sub(r"([ണനരലളക])്\u200d", lambda m: MALAYALAM_CHILLUS[m[1]], text)
    text = text.translate({0x200B: None, 0x200C: None, 0x200D: None, 0xFEFF: None})
    return normalize(text)

def document_words(text):
    aliases = {
        "cooperative": "coop", "societies": "society", "employees": "staff",
        "cancelled": "canceled", "guideline": "guidelines", "രേഖ": "documents",
        "ജീവനക്കാരുടെ": "staff", "ജീവനക്കാർ": "staff", "ക്ഷാമബത്ത": "da",
        "അംഗത്വത്തിന്": "membership", "സർക്കുലറുകൾ": "circular",
    }
    normalized = re.sub(r"\bco[ -]+operative\b", "coop", normalize_pdf_text(text))
    normalized = re.sub(r"\bdearness allowance\b", "da", normalized)
    return {aliases.get(word, word) for word in words(normalized) - DOCUMENT_TERMS}

def circular_refs(text, filename=False):
    text = normalize(text)
    pattern = r"\bcircular\s+(?:(?:no|number)\s+)?(\d+)\s+(20\d{2})\b"
    refs = set(re.findall(pattern, text))
    if filename:
        stem_ref = re.match(r"(\d+)\s+(20\d{2})\b", text)
        if stem_ref:
            refs.add(stem_ref.groups())
    return refs

def index_page_words(pages):
    return [
        (item, document_words(item.heading + " " + item.body),
         document_words(item.heading), circular_refs(item.heading + " " + item.body))
        for item in pages
    ]

def search_pdf_catalog(question, paths, page_index):
    query = normalize_pdf_text(question)
    terms = document_words(re.sub(r"(?:\bpage|പേജ്)\s+\d+\b", "", query))
    refs = circular_refs(question)
    page_request = re.search(r"(?:\bpage|പേജ്)\s+(\d+)\b", query)
    catalog = sorted(paths)
    browse_all = query in {
        "pdf", "pdf list", "list pdf", "list pdfs", "all pdfs", "pdfs",
        "show all pdfs", "എല്ലാ പിഡിഎഫ്", "pdf ലിസ്റ്റ്",
    }
    if browse_all:
        return [(path, 1, "catalog") for path in catalog]

    page_hits = {}
    for item, content, heading, references in page_index:
        overlap = terms & content
        page_ref = bool(refs & references)
        if not (page_ref or (overlap and not refs)):
            continue
        # Rank pages with more of the query words above single-word matches.
        score = len(overlap) / max(len(terms), 1) + 4 * page_ref
        score += 0.1 * len(terms & heading) / max(len(terms), 1)
        current = page_hits.get(item.source)
        if current is None or score > current[0]:
            page_hits[item.source] = (score, item.page)

    results = []
    for path in catalog:
        title = normalize_pdf_text(path.stem)
        short_title = re.sub(r"^\d+ (?=20\d{2} )", "", title)
        exact = any(len(name) >= 8 and re.search(rf"(?<!\S){re.escape(name)}(?!\S)", query)
                    for name in (title, short_title))
        ref_match = bool(refs & circular_refs(path.stem, filename=True))
        title_words = document_words(path.stem)
        common = terms & title_words
        title_match = (
            bool(common)
            and len(common) >= (1 if len(terms) == 1 else max(2, (2 * len(terms) + 2) // 3))
        )
        page_hit = page_hits.get(path)
        if exact or ref_match or page_hit or (not refs and title_match):
            score = 10 * exact + 5 * ref_match
            score += 2 * len(common) / max(len(terms), 1)
            score += page_hit[0] if page_hit else 0
            page = int(page_request[1]) if page_request else (page_hit[1] if page_hit else 1)
            reason = "page" if page_request or page_hit else "title"
            results.append((score, path, page, reason))
    results.sort(key=lambda item: (-item[0], item[1].name.casefold(), item[1].name))
    return [(path, page, reason) for _, path, page, reason in results]

PENSION_COLUMNS = ("District", "Society", "Scheme", "Beneficiary Count")
PENSION_FILLER = {"pension", "pensions", "pensioners", "beneficiaries", "list", "summary",
                  "scheme", "details", "give", "get", "പെൻഷൻ", "പെൻഷനുകളുടെ",
                  "പെൻഷൻപട്ടിക", "ലിസ്റ്റ്", "പട്ടിക", "വിവരങ്ങൾ", "തരൂ", "കാണിക്കൂ", "ജില്ല"}

def read_pension_summary(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook["Pension List"].values
        headers = [normalize(value) if value is not None else "" for value in next(rows, ())]
        if not all(normalize(key) in headers for key in PENSION_COLUMNS):
            raise ValueError("Pension List requires District, Society, Scheme and Beneficiary Count.")
        indices = [headers.index(normalize(key)) for key in PENSION_COLUMNS]
        records = []
        for row in rows:
            district, society, scheme, count = (row[i] for i in indices)
            if district and society and scheme and type(count) in (int, float) and count >= 0 and int(count) == count:
                records.append((str(district), str(society), str(scheme), int(count)))
        return records
    finally:
        workbook.close()

def pension_matches(question, records):
    district_or_topic = words(question) - PENSION_FILLER
    terms = {PLACE_ALIASES.get(term, term) for term in district_or_topic}
    return [row for row in records
            if terms <= {PLACE_ALIASES.get(word, word) for word in words(" ".join(row[:3]))}]

# Member demo data and service routing
from hmac import compare_digest

MEMBERS = {
    "admin": {"password":"admin", "name":"Demo Member A", "id":"DEMO-001",
              "society":"Demo Kollam Co-operative Society", "balance":24750,
              "fds":[("FD-DEMO-001",50000,7.0,"01 Dec 2026"),("FD-DEMO-002",25000,6.8,"15 Mar 2027")],
              "loans":[("LN-DEMO-001",18000,2500,"05 Dec 2026")],
              "transactions":[("21 Nov 2026", "Deposit", "നിക്ഷേപം", 500),("20 Nov 2026","Withdrawal","പിൻവലിക്കൽ",-1250)]},
    "member02": {"password":"demo2026","name":"Demo Member B","id":"DEMO-002",
                 "society":"Demo Alappuzha Co-operative Society", "balance":13200,
                 "fds":[("FD-DEMO-003",30000,6.75,"10 Apr 2027")],
                 "loans":[], "transactions":[("19 Nov 2026","Deposit","നിക്ഷേപം",2000)]},
}
# Additional fictional records linked to the signed-in member only.
MEMBERS["admin"].update(
    membership=("Active","ആക്ടീവ്","12 Jun 2019"), shares=(20,500),
    deposits=[("DEP-DEMO-101","21 Nov 2026",500)],
    sanctioned={"LN-DEMO-001": 50000},
    security=[("LN-DEMO-001","Gold pledge","സ്വർണപ്പണയം","SEC-DEMO-001",32000)],
    mds=[("MDS-DEMO-01",100000,40,12,2500,"10 Dec 2026","Active","ആക്ടീവ്")],
)
MEMBERS["member02"].update(
    membership=("Active","ആക്ടീവ്","08 Feb 2022"), shares=(8,500),
    deposits=[("DEP-DEMO-202","19 Nov 2026",2000)], security=[], mds=[],
)

from datetime import datetime, timezone, timedelta
from decimal import Decimal, InvalidOperation
from uuid import uuid4

def prepare_deposit(key, raw):
    if key not in MEMBERS:
        raise ValueError("sign_in")
    try:
        amount = Decimal(str(raw).strip())
    except InvalidOperation:
        raise ValueError("amount") from None
    if not amount.is_finite() or not 0 < amount <= 1000000 or amount.as_tuple().exponent < -2:
        raise ValueError("amount")
    return key, amount

def record_deposit(current_key, draft, records):
    if draft is None or current_key not in MEMBERS or draft[0] != current_key:
        raise ValueError("sign_in")
    key, amount = draft
    row = records[key]
    ref = "DEP-DEMO-" + uuid4().hex[:8].upper()
    date = datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime("%d %b %Y %H:%M")
    row["balance"] = Decimal(str(row["balance"])) + amount
    row["deposits"].insert(0, (ref,date,amount))
    row["transactions"].insert(0, (date,"Cash deposit","പണ നിക്ഷേപം",amount))
    return ref

REPORTS = {
    "profile": ("Membership and shares", "അംഗത്വവും ഓഹരിയും"),
    "balance": ("Savings account balance", "സേവിങ്സ് അക്കൗണ്ട് ബാലൻസ്"),
    "deposit": ("Cash deposit register", "പണ നിക്ഷേപ രജിസ്റ്റർ"),
    "fd": ("Fixed deposits", "സ്ഥിരനിക്ഷേപങ്ങൾ"),
    "loan": ("Loans and security", "വായ്പയും ഈടും"),
    "statement": ("Mini statement", "മിനി സ്റ്റേറ്റ്‌മെന്റ്"),
    "mds": ("MDS chitty", "MDS ചിട്ടി"),
}
def authenticate(username, password):
    key = username.strip().lower()
    row = MEMBERS.get(key)
    return key if row and compare_digest(row["password"].encode(), password.encode()) else None

def money(amount):
    return f"₹{amount:,.2f}"

def member_reply(key, intent, ml=False, records=None):
    if records is None:
        records = MEMBERS
    tr = lambda en, ma: ma if ml else en
    if key not in MEMBERS:
        return tr("Please sign in as a member first.", "ആദ്യം അംഗമായി ലോഗിൻ ചെയ്യുക.")
    row = records[key]
    if intent == "all":
        return "\n\n".join(tr(*labels) + "\n" + member_reply(key, report, ml, records)
                           for report, labels in REPORTS.items())
    if intent == "profile":
        en, ma, joined = row["membership"]
        count, face = row["shares"]
        return "\n".join([
            f"{row['name']} | {row['id']} | {row['society']}",
            f"{tr('Membership','അംഗത്വം')}: {tr(en, ma)} | {tr('Joined','ചേർന്ന തീയതി')}: {joined}",
            f"{tr('Shares','ഓഹരികൾ')}: {count} × {money(face)} = {money(count*face)}",
        ])
    if intent == "deposit":
        return "\n".join(f"{ref} | {date} | {money(amount)}" for ref,date,amount in row["deposits"]) or tr("No demo deposits.", "മാതൃകാ നിക്ഷേപങ്ങളില്ല.")
    if intent == "mds":
        return "\n".join(
            f"{ref} | {tr('Scheme value','ചിട്ടിത്തുക')} {money(total)} | "
            f"{tr('Instalments paid','അടച്ച ഗഡുക്കൾ')} {paid}/{periods} | "
            f"{tr('Instalment amount','ഗഡുത്തുക')} {money(emi)} | "
            f"{tr('Next due','അടുത്ത തീയതി')} {date} | {tr(status, ma)}"
            for ref,total,periods,paid,emi,date,status,ma in row["mds"]
        ) or tr("No demo MDS chitty enrolments.", "മാതൃകാ MDS ചിട്ടി അംഗത്വമില്ല.")
    if intent == "balance":
        return tr("Demo savings balance: ", "മാതൃകാ സേവിങ്സ് ബാലൻസ്: ") + money(row["balance"])
    if intent == "fd":
        lines = [f"{ref} | {tr('Principal','മുതൽ')} {money(amount)} | {tr('Annual rate','വാർഷിക പലിശ')} {rate}% | {tr('Maturity','കാലാവധി')} {date}"
                 for ref,amount,rate,date in row["fds"]]
        return "\n".join(lines) or tr("No demo fixed deposits.", "മാതൃകാ സ്ഥിരനിക്ഷേപങ്ങളില്ല.")
    if intent == "loan":
        lines = [f"{ref} | {tr('Outstanding','ബാക്കി')} {money(amount)} | {tr('Next instalment','അടുത്ത ഗഡു')} {money(emi)} ({date})"
                 for ref,amount,emi,date in row["loans"]]
        if not lines:
            return tr("No demo loans.", "മാതൃകാ വായ്പകളില്ല.")
        security = {loan:(tr(en,ma),ref,value) for loan,en,ma,ref,value in row["security"]}
        for index,(loan,*_) in enumerate(row["loans"]):
            approved = row.get("sanctioned", {}).get(loan)
            if approved is not None:
                lines[index] += " | " + tr("Sanctioned amount","അനുവദിച്ച തുക") + ": " + money(approved)
            item = security.get(loan)
            lines[index] += (" | " + tr("Security","ഈട്") + ": " + f"{item[0]}, {item[1]}, {money(item[2])}"
                             if item else " | " + tr("No security recorded", "ഈട് രേഖപ്പെടുത്തിയിട്ടില്ല"))
        return "\n".join(lines)
    if intent == "statement":
        return "\n".join(f"{date} | {tr(en, ma)} | {money(amount)}" for date,en,ma,amount in row["transactions"][:5])
    return tr("Try balance, FD details, loans or mini statement.", "ബാലൻസ്, എഫ്‌ഡി, വായ്പ അല്ലെങ്കിൽ മിനി സ്റ്റേറ്റ്‌മെന്റ് പരീക്ഷിക്കുക.")

def is_fd_lookup(question):
    phrase = normalize(question.replace("\u200c", "").replace("\u200d", ""))
    phrase = re.sub(r"\b(?:f d(?: s)?|fds?|fixed deposits?)\b", "fd", phrase)
    phrase = re.sub(r"എഫ്\s*ഡി|എഫ്ഡി|സ്ഥിര\s*നിക്ഷേപ(?:ത്തിന്റെ|ങ്ങളുടെ|ങ്ങൾ|ം)?", "fd", phrase)
    tokens = set(phrase.split())
    if "fd" not in tokens:
        return False
    public_topics = {
        "apply", "open", "opening", "eligibility", "form", "forms", "scheme", "schemes",
        "calculator", "brochure", "requirements", "documents", "rules", "circular", "pdf",
        "ഫോം", "അപേക്ഷ", "യോഗ്യത", "സർക്കുലർ", "നിയമം", "പിഡിഎഫ്",
    }
    if tokens & public_topics:
        return False
    personal = bool(tokens & {"my", "എന്റെ", "എൻറെ"})
    if tokens & {"rate", "rates", "പലിശ", "പലിശനിരക്ക്", "പലിശനിരക്കുകൾ"} and not personal:
        return False
    lookup = {"details", "detail", "maturity", "balance", "amount", "statement", "receipt",
              "വിവരം", "വിവരങ്ങൾ", "കാലാവധി", "തുക", "ബാലൻസ്"}
    request = {"need", "want", "show", "get", "check", "list", "വേണം", "കാണിക്കൂ", "തരൂ"}
    return phrase == "fd" or personal or bool(tokens & (lookup | request))


def member_intent(question):
    phrase = normalize(question.replace("\u200c","").replace("\u200d",""))
    tokens = set(phrase.split())
    if ("reports" in tokens and tokens & {"all","my","member"}) or ("എല്ലാ" in tokens and "റിപ്പോർ" in phrase):
        return "all"
    if tokens & {"mds","chitty","ചിട്ടി"}:
        return "mds"
    if tokens & {"share","shares","ഓഹരി","ഓഹരികൾ"} and (tokens & {"my","എന്റെ","എൻറെ"} or len(tokens)==1) or phrase in ("my membership","എന്റെ അംഗത്വം"):
        return "profile"
    if phrase in ("cash deposits","my cash deposits","deposit register","എന്റെ പണ നിക്ഷേപങ്ങൾ"):
        return "deposit"
    if is_fd_lookup(question):
        return "fd"
    if tokens & {"atm", "atms", "എടിഎം", "rate", "rates", "പലിശ", "പലിശനിരക്ക്"}:
        return None
    if "statement" in tokens or "സ്റ്റേറ്റ്മെന്റ്" in phrase or "transactions" in tokens:
        return "statement"
    if tokens & {"balance","ബാലൻസ്"}:
        return "balance"
    if phrase in ("profile","my profile","member profile","എന്റെ പ്രൊഫൈൽ"):
        return "profile"
    personal = bool(tokens & {"my","എന്റെ","എൻറെ"})
    if personal and "deposit" in tokens and not tokens & {"fd", "fixed"}:
        return "fd"
    if phrase in ("my loans","loan details","എന്റെ വായ്പ","loan security","my security","എന്റെ ഈട്") or personal and (tokens & {"loan","loans","emi"} or "വായ്പ" in phrase):
        return "loan"
    return None


def small_talk_reply(question, ml=False):
    phrase = normalize(question)
    responses = [
        ({"hi", "high", "hii", "hey", "hello", "halo", "good morning", "good evening",
          "ഹായ്", "ഹലോ", "നമസ്കാരം"},
         "Hi! How can I help you? You can ask about ATMs, membership, loans or circulars.",
         "നമസ്കാരം! എങ്ങനെ സഹായിക്കാം? എടിഎം, അംഗത്വം, വായ്പ, സർക്കുലർ എന്നിവയെക്കുറിച്ച് ചോദിക്കാം."),
        ({"how are you", "hi how are you", "hello how are you", "how are u", "how r u",
          "how are you doing", "how r you", "സുഖമാണോ", "എന്തൊക്കെയുണ്ട്", "ഹായ് സുഖമാണോ"},
         "I’m doing fine, thanks! How can I help you?",
         "സുഖമാണ്, നന്ദി! എങ്ങനെ സഹായിക്കാം?"),
        ({"thanks", "thank you", "thank you so much", "നന്ദി", "വളരെ നന്ദി"},
         "You’re welcome!", "സന്തോഷം!"),
        ({"bye", "goodbye", "see you", "വിട", "പിന്നെ കാണാം"},
         "Goodbye! Come back anytime you need help.", "വിട! സഹായം ആവശ്യമെങ്കിൽ വീണ്ടും ചോദിക്കാം."),
        ({"help", "what can you do", "what can i ask", "സഹായം", "എന്തൊക്കെ ചോദിക്കാം"},
         "Ask about ATM locations, society rules, circulars or forms. Sign in for your member reports.",
         "എടിഎം ലൊക്കേഷൻ, സംഘത്തിന്റെ ചട്ടങ്ങൾ, സർക്കുലറുകൾ, ഫോമുകൾ എന്നിവ ചോദിക്കാം. സ്വന്തം റിപ്പോർട്ടുകൾക്ക് ലോഗിൻ ചെയ്യുക."),
    ]
    for phrases, english, malayalam in responses:
        if phrase in phrases:
            return malayalam if ml else english
    return None

def atm_response(question):
    matches = find_atms(question, atms)
    if not atms:
        return tr("Upload the ATM Directory workbook using the data uploader.",
                  "ATM Directory Excel അപ്‌ലോഡ് ചെയ്യുക.")
    if not matches:
        return tr("I couldn’t match that location in the ATM directory. Try a district, locality or PIN code.",
                  "ATM പട്ടികയിൽ സ്ഥലം കണ്ടെത്താനായില്ല. ജില്ല, സ്ഥലം, അല്ലെങ്കിൽ പിൻകോഡ് നൽകി നോക്കൂ.")
    cards = []
    for row in matches[:50]:
        services = [key for key in ("Cash Withdrawal", "Balance Enquiry", "Mini Statement",
                    "Cash Deposit", "Ramp Access") if normalize(row.get(key, "")) == "yes"]
        map_url = str(row.get("Google Maps URL") or "")
        map_link = f' · <a href="{e(map_url)}" target="_blank" rel="noopener noreferrer">Map</a>' if map_url.startswith("https://") else ""
        cards.append(f"<li><b>{e(row.get('Locality'))}, {e(row.get('District'))}</b> · "
                     f"{e(row.get('Society Name'))}<br>{e(row.get('ATM Location / Landmark'))} · "
                     f"{e(row.get('Access Hours'))}{map_link}<br>"
                     f"Listed facilities: {e(', '.join(services) or 'None confirmed')}<br>"
                     f"Verification: {e(row.get('Verification Status'))}</li>")
    return f"Found {len(matches)} listing(s). Showing up to 50.<ul>{''.join(cards)}</ul>"

ATM_TERMS = {"atm", "atms", "എടിഎം", "എടിഎമ്മുകൾ"}
ATM_REPORT_TERMS = {"report", "summary", "analysis", "count", "many", "റിപ്പോർട്ട്", "എണ്ണം", "വിശകലനം"}

def atm_report(question):
    if not atms:
        return atm_response(question)
    ignore = ATM_REPORT_TERMS | {"by", "district", "districtwise", "wise", "breakdown", "total",
                                "ജില്ല", "ജില്ലതിരിച്ച്", "ജില്ലാവാരി", "ആകെ"}
    search = " ".join(word for word in normalize(question).split() if word not in ignore)
    matches = find_atms(search, atms)
    if not matches:
        return atm_response(search)
    from collections import Counter
    districts = Counter(str(row.get("District") or "Unspecified") for row in matches)
    facilities = ("Cash Withdrawal", "Balance Enquiry", "Mini Statement", "Cash Deposit", "Ramp Access")
    counts = [(field, sum(normalize(row.get(field, "")) == "yes" for row in matches))
              for field in facilities]
    district_rows = "".join(f"<li>{e(name)}: {count}</li>" for name, count in sorted(districts.items()))
    facility_rows = "".join(f"<li>{e(name)}: {count}</li>" for name, count in counts)
    return (
        f"<b>{tr('ATM directory report', 'ATM ഡയറക്ടറി റിപ്പോർട്ട്')}</b><br>"
        f"{tr('ATM entries', 'ATM രേഖകൾ')}: {len(matches)}<br>"
        f"{tr('By district', 'ജില്ല തിരിച്ച്')}<ul>{district_rows}</ul>"
        f"{tr('Facilities marked Yes', 'Yes എന്ന് രേഖപ്പെടുത്തിയ സൗകര്യങ്ങൾ')}<ul>{facility_rows}</ul>"
        f"<small>{tr('Source', 'ഉറവിടം')}: {e(workbook_path.name)} · ATM Directory</small>"
    )

PENSION_TERMS = {"pension", "pensions", "pensioners", "പെൻഷൻ", "പെൻഷൻപട്ടിക"}

def pension_response(question):
    if not pension_workbook_path:
        return tr("Upload a workbook with a Pension List sheet using the data uploader.",
                  "Pension List ഷീറ്റുള്ള Excel അപ്‌ലോഡ് ചെയ്യുക.")
    if pension_error:
        return e(pension_error)
    matched = pension_matches(question, pension_rows)
    if not matched:
        return tr("No pension summary rows match this query. Try pension list or a district name.",
                  "പൊരുത്തപ്പെടുന്ന പെൻഷൻ വിവരങ്ങൾ ലഭ്യമല്ല. പെൻഷൻ പട്ടികയോ ജില്ലയുടെ പേരോ ചോദിക്കുക.")
    headers = "".join(f"<th>{e(header)}</th>" for header in PENSION_COLUMNS)
    rows = "".join("<tr>" + "".join(f"<td>{e(str(value))}</td>" for value in row) + "</tr>"
                   for row in matched[:50])
    return f"<b>{len(matched)} pension summary row(s)</b> · Showing up to 50<table><thead><tr>{headers}</tr></thead><tbody>{rows}</tbody></table>"

def public_reply(question):
    if not question.strip():
        return
    tokens = words(question)
    wants_pdf = bool(tokens & {"pdf", "pdfs", "circular", "പിഡിഎഫ്"})
    results = search_pdf_catalog(question, pdf_paths, pdf_page_index)
    if not wants_pdf and tokens & PENSION_TERMS:
        state["service"] = "pension"
        bubble("Assistant", pension_response(question))
        return
    if not wants_pdf and tokens & ATM_TERMS:
        if tokens & ATM_REPORT_TERMS:
            state["service"] = "atm report"
            bubble("Assistant", atm_report(question))
            return
        state["service"] = "atm"
        bubble("Assistant", atm_response(question))
        return
    location = " ".join(PLACE_ALIASES.get(word, word) for word in normalize(question).split())
    places = {normalize(row.get(field, "")) for row in atms for field in ("District", "Locality")
              if row.get(field)}
    places.update(normalize(row[0]) for row in pension_rows)
    places.add("kollam")
    if not wants_pdf and location in places:
        service = state.get("service")
        if service == "atm":
            bubble("Assistant", atm_response(location))
        elif service == "atm report":
            bubble("Assistant", atm_report(location))
        elif service == "pension":
            bubble("Assistant", pension_response(location))
        else:
            bubble("Assistant", tr(f"Are you looking for ATMs or the pension list in {e(location.title())}?",
                                   "ഈ സ്ഥലത്തെ ATM വിവരങ്ങളാണോ പെൻഷൻ പട്ടികയാണോ വേണ്ടത്?"))
        return
    state.pop("service", None)
    if results:
        message = tr(f"{len(results)} PDF(s) found. Click a filename to open it.",
                     f"{len(results)} PDF കണ്ടെത്തി. തുറക്കാൻ ഫയൽ പേരിൽ ക്ലിക്ക് ചെയ്യുക.")
        bubble("Assistant", e(message), results)
        return
    message = tr(
        "No matching PDF found. Try the filename, circular number and year, or a keyword from the page.",
        "പൊരുത്തപ്പെടുന്ന PDF കണ്ടെത്താനായില്ല. ഫയൽ പേര്, സർക്കുലർ നമ്പറും വർഷവും, അല്ലെങ്കിൽ പേജിലെ ഒരു വാക്ക് നൽകി നോക്കുക.",
    ) if pdf_paths else tr(
        "No PDFs are loaded. Upload them under Data files.",
        "PDF ലോഡ് ചെയ്തിട്ടില്ല. Data files വഴി PDF ചേർക്കുക.",
    )
    if pdf_issues:
        message += tr(" Some PDFs could not be indexed. Ask for PDF list to check their status.",
                      " ചില PDF-കളുടെ ഉള്ളടക്കം തിരയാനായില്ല. PDF list ചോദിച്ച് സ്ഥിതി പരിശോധിക്കാം.")
    bubble("Assistant", e(message))



DATA = Path(__file__).resolve().parent / "demo_data"

def e(value):
    return escape(str(value or "—"))

def tr(en, ml):
    return ml if language == "ml" else en

def bubble(role, body, links=()):
    messages.append((role, body, tuple(links)))

def ask(question):
    question = question.strip()
    if not question:
        return
    bubble("You", e(question))
    greeting = small_talk_reply(question, language == "ml")
    tokens = words(question)
    public = tokens & (ATM_TERMS | PENSION_TERMS | {"pdf", "pdfs", "circular", "rules", "rule", "പിഡിഎഫ്"})
    intent = None if public else member_intent(question)
    if greeting:
        bubble("Assistant", e(greeting))
    elif intent:
        reply = member_reply(st.session_state.member, intent, language == "ml", st.session_state.records)
        bubble("Assistant", e(reply).replace("\n", "<br>"))
    else:
        public_reply(question)

@st.cache_resource(show_spinner=False)
def speech_model():
    import whisper
    return whisper.load_model("base", device="cpu")

def transcribe(audio):
    import subprocess
    import numpy as np

    if not 0 < len(audio) <= 10 * 1024 * 1024:
        raise ValueError("Choose an audio file up to 10 MB.")
    decoded = subprocess.run(
        ["ffmpeg", "-nostdin", "-v", "error", "-i", "pipe:0", "-t", "30",
         "-ac", "1", "-ar", "16000", "-f", "f32le", "pipe:1"],
        input=audio, capture_output=True, check=True, timeout=30,
    )
    samples = np.frombuffer(decoded.stdout, dtype="<f4").copy()
    if not samples.size or np.max(np.abs(samples)) < 1e-4:
        raise ValueError("No audible speech detected.")
    return speech_model().transcribe(samples, language=language, fp16=False,
                                     temperature=0, verbose=None)["text"].strip()

def load_uploads(items):
    # Each browser session has a separate directory and document index.
    root = Path(st.session_state.upload_directory.name)
    found = {}
    for item in items:
        name = Path(item.name).name
        data = item.getvalue()
        if not data or len(data) > 10 * 1024 * 1024:
            st.warning(f"{name}: choose a nonempty file up to 10 MB.")
            continue
        fingerprint = sha256(data).hexdigest()
        if fingerprint not in found:
            target = root / fingerprint / name
            target.parent.mkdir(exist_ok=True)
            if not target.exists():
                target.write_bytes(data)
            found[fingerprint] = target
    return tuple(found.values())

def load_documents(paths):
    key = tuple(paths)
    if st.session_state.get("document_key") != key:
        passages, notices, issues = index_pdfs(paths, ocr=True)
        st.session_state.document_index = index_page_words(passages), issues, notices
        st.session_state.document_key = key
    return st.session_state.document_index

def show_pdf(path, page):
    try:
        with fitz.open(path) as doc:
            if doc.needs_pass or not 1 <= page <= len(doc):
                st.warning(pdf_issues.get(path, "This page cannot be opened."))
                return
            if path in pdf_issues:
                st.caption(pdf_issues[path])
            st.image(doc[page-1].get_pixmap(matrix=fitz.Matrix(1.4, 1.4)).tobytes("png"))
    except (OSError, ValueError, RuntimeError):
        st.warning("This PDF could not be opened.")

st.set_page_config(page_title="Saigals Cooperative Society", layout="wide")
st.title("Saigals Cooperative Society")
st.caption("Paravur, Kollam · Public demo with fictional member records")
banner = DATA / "aju.jpg"
if banner.is_file():
    st.image(str(banner), width=360)

language = st.radio("Language", ["en", "ml"], format_func={"en": "English", "ml": "മലയാളം"}.get,
                    horizontal=True)
for key, default in (("member", None), ("messages", []), ("service_state", {}), ("pdf_open", None), ("records", None)):
    if key not in st.session_state:
        st.session_state[key] = default
if st.session_state.records is None:
    st.session_state.records = deepcopy(MEMBERS)
if "upload_directory" not in st.session_state:
    st.session_state.upload_directory = TemporaryDirectory(prefix="saigals-")
messages = st.session_state.messages
state = st.session_state.service_state

with st.expander(tr("Demo member sign-in", "മാതൃകാ അംഗ ലോഗിൻ")):
    if st.session_state.member:
        st.write(f"Signed in as {MEMBERS[st.session_state.member]['name']}")
        if st.button("Sign out"):
            st.session_state.member = None
            messages.clear()
            st.session_state.pop("deposit_draft", None)
            state.clear()
            st.session_state.pdf_open = None
            st.rerun()
    else:
        st.caption("Fictional test account · member02 / demo2026")
        with st.form("member_login", clear_on_submit=True):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            if st.form_submit_button("Sign in"):
                member = authenticate(username, password)
                if member:
                    st.session_state.member = member
                    messages.clear()
                    state.clear()
                    st.session_state.pdf_open = None
                    st.rerun()
                st.error("Incorrect demo username or password.")

with st.expander(tr("Data files", "ഡാറ്റ ഫയലുകൾ")):
    st.caption("Use public or sample files only. The built-in data are for testing.")
    uploads = st.file_uploader("PDF, ATM workbook or pension summary", type=["pdf", "xlsx", "html", "htm"],
                               accept_multiple_files=True)
    uploaded_paths = load_uploads(uploads)

workbook_path = next(DATA.glob("*ATM*.xlsx"), None)
pension_workbook_path = next(DATA.glob("*Pension*.xlsx"), None)
for path in uploaded_paths:
    if path.suffix.lower() == ".pdf":
        continue
    try:
        if path.suffix.lower() in {".html", ".htm"}:
            path = html_atm_workbook(path)
        with_context = load_workbook(path, read_only=True, data_only=True)
        try:
            if "ATM Directory" in with_context.sheetnames:
                read_atms(path)
                workbook_path = path
            if "Pension List" in with_context.sheetnames:
                read_pension_summary(path)
                pension_workbook_path = path
        finally:
            with_context.close()
    except (ValueError, OSError, KeyError, StopIteration, InvalidFileException, BadZipFile, etree.ParserError):
        st.warning(f"Could not load {path.name}. Check the worksheet name and column headings.")

atms = read_atms(workbook_path) if workbook_path else []
pension_rows = read_pension_summary(pension_workbook_path) if pension_workbook_path else []
pension_error = ""
pdf_paths = [path for path in uploaded_paths if path.suffix.lower() == ".pdf"]
if not pdf_paths:
    pdf_paths = sorted((DATA / "Rules").glob("*.pdf"))
pdf_page_index, pdf_issues, pdf_notices = load_documents(pdf_paths)

if st.session_state.member:
    with st.expander(tr("Member reports", "അംഗ റിപ്പോർട്ടുകൾ")):
        report = st.selectbox("Report", ["all", *REPORTS],
                             format_func=lambda key: tr("All reports", "എല്ലാ റിപ്പോർട്ടുകളും") if key == "all" else tr(*REPORTS[key]))
        if st.button(tr("Show report", "റിപ്പോർട്ട് കാണിക്കുക")):
            label = tr("All reports", "എല്ലാ റിപ്പോർട്ടുകളും") if report == "all" else tr(*REPORTS[report])
            bubble("You", e(label))
            bubble("Assistant", e(member_reply(st.session_state.member, report, language == "ml", st.session_state.records)).replace("\n", "<br>"))

    with st.expander(tr("Demo cash deposit", "മാതൃകാ പണ നിക്ഷേപം")):
        st.caption("Updates fictional data in this browser session.")
        with st.form("deposit"):
            amount = st.text_input("Amount in rupees")
            if st.form_submit_button("Preview deposit"):
                st.session_state.pop("deposit_draft", None)
                try:
                    st.session_state.deposit_draft = prepare_deposit(st.session_state.member, amount)
                except ValueError:
                    st.error("Enter a positive amount up to ₹1,000,000 with at most two decimal places.")
        draft_deposit = st.session_state.get("deposit_draft")
        if draft_deposit:
            st.write(f"Deposit amount: {money(draft_deposit[1])}")
            if st.button("Confirm demo deposit"):
                reference = record_deposit(st.session_state.member, draft_deposit, st.session_state.records)
                st.session_state.pop("deposit_draft")
                st.success(f"Demo deposit recorded: {reference}")

with st.expander(tr("Voice and on-screen keyboard", "ശബ്ദവും കീബോർഡും")):
    recorded = st.audio_input(tr("Record your question", "ചോദ്യം റെക്കോർഡ് ചെയ്യുക"))
    audio_file = st.file_uploader("Or upload an audio file", type=["wav", "mp3", "m4a", "ogg", "webm"], key="audio")
    if st.button("Transcribe"):
        audio = recorded or audio_file
        if not audio:
            st.info("Record or upload audio first.")
        else:
            try:
                with st.spinner("Transcribing… The first use downloads the model."):
                    st.session_state.draft = transcribe(audio.getvalue())
                if not st.session_state.draft:
                    st.info("No speech recognized.")
            except Exception:
                st.error("Transcription failed. Try a short WAV recording. If it persists, check the deployment logs for FFmpeg and Whisper.")
    chars = ("abcdefghijklmnopqrstuvwxyz" if language == "en" else
             "അ ആ ഇ ഈ ഉ ഊ എ ഏ ഐ ഒ ഓ ഔ ക ഖ ഗ ഘ ച ജ ഞ ട ഡ ണ ത ദ ധ ന പ ഫ ബ ഭ മ യ ര ല വ ശ ഷ സ ഹ ള ഴ റ ൻ ൽ ർ ാ ി ീ ു ൂ െ േ ൈ ൊ ോ ൌ ് ം".split())
    char = st.selectbox("Character", list(chars) + ["Space"])
    if st.button("Insert character"):
        st.session_state.draft = st.session_state.get("draft", "") + (" " if char == "Space" else char)
    with st.form("voice_keyboard_send"):
        draft = st.text_input(tr("Review or edit question", "ചോദ്യം പരിശോധിക്കുക"), key="draft")
        if st.form_submit_button(tr("Send question", "ചോദ്യം അയയ്ക്കുക")):
            ask(draft)

question = st.chat_input(tr("Ask about ATMs, membership or your demo account", "ATM, അംഗത്വം അല്ലെങ്കിൽ അക്കൗണ്ട് സംബന്ധിച്ച് ചോദിക്കുക"))
if question:
    ask(question)

for turn, (role, body, links) in enumerate(messages):
    with st.chat_message("user" if role == "You" else "assistant"):
        st.markdown(body, unsafe_allow_html=True)
        for index, (path, page, reason) in enumerate(links):
            key = (turn, index)
            label = f"{path.name} · p. {page}" if reason == "page" else path.name
            if st.session_state.pdf_open == key:
                left, right = st.columns([2, 3])
                with left:
                    if st.button("Close PDF", key=f"close_{turn}_{index}"):
                        st.session_state.pdf_open = None
                        st.rerun()
                with right:
                    show_pdf(path, page)
            elif st.button(label, key=f"pdf_{turn}_{index}"):
                st.session_state.pdf_open = key
                st.rerun()
