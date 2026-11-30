

# 1. Install the libraries
# %pip -q install "PyMuPDF>=1.24,<2" "openpyxl>=3.1,<4" "ipywidgets>=8,<9" "openai-whisper==20250625" "Pillow>=10,<13" "lxml>=5,<8"

from pathlib import Path
from google.colab import files, output
output.enable_custom_widget_manager()

base = Path("/content/society_chatbot")
excel_dir = base / "excel"
rules_dir = base / "Rules"
excel_dir.mkdir(parents=True, exist_ok=True)
rules_dir.mkdir(parents=True, exist_ok=True)

def upload_to(folder, allowed):
    received = files.upload()
    saved = []
    for name, content in received.items():
        path = folder / Path(name).name
        if path.suffix.lower() in allowed:
            path.write_bytes(content)
            saved.append(path)
    return saved

# OCR for scanned English and Malayalam pages.
!apt-get -qq update && apt-get -qq install -y ffmpeg tesseract-ocr-eng tesseract-ocr-mal

# 2. Optional: upload ATM and/or public pension summary workbooks together.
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

workbooks = upload_to(excel_dir, {".xlsx", ".html", ".htm"})
workbook_path = pension_workbook_path = None
for path in workbooks:
    try:
        if path.suffix.lower() in {".html", ".htm"}:
            path = html_atm_workbook(path)
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            if "ATM Directory" in workbook.sheetnames and workbook_path is None:
                workbook_path = path
            if "Pension List" in workbook.sheetnames and pension_workbook_path is None:
                pension_workbook_path = path
        finally:
            workbook.close()
    except (ValueError, OSError, KeyError, InvalidFileException, BadZipFile, etree.ParserError) as error:
        print(f"Could not read {path.name}: {error}")
print("ATM workbook:", workbook_path.name if workbook_path else "Not uploaded")
print("Pension workbook:", pension_workbook_path.name if pension_workbook_path else "Not uploaded")

# 3. Select the PDFs for this run. Older uploads are not added automatically.
from hashlib import sha256
from uuid import uuid4

pdf_batch = rules_dir / uuid4().hex
pdf_batch.mkdir()
uploaded = upload_to(pdf_batch, {".pdf"})
pdf_paths = []
seen = set()
for path in uploaded:
    with path.open("rb") as stream:
        digest = sha256()
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    fingerprint = digest.digest()
    if fingerprint not in seen:
        pdf_paths.append(path)
        seen.add(fingerprint)
print(f"PDFs selected: {len(uploaded)} | Unique PDFs: {len(pdf_paths)} | Duplicate copies skipped: {len(uploaded) - len(pdf_paths)}")

# 4. Read, index and search the uploaded documents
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

pension_rows = []
pension_error = ""
if pension_workbook_path:
    try:
        pension_rows = read_pension_summary(pension_workbook_path)
    except (ValueError, OSError, KeyError) as error:
        pension_error = str(error)

atms = read_atms(workbook_path) if workbook_path else []
passages, notices, pdf_issues = index_pdfs(pdf_paths)
pdf_page_index = index_page_words(passages)
print(f"ATM listings: {len(atms)}")
print(f"PDF files: {len(pdf_paths)} | Files with searchable text: {len({page.source for page in passages})} | Searchable pages: {len(passages)}")
for path, issue in pdf_issues.items():
    print(f"{path.name}: {issue}")
for notice in notices:
    print(notice)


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

def record_deposit(current_key, draft):
    if draft is None or current_key not in MEMBERS or draft[0] != current_key:
        raise ValueError("sign_in")
    key, amount = draft
    row = MEMBERS[key]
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

def member_reply(key, intent, ml=False):
    tr = lambda en, ma: ma if ml else en
    if key not in MEMBERS:
        return tr("Please sign in as a member first.", "ആദ്യം അംഗമായി ലോഗിൻ ചെയ്യുക.")
    row = MEMBERS[key]
    if intent == "all":
        return "\n\n".join(tr(*labels) + "\n" + member_reply(key, report, ml)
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

# 5. Open the interactive chatbot screen
from html import escape
from IPython.display import display
import ipywidgets as widgets

def e(value):
    return escape(str(value or "—"))

def heading(text):
    return widgets.HTML(f'<h2 class="saigals-section-title">{e(text)}</h2>')


chat_output = widgets.VBox(layout=widgets.Layout(width="100%", min_width="0"))
chat_output.add_class("saigals-transcript")
viewer_image = widgets.Image(format="png", layout=widgets.Layout(width="100%", max_width="560px"))
viewer_note = widgets.HTML("Select a PDF or ask the assistant to open a cited page.")
document_select = widgets.Dropdown(options=[("Choose PDF", None)] +
                                    [(path.name, path) for path in pdf_paths],
                                    description="PDF", layout=widgets.Layout(width="100%"))
page_select = widgets.BoundedIntText(value=1, min=1, max=1, description="Page",
                                    layout=widgets.Layout(width="160px"))
download = widgets.Button(description="Download PDF", icon="download", disabled=True)
question_input = widgets.Text(placeholder="Ask about an ATM, membership, loan or circular…",
                              layout=widgets.Layout(flex="1 1 auto", width="auto"))
send = widgets.Button(description="Send", icon="paper-plane", button_style="success",
                      layout=widgets.Layout(width="96px"))
state = {"source": None, "page": 1, "updating": False}
history = []
def bubble(role, body, links=()):
    if role == "Assistant":
        state["last_reply"] = body
    outgoing = role == "You"
    label = (tr("You", "നിങ്ങൾ") if outgoing else tr("Assistant", "സഹായി"))
    tone = "saigals-outgoing" if outgoing else "saigals-incoming"
    content = widgets.HTML(
        f'<div class="saigals-message {tone}">'
        f'<div class="saigals-message-label">{label}</div>'
        f'{body}</div>'
    )
    card = widgets.VBox([content, *links], layout=widgets.Layout(
        width="100%" if links else "auto", max_width="100%", min_width="0", grid_gap="4px"))
    card.add_class("saigals-message-card")
    row = widgets.HBox([card], layout=widgets.Layout(
        width="100%", justify_content="flex-end" if outgoing else "flex-start",
        margin="5px 0"))
    row.add_class("saigals-message-row")
    history.append(row)
    chat_output.children = tuple(history)


def pdf_link(path, page, reason):
    label = path.name
    if path in pdf_issues:
        label += " · " + tr("Text unavailable", "തിരയാവുന്ന ടെക്സ്റ്റില്ല")
    if reason == "page":
        label += f" · {tr('Page', 'പേജ്')} {page}"
    button = widgets.Button(description=label, icon="file-pdf-o", tooltip=label,
                            layout=widgets.Layout(width="100%", min_height="34px"))
    result_row = widgets.HBox([button], layout=widgets.Layout(
        width="100%", min_width="0", flex_flow="row wrap", align_items="flex-start"))
    result_row.add_class("saigals-pdf-row")

    def open_match(_):
        preview(None)
        state["pdf_host"] = result_row
        result = preview(path, page)
        if not result:
            # Keep Close available for an invalid or unreadable PDF.
            set_viewer_visible(True)
        button.layout.width = "auto"
        result_row.children = (button, view_panel)
        result_row.add_class("saigals-pdf-open")

    button.add_class("society-pdf-link")
    button.on_click(open_match)
    return result_row

def set_viewer_visible(visible):
    view_panel.layout.display = None if visible else "none"

def preview(path, page=1):
    if path is None:
        previous = state.pop("pdf_host", None)
        if previous is not None:
            previous.children = previous.children[:1]
            previous.remove_class("saigals-pdf-open")
            previous.children[0].layout.width = "100%"
        set_viewer_visible(False)
        state.update(source=None, page=1)
        viewer_image.value = b""
        viewer_note.value = "Select a PDF or ask the assistant to open a cited page."
        download.disabled = True
        state["updating"] = True
        try:
            document_select.value = None
        finally:
            state["updating"] = False
        return
    try:
        with fitz.open(path) as pdf:
            if pdf.needs_pass or not len(pdf):
                raise ValueError(pdf_issues.get(path, "This PDF cannot be previewed."))
            if not 1 <= page <= len(pdf):
                raise ValueError(f"Choose a page from 1 to {len(pdf)}.")
            image_bytes = pdf[page-1].get_pixmap(matrix=fitz.Matrix(1.15, 1.15), alpha=False).tobytes("png")
            state["updating"] = True
            try:
                document_select.value = path
                page_select.max = len(pdf)
                page_select.value = page
            finally:
                state["updating"] = False
            viewer_image.value = image_bytes
            viewer_note.value = f"<b>{e(path.name)}</b> · Page {page} of {len(pdf)}"
            if path in pdf_issues:
                viewer_note.value += f"<br>{e(pdf_issues[path])}"
            download.disabled = False
            state.update(source=path, page=page)
            set_viewer_visible(True)
            return True
    except (ValueError, RuntimeError, OSError) as error:
        viewer_image.value = b""
        viewer_note.value = e(pdf_issues.get(path, str(error)))
        download.disabled = True
        set_viewer_visible(False)
        return False

def selection_changed(change):
    if not state["updating"]:
        preview(document_select.value, 1 if change["owner"] is document_select else page_select.value)

document_select.observe(selection_changed, names="value")
page_select.observe(selection_changed, names="value")
download.on_click(lambda _: files.download(str(document_select.value)) if document_select.value else None)

def atm_response(question):
    matches = find_atms(question, atms)
    if not atms:
        return tr("Upload the ATM Directory workbook in Cell 2, then rerun Cells 4 and 5.",
                  "Cell 2-ൽ ATM Directory Excel അപ്‌ലോഡ് ചെയ്ത് Cell 4, 5 വീണ്ടും റൺ ചെയ്യുക.")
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
        return tr("Upload a workbook with a Pension List sheet in Cell 2, then rerun Cells 4 and 5.",
                  "Cell 2-ൽ Pension List ഷീറ്റുള്ള Excel അപ്‌ലോഡ് ചെയ്ത് Cell 4, 5 വീണ്ടും റൺ ചെയ്യുക.")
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

def ask(question):
    if not question.strip():
        return
    bubble("You", e(question))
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
        bubble("Assistant", e(message), [pdf_link(*match) for match in results])
        return
    message = tr(
        "No matching PDF found. Try the filename, circular number and year, or a keyword from the page.",
        "പൊരുത്തപ്പെടുന്ന PDF കണ്ടെത്താനായില്ല. ഫയൽ പേര്, സർക്കുലർ നമ്പറും വർഷവും, അല്ലെങ്കിൽ പേജിലെ ഒരു വാക്ക് നൽകി നോക്കുക.",
    ) if pdf_paths else tr(
        "No PDFs are loaded. Upload them in Cell 3 and rerun Cells 4 and 5.",
        "PDF ലോഡ് ചെയ്തിട്ടില്ല. Cell 3-ൽ PDF ചേർത്ത് Cell 4, Cell 5 വീണ്ടും റൺ ചെയ്യുക.",
    )
    if pdf_issues:
        message += tr(" Some PDFs could not be indexed. Ask for PDF list to check their status.",
                      " ചില PDF-കളുടെ ഉള്ളടക്കം തിരയാനായില്ല. PDF list ചോദിച്ച് സ്ഥിതി പരിശോധിക്കാം.")
    bubble("Assistant", e(message))

def send_message(_=None):
    text = question_input.value
    question_input.value = ""
    ask(text)

send.on_click(send_message)
question_input.on_submit(send_message)

composer = widgets.HBox(layout=widgets.Layout(flex_flow="row wrap", grid_gap="6px"))
chat_panel = widgets.VBox([heading("Society Assistant"), chat_output, composer],
                          layout=widgets.Layout(width="100%", min_width="0"))
chat_panel.add_class("saigals-chat-panel")
composer.add_class("saigals-composer")
close_pdf = widgets.Button(description="Close PDF", icon="times",
                           layout=widgets.Layout(width="125px"))
close_pdf.on_click(lambda _: preview(None))
viewer_header = widgets.HBox([heading("PDF Viewer"), close_pdf], layout=widgets.Layout(
    justify_content="space-between", align_items="center", flex_flow="row wrap"))
view_panel = widgets.VBox([viewer_header, document_select,
                          widgets.HBox([page_select, download], layout=widgets.Layout(flex_flow="row wrap")), viewer_note, viewer_image],
                         layout=widgets.Layout(min_width="0", display="none"))

view_panel.add_class("saigals-pdf-panel")

# Member login, language selection and voice controls
import tempfile

language = widgets.ToggleButtons(options=[("English","en"),("മലയാളം","ml")], description="Language")
username = widgets.Text(description="Member ID", placeholder="Demo username")
password = widgets.Password(description="Password")
login = widgets.Button(description="Sign in", button_style="success")
logout = widgets.Button(description="Sign out", disabled=True)
login_note = widgets.HTML()
account_actions = widgets.HBox(layout=widgets.Layout(flex_flow="row wrap"))
voice_status = widgets.HTML()
upload_audio = widgets.FileUpload(accept="audio/*,.mp3,.wav,.m4a,.webm,.ogg", multiple=False,
                                  description="Upload audio", icon="microphone")
record_audio = widgets.Button(description="Record", icon="microphone",
                              layout=widgets.Layout(width="112px"))
upload_audio.icon = "upload"
upload_audio.layout.width = "155px"
composer.children = (question_input, record_audio, upload_audio, send)
session = {"member": None}
audio_model = None

def tr(en, ml):
    return ml if language.value == "ml" else en

def update_status():
    key = session["member"]
    login_note.value = e(tr("Signed in as ", "ലോഗിൻ ചെയ്തു: ") + MEMBERS[key]["name"] if key else
                         tr("Public access. Sign in for your demo accounts.", "പൊതു സേവനങ്ങൾ ലഭ്യമാണ്. അക്കൗണ്ട് വിവരങ്ങൾക്ക് ലോഗിൻ ചെയ്യുക."))
    login.disabled = username.disabled = password.disabled = bool(key)
    logout.disabled = not key
    deposit_toggle.disabled = not key
    deposit_toggle.description = tr("Deposit entry", "നിക്ഷേപ എൻട്രി")
    for button in account_actions.children:
        button.disabled = not key
    question_input.placeholder = tr("Ask a question…", "ഒരു ചോദ്യം ചോദിക്കൂ…")
    send.description = tr("Send", "അയയ്ക്കുക")
    login.description = tr("Sign in", "ലോഗിൻ")
    logout.description = tr("Sign out", "പുറത്തുകടക്കുക")
    record_audio.description = tr("Record", "റെക്കോർഡ്")
    upload_audio.description = tr("Upload audio", "ഓഡിയോ ചേർക്കുക")
    for button, (en, ml, _) in zip(account_actions.children, action_specs):
        button.description = tr(en, ml)

def clear_session():
    session["member"] = None
    history.clear()
    state.pop("service", None)
    question_input.value = ""
    password.value = ""
    username.value = ""
    state["last_reply"] = ""
    voice_status.value = ""
    document_select.value = None
    preview(None)
    bubble("Assistant", tr("Ask about a society service or sign in for account details.",
                          "സംഘത്തിന്റെ സേവനങ്ങൾ ചോദിച്ചറിയാം. അക്കൗണ്ട് വിവരങ്ങൾക്ക് ലോഗിൻ ചെയ്യുക."))
    update_status()

def do_login(_):
    key = authenticate(username.value, password.value)
    password.value = ""
    if key is None:
        login_note.value = e(tr("Incorrect username or password.", "യൂസർ ഐഡി അല്ലെങ്കിൽ പാസ്‌വേഡ് തെറ്റാണ്."))
        return
    session["member"] = key
    preview(None)
    history.clear()
    state.pop("service", None)
    question_input.value = ""
    bubble("Assistant", e(tr("Welcome, ", "സ്വാഗതം, ") + MEMBERS[key]["name"] + "."))
    update_status()

public_ask = ask

def ask(question):
    if not question.strip():
        return
    greeting = small_talk_reply(question, language.value == "ml")
    if greeting:
        bubble("You", e(question))
        bubble("Assistant", e(greeting))
        return
    document_request = words(question) & {"pdf", "pdfs", "circular", "rule", "rules", "പിഡിഎഫ്"}
    intent = None if document_request or words(question) & (PENSION_TERMS | ATM_TERMS) else member_intent(question)
    own_account = bool(words(question) & {"എന്റെ", "എൻറെ"}) or "my" in normalize(question).split()
    if intent and not is_fd_lookup(question) and not own_account and not session["member"]:
        if search_pdf_catalog(question, pdf_paths, pdf_page_index):
            intent = None
    if intent:
        bubble("You", e(question))
        reply = member_reply(session["member"], intent, language.value == "ml")
        bubble("Assistant", e(reply).replace("\n", "<br>"))
    else:
        public_ask(question)

login.on_click(do_login)
logout.on_click(lambda _: clear_session())
language.observe(lambda _: update_status(), names="value")
action_specs = [
    ("All member reports", "എല്ലാ റിപ്പോർട്ടുകളും", "All member reports"),
    ("Membership & shares", "അംഗത്വവും ഓഹരിയും", "My profile"),
    ("Cash deposits", "പണ നിക്ഷേപങ്ങൾ", "Cash deposits"),
    ("MDS chitty", "MDS ചിട്ടി", "My MDS chitty"),
    ("Balance", "ബാലൻസ്", "My balance"),
    ("FD details", "എഫ്‌ഡി വിവരങ്ങൾ", "My FD details"),
    ("Loans", "വായ്പ", "My loans"),
    ("Mini statement", "മിനി സ്റ്റേറ്റ്‌മെന്റ്", "Mini statement"),
]
buttons=[]
for en, ml, prompt in action_specs:
    button=widgets.Button(description=en, layout=widgets.Layout(width="155px"))
    button.on_click(lambda _, q=prompt: ask(q))
    buttons.append(button)
account_actions.children = tuple(buttons)

# A confirmed entry affects the signed-in demo savings account only.
deposit_toggle = widgets.Button(description="Deposit entry", disabled=True)
deposit_amount = widgets.Text(description="INR", placeholder="Example: 500")
deposit_prepare = widgets.Button(description="Preview")
deposit_confirm = widgets.Button(description="Confirm", button_style="success", disabled=True)
deposit_note = widgets.HTML()
deposit_panel = widgets.VBox([widgets.HBox([deposit_amount, deposit_prepare, deposit_confirm],
                                            layout=widgets.Layout(flex_flow="row wrap")), deposit_note])
deposit_panel.layout.display = "none"
deposit_state = {"draft": None}

def reset_deposit(_=None):
    deposit_state["draft"] = None
    deposit_confirm.disabled = True
    deposit_panel.layout.display = "none"
    deposit_note.value = ""
    deposit_amount.value = ""

def preview_deposit(_):
    deposit_state["draft"] = None
    deposit_confirm.disabled = True
    try:
        deposit_state["draft"] = prepare_deposit(session["member"], deposit_amount.value)
    except ValueError:
        deposit_note.value = e(tr("Sign in and enter a positive amount with up to two decimal places.",
                                  "ലോഗിൻ ചെയ്ത് രണ്ട് ദശാംശം വരെയുള്ള പോസിറ്റീവ് തുക നൽകുക."))
        return
    key, amount = deposit_state["draft"]
    deposit_note.value = e(tr("Confirm demo cash deposit of ", "മാതൃകാ പണ നിക്ഷേപം സ്ഥിരീകരിക്കുക: ")
                           + money(amount) + " | " + MEMBERS[key]["id"])
    deposit_confirm.disabled = False

def confirm_deposit(_):
    draft = deposit_state["draft"]
    deposit_state["draft"] = None
    deposit_confirm.disabled = True
    try:
        ref = record_deposit(session["member"], draft)
    except ValueError:
        deposit_note.value = e(tr("Preview the deposit again.", "നിക്ഷേപം വീണ്ടും പരിശോധിക്കുക."))
        return
    deposit_amount.value = ""
    reply = tr("Demo deposit recorded. Reference: ", "മാതൃകാ നിക്ഷേപം രേഖപ്പെടുത്തി. റഫറൻസ്: ") + ref
    deposit_note.value = e(reply)
    bubble("Assistant", e(reply))

def amount_changed(_):
    deposit_state["draft"] = None
    deposit_confirm.disabled = True
    deposit_note.value = ""

deposit_toggle.on_click(lambda _: reset_deposit() if deposit_panel.layout.display != "none"
                        else setattr(deposit_panel.layout, "display", None))
deposit_prepare.on_click(preview_deposit)
deposit_confirm.on_click(confirm_deposit)
deposit_amount.observe(amount_changed, names="value")
logout.on_click(reset_deposit)

def transcribe_audio(data):
    global audio_model
    import subprocess
    import numpy as np
    upload_audio.disabled = record_audio.disabled = True
    try:
        if not data or len(data) > 15 * 1024 * 1024:
            voice_status.value = e(tr("Choose a nonempty audio file under 15 MB.",
                                      "15 MB-ൽ താഴെയുള്ള ഒരു ഓഡിയോ ഫയൽ തിരഞ്ഞെടുക്കുക."))
            return
        # Decode both microphone recordings and uploaded audio to 16 kHz mono.
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "recording"
            path.write_bytes(data)
            try:
                decoded = subprocess.run([
                    "ffmpeg", "-nostdin", "-v", "error", "-i", str(path),
                    "-t", "60", "-vn", "-ac", "1", "-ar", "16000", "-f", "f32le", "pipe:1",
                ], capture_output=True, check=True, timeout=45)
            except (OSError, subprocess.SubprocessError):
                voice_status.value = e(tr(
                    "Could not read the recording. Try a WAV or MP3 file, or rerun Cell 1 to install FFmpeg.",
                    "റെക്കോർഡിങ് വായിക്കാനായില്ല. WAV അല്ലെങ്കിൽ MP3 പരീക്ഷിക്കുക, അല്ലെങ്കിൽ FFmpeg ഇൻസ്റ്റാൾ ചെയ്യാൻ Cell 1 വീണ്ടും റൺ ചെയ്യുക.",
                ))
                return
        samples = np.frombuffer(decoded.stdout, dtype="<f4").copy()
        if not samples.size or np.max(np.abs(samples)) < 1e-4:
            voice_status.value = e(tr("No audible recording was detected.", "കേൾക്കാവുന്ന ശബ്ദം കണ്ടെത്താനായില്ല."))
            return
        if audio_model is None:
            voice_status.value = e(tr("Loading the Whisper model. The first download may take a few minutes.",
                                      "Whisper മോഡൽ ലോഡ് ചെയ്യുന്നു. ആദ്യ ഡൗൺലോഡിന് കുറച്ച് സമയം എടുത്തേക്കാം."))
            try:
                import whisper
                audio_model = whisper.load_model("base", device="cpu")
            except Exception:
                voice_status.value = e(tr(
                    "The Whisper model could not load. Check the Colab connection, rerun Cell 1 if setup failed, then retry.",
                    "Whisper മോഡൽ ലോഡ് ചെയ്യാനായില്ല. Colab കണക്ഷൻ പരിശോധിക്കുക. ഇൻസ്റ്റാളേഷൻ പരാജയപ്പെട്ടെങ്കിൽ Cell 1 വീണ്ടും റൺ ചെയ്യുക.",
                ))
                return
        voice_status.value = e(tr("Transcribing audio…", "ഓഡിയോ എഴുത്തിലേക്ക് മാറ്റുന്നു…"))
        try:
            result = audio_model.transcribe(samples, language=language.value, task="transcribe",
                                            fp16=False, temperature=0.0, verbose=None)
            transcript = result["text"].strip()
        except Exception:
            voice_status.value = e(tr("Transcription failed. Try a shorter recording.", "ശബ്ദം എഴുത്തിലേക്ക് മാറ്റാനായില്ല. ചെറിയ റെക്കോർഡിങ് പരീക്ഷിക്കുക."))
            return
        if not transcript:
            voice_status.value = e(tr("No speech was detected.", "സംസാരം തിരിച്ചറിയാനായില്ല."))
            return
        question_input.value = transcript
        voice_status.value = e(tr("Review the transcript, then press Enter or Send.",
                                  "എഴുത്ത് പരിശോധിച്ച് Enter അല്ലെങ്കിൽ Send അമർത്തുക."))
    finally:
        upload_audio.disabled = record_audio.disabled = False


def transcribe_upload(change):
    if change["new"]:
        try:
            transcribe_audio(bytes(change["new"][0]["content"]))
        finally:
            upload_audio.value = ()


def record_question(_):
    import base64
    record_audio.disabled = upload_audio.disabled = True
    voice_status.value = e(tr("Allow the microphone, then speak.", "മൈക്രോഫോൺ അനുവദിച്ച് സംസാരിക്കുക."))
    try:
        from google.colab.output import eval_js
        voice_js.clear_output(wait=False)
        result = eval_js(r"""
                (async () => {
                    let stream, stop, timer, permissionExpired = false;
                    try {
                        if (!navigator.mediaDevices?.getUserMedia || !window.MediaRecorder) {
                            return {error: "NotSupportedError"};
                        }
                        stream = await Promise.race([
                            navigator.mediaDevices.getUserMedia({audio: true}).then(media => {
                                if (permissionExpired) {
                                    media.getTracks().forEach(track => track.stop());
                                    return null;
                                }
                                return media;
                            }),
                            new Promise((_, reject) => {
                                timer = setTimeout(() => {
                                    permissionExpired = true;
                                    reject(new DOMException("Permission timed out", "NotAllowedError"));
                                }, 45000);
                            }),
                        ]);
                        clearTimeout(timer);
                        const recorder = new MediaRecorder(stream);
                        const chunks = [];
                        const result = new Promise((resolve, reject) => {
                            recorder.ondataavailable = event => chunks.push(event.data);
                            recorder.onerror = event => reject(event.error);
                            recorder.onstop = () => {
                                const reader = new FileReader();
                                reader.onerror = () => reject(reader.error);
                                reader.onload = () => resolve(reader.result.split(',')[1]);
                                reader.readAsDataURL(new Blob(chunks, {type: recorder.mimeType}));
                            };
                        });
                        stop = document.createElement('button');
                        stop.textContent = 'Stop recording / നിർത്തുക';
                        stop.onclick = () => {
                            if (recorder.state === 'recording') recorder.stop();
                        };
                        recorder.start();
                        document.body.appendChild(stop);
                        timer = setTimeout(() => stop.click(), 20000);
                        return {audio: await result};
                    } catch (error) {
                        return {error: error?.name || "RecordingError"};
                    } finally {
                        clearTimeout(timer);
                        stop?.remove();
                        stream?.getTracks().forEach(track => track.stop());
                    }
                })()
            """, timeout_sec=90)
        error = result.get("error")
        if error in {"NotAllowedError", "SecurityError"}:
            voice_status.value = e(tr(
                "Microphone permission is blocked. Allow the microphone in the browser and Windows, reload Colab, or use Upload audio.",
                "മൈക്രോഫോൺ അനുമതി ബ്ലോക്ക് ചെയ്തിരിക്കുന്നു. ബ്രൗസറിലും Windows-ലും അനുമതി നൽകി Colab വീണ്ടും തുറക്കുക, അല്ലെങ്കിൽ Upload audio ഉപയോഗിക്കുക.",
            ))
        elif error == "NotFoundError":
            voice_status.value = e(tr("No microphone was detected. Select a microphone or use Upload audio.",
                                      "മൈക്രോഫോൺ കണ്ടെത്താനായില്ല. മൈക്രോഫോൺ തിരഞ്ഞെടുക്കുക, അല്ലെങ്കിൽ Upload audio ഉപയോഗിക്കുക."))
        elif error:
            voice_status.value = e(tr("Recording is unavailable. Check your microphone or use Upload audio.",
                                      "റെക്കോർഡിങ് ലഭ്യമല്ല. മൈക്രോഫോൺ പരിശോധിക്കുക അല്ലെങ്കിൽ Upload audio ഉപയോഗിക്കുക."))
        else:
            transcribe_audio(base64.b64decode(result["audio"], validate=True))
    except Exception:
        voice_status.value = e(tr(
            "Browser recording failed. Use Upload audio with a file from Windows Sound Recorder.",
            "റെക്കോർഡിങ് പൂർത്തിയാക്കാനായില്ല. ബ്രൗസറിലെ മൈക്രോഫോൺ അനുമതി പരിശോധിക്കുക അല്ലെങ്കിൽ ഓഡിയോ ചേർക്കുക.",
        ))
    finally:
        record_audio.disabled = upload_audio.disabled = False

voice_js = widgets.Output()
upload_audio.observe(transcribe_upload, names="value")
record_audio.on_click(record_question)

# Optional on-screen keyboard for the existing chat question box.
keyboard_toggle = widgets.ToggleButton(description="Keyboard", icon="keyboard",
                                      layout=widgets.Layout(width="145px"))
keyboard_language = widgets.ToggleButtons(options=[("English", "en"), ("മലയാളം", "ml")],
                                          value=language.value)
keyboard_shift = widgets.ToggleButton(description="Shift", layout=widgets.Layout(width="76px"))
keyboard_rows = widgets.VBox()
keyboard_panel = widgets.VBox([
    widgets.HBox([keyboard_language, keyboard_shift],
                 layout=widgets.Layout(flex_flow="row wrap")), keyboard_rows
], layout=widgets.Layout(display="none", width="100%"))

KEYS = {
    "en": ("q w e r t y u i o p", "a s d f g h j k l", "z x c v b n m"),
    "ml": (
        "അ ആ ഇ ഈ ഉ ഊ ഋ എ ഏ ഐ ഒ ഓ ഔ",
        "ക ഖ ഗ ഘ ങ ച ഛ ജ ഝ ഞ",
        "ട ഠ ഡ ഢ ണ ത ഥ ദ ധ ന",
        "പ ഫ ബ ഭ മ യ ര ല വ ശ ഷ സ ഹ ള ഴ റ",
        "ൺ ൻ ർ ൽ ൾ ൿ",
        "ാ ി ീ ു ൂ ൃ െ േ ൈ ൊ ോ ൌ ് ം ഃ",
    ),
}
keyboard_backspace = widgets.Button(description="Backspace", icon="arrow-left")
keyboard_space = widgets.Button(description="Space")
keyboard_clear = widgets.Button(description="Clear")
keyboard_send = widgets.Button(description="Send", icon="paper-plane", button_style="success")
keyboard_actions = widgets.HBox(
    [keyboard_backspace, keyboard_space, keyboard_clear, keyboard_send],
    layout=widgets.Layout(flex_flow="row wrap", grid_gap="4px"),
)
for control in keyboard_actions.children:
    control.layout.width = "auto"
    control.layout.min_width = "76px"

def keyboard_insert(value):
    question_input.value += value

keyboard_backspace.on_click(lambda _: setattr(question_input, "value", question_input.value[:-1]))
keyboard_space.on_click(lambda _: keyboard_insert(" "))
keyboard_clear.on_click(lambda _: setattr(question_input, "value", ""))
keyboard_send.on_click(send_message)

def refresh_keyboard(_=None):
    is_english = keyboard_language.value == "en"
    keyboard_shift.disabled = not is_english
    rows = (*KEYS[keyboard_language.value], "1 2 3 4 5 6 7 8 9 0", ". , ? - /")
    rendered = []
    for characters in rows:
        buttons = []
        for character in characters.split():
            value = character.upper() if is_english and keyboard_shift.value else character
            caption = "◌" + value if not is_english and unicodedata.category(value).startswith("M") else value
            button = widgets.Button(description=caption, tooltip=value,
                                    layout=widgets.Layout(width="35px", min_width="35px"))
            button.on_click(lambda _, key=value: keyboard_insert(key))
            buttons.append(button)
        rendered.append(widgets.HBox(buttons, layout=widgets.Layout(flex_flow="row wrap", grid_gap="3px")))
    keyboard_rows.children = (*rendered, keyboard_actions)

def toggle_keyboard(_=None):
    keyboard_panel.layout.display = None if keyboard_toggle.value else "none"
    keyboard_toggle.description = tr(
        "Hide keyboard" if keyboard_toggle.value else "Keyboard",
        "കീബോർഡ് മറയ്ക്കുക" if keyboard_toggle.value else "കീബോർഡ്",
    )

def update_keyboard_language(change):
    keyboard_language.value = change["new"]
    toggle_keyboard()
    keyboard_backspace.description = tr("Backspace", "മായ്ക്കുക")
    keyboard_space.description = tr("Space", "ഇടവിടുക")
    keyboard_clear.description = tr("Clear", "മുഴുവൻ മായ്ക്കുക")
    keyboard_send.description = tr("Send", "അയയ്ക്കുക")

keyboard_toggle.observe(toggle_keyboard, names="value")
keyboard_language.observe(refresh_keyboard, names="value")
keyboard_shift.observe(refresh_keyboard, names="value")
language.observe(update_keyboard_language, names="value")
refresh_keyboard()
chat_panel.children = (*chat_panel.children, voice_status, voice_js, keyboard_toggle, keyboard_panel)

# Society branding and optional photo
from base64 import b64encode
from io import BytesIO
from PIL import Image, ImageOps

SOCIETY_NAME = "Saigals Cooperative Society"
SOCIETY_LOCATION = "Paravur, Kollam"

hero = widgets.HTML()
def set_banner(image_bytes=None):
    photo = ""
    if image_bytes is not None:
        with Image.open(BytesIO(image_bytes)) as original:
            image = ImageOps.exif_transpose(original).convert("RGB")
            image.thumbnail((1440, 900))
            encoded = BytesIO()
            image.save(encoded, format="JPEG", quality=88, optimize=True)
        data_url = "data:image/jpeg;base64," + b64encode(encoded.getvalue()).decode("ascii")
        photo = f'<img class="saigals-photo" src="{data_url}" alt="Saigals Cooperative Society building">'
    hero.value = (
        f'<div class="saigals-hero">'
        f'<div class="saigals-hero-copy"><p class="saigals-location">{e(SOCIETY_LOCATION)}</p>'
        f'<h1>{e(SOCIETY_NAME)}</h1><p class="saigals-hero-subtitle">Member &amp; public services</p></div>'
        f'{photo}</div>'
    )

set_banner()
for name in ("aju.jpeg", "aju.jpg", "aju.png"):
    photo_path = Path("/content") / name
    if photo_path.is_file():
        try:
            set_banner(photo_path.read_bytes())
            break
        except (OSError, ValueError, Image.DecompressionBombError):
            continue

theme = widgets.HTML("""
<style>
.saigals-app {
  box-sizing: border-box; color: #183247; background: #eef5f7;
  border: 1px solid #d6e4e9; border-radius: 22px; padding: clamp(10px, 2%, 22px);
  font-family: system-ui, -apple-system, "Noto Sans Malayalam", sans-serif;
  max-width: 1440px; margin: 0 auto;
}
.saigals-app .saigals-hero {
  display: flex; flex-wrap: wrap; overflow: hidden; border-radius: 16px;
  background: linear-gradient(120deg, #10283d, #075b63); color: #fff;
}
.saigals-app .saigals-hero-copy {
  flex: 1 1 300px; min-width: 0; padding: clamp(22px, 4vw, 52px); align-self: center;
}
.saigals-app .saigals-hero h1 {
  margin: 8px 0 12px; color: #fff; font-size: clamp(27px, 4.5vw, 52px);
  line-height: 1.05; letter-spacing: -.04em;
}
.saigals-app .saigals-location {
  margin: 0; color: #ffda98; font-size: 13px; font-weight: 700; letter-spacing: .055em;
}
.saigals-app .saigals-hero-subtitle { color: #def2f1; margin: 0; font-size: 15px; }
.saigals-app .saigals-photo {
  flex: 1 1 360px; width: 45%; min-width: 0; height: clamp(170px, 25vw, 300px);
  object-fit: cover; object-position: center 53%; display: block;
}
.saigals-app .saigals-card {
  box-sizing: border-box; padding: 14px; background: #fff;
  border: 1px solid #dce7ec; border-radius: 14px; box-shadow: 0 3px 10px #1832470c;
}
.saigals-app .saigals-section-title {
  color: #102c41; margin: 0 0 8px; font-size: 17px; font-weight: 750;
}
.saigals-app.saigals-app, .saigals-app .saigals-chat-panel,
.saigals-app .saigals-transcript, .saigals-app .saigals-message-row,
.saigals-app .saigals-message-card, .saigals-app .saigals-pdf-row {
  height: auto; max-height: none; min-height: min-content;
  flex-shrink: 0; overflow: visible;
}
.saigals-app .saigals-chat-panel > *, .saigals-app .saigals-transcript > *,
.saigals-app .saigals-message-card > * { flex-shrink: 0; }
.saigals-app .saigals-composer {
  min-width: 0; background: white; padding: 8px 0; border-top: 1px solid #dce7ec;
}
.saigals-app .saigals-composer .widget-text { min-width: min(100%, 220px); }
.saigals-app .saigals-pdf-row { gap: 12px; }
.saigals-app .saigals-pdf-row .society-pdf-link { min-width: 0; }
.saigals-app .saigals-pdf-open .society-pdf-link {
  flex: 1 1 220px; width: auto;
}
.saigals-app .saigals-pdf-row .saigals-pdf-panel {
  flex: 2 1 350px; width: auto; min-width: 0; max-width: 100%;
}
.saigals-app .saigals-message {
  color: #183247; padding: 11px 15px; border-radius: 13px; overflow-wrap: anywhere;
  line-height: 1.55;
}
.saigals-app .saigals-incoming { background: #edf3f8; border: 1px solid #e1eaf0; }
.saigals-app .saigals-outgoing { background: #dbf3ee; border: 1px solid #c4ebe3; }
.saigals-app .saigals-message-label { color: #08625b; font-size: 12px; font-weight: 750; }
.saigals-app button.jupyter-button { border-radius: 8px; }
.saigals-app .saigals-primary button, .saigals-app button.saigals-primary {
  background: #08645e; color: #fff; font-weight: 700;
}
.saigals-app .saigals-primary button:hover, .saigals-app button.saigals-primary:hover {
  background: #084b47; color: #fff;
}
.saigals-app .society-pdf-link button, .saigals-app button.society-pdf-link {
  color: #075b63; background: #e9f5f5; white-space: normal; height: auto;
  text-align: left; overflow-wrap: anywhere; text-decoration: underline;
}
.saigals-app table { width: 100%; border-collapse: collapse; margin-top: 8px; }
.saigals-app th, .saigals-app td {
  text-align: left; padding: 6px; border-bottom: 1px solid #dce7ec; overflow-wrap: anywhere;
}
.saigals-app button:focus-visible, .saigals-app input:focus-visible,
.saigals-app select:focus-visible { outline: 2px solid #08716e; outline-offset: 2px; }
</style>
""")
for panel in (chat_panel, view_panel):
    panel.add_class("saigals-card")
for button in (send, login):
    button.add_class("saigals-primary")

member_panel = widgets.VBox([
    heading("Member sign-in"),
    widgets.HBox([username, password, login, logout],
                 layout=widgets.Layout(flex_flow="row wrap", grid_gap="6px")),
    login_note, account_actions, deposit_toggle, deposit_panel,
], layout=widgets.Layout(grid_gap="6px"))
member_panel.add_class("saigals-card")
toolbar = widgets.HBox([language],
                       layout=widgets.Layout(flex_flow="row wrap", grid_gap="8px"))
portal = widgets.VBox([
    theme, hero, toolbar,
    widgets.HTML("<strong>Demo data</strong> · Member sign-in uses sample accounts."),
    member_panel, chat_panel,
], layout=widgets.Layout(width="100%", grid_gap="12px"))
portal.add_class("saigals-app")

clear_session()
display(portal)
