#!/usr/bin/env python3
"""Greek B2G e-Invoice HTML Parser & DOCX Acceptance Certificate Generator.

Parses a Greek PEPPOL/SFTI B2G e-invoice HTML visualization file, optionally
enriches contract metadata (title, protocol number, contract type) from the
public KIMDIS Open Data API using the extracted ADAM code,
and generates a populated Word (.docx) certificate from the single 2-page
template `paralavi.docx` using run-safe `{{...}}` placeholders while strictly
preserving original formatting:
  - `ypiresia` (`y`): outputs the full populated 2-page document.
  - `promitheia` (`p`): outputs Page 1 only (strips the supervisor clause and
    removes the page break and Page 2 at the XML body level while preserving
    `<w:sectPr>`).

Output file:
  <invoice_number>_βεβαίωση_παραλαβής.docx
"""

from __future__ import annotations

import argparse
import json
import re
import ssl
import sys
import unicodedata
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterable, Optional

from bs4 import BeautifulSoup, Tag
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
TEMPLATE_NAME = "paralavi.docx"
TYPE_CHOICES = ("promitheia", "ypiresia", "p", "y")

KIMDIS_CONTRACT_API_URL = "https://cerpp.eprocurement.gov.gr/khmdhs-opendata/contract"
BLANK_FILL_LINE = "____________________"

ADAM_REGEX = re.compile(r"\b\d{2}[A-Z]{4}\d{9}\b")
ADA_REGEX = re.compile(r"ΑΔΑ\s*[:：]\s*([Α-ΩA-Z0-9]{4,}-[Α-ΩA-Z0-9]{2,})", re.IGNORECASE)


# ---------------------------------------------------------------------------
# Data Models
# ---------------------------------------------------------------------------
@dataclass
class InvoiceLineItem:
    aa: str
    seller_code: str
    name: str
    quantity: str = ""
    unit: str = ""
    unit_price_raw: str = ""
    unit_price: Optional[Decimal] = None
    vat_category: str = ""
    vat_rate: str = ""
    charges_discounts: str = ""
    net_amount_raw: str = ""
    net_amount: Optional[Decimal] = None


@dataclass
class InvoiceData:
    invoice_number: str = ""
    issue_date_raw: str = ""
    issue_date: str = ""
    due_date: str = ""
    supplier_name: str = ""
    supplier_afm: str = ""
    buyer_name: str = ""
    buyer_afm: str = ""
    buyer_ht_code: str = ""
    adam: str = ""
    ada: str = ""
    mark: str = ""
    notes: str = ""
    currency: str = "EUR"
    net_amount: Optional[Decimal] = None
    vat_amount: Optional[Decimal] = None
    total_amount: Optional[Decimal] = None
    payable_amount: Optional[Decimal] = None
    items: list[InvoiceLineItem] = field(default_factory=list)
    cpv_codes: list[str] = field(default_factory=list)  # internal only (type detection)
    warnings: list[str] = field(default_factory=list)


@dataclass
class ContractData:
    adam: str = ""
    title: str = ""
    contract_number: str = ""
    signed_date: str = ""
    contract_type: str = ""
    total_cost_without_vat: Optional[Decimal] = None
    total_cost_with_vat: Optional[Decimal] = None
    procedure_type: str = ""


@dataclass
class DirectorateProfile:
    """Directorate, director, and supervisor details supplied by the GUI / config.json.

    When `None` (default in CLI mode), the template's directorate header,
    director signature block, and supervisor block remain untouched/blank.
    """

    directorate_name: str = ""
    director_title: str = ""
    director_name: str = ""
    director_email: str = ""
    director_phone: str = ""
    supervisor_name: str = ""
    supervisor_email: str = ""
    supervisor_phone: str = ""

    def has_any_value(self) -> bool:
        return any(
            getattr(self, f).strip()
            for f in (
                "directorate_name",
                "director_title",
                "director_name",
                "director_email",
                "director_phone",
                "supervisor_name",
                "supervisor_email",
                "supervisor_phone",
            )
        )


@dataclass
class CertificateContext:
    invoice_type: str             # "promitheia" or "ypiresia"
    type_detection_source: str    # e.g. "από ΚΗΜΔΗΣ (Υπηρεσίες)"
    issue_date: str
    adam: str
    supplier_name: str
    title: str
    kind_acc: str          # "υπηρεσία" or "προμήθεια"
    items_gen: str         # "εργασιών" or "προϊόντων"
    act_gen: str           # "σύμβασης" or "ανάθεσης"
    act_acc: str           # "σύμβαση" or "ανάθεση"
    contract_number: str   # fills "{{TENDER_NUM}}"
    supervisor_cert: str   # optional supervisor ref
    invoice: InvoiceData
    directorate: Optional[DirectorateProfile] = None


# ---------------------------------------------------------------------------
# Formatting & Normalization Helpers
# ---------------------------------------------------------------------------
def clean_whitespace(text: str) -> str:
    """Collapse internal whitespace (including NBSP) and strip ends."""
    return re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip()


def strip_accents(text: str) -> str:
    """Lowercase and remove diacritics for accent-insensitive Greek matching."""
    nfd = unicodedata.normalize("NFD", text.lower())
    return "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")


def parse_greek_decimal(raw: str) -> Optional[Decimal]:
    """Parse Greek/PEPPOL numeric strings like '7 500 EUR', '9 300', '599,4', '1.234,56'."""
    if not raw:
        return None
    cleaned = clean_whitespace(raw)
    # Remove currency symbols / codes
    cleaned = re.sub(r"\b(EUR|USD|GBP)\b|€", "", cleaned, flags=re.IGNORECASE).strip()
    if not cleaned:
        return None
    # Remove space thousand separators
    cleaned = cleaned.replace(" ", "")
    # Handle mixed '.' and ',' separators
    if "." in cleaned and "," in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            # 1.234,56 -> 1234.56
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            # 1,234.56 -> 1234.56
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")

    match = re.search(r"-?\d+(?:\.\d+)?", cleaned)
    if not match:
        return None
    try:
        return Decimal(match.group(0))
    except InvalidOperation:
        return None


def format_greek_currency(amount: Optional[Decimal], currency: str = "EUR") -> str:
    """Format Decimal as Greek currency string, e.g. '7.500,00 €'."""
    if amount is None:
        return "-"
    formatted = f"{amount:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    symbol = "€" if currency.upper() == "EUR" else currency
    return f"{formatted} {symbol}"


def format_date_greek(raw_date: str) -> str:
    """Convert YYYY-MM-DD (or DD/MM/YYYY / DD-MM-YYYY) to DD/MM/YYYY."""
    text = clean_whitespace(raw_date)
    if not text:
        return ""
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text[:10], fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return text


def format_display_invoice_number(raw: str) -> str:
    """Convert 6-part B2G e-invoice ID ('AFM|date|0|2.1|ΤΠΥ|165') to clean 'ΤΠΥ 165'."""
    cleaned = clean_whitespace(raw)
    if not cleaned:
        return ""
    parts = [p.strip() for p in cleaned.split("|")]
    if len(parts) >= 6:
        series, number = parts[4], parts[5]
        if series and series != "0":
            return f"{series} {number}".strip()
        return number or cleaned
    return cleaned


def clean_directorate_for_prefix(name: str) -> str:
    """Strip redundant leading 'ΔΙΕΥΘΥΝΣΗ'/'ΔΙΕΥΘΥΝΣΗΣ' when template already has it."""
    cleaned = clean_whitespace(name)
    if not cleaned:
        return ""
    tokens = cleaned.split(" ", 1)
    if len(tokens) == 2 and strip_accents(tokens[0]) in ("διευθυνση", "διευθυνσης"):
        return tokens[1].strip()
    return cleaned


def sanitize_filename(name: str, fallback: str = "invoice") -> str:
    """Sanitize invoice number into a valid Windows filename component."""
    cleaned = clean_whitespace(name)
    if not cleaned:
        return fallback
    # Replace '/' with '-' (keeps dates readable) and other invalid chars with '_'
    cleaned = cleaned.replace("/", "-")
    cleaned = re.sub(r'[\\:*?"<>|]+', "_", cleaned)
    cleaned = re.sub(r"\s+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip(" ._")
    return cleaned or fallback


def normalize_invoice_type(raw_type: str) -> str:
    """Normalize CLI type shorthand ('p'/'y') into 'promitheia' or 'ypiresia'."""
    val = raw_type.strip().lower()
    if val in ("p", "promitheia"):
        return "promitheia"
    if val in ("y", "ypiresia"):
        return "ypiresia"
    raise ValueError(f"Μη έγκυρος τύπος: {raw_type!r}. Επιτρεπτές τιμές: {TYPE_CHOICES}")


def resolve_templates_dir(explicit_dir: Optional[Path] = None) -> Path:
    """Hybrid template resolution for normal execution and PyInstaller `.exe`.

    Checks for an external `paralavi.docx` next to the executable/script first;
    if not found there, falls back to the bundled template inside `sys._MEIPASS`.
    """
    if explicit_dir is not None:
        return explicit_dir.resolve()
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        if (exe_dir / TEMPLATE_NAME).exists():
            return exe_dir
        if hasattr(sys, "_MEIPASS"):
            meipass_dir = Path(getattr(sys, "_MEIPASS"))
            if (meipass_dir / TEMPLATE_NAME).exists():
                return meipass_dir
        return exe_dir
    return Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# HTML E-Invoice Parser
# ---------------------------------------------------------------------------
def read_html_text(html_path: Path) -> str:
    """Read HTML file strictly as UTF-8, with graceful encoding fallback."""
    raw_bytes = html_path.read_bytes()
    try:
        return raw_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        pass

    # Fallback: charset_normalizer / chardet / common Greek encodings
    try:
        from charset_normalizer import from_bytes

        best = from_bytes(raw_bytes).best()
        if best is not None:
            return str(best)
    except ImportError:
        pass

    for enc in ("cp1253", "iso-8859-7", "latin-1"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def _extract_value_after_bold_label(soup: BeautifulSoup, label_prefix: str) -> str:
    """Find a <p><b>Label</b><br>Value</p> or <p><b>Label: </b>Value</p> block."""
    target = clean_whitespace(label_prefix).rstrip(":").lower()
    for b_tag in soup.find_all("b"):
        b_text = clean_whitespace(b_tag.get_text(" ", strip=True)).rstrip(":").lower()
        if b_text == target or b_text.startswith(target):
            parent = b_tag.parent
            if not isinstance(parent, Tag):
                continue
            # Collect sibling text after this <b> up to the next <b> tag
            parts: list[str] = []
            for sib in b_tag.next_siblings:
                if isinstance(sib, Tag):
                    if sib.name == "b":
                        break
                    if sib.name == "br":
                        continue
                    parts.append(sib.get_text(" ", strip=True))
                else:
                    text = clean_whitespace(str(sib))
                    if text:
                        parts.append(text)
            value = clean_whitespace(" ".join(parts))
            if value:
                return value
    return ""


def _extract_row_summary_value(soup: BeautifulSoup, label_substring: str) -> str:
    """Extract right-hand value from a <div class='row'> pair matching label."""
    target = clean_whitespace(label_substring).rstrip(":").lower()
    for row in soup.find_all("div", class_="row"):
        cols = row.find_all("div", recursive=False)
        if len(cols) < 2:
            continue
        left_text = clean_whitespace(cols[0].get_text(" ", strip=True)).rstrip(":").lower()
        if target in left_text:
            # Take the last non-empty column in the row
            for col in reversed(cols[1:]):
                val = clean_whitespace(col.get_text(" ", strip=True))
                if val:
                    return val
    return ""


def _extract_party_block(soup: BeautifulSoup, heading: str) -> tuple[str, str, str]:
    """Extract (name, afm, ht_code) from ΑΓΟΡΑΣΤΗΣ or ΠΩΛΗΤΗΣ block."""
    target = heading.strip().upper()
    for b_tag in soup.find_all("b"):
        if clean_whitespace(b_tag.get_text()).upper() != target:
            continue
        p_tag = b_tag.find_parent("p")
        if not isinstance(p_tag, Tag):
            continue
        full_text = p_tag.get_text("\n")
        lines = [clean_whitespace(line) for line in full_text.splitlines() if clean_whitespace(line)]

        name = ""
        afm = ""
        ht_code = ""

        for idx, line in enumerate(lines):
            if line.startswith("Επωνυμία:"):
                candidate = clean_whitespace(line.split(":", 1)[1])
                if candidate:
                    name = candidate
            elif "Αναγνωριστικό ΦΠΑ" in line or line.startswith("ΑΦΜ:"):
                afm = clean_whitespace(line.split(":", 1)[1])
            elif "Κωδικός Αναθέτουσας Αρχής" in line:
                ht_code = clean_whitespace(line.split(":", 1)[1])
            elif idx == 1 and not name and ":" not in line:
                name = line

        if not afm:
            for line in lines:
                if line.startswith("Αναγνωριστικό:"):
                    afm = clean_whitespace(line.split(":", 1)[1])
                    break
        return name, afm, ht_code
    return "", "", ""


def _parse_invoice_items(soup: BeautifulSoup) -> list[InvoiceLineItem]:
    """Parse line items from the PEPPOL UBLInvoiceLineHeader table."""
    items: list[InvoiceLineItem] = []
    header_tr = soup.find("tr", class_="UBLInvoiceLineHeader")
    if not isinstance(header_tr, Tag):
        return items

    table = header_tr.find_parent("table")
    if not isinstance(table, Tag):
        return items

    for tr in table.find_all("tr"):
        if tr is header_tr or "UBLInvoiceLineHeader" in (tr.get("class") or []):
            continue
        tds = tr.find_all("td")
        if len(tds) < 8:
            continue

        aa = clean_whitespace(tds[0].get_text(" ", strip=True))
        seller_code = clean_whitespace(tds[1].get_text(" ", strip=True))

        # Column 2: Item name (strip <small> metadata such as CPV)
        name_td = BeautifulSoup(str(tds[2]), "html.parser")
        for small in name_td.find_all("small"):
            small.decompose()
        item_name = clean_whitespace(name_td.get_text(" ", strip=True))
        

        # Column 3: Quantity + unit
        qty_td = BeautifulSoup(str(tds[3]), "html.parser")
        unit_desc = ""
        for small in qty_td.find_all("small"):
            stext = clean_whitespace(small.get_text(" ", strip=True))
            m_unit = re.search(r"Μονάδα μέτρησης\s*:\s*([^)]+)", stext)
            if m_unit:
                unit_desc = clean_whitespace(m_unit.group(1))
            small.decompose()
        qty_tokens = clean_whitespace(qty_td.get_text(" ", strip=True)).split()
        quantity = qty_tokens[0] if qty_tokens else ""
        unit_code = qty_tokens[1] if len(qty_tokens) > 1 else ""
        unit = unit_desc or unit_code

        unit_price_raw = clean_whitespace(tds[4].get_text(" ", strip=True))
        unit_price = parse_greek_decimal(unit_price_raw)

        vat_category = clean_whitespace(tds[5].get_text(" ", strip=True))
        vat_match = re.search(r"\d+(?:[.,]\d+)?\s*%", vat_category)
        vat_rate = clean_whitespace(vat_match.group(0)).replace(" ", "") if vat_match else vat_category

        charges_discounts = clean_whitespace(tds[6].get_text(" ", strip=True))
        net_amount_raw = clean_whitespace(tds[7].get_text(" ", strip=True))
        net_amount = parse_greek_decimal(net_amount_raw)

        items.append(
            InvoiceLineItem(
                aa=aa,
                seller_code=seller_code,
                name=item_name,
                quantity=quantity,
                unit=unit,
                unit_price_raw=unit_price_raw,
                unit_price=unit_price,
                vat_category=vat_category,
                vat_rate=vat_rate,
                charges_discounts=charges_discounts,
                net_amount_raw=net_amount_raw,
                net_amount=net_amount,
            )
        )
    return items


def _extract_cpv_codes(soup: BeautifulSoup) -> list[str]:
    """Extract unique CPV codes from the HTML strictly for internal type detection."""
    codes: list[str] = []
    seen: set[str] = set()
    for small in soup.find_all("small"):
        stext = clean_whitespace(small.get_text(" ", strip=True))
        if "cpv" not in stext.lower():
            continue
        for match in re.findall(r"\b(\d{8}-\d)\b", stext):
            if match not in seen:
                seen.add(match)
                codes.append(match)
    return codes


def parse_invoice_html(html_path: Path) -> InvoiceData:
    """Parse a Greek B2G e-invoice HTML visualization file into InvoiceData."""
    html_text = read_html_text(html_path)
    soup = BeautifulSoup(html_text, "html.parser")
    data = InvoiceData()

    # Header metadata
    data.invoice_number = _extract_value_after_bold_label(soup, "Αριθμός τιμολογίου")
    data.issue_date_raw = _extract_value_after_bold_label(soup, "Ημερομηνία έκδοσης τιμολογίου")
    data.issue_date = format_date_greek(data.issue_date_raw)
    data.due_date = format_date_greek(
        _extract_value_after_bold_label(soup, "Καταληκτική ημερομηνία πληρωμής")
    )

    # Buyer & Supplier
    buyer_name, buyer_afm, buyer_ht = _extract_party_block(soup, "ΑΓΟΡΑΣΤΗΣ")
    data.buyer_name = buyer_name or _extract_value_after_bold_label(
        soup, "Στοιχείο αναφοράς Αγοραστή"
    )
    data.buyer_afm = buyer_afm
    data.buyer_ht_code = buyer_ht

    supplier_name, supplier_afm, _ = _extract_party_block(soup, "ΠΩΛΗΤΗΣ")
    if not supplier_name:
        h1 = soup.find("h1")
        if isinstance(h1, Tag):
            supplier_name = clean_whitespace(h1.get_text(" ", strip=True))
    data.supplier_name = supplier_name
    data.supplier_afm = supplier_afm

    # ADAM, Notes, ADA, MARK
    data.adam = _extract_value_after_bold_label(soup, "ΑΔΑΜ σύμβασης")
    data.notes = _extract_value_after_bold_label(soup, "Σημειώσεις")
    if not data.adam and data.notes:
        adam_match = ADAM_REGEX.search(data.notes)
        if adam_match:
            data.adam = adam_match.group(0)

    budget_ref = _extract_value_after_bold_label(
        soup, "Τύπος|Στοιχείο αναφοράς προϋπολογισμου"
    )
    if budget_ref and "|" in budget_ref:
        data.ada = clean_whitespace(budget_ref.split("|", 1)[1])
    elif data.notes:
        ada_match = ADA_REGEX.search(data.notes)
        if ada_match:
            data.ada = ada_match.group(1)

    full_plain = clean_whitespace(soup.get_text(" ", strip=True))
    mark_match = re.search(
        r"Στοιχείο αναφοράς:\s*(\d+)\s*-\s*##M\.AR\.K##", full_plain
    )
    if mark_match:
        data.mark = mark_match.group(1)

    # Amounts
    net_raw = (
        _extract_row_summary_value(soup, "Συνολικό ποσό τιμολογίου χωρίς ΦΠΑ")
        or _extract_row_summary_value(soup, "Συνολικό καθαρό ποσό")
    )
    vat_raw = _extract_row_summary_value(soup, "Συνολικό ποσό ΦΠΑ τιμολογίου")
    total_raw = _extract_row_summary_value(soup, "Συνολικό ποσό τιμολογίου με ΦΠΑ")
    payable_raw = (
        _extract_row_summary_value(soup, "Πληρωτέο ποσό")
        or _extract_value_after_bold_label(soup, "Πληρωτέο ποσό")
    )

    for candidate in (payable_raw, net_raw, vat_raw):
        curr_match = re.search(r"\b(EUR|USD|GBP)\b", candidate)
        if curr_match:
            data.currency = curr_match.group(1)
            break

    data.net_amount = parse_greek_decimal(net_raw)
    data.vat_amount = parse_greek_decimal(vat_raw)
    data.total_amount = parse_greek_decimal(total_raw) or parse_greek_decimal(payable_raw)
    data.payable_amount = parse_greek_decimal(payable_raw) or data.total_amount

    # Line items & internal CPV codes (CPV is never written into the DOCX table)
    data.items = _parse_invoice_items(soup)
    data.cpv_codes = _extract_cpv_codes(soup)

    # Validate expected fields and collect clear warnings
    required_checks = [
        ("Αριθμός τιμολογίου", data.invoice_number),
        ("Ημερομηνία έκδοσης τιμολογίου", data.issue_date),
        ("Επωνυμία πωλητή/αναδόχου", data.supplier_name),
        ("ΑΔΑΜ σύμβασης", data.adam),
        ("Καθαρό ποσό", data.net_amount),
        ("Συνολικό ποσό με ΦΠΑ", data.total_amount),
        ("Γραμμές πίνακα τιμολογίου", data.items),
    ]
    for label, val in required_checks:
        if val is None or val == "" or val == []:
            data.warnings.append(
                f"Δεν βρέθηκε ή δεν μπόρεσε να διαβαστεί το πεδίο από το HTML: «{label}»."
            )

    return data


# ---------------------------------------------------------------------------
# Optional KIMDIS Open Data API Enrichment
# ---------------------------------------------------------------------------
def fetch_kimdis_contract(adam: str, timeout: int = 12) -> Optional[ContractData]:
    """Fetch contract details (title, protocol number, type, budget) from KIMDIS API."""
    if not adam:
        return None
    payload = json.dumps({"referenceNumber": adam.strip()}).encode("utf-8")
    req = urllib.request.Request(
        KIMDIS_CONTRACT_API_URL,
        data=payload,
        headers={
            "Content-Type": "application/json",
            "Accept": "application/json",
            "User-Agent": "generate-certificates/1.0",
        },
        method="POST",
    )
    ctx = ssl.create_default_context()
    with urllib.request.urlopen(req, context=ctx, timeout=timeout) as resp:
        body = json.loads(resp.read().decode("utf-8"))

    content = body.get("content") or []
    if not content:
        return None

    item = content[0]
    signed_date = format_date_greek(item.get("contractSignedDate") or "")
    contract_num = clean_whitespace(str(item.get("contractNumber") or ""))
    if contract_num and "/" not in contract_num and signed_date:
        contract_num = f"{contract_num}/{signed_date}"

    contract_type = ""
    if isinstance(item.get("contractType"), dict):
        contract_type = clean_whitespace(str(item["contractType"].get("value") or ""))

    procedure_type = ""
    if isinstance(item.get("procedureType"), dict):
        procedure_type = clean_whitespace(str(item["procedureType"].get("value") or ""))

    cost_wo = (
        Decimal(str(item["totalCostWithoutVAT"]))
        if item.get("totalCostWithoutVAT") is not None
        else None
    )
    cost_w = (
        Decimal(str(item["totalCostWithVAT"]))
        if item.get("totalCostWithVAT") is not None
        else None
    )

    return ContractData(
        adam=clean_whitespace(str(item.get("referenceNumber") or adam)),
        title=clean_whitespace(str(item.get("title") or "")),
        contract_number=contract_num,
        signed_date=signed_date,
        contract_type=contract_type,
        total_cost_without_vat=cost_wo,
        total_cost_with_vat=cost_w,
        procedure_type=procedure_type,
    )


# ---------------------------------------------------------------------------
# Context Builder (Maps Invoice + Optional KIMDIS + CLI Overrides to Templates)
# ---------------------------------------------------------------------------
def infer_act_type(
    invoice: InvoiceData, contract: Optional[ContractData]
) -> tuple[str, str, Optional[str]]:
    """Determine ('σύμβασης', 'σύμβαση') or ('ανάθεσης', 'ανάθεση') from ADAM code.

    Checks KIMDIS `contract.adam` first, falling back to HTML `invoice.adam`:
      - Contains 'SYMV' -> ('σύμβασης', 'σύμβαση', None)
      - Contains 'AWRD' -> ('ανάθεσης', 'ανάθεση', None)
      - Otherwise       -> ('σύμβασης', 'σύμβαση', warning)
    """
    adam_code = (
        (contract.adam if contract and contract.adam else "") or invoice.adam or ""
    ).upper()
    if "SYMV" in adam_code:
        return "σύμβασης", "σύμβαση", None
    if "AWRD" in adam_code:
        return "ανάθεσης", "ανάθεση", None
    warn = (
        "Ο κωδικός ΑΔΑΜ δεν περιέχει SYMV ή AWRD· χρησιμοποιήθηκε προεπιλογή «σύμβαση» "
        "(μπορείτε να τον ορίσετε χειροκίνητα με --act-type)."
    )
    return "σύμβασης", "σύμβαση", warn


def detect_invoice_type(
    invoice: InvoiceData,
    contract: Optional[ContractData],
    explicit_type: Optional[str] = None,
) -> tuple[str, str, Optional[str]]:
    """Determine ('promitheia' | 'ypiresia', source_label, optional_warning).

    Priority:
      1. Explicit CLI flag `-t/--type`
      2. KIMDIS `contractType` (`Υπηρεσίες` / `Προμήθειες`)
      3. CPV division codes in HTML (03-44, 48 -> promitheia; 50-98 -> ypiresia)
      4. Invoice series / myDATA code (`ΤΠΥ` / `2.x` vs `ΤΔΑ` / `1.x`) & item code
      5. Default fallback (`ypiresia`) with warning
    """
    if explicit_type:
        return normalize_invoice_type(explicit_type), "από παράμετρο --type", None

    # 2. KIMDIS contractType (most authoritative)
    if contract and contract.contract_type:
        ct = strip_accents(contract.contract_type)
        if "προμηθ" in ct:
            return "promitheia", f"από ΚΗΜΔΗΣ ({contract.contract_type})", None
        if "υπηρεσ" in ct:
            return "ypiresia", f"από ΚΗΜΔΗΣ ({contract.contract_type})", None

    # 3. CPV division codes from HTML
    if invoice.cpv_codes:
        service_cpvs: list[str] = []
        supply_cpvs: list[str] = []
        for code in invoice.cpv_codes:
            div = int(code[:2])
            if 50 <= div <= 98:
                service_cpvs.append(code)
            elif (3 <= div <= 44) or div == 48:
                supply_cpvs.append(code)
        if service_cpvs and len(service_cpvs) >= len(supply_cpvs):
            return "ypiresia", f"από CPV ({service_cpvs[0]})", None
        if supply_cpvs:
            return "promitheia", f"από CPV ({supply_cpvs[0]})", None

    # 4. Invoice series & myDATA code (series checked before 1.x because ERP may emit 1.1|ΤΠΥ)
    inv_upper = invoice.invoice_number.upper()
    parts = [p.strip() for p in inv_upper.split("|")]
    series = parts[4] if len(parts) >= 5 else inv_upper
    mydata_code = parts[3] if len(parts) >= 4 else ""

    if "ΤΠΥ" in series or "ΤΠΥ" in inv_upper:
        return "ypiresia", f"από σειρά παραστατικού ({series})", None
    if any(tok in series for tok in ("ΤΔΑ", "ΤΠ-ΔΑ", "ΔΑ-ΤΠ")):
        return "promitheia", f"από σειρά παραστατικού ({series})", None
    if mydata_code.startswith("2."):
        return "ypiresia", f"από κωδικό myDATA ({mydata_code})", None
    if mydata_code.startswith("1."):
        return "promitheia", f"από κωδικό myDATA ({mydata_code})", None
    if any(item.seller_code.upper().startswith("ΥΠΡ") for item in invoice.items):
        return "ypiresia", "από κωδικό είδους (ΥΠΡ)", None

    # 5. Fallback
    warn = (
        "Δεν κατέστη δυνατός ο αυτόματος εντοπισμός είδους (προμήθεια/υπηρεσία)· "
        "χρησιμοποιήθηκε «υπηρεσία» (2 σελίδες). Χρησιμοποιήστε -t p ή -t y αν απαιτείται."
    )
    return "ypiresia", "προεπιλογή (μη ανιχνευμένο)", warn


def build_certificate_context(
    invoice: InvoiceData,
    invoice_type: Optional[str] = None,
    contract: Optional[ContractData] = None,
    *,
    title_override: Optional[str] = None,
    contract_number_override: Optional[str] = None,
    supervisor_cert_override: Optional[str] = None,
    act_type_override: Optional[str] = None,
    directorate: Optional[DirectorateProfile] = None,
) -> tuple[CertificateContext, list[str]]:
    """Build normalized placeholder values and collect warnings for missing fields."""
    warnings: list[str] = []
    norm_type, type_source, type_warn = detect_invoice_type(
        invoice, contract, explicit_type=invoice_type
    )
    if type_warn:
        warnings.append(type_warn)

    # Kind & genitive item term driven by resolved type
    if norm_type == "promitheia":
        kind_acc = "προμήθεια"
        items_gen = "προϊόντων"
    else:
        kind_acc = "υπηρεσία"
        items_gen = "εργασιών"

    # Act type: σύμβαση(ς) / ανάθεση(ς) from SYMV/AWRD in ADAM
    if act_type_override:
        if "αναθ" in strip_accents(act_type_override):
            act_gen, act_acc = "ανάθεσης", "ανάθεση"
        else:
            act_gen, act_acc = "σύμβασης", "σύμβαση"
    else:
        act_gen, act_acc, act_warn = infer_act_type(invoice, contract)
        if act_warn:
            warnings.append(act_warn)

    # Contract title
    if title_override:
        title = title_override.strip()
    elif contract and contract.title:
        title = f"«{contract.title}»"
    else:
        title = BLANK_FILL_LINE
        warnings.append(
            "Δεν βρέθηκε τίτλος σύμβασης ({{TENDER_TITLE}}) "
            "(αφέθηκε κενή γραμμή για χειροκίνητη συμπλήρωση)."
        )

    # Contract protocol number
    if contract_number_override:
        contract_number = contract_number_override.strip()
    elif contract and contract.contract_number:
        contract_number = contract.contract_number
    else:
        contract_number = BLANK_FILL_LINE
        warnings.append(
            "Ο αριθμός πρωτοκόλλου σύμβασης δεν περιέχεται στο HTML "
            "(αφέθηκε κενή γραμμή για χειροκίνητη συμπλήρωση)."
        )

    supervisor_cert = (
        supervisor_cert_override.strip() if supervisor_cert_override else BLANK_FILL_LINE
    )

    ctx = CertificateContext(
        invoice_type=norm_type,
        type_detection_source=type_source,
        issue_date=invoice.issue_date or BLANK_FILL_LINE,
        adam=invoice.adam or BLANK_FILL_LINE,
        supplier_name=invoice.supplier_name or BLANK_FILL_LINE,
        title=title,
        kind_acc=kind_acc,
        items_gen=items_gen,
        act_gen=act_gen,
        act_acc=act_acc,
        contract_number=contract_number,
        supervisor_cert=supervisor_cert,
        invoice=invoice,
        directorate=directorate,
    )
    return ctx, warnings


# ---------------------------------------------------------------------------
# DOCX Template Population (Run-Safe Replacement & Styled Invoice Table)
# ---------------------------------------------------------------------------
def _iter_all_paragraphs(doc: Document) -> Iterable:
    """Yield every paragraph in body, tables, headers, and footers."""
    yield from doc.paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs
    for section in doc.sections:
        for hf in (section.header, section.footer):
            if hf is not None:
                yield from hf.paragraphs
                for table in hf.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            yield from cell.paragraphs


def replace_in_paragraph_preserving_runs(
    paragraph,
    pattern: str,
    replacement: str,
    *,
    is_regex: bool = False,
) -> int:
    """Replace matches across split Word runs without losing run formatting.

    Each match is inserted into the first run where the match begins (preserving
    that run's exact font, size, bold, italic, and color), while trimming/clearing
    the remaining characters across subsequent runs.
    """
    runs = paragraph.runs
    if not runs:
        return 0

    full_text = "".join(r.text for r in runs)
    if not full_text:
        return 0

    regex = re.compile(pattern) if is_regex else re.compile(re.escape(pattern))
    matches = list(regex.finditer(full_text))
    if not matches:
        return 0

    # Process from right to left so earlier character indices remain valid
    for match in reversed(matches):
        start, end = match.span()
        rep_text = match.expand(replacement) if is_regex else replacement

        # Build run boundary index map on current run texts
        boundaries: list[tuple[int, int, int]] = []
        pos = 0
        for idx, run in enumerate(runs):
            length = len(run.text)
            boundaries.append((idx, pos, pos + length))
            pos += length

        start_run_idx = -1
        start_offset = 0
        end_run_idx = -1
        end_offset = 0

        for idx, r_start, r_end in boundaries:
            if start_run_idx == -1 and r_start <= start < r_end:
                start_run_idx = idx
                start_offset = start - r_start
            if r_start < end <= r_end:
                end_run_idx = idx
                end_offset = end - r_start
                break

        if start_run_idx == -1 or end_run_idx == -1:
            continue

        if start_run_idx == end_run_idx:
            txt = runs[start_run_idx].text
            runs[start_run_idx].text = txt[:start_offset] + rep_text + txt[end_offset:]
        else:
            start_txt = runs[start_run_idx].text
            end_txt = runs[end_run_idx].text
            runs[start_run_idx].text = start_txt[:start_offset] + rep_text
            for mid_idx in range(start_run_idx + 1, end_run_idx):
                runs[mid_idx].text = ""
            runs[end_run_idx].text = end_txt[end_offset:]

    return len(matches)


def _set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def _set_cell_margins(cell, top: int = 60, bottom: int = 60, left: int = 90, right: int = 90) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _set_table_borders(table, color: str = "8C8C8C", size: str = "4") -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{size}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="{size}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="{size}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="{size}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="{size}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="single" w:sz="{size}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _set_row_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))
    tr_pr.append(OxmlElement("w:cantSplit"))


def _set_row_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def _populate_cell(
    cell,
    text: str,
    *,
    bold: bool = False,
    font_size_pt: float = 9.0,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    color_rgb: Optional[tuple[int, int, int]] = None,
) -> None:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(cell)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.05

    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(font_size_pt)
    run.bold = bold
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)


def insert_invoice_table_at_paragraph(doc: Document, placeholder_paragraph, invoice: InvoiceData) -> None:
    """Replace the [πίνακας από τιμολόγιο] paragraph with a formatted Word table."""
    # Usable A4 width in both templates is 14.33 cm
    col_widths_cm = [1.0, 6.4, 1.5, 1.9, 1.4, 2.1]  # Total: 14.30 cm
    headers = ["Α/Α", "Περιγραφή Είδους", "Ποσότητα", "Καθαρή Τιμή", "ΦΠΑ", "Καθαρό Ποσό"]
    alignments = [
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.LEFT,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.RIGHT,
        WD_ALIGN_PARAGRAPH.CENTER,
        WD_ALIGN_PARAGRAPH.RIGHT,
    ]

    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_borders(table)

    # Header row
    hdr_row = table.rows[0]
    _set_row_header(hdr_row)
    for idx, (label, width_cm, align) in enumerate(zip(headers, col_widths_cm, alignments)):
        cell = hdr_row.cells[idx]
        cell.width = Cm(width_cm)
        _set_cell_shading(cell, "E8ECF1")
        _populate_cell(cell, label, bold=True, font_size_pt=9.0, align=align)

    # Line item rows
    if invoice.items:
        for r_idx, item in enumerate(invoice.items):
            row = table.add_row()
            _set_row_cant_split(row)
            qty_str = f"{item.quantity}" if item.quantity else "-"
            row_values = [
                item.aa or str(r_idx + 1),
                item.name or "-",
                qty_str,
                format_greek_currency(item.unit_price, invoice.currency)
                if item.unit_price is not None
                else (item.unit_price_raw or "-"),
                item.vat_rate or item.vat_category or "-",
                format_greek_currency(item.net_amount, invoice.currency)
                if item.net_amount is not None
                else (item.net_amount_raw or "-"),
            ]
            for c_idx, (val, width_cm, align) in enumerate(
                zip(row_values, col_widths_cm, alignments)
            ):
                cell = row.cells[c_idx]
                cell.width = Cm(width_cm)
                if r_idx % 2 == 1:
                    _set_cell_shading(cell, "F9FAFB")
                _populate_cell(
                    cell,
                    val,
                    bold=False,
                    font_size_pt=9.0,
                    align=align,
                )
    else:
        row = table.add_row()
        merged = row.cells[0].merge(row.cells[-1])
        _populate_cell(
            merged,
            "Δεν βρέθηκαν γραμμές ειδών στο ηλεκτρονικό τιμολόγιο.",
            font_size_pt=9.0,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

    # Totals rows
    summary_rows: list[tuple[str, str, bool]] = [
        ("Συνολικό Καθαρό Ποσό", format_greek_currency(invoice.net_amount, invoice.currency), False),
        ("ΦΠΑ", format_greek_currency(invoice.vat_amount, invoice.currency), False),
        (
            "Συνολικό Ποσό συμπ. ΦΠΑ",
            format_greek_currency(invoice.total_amount, invoice.currency),
            True,
        ),
    ]
    for label, value_str, is_grand_total in summary_rows:
        row = table.add_row()
        _set_row_cant_split(row)
        left_merged = row.cells[0].merge(row.cells[4])
        right_cell = row.cells[5]
        right_cell.width = Cm(col_widths_cm[5])
        if is_grand_total:
            _set_cell_shading(left_merged, "E8ECF1")
            _set_cell_shading(right_cell, "E8ECF1")
        else:
            _set_cell_shading(left_merged, "F5F7FA")
            _set_cell_shading(right_cell, "F5F7FA")
        _populate_cell(
            left_merged,
            label,
            bold=True,
            font_size_pt=9.5 if is_grand_total else 9.0,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
        )
        _populate_cell(
            right_cell,
            value_str,
            bold=True,
            font_size_pt=9.5 if is_grand_total else 9.0,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
        )

    # Move table directly before the placeholder paragraph and remove placeholder
    placeholder_p = placeholder_paragraph._p
    placeholder_p.addprevious(table._tbl)
    parent = placeholder_p.getparent()
    if parent is not None:
        parent.remove(placeholder_p)


def _has_explicit_page_break(element) -> bool:
    """Return True if an XML body child contains an explicit page break."""
    for br in element.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    p_pr = element.find(qn("w:pPr"))
    if p_pr is not None and p_pr.find(qn("w:pageBreakBefore")) is not None:
        return True
    return False


def _is_empty_paragraph_element(element) -> bool:
    """Return True if a <w:p> XML element has no visible text or drawings."""
    if element.tag != qn("w:p"):
        return False
    if element.find(f".//{qn('w:drawing')}") is not None or element.find(f".//{qn('w:pict')}") is not None:
        return False
    text = "".join(t.text or "" for t in element.iter(qn("w:t")))
    return not text.strip()


def trim_after_page_break(doc: Document) -> bool:
    """Remove the first explicit page break and all following Page 2 elements.

    Preserves the final `<w:sectPr>` element so Page 1 margins, headers,
    footers, and page setup remain completely intact with no trailing blank page.
    """
    body = doc.element.body
    children = list(body)
    break_idx: Optional[int] = None

    for idx, child in enumerate(children):
        if child.tag == qn("w:sectPr"):
            continue
        if _has_explicit_page_break(child):
            break_idx = idx
            break

    if break_idx is None:
        return False

    break_el = children[break_idx]

    # If the page-break paragraph also has real text before the break, keep the
    # text prior to the page-break run; otherwise remove the entire paragraph.
    has_text_before_break = False
    if break_el.tag == qn("w:p"):
        p_children = list(break_el)
        run_break_pos: Optional[int] = None
        for r_idx, sub in enumerate(p_children):
            if any(br.get(qn("w:type")) == "page" for br in sub.iter(qn("w:br"))):
                run_break_pos = r_idx
                break
        if run_break_pos is not None:
            prior_text = "".join(
                t.text or ""
                for sub in p_children[:run_break_pos]
                for t in sub.iter(qn("w:t"))
            )
            if prior_text.strip():
                has_text_before_break = True
                for sub in p_children[run_break_pos:]:
                    break_el.remove(sub)

    remove_from = break_idx + 1 if has_text_before_break else break_idx
    for child in children[remove_from:]:
        if child.tag == qn("w:sectPr"):
            continue
        body.remove(child)

    # Strip any trailing empty paragraphs directly before <w:sectPr> to prevent
    # an accidental blank second page.
    remaining = list(body)
    sect_idx = next(
        (i for i, el in enumerate(remaining) if el.tag == qn("w:sectPr")),
        len(remaining),
    )
    for el in reversed(remaining[:sect_idx]):
        if _is_empty_paragraph_element(el):
            body.remove(el)
        else:
            break

    return True


def render_certificate_docx(
    template_path: Path,
    output_path: Path,
    ctx: CertificateContext,
) -> tuple[Path, list[str]]:
    """Populate `paralavi.docx` (`{{...}}` placeholders) while preserving formatting.

    - For `promitheia`: strips the supervisor clause on Page 1 and trims the page
      break and Page 2 while preserving `<w:sectPr>`.
    - For `ypiresia`: keeps and populates both Page 1 and Page 2.
    """
    if not template_path.exists():
        raise FileNotFoundError(f"Δεν βρέθηκε το υπόδειγμα: {template_path}")

    doc = Document(str(template_path))
    render_warnings: list[str] = []

    if ctx.invoice_type == "promitheia":
        trimmed = trim_after_page_break(doc)
        if not trimmed:
            render_warnings.append(
                "Δεν βρέθηκε αλλαγή σελίδας (page break) στο υπόδειγμα κατά την αποκοπή για προμήθεια."
            )

    profile = ctx.directorate or DirectorateProfile()
    dir_name_raw = clean_whitespace(profile.directorate_name)
    dir_name_noprefix = clean_directorate_for_prefix(dir_name_raw)
    director_name = clean_whitespace(profile.director_name)
    director_email = clean_whitespace(profile.director_email)
    director_phone = clean_whitespace(profile.director_phone)
    supervisor_name = (
        clean_whitespace(profile.supervisor_name) if ctx.invoice_type == "ypiresia" else ""
    )
    supervisor_email = (
        clean_whitespace(profile.supervisor_email) if ctx.invoice_type == "ypiresia" else ""
    )
    supervisor_phone = (
        clean_whitespace(profile.supervisor_phone) if ctx.invoice_type == "ypiresia" else ""
    )

    display_inv_num = (
        format_display_invoice_number(ctx.invoice.invoice_number) or BLANK_FILL_LINE
    )
    supervisor_body_name = supervisor_name or (
        ctx.supervisor_cert if ctx.supervisor_cert != BLANK_FILL_LINE else BLANK_FILL_LINE
    )
    supervisor_clause = (
        f"και σύμφωνα με τη βεβαίωση του επιβλέποντα της υπηρεσίας "
        f"{supervisor_body_name} που επισυνάπτεται, "
        if ctx.invoice_type == "ypiresia"
        else ""
    )

    # Contextual regex replacements executed BEFORE literal replacements
    contextual_replacements: list[tuple[str, str]] = [
        # Deduplicate leading 'ΔΙΕΥΘΥΝΣΗ'/'ΔΙΕΥΘΥΝΣΗΣ' when already in template
        (
            r"(ΔΙΕΥΘΥΝΣΗΣ?\s+)\{\{DIRECTORATE_NAME\}\}",
            rf"\g<1>{dir_name_noprefix}",
        ),
        # Grammatical case of {{ACT_TYPE}}: genitive after "της με αριθμ. ...",
        # accusative after "στη(ν) ..."
        (
            r"(της με αριθμ\.\s*[^\n]*?\s+)\{\{ACT_TYPE\}\}",
            rf"\g<1>{ctx.act_gen}",
        ),
        (
            r"(στη)ν?(\s+)\{\{ACT_TYPE\}\}",
            rf"\g<1>{'ν' if ctx.act_acc.startswith('α') else ''}\g<2>{ctx.act_acc}",
        ),
    ]

    if ctx.invoice_type == "promitheia":
        # Cleanly strip literal supervisor clause when generating a supply certificate
        contextual_replacements.insert(
            0,
            (
                r"\s*και σύμφωνα με τη βεβαίωση του επιβλέποντα της υπηρεσίας\s*"
                r"(?:\{\{SUPERVISOR_NAME\}\}|[^\n,]*?)\s*που επισυνάπτεται,\s*",
                ", ",
            ),
        )
    else:
        # Inside Page 1 body sentence, keep blank line if supervisor name is empty
        contextual_replacements.append(
            (
                r"(επιβλέποντα της υπηρεσίας\s+)\{\{SUPERVISOR_NAME\}\}",
                rf"\g<1>{supervisor_body_name}",
            )
        )

    literal_replacements = [
        ("{{SUPERVISOR_CLAUSE}}", supervisor_clause),
        ("{{DIRECTORATE_NAME}}", dir_name_raw),
        ("{{DIRECTOR_NAME}}", director_name),
        ("{{DIRECTOR_EMAIL}}", director_email),
        ("{{DIRECTOR_PHONE}}", director_phone),
        ("{{SUPERVISOR_NAME}}", supervisor_name),
        ("{{SUPERVISOR_EMAIL}}", supervisor_email),
        ("{{SUPERVISOR_PHONE}}", supervisor_phone),
        ("{{INVOICE_DATE}}", ctx.issue_date),
        ("{{INVOICE_NUMBER}}", display_inv_num),
        ("{{CONTRACT_TYPE}}", ctx.kind_acc),
        ("{{ACT_TYPE_GEN}}", ctx.act_gen),
        ("{{ACT_TYPE}}", ctx.act_acc),
        ("{{TENDER_TITLE}}", ctx.title),
        ("{{TENDER_NUM}}", ctx.contract_number),
        ("{{ADAM}}", ctx.adam),
        ("{{CORP_NAME}}", ctx.supplier_name),
        # Backward-compatible legacy [...] placeholders if an older custom template is chosen
        ("[Ημερομηνία τιμολογίου]", ctx.issue_date),
        ("[ΑΔΑΜ ΣΥΜΒΑΣΗΣ]", ctx.adam),
        ("[ΕΠΩΝΥΜΙΑ]", ctx.supplier_name),
        ("[Τίτλος]", ctx.title),
        ("[υπηρεσία/προμήθεια]", ctx.kind_acc),
        ("[υπηρεσία]", ctx.kind_acc),
        ("[εργασιών/προϊόντων]", ctx.items_gen),
        ("[σύμβασης/ανάθεσης]", ctx.act_gen),
        ("[σύμβαση/ανάθεση]", ctx.act_acc),
    ]

    legacy_blank_replacements = [
        (r"(αριθμ\.\s*)\[κενό για συμπλήρωση\]", rf"\g<1>{ctx.contract_number}"),
        (
            r"(επιβλέποντα της υπηρεσίας\s*)\[κενό για συμπλήρωση\]",
            rf"\g<1>{ctx.supervisor_cert}",
        ),
    ]

    table_placeholder_paragraphs: list = []

    for paragraph in _iter_all_paragraphs(doc):
        text = paragraph.text
        if not text:
            continue

        if "{{PRODUCTS}}" in text or "[πίνακας από τιμολόγιο]" in text:
            table_placeholder_paragraphs.append(paragraph)
            continue

        for pattern, repl in contextual_replacements:
            if "{{" in paragraph.text or "επιβλέποντα της υπηρεσίας" in paragraph.text:
                replace_in_paragraph_preserving_runs(
                    paragraph, pattern, repl, is_regex=True
                )

        for target, value in literal_replacements:
            if target in paragraph.text:
                replace_in_paragraph_preserving_runs(paragraph, target, value)

        if "[κενό για συμπλήρωση]" in paragraph.text:
            for pattern, repl in legacy_blank_replacements:
                replace_in_paragraph_preserving_runs(
                    paragraph, pattern, repl, is_regex=True
                )
            if "[κενό για συμπλήρωση]" in paragraph.text:
                replace_in_paragraph_preserving_runs(
                    paragraph, "[κενό για συμπλήρωση]", BLANK_FILL_LINE
                )

    for placeholder_paragraph in table_placeholder_paragraphs:
        insert_invoice_table_at_paragraph(doc, placeholder_paragraph, ctx.invoice)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path, render_warnings


def generate_certificate(
    html_path: Path,
    output_dir: Path,
    templates_dir: Path,
    *,
    invoice_type: Optional[str] = None,
    use_kimdis: bool = True,
    title_override: Optional[str] = None,
    contract_number_override: Optional[str] = None,
    supervisor_cert_override: Optional[str] = None,
    act_type_override: Optional[str] = None,
    directorate: Optional[DirectorateProfile] = None,
    template_path: Optional[Path] = None,
    preparsed_invoice: Optional[InvoiceData] = None,
    prefetched_contract: Optional[ContractData] = None,
    skip_kimdis_if_prefetched: bool = False,
) -> tuple[Path, CertificateContext, Optional[ContractData], list[str]]:
    """End-to-end pipeline: parse HTML -> optional KIMDIS lookup -> render 1 DOCX."""
    invoice = preparsed_invoice if preparsed_invoice is not None else parse_invoice_html(html_path)
    all_warnings = list(invoice.warnings)

    contract: Optional[ContractData] = prefetched_contract
    if contract is None and use_kimdis and invoice.adam and not skip_kimdis_if_prefetched:
        try:
            contract = fetch_kimdis_contract(invoice.adam)
            if contract is None:
                all_warnings.append(
                    f"Δεν βρέθηκε σύμβαση στο ΚΗΜΔΗΣ για τον ΑΔΑΜ «{invoice.adam}»."
                )
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError, OSError) as exc:
            all_warnings.append(
                f"Αδυναμία σύνδεσης με το ΚΗΜΔΗΣ Open Data API ({exc})· "
                "συνέχεια μόνο με τα δεδομένα του HTML."
            )

    ctx, ctx_warnings = build_certificate_context(
        invoice,
        invoice_type=invoice_type,
        contract=contract,
        title_override=title_override,
        contract_number_override=contract_number_override,
        supervisor_cert_override=supervisor_cert_override,
        act_type_override=act_type_override,
        directorate=directorate,
    )
    all_warnings.extend(ctx_warnings)

    safe_inv_num = sanitize_filename(invoice.invoice_number, fallback=html_path.stem)
    output_path = output_dir / f"{safe_inv_num}_βεβαίωση_παραλαβής.docx"

    resolved_template = template_path if template_path is not None else (templates_dir / TEMPLATE_NAME)
    _, render_warnings = render_certificate_docx(resolved_template, output_path, ctx)
    all_warnings.extend(render_warnings)

    return output_path, ctx, contract, all_warnings


# ---------------------------------------------------------------------------
# CLI Interface
# ---------------------------------------------------------------------------
def parse_args(argv: Optional[list[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Ανάγνωση ελληνικού B2G ηλεκτρονικού τιμολογίου (.html) και αυτόματη "
            f"δημιουργία βεβαίωσης παραλαβής (.docx) από το υπόδειγμα {TEMPLATE_NAME}."
        )
    )
    parser.add_argument(
        "-i",
        "--input",
        required=True,
        type=Path,
        help="Διαδρομή αρχείου .html οπτικοποίησης ηλεκτρονικού τιμολογίου.",
    )
    parser.add_argument(
        "-t",
        "--type",
        dest="invoice_type",
        required=False,
        default=None,
        choices=list(TYPE_CHOICES),
        help=(
            "Προαιρετική παράκαμψη είδους: promitheia (p) για προμήθεια (1 σελίδα) ή "
            "ypiresia (y) για υπηρεσία (2 σελίδες). Αν παραλειφθεί, εντοπίζεται αυτόματα "
            "από ΚΗΜΔΗΣ → CPV → σειρά/myDATA."
        ),
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        default=None,
        help="Φάκελος εξόδου για το .docx (προεπιλογή: ο ίδιος φάκελος με το .html).",
    )
    parser.add_argument(
        "--templates-dir",
        type=Path,
        default=None,
        help=f"Φάκελος που περιέχει το {TEMPLATE_NAME}.",
    )
    parser.add_argument(
        "--no-kimdis",
        action="store_true",
        help="Απενεργοποίηση αυτόματης άντλησης τίτλου/αρ. σύμβασης από το ΚΗΜΔΗΣ API.",
    )
    parser.add_argument("--title", help="Παράκαμψη τίτλου σύμβασης ({{TENDER_TITLE}}).")
    parser.add_argument(
        "--contract-number",
        help="Παράκαμψη αριθμού πρωτοκόλλου σύμβασης (π.χ. 51146/30-12-2025).",
    )
    parser.add_argument(
        "--supervisor-cert",
        help="Αριθμός/στοιχεία βεβαίωσης επιβλέποντα (προαιρετικό· αλλιώς μένει κενό).",
    )
    parser.add_argument(
        "--act-type",
        choices=["σύμβαση", "ανάθεση"],
        help="Παράκαμψη τύπου πράξης (σύμβαση ή ανάθεση).",
    )
    return parser.parse_args(argv)


def main(argv: Optional[list[str]] = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

    args = parse_args(argv)
    html_path: Path = args.input.resolve()

    if not html_path.exists() or not html_path.is_file():
        print(f"[ΣΦΑΛΜΑ] Δεν βρέθηκε το αρχείο εισόδου: {html_path}", file=sys.stderr)
        return 1

    output_dir: Path = (args.output_dir or html_path.parent).resolve()
    templates_dir: Path = resolve_templates_dir(args.templates_dir)

    try:
        output_docx, ctx, contract, warnings = generate_certificate(
            html_path,
            output_dir,
            templates_dir,
            invoice_type=args.invoice_type,
            use_kimdis=not args.no_kimdis,
            title_override=args.title,
            contract_number_override=args.contract_number,
            supervisor_cert_override=args.supervisor_cert,
            act_type_override=args.act_type,
        )
    except FileNotFoundError as exc:
        print(f"[ΣΦΑΛΜΑ] {exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"[ΣΦΑΛΜΑ] Απρόσμενο σφάλμα κατά την επεξεργασία: {exc}", file=sys.stderr)
        return 1

    invoice = ctx.invoice
    mode_label = (
        "Προμήθεια — 1 σελίδα"
        if ctx.invoice_type == "promitheia"
        else "Υπηρεσία — 2 σελίδες"
    )
    print("=== Στοιχεία Τιμολογίου ===")
    print(f"  Τύπος          : {mode_label} ({ctx.type_detection_source})")
    print(f"  Αρ. Τιμολογίου : {invoice.invoice_number or '-'}")
    print(f"  Ημερομηνία     : {invoice.issue_date or '-'}")
    print(f"  Ανάδοχος       : {invoice.supplier_name or '-'} (ΑΦΜ: {invoice.supplier_afm or '-'})")
    print(f"  ΑΔΑΜ Σύμβασης  : {invoice.adam or '-'}")
    print(f"  Καθαρό Ποσό    : {format_greek_currency(invoice.net_amount, invoice.currency)}")
    print(f"  ΦΠΑ            : {format_greek_currency(invoice.vat_amount, invoice.currency)}")
    print(f"  Σύνολο με ΦΠΑ  : {format_greek_currency(invoice.total_amount, invoice.currency)}")
    print(f"  Είδη πίνακα    : {len(invoice.items)}")

    if contract is not None:
        print("\n=== Στοιχεία Σύμβασης (ΚΗΜΔΗΣ) ===")
        print(f"  Τίτλος         : {contract.title or '-'}")
        print(f"  Αρ. Σύμβασης   : {contract.contract_number or '-'}")
        print(f"  Είδος          : {contract.contract_type or '-'}")
        if contract.total_cost_without_vat is not None:
            print(
                f"  Αξία Σύμβασης  : "
                f"{format_greek_currency(contract.total_cost_without_vat)} (χωρίς ΦΠΑ)"
            )

    if warnings:
        print("\n=== Προειδοποιήσεις ===")
        for w in warnings:
            print(f"  [!] {w}")

    print("\n=== Δημιουργήθηκε το αρχείο ===")
    print(f"  {output_docx}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
