/**
 * UBL 2.1 Greek B2G e-Invoice XML Parser & Business Rules
 * Pure client-side JavaScript (MV3 CSP compliant, no external dependencies).
 * Ported from generate_certificates.py (without percentage logic).
 */
(function (root, factory) {
  const api = factory();
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  }
  root.UBLParser = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const BLANK_FILL_LINE = "____________________";
  const ADAM_REGEX = /\b\d{2}[A-Z]{4}\d{9}\b/i;
  const ADA_REGEX = /ΑΔΑ\s*[:：]\s*([Α-ΩA-Z0-9]{4,}-[Α-ΩA-Z0-9]{2,})/i;
  const CPV_REGEX = /\b(\d{8}-\d)\b/g;

  // -------------------------------------------------------------------------
  // Formatting & Normalization Helpers
  // -------------------------------------------------------------------------
  function cleanWhitespace(text) {
    if (text == null) return "";
    return String(text).replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
  }

  function stripAccents(text) {
    if (!text) return "";
    return String(text)
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "");
  }

  function parseDecimalNumber(raw) {
    if (raw === null || raw === undefined || raw === "") return null;
    if (typeof raw === "number") {
      return Number.isFinite(raw) ? raw : null;
    }
    let cleaned = cleanWhitespace(raw)
      .replace(/\b(EUR|USD|GBP)\b|€/gi, "")
      .replace(/\s+/g, "");
    if (!cleaned) return null;

    if (cleaned.includes(".") && cleaned.includes(",")) {
      if (cleaned.lastIndexOf(",") > cleaned.lastIndexOf(".")) {
        cleaned = cleaned.replace(/\./g, "").replace(",", ".");
      } else {
        cleaned = cleaned.replace(/,/g, "");
      }
    } else if (cleaned.includes(",")) {
      cleaned = cleaned.replace(",", ".");
    }

    const match = cleaned.match(/-?\d+(?:\.\d+)?/);
    if (!match) return null;
    const num = Number(match[0]);
    return Number.isFinite(num) ? num : null;
  }

  function formatGreekCurrency(amount, currency = "EUR") {
    if (amount === null || amount === undefined || !Number.isFinite(Number(amount))) {
      return "-";
    }
    const num = Number(amount);
    const fixed = Math.abs(num).toFixed(2);
    const [intPart, decPart] = fixed.split(".");
    const intWithThousands = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ".");
    const sign = num < 0 ? "-" : "";
    const cur = (currency || "EUR").toUpperCase();
    const symbol = cur === "EUR" ? "€" : cur;
    return `${sign}${intWithThousands},${decPart} ${symbol}`;
  }

  function formatDateGreek(rawDate) {
    const text = cleanWhitespace(rawDate);
    if (!text) return "";
    const slice = text.slice(0, 10);

    let m = slice.match(/^(\d{4})[-/](\d{2})[-/](\d{2})$/);
    if (m) return `${m[3]}/${m[2]}/${m[1]}`;

    m = slice.match(/^(\d{2})[-/](\d{2})[-/](\d{4})$/);
    if (m) return `${m[1]}/${m[2]}/${m[3]}`;

    return text;
  }

  function formatDisplayInvoiceNumber(raw) {
    const cleaned = cleanWhitespace(raw);
    if (!cleaned) return "";
    const parts = cleaned.split("|").map((p) => p.trim());
    if (parts.length >= 6) {
      const series = parts[4];
      const number = parts[5];
      if (series && series !== "0") {
        return `${series} ${number}`.trim();
      }
      return number || cleaned;
    }
    return cleaned;
  }

  function cleanDirectorateForPrefix(name) {
    const cleaned = cleanWhitespace(name);
    if (!cleaned) return "";
    const idx = cleaned.indexOf(" ");
    if (idx > 0) {
      const first = stripAccents(cleaned.slice(0, idx));
      if (first === "διευθυνση" || first === "διευθυνσης") {
        return cleaned.slice(idx + 1).trim();
      }
    }
    return cleaned;
  }

  function cleanMunicipalityForPrefix(name) {
    const cleaned = cleanWhitespace(name);
    if (!cleaned) return "";
    const idx = cleaned.indexOf(" ");
    if (idx > 0) {
      const first = stripAccents(cleaned.slice(0, idx));
      if (first === "δημος" || first === "δημου") {
        return cleaned.slice(idx + 1).trim();
      }
    }
    return cleaned;
  }

  function sanitizeFilename(name, fallback = "invoice") {
    let cleaned = cleanWhitespace(name);
    if (!cleaned) return fallback;
    cleaned = cleaned.replace(/\//g, "-");
    cleaned = cleaned.replace(/[\\:*?"<>|]+/g, "_");
    cleaned = cleaned.replace(/\s+/g, "_");
    cleaned = cleaned.replace(/_+/g, "_").replace(/^[ ._]+|[ ._]+$/g, "");
    return cleaned || fallback;
  }

  function normalizeInvoiceType(rawType) {
    const val = cleanWhitespace(rawType).toLowerCase();
    if (val === "p" || val === "promitheia") return "promitheia";
    if (val === "y" || val === "ypiresia") return "ypiresia";
    return null;
  }

  function formatQuantity(rawQty) {
    const cleaned = cleanWhitespace(rawQty);
    if (!cleaned) return "";
    const num = parseDecimalNumber(cleaned);
    if (num === null) return cleaned;
    // Strip unnecessary trailing zeros (e.g. 500.00 -> 500, 1.50 -> 1,5)
    if (Number.isInteger(num)) return String(num);
    return String(num).replace(".", ",");
  }

  function formatVatRate(rawPercent, vatCategory) {
    const cleaned = cleanWhitespace(rawPercent);
    if (cleaned) {
      const num = parseDecimalNumber(cleaned);
      if (num !== null) {
        const str = Number.isInteger(num) ? String(num) : String(num).replace(".", ",");
        return `${str}%`;
      }
      return cleaned.includes("%") ? cleaned : `${cleaned}%`;
    }
    return cleanWhitespace(vatCategory);
  }

  // -------------------------------------------------------------------------
  // Namespace-Agnostic XML Traversal Helpers (UBL 2.1 cbc / cac)
  // -------------------------------------------------------------------------
  function getDirectChildren(parent, localName) {
    const result = [];
    if (!parent || !parent.childNodes) return result;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const node = parent.childNodes[i];
      if (node.nodeType === 1 && (node.localName === localName || node.nodeName.split(":").pop() === localName)) {
        result.push(node);
      }
    }
    return result;
  }

  function getDirectChild(parent, localName) {
    if (!parent || !parent.childNodes) return null;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const node = parent.childNodes[i];
      if (node.nodeType === 1 && (node.localName === localName || node.nodeName.split(":").pop() === localName)) {
        return node;
      }
    }
    return null;
  }

  function getByPath(parent, path) {
    let curr = parent;
    for (const segment of path) {
      if (!curr) return null;
      curr = getDirectChild(curr, segment);
    }
    return curr;
  }

  function getTextByPath(parent, path) {
    const el = getByPath(parent, path);
    return el ? cleanWhitespace(el.textContent) : "";
  }

  function getDescendants(parent, localName) {
    const result = [];
    if (!parent || !parent.getElementsByTagName) return result;
    const all = parent.getElementsByTagName("*");
    for (let i = 0; i < all.length; i++) {
      const el = all[i];
      if (el.localName === localName || el.nodeName.split(":").pop() === localName) {
        result.push(el);
      }
    }
    return result;
  }

  function extractAfmFromParty(partyEl) {
    if (!partyEl) return "";
    const companyId = getTextByPath(partyEl, ["PartyTaxScheme", "CompanyID"]);
    const partyId = getTextByPath(partyEl, ["PartyIdentification", "ID"]);
    const endpointId = getTextByPath(partyEl, ["EndpointID"]);

    const raw = companyId || partyId || endpointId;
    if (!raw) return "";
    const elMatch = raw.match(/^(?:EL|GR)(\d{9})$/i);
    return elMatch ? elMatch[1] : raw;
  }

  function extractPartyInfo(rootEl, containerTag) {
    const partyEl = getByPath(rootEl, [containerTag, "Party"]);
    if (!partyEl) return { name: "", afm: "" };
    const name =
      getTextByPath(partyEl, ["PartyLegalEntity", "RegistrationName"]) ||
      getTextByPath(partyEl, ["PartyName", "Name"]);
    const afm = extractAfmFromParty(partyEl);
    return { name, afm };
  }

  // -------------------------------------------------------------------------
  // UBL 2.1 XML Parser
  // -------------------------------------------------------------------------
  function parseUblXml(xmlString, customDOMParser) {
    if (!xmlString || !String(xmlString).trim()) {
      throw new Error("Το αρχείο XML είναι κενό.");
    }

    const ParserCtor = customDOMParser || (typeof DOMParser !== "undefined" ? DOMParser : null);
    if (!ParserCtor) {
      throw new Error("Δεν είναι διαθέσιμος ο DOMParser.");
    }

    // Strip UTF-8 BOM if present
    const cleanXml = String(xmlString).replace(/^\uFEFF/, "").trim();
    const parser = new ParserCtor();
    const doc = parser.parseFromString(cleanXml, "application/xml");

    const parseErrors = doc.getElementsByTagName("parsererror");
    if (parseErrors && parseErrors.length > 0) {
      throw new Error("Μη έγκυρο αρχείο XML (σφάλμα ανάλυσης UBL 2.1).");
    }

    const root = doc.documentElement;
    if (!root) {
      throw new Error("Δεν βρέθηκε ριζικό στοιχείο στο XML.");
    }

    const rootLocal = root.localName || root.nodeName.split(":").pop();
    if (rootLocal !== "Invoice" && rootLocal !== "CreditNote") {
      throw new Error(
        `Το αρχείο XML δεν είναι παραστατικό UBL 2.1 (βρέθηκε <${rootLocal}> αντί για <Invoice>).`
      );
    }

    const warnings = [];
    const invoiceNumber = getTextByPath(root, ["ID"]);
    const issueDateRaw = getTextByPath(root, ["IssueDate"]);
    const issueDate = formatDateGreek(issueDateRaw);
    const dueDate = formatDateGreek(getTextByPath(root, ["DueDate"]));
    const buyerReference = getTextByPath(root, ["BuyerReference"]);

    // Currency
    const payableEl = getByPath(root, ["LegalMonetaryTotal", "PayableAmount"]);
    const currency =
      getTextByPath(root, ["DocumentCurrencyCode"]) ||
      (payableEl && payableEl.getAttribute("currencyID")) ||
      "EUR";

    // Supplier & Buyer
    const supplier = extractPartyInfo(root, "AccountingSupplierParty");
    const buyer = extractPartyInfo(root, "AccountingCustomerParty");
    const buyerName = buyer.name || buyerReference;

    // Notes
    const notes = getDirectChildren(root, "Note")
      .map((el) => cleanWhitespace(el.textContent))
      .filter(Boolean)
      .join(" | ");

    // Contract ADAM code
    let adam = "";
    const contractRefs = getDirectChildren(root, "ContractDocumentReference");
    for (const ref of contractRefs) {
      const refId = getTextByPath(ref, ["ID"]);
      if (refId) {
        const m = refId.match(ADAM_REGEX);
        adam = m ? m[0].toUpperCase() : refId;
        break;
      }
    }
    if (!adam && notes) {
      const m = notes.match(ADAM_REGEX);
      if (m) adam = m[0].toUpperCase();
    }
    if (!adam) {
      const addRefs = getDirectChildren(root, "AdditionalDocumentReference");
      for (const ref of addRefs) {
        const refId = getTextByPath(ref, ["ID"]);
        const m = refId.match(ADAM_REGEX);
        if (m) {
          adam = m[0].toUpperCase();
          break;
        }
      }
    }
    if (!adam) {
      const m = cleanXml.match(ADAM_REGEX);
      if (m) adam = m[0].toUpperCase();
    }

    // M.AR.K & ADA
    let mark = "";
    const addRefs = getDirectChildren(root, "AdditionalDocumentReference");
    for (const ref of addRefs) {
      const desc = getTextByPath(ref, ["DocumentDescription"]);
      if (desc.toUpperCase().includes("M.AR.K")) {
        mark = getTextByPath(ref, ["ID"]);
        break;
      }
    }

    let ada = "";
    const projectRef = getTextByPath(root, ["ProjectReference", "ID"]);
    if (projectRef && projectRef.includes("|")) {
      ada = cleanWhitespace(projectRef.split("|").slice(1).join("|"));
    } else if (notes) {
      const m = notes.match(ADA_REGEX);
      if (m) ada = m[1];
    }

    // Totals
    const lmt = getDirectChild(root, "LegalMonetaryTotal");
    const netRaw =
      getTextByPath(lmt, ["TaxExclusiveAmount"]) ||
      getTextByPath(lmt, ["LineExtensionAmount"]);
    const totalRaw =
      getTextByPath(lmt, ["TaxInclusiveAmount"]) ||
      getTextByPath(lmt, ["PayableAmount"]);
    const payableRaw = getTextByPath(lmt, ["PayableAmount"]) || totalRaw;

    let vatRaw = "";
    const taxTotals = getDirectChildren(root, "TaxTotal");
    if (taxTotals.length > 0) {
      const matching =
        taxTotals.find((tt) => {
          const ta = getDirectChild(tt, "TaxAmount");
          return ta && (!ta.getAttribute("currencyID") || ta.getAttribute("currencyID").toUpperCase() === currency.toUpperCase());
        }) || taxTotals[0];
      vatRaw = getTextByPath(matching, ["TaxAmount"]);
    }

    const netAmount = parseDecimalNumber(netRaw);
    const vatAmount = parseDecimalNumber(vatRaw);
    const totalAmount = parseDecimalNumber(totalRaw) ?? parseDecimalNumber(payableRaw);
    const payableAmount = parseDecimalNumber(payableRaw) ?? totalAmount;

    // Line items & CPV codes
    const lineTag = rootLocal === "CreditNote" ? "CreditNoteLine" : "InvoiceLine";
    const qtyTag = rootLocal === "CreditNote" ? "CreditedQuantity" : "InvoicedQuantity";
    const lineNodes = getDirectChildren(root, lineTag);

    const items = [];
    const cpvCodes = [];
    const seenCpv = new Set();

    lineNodes.forEach((lineEl, index) => {
      const aa = getTextByPath(lineEl, ["ID"]) || String(index + 1);
      const qtyEl = getDirectChild(lineEl, qtyTag);
      const quantityRaw = qtyEl ? cleanWhitespace(qtyEl.textContent) : "";
      const quantity = formatQuantity(quantityRaw);
      const unit = qtyEl ? cleanWhitespace(qtyEl.getAttribute("unitCode") || "") : "";

      const netLineRaw = getTextByPath(lineEl, ["LineExtensionAmount"]);
      const netLineVal = parseDecimalNumber(netLineRaw);

      const itemEl = getDirectChild(lineEl, "Item");
      const name =
        getTextByPath(itemEl, ["Name"]) || getTextByPath(itemEl, ["Description"]);
      const sellerCode = getTextByPath(itemEl, ["SellersItemIdentification", "ID"]);

      const taxCatEl = getDirectChild(itemEl, "ClassifiedTaxCategory");
      const vatCategory = getTextByPath(taxCatEl, ["ID"]);
      const vatPercent = getTextByPath(taxCatEl, ["Percent"]);
      const vatRate = formatVatRate(vatPercent, vatCategory);

      const unitPriceRaw = getTextByPath(lineEl, ["Price", "PriceAmount"]);
      const unitPriceVal = parseDecimalNumber(unitPriceRaw);

      // Extract CPV codes (strictly internal for promitheia/ypiresia auto-detection)
      if (itemEl) {
        const classCodeEls = getDescendants(itemEl, "ItemClassificationCode");
        for (const ccEl of classCodeEls) {
          const val = cleanWhitespace(ccEl.textContent);
          if (!val) continue;
          const matches = val.match(CPV_REGEX);
          if (matches) {
            for (const code of matches) {
              if (!seenCpv.has(code)) {
                seenCpv.add(code);
                cpvCodes.push(code);
              }
            }
          } else if (/^\d{8}$/.test(val)) {
            if (!seenCpv.has(val)) {
              seenCpv.add(val);
              cpvCodes.push(val);
            }
          }
        }
      }

      items.push({
        aa,
        sellerCode,
        name,
        quantity,
        unit,
        unitPriceRaw,
        unitPrice: unitPriceVal,
        vatCategory,
        vatRate,
        netAmountRaw: netLineRaw,
        netAmount: netLineVal,
      });
    });

    // Validation warnings
    const requiredChecks = [
      ["Αριθμός τιμολογίου", invoiceNumber],
      ["Ημερομηνία έκδοσης", issueDate],
      ["Επωνυμία αναδόχου", supplier.name],
      ["ΑΔΑΜ σύμβασης", adam],
      ["Καθαρό ποσό", netAmount],
      ["Συνολικό ποσό με ΦΠΑ", totalAmount],
      ["Γραμμές ειδών", items.length > 0 ? items : null],
    ];
    for (const [label, val] of requiredChecks) {
      if (val === null || val === undefined || val === "") {
        warnings.push(`Δεν βρέθηκε το πεδίο στο UBL XML: «${label}».`);
      }
    }

    return {
      invoiceNumber,
      displayInvoiceNumber: formatDisplayInvoiceNumber(invoiceNumber),
      issueDateRaw,
      issueDate,
      dueDate,
      supplierName: supplier.name,
      supplierAfm: supplier.afm,
      buyerName,
      buyerAfm: buyer.afm,
      adam,
      ada,
      mark,
      notes,
      currency,
      netAmount,
      vatAmount,
      totalAmount,
      payableAmount,
      items,
      cpvCodes,
      warnings,
    };
  }

  // -------------------------------------------------------------------------
  // Business Rules (Act Type & Contract Type Auto-Detection)
  // -------------------------------------------------------------------------
  function inferActType(invoice, contract) {
    const adamCode = (
      (contract && contract.adam ? contract.adam : "") ||
      (invoice && invoice.adam ? invoice.adam : "")
    ).toUpperCase();

    if (adamCode.includes("SYMV")) {
      return { actGen: "σύμβασης", actAcc: "σύμβαση", warning: null };
    }
    if (adamCode.includes("AWRD")) {
      return { actGen: "ανάθεσης", actAcc: "ανάθεση", warning: null };
    }
    return {
      actGen: "σύμβασης",
      actAcc: "σύμβαση",
      warning:
        "Ο κωδικός ΑΔΑΜ δεν περιέχει SYMV ή AWRD· χρησιμοποιήθηκε προεπιλογή «σύμβαση».",
    };
  }

  function detectInvoiceType(invoice, contract, explicitType) {
    const normExplicit = normalizeInvoiceType(explicitType);
    if (normExplicit) {
      return {
        invoiceType: normExplicit,
        source: "χειροκίνητη επιλογή",
        warning: null,
      };
    }

    // 1. KIMDIS contractType (most authoritative)
    if (contract && contract.contractType) {
      const ct = stripAccents(contract.contractType);
      if (ct.includes("προμηθ")) {
        return {
          invoiceType: "promitheia",
          source: `από ΚΗΜΔΗΣ (${contract.contractType})`,
          warning: null,
        };
      }
      if (ct.includes("υπηρεσ")) {
        return {
          invoiceType: "ypiresia",
          source: `από ΚΗΜΔΗΣ (${contract.contractType})`,
          warning: null,
        };
      }
    }

    // 2. CPV division codes from UBL XML
    if (invoice && Array.isArray(invoice.cpvCodes) && invoice.cpvCodes.length > 0) {
      const serviceCpvs = [];
      const supplyCpvs = [];
      for (const code of invoice.cpvCodes) {
        const div = parseInt(code.slice(0, 2), 10);
        if (Number.isNaN(div)) continue;
        if (div >= 50 && div <= 98) {
          serviceCpvs.push(code);
        } else if ((div >= 3 && div <= 44) || div === 48) {
          supplyCpvs.push(code);
        }
      }
      if (serviceCpvs.length > 0 && serviceCpvs.length >= supplyCpvs.length) {
        return {
          invoiceType: "ypiresia",
          source: `από CPV (${serviceCpvs[0]})`,
          warning: null,
        };
      }
      if (supplyCpvs.length > 0) {
        return {
          invoiceType: "promitheia",
          source: `από CPV (${supplyCpvs[0]})`,
          warning: null,
        };
      }
    }

    // 3. Invoice series & myDATA code fallback
    const invUpper = ((invoice && invoice.invoiceNumber) || "").toUpperCase();
    const parts = invUpper.split("|").map((p) => p.trim());
    const series = parts.length >= 5 ? parts[4] : invUpper;
    const mydataCode = parts.length >= 4 ? parts[3] : "";

    if (series.includes("ΤΠΥ") || invUpper.includes("ΤΠΥ")) {
      return {
        invoiceType: "ypiresia",
        source: `από σειρά παραστατικού (${series})`,
        warning: null,
      };
    }
    if (["ΤΔΑ", "ΤΠ-ΔΑ", "ΔΑ-ΤΠ"].some((tok) => series.includes(tok))) {
      return {
        invoiceType: "promitheia",
        source: `από σειρά παραστατικού (${series})`,
        warning: null,
      };
    }
    if (mydataCode.startsWith("2.")) {
      return {
        invoiceType: "ypiresia",
        source: `από κωδικό myDATA (${mydataCode})`,
        warning: null,
      };
    }
    if (mydataCode.startsWith("1.")) {
      return {
        invoiceType: "promitheia",
        source: `από κωδικό myDATA (${mydataCode})`,
        warning: null,
      };
    }
    if (
      invoice &&
      Array.isArray(invoice.items) &&
      invoice.items.some((item) => (item.sellerCode || "").toUpperCase().startsWith("ΥΠΡ"))
    ) {
      return {
        invoiceType: "ypiresia",
        source: "από κωδικό είδους (ΥΠΡ)",
        warning: null,
      };
    }

    // 4. Fallback
    return {
      invoiceType: "ypiresia",
      source: "προεπιλογή (μη ανιχνευμένο)",
      warning:
        "Δεν κατέστη δυνατός ο αυτόματος εντοπισμός είδους (προμήθεια/υπηρεσία)· χρησιμοποιήθηκε «υπηρεσία» (2 σελίδες).",
    };
  }

  function buildCertificateContext(invoice, options = {}) {
    const {
      invoiceType = null,
      contract = null,
      titleOverride = "",
      contractNumberOverride = "",
      actTypeOverride = "",
      directorate = {},
    } = options;

    const warnings = [];
    const detected = detectInvoiceType(invoice, contract, invoiceType);
    if (detected.warning) warnings.push(detected.warning);

    const isPromitheia = detected.invoiceType === "promitheia";
    const kindAcc = isPromitheia ? "προμήθεια" : "υπηρεσία";
    const itemsGen = isPromitheia ? "προϊόντων" : "εργασιών";

    let actGen;
    let actAcc;
    if (cleanWhitespace(actTypeOverride)) {
      if (stripAccents(actTypeOverride).includes("αναθ")) {
        actGen = "ανάθεσης";
        actAcc = "ανάθεση";
      } else {
        actGen = "σύμβασης";
        actAcc = "σύμβαση";
      }
    } else {
      const inferred = inferActType(invoice, contract);
      actGen = inferred.actGen;
      actAcc = inferred.actAcc;
      if (inferred.warning) warnings.push(inferred.warning);
    }

    // Contract title (wrap in «...» if not already wrapped)
    let title;
    const rawTitleOverride = cleanWhitespace(titleOverride);
    if (rawTitleOverride) {
      title =
        rawTitleOverride.startsWith("«") && rawTitleOverride.endsWith("»")
          ? rawTitleOverride
          : `«${rawTitleOverride}»`;
    } else if (contract && cleanWhitespace(contract.title)) {
      const t = cleanWhitespace(contract.title);
      title = t.startsWith("«") && t.endsWith("»") ? t : `«${t}»`;
    } else {
      title = BLANK_FILL_LINE;
      warnings.push(
        "Δεν βρέθηκε τίτλος σύμβασης ({{TENDER_TITLE}}) — αφέθηκε κενή γραμμή."
      );
    }

    // Contract number
    let contractNumber;
    const rawNumOverride = cleanWhitespace(contractNumberOverride);
    if (rawNumOverride) {
      contractNumber = rawNumOverride;
    } else if (contract && cleanWhitespace(contract.contractNumber)) {
      contractNumber = cleanWhitespace(contract.contractNumber);
    } else {
      contractNumber = BLANK_FILL_LINE;
      warnings.push(
        "Δεν βρέθηκε αριθμός σύμβασης/πρωτοκόλλου — αφέθηκε κενή γραμμή."
      );
    }

    return {
      context: {
        invoiceType: detected.invoiceType,
        typeDetectionSource: detected.source,
        issueDate: (invoice && invoice.issueDate) || BLANK_FILL_LINE,
        adam: (invoice && invoice.adam) || BLANK_FILL_LINE,
        supplierName: (invoice && invoice.supplierName) || BLANK_FILL_LINE,
        title,
        kindAcc,
        itemsGen,
        actGen,
        actAcc,
        contractNumber,
        invoice,
        directorate: {
          directorateName: cleanWhitespace(directorate.directorateName),
          directorName: cleanWhitespace(directorate.directorName),
          directorEmail: cleanWhitespace(directorate.directorEmail),
          directorPhone: cleanWhitespace(directorate.directorPhone),
          supervisorName: cleanWhitespace(directorate.supervisorName),
          supervisorEmail: cleanWhitespace(directorate.supervisorEmail),
          supervisorPhone: cleanWhitespace(directorate.supervisorPhone),
        },
      },
      warnings,
    };
  }

  return {
    BLANK_FILL_LINE,
    ADAM_REGEX,
    cleanWhitespace,
    stripAccents,
    parseDecimalNumber,
    formatGreekCurrency,
    formatDateGreek,
    formatDisplayInvoiceNumber,
    cleanDirectorateForPrefix,
    cleanMunicipalityForPrefix,
    sanitizeFilename,
    normalizeInvoiceType,
    parseUblXml,
    inferActType,
    detectInvoiceType,
    buildCertificateContext,
  };
});
