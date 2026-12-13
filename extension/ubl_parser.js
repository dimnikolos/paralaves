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

    let m = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})\b/);
    if (m) {
      return `${m[3].padStart(2, "0")}/${m[2].padStart(2, "0")}/${m[1]}`;
    }

    m = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})\b/);
    if (m) {
      return `${m[1].padStart(2, "0")}/${m[2].padStart(2, "0")}/${m[3]}`;
    }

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

  function extractPostalAddress(partyEl) {
    const addrEl = getByPath(partyEl, ["PostalAddress"]);
    if (!addrEl) return { address: "", postalZone: "", city: "" };

    const streetName = getTextByPath(addrEl, ["StreetName"]);
    const buildingNumber = getTextByPath(addrEl, ["BuildingNumber"]);
    const streetCombined =
      streetName && buildingNumber && !streetName.includes(buildingNumber)
        ? `${streetName} ${buildingNumber}`
        : streetName;
    const addressLines = getDirectChildren(addrEl, "AddressLine")
      .map((al) => getTextByPath(al, ["Line"]))
      .filter(Boolean)
      .join(", ");
    const additionalStreet = getTextByPath(addrEl, ["AdditionalStreetName"]);

    return {
      address: streetCombined || addressLines || additionalStreet,
      postalZone: getTextByPath(addrEl, ["PostalZone"]),
      city: getTextByPath(addrEl, ["CityName"]),
    };
  }

  function extractPartyInfo(rootEl, containerTag) {
    const partyEl = getByPath(rootEl, [containerTag, "Party"]);
    if (!partyEl) {
      return { name: "", afm: "", address: "", postalZone: "", city: "" };
    }
    const name =
      getTextByPath(partyEl, ["PartyLegalEntity", "RegistrationName"]) ||
      getTextByPath(partyEl, ["PartyName", "Name"]);
    const afm = extractAfmFromParty(partyEl);
    const postal = extractPostalAddress(partyEl);
    return {
      name,
      afm,
      address: postal.address,
      postalZone: postal.postalZone,
      city: postal.city,
    };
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

    // Totals
    const lmt = getDirectChild(root, "LegalMonetaryTotal");
    const netRaw =
      getTextByPath(lmt, ["TaxExclusiveAmount"]) ||
      getTextByPath(lmt, ["LineExtensionAmount"]);
    const totalRaw =
      getTextByPath(lmt, ["TaxInclusiveAmount"]) ||
      getTextByPath(lmt, ["PayableAmount"]);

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
    const totalAmount = parseDecimalNumber(totalRaw);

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
      supplierName: supplier.name,
      supplierAfm: supplier.afm,
      buyerName,
      buyerAddress: buyer.address,
      buyerPostalCode: buyer.postalZone,
      buyerCity: buyer.city,
      adam,
      currency,
      netAmount,
      vatAmount,
      totalAmount,
      items,
      cpvCodes,
      warnings,
    };
  }

  // -------------------------------------------------------------------------
  // EntersoftOne / Impact / SoftOne ECOS HTML Parser (#aadeView / Elise)
  // -------------------------------------------------------------------------
  function normalizeAfm(raw) {
    const cleaned = cleanWhitespace(raw);
    if (!cleaned) return "";
    const elMatch = cleaned.match(/^(?:EL|GR)\s*(\d{9})$/i);
    return elMatch ? elMatch[1] : cleaned;
  }

  function queryFieldVal(container, fieldClass) {
    if (!container || !container.querySelector) return "";
    const el =
      container.querySelector(`.${fieldClass} .value`) ||
      container.querySelector(`.${fieldClass} td.value`);
    return el ? cleanWhitespace(el.textContent) : "";
  }

  function extractFiscalTableMap(doc) {
    const map = {};
    const fiscalRoot = doc.querySelector(".InvoicesDocDetailed");
    if (!fiscalRoot) return map;
    const rows = fiscalRoot.querySelectorAll("tr");
    for (let i = 0; i < rows.length; i++) {
      const cells = rows[i].querySelectorAll(":scope > td");
      if (cells.length === 2) {
        const key = cleanWhitespace(cells[0].textContent);
        const val = cleanWhitespace(cells[1].textContent);
        if (key && !(key in map)) {
          map[key] = val;
        }
      }
    }
    return map;
  }

  function parseEcosHtml(htmlString, customDOMParser) {
    if (!htmlString || !String(htmlString).trim()) {
      throw new Error("Το αρχείο HTML είναι κενό.");
    }

    const ParserCtor = customDOMParser || (typeof DOMParser !== "undefined" ? DOMParser : null);
    if (!ParserCtor) {
      throw new Error("Δεν είναι διαθέσιμος ο DOMParser.");
    }

    const parser = new ParserCtor();
    const doc = parser.parseFromString(String(htmlString), "text/html");
    const aadeView = doc.querySelector("#aadeView, .elise-document-card, .invoice");
    const fiscalRoot = doc.querySelector(".InvoicesDocDetailed");

    if (!aadeView && !fiscalRoot) {
      throw new Error("Η σελίδα HTML δεν αναγνωρίστηκε ως υποστηριζόμενο ηλεκτρονικό τιμολόγιο.");
    }

    const warnings = [];
    const fiscalMap = extractFiscalTableMap(doc);

    // Header / Identity
    const documentType = queryFieldVal(aadeView, "field-DocumentType");
    const formattedSeriesNum = queryFieldVal(aadeView, "field-IssuerFormatedInvoiceSeriesNumber");
    const fiscalSeries = fiscalMap["Σειρά Παραστατικού"] || "";
    const fiscalAa = fiscalMap["ΑΑ Παραστατικού"] || "";
    const mydataCode = fiscalMap["Είδος Παραστατικού"] || "";

    let invoiceNumber = "";
    if (fiscalSeries && fiscalAa) {
      invoiceNumber = `${fiscalSeries} ${fiscalAa}`.trim();
    } else if (formattedSeriesNum) {
      invoiceNumber = formattedSeriesNum;
    } else if (fiscalAa) {
      invoiceNumber = fiscalAa;
    }

    const issueDateRaw =
      queryFieldVal(aadeView, "field-DateIssued") ||
      fiscalMap["Ημερομηνία Έκδοσης"] ||
      "";
    const issueDate = formatDateGreek(issueDateRaw);

    // Supplier
    const companyInfo = aadeView && aadeView.querySelector(".company-info");
    const supplierName = queryFieldVal(companyInfo, "field-RegisteredName");
    const supplierAfm = normalizeAfm(
      queryFieldVal(companyInfo, "field-Vat") || fiscalMap["ΑΦΜ"] || ""
    );

    // Buyer (official counterparty address from .CounterParty, NOT delivery destination)
    const counterParty = aadeView && aadeView.querySelector(".CounterParty");
    const b2gSection = aadeView && aadeView.querySelector(".section-b2gdetails");
    const buyerName =
      queryFieldVal(counterParty, "field-RegisteredName") ||
      queryFieldVal(b2gSection, "field-ContractingAuthority");
    const buyerAddress = queryFieldVal(counterParty, "field-Street");
    const buyerPostalCode = queryFieldVal(counterParty, "field-Postal");
    const buyerCity = queryFieldVal(counterParty, "field-City");

    // ADAM
    let adam = "";
    const rawContractRef = queryFieldVal(b2gSection, "field-ContractReferenceCode");
    if (rawContractRef) {
      const m = rawContractRef.match(ADAM_REGEX);
      adam = m ? m[0].toUpperCase() : rawContractRef;
    }
    if (!adam) {
      const scopeText = cleanWhitespace((aadeView || doc.body || doc.documentElement).textContent);
      const m = scopeText.match(ADAM_REGEX);
      if (m) adam = m[0].toUpperCase();
    }

    // Totals & Currency
    const summaries = aadeView && aadeView.querySelector(".section-summaries");
    const currency =
      queryFieldVal(summaries, "field-CurrencyCode") ||
      fiscalMap["Νόμισμα"] ||
      "EUR";

    const netRaw =
      queryFieldVal(summaries, "field-TotalNetAmount") ||
      fiscalMap["Σύνολο Καθαρής Αξίας"] ||
      "";
    const vatRaw =
      queryFieldVal(summaries, "field-TotalVATAmount") ||
      fiscalMap["Σύνολο ΦΠΑ"] ||
      "";
    const totalRaw =
      queryFieldVal(summaries, "field-TotalGrossValue") ||
      fiscalMap["Συνολική Αξία"] ||
      "";

    const netAmount = parseDecimalNumber(netRaw);
    const vatAmount = parseDecimalNumber(vatRaw);
    const totalAmount = parseDecimalNumber(totalRaw);

    // Fallback single VAT rate from tax analysis table if a row omits VAT %
    let defaultVatRate = "";
    if (aadeView) {
      const taxPctEl = aadeView.querySelector(".section-taxes .field-Percentage .value");
      if (taxPctEl) {
        defaultVatRate = formatVatRate(taxPctEl.textContent, "");
      }
    }

    // Line items from .section-details table
    const items = [];
    const detailRows = aadeView
      ? aadeView.querySelectorAll(".section-details table tbody tr")
      : [];

    for (let i = 0; i < detailRows.length; i++) {
      const tr = detailRows[i];
      const sellerCode = queryFieldVal(tr, "field-Code");
      const desc1 =
        queryFieldVal(tr, "field-Description1") || queryFieldVal(tr, "field-Description");
      const desc2 = queryFieldVal(tr, "field-Description2");
      const name = [desc1, desc2].filter(Boolean).join(" ").trim();

      const qtyRaw = queryFieldVal(tr, "field-Quantity");
      const quantity = formatQuantity(qtyRaw);

      const unitPriceRaw = queryFieldVal(tr, "field-UnitPrice");
      const unitPriceVal = parseDecimalNumber(unitPriceRaw);

      const vatCatRaw = queryFieldVal(tr, "field-VatCategory");
      const vatRate = formatVatRate(vatCatRaw, "") || defaultVatRate;

      const netLineRaw = queryFieldVal(tr, "field-NetTotal");
      const netLineVal = parseDecimalNumber(netLineRaw);

      if (!name && netLineVal === null && unitPriceVal === null) {
        continue;
      }

      items.push({
        aa: String(items.length + 1),
        sellerCode,
        name,
        quantity,
        unitPriceRaw,
        unitPrice: unitPriceVal,
        vatCategory: vatCatRaw,
        vatRate,
        netAmountRaw: netLineRaw,
        netAmount: netLineVal,
      });
    }

    // Validation warnings
    const requiredChecks = [
      ["Αριθμός τιμολογίου", invoiceNumber],
      ["Ημερομηνία έκδοσης", issueDate],
      ["Επωνυμία αναδόχου", supplierName],
      ["ΑΔΑΜ σύμβασης", adam],
      ["Καθαρό ποσό", netAmount],
      ["Συνολικό ποσό με ΦΠΑ", totalAmount],
      ["Γραμμές ειδών", items.length > 0 ? items : null],
    ];
    for (const [label, val] of requiredChecks) {
      if (val === null || val === undefined || val === "") {
        warnings.push(`Δεν βρέθηκε το πεδίο στο HTML τιμολογίου: «${label}».`);
      }
    }

    return {
      invoiceNumber,
      displayInvoiceNumber: formatDisplayInvoiceNumber(invoiceNumber),
      documentType,
      mydataCode,
      issueDateRaw,
      issueDate,
      supplierName,
      supplierAfm,
      buyerName,
      buyerAddress,
      buyerPostalCode,
      buyerCity,
      adam,
      currency,
      netAmount,
      vatAmount,
      totalAmount,
      items,
      cpvCodes: [],
      warnings,
    };
  }

  function parseInvoiceContent(rawString, customDOMParser) {
    const cleaned = String(rawString || "").replace(/^\uFEFF/, "").trim();
    if (!cleaned) {
      throw new Error("Το αρχείο τιμολογίου είναι κενό.");
    }
    const looksLikeHtml =
      /^<!doctype\s+html/i.test(cleaned) ||
      /^<html\b/i.test(cleaned) ||
      cleaned.includes('id="aadeView"') ||
      cleaned.includes("elise-document-card") ||
      cleaned.includes("InvoicesDocDetailed");

    if (looksLikeHtml) {
      return parseEcosHtml(cleaned, customDOMParser);
    }
    return parseUblXml(cleaned, customDOMParser);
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

    // 3. Invoice series, myDATA code & document type fallback
    const invUpper = ((invoice && invoice.invoiceNumber) || "").toUpperCase();
    const parts = invUpper.split("|").map((p) => p.trim());
    const series = parts.length >= 5 ? parts[4] : invUpper;
    const mydataCode = (parts.length >= 4 ? parts[3] : "") || ((invoice && invoice.mydataCode) || "");
    const docTypeNorm = stripAccents((invoice && invoice.documentType) || "");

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
    if (docTypeNorm.includes("παροχης υπηρεσι") || docTypeNorm.includes("υπηρεσι")) {
      return {
        invoiceType: "ypiresia",
        source: "από είδος παραστατικού",
        warning: null,
      };
    }
    if (docTypeNorm.includes("αποστολης") || docTypeNorm.includes("πωλησης")) {
      return {
        invoiceType: "promitheia",
        source: "από είδος παραστατικού",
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
    parseEcosHtml,
    parseInvoiceContent,
    inferActType,
    detectInvoiceType,
    buildCertificateContext,
  };
});
