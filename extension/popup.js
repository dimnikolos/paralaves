/**
 * Popup UI Controller
 * - Extracts UBL 2.1 XML directly from the active e-invoice viewer tab (with cookies)
 *   or from a local .xml file via Drag & Drop / File Picker.
 * - Queries KIMDIS via background.js with automatic non-blocking manual fallback & retry.
 * - Persists profile settings and optional custom .docx template in chrome.storage.local.
 * - Generates and downloads the populated .docx certificate client-side.
 */
"use strict";

const STORAGE_KEYS = {
  PROFILE: "paralavi_profile_v1",
  CUSTOM_TEMPLATE: "paralavi_custom_template_v1",
};

const KIMDIS_WARNING_DEFAULT =
  "Αδυναμία σύνδεσης με ΚΗΜΔΗΣ — προσπαθήστε αργότερα ή συμπληρώστε χειροκίνητα.";

const state = {
  invoice: null,
  contract: null,
  kimdisStatus: "idle", // idle | loading | found | not_found | error | no_adam
  kimdisError: "",
  kimdisFromCache: false,
  retryCooldownSec: 0,
  retryTimerId: null,
  customTemplate: null, // { name, base64 } | null
  manualOpen: false,
};

// DOM References
const els = {
  btnReadTab: document.getElementById("btn-read-tab"),
  dropZone: document.getElementById("drop-zone"),
  dropZoneText: document.getElementById("drop-zone-text"),
  xmlFileInput: document.getElementById("xml-file-input"),
  sourceStatus: document.getElementById("source-status"),

  invoicePreview: document.getElementById("invoice-preview"),
  sectionContract: document.getElementById("section-contract"),
  sectionProfile: document.getElementById("section-profile"),
  contractStatusBadge: document.getElementById("contract-status-badge"),
  prevInvNum: document.getElementById("prev-inv-num"),
  prevInvDate: document.getElementById("prev-inv-date"),
  prevTypeBadge: document.getElementById("prev-type-badge"),
  prevSupplier: document.getElementById("prev-supplier"),
  prevAdam: document.getElementById("prev-adam"),
  prevAmounts: document.getElementById("prev-amounts"),
  prevKimdis: document.getElementById("prev-kimdis"),
  prevDetectSource: document.getElementById("prev-detect-source"),
  btnToggleManual: document.getElementById("btn-toggle-manual"),

  kimdisWarning: document.getElementById("kimdis-warning"),
  kimdisWarningText: document.getElementById("kimdis-warning-text"),
  kimdisWarningDetail: document.getElementById("kimdis-warning-detail"),
  linkKimdisDoc: document.getElementById("link-kimdis-doc"),
  btnRetryKimdis: document.getElementById("btn-retry-kimdis"),

  manualPanel: document.getElementById("manual-contract-panel"),
  manualTitle: document.getElementById("manual-title"),
  manualContractNum: document.getElementById("manual-contract-num"),
  manualActType: document.getElementById("manual-act-type"),
  manualKindSelect: document.getElementById("manual-kind-select"),

  directorateName: document.getElementById("directorate-name"),
  directorName: document.getElementById("director-name"),
  directorEmail: document.getElementById("director-email"),
  directorPhone: document.getElementById("director-phone"),
  supervisorName: document.getElementById("supervisor-name"),
  supervisorEmail: document.getElementById("supervisor-email"),
  supervisorPhone: document.getElementById("supervisor-phone"),
  typeRadios: Array.from(document.querySelectorAll('input[name="invoice-type"]')),

  templateStatusBadge: document.getElementById("template-status-badge"),
  templateInfo: document.getElementById("template-info"),
  btnDownloadTemplate: document.getElementById("btn-download-template"),
  docxTemplateInput: document.getElementById("docx-template-input"),
  btnResetTemplate: document.getElementById("btn-reset-template"),

  generateFeedback: document.getElementById("generate-feedback"),
  btnGenerate: document.getElementById("btn-generate"),
};

// ---------------------------------------------------------------------------
// Injected Page-Context UBL 2.1 Extractor (runs inside active tab)
// ---------------------------------------------------------------------------
async function injectedFindAndFetchUblXml() {
  const selectors = [
    'a[title="Save as UBL 2.1"]',
    'a[title*="UBL" i]',
    'a[href*="fileType=4" i]',
    'a[download="Invoice.xml" i]',
    'a[download$=".xml" i]',
    'a[href$=".xml" i]',
    'a[href*="ubl" i]',
  ];

  function collectDocs() {
    const docs = [document];
    const iframes = document.querySelectorAll("iframe");
    for (const frame of iframes) {
      try {
        if (frame.contentDocument) docs.push(frame.contentDocument);
      } catch (_err) {
        // Cross-origin iframe; ignore safely
      }
    }
    return docs;
  }

  function findUblAnchor(docs) {
    for (const doc of docs) {
      for (const sel of selectors) {
        const el = doc.querySelector(sel);
        if (el && (el.getAttribute("href") || el.href)) {
          return { anchor: el, doc };
        }
      }
    }
    // Text-based fallback (e.g. "Αποθήκευση ως UBL 2.1" or "UBL 2.1")
    for (const doc of docs) {
      const links = doc.querySelectorAll("a[href]");
      for (const a of links) {
        const txt = (a.textContent || "").trim();
        const title = (a.getAttribute("title") || "").trim();
        if (/ubl/i.test(txt) || /ubl/i.test(title)) {
          return { anchor: a, doc };
        }
      }
    }
    return null;
  }

  function findEcosHtmlDoc(docs) {
    for (const doc of docs) {
      if (doc.querySelector("#aadeView, .elise-document-card, .InvoicesDocDetailed")) {
        return doc;
      }
    }
    return null;
  }

  const docs = collectDocs();
  const found = findUblAnchor(docs);
  if (!found) {
    const htmlDoc = findEcosHtmlDoc(docs);
    if (htmlDoc && htmlDoc.documentElement) {
      const cleanTitle = (htmlDoc.title || "Invoice").trim();
      return {
        ok: true,
        format: "html",
        content: htmlDoc.documentElement.outerHTML,
        filename: cleanTitle.toLowerCase().endsWith(".html") ? cleanTitle : `${cleanTitle}.html`,
        sourceUrl: htmlDoc.URL || "",
      };
    }
    return {
      ok: false,
      code: "NO_LINK",
      error: "Δεν βρέθηκε σύνδεσμος UBL 2.1 XML ή υποστηριζόμενη προβολή τιμολογίου στην ενεργή σελίδα.",
    };
  }

  const rawHref = found.anchor.getAttribute("href") || found.anchor.href || "";
  if (!rawHref || rawHref.startsWith("javascript:")) {
    return {
      ok: false,
      code: "INVALID_HREF",
      error: "Ο σύνδεσμος UBL της σελίδας δεν περιέχει έγκυρη διεύθυνση λήψης.",
    };
  }

  let absoluteUrl;
  try {
    absoluteUrl = new URL(rawHref, found.doc.baseURI).href;
  } catch (_err) {
    absoluteUrl = found.anchor.href || rawHref;
  }

  try {
    const resp = await fetch(absoluteUrl, {
      credentials: "include",
      headers: {
        Accept: "application/xml, text/xml, */*",
      },
    });
    if (!resp.ok) {
      return {
        ok: false,
        code: "HTTP_ERROR",
        error: `Αποτυχία λήψης UBL XML από τη σελίδα (HTTP ${resp.status}).`,
      };
    }

    const xml = await resp.text();
    if (!xml || (!xml.includes("<Invoice") && !xml.includes("<CreditNote") && !xml.includes(":Invoice"))) {
      return {
        ok: false,
        code: "NOT_UBL",
        error: "Το αρχείο που ανακτήθηκε από τη σελίδα δεν φαίνεται να είναι έγκυρο UBL 2.1 XML.",
      };
    }

    return {
      ok: true,
      xml,
      filename: found.anchor.getAttribute("download") || "Invoice.xml",
      sourceUrl: absoluteUrl,
    };
  } catch (err) {
    return {
      ok: false,
      code: "FETCH_ERROR",
      error: `Σφάλμα ανάκτησης UBL XML από την καρτέλα: ${(err && err.message) || err}`,
    };
  }
}

// ---------------------------------------------------------------------------
// Storage Helpers (Profile & Custom Template)
// ---------------------------------------------------------------------------
function getProfileFromInputs() {
  return {
    directorateName: els.directorateName.value.trim(),
    directorName: els.directorName.value.trim(),
    directorEmail: els.directorEmail.value.trim(),
    directorPhone: els.directorPhone.value.trim(),
    supervisorName: els.supervisorName.value.trim(),
    supervisorEmail: els.supervisorEmail.value.trim(),
    supervisorPhone: els.supervisorPhone.value.trim(),
    selectedType: getSelectedInvoiceType(),
  };
}

function getSelectedInvoiceType() {
  const checked = els.typeRadios.find((r) => r.checked);
  return checked ? checked.value : "auto";
}

function setSelectedInvoiceType(val) {
  const normalized = ["auto", "promitheia", "ypiresia"].includes(val) ? val : "auto";
  for (const r of els.typeRadios) {
    r.checked = r.value === normalized;
  }
  els.manualKindSelect.value = normalized;
}

async function loadSavedSettings() {
  try {
    const stored = await chrome.storage.local.get([
      STORAGE_KEYS.PROFILE,
      STORAGE_KEYS.CUSTOM_TEMPLATE,
    ]);
    const p = stored[STORAGE_KEYS.PROFILE];
    if (p && typeof p === "object") {
      els.directorateName.value = p.directorateName || "";
      els.directorName.value = p.directorName || "";
      els.directorEmail.value = p.directorEmail || "";
      els.directorPhone.value = p.directorPhone || "";
      els.supervisorName.value = p.supervisorName || "";
      els.supervisorEmail.value = p.supervisorEmail || "";
      els.supervisorPhone.value = p.supervisorPhone || "";
      setSelectedInvoiceType(p.selectedType || "auto");
    }

    const tpl = stored[STORAGE_KEYS.CUSTOM_TEMPLATE];
    if (tpl && tpl.base64) {
      state.customTemplate = tpl;
    }
    renderTemplateStatus();
  } catch (err) {
    console.warn("Failed to load saved settings:", err);
  }
}

let saveTimer = null;
function scheduleSaveProfile() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    chrome.storage.local
      .set({ [STORAGE_KEYS.PROFILE]: getProfileFromInputs() })
      .catch((err) => console.warn("Failed to save profile:", err));
  }, 180);
}

// ---------------------------------------------------------------------------
// Base64 / ArrayBuffer Utilities
// ---------------------------------------------------------------------------
function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = "";
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode.apply(null, chunk);
  }
  return btoa(binary);
}

function base64ToUint8Array(base64) {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

// ---------------------------------------------------------------------------
// UI Rendering Helpers
// ---------------------------------------------------------------------------
function setSourceStatus(message, kind = "info") {
  if (!message) {
    els.sourceStatus.classList.add("hidden");
    els.sourceStatus.textContent = "";
    return;
  }
  els.sourceStatus.textContent = message;
  els.sourceStatus.className = "status-line";
  if (kind === "error") els.sourceStatus.classList.add("is-error");
  if (kind === "success") els.sourceStatus.classList.add("is-success");
}

function setGenerateFeedback(message, kind = "success") {
  if (!message) {
    els.generateFeedback.classList.add("hidden");
    els.generateFeedback.textContent = "";
    return;
  }
  els.generateFeedback.textContent = message;
  els.generateFeedback.className = `feedback is-${kind}`;
}

function renderTemplateStatus() {
  if (state.customTemplate) {
    els.templateStatusBadge.textContent = "Προσαρμοσμένο";
    els.templateStatusBadge.classList.add("is-custom");
    els.templateInfo.textContent = `Ενεργό προσαρμοσμένο υπόδειγμα: ${state.customTemplate.name}`;
    els.btnResetTemplate.classList.remove("hidden");
  } else {
    els.templateStatusBadge.textContent = "Προεπιλεγμένο";
    els.templateStatusBadge.classList.remove("is-custom");
    els.templateInfo.textContent = "";
    els.templateInfo.appendChild(document.createTextNode("Χρησιμοποιείται το ενσωματωμένο υπόδειγμα "));
    const codeEl = document.createElement("code");
    codeEl.textContent = "paralavi.docx";
    els.templateInfo.appendChild(codeEl);
    els.templateInfo.appendChild(document.createTextNode("."));
    els.btnResetTemplate.classList.add("hidden");
  }
}

function buildKimdisAttachmentUrl(adam) {
  const clean = UBLParser.cleanWhitespace(adam).toUpperCase();
  if (!clean) return "";
  const resource = clean.includes("AWRD") ? "auction" : "contract";
  return `https://cerpp.eprocurement.gov.gr/khmdhs-opendata/${resource}/attachment/${encodeURIComponent(clean)}`;
}

function renderPreviewAndWarnings() {
  const inv = state.invoice;
  if (!inv) {
    els.invoicePreview.classList.add("hidden");
    els.sectionContract.classList.add("hidden");
    els.sectionProfile.classList.add("hidden");
    els.kimdisWarning.classList.add("hidden");
    els.manualPanel.classList.add("hidden");
    els.btnGenerate.disabled = true;
    return;
  }

  els.btnGenerate.disabled = false;
  els.invoicePreview.classList.remove("hidden");
  els.sectionContract.classList.remove("hidden");
  els.sectionProfile.classList.remove("hidden");

  const selectedType = getSelectedInvoiceType();
  const explicitType = selectedType === "auto" ? null : selectedType;
  const detected = UBLParser.detectInvoiceType(inv, state.contract, explicitType);
  const actInfo = UBLParser.inferActType(inv, state.contract);

  els.prevInvNum.textContent = inv.displayInvoiceNumber || inv.invoiceNumber || "Τιμολόγιο";
  els.prevInvDate.textContent = inv.issueDate || "";

  const isProm = detected.invoiceType === "promitheia";
  els.prevTypeBadge.textContent = isProm ? "Προμήθεια (1 σελ.)" : "Υπηρεσία (2 σελ.)";
  els.prevTypeBadge.className = `badge ${isProm ? "is-promitheia" : "is-ypiresia"}`;

  const afmPart = inv.supplierAfm ? ` (ΑΦΜ: ${inv.supplierAfm})` : "";
  els.prevSupplier.textContent = `${inv.supplierName || "—"}${afmPart}`;

  const adamTag = inv.adam ? `${inv.adam} (${actInfo.actAcc})` : "Δεν βρέθηκε ΑΔΑΜ";
  els.prevAdam.textContent = adamTag;

  const netStr = UBLParser.formatGreekCurrency(inv.netAmount, inv.currency);
  const vatStr = UBLParser.formatGreekCurrency(inv.vatAmount, inv.currency);
  const totStr = UBLParser.formatGreekCurrency(inv.totalAmount, inv.currency);
  els.prevAmounts.textContent = `Καθαρό ${netStr} + ΦΠΑ ${vatStr} = ${totStr} (${inv.items.length} είδη)`;

  // KIMDIS / Contract section status pill, summary & warning banner
  if (state.kimdisStatus === "loading") {
    els.contractStatusBadge.textContent = "Αναζήτηση…";
    els.contractStatusBadge.className = "status-pill";
    els.prevKimdis.textContent = "Αναζήτηση στοιχείων στο ΚΗΜΔΗΣ...";
    els.kimdisWarning.classList.add("hidden");
  } else if (state.kimdisStatus === "found" && state.contract) {
    const numPart = state.contract.contractNumber ? `[${state.contract.contractNumber}] ` : "";
    els.contractStatusBadge.textContent = state.kimdisFromCache ? "Τοπική μνήμη" : "ΚΗΜΔΗΣ";
    els.contractStatusBadge.className = `status-pill ${state.kimdisFromCache ? "is-cache" : "is-kimdis"}`;
    els.prevKimdis.textContent = `${numPart}${state.contract.title || "Βρέθηκε εγγραφή"}`;
    els.kimdisWarning.classList.add("hidden");
  } else if (state.kimdisStatus === "error" || state.kimdisStatus === "not_found") {
    const isNotFound = state.kimdisStatus === "not_found";
    els.contractStatusBadge.textContent = isNotFound ? "Δεν βρέθηκε" : "Χειροκίνητα";
    els.contractStatusBadge.className = "status-pill is-warn";
    els.prevKimdis.textContent = isNotFound
      ? "Δεν βρέθηκε εγγραφή στο ΚΗΜΔΗΣ"
      : "Μη διαθέσιμο — συμπληρώστε χειροκίνητα παρακάτω";

    els.kimdisWarningText.textContent = KIMDIS_WARNING_DEFAULT;
    if (isNotFound) {
      els.kimdisWarningDetail.textContent =
        `Δεν βρέθηκε εγγραφή στο ΚΗΜΔΗΣ για τον ΑΔΑΜ ${inv.adam}.`;
      els.kimdisWarningDetail.classList.remove("hidden");
    } else if (state.kimdisError) {
      els.kimdisWarningDetail.textContent = state.kimdisError;
      els.kimdisWarningDetail.classList.remove("hidden");
    } else {
      els.kimdisWarningDetail.classList.add("hidden");
    }
    els.kimdisWarning.classList.remove("hidden");
    state.manualOpen = true;
  } else if (state.kimdisStatus === "no_adam") {
    els.contractStatusBadge.textContent = "Χωρίς ΑΔΑΜ";
    els.contractStatusBadge.className = "status-pill is-warn";
    els.prevKimdis.textContent = "Δεν υπάρχει κωδικός ΑΔΑΜ στο τιμολόγιο";
    els.kimdisWarningText.textContent = KIMDIS_WARNING_DEFAULT;
    els.kimdisWarningDetail.textContent =
      "Δεν εντοπίστηκε κωδικός ΑΔΑΜ στο τιμολόγιο — συμπληρώστε τα στοιχεία σύμβασης χειροκίνητα.";
    els.kimdisWarningDetail.classList.remove("hidden");
    els.kimdisWarning.classList.remove("hidden");
    els.btnRetryKimdis.classList.add("hidden");
    state.manualOpen = true;
  } else {
    els.contractStatusBadge.textContent = "—";
    els.contractStatusBadge.className = "status-pill";
    els.prevKimdis.textContent = "—";
    els.kimdisWarning.classList.add("hidden");
  }

  if (state.kimdisStatus !== "no_adam") {
    els.btnRetryKimdis.classList.remove("hidden");
  }

  if (inv.adam) {
    els.linkKimdisDoc.href = buildKimdisAttachmentUrl(inv.adam);
    els.linkKimdisDoc.classList.remove("hidden");
  } else {
    els.linkKimdisDoc.classList.add("hidden");
    els.linkKimdisDoc.removeAttribute("href");
  }

  els.prevDetectSource.textContent = `Εντοπισμός: ${detected.source}`;
  els.manualPanel.classList.toggle("hidden", !state.manualOpen);
  els.btnToggleManual.textContent = state.manualOpen
    ? "Απόκρυψη πεδίων σύμβασης"
    : "Επεξεργασία σύμβασης";
}

// ---------------------------------------------------------------------------
// Invoice Loading & KIMDIS Enrichment Flow
// ---------------------------------------------------------------------------
function clearRetryCooldown() {
  if (state.retryTimerId) {
    clearInterval(state.retryTimerId);
    state.retryTimerId = null;
  }
  state.retryCooldownSec = 0;
  els.btnRetryKimdis.textContent = "Επανάληψη ΚΗΜΔΗΣ";
  els.btnRetryKimdis.disabled = state.kimdisStatus === "loading";
}

function startRetryCooldown(seconds) {
  clearRetryCooldown();
  let remaining = Math.max(1, Math.min(30, Math.ceil(Number(seconds) || 0)));
  state.retryCooldownSec = remaining;
  els.btnRetryKimdis.disabled = true;
  els.btnRetryKimdis.textContent = `Επανάληψη (${remaining}δ)`;

  state.retryTimerId = setInterval(() => {
    remaining -= 1;
    state.retryCooldownSec = remaining;
    if (remaining <= 0) {
      clearRetryCooldown();
    } else {
      els.btnRetryKimdis.textContent = `Επανάληψη (${remaining}δ)`;
    }
  }, 1000);
}

async function lookupKimdis(adam, { forceRefresh = false } = {}) {
  clearRetryCooldown();

  if (!adam) {
    state.contract = null;
    state.kimdisStatus = "no_adam";
    state.kimdisError = "";
    state.kimdisFromCache = false;
    renderPreviewAndWarnings();
    return;
  }

  state.kimdisStatus = "loading";
  state.kimdisError = "";
  state.kimdisFromCache = false;
  els.btnRetryKimdis.disabled = true;
  renderPreviewAndWarnings();

  try {
    const resp = await chrome.runtime.sendMessage({
      type: "FETCH_KIMDIS",
      adam,
      forceRefresh,
    });

    if (resp && resp.ok && resp.found && resp.contract) {
      state.contract = resp.contract;
      state.kimdisStatus = "found";
      state.kimdisError = "";
      state.kimdisFromCache = Boolean(resp.fromCache);
      // Pre-fill manual override inputs with KIMDIS values if empty
      if (!els.manualTitle.value.trim()) {
        els.manualTitle.value = resp.contract.title || "";
      }
      if (!els.manualContractNum.value.trim()) {
        els.manualContractNum.value = resp.contract.contractNumber || "";
      }
    } else if (resp && resp.ok && !resp.found) {
      state.contract = null;
      state.kimdisStatus = "not_found";
      state.kimdisError = "";
      state.manualOpen = true;
    } else {
      state.contract = null;
      state.kimdisStatus = "error";
      state.kimdisError = (resp && resp.error) || "";
      state.manualOpen = true;
      if (resp && resp.retryAfterSeconds) {
        startRetryCooldown(resp.retryAfterSeconds);
      }
    }
  } catch (err) {
    state.contract = null;
    state.kimdisStatus = "error";
    state.kimdisError = (err && err.message) || "Σφάλμα επικοινωνίας με το background worker.";
    state.manualOpen = true;
  } finally {
    if (state.retryCooldownSec <= 0) {
      els.btnRetryKimdis.disabled = false;
    }
    renderPreviewAndWarnings();
  }
}

function resetLoadedInvoiceState() {
  clearRetryCooldown();
  state.invoice = null;
  state.contract = null;
  state.kimdisStatus = "idle";
  state.kimdisError = "";
  state.kimdisFromCache = false;
  state.manualOpen = false;
  renderPreviewAndWarnings();
}

async function handleXmlLoaded(rawString, sourceLabel) {
  setGenerateFeedback("");
  try {
    const parsed = UBLParser.parseInvoiceContent(rawString);
    state.invoice = parsed;
    state.contract = null;
    state.manualOpen = false;

    // Reset manual contract fields for the newly loaded invoice
    els.manualTitle.value = "";
    els.manualContractNum.value = "";
    els.manualActType.value = "auto";

    setSourceStatus(`Φορτώθηκε επιτυχώς: ${sourceLabel}`, "success");
    renderPreviewAndWarnings();

    await lookupKimdis(parsed.adam);
  } catch (err) {
    resetLoadedInvoiceState();
    setSourceStatus((err && err.message) || "Αποτυχία ανάγνωσης UBL XML.", "error");
  }
}

async function readUblFromActiveTab({ silent = false } = {}) {
  if (!silent) {
    setSourceStatus("Αναζήτηση UBL 2.1 XML στην ενεργή καρτέλα...", "info");
    els.btnReadTab.disabled = true;
  }

  try {
    const tabs = await chrome.tabs.query({ active: true, currentWindow: true });
    const tab = tabs && tabs[0];
    if (!tab || !tab.id) {
      if (!silent) {
        resetLoadedInvoiceState();
        setSourceStatus("Δεν βρέθηκε ενεργή καρτέλα.", "error");
      }
      return;
    }

    const url = tab.url || "";
    if (!/^https?:\/\//i.test(url)) {
      if (!silent) {
        resetLoadedInvoiceState();
        setSourceStatus(
          "Η ενεργή καρτέλα δεν είναι ιστοσελίδα προβολής τιμολογίου. Σύρετε ένα τοπικό αρχείο .xml παρακάτω.",
          "error"
        );
      }
      return;
    }

    const results = await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: injectedFindAndFetchUblXml,
    });

    const outcome = results && results[0] && results[0].result;
    const rawContent = outcome && (outcome.xml || outcome.content);
    if (outcome && outcome.ok && rawContent) {
      const defaultName = outcome.format === "html" ? "Invoice.html" : "Invoice.xml";
      await handleXmlLoaded(rawContent, `${outcome.filename || defaultName} (από την καρτέλα)`);
    } else if (!silent) {
      resetLoadedInvoiceState();
      setSourceStatus(
        (outcome && outcome.error) ||
          "Δεν βρέθηκε σύνδεσμος UBL 2.1 XML ή υποστηριζόμενη προβολή τιμολογίου στην ενεργή σελίδα.",
        "error"
      );
    }
  } catch (err) {
    if (!silent) {
      resetLoadedInvoiceState();
      setSourceStatus(
        `Δεν ήταν δυνατή η ανάγνωση της καρτέλας (${(err && err.message) || err}). Χρησιμοποιήστε τοπικό αρχείο .xml.`,
        "error"
      );
    }
  } finally {
    els.btnReadTab.disabled = false;
  }
}

// ---------------------------------------------------------------------------
// Local XML File Handling (Drag & Drop + Picker)
// ---------------------------------------------------------------------------
function readLocalXmlFile(file) {
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    handleXmlLoaded(String(reader.result || ""), file.name);
  };
  reader.onerror = () => {
    resetLoadedInvoiceState();
    setSourceStatus("Σφάλμα ανάγνωσης του τοπικού αρχείου XML.", "error");
  };
  reader.readAsText(file, "utf-8");
}

// ---------------------------------------------------------------------------
// Custom DOCX Template Handling
// ---------------------------------------------------------------------------
async function loadActiveTemplateBuffer() {
  if (state.customTemplate && state.customTemplate.base64) {
    return base64ToUint8Array(state.customTemplate.base64);
  }
  const url = chrome.runtime.getURL("assets/paralavi.docx");
  const resp = await fetch(url);
  if (!resp.ok) {
    throw new Error(`Αποτυχία φόρτωσης προεπιλεγμένου υποδείγματος (HTTP ${resp.status}).`);
  }
  return new Uint8Array(await resp.arrayBuffer());
}

function handleCustomTemplateFile(file) {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith(".docx")) {
    setGenerateFeedback("Επιλέξτε έγκυρο αρχείο Word (.docx).", "error");
    return;
  }
  if (file.size > 6 * 1024 * 1024) {
    setGenerateFeedback("Το υπόδειγμα .docx είναι πολύ μεγάλο (μέγιστο 6 MB).", "error");
    return;
  }

  const reader = new FileReader();
  reader.onload = async () => {
    try {
      const buffer = reader.result;
      // Validate ZIP & word/document.xml before storing
      const zip = new PizZip(buffer);
      if (!zip.file("word/document.xml")) {
        throw new Error("Το αρχείο δεν είναι έγκυρο υπόδειγμα .docx (λείπει το word/document.xml).");
      }

      const tplData = {
        name: file.name,
        base64: arrayBufferToBase64(buffer),
      };
      await chrome.storage.local.set({ [STORAGE_KEYS.CUSTOM_TEMPLATE]: tplData });
      state.customTemplate = tplData;
      renderTemplateStatus();
      setGenerateFeedback(`Αποθηκεύτηκε το προσαρμοσμένο υπόδειγμα «${file.name}».`, "success");
    } catch (err) {
      setGenerateFeedback((err && err.message) || "Μη έγκυρο αρχείο .docx.", "error");
    }
  };
  reader.readAsArrayBuffer(file);
}

async function downloadActiveTemplate() {
  els.btnDownloadTemplate.disabled = true;
  setGenerateFeedback("");
  try {
    const isCustom = Boolean(state.customTemplate && state.customTemplate.base64);
    const filename = isCustom ? state.customTemplate.name || "paralavi.docx" : "paralavi.docx";
    let base64;
    if (isCustom) {
      base64 = state.customTemplate.base64;
    } else {
      const url = chrome.runtime.getURL("assets/paralavi.docx");
      const resp = await fetch(url);
      if (!resp.ok) {
        throw new Error(`Αποτυχία φόρτωσης προεπιλεγμένου υποδείγματος (HTTP ${resp.status}).`);
      }
      base64 = arrayBufferToBase64(await resp.arrayBuffer());
    }

    const dlResp = await chrome.runtime.sendMessage({
      type: "DOWNLOAD_DOCX",
      base64,
      filename,
    });

    if (!dlResp || !dlResp.ok) {
      const dataUrl =
        "data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64," +
        base64;
      await chrome.downloads.download({
        url: dataUrl,
        filename,
        conflictAction: "uniquify",
        saveAs: false,
      });
    }

    setGenerateFeedback(`Αποθηκεύτηκε το υπόδειγμα: ${filename}`, "success");
  } catch (err) {
    console.error("Template download error:", err);
    setGenerateFeedback(
      `Σφάλμα λήψης υποδείγματος: ${(err && err.message) || err}`,
      "error"
    );
  } finally {
    els.btnDownloadTemplate.disabled = false;
  }
}

// ---------------------------------------------------------------------------
// Generate & Download DOCX
// ---------------------------------------------------------------------------
async function generateAndDownloadDocx() {
  if (!state.invoice) return;

  els.btnGenerate.disabled = true;
  setGenerateFeedback("");

  try {
    const profile = getProfileFromInputs();
    const explicitType = profile.selectedType === "auto" ? null : profile.selectedType;
    const actOverride = els.manualActType.value === "auto" ? "" : els.manualActType.value;
    const manualTitleVal = els.manualTitle.value.trim();
    const manualNumVal = els.manualContractNum.value.trim();

    // Persist manually entered/edited contract metadata per ADAM (SYMV/AWRD) to avoid future KIMDIS hits
    if (state.invoice.adam && (manualTitleVal || manualNumVal)) {
      const prevTitle = (state.contract && state.contract.title) || "";
      const prevNum = (state.contract && state.contract.contractNumber) || "";
      if (!state.contract || manualTitleVal !== prevTitle || manualNumVal !== prevNum) {
        const mappedType =
          explicitType === "promitheia"
            ? "Προμήθειες"
            : explicitType === "ypiresia"
              ? "Υπηρεσίες"
              : (state.contract && state.contract.contractType) || "";
        try {
          const saveResp = await chrome.runtime.sendMessage({
            type: "SAVE_CONTRACT_CACHE",
            adam: state.invoice.adam,
            contract: {
              title: manualTitleVal,
              contractNumber: manualNumVal,
              contractType: mappedType,
            },
          });
          if (saveResp && saveResp.ok && saveResp.contract) {
            state.contract = saveResp.contract;
            state.kimdisStatus = "found";
            state.kimdisFromCache = true;
            renderPreviewAndWarnings();
          }
        } catch (_cacheErr) {
          // Non-fatal
        }
      }
    }

    const { context, warnings: ctxWarnings } = UBLParser.buildCertificateContext(state.invoice, {
      invoiceType: explicitType,
      contract: state.contract,
      titleOverride: manualTitleVal,
      contractNumberOverride: manualNumVal,
      actTypeOverride: actOverride,
      directorate: profile,
    });

    const templateBytes = await loadActiveTemplateBuffer();
    const { data: base64Docx, filename, warnings: renderWarnings } =
      DocxGenerator.generateCertificateDocx(templateBytes, context, {
        outputType: "base64",
      });

    // Trigger reliable download via background worker (survives popup close)
    const dlResp = await chrome.runtime.sendMessage({
      type: "DOWNLOAD_DOCX",
      base64: base64Docx,
      filename,
    });

    if (!dlResp || !dlResp.ok) {
      // Fallback directly in popup context
      const dataUrl =
        "data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64," +
        base64Docx;
      await chrome.downloads.download({
        url: dataUrl,
        filename,
        conflictAction: "uniquify",
        saveAs: false,
      });
    }

    const allWarnings = [...ctxWarnings, ...renderWarnings];
    if (allWarnings.length > 0) {
      setGenerateFeedback(
        `Δημιουργήθηκε το «${filename}» (με επισημάνσεις: ${allWarnings[0]})`,
        "warn"
      );
    } else {
      setGenerateFeedback(`Δημιουργήθηκε και αποθηκεύτηκε: ${filename}`, "success");
    }
  } catch (err) {
    console.error("DOCX generation error:", err);
    setGenerateFeedback(
      `Σφάλμα δημιουργίας .docx: ${(err && err.message) || err}`,
      "error"
    );
  } finally {
    els.btnGenerate.disabled = !state.invoice;
  }
}

// ---------------------------------------------------------------------------
// Event Wiring
// ---------------------------------------------------------------------------
function bindEvents() {
  els.btnReadTab.addEventListener("click", () => readUblFromActiveTab({ silent: false }));

  // Drag & Drop + File Picker
  els.dropZone.addEventListener("click", () => els.xmlFileInput.click());
  els.dropZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      els.xmlFileInput.click();
    }
  });

  els.xmlFileInput.addEventListener("change", (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) readLocalXmlFile(file);
    e.target.value = "";
  });

  ["dragenter", "dragover"].forEach((evt) => {
    els.dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      els.dropZone.classList.add("drag-over");
    });
  });

  ["dragleave", "drop"].forEach((evt) => {
    els.dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      els.dropZone.classList.remove("drag-over");
    });
  });

  els.dropZone.addEventListener("drop", (e) => {
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) readLocalXmlFile(file);
  });

  // KIMDIS Retry & Manual Panel Toggle
  els.btnRetryKimdis.addEventListener("click", () => {
    if (state.invoice && state.invoice.adam && state.retryCooldownSec <= 0) {
      lookupKimdis(state.invoice.adam, { forceRefresh: true });
    }
  });

  els.btnToggleManual.addEventListener("click", () => {
    state.manualOpen = !state.manualOpen;
    renderPreviewAndWarnings();
  });

  // Sync manual kind select <-> Section 2 radio buttons
  els.manualKindSelect.addEventListener("change", () => {
    setSelectedInvoiceType(els.manualKindSelect.value);
    scheduleSaveProfile();
    renderPreviewAndWarnings();
  });

  for (const radio of els.typeRadios) {
    radio.addEventListener("change", () => {
      els.manualKindSelect.value = getSelectedInvoiceType();
      scheduleSaveProfile();
      renderPreviewAndWarnings();
    });
  }

  // Auto-save profile fields
  [
    els.directorateName,
    els.directorName,
    els.directorEmail,
    els.directorPhone,
    els.supervisorName,
    els.supervisorEmail,
    els.supervisorPhone,
  ].forEach((input) => {
    input.addEventListener("input", scheduleSaveProfile);
  });

  // Custom template controls
  els.btnDownloadTemplate.addEventListener("click", downloadActiveTemplate);

  els.docxTemplateInput.addEventListener("change", (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) handleCustomTemplateFile(file);
    e.target.value = "";
  });

  els.btnResetTemplate.addEventListener("click", async () => {
    await chrome.storage.local.remove(STORAGE_KEYS.CUSTOM_TEMPLATE);
    state.customTemplate = null;
    renderTemplateStatus();
    setGenerateFeedback("Επαναφέρθηκε το προεπιλεγμένο υπόδειγμα paralavi.docx.", "success");
  });

  // Generate button
  els.btnGenerate.addEventListener("click", generateAndDownloadDocx);
}

// ---------------------------------------------------------------------------
// Init
// ---------------------------------------------------------------------------
document.addEventListener("DOMContentLoaded", async () => {
  bindEvents();
  await loadSavedSettings();
  renderPreviewAndWarnings();
  // Automatically probe the active tab silently on popup open
  await readUblFromActiveTab({ silent: true });
});
