/**
 * Client-Side DOCX Acceptance Certificate Generator
 * Pure JavaScript using PizZip + DOMParser + XMLSerializer (MV3 CSP compliant).
 * Ported from generate_certificates.py (run-safe placeholder replacement,
 * styled OOXML invoice table, and Page 2 trimming preserving <w:sectPr>).
 */
(function (root, factory) {
  const api = factory(root.UBLParser || (typeof require !== "undefined" ? require("./ubl_parser.js") : null));
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  }
  root.DocxGenerator = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function (UBL) {
  "use strict";

  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const XML_NS = "http://www.w3.org/XML/1998/namespace";

  // Usable A4 width in paralavi.docx is 14.33 cm (8126 dxa).
  // Exact column widths from generate_certificates.py: [1.0, 6.4, 1.5, 1.9, 1.4, 2.1] cm = 14.30 cm
  const COL_WIDTHS_DXA = [567, 3628, 850, 1077, 794, 1191];
  const TOTAL_TABLE_WIDTH_DXA = COL_WIDTHS_DXA.reduce((a, b) => a + b, 0); // 8107
  const MERGED_LEFT_WIDTH_DXA = COL_WIDTHS_DXA.slice(0, 5).reduce((a, b) => a + b, 0); // 6916

  const TABLE_HEADERS = [
    "Α/Α",
    "Περιγραφή Είδους",
    "Ποσότητα",
    "Καθαρή Τιμή",
    "ΦΠΑ",
    "Καθαρό Ποσό",
  ];
  const COL_ALIGNMENTS = ["center", "left", "center", "right", "center", "right"];

  // -------------------------------------------------------------------------
  // XML Helpers
  // -------------------------------------------------------------------------
  function localNameOf(node) {
    if (!node || node.nodeType !== 1) return "";
    return node.localName || (node.nodeName ? node.nodeName.split(":").pop() : "");
  }

  function isWTag(node, name) {
    return node && node.nodeType === 1 && localNameOf(node) === name;
  }

  function getAttrW(el, name) {
    if (!el) return null;
    if (el.getAttributeNS) {
      const v = el.getAttributeNS(W_NS, name);
      if (v !== null && v !== "") return v;
    }
    return el.getAttribute(`w:${name}`) || el.getAttribute(name);
  }

  function createW(xmlDoc, tagName, attrs = {}) {
    const el = xmlDoc.createElementNS(W_NS, `w:${tagName}`);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === "xml:space") {
        el.setAttributeNS(XML_NS, "xml:space", String(v));
      } else {
        el.setAttributeNS(W_NS, `w:${k}`, String(v));
      }
    }
    return el;
  }

  function setSpacePreserve(tEl) {
    if (!tEl) return;
    if (tEl.setAttributeNS) {
      tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
    } else {
      tEl.setAttribute("xml:space", "preserve");
    }
  }

  /**
   * Return direct/owned <w:t> nodes of a paragraph (excluding any <w:t> inside
   * nested paragraphs such as embedded textboxes).
   */
  function getParagraphTextNodes(pEl) {
    const result = [];
    function walk(node) {
      if (!node || !node.childNodes) return;
      for (let i = 0; i < node.childNodes.length; i++) {
        const child = node.childNodes[i];
        if (child.nodeType !== 1) continue;
        const ln = localNameOf(child);
        if (ln === "p") continue; // skip nested paragraphs
        if (ln === "t") {
          result.push(child);
        } else {
          walk(child);
        }
      }
    }
    walk(pEl);
    return result;
  }

  function getParagraphText(pEl) {
    return getParagraphTextNodes(pEl)
      .map((t) => t.textContent || "")
      .join("");
  }

  function getAllParagraphs(xmlDoc) {
    const list = xmlDoc.getElementsByTagNameNS
      ? xmlDoc.getElementsByTagNameNS(W_NS, "p")
      : xmlDoc.getElementsByTagName("w:p");
    return Array.from(list);
  }

  // -------------------------------------------------------------------------
  // Run-Safe Paragraph Replacement
  // -------------------------------------------------------------------------
  function escapeRegExp(str) {
    return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  function expandRegexReplacement(match, template) {
    if (typeof template === "function") {
      return template(match);
    }
    return String(template).replace(/\$(\$|&|\d+)/g, (token, ref) => {
      if (ref === "$") return "$";
      if (ref === "&") return match[0];
      const idx = parseInt(ref, 10);
      return match[idx] !== undefined ? match[idx] : "";
    });
  }

  /**
   * Replace matches across split Word <w:r>/<w:t> runs without losing run formatting.
   * Mirrors `replace_in_paragraph_preserving_runs` from generate_certificates.py.
   */
  function replaceInParagraphPreservingRuns(pEl, pattern, replacement, isRegex = false) {
    const tNodes = getParagraphTextNodes(pEl);
    if (tNodes.length === 0) return 0;

    const fullText = tNodes.map((t) => t.textContent || "").join("");
    if (!fullText) return 0;

    const regex = isRegex
      ? new RegExp(pattern.source, pattern.flags.includes("g") ? pattern.flags : `${pattern.flags}g`)
      : new RegExp(escapeRegExp(pattern), "g");

    const matches = [];
    let m;
    while ((m = regex.exec(fullText)) !== null) {
      if (m[0].length === 0) {
        regex.lastIndex += 1;
        continue;
      }
      matches.push(m);
    }
    if (matches.length === 0) return 0;

    // Apply right-to-left so earlier indices stay valid
    for (let mi = matches.length - 1; mi >= 0; mi--) {
      const match = matches[mi];
      const start = match.index;
      const end = start + match[0].length;
      const repText = isRegex ? expandRegexReplacement(match, replacement) : String(replacement);

      // Build boundary map over current <w:t> contents
      const boundaries = [];
      let pos = 0;
      for (let i = 0; i < tNodes.length; i++) {
        const len = (tNodes[i].textContent || "").length;
        boundaries.push({ idx: i, rStart: pos, rEnd: pos + len });
        pos += len;
      }

      let startNodeIdx = -1;
      let startOffset = 0;
      let endNodeIdx = -1;
      let endOffset = 0;

      for (const b of boundaries) {
        if (startNodeIdx === -1 && b.rStart <= start && start < b.rEnd) {
          startNodeIdx = b.idx;
          startOffset = start - b.rStart;
        }
        if (b.rStart < end && end <= b.rEnd) {
          endNodeIdx = b.idx;
          endOffset = end - b.rStart;
          break;
        }
      }

      if (startNodeIdx === -1 || endNodeIdx === -1) continue;

      if (startNodeIdx === endNodeIdx) {
        const txt = tNodes[startNodeIdx].textContent || "";
        tNodes[startNodeIdx].textContent =
          txt.slice(0, startOffset) + repText + txt.slice(endOffset);
        setSpacePreserve(tNodes[startNodeIdx]);
      } else {
        const startTxt = tNodes[startNodeIdx].textContent || "";
        const endTxt = tNodes[endNodeIdx].textContent || "";
        tNodes[startNodeIdx].textContent = startTxt.slice(0, startOffset) + repText;
        setSpacePreserve(tNodes[startNodeIdx]);
        for (let mid = startNodeIdx + 1; mid < endNodeIdx; mid++) {
          tNodes[mid].textContent = "";
        }
        tNodes[endNodeIdx].textContent = endTxt.slice(endOffset);
        setSpacePreserve(tNodes[endNodeIdx]);
      }
    }

    return matches.length;
  }

  // -------------------------------------------------------------------------
  // Page 2 Trimming (Preserving <w:sectPr>)
  // -------------------------------------------------------------------------
  function hasExplicitPageBreak(el) {
    if (!el || el.nodeType !== 1) return false;
    const brs = el.getElementsByTagNameNS
      ? el.getElementsByTagNameNS(W_NS, "br")
      : el.getElementsByTagName("w:br");
    for (let i = 0; i < brs.length; i++) {
      if (getAttrW(brs[i], "type") === "page") {
        return true;
      }
    }
    // Check direct <w:pPr>/<w:pageBreakBefore>
    for (let i = 0; i < el.childNodes.length; i++) {
      const ch = el.childNodes[i];
      if (isWTag(ch, "pPr")) {
        for (let j = 0; j < ch.childNodes.length; j++) {
          if (isWTag(ch.childNodes[j], "pageBreakBefore")) {
            return true;
          }
        }
      }
    }
    return false;
  }

  function isEmptyParagraphElement(el) {
    if (!isWTag(el, "p")) return false;
    const drawings = el.getElementsByTagNameNS
      ? el.getElementsByTagNameNS(W_NS, "drawing")
      : el.getElementsByTagName("w:drawing");
    if (drawings.length > 0) return false;
    const picts = el.getElementsByTagNameNS
      ? el.getElementsByTagNameNS(W_NS, "pict")
      : el.getElementsByTagName("w:pict");
    if (picts.length > 0) return false;
    return !getParagraphText(el).trim();
  }

  /**
   * Remove the first explicit page break and all following Page 2 elements from <w:body>,
   * strictly preserving the final <w:sectPr> and stripping trailing empty paragraphs.
   */
  function trimAfterPageBreak(xmlDoc) {
    const bodies = xmlDoc.getElementsByTagNameNS
      ? xmlDoc.getElementsByTagNameNS(W_NS, "body")
      : xmlDoc.getElementsByTagName("w:body");
    if (!bodies || bodies.length === 0) return false;
    const body = bodies[0];

    const children = Array.from(body.childNodes).filter((n) => n.nodeType === 1);
    let breakIdx = -1;
    for (let i = 0; i < children.length; i++) {
      if (isWTag(children[i], "sectPr")) continue;
      if (hasExplicitPageBreak(children[i])) {
        breakIdx = i;
        break;
      }
    }
    if (breakIdx === -1) return false;

    const breakEl = children[breakIdx];
    let hasTextBeforeBreak = false;

    if (isWTag(breakEl, "p")) {
      const pChildren = Array.from(breakEl.childNodes).filter((n) => n.nodeType === 1);
      let runBreakPos = -1;
      for (let rIdx = 0; rIdx < pChildren.length; rIdx++) {
        const sub = pChildren[rIdx];
        const brs = sub.getElementsByTagNameNS
          ? sub.getElementsByTagNameNS(W_NS, "br")
          : sub.getElementsByTagName("w:br");
        for (let b = 0; b < brs.length; b++) {
          if (getAttrW(brs[b], "type") === "page") {
            runBreakPos = rIdx;
            break;
          }
        }
        if (runBreakPos !== -1) break;
      }

      if (runBreakPos !== -1) {
        let priorText = "";
        for (let k = 0; k < runBreakPos; k++) {
          const ts = pChildren[k].getElementsByTagNameNS
            ? pChildren[k].getElementsByTagNameNS(W_NS, "t")
            : pChildren[k].getElementsByTagName("w:t");
          for (let ti = 0; ti < ts.length; ti++) {
            priorText += ts[ti].textContent || "";
          }
        }
        if (priorText.trim()) {
          hasTextBeforeBreak = true;
          for (let k = runBreakPos; k < pChildren.length; k++) {
            breakEl.removeChild(pChildren[k]);
          }
        }
      }
    }

    const removeFrom = hasTextBeforeBreak ? breakIdx + 1 : breakIdx;
    for (let i = removeFrom; i < children.length; i++) {
      if (isWTag(children[i], "sectPr")) continue;
      body.removeChild(children[i]);
    }

    // Strip trailing empty paragraphs directly before <w:sectPr>
    const remaining = Array.from(body.childNodes).filter((n) => n.nodeType === 1);
    let sectIdx = remaining.findIndex((el) => isWTag(el, "sectPr"));
    if (sectIdx === -1) sectIdx = remaining.length;

    for (let i = sectIdx - 1; i >= 0; i--) {
      if (isEmptyParagraphElement(remaining[i])) {
        body.removeChild(remaining[i]);
      } else {
        break;
      }
    }

    return true;
  }

  // -------------------------------------------------------------------------
  // Styled OOXML Invoice Table Builder
  // -------------------------------------------------------------------------
  function buildCell(xmlDoc, text, opts = {}) {
    const {
      widthDxa = 1000,
      gridSpan = 1,
      shading = null,
      bold = false,
      fontSizeHalfPt = 18, // 9pt = 18 half-points
      align = "left",
    } = opts;

    const tc = createW(xmlDoc, "tc");
    const tcPr = createW(xmlDoc, "tcPr");

    tcPr.appendChild(createW(xmlDoc, "tcW", { w: widthDxa, type: "dxa" }));
    if (gridSpan > 1) {
      tcPr.appendChild(createW(xmlDoc, "gridSpan", { val: gridSpan }));
    }
    if (shading) {
      tcPr.appendChild(createW(xmlDoc, "shd", { val: "clear", color: "auto", fill: shading }));
    }

    const tcMar = createW(xmlDoc, "tcMar");
    tcMar.appendChild(createW(xmlDoc, "top", { w: 60, type: "dxa" }));
    tcMar.appendChild(createW(xmlDoc, "left", { w: 90, type: "dxa" }));
    tcMar.appendChild(createW(xmlDoc, "bottom", { w: 60, type: "dxa" }));
    tcMar.appendChild(createW(xmlDoc, "right", { w: 90, type: "dxa" }));
    tcPr.appendChild(tcMar);

    tcPr.appendChild(createW(xmlDoc, "vAlign", { val: "center" }));
    tc.appendChild(tcPr);

    const p = createW(xmlDoc, "p");
    const pPr = createW(xmlDoc, "pPr");
    pPr.appendChild(
      createW(xmlDoc, "spacing", {
        before: 20, // 1pt
        after: 20,  // 1pt
        line: 252,  // 1.05x
        lineRule: "auto",
      })
    );
    pPr.appendChild(createW(xmlDoc, "jc", { val: align }));
    p.appendChild(pPr);

    const r = createW(xmlDoc, "r");
    const rPr = createW(xmlDoc, "rPr");
    rPr.appendChild(
      createW(xmlDoc, "rFonts", {
        ascii: "Calibri",
        hAnsi: "Calibri",
        cs: "Calibri",
      })
    );
    if (bold) {
      rPr.appendChild(createW(xmlDoc, "b"));
      rPr.appendChild(createW(xmlDoc, "bCs"));
    }
    rPr.appendChild(createW(xmlDoc, "sz", { val: fontSizeHalfPt }));
    rPr.appendChild(createW(xmlDoc, "szCs", { val: fontSizeHalfPt }));
    r.appendChild(rPr);

    const t = createW(xmlDoc, "t");
    setSpacePreserve(t);
    t.textContent = text == null ? "" : String(text);
    r.appendChild(t);

    p.appendChild(r);
    tc.appendChild(p);
    return tc;
  }

  function buildInvoiceTableElement(xmlDoc, invoice) {
    const tbl = createW(xmlDoc, "tbl");

    // Table properties
    const tblPr = createW(xmlDoc, "tblPr");
    tblPr.appendChild(createW(xmlDoc, "tblW", { w: TOTAL_TABLE_WIDTH_DXA, type: "dxa" }));
    tblPr.appendChild(createW(xmlDoc, "jc", { val: "center" }));

    const tblBorders = createW(xmlDoc, "tblBorders");
    for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
      tblBorders.appendChild(
        createW(xmlDoc, side, {
          val: "single",
          sz: 4,
          space: 0,
          color: "8C8C8C",
        })
      );
    }
    tblPr.appendChild(tblBorders);
    tblPr.appendChild(createW(xmlDoc, "tblLayout", { type: "fixed" }));
    tbl.appendChild(tblPr);

    // Table grid
    const tblGrid = createW(xmlDoc, "tblGrid");
    for (const w of COL_WIDTHS_DXA) {
      tblGrid.appendChild(createW(xmlDoc, "gridCol", { w }));
    }
    tbl.appendChild(tblGrid);

    // Header row
    const hdrTr = createW(xmlDoc, "tr");
    const hdrTrPr = createW(xmlDoc, "trPr");
    hdrTrPr.appendChild(createW(xmlDoc, "tblHeader"));
    hdrTrPr.appendChild(createW(xmlDoc, "cantSplit"));
    hdrTr.appendChild(hdrTrPr);

    TABLE_HEADERS.forEach((label, idx) => {
      hdrTr.appendChild(
        buildCell(xmlDoc, label, {
          widthDxa: COL_WIDTHS_DXA[idx],
          shading: "E8ECF1",
          bold: true,
          fontSizeHalfPt: 18,
          align: COL_ALIGNMENTS[idx],
        })
      );
    });
    tbl.appendChild(hdrTr);

    // Line item rows
    const items = (invoice && invoice.items) || [];
    const currency = (invoice && invoice.currency) || "EUR";

    if (items.length > 0) {
      items.forEach((item, rIdx) => {
        const tr = createW(xmlDoc, "tr");
        const trPr = createW(xmlDoc, "trPr");
        trPr.appendChild(createW(xmlDoc, "cantSplit"));
        tr.appendChild(trPr);

        const rowValues = [
          item.aa || String(rIdx + 1),
          item.name || "-",
          item.quantity ? String(item.quantity) : "-",
          item.unitPrice !== null && item.unitPrice !== undefined
            ? UBL.formatGreekCurrency(item.unitPrice, currency)
            : item.unitPriceRaw || "-",
          item.vatRate || item.vatCategory || "-",
          item.netAmount !== null && item.netAmount !== undefined
            ? UBL.formatGreekCurrency(item.netAmount, currency)
            : item.netAmountRaw || "-",
        ];

        rowValues.forEach((val, cIdx) => {
          tr.appendChild(
            buildCell(xmlDoc, val, {
              widthDxa: COL_WIDTHS_DXA[cIdx],
              bold: false,
              fontSizeHalfPt: 18,
              align: COL_ALIGNMENTS[cIdx],
            })
          );
        });
        tbl.appendChild(tr);
      });
    } else {
      const tr = createW(xmlDoc, "tr");
      const trPr = createW(xmlDoc, "trPr");
      trPr.appendChild(createW(xmlDoc, "cantSplit"));
      tr.appendChild(trPr);
      tr.appendChild(
        buildCell(xmlDoc, "Δεν βρέθηκαν γραμμές ειδών στο ηλεκτρονικό τιμολόγιο.", {
          widthDxa: TOTAL_TABLE_WIDTH_DXA,
          gridSpan: 6,
          bold: false,
          fontSizeHalfPt: 18,
          align: "center",
        })
      );
      tbl.appendChild(tr);
    }

    // Summary rows
    const summaryRows = [
      ["Συνολικό Καθαρό Ποσό", UBL.formatGreekCurrency(invoice.netAmount, currency), false],
      ["ΦΠΑ", UBL.formatGreekCurrency(invoice.vatAmount, currency), false],
      [
        "Συνολικό Ποσό συμπ. ΦΠΑ",
        UBL.formatGreekCurrency(invoice.totalAmount, currency),
        true,
      ],
    ];

    for (const [label, valueStr, isGrandTotal] of summaryRows) {
      const tr = createW(xmlDoc, "tr");
      const trPr = createW(xmlDoc, "trPr");
      trPr.appendChild(createW(xmlDoc, "cantSplit"));
      tr.appendChild(trPr);

      const fontSizeHalfPt = isGrandTotal ? 19 : 18; // 9.5pt vs 9pt

      tr.appendChild(
        buildCell(xmlDoc, label, {
          widthDxa: MERGED_LEFT_WIDTH_DXA,
          gridSpan: 5,
          bold: true,
          fontSizeHalfPt,
          align: "right",
        })
      );
      tr.appendChild(
        buildCell(xmlDoc, valueStr, {
          widthDxa: COL_WIDTHS_DXA[5],
          gridSpan: 1,
          bold: true,
          fontSizeHalfPt,
          align: "right",
        })
      );
      tbl.appendChild(tr);
    }

    return tbl;
  }

  // -------------------------------------------------------------------------
  // Main DOCX Renderer
  // -------------------------------------------------------------------------
  function processXmlPart(xmlDoc, ctx, options = {}) {
    const { isMainDocument = false } = options;
    const renderWarnings = [];

    if (isMainDocument && ctx.invoiceType === "promitheia") {
      const trimmed = trimAfterPageBreak(xmlDoc);
      if (!trimmed) {
        renderWarnings.push(
          "Δεν βρέθηκε αλλαγή σελίδας (page break) στο υπόδειγμα κατά την αποκοπή για προμήθεια."
        );
      }
    }

    const profile = ctx.directorate || {};
    const dirNameRaw = UBL.cleanWhitespace(profile.directorateName);
    const dirNameNoPrefix = UBL.cleanDirectorateForPrefix(dirNameRaw);
    const directorName = UBL.cleanWhitespace(profile.directorName);
    const directorEmail = UBL.cleanWhitespace(profile.directorEmail);
    const directorPhone = UBL.cleanWhitespace(profile.directorPhone);

    const isYpiresia = ctx.invoiceType === "ypiresia";
    const supervisorName = isYpiresia ? UBL.cleanWhitespace(profile.supervisorName) : "";
    const supervisorEmail = isYpiresia ? UBL.cleanWhitespace(profile.supervisorEmail) : "";
    const supervisorPhone = isYpiresia ? UBL.cleanWhitespace(profile.supervisorPhone) : "";

    const buyerNameRaw = UBL.cleanWhitespace(ctx.invoice && ctx.invoice.buyerName);
    const buyerStartsWithDimos = UBL.stripAccents(buyerNameRaw).startsWith("δημος ");
    const municipalityNoPrefix = UBL.cleanMunicipalityForPrefix(buyerNameRaw);
    const municipalityValue = municipalityNoPrefix || buyerNameRaw || "ΑΡΤΑΙΩΝ";
    const municipalityAddress = UBL.cleanWhitespace(ctx.invoice && ctx.invoice.buyerAddress);
    const municipalityPc = UBL.cleanWhitespace(ctx.invoice && ctx.invoice.buyerPostalCode);
    const municipalityCity = UBL.cleanWhitespace(ctx.invoice && ctx.invoice.buyerCity);
    const municipalityPcCity = [municipalityPc, municipalityCity].filter(Boolean).join(", ");

    const rawDisplayInvNum =
      UBL.formatDisplayInvoiceNumber(ctx.invoice && ctx.invoice.invoiceNumber) ||
      UBL.BLANK_FILL_LINE;
    const displayInvNum = rawDisplayInvNum.replace(
      /^(.+?)[/-](\d{1,2})\/(\d{1,2})\/(\d{4})$/,
      (_, prefix, d, mo, y) => `${prefix}/${d.padStart(2, "0")}-${mo.padStart(2, "0")}-${y}`
    );
    const invoiceDateDashed = String(ctx.issueDate || "").replace(
      /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/,
      "$1-$2-$3"
    );

    const supervisorBodyName = supervisorName || UBL.BLANK_FILL_LINE;
    const supervisorClause = isYpiresia
      ? `και σύμφωνα με τη βεβαίωση του επιβλέποντα της υπηρεσίας ${supervisorBodyName} που επισυνάπτεται, `
      : "";

    // Contextual regex replacements executed BEFORE literal replacements
    const contextualReplacements = [];

    if (!isYpiresia) {
      // Cleanly strip literal supervisor clause on Page 1 for promitheia
      contextualReplacements.push([
        /\s*και σύμφωνα με τη βεβαίωση του επιβλέποντα της υπηρεσίας\s*(?:\{\{SUPERVISOR_NAME\}\}|[^\n,]*?)\s*που επισυνάπτεται,\s*/g,
        ", ",
      ]);
    }

    // Deduplicate leading 'ΔΙΕΥΘΥΝΣΗ'/'ΔΙΕΥΘΥΝΣΗΣ' when template already has it
    contextualReplacements.push([
      /(ΔΙΕΥΘΥΝΣΗΣ?\s+)\{\{DIRECTORATE_NAME\}\}/g,
      (m) => `${m[1]}${dirNameNoPrefix}`,
    ]);

    // Deduplicate 'ΔΗΜΟΣ {{MUNICIPALITY}}'
    contextualReplacements.push([
      /(ΔΗΜΟΣ\s+)\{\{MUNICIPALITY\}\}/g,
      (m) => {
        if (buyerStartsWithDimos) return `${m[1]}${municipalityNoPrefix}`;
        if (buyerNameRaw) return buyerNameRaw;
        return `${m[1]}ΑΡΤΑΙΩΝ`;
      },
    ]);

    // Handle 'του Δήμου {{MUNICIPALITY}}' for municipalities and non-municipality buyers
    contextualReplacements.push([
      /(του\s+Δήμου\s+)\{\{MUNICIPALITY\}\}/g,
      (m) => {
        if (buyerStartsWithDimos) return `${m[1]}${municipalityNoPrefix}`;
        if (buyerNameRaw) return `του φορέα ${buyerNameRaw}`;
        return `${m[1]}Αρταίων`;
      },
    ]);

    // Omit leading comma if {{MUNICIPALITY_CITY}} is empty before ", {{INVOICE_DATE}}"
    contextualReplacements.push([
      /\{\{MUNICIPALITY_CITY\}\},\s*(?=\{\{INVOICE_DATE\}\})/g,
      () => (municipalityCity ? `${municipalityCity}, ` : ""),
    ]);

    // Format {{INVOICE_NUMBER}}/{{INVOICE_DATE}} as xx/dd-mm-yyyy (dashes in date)
    contextualReplacements.push([
      /\{\{INVOICE_NUMBER\}\}\s*\/\s*\{\{INVOICE_DATE\}\}/g,
      () =>
        invoiceDateDashed && displayInvNum.endsWith(`/${invoiceDateDashed}`)
          ? displayInvNum
          : `${displayInvNum}/${invoiceDateDashed}`,
    ]);

    // Grammatical case of {{ACT_TYPE}}
    contextualReplacements.push([
      /(της με αριθμ\.\s*[^\n]*?\s+)\{\{ACT_TYPE\}\}/g,
      (m) => `${m[1]}${ctx.actGen}`,
    ]);
    contextualReplacements.push([
      /(στη)ν?(\s+)\{\{ACT_TYPE\}\}/g,
      (m) => `${m[1]}${ctx.actAcc.startsWith("α") ? "ν" : ""}${m[2]}${ctx.actAcc}`,
    ]);

    if (isYpiresia) {
      contextualReplacements.push([
        /(επιβλέποντα της υπηρεσίας\s+)\{\{SUPERVISOR_NAME\}\}/g,
        (m) => `${m[1]}${supervisorBodyName}`,
      ]);
    }

    const literalReplacements = [
      ["{{SUPERVISOR_CLAUSE}}", supervisorClause],
      ["{{MUNICIPALITY}}", municipalityValue],
      ["{{MUNICIPALITY_ADDRESS}}", municipalityAddress],
      ["{{MUNICIPALITY_PC, MUNICIPALITY_CITY}}", municipalityPcCity],
      ["{{MUNICIPALITY_PC}}", municipalityPc],
      ["{{MUNICIPALITY_CITY}}", municipalityCity],
      ["{{DIRECTORATE_NAME}}", dirNameRaw],
      ["{{DIRECTOR_NAME}}", directorName],
      ["{{DIRECTOR_EMAIL}}", directorEmail],
      ["{{DIRECTOR_PHONE}}", directorPhone],
      ["{{SUPERVISOR_NAME}}", supervisorName],
      ["{{SUPERVISOR_EMAIL}}", supervisorEmail],
      ["{{SUPERVISOR_PHONE}}", supervisorPhone],
      ["{{INVOICE_DATE}}", ctx.issueDate],
      ["{{INVOICE_NUMBER}}", displayInvNum],
      ["{{CONTRACT_TYPE}}", ctx.kindAcc],
      ["{{ACT_TYPE_GEN}}", ctx.actGen],
      ["{{ACT_TYPE}}", ctx.actAcc],
      ["{{TENDER_TITLE}}", ctx.title],
      ["{{TENDER_NUM}}", ctx.contractNumber],
      ["{{ADAM}}", ctx.adam],
      ["{{CORP_NAME}}", ctx.supplierName],
    ];

    const tablePlaceholderParagraphs = [];
    const paragraphs = getAllParagraphs(xmlDoc);

    for (const p of paragraphs) {
      let text = getParagraphText(p);
      if (!text) continue;

      if (text.includes("{{PRODUCTS}}")) {
        tablePlaceholderParagraphs.push(p);
        continue;
      }

      if (text.includes("{{") || text.includes("επιβλέποντα της υπηρεσίας")) {
        for (const [pattern, repl] of contextualReplacements) {
          replaceInParagraphPreservingRuns(p, pattern, repl, true);
        }
      }

      text = getParagraphText(p);
      for (const [target, value] of literalReplacements) {
        if (text.includes(target)) {
          replaceInParagraphPreservingRuns(p, target, value, false);
          text = getParagraphText(p);
        }
      }
    }

    // Replace {{PRODUCTS}} paragraphs with freshly constructed styled <w:tbl>
    for (const placeholderP of tablePlaceholderParagraphs) {
      const parent = placeholderP.parentNode;
      if (!parent) continue;
      const tblEl = buildInvoiceTableElement(xmlDoc, ctx.invoice);
      parent.insertBefore(tblEl, placeholderP);
      parent.removeChild(placeholderP);
    }

    return renderWarnings;
  }

  /**
   * Generate a populated .docx file from a template ArrayBuffer / Uint8Array.
   *
   * @param {ArrayBuffer|Uint8Array} templateBuffer - Raw bytes of the .docx template.
   * @param {object} ctx - CertificateContext from UBLParser.buildCertificateContext.
   * @param {object} [deps] - Optional DI overrides { PizZip, DOMParser, XMLSerializer, outputType }.
   * @returns {{ data: Blob|Uint8Array|string, filename: string, warnings: string[] }}
   */
  function generateCertificateDocx(templateBuffer, ctx, deps = {}) {
    const PizZipCtor = deps.PizZip || (typeof PizZip !== "undefined" ? PizZip : null);
    const ParserCtor = deps.DOMParser || (typeof DOMParser !== "undefined" ? DOMParser : null);
    const SerializerCtor =
      deps.XMLSerializer || (typeof XMLSerializer !== "undefined" ? XMLSerializer : null);

    if (!PizZipCtor) throw new Error("Δεν φορτώθηκε η βιβλιοθήκη PizZip.");
    if (!ParserCtor || !SerializerCtor) {
      throw new Error("Δεν είναι διαθέσιμοι οι DOMParser / XMLSerializer.");
    }

    const zip = new PizZipCtor(templateBuffer);
    const parser = new ParserCtor();
    const serializer = new SerializerCtor();
    const warnings = [];

    const xmlTargets = Object.keys(zip.files).filter(
      (name) =>
        name === "word/document.xml" ||
        /^word\/header\d*\.xml$/i.test(name) ||
        /^word\/footer\d*\.xml$/i.test(name)
    );

    if (!xmlTargets.includes("word/document.xml")) {
      throw new Error("Μη έγκυρο υπόδειγμα .docx (λείπει το word/document.xml).");
    }

    for (const partName of xmlTargets) {
      const fileObj = zip.file(partName);
      if (!fileObj) continue;
      const xmlStr = fileObj.asText();
      const xmlDoc = parser.parseFromString(xmlStr, "application/xml");
      const parseErr = xmlDoc.getElementsByTagName("parsererror");
      if (parseErr && parseErr.length > 0) {
        throw new Error(`Σφάλμα ανάλυσης XML στο υπόδειγμα (${partName}).`);
      }

      const partWarnings = processXmlPart(xmlDoc, ctx, {
        isMainDocument: partName === "word/document.xml",
      });
      warnings.push(...partWarnings);

      const serialized = serializer.serializeToString(xmlDoc);
      zip.file(partName, serialized);
    }

    const outputType = deps.outputType || "base64";
    const data = zip.generate({
      type: outputType,
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      compression: "DEFLATE",
    });

    const safeInvNum = UBL.sanitizeFilename(
      (ctx.invoice && ctx.invoice.invoiceNumber) || "",
      "invoice"
    );
    const filename = `${safeInvNum}_βεβαίωση_παραλαβής.docx`;

    return { data, filename, warnings };
  }

  return {
    generateCertificateDocx,
    trimAfterPageBreak,
    replaceInParagraphPreservingRuns,
    buildInvoiceTableElement,
  };
});
