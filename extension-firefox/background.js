/**
 * Firefox MV3 Background Event Page
 * - Queries the public KIMDIS Open Data API with caching, deduplication, and 429 backoff.
 * - Verifies Firefox MV3 host permission for cerpp.eprocurement.gov.gr.
 * - Downloads generated .docx files using Blob URLs (Firefox rejects data: URLs in downloads.download).
 */
"use strict";

const ext = typeof browser !== "undefined" ? browser : chrome;

const KIMDIS_ORIGIN_PATTERN = "https://cerpp.eprocurement.gov.gr/*";
const KIMDIS_CONTRACT_API_URL = "https://cerpp.eprocurement.gov.gr/khmdhs-opendata/contract";
const KIMDIS_AUCTION_API_URL = "https://cerpp.eprocurement.gov.gr/khmdhs-opendata/auction";
const KIMDIS_TIMEOUT_MS = 7000;
const KIMDIS_MAX_RETRIES = 2;
const KIMDIS_CACHE_KEY = "paralavi_kimdis_cache_v1";
const KIMDIS_CACHE_TTL_MS = 365 * 24 * 60 * 60 * 1000; // 1 year
const KIMDIS_CACHE_MAX_ENTRIES = 500;

const inFlightRequests = new Map();
const pendingBlobUrls = new Map(); // downloadId -> { url, timer }
let rateLimitUntil = 0;

function cleanWhitespace(text) {
  if (text == null) return "";
  return String(text).replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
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

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function parseRetryAfterMs(headerVal) {
  if (!headerVal) return null;
  const seconds = Number(headerVal);
  if (Number.isFinite(seconds) && seconds > 0) {
    return Math.round(seconds * 1000);
  }
  const dateMs = Date.parse(headerVal);
  if (!Number.isNaN(dateMs)) {
    const diff = dateMs - Date.now();
    return diff > 0 ? diff : null;
  }
  return null;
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

function formatContractNumber(rawNum, signedDate) {
  let num = cleanWhitespace(rawNum);
  if (!num) return "";
  // Normalize trailing slash date (e.g. "51146/30/12/2025" -> "51146/30-12-2025")
  const slashDateMatch = num.match(/^(.+?)[/-](\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slashDateMatch) {
    const d = slashDateMatch[2].padStart(2, "0");
    const mo = slashDateMatch[3].padStart(2, "0");
    return `${slashDateMatch[1]}/${d}-${mo}-${slashDateMatch[4]}`;
  }
  if (!num.includes("/") && signedDate) {
    const dashedDate = signedDate.replace(/\//g, "-");
    return `${num}/${dashedDate}`;
  }
  return num;
}

async function getCachedContract(adam) {
  try {
    const stored = await ext.storage.local.get(KIMDIS_CACHE_KEY);
    const cache = stored[KIMDIS_CACHE_KEY];
    if (!cache || typeof cache !== "object") return null;
    const entry = cache[adam];
    if (!entry || !entry.contract) return null;
    if (Date.now() - (entry.savedAt || 0) > KIMDIS_CACHE_TTL_MS) {
      return null;
    }
    if (entry.contract.contractNumber) {
      entry.contract.contractNumber = formatContractNumber(
        entry.contract.contractNumber,
        entry.contract.signedDate || ""
      );
    }
    return entry.contract;
  } catch (_err) {
    return null;
  }
}

async function setCachedContract(adam, contract) {
  try {
    const stored = await ext.storage.local.get(KIMDIS_CACHE_KEY);
    const cache =
      stored[KIMDIS_CACHE_KEY] && typeof stored[KIMDIS_CACHE_KEY] === "object"
        ? stored[KIMDIS_CACHE_KEY]
        : {};

    cache[adam] = { contract, savedAt: Date.now() };

    const keys = Object.keys(cache);
    if (keys.length > KIMDIS_CACHE_MAX_ENTRIES) {
      keys
        .sort((a, b) => (cache[a].savedAt || 0) - (cache[b].savedAt || 0))
        .slice(0, keys.length - KIMDIS_CACHE_MAX_ENTRIES)
        .forEach((k) => delete cache[k]);
    }

    await ext.storage.local.set({ [KIMDIS_CACHE_KEY]: cache });
  } catch (_err) {
    // Non-fatal
  }
}

async function hasKimdisHostPermission() {
  try {
    if (ext.permissions && typeof ext.permissions.contains === "function") {
      return await ext.permissions.contains({ origins: [KIMDIS_ORIGIN_PATTERN] });
    }
  } catch (_err) {
    // Fallback to attempting fetch directly
  }
  return true;
}

function extractCodeValue(field) {
  if (!field) return "";
  if (typeof field === "string") return cleanWhitespace(field);
  if (Array.isArray(field)) {
    return field.map(extractCodeValue).filter(Boolean).join(", ");
  }
  if (typeof field === "object") {
    return cleanWhitespace(field.value || field.name || field.description || "");
  }
  return "";
}

function resolveKimdisEndpoint(cleanAdam) {
  if (cleanAdam.includes("AWRD")) {
    return KIMDIS_AUCTION_API_URL;
  }
  return KIMDIS_CONTRACT_API_URL;
}

async function executeKimdisFetch(cleanAdam) {
  const permitted = await hasKimdisHostPermission();
  if (!permitted) {
    return {
      ok: false,
      found: false,
      needsHostPermission: true,
      error:
        "Ο Firefox απαιτεί έγκριση πρόσβασης στο ΚΗΜΔΗΣ (cerpp.eprocurement.gov.gr). Πατήστε «Άδεια ΚΗΜΔΗΣ» για ενεργοποίηση.",
    };
  }

  const apiUrl = resolveKimdisEndpoint(cleanAdam);
  for (let attempt = 0; attempt <= KIMDIS_MAX_RETRIES; attempt++) {
    const waitNeeded = rateLimitUntil - Date.now();
    if (waitNeeded > 0) {
      if (waitNeeded <= 5000 && attempt < KIMDIS_MAX_RETRIES) {
        await sleep(waitNeeded);
      } else if (attempt === 0 && waitNeeded > 5000) {
        const retryAfterSeconds = Math.ceil(waitNeeded / 1000);
        return {
          ok: false,
          found: false,
          status: 429,
          retryAfterSeconds,
          error: `Περιορισμός ρυθμού αιτημάτων από το ΚΗΜΔΗΣ (HTTP 429). Δοκιμάστε ξανά σε ${retryAfterSeconds} δευτ. ή συμπληρώστε χειροκίνητα.`,
        };
      }
    }

    const controller = new AbortController();
    const timerId = setTimeout(() => controller.abort(), KIMDIS_TIMEOUT_MS);

    try {
      const response = await fetch(apiUrl, {
        method: "POST",
        credentials: "omit",
        cache: "no-store",
        headers: {
          "Content-Type": "application/json",
          Accept: "application/json",
        },
        body: JSON.stringify({ referenceNumber: cleanAdam }),
        signal: controller.signal,
      });

      clearTimeout(timerId);

      if (response.status === 429 || response.status === 503) {
        const headerRetryMs = parseRetryAfterMs(response.headers.get("Retry-After"));
        const backoffMs = headerRetryMs ?? (attempt === 0 ? 1800 : 3500);
        const jitterMs = Math.floor(Math.random() * 400);
        const clampedWaitMs = Math.min(Math.max(backoffMs + jitterMs, 1500), 6000);

        if (attempt < KIMDIS_MAX_RETRIES) {
          await sleep(clampedWaitMs);
          continue;
        }

        const cooldownMs = Math.min(Math.max(headerRetryMs ?? 8000, 5000), 30000);
        rateLimitUntil = Date.now() + cooldownMs;
        const retryAfterSeconds = Math.ceil(cooldownMs / 1000);
        return {
          ok: false,
          found: false,
          status: response.status,
          retryAfterSeconds,
          error:
            response.status === 429
              ? "Το ΚΗΜΔΗΣ περιόρισε προσωρινά τα αιτήματα (HTTP 429 — υπερβολικά πολλά αιτήματα από το δίκτυό σας). Περιμένετε λίγα δευτερόλεπτα ή συμπληρώστε τα πεδία χειροκίνητα."
              : "Η υπηρεσία ΚΗΜΔΗΣ είναι προσωρινά μη διαθέσιμη (HTTP 503). Δοκιμάστε ξανά αργότερα ή συμπληρώστε χειροκίνητα.",
        };
      }

      if (!response.ok) {
        return {
          ok: false,
          found: false,
          status: response.status,
          error: `HTTP ${response.status} από ΚΗΜΔΗΣ Open Data API`,
        };
      }

      const body = await response.json();
      const content = Array.isArray(body && body.content) ? body.content : [];
      if (content.length === 0) {
        return { ok: true, found: false, contract: null };
      }

      const item = content[0] || {};
      const signedDate = formatDateGreek(
        item.contractSignedDate ||
          item.decisionDate ||
          item.awardDate ||
          item.protocolDate ||
          item.submissionDate ||
          ""
      );
      const contractNumber = formatContractNumber(
        item.contractNumber || item.protocolNumber || item.decisionNumber || "",
        signedDate
      );

      const contractType = extractCodeValue(item.contractType);

      const contract = {
        adam: cleanWhitespace(item.referenceNumber || cleanAdam),
        title: cleanWhitespace(item.title || item.subject || ""),
        contractNumber,
        contractType,
      };

      await setCachedContract(cleanAdam, contract);
      return { ok: true, found: true, contract, fromCache: false };
    } catch (err) {
      clearTimeout(timerId);
      const isAbort = err && err.name === "AbortError";
      if (attempt < KIMDIS_MAX_RETRIES && !isAbort) {
        await sleep(1500);
        continue;
      }
      return {
        ok: false,
        found: false,
        error: isAbort
          ? "Λήξη χρονικού ορίου (timeout) σύνδεσης με το ΚΗΜΔΗΣ."
          : (err && err.message) || "Σφάλμα δικτύου κατά τη σύνδεση με το ΚΗΜΔΗΣ.",
      };
    }
  }

  return {
    ok: false,
    found: false,
    error: "Αδυναμία σύνδεσης με το ΚΗΜΔΗΣ Open Data API.",
  };
}

async function saveManualContract(adam, partial) {
  const cleanAdam = cleanWhitespace(adam).toUpperCase();
  if (!cleanAdam || !partial || typeof partial !== "object") {
    return { ok: false };
  }

  const title = cleanWhitespace(partial.title || "");
  const contractNumber = formatContractNumber(partial.contractNumber || "", "");
  const contractType = cleanWhitespace(partial.contractType || "");
  if (!title && !contractNumber && !contractType) {
    return { ok: false };
  }

  const existing = (await getCachedContract(cleanAdam)) || {};
  const merged = {
    adam: cleanAdam,
    title: title || existing.title || "",
    contractNumber: contractNumber || existing.contractNumber || "",
    contractType: contractType || existing.contractType || "",
  };

  await setCachedContract(cleanAdam, merged);
  return { ok: true, contract: merged };
}

async function fetchKimdisContract(adam, options = {}) {
  const cleanAdam = cleanWhitespace(adam).toUpperCase();
  if (!cleanAdam) {
    return { ok: false, found: false, error: "Δεν δόθηκε κωδικός ΑΔΑΜ." };
  }

  if (!options.forceRefresh) {
    const cached = await getCachedContract(cleanAdam);
    if (cached) {
      return { ok: true, found: true, contract: cached, fromCache: true };
    }
  }

  if (inFlightRequests.has(cleanAdam)) {
    return inFlightRequests.get(cleanAdam);
  }

  const reqPromise = executeKimdisFetch(cleanAdam).finally(() => {
    inFlightRequests.delete(cleanAdam);
  });
  inFlightRequests.set(cleanAdam, reqPromise);
  return reqPromise;
}

function revokePendingBlob(downloadId) {
  const entry = pendingBlobUrls.get(downloadId);
  if (!entry) return;
  clearTimeout(entry.timer);
  try {
    URL.revokeObjectURL(entry.url);
  } catch (_err) {
    // Ignore
  }
  pendingBlobUrls.delete(downloadId);
}

if (ext.downloads && ext.downloads.onChanged) {
  ext.downloads.onChanged.addListener((delta) => {
    if (
      delta &&
      pendingBlobUrls.has(delta.id) &&
      delta.state &&
      (delta.state.current === "complete" || delta.state.current === "interrupted")
    ) {
      revokePendingBlob(delta.id);
    }
  });
}

async function downloadDocxFile(base64Data, filename) {
  const bytes = base64ToUint8Array(base64Data);
  const blob = new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const blobUrl = URL.createObjectURL(blob);

  try {
    const downloadId = await ext.downloads.download({
      url: blobUrl,
      filename,
      conflictAction: "uniquify",
      saveAs: false,
    });

    const timer = setTimeout(() => revokePendingBlob(downloadId), 60000);
    pendingBlobUrls.set(downloadId, { url: blobUrl, timer });
    return { ok: true, downloadId };
  } catch (err) {
    try {
      URL.revokeObjectURL(blobUrl);
    } catch (_e) {
      // Ignore
    }
    throw err;
  }
}

ext.runtime.onMessage.addListener((message) => {
  if (!message || typeof message !== "object") return undefined;

  if (message.type === "FETCH_KIMDIS") {
    return fetchKimdisContract(message.adam, {
      forceRefresh: Boolean(message.forceRefresh),
    }).catch((err) => ({
      ok: false,
      found: false,
      error: (err && err.message) || "Απρόσμενο σφάλμα ΚΗΜΔΗΣ.",
    }));
  }

  if (message.type === "SAVE_CONTRACT_CACHE") {
    return saveManualContract(message.adam, message.contract).catch((err) => ({
      ok: false,
      error: (err && err.message) || "Αποτυχία αποθήκευσης σύμβασης στη μνήμη.",
    }));
  }

  if (message.type === "DOWNLOAD_DOCX") {
    return downloadDocxFile(message.base64, message.filename).catch((err) => ({
      ok: false,
      error: (err && err.message) || "Αποτυχία λήψης αρχείου .docx.",
    }));
  }

  return undefined;
});
