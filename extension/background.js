/**
 * MV3 Background Service Worker
 * - Queries the public KIMDIS Open Data API (no CORS issues via host_permissions).
 * - Handles reliable browser downloads of generated .docx files.
 */
"use strict";

const KIMDIS_CONTRACT_API_URL = "https://cerpp.eprocurement.gov.gr/khmdhs-opendata/contract";
const KIMDIS_TIMEOUT_MS = 12000;
const KIMDIS_MAX_RETRIES = 2;
const KIMDIS_CACHE_KEY = "paralavi_kimdis_cache_v1";
const KIMDIS_CACHE_TTL_MS = 30 * 24 * 60 * 60 * 1000; // 30 days
const KIMDIS_CACHE_MAX_ENTRIES = 200;

const inFlightRequests = new Map();
let rateLimitUntil = 0;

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

async function getCachedContract(adam) {
  try {
    const stored = await chrome.storage.local.get(KIMDIS_CACHE_KEY);
    const cache = stored[KIMDIS_CACHE_KEY];
    if (!cache || typeof cache !== "object") return null;
    const entry = cache[adam];
    if (!entry || !entry.contract) return null;
    if (Date.now() - (entry.savedAt || 0) > KIMDIS_CACHE_TTL_MS) {
      return null;
    }
    return entry.contract;
  } catch (_err) {
    return null;
  }
}

async function setCachedContract(adam, contract) {
  try {
    const stored = await chrome.storage.local.get(KIMDIS_CACHE_KEY);
    const cache =
      stored[KIMDIS_CACHE_KEY] && typeof stored[KIMDIS_CACHE_KEY] === "object"
        ? stored[KIMDIS_CACHE_KEY]
        : {};

    cache[adam] = { contract, savedAt: Date.now() };

    // Trim oldest entries if cache grows past limit
    const keys = Object.keys(cache);
    if (keys.length > KIMDIS_CACHE_MAX_ENTRIES) {
      keys
        .sort((a, b) => (cache[a].savedAt || 0) - (cache[b].savedAt || 0))
        .slice(0, keys.length - KIMDIS_CACHE_MAX_ENTRIES)
        .forEach((k) => delete cache[k]);
    }

    await chrome.storage.local.set({ [KIMDIS_CACHE_KEY]: cache });
  } catch (_err) {
    // Cache write failure is non-fatal
  }
}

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

async function executeKimdisFetch(cleanAdam) {
  for (let attempt = 0; attempt <= KIMDIS_MAX_RETRIES; attempt++) {
    // Respect short active rate-limit window if within auto-retry budget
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
      const response = await fetch(KIMDIS_CONTRACT_API_URL, {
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
      const signedDate = formatDateGreek(item.contractSignedDate || "");
      let contractNumber = cleanWhitespace(item.contractNumber || "");
      if (contractNumber && !contractNumber.includes("/") && signedDate) {
        contractNumber = `${contractNumber}/${signedDate}`;
      }

      const contractType =
        item.contractType && typeof item.contractType === "object"
          ? cleanWhitespace(item.contractType.value || "")
          : "";

      const procedureType =
        item.procedureType && typeof item.procedureType === "object"
          ? cleanWhitespace(item.procedureType.value || "")
          : "";

      const totalCostWithoutVAT =
        item.totalCostWithoutVAT !== null && item.totalCostWithoutVAT !== undefined
          ? Number(item.totalCostWithoutVAT)
          : null;

      const totalCostWithVAT =
        item.totalCostWithVAT !== null && item.totalCostWithVAT !== undefined
          ? Number(item.totalCostWithVAT)
          : null;

      const contract = {
        adam: cleanWhitespace(item.referenceNumber || cleanAdam),
        title: cleanWhitespace(item.title || ""),
        contractNumber,
        signedDate,
        contractType,
        procedureType,
        totalCostWithoutVAT: Number.isFinite(totalCostWithoutVAT) ? totalCostWithoutVAT : null,
        totalCostWithVAT: Number.isFinite(totalCostWithVAT) ? totalCostWithVAT : null,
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

async function fetchKimdisContract(adam, options = {}) {
  const cleanAdam = cleanWhitespace(adam).toUpperCase();
  if (!cleanAdam) {
    return { ok: false, found: false, error: "Δεν δόθηκε κωδικός ΑΔΑΜ." };
  }

  // Serve from local cache first unless explicitly bypassed
  if (!options.forceRefresh) {
    const cached = await getCachedContract(cleanAdam);
    if (cached) {
      return { ok: true, found: true, contract: cached, fromCache: true };
    }
  }

  // Deduplicate concurrent requests for the same ADAM
  if (inFlightRequests.has(cleanAdam)) {
    return inFlightRequests.get(cleanAdam);
  }

  const reqPromise = executeKimdisFetch(cleanAdam).finally(() => {
    inFlightRequests.delete(cleanAdam);
  });
  inFlightRequests.set(cleanAdam, reqPromise);
  return reqPromise;
}

async function downloadDocxFile(base64Data, filename) {
  const dataUrl =
    "data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64," +
    base64Data;

  const downloadId = await chrome.downloads.download({
    url: dataUrl,
    filename,
    conflictAction: "uniquify",
    saveAs: false,
  });

  return { ok: true, downloadId };
}

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (!message || typeof message !== "object") return false;

  if (message.type === "FETCH_KIMDIS") {
    fetchKimdisContract(message.adam, { forceRefresh: Boolean(message.forceRefresh) })
      .then((result) => sendResponse(result))
      .catch((err) =>
        sendResponse({
          ok: false,
          found: false,
          error: (err && err.message) || "Απρόσμενο σφάλμα ΚΗΜΔΗΣ.",
        })
      );
    return true;
  }

  if (message.type === "DOWNLOAD_DOCX") {
    downloadDocxFile(message.base64, message.filename)
      .then((result) => sendResponse(result))
      .catch((err) =>
        sendResponse({
          ok: false,
          error: (err && err.message) || "Αποτυχία λήψης αρχείου .docx.",
        })
      );
    return true;
  }

  return false;
});
