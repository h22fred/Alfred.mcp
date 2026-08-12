/**
 * Technical tests — verify error handling patterns, token management logic,
 * Graph API scope handling, and Dynamics API response processing.
 */
import { describe, it, expect } from "vitest";
import { readFileSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = join(__dirname, "..");

function readSource(path: string): string {
  return readFileSync(join(ROOT, path), "utf8");
}

// ---------------------------------------------------------------------------
// Auth resilience — ensureAlfred, login detection, refresh margins
// ---------------------------------------------------------------------------
describe("auth resilience", () => {
  const tokenExtSrc = readSource("src/auth/tokenExtractor.ts");

  it("ensureAlfred uses soft cache clear (memory only, preserves file cache)", () => {
    expect(tokenExtSrc).toContain("clearMemoryAuthCache");
    // ensureAlfred must NOT call clearAuthCache (which wipes file cache)
    const ensureBlock = tokenExtSrc.slice(tokenExtSrc.indexOf("export async function ensureAlfred"), tokenExtSrc.indexOf("export async function getAuthCookies"));
    expect(ensureBlock).toContain("clearMemoryAuthCache()");
    expect(ensureBlock).not.toContain("clearAuthCache()");
  });

  it("clearMemoryAuthCache only clears in-memory state", () => {
    // clearMemoryAuthCache must NOT call clearCachedAuthFile
    const fnStart = tokenExtSrc.indexOf("export function clearMemoryAuthCache");
    const fnEnd = tokenExtSrc.indexOf("}", fnStart) + 1;
    const fnBody = tokenExtSrc.slice(fnStart, fnEnd);
    expect(fnBody).toContain("cachedAuth = null");
    expect(fnBody).not.toContain("clearCachedAuthFile");
  });

  it("clearAuthCache (full wipe) still exists for 401 handling", () => {
    expect(tokenExtSrc).toContain("export function clearAuthCache");
    const fullClearStart = tokenExtSrc.indexOf("export function clearAuthCache");
    const fullClearEnd = tokenExtSrc.indexOf("}", fullClearStart + 50) + 1;
    const fullClearBody = tokenExtSrc.slice(fullClearStart, fullClearEnd);
    expect(fullClearBody).toContain("clearCachedAuthFile");
  });

  it("isAlfredgable checks Playwright context health to avoid false negatives", () => {
    expect(tokenExtSrc).toContain("isContextAlive");
    expect(tokenExtSrc).toContain("_context.cookies");
  });
});

// ---------------------------------------------------------------------------
// Error handling
// ---------------------------------------------------------------------------
describe("error handling patterns", () => {
  const dynamicsSrc = readSource("src/tools/dynamicsClient.ts");

  it("dynamicsFetch handles 429 throttling with backoff", () => {
    expect(dynamicsSrc).toContain("429");
    expect(dynamicsSrc).toContain("retryAfter");
    expect(dynamicsSrc).toContain("_retryCount");
  });

  it("dynamicsFetch handles 401 with scoped Dynamics-only cache clear", () => {
    expect(dynamicsSrc).toContain("401");
    expect(dynamicsSrc).toContain("clearMemoryAuthCache");
    expect(dynamicsSrc).toContain('clearCachedAuthFile("dynamics")');
    // Must NOT call clearAuthCache (which nukes Graph/Teams/Outlook tokens too)
    const block401 = dynamicsSrc.slice(dynamicsSrc.indexOf("response.status === 401"), dynamicsSrc.indexOf("response.status === 401") + 500);
    expect(block401).not.toContain("clearAuthCache()");
  });

  it("dynamicsFetch detects HTML auth redirects", () => {
    expect(dynamicsSrc).toContain("returned ${ct} instead of JSON");
    expect(dynamicsSrc).toContain("session redirect");
  });

  it("privilege errors give actionable message", () => {
    expect(dynamicsSrc).toContain("Permission denied");
    expect(dynamicsSrc).toContain("CRM admin");
  });

  it("duplicate engagement errors are user-friendly", () => {
    expect(dynamicsSrc).toContain("already exists on this opportunity");
    expect(dynamicsSrc).toContain("Collaborate on the existing one");
  });

  it("cancelled engagement duplicate suggests reopen", () => {
    expect(dynamicsSrc).toContain("Reopen the existing one instead of creating a duplicate");
  });
});

// ---------------------------------------------------------------------------
// Dynamics API query patterns
// ---------------------------------------------------------------------------
describe("OData query correctness", () => {
  const dynamicsSrc = readSource("src/tools/dynamicsClient.ts");

  it("opportunity queries use sn_netnewacv for NNACV filter", () => {
    // The filter should reference sn_netnewacv, not totalamount
    expect(dynamicsSrc).toMatch(/sn_netnewacv ge/);
    expect(dynamicsSrc).toMatch(/sn_netnewacv lt 0/);  // negative NNACV inclusion
  });

  it("engagement queries include expand for type name", () => {
    expect(dynamicsSrc).toContain("$expand=sn_engagementtypeid($select=sn_name)");
  });

  it("opportunity queries include annotations for formatted values", () => {
    expect(dynamicsSrc).toContain('odata.include-annotations="*"');
  });

  it("queries use GUID validation before building paths", () => {
    // All fetch-by-ID functions should call requireGuid
    expect(dynamicsSrc).toMatch(/requireGuid\(opportunityId/);
    expect(dynamicsSrc).toMatch(/requireGuid\(engagementId/);
  });

  it("$select strings don't contain forbidden fields", () => {
    const selectMatches = dynamicsSrc.match(/\$select=[^"&]*/g) ?? [];
    const forbidden = ["sn_salestage", "sn_businessunitlist", "sn_dealchampion", "sn_type"];
    for (const select of selectMatches) {
      for (const field of forbidden) {
        expect(select).not.toContain(field);
      }
    }
  });
});

// ---------------------------------------------------------------------------
// Rate limiting coverage
// ---------------------------------------------------------------------------
describe("rate limiting", () => {
  const scSrc = readSource("src/sc/index.ts");
  const salesSrc = readSource("src/sales/index.ts");

  it("SC server has engagement write limiter", () => {
    expect(scSrc).toContain("engagementWriteLimiter");
    expect(scSrc).toContain("engagementWriteLimiter.check");
  });

  it("SC server has delete limiter", () => {
    expect(scSrc).toContain("deleteWriteLimiter");
    expect(scSrc).toContain("deleteWriteLimiter.check");
  });

  it("Sales server has engagement write limiter", () => {
    expect(salesSrc).toContain("engagementWriteLimiter");
  });

  it("Sales server has delete limiter", () => {
    expect(salesSrc).toContain("deleteWriteLimiter");
  });

  it("Sales server has opportunity write limiter", () => {
    expect(salesSrc).toContain("opportunityWriteLimiter");
    expect(salesSrc).toContain("opportunityWriteLimiter.check");
  });

  it("update_engagement is rate-limited in both servers", () => {
    expect(scSrc).toMatch(/engagementWriteLimiter\.check\("update_engagement"\)/);
    expect(salesSrc).toMatch(/engagementWriteLimiter\.check\("update_engagement"\)/);
  });

  it("add_engagement_attendees is rate-limited in both servers", () => {
    expect(scSrc).toMatch(/engagementWriteLimiter\.check\("add_engagement_attendees"\)/);
    expect(salesSrc).toMatch(/engagementWriteLimiter\.check\("add_engagement_attendees"\)/);
  });

  it("add_opportunity_note is rate-limited in Sales server", () => {
    expect(salesSrc).toMatch(/opportunityWriteLimiter\.check\("add_opportunity_note"\)/);
  });
});

// ---------------------------------------------------------------------------
// Duplicate engagement pre-check
// ---------------------------------------------------------------------------
describe("duplicate engagement pre-check", () => {
  const dynamicsSrc = readSource("src/tools/dynamicsClient.ts");

  it("createEngagement checks for existing engagement of same type", () => {
    expect(dynamicsSrc).toContain("Checking for existing");
    expect(dynamicsSrc).toContain("fetchEngagementsByOpportunity");
    expect(dynamicsSrc).toContain("engagementTypeName === input.type");
  });

  it("check covers cancelled engagements (must reopen, not recreate)", () => {
    expect(dynamicsSrc).toContain("Reopen the existing one");
  });

  it("check covers active engagements (must collaborate)", () => {
    expect(dynamicsSrc).toContain("Collaborate on the existing one");
  });
});

// ---------------------------------------------------------------------------
// Stale scName / collaboration team validation
// ---------------------------------------------------------------------------
describe("collaboration team validation", () => {
  const dynamicsSrc = readSource("src/tools/dynamicsClient.ts");
  const hygieneSrc = readSource("src/tools/hygieneClient.ts");

  it("fetchOpportunities cross-references against collaboration team when myOpportunitiesOnly", () => {
    expect(dynamicsSrc).toContain("Validating against collaboration team");
    expect(dynamicsSrc).toContain("fetchMyCollaborationOpportunities");
    expect(dynamicsSrc).toContain("scNameMismatch");
  });

  it("Opportunity interface includes scNameMismatch flag", () => {
    expect(dynamicsSrc).toContain("scNameMismatch?: boolean");
  });

  it("stale SC opps are filtered out from myOpportunitiesOnly results", () => {
    expect(dynamicsSrc).toContain("stale SC attribution");
    expect(dynamicsSrc).toContain("!o.scNameMismatch");
  });

  it("hygiene sweep uses collaboration team as one source", () => {
    expect(hygieneSrc).toContain("fetchMyCollaborationOpportunities");
  });

  it("hygiene sweep unions collab team with SC-field opps to avoid blind spots", () => {
    // Union approach: collab table can miss opps where SC field is set but no collab entry
    expect(hygieneSrc).toMatch(/fetchOpportunities\(\{[\s\S]*?myOppsFilterField:\s*["']sc["']/);
    // Must deduplicate the union
    expect(hygieneSrc).toMatch(/new Set|seen\.has|seen\.add/);
  });
});

// ---------------------------------------------------------------------------
// Audit logging
// ---------------------------------------------------------------------------
describe("audit logging", () => {
  const dynamicsSrc = readSource("src/tools/dynamicsClient.ts");

  it("create operations are audit logged", () => {
    expect(dynamicsSrc).toMatch(/auditLog\("create_engagement"/);
  });

  it("delete operations are audit logged", () => {
    expect(dynamicsSrc).toMatch(/auditLog\("delete_engagement"/);
    expect(dynamicsSrc).toMatch(/auditLog\("delete_timeline_note"/);
  });

  it("audit log includes timestamp and user", () => {
    expect(dynamicsSrc).toContain("timestamp:");
    expect(dynamicsSrc).toContain("userInfo().username");
  });

  it("fetch_opportunities audit logged", () => {
    expect(dynamicsSrc).toMatch(/auditLog\("fetch_opportunities"/);
  });
});

// ---------------------------------------------------------------------------
// Timeline note dedup guard
// ---------------------------------------------------------------------------
describe("timeline note dedup", () => {
  const dynamicsSrc = readSource("src/tools/dynamicsClient.ts");

  it("createTimelineNote checks for recent duplicate by title", () => {
    expect(dynamicsSrc).toContain("listTimelineNotes");
    expect(dynamicsSrc).toMatch(/subject.*===|===.*subject/);
  });

  it("dedup window is 60 seconds", () => {
    expect(dynamicsSrc).toContain("60");
  });
});

// ---------------------------------------------------------------------------
// Hygiene sweep noise filtering
// ---------------------------------------------------------------------------
describe("hygiene sweep filtering", () => {
  const hygieneSrc = readSource("src/tools/hygieneClient.ts");

  it("filters App Store renewal noise by default", () => {
    expect(hygieneSrc).toContain("NOISE_PATTERNS");
    expect(hygieneSrc).toMatch(/app\s*store\s*renewal/i);
  });

  it("allows disabling noise filter via excludeAppStore", () => {
    expect(hygieneSrc).toContain("excludeAppStore");
  });

  it("hygiene sweep applies NNACV threshold filtering", () => {
    // After switching to collaboration team, client-side NNACV filter must be present
    expect(hygieneSrc).toContain("nnacv");
    expect(hygieneSrc).toMatch(/nnacv.*>=.*minNnacv|minNnacv.*<=.*nnacv|o\.nnacv >= minNnacv/);
  });

  it("hygiene sweep filters to open opportunities via server-side includeClosed:false", () => {
    // open filter is applied server-side via includeClosed:false; no client-side statuscode filter
    expect(hygieneSrc).toContain("includeClosed: false");
    expect(hygieneSrc).not.toContain("statuscode === 1");
  });
});

// ---------------------------------------------------------------------------
// Engagement link construction
// ---------------------------------------------------------------------------
describe("engagement link construction", () => {
  const scSrc = readSource("src/sc/index.ts");
  const salesSrc = readSource("src/sales/index.ts");

  it("both servers construct Dynamics deep-link with correct entity", () => {
    for (const src of [scSrc, salesSrc]) {
      expect(src).toContain("etn=sn_engagement");
      expect(src).toContain("pagetype=entityrecord");
    }
  });

  it("engagementSummary includes link in both servers", () => {
    for (const src of [scSrc, salesSrc]) {
      expect(src).toContain("engagementLink(e)");
      expect(src).toContain("Open in Dynamics");
    }
  });
});

// ---------------------------------------------------------------------------
// exitAlfred / restartAlfred lifecycle
// ---------------------------------------------------------------------------
describe("exitAlfred and restartAlfred lifecycle", () => {
  const tokenSrc = readSource("src/auth/tokenExtractor.ts");

  it("exitAlfred closes the Playwright context", () => {
    expect(tokenSrc).toContain("_context!.close()");
  });

  it("exitAlfred clears auth cache after shutdown", () => {
    // clearAuthCache must be called inside exitAlfred, after the context close
    const fnBody = tokenSrc.slice(
      tokenSrc.indexOf("export async function exitAlfred"),
      tokenSrc.indexOf("export async function restartAlfred")
    );
    expect(fnBody).toContain("clearAuthCache()");
    const closeIdx = fnBody.indexOf("_context!.close()");
    const clearIdx = fnBody.indexOf("clearAuthCache()");
    expect(clearIdx).toBeGreaterThan(closeIdx);
  });

  it("exitAlfred returns false when Alfred is not running", () => {
    // isAlfredgable check must be first — early return false
    const fnBody = tokenSrc.slice(
      tokenSrc.indexOf("export async function exitAlfred"),
      tokenSrc.indexOf("export async function restartAlfred")
    );
    expect(fnBody).toContain("isAlfredgable()");
    expect(fnBody).toContain("return false");
  });

  it("exitAlfred delegates process lifecycle to Playwright context", () => {
    // Playwright manages the Chromium process — no platform-specific kill needed
    expect(tokenSrc).toContain("_context!.close()");
    expect(tokenSrc).not.toContain("taskkill");
  });

  it("restartAlfred calls exitAlfred before relaunching", () => {
    const fnBody = tokenSrc.slice(tokenSrc.indexOf("export async function restartAlfred"));
    const exitIdx = fnBody.indexOf("exitAlfred(");
    const launchIdx = fnBody.indexOf("launchContext");
    expect(exitIdx).toBeGreaterThanOrEqual(0);
    expect(launchIdx).toBeGreaterThan(exitIdx);
  });

  it("restartAlfred opens Dynamics tab only", () => {
    // Alfred is now Dynamics-only — M365 connector handles Teams/Outlook
    expect(tokenSrc).toContain("DYNAMICS_URL");
    const fnBody = tokenSrc.slice(tokenSrc.indexOf("export async function restartAlfred"));
    expect(fnBody).toContain("openDefaultTabs");
  });

  it("restartAlfred relaunches the Playwright context directly", () => {
    const fnBody = tokenSrc.slice(tokenSrc.indexOf("export async function restartAlfred"));
    expect(fnBody).toContain("launchContext");
    expect(fnBody).toContain("openDefaultTabs");
  });
});

// ---------------------------------------------------------------------------
// Performance improvements — structural verification
// ---------------------------------------------------------------------------
describe("performance improvements", () => {
  const dynamicsSrc  = readSource("src/tools/dynamicsClient.ts");
  const authCacheSrc = readSource("src/auth/authFileCache.ts");

  it("authFileCache uses an in-memory singleton to avoid repeated disk reads", () => {
    expect(authCacheSrc).toContain("_memCache");
    expect(authCacheSrc).toContain("if (_memCache !== null) return _memCache");
    // Full wipe must also clear the in-memory cache
    expect(authCacheSrc).toContain("_memCache = null");
  });

  it("fetchOpportunities runs main query and collab validation with Promise.all", () => {
    const fn = dynamicsSrc.slice(dynamicsSrc.indexOf("const needsCollabValidation"));
    expect(fn).toContain("needsCollabValidation");
    expect(fn).toContain("Promise.all([mainFetch, collabFetch])");
  });
});
