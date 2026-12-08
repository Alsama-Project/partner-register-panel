// Partner register Outlook panel: reads the register through Microsoft Graph
// with the user's own Microsoft 365 sign-in (nested app authentication).
// Read-only: nothing is written to the register from Outlook.
import { CONFIG } from "./config.js";
import { resolve, summary, isExternal } from "./match.js";
import { createNestablePublicClientApplication, InteractionRequiredAuthError }
  from "https://cdn.jsdelivr.net/npm/@azure/msal-browser@4/+esm";

const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["Sites.Read.All"];
let pca = null;
let cache = { at: 0, rows: null };
const leadCache = new Map();

async function getToken(interactive) {
  if (!pca) {
    pca = await createNestablePublicClientApplication({
      auth: { clientId: CONFIG.clientId, authority: `https://login.microsoftonline.com/${CONFIG.tenantId}` },
      cache: { cacheLocation: "localStorage" }
    });
  }
  const request = { scopes: SCOPES };
  try {
    return (await pca.acquireTokenSilent(request)).accessToken;
  } catch (err) {
    if (!interactive || !(err instanceof InteractionRequiredAuthError)) throw err;
    return (await pca.acquireTokenPopup(request)).accessToken;
  }
}

async function graph(path, token) {
  const r = await fetch(path.startsWith("http") ? path : GRAPH + path, {
    headers: { Authorization: "Bearer " + token, Accept: "application/json" }
  });
  if (!r.ok) throw new Error(`Graph ${r.status}: ${(await r.text()).slice(0, 200)}`);
  return r.json();
}

// Person columns come back as a number; the name and email live in the site's user list.
async function leadFor(lookupId, token) {
  if (!lookupId) return null;
  if (leadCache.has(lookupId)) return leadCache.get(lookupId);
  let lead = null;
  try {
    const u = await graph(`/sites/${CONFIG.graphSiteId}/lists/${encodeURIComponent("User Information List")}/items/${lookupId}?$expand=fields($select=Title,EMail)`, token);
    lead = { name: (u.fields && u.fields.Title) || "", email: (u.fields && u.fields.EMail) || "" };
  } catch (e) { lead = null; }
  leadCache.set(lookupId, lead);
  return lead;
}

export async function loadRegister({ interactive = false, maxAgeMs = 60000 } = {}) {
  if (cache.rows && Date.now() - cache.at < maxAgeMs) return cache.rows;
  const token = await getToken(interactive);
  const rows = [];
  let next = `/sites/${CONFIG.graphSiteId}/lists/${CONFIG.listId}/items?$expand=fields($select=Title,ContactEmail,Organisation,DomainOrAddress,Status,Department,LastContact,LeadLookupId)&$top=999`;
  while (next) {
    const page = await graph(next, token);
    for (const it of page.value || []) {
      const f = it.fields || {};
      rows.push({
        id: it.id,
        name: f.Title || "",
        emails: (f.ContactEmail || "").toLowerCase().split(/[;,\s]+/).filter(Boolean),
        organisation: f.Organisation || "",
        key: (f.DomainOrAddress || "").toLowerCase().trim(),
        status: f.Status || "",
        department: f.Department || "",
        lastContact: f.LastContact || "",
        leadLookupId: f.LeadLookupId || null
      });
    }
    next = page["@odata.nextLink"] || null;
  }
  const ids = [...new Set(rows.map(r => r.leadLookupId).filter(Boolean))];
  await Promise.all(ids.map(id => leadFor(id, token)));
  rows.forEach(r => { r.lead = leadCache.get(r.leadLookupId) || null; });
  cache = { at: Date.now(), rows };
  return rows;
}

// True when the user has to sign in or approve the app once (must happen from a click).
export function needsSignIn(err) {
  const code = String((err && (err.errorCode || err.message)) || err || "");
  return err instanceof InteractionRequiredAuthError ||
    /interaction_required|consent_required|login_required|popup_window_error|no_account/i.test(code);
}

// Call straight from a click handler, so the browser allows the sign-in window.
export async function signIn() {
  if (!pca) await getToken(false).catch(() => {});
  await pca.acquireTokenPopup({ scopes: SCOPES });
  cache = { at: 0, rows: null };
}

export async function lookup(addresses, opts = {}) {
  return resolve(addresses, await loadRegister(opts));
}

// Make the lookup available to the "recipient added" event script (launchevent.js).
self.PR = { lookup, summary, isExternal };
if (typeof self.dispatchEvent === "function") self.dispatchEvent(new Event("pr-ready"));
