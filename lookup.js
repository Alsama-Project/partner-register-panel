// Partner register Outlook panel: reads the register through Microsoft Graph
// with the user's own Microsoft 365 sign-in (nested app authentication).
// Read-only: nothing is written to the register from Outlook.
import { CONFIG } from "./config.js";
import { resolve, summary, isExternal, keyFor } from "./match.js";
import { createNestablePublicClientApplication, InteractionRequiredAuthError }
  from "https://cdn.jsdelivr.net/npm/@azure/msal-browser@4/+esm";

const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["Sites.Read.All"];
let pca = null;
let cache = { at: 0, rows: null };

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
    headers: { Authorization: "Bearer " + token, Accept: "application/json", Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" }
  });
  if (!r.ok) throw new Error(`Graph ${r.status}: ${(await r.text()).slice(0, 200)}`);
  return r.json();
}

// The Alsama contact is a dropdown of names; their email (for Teams and "you") comes from the "Alsama team" list.
let team = null;
async function teamMembers(token) {
  if (team) return team;
  const rows = await fetchAll(`/sites/${CONFIG.graphSiteId}/lists/${CONFIG.teamListId}/items?$expand=fields($select=Title,StaffEmail,TeamDepartment)&$top=999`, token);
  team = new Map(rows.map(it => [((it.fields && it.fields.Title) || "").trim().toLowerCase(), {
    name: (it.fields && it.fields.Title) || "",
    email: ((it.fields && it.fields.StaffEmail) || "").toLowerCase(),
    department: (it.fields && it.fields.TeamDepartment) || ""
  }]));
  return team;
}

async function fetchAll(url, token) {
  const out = [];
  let next = url;
  while (next) {
    const page = await graph(next, token);
    out.push(...(page.value || []));
    next = page["@odata.nextLink"] || null;
  }
  return out;
}

const FIELDS = "Title,ContactEmail,Organisation,DomainOrAddress,Status,LastContact,ContactName,ContactDept";

function toRow(it) {
  const f = it.fields || {};
  return {
    id: it.id,
    name: f.Title || "",
    emails: (f.ContactEmail || "").toLowerCase().split(/[;,\s]+/).filter(Boolean),
    organisation: f.Organisation || "",
    key: (f.DomainOrAddress || "").toLowerCase().trim(),
    status: f.Status || "",
    lastContact: f.LastContact || "",
    contactName: f.ContactName || "",
    department: f.ContactDept || ""
  };
}

async function fetchRows(filter, token) {
  const url = `/sites/${CONFIG.graphSiteId}/lists/${CONFIG.listId}/items?$expand=fields($select=${FIELDS})&$top=999` +
    (filter ? "&$filter=" + encodeURIComponent(filter) : "");
  return (await fetchAll(url, token)).map(toRow);
}

async function addLeads(rows, token) {
  const members = await teamMembers(token);
  rows.forEach(r => {
    const named = r.contactName && r.contactName !== CONFIG.noOwnerLabel;
    const m = named ? members.get(r.contactName.trim().toLowerCase()) : null;
    r.lead = named ? { name: r.contactName, email: m ? m.email : "" } : null;
    if (!r.department && m) r.department = m.department;
  });
  return rows;
}

// The whole register (for the panel's search box). Slow with thousands of rows, so the
// bar and the recipient cards use rowsFor() instead.
let loading = null;
export async function loadRegister({ interactive = false, maxAgeMs = 300000 } = {}) {
  if (cache.rows && Date.now() - cache.at < maxAgeMs) return cache.rows;
  if (!loading) loading = (async () => {
    try {
      const token = await getToken(interactive);
      const rows = await addLeads(await fetchRows("", token), token);
      cache = { at: Date.now(), rows };
      return rows;
    } finally { loading = null; }
  })();
  return loading;
}

const q = v => "'" + String(v).replace(/'/g, "''") + "'";

// Only the rows that matter for these addresses: the person's own row and everyone
// at their organisation (its domain, or a parent domain: mena.unicef.org -> unicef.org).
export async function rowsFor(addresses, { interactive = false } = {}) {
  if (cache.rows) return cache.rows;
  const token = await getToken(interactive);
  const filters = new Set();
  for (const raw of addresses.filter(isExternal)) {
    const a = raw.trim().toLowerCase();
    const key = keyFor(a);
    filters.add(`fields/ContactEmail eq ${q(a)}`);
    if (key.includes("@")) filters.add(`fields/DomainOrAddress eq ${q(key)}`);
    else {
      const parts = key.split(".");
      for (let i = 0; i < parts.length - 1; i++) filters.add(`fields/DomainOrAddress eq ${q(parts.slice(i).join("."))}`);
    }
  }
  const found = new Map();
  for (const rows of await Promise.all([...filters].map(f => fetchRows(f, token)))) rows.forEach(r => found.set(r.id, r));
  return addLeads([...found.values()], token);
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
  return resolve(addresses, await rowsFor(addresses, opts));
}

// Make the lookup available to the "recipient added" event script (launchevent.js).
self.PR = { lookup, summary, isExternal };
if (typeof self.dispatchEvent === "function") self.dispatchEvent(new Event("pr-ready"));
