// Partner register Outlook panel: matching rules (no network, no sign-in).
import { CONFIG } from "./config.js";

export function isExternal(address) {
  const a = (address || "").trim().toLowerCase();
  return a.includes("@") && !a.endsWith("@" + CONFIG.internalDomain);
}

export function isPersonalDomain(domain) {
  const d = (domain || "").toLowerCase();
  return CONFIG.personalDomains.includes(d) || CONFIG.personalPrefixes.some(p => d.startsWith(p));
}

// Same rule as the flows: personal address -> the full address, otherwise the domain.
export function keyFor(address) {
  const a = (address || "").trim().toLowerCase();
  const domain = a.split("@").pop();
  return isPersonalDomain(domain) ? a : domain;
}

// A row matches if one of its addresses/domains equals the key,
// or the key is a subdomain of a registered domain (mena.unicef.org -> unicef.org).
export function findRow(key, rows) {
  return rows.find(r => r.addresses.some(v =>
    v === key || (!key.includes("@") && !v.includes("@") && key.endsWith("." + v))
  )) || null;
}

export function search(query, rows) {
  const q = (query || "").trim().toLowerCase();
  if (q.length < 2) return [];
  return rows.filter(r => r.title.toLowerCase().includes(q) || r.addresses.some(a => a.includes(q))).slice(0, 8);
}

// addresses -> [{ address, key, row }], one entry per distinct organisation or person.
export function resolve(addresses, rows) {
  const seen = new Map();
  for (const a of addresses.filter(isExternal)) {
    const key = keyFor(a);
    if (!seen.has(key)) seen.set(key, { address: a.trim().toLowerCase(), key, row: findRow(key, rows) });
  }
  return [...seen.values()];
}

// One line for the bar Outlook shows above the draft (max 150 characters).
export function summary(results) {
  const known = results.filter(r => r.row);
  const fresh = results.filter(r => !r.row);
  const who = r => (r.row.lead && r.row.lead.name) ? r.row.lead.name.split(" ")[0] : "the lead";
  let s;
  const ask = known.find(r => /ask lead first/i.test(r.row.status));
  if (ask) s = `Ask ${who(ask)} first: ${ask.row.title} is marked "Ask lead first".`;
  else if (known.length === 1 && !fresh.length) s = `Partner register: ${known[0].row.title} is already known to Alsama (${known[0].row.status || "in the register"}). ${who(known[0])} leads.`;
  else if (known.length) s = `Partner register: ${known.length} of your ${results.length} recipients ${known.length === 1 ? "is" : "are"} already known to Alsama. Open the panel.`;
  else if (fresh.length === 1) s = `Partner register: ${fresh[0].key} is new to Alsama. Add the BCC to log it.`;
  else s = `Partner register: ${fresh.length} recipients are new to Alsama. Add the BCC to log them.`;
  return s.length > 150 ? s.slice(0, 147) + "..." : s;
}
