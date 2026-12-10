// Partner register Outlook panel: matching rules (no network, no sign-in).
// The register has one row per person. Each row has the person's email(s),
// their organisation (blank for individuals on personal addresses) and an
// organisation key: the email domain, or the full address for individuals.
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

// The row for this exact person, if any.
export function findPerson(address, rows) {
  const a = (address || "").trim().toLowerCase();
  return rows.find(r => r.emails.includes(a)) || null;
}

// Everyone at the same organisation (same domain, or a subdomain of it: mena.unicef.org -> unicef.org).
export function peopleAt(key, rows) {
  if (!key || key.includes("@")) return [];
  return rows.filter(r => r.key && !r.key.includes("@") && (r.key === key || key.endsWith("." + r.key)));
}

export function search(query, rows) {
  const q = (query || "").trim().toLowerCase();
  if (q.length < 2) return [];
  return rows.filter(r =>
    r.name.toLowerCase().includes(q) ||
    (r.organisation || "").toLowerCase().includes(q) ||
    r.emails.some(a => a.includes(q)) ||
    (r.key || "").includes(q)
  ).slice(0, 10);
}

// addresses -> [{ address, key, person, colleagues, organisation }], one entry per external address.
// person: the row for this exact address. colleagues: other people Alsama knows at the same organisation.
export function resolve(addresses, rows) {
  const seen = new Map();
  for (const raw of addresses.filter(isExternal)) {
    const address = raw.trim().toLowerCase();
    if (seen.has(address)) continue;
    const key = keyFor(address);
    const person = findPerson(address, rows);
    const colleagues = peopleAt(key, rows).filter(r => r !== person);
    const organisation = (person && person.organisation) || (colleagues[0] && colleagues[0].organisation) || "";
    seen.set(address, { address, key, person, colleagues, organisation });
  }
  return [...seen.values()];
}

const firstName = lead => (lead && lead.name) ? lead.name.split(" ")[0] : "the lead";
const isMe = (lead, me) => !!(lead && lead.email && me && lead.email.toLowerCase() === me.toLowerCase());
export const isKnown = r => !!(r.person || r.colleagues.length);

// One line for the bar Outlook shows above the draft (max 150 characters).
export function summary(results, me) {
  const known = results.filter(isKnown);
  const fresh = results.filter(r => !isKnown(r));
  const all = results.flatMap(r => [r.person, ...r.colleagues]).filter(Boolean);
  const ask = all.find(p => /ask lead first/i.test(p.status));
  let s;
  if (ask && !isMe(ask.lead, me)) s = `Ask ${firstName(ask.lead)} first: ${ask.name}${ask.organisation ? " (" + ask.organisation + ")" : ""} is marked "Ask lead first".`;
  else if (results.length === 1 && results[0].person) {
    const p = results[0].person;
    s = isMe(p.lead, me)
      ? `Partner register: you're already Alsama's contact for ${p.name}.`
      : (p.lead && p.lead.name)
        ? `Partner register: ${p.name} is already known to Alsama. ${firstName(p.lead)} is their contact.`
        : `Partner register: ${p.name} is already known to Alsama. No owner, check with other teams.`;
  } else if (results.length === 1 && results[0].colleagues.length) {
    const r = results[0], n = r.colleagues.length, org = r.organisation || r.key;
    const others = [...new Set(r.colleagues.filter(c => c.lead && c.lead.name && !isMe(c.lead, me)).map(c => firstName(c.lead)))].slice(0, 2);
    s = others.length
      ? `Partner register: Alsama already knows ${n} ${n === 1 ? "person" : "people"} at ${org}. Ask ${others.join(" and ")}.`
      : r.colleagues.every(c => isMe(c.lead, me))
        ? `Partner register: you already know ${n} ${n === 1 ? "person" : "people"} at ${org}.`
        : `Partner register: Alsama already knows ${n} ${n === 1 ? "person" : "people"} at ${org}. No owner, check with other teams.`;
  } else if (known.length) s = `Partner register: ${known.length} of your ${results.length} recipients ${known.length === 1 ? "is" : "are"} already known to Alsama, or their organisation is. Open the panel.`;
  else if (fresh.length === 1) s = `Partner register: ${fresh[0].address} is new to Alsama. Add the BCC to log it.`;
  else s = `Partner register: ${fresh.length} recipients are new to Alsama. Add the BCC to log them.`;
  return s.length > 150 ? s.slice(0, 147) + "..." : s;
}
