// Partner register Outlook panel: the task pane.
import { CONFIG } from "./config.js";
import { resolve, search, isExternal, isKnown } from "./match.js";

const $ = id => document.getElementById(id);
const PILL = { "Active partner": "p-active", "In conversation": "p-conv", "Ask lead first": "p-ask", "To confirm": "p-new", "Not a partner": "p-no" };
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const initials = n => (n || "?").split(/\s+/).map(w => w[0]).join("").slice(0, 2).toUpperCase();
const date = d => d ? new Date(d).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric" }) : "";

let inOutlook = false;
let me = "";
let rows = [];
let loadRows = async () => rows;
let rowsFor = async () => rows;

// ---------- Outlook helpers ----------
const item = () => Office.context.mailbox.item;
const getField = f => new Promise(res => f.getAsync(r => res(r.status === "succeeded" ? r.value : [])));
async function recipients() {
  if (!inOutlook) return DEMO.recipients;
  const [to, cc] = await Promise.all([getField(item().to), getField(item().cc)]);
  return [...to, ...cc].map(r => r.emailAddress);
}
async function bccHas(address) {
  if (!inOutlook) return DEMO.bcc.includes(address);
  return (await getField(item().bcc)).some(r => (r.emailAddress || "").toLowerCase() === address.toLowerCase());
}
function addBcc(address) {
  if (!inOutlook) { DEMO.bcc.push(address); return Promise.resolve(true); }
  return new Promise(res => item().bcc.addAsync([address], r => res(r.status === "succeeded")));
}
function openUrl(url) {
  if (inOutlook && Office.context.ui && Office.context.ui.openBrowserWindow &&
      Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1")) {
    Office.context.ui.openBrowserWindow(url);
  } else window.open(url, "_blank", "noopener");
}
const logAddress = () => CONFIG.logAddress || me;

// ---------- rendering ----------
const leadFirst = lead => (lead && lead.name) ? lead.name.split(" ")[0] : "the lead";
const isMine = lead => !!(lead && lead.email && me && lead.email.toLowerCase() === me.toLowerCase());
const pill = status => status ? `<span class="pill ${PILL[status] || "p-no"}">${esc(status)}</span>` : "";
const chatButton = (lead, primary) => lead && lead.email && !isMine(lead)
  ? `<button class="btn ${primary ? "pri" : ""}" data-chat="${esc(lead.email)}">Message ${esc(leadFirst(lead))} in Teams</button>` : "";
// One person, closed by default. Click the name to see their details and contact buttons.
function personDetails(p) {
  const lead = p.lead || {};
  const facts = [
    p.emails && p.emails.length ? `<div class="pd-row"><span>Email</span><b>${esc(p.emails.join(", "))}</b></div>` : "",
    p.organisation ? `<div class="pd-row"><span>Organisation</span><b>${esc(p.organisation)}</b></div>` : "",
    `<div class="pd-row"><span>Alsama contact</span><b>${esc(lead.name || "No owner, check with other teams")}${p.department ? " · " + esc(p.department) : ""}</b></div>`,
    p.lastContact ? `<div class="pd-row"><span>Last contact</span><b>${esc(date(p.lastContact))}</b></div>` : ""
  ].join("");
  return `<details class="pd">
    <summary><span class="pd-main"><span class="pd-name">${esc(p.name || (p.emails && p.emails[0]) || "Unnamed")}</span><small>${esc(isMine(lead) ? "You" : (lead.name || "No owner, check with other teams"))}</small></span>${pill(p.status)}</summary>
    <div class="pd-body">${facts}
      <div class="row">${chatButton(lead, /ask lead first/i.test(p.status))}<button class="btn" data-open="1">Open in register</button></div>
    </div>
  </details>`;
}

function peopleList(people) {
  const shown = people.slice(0, 8);
  const more = people.length - shown.length;
  return `<div class="people">${shown.map(personDetails).join("")}${more > 0 ? `<p class="note"><button class="lk" data-open="1">and ${more} more in the register</button></p>` : ""}</div>`;
}

// This exact person is in the register.
function personCard(r) {
  const p = r.person;
  const lead = p.lead || {};
  const ask = /ask lead first/i.test(p.status);
  const note = ask ? `<p class="note"><b>Ask ${esc(leadFirst(lead))} before you write.</b> This contact is marked "Ask lead first".</p>`
    : isMine(lead) ? `<p class="note">You are their Alsama contact.</p>`
    : lead.name ? `<p class="note">Already known to Alsama. Check with ${esc(leadFirst(lead))} if you're not sure.</p>`
    : `<p class="note">Already known to Alsama. No owner, check with other teams.</p>`;
  const others = r.colleagues.length
    ? `<p class="note">Alsama also knows ${r.colleagues.length} other${r.colleagues.length === 1 ? "" : "s"} at ${esc(p.organisation || r.key)}:</p>${peopleList(r.colleagues)}` : "";
  return `<article class="card ${ask ? "ask" : ""}">
    <div class="top"><div><h2>${esc(p.name)}</h2><div class="addr">${esc([p.organisation, r.address].filter(Boolean).join(" · "))}</div></div>${pill(p.status)}</div>
    <div class="lead"><span class="av" aria-hidden="true">${esc(initials(lead.name))}</span>
      <div><b>${esc(lead.name || "No owner, check with other teams")}</b><small>${esc([p.department, p.lastContact && "last contact " + date(p.lastContact)].filter(Boolean).join(" · "))}</small></div></div>
    ${note}${others}
    <div class="row">${chatButton(lead, ask)}<button class="btn" data-open="1">Open in register</button></div>
  </article>`;
}

// New person, but Alsama already knows people at their organisation.
function orgCard(r, logged) {
  const leads = [...new Map(r.colleagues.filter(c => c.lead && c.lead.name).map(c => [c.lead.name, c.lead])).values()];
  const names = leads.slice(0, 2).map(l => isMine(l) ? "you" : leadFirst(l));
  const ask = r.colleagues.some(c => /ask lead first/i.test(c.status));
  return `<article class="card ${ask ? "ask" : "org"}">
    <div class="top"><div><h2>${esc(r.organisation || r.key)}</h2><div class="addr">${esc(r.address)}</div></div><span class="pill p-new">New person</span></div>
    <p class="note">This person isn't in the register yet, but Alsama already knows ${r.colleagues.length} ${r.colleagues.length === 1 ? "person" : "people"} there:</p>
    ${peopleList(r.colleagues)}
    ${names.length ? `<p class="note">${names.includes("you") && names.length === 1 ? "You already know them." : `<b>Check with ${esc(names.join(" or "))} before you write.</b>`}</p>` : ""}
    <div class="row">${chatButton(leads.find(l => !isMine(l)), true)}<button class="btn" data-bcc="1" ${logged ? "disabled" : ""}>${logged ? "BCC added" : "Add BCC to log it"}</button></div>
  </article>`;
}

// Nobody at Alsama knows this person or their organisation.
function newCard(r, logged) {
  return `<article class="card new">
    <div class="top"><div><h2>New to Alsama</h2><div class="addr">${esc(r.address)}</div></div><span class="pill p-no">Not in register</span></div>
    <p class="note">No one at Alsama has this ${r.key.includes("@") ? "person" : "person or organisation"} in the register yet. You can go ahead.</p>
    <p class="note">Add the BCC and they're logged with you as their Alsama contact when you send.</p>
    <div class="row"><button class="btn pri" data-bcc="1" ${logged ? "disabled" : ""}>${logged ? "BCC added" : "Add BCC to log it"}</button></div>
  </article>`;
}

async function refresh() {
  const state = $("state"), out = $("results");
  try {
    const addrs = await recipients();
    const external = addrs.filter(isExternal);
    if (!external.length) { state.textContent = "Add someone from outside Alsama and they'll show up here."; out.innerHTML = ""; return; }
    state.textContent = "Checking the register…";
    const results = resolve(external, await rowsFor(external));
    if (!rows.length) loadRows().then(all => { rows = all; }).catch(() => {});
    const logged = await bccHas(logAddress());
    out.innerHTML = results.map(r => r.person ? personCard(r) : r.colleagues.length ? orgCard(r, logged) : newCard(r, logged)).join("");
    const k = results.filter(isKnown).length;
    state.textContent = k ? `${k} of ${results.length} already known to Alsama, or their organisation is.` : (results.length === 1 ? "This contact is new to Alsama." : "These contacts are new to Alsama.");
  } catch (e) {
    let auth = null;
    if (inOutlook) { try { auth = await import("./lookup.js"); } catch (x) { auth = null; } }
    if (auth && auth.needsSignIn(e)) {
      state.className = "state";
      state.innerHTML = `Sign in once so the panel can read the Partner register.`;
      out.innerHTML = `<div class="row"><button class="btn pri" id="signin">Sign in to the register</button></div>`;
      $("signin").onclick = () => {
        $("signin").disabled = true;
        auth.signIn().then(() => refresh()).catch(err => {
          state.className = "state err";
          state.textContent = `Sign-in didn't finish (${err.errorCode || err.message || err}). Try again.`;
          $("signin").disabled = false;
        });
      };
      return;
    }
    state.className = "state err";
    state.innerHTML = CONFIG.clientId.startsWith("PASTE")
      ? "Not set up yet: IT needs to add the app ID (see README)."
      : `Couldn't read the register (${esc(e.message || e)}). <button class="lk" id="retry">Try again</button>`;
    const btn = $("retry"); if (btn) btn.onclick = () => { state.className = "state"; refresh(); };
  }
}

// ---------- events ----------
document.addEventListener("click", async e => {
  const b = e.target.closest("button,a");
  if (!b) return;
  if (b.dataset.chat) openUrl("https://teams.microsoft.com/l/chat/0/0?users=" + encodeURIComponent(b.dataset.chat));
  else if (b.dataset.open || b.id === "open-register") { e.preventDefault(); openUrl(CONFIG.registerUrl); }
  else if (b.dataset.bcc) {
    b.disabled = true; b.textContent = "Adding…";
    const ok = await addBcc(logAddress());
    document.querySelectorAll("[data-bcc]").forEach(x => { x.disabled = ok; x.textContent = ok ? "BCC added" : "Add BCC to log it"; });
  }
});

$("q").addEventListener("input", async e => {
  const hits = $("hits");
  const q = e.target.value;
  if (q.trim().length < 2) { hits.innerHTML = ""; return; }
  try { if (!rows.length) rows = await loadRows(); } catch (err) { hits.innerHTML = `<li>Couldn't read the register.</li>`; return; }
  const found = search(q, rows);
  hits.innerHTML = found.length ? found.map(r => `<li>${personDetails(r)}</li>`).join("")
    : `<li><small>Not in the register. Nobody at Alsama has logged “${esc(q.trim())}” yet.</small></li>`;
});

// ---------- start ----------
const DEMO = {
  recipients: ["j.mansour@cedarline.org", "r.haddad@cedarline.org", "s.adams@brightpath.org"],
  bcc: [],
  rows: [
    { name: "Jana Mansour", emails: ["j.mansour@cedarline.org"], organisation: "Cedarline Foundation", key: "cedarline.org", status: "Active partner", department: "G12++", lastContact: "2026-11-03", lead: { name: "Lina Haddad", email: "lina@example.org" } },
    { name: "Omar Saleh", emails: ["o.saleh@cedarline.org"], organisation: "Cedarline Foundation", key: "cedarline.org", status: "In conversation", department: "Growth", lastContact: "2026-10-20", lead: { name: "Sam Okoye", email: "sam@example.org" } },
    { name: "Northgate admissions", emails: ["admissions@northgate.edu"], organisation: "Northgate University", key: "northgate.edu", status: "Ask lead first", department: "Development", lastContact: "2026-10-12", lead: { name: "Sam Okoye", email: "sam@example.org" } }
  ]
};

function start(officeReady) {
  inOutlook = !!(officeReady && Office.context && Office.context.mailbox && Office.context.mailbox.item);
  $("open-register").href = CONFIG.registerUrl;
  if (inOutlook) {
    me = Office.context.mailbox.userProfile.emailAddress || "";
    loadRows = async () => (await import("./lookup.js")).loadRegister({ interactive: false });
    rowsFor = async addrs => (await import("./lookup.js")).rowsFor(addrs, { interactive: false });
    item().addHandlerAsync(Office.EventType.RecipientsChanged, () => refresh());
  } else {
    $("demo").hidden = false;
    me = "you@alsamaproject.com";
    loadRows = async () => DEMO.rows;
    rowsFor = async () => DEMO.rows;
  }
  refresh();
}

if (typeof Office !== "undefined" && Office.onReady) {
  let started = false;
  Office.onReady(() => { started = true; start(true); });
  setTimeout(() => { if (!started) start(false); }, 2500);
} else start(false);
