// Partner register Outlook panel: the task pane.
import { CONFIG } from "./config.js";
import { resolve, search, isExternal } from "./match.js";

const $ = id => document.getElementById(id);
const PILL = { "Active partner": "p-active", "In conversation": "p-conv", "Ask lead first": "p-ask", "To confirm": "p-new", "Not a partner": "p-no" };
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const initials = n => (n || "?").split(/\s+/).map(w => w[0]).join("").slice(0, 2).toUpperCase();
const date = d => d ? new Date(d).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric" }) : "";

let inOutlook = false;
let me = "";
let rows = [];
let loadRows = async () => rows;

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
function knownCard(r) {
  const row = r.row;
  const lead = row.lead || {};
  const isMe = lead.email && me && lead.email.toLowerCase() === me.toLowerCase();
  const ask = /ask lead first/i.test(row.status);
  const first = (lead.name || "the lead").split(" ")[0];
  const chat = lead.email && !isMe
    ? `<button class="btn ${ask ? "pri" : ""}" data-chat="${esc(lead.email)}">Message ${esc(first)} in Teams</button>` : "";
  const note = ask ? `<p class="note"><b>Ask ${esc(first)} before you write.</b> This contact is marked "Ask lead first".</p>`
    : isMe ? `<p class="note">You lead this relationship.</p>`
    : `<p class="note">Already known to Alsama. Check with ${esc(first)} if you're not sure.</p>`;
  return `<article class="card ${ask ? "ask" : ""}">
    <div class="top"><div><h2>${esc(row.title)}</h2><div class="addr">${esc(r.key)}</div></div>
    ${row.status ? `<span class="pill ${PILL[row.status] || "p-no"}">${esc(row.status)}</span>` : ""}</div>
    <div class="lead"><span class="av" aria-hidden="true">${esc(initials(lead.name))}</span>
      <div><b>${esc(lead.name || "Lead not set")}</b><small>${esc([row.department, row.lastContact && "last contact " + date(row.lastContact)].filter(Boolean).join(" · "))}</small></div></div>
    ${note}
    <div class="row">${chat}<button class="btn" data-open="1">Open in register</button></div>
  </article>`;
}
function newCard(r, logged) {
  return `<article class="card new">
    <div class="top"><div><h2>New to Alsama</h2><div class="addr">${esc(r.key)}</div></div><span class="pill p-no">Not in register</span></div>
    <p class="note">No one at Alsama has this contact in the register yet. You can go ahead.</p>
    <p class="note">Add the BCC and it's logged with you as the lead when you send.</p>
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
    rows = await loadRows();
    const results = resolve(external, rows);
    const logged = await bccHas(logAddress());
    out.innerHTML = results.map(r => r.row ? knownCard(r) : newCard(r, logged)).join("");
    const k = results.filter(r => r.row).length;
    state.textContent = k ? `${k} of ${results.length} already known to Alsama.` : (results.length === 1 ? "This contact is new to Alsama." : "These contacts are new to Alsama.");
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
  hits.innerHTML = found.length ? found.map(r => `<li><div><b>${esc(r.title)}</b><small>${esc(r.lead ? r.lead.name : "")}${r.department ? " · " + esc(r.department) : ""}</small></div>${r.status ? `<span class="pill ${PILL[r.status] || "p-no"}">${esc(r.status)}</span>` : ""}</li>`).join("")
    : `<li><small>Not in the register. Nobody at Alsama has logged “${esc(q.trim())}” yet.</small></li>`;
});

// ---------- start ----------
const DEMO = {
  recipients: ["j.mansour@cedarline.org", "s.adams@brightpath.org"],
  bcc: [],
  rows: [
    { title: "Cedarline Foundation", addresses: ["cedarline.org"], status: "Active partner", department: "G12", lastContact: "2026-11-03", lead: { name: "Lina Haddad", email: "lina@example.org" } },
    { title: "Northgate University", addresses: ["northgate.edu"], status: "Ask lead first", department: "Development", lastContact: "2026-10-12", lead: { name: "Sam Okoye", email: "sam@example.org" } }
  ]
};

function start(officeReady) {
  inOutlook = !!(officeReady && Office.context && Office.context.mailbox && Office.context.mailbox.item);
  $("open-register").href = CONFIG.registerUrl;
  if (inOutlook) {
    me = Office.context.mailbox.userProfile.emailAddress || "";
    loadRows = async () => (await import("./lookup.js")).loadRegister({ interactive: false });
    item().addHandlerAsync(Office.EventType.RecipientsChanged, () => refresh());
  } else {
    $("demo").hidden = false;
    me = "you@alsamaproject.com";
    loadRows = async () => DEMO.rows;
  }
  refresh();
}

if (typeof Office !== "undefined" && Office.onReady) {
  let started = false;
  Office.onReady(() => { started = true; start(true); });
  setTimeout(() => { if (!started) start(false); }, 2500);
} else start(false);
