# Partner register panel for Outlook

When someone at Alsama writes to an address outside Alsama, a bar appears above the draft:

- **Known contact:** "Save the Children is already known to Alsama (Active partner). Madec leads."
- **Marked "Ask lead first":** "Ask Penelope first: Olivier Thorel is marked Ask lead first."
- **New contact:** "brightpath.org is new to Alsama. Add the BCC to log it."

**Open panel** shows the lead, department, status and last contact, a button to message the lead in Teams, a button to add the logging BCC, and a search box for any organisation.

It reads the **Partner register** list in the Alsama Outreach channel (Alsama Project team site) with the user's own Microsoft 365 sign-in. It reads only the To and CC addresses of the draft. It never reads the email text and never writes to the register.

## Files

| File | What it is |
|---|---|
| `manifest.xml` | The add-in definition you upload to Microsoft 365 |
| `taskpane.html`, `taskpane.js` | The side panel |
| `commands.html`, `launchevent.js` | The bar that appears when recipients change |
| `lookup.js` | Reads the register through Microsoft Graph |
| `match.js` | Matching rules (same as the BCC and Imports flows) |
| `config.js` | Settings: app ID, site, list, logging address |
| `assets/` | Icons |

## Setup (IT, about 30 minutes)

### 1. Host the files

Put the whole folder on any HTTPS address, for example GitHub Pages, Vercel or Azure Static Web Apps (all have free tiers). The files contain no secrets.

Then in `manifest.xml`, replace every `https://HOST` with that address, for example `https://alsama-project.github.io/partner-register-panel`.

### 2. App in Microsoft Entra (already registered)

The app **Partner register panel** exists (client ID `6af4c8f0-4ba8-487f-b3bf-af32ae7c3948`, single tenant, Microsoft Graph delegated `Sites.Read.All` + `User.Read`). The ID is already in `config.js`. Two things left:

1. Entra admin centre > App registrations > All applications > **Partner register panel** > **Authentication** > Add a platform > **Single-page application** > redirect URI `brk-multihub://<host domain only>`, for example `brk-multihub://alsama-project.github.io` (no path).
2. **API permissions** > **Grant admin consent for Alsama Project** (only needed if users can't consent themselves).

### 3. Deploy to people

1. Microsoft 365 admin centre > **Settings** > **Integrated apps** > **Upload custom apps**.
2. App type **Office Add-in** > upload `manifest.xml`.
3. Assign to the people who use the register (or everyone) > **Deploy**.
4. It can take up to a day to appear in everyone's Outlook.

Only an admin deployment makes the bar appear on its own for everyone. One person can also install it for themselves to try it: Outlook > Get Add-ins > My add-ins > Add a custom add-in > Add from file > `manifest.xml`.

## Settings in `config.js`

- `logAddress`: the address the **Add BCC** button adds. Empty = the sender's own address (how the demo BCC flow works). Set it to `partners@alsamaproject.com` once that shared mailbox exists and the BCC flow watches it.
- `listId`, `graphSiteId`, `registerUrl`: change these if the register moves out of the Alsama Project team site.

## When a colleague joins or leaves

The register's **Alsama contact** column is a dropdown, and **Department** is worked out from it.
When someone joins, leaves or changes department, update three places
(Alsama Project site, Site contents):

1. **Alsama team** list: add, edit or delete their row (Name, Email, Department).
   The Name must be spelled exactly as in the dropdown.
2. **Partner register** list: Alsama contact column, then Column settings, then Edit:
   add or remove the name in the choices.
3. Same list: Department column, then Column settings, then Edit: in the formula, add the name
   between two `|` in their department's group, for example `|Rosie Bradstock|New Person|`.

The BCC and Imports flows find the sender in the Alsama team list by email and set
the Alsama contact to their Name. Someone who isn't in that list is logged with no contact.

## Where it works

- Outlook on the web, new Outlook for Windows, Outlook for Mac: panel and automatic bar with the lookup.
- Classic Outlook for Windows: the panel works. The automatic bar shows a general reminder without the lookup.
- Outlook on phones: not supported. Emails sent from a phone need the BCC added by hand.

## For production

`lookup.js` loads the Microsoft sign-in library (MSAL) from the jsDelivr CDN. For a long-term setup, bundle it instead: `npm install @azure/msal-browser` and serve it with the other files.
