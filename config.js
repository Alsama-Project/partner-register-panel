// Partner register Outlook panel: settings.
// IT fills in CLIENT_ID after registering the app in Microsoft Entra (see README.md).
export const CONFIG = {
  // Microsoft Entra app (client) ID of the "Partner register panel" app registration.
  clientId: "6af4c8f0-4ba8-487f-b3bf-af32ae7c3948",
  tenantId: "b5340983-3cba-4484-8a22-5b6fd84d3ad9",

  // Where the register lives (Alsama Project team site, Partner register list, shown in the Alsama Outreach channel).
  graphSiteId: "alsamango.sharepoint.com,8d823f47-f13e-4fa0-ad3b-c1e53152898d,cc6fffed-7f89-4a43-990d-1da227d3550c",
  listId: "657c4df6-fe9b-46ad-a479-ff8e1b29453f",
  // "Alsama team" list: the people in the register's Alsama contact dropdown, with their department.
  teamListId: "505277fb-cae9-409a-806e-5ac6cb051873",
  // Dropdown value for contacts nobody at Alsama owns (shown as having no contact).
  noOwnerLabel: "No owner, check with other teams",
  registerUrl: "https://alsamango.sharepoint.com/sites/AlsamaProject/Lists/Partner%20register/AllItems.aspx",

  // Anything at this domain is internal and ignored.
  internalDomain: "alsamaproject.com",
  // Shared accounts, not people: shown as "no named contact", with no "Ask" or "Message in Teams".
  sharedAccounts: ["admin@alsamaproject.com"],

  // Address the "Add to BCC" button adds so the BCC flow logs the email.
  // Empty = the sender's own address (how the demo flow works today).
  // Later: "partners@alsamaproject.com" once IT creates the shared mailbox.
  logAddress: "",

  // Free email services: one register row per address, not per domain.
  // Same list as the BCC and Imports flows and the colleague prompt.
  personalDomains: [
    "gmail.com", "googlemail.com", "outlook.com", "hotmail.com", "live.com", "msn.com",
    "yahoo.com", "icloud.com", "me.com", "mac.com", "aol.com", "proton.me", "protonmail.com",
    "gmx.com", "gmx.de", "orange.fr", "free.fr", "wanadoo.fr", "laposte.net", "m4x.org",
    // Internet providers, other webmail and alumni forwarding addresses (added with the Salesforce import)
    "btinternet.com", "btinternent.com", "btopenworld.com", "btconnect.com", "talk21.com", "blueyonder.co.uk", "virgin.net", "talktalk.net",
    "sky.com", "sky.uk", "tiscali.co.uk", "tiscali.it", "lineone.net", "freeuk.com", "zen.co.uk", "madasafish.com",
    "globalnet.co.uk", "tinyonline.co.uk", "aol.co.uk", "ymail.com", "t-online.de", "web.de", "email.de", "freenet.de",
    "posteo.de", "posteo.net", "skynet.be", "pt.lu", "kpnmail.nl", "zeelandnet.nl", "club-internet.fr", "libero.it",
    "eircom.net", "mail.ru", "list.ru", "email.cz", "zahav.net.il", "163.com", "comcast.net", "cox.net",
    "sbcglobal.net", "sbcglobal.ne", "optonline.net", "rcn.com", "lightlink.com", "sympatico.ca", "tpg.com.au", "email.com",
    "ownmail.net", "fastmail.fm", "tutanota.com", "cwgsy.net", "myphone.coop", "phonecoop.coop", "redshift.com", "scs-net.org",
    "cantab.net", "cantab.ac.uk", "doctors.org.uk", "alum.mit.edu", "alumni.stanford.edu", "mba1997.hbs.edu", "mba2013.hbs.edu", "lgflmail.net"
  ],
  personalPrefixes: ["hotmail.", "outlook.", "yahoo.", "live.", "gmx."]
};
