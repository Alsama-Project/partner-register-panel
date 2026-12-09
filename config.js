// Partner register Outlook panel: settings.
// IT fills in CLIENT_ID after registering the app in Microsoft Entra (see README.md).
export const CONFIG = {
  // Microsoft Entra app (client) ID of the "Partner register panel" app registration.
  clientId: "6af4c8f0-4ba8-487f-b3bf-af32ae7c3948",
  tenantId: "b5340983-3cba-4484-8a22-5b6fd84d3ad9",

  // Where the register lives (Alsama Project team site, Partner register list, shown in the Alsama Outreach channel).
  graphSiteId: "alsamango.sharepoint.com,8d823f47-f13e-4fa0-ad3b-c1e53152898d,cc6fffed-7f89-4a43-990d-1da227d3550c",
  listId: "657c4df6-fe9b-46ad-a479-ff8e1b29453f",
  registerUrl: "https://alsamango.sharepoint.com/sites/AlsamaProject/Lists/Partner%20register/AllItems.aspx",

  // Anything at this domain is internal and ignored.
  internalDomain: "alsamaproject.com",

  // Address the "Add to BCC" button adds so the BCC flow logs the email.
  // Empty = the sender's own address (how the demo flow works today).
  // Later: "partners@alsamaproject.com" once IT creates the shared mailbox.
  logAddress: "",

  // Free email services: one register row per address, not per domain.
  // Same list as the BCC and Imports flows and the colleague prompt.
  personalDomains: [
    "gmail.com", "googlemail.com", "outlook.com", "hotmail.com", "live.com", "msn.com",
    "yahoo.com", "icloud.com", "me.com", "mac.com", "aol.com", "proton.me", "protonmail.com",
    "gmx.com", "gmx.de", "orange.fr", "free.fr", "wanadoo.fr", "laposte.net", "m4x.org"
  ],
  personalPrefixes: ["hotmail.", "outlook.", "yahoo.", "live.", "gmx."]
};
