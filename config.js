// Partner register Outlook panel: settings.
// IT fills in CLIENT_ID after registering the app in Microsoft Entra (see README.md).
export const CONFIG = {
  // Microsoft Entra app (client) ID of the "Partner register panel" app registration.
  clientId: "6af4c8f0-4ba8-487f-b3bf-af32ae7c3948",
  tenantId: "b5340983-3cba-4484-8a22-5b6fd84d3ad9",

  // Where the register lives (Partners demo channel site, Partner register list).
  graphSiteId: "alsamango.sharepoint.com,5d7efab3-60a1-4516-9211-7648337eb1c6,2ad65986-0a1a-4626-9456-454432f97587",
  listId: "734fdcff-0c62-4831-b23a-15a49339afac",
  registerUrl: "https://alsamango.sharepoint.com/sites/AlsamaProject-Partnersdemo/Lists/Partner%20register/AllItems.aspx",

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
