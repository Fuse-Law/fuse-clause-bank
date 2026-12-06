// Fuse Clause Bank: settings
// Fill these in after you register the app in Microsoft Entra (see the setup guide).
// None of these values are secret. They only tell the add-in where to look.

window.CLAUSE_BANK_CONFIG = {
  // Entra > App registrations > Fuse Clause Bank > Overview
  clientId: "PASTE-APPLICATION-CLIENT-ID-HERE",
  tenantId: "PASTE-DIRECTORY-TENANT-ID-HERE",

  // The SharePoint site that holds the clause library.
  // The Clause Bank sits on the root site (https://fuselaw.sharepoint.com/Clause%20Bank),
  // so sitePath is "/". For a library on a subsite it would be e.g. "/sites/Precedents".
  siteHostname: "fuselaw.sharepoint.com",
  sitePath: "/",

  // The document library name exactly as it shows in SharePoint.
  libraryName: "Clause Bank",

  // true = show sample clauses and skip sign-in (for trying the add-in out).
  // Demo mode also switches on automatically while clientId is still the placeholder.
  demoMode: false
};
