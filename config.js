// Filled in by scripts/configure.mjs (or edit by hand). No secrets belong here: this is a public SPA.
window.ADDIN_CONFIG = {
  clientId: '4c433d00-61a0-4368-ae1e-e1c2b50f3cab',            // Application (client) ID of the SPA app registration
  tenantId: '7b34d04d-542a-4091-b880-d17f7750dea9',            // Directory (tenant) ID
  siteHostname: 'kapadialaw.sharepoint.com',
  sitePath: '/sites/RealEstateFiles',
  libraryName: 'Documents',              // Graph drive name on RealEstateFiles (URL path is Shared Documents); also the default on other Kapadia sites
  scopes: ['Sites.Read.All'],           // + implicit User.Read; Files.Read.All also works if you drop site lookup
  maxFolderDepth: 4,
  maxFilesPerMatter: 400,
};
