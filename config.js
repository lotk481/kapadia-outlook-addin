// Filled in by scripts/configure.mjs (or edit by hand). No secrets belong here: this is a public SPA.
window.ADDIN_CONFIG = {
  clientId: '4c433d00-61a0-4368-ae1e-e1c2b50f3cab',            // Application (client) ID of the SPA app registration
  tenantId: '7b34d04d-542a-4091-b880-d17f7750dea9',            // Directory (tenant) ID
  siteHostname: 'kapadialaw.sharepoint.com',
  sitePath: '/sites/RealEstateFiles',
  libraryName: 'Documents',              // Graph drive name on RealEstateFiles (URL path is Shared Documents); also the default on other Kapadia sites
  scopes: ['Sites.Read.All'],           // + implicit User.Read; Files.Read.All also works if you drop site lookup
  writeScopes: ['Sites.ReadWrite.All'], // File to Matter uploads only; needs admin consent (see README "v1.1 approvals")
  milestonesList: 'Case Milestones',      // Matter sidebar data source (RealEstateFiles site)
  // Optional Case Milestones columns (internal names) the sidebar will show once they exist; null = auto-detect common names.
  milestoneExtraFields: { titleField: null, lenderField: null, mortgageField: null, addressField: null, otherAttorneyField: null },
  // PracticePanther via the firm's token service (pp-service/). OFF until credentials exist and the service is deployed.
  pp: { enabled: false, serviceUrl: '' }, // e.g. { enabled: true, serviceUrl: 'https://kapadia-pp.azurewebsites.net' }
  maxFolderDepth: 4,
  maxFilesPerMatter: 400,
};
