// Filled in by scripts/configure.mjs (or edit by hand). No secrets belong here: this is a public SPA.
window.ADDIN_CONFIG = {
  clientId: '4c433d00-61a0-4368-ae1e-e1c2b50f3cab',            // Application (client) ID of the SPA app registration
  tenantId: '7b34d04d-542a-4091-b880-d17f7750dea9',            // Directory (tenant) ID
  siteHostname: 'kapadialaw.sharepoint.com',
  // Legacy single-site fields: kept so older tests and configure.mjs still work. The add-in walks `sites` below.
  sitePath: '/sites/RealEstateFiles',
  libraryName: 'Documents',              // Graph drive name (URL path is Shared Documents) — default on every Kapadia site
  scopes: ['Sites.Read.All'],           // + implicit User.Read; Files.Read.All also works if you drop site lookup
  writeScopes: ['Sites.ReadWrite.All'], // File to Matter uploads only; needs admin consent (see README "v1.1 approvals")
  milestonesList: 'Case Milestones',      // Matter sidebar data source on the Real Estate site
  // Optional Case Milestones columns (internal names) the sidebar will show once they exist; null = auto-detect common names.
  milestoneExtraFields: { titleField: null, lenderField: null, mortgageField: null, addressField: null, otherAttorneyField: null },
  // Practice-area libraries (kind: practice) have matter folders at the Documents root.
  // kind: matterSite is a leftover per-matter site whose Documents root *is* the matter folder.
  // Search also runs a Graph tenant search (SharePoint only, no OneDrive) so newly created sites still appear.
  sites: [
    { key: 'realestate', label: 'Real Estate', path: '/sites/RealEstateFiles', kind: 'practice', trackingList: 'Case Milestones', trackingKind: 'milestones' },
    { key: 'estate', label: 'Estate & Probate', path: '/sites/EstateProbate', kind: 'practice', trackingList: 'Wills and Trust List', trackingKind: 'generic' },
    { key: 'lease', label: 'Lease', path: '/sites/Lease', kind: 'practice', trackingList: 'Lease and Corporate List', trackingKind: 'generic' },
    { key: 'litigation', label: 'Litigation', path: '/sites/Litigation', kind: 'practice', trackingList: 'Litigation Matters', trackingKind: 'generic' },
    { key: 'quitclaims', label: 'Quitclaims', path: '/sites/Quitclaims', kind: 'practice', trackingList: 'Quitclaim Tracker', trackingKind: 'generic' },
    { key: 'family', label: 'Family Law', path: '/sites/FamilyLaw', kind: 'practice' },
    { key: 'immigration', label: 'Immigration', path: '/sites/Immigration', kind: 'practice' },
    { key: 'municipal', label: 'Municipal Cases', path: '/sites/MunicipalCases', kind: 'practice' },
    { key: 'probate', label: 'Probate', path: '/sites/Probate', kind: 'practice', trackingList: 'Probate List', trackingKind: 'generic' },
    { key: '1379', label: '1379 Tangs (legacy site)', path: '/sites/1379', kind: 'matterSite' },
    { key: '2195', label: '2195 Knight (legacy site)', path: '/sites/2195', kind: 'matterSite' },
    { key: '3593', label: '3593 Schneider (legacy site)', path: '/sites/Schneider', kind: 'matterSite' },
    { key: '4052', label: '4052 Broadway Condo (legacy site)', path: '/sites/4052', kind: 'matterSite' },
    { key: '4160', label: '4160 Teran (legacy site)', path: '/sites/4160', kind: 'matterSite' },
    { key: '4166', label: '4166 Patel/Desai (legacy site)', path: '/sites/PatelDimpleDesaiSonalfromRidge-montLiquor-4166', kind: 'matterSite' },
    { key: '4170', label: '4170 Building on the B (legacy site)', path: '/sites/4170', kind: 'matterSite' },
    { key: '4184', label: '4184 Litzky (legacy site)', path: '/sites/4184', kind: 'matterSite' },
    { key: '4237', label: '4237 Patel, Snehal (legacy site)', path: '/sites/4237', kind: 'matterSite' },
    { key: '4246', label: '4246 Ramchandani (legacy site)', path: '/sites/4246-RamchandaniDineshandJoshiTanyafromGallo', kind: 'matterSite' },
    { key: '4705site', label: '4705 Yang (legacy site)', path: '/sites/4705-YangJanevs.HOA', kind: 'matterSite' },
    { key: '979', label: '979 US Columbarium (legacy site)', path: '/sites/979', kind: 'matterSite' },
  ],
  // PracticePanther via the firm's token service (pp-service/). OFF until credentials exist and the service is deployed.
  pp: { enabled: false, serviceUrl: '' }, // e.g. { enabled: true, serviceUrl: 'https://kapadia-pp.azurewebsites.net' }
  maxFolderDepth: 4,
  maxFilesPerMatter: 400,
};
