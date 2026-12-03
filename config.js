// Lakenhuis Gebouwplan – instellingen (door IT in te vullen, zie HANDLEIDING.md)
window.LK_CONFIG = {
  tenantId: "a3db1c8a-cea2-419f-8f9b-3726382030ab",                  // Entra ID → Overzicht → Tenant-id
  clientId: "52337422-ab05-42d3-a53a-ad3e043cef7e",      // App-registratie "Lakenhuis Gebouwplan" → Application (client) ID
  siteHostname: "overmolen.sharepoint.com",      // controleer: <naam>.sharepoint.com
  sitePath: "/sites/OVMGebouwplannen",                // SharePoint-site waar de lijsten komen
  planFolder: "Lakenhuis/Plannen",               // map in de documentbibliotheek van die site
  lists: {
    rooms: "LK_Ruimten", doors: "LK_Deuren", meters: "LK_IstaMeters",
    orgs: "LK_Organisaties", settings: "LK_Instellingen", occ: "LK_Bezetting", costs: "LK_Kosten",
    vo: "LK_Voorschotten", imp: "LK_Imports", rent: "LK_Huur", idx: "LK_Index",
    reads: "LK_IstaStanden", corr: "LK_Correcties", ixs: "OVM_Indexaties"
  },
  building: "Lakenhuis",                          // naam in de gedeelde lijst OVM_Indexaties (kolom Gebouw)
  importFolder: "Lakenhuis/Imports",                // map voor originele importbestanden (Exact)
  toegang: { locatie: "LAKENSESTRAAT 76" }                 // pagina's Toegang en Werk (alleen lezen): locatie zoals in Toegang Beheer en de meldingen
};
