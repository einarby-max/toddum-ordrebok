/* Kobling til Microsoft 365. clientId fylles inn fra appregistreringen «Toddum ordrebok» i Entra. */
window.CONFIG = {
  clientId: "19f03a55-0de4-46a3-b6e3-1173d797024f",
  tenant: "toddum.onmicrosoft.com",
  siteHost: "toddum.sharepoint.com",
  sitePath: "/sites/team",
  /* Likviditet: vises bare for disse kontoene, og dataene ligger i et eget område som bare de har tilgang til. */
  okonomi: { sitePath: "/sites/okonomi", mappe: "Likviditet", tilgang: ["einar@toddum.com", "silje@toddum.com"] },
};
