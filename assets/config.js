/* Shared settings for every page of the Ambassador Hub.
   endpoint: paste the Apps Script Web app URL here after deploying Code.gs. */
window.TSH_CONFIG = {
  endpoint: "",
  hubUrl: "https://transcendedstudyhub.com/",
  // Hub admin, where the team upgrades accounts and records payouts (linked from the admin dashboard)
  hubAdminUrl: "https://admin.transcendedstudyhub.com/",
  // The page ambassadors land on after logging in to the Hub (copy it from the address bar)
  hubDashboardUrl: "https://transcendedstudyhub.com/",
  // Show the Hub inside "My account"? Only works once the Hub's developers allow it
  // (Content-Security-Policy: frame-ancestors https://ambassadors.transcendedstudyhub.com).
  // While false, "My account" shows an app launcher that opens the live dashboard directly.
  embedHub: false,
  // Set to true once embedding works (hides the "Not seeing your dashboard?" prompt)
  embedConfirmed: false,
  contact: { whatsapp: "+260 97 000 0000", email: "ambassadors@transcendedstudyhub.com" }
};
