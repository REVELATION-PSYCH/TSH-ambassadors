/* Shared settings for every page of the Ambassador Hub.
   endpoint: paste the Apps Script Web app URL here after deploying Code.gs. */
window.TSH_CONFIG = {
  endpoint: "https://script.google.com/macros/s/AKfycbzDPg82rKTOGnJIBsmxG4Eln4xlQuNhHOVjkLvFXXUHM8d6udCCfRWOszcztaeWrMtyvQ/exec",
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
  contact: { whatsapp: "+260 97 958 0034", email: "support@transcendedstudyhub.com" }
};

/* Light / dark theme toggle (moon and sun button in the top bar of every page).
   Follows the phone's setting until the visitor taps it, then remembers their choice. */
(function () {
  var root = document.documentElement, KEY = "tshTheme";
  var saved = null; try { saved = localStorage.getItem(KEY); } catch (e) {}
  if (saved === "dark" || saved === "light") root.setAttribute("data-theme", saved);
  var isDark = function () { var t = root.getAttribute("data-theme"); return t ? t === "dark" : !!(window.matchMedia && matchMedia("(prefers-color-scheme: dark)").matches); };
  var MOON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M20 14.5A8 8 0 0 1 9.5 4 8 8 0 1 0 20 14.5z"/></svg>';
  var SUN = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>';
  function paint(btn) {
    var dark = isDark();
    btn.innerHTML = dark ? SUN : MOON;
    btn.setAttribute("aria-label", dark ? "Switch to light mode" : "Switch to dark mode");
    btn.title = btn.getAttribute("aria-label");
    var meta = document.querySelector('meta[name="theme-color"]');
    if (meta) { if (!meta.dataset.light) meta.dataset.light = meta.content; meta.content = dark ? "#0b0b14" : meta.dataset.light; }
  }
  function mount() {
    if (document.querySelector(".themeBtn")) return;
    var btn = document.createElement("button");
    btn.type = "button"; btn.className = "themeBtn iconBtn";
    var spot = document.querySelector(".nav .navCta") || document.querySelector(".nav .menuBtn");
    var bar = document.querySelector(".nav .wrap");
    if (spot) spot.parentNode.insertBefore(btn, spot);
    else if (bar) bar.appendChild(btn);
    else if ((spot = document.querySelector(".appTop #installBtn"))) spot.parentNode.insertBefore(btn, spot);
    else if ((bar = document.querySelector(".aTop .wrap"))) bar.appendChild(btn);
    else return;
    paint(btn);
    btn.addEventListener("click", function () {
      var next = isDark() ? "light" : "dark";
      root.setAttribute("data-theme", next);
      try { localStorage.setItem(KEY, next); } catch (e) {}
      paint(btn);
    });
    if (window.matchMedia) { var mq = matchMedia("(prefers-color-scheme: dark)"); (mq.addEventListener ? mq.addEventListener("change", function () { paint(btn); }) : mq.addListener && mq.addListener(function () { paint(btn); })); }
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", mount); else mount();
})();
