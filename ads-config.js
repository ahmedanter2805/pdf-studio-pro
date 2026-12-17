/* PDF Studio Pro — Ads & Monetization Configuration
 * 1) Set enabled: true when hosted online on your domain.
 * 2) For Google AdSense: fill adsenseClient, sideSlot, and bottomSlot (and update ads.txt).
 * 3) For Adsterra / Custom Banner: leave adsenseClient empty and set sideHtml / bottomHtml / customHeadScript.
 */
window.PDFSTUDIO_ADS = {
  enabled: false,

  // Google AdSense (example: "ca-pub-1234567890123456")
  adsenseClient: "",
  sideSlot: "",    // e.g. "1122334455" (Inspector bottom slot)
  bottomSlot: "",  // e.g. "5544332211" (Bottom horizontal banner)

  // Or Custom Ad Network / Affiliate HTML / Adsterra Banner
  sideHtml: "",
  bottomHtml: "",
  customHeadScript: ""
};
