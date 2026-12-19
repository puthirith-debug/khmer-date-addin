/* Khmer Date. © 2026 All-in-One. All rights reserved. See LICENSE.txt. */
// Download links go through the counting Worker (tools/download-worker), which sends the browser on to
// GitHub Releases. Pages use these for their download buttons and for the stats page.
var KD_DOWNLOADS = (function () {
  var base = "https://khmer-date.allinone-kh.workers.dev";
  return { base: base, exe: base + "/download/exe?src=site", zip: base + "/download/zip?src=site", stats: base + "/stats" };
})();
