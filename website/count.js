/* Anonymous usage counts: tells POST /v2/event that a step happened, nothing about who (no cookie, no ID).
   Open any page with ?nocount once to stop this browser counting (e.g. your own visits); ?count turns it back on.
   The web app does the same in web/src/count.ts. */
(function () {
  var q = location.search;
  try {
    if (/[?&]nocount\b/.test(q)) localStorage.setItem("mailai-nocount", "1");
    if (/[?&]count\b/.test(q)) localStorage.removeItem("mailai-nocount");
  } catch (e) {}
  function off() {
    try { return location.hostname !== "mailai.uk" || localStorage.getItem("mailai-nocount") === "1"; } catch (e) { return true; }
  }
  // once: count at most once per tab session (reloads don't add to it).
  function count(name, once) {
    if (off()) return;
    try {
      if (once) {
        if (sessionStorage.getItem("mailai-counted:" + name)) return;
        sessionStorage.setItem("mailai-counted:" + name, "1");
      }
      navigator.sendBeacon("/v2/event", new Blob([JSON.stringify({ e: name })], { type: "text/plain" }));
    } catch (e) {}
  }
  window.mailaiCount = count;

  if (location.pathname === "/" || location.pathname === "/index.html") {
    count("home_visit", true);
    document.addEventListener("DOMContentLoaded", function () {
      var video = document.querySelector(".demo-video");
      if (video) video.addEventListener("play", function () { count("home_video", true); });
      document.querySelectorAll("[data-sample]").forEach(function (b) {
        b.addEventListener("click", function () { count("home_sample"); });
      });
      document.querySelectorAll('a[href^="/app/"]').forEach(function (a) {
        if (a.classList.contains("signin")) return; // returning users, not new ones
        a.addEventListener("click", function () { count("home_trial"); });
      });
    });
  }
})();
