/* EliteMemory.Co visitor counter
 * Sends one anonymous line per page view to the order system (Visits tab).
 * No cookies, no names, no IP addresses: just the page, where the visitor came from,
 * phone or computer, and a random visitor number kept on their own device.
 * Open any page once with ?me=1 on your own phone/computer so your visits aren't counted
 * (?me=0 turns counting back on for that device).
 * emVisit("/received/sent") marks a step, so the Visits tab shows who finished the review form and who left.
 */
window.emVisit = function () {};
(function () {
  var URL_ = "https://script.google.com/macros/s/AKfycbyuCLBevc5W6Sylb74DdRyS99O0gO_aZPWgaiMj0r6Gr2GUShtwVVL2CaPf56TqconOYg/exec";
  try {
    var q = new URLSearchParams(location.search);
    if (q.get("me") === "1") localStorage.setItem("em_me", "1");
    if (q.get("me") === "0") localStorage.removeItem("em_me");
    if (localStorage.getItem("em_me") === "1" || navigator.webdriver) return;

    var ua = navigator.userAgent || "";
    var ref = "";
    try { ref = document.referrer ? new URL(document.referrer).hostname : ""; } catch (e) {}
    var src = q.get("from") || q.get("utm_source") || "";
    if (!src) {
      if (/Instagram/i.test(ua) || /instagram/.test(ref)) src = "Instagram";
      else if (/FBAN|FBAV|FB_IAB/i.test(ua) || /facebook|fb\.com|fb\.me/.test(ref)) src = "Facebook";
      else if (/tiktok/i.test(ua + ref)) src = "TikTok";
      else if (/google\./.test(ref)) src = "Google";
      else if (ref && ref !== location.hostname) src = ref.replace(/^www\./, "");
      else if (ref === location.hostname) src = "";      // moving between pages of the site
      else src = "Direct";
    }

    var vid = localStorage.getItem("em_vid"), isNew = false;
    if (!vid) { vid = Math.random().toString(36).slice(2, 10); localStorage.setItem("em_vid", vid); isNew = true; }

    var log = function (page, source, first) {
      var body = JSON.stringify({
        action: "visit", page: page, source: source, vid: vid, isNew: first,
        mobile: /Mobi|Android|iPhone|iPad/i.test(ua)
      });
      var blob = new Blob([body], { type: "text/plain" });
      if (!(navigator.sendBeacon && navigator.sendBeacon(URL_, blob))) {
        fetch(URL_, { method: "POST", body: body, keepalive: true, mode: "no-cors" });
      }
    };
    log(location.pathname.replace(/\.html$/, "").replace(/\/index$/, "").replace(/\/$/, "") || "/", src, isNew);
    window.emVisit = function (page) { try { log(page, "", false); } catch (e) {} };
  } catch (e) { /* never break the page */ }
})();
