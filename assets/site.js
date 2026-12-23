// Share, copy link / citation, and search
(function () {
  function toast(msg) {
    var t = document.querySelector(".toast");
    if (!t) { t = document.createElement("div"); t.className = "toast"; t.setAttribute("role", "status"); document.body.appendChild(t); }
    t.textContent = msg; t.classList.add("on");
    clearTimeout(t._h); t._h = setTimeout(function () { t.classList.remove("on"); }, 2200);
  }
  function copy(text, okMsg) {
    function fallback() {
      var ta = document.createElement("textarea"); ta.value = text; ta.style.position = "fixed"; ta.style.opacity = "0";
      document.body.appendChild(ta); ta.select();
      try { document.execCommand("copy"); toast(okMsg); } catch (e) { prompt("Copy this:", text); }
      document.body.removeChild(ta);
    }
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(text).then(function () { toast(okMsg); }, fallback);
    else fallback();
  }

  document.addEventListener("click", function (e) {
    var b = e.target.closest("[data-share]");
    if (b) {
      e.preventDefault();
      var url = b.getAttribute("data-share"), title = b.getAttribute("data-title") || document.title;
      if (navigator.share) navigator.share({ title: title, text: title, url: url }).catch(function () {});
      else copy(url, "Link copied — paste it anywhere.");
      return;
    }
    var c = e.target.closest("[data-copy]");
    if (c) {
      e.preventDefault();
      var el = document.getElementById(c.getAttribute("data-copy"));
      if (el) copy(el.innerText.trim(), "Citation copied.");
    }
  });

  // Search (home page only)
  var q = document.getElementById("q");
  if (q) {
    var norm = function (s) { return (s || "").normalize("NFC").toLowerCase(); };
    var cards = [].slice.call(document.querySelectorAll(".grid .card"));
    var groups = [].slice.call(document.querySelectorAll(".langgrp"));
    var sections = [].slice.call(document.querySelectorAll("section.catsec"));
    var none = document.querySelector(".noresult");
    q.addEventListener("input", function () {
      var v = norm(q.value.trim()), shown = 0;
      cards.forEach(function (c) {
        var ok = !v || norm(c.getAttribute("data-s")).indexOf(v) !== -1;
        c.style.display = ok ? "" : "none"; if (ok) shown++;
      });
      groups.forEach(function (g) {
        g.style.display = g.querySelector(".card:not([style*='none'])") ? "" : "none";
      });
      sections.forEach(function (s) {
        var any = s.querySelector(".card:not([style*='none'])");
        s.style.display = (!v || any) ? "" : "none";
      });
      if (none) none.style.display = (v && !shown) ? "block" : "none";
    });
  }
})();
