/* বইবন্ধু — small progressive-enhancement script (no dependencies, CSP-safe) */
(function () {
  "use strict";
  var doc = document;
  doc.documentElement.classList.remove("no-js");
  doc.documentElement.classList.add("js");

  /* ---- flash toasts: auto-dismiss + close button */
  function dismiss(el) { el.classList.add("out"); setTimeout(function () { el.remove(); }, 320); }
  doc.querySelectorAll(".toast").forEach(function (t, i) {
    var close = t.querySelector("[data-close]");
    if (close) close.addEventListener("click", function () { dismiss(t); });
    if (!t.classList.contains("danger")) setTimeout(function () { dismiss(t); }, 6500 + i * 800);
  });

  /* ---- confirm dialogs: <form data-confirm="..."> or <button data-confirm="..."> */
  doc.addEventListener("submit", function (e) {
    var msg = e.target.getAttribute && e.target.getAttribute("data-confirm");
    if (msg && !window.confirm(msg)) { e.preventDefault(); e.stopImmediatePropagation(); }
  }, true);
  doc.addEventListener("click", function (e) {
    var b = e.target.closest && e.target.closest("button[data-confirm]");
    if (b && !window.confirm(b.getAttribute("data-confirm"))) { e.preventDefault(); e.stopImmediatePropagation(); }
  }, true);

  /* ---- prevent double submits */
  doc.addEventListener("submit", function (e) {
    if (e.defaultPrevented) return;
    var f = e.target;
    if (!f || f.tagName !== "FORM") return;
    var btns = f.querySelectorAll("button[type=submit], button:not([type])");
    setTimeout(function () {
      btns.forEach(function (b) { if (!b.name) { b.disabled = true; b.dataset.wasDisabled = "1"; } });
    }, 0);
    setTimeout(function () { btns.forEach(function (b) { if (b.dataset.wasDisabled) b.disabled = false; }); }, 8000);
  });
  window.addEventListener("pageshow", function () {
    doc.querySelectorAll("button[data-was-disabled]").forEach(function (b) { b.disabled = false; });
  });

  /* ---- tabs (with #hash memory) */
  doc.querySelectorAll("[data-tabs]").forEach(function (box) {
    var tabs = box.querySelectorAll("[role=tab]");
    var panels = box.parentElement.querySelectorAll(".tab-panel");
    function show(id, push) {
      var found = false;
      tabs.forEach(function (t) { var on = t.dataset.target === id; t.setAttribute("aria-selected", on); if (on) found = true; });
      panels.forEach(function (p) { p.classList.toggle("active", p.id === id); });
      if (push && found && history.replaceState) history.replaceState(null, "", "#" + id);
    }
    tabs.forEach(function (t) { t.addEventListener("click", function () { show(t.dataset.target, true); }); });
    var h = location.hash.replace("#", "");
    var first = tabs[0] && tabs[0].dataset.target;
    show(h && box.parentElement.querySelector("#" + CSS.escape(h)) ? h : first, false);
  });

  /* ---- password show/hide + strength meter */
  doc.querySelectorAll("[data-pw-toggle]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var input = btn.parentElement.querySelector("input");
      var show = input.type === "password";
      input.type = show ? "text" : "password";
      btn.setAttribute("aria-label", show ? "পাসওয়ার্ড লুকান" : "পাসওয়ার্ড দেখান");
      btn.classList.toggle("on", show);
    });
  });
  var meter = doc.querySelector("[data-pw-meter]");
  if (meter) {
    var pw = doc.querySelector("input[name=password]");
    pw.addEventListener("input", function () {
      var v = pw.value, s = 0;
      if (v.length >= 10) s++; if (v.length >= 14) s++;
      if (/[A-Za-z]/.test(v) && /\d/.test(v)) s++;
      if (/[^A-Za-z0-9]/.test(v)) s++;
      var bar = meter.querySelector("i");
      bar.style.width = (v ? Math.max(12, s * 25) : 0) + "%";
      bar.style.background = s <= 1 ? "#c4553b" : s === 2 ? "#e8a33a" : "#16795a";
    });
  }

  /* ---- image preview for file inputs */
  doc.querySelectorAll("input[type=file][data-preview]").forEach(function (inp) {
    var target = doc.querySelector(inp.dataset.preview);
    if (!target) return;
    inp.addEventListener("change", function () {
      var f = inp.files && inp.files[0];
      if (!f || !/^image\//.test(f.type)) return;
      var url = URL.createObjectURL(f);
      target.innerHTML = "";
      var img = doc.createElement("img"); img.src = url; img.alt = "নির্বাচিত ছবির প্রিভিউ";
      target.appendChild(img);
    });
  });

  /* ---- listing-type dependent fields (price / borrow days) */
  var kindInputs = doc.querySelectorAll("input[name=listing_type]");
  function syncKind() {
    var v = "";
    kindInputs.forEach(function (i) { if (i.checked) v = i.value; });
    doc.querySelectorAll("[data-show-for]").forEach(function (el) {
      var on = el.dataset.showFor.split(" ").indexOf(v) !== -1;
      el.classList.toggle("hide", !on);
      el.querySelectorAll("input,select").forEach(function (x) { x.disabled = !on; });
      var req = el.querySelector("[data-required-when-shown]");
      if (req) req.required = on;
    });
  }
  if (kindInputs.length) { kindInputs.forEach(function (i) { i.addEventListener("change", syncKind); }); syncKind(); }

  /* ---- copy link */
  doc.querySelectorAll("[data-copy]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var text = btn.dataset.copy || location.href;
      var done = function () {
        var old = btn.innerHTML; btn.textContent = "✓ কপি হয়েছে";
        setTimeout(function () { btn.innerHTML = old; }, 1800);
      };
      if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, done);
      else { var ta = doc.createElement("textarea"); ta.value = text; doc.body.appendChild(ta); ta.select(); try { doc.execCommand("copy"); } catch (x) {} ta.remove(); done(); }
    });
  });

  /* ---- user menu: close on outside click / Esc */
  doc.addEventListener("click", function (e) {
    doc.querySelectorAll("details.menu[open]").forEach(function (d) { if (!d.contains(e.target)) d.removeAttribute("open"); });
  });
  doc.addEventListener("keydown", function (e) {
    if (e.key === "Escape") doc.querySelectorAll("details.menu[open]").forEach(function (d) { d.removeAttribute("open"); });
  });

  /* ---- chat: scroll to latest, grow textarea, Ctrl/⌘+Enter to send */
  var chat = doc.querySelector(".chat-body");
  if (chat) chat.scrollTop = chat.scrollHeight;
  doc.querySelectorAll(".composer textarea").forEach(function (ta) {
    ta.addEventListener("input", function () { ta.style.height = "auto"; ta.style.height = Math.min(ta.scrollHeight, 140) + "px"; });
    ta.addEventListener("keydown", function (e) {
      if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); ta.form.requestSubmit(); }
    });
  });

  /* ---- keep the books filter panel open when any filter is active */
  var fd = doc.querySelector("details[data-open-if-active]");
  if (fd && fd.dataset.openIfActive === "1") fd.setAttribute("open", "");

  /* ---- v1.8: PWA (service worker + install button) */
  if ("serviceWorker" in navigator && (location.protocol === "https:" || location.hostname === "localhost" || location.hostname === "127.0.0.1")) {
    window.addEventListener("load", function () { navigator.serviceWorker.register("/sw.js").catch(function () {}); });
  }
  var deferredInstall = null;
  window.addEventListener("beforeinstallprompt", function (e) {
    e.preventDefault(); deferredInstall = e;
    doc.querySelectorAll("[data-install]").forEach(function (b) { b.hidden = false; });
  });
  doc.querySelectorAll("[data-install]").forEach(function (b) {
    b.addEventListener("click", function () {
      if (!deferredInstall) return;
      deferredInstall.prompt(); deferredInstall.userChoice.finally(function () { deferredInstall = null; b.hidden = true; });
    });
  });
  doc.querySelectorAll("[data-reload]").forEach(function (b) { b.addEventListener("click", function () { location.reload(); }); });

  /* ---- v1.8: ISBN auto-fill (+ camera barcode scan where the browser supports it) */
  doc.querySelectorAll("[data-isbn-form]").forEach(function (box) {
    var input = box.querySelector("[data-isbn-input]"), go = box.querySelector("[data-isbn-go]");
    var msg = box.querySelector("[data-isbn-msg]"), scanBtn = box.querySelector("[data-isbn-scan]");
    var video = box.querySelector("[data-isbn-video]"), cover = box.querySelector("[data-cover-url]");
    var defaultMsg = msg.textContent, stream = null, timer = null;
    var BN = "০১২৩৪৫৬৭৮৯";
    function say(t, bad) { msg.textContent = t; msg.style.color = bad ? "var(--rose)" : ""; }
    function setVal(id, v, force) {
      var el = doc.getElementById(id); if (!el || v === undefined || v === null || v === "") return;
      if (force || !el.value) el.value = v;
    }
    function lookup() {
      var code = input.value.replace(/[০-৯]/g, function (d) { return BN.indexOf(d); }).replace(/[\s-]/g, "");
      if (!/^(\d{9}[\dXx]|\d{13})$/.test(code)) { say("ISBN ১০ বা ১৩ সংখ্যার হতে হবে।", true); return; }
      say("খোঁজা হচ্ছে…"); go.disabled = true;
      fetch(go.dataset.url + encodeURIComponent(code), { credentials: "same-origin", headers: { "Accept": "application/json" } })
        .then(function (r) { return r.json().then(function (j) { return { ok: r.ok, j: j }; }); })
        .then(function (res) {
          if (!res.ok) { say(res.j.error || "তথ্য পাওয়া যায়নি।", true); return; }
          var d = res.j;
          setVal("title", d.title, true); setVal("author", d.author, true);
          setVal("publisher", d.publisher); setVal("edition_year", d.year); setVal("description", d.description);
          var lang = { en: "ইংরেজি", bn: "বাংলা", hi: "হিন্দি", ur: "উর্দু", ar: "আরবি" }[d.language];
          var sel = doc.getElementById("language"); if (lang && sel) sel.value = lang;
          if (cover) cover.value = d.cover_url || "";
          var pv = doc.getElementById("img-preview"), file = doc.getElementById("image");
          if (pv && d.cover_url && (!file || !file.files.length)) {
            pv.textContent = ""; var im = doc.createElement("img"); im.src = d.cover_url; im.alt = "প্রচ্ছদ"; pv.appendChild(im);
          }
          say("তথ্য বসানো হয়েছে — একবার মিলিয়ে নিন।");
        })
        .catch(function () { say("সংযোগে সমস্যা। হাতে লিখে দিন।", true); })
        .finally(function () { go.disabled = false; });
    }
    go.addEventListener("click", lookup);
    input.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); lookup(); } });
    function stopScan() {
      if (timer) { clearInterval(timer); timer = null; }
      if (stream) { stream.getTracks().forEach(function (t) { t.stop(); }); stream = null; }
      video.hidden = true; scanBtn.textContent = "ক্যামেরায় স্ক্যান";
    }
    if (scanBtn && "BarcodeDetector" in window && navigator.mediaDevices && navigator.mediaDevices.getUserMedia) {
      scanBtn.hidden = false;
      scanBtn.addEventListener("click", function () {
        if (stream) { stopScan(); return; }
        var det = new window.BarcodeDetector({ formats: ["ean_13", "ean_8", "upc_a"] });
        navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment" } }).then(function (s) {
          stream = s; video.srcObject = s; video.hidden = false; video.play(); scanBtn.textContent = "স্ক্যান বন্ধ করুন"; say("বারকোড ক্যামেরার সামনে ধরুন…");
          timer = setInterval(function () {
            det.detect(video).then(function (codes) {
              if (codes && codes.length) { input.value = codes[0].rawValue; stopScan(); lookup(); }
            }).catch(function () {});
          }, 400);
        }).catch(function () { say("ক্যামেরা চালু করা যায়নি; অনুমতি দিন বা ISBN হাতে লিখুন।", true); });
      });
    }
    window.addEventListener("pagehide", stopScan);
  });
})();
