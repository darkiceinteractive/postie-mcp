/* Copy buttons only. Each button copies its data-copy value, or the text of the element just before it. */
(function () {
  var live = document.createElement("div");
  live.className = "sr";
  live.setAttribute("role", "status");
  document.body.appendChild(live);

  function fallback(text) {
    var ta = document.createElement("textarea");
    ta.value = text;
    ta.setAttribute("readonly", "");
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    var ok = false;
    try { ok = document.execCommand("copy"); } catch (e) { ok = false; }
    document.body.removeChild(ta);
    return ok;
  }

  function copy(text) {
    if (navigator.clipboard && window.isSecureContext) {
      return navigator.clipboard.writeText(text).then(function () { return true; }, function () { return fallback(text); });
    }
    return Promise.resolve(fallback(text));
  }

  function selectNode(node) {
    var range = document.createRange();
    range.selectNodeContents(node);
    var sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
  }

  document.addEventListener("click", function (e) {
    var btn = e.target.closest("button.copy");
    if (!btn) return;
    var src = btn.previousElementSibling;
    var text = (btn.dataset.copy || (src ? src.textContent : "")).trim();
    if (!btn.dataset.label) btn.dataset.label = btn.textContent;
    copy(text).then(function (ok) {
      if (ok) {
        btn.textContent = "Copied";
        btn.dataset.state = "done";
        live.textContent = "Copied to clipboard";
      } else {
        if (src) selectNode(src);
        btn.textContent = "Selected";
        live.textContent = "Selected. Press the copy shortcut.";
      }
      clearTimeout(btn._t);
      btn._t = setTimeout(function () {
        btn.textContent = btn.dataset.label;
        delete btn.dataset.state;
        live.textContent = "";
      }, 1800);
    });
  });
})();
