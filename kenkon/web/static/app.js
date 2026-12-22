// 画面の小さな動き（CSP のため、テンプレートには <script>・onclick などを書かない）
// data-confirm="…"：送る前に確かめる　data-autosubmit：選んだら送る　data-reload="30"：30秒後に開き直す
document.addEventListener("submit", function (e) {
  var text = e.target.getAttribute("data-confirm");
  if (text && !window.confirm(text)) { e.preventDefault(); }
});
document.addEventListener("change", function (e) {
  if (e.target.hasAttribute("data-autosubmit")) { e.target.form.submit(); }
});
document.querySelectorAll("[data-reload]").forEach(function (el) {
  window.setTimeout(function () { window.location.reload(); }, Number(el.getAttribute("data-reload")) * 1000);
});
// 書きかけのまま離れるときに知らせる（[要確認] を埋める画面）
document.querySelectorAll("form[data-unsaved]").forEach(function (form) {
  var dirty = false;
  form.addEventListener("input", function () { dirty = true; });
  form.addEventListener("submit", function () { dirty = false; });
  window.addEventListener("beforeunload", function (e) { if (dirty) { e.preventDefault(); } });
});
