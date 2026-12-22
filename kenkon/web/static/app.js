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
// 記録の表：行を足す・消す、Excel からの貼り付け、送るときに表を1つにまとめる
document.querySelectorAll("form[data-table-form]").forEach(function (form) {
  var body = form.querySelector("[data-table] tbody");
  var blank = body.rows[body.rows.length - 1].cloneNode(true);
  function fields(row) { return Array.from(row.querySelectorAll("input, textarea")); }
  function addRow() { var row = blank.cloneNode(true); body.appendChild(row); return row; }
  function changed() { form.dispatchEvent(new Event("input", { bubbles: true })); }
  function fit(el) { if (el.tagName === "TEXTAREA") { el.style.height = "auto"; el.style.height = el.scrollHeight + 2 + "px"; } }
  form.querySelectorAll("textarea").forEach(fit);
  body.addEventListener("input", function (e) { fit(e.target); });
  form.querySelector("[data-row-add]").addEventListener("click", function () { fields(addRow())[0].focus(); });
  body.addEventListener("click", function (e) {
    if (!e.target.hasAttribute("data-row-delete")) { return; }
    var row = e.target.closest("tr");
    var written = fields(row).some(function (f) { return f.value.trim(); });
    if (written && !window.confirm("この行を消しますか（「保存する」を押すまでは元のまま残ります）")) { return; }
    row.remove();
    if (!body.rows.length) { addRow(); }
    changed();
  });
  body.addEventListener("keydown", function (e) {      // Enter は送らずに下の行へ（日本語の変換中は除く）
    if (e.key !== "Enter" || e.isComposing || !e.target.matches("input, textarea")) { return; }
    e.preventDefault();
    var row = e.target.closest("tr"), at = fields(row).indexOf(e.target);
    fields(row.nextElementSibling || addRow())[at].focus();
  });
  body.addEventListener("paste", function (e) {
    var text = (e.clipboardData || window.clipboardData).getData("text").replace(/\r\n?/g, "\n").replace(/\n$/, "");
    if (!/[\t\n]/.test(text)) { return; }
    e.preventDefault();
    var row = e.target.closest("tr"), at = fields(row).indexOf(e.target);
    text.split("\n").forEach(function (line, i) {
      if (i) { row = row.nextElementSibling || addRow(); }
      line.split("\t").forEach(function (v, k) { var f = fields(row)[at + k]; if (f) { f.value = v.trim(); fit(f); } });
    });
    changed();
  });
  form.addEventListener("submit", function () {
    form.elements.data.value = JSON.stringify(Array.from(body.rows).map(function (r) { return fields(r).map(function (f) { return f.value; }); }));
  });
});
