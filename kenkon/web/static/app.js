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
// 表が1つなら行の一覧、名前つきの表（data-sheet="作業" など）なら 名前 → 行の一覧 を data に入れて送る
document.querySelectorAll("form[data-table-form]").forEach(function (form) {
  function fields(row) { return Array.from(row.querySelectorAll("input, textarea")); }
  function fit(el) { if (el.tagName === "TEXTAREA") { el.style.height = "auto"; el.style.height = el.scrollHeight + 2 + "px"; } }
  function changed() { form.dispatchEvent(new Event("input", { bubbles: true })); }
  form.querySelectorAll("textarea").forEach(fit);
  form.querySelectorAll("textarea[data-key]").forEach(function (el) { el.addEventListener("input", function () { fit(el); }); });
  form.querySelectorAll("details").forEach(function (d) {      // 閉じていた間は高さを測れないので、開いたときに合わせる
    d.addEventListener("toggle", function () { d.querySelectorAll("textarea").forEach(fit); });
  });
  var sheets = Array.from(form.querySelectorAll("[data-sheet]"));
  sheets.forEach(function (sheet) {
    var body = sheet.querySelector("tbody");
    var blank = body.rows[body.rows.length - 1].cloneNode(true);
    function addRow() { var row = blank.cloneNode(true); body.appendChild(row); return row; }
    body.addEventListener("input", function (e) { fit(e.target); });
    var add = sheet.querySelector("[data-row-add]");      // ない表（写真）は、行を足さない
    if (add) { add.addEventListener("click", function () { fields(addRow())[0].focus(); }); }
    function next(row) { return row.nextElementSibling || (add ? addRow() : null); }
    body.addEventListener("click", function (e) {      // 上へ・下へ
      var row = e.target.closest("tr");
      if (e.target.hasAttribute("data-row-up") && row.previousElementSibling) { body.insertBefore(row, row.previousElementSibling); }
      else if (e.target.hasAttribute("data-row-down") && row.nextElementSibling) { body.insertBefore(row.nextElementSibling, row); }
      else { return; }
      e.target.focus(); row.scrollIntoView({ block: "nearest" }); changed();
    });
    body.addEventListener("click", function (e) {
      if (!e.target.hasAttribute("data-row-delete")) { return; }
      var row = e.target.closest("tr");
      var written = fields(row).some(function (f) { return f.value.trim(); });
      if (written && !window.confirm("この行を消しますか（「保存する」を押すまでは元のまま残ります）")) { return; }
      row.remove();
      if (!body.rows.length && add) { addRow(); }
      changed();
    });
    body.addEventListener("keydown", function (e) {      // Enter は送らずに下の行へ（日本語の変換中は除く）
      if (e.key !== "Enter" || e.isComposing || !e.target.matches("input, textarea")) { return; }
      e.preventDefault();
      var row = e.target.closest("tr"), at = fields(row).indexOf(e.target);
      var to = next(row);
      if (to) { fields(to)[at].focus(); }
    });
    body.addEventListener("paste", function (e) {
      var text = (e.clipboardData || window.clipboardData).getData("text").replace(/\r\n?/g, "\n").replace(/\n$/, "");
      if (!/[\t\n]/.test(text)) { return; }
      e.preventDefault();
      var row = e.target.closest("tr"), at = fields(row).indexOf(e.target);
      text.split("\n").forEach(function (line, i) {
        if (i && row) { row = next(row); }
        if (!row) { return; }
        line.split("\t").forEach(function (v, k) { var f = fields(row)[at + k]; if (f && f.type !== "checkbox") { f.value = v.trim(); fit(f); } });
      });
      changed();
    });
  });
  function rows(sheet) {
    return Array.from(sheet.querySelectorAll("tbody tr")).map(function (r) { return fields(r).map(function (f) { return f.type === "checkbox" && !f.checked ? "" : f.value; }); });
  }
  form.addEventListener("submit", function () {
    var named = {};
    sheets.forEach(function (s) { named[s.getAttribute("data-sheet")] = rows(s); });
    var single = form.querySelectorAll("[data-key]");      // 表のほかの欄（点検データの諸元など）
    if (single.length) {
      named["@"] = {};
      single.forEach(function (f) { if (!f.disabled) { named["@"][f.getAttribute("data-key")] = f.value; } });
    }
    form.elements.data.value = JSON.stringify("" in named ? named[""] : named);
  });
  // 様式の見取り図：セルを押すと、選んでいた「セル」の欄か、空いている行に番地を入れる
  var last = null;
  form.addEventListener("focusin", function (e) { last = e.target.hasAttribute("data-cell-input") ? e.target : e.target.closest(".form-grid") ? last : null; });
  form.querySelectorAll("[data-cell]").forEach(function (td) {
    td.addEventListener("click", function () {
      var at = td.getAttribute("data-cell"), all = Array.from(form.querySelectorAll("[data-cell-input]"));
      var to = all.find(function (f) { return f.value.trim().toUpperCase() === at; }) || (last && last.isConnected ? last : null);
      if (!to) { to = all.find(function (f) { return !fields(f.closest("tr")).some(function (x) { return x.value.trim(); }); }); }
      if (!to) { form.querySelector("[data-row-add]").click(); all = form.querySelectorAll("[data-cell-input]"); to = all[all.length - 1]; }
      to.value = at; changed();
      fields(to.closest("tr"))[1].focus();
    });
  });
});
// 位置図の切り出し：図の上をドラッグした範囲を、左・上・右・下（％）の欄に入れる（欄に数字を書いてもよい）
document.querySelectorAll("form[data-crop]").forEach(function (form) {
  var area = form.querySelector(".crop"), box = form.querySelector(".crop-box"), from = null;
  function get(n) { return Number(form.elements[n].value) || 0; }
  function draw() {
    box.hidden = !(get("x2") > get("x1") && get("y2") > get("y1")) || (get("x1") <= 0 && get("y1") <= 0 && get("x2") >= 100 && get("y2") >= 100);
    box.style.left = get("x1") + "%"; box.style.top = get("y1") + "%";
    box.style.width = get("x2") - get("x1") + "%"; box.style.height = get("y2") - get("y1") + "%";
  }
  function at(e) {
    var r = area.getBoundingClientRect();
    return [(e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height].map(function (v) { return Math.round(Math.min(1, Math.max(0, v)) * 1000) / 10; });
  }
  area.addEventListener("pointerdown", function (e) { if (e.button) { return; } from = at(e); area.setPointerCapture(e.pointerId); e.preventDefault(); });
  area.addEventListener("pointermove", function (e) {
    if (!from) { return; }
    var to = at(e);
    if (Math.abs(to[0] - from[0]) < 1 || Math.abs(to[1] - from[1]) < 1) { return; }      // 押しただけのときは変えない
    form.elements.x1.value = Math.min(from[0], to[0]); form.elements.x2.value = Math.max(from[0], to[0]);
    form.elements.y1.value = Math.min(from[1], to[1]); form.elements.y2.value = Math.max(from[1], to[1]);
    draw();
  });
  ["pointerup", "pointercancel"].forEach(function (n) { area.addEventListener(n, function () { from = null; }); });
  form.addEventListener("input", draw);
  form.querySelector("[data-crop-all]").addEventListener("click", function () {
    ["x1", "y1", "x2", "y2"].forEach(function (n, i) { form.elements[n].value = i < 2 ? 0 : 100; });
    draw();
  });
  draw();
});
