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
// 業務の画面：まとまりの開け閉めを覚える（このブラウザの中だけ）、リンク先のボタンがあるまとまりを開く、言葉でボタンをさがす
(function () {
  function read(key) { try { return window.localStorage.getItem(key); } catch (e) { return null; } }
  function save(key, value) { try { window.localStorage.setItem(key, value); } catch (e) { /* 覚えられなくても使える */ } }
  var kept = Array.from(document.querySelectorAll("details[data-keep]"));
  var finding = false;
  function restore(d) { d.open = read("open:" + d.getAttribute("data-keep")) === "1"; }
  kept.forEach(function (d) {
    restore(d);
    d.querySelector("summary").addEventListener("click", function () {      // 人が開け閉めしたときだけ覚える（この時点では開け閉めの前）
      if (!finding) { save("open:" + d.getAttribute("data-keep"), d.open ? "0" : "1"); }
    });
  });
  var box = document.querySelector("[data-find]");
  var said = document.querySelector("[data-find-said]");
  function plain(text) { return text.normalize("NFKC").toLowerCase(); }
  function find() {
    var words = plain(box.value).split(/\s+/).filter(Boolean);
    var count = 0;
    finding = words.length > 0;
    document.querySelectorAll("details.group").forEach(function (g) {
      var hits = 0;
      g.querySelectorAll(".actions > form").forEach(function (f) {
        var text = plain(f.textContent);
        var hit = words.every(function (w) { return text.indexOf(w) >= 0; });
        f.hidden = !hit;
        if (hit) { hits += 1; }
      });
      g.hidden = hits === 0;
      if (finding) { g.open = hits > 0; } else { restore(g); }
      count += hits;
    });
    said.textContent = finding ? (count ? count + "件" : "見つかりません。ほかの言葉でさがしてください") : "";
  }
  if (box) {
    box.addEventListener("input", find);
    box.addEventListener("keydown", function (e) { if (e.key === "Escape") { box.value = ""; find(); } });
    if (box.value) { find(); }
  }
  function show(hash) {
    var el = hash.length > 1 && document.getElementById(decodeURIComponent(hash.slice(1)));
    if (!el) { return; }
    var group = el.closest("details");
    if (!group) { el.scrollIntoView({ block: "center" }); return; }
    if (box && box.value) { box.value = ""; find(); }
    group.open = true;
    el.scrollIntoView({ block: "center" });
  }
  document.addEventListener("click", function (e) {
    var a = e.target.closest && e.target.closest('a[href^="#act-"]');
    if (a) { window.setTimeout(function () { show(a.getAttribute("href")); }, 0); }
  });
  show(window.location.hash);
})();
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
// 業務台帳：発注者資料のページを横に出し、書いた欄の出典にそのページを足す
document.querySelectorAll("[data-paper]").forEach(function (box) {
  var base = box.dataset.paper, form = box.parentNode.querySelector("form"), file = box.querySelector("[data-paper-file]");
  var img = box.querySelector("img"), area = box.querySelector(".paper-page"), note = box.querySelector("[data-paper-note]");
  var words = box.querySelector("details"), write = box.querySelector("[data-paper-source]"), said = box.querySelector("[data-paper-target]");
  var at = 1, total = 0, turns = {}, asked = 0, key = "";      // 向きはページごとに覚える（表紙だけ横向き、などがある）
  var KEYS = { "着手": "履行期間", "完了": "履行期間", "打合せ回数": "打合せ", "打合せ時期": "打合せ", "主任技術者": "体制", "照査技術者": "体制", "担当技術者": "体制",
    "個人情報管理責任者": "体制", "情報管理責任者": "体制", "監督職員の電話": "監督職員" };
  function url(path, extra) { return base + path + "?file=" + encodeURIComponent(file.value) + "&page=" + at + (extra || ""); }
  function picture() { img.src = url("/locmap/image", "&rotate=" + (turns[file.value + at] || 0) + "&size=" + (area.classList.contains("big") ? 2400 : 1400)); }
  function show(no) {
    var mine = ++asked;
    at = no;
    fetch(url("/ledger/page")).then(function (r) { if (!r.ok) { throw new Error(); } return r.json(); }).then(function (d) {
      if (mine !== asked) { return; }      // 続けて押したときは、最後に押したページだけを出す
      at = d.no; total = d.total;
      box.querySelector("[data-paper-no]").textContent = total ? "p." + at + " / " + total : "";
      note.textContent = d.note; words.hidden = !d.text; words.querySelector("pre").textContent = d.text;
      if (!d.image) { words.open = true; }
      area.hidden = img.hidden = !d.image;
      if (d.image) { img.alt = file.value + " p." + at; picture(); }
      area.scrollTop = 0;
    }).catch(function () { if (mine === asked) { note.textContent = "資料を読めませんでした。画面を開き直してください"; } });
  }
  file.addEventListener("change", function () { show(1); });
  box.querySelectorAll("[data-paper-go]").forEach(function (b) {
    b.addEventListener("click", function () { var to = at + Number(b.dataset.paperGo); if (to >= 1 && to <= total) { show(to); } });
  });
  box.querySelector("[data-paper-turn]").addEventListener("click", function () { var k = file.value + at; turns[k] = ((turns[k] || 0) + 90) % 360; picture(); });
  box.querySelector("[data-paper-zoom]").addEventListener("click", function () { this.textContent = area.classList.toggle("big") ? "全体を見る" : "大きくする"; picture(); });
  form.addEventListener("focusin", function (e) {
    var sheet = e.target.closest("[data-source]"), name = sheet ? sheet.dataset.source : e.target.name;
    if (!name || name === "出典" || e.target.tagName === "BUTTON") { return; }
    key = KEYS[name] || name; write.disabled = false; said.textContent = "書く項目：" + key;
  });
  write.addEventListener("click", function () {
    var out = form.elements["出典"], page = file.selectedOptions[0].textContent.replace(/\.[^.\/]+$/, "") + " p." + at;
    var lines = out.value.split("\n").filter(function (x) { return x.trim(); });
    var hit = lines.findIndex(function (x) { return x.split(/[:：]/)[0].trim() === key; });
    if (hit < 0) { lines.push(key + ": " + page); }
    else {
      var old = lines[hit].replace(/^[^:：]*[:：]\s*/, "").trim();
      if (old.split("、").indexOf(page) >= 0) { said.textContent = key + " の出典には、もう書いてあります"; return; }
      lines[hit] = key + ": " + (old ? old + "、" : "") + page;
    }
    out.value = lines.join("\n");
    form.dispatchEvent(new Event("input", { bubbles: true }));
    said.textContent = "出典に書きました：" + key + "（" + page + "）";
  });
  // 資料から読み取った候補の「ページを見る」
  document.querySelectorAll("[data-look]").forEach(function (b) {
    b.addEventListener("click", function () { file.value = b.dataset.look; show(Number(b.dataset.lookPage)); if (window.innerWidth <= 1000) { box.scrollIntoView({ block: "start" }); } });
  });
  show(1);
});
// 業務台帳：資料から読み取った候補を欄に入れる（もう一度押すと、入れる前に戻す）
document.querySelectorAll("[data-found]").forEach(function (box) {
  var form = document.querySelector("form[data-table-form]"), said = box.querySelector("[data-pick-said]");
  var sheet = form.querySelector('[data-source="業務内容"]');
  function cells(row) { return Array.from(row.querySelectorAll("input")); }
  function table() { return Array.from(sheet.querySelectorAll("tbody tr")).map(function (r) { return cells(r).map(function (f) { return f.value; }); }); }
  function get(name) { return name === "業務内容" ? table() : form.elements[name].value; }
  function put(name, value) {
    if (name !== "業務内容") { form.elements[name].value = value; return; }
    while (sheet.querySelectorAll("tbody tr").length < value.length) { sheet.querySelector("[data-row-add]").click(); }
    sheet.querySelectorAll("tbody tr").forEach(function (r, i) { cells(r).forEach(function (f, k) { f.value = value[i] ? value[i][k] || "" : ""; }); });
  }
  function cite(key, source) {      // 出典の1行を、この資料とページにする（着手と完了のように同じ項目の2つ目は足す）
    var out = form.elements["出典"], lines = out.value.split("\n").filter(function (x) { return x.trim(); });
    var hit = lines.findIndex(function (x) { return x.split(/[:：]/)[0].trim() === key; });
    if (hit < 0) { lines.push(key + ": " + source); } else if (lines[hit].indexOf(source) < 0) { lines[hit] += (/[:：]\s*$/.test(lines[hit]) ? " " : "、") + source; }
    out.value = lines.join("\n");
  }
  function pick(b) {
    var d = JSON.parse(b.dataset.pick);
    b.undo = { value: get(d.field), source: form.elements["出典"].value };
    put(d.field, d.value); cite(d.key, d.source);
    b.cited = form.elements["出典"].value; b.textContent = "もとに戻す";
    return d.field;
  }
  function done(text) { said.textContent = text; form.dispatchEvent(new Event("input", { bubbles: true })); }
  box.querySelectorAll("[data-pick]").forEach(function (b) {
    b.addEventListener("click", function () {
      var name = JSON.parse(b.dataset.pick).field;
      if (b.undo) {
        put(name, b.undo.value);
        if (form.elements["出典"].value === b.cited) { form.elements["出典"].value = b.undo.source; }      // 後で出典を変えていれば、出典はそのまま
        b.undo = null; b.textContent = "欄に入れる"; done(name + " を入れる前に戻しました（出典の欄も確かめてください）"); return;
      }
      pick(b); done(name + " の欄に入れました（まだ保存していません）");
    });
  });
  box.querySelector("[data-pick-blank]") && box.querySelector("[data-pick-blank]").addEventListener("click", function () {
    var names = [];
    box.querySelectorAll("[data-pick][data-blank]").forEach(function (b) {
      var name = JSON.parse(b.dataset.pick).field, now = get(name);
      if (b.undo || names.indexOf(name) >= 0 || (Array.isArray(now) ? now.some(function (r) { return r.some(function (x) { return x.trim(); }); }) : now.trim() && now.indexOf("[要確認") !== 0)) { return; }
      names.push(pick(b));
    });
    done(names.length ? names.join("、") + " の欄に入れました。資料と見比べてから保存してください（まだ保存していません）" : "空欄の欄に入れられる候補はありません");
  });
});

document.querySelectorAll("[data-carry-all]").forEach(function (b) {
  b.hidden = false;
  b.addEventListener("click", function () {
    b.closest("[data-carry-group]").querySelectorAll("input[name=pick]").forEach(function (x) { x.checked = true; });
  });
});
