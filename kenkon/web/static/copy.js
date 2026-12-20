// 「コピー」ボタン：社内LANの http でも動くよう、選択してコピーする方法も使う
document.querySelectorAll("[data-copy]").forEach(function (btn) {
  btn.addEventListener("click", function () {
    var id = btn.getAttribute("data-copy");
    var area = document.getElementById(id);
    var result = document.querySelector('[data-copy-result="' + id + '"]');
    function done(ok) { if (result) { result.textContent = ok ? "コピーしました" : "コピーできませんでした。全選択（Ctrl+A）してコピー（Ctrl+C）してください"; } }
    if (navigator.clipboard && window.isSecureContext) {
      navigator.clipboard.writeText(area.value).then(function () { done(true); }, function () { done(false); });
    } else {
      area.removeAttribute("readonly"); area.select();
      var ok = false;
      try { ok = document.execCommand("copy"); } catch (e) { ok = false; }
      area.setAttribute("readonly", ""); done(ok);
    }
  });
});
