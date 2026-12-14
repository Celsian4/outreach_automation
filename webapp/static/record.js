(function () {
  var button = document.getElementById("copy-citations");
  var block = document.getElementById("citations");
  if (!button || !block) return;
  button.addEventListener("click", function () {
    var text = block.textContent.trim();
    var done = function () { button.textContent = "Copied"; };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(done);
    } else {
      var range = document.createRange();
      range.selectNodeContents(block);
      var sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      document.execCommand("copy");
      done();
    }
  });
})();
