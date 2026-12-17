// Polls a running check/build and reloads the batch page when it finishes.
(function () {
  "use strict";
  var box = document.getElementById("run-status");
  if (!box || box.getAttribute("data-state") !== "running") {
    return;
  }
  var url = box.getAttribute("data-status-url");
  var bar = document.getElementById("run-progress");
  var text = document.getElementById("run-text");

  function poll() {
    fetch(url, { credentials: "same-origin", headers: { "Accept": "application/json" } })
      .then(function (r) {
        if (r.status === 404 || r.status === 401) {
          // The batch was deleted (or the session ended): stop polling.
          window.location.assign("/");
          return null;
        }
        if (!r.ok) { throw new Error(String(r.status)); }
        return r.json();
      })
      .then(function (s) {
        if (s === null) { return; }
        if (s.state !== "running") {
          window.location.reload();
          return;
        }
        if (s.total > 0) {
          bar.max = s.total;
          bar.value = s.done;
          text.textContent = "Running: " + s.done + " of " + s.total + " emails...";
        }
        window.setTimeout(poll, 1000);
      })
      .catch(function () { window.setTimeout(poll, 5000); });
  }
  window.setTimeout(poll, 1000);
})();
