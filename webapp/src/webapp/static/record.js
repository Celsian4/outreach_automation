/* The search page's script. The page works without it (every control is a real form field and
   every list a real link); this opens and closes the menus, keeps their summaries current, and
   adds results in place. Wording here must match webapp/search.py, which writes the same
   summaries when the page is first sent. */
(function () {
  "use strict";
  document.documentElement.classList.add("js");

  function all(selector, root) {
    return Array.prototype.slice.call((root || document).querySelectorAll(selector));
  }

  function ready(start) {
    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start);
    else start();
  }

  function number(n) {
    return n.toLocaleString("en-US");
  }

  /* Put `text` on the clipboard and say so on the button for a moment. */
  function copyText(text, button) {
    var label = button.getAttribute("data-label") || button.textContent;
    button.setAttribute("data-label", label);
    function done() {
      button.textContent = "Copied";
      window.setTimeout(function () { button.textContent = label; }, 1500);
    }
    function fallback() {
      var area = document.createElement("textarea");
      area.value = text;
      area.setAttribute("readonly", "");
      document.body.appendChild(area);
      area.select();
      try { document.execCommand("copy"); done(); } catch (e) { button.textContent = "Couldn't copy"; }
      document.body.removeChild(area);
    }
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, fallback);
    else fallback();
  }

  // ---- menus --------------------------------------------------------------------------------

  function closeMenu(menu, refocus) {
    if (!menu.open) return;
    menu.open = false;
    if (refocus) menu.querySelector("summary").focus();
  }

  function setUpMenus() {
    var menus = all("details.menu");
    menus.forEach(function (menu) {
      menu.addEventListener("toggle", function () {
        if (menu.open) menus.forEach(function (other) { if (other !== menu) closeMenu(other); });
      });
      all(".done", menu).forEach(function (button) {
        button.addEventListener("click", function () { closeMenu(menu, true); });
      });
    });
    document.addEventListener("click", function (event) {
      menus.forEach(function (menu) { if (!menu.contains(event.target)) closeMenu(menu); });
    });
    document.addEventListener("keydown", function (event) {
      if (event.key !== "Escape") return;
      menus.forEach(function (menu) { closeMenu(menu, menu.contains(document.activeElement)); });
    });
  }

  // ---- Search in ----------------------------------------------------------------------------

  function setUpSources() {
    var boxes = all('input[name="source"]');
    var everything = document.getElementById("all-sources");
    var summary = document.getElementById("sources-summary");
    var count = document.getElementById("sources-count");
    var slot = document.getElementById("source-slot");
    var hint = document.getElementById("source-hint");
    if (!boxes.length || !summary) return;

    function update() {
      var chosen = boxes.filter(function (box) { return box.checked; });
      var n = chosen.length, m = boxes.length;
      if (n === m) summary.textContent = m === 1 ? boxes[0].getAttribute("data-label") : "All " + m + " sources";
      else if (n === 0) summary.textContent = "No sources";
      else summary.textContent = n + " of " + m + " sources";
      if (count) count.textContent = n + " of " + m + " selected";
      if (everything) {
        everything.checked = n === m;
        everything.indeterminate = n > 0 && n < m;
      }
    }

    function note(row) {
      if (!slot || row.classList.contains("noted")) return;
      all(".source-row.noted").forEach(function (other) { other.classList.remove("noted"); });
      row.classList.add("noted");
      slot.textContent = "";
      all(".source-note > *", row).forEach(function (part) { slot.appendChild(part.cloneNode(true)); });
      if (hint) hint.hidden = true;
    }

    boxes.forEach(function (box) {
      var row = box.closest(".source-row");
      box.addEventListener("change", function () { update(); note(row); });
      row.addEventListener("mouseenter", function () { note(row); });
      row.addEventListener("focusin", function () { note(row); });
    });
    if (everything) {
      everything.addEventListener("change", function () {
        var on = everything.checked;
        boxes.forEach(function (box) { box.checked = on; });
        update();
      });
    }
    update();
  }

  // ---- Years --------------------------------------------------------------------------------

  function setUpYears() {
    var from = document.getElementById("year-from"), to = document.getElementById("year-to");
    var summary = document.getElementById("years-summary");
    var strip = document.getElementById("strip");
    if (!from || !to || !summary) return;

    function year(input) {
      var text = input.value.trim();
      return /^\d{1,4}$/.test(text) && Number(text) > 0 ? Number(text) : null;
    }

    function share(part, whole) {
      return String(Math.round(10000 * part / whole) / 100) + "%";
    }

    function update() {
      var low = year(from), high = year(to), swap;
      if (low && high && low > high) { swap = low; low = high; high = swap; }
      if (low && high) summary.textContent = low === high ? String(low) : low + " to " + high;
      else if (low) summary.textContent = "From " + low;
      else if (high) summary.textContent = "Up to " + high;
      else summary.textContent = "All years";
      if (!strip) return;
      var first = Number(strip.getAttribute("data-first")), last = Number(strip.getAttribute("data-last"));
      var slots = last + 1 - first;
      var start = Math.min(Math.max(low || first, first), last + 1);
      var end = Math.min(Math.max((high || last) + 1, start), last + 1);
      all("rect.chosen", strip).forEach(function (band) {
        band.setAttribute("x", share(start - first, slots));
        band.setAttribute("width", share(end - start, slots));
      });
    }

    [from, to].forEach(function (input) {
      input.addEventListener("input", function () {
        var digits = input.value.replace(/\D/g, "").slice(0, 4);
        if (digits !== input.value) input.value = digits;
        update();
      });
    });
    all(".pick").forEach(function (pick) {
      pick.addEventListener("click", function () {
        from.value = pick.getAttribute("data-from");
        to.value = pick.getAttribute("data-to");
        update();
      });
    });
    update();
  }

  // ---- More options -------------------------------------------------------------------------

  function setUpMore() {
    var toggle = document.getElementById("more-toggle"), options = document.getElementById("more-options");
    if (!toggle || !options) return;
    var kept = null;
    try { kept = window.sessionStorage.getItem("record-more"); } catch (e) { kept = null; }

    function show(open) {
      options.classList.toggle("open", open);
      toggle.setAttribute("aria-expanded", open ? "true" : "false");
    }

    if (kept === "1" || kept === "0") show(kept === "1");
    toggle.addEventListener("click", function () {
      var open = !options.classList.contains("open");
      show(open);
      try { window.sessionStorage.setItem("record-more", open ? "1" : "0"); } catch (e) { /* not kept, that's all */ }
    });

    var mix = document.getElementById("mix"), readout = document.getElementById("mix-text");
    if (mix && readout) {
      var say = function () {
        var value = Number(mix.value), text;
        if (value <= 0) text = "Exact words only";
        else if (value >= 100) text = "Meaning only";
        else text = "Meaning " + (value / 100).toFixed(2) + ", exact words " + ((100 - value) / 100).toFixed(2);
        readout.textContent = text;
        mix.setAttribute("aria-valuetext", text);
      };
      mix.addEventListener("input", say);
      say();
    }

    var kinds = all('input[name="kind"]'), kindSummary = document.getElementById("kinds-summary");
    if (kinds.length && kindSummary) {
      var sayKinds = function () {
        var on = kinds.filter(function (box) { return box.checked; });
        var privateOff = kinds.some(function (box) { return box.value === "private-law" && !box.checked; });
        if (on.length === kinds.length) kindSummary.textContent = "All kinds";
        else if (on.length === kinds.length - 1 && privateOff) kindSummary.textContent = "All but private laws";
        else kindSummary.textContent = on.length + " of " + kinds.length + " kinds";
      };
      kinds.forEach(function (box) { box.addEventListener("change", sayKinds); });
      sayKinds();
    }
  }

  // ---- the form -----------------------------------------------------------------------------

  function setUpForm() {
    var form = document.getElementById("search-form");
    if (!form) return;
    var question = document.getElementById("q"), go = document.getElementById("go");
    var options = document.getElementById("more-options");

    question.addEventListener("keydown", function (event) {
      if (event.key !== "Enter" || event.shiftKey || event.isComposing) return;
      event.preventDefault();
      if (form.requestSubmit) form.requestSubmit(go); else go.click();
    });

    /* A menu with nothing ticked would be searched as if everything were: ask instead. */
    function needs(menu) {
      var boxes = all('input[type="checkbox"][name]', menu);
      if (!boxes.length || boxes.some(function (box) { return box.checked; })) return false;
      if (menu.id === "kinds-menu") return all('input[name="source"]').some(function (box) {
        return box.checked && box.hasAttribute("data-kinds");
      });
      return true;
    }

    function clearNeeds() {
      all("details.menu[data-need]", form).forEach(function (menu) {
        if (!needs(menu)) all(".need", menu).forEach(function (line) { line.hidden = true; });
      });
    }

    form.addEventListener("change", clearNeeds);
    form.addEventListener("submit", function (event) {
      var missing = all("details.menu[data-need]", form).filter(needs)[0];
      if (missing) {
        event.preventDefault();
        var line = missing.querySelector(".need");
        line.textContent = missing.getAttribute("data-need");
        line.hidden = false;
        if (options && options.contains(missing)) {
          options.classList.add("open");
          var toggle = document.getElementById("more-toggle");
          if (toggle) toggle.setAttribute("aria-expanded", "true");
        }
        missing.open = true;
        missing.querySelector("summary").focus();
        return;
      }
      go.textContent = "Searching\u2026";
      go.setAttribute("aria-busy", "true");
    });
    window.addEventListener("pageshow", function () {
      go.textContent = "Search";
      go.removeAttribute("aria-busy");
    });
  }

  // ---- results ------------------------------------------------------------------------------

  function setUpResults() {
    var copyAll = document.getElementById("copy-citations"), block = document.getElementById("citations");
    if (copyAll && block) {
      copyAll.addEventListener("click", function () { copyText(block.textContent.trim(), copyAll); });
    }
    document.addEventListener("click", function (event) {
      var button = event.target.closest ? event.target.closest(".copy-citation") : null;
      if (button) copyText(button.getAttribute("data-citation"), button);
    });

    /* The whole-debate page links back to the results it was opened from, filters and all.
       (The site sends no Referer, so the results page leaves its own address for it.) */
    function remember() {
      if (window.location.pathname !== "/record/results") return;
      try { window.sessionStorage.setItem("record-results", window.location.pathname + window.location.search); } catch (e) { /* the plain link still works */ }
    }
    remember();
    var back = document.querySelector("a.back"), last = null;
    try { last = window.sessionStorage.getItem("record-results"); } catch (e) { last = null; }
    if (back && last && last.indexOf("/record/results?") === 0) {
      back.href = last;
      back.textContent = "Back to the results";
    }

    var more = document.getElementById("more"), cards = document.getElementById("cards");
    if (!more || !cards || !window.fetch) return;
    more.addEventListener("click", function (event) {
      if (event.metaKey || event.ctrlKey || event.shiftKey || event.button) return;
      event.preventDefault();
      if (more.getAttribute("aria-busy") === "true") return;
      var shown = Number(more.getAttribute("data-shown")), per = Number(more.getAttribute("data-per"));
      var label = more.textContent;
      more.setAttribute("aria-busy", "true");
      more.textContent = "Loading\u2026";
      window.fetch(more.getAttribute("data-fragment") + "&start=" + shown, {credentials: "same-origin"})
        .then(function (response) {
          if (!response.ok) throw new Error("status " + response.status);
          return response.text().then(function (html) {
            return {html: html, total: Number(response.headers.get("X-Record-Total")),
                    line: response.headers.get("X-Record-Line")};
          });
        })
        .then(function (answer) {
          var holder = document.createElement("template");
          holder.innerHTML = answer.html;
          var added = all(".result", holder.content);
          if (!added.length) throw new Error("nothing came back");
          cards.appendChild(holder.content);
          shown += added.length;
          if (block) {
            added.forEach(function (card) {
              all(".citation", card).forEach(function (c) { block.textContent += c.textContent + "\n"; });
            });
          }
          var line = document.getElementById("results-line");
          if (line && answer.line) line.textContent = answer.line;
          var here = new URL(window.location.href);
          here.searchParams.set("shown", String(shown));
          window.history.replaceState(null, "", here.pathname + here.search);
          remember();
          var sheet = document.getElementById("export");
          if (sheet) {
            var out = new URL(sheet.href);
            out.searchParams.set("shown", String(shown));
            sheet.href = out.pathname + out.search;
          }
          var left = answer.total - shown;
          more.removeAttribute("aria-busy");
          if (left > 0) {
            var next = new URL(more.href);
            next.searchParams.set("shown", String(shown + per));
            more.href = next.pathname + next.search;
            more.setAttribute("data-shown", String(shown));
            more.textContent = "Show the next " + number(Math.min(per, left));
          } else {
            more.hidden = true;
          }
          added[0].setAttribute("tabindex", "-1");
          added[0].focus({preventScroll: true});
        })
        .catch(function () {
          more.textContent = label;
          window.location.assign(more.href);   // the plain link does the same without the script
        });
    });
  }

  ready(function () {
    setUpMenus();
    setUpSources();
    setUpYears();
    setUpMore();
    setUpForm();
    setUpResults();
  });
})();
