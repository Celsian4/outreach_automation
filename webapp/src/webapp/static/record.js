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

  // ---- See it on the page -------------------------------------------------------------------

  var NO_IMAGE = "The page image couldn't be loaded, so here is the text.";   // as webapp/pagepane.py says it
  var SVG = "http://www.w3.org/2000/svg";

  function el(tag, className, text) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined && text !== null) node.textContent = text;
    return node;
  }

  function box(kind, b) {
    var rect = document.createElementNS(SVG, "rect");
    rect.setAttribute("class", kind);
    rect.setAttribute("x", b[0]);
    rect.setAttribute("y", b[1]);
    rect.setAttribute("width", Math.max(0, b[2] - b[0]));
    rect.setAttribute("height", Math.max(0, b[3] - b[1]));
    return rect;
  }

  function setUpPane() {
    var pane = document.getElementById("pane");
    if (!pane || !window.fetch) return;
    var home = pane.parentNode;                                   // beside the results, in a wide window
    var narrow = window.matchMedia("(max-width: 1099px)");
    var state = null;                                             // what the pane is showing
    var asked = 0;                                                // only the latest answer is drawn
    pane.setAttribute("tabindex", "-1");

    /* How wide the page is beside the results. The line between them (#pane-edge) is dragged, or
       moved with the arrow keys, to change it; a double click (or Enter) puts it back. The width
       is kept as a share of the room the two have, so it suits a window of another size, and is
       remembered in this browser. Until it is moved, the page opens at the width the Settings
       page names (data-wide, in percent; 0 is the stylesheet's own width). The stylesheet keeps
       both columns wide enough to use, whatever share is asked for. */
    var edge = document.getElementById("pane-edge");
    var WIDE_KEY = "record.pane.wide", KEY_STEP = 40;
    var usual = parseInt(pane.getAttribute("data-wide"), 10) / 100;
    var wide = remembered();

    function share(value) {                                       // a usable share, or null
      return isFinite(value) && value >= 0.05 && value <= 0.95 ? value : null;
    }

    function remembered() {
      var kept = null;
      try { kept = window.localStorage.getItem(WIDE_KEY); } catch (e) { /* no storage: the usual width */ }
      return share(parseFloat(kept)) || share(usual);
    }

    function remember() {
      try {
        if (wide === null || wide === share(usual)) window.localStorage.removeItem(WIDE_KEY);
        else window.localStorage.setItem(WIDE_KEY, wide.toFixed(4));
      } catch (e) { /* remembered until the page is left */ }
    }

    function beside() {                                           // is the page beside the results just now?
      return Boolean(edge) && !pane.hidden && pane.parentNode === home && !narrow.matches;
    }

    function room() {                                             // the room the results and the page share
      var box = home.getBoundingClientRect(), look = window.getComputedStyle(home);
      var right = box.right - parseFloat(look.paddingRight);
      return {right: right, width: right - box.left - parseFloat(look.paddingLeft)};
    }

    function fit() {
      if (!edge) return;
      edge.hidden = !beside();
      var sized = beside() && wide !== null;
      home.classList.toggle("sized", sized);
      if (sized) home.style.setProperty("--pane-wide", (wide * 100).toFixed(2) + "%");
      else home.style.removeProperty("--pane-wide");
      if (!beside()) return;
      var percent = Math.round(100 * pane.getBoundingClientRect().width / room().width);
      edge.setAttribute("aria-valuenow", String(percent));
      edge.setAttribute("aria-valuetext", "Page " + percent + " percent of the width");
    }

    /* A new width moves things: the page gets taller, and the results wrap differently. Keep the
       passage where it was in the pane (or, scrolled away from it, whatever was a third of the
       way down), and its result where it was in the window. */
    function reading() {
      var card = state && state.card, at = card ? card.getBoundingClientRect() : null;
      var spot = {card: at && at.bottom > 0 && at.top < window.innerHeight ? card : null, top: at ? at.top : 0, sheet: null};
      var sheet = pane.querySelector(".sheet");
      if (!sheet || pane.classList.contains("editing")) return spot;
      var box = sheet.getBoundingClientRect(), frame = pane.getBoundingClientRect(), line = sheet.querySelector(".band");
      if (!box.height) return spot;
      var y = line ? line.getBoundingClientRect().top : -1;
      if (y < pane.querySelector(".pane-top").getBoundingClientRect().bottom || y > frame.bottom) y = frame.top + frame.height / 3;
      spot.sheet = sheet;
      spot.part = (y - box.top) / box.height;
      spot.down = y - frame.top;
      return spot;
    }

    function keepReading(spot) {
      if (spot.card) window.scrollBy(0, spot.card.getBoundingClientRect().top - spot.top);
      if (!spot.sheet || !spot.sheet.isConnected) return;
      var box = spot.sheet.getBoundingClientRect();
      pane.scrollTop += box.top + spot.part * box.height - pane.getBoundingClientRect().top - spot.down;
    }

    function widen(to, spot) {                                    // `to`: the page's width in pixels
      home.classList.add("sized");                                // the room is measured as it will be
      wide = Math.min(0.95, Math.max(0.05, to / room().width));
      fit();
      keepReading(spot);
    }

    function settle() {                                           // what the stylesheet allowed is what is kept
      if (wide !== null && beside()) wide = share(pane.getBoundingClientRect().width / room().width) || wide;
      fit();
      remember();
      sharpen();
    }

    /* The page's picture comes in a few widths (answer.widths, the first the standard one): the
       one that fills the page as it is shown now, on this screen. */
    function across(answer, shown) {
      var widths = answer.widths || [], need = shown * Math.min(window.devicePixelRatio || 1, 2), best = 0;
      for (var i = 0; i < widths.length; i += 1) {
        best = widths[i];
        if (best >= need) break;
      }
      return best;
    }

    function pictureAt(answer, width) {
      return width && width !== answer.widths[0] ? answer.image + "&w=" + width : answer.image;
    }

    function sharpen() {                                          // a wider page gets a sharper picture
      var image = pane.querySelector(".sheet img"), answer = state && state.answer;
      if (!image || !answer || pane.hidden) return;
      var want = across(answer, image.clientWidth), had = image.getAttribute("data-across");
      if (want <= Number(had)) return;                            // never back to a coarser one
      image.setAttribute("data-across", String(want));
      var next = new window.Image();
      next.addEventListener("load", function () {                 // swapped once it is here: no blank page
        if (image.isConnected && Number(image.getAttribute("data-across")) === want) image.src = next.src;
      });
      next.addEventListener("error", function () {                // asked for again at the next change
        if (image.getAttribute("data-across") === String(want)) image.setAttribute("data-across", had);
      });
      next.src = pictureAt(answer, want);
    }

    if (edge) {
      edge.title = "Drag to change the width of the page. Double-click to put it back.";
      var drag = null;
      edge.addEventListener("pointerdown", function (event) {
        if (event.button !== 0 || event.ctrlKey || !beside()) return;   // ctrl-click is a Mac's right click
        event.preventDefault();                                   // no text is selected by the drag
        edge.focus({preventScroll: true});
        edge.setPointerCapture(event.pointerId);
        drag = {id: event.pointerId, from: event.clientX, moved: false, spot: reading(), frame: 0, x: event.clientX};
      });
      edge.addEventListener("pointermove", function (event) {
        if (!drag || event.pointerId !== drag.id) return;
        if (!(event.buttons & 1)) { drop(event); return; }        // let go somewhere this page couldn't see
        if (!drag.moved && Math.abs(event.clientX - drag.from) < 3) return;   // a click is not a drag
        if (!drag.moved) {
          drag.moved = true;
          edge.classList.add("dragging");
          document.documentElement.classList.add("pane-dragging");
        }
        drag.x = event.clientX;
        if (drag.frame) return;
        drag.frame = window.requestAnimationFrame(function () {
          if (!drag) return;
          drag.frame = 0;
          home.classList.add("sized");                            // measured as it will be
          widen(room().right - drag.x - edge.offsetWidth / 2, drag.spot);
        });
      });
      var drop = function (event) {
        if (!drag || event.pointerId !== drag.id) return;
        var moved = drag.moved;
        if (drag.frame) window.cancelAnimationFrame(drag.frame);
        if (moved) {
          home.classList.add("sized");                            // measured as it will be
          widen(room().right - drag.x - edge.offsetWidth / 2, drag.spot);
        }
        drag = null;
        edge.classList.remove("dragging");
        document.documentElement.classList.remove("pane-dragging");
        if (moved) settle();
      };
      edge.addEventListener("pointerup", drop);
      edge.addEventListener("pointercancel", drop);
      edge.addEventListener("lostpointercapture", drop);
      var putBack = function () {
        var spot = reading();
        wide = share(usual);
        fit();
        keepReading(spot);
        remember();
        sharpen();
      };
      edge.addEventListener("dblclick", putBack);
      edge.addEventListener("keydown", function (event) {
        if (!beside() || event.altKey || event.ctrlKey || event.metaKey) return;
        var now = pane.getBoundingClientRect().width;
        var to = {ArrowLeft: now + KEY_STEP, ArrowRight: now - KEY_STEP, Home: room().width, End: 0}[event.key];
        if (event.key === "Enter") putBack();
        else if (to === undefined) return;
        else {
          widen(to, reading());
          settle();
        }
        event.preventDefault();
      });
      var refit = 0;
      window.addEventListener("resize", function () {
        window.clearTimeout(refit);
        refit = window.setTimeout(function () { fit(); sharpen(); }, 150);
      });
    }

    /* A correction typed and not saved: ask before it is lost. */
    function dirty() {
      return Boolean(state && state.draft && state.draft.value !== state.draft.original);
    }

    function mayLeave() {
      return !dirty() || window.confirm("Leave without saving your correction?");
    }

    window.addEventListener("beforeunload", function (event) {
      if (dirty()) { event.preventDefault(); event.returnValue = ""; }
    });

    function close() {
      if (!mayLeave()) return;
      var spot = beside() ? reading() : null;
      pane.hidden = true;
      fit();
      if (spot) keepReading({card: spot.card, top: spot.top});
      asked += 1;
      if (!state) return;
      if (state.card) state.card.classList.remove("showing");
      state.button.focus();
      state = null;
    }

    function top() {
      var head = el("div", "pane-head");
      var words = el("div");
      words.appendChild(el("div", "pane-cite", state.citation));
      if (state.heading) words.appendChild(el("div", "pane-sub", state.heading));
      var shut = el("button", "pane-close", "Close");
      shut.type = "button";
      shut.setAttribute("aria-label", "Close the page");
      shut.addEventListener("click", close);
      head.appendChild(words);
      head.appendChild(shut);
      return head;
    }

    function plain(text) {
      pane.textContent = "";
      pane.appendChild(top());
      pane.appendChild(el("p", "pane-wait", text));
    }

    /* The passage in the page itself (the whole debate shows all of it; a result an excerpt). */
    function refresh(card, answer) {
      if (!card || card.hasAttribute("data-joined")) return;       // see refreshJoined
      var button = all(".see-page", card).filter(function (b) { return b.getAttribute("data-passage") === answer.passage; })[0];
      var cite = button && button.closest(".cite"), said = cite && cite.previousElementSibling;
      if (!cite) return;
      if (card.classList.contains("passage")) card.querySelector("blockquote").innerHTML = answer.text;   // escaped by the site
      if (!said || !said.classList.contains("corrected")) {
        said = el("p", "corrected");
        cite.parentNode.insertBefore(said, cite);
      }
      said.textContent = answer.corrected || "";
      said.hidden = !answer.corrected;
    }

    function refreshOthers(passages) {
      all(".result.passage .see-page").forEach(function (button) {
        var passage = button.getAttribute("data-passage");
        if (passages.indexOf(passage) < 0) return;
        ask(null, true, passage, button.getAttribute("data-q")).then(function (answer) {
          answer.passage = passage;
          refresh(button.closest(".result"), answer);
        }).catch(function () { /* right again when the page is opened next */ });
      });
    }

    /* A project's texts that are made of several passages: only the site can put them together. */
    function refreshJoined() {
      var joined = all(".result[data-joined]");
      if (!joined.length) return;
      window.fetch(window.location.pathname + window.location.search, {credentials: "same-origin"})
        .then(function (response) {
          if (!response.ok) throw new Error("status " + response.status);
          return response.text();
        })
        .then(function (html) {
          var page = new DOMParser().parseFromString(html, "text/html");
          joined.forEach(function (card) {
            var now = page.getElementById(card.id);
            if (!now) return;
            ["blockquote", ".corrected"].forEach(function (part) {
              card.querySelector(part).replaceWith(document.importNode(now.querySelector(part), true));
            });
          });
        })
        .catch(function () { /* right again when the page is opened next */ });
    }

    function send(button) {
      var mine = state, draft = state.draft, form = new URLSearchParams();
      if (draft.saving) return;
      form.set("p", mine.passage);
      if (mine.to) form.set("to", mine.to);                        // passages in a row, corrected as one text
      form.set("base", draft.base);
      form.set("csrf", draft.csrf);
      form.set("text", draft.value);
      draft.saving = true;
      hold(true);
      button.textContent = "Saving\u2026";
      button.disabled = true;
      function hold(on) {                                          // what is typed now would not be in the save
        var area = pane.querySelector("#correct-text");
        if (area && state === mine) area.readOnly = on;
      }
      function failed(text) {
        draft.saving = false;
        draft.problem = text;
        hold(false);
        if (state !== mine) return;
        all(".pane-edit .problem", pane).forEach(function (line) { line.textContent = text; line.hidden = false; });
        all(".pane-edit .save", pane).forEach(function (b) { b.textContent = "Save"; b.disabled = false; });
      }
      window.fetch("/record/correct", {method: "POST", body: form, credentials: "same-origin", redirect: "error"})
        .then(function (response) {
          return response.json().then(function (said) { return {ok: response.ok, said: said}; });
        })
        .then(function (got) {
          if (!got.ok) { failed(got.said.message); return; }
          draft.saving = false;
          mine.draft = null;
          if (state !== mine) return;
          mine.said = got.said.message;
          mine.fresh = true;
          refreshOthers(got.said.passages.slice(1));
          refreshJoined();
          load(mine.page);
        })
        .catch(function () { failed("This couldn't be saved. Copy your text, reload the page and try again."); });
    }

    function editor() {
      var draft = state.draft, form = el("form", "pane-edit"), label = el("label", "", "Type what the page says:");
      var area = el("textarea"), row = el("div", "edit-row"), problem = el("p", "problem", draft.problem || "");
      var save = el("button", "save", draft.saving ? "Saving\u2026" : "Save"), cancel = el("button", "quiet", "Cancel");
      area.id = "correct-text";
      label.setAttribute("for", area.id);
      area.value = draft.value;
      area.rows = 12;
      area.readOnly = Boolean(draft.saving);
      area.spellcheck = true;
      area.addEventListener("input", function () { draft.value = area.value; });
      problem.setAttribute("role", "alert");
      problem.hidden = !draft.problem;
      save.type = "submit";
      save.disabled = Boolean(draft.saving);
      cancel.type = "button";
      cancel.addEventListener("click", function () {
        if (draft.saving || !mayLeave()) return;
        state.draft = null;
        show(state.answer);
        var again = pane.querySelector(".pane-correct");
        if (again) again.focus();
      });
      form.addEventListener("submit", function (event) { event.preventDefault(); send(save); });
      [label, area, el("p", "hint", "Keep the blank lines between paragraphs."), problem].forEach(function (part) { form.appendChild(part); });
      row.appendChild(save);
      row.appendChild(cancel);
      form.appendChild(row);
      return form;
    }

    function show(answer) {
      state.answer = answer;
      state.page = answer.page;
      answer.passage = state.passage;
      if (state.fresh) {
        state.fresh = false;
        refresh(state.card, answer);
      }
      var editing = Boolean(state.draft);
      pane.classList.toggle("editing", editing);
      var picture = answer.kind !== "text" && answer.image;
      var view = picture ? "image" : "text";
      var upper = el("div", "pane-top"), tools = el("div", "pane-tools"), body = el("div", "pane-body");
      var note = el("p", "pane-note", [state.said, answer.note].filter(Boolean).join(" "));
      if (state.said) note.setAttribute("role", "status");
      var sheet = null, tabs = {};

      function look(which) {
        view = which;
        if (sheet) sheet.hidden = view !== "image";
        words.hidden = view !== "text" || editing;
        Object.keys(tabs).forEach(function (name) { tabs[name].setAttribute("aria-pressed", name === view ? "true" : "false"); });
      }

      function tab(name, label) {
        var button = el("button", "pane-tab", label);
        button.type = "button";
        button.addEventListener("click", function () { look(name); });
        tabs[name] = button;
        tools.appendChild(button);
      }

      function step(label, sign, to, off) {
        var button = el("button", "pane-step", sign);
        button.type = "button";
        button.setAttribute("aria-label", label);
        button.disabled = off;
        button.addEventListener("click", function () { load(to); });
        return button;
      }

      if (picture && !editing) {
        tab("image", "Page image");
        tab("text", "Text");
      }
      tools.appendChild(el("span", "grow"));
      if (picture && answer.page !== null) {
        var pages = el("span", "pane-pages");                      // kept together when the row wraps
        pages.appendChild(step("Previous page", "\u2039", answer.page - 1, answer.page <= 0));
        pages.appendChild(el("span", "pane-page", answer.kind === "scan"
          ? "PDF page " + (answer.page + 1) + " of " + answer.pages : "Scan " + (answer.page + 1)));
        pages.appendChild(step("Next page", "\u203a", answer.page + 1,
                               answer.pages !== null && answer.page >= answer.pages - 1));
        tools.appendChild(pages);
      }
      if (answer.correct && !editing) {
        var fix = el("button", "pane-correct", "Correct the text");
        fix.type = "button";
        fix.addEventListener("click", function () {
          // as a text box gives it back: the browser turns every line end into \n
          var text = answer.correct.text.replace(/\r\n?/g, "\n");
          state.draft = {value: text, original: text, base: answer.correct.base, csrf: answer.correct.csrf};
          state.said = null;
          show(answer);
          var area = pane.querySelector("textarea");
          area.focus({preventScroll: true});
          area.setSelectionRange(0, 0);
        });
        tools.appendChild(fix);
      }
      if (answer.pdf_url && answer.pdf_url.indexOf("https://") === 0) {
        var out = el("a", "", /\.pdf(?:[#?]|$)/i.test(answer.pdf_url) ? "Open the PDF" : "Open the page");
        out.href = answer.pdf_url;
        out.rel = "noopener noreferrer";
        tools.appendChild(out);
      }

      if (picture) {
        sheet = el("div", "sheet");
        var image = el("img");
        image.alt = "The page for " + answer.citation + (answer.bands.length ? ", with the passage highlighted" : "");
        var over = document.createElementNS(SVG, "svg");
        over.setAttribute("class", "overlay");
        over.setAttribute("viewBox", "0 0 1 1");
        over.setAttribute("preserveAspectRatio", "none");
        over.setAttribute("aria-hidden", "true");
        answer.bands.forEach(function (b) { over.appendChild(box("band", b)); });
        answer.marks.forEach(function (b) { over.appendChild(box("word", b)); });
        var placed = false;                                       // a sharper picture of the same page loads later
        image.addEventListener("load", function () {
          var first = answer.bands[0];
          if (placed || !first || pane.hidden) return;
          placed = true;
          // bring the passage's first line a third of the way down: inside the pane when the
          // pane scrolls (a wide window), else by scrolling the page
          var line = image.getBoundingClientRect().top + first[1] * image.clientHeight;
          var frame = image.closest(".sheet-box");
          if (editing) {                                           // the page scrolls in a frame of its own
            frame.scrollTop += line - frame.getBoundingClientRect().top - frame.clientHeight / 6;
            return;
          }
          if (pane.scrollHeight > pane.clientHeight + 4) {
            pane.scrollTop += line - pane.getBoundingClientRect().top - pane.clientHeight / 3;
          } else {
            window.scrollBy(0, line - window.innerHeight / 3);
          }
        });
        image.addEventListener("error", function () {
          sheet.remove();
          sheet = null;
          note.textContent = NO_IMAGE;
          note.hidden = false;
          Object.keys(tabs).forEach(function (name) { tabs[name].hidden = true; });
          look("text");
        });
        var fills = across(answer, pane.clientWidth);              // as sharp as the pane is wide
        image.setAttribute("data-across", String(fills));
        image.src = pictureAt(answer, fills);
        sheet.appendChild(image);
        sheet.appendChild(over);
        var box_ = el("div", "sheet-box");
        box_.appendChild(sheet);
        body.appendChild(box_);
      }
      var words = el("div", "pane-text");
      if (answer.scanned) words.appendChild(el("p", "pane-says", answer.corrected ? answer.corrected + (/\.$/.test(answer.corrected) ? "" : ".")
                                                                              : "Text as read from the scan, mistakes included."));
      var quote = el("blockquote");
      quote.innerHTML = answer.text;                               // escaped by the site, words in <mark>
      words.appendChild(quote);
      body.appendChild(words);
      if (editing) body.appendChild(editor());

      if (answer.pending) {                                        // the text now, the page when it has come
        note.textContent = "Fetching this page from " + answer.pending + "\u2026 " + (editing ? "" : "Here is the passage's text meanwhile.");
        note.className += " fetching";
      }
      note.hidden = !(answer.note || answer.pending || state.said);
      var inside = pane.contains(document.activeElement);          // the keyboard was in the pane: keep it there
      var old = document.activeElement, typing = old && old.id === "correct-text"
        ? [old.selectionStart, old.selectionEnd, old.scrollTop] : null;
      pane.textContent = "";
      upper.appendChild(top());
      upper.appendChild(tools);
      pane.appendChild(upper);
      pane.appendChild(note);
      pane.appendChild(body);
      if (typing && editing) {                                     // the page came while typing: go on where it was
        var area = pane.querySelector("textarea");
        area.focus({preventScroll: true});
        area.setSelectionRange(typing[0], typing[1]);
        area.scrollTop = typing[2];
      }
      if (inside && !pane.contains(document.activeElement)) pane.focus({preventScroll: true});
      if (answer.bands.length && !editing) {
        pane.appendChild(el("p", "pane-foot", "Yellow marks the passage. Orange marks your words. " +
                                               "Click another result to change the page."));
      }
      look(view);
    }

    function ask(page, quick, passage, words) {
      var address = "/record/pane?p=" + encodeURIComponent(passage || state.passage) +
                    (!passage && state.to ? "&to=" + encodeURIComponent(state.to) : "") +
                    "&q=" + encodeURIComponent((passage ? words : state.q) || pane.getAttribute("data-q") || "") +
                    (page === null ? "" : "&page=" + page) + (quick ? "&quick=1" : "");
      return window.fetch(address, {credentials: "same-origin"}).then(function (response) {
        if (!response.ok) throw new Error("status " + response.status);
        return response.json();
      });
    }

    // Asked twice: first for what the site has at once (the text, or the page when it is already
    // kept), then, when a page has to be downloaded, for the page itself.
    function load(page) {
      var mine = ++asked;
      function current() { return mine === asked && state; }
      var last = state.answer;
      plain(state.from ? "Fetching this page from " + state.from + "\u2026" : "Opening the text\u2026");
      ask(page, true).then(function (answer) {
        if (!current()) return;
        show(answer);
        if (!answer.pending) return;
        ask(page, false)
          .then(function (whole) { if (current()) show(whole); })
          .catch(function () {
            if (!current()) return;
            answer.pending = null;
            answer.note = NO_IMAGE;
            show(answer);
          });
      }).catch(function () {
        if (!current()) return;
        if (state.draft && last) show(last);                       // never hide what was typed
        else plain("This passage couldn't be opened. Try again.");
      });
    }

    document.addEventListener("click", function (event) {
      var button = event.target.closest ? event.target.closest(".see-page") : null;
      if (!button || !mayLeave()) return;
      var card = button.closest(".result");
      var title = (card && card.querySelector("h2")) || document.querySelector("h1");
      all(".result.showing").forEach(function (other) { other.classList.remove("showing"); });
      if (card) card.classList.add("showing");
      state = {button: button, card: card, passage: button.getAttribute("data-passage"),
               to: button.getAttribute("data-last") || "",          // the last of passages shown as one text
               citation: button.getAttribute("data-citation"), from: button.getAttribute("data-from") || "",
               q: button.getAttribute("data-q"),                    // a project's passages each have their own words
               heading: title ? title.textContent.replace(/^\d+\.\s+/, "") : ""};
      if (narrow.matches && card) card.insertAdjacentElement("afterend", pane);   // right under its result
      else if (pane.parentNode !== home) home.appendChild(pane);
      var spot = reading();
      pane.hidden = false;
      fit();
      if (beside()) keepReading({card: spot.card, top: spot.top});   // the results have just wrapped anew
      load(null);
      pane.focus({preventScroll: true});
      if (narrow.matches) pane.scrollIntoView({block: "nearest"});
    });
    document.addEventListener("keydown", function (event) {
      if (event.key === "Escape" && state && (pane.contains(document.activeElement) || (edge && document.activeElement === edge))) close();
    });
  }

  // ---- Save to project ----------------------------------------------------------------------

  function setUpSaving() {
    if (!window.fetch) return;                                     // the link opens the same box as a page
    var open = null;                                               // {link, box}: one at a time
    var asked = 0;                                                 // only the box asked for last is opened

    function close(refocus) {
      if (!open) return;
      open.box.remove();
      open.link.setAttribute("aria-expanded", "false");
      if (refocus) open.link.focus();
      open = null;
    }

    function drawn(html) {
      var holder = document.createElement("template");
      holder.innerHTML = html;                                     // made and escaped by the site
      var box = holder.content.querySelector(".save-box");
      if (!box) throw new Error("no box came back");
      var shut = el("button", "linklike save-close", "Close");
      shut.type = "button";
      shut.addEventListener("click", function () { close(true); });
      box.appendChild(shut);
      return box;
    }

    function start(link) {
      if (open && open.link === link) { close(true); return; }
      if (link.getAttribute("aria-busy") === "true") return;
      var mine = ++asked;
      link.setAttribute("aria-busy", "true");
      window.fetch(link.href + "&part=1", {credentials: "same-origin"})
        .then(function (response) {
          if (!response.ok) throw new Error("status " + response.status);
          return response.text();
        })
        .then(function (html) {
          link.removeAttribute("aria-busy");
          if (mine !== asked) return;
          var box = drawn(html);
          close(false);
          link.setAttribute("aria-expanded", "true");
          link.closest(".cite").insertAdjacentElement("afterend", box);
          open = {link: link, box: box};
          var first = box.querySelector("button, input:not([type=hidden])");
          if (first) first.focus({preventScroll: true});
          box.scrollIntoView({block: "nearest"});
        })
        .catch(function () {
          link.removeAttribute("aria-busy");
          if (mine === asked) window.location.assign(link.href);
        });
    }

    document.addEventListener("click", function (event) {
      var link = event.target.closest ? event.target.closest(".save-passage") : null;
      if (!link || event.metaKey || event.ctrlKey || event.shiftKey || event.button) return;
      event.preventDefault();
      start(link);
    });
    document.addEventListener("keydown", function (event) {
      if (event.key === " " && event.target.classList && event.target.classList.contains("save-passage")) {
        event.preventDefault();
        start(event.target);
      }
      if (event.key === "Escape" && open && open.box.contains(document.activeElement)) close(true);
    });
    document.addEventListener("submit", function (event) {
      if (!open || !open.box.contains(event.target)) return;
      event.preventDefault();
      var mine = open, form = event.target, body = new URLSearchParams(new FormData(form));
      if (mine.busy) return;
      mine.busy = true;
      body.set("part", "1");
      window.fetch(form.getAttribute("action"), {method: "POST", body: body, credentials: "same-origin", redirect: "error"})
        .then(function (response) { return response.text(); })
        .then(function (html) {
          var box = drawn(html);
          mine.box.replaceWith(box);
          mine.box = box;
          mine.busy = false;
          mine.link.textContent = box.getAttribute("data-label");
          var next = box.querySelector(".message.error") ? box.querySelector("input[name=name]") : box.querySelector(".save-close");
          if (open === mine) next.focus({preventScroll: true});
        })
        .catch(function () {
          mine.busy = false;
          if (open !== mine) {                                     // closed meanwhile: say so where it was
            mine.link.closest(".cite").insertAdjacentElement("afterend", el("p", "message error", "This passage couldn't be saved. Reload the page and try again."));
            return;
          }
          var line = mine.box.querySelector(".save-failed") || mine.box.insertBefore(el("p", "message error save-failed"), mine.box.firstChild);
          line.textContent = "This couldn't be saved. Reload the page and try again.";
        });
    });
  }

  // ---- notes on a project's passages ----------------------------------------------------------

  function setUpNotes() {
    var forms = all(".note-form");
    if (!forms.length || !window.fetch) return;

    function changed(form) {
      var area = form.querySelector("textarea");
      return area.value !== area.getAttribute("data-kept");
    }

    forms.forEach(function (form) {
      var area = form.querySelector("textarea"), button = form.querySelector("button"), said = form.querySelector(".note-said");
      area.setAttribute("data-kept", area.defaultValue);           // not .value: the browser may bring back what was typed
      button.hidden = !changed(form);
      area.addEventListener("input", function () {
        button.hidden = !changed(form);
        said.textContent = "";
      });
      form.addEventListener("submit", function (event) {
        event.preventDefault();
        var sent = area.value, focused = document.activeElement === button, body = new URLSearchParams(new FormData(form));
        body.set("part", "1");
        button.disabled = true;                                    // which takes the keyboard's focus off it
        window.fetch(form.getAttribute("action"), {method: "POST", body: body, credentials: "same-origin", redirect: "error"})
          .then(function (response) {
            return response.json().then(function (answer) { return {ok: response.ok, text: answer.message, base: answer.base}; });
          })
          .then(function (got) {
            button.disabled = false;
            if (got.ok) {
              area.setAttribute("data-kept", sent);
              form.querySelector("input[name=base]").value = got.base;
            }
            button.hidden = !changed(form);
            if (focused && (!document.activeElement || document.activeElement === document.body)) {
              (button.hidden ? area : button).focus({preventScroll: true});
            }
            said.textContent = got.text;
          })
          .catch(function () {
            button.disabled = false;
            if (focused) button.focus({preventScroll: true});
            said.textContent = "This couldn't be saved. Copy your note, reload the page and try again.";
          });
      });
    });
    window.addEventListener("pageshow", function () {              // after Back, with what was typed put back in
      window.setTimeout(function () {
        forms.forEach(function (form) { form.querySelector("button").hidden = !changed(form); });
      }, 0);
    });
    window.addEventListener("beforeunload", function (event) {
      if (forms.some(changed)) { event.preventDefault(); event.returnValue = ""; }
    });
  }

  // ---- times, in the reader's own time zone ------------------------------------------------

  function setUpTimes() {
    all("time[datetime]").forEach(function (node) {
      var when = new Date(node.getAttribute("datetime"));
      if (isNaN(when.getTime())) return;
      try {
        node.textContent = when.toLocaleString(undefined, {year: "numeric", month: "short", day: "numeric",
                                                           hour: "numeric", minute: "2-digit"});
      } catch (error) { /* the time the site wrote stays */ }
    });
  }

  // ---- the status line: asked again every 2 seconds while the model loads ------------------

  function setUpStatus() {
    var line = document.getElementById("status");
    if (!line || !window.fetch) return;
    function ask() {
      window.fetch("/record/status", {credentials: "same-origin"})
        .then(function (response) {
          if (!response.ok) throw new Error("status " + response.status);
          return response.json();
        })
        .then(function (now) {
          line.textContent = now.text;
          line.setAttribute("data-state", now.state);
          if (now.state === "loading") window.setTimeout(ask, 2000);
        })
        .catch(function () { window.setTimeout(ask, 10000); });      // the site is restarting: look again later
    }
    if (line.getAttribute("data-state") === "loading") window.setTimeout(ask, 2000);
  }

  ready(function () {
    setUpStatus();
    setUpTimes();
    setUpPane();
    setUpMenus();
    setUpSources();
    setUpYears();
    setUpMore();
    setUpForm();
    setUpResults();
    setUpSaving();
    setUpNotes();
  });
})();
