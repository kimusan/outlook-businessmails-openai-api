/* Boot diagnostics probe. Loaded by taskpane.html BEFORE office.js and the
 * main bundle so it can observe every later startup failure and report it in
 * the #boot-status placeholder.
 *
 * Deliberately ES5-only with no build step: it must execute even when the
 * main bundle cannot (old engine, parse error, blocked script). It never
 * touches the Office API and never throws outward.
 *
 * Reveal policy (field-tuned 2026-11-27): the placeholder stays at its
 * "Loading..." text unless the boot is definitively broken. Uncaught runtime
 * errors are RECORDED but not revealed: Outlook's own host-bridge script
 * throws a benign "Cannot read properties of undefined (reading
 * 'cannotDeserializeInvalidJson')" on most pane loads, and revealing the log
 * for it flashed a wall of error-looking text on every open. The log is
 * revealed only by definitive failures - a script/resource that failed to
 * load, the bundle XHR probe returning a non-200 or a build-id-less body,
 * or a watchdog (bundle not started at 3s / not mounted at 10s) - and all
 * previously recorded errors are included for context. The collected log is
 * exposed as window.__bootLog and copied into the taskpane debug log on
 * mount, so anything silent stays inspectable. */
/* global window, document, navigator, XMLHttpRequest */
(function () {
  "use strict";

  var log = [];
  var el = null;
  var revealed = false;

  window.__bootLog = log;

  function push(msg) {
    // The probe and the bundle both listen for the same uncaught errors;
    // recording every occurrence twice only pads the log.
    if (log.length && log[log.length - 1] === msg) {
      return;
    }
    log.push(msg);
    render();
  }

  function render() {
    if (revealed && el) {
      el.textContent = "Startup problem - diagnostics: " + log.join(" | ");
    }
  }

  // Record an informational line. Never revealed on its own.
  function info(msg) {
    push(msg);
  }

  // Record an error line. Revealed only when a definitive failure confirms
  // the boot is broken (see reveal()).
  function fail(msg) {
    push(msg);
  }

  // Definitive boot failure: reveal the whole collected log.
  function reveal(msg) {
    if (msg) {
      push(msg);
    }
    revealed = true;
    render();
  }

  window.__bootReveal = reveal;

  // Single writer protocol: the main bundle reports through this hook so
  // probe messages and bundle messages end up in one coherent log.
  // isError=true marks an error line (recorded; revealed only together with
  // a definitive failure).
  window.__bootReport = function (msg, isError) {
    if (isError) {
      fail(msg);
    } else {
      info(msg);
    }
  };

  function ready() {
    el = document.getElementById("boot-status");
    render();
    probeBundle();
  }

  // Capture phase: script/resource load failures do not bubble. A failed
  // script load IS a definitive boot failure (the file is missing/blocked),
  // so it reveals immediately. Plain runtime errors are only recorded - the
  // watchdogs decide whether the boot actually failed.
  window.addEventListener(
    "error",
    function (e) {
      var t = e.target;
      if (t && t.src) {
        reveal("load failed: " + (t.tagName || "?") + " " + t.src);
      } else if (e.message) {
        fail("error: " + e.message);
      }
    },
    true
  );

  var engine = navigator.userAgent.match(
    /(MSIE [0-9.]+|Trident\/[0-9.]+|Edg(e|A|iOS)?\/[0-9.]+|Chrome\/[0-9.]+|Firefox\/[0-9.]+)/g
  );
  info("boot-report loaded, engine: " + (engine ? engine.join(" ") : "unknown"));
  info("origin: " + window.location.origin);

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", ready);
  } else {
    ready();
  }

  // Ask the server what it would actually serve for the bundle: catches 404s,
  // wrong MIME types and stale cached builds from inside the WebView itself.
  function probeBundle() {
    try {
      var xhr = new XMLHttpRequest();
      xhr.open("GET", "taskpane.js", true);
      xhr.onreadystatechange = function () {
        if (xhr.readyState !== 4) {
          return;
        }
        var type = xhr.getResponseHeader("Content-Type");
        var len = xhr.responseText ? xhr.responseText.length : 0;
        var m = xhr.responseText.match(/build ([A-Za-z0-9]{7,40} [0-9-]+ [0-9:]+ UTC)/);
        var line =
          "taskpane.js: HTTP " +
          xhr.status +
          ", " +
          type +
          ", " +
          len +
          "B" +
          (m ? ", build " + m[1] : ", NO BUILD ID (stale or wrong file)");
        if (xhr.status === 200 && m) {
          info(line);
        } else {
          reveal(line);
        }
      };
      xhr.send();
    } catch (e) {
      reveal("taskpane.js probe failed: " + e.message);
    }
  }

  window.setTimeout(function () {
    if (!window.__taskpaneEntryRan) {
      reveal("3s: bundle has not started (blocked, missing or parse error)");
    }
  }, 3000);

  window.setTimeout(function () {
    if (!window.__taskpaneMounted) {
      reveal("10s: not mounted, entry stage: " + (window.__taskpaneEntryRan || "never ran"));
    }
  }, 10000);
})();
