/* Progressive enhancements for vba-edit examples. No dependency on the Sphinx theme. */
(function () {
  "use strict";

  const $ = (selector, root = document) => root.querySelector(selector);
  const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));
  const german = document.documentElement.lang === "de";
  const copyLabel = german ? "Kopieren" : "Copy";
  // Sphinx 9.2's German catalogue has empty search counts and a boolean
  // plural expression. Its search code expects a string at index 0 or 1.
  if (german && $("#search-results") && typeof Documentation !== "undefined") {
    Documentation.PLURAL_EXPR = (n) => n === 1 ? 0 : 1;
    Documentation.TRANSLATIONS["Search finished, found one page matching the search query."] = [
      "Eine Seite gefunden.", "${resultCount} Seiten gefunden.",
    ];
  }

  // Only the editor's annotations are translated. The terminal shows the real CLI output.
  const notes = new Map([
    ["In your editor: change the message in src\\Reporting.bas and press Ctrl+S",
      "Ändere die Meldung in src\\Reporting.bas im Editor und drücke Ctrl+S."],
    ["Add a new file src\\Forecast.bas and save it",
      "Erstelle die Datei src\\Forecast.bas und speichere sie."],
    ["... a morning of editing with `excel-vba edit` running ...",
      "… ein Vormittag im Editor, während `excel-vba edit` läuft …"],
    ["Later: the same export again, files already exist. Answer n to keep them",
      "Beim nächsten Export sind die Dateien schon vorhanden. Antworte mit n, um sie zu behalten."],
    ["Switch the header mode and answer y: files are rewritten, old .header files removed",
      "Wechsle den Header-Modus und antworte mit y. Die Dateien werden neu geschrieben und alte .header-Dateien entfernt."],
    ["Edit Reporting.bas and Helpers.bas offline, then push only those two back",
      "Bearbeite Reporting.bas und Helpers.bas offline und importiere nur diese beiden Dateien."],
    ["In the VBA editor: change the message in Reporting, then switch to your editor",
      "Ändere die Meldung in Reporting im VBA-Editor und wechsle dann in deinen Editor."],
    ["In your editor: change the number format in src\\Helpers.bas and press Ctrl+S",
      "Ändere das Zahlenformat in src\\Helpers.bas im Editor und drücke Ctrl+S."],
    ["Now change Reporting on BOTH sides before the next sync",
      "Ändere Reporting vor der nächsten Synchronisierung auf BEIDEN Seiten."],
  ]);

  function updateLanguageLinks() {
    const current = new URLSearchParams(location.search);
    for (const link of $$(".vba-languages a")) {
      const url = new URL(link.href);
      for (const key of ["app", "run", "q"]) {
        if (current.has(key)) url.searchParams.set(key, current.get(key));
        else url.searchParams.delete(key);
      }
      // Explicit MyST labels are shared. Generated heading IDs vary by language.
      const target = document.getElementById(location.hash.slice(1));
      url.hash = target?.querySelector(":scope > span[id]") ? target.id : "";
      link.href = url.href;
    }
  }

  function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text != null) node.textContent = text;
    return node;
  }

  const TOOLS = {
    excel: { tool: "excel-vba", doc: "Budget.xlsm", noun: "workbook", app: "Excel" },
    word: { tool: "word-vba", doc: "Letter.docm", noun: "document", app: "Word" },
    powerpoint: { tool: "powerpoint-vba", doc: "Deck.pptm", noun: "presentation", app: "PowerPoint" },
    access: { tool: "access-vba", doc: "Orders.accdb", noun: "database", app: "Access" },
  };
  const RUNNERS = {
    uvx: (tool) => "uvx " + tool,
    installed: (tool) => tool,
    exe: (tool) => ".\\" + tool + ".exe",
  };

  // Keep original text nodes, including whitespace and inline markup. A second
  // selection must also work if the previous one replaced every Excel example.
  function examples() {
    const nodes = new Map();
    for (const block of $$("pre, code, .card-cmd, .synopsis")) {
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const node = walker.currentNode;
        if (!/excel-vba|Budget\.xlsm/.test(node.data)) continue;
        if (node.parentElement.closest(".term, .editor, .fixed, [data-fixed]")) continue;
        nodes.set(node, node.data);
      }
    }
    return nodes;
  }

  function initSetup() {
    const controls = $$(".setup button[data-tool], .setup button[data-run]");
    const nodes = examples();
    const params = new URLSearchParams(location.search);
    function selected(key, param, choices, fallback) {
      let value = params.get(param);
      try { value ||= localStorage.getItem(key); } catch { /* Storage is optional. */ }
      return Object.hasOwn(choices, value) ? value : fallback;
    }
    let tool = selected("vba-edit-tool", "app", TOOLS, "excel");
    // An unpinned uvx command gets the stable release. Development examples assume an installed package.
    const development = !!$(".vba-edition.dev");
    const runnerKey = development ? "vba-edit-development-run" : "vba-edit-run";
    if (development) {
      for (const b of $$('.setup button[data-run="uvx"]')) {
        b.textContent = german ? "uvx (stabil)" : "uvx (stable)";
      }
    }
    let run = selected(runnerKey, "run", RUNNERS, development ? "installed" : "uvx");

    function apply() {
      const chosen = TOOLS[tool];
      for (const [node, source] of nodes) {
        node.data = source.replace(/excel-vba/g, RUNNERS[run](chosen.tool)).replace(/Budget\.xlsm/g, chosen.doc);
      }
      for (const b of controls) {
        b.setAttribute("aria-pressed", String(b.dataset.tool === tool || b.dataset.run === run));
      }
      $$("[data-app-name]").forEach((n) => { n.textContent = chosen.app; });
      $$("[data-app-noun]").forEach((n) => { n.textContent = german ? chosen.app + "-Datei" : chosen.noun; });
      $$("[data-doc-stem]").forEach((n) => { n.textContent = chosen.doc.replace(/\.[^.]+$/, ""); });
      $$("[data-only]").forEach((n) => { n.hidden = !n.dataset.only.split(/\s+/).includes(tool); });
      // Some browsers isolate localStorage per file when opening the preview from disk.
      if (location.protocol === "file:") {
        for (const a of $$('a[href$=".html"], a[href*=".html#"], a[href*=".html?"]')) {
          if (a.closest(".vba-picker")) continue;
          const url = new URL(a.href);
          if (url.protocol !== "file:") continue;
          url.searchParams.set("app", tool);
          url.searchParams.set("run", run);
          a.href = url.href;
        }
      }
    }

    // A link to a specific setup should carry through to the next chapter.
    function remember() {
      try {
        localStorage.setItem("vba-edit-tool", tool);
        localStorage.setItem(runnerKey, run);
      } catch { /* Private browsing may block storage. */ }
    }
    if (params.has("app") || params.has("run")) remember();
    controls.forEach((button) => button.addEventListener("click", () => {
      if (Object.hasOwn(TOOLS, button.dataset.tool)) tool = button.dataset.tool;
      if (Object.hasOwn(RUNNERS, button.dataset.run)) run = button.dataset.run;
      apply();
      remember();
      try {
        const url = new URL(location.href);
        url.searchParams.set("app", tool);
        url.searchParams.set("run", run);
        history.replaceState(history.state, "", url);
        updateLanguageLinks();
      } catch { /* Some browsers block history updates on file URLs. */ }
    }));
    apply();
  }

  function initCopy() {
    if (!navigator.clipboard?.writeText) return;
    // Leave the Sphinx theme's highlighted code and its own controls alone.
    for (const pre of $$("pre.cmd, pre[data-copy]")) {
      if (pre.closest(".term, .editor, .no-copy, .highlight, .vba-copyable")) continue;
      const box = el("div", "vba-copyable");
      pre.parentElement.insertBefore(box, pre);
      box.appendChild(pre);
      const button = el("button", "vba-copy", copyLabel);
      button.type = "button";
      button.setAttribute("aria-live", "polite");
      let reset;
      button.addEventListener("click", async () => {
        const clone = pre.cloneNode(true);
        if (pre.matches(".cmd")) {
          $$(".p, .c", clone).forEach((n) => n.remove());
        }
        const text = clone.textContent.replace(/^PS> /gm, "").replace(/[ \t]+$/gm, "").trimEnd();
        try {
          await navigator.clipboard.writeText(text);
          button.textContent = german ? "Kopiert" : "Copied";
        } catch {
          button.textContent = german ? "Kopieren fehlgeschlagen" : "Copy failed";
        }
        clearTimeout(reset);
        reset = setTimeout(() => { button.textContent = copyLabel; }, 1600);
      });
      box.insertBefore(button, pre);
    }
  }

  function initScreenshots() {
    const shots = $$(".shot button");
    if (!shots.length) return;
    const dialog = el("dialog", "vba-zoom");
    const image = el("img");
    const close = el("button", null, german ? "Schliessen" : "Close");
    close.type = "button";
    dialog.append(close, image);
    dialog.addEventListener("click", () => dialog.close());
    document.body.appendChild(dialog);
    for (const button of shots) {
      const source = $("img", button);
      if (!source) continue;
      button.addEventListener("click", () => {
        if (!dialog.showModal) {
          location.href = source.src;
          return;
        }
        image.src = source.currentSrc || source.src;
        image.alt = source.alt;
        dialog.setAttribute("aria-label", source.alt || "Enlarged screenshot");
        dialog.showModal();
      });
    }
  }

  function initTabs() {
    $$(".tabs").forEach((tabs, group) => {
      const buttons = $$(":scope > .tablist button", tabs);
      const panels = $$(":scope > .tabpanel", tabs);
      if (!buttons.length || panels.length !== buttons.length) return;
      function select(active) {
        buttons.forEach((button, index) => {
          button.setAttribute("aria-selected", String(index === active));
          button.tabIndex = index === active ? 0 : -1;
          panels[index].hidden = index !== active;
        });
      }
      buttons.forEach((button, index) => {
        const panel = panels[index];
        button.id ||= "vba-tab-" + group + "-" + index;
        panel.id ||= button.id + "-content";
        button.setAttribute("role", "tab");
        button.setAttribute("aria-controls", panel.id);
        panel.setAttribute("role", "tabpanel");
        panel.setAttribute("aria-labelledby", button.id);
        panel.tabIndex = 0;
        button.addEventListener("click", () => select(index));
        button.addEventListener("keydown", (event) => {
          let next;
          switch (event.key) {
            case "ArrowRight": next = (index + 1) % buttons.length; break;
            case "ArrowLeft": next = (index + buttons.length - 1) % buttons.length; break;
            case "Home": next = 0; break;
            case "End": next = buttons.length - 1; break;
            default: return;
          }
          event.preventDefault();
          select(next);
          buttons[next].focus();
        });
      });
      // Choose the matching installation instructions while leaving readers
      // free to browse other tabs without changing their setup.
      const labels = { installed: "pip", uvx: "uvx", exe: "Windows .exe" };
      function matchRunner(runner) {
        const index = buttons.findIndex((button) => button.textContent.trim().startsWith(labels[runner]));
        if (index >= 0) select(index);
      }
      select(0);
      matchRunner($('.setup button[data-run][aria-pressed="true"]')?.dataset.run);
      for (const runner of $$(".setup button[data-run]")) {
        runner.addEventListener("click", () => matchRunner(runner.dataset.run));
      }
    });
  }

  var PROMPT = "PS C:\\Projects\\budget> ";

  /* Output arrives as HTML with flat <span> runs; make every line stand on its own. */
  function splitLines(html) {
    var open = "";
    return html.split("\n").map(function (line) {
      var full = open + line;
      var lastOpen = full.lastIndexOf("<span");
      var lastClose = full.lastIndexOf("</span>");
      if (lastOpen > lastClose) {
        open = full.slice(lastOpen, full.indexOf(">", lastOpen) + 1);
        return full + "</span>";
      }
      open = "";
      return full;
    });
  }

  function Player(root, steps) {
    this.root = root;
    this.steps = steps;
    this.run = 0;
    this.body = $(".term-body", root);
    var self = this;
    var controls = el("div", "term-ctl");
    var replay = el("button", null, german ? "Abspielen" : "Replay");
    var skip = el("button", null, german ? "Überspringen" : "Skip");
    replay.type = skip.type = "button";
    replay.addEventListener("click", function () { self.play(); });
    skip.addEventListener("click", function () { self.finish(); });
    controls.appendChild(skip);
    controls.appendChild(replay);
    $(".term-bar", root).appendChild(controls);
    this.skipButton = skip;
  }

  Player.prototype.line = function (className) {
    var line = el("span", className || "tl");
    this.body.appendChild(line);
    return line;
  };

  Player.prototype.scroll = function () { this.body.scrollTop = this.body.scrollHeight; };

  /* Build every step as a list of small actions, each with the pause that follows it. */
  Player.prototype.actions = function () {
    var self = this;
    var list = [];
    var promptLine = null;
    function add(delay, action) { list.push({ delay: delay, action: action }); }

    this.steps.forEach(function (step) {
      if (step.cmd != null) {
        var typed;
        add(380, function () {
          var line = self.line();
          line.appendChild(el("span", "tp", PROMPT));
          typed = el("span", "tc");
          line.appendChild(typed);
          line.appendChild(el("span", "tcur"));
        });
        var per = Math.max(9, Math.min(26, 1500 / step.cmd.length));
        step.cmd.split("").forEach(function (character) {
          add(per, function () { typed.textContent += character; });
        });
        add(420, function () { var cursor = $(".tcur", self.body); if (cursor) cursor.remove(); });
      } else if (step.out != null) {
        var lines = splitLines(step.out);
        var each = Math.max(12, Math.min(60, 1300 / lines.length));
        lines.forEach(function (html, index) {
          add(each, function () {
            var line = self.line();
            line.innerHTML = html;
            if (step.prompt && index === lines.length - 1) {
              promptLine = line;
              line.appendChild(el("span", "tcur"));
            }
          });
        });
        if (step.prompt) add(700, function () {});
      } else if (step.typed != null) {
        add(500, function () {
          var cursor = promptLine && $(".tcur", promptLine);
          if (cursor) cursor.remove();
          /* The recorder trims trailing blanks, so put back the space that follows the prompt. */
          if (promptLine) promptLine.appendChild(el("span", "tc", " " + step.typed));
        });
      } else if (step.note != null) {
        add(250, function () {});
        add(1500, function () { self.line("tn").textContent = german ? notes.get(step.note) || step.note : step.note; });
      } else if (step.key != null) {
        add(600, function () { self.line().appendChild(el("span", "tk-key", "^C")); });
      } else if (step.exit != null) {
        add(500, function () { self.line("tn exit").textContent = (german ? "Exitcode " : "exit code ") + step.exit; });
      }
    });
    /* A slice that ends while the command is still running gets a bare cursor instead of a new prompt. */
    add(0, function () {
      var line = self.line();
      if (!self.root.hasAttribute("data-running")) line.appendChild(el("span", "tp", PROMPT));
      line.appendChild(el("span", "tcur"));
    });
    return list;
  };

  Player.prototype.play = function () {
    var self = this;
    var run = ++this.run;
    var list = this.actions();
    var index = 0;
    this.body.textContent = "";
    this.skipButton.hidden = false;
    (function next() {
      if (run !== self.run) return;
      if (index >= list.length) { self.skipButton.hidden = true; return; }
      var item = list[index++];
      item.action();
      self.scroll();
      setTimeout(next, item.delay);
    })();
  };

  Player.prototype.finish = function () {
    this.run++;
    this.body.textContent = "";
    this.actions().forEach(function (item) { item.action(); });
    $$(".tcur", this.body).slice(0, -1).forEach(function (cursor) { cursor.remove(); });
    this.skipButton.hidden = true;
    this.body.scrollTop = 0;
  };

  function initTerminals() {
    // Display the whole transcript immediately. Motion starts only on request.
    const casts = window.VBA_EDIT_CASTS || {};
    for (const root of $$(".term[data-cast]")) {
      let steps = casts[root.dataset.cast];
      if (!Array.isArray(steps) || !$(".term-body", root) || !$(".term-bar", root)) continue;
      if (root.dataset.steps) {
        const [start, end] = root.dataset.steps.split("-").map(Number);
        steps = steps.slice(start, end);
      }
      new Player(root, steps).finish();
    }
  }

  function init() {
    updateLanguageLinks();
    window.addEventListener("hashchange", updateLanguageLinks);
    initSetup();
    initCopy();
    initScreenshots();
    initTabs();
    initTerminals();
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();
