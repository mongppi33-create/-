/*
 * Add-in runtime: picks the workbook adapter (Excel or mock), shows the stored page in a sandboxed
 * iframe and relays the page's requests through XlBridge.
 */
(function () {
  "use strict";
  var OFFICE_JS = "https://appsforoffice.microsoft.com/lib/1/hosted/office.js";
  var OFFICE_TIMEOUT_MS = 5000;
  var MOCK_ROWS = 14, MOCK_COLS = 6;
  var MOCK_SEED = {
    "Sheet1!A1:C7": [["월", "실적", "목표"], ["1월", 820, 900], ["2월", 910, 950], ["3월", 1040, 1000],
      ["4월", 980, 1050], ["5월", 1180, 1100], ["6월", 1265, 1150]]
  };

  var $ = function (sel) { return document.querySelector(sel); };
  var state = { adapter: null, bridge: null, page: null, sdk: "", noticeTimer: null };
  var params = new URLSearchParams(location.search);

  // ---------- startup ----------

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var s = document.createElement("script");
      s.src = src; s.onload = resolve; s.onerror = function () { reject(new Error("could not load " + src)); };
      document.head.appendChild(s);
    });
  }

  function mockAdapter() {
    return XlMockAdapter.create({ seed: MOCK_SEED, names: { 실적표: "Sheet1!A1:C7" } });
  }

  // Excel when running inside Excel, otherwise the in-memory preview workbook.
  function pickAdapter() {
    if (params.get("mock") === "1") return Promise.resolve(mockAdapter());
    var timeout = new Promise(function (resolve) { setTimeout(function () { resolve(null); }, OFFICE_TIMEOUT_MS); });
    var office = loadScript(OFFICE_JS).then(function () {
      return Office.onReady().then(function (info) { return info && info.host === Office.HostType.Excel ? info : null; });
    }).catch(function () { return null; });
    return Promise.race([office, timeout]).then(function (info) {
      return info ? XlExcelAdapter.create() : mockAdapter();
    });
  }

  function start() {
    Promise.all([pickAdapter(), fetch("sdk/xlhtml.js").then(function (r) { return r.text(); })])
      .then(function (res) {
        state.adapter = res[0];
        state.sdk = res[1];
        state.bridge = XlBridge.create(state.adapter, postToPage);
        wireUi();
        if (state.adapter.kind === "mock") buildMockSheet();
        return state.adapter.onChange(function () { state.bridge.workbookChanged(); refreshMockSheet(); })
          .catch(function (e) { notify("통합 문서 변경 알림을 켜지 못했습니다: " + e.message, "warn"); });
      })
      .then(function () { return state.adapter.loadPage(); })
      .then(function (page) {
        var sample = params.get("sample");
        if (!page && sample) return useSample(sample);
        if (page) showPage(page); else showSetup(false);
      })
      .catch(function (e) { notify("시작하지 못했습니다: " + e.message, "bad", 0); });
  }

  // ---------- page display ----------

  function postToPage(msg) {
    var frame = $("#page");
    if (frame.contentWindow) frame.contentWindow.postMessage(msg, "*");
  }

  function showPage(page) {
    state.page = page;
    state.bridge.reset();
    $("#page").srcdoc = XlPageDoc.inject(page.html, state.sdk);
    $("#setup").hidden = true;
    $("#stage").hidden = false;
    $("#app").classList.remove("no-page");
  }

  function showSetup(canCancel) {
    $("#stage").hidden = true;
    $("#setup").hidden = false;
    $("#cancel").hidden = !canCancel;
    $("#app").classList.add("no-page");
    $("#source").value = state.page ? state.page.html : "";
    loadSampleList();
  }

  function storePage(html, name) {
    var verdict = XlPageDoc.check(html);
    if (!verdict.ok) { notify(verdict.error, "bad"); return Promise.resolve(false); }
    var page = { html: html, name: name || "page", savedAt: new Date().toISOString() };
    return state.adapter.savePage(page).then(function () {
      showPage(page);
      if (verdict.warning) notify(verdict.warning, "warn", 8000);
      return true;
    }, function (e) {
      notify("통합 문서에 저장하지 못했습니다: " + e.message, "bad", 0);
      return false;
    });
  }

  // ---------- samples ----------

  function loadSampleList() {
    var box = $("#samples");
    if (box.childElementCount) return;
    fetch("samples/index.json").then(function (r) { return r.json(); }).then(function (list) {
      list.forEach(function (s) {
        var b = document.createElement("button");
        b.type = "button"; b.className = "sample";
        b.appendChild(document.createElement("b")).textContent = s.name;
        b.appendChild(document.createElement("span")).textContent = s.description;
        b.addEventListener("click", function () { useSample(s.id); });
        box.appendChild(b);
      });
    }).catch(function () { box.textContent = "예시 목록을 불러오지 못했습니다."; });
  }

  function useSample(id) {
    if (!/^[a-z0-9-]{1,40}$/.test(id)) return Promise.resolve(false);
    return fetch("samples/" + id + ".html")
      .then(function (r) { if (!r.ok) throw new Error(r.status); return r.text(); })
      .then(function (html) { return storePage(html, id); })
      .catch(function () { notify("예시 '" + id + "' 를 불러오지 못했습니다.", "bad"); return false; });
  }

  // ---------- UI ----------

  function notify(text, kind, ms) {
    var el = $("#notice");
    el.textContent = text;
    el.className = kind || "";
    el.hidden = false;
    clearTimeout(state.noticeTimer);
    if (ms !== 0) state.noticeTimer = setTimeout(function () { el.hidden = true; }, ms || 4000);
  }

  function toggleMenu(open) {
    $("#menu").hidden = !open;
    $("#menu-btn").setAttribute("aria-expanded", String(open));
  }

  function onMenu(act) {
    toggleMenu(false);
    if (act === "change") showSetup(true);
    else if (act === "reload" && state.page) showPage(state.page);
    else if (act === "clear" && confirm("이 영역의 페이지를 통합 문서에서 지울까요?")) {
      state.adapter.savePage(null).then(function () { state.page = null; showSetup(false); });
    }
  }

  function wireUi() {
    window.addEventListener("message", function (event) {
      if (event.source !== $("#page").contentWindow) return;   // only the page we created
      state.bridge.handle(event.data);
    });
    document.addEventListener("visibilitychange", function () {
      postToPage({ ch: XlProtocol.CHANNEL, push: "visibility", visible: !document.hidden });
    });
    $("#menu-btn").addEventListener("click", function () { toggleMenu($("#menu").hidden); });
    $("#menu").addEventListener("click", function (e) { var a = e.target.getAttribute("data-act"); if (a) onMenu(a); });
    document.addEventListener("keydown", function (e) { if (e.key === "Escape") toggleMenu(false); });
    $("#apply").addEventListener("click", function () { storePage($("#source").value, "custom"); });
    $("#cancel").addEventListener("click", function () { if (state.page) showPage(state.page); });
    $("#file").addEventListener("change", function (e) {
      var f = e.target.files && e.target.files[0];
      if (!f) return;
      f.text().then(function (html) { $("#source").value = html; return storePage(html, f.name.replace(/\.html?$/i, "")); });
      e.target.value = "";
    });
  }

  // ---------- preview sheet (mock only) ----------

  function buildMockSheet() {
    var table = $("#grid");
    var head = table.insertRow();
    head.appendChild(document.createElement("th"));
    for (var c = 1; c <= MOCK_COLS; c++) head.appendChild(document.createElement("th")).textContent = XlMockAdapter.colLetters(c);
    for (var r = 1; r <= MOCK_ROWS; r++) {
      var row = table.insertRow();
      row.appendChild(document.createElement("th")).textContent = r;
      for (c = 1; c <= MOCK_COLS; c++) {
        var input = document.createElement("input");
        input.dataset.addr = "Sheet1!" + XlMockAdapter.colLetters(c) + r;
        input.setAttribute("aria-label", XlMockAdapter.colLetters(c) + r);
        input.addEventListener("change", onMockEdit);
        row.insertCell().appendChild(input);
      }
    }
    $("#mocksheet").hidden = false;
    refreshMockSheet();
  }

  function onMockEdit(e) {
    var raw = e.target.value.trim();
    var value = raw !== "" && isFinite(Number(raw)) ? Number(raw) : raw;
    state.adapter.write(e.target.dataset.addr, [[value]]);
  }

  function refreshMockSheet() {
    if (!state.adapter || state.adapter.kind !== "mock") return;
    var last = "Sheet1!A1:" + XlMockAdapter.colLetters(MOCK_COLS) + MOCK_ROWS;
    var sel = state.adapter.getSelection();
    state.adapter.read(last).then(function (values) {
      document.querySelectorAll("#grid input").forEach(function (input) {
        var m = /!([A-Z]+)([0-9]+)$/.exec(input.dataset.addr);
        var col = m[1].charCodeAt(0) - 65, row = Number(m[2]) - 1;
        if (document.activeElement !== input) input.value = values[row][col];
        input.parentNode.classList.toggle("sel", !!sel && sel.replace(/\$/g, "").toUpperCase() === input.dataset.addr.toUpperCase());
      });
    });
  }

  start();
})();
