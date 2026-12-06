/*
 * Builds the iframe document for a user page: injects the page API before the page's own scripts.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.XlPageDoc = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  var SOFT_LIMIT = 1.5 * 1024 * 1024; // add-in settings are small; very large pages may not save

  function inject(html, sdkSource) {
    var tag = "<script>" + String(sdkSource).replace(/<\/script/gi, "<\\/script") + "</script>";
    var head = /<head[^>]*>/i.exec(html);
    if (head) return html.slice(0, head.index + head[0].length) + tag + html.slice(head.index + head[0].length);
    var htmlTag = /<html[^>]*>/i.exec(html);
    if (htmlTag) return html.slice(0, htmlTag.index + htmlTag[0].length) + "<head>" + tag + "</head>" + html.slice(htmlTag.index + htmlTag[0].length);
    return tag + html;
  }

  function byteLength(text) {
    if (typeof TextEncoder !== "undefined") return new TextEncoder().encode(text).length;
    return Buffer.byteLength(text, "utf8");
  }

  // Returns { ok, error, warning } for a page the user wants to store.
  function check(html) {
    if (typeof html !== "string" || !/\S/.test(html)) return { ok: false, error: "페이지 내용이 비어 있습니다." };
    if (!/<(html|body|div|main|section|svg|canvas|script|style|p|h[1-6])\b/i.test(html)) {
      return { ok: false, error: "HTML 문서로 보이지 않습니다." };
    }
    var size = byteLength(html);
    var warning = null;
    if (size > SOFT_LIMIT) warning = "페이지가 " + (size / 1048576).toFixed(1) + " MB 입니다. 일부 Excel 에서 통합 문서에 저장되지 않을 수 있습니다.";
    if (/<link[^>]+href=["'](?!https?:|data:)[^"']+["']/i.test(html) || /<script[^>]+src=["'](?!https?:|data:)[^"']+["']/i.test(html)) {
      warning = (warning ? warning + " " : "") + "상대 경로로 연결한 파일이 있습니다. npm run pack 으로 한 파일로 합쳐야 보입니다.";
    }
    return { ok: true, error: null, warning: warning, size: size };
  }

  return { inject: inject, check: check, SOFT_LIMIT: SOFT_LIMIT };
});
