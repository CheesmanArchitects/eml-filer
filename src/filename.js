/*
 * Filename rules for filed emails.
 *
 *   yyyy-mm-dd_hh-mm-ss_Subject_Words.eml
 *
 * - Date/time is the email's received time (sent time for sent items), in the PC's local time zone.
 * - A hyphen is used between hours, minutes and seconds because ":" is not allowed in Windows filenames.
 * - Subject: accents are converted to plain letters (é -> e, ß -> ss), every character that is not
 *   A-Z, a-z or 0-9 is treated as a word break, and words are joined with "_" (or with nothing,
 *   if the "remove" option is chosen). Optional: strip RE:/FW: style prefixes.
 * - Subject is cut to a maximum length (default 80) at a word boundary where possible.
 * - Empty subject becomes "NoSubject".
 * - Duplicate names get _2, _3, ... before ".eml".
 *
 * Works in the browser (window.EmlFilename) and in Node (module.exports) for tests.
 */
(function (root) {
  "use strict";

  var SPECIAL_MAP = {
    "ß": "ss", "ẞ": "SS", "æ": "ae", "Æ": "AE", "œ": "oe", "Œ": "OE",
    "ø": "o", "Ø": "O", "đ": "d", "Đ": "D", "ł": "l", "Ł": "L",
    "þ": "th", "Þ": "TH", "ð": "d", "Ð": "D", "ı": "i", "&": " and "
  };

  var PREFIX_RE = /^\s*((re|fw|fwd|aw|wg|sv|vs|tr|antw|rif|res|enc)\s*(\[\d+\]|\(\d+\))?\s*[:：]\s*)+/i;

  function pad(n) { return (n < 10 ? "0" : "") + n; }

  function formatTimestamp(date) {
    var d = date instanceof Date ? date : new Date(date);
    if (isNaN(d.getTime())) d = new Date();
    return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()) + "_" +
      pad(d.getHours()) + "-" + pad(d.getMinutes()) + "-" + pad(d.getSeconds());
  }

  function cleanSubject(subject, opts) {
    opts = opts || {};
    var joiner = opts.mode === "remove" ? "" : "_";
    var maxLen = opts.maxLength > 0 ? opts.maxLength : 80;
    var s = String(subject == null ? "" : subject);

    if (opts.stripPrefixes) s = s.replace(PREFIX_RE, "");

    // Convert special letters, then strip accents.
    s = s.replace(/[ßẞæÆœŒøØđĐłŁþÞðÐı&]/g, function (c) { return SPECIAL_MAP[c]; });
    s = s.normalize("NFKD").replace(/[̀-ͯ]/g, "");

    var words = s.split(/[^A-Za-z0-9]+/).filter(Boolean);
    if (words.length === 0) return "NoSubject";

    var out = "";
    for (var i = 0; i < words.length; i++) {
      var next = out ? out + joiner + words[i] : words[i];
      if (next.length > maxLen) {
        if (!out) out = words[i].slice(0, maxLen); // a single very long word
        break;
      }
      out = next;
    }
    return out;
  }

  function buildBaseName(date, subject, opts) {
    return formatTimestamp(date) + "_" + cleanSubject(subject, opts);
  }

  // exists(name) -> Promise<boolean>. Returns the first free "<base>.eml", "<base>_2.eml", ...
  function uniqueFileName(base, exists) {
    var n = 1;
    function attempt() {
      var name = base + (n === 1 ? "" : "_" + n) + ".eml";
      return Promise.resolve(exists(name)).then(function (taken) {
        if (!taken) return name;
        n++;
        if (n > 9999) throw new Error("Too many files named " + base);
        return attempt();
      });
    }
    return attempt();
  }

  var api = {
    formatTimestamp: formatTimestamp,
    cleanSubject: cleanSubject,
    buildBaseName: buildBaseName,
    uniqueFileName: uniqueFileName
  };

  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.EmlFilename = api;
})(typeof window !== "undefined" ? window : this);
