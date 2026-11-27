/* Secret Santa drawing logic — Quietstack Labs. Runs fully in the browser (and in Node for tests).
 * No network, no storage, no tracking.
 *
 * API (window.SecretSanta / module.exports):
 *   parseNames(text)                -> {names, errors}
 *   parseExclusions(text, names)    -> {pairs:[[giver, receiver]], errors}
 *   draw(names, pairs, {rng})       -> {ok:true, assignment:{giver: receiver}} | {ok:false, reason}
 *   isValid(names, assignment, pairs) -> bool
 *   encodeReveal(obj) / decodeReveal(token)
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.SecretSanta = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  var MAX_NAMES = 200;

  function norm(s) { return String(s).trim().replace(/\s+/g, " "); }
  function key(s) { return norm(s).toLowerCase(); }

  function parseNames(text) {
    var names = [], seen = {}, errors = [];
    String(text || "").split(/[\n;]+/).forEach(function (line) {
      line.split(",").forEach(function (raw) {
        var n = norm(raw);
        if (!n) return;
        if (n.length > 60) { errors.push("Name too long: " + n.slice(0, 20) + "..."); return; }
        if (seen[key(n)]) { errors.push("Duplicate name: " + n); return; }
        seen[key(n)] = true;
        names.push(n);
      });
    });
    if (names.length > MAX_NAMES) errors.push("Too many names (max " + MAX_NAMES + ").");
    return { names: names, errors: errors };
  }

  /* One rule per line.
   *   "Alex & Sam", "Alex, Sam", "Alex + Sam", "Alex / Sam"  -> neither draws the other (couples)
   *   "Alex > Sam" or "Alex -> Sam"                           -> Alex must not draw Sam (one way)
   * Several names on one line ("Ann, Bob, Cy") exclude every pair among them (a household). */
  function parseExclusions(text, names) {
    var byKey = {}, pairs = [], errors = [], seen = {};
    (names || []).forEach(function (n) { byKey[key(n)] = n; });
    function add(a, b) {
      var k = key(a) + "\u0000" + key(b);
      if (!seen[k]) { seen[k] = true; pairs.push([a, b]); }
    }
    function resolve(raw, line) {
      var n = byKey[key(raw)];
      if (!n) errors.push('Unknown name "' + norm(raw) + '" in exclusion: ' + norm(line));
      return n;
    }
    String(text || "").split(/\n+/).forEach(function (line) {
      if (!norm(line)) return;
      var oneWay = line.match(/^(.+?)\s*-?>\s*(.+)$/);
      if (oneWay) {
        var g = resolve(oneWay[1], line), r = resolve(oneWay[2], line);
        if (g && r && g !== r) add(g, r);
        return;
      }
      var parts = line.split(/\s*[,&+\/]\s*/).map(norm).filter(Boolean);
      if (parts.length < 2) { errors.push("Exclusion needs two names: " + norm(line)); return; }
      var got = parts.map(function (p) { return resolve(p, line); });
      if (got.some(function (x) { return !x; })) return;
      for (var i = 0; i < got.length; i++)
        for (var j = 0; j < got.length; j++)
          if (i !== j && got[i] !== got[j]) add(got[i], got[j]);
    });
    return { pairs: pairs, errors: errors };
  }

  function allowedMatrix(names, pairs) {
    var idx = {}, n = names.length, ok = [];
    names.forEach(function (nm, i) { idx[key(nm)] = i; });
    for (var i = 0; i < n; i++) { ok.push([]); for (var j = 0; j < n; j++) ok[i].push(i !== j); }
    (pairs || []).forEach(function (p) {
      var a = idx[key(p[0])], b = idx[key(p[1])];
      if (a !== undefined && b !== undefined) ok[a][b] = false;
    });
    return ok;
  }

  function shuffle(arr, rng) {
    for (var i = arr.length - 1; i > 0; i--) {
      var j = Math.floor(rng() * (i + 1)), t = arr[i]; arr[i] = arr[j]; arr[j] = t;
    }
    return arr;
  }

  function defaultRng() {
    var c = typeof crypto !== "undefined" && crypto.getRandomValues ? crypto : null;
    if (!c) return Math.random;
    var buf = new Uint32Array(1);
    return function () { c.getRandomValues(buf); return buf[0] / 4294967296; };
  }

  /* Perfect matching (Kuhn's augmenting paths) over a randomly ordered graph.
   * Returns receiver index per giver, or null if no valid assignment exists at all. */
  function randomMatching(ok, rng) {
    var n = ok.length, matchR = new Array(n).fill(-1), order = [];
    var adj = ok.map(function (row) {
      var l = []; row.forEach(function (v, j) { if (v) l.push(j); }); return shuffle(l, rng);
    });
    for (var i = 0; i < n; i++) order.push(i);
    shuffle(order, rng);
    function augment(u, seen) {
      for (var k = 0; k < adj[u].length; k++) {
        var v = adj[u][k];
        if (seen[v]) continue;
        seen[v] = true;
        if (matchR[v] === -1 || augment(matchR[v], seen)) { matchR[v] = u; return true; }
      }
      return false;
    }
    for (var t = 0; t < n; t++) if (!augment(order[t], new Array(n).fill(false))) return null;
    var res = new Array(n);
    matchR.forEach(function (u, v) { res[u] = v; });
    return res;
  }

  function draw(names, pairs, opts) {
    opts = opts || {};
    var rng = opts.rng || defaultRng();
    names = (names || []).slice();
    var n = names.length;
    if (n < 2) return { ok: false, reason: "Add at least 2 names (3 or more makes it a surprise)." };
    if (n > MAX_NAMES) return { ok: false, reason: "Too many names (max " + MAX_NAMES + ")." };
    var ok = allowedMatrix(names, pairs);
    for (var i = 0; i < n; i++) {
      if (!ok[i].some(Boolean)) return { ok: false, reason: names[i] + " is excluded from everyone, so they cannot draw anyone. Remove an exclusion." };
      var canBeDrawn = false;
      for (var g = 0; g < n; g++) if (ok[g][i]) canBeDrawn = true;
      if (!canBeDrawn) return { ok: false, reason: "Nobody is allowed to draw " + names[i] + ". Remove an exclusion." };
    }
    var perm = null;
    // 1) Rejection sampling: every valid draw equally likely (when it succeeds quickly).
    var idxs = []; for (var a = 0; a < n; a++) idxs.push(a);
    for (var tries = 0; tries < 3000 && !perm; tries++) {
      var p = shuffle(idxs.slice(), rng), good = true;
      for (var b = 0; b < n; b++) if (!ok[b][p[b]]) { good = false; break; }
      if (good) perm = p;
    }
    // 2) Heavily constrained groups: randomised matching. Also proves impossibility.
    if (!perm) perm = randomMatching(ok, rng);
    if (!perm) return { ok: false, reason: "These exclusions make a fair draw impossible: there is no way for everyone to give exactly one gift and receive exactly one. Remove or relax some exclusions (for example, large households in a small group)." };
    var assignment = {};
    for (var c = 0; c < n; c++) assignment[names[c]] = names[perm[c]];
    return { ok: true, assignment: assignment };
  }

  function isValid(names, assignment, pairs) {
    if (!assignment) return false;
    var ok = allowedMatrix(names, pairs), idx = {}, used = {};
    names.forEach(function (nm, i) { idx[nm] = i; });
    if (Object.keys(assignment).length !== names.length) return false;
    for (var i = 0; i < names.length; i++) {
      var r = assignment[names[i]];
      if (r === undefined || idx[r] === undefined || used[r]) return false;
      if (!ok[i][idx[r]]) return false;
      used[r] = true;
    }
    return true;
  }

  /* Reveal links: JSON -> UTF-8 -> XOR with a fixed key -> base64url, prefixed "s1".
   * This is light obfuscation so the organizer does not see results at a glance; it is NOT encryption. */
  var OBF = "quietstack-secret-santa-2026";

  function toBytes(str) {
    if (typeof TextEncoder !== "undefined") return new TextEncoder().encode(str);
    var s = unescape(encodeURIComponent(str)), out = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) out[i] = s.charCodeAt(i);
    return out;
  }
  function fromBytes(bytes) {
    if (typeof TextDecoder !== "undefined") return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    var s = ""; for (var i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
    return decodeURIComponent(escape(s));
  }
  function xor(bytes) {
    var out = new Uint8Array(bytes.length);
    for (var i = 0; i < bytes.length; i++) out[i] = bytes[i] ^ OBF.charCodeAt(i % OBF.length);
    return out;
  }
  function b64url(bytes) {
    var s = ""; for (var i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
    return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  }
  function unb64url(str) {
    var s = str.replace(/-/g, "+").replace(/_/g, "/");
    while (s.length % 4) s += "=";
    var bin = atob(s), out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  // obj: {g: giver, r: receiver, e?: event, b?: budget, d?: date, m?: message}
  function encodeReveal(obj) {
    var clean = {};
    ["g", "r", "e", "b", "d", "m"].forEach(function (k) {
      if (obj && obj[k] !== undefined && obj[k] !== null && String(obj[k]) !== "") clean[k] = String(obj[k]).slice(0, 300);
    });
    return "s1" + b64url(xor(toBytes(JSON.stringify(clean))));
  }

  function decodeReveal(token) {
    try {
      token = String(token || "").replace(/^#/, "").replace(/^r=/, "");
      if (token.slice(0, 2) !== "s1") return null;
      var obj = JSON.parse(fromBytes(xor(unb64url(token.slice(2)))));
      if (!obj || typeof obj.g !== "string" || typeof obj.r !== "string") return null;
      return obj;
    } catch (e) { return null; }
  }

  return {
    MAX_NAMES: MAX_NAMES, parseNames: parseNames, parseExclusions: parseExclusions, draw: draw,
    isValid: isValid, encodeReveal: encodeReveal, decodeReveal: decodeReveal, _allowedMatrix: allowedMatrix
  };
});
