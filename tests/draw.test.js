// Unit tests for site/draw.js. Run: node --test tests/
"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("node:path");
const S = require(path.join(__dirname, "..", "site", "draw.js"));

function seeded(seed) { // mulberry32
  let a = seed >>> 0;
  return function () {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function names(n) { return Array.from({ length: n }, (_, i) => "P" + (i + 1)); }

function assertDerangement(list, asg) {
  assert.equal(Object.keys(asg).length, list.length);
  const receivers = Object.values(asg);
  assert.equal(new Set(receivers).size, list.length, "each person receives exactly once");
  for (const g of list) {
    assert.ok(list.includes(asg[g]), "receiver is a participant");
    assert.notEqual(asg[g], g, "nobody draws themselves");
  }
}

test("derangement is valid for every group size 2..60 and many seeds", () => {
  for (let n = 2; n <= 60; n++) {
    for (let s = 0; s < 15; s++) {
      const r = S.draw(names(n), [], { rng: seeded(n * 100 + s) });
      assert.ok(r.ok, "n=" + n);
      assertDerangement(names(n), r.assignment);
      assert.ok(S.isValid(names(n), r.assignment, []));
    }
  }
});

test("works with the default crypto RNG", () => {
  const r = S.draw(["Ann", "Bob", "Cy", "Dee"], []);
  assert.ok(r.ok);
  assertDerangement(["Ann", "Bob", "Cy", "Dee"], r.assignment);
});

test("couple exclusions are honored both ways", () => {
  const list = ["Alex", "Sam", "Jo", "Kim", "Lee", "Max"];
  const { pairs, errors } = S.parseExclusions("Alex & Sam\nJo, Kim", list);
  assert.deepEqual(errors, []);
  assert.equal(pairs.length, 4);
  for (let s = 0; s < 300; s++) {
    const r = S.draw(list, pairs, { rng: seeded(s) });
    assert.ok(r.ok);
    assertDerangement(list, r.assignment);
    assert.notEqual(r.assignment.Alex, "Sam");
    assert.notEqual(r.assignment.Sam, "Alex");
    assert.notEqual(r.assignment.Jo, "Kim");
    assert.notEqual(r.assignment.Kim, "Jo");
    assert.ok(S.isValid(list, r.assignment, pairs));
  }
});

test("one-way exclusion only blocks one direction", () => {
  const list = ["A", "B", "C"];
  const { pairs } = S.parseExclusions("A -> B", list);
  assert.deepEqual(pairs, [["A", "B"]]);
  // With 3 people and A not drawing B, the only valid draw is A->C, C->B, B->A.
  for (let s = 0; s < 50; s++) {
    const r = S.draw(list, pairs, { rng: seeded(s) });
    assert.ok(r.ok);
    assert.deepEqual(r.assignment, { A: "C", B: "A", C: "B" });
  }
  assert.deepEqual(S.parseExclusions("A > B", list).pairs, [["A", "B"]]);
});

test("household line excludes every pair among its members", () => {
  const list = names(9);
  const { pairs } = S.parseExclusions("P1, P2, P3\nP4 + P5", list);
  assert.equal(pairs.length, 6 + 2);
  for (let s = 0; s < 200; s++) {
    const r = S.draw(list, pairs, { rng: seeded(s) });
    assert.ok(r.ok && S.isValid(list, r.assignment, pairs));
    for (const [g, x] of pairs) assert.notEqual(r.assignment[g], x);
  }
});

test("heavily constrained but feasible groups still succeed (matching fallback)", () => {
  // Everyone may only give to the next person: exactly one valid draw (a single cycle).
  const list = names(12);
  const pairs = [];
  for (let i = 0; i < 12; i++)
    for (let j = 0; j < 12; j++)
      if (i !== j && j !== (i + 1) % 12) pairs.push([list[i], list[j]]);
  const r = S.draw(list, pairs, { rng: seeded(7) });
  assert.ok(r.ok);
  for (let i = 0; i < 12; i++) assert.equal(r.assignment[list[i]], list[(i + 1) % 12]);
});

test("impossible cases are detected", () => {
  assert.equal(S.draw([], []).ok, false);
  assert.equal(S.draw(["Solo"], []).ok, false);
  // 2 people who are a couple
  let r = S.draw(["A", "B"], S.parseExclusions("A & B", ["A", "B"]).pairs);
  assert.equal(r.ok, false);
  assert.match(r.reason, /excluded from everyone|Nobody is allowed/);
  // one household of 3 in a group of 4: the 3 can only all give to D -> impossible (Hall violation)
  const list = ["A", "B", "C", "D"];
  r = S.draw(list, S.parseExclusions("A, B, C", list).pairs, { rng: seeded(1) });
  assert.equal(r.ok, false);
  assert.match(r.reason, /impossible/);
  // nobody may draw D
  r = S.draw(list, S.parseExclusions("A > D\nB > D\nC > D", list).pairs);
  assert.equal(r.ok, false);
  assert.match(r.reason, /Nobody is allowed to draw D/);
  // two couples among 4 people is still possible
  r = S.draw(list, S.parseExclusions("A & B\nC & D", list).pairs, { rng: seeded(2) });
  assert.ok(r.ok);
});

test("parseNames trims, splits on newlines/commas and rejects duplicates", () => {
  const r = S.parseNames("  Alex \nSam, Jo\n\n  alex\nMary  Jo; Kim");
  assert.deepEqual(r.names, ["Alex", "Sam", "Jo", "Mary Jo", "Kim"]);
  assert.equal(r.errors.length, 1);
  assert.match(r.errors[0], /Duplicate/);
});

test("parseExclusions reports unknown names and single-name lines", () => {
  const r = S.parseExclusions("Alex & Zed\nSam", ["Alex", "Sam"]);
  assert.equal(r.pairs.length, 0);
  assert.equal(r.errors.length, 2);
  // case-insensitive matching returns canonical names
  assert.deepEqual(S.parseExclusions("alex & SAM", ["Alex", "Sam"]).pairs, [["Alex", "Sam"], ["Sam", "Alex"]]);
});

test("reveal link encode/decode roundtrip, including unicode", () => {
  const cases = [
    { g: "Alex", r: "Sam" },
    { g: "Zoë", r: "José Núñez", e: "Office party 🎄", b: "$25", d: "2026-12-18", m: "No socks!" },
    { g: "김민수", r: "佐藤", e: "Family" },
  ];
  for (const c of cases) {
    const t = S.encodeReveal(c);
    assert.match(t, /^s1[A-Za-z0-9_-]+$/, "URL-safe token");
    assert.ok(!t.includes(c.r), "receiver is not visible in the token");
    assert.deepEqual(S.decodeReveal(t), c);
    assert.deepEqual(S.decodeReveal("#r=" + t), c);
  }
});

test("encodeReveal drops empty fields; decodeReveal rejects garbage", () => {
  assert.deepEqual(S.decodeReveal(S.encodeReveal({ g: "A", r: "B", e: "", b: null })), { g: "A", r: "B" });
  for (const bad of ["", "s1", "s1!!!", "abc", "s1" + "A".repeat(10), null, undefined])
    assert.equal(S.decodeReveal(bad), null);
});

test("token is not plain base64 of the JSON (light obfuscation)", () => {
  const t = S.encodeReveal({ g: "Alex", r: "Sam" });
  const plain = Buffer.from(t.slice(2).replace(/-/g, "+").replace(/_/g, "/"), "base64").toString("latin1");
  assert.ok(!plain.includes("Sam"));
});
