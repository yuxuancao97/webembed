import test from "node:test";
import assert from "node:assert/strict";
import { verdictFrom, sourceMatches } from "../lib/framing.mjs";

const ORIGIN = "https://yuxuancao97.github.io";
const h = (o) => new Headers(o);

test("no headers: embeddable", () => {
  assert.equal(verdictFrom(h({}), "https://a.com/", ORIGIN).embeddable, true);
});

test("X-Frame-Options DENY and SAMEORIGIN refuse", () => {
  assert.equal(verdictFrom(h({ "x-frame-options": "DENY" }), "", ORIGIN).embeddable, false);
  assert.equal(verdictFrom(h({ "x-frame-options": "sameorigin" }), "", ORIGIN).embeddable, false);
});

test("frame-ancestors wins over X-Frame-Options", () => {
  const v = verdictFrom(h({ "x-frame-options": "DENY", "content-security-policy": "default-src 'self'; frame-ancestors *" }), "", ORIGIN);
  assert.equal(v.embeddable, true);
});

test("frame-ancestors lists", () => {
  const csp = (fa) => verdictFrom(h({ "content-security-policy": "frame-ancestors " + fa }), "", ORIGIN).embeddable;
  assert.equal(csp("'none'"), false);
  assert.equal(csp("'self'"), false);
  assert.equal(csp("https:"), true);
  assert.equal(csp("https://yuxuancao97.github.io"), true);
  assert.equal(csp("https://*.github.io"), true);
  assert.equal(csp("https://example.com"), false);
});

test("source matching", () => {
  assert.equal(sourceMatches("https://*.github.io", ORIGIN), true);
  assert.equal(sourceMatches("*.github.io", ORIGIN), true);
  assert.equal(sourceMatches("http://yuxuancao97.github.io", ORIGIN), false);
  assert.equal(sourceMatches("yuxuancao97.github.io:443", ORIGIN), true);
  assert.equal(sourceMatches("yuxuancao97.github.io:8443", ORIGIN), false);
  assert.equal(sourceMatches("https://localhost:3000", "https://localhost:3000"), true);
});
