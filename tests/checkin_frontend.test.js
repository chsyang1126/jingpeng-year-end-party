"use strict";

const fs = require("fs");
const path = require("path");
const test = require("node:test");
const assert = require("node:assert/strict");

const html = fs.readFileSync(path.join(__dirname, "..", "checkin.html"), "utf8");

test("check-in page does not poll stats every 15 seconds", () => {
  assert.equal(html.includes("setInterval(loadStats"), false);
  assert.equal(/setInterval\s*\(/.test(html), false);
  assert.match(html, /loadStats\(true\)/);
  assert.match(html, /STATS_MIN_REFRESH_MS = 60000/);
  assert.match(html, /visibilitychange/);
  assert.match(html, /loadStats\(false\)/);
});

test("stats refresh after check-in is forced, foreground refresh is throttled", () => {
  assert.match(html, /if \(!force && lastStatsAt && now - lastStatsAt < STATS_MIN_REFRESH_MS\) return;/);
  assert.match(html, /bumpCount\(\);\s*loadStats\(true\);/);
});
