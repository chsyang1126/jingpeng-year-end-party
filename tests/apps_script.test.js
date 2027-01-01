"use strict";

const fs = require("fs");
const path = require("path");
const vm = require("vm");
const test = require("node:test");
const assert = require("node:assert/strict");

function makeSheet(rows) {
  const state = {
    rows: rows.map((r) => r.slice()),
    clearContentsCalls: 0
  };

  function ensureCell(r, c) {
    while (state.rows.length < r) state.rows.push([]);
    const row = state.rows[r - 1];
    while (row.length < c) row.push("");
    return row;
  }

  return {
    _state: state,
    getDataRange() {
      return {
        getValues() {
          return state.rows.map((r) => r.slice());
        }
      };
    },
    getRange(r, c, nr, nc) {
      nr = nr == null ? 1 : nr;
      nc = nc == null ? 1 : nc;
      return {
        getValues() {
          const out = [];
          for (let i = 0; i < nr; i++) {
            const row = state.rows[r + i - 1] || [];
            const slice = [];
            for (let j = 0; j < nc; j++) {
              slice.push(row[c + j - 1] == null ? "" : row[c + j - 1]);
            }
            out.push(slice);
          }
          return out;
        },
        setValue(v) {
          ensureCell(r, c)[c - 1] = v;
        },
        setValues(values) {
          for (let i = 0; i < values.length; i++) {
            for (let j = 0; j < values[i].length; j++) {
              ensureCell(r + i, c + j)[c + j - 1] = values[i][j];
            }
          }
        },
        setNumberFormat() {
          return this;
        },
        clearContent() {
          for (let i = 0; i < nr; i++) {
            const row = state.rows[r + i - 1];
            if (!row) continue;
            for (let j = 0; j < nc; j++) row[c + j - 1] = "";
          }
        }
      };
    },
    getLastRow() {
      return state.rows.length;
    },
    getLastColumn() {
      return state.rows.reduce((m, row) => Math.max(m, row.length), 0);
    },
    clearContents() {
      state.clearContentsCalls += 1;
      state.rows = [];
    }
  };
}

function loadBackend(options) {
  const empSheet = makeSheet(options.employees);
  const prizeSheet = makeSheet(options.prizes || [["工號", "獎項名稱", "備註"]]);
  const lockState = { fail: !!options.failLock, held: false, timeouts: [] };
  const cacheStore = {};
  const cacheState = { puts: [], gets: 0, removes: [] };

  const context = {
    console,
    Date,
    JSON,
    Object,
    String,
    Math,
    Array,
    parseInt,
    isNaN,
    isFinite,
    SpreadsheetApp: {
      flush() {},
      getActiveSpreadsheet() {
        return {
          getSheetByName(name) {
            if (name === "敬鵬尾牙_員工名單" || name === "員工名單") return empSheet;
            if (name === "敬鵬尾牙_中獎名單" || name === "中獎名單") return prizeSheet;
            return null;
          }
        };
      },
      openById() {
        throw new Error("external prize sheet should not be needed in tests");
      }
    },
    LockService: {
      getScriptLock() {
        return {
          tryLock(ms) {
            lockState.timeouts.push(ms);
            if (lockState.fail) return false;
            lockState.held = true;
            return true;
          },
          waitLock() {
            throw new Error("waitLock should not be used");
          },
          releaseLock() {
            lockState.held = false;
          },
          hasLock() {
            return lockState.held;
          }
        };
      }
    },
    ContentService: {
      MimeType: { JSON: "application/json" },
      createTextOutput(s) {
        return {
          _s: s,
          setMimeType() {
            return this;
          },
          getContent() {
            return this._s;
          }
        };
      }
    },
    Utilities: {
      formatDate(d, tz, fmt) {
        if (fmt === "H") return "17";
        return "2027/01/14 16:00:00";
      }
    },
    CacheService: {
      getScriptCache() {
        return {
          get(key) {
            cacheState.gets += 1;
            return Object.prototype.hasOwnProperty.call(cacheStore, key) ? cacheStore[key] : null;
          },
          put(key, value, ttl) {
            cacheStore[key] = value;
            cacheState.puts.push({ key, value, ttl });
          },
          remove(key) {
            delete cacheStore[key];
            cacheState.removes.push(key);
          }
        };
      }
    }
  };

  vm.createContext(context);
  const src = fs.readFileSync(path.join(__dirname, "..", "apps_script.gs"), "utf8");
  vm.runInContext(src, context);
  return { context, empSheet, prizeSheet, lockState, cacheState, cacheStore };
}

function parseOut(out) {
  return JSON.parse(out.getContent());
}

const EMP_HEADER = ["工號", "姓名", "生日", "年資", "已報到", "報到時間", "部門", "部門代號", "課別"];

function sampleEmployees() {
  return [
    EMP_HEADER,
    ["A2094", "測試甲", "", "", "", "", "廠務部", "6000", ""],
    ["T5663", "測試乙", "", "", "已報到", new Date("2027-01-14T08:10:00Z"), "生管部", "6300", "物管課"],
    ["A13521", "測試丙", "", "", "", "", "品保部", "６１００", "品質保證課"]
  ];
}

test("CHECKIN_TIME_LIMIT stays false for testing", () => {
  const src = fs.readFileSync(path.join(__dirname, "..", "apps_script.gs"), "utf8");
  assert.match(src, /const CHECKIN_TIME_LIMIT = false;/);
});

test("normalizeId trims, uppercases, converts fullwidth, strips spaces, never pads zeros", () => {
  const { context } = loadBackend({ employees: sampleEmployees() });
  assert.equal(context.normalizeId(" a2094 "), "A2094");
  assert.equal(context.normalizeId("Ａ２０９４"), "A2094");
  assert.equal(context.normalizeId("A 2094"), "A2094");
  assert.equal(context.normalizeId("A\u00A02094"), "A2094");
  assert.equal(context.normalizeId("A02094"), "A02094");
  assert.notEqual(context.normalizeId("A02094"), "A2094");
  assert.equal(context.normalizeDeptCode(" ６２０b "), "620B");
});

test("query matches fullwidth and spaced employee IDs", () => {
  const { context } = loadBackend({
    employees: sampleEmployees(),
    prizes: [
      ["工號", "獎項名稱", "備註"],
      ["T5663", "頭獎", "請於20:00前完成兌獎，逾時視同放棄！"]
    ]
  });
  const fullwidth = parseOut(context.doGet({ parameter: { action: "query", empId: "Ａ２０９４" } }));
  assert.equal(fullwidth.success, true);
  assert.equal(fullwidth.name, "測試甲");

  const spaced = parseOut(context.doGet({ parameter: { action: "query", empId: "t 5663" } }));
  assert.equal(spaced.success, true);
  assert.equal(spaced.section, "物管課");
  assert.equal(spaced.prizes.length, 1);

  const padded = parseOut(context.doGet({ parameter: { action: "query", empId: "A02094" } }));
  assert.equal(padded.success, false);
});

test("check-in writes status and rejects mismatched department code", () => {
  const { context, empSheet } = loadBackend({ employees: sampleEmployees() });
  const badDept = parseOut(context.doGet({
    parameter: { action: "checkin", empId: "a2094", deptCode: "9999" }
  }));
  assert.equal(badDept.success, false);
  assert.equal(badDept.field, "deptCode");
  assert.equal(empSheet._state.rows[1][4], "");

  const ok = parseOut(context.doGet({
    parameter: { action: "checkin", empId: "Ａ２０９４", deptCode: "６０００" }
  }));
  assert.equal(ok.success, true);
  assert.equal(ok.already, undefined);
  assert.equal(ok.section, "");
  assert.equal(empSheet._state.rows[1][4], "已報到");

  const again = parseOut(context.doGet({
    parameter: { action: "checkin", empId: "A2094", deptCode: "6000" }
  }));
  assert.equal(again.success, true);
  assert.equal(again.already, true);
});

test("check-in lock timeout returns JSON instead of throwing", () => {
  const { context, lockState } = loadBackend({ employees: sampleEmployees(), failLock: true });
  const res = parseOut(context.doGet({
    parameter: { action: "checkin", empId: "A2094", deptCode: "6000" }
  }));
  assert.equal(res.success, false);
  assert.equal(res.retry, true);
  assert.equal(res.message, "系統忙碌，請稍後再試");
  assert.deepEqual(lockState.timeouts, [30000]);
});

test("already checked-in employee still requires matching department code", () => {
  const { context } = loadBackend({ employees: sampleEmployees() });
  const res = parseOut(context.doGet({
    parameter: { action: "checkin", empId: "T5663", deptCode: "6000" }
  }));
  assert.equal(res.success, false);
  assert.equal(res.field, "deptCode");
});

test("uploadEmployees preserves check-ins and does not clear the sheet first", () => {
  const { context, empSheet } = loadBackend({ employees: sampleEmployees() });
  const key = vm.runInContext("ADMIN_KEY", context);
  const res = parseOut(context.doPost({
    postData: {
      contents: JSON.stringify({
        action: "uploadEmployees",
        key,
        rows: [
          { empId: "T5663", name: "測試乙", dept: "生管部", deptCode: "6300", section: "物管課" },
          { empId: "Ａ１３５２１", name: "測試丙", dept: "品保部", deptCode: "6100", section: "品質保證課" }
        ]
      })
    }
  }));
  assert.equal(res.success, true);
  assert.equal(res.keptCheckins, 1);
  assert.equal(res.removed, 1);
  assert.equal(empSheet._state.clearContentsCalls, 0);
  assert.equal(empSheet._state.rows[1][0], "T5663");
  assert.equal(empSheet._state.rows[1][4], "已報到");
  assert.equal(empSheet._state.rows[2][0], "A13521");
  assert.equal(context.normalizeId(empSheet._state.rows[3][0]), "");
});

test("uploadPrizes rewrites rows without clearContents", () => {
  const { context, prizeSheet } = loadBackend({
    employees: sampleEmployees(),
    prizes: [
      ["工號", "獎項名稱", "備註"],
      ["OLD1", "舊獎", ""],
      ["OLD2", "舊獎2", ""],
      ["OLD3", "舊獎3", ""]
    ]
  });
  const key = vm.runInContext("ADMIN_KEY", context);
  const res = parseOut(context.doPost({
    postData: {
      contents: JSON.stringify({
        action: "uploadPrizes",
        key,
        rows: [["A2094", "特獎", ""], ["", "普獎", ""]]
      })
    }
  }));
  assert.equal(res.success, true);
  assert.equal(res.filledCount, 1);
  assert.equal(prizeSheet._state.clearContentsCalls, 0);
  assert.equal(prizeSheet._state.rows[1][0], "A2094");
  assert.equal(prizeSheet._state.rows[2][0], "");
  assert.equal(prizeSheet._state.rows[3][0], "");
});

test("admin key is required and CHECK-IN time limit remains off", () => {
  const { context } = loadBackend({ employees: sampleEmployees() });
  const denied = parseOut(context.doGet({ parameter: { action: "admin", key: "wrong" } }));
  assert.equal(denied.success, false);
  assert.equal(context.isWithinCheckinTime(), true);
});

test("getStats caches for 10 seconds and getAdminData stays live", () => {
  const { context, empSheet, cacheState } = loadBackend({ employees: sampleEmployees() });
  const first = parseOut(context.doGet({ parameter: { action: "stats" } }));
  assert.equal(first.total, 3);
  assert.equal(first.checked, 1);
  assert.equal(cacheState.puts.length, 1);
  assert.equal(cacheState.puts[0].ttl, 10);

  empSheet._state.rows[1][4] = "已報到";
  const cached = parseOut(context.doGet({ parameter: { action: "stats" } }));
  assert.equal(cached.checked, 1);

  const key = vm.runInContext("ADMIN_KEY", context);
  const admin = parseOut(context.doGet({ parameter: { action: "admin", key } }));
  assert.equal(admin.success, true);
  assert.equal(admin.summary.checked, 2);
  assert.equal(admin.employees.find((e) => e.empId === "A2094").checked, true);
});

test("successful check-in invalidates stats cache and lookup still normalizes IDs", () => {
  const { context, cacheState } = loadBackend({ employees: sampleEmployees() });
  parseOut(context.doGet({ parameter: { action: "stats" } }));
  const checkin = parseOut(context.doGet({
    parameter: { action: "checkin", empId: "Ａ２０９４", deptCode: "6000" }
  }));
  assert.equal(checkin.success, true);
  assert.equal(checkin.already, undefined);
  assert.equal(checkin.name, "測試甲");
  assert.ok(cacheState.removes.includes("jp_party_stats_v1"));

  const stats = parseOut(context.doGet({ parameter: { action: "stats" } }));
  assert.equal(stats.checked, 2);

  const query = parseOut(context.doGet({ parameter: { action: "query", empId: "a 13521" } }));
  assert.equal(query.success, true);
  assert.equal(query.section, "品質保證課");
  const padded = parseOut(context.doGet({ parameter: { action: "query", empId: "A02094" } }));
  assert.equal(padded.success, false);
});
