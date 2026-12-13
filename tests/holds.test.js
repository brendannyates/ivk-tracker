// node --test tests/   Unlinked holds: blank MRN in NextGen, only the name column left (invented names, codes and MRNs only)
const test = require("node:test"), assert = require("node:assert/strict");
const C = require("../core.js");

const T = C.serialOf(new Date(2026, 9, 21));   // Wednesday Oct 21 2026
const PROV = "Rivera MD, Ana Maria", FU = "IV Ketamine Follow Up", LOC = "Castro Street";

test("report with LASFIR in column B and the name on the end: an unlinked hold keeps only its code, Status HOLD", () => {
  for (const B of ["Patient", "LASFIR"]) {
    const aoa = [["MRN", B, "Appointment Date", "Time", "Provider", "Appointment Type", "Status", "Location", "Patient"],
      ["990001", "TESANN", T, "1:30 PM", PROV, FU, "Expected", LOC, "Test, Ann"],
      ["", "", T + 3, "10:00 AM", PROV, FU, "Expected", LOC, "Smith, Jane"],
      ["", "", "", "", "", "", "", "", ""]];
    const rows = C.parseReport(aoa);
    assert.equal(rows.length, 2, B);
    assert.deepEqual(rows[0].slice(0, 2), ["990001", "TESANN"]);
    assert.equal(rows[0][6], "Expected");
    assert.deepEqual([rows[1][0], rows[1][1], rows[1][2], rows[1][6]], ["", "SMIJAN", T + 3, "HOLD"]);
    assert.equal(rows[1].length, 8);
    assert.ok(!JSON.stringify(rows).includes("Smith") && !JSON.stringify(rows).includes("Test, Ann"), "names never leave the parser");
  }
});

test("older report (one Patient column): blank-MRN rows are still skipped", () => {
  const rows = C.parseReport([["MRN", "Appointment Date", "Time", "Provider", "Appointment Type", "Patient", "Status"],
    ["990001", T, "1:30 PM", PROV, FU, "TESANN", "Expected"], ["", T, "2:00 PM", PROV, FU, "SMIJAN", "Expected"]]);
  assert.equal(rows.length, 1);
});

const AP_H = ["MRN", "LASFIR", "Date", "Time", "Provider", "Event", "Status", "Location", "Name", "Lookup Key"];
const ap = (mrn, code, date, min, status = "Expected", name = code) => [mrn, code, date, min / 1440, PROV, FU, status, LOC, name, ""];

test("appts: HOLD rows with no MRN are kept and marked unlinked; the Name formula doesn't override HOLD rows", () => {
  const A = C.appts([AP_H, ap("990001", "TESANN", T, 600), ap("", "SMIJAN", T + 2, 600, "HOLD", "#N/A"), ap("", "", T + 3, 600, "HOLD", "")]);
  assert.equal(A.length, 2);
  assert.ok(!A[0].unlinked && A[0].code === "TESANN");
  assert.ok(A[1].unlinked && A[1].code === "SMIJAN" && A[1].mrn === "");
  assert.ok(C.isUnlinked(A[1]) && !C.isCancelled(A[1]));
  // the old header (Patient) still reads
  const B = C.appts([AP_H.map(h => h === "LASFIR" ? "Patient" : h), ap("", "SMIJAN", T, 600, "HOLD")]);
  assert.equal(B[0].code, "SMIJAN");
});

const P = [
  { mrn: "990001", code: "TESANN", status: "Ongoing", freq: "every 2 weeks" },
  { mrn: "990002", code: "DOEJON", status: "Discharged", freq: "every 4 weeks" },
  { mrn: "990003", code: "ROEMAR", status: "Ongoing", freq: "every 4 weeks" },
  { mrn: "990004", code: "TWOCOD", status: "Ongoing", freq: "weekly" }, { mrn: "990005", code: "TWOCOD", status: "Ongoing", freq: "weekly" }];
const linked = (mrn, d, status = "Expected") => ({ mrn, code: "", date: d, time: 600, provider: PROV, event: FU, status, loc: LOC });
const hold = (code, d) => ({ mrn: "", code, date: d, time: 660, provider: PROV, event: FU, status: "HOLD", loc: LOC, unlinked: true });

test("codeMatch: one patient with the code, never two", () => {
  assert.equal(C.codeMatch(P, "TESANN").mrn, "990001");
  assert.equal(C.codeMatch(P, "TWOCOD"), null);
  assert.equal(C.codeMatch(P, "NOBODY"), null);
});

test("unlinkedItems: within 2 weeks, too close to a linked visit, inactive patient, not on the tracker", () => {
  const A = [
    linked("990001", T + 30), hold("TESANN", T + 33),   // every 2 weeks: 3 days from a linked visit -> close (not soon)
    hold("TESANN", T + 44),                              // 14 days after the linked visit: fits the cadence, not soon -> nothing
    hold("DOEJON", T + 40),                              // discharged -> inactive
    hold("NOBODY", T + 5),                               // not on the tracker, within 2 weeks -> soon + nomatch
    hold("NOBODY", T + 60),                              // not on the tracker, far out -> nothing to say yet
    linked("990003", T + 20, "Cancelled"), hold("ROEMAR", T + 20),   // the linked visit is cancelled: no clash, not soon
    hold("TESANN", T - 3),                               // past: ignored
    Object.assign(hold("ROEMAR", T + 2), { status: "Cancelled" })    // cancelled hold: ignored
  ];
  const L = C.unlinkedItems(A, P, T, {});
  const got = L.map(x => [x.a.code, x.a.date - T, x.why.join("+"), x.nomatch]);
  assert.deepEqual(got, [["NOBODY", 5, "soon", true], ["TESANN", 33, "close", false], ["DOEJON", 40, "inactive", false]]);
  assert.equal(L[1].close.gap, 3);
  // same day as a linked visit is always close, even with no frequency
  const S = C.unlinkedItems([linked("990001", T + 50), hold("TESANN", T + 50)], [{ mrn: "990001", code: "TESANN", status: "Ongoing", freq: "" }], T, {});
  assert.deepEqual(S.map(x => x.why), [["close"]]);
  // a matched patient attached in memory (a.p) is used as is
  const M = C.unlinkedItems([Object.assign(hold("TESANN", T + 1), { p: P[0], mrn: "990001" })], P, T, {});
  assert.deepEqual(M[0].why, ["soon"]); assert.equal(M[0].nomatch, false);
});
