import { test } from "node:test";
import assert from "node:assert/strict";
import { nextDue } from "../src/utils/recurrence.js";
test("monthly and yearly repetition clamps calendar boundary", () => {
  assert.equal(nextDue("2026-01-31", "monthly"), "2026-02-28");
  assert.equal(nextDue("2024-02-29", "yearly"), "2025-02-28");
});
test("workdays skips weekends and weekly crosses year", () => {
  assert.equal(nextDue("2026-10-30", "weekdays"), "2026-11-02");
  assert.equal(nextDue("2026-12-28", "weekly"), "2027-01-04");
});
test("custom intervals preserve calendar semantics", () => {
  assert.equal(nextDue("2026-11-01", "custom", 2, "week"), "2026-11-15");
  assert.equal(nextDue("2026-12-31", "custom", 2, "month"), "2027-02-28");
});
