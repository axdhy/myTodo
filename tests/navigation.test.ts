import { test } from "node:test";
import assert from "node:assert/strict";
import { readViewHash } from "../src/utils/navigation.js";
test("view location handles deep links and malformed browser input", () => {
  assert.equal(readViewHash("#important"), "important");
  assert.equal(readViewHash("#%E4%BB%BB%E5%8A%A1"), "任务");
  assert.equal(readViewHash("#%"), "myday");
  assert.equal(readViewHash("#" + "x".repeat(101)), "myday");
});
