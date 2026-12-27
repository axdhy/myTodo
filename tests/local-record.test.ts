import test from "node:test";
import assert from "node:assert/strict";
import { record, checkRecord } from "../src/sync/local-record";
import { defaultSettings } from "../src/types/todo";
const state = {
  bindings: {
    t: {
      kind: "task" as const,
      remote: "one",
      base: { title: "A" },
      parent: "inbox",
    },
  },
};
const workspace = {
  lists: [{ id: "inbox", name: "Inbox", groupId: "", color: "", order: 0 }],
  groups: [],
  tasks: [],
  settings: defaultSettings,
};
test("an intentional local removal survives restart but incomplete caches cannot delete cloud data", () => {
  const data = record("alice", workspace, state);
  assert.doesNotThrow(() => checkRecord("alice", data));
  assert.throws(() => checkRecord("alice", { ...data, removed: [] }));
  assert.throws(() => checkRecord("bob", data));
  assert.throws(() =>
    checkRecord("alice", { ...data, workspace: { ...workspace, lists: [] } }),
  );
});
