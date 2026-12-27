import test from "node:test";
import assert from "node:assert/strict";
import { importSnapshot } from "../src/sync/offline-import";
import { record } from "../src/sync/local-record";
import { defaultSettings, type Task } from "../src/types/todo";
import { syncMicrosoft } from "../src/sync/microsoft";

function fixture(id: string) {
  return record(
    id,
    {
      settings: { ...defaultSettings },
      groups: [],
      lists: [
        { id: "inbox", name: "任务", color: "#123", order: 0, groupId: "" },
      ],
      tasks: [],
    },
    { bindings: {} },
  );
}
test("one-way snapshot copies cached objects without sharing IDs, settings or sync state", () => {
  const local = fixture("local"),
    cloud = fixture("microsoft:one");
  cloud.workspace.groups.push({ id: "g", name: "Group" });
  cloud.workspace.lists[0]!.groupId = "g";
  cloud.workspace.settings.dark = true;
  cloud.sync.lastSync = "old";
  cloud.workspace.tasks.push({
    id: "t",
    listId: "inbox",
    title: "pending",
    note: "note",
    steps: [{ id: "s", title: "step", completed: false }],
    stepNotes: { s: "step note" },
    attachments: [
      {
        id: "f",
        name: "cached",
        dataUrl: "data:text/plain;base64,YQ==",
        remote: true,
        size: 1,
      },
      { id: "other", dataUrl: "", name: "not cached", size: 1 },
    ],
    categories: [],
  } as Task);
  const before = structuredClone(cloud);
  assert.deepEqual(importSnapshot(local, cloud), {
    tasks: 1,
    lists: 1,
    missingFiles: 1,
    skipped: 0,
  });
  const imported = local.workspace.tasks[0]!;
  assert.notEqual(imported.id, "t");
  assert.equal(imported.listId, local.workspace.lists[1]!.id);
  assert.equal(
    local.workspace.lists[1]!.groupId,
    local.workspace.groups[0]!.id,
  );
  assert.equal(imported.stepNotes![imported.steps[0]!.id], "step note");
  assert.equal(imported.attachments.length, 1);
  assert.equal(imported.attachments[0]!.remote, false);
  assert.deepEqual(local.sync, { bindings: {} });
  assert.equal(local.workspace.settings.dark, defaultSettings.dark);
  imported.title = "edited offline";
  assert.equal(importSnapshot(local, cloud).skipped, 1);
  assert.equal(imported.title, "edited offline");
  assert.deepEqual(cloud, before);
  assert.equal(
    importSnapshot(local, { ...cloud, account: "microsoft:two" }).tasks,
    1,
  );
  assert.throws(() => importSnapshot(cloud, local));
});
test("local workspace cannot enter the Graph sync pipeline", async () => {
  const local = fixture("local");
  for (const mode of ["upload", "pull"] as const) {
    await assert.rejects(
      syncMicrosoft(
        local.workspace,
        local.sync,
        local.account,
        "unused",
        mode,
        async () => {},
        () => {},
      ),
      /永久离线/,
    );
  }
});
