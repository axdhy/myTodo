import test from "node:test";
import assert from "node:assert/strict";
import { importSnapshot } from "../src/sync/offline-import";
import { record } from "../src/sync/local-record";
import { defaultSettings, type Task } from "../src/types/todo";
import {
  GraphClient,
  syncMicrosoft,
  workspaceEntities,
} from "../src/sync/microsoft";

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

test("extra list metadata stays local without blocking task sync", () => {
  const cloud = fixture("microsoft:one");
  const rows = () =>
    workspaceEntities(cloud.workspace, cloud.sync, cloud.account);
  const before = rows();
  Object.assign(cloud.workspace.lists[0]!, { displayColor: "blue" });
  assert.deepEqual(rows(), before);
});

test("missing group baseline preserves layout while Graph still imports tasks", async (t) => {
  const { workspace, sync, account } = fixture("microsoft:one");
  const group = { id: "microsoft-group-one", name: "Keep" };
  workspace.groups.push(group);
  Object.assign(workspace.lists[0]!, {
    groupId: group.id,
    displayColor: "blue",
  });
  let auxiliaryReads = 0;
  let body = false;
  const invoke = async (cmd: string) => {
    if (cmd === "plugin:http|fetch") return 1;
    if (cmd === "plugin:http|fetch_send") {
      auxiliaryReads++;
      body = true;
      return {
        rid: 2,
        status: 200,
        statusText: "OK",
        headers: [],
        url: "https://substrate.office.com/",
      };
    }
    if (cmd === "plugin:http|fetch_read_body") {
      if (!body) return [1];
      body = false;
      return [...new TextEncoder().encode(JSON.stringify({ Value: [] })), 0];
    }
    throw Error(cmd);
  };
  Object.defineProperty(globalThis, "window", {
    configurable: true,
    value: { __TAURI_INTERNALS__: { invoke } },
  });
  t.after(() => {
    Reflect.deleteProperty(globalThis, "window");
  });
  t.mock.method(
    GraphClient.prototype,
    "request",
    async (path: string, method = "GET") => {
      assert.equal(method, "GET");
      if (path.includes("?cursor=1"))
        return { value: [], "@odata.deltaLink": path };
      if (path.endsWith("/lists/delta"))
        return {
          "@odata.deltaLink":
            "https://graph.microsoft.com/v1.0/me/todo/lists/delta?cursor=1",
          value: [
            {
              id: "in",
              displayName: "Inbox",
              wellknownListName: "defaultList",
            },
          ],
        };
      if (path.includes("/tasks/delta"))
        return {
          value: [
            {
              id: "t",
              title: "Imported",
              hasAttachments: false,
              status: "notStarted",
            },
          ],
          "@odata.deltaLink":
            "https://graph.microsoft.com/v1.0/me/todo/lists/in/tasks/delta",
        };
      return { value: [] };
    },
  );
  const result = await syncMicrosoft(
    workspace,
    sync,
    account,
    "test",
    "pull",
    async () => {},
    () => {},
    {},
    "org",
  );
  assert.equal(result.groupsPaused, true);
  assert.equal(result.organizationAvailable, true);
  assert.deepEqual(workspace.groups, [group]);
  assert.equal(workspace.lists[0]!.groupId, group.id);
  assert.equal(sync.organization, undefined);
  assert.equal(workspace.tasks[0]?.title, "Imported");
  const run = () =>
    syncMicrosoft(
      workspace,
      sync,
      account,
      "test",
      "pull",
      async () => {},
      () => {},
      {},
      "org",
    );
  auxiliaryReads = 0;
  const cached = await run();
  assert.equal(cached.layoutChecked, false);
  assert.equal(cached.daysChecked, false);
  assert.equal(auxiliaryReads, 0);
  sync.dayCheck = Date.now() - 600001;
  assert.equal((await run()).daysChecked, true);
  assert.equal(auxiliaryReads, 1);
  workspace.groups[0]!.name = "Renamed";
  assert.equal((await run()).layoutChecked, true);
  assert.equal(auxiliaryReads, 3);
});
