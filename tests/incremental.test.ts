import { test } from "node:test";
import assert from "node:assert/strict";
import "./dom.js";
import { GraphClient, GraphError, syncMicrosoft } from "../src/sync/microsoft";
import { defaultSettings, type Workspace } from "../src/types/todo";
import type { SyncState } from "../src/sync/sync-engine";

const root = "/v1.0/me/todo/lists";
const tasks = root + "/in/tasks";
const second = root + "/other/tasks";
function setup(t: import("node:test").TestContext, count = 3) {
  const inbox = {
    id: "in",
    displayName: "Inbox",
    wellknownListName: "defaultList",
    isOwner: true,
  };
  const other = {
    id: "other",
    displayName: "Other",
    wellknownListName: "none",
    isOwner: true,
  };
  const rows = Array.from({ length: count }, (_, n) => ({
    id: "t" + n,
    title: "Task " + n,
    hasAttachments: false,
    checklistItems: [],
  }));
  const changes = {
    lists: [] as any[],
    tasks: [] as any[],
    expired: "",
    missing: false,
  };
  const calls: string[] = [];
  const cursor = (path: string) =>
    "https://graph.microsoft.com" + path + "/delta?token=opaque";
  t.mock.method(
    GraphClient.prototype,
    "request",
    async (path: string, method = "GET", data?: any) => {
      calls.push(method + " " + path);
      if (method === "PATCH") {
        const task = rows.find((r) => path === tasks + "/" + r.id)!;
        Object.assign(task, data);
        return task;
      }
      assert.equal(method, "GET");
      if (path === root)
        return { value: changes.missing ? [inbox] : [inbox, other] };
      for (const [collection, initial, delta] of [
        [root, [inbox, other], changes.lists],
        [tasks, rows, changes.tasks],
        [second, [], []],
      ] as const) {
        if (path === cursor(collection) && changes.expired === collection)
          throw new GraphError(410);
        if (collection === second && changes.missing && path === cursor(second))
          throw new GraphError(404);
        if (path === collection + "/delta" || path === cursor(collection))
          return {
            value: structuredClone(
              path === cursor(collection) ? delta : initial,
            ),
            "@odata.deltaLink": cursor(collection),
          };
      }
      if (path.endsWith("/attachments"))
        return {
          value: [
            {
              id: "a",
              name: "example.txt",
              contentType: "text/plain",
              size: 1,
            },
          ],
        };
      if (path.endsWith("/attachments/a")) return { contentBytes: "QQ==" };
      if (path.endsWith("/linkedResources")) return { value: [] };
      const route = path.split("?")[0]!;
      if (route === root + "/in") return inbox;
      if (route === root + "/other") return other;
      const task = rows.find((row) => route === tasks + "/" + row.id);
      assert.ok(task, "unexpected request " + path);
      return structuredClone(task);
    },
  );
  let state: SyncState = { bindings: {} };
  let workspace: Workspace = {
    lists: [{ id: "inbox", name: "Inbox", color: "", order: 0, groupId: "" }],
    tasks: [],
    groups: [],
    settings: { ...defaultSettings },
  };
  async function run(mode: "pull" | "upload" = "pull", full = false) {
    calls.length = 0;
    const w = structuredClone(workspace);
    const next = structuredClone(state);
    await syncMicrosoft(
      w,
      next,
      "microsoft:sample",
      "token",
      mode,
      async () => {
        workspace = JSON.parse(JSON.stringify(w));
        state = JSON.parse(JSON.stringify(next));
      },
      () => {},
      {},
      undefined,
      full,
    );
    return calls.filter((c) => c.includes("/tasks/t") && c.includes("expand"))
      .length;
  }
  return {
    run,
    changes,
    rows,
    calls,
    cursor,
    other,
    get workspace() {
      return workspace;
    },
    get state() {
      return state;
    },
  };
}

test("persisted cursors serve manual pull and upload; only touched tasks are fetched", async (t) => {
  const f = setup(t, 100);
  assert.equal(await f.run(), 100);
  for (const mode of ["pull", "upload"] as const) {
    assert.equal(await f.run(mode), 0);
    assert.deepEqual(
      f.calls,
      [root, tasks, second].map((p) => "GET " + f.cursor(p)),
    );
  }
  f.rows[5]!.title = "Changed";
  f.changes.tasks = [{ id: "t5" }];
  assert.equal(await f.run("upload"), 1);
  assert.equal(f.workspace.tasks[5]!.title, "Changed");
  f.changes.tasks = [];
  f.workspace.tasks[6]!.title = "Local";
  assert.equal(await f.run("upload"), 1);
  assert.deepEqual(
    f.calls.filter((c) => c.startsWith("PATCH")),
    ["PATCH " + tasks + "/t6"],
  );
  assert.equal(f.rows[6]!.title, "Local");
});

test("a 410 rebuilds only the expired scope, while explicit rebuild stays read-only", async (t) => {
  const f = setup(t);
  await f.run();
  f.changes.expired = second;
  assert.equal(await f.run(), 0);
  assert.ok(f.calls.includes("GET " + second + "/delta"));
  assert.ok(!f.calls.includes("GET " + tasks + "/delta"));
  f.changes.expired = root;
  assert.equal(await f.run(), 0);
  assert.ok(f.calls.includes("GET " + root + "/delta"));
  f.changes.expired = "";
  f.workspace.tasks[1]!.title = "Not yet sent";
  assert.equal(await f.run("pull", true), 3);
  assert.ok(
    f.calls.every((c) => c.startsWith("GET ") && !c.includes("token=opaque")),
  );
  assert.equal(f.workspace.tasks[1]!.title, "Not yet sent");
  await assert.rejects(f.run("upload", true), /仅允许拉取/);
  assert.equal(f.calls.length, 0);
});

test("the child audit spreads overdue details and limits repeated manual checks", async (t) => {
  const f = setup(t, 100);
  await f.run();
  const cursor = f.state.delta![tasks] as any;
  for (const stamp of Object.values(cursor.details) as any[]) stamp.checked = 0;
  assert.equal(await f.run(), 4);
  assert.equal(await f.run(), 0);
});

test("a stale list cursor is checked against live membership before accepting a 404", async (t) => {
  const f = setup(t);
  await f.run();
  f.changes.missing = true;
  await f.run();
  assert.ok(f.calls.includes("GET " + root));
  assert.equal(f.workspace.lists.length, 1);
  assert.equal(f.state.delta?.[second], undefined);
  assert.equal(f.workspace.tasks.length, 3);
});

test("list-only updates do not force rereading tasks, new bindings use delta before rebuilding", async (t) => {
  const f = setup(t);
  await f.run();
  f.other.displayName = "New";
  f.changes.lists = [{ id: "other" }];
  assert.equal(await f.run(), 0);
  assert.equal(f.workspace.lists[1]!.name, "New");
  delete f.state.delta![tasks]!.items.t2;
  f.changes.lists = [];
  f.changes.tasks = [{ id: "t2" }];
  assert.equal(await f.run(), 1);
  assert.ok(!f.calls.includes("GET " + tasks + "/delta"));
});

test("an unchanged task keeps its cached attachment across restart without downloading it", async (t) => {
  const f = setup(t);
  f.rows[0]!.hasAttachments = true;
  await f.run();
  assert.ok(f.calls.some((c) => c.endsWith("/attachments/a")));
  const file = f.workspace.tasks[0]!.attachments[0]!;
  assert.ok(file.dataUrl.endsWith("QQ=="));
  assert.equal(await f.run("upload"), 0);
  assert.equal(
    f.calls.some((c) => c.includes("/attachments")),
    false,
  );
  assert.deepEqual(f.workspace.tasks[0]!.attachments[0], file);
});
test("a failed full read cannot advance a saved cursor or discard unsent edits", async (t) => {
  const f = setup(t);
  await f.run();
  f.workspace.tasks[0]!.title = "Keep";
  const prior = structuredClone(f.state);
  f.rows[0]!.title = "Changed remotely";
  await assert.rejects(f.run("pull", true), /title/);
  assert.deepEqual(f.state, prior);
  assert.equal(f.workspace.tasks[0]!.title, "Keep");
  assert.ok(f.calls.every((c) => c.startsWith("GET ")));
});
