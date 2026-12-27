import { test } from "node:test";
import assert from "node:assert/strict";
import {
  base,
  localId,
  applyMicrosoftOrganization,
  type MicrosoftOrganization,
} from "../src/sync/microsoft-groups.js";
import {
  recoverGroupCreate,
  writeMicrosoftOrganization,
} from "../src/sync/microsoft-group-write.js";
import { SyncConflict, type SyncState } from "../src/sync/sync-engine.js";
import type { Workspace } from "../src/types/todo.js";

function fixture() {
  const cloud: MicrosoftOrganization = {
    groups: [
      { Id: "a", Name: "A", OrderDateTime: "2025-03-01T00:00:00Z" },
      { Id: "b", Name: "B", OrderDateTime: "2025-02-01T00:00:00Z" },
    ],
    folders: ["f/1", "f+2"].map((Id, i) => ({
      Id,
      IsOwner: true,
      ChangeKey: "k1",
      ParentFolderGroupId: null,
      OrderDateTime: i ? "2025-01-01T00:00:00Z" : "2025-02-01T00:00:00Z",
    })),
  };
  const w: Pick<Workspace, "lists" | "groups"> = {
    groups: [],
    lists: cloud.folders.map((f, order) => ({
      id: "l" + order,
      name: f.Id,
      groupId: "",
      color: "#000000",
      order,
    })),
  };
  const state: SyncState = { bindings: {} };
  for (const list of w.lists)
    state.bindings[list.id] = {
      kind: "list",
      parent: "",
      base: {},
      remote: "me/todo/lists/" + encodeURIComponent(list.name),
    };
  applyMicrosoftOrganization(w, state, cloud);
  const calls: string[] = [],
    checkpoints: SyncState[] = [];
  const options = { lost: false, ignore: false, onRead: (_n: number) => {} };
  let reads = 0;
  const request: typeof fetch = async (input, init) => {
    const url = String(input);
    assert.ok(url.startsWith(base));
    assert.equal(init?.redirect, "error");
    const headers = new Headers(init?.headers);
    assert.equal(headers.get("Authorization"), "Bearer fake");
    const path = url.slice(base.length);
    const method = init?.method || "GET";
    if (method === "GET") {
      assert.ok(["foldergroups", "taskfolders"].includes(path));
      if (path === "foldergroups") options.onRead(++reads);
      return Response.json({
        Value: path === "foldergroups" ? cloud.groups : cloud.folders,
      });
    }
    calls.push(method + " " + path);
    const data = init?.body ? JSON.parse(String(init.body)) : {};
    if (method === "POST") {
      assert.equal(path, "foldergroups");
      assert.equal(checkpoints.at(-1)?.groupCreate?.order, data.OrderDateTime);
      const group = { Id: "new/+", ...data };
      cloud.groups.push(group);
      if (options.lost) throw Error("lost response");
      return Response.json(group, { status: 201 });
    }
    const id = decodeURIComponent(path.split("/")[1]!);
    if (method === "DELETE") {
      assert.ok(!cloud.folders.some((f) => f.ParentFolderGroupId === id));
      cloud.groups = cloud.groups.filter((g) => g.Id !== id);
    } else {
      assert.equal(method, "PATCH");
      if (path.startsWith("taskfolders/")) {
        const folder = cloud.folders.find((f) => f.Id === id)!;
        assert.equal(headers.get("If-Match"), 'W/"' + folder.ChangeKey + '"');
        assert.equal(data.ChangeKey, folder.ChangeKey);
        if (!options.ignore)
          Object.assign(folder, data, { ChangeKey: folder.ChangeKey + "x" });
      } else {
        assert.ok(path.startsWith("foldergroups/"));
        if (!options.ignore)
          Object.assign(
            cloud.groups.find((g) => g.Id === id)!,
            data,
          );
      }
    }
    return new Response(null, { status: 204 });
  };
  const run = () =>
    writeMicrosoftOrganization(
      w,
      state,
      structuredClone(cloud),
      "fake",
      () => checkpoints.push(structuredClone(state)),
      request,
    );
  return { w, state, cloud, options, calls, run, checkpoints };
}
test("create, bind, rename, reorder and dissolve an empty group", async () => {
  const { w, state, cloud, run, calls } = fixture();
  w.groups.unshift({ id: "temp", name: "Created" });
  assert.deepEqual(await run(), { writes: 1, pending: 0 });
  assert.equal(w.groups[0]!.id, localId("new/+"));
  assert.equal(state.groupCreate, undefined);
  w.groups[0]!.name = "Updated";
  w.groups.unshift(w.groups.pop()!);
  await run();
  assert.equal(cloud.groups.find((g) => g.Id === "new/+")!.Name, "Updated");
  assert.deepEqual(state.organization!.groups, w.groups);
  w.groups.splice(1, 1);
  await run();
  assert.ok(calls.includes("DELETE foldergroups/new%2F%2B"));
  assert.deepEqual(await run(), { writes: 0, pending: 0 });
});
test("move into an empty group, reorder siblings and move out", async () => {
  const { w, state, cloud, run, calls } = fixture();
  for (const l of w.lists) l.groupId = localId("a");
  w.lists[1]!.order = -1;
  assert.deepEqual(await run(), { writes: 2, pending: 0 });
  assert.ok(calls.includes("PATCH taskfolders/f%2F1"));
  assert.ok(calls.includes("PATCH taskfolders/f%2B2"));
  assert.equal(cloud.folders[0]!.ParentFolderGroupId, "a");
  assert.ok(w.lists[1]!.order < w.lists[0]!.order);
  w.lists[0]!.groupId = "";
  await run();
  assert.equal(cloud.folders[0]!.ParentFolderGroupId, null);
  assert.equal(state.organization!.folders[0]!.groupId, "");
  assert.equal((await run()).writes, 0);
});
test("fresh read immediately before PATCH detects key or parent drift even if the service ignores If-Match", async () => {
  for (const drift of [
    { ChangeKey: "new" },
    { ParentFolderGroupId: "b" },
    { IsOwner: false },
  ]) {
    const { w, cloud, options, calls, run } = fixture();
    w.lists[0]!.groupId = localId("a");
    options.onRead = (n) => {
      if (n === 2) Object.assign(cloud.folders[0]!, drift);
    };
    await assert.rejects(run(), SyncConflict);
    assert.deepEqual(calls, []);
  }
});
test("a successful HTTP response with stale readback cannot advance the baseline", async () => {
  for (const rename of [true, false]) {
    const { w, state, run, options, checkpoints } = fixture();
    const prior = structuredClone(state);
    options.ignore = true;
    if (rename) w.groups[0]!.name = "Updated";
    else w.lists[0]!.groupId = localId("a");
    await assert.rejects(run(), SyncConflict);
    assert.deepEqual(state, prior);
    assert.equal(checkpoints.length, 0);
  }
});
test("lost POST response reconciles by unique order and name, never by name alone", async () => {
  const { w, cloud, state, run, options, calls } = fixture();
  w.groups.unshift({ id: "tmp", name: "A" });
  w.lists[0]!.groupId = "tmp";
  options.lost = true;
  await assert.rejects(run(), /lost response/);
  assert.ok(state.groupCreate);
  await assert.rejects(run(), SyncConflict);
  const group = cloud.groups.at(-1)!;
  assert.throws(
    () =>
      recoverGroupCreate(w, state, {
        ...cloud,
        groups: cloud.groups.slice(0, -1),
      }),
    SyncConflict,
  );
  assert.throws(
    () =>
      recoverGroupCreate(w, state, {
        ...cloud,
        groups: [...cloud.groups, { ...group, Id: "duplicate" }],
      }),
    SyncConflict,
  );
  recoverGroupCreate(w, state, cloud);
  assert.equal(w.lists[0]!.groupId, localId(group.Id));
  await run();
  assert.equal(calls.filter((s) => s.startsWith("POST")).length, 1);
  assert.equal(cloud.folders[0]!.ParentFolderGroupId, group.Id);
});
test("newly attached foreign list blocks deleting a previously empty group", async () => {
  const { w, cloud, run, options, calls } = fixture();
  w.groups.shift();
  options.onRead = (n) => {
    if (n === 2) cloud.folders.push({ Id: "other", ParentFolderGroupId: "a" });
  };
  await assert.rejects(run(), SyncConflict);
  assert.deepEqual(calls, []);
});
test("unowned list remains pending and remote group rename blocks stale updates", async () => {
  const { cloud, w, options, calls, run } = fixture();
  cloud.folders[0]!.IsOwner = false;
  w.lists[0]!.groupId = localId("b");
  assert.deepEqual(await run(), { writes: 0, pending: 1 });
  w.groups[0]!.name = "Local";
  options.onRead = () => {
    cloud.groups[0]!.Name = "Remote";
  };
  await assert.rejects(run(), SyncConflict);
  assert.deepEqual(calls, []);
});

test("confirmed folder move is not sent twice", async () => {
  const { w, run, calls } = fixture();
  w.lists[0]!.groupId = localId("a");
  assert.equal((await run()).writes, 1);
  assert.equal((await run()).writes, 0);
  assert.deepEqual(calls, ["PATCH taskfolders/f%2F1"]);
});
