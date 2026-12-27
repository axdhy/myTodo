import { test } from "node:test";
import assert from "node:assert/strict";
import {
  synchronize,
  mergeFields,
  SyncConflict,
  FieldConflict,
  type Entity,
  type Remote,
  type SyncState,
} from "../src/sync/sync-engine.js";
function fixture() {
  let count = 0;
  const cloud = new Map<string, Entity>();
  const calls: string[] = [];
  const remote: Remote = {
    async read() {
      return structuredClone([...cloud.values()]);
    },
    async create(e, parent) {
      const id = "cloud-" + ++count;
      cloud.set(id, { ...structuredClone(e), id, parent });
      calls.push("POST");
      return id;
    },
    async update(e, id, parent, patch) {
      const old = cloud.get(id)!;
      cloud.set(id, { ...old, parent, fields: { ...old.fields, ...patch } });
      calls.push("PATCH:" + Object.keys(patch).join(","));
    },
    async remove(_kind, id) {
      const cascade = (target: string) => {
        for (const [child, e] of cloud) if (e.parent === target) cascade(child);
        cloud.delete(target);
      };
      cascade(id);
      calls.push("DELETE");
    },
  };
  let local: Entity[] = [
    { id: "inbox", kind: "list", parent: "", fields: { displayName: "Tasks" } },
    {
      id: "t1",
      kind: "task",
      parent: "inbox",
      fields: { title: "Task", completed: false },
    },
    {
      id: "s1",
      kind: "step",
      parent: "t1",
      fields: { displayName: "Step", isChecked: false },
    },
  ];
  let state: SyncState = { bindings: {} };
  const run = async (
    mode: "pull" | "upload" = "upload",
    choices: Record<string, "local" | "remote"> = {},
  ) =>
    synchronize(
      structuredClone(local),
      structuredClone(state),
      remote,
      mode,
      (entities, next) => {
        local = structuredClone(entities);
        state = structuredClone(next);
      },
      choices,
    );
  return {
    cloud,
    calls,
    remote,
    run,
    get local() {
      return local;
    },
    set local(v) {
      local = v;
    },
    get state() {
      return state;
    },
  };
}
test("upload creates parent-first, roundtrip has no writes, PATCH only changed field", async () => {
  const f = fixture();
  await f.run();
  assert.deepEqual(f.calls, ["POST", "POST", "POST"]);
  f.calls.length = 0;
  await f.run();
  await f.run("pull");
  assert.deepEqual(f.calls, []);
  f.local[1]!.fields.title = "Edited";
  await f.run();
  assert.deepEqual(f.calls, ["PATCH:title"]);
});
test("conflict choices apply only to the exact pair of reviewed values", async () => {
  for (const choice of ["local", "remote"] as const) {
    const f = fixture();
    await f.run();
    f.calls.length = 0;
    const cloud = f.cloud.get(f.state.bindings.t1!.remote)!;
    cloud.fields.title = "Cloud";
    f.local[1]!.fields.title = "Here";
    const run = (key: string) =>
      synchronize(
        structuredClone(f.local),
        structuredClone(f.state),
        f.remote,
        "upload",
        () => {},
        { [key]: choice },
      );
    let key = "";
    await assert.rejects(run(""), (e) => {
      assert.ok(e instanceof FieldConflict);
      key = e.detail.key;
      assert.equal(e.detail.remote, "Cloud");
      return true;
    });
    cloud.fields.title = "Changed again";
    await assert.rejects(run(key), FieldConflict);
    assert.deepEqual(f.calls, []);
    cloud.fields.title = "Cloud";
    const result = await run(key);
    const expected = choice === "local" ? "Here" : "Cloud";
    assert.equal(
      result.entities.find((e) => e.id === "t1")!.fields.title,
      expected,
    );
    assert.equal(f.cloud.get(cloud.id)!.fields.title, expected);
    assert.equal(result.writes, choice === "local" ? 1 : 0);
  }
});
test("remote edits and additions pull without writes or duplicates", async () => {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  const id = f.state.bindings.t1!.remote;
  f.cloud.get(id)!.fields.title = "Cloud edit";
  f.cloud.set("remote-new", {
    id: "remote-new",
    kind: "task",
    parent: f.state.bindings.inbox!.remote,
    fields: { title: "New", completed: false },
  });
  await f.run("pull");
  await f.run("pull");
  assert.equal(f.local.length, 4);
  assert.equal(f.local.find((e) => e.id === "t1")!.fields.title, "Cloud edit");
  assert.deepEqual(f.calls, []);
});
test("pull preserves local changes, subsequent upload sends them", async () => {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  f.local[1]!.fields.title = "Local edit";
  f.cloud.get(f.state.bindings.t1!.remote)!.fields.completed = true;
  await f.run("pull");
  assert.deepEqual(f.local[1]!.fields, {
    title: "Local edit",
    completed: true,
  });
  assert.deepEqual(f.calls, []);
  await f.run();
  assert.deepEqual(f.calls, ["PATCH:title"]);
});
test("same-field conflicts preflight before any remote write", async () => {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  f.local[0]!.fields.displayName = "Local list";
  f.local[1]!.fields.title = "Local";
  f.cloud.get(f.state.bindings.t1!.remote)!.fields.title = "Remote";
  await assert.rejects(f.run(), SyncConflict);
  assert.deepEqual(f.calls, []);
  assert.equal(f.local[1]!.fields.title, "Local");
});
test("local deletion retained by pull, then parent deletion cascades descendants", async () => {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  f.local = f.local.filter((e) => e.kind === "list");
  await f.run("pull");
  assert.equal(f.local.length, 1);
  assert.deepEqual(f.calls, []);
  await f.run();
  assert.equal(f.cloud.size, 1);
  assert.deepEqual(f.calls, ["DELETE"]);
});
test("remote deletion propagates locally; delete/edit conflict preserves data", async () => {
  const f = fixture();
  await f.run();
  f.local[2]!.fields.displayName = "Edited";
  f.cloud.delete(f.state.bindings.s1!.remote);
  await assert.rejects(f.run("pull"), SyncConflict);
  f.local[2]!.fields.displayName = "Step";
  await f.run("pull");
  assert.equal(f.local.length, 2);
});
test("a new child blocks cascading deletion before any mutation", async () => {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  f.local = f.local.filter((e) => e.kind === "list");
  f.cloud.set("new", {
    id: "new",
    kind: "step",
    parent: f.state.bindings.t1!.remote,
    fields: { displayName: "new" },
  });
  await assert.rejects(f.run(), SyncConflict);
  assert.deepEqual(f.calls, []);
});

type TestData = ReturnType<typeof fixture>;
async function review(
  f: TestData,
  choices: Record<string, "local" | "remote"> = {},
) {
  let conflict: FieldConflict | undefined;
  await assert.rejects(f.run("upload", choices), (error) => {
    assert.ok(error instanceof FieldConflict);
    conflict = error;
    return true;
  });
  assert.ok(conflict);
  return conflict.detail;
}

async function listFixture() {
  const f = fixture();
  f.local[1]!.parent = "work";
  f.local.push({
    id: "work",
    parent: "",
    kind: "list",
    fields: { displayName: "Work" },
    raw: { isOwner: true, isShared: false, wellknownListName: "none" },
  });
  await f.run();
  await f.run("pull");
  f.calls.length = 0;
  return f;
}

test("restore or delete an entire remote list after a new task and child edit", async () => {
  for (const choice of ["local", "remote"] as const) {
    const f = await listFixture();
    const work = f.state.bindings.work!.remote;
    f.local = f.local.filter((e) => e.id === "inbox");
    f.cloud.get(f.state.bindings.s1!.remote)!.fields.displayName = "Changed";
    f.cloud.set("new", {
      id: "new",
      parent: work,
      kind: "task",
      fields: { title: "New" },
    });
    f.cloud.set("new-step", {
      id: "new-step",
      parent: "new",
      kind: "step",
      fields: { displayName: "Imported" },
    });
    const preview = await review(f);
    assert.equal(preview.local, "已删除");
    assert.match(JSON.stringify(preview.remote), /Imported/);
    await assert.rejects(
      f.run("pull", { [preview.key]: choice }),
      FieldConflict,
    );
    f.cloud.get("new-step")!.fields.displayName = "Changed again";
    const fresh = await review(f, { [preview.key]: choice });
    assert.notEqual(fresh.key, preview.key);
    assert.deepEqual(f.calls, []);
    await f.run("upload", { [fresh.key]: choice });
    assert.equal(f.cloud.size, choice === "local" ? 1 : 6);
    assert.equal(f.local.length, f.cloud.size);
    assert.equal(Object.keys(f.state.bindings).length, f.cloud.size);
    await f.run();
    assert.deepEqual(f.calls, choice === "local" ? ["DELETE"] : []);
  }
});

test("new local steps and attachments survive a remote task deletion only by explicit choice", async () => {
  for (const choice of ["local", "remote"] as const) {
    const f = fixture();
    await f.run();
    f.calls.length = 0;
    f.cloud.delete(f.state.bindings.t1!.remote);
    f.cloud.delete(f.state.bindings.s1!.remote);
    f.local.push({
      id: "file",
      kind: "attachment",
      parent: "t1",
      fields: { name: "file", contentHash: "new" },
    });
    const preview = await review(f);
    assert.match(JSON.stringify(preview.local), /contentHash/);
    assert.equal(preview.remote, "已删除");
    await f.run("upload", { [preview.key]: choice });
    assert.equal(f.local.length, choice === "local" ? 4 : 1);
    assert.equal(f.local.length, f.cloud.size);
    await f.run();
    assert.deepEqual(
      f.calls,
      choice === "local" ? ["POST", "POST", "POST"] : [],
    );
  }
});

test("retained list creation checkpoints detach child tombstones before a retry", async () => {
  const f = await listFixture();
  for (const id of ["work", "t1", "s1"])
    f.cloud.delete(f.state.bindings[id]!.remote);
  f.local.find((e) => e.id === "work")!.fields.displayName = "Edited";
  const preview = await review(f);
  const create = f.remote.create;
  f.remote.create = async (e, parent) => {
    if (e.kind === "task")
      throw Object.assign(new Error("retry"), { definitive: true });
    return create(e, parent);
  };
  await assert.rejects(f.run("upload", { [preview.key]: "local" }), /retry/);
  assert.equal(f.state.pending, undefined);
  assert.equal(f.state.bindings.t1, undefined);
  assert.equal(f.state.bindings.s1, undefined);
  f.remote.create = create;
  await f.run();
  await f.run();
  assert.equal(f.local.length, 4);
  assert.equal(f.cloud.size, 4);
  assert.deepEqual(f.calls, ["POST", "POST", "POST"]);
});

test("missing ownership, inaccessible shared lists, moved children, and orphans block cascades", async () => {
  for (const raw of [
    undefined,
    { isOwner: false, wellknownListName: "none" },
    { isOwner: true, wellknownListName: "future" },
  ]) {
    const f = await listFixture();
    f.local = f.local.filter((e) => e.id === "inbox");
    f.cloud.get(f.state.bindings.work!.remote)!.raw = raw;
    await assert.rejects(f.run(), SyncConflict);
    assert.deepEqual(f.calls, []);
  }
  const f = await listFixture();
  f.state.bindings.work!.raw!.isShared = true;
  for (const id of ["work", "t1", "s1"])
    f.cloud.delete(f.state.bindings[id]!.remote);
  f.local.find((e) => e.id === "t1")!.fields.title = "Edited";
  const choice = await review(f);
  await assert.rejects(
    f.run("upload", { [choice.key]: "local" }),
    /无法安全重建/,
  );
  f.local.find((e) => e.id === "t1")!.parent = "inbox";
  await assert.rejects(f.run(), /归属已变化/);
  f.local = f.local.filter((e) => e.id !== "t1");
  await assert.rejects(f.run(), /缺少父级/);
  assert.deepEqual(f.calls, []);
});
test("choose the survivor or deletion after reviewing a leaf conflict", async () => {
  for (const choice of ["local", "remote"] as const) {
    const f = fixture();
    await f.run();
    f.calls.length = 0;
    f.local[2]!.fields.displayName = "edited";
    f.cloud.delete(f.state.bindings.s1!.remote);
    let key = "";
    await assert.rejects(f.run(), (e) => {
      assert.ok(e instanceof FieldConflict);
      key = e.detail.key;
      return true;
    });
    const result = await synchronize(
      f.local,
      structuredClone(f.state),
      f.remote,
      "upload",
      () => {},
      { [key]: choice },
    );
    assert.equal(result.entities.length, choice === "local" ? 3 : 2);
    assert.equal(f.cloud.size, result.entities.length);
  }
});
test("partial PATCH failure is retryable without repeating successful writes", async () => {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  f.local[0]!.fields.displayName = "Changed";
  f.local[1]!.fields.title = "Changed";
  const update = f.remote.update;
  let fail = true;
  f.remote.update = async (...args) => {
    if (args[0].kind === "task" && fail) {
      fail = false;
      throw new Error("Network");
    }
    return update(...args);
  };
  await assert.rejects(f.run());
  await f.run();
  assert.deepEqual(f.calls, ["PATCH:displayName", "PATCH:title"]);
});
test("unknown list creation holds descendants across restart until explicit retry", async () => {
  const f = fixture();
  const create = f.remote.create;
  f.remote.create = async () => {
    throw new Error("Connection lost");
  };
  await assert.rejects(f.run(), /Connection lost/);
  assert.ok(f.state.pending);
  f.remote.create = create;
  const { reviews } = await f.run("pull");
  assert.equal(reviews.length, 1);
  assert.equal(reviews[0]!.candidates.length, 0);
  await f.run();
  assert.deepEqual(f.calls, []);
  assert.equal(f.local.length, 3);
  await f.run("upload", { [reviews[0]!.retryKey]: "local" });
  await f.run();
  assert.deepEqual(f.calls, ["POST", "POST", "POST"]);
  assert.equal(f.state.unconfirmed, undefined);
});

async function lostTask() {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  f.local.push(
    { id: "new", kind: "task", parent: "inbox", fields: { title: "Draft" } },
    {
      id: "child",
      kind: "step",
      parent: "new",
      fields: { displayName: "Child" },
    },
  );
  const create = f.remote.create;
  f.remote.create = async (e, parent) => {
    await create(e, parent);
    throw Error("Reply lost");
  };
  await assert.rejects(f.run(), /Reply lost/);
  f.remote.create = create;
  return f;
}

test("lost response permits unrelated edits and creates; linking preserves edits and children", async () => {
  const f = await lostTask();
  f.local.find((e) => e.id === "t1")!.fields.title = "Edited";
  f.local.find((e) => e.id === "new")!.fields.title = "Revised draft";
  f.local.push({
    id: "other",
    kind: "task",
    parent: "inbox",
    fields: { title: "Other" },
  });
  const { reviews } = await f.run();
  assert.equal(reviews[0]!.candidates.length, 1);
  assert.deepEqual(f.calls, ["POST", "PATCH:title", "POST"]);
  assert.equal(f.local.length, 6);
  assert.equal(f.state.bindings.new, undefined);
  const key = reviews[0]!.candidates[0]!.key;
  await f.run("upload", { [key]: "remote" });
  await f.run();
  assert.deepEqual(f.calls, [
    "POST",
    "PATCH:title",
    "POST",
    "PATCH:title",
    "POST",
  ]);
  assert.equal(
    f.cloud.get(f.state.bindings.new!.remote)!.fields.title,
    "Revised draft",
  );
  assert.equal(f.cloud.size, 6);
  assert.equal(f.state.unconfirmed, undefined);
});

test("new or changed candidates invalidate stale retry and link decisions", async () => {
  const f = await lostTask();
  const old = (await f.run("pull")).reviews[0]!;
  f.cloud.set("similar", { ...f.cloud.get("cloud-4")!, id: "similar" });
  const preview = await f.run("upload", { [old.retryKey]: "local" });
  assert.equal(preview.reviews[0]!.candidates.length, 2);
  f.cloud.get("cloud-4")!.fields.title = "New";
  await f.run("upload", { [preview.reviews[0]!.candidates[0]!.key]: "remote" });
  assert.equal(f.state.bindings.new, undefined);
  assert.deepEqual(f.calls, ["POST"]);
});
test("discarded draft never deletes an unconfirmed cloud copy", async () => {
  const f = await lostTask();
  f.local = f.local.filter((e) => !["new", "child"].includes(e.id));
  const { reviews } = await f.run();
  assert.deepEqual(reviews, []);
  assert.equal(f.local.length, 4);
  assert.deepEqual(f.calls, ["POST"]);
});
test("shared list owner rename flows down without granting local rename rights", async () => {
  for (const mode of ["pull", "upload"] as const) {
    const f = await listFixture();
    const list = f.cloud.get(f.state.bindings.work!.remote)!;
    list.raw = { isOwner: false, isShared: true, wellknownListName: "none" };
    list.fields.displayName = "Renamed by owner";
    await f.run(mode);
    const local = f.local.find((e) => e.id === "work")!;
    assert.equal(local.fields.displayName, "Renamed by owner");
    assert.deepEqual(f.calls, []);
    local.fields.displayName = "Unauthorized";
    await assert.rejects(f.run(), /他人拥有/);
    assert.deepEqual(f.calls, []);
  }
});
test("explicit rejected create clears pending and can be retried", async () => {
  const f = fixture();
  const create = f.remote.create;
  f.remote.create = async () => {
    throw Object.assign(new Error("429"), { definitive: true });
  };
  await assert.rejects(f.run());
  assert.equal(f.state.pending, undefined);
  f.remote.create = create;
  await f.run();
  assert.equal(f.cloud.size, 3);
});
test("unbound local data is never deleted by initial pull", async () => {
  const f = fixture();
  await f.run("pull");
  assert.equal(f.local.length, 3);
  assert.deepEqual(f.calls, []);
});
test("field merging rejects divergent edits but accepts identical edits", () => {
  assert.deepEqual(
    mergeFields({ title: "a" }, { title: "b" }, { title: "b" }),
    { title: "b" },
  );
  assert.throws(
    () => mergeFields({ title: "a" }, { title: "b" }, { title: "c" }),
    SyncConflict,
  );
});

test("built-in list rename and deletion are rejected before remote writes", async () => {
  const f = fixture();
  await f.run();
  f.calls.length = 0;
  f.cloud.get(f.state.bindings.inbox!.remote)!.raw = {
    wellknownListName: "defaultList",
    isOwner: true,
  };
  await f.run("pull");
  f.local[0]!.fields.displayName = "Renamed";
  await assert.rejects(f.run(), /内置清单/);
  assert.deepEqual(f.calls, []);
  f.local = f.local.filter((e) => e.kind !== "list");
  await assert.rejects(f.run(), /内置清单/);
  assert.deepEqual(f.calls, []);
});

test("read-only imports commit once instead of rewriting the workspace per object", async () => {
  let checkpoints = 0;
  const remote: Remote = {
    async read() {
      return [
        {
          id: "list",
          kind: "list",
          parent: "",
          fields: { displayName: "List" },
        },
        ...Array.from({ length: 50 }, (_, i): Entity => ({
          id: "remote-task-" + i,
          kind: "task",
          parent: "list",
          fields: { title: "Task" },
        })),
      ];
    },
    async create() {
      throw new Error("Unexpected write");
    },
    async update() {
      throw new Error("Unexpected write");
    },
    async remove() {
      throw new Error("Unexpected write");
    },
  };
  const result = await synchronize([], { bindings: {} }, remote, "pull", () => {
    checkpoints++;
  });
  assert.equal(checkpoints, 1);
  assert.equal(result.entities.length, 51);
  assert.equal(result.writes, 0);
});

test("two lost responses remain independent and cannot share a remote binding", async () => {
  const f = await lostTask();
  const create = f.remote.create;
  f.local.push({
    id: "second",
    kind: "task",
    parent: "inbox",
    fields: { title: "Draft" },
  });
  f.remote.create = async (e, parent) => {
    await create(e, parent);
    throw Error("Second reply lost");
  };
  await assert.rejects(f.run(), /Second reply lost/);
  f.remote.create = create;
  const { reviews } = await f.run("pull");
  assert.equal(reviews.length, 2);
  const decision = reviews[1]!.candidates.find(
    (c) => c.reference === "cloud-5",
  )!;
  const next = await f.run("upload", { [decision.key]: "remote" });
  assert.equal(f.state.bindings.second!.remote, "cloud-5");
  assert.equal(next.reviews.length, 1);
  const refreshed = await f.run("pull");
  assert.equal(refreshed.reviews[0]!.candidates.length, 1);
  const first = refreshed.reviews[0]!.candidates[0]!;
  await f.run("upload", { [first.key]: "remote" });
  assert.equal(f.state.bindings.new!.remote, "cloud-4");
  assert.equal(f.state.unconfirmed, undefined);
  assert.deepEqual(f.calls, ["POST", "POST", "POST"]);
});
test("a pending destination keeps the move source safe until reconciliation", async () => {
  const f = await lostTask();
  f.local = f.local.filter((e) => e.id !== "t1" && e.id !== "s1");
  const { reviews } = await f.run();
  const original = f.state.bindings.t1!.remote;
  assert.ok(f.cloud.has(original));
  assert.deepEqual(f.calls, ["POST"]);
  await f.run("upload", { [reviews[0]!.candidates[0]!.key]: "remote" });
  assert.equal(f.cloud.has(original), false);
  assert.deepEqual(f.calls, ["POST", "POST", "DELETE"]);
});
test("linking a lost task respects concurrent edits on both sides", async () => {
  const f = await lostTask();
  f.local.find((e) => e.id === "new")!.fields.title = "Local";
  f.cloud.get("cloud-4")!.fields.title = "Cloud";
  const { reviews } = await f.run("pull");
  const key = reviews[0]!.candidates[0]!.key;
  const conflict = await review(f, { [key]: "remote" });
  assert.equal(conflict.local, "Local");
  assert.equal(conflict.remote, "Cloud");
  await f.run("upload", { [key]: "remote", [conflict.key]: "remote" });
  assert.equal(f.local.find((e) => e.id === "new")!.fields.title, "Cloud");
  assert.deepEqual(f.calls, ["POST", "POST"]);
});
