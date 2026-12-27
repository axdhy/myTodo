import test from "node:test";
import assert from "node:assert/strict";
import type { Workspace } from "../src/types/todo.js";
import {
  applyMicrosoftDay,
  planMicrosoftDay,
} from "../src/sync/microsoft-day.js";
import {
  FieldConflict,
  SyncConflict,
  type SyncState,
  type Resolution,
} from "../src/sync/sync-engine.js";

const today = "2026-12-24";
const yesterday = "2026-12-23";
test("task moves and local deletes still read the old membership without patching the old task", async () => {
  const f = fixture();
  const remote = f.state.bindings.t!.remote;
  f.state.myDay = { t: { remote, day: "" } };
  f.row.CommittedDay = today;
  f.task.listId = "other";
  const plan = await planMicrosoftDay(
    f.workspace,
    f.state,
    "test",
    {},
    f.request,
  );
  assert.equal(plan.items.get(remote)?.day, today);
  assert.deepEqual(f.calls, ["GET"]);
});
const path = "/v1.0/me/todo/lists/f%2B1";
const url =
  "https://substrate.office.com/todob2/api/v1/taskfolders/f%2B1/tasks";
function fixture() {
  const workspace = {
    lists: [{ id: "l" }],
    tasks: [
      { id: "t", listId: "l", title: "Example", myDay: "", myDayPostponed: "" },
    ],
  } as unknown as Workspace;
  const task = workspace.tasks[0]!;
  const state: SyncState = {
    bindings: {
      l: { kind: "list", remote: path, parent: "", base: {} },
      t: { kind: "task", remote: path + "/tasks/t%2F1", parent: "l", base: {} },
    },
  };
  const row = {
    Id: "t/1",
    ParentFolderId: "f+1",
    ChangeKey: "ck1",
    CommittedDay: null as string | null,
    PostponedDay: null as string | null,
  };
  const calls: string[] = [];
  let checkpoints = 0;
  const request: typeof fetch = async (input, init) => {
    assert.equal(init?.redirect, "error");
    assert.equal(new Headers(init.headers).get("Authorization"), "Bearer test");
    calls.push(init.method!);
    if (String(input) === url + "?maxPageSize=500")
      return Response.json({ Value: [row] });
    assert.equal(String(input), url + "/t%2F1");
    if (init.method === "PATCH") {
      const body = JSON.parse(String(init.body));
      assert.deepEqual(Object.keys(body).sort(), [
        "ChangeKey",
        "CommittedDay",
        "PostponedDay",
      ]);
      assert.equal(
        new Headers(init.headers).get("If-Match"),
        'W/"' + row.ChangeKey + '"',
      );
      assert.equal(body.ChangeKey, row.ChangeKey);
      Object.assign(row, body, { ChangeKey: "ck2" });
      return new Response(null, { status: 204 });
    }
    return Response.json(row);
  };
  const plan = (choices: Resolution = {}, transport = request) =>
    planMicrosoftDay(workspace, state, "test", choices, transport);
  const apply = (p: Awaited<ReturnType<typeof plan>>, upload = true) =>
    applyMicrosoftDay(p, workspace, state, upload, () => {
      checkpoints++;
    });
  return {
    state,
    workspace,
    task,
    row,
    calls,
    request,
    plan,
    apply,
    saved: () => checkpoints,
  };
}
test("calendar dates survive timezone offsets, local changes survive pull, verified writes are idempotent", async () => {
  const f = fixture();
  f.row.CommittedDay = yesterday + "T00:00:00+08:00";
  f.row.PostponedDay = today + "T00:00:00Z";
  await f.apply(await f.plan(), false);
  assert.equal(f.task.myDay, yesterday);
  assert.equal(f.task.myDayPostponed, today);
  f.task.myDay = today;
  f.task.myDayPostponed = "";
  assert.deepEqual(await f.apply(await f.plan(), false), {
    writes: 0,
    pending: 1,
  });
  assert.equal(f.state.myDay!.t!.day, yesterday);
  const plan = await f.plan();
  f.row.ChangeKey = "afterGraph";
  assert.deepEqual(await f.apply(plan), { writes: 1, pending: 0 });
  assert.equal(f.row.CommittedDay, today);
  assert.equal(f.row.PostponedDay, null);
  assert.deepEqual(await f.apply(await f.plan()), { writes: 0, pending: 0 });
  assert.equal(f.calls.filter((x) => x === "PATCH").length, 1);
  f.task.myDay = "";
  f.task.myDayPostponed = today;
  await f.apply(await f.plan());
  assert.equal(f.row.CommittedDay, null);
  assert.equal(f.row.PostponedDay, today);
  f.row.PostponedDay = null;
  f.row.CommittedDay = today;
  await f.apply(await f.plan());
  assert.equal(f.task.myDay, today);
  assert.equal(f.task.myDayPostponed, "");
});
test("reviewed choices are invalidated when a side changes again", async () => {
  for (const choice of ["local", "remote"] as const) {
    const f = fixture();
    f.task.myDay = today;
    f.row.CommittedDay = yesterday;
    let key = "";
    await assert.rejects(f.plan(), (e) => {
      assert.ok(e instanceof FieldConflict);
      key = e.detail.key;
      return true;
    });
    f.row.CommittedDay = null;
    await assert.rejects(f.plan({ [key]: choice }), FieldConflict);
    f.row.CommittedDay = yesterday;
    const result = await f.apply(await f.plan({ [key]: choice }));
    assert.equal(result.writes, choice === "local" ? 1 : 0);
    assert.equal(f.row.CommittedDay, choice === "local" ? today : yesterday);
    assert.equal(f.task.myDay, f.row.CommittedDay);
  }
});
test("Graph-created bindings are reread by ID and can be added after preflight", async () => {
  const f = fixture();
  const binding = f.state.bindings.t!;
  delete f.state.bindings.t;
  f.task.myDay = today;
  const plan = await f.plan();
  assert.equal(f.calls.length, 0);
  f.state.bindings.t = binding;
  assert.deepEqual(await f.apply(plan), { writes: 1, pending: 0 });
  assert.equal(f.row.CommittedDay, today);
  assert.equal(f.saved(), 1);
});
test("bad pages or missing records never send credentials elsewhere or clear edits", async () => {
  for (const link of [
    "https://example.org/",
    url + "/other",
    url + "?maxPageSize=500",
    url + "?cursor=2",
  ]) {
    const f = fixture();
    f.task.myDay = today;
    const urls: string[] = [];
    const p = await f.plan({}, async (input, init) => {
      urls.push(String(input));
      assert.equal(init?.method, "GET");
      return Response.json({ Value: [{ Id: "other" }], DeltaLink: link });
    });
    assert.deepEqual(await f.apply(p), { writes: 0, pending: 1 });
    assert.equal(urls.length, link.endsWith("cursor=2") ? 2 : 1);
    assert.ok(urls.every((x) => x.startsWith(url + "?")));
    assert.equal(f.state.myDay?.t, undefined);
    assert.equal(f.task.myDay, today);
  }
});
test("overlapping next and delta pages can reach tasks on later pages", async () => {
  const f = fixture();
  f.row.CommittedDay = today;
  const pages = [
    { Value: [{ Id: "other1" }], NextLink: url + "?n=1" },
    { Value: [{ Id: "other1" }, { Id: "other2" }], DeltaLink: url + "?d=1" },
    { Value: [f.row], DeltaLink: url + "?d=2" },
  ];
  await f.apply(await f.plan({}, async () => Response.json(pages.shift())));
  assert.equal(f.task.myDay, today);
  assert.equal(pages.length, 0);
});
test("bulk imports read once per folder and preserve unavailable siblings", async () => {
  const f = fixture();
  const first = f.state.bindings.t!;
  delete f.state.bindings.t;
  const second = { ...f.task, id: "new", myDay: yesterday };
  f.workspace.tasks.push(second);
  let calls = 0;
  const p = await f.plan({}, async (input) => {
    calls++;
    assert.equal(String(input), url + "?maxPageSize=500");
    return Response.json({
      Value: [
        {
          Id: "new",
          ParentFolderId: "wrong",
          CommittedDay: null,
          PostponedDay: null,
          ChangeKey: "ck",
        },
        { ...f.row, CommittedDay: today },
      ],
    });
  });
  f.state.bindings.t = first;
  f.state.bindings.new = { ...first, remote: path + "/tasks/new" };
  assert.deepEqual(await f.apply(p), { writes: 0, pending: 1 });
  assert.equal(calls, 1);
  assert.equal(f.task.myDay, today);
  assert.equal(second.myDay, yesterday);
  assert.equal(f.state.myDay?.new, undefined);
});
test("stale writes, rejected writes and readback mismatches never advance the baseline", async () => {
  for (const failure of [
    "before",
    "stale",
    "missing",
    "mismatch",
    "unsupported",
  ]) {
    const f = fixture();
    await f.apply(await f.plan());
    f.task.myDay = today;
    const p = await f.plan({}, async (input, init) => {
      if (failure === "unsupported") return new Response(null, { status: 403 });
      if (init?.method === "PATCH")
        return new Response(null, {
          status: failure === "stale" ? 412 : failure === "missing" ? 404 : 204,
        });
      return f.request(input, init);
    });
    if (failure === "before") f.row.CommittedDay = yesterday;
    if (failure === "stale" || failure === "before")
      await assert.rejects(f.apply(p), SyncConflict);
    else assert.deepEqual(await f.apply(p), { writes: 0, pending: 1 });
    assert.equal(f.task.myDay, today);
    assert.equal(f.state.myDay!.t!.day, "");
    assert.equal(f.saved(), 1);
  }
});
test("incremental My Day skips clean folders, reads individual edits and rechecks removals", async () => {
  const f = fixture();
  await f.apply(await f.plan());
  const next = () =>
    planMicrosoftDay(f.workspace, f.state, "test", {}, f.request, true);
  f.calls.length = 0;
  await f.apply(await next());
  assert.deepEqual(f.calls, []);
  f.task.myDay = today;
  await f.apply(await next());
  assert.deepEqual(f.calls, ["GET", "GET", "PATCH", "GET"]);
  f.calls.length = 0;
  f.workspace.tasks = [];
  await next();
  assert.deepEqual(f.calls, ["GET"]);
});
