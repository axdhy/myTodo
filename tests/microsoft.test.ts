import { test } from "node:test";
import assert from "node:assert/strict";
import "./dom.js";
import { defaultSettings } from "../src/types/todo.js";
function emptyWorkspace() {
  return {
    lists: [
      { id: "inbox", name: "任务", color: "#6378bd", groupId: "", order: 0 },
    ],
    tasks: [],
    groups: [],
    settings: { ...defaultSettings },
  };
}
const { GraphClient, graphRemote, workspaceEntities, applyEntities } =
  await import("../src/sync/microsoft.js");
const { synchronize } = await import("../src/sync/sync-engine.js");
const json = (value: unknown, status = 200) =>
  new Response(JSON.stringify(value), {
    status,
    headers: { "Content-Type": "application/json" },
  });
test("Graph delta follows pages, reuses opaque link, applies tombstones and resets expired cursor", async () => {
  const urls: string[] = [];
  let phase = 0;
  const client = new GraphClient("private", async (input, options) => {
    const url = String(input);
    urls.push(url);
    assert.equal(
      (options!.headers as Record<string, string>).Authorization,
      "Bearer private",
    );
    if (phase === 0) {
      phase++;
      return json({
        value: [{ id: "a", title: "A" }],
        "@odata.nextLink":
          "https://graph.microsoft.com/v1.0/me/todo/lists?page=2",
      });
    }
    if (phase === 1) {
      phase++;
      return json({
        value: [{ id: "b", title: "B" }],
        "@odata.deltaLink":
          "https://graph.microsoft.com/v1.0/me/todo/lists?token=opaque",
      });
    }
    if (phase === 2) {
      phase++;
      return json({
        value: [
          { id: "a", "@removed": {} },
          { id: "b", title: "Updated" },
        ],
        "@odata.deltaLink":
          "https://graph.microsoft.com/v1.0/me/todo/lists?token=next",
      });
    }
    if (phase === 3) {
      phase++;
      return json({}, 410);
    }
    return json({
      value: [{ id: "c", title: "Reset" }],
      "@odata.deltaLink":
        "https://graph.microsoft.com/v1.0/me/todo/lists?token=reset",
    });
  });
  const state = { bindings: {} };
  assert.equal((await client.delta("/v1.0/me/todo/lists", state)).length, 2);
  assert.deepEqual(await client.delta("/v1.0/me/todo/lists", state), [
    { id: "b", title: "Updated" },
  ]);
  assert.deepEqual(await client.delta("/v1.0/me/todo/lists", state), [
    { id: "c", title: "Reset" },
  ]);
  assert.ok(urls[2]!.endsWith("token=opaque"));
  assert.ok(urls[4]!.endsWith("/lists/delta"));
});
test("incremental sync reuses clean families, explicit full reads revalidate all tasks", async () => {
  const list = {
    id: "l",
    displayName: "Tasks",
    wellknownListName: "defaultList",
  };
  const lists = "/v1.0/me/todo/lists";
  const path = lists + "/l/tasks";
  const initial = [{ id: "a" }, { id: "b" }];
  let delta: any[] = [];
  let title = "A";
  const details = new Set<string>();
  const client = new GraphClient("fake", async (input, options) => {
    assert.equal(options?.method, "GET");
    const url = new URL(String(input));
    if (url.pathname === lists + "/delta")
      return json({
        value: url.search ? [] : [list],
        "@odata.deltaLink":
          "https://graph.microsoft.com" + lists + "/delta?cursor=1",
      });
    if (url.pathname === lists) return json({ value: [list] });
    if (url.pathname === lists + "/l") return json(list);
    if (url.pathname === path + "/delta" || url.pathname === path)
      return json({
        value: url.pathname.endsWith("/delta") ? initial : delta,
        "@odata.deltaLink": "https://graph.microsoft.com" + path + "?cursor=1",
      });
    const id = url.pathname.slice(path.length + 1).split("/")[0]!;
    details.add(id);
    if (url.pathname.endsWith("/linkedResources")) return json({ value: [] });
    return json({
      id,
      title: id === "a" ? title : "B",
      hasAttachments: false,
      checklistItems: [{ id: "step", displayName: "Step", isChecked: false }],
    });
  });
  const w = emptyWorkspace();
  let state: import("../src/sync/sync-engine.js").SyncState = { bindings: {} };
  async function run(incremental = true, mode: "pull" | "upload" = "pull") {
    details.clear();
    await synchronize(
      workspaceEntities(w, state),
      structuredClone(state),
      graphRemote(client, w, [], undefined, incremental),
      mode,
      (entities, next) => {
        applyEntities(w, entities);
        state = JSON.parse(JSON.stringify(next));
      },
    );
    return [...details].sort();
  }
  assert.deepEqual(await run(), ["a", "b"]);
  const steps = w.tasks.map((t) => t.steps[0]!.id);
  assert.deepEqual(await run(true, "upload"), []);
  assert.deepEqual(
    w.tasks.map((t) => t.steps[0]!.id),
    steps,
  );
  const stamps = state.delta![path] as {
    details?: Record<string, { checked: number }>;
  };
  stamps.details!.a!.checked = 0;
  assert.deepEqual(await run(), ["a"]);
  assert.deepEqual(await run(false), ["a", "b"]);
  title = "Updated";
  delta = [{ id: "a" }];
  assert.deepEqual(await run(), ["a"]);
  assert.equal(w.tasks[0]!.title, title);
  delta = [];
  w.tasks[0]!.title = "Local";
  title = "Changed on server";
  await assert.rejects(run(true, "upload"), /title/);
  assert.ok(details.has("a"));
  w.tasks[0]!.title = "Updated";
  w.tasks[1]!.steps = [];
  assert.deepEqual(await run(), ["b"]);
  assert.equal(w.tasks[1]!.steps.length, 0);
  delta = [{ id: "b", "@removed": { reason: "deleted" } }];
  assert.deepEqual(await run(), []);
  assert.equal(w.tasks.length, 1);
  assert.equal(state.bindings[steps[1]!], undefined);
  delta = [];
  delete state.delta![path]!.items.a;
  initial.shift();
  await assert.rejects(run(), /暂不自动删除/);
  assert.equal(w.tasks[0]!.steps[0]!.id, steps[0]);
  initial.unshift({ id: "a" });
  assert.deepEqual(await run(), ["a", "b"]);
  assert.equal(w.tasks[0]!.steps[0]!.id, steps[0]);
});

test("Graph rejects foreign pagination URLs without leaking bearer tokens", async () => {
  let calls = 0;
  const client = new GraphClient("private", async () => {
    calls++;
    return json({
      value: [],
      "@odata.nextLink": "https://attacker.test/steal",
    });
  });
  await assert.rejects(
    client.collection("/v1.0/me/todo/lists"),
    /Invalid Graph URL/,
  );
  assert.equal(calls, 1);
});
test("Graph throttling is explicit and POST is not retried", async () => {
  let calls = 0;
  const client = new GraphClient("private", async () => {
    calls++;
    return json({}, 429);
  });
  await assert.rejects(
    client.request("/v1.0/me/todo/lists", "POST", {}),
    /频率受限/,
  );
  assert.equal(calls, 1);
});
test("Graph mapping imports default inbox, sanitizes notes, preserves raw recurrence and nonboolean states", async () => {
  const w = emptyWorkspace(),
    state = { bindings: {} };
  const client = new GraphClient("private", async (input) => {
    const url = String(input);
    if (url.includes("checklistItems"))
      return json({
        value: [{ id: "step", displayName: "Step", isChecked: true }],
      });
    if (url.includes("tasks"))
      return json({
        value: [
          {
            id: "task",
            title: "Remote",
            status: "inProgress",
            importance: "low",
            body: {
              contentType: "html",
              content: "<p>Hello</p><script>bad()</script>",
            },
            recurrence: {
              pattern: {
                type: "relativeMonthly",
                interval: 1,
                daysOfWeek: ["monday"],
                index: "first",
              },
              range: { type: "noEnd", startDate: "2026-11-01" },
            },
          },
        ],
        "@odata.deltaLink":
          "https://graph.microsoft.com/v1.0/me/todo/lists/list/tasks?delta=1",
      });
    return json({
      value: [
        {
          id: "list",
          displayName: "Microsoft Tasks",
          wellknownListName: "defaultList",
        },
      ],
      "@odata.deltaLink":
        "https://graph.microsoft.com/v1.0/me/todo/lists?delta=1",
    });
  });
  const updates: string[] = [];
  const remote = await graphRemote(client, w, [], undefined, false, (text) =>
    updates.push(text),
  ).read(state);
  assert.equal(updates.at(-1), "清单 1/1 · 已核对 1/1 · 读取详情 1");
  assert.ok("inbox" in state.bindings);
  const task = remote.find((e) => e.kind === "task")!;
  assert.equal((task.fields.body as any).content, "<p>Hello</p>");
  const entities = remote.map((e) => ({
    ...e,
    id: e.kind === "list" ? "inbox" : e.kind,
    parent: e.kind === "task" ? "inbox" : e.kind === "step" ? "task" : "",
  }));
  applyEntities(w, entities);
  const baseline = {
    bindings: {
      task: {
        remote: task.id,
        base: task.fields,
        parent: "inbox",
        kind: "task" as const,
      },
    },
  };
  const roundtrip = workspaceEntities(w, baseline).find(
    (e) => e.id === "task",
  )!;
  assert.deepEqual(roundtrip.fields, task.fields);
  assert.equal(w.tasks[0]!.steps[0]!.completed, true);
});

test("full task metadata survives pull, local serialization and repeat upload without read-only PATCH", async () => {
  const task = {
    id: "t",
    title: "Full task",
    status: "waitingOnOthers",
    importance: "low",
    createdDateTime: "2025-01-01T00:00:00Z",
    lastModifiedDateTime: "2026-10-31T00:00:00Z",
    bodyLastModifiedDateTime: "2026-10-30T00:00:00Z",
    hasAttachments: true,
    startDateTime: { dateTime: "2026-11-01T01:15:00", timeZone: "UTC" },
    reminderDateTime: {
      dateTime: "2026-11-02T08:30:00",
      timeZone: "China Standard Time",
    },
    isReminderOn: true,
    dueDateTime: {
      dateTime: "2026-11-03T00:00:00",
      timeZone: "China Standard Time",
    },
    body: { contentType: "html", content: "<p>Note</p>" },
    categories: ["Work"],
    recurrence: {
      pattern: {
        type: "relativeMonthly",
        interval: 1,
        daysOfWeek: ["monday"],
        index: "first",
      },
      range: {
        type: "numbered",
        startDate: "2026-11-01",
        numberOfOccurrences: 4,
      },
    },
    futureField: { keep: "verbatim" },
  };
  const step = {
    id: "s",
    displayName: "Step",
    isChecked: true,
    createdDateTime: "2025-01-01T00:00:00Z",
    checkedDateTime: "2026-11-01T00:00:00Z",
  };
  const calls: { method: string; body: any }[] = [];
  const client = new GraphClient("test", async (input, options) => {
    const path = new URL(String(input)).pathname;
    calls.push({
      method: options?.method || "GET",
      body: options?.body ? JSON.parse(String(options.body)) : null,
    });
    if (path.endsWith("/attachments/a"))
      return json({
        id: "a",
        name: "a.txt",
        size: 1,
        contentType: "text/plain",
        contentBytes: "eA==",
        lastModifiedDateTime: "2026-11-01T00:00:00Z",
      });
    if (path.endsWith("/attachments"))
      return json({ value: [{ id: "a", name: "a.txt", size: 1 }] });
    if (path.endsWith("/linkedResources"))
      return json({
        value: [
          {
            id: "r",
            displayName: "Source",
            webUrl: "https://example.test",
            applicationName: "Mail",
            externalId: "ext",
          },
        ],
      });
    if (
      new URL(String(input)).searchParams
        .get("$expand")
        ?.startsWith("extensions")
    )
      return json({
        ...(path.includes("/tasks/")
          ? task
          : {
              id: "l",
              displayName: "Tasks",
              wellknownListName: "defaultList",
              isOwner: true,
              isShared: false,
            }),
        extensions: [
          { id: "custom", extensionName: "test.custom", customValue: 42 },
        ],
      });
    if (path.endsWith("/checklistItems")) return json({ value: [step] });
    if (path.includes("/tasks"))
      return json({
        value: [task],
        "@odata.deltaLink":
          "https://graph.microsoft.com/v1.0/me/todo/lists/l/tasks?delta=1",
      });
    return json({
      value: [
        {
          id: "l",
          displayName: "Tasks",
          wellknownListName: "defaultList",
          isOwner: true,
          isShared: false,
        },
      ],
      "@odata.deltaLink":
        "https://graph.microsoft.com/v1.0/me/todo/lists?delta=1",
    });
  });
  const w = emptyWorkspace();
  let state: any = { bindings: {} };
  const run = async (mode: "pull" | "upload") =>
    synchronize(
      workspaceEntities(w, state),
      structuredClone(state),
      graphRemote(client, w),
      mode,
      (entities, next) => {
        applyEntities(w, entities);
        state = structuredClone(next);
      },
    );
  await run("pull");
  const validated = structuredClone(w);
  assert.equal(validated.tasks[0]!.createdAt, task.createdDateTime);
  assert.equal(validated.tasks[0]!.lastModifiedAt, task.lastModifiedDateTime);
  assert.equal(validated.tasks[0]!.status, "waitingOnOthers");
  assert.equal(validated.tasks[0]!.importance, "low");
  assert.equal(validated.tasks[0]!.start, "2026-11-01T09:15");
  assert.deepEqual(validated.tasks[0]!.recurrence, task.recurrence);
  assert.equal(validated.tasks[0]!.steps[0]!.checkedAt, step.checkedDateTime);
  assert.equal(validated.lists[0]!.isOwner, true);
  const binding: any = Object.values(state.bindings).find(
    (b: any) => b.kind === "task",
  );
  assert.deepEqual(binding.raw.futureField, { keep: "verbatim" });
  assert.equal(binding.raw.linkedResources[0].externalId, "ext");
  assert.equal(binding.raw.attachments[0].contentType, "text/plain");
  assert.equal(binding.raw.extensions[0].customValue, 42);
  await run("upload");
  assert.equal(calls.filter((c) => c.method !== "GET").length, 0);
  w.tasks[0]!.title = "Changed";
  await run("upload");
  assert.deepEqual(
    calls.filter((c) => c.method === "PATCH").map((c) => c.body),
    [{ title: "Changed" }],
  );
});

test("renaming a step sends the merged completion state and detects a server reset", async () => {
  for (const checked of [true, false]) {
    const client = new GraphClient("test", async (_, options) => {
      const body = JSON.parse(String(options?.body));
      assert.deepEqual(body, { displayName: "Edited", isChecked: checked });
      return json({ id: "s", ...body, isChecked: !checked });
    });
    const remote = graphRemote(client, emptyWorkspace());
    await assert.rejects(
      remote.update(
        {
          id: "s",
          kind: "step",
          parent: "t",
          fields: { displayName: "Edited", isChecked: checked },
        },
        "/v1.0/me/todo/lists/l/tasks/t/checklistItems/s",
        "t",
        { displayName: "Edited" },
      ),
      /步骤完成状态/,
    );
  }
});

test("known single-value extended properties are expanded by escaped ID and merged without dropping values", async () => {
  const ids = [
    "String {00000000-0000-0000-0000-000000000000} Name First",
    "String {00000000-0000-0000-0000-000000000000} Name O'Reilly",
  ];
  let index = 0;
  const client = new GraphClient("test", async (input) => {
    const url = new URL(String(input));
    assert.equal(
      url.searchParams.get("$expand"),
      `singleValueExtendedProperties($filter=id eq '${ids[index]!.replaceAll("'", "''")}')`,
    );
    return json({
      singleValueExtendedProperties: [{ id: ids[index++], value: "kept" }],
    });
  });
  const resource: any = { id: "task" };
  await client.extendedProperties(
    "/v1.0/me/todo/lists/l/tasks/t",
    resource,
    ids,
  );
  assert.equal(resource.singleValueExtendedProperties.length, 2);
  assert.deepEqual(
    resource.singleValueExtendedProperties.map((p: any) => p.id),
    ids,
  );
});

test("personal-account shapes preserve unchecked historical completion timestamps and sparse optional fields", async () => {
  const fixture = {
    tasks: [
      {
        id: "one",
        title: "Simple task",
        status: "notStarted",
        importance: "normal",
        checklistItems: [
          {
            id: "step",
            displayName: "Reopened",
            isChecked: false,
            checkedDateTime: "2024-01-01T00:00:00Z",
          },
        ],
      },
    ],
  };
  const { cloudFields } = await import("../src/sync/microsoft.js");
  const entities: any[] = [
    { id: "inbox", kind: "list", parent: "", fields: { displayName: "Tasks" } },
  ];
  fixture.tasks.forEach((task: any, i: number) => {
    entities.push({
      id: `task-${i}`,
      kind: "task",
      parent: "inbox",
      raw: task,
      fields: cloudFields(task),
    });
    (task.checklistItems || []).forEach((step: any, j: number) =>
      entities.push({
        id: `step-${i}-${j}`,
        kind: "step",
        parent: `task-${i}`,
        raw: step,
        fields: {
          displayName: step.displayName,
          isChecked: step.isChecked,
          createdDateTime: step.createdDateTime || null,
          checkedDateTime: step.checkedDateTime || null,
        },
      }),
    );
  });
  const state: any = {
    bindings: Object.fromEntries(
      entities.map((e) => [
        e.id,
        {
          kind: e.kind,
          parent: e.parent,
          remote: e.id,
          base: e.fields,
          raw: e.raw,
        },
      ]),
    ),
  };
  const w = emptyWorkspace();
  applyEntities(w, entities);
  assert.doesNotThrow(() => structuredClone(w));
  const roundtrip = workspaceEntities(w, state);
  assert.ok(
    entities.some(
      (e) =>
        e.kind === "step" && !e.fields.isChecked && e.fields.checkedDateTime,
    ),
  );
  for (const entity of entities)
    assert.deepEqual(
      roundtrip.find((e) => e.id === entity.id)!.fields,
      entity.fields,
    );
});

test("open-extension expansion accepts a missing property without calling unsupported navigation endpoints", async () => {
  const urls: string[] = [];
  const client = new GraphClient("test", async (input) => {
    urls.push(String(input));
    return json({ id: "task", title: "Task" });
  });
  const raw: any = { id: "task", title: "Task" };
  await client.openExtensions("/v1.0/me/todo/lists/l/tasks/t", raw);
  assert.equal(raw.extensions, undefined);
  assert.equal(urls.length, 1);
  assert.ok(
    new URL(urls[0]!).searchParams
      .get("$expand")!
      .includes("org.mytodo.local.v1"),
  );
});

test("full-resource reads clear omitted optional fields instead of retaining stale delta-cache values", async () => {
  const client = new GraphClient("test", async () =>
    json({
      id: "task",
      title: "Task",
      status: "notStarted",
      importance: "normal",
      hasAttachments: false,
      body: { contentType: "text", content: "" },
      categories: [],
    }),
  );
  const raw: any = {
    id: "task",
    title: "Task",
    dueDateTime: { dateTime: "2026-11-01T00:00:00", timeZone: "UTC" },
    recurrence: { pattern: { type: "daily" } },
    checklistItems: [{ id: "deleted-step" }],
    "checklistItems@odata.nextLink":
      "https://graph.microsoft.com/v1.0/me/todo/lists/l/tasks/t/checklistItems?old=1",
  };
  await client.openExtensions("/v1.0/me/todo/lists/l/tasks/t", raw);
  assert.equal(raw.dueDateTime, undefined);
  assert.equal(raw.recurrence, undefined);
  assert.equal(raw.checklistItems, undefined);
  assert.equal(raw["checklistItems@odata.nextLink"], undefined);
});
