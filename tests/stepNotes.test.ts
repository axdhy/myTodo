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
import {
  decodeStepNotes,
  encodeStepNotes,
  stepNotesSeparator,
  stepNotePrefix,
  comparableNoteFields,
} from "../src/sync/step-notes.js";
import { taskFromStep, renewStepIds } from "../src/utils/steps.js";
import type { Task, Workspace } from "../src/types/todo.js";
import type { SyncState } from "../src/sync/sync-engine.js";
const { GraphClient, graphRemote, workspaceEntities, applyEntities } =
  await import("../src/sync/microsoft.js");
const { synchronize } = await import("../src/sync/sync-engine.js");
const json = (value: unknown, status = 200) =>
  new Response(JSON.stringify(value), {
    status,
    headers: { "Content-Type": "application/json" },
  });

function fixture() {
  let nativeTask: any;
  let count = 0;
  let steps: any[] = [];
  let failNotes = false;
  const calls: { method: string; path: string; body: any }[] = [];
  const list = {
    id: "l",
    displayName: "任务",
    wellknownListName: "defaultList",
    isOwner: true,
  };
  const client = new GraphClient("synthetic", async (input, options) => {
    const url = new URL(String(input));
    const path = decodeURIComponent(url.pathname);
    const method = options?.method || "GET";
    const body = options?.body ? JSON.parse(String(options.body)) : undefined;
    calls.push({ method, path, body });
    if (method === "POST" && path.endsWith("/tasks")) {
      assert.ok(
        !Object.keys(body).some((key) => key.startsWith(stepNotePrefix)),
      );
      nativeTask = {
        id: "t",
        ...body,
        hasAttachments: false,
        "@odata.etag": '"one"',
      };
      return json(nativeTask);
    }
    if (method === "POST" && path.endsWith("/checklistItems")) {
      const step = { id: `native-step=${++count}`, ...body };
      steps.push(step);
      return json(step);
    }
    if (method === "PATCH" && path.endsWith("/tasks/t")) {
      if (body.body && failNotes)
        return json({ error: { code: "SyntheticFailure" } }, 503);
      assert.ok(
        !Object.keys(body).some((key) => key.startsWith(stepNotePrefix)),
      );
      Object.assign(nativeTask, body);
      return json(nativeTask);
    }
    if (method === "PATCH" && path.includes("/checklistItems/")) {
      const step = steps.find((s) => path.endsWith("/" + s.id));
      assert.ok(step);
      Object.assign(step, body);
      return json(step);
    }
    if (method === "DELETE" && path.includes("/checklistItems/")) {
      steps = steps.filter((s) => !path.endsWith("/" + s.id));
      return new Response(null, { status: 204 });
    }
    if (method !== "GET")
      throw new Error(`Unexpected mutation ${method} ${path}`);
    if (path.endsWith("/checklistItems")) return json({ value: steps });
    if (path.endsWith("/attachments") || path.endsWith("/linkedResources"))
      return json({ value: [] });
    if (path.endsWith("/tasks/t")) return json(nativeTask);
    if (path.endsWith("/tasks") || path.endsWith("/tasks/delta"))
      return json({
        value: nativeTask ? [nativeTask] : [],
        "@odata.deltaLink": url.href,
      });
    if (path.endsWith("/lists/l")) return json(list);
    if (path.endsWith("/lists") || path.endsWith("/lists/delta"))
      return json({ value: [list], "@odata.deltaLink": url.href });
    throw new Error(`Unexpected GET ${path}`);
  });
  const w = emptyWorkspace();
  const task: Task = {
    id: "parent",
    listId: "inbox",
    title: "Parent",
    completed: false,
    important: false,
    myDay: "",
    due: "",
    reminder: "",
    repeat: "",
    note: "<p>Overall description</p>",
    steps: [
      { id: "a", title: "Same name", completed: false },
      { id: "b", title: "Same name", completed: false },
    ],
    stepNotes: { a: "Note A\nsecond line", b: "Note B" },
    attachments: [],
    categories: [],
    createdAt: "2026-11-01T00:00:00Z",
    completedAt: "",
    order: 0,
  };
  w.tasks = [task];
  let state: SyncState = { bindings: {} };
  async function run(
    mode: "pull" | "upload",
    workspace: Workspace = w,
    suppliedState?: SyncState,
  ) {
    return synchronize(
      workspaceEntities(workspace, suppliedState || state),
      suppliedState || state,
      graphRemote(client, workspace),
      mode,
      (entities, next) => {
        applyEntities(workspace, entities);
        if (!suppliedState) state = next;
      },
    );
  }
  return {
    w,
    run,
    calls,
    get task() {
      return nativeTask;
    },
    get steps() {
      return steps;
    },
    get state() {
      return state;
    },
    fail(value: boolean) {
      failNotes = value;
    },
  };
}

test("separator is explicit and ordinary dividers are preserved; managed notes survive HTML and plain-text changes", () => {
  const original =
    "<p>Regular ---------- divider</p><p>------------步骤描述</p><p>Still overall</p>";
  assert.equal(decodeStepNotes(original).body, original);
  const encoded = encodeStepNotes("<p>Overall &amp; text</p>", [
    { id: "native=/id", title: "A", content: "Line 1\nLine 2 & <test>" },
  ]);
  assert.ok(encoded.includes(stepNotesSeparator));
  assert.equal(
    decodeStepNotes(encoded).notes["native=/id"],
    "Line 1\nLine 2 & <test>",
  );
  assert.equal(
    decodeStepNotes(
      encoded
        .replaceAll("<p>", "<div><span>")
        .replaceAll("</p>", "</span></div>"),
    ).notes["native=/id"],
    "Line 1\nLine 2 & <test>",
  );
  const plain = `Overall<br>${stepNotesSeparator}<br>[myTodo-StepNotes:v1]<br>[myTodo-Step:native]<br>步骤：Name<br>Note<br>[/myTodo-Step]<br>[myTodo-EndStepNotes]`;
  assert.equal(decodeStepNotes(plain).notes.native, "Note");
  assert.equal(stepNotePrefix, "myTodo.stepNote:");
  const unrelated = plain.replaceAll("myTodo-", "Example-");
  assert.deepEqual(decodeStepNotes(unrelated), { body: unrelated, notes: {} });
  assert.throws(() =>
    decodeStepNotes(encoded.replace("[/myTodo-Step]", "broken")),
  );
  assert.throws(() => decodeStepNotes(encoded + "<p>unexpected</p>"));
});

test("create steps first, persist only native IDs, rename/reorder and restore on a new device", async () => {
  const f = fixture();
  await f.run("upload");
  const body = f.task.body.content;
  assert.ok(body.includes("native-step%3D1"));
  assert.ok(!body.includes("myTodo-Step:a]"));
  const lastPatch = f.calls.findLastIndex(
    (c) => c.method === "PATCH" && !!c.body?.body,
  );
  const lastStep = f.calls.findLastIndex(
    (c) => c.method === "POST" && c.path.endsWith("/checklistItems"),
  );
  assert.ok(lastPatch > lastStep);
  f.w.tasks[0]!.steps.reverse();
  f.w.tasks[0]!.steps[0]!.title = "Renamed locally";
  await f.run("upload");
  f.steps[0].displayName = "Renamed on Microsoft";
  await f.run("pull");
  assert.equal(f.w.tasks[0]!.stepNotes?.a, "Note A\nsecond line");
  assert.equal(f.w.tasks[0]!.stepNotes?.b, "Note B");
  const laptop = emptyWorkspace();
  await f.run("pull", laptop, { bindings: {} });
  const recovered = laptop.tasks[0]!;
  assert.equal(
    recovered.stepNotes?.[
      recovered.steps.find((s) => s.title === "Renamed on Microsoft")!.id
    ],
    "Note A\nsecond line",
  );
  assert.equal(recovered.note, "<p>Overall description</p>");
});

test("independent step edits merge; divergent edits conflict before any write", async () => {
  const f = fixture();
  await f.run("upload");
  f.w.tasks[0]!.stepNotes!.a = "Local A";
  const decoded = decodeStepNotes(f.task.body.content);
  decoded.notes[f.steps[1].id] = "Microsoft B";
  f.task.body.content = encodeStepNotes(
    decoded.body,
    Object.entries(decoded.notes).map(([id, content]) => ({
      id,
      title: "Name",
      content,
    })),
  );
  await f.run("upload");
  assert.equal(f.w.tasks[0]!.stepNotes!.a, "Local A");
  assert.equal(f.w.tasks[0]!.stepNotes!.b, "Microsoft B");
  f.w.tasks[0]!.stepNotes!.a = "Local conflict";
  f.task.body.content = f.task.body.content.replace(
    "Local A",
    "Remote conflict",
  );
  const before = f.calls.filter((c) => c.method !== "GET").length;
  await assert.rejects(f.run("upload"), /同一字段/);
  assert.equal(f.calls.filter((c) => c.method !== "GET").length, before);
});

test("failed notes upload checkpoints the real base and retries without duplicating tasks or steps", async () => {
  const f = fixture();
  f.fail(true);
  await assert.rejects(f.run("upload"));
  assert.equal(f.w.tasks[0]!.stepNotes?.a, "Note A\nsecond line");
  assert.equal(f.state.bindings.parent!.base[stepNotePrefix + "a"], undefined);
  f.fail(false);
  await f.run("upload");
  assert.equal(
    f.calls.filter((c) => c.method === "POST" && c.path.endsWith("/tasks"))
      .length,
    1,
  );
  assert.equal(f.steps.length, 2);
  assert.equal(
    decodeStepNotes(f.task.body.content).notes[f.steps[0].id],
    "Note A\nsecond line",
  );
});

test("remote deletion keeps unmatched notes and never attaches them to a new same-name step", async () => {
  const f = fixture();
  await f.run("upload");
  const deletedId = f.steps.shift()!.id;
  f.steps.push({
    id: "new-native-step",
    displayName: "Same name",
    isChecked: false,
  });
  await f.run("pull");
  const task = f.w.tasks[0]!;
  assert.equal(task.stepNotes?.["remote:" + deletedId], "Note A\nsecond line");
  const replacement = task.steps.find((s) => s.id !== "b")!;
  assert.equal(task.stepNotes?.[replacement.id], undefined);
});

test("erasing last note removes managed section; promotion and copying carry content to new task/step IDs", async () => {
  const f = fixture();
  await f.run("upload");
  const parent = f.w.tasks[0]!;
  assert.equal(
    taskFromStep(parent, parent.steps[0]!, true).note,
    "<p>Note A<br>second line</p>",
  );
  const copy = structuredClone(parent);
  let i = 0;
  renewStepIds(copy, () => `copy-${++i}`);
  assert.equal(copy.stepNotes?.[copy.steps[0]!.id], "Note A\nsecond line");
  assert.equal(copy.stepNotes?.a, undefined);
  parent.stepNotes = {};
  await f.run("upload");
  assert.equal(f.task.body.content, "<p>Overall description</p>");
});

test("unsynced deleted steps retain notes without inventing a native identity", async () => {
  const f = fixture();
  f.w.tasks[0]!.steps = [];
  await f.run("upload");
  assert.equal(f.steps.length, 0);
  assert.equal(f.w.tasks[0]!.stepNotes?.["orphan:a"], "Note A\nsecond line");
  assert.equal(
    decodeStepNotes(f.task.body.content).notes["orphan:a"],
    "Note A\nsecond line",
  );
});

test("plain overall description and native editor body changes roundtrip without losing notes", async () => {
  const f = fixture();
  f.w.tasks[0]!.note = "Plain & <literal> overall";
  await f.run("upload");
  assert.ok(f.w.tasks[0]!.note.includes("&lt;literal&gt;"));
  assert.equal(f.w.tasks[0]!.stepNotes?.a, "Note A\nsecond line");
  const before = f.calls.filter((c) => c.method !== "GET").length;
  const result = await f.run("upload");
  assert.equal(result.writes, 0);
  assert.equal(f.calls.filter((c) => c.method !== "GET").length, before);
});

test("native To Do text normalization preserves the exact separator, ID, multiline note and concurrency comparison", () => {
  const raw =
    "任务总说明，仅测试数据\r\n\r\n------------步骤描述\r\n\r\n[myTodo-StepNotes:v1]\r\n\r\n[myTodo-Step:native-guid]\r\n\r\n步骤：同名步骤\r\n\r\n备注甲：第一行\r\n第二行 & <文字>\r\n\r\n[/myTodo-Step]\r\n\r\n[myTodo-EndStepNotes]\r\n";
  const escaped = raw
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll("\n", "<br>");
  const result = decodeStepNotes(escaped);
  assert.equal(result.notes["native-guid"], "备注甲：第一行\n第二行 & <文字>");
  assert.deepEqual(
    comparableNoteFields({
      body: { content: "<p>任务总说明，仅测试数据</p>" },
    }),
    comparableNoteFields({ body: { content: "任务总说明，仅测试数据\r<br>" } }),
  );
});
