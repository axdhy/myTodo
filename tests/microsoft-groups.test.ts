import { test } from "node:test";
import assert from "node:assert/strict";
import {
  readMicrosoftOrganization,
  applyMicrosoftOrganization,
  commitMicrosoftFolderMove,
  seedMicrosoftOrganization,
  type MicrosoftOrganization,
} from "../src/sync/microsoft-groups.js";
import type { TodoList, Workspace } from "../src/types/todo.js";
import type { SyncState } from "../src/sync/sync-engine.js";
import { FieldConflict } from "../src/sync/sync-engine.js";

test("organization read follows pagination without treating DeltaLink as another page", async () => {
  const seen: string[] = [];
  const request = async (input: any, options: any) => {
    seen.push(String(input));
    assert.equal(options.headers.Authorization, "Bearer private-token");
    assert.equal(options.redirect, "error");
    return Response.json(
      String(input).endsWith("foldergroups")
        ? {
            Value: [{ Id: "g", Name: "Work" }],
            NextLink:
              "https://substrate.office.com/todob2/api/v1/foldergroups?page=2",
          }
        : String(input).includes("page=2")
          ? { Value: [], DeltaLink: "ignored" }
          : {
              Value: [{ Id: "f", ParentFolderGroupId: "g" }],
              DeltaLink: "ignored",
            },
    );
  };
  const data = await readMicrosoftOrganization(
    "private-token",
    request as typeof fetch,
  );
  assert.equal(data.groups.length, 1);
  assert.equal(data.folders[0]!.ParentFolderGroupId, "g");
  assert.equal(seen.length, 3);
});

test("organization pagination cannot forward credentials to a foreign host", async () => {
  let calls = 0;
  await assert.rejects(
    readMicrosoftOrganization("private-token", (async () => {
      calls++;
      return Response.json({
        Value: [],
        NextLink: "https://example.com/steal",
      });
    }) as typeof fetch),
    /pagination URL/,
  );
  assert.equal(calls, 1);
});

test("missing parent group fails instead of flattening valid cached organization", async () => {
  await assert.rejects(
    readMicrosoftOrganization("private-token", (async (input: any) =>
      Response.json({
        Value: String(input).endsWith("foldergroups")
          ? []
          : [{ Id: "f", ParentFolderGroupId: "missing" }],
      })) as typeof fetch),
    /Incomplete/,
  );
});

test("organization maps remote IDs, preserves local groups and lists, handles moves and deletions", () => {
  const workspace = {
    groups: [{ id: "local-group", name: "Local" }],
    lists: [
      { id: "list", groupId: "", order: 0 },
      { id: "local-list", groupId: "local-group", order: 5 },
    ],
  } as Workspace;
  const state = {
    bindings: {
      list: { kind: "list", remote: "/v1.0/me/todo/lists/remote%2Fid" },
    },
  } as unknown as SyncState;
  const organization = {
    groups: [
      { Id: "g".repeat(200), Name: "Work", OrderDateTime: "2026-01-02" },
    ],
    folders: [{ Id: "remote/id", ParentFolderGroupId: "g".repeat(200) }],
  };
  applyMicrosoftOrganization(workspace, state, organization);
  assert.equal(workspace.groups[1]!.name, "Work");
  assert.ok(workspace.groups[1]!.id.length <= 100);
  assert.equal(workspace.lists[0]!.groupId, workspace.groups[1]!.id);
  assert.equal(workspace.lists[1]!.groupId, "local-group");
  const before = structuredClone(workspace);
  applyMicrosoftOrganization(workspace, state, organization);
  assert.deepEqual(workspace, before);
  applyMicrosoftOrganization(workspace, state, {
    groups: [],
    folders: [{ Id: "remote/id", ParentFolderGroupId: null }],
  });
  assert.equal(workspace.groups.length, 1);
  assert.equal(workspace.lists[0]!.groupId, "");
});

function fixture() {
  const list: TodoList = {
    id: "l",
    name: "Tasks",
    groupId: "",
    color: "#000000",
    order: 0,
  };
  const workspace: Pick<Workspace, "lists" | "groups"> = {
    lists: [list],
    groups: [],
  };
  const state: SyncState = {
    bindings: { l: { kind: "list", remote: "lists/f", base: {}, parent: "" } },
  };
  const org: MicrosoftOrganization = {
    groups: [
      { Id: "a", Name: "A" },
      { Id: "b", Name: "B" },
    ],
    folders: [{ Id: "f", ParentFolderGroupId: "a", ChangeKey: "version1" }],
  };
  const merge = () => applyMicrosoftOrganization(workspace, state, org);
  assert.deepEqual(merge(), { pending: 0, moves: [] });
  return { workspace, state, org, merge };
}

test("local moves, renames, list and group order survive repeated pulls until readback", () => {
  const { workspace, org, merge } = fixture();
  workspace.groups.reverse();
  workspace.groups[0]!.name = "Renamed";
  workspace.lists[0]!.groupId = workspace.groups[0]!.id;
  workspace.lists[0]!.order = 12;
  const edited = structuredClone(workspace);
  const plan = merge();
  assert.deepEqual(plan.moves, [
    { folderId: "f", expectedParent: "a", parent: "b", changeKey: "version1" },
  ]);
  assert.deepEqual(merge(), plan);
  assert.deepEqual(workspace, edited);
  org.folders[0]!.ParentFolderGroupId = "b";
  assert.deepEqual(merge().moves, []);
  assert.deepEqual(workspace, edited);
});

test("legacy workspaces do not lose a move before their first baseline", () => {
  const { workspace, state, merge } = fixture();
  delete state.organization;
  workspace.lists[0]!.groupId = "";
  assert.equal(merge().moves[0]?.parent, null);
  assert.equal(workspace.lists[0]!.groupId, "");
  seedMicrosoftOrganization(workspace, state);
  assert.equal(merge().pending, 1);
});

test("seeded import permits later official moves and renames", () => {
  const { workspace, state, org, merge } = fixture();
  delete state.organization;
  seedMicrosoftOrganization(workspace, state);
  org.groups[1]!.Name = "Cloud B";
  org.folders[0]!.ParentFolderGroupId = "b";
  assert.equal(merge().pending, 0);
  assert.equal(workspace.groups[1]!.name, "Cloud B");
  assert.equal(workspace.lists[0]!.groupId, workspace.groups[1]!.id);
});

test("conflicting parent changes or removed destination do not mutate either input", () => {
  const { workspace, state, org, merge } = fixture();
  workspace.lists[0]!.groupId = workspace.groups[1]!.id;
  const original = structuredClone({ workspace, state });
  org.folders[0]!.ParentFolderGroupId = null;
  assert.throws(merge, /所属分组/);
  assert.deepEqual({ workspace, state }, original);
  org.folders[0]!.ParentFolderGroupId = "a";
  org.groups.pop();
  assert.throws(merge, /删除/);
  assert.deepEqual({ workspace, state }, original);
});

test("local group deletion persists and conflicts with a concurrent rename", () => {
  const { workspace, org, merge } = fixture();
  workspace.groups.shift();
  workspace.lists[0]!.groupId = "";
  assert.equal(merge().pending, 2);
  assert.equal(workspace.groups.length, 1);
  org.groups[0]!.Name = "Cloud A";
  assert.throws(merge, /分组名称/);
});

test("preflight allows a remote list deletion and skips mutating the baseline", () => {
  const { workspace, state, org } = fixture();
  org.folders = [];
  org.groups = [];
  const original = structuredClone({ workspace, state });
  applyMicrosoftOrganization(workspace, state, org, workspace, {}, true);
  assert.deepEqual({ workspace, state }, original);
  workspace.lists = [];
  applyMicrosoftOrganization(workspace, state, org);
  assert.deepEqual(state.organization, { groups: [], folders: [] });
});

test("membership conflicts resolve by exact value and present readable group names", () => {
  const { workspace, state, org, merge } = fixture();
  workspace.lists[0]!.groupId = workspace.groups[1]!.id;
  org.folders[0]!.ParentFolderGroupId = null;
  let key = "";
  assert.throws(merge, (e: unknown) => {
    assert.ok(e instanceof FieldConflict);
    assert.equal(e.detail.local, "B");
    assert.equal(e.detail.remote, "无分组");
    key = e.detail.key;
    return true;
  });
  const original = structuredClone(workspace);
  const plan = applyMicrosoftOrganization(
    workspace,
    state,
    org,
    workspace,
    { [key]: "local" },
    true,
  );
  assert.equal(plan.pending, 1);
  assert.deepEqual(workspace, original);
  applyMicrosoftOrganization(workspace, state, org, workspace, {
    [key]: "remote",
  });
  assert.equal(workspace.lists[0]!.groupId, "");
});

test("move adapter refuses stale versions, verifies readback and never replays a confirmed move", async () => {
  const { workspace, org, merge } = fixture();
  workspace.lists[0]!.groupId = workspace.groups[1]!.id;
  const move = merge().moves[0]!;
  const read = async () => structuredClone(org);
  let writes = 0;
  const noop = async () => {
    writes++;
  };
  await assert.rejects(
    commitMicrosoftFolderMove({ ...move, changeKey: "old" }, read, noop),
    /已更新/,
  );
  assert.equal(writes, 0);
  await assert.rejects(commitMicrosoftFolderMove(move, read, noop), /尚未确认/);
  assert.equal(merge().pending, 1);
  await commitMicrosoftFolderMove(move, read, async (m) => {
    writes++;
    org.folders[0]!.ParentFolderGroupId = m.parent;
  });
  await commitMicrosoftFolderMove(move, read, noop);
  assert.equal(writes, 2);
  assert.equal(merge().pending, 0);
});

test("missing folders block destructive pulls and read-only lists cannot be moved remotely", () => {
  const { workspace, org, merge } = fixture();
  workspace.lists[0]!.groupId = "";
  org.folders[0]!.IsOwner = false;
  assert.deepEqual(merge(), { pending: 1, moves: [] });
  org.folders = [];
  assert.throws(merge, /缺少/);
});
