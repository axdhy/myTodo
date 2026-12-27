import test from "node:test";
import assert from "node:assert/strict";
import { JSDOM } from "jsdom";
import {
  expired,
  inactivityLimit,
  restore,
  forget,
  activeKey,
  savedAccounts,
} from "../src/sync/auth";

const user = { id: "microsoft:one", name: "One", client: "example" };
function setup(t: import("node:test").TestContext) {
  const dom = new JSDOM("", { url: "http://localhost" });
  const store = dom.window.localStorage;
  const secrets = new Map([
    ["one", "test-refresh"],
    ["two", "other-refresh"],
  ]);
  const calls: string[] = [];
  const invoke = async (cmd: string, args: any) => {
    calls.push(cmd);
    if (cmd === "session_secret") {
      if (args.action === "delete") return secrets.delete(args.account);
      if (args.action === "load") return secrets.get(args.account);
    }
    if (cmd === "microsoft_token")
      return [400, JSON.stringify({ error: "invalid_grant" })];
    throw Error("Unexpected command");
  };
  Object.defineProperty(globalThis, "window", {
    configurable: true,
    value: { __TAURI_INTERNALS__: { invoke } },
  });
  Object.defineProperty(globalThis, "localStorage", {
    configurable: true,
    value: store,
  });
  t.after(() => {
    dom.window.close();
    Reflect.deleteProperty(globalThis, "window");
    Reflect.deleteProperty(globalThis, "localStorage");
  });
  return { calls, secrets, store };
}
test("restore opens offline without network and expired authorization preserves the workspace", async (t) => {
  const { calls, secrets } = setup(t);
  const account = await restore(user);
  assert.deepEqual(calls, ["session_secret"]);
  assert.equal(account.id, user.id);
  assert.ok(!JSON.stringify(account).includes("test-refresh"));
  await assert.rejects(account.tokens!(), /授权已过期/);
  assert.equal(secrets.get("one"), "test-refresh");
});
test("missing credential cannot start an automatic session", async (t) => {
  const { secrets } = setup(t);
  secrets.clear();
  await assert.rejects(restore(user), /重新登录/);
});
test("logout clears only the selected credential and remembered identity", async (t) => {
  const { secrets, store } = setup(t);
  store.setItem(activeKey, user.id);
  store.setItem(
    "myTodo.accounts.v1",
    JSON.stringify([user, { ...user, id: "microsoft:two" }]),
  );
  await forget(user);
  assert.equal(store.getItem(activeKey), null);
  assert.deepEqual(
    savedAccounts().map((u) => u.id),
    ["microsoft:two"],
  );
  assert.deepEqual([...secrets.keys()], ["two"]);
});

test("seven full days of inactivity expire cloud access, not the cached workspace", async (t) => {
  const { calls, secrets } = setup(t);
  const now = Date.now();
  const stale = { ...user, lastUsed: now - inactivityLimit };
  assert.equal(expired(stale, now - 1), false);
  assert.equal(expired(stale, now), true);
  await assert.rejects(restore(stale), /7 天/);
  assert.equal(secrets.has("one"), false);
  assert.equal(secrets.has("two"), true);
  assert.deepEqual(calls, ["session_secret"]);
});
test("legacy offline workspace cannot silently resume sync", async (t) => {
  const { store, calls } = setup(t);
  const row = { ...user, lastUsed: Date.now() - 10000 };
  store.setItem("myTodo.accounts.v1", JSON.stringify([row]));
  await assert.rejects(restore({ ...row, offlineOnly: true }), /手动恢复/);
  assert.deepEqual(calls, []);
  assert.equal(savedAccounts()[0].lastUsed, row.lastUsed);
  const resumed = await restore(savedAccounts()[0], true);
  assert.ok(resumed.tokens);
  assert.ok(savedAccounts()[0].lastUsed! > row.lastUsed);
});
test("background renewal cannot extend the idle window", async (t) => {
  const { store, calls } = setup(t);
  const row = { ...user, lastUsed: Date.now() };
  store.setItem("myTodo.accounts.v1", JSON.stringify([row]));
  const account = await restore(row);
  const start = savedAccounts()[0].lastUsed!;
  const time = t.mock.method(Date, "now", () => start + 60000);
  account.touch!();
  assert.equal(savedAccounts()[0].lastUsed, start + 60000);
  time.mock.mockImplementation(() => start + 60000 + inactivityLimit);
  account.touch!();
  await assert.rejects(account.tokens!(), /7 天/);
  assert.equal(savedAccounts()[0].lastUsed, start + 60000);
  assert.deepEqual(calls, ["session_secret"]);
});
