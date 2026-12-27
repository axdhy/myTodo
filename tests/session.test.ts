import test from "node:test";
import assert from "node:assert/strict";
import { JSDOM } from "jsdom";
import {
  login,
  expired,
  inactivityLimit,
  restore,
  forget,
  activeKey,
  savedAccounts,
} from "../src/sync/auth";

const user = {
  id: "microsoft:one",
  name: "One",
  client: "example",
  lastUsed: Date.now(),
};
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
  return { calls, secrets, store, invoke };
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
test("missing, invalid or future timestamps require an interactive login", async (t) => {
  const { store, calls } = setup(t);
  for (const lastUsed of [
    undefined,
    null,
    "123",
    0,
    -1,
    Date.now() + inactivityLimit,
  ]) {
    store.setItem(
      "myTodo.accounts.v1",
      JSON.stringify([{ ...user, lastUsed }]),
    );
    const saved = savedAccounts()[0]!;
    assert.equal(expired(saved), true);
    await assert.rejects(restore(saved), /重新登录/);
  }
  assert.ok(!calls.includes("microsoft_token"));
});
test("extra account metadata does not invalidate the last activity timestamp", (t) => {
  const { store } = setup(t);
  store.setItem(
    "myTodo.accounts.v1",
    JSON.stringify([{ ...user, unknown: true }]),
  );
  assert.deepEqual(savedAccounts(), [user]);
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

function delayedLogin(t: import("node:test").TestContext) {
  const { invoke, store, secrets } = setup(t);
  const started = Promise.withResolvers<void>();
  const release = Promise.withResolvers<void>();
  let body = true;
  const ipc = (window as any).__TAURI_INTERNALS__;
  ipc.invoke = async (cmd: string, args: any) => {
    if (cmd === "browser_login") return ["code", "http://localhost"];
    if (cmd === "microsoft_token")
      return [
        200,
        JSON.stringify({
          access_token: "access",
          refresh_token: "updated",
          expires_in: 3600,
        }),
      ];
    if (cmd === "plugin:http|fetch") return 1;
    if (cmd === "plugin:http|fetch_send")
      return {
        rid: 2,
        status: 200,
        statusText: "OK",
        headers: [],
        url: "https://graph.microsoft.com/v1.0/me",
      };
    if (cmd === "plugin:http|fetch_read_body") {
      if (!body) return [1];
      body = false;
      return [...new TextEncoder().encode(JSON.stringify({ id: "one" })), 0];
    }
    if (cmd === "session_secret" && args.action === "save") {
      started.resolve();
      await release.promise;
      secrets.set(args.account, args.secret);
      return null;
    }
    return invoke(cmd, args);
  };
  return { started, release, store, secrets };
}
for (const existing of [true, false]) {
  test(
    "cancel during save restores prior credential, existing=" + existing,
    async (t) => {
      const { started, release, store, secrets } = delayedLogin(t);
      if (!existing) secrets.delete("one");
      else store.setItem("myTodo.accounts.v1", JSON.stringify([user]));
      const before = savedAccounts();
      const abort = new AbortController();
      const pending = login(
        "00000000-0000-0000-0000-000000000000",
        abort.signal,
      );
      await Promise.race([
        started.promise,
        pending.then(() => assert.fail("save expected")),
      ]);
      abort.abort();
      release.resolve();
      await assert.rejects(pending, { name: "AbortError" });
      assert.deepEqual(savedAccounts(), before);
      assert.equal(secrets.get("one"), existing ? "test-refresh" : undefined);
    },
  );
}
test("logout wins even when a renewal save is in flight", async (t) => {
  const { started, release, secrets } = delayedLogin(t);
  const account = await restore(user);
  const pending = account.tokens!();
  await Promise.race([
    started.promise,
    pending.then(() => assert.fail("save expected")),
  ]);
  const logout = forget(user);
  release.resolve();
  await assert.rejects(pending, { name: "AbortError" });
  await logout;
  assert.equal(secrets.has("one"), false);
});
test("late refresh cannot resume a disposed workspace", async (t) => {
  const { calls, secrets, invoke } = setup(t);
  const account = await restore(user);
  const token = Promise.withResolvers<unknown>();
  (window as any).__TAURI_INTERNALS__.invoke = (cmd: string, args: any) =>
    cmd === "microsoft_token" ? token.promise : invoke(cmd, args);
  const pending = account.tokens!();
  account.dispose!();
  await forget(user);
  token.resolve([
    200,
    JSON.stringify({ access_token: "late", refresh_token: "late" }),
  ]);
  await assert.rejects(pending, { name: "AbortError" });
  assert.deepEqual(calls, ["session_secret", "session_secret"]);
  assert.equal(secrets.has("one"), false);
});
