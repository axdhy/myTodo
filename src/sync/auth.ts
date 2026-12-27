import { invoke } from "@tauri-apps/api/core";
import { request } from "./platform";
const scope =
  "https://graph.microsoft.com/User.Read https://graph.microsoft.com/Tasks.ReadWrite offline_access";
export function authorizationError(
  data: { error?: string; error_codes?: number[]; error_description?: string },
  status: number,
) {
  const code =
    Number(data.error_description?.match(/AADSTS(\d+)/)?.[1]) ||
    data.error_codes?.[0];
  return `微软授权失败（${code ? "AADSTS" + code : data.error || status}）。请重试，或联系应用提供者。`;
}
async function post(fields: Record<string, string>, signal?: AbortSignal) {
  signal?.throwIfAborted();
  const [status, body] = await invoke<[number, string]>("microsoft_token", {
    body: new URLSearchParams(fields).toString(),
  });
  signal?.throwIfAborted();
  let data;
  try {
    data = JSON.parse(body);
  } catch {
    throw Error("微软登录服务返回异常（HTTP " + status + "）。");
  }
  if (
    fields.grant_type === "refresh_token" &&
    ["invalid_grant", "interaction_required", "login_required"].includes(
      data.error,
    )
  )
    throw Error("微软授权已过期。本机数据仍可编辑，请切换账号并重新登录。");
  if (status < 200 || status >= 300 || data.error)
    throw Error(authorizationError(data, status));
  return data;
}
export type SavedAccount = {
  id: string;
  name: string;
  client: string;
  lastUsed: number;
};
export const inactivityLimit = 7 * 24 * 60 * 60 * 1000;
export function expired(user: SavedAccount, now = Date.now()) {
  return (
    !Number.isSafeInteger(user.lastUsed) ||
    user.lastUsed <= 0 ||
    user.lastUsed > now ||
    now - user.lastUsed >= inactivityLimit
  );
}
function updateAccount(user: SavedAccount) {
  localStorage.setItem(
    indexKey,
    JSON.stringify(
      savedAccounts().map((row) => (row.id === user.id ? user : row)),
    ),
  );
}
const indexKey = "myTodo.accounts.v1";
export const activeKey = "myTodo.active.v1";
export function savedAccounts(): SavedAccount[] {
  let rows: unknown;
  try {
    rows = JSON.parse(localStorage.getItem(indexKey) || "[]");
  } catch {
    return [];
  }
  if (!Array.isArray(rows)) return [];
  return rows
    .filter(
      (a: SavedAccount) =>
        typeof a?.id === "string" &&
        a.id.startsWith("microsoft:") &&
        typeof a.name === "string" &&
        typeof a.client === "string",
    )
    .map(({ id, name, client, lastUsed }) => ({
      id,
      name,
      client,
      lastUsed,
    }));
}
async function credential(
  user: SavedAccount,
  action: "load" | "save" | "delete",
  secret?: string,
) {
  return invoke<string | null>("session_secret", {
    account: user.id.slice("microsoft:".length),
    client: user.client,
    action,
    secret,
  });
}
// Serialize only vault operations. Network requests never hold the queue.
let vaultTail = Promise.resolve();
function withVault<T>(work: () => Promise<T>) {
  const result = vaultTail.then(work);
  vaultTail = result.then(
    () => {},
    () => {},
  );
  return result;
}
const sessions = new Map<string, AbortController>();
function beginSession(id: string) {
  sessions.get(id)?.abort();
  const controller = new AbortController();
  sessions.set(id, controller);
  controller.signal.addEventListener("abort", () => sessions.delete(id), {
    once: true,
  });
  return controller;
}
export async function forget(user: SavedAccount) {
  sessions.get(user.id)?.abort();
  await withVault(() => credential(user, "delete"));
  if (localStorage.getItem(activeKey) === user.id)
    localStorage.removeItem(activeKey);
  localStorage.setItem(
    indexKey,
    JSON.stringify(savedAccounts().filter((a) => a.id !== user.id)),
  );
}
export async function restore(user: SavedAccount, resume = false) {
  if (expired(user)) {
    if (
      Number.isSafeInteger(user.lastUsed) &&
      user.lastUsed > 0 &&
      user.lastUsed <= Date.now() - inactivityLimit
    )
      await withVault(() => credential(user, "delete")).catch(() => {});
    throw Error("登录记录无效或已连续 7 天未使用，请重新登录微软账号。");
  }
  if (globalThis.navigator?.onLine === false)
    throw Error("离线时只能使用永久离线区。");
  const controller = beginSession(user.id);
  const refresh = await withVault(() => credential(user, "load")).catch(
    (error) => {
      controller.abort();
      throw error;
    },
  );
  controller.signal.throwIfAborted();
  if (!refresh) {
    controller.abort();
    throw Error("未找到此账号的登录凭据，请重新登录。");
  }
  const current = {
    id: user.id,
    name: user.name,
    client: user.client,
    lastUsed: user.lastUsed,
  };
  if (resume || !globalThis.document?.hidden) current.lastUsed = Date.now();
  updateAccount(current);
  return session(current, refresh, controller);
}
export type Account = {
  dispose?: () => void;
  expired?: () => boolean;
  touch?: () => void;
  warning?: string;
  id: string;
  name: string;
  tokens?: () => Promise<{
    graph: string;
    organization?: string;
    warning?: string;
  }>;
};

function encode(bytes: Uint8Array) {
  return btoa(String.fromCharCode(...bytes))
    .replaceAll("+", "-")
    .replaceAll("/", "_")
    .replace(/=+$/, "");
}
export async function challengeFor(verifier: string) {
  return encode(
    new Uint8Array(
      await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)),
    ),
  );
}
export async function login(
  client_id: string,
  signal: AbortSignal,
): Promise<Account> {
  if (!/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(client_id))
    throw Error("此设备暂时无法使用 Microsoft 登录。");

  const verifier = encode(crypto.getRandomValues(new Uint8Array(32)));
  const nonce = encode(crypto.getRandomValues(new Uint8Array(32)));
  const challenge = await challengeFor(verifier);
  signal.throwIfAborted();
  const cancel = () => void invoke("cancel_login", { nonce }).catch(() => {});
  signal.addEventListener("abort", cancel);
  let reply: [string, string];
  try {
    reply = await invoke<[string, string]>("browser_login", {
      challenge,
      nonce,
    });
  } finally {
    signal.removeEventListener("abort", cancel);
  }
  signal.throwIfAborted();
  const [code, redirect_uri] = reply;
  const token = await post(
    {
      client_id,
      grant_type: "authorization_code",
      code,
      redirect_uri,
      code_verifier: verifier,
      scope,
    },
    signal,
  );
  if (!token.access_token) throw Error("未取得微软访问授权");
  const me = await identity(token.access_token, signal);
  signal.throwIfAborted();
  const user = {
    id: "microsoft:" + me.id,
    name: me.displayName || "Microsoft",
    client: client_id,
    lastUsed: Date.now(),
  };
  const controller = beginSession(user.id);
  const account = session(user, token.refresh_token, controller, token);
  const pending = AbortSignal.any([signal, controller.signal]);
  try {
    if (!token.refresh_token) throw Error();
    await withVault(async () => {
      pending.throwIfAborted();
      const previous = await credential(user, "load");
      pending.throwIfAborted();
      await credential(user, "save", token.refresh_token);
      try {
        pending.throwIfAborted();
        localStorage.setItem(
          indexKey,
          JSON.stringify([
            user,
            ...savedAccounts().filter((a) => a.id !== user.id),
          ]),
        );
      } catch (error) {
        if (previous) await credential(user, "save", previous);
        else await credential(user, "delete");
        throw error;
      }
    });
  } catch {
    if (pending.aborted) {
      controller.abort();
      pending.throwIfAborted();
    }
    account.warning = "未能保存登录凭据，下次启动可能需要重新登录。";
  }
  return account;
}
async function identity(access: string, signal?: AbortSignal) {
  const profile = await request(
    "https://graph.microsoft.com/v1.0/me?$select=id,displayName",
    {
      headers: { Authorization: "Bearer " + access },
      signal: signal
        ? AbortSignal.any([signal, AbortSignal.timeout(30000)])
        : AbortSignal.timeout(30000),
    },
  );
  const me = await profile.json();
  if (!profile.ok || !me.id) throw Error("无法验证微软账号，已暂停同步。");
  return me;
}
function session(
  user: SavedAccount,
  refresh: string,
  controller: AbortController,
  token?: { access_token: string; expires_in: number },
): Account {
  const { signal } = controller;
  const client_id = user.client;
  let expires = token ? Date.now() + token.expires_in * 1000 : 0,
    graph = token?.access_token || "";
  let verified = !!token;
  let warning = "";

  let organization: string | undefined,
    orgExpires = 0;
  async function renew(requested: string) {
    if (!refresh) throw Error("微软登录已过期，请重新登录。");
    const next = await post(
      {
        client_id,
        grant_type: "refresh_token",
        refresh_token: refresh,
        scope: requested,
      },
      signal,
    );
    signal.throwIfAborted();
    if (!next.access_token) throw Error("授权已到期，请重新登录。");
    if (requested === scope && !verified) {
      const me = await identity(next.access_token, signal);
      signal.throwIfAborted();
      if ("microsoft:" + me.id !== user.id)
        throw Error("微软账号与本机工作区不匹配，已暂停同步。");
      verified = true;
    }
    if (next.refresh_token) {
      refresh = next.refresh_token;
      try {
        await withVault(() => {
          signal.throwIfAborted();
          return credential(user, "save", refresh);
        });
        warning = "";
      } catch {
        warning = "续期凭据未保存，下次启动可能需要重新登录。";
      }
    }
    signal.throwIfAborted();
    return next;
  }
  return {
    ...user,
    dispose: () => controller.abort(),
    expired: () => expired(user),
    touch: () => {
      const now = Date.now();
      if (signal.aborted || expired(user, now) || now - user.lastUsed < 1000)
        return;
      user.lastUsed = now;
      updateAccount(user);
    },
    tokens: async () => {
      signal.throwIfAborted();
      if (expired(user))
        throw Error("已连续 7 天未使用，请重新登录以恢复同步。");
      if (Date.now() + 120000 > expires) {
        const next = await renew(scope);
        graph = next.access_token;
        expires = Date.now() + next.expires_in * 1000;
      }
      if (Date.now() + 120000 > orgExpires) {
        try {
          const next = await renew(
            "https://outlook.office.com/Tasks.ReadWrite offline_access",
          );
          organization = next.access_token;
          orgExpires = Date.now() + next.expires_in * 1000;
        } catch {
          organization = undefined;
          orgExpires = Date.now() + 600000;
        }
      }
      signal.throwIfAborted();
      return { graph, organization, warning };
    },
  };
}
