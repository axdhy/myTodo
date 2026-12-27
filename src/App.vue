<script setup lang="ts">
import { ref, shallowRef, onUnmounted } from "vue";
import { invoke, isTauri } from "@tauri-apps/api/core";
import { CheckCheck } from "lucide-vue-next";
import WorkspaceView from "./views/WorkspaceView.vue";
import {
  login,
  restore,
  expired,
  forget,
  type SavedAccount,
  activeKey,
  savedAccounts,
  type Account,
} from "./sync/auth";
const online = ref(navigator.onLine);
function network() {
  online.value = navigator.onLine;
  if (!online.value && !account.value) {
    cancel();
    enter(local);
  }
}
window.addEventListener("offline", network);
window.addEventListener("online", network);
onUnmounted(() => {
  window.removeEventListener("offline", network);
  window.removeEventListener("online", network);
});
const account = shallowRef<Account>();
const error = ref("");
const busy = ref(false);
const opening = ref(true);
const remembered = ref<SavedAccount[]>([]);
function switchAccount() {
  try {
    localStorage.removeItem(activeKey);
  } catch {
    /* unavailable in private webviews */
  }
  account.value = undefined;
  error.value = "";
  remembered.value = savedAccounts();
}
async function choose(user: SavedAccount, signOut = false) {
  opening.value = true;
  error.value = "";
  try {
    if (signOut) {
      await forget(user);
      remembered.value = savedAccounts();
    } else if (expired(user)) {
      opening.value = false;
      await signIn();
    } else enter(await restore(user, true));
  } catch (e) {
    error.value = String(e);
  } finally {
    opening.value = false;
  }
}
const local = { id: "local", name: "永久离线" };
function enter(user: Account) {
  if (user.id !== "local" && !navigator.onLine) user = local;
  if (
    account.value?.id !== user.id &&
    location.hash &&
    (account.value || localStorage.getItem(activeKey) !== user.id)
  )
    history.replaceState(
      {},
      "",
      location.pathname + location.search + "#inbox",
    );
  account.value = user;
  try {
    if (user.warning) localStorage.removeItem(activeKey);
    else localStorage.setItem(activeKey, user.id);
  } catch {
    user.warning = "无法记录上次使用的账号。";
  }
}
async function startup() {
  try {
    remembered.value = savedAccounts();
    const id = localStorage.getItem(activeKey);
    if (!online.value || id === local.id) enter(local);
    else if (id && isTauri()) {
      const user = remembered.value.find((a) => a.id === id);
      if (user?.offlineOnly) enter(local);
      else if (user) enter(await restore(user));
    }
  } catch (e) {
    error.value = String(e);
  } finally {
    opening.value = false;
  }
}
void startup();
let controller: AbortController | undefined;
async function signIn() {
  if (!isTauri()) {
    error.value = "请在桌面客户端中使用微软登录。";
    return;
  }
  const pending = new AbortController();
  controller = pending;
  busy.value = true;
  error.value = "";
  try {
    const client = await invoke<string | null>("microsoft_client_id").catch(
      () => null,
    );
    if (pending.signal.aborted) return;
    if (!client)
      throw new Error(
        "此设备暂时无法使用 Microsoft 登录。你仍可使用本机工作区。",
      );
    const user = await login(client, pending.signal);
    if (!pending.signal.aborted) {
      enter(user);
    }
  } catch (e) {
    if (!pending.signal.aborted)
      error.value = e instanceof Error ? e.message : String(e);
  } finally {
    if (controller === pending) {
      busy.value = false;
    }
  }
}
function cancel() {
  controller?.abort();
  controller = undefined;
  busy.value = false;
}
</script>
<template>
  <main v-if="opening" class="entry">正在打开上次的工作区…</main>
  <WorkspaceView
    v-else-if="account"
    :key="account.id"
    :account="account"
    @switch-account="switchAccount"
    @offline-workspace="enter(local)"
  />
  <main v-else class="entry">
    <section>
      <CheckCheck :size="36" />
      <h1>myTodo</h1>
      <p>
        {{
          online
            ? "微软同步与永久离线使用独立的数据。"
            : "当前没有网络，只能使用永久离线模式。"
        }}
      </p>
      <template v-if="busy">
        <p>请在默认浏览器中选择 Microsoft 账号，完成后会自动返回 myTodo。</p>
        <button @click="cancel">取消</button></template
      >
      <template v-else>
        <template v-if="online"
          ><div v-for="user in remembered" :key="user.id" class="remembered">
            <button @click="choose(user)" :title="user.name">
              {{ user.name
              }}{{
                expired(user)
                  ? " · 重新登录"
                  : user.offlineOnly
                    ? " · 恢复同步"
                    : ""
              }}
            </button>

            <button
              @click="choose(user, true)"
              :aria-label="'退出登录 ' + user.name"
              title="清除此账号的登录凭据，保留本机任务"
            >
              退出登录
            </button>
          </div>
          <small v-if="remembered.length"
            >退出登录会清除登录凭据，保留本机任务。</small
          >
          <button class="primary" @click="signIn">
            使用 Microsoft 登录
          </button></template
        >
        <button @click="enter(local)">永久离线模式</button>
      </template>
      <p v-if="error" role="alert">{{ error }}</p>
    </section>
  </main>
</template>
<style scoped>
.entry {
  height: 100dvh;
  overflow: auto;
  display: grid;
  place-items: center;
  background: #f4f6fb;
  color: #243149;
}
section {
  width: min(408px, 94vw);
  padding: 34px;
  background: white;
  border: 1px solid #e1e6f1;
  border-radius: 12px;
  box-shadow: 0 12px 50px #2945720e;
}
svg {
  color: #4265b3;
}
p,
small {
  display: block;
  font-size: 14px;
  line-height: 1.7;
  margin: 14px 0;
  color: #56647d;
}
button {
  display: block;
  width: 100%;
  padding: 11px;
  margin-top: 10px;
  border: 1px solid #dbe1ed;
  border-radius: 6px;
}
.remembered {
  display: grid;
  grid-template-columns: minmax(0, 1fr) auto;
  border-top: 1px solid #e1e6f1;
  padding-bottom: 12px;
  gap: 8px;
}
.remembered button:first-child {
  font-weight: 600;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  text-align: left;
  white-space: nowrap;
}

.remembered button:last-child {
  width: auto;
  padding: 8px 4px;
  font-size: 13px;
  color: #586882;
}
button:hover {
  background: #edf3ff;
}
.primary:hover {
  background: #2d4c95;
}
.primary {
  background: #365db4;
  color: white;
}
strong {
  letter-spacing: 4px;
  font-size: 24px;
}
[role="alert"] {
  color: #ab3131;
}
</style>
