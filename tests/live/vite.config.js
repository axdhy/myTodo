import vue from "@vitejs/plugin-vue";
import { defineConfig } from "vite";

// Only instrument the live test bundle. Keep the production dist untouched.
export default defineConfig({
  build: { outDir: ".e2e-local/cdp" },
  plugins: [
    {
      name: "live-guard",
      enforce: "pre",
      transform(code, id) {
        const replace = (from, to) => {
          if (!code.includes(from)) throw Error("Live guard requires review");
          return (
            'import * as live from "/tests/live/guard.js";\n' +
            code.replace(from, to)
          );
        };
        // Never let a live UI check delete a real task, even with confirmation disabled.
        if (id.endsWith("/src/views/WorkspaceView.vue")) {
          const target = "undo.value = removeTask(id) || null;";
          if (!code.includes(target)) throw Error("Review deletion guard");
          return code.replace(target, 'throw Error("Live deletion blocked");');
        }
        if (id.endsWith("/src/sync/platform.ts"))
          return replace(
            "nativeFetch(input as",
            "live.guarded(nativeFetch, input as",
          );
        if (id.endsWith("/src/composables/useWorkspace.ts"))
          return replace(
            "function autoSync() {",
            "if (microsoft) live.install(session); function autoSync() { return;",
          );
      },
    },
    vue(),
  ],
});
