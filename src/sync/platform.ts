import { sha256 } from "@noble/hashes/sha2.js";
import { bytesToHex } from "@noble/hashes/utils.js";
import { fetch as nativeFetch } from "@tauri-apps/plugin-http";
export const request: typeof fetch = (input, init) =>
  nativeFetch(input as string | URL | Request, {
    ...init,
    maxRedirections: 0,
    connectTimeout: 15000,
  });
export const randomUUID = () => crypto.randomUUID();
export function createHash(algorithm: "sha256") {
  return {
    update(input: string | Uint8Array) {
      const bytes =
        typeof input === "string" ? new TextEncoder().encode(input) : input;
      return {
        digest(format: "hex") {
          if (algorithm !== "sha256" || format !== "hex")
            throw new Error("Invalid digest");
          return bytesToHex(sha256(bytes));
        },
      };
    },
  };
}
