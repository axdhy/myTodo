import { JSDOM } from "jsdom";
globalThis.window = new JSDOM("").window as unknown as Window &
  typeof globalThis;
