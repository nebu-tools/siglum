// Browser / Word taskpane entry for Pinakes: fetches the WebAssembly binary once.
import load from "pinakes/web";

let instance = null;
let pending = null;

/** Loads the Pinakes WebAssembly module once and caches the result. */
export function loadPinakes() {
  if (instance) return Promise.resolve(instance);
  pending ??= load(new URL("pinakes_wasm_bg.wasm", location.href)).then(
    (api) => {
      instance = api;
      return api;
    },
    (err) => {
      pending = null;
      throw err;
    },
  );
  return pending;
}

/** Returns the loaded Pinakes API if already initialised, otherwise null. */
export function getPinakes() {
  return instance;
}
