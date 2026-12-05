// Browser / Word taskpane entry for Pinakes: fetches the WebAssembly binary once.
import load from "pinakes/web";

let instance = null;
let pending = null;

/** Loads the Pinakes WebAssembly module once and caches the result. */
export function loadPinakes() {
  if (instance) return Promise.resolve(instance);
  // Fetch the .wasm bytes before calling `pinakes/web`'s `load(...)` so a
  // transient network failure does not permanently cache a rejected promise
  // inside `pinakes/web`.
  pending ??= fetch(new URL("pinakes_wasm_bg.wasm", location.href))
    .then((res) => {
      if (!res.ok) throw new Error(`Failed to load Pinakes WebAssembly (${res.status})`);
      return res.arrayBuffer();
    })
    .then((bytes) => load(bytes))
    .then(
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
