// Node entry for Pinakes: loads the WebAssembly module synchronously from disk.
import pinakes from "pinakes";

/** Returns the Pinakes API. */
export function loadPinakes() {
  return Promise.resolve(pinakes);
}

/** Returns the synchronously loaded Pinakes API. */
export function getPinakes() {
  return pinakes;
}
