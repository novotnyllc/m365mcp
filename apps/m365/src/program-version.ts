// Qualification is specific to the build's metered interpreter binary.
export const PROGRAM_WASM_SHA256 = "c0334a6e0ec027a03b78c63688ea17630266b60d38b369dbf3d6307a41005dcb";
// Hash the actual main.js UTF-8 source supplied to the Loader, excluding its build-time wrapper.
export const PROGRAM_ENTRY_SHA256 = "3ff24401971f0814fc90057f7ba49d3d4c10ec8536ecad1a6675c82f9c8b586e";
export const PROGRAM_SEAL = PROGRAM_WASM_SHA256 + "." + PROGRAM_ENTRY_SHA256;
