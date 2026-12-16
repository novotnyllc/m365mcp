import type { SandboxExecSession, SandboxesOperations } from "@azure/containerapps-sandbox";

const chunkBytes = 8 * 1024;
const maxInput = 384 * 1024;
const maxOutput = 8 * 1024;

// Also bound a pending SDK call when the transport has not yet noticed the abort.
// The caller must still delete the guest on its independent cleanup deadline.
export async function bounded<T>(signal: AbortSignal, task: Promise<T>): Promise<T> {
  const interrupted = Promise.withResolvers<never>();
  const stop = () => interrupted.reject(new Error());
  signal.addEventListener("abort", stop, { once: true });
  if (signal.aborted) stop();
  try {
    return await Promise.race([interrupted.promise, task]);
  } finally {
    signal.removeEventListener("abort", stop);
  }
}

async function write(session: SandboxExecSession, input: Uint8Array, signal: AbortSignal) {
  for (let offset = 0; offset < input.length; offset += chunkBytes) {
    signal.throwIfAborted();
    await session.sendInput(input.subarray(offset, offset + chunkBytes));
  }
  signal.throwIfAborted();
  await session.closeInput();
}

async function read(session: SandboxExecSession, signal: AbortSignal) {
  const frame = Buffer.alloc(maxOutput + 4);
  let used = 0;
  for (;;) {
    signal.throwIfAborted();
    const event = await session.receive();
    switch (event.type) {
      case "stdout": {
        if (!event.data.length || event.data.length > frame.length - used) throw new Error();
        frame.set(event.data, used);
        used += event.data.length;
        if (used >= 4) {
          const size = frame.readUInt32BE(0);
          if (size < 1 || size > maxOutput || used > size + 4) throw new Error();
        }
        break;
      }
      case "exitCode":
        if (event.exitCode !== 0 || used < 5 || frame.readUInt32BE(0) !== used - 4) throw new Error();
        return frame.subarray(0, used);
      // The supervisor permits zero stderr bytes. Never buffer diagnostics or provider errors.
      case "stderr":
      case "closed":
      case "error":
      default:
        throw new Error();
    }
  }
}

export async function execute(start: SandboxesOperations["startExecSession"], id: string,
  input: Uint8Array, signal: AbortSignal, deadline: number) {
  const handshakeTimeoutInMs = deadline - Date.now();
  if (handshakeTimeoutInMs < 1 || input.length < 5 || input.length > maxInput + 4 ||
      new DataView(input.buffer, input.byteOffset, 4).getUint32(0) !== input.length - 4) throw new Error();
  signal.throwIfAborted();

  const stop = new AbortController();
  const channel = AbortSignal.any([signal, stop.signal]);
  const session = await start(id, {
    command: "/runner/supervisor", user: "65532", allocateTerminal: false, enableStandardInput: true, runDetached: false,
  }, { abortSignal: channel, handshakeTimeoutInMs });
  try {
    signal.throwIfAborted();
    if (!session.sessionId?.trim()) throw new Error();
    const [output] = await bounded(signal, Promise.all([
      read(session, channel), write(session, input, channel),
    ]));
    return output;
  } catch (error) {
    stop.abort();
    throw error;
  } finally {
    await session.close();
  }
}
