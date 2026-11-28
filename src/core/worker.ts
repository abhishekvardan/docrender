// Off-main-thread parsing. Tasks are pure functions (bytes → plain data model) defined in
// src/worker/tasks.ts. With workers enabled they run in a module Worker (one shared worker,
// created on first use); otherwise — or if the Worker fails to start — they run in-thread.
import type { TaskName, TaskInput, TaskOutput } from '../worker/tasks';

let worker: Worker | undefined;
let workerBroken = false;
let seq = 0;
const pending = new Map<number, { resolve: (v: unknown) => void; reject: (e: Error) => void }>();

function getWorker(): Worker | undefined {
  if (workerBroken || typeof Worker === 'undefined') return undefined;
  if (worker) return worker;
  try {
    worker = new Worker(new URL('../worker/parse.worker.ts', import.meta.url), { type: 'module', name: 'docrender-parse' });
    worker.onmessage = (e: MessageEvent<{ id: number; ok: boolean; result?: unknown; error?: string }>) => {
      const p = pending.get(e.data.id);
      if (!p) return;
      pending.delete(e.data.id);
      e.data.ok ? p.resolve(e.data.result) : p.reject(new Error(e.data.error));
    };
    worker.onerror = (e) => {
      // A worker that cannot even load (CSP, bundler without worker support) — fall back for good.
      e.preventDefault?.();
      workerBroken = true;
      worker?.terminate(); worker = undefined;
      for (const [id, p] of pending) { pending.delete(id); p.reject(Object.assign(new Error('worker-unavailable'), { workerUnavailable: true })); }
    };
    return worker;
  } catch { workerBroken = true; return undefined; }
}

export async function runTask<N extends TaskName>(name: N, input: TaskInput<N>, opts: { workers?: boolean; transfer?: Transferable[]; signal?: AbortSignal } = {}): Promise<TaskOutput<N>> {
  const w = opts.workers === false ? undefined : getWorker();
  if (w) {
    const id = ++seq;
    try {
      return await new Promise<TaskOutput<N>>((resolve, reject) => {
        pending.set(id, { resolve: resolve as (v: unknown) => void, reject });
        opts.signal?.addEventListener('abort', () => { pending.delete(id); reject(Object.assign(new Error('Aborted'), { name: 'AbortError' })); }, { once: true });
        // Never transfer: the caller (DocumentSource) keeps its cached bytes. Structured clone of
        // a Uint8Array is a fast memcpy.
        w.postMessage({ id, name, input });
      });
    } catch (e) {
      if (!(e as { workerUnavailable?: boolean }).workerUnavailable) throw e;
    }
  }
  const { TASKS } = await import('../worker/tasks');
  return (TASKS[name] as (i: TaskInput<N>) => TaskOutput<N> | Promise<TaskOutput<N>>)(input);
}

/** For tests and hosts that want to free the worker. */
export function terminateWorkers() { worker?.terminate(); worker = undefined; }
