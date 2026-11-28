/// <reference lib="webworker" />
import { TASKS, type TaskName } from './tasks';

self.onmessage = async (e: MessageEvent<{ id: number; name: TaskName; input: never }>) => {
  const { id, name, input } = e.data;
  try {
    const fn = TASKS[name] as (i: never) => unknown;
    if (!fn) throw new Error(`Unknown task ${name}`);
    const result = await fn(input);
    (self as unknown as Worker).postMessage({ id, ok: true, result });
  } catch (err) {
    (self as unknown as Worker).postMessage({ id, ok: false, error: (err as Error)?.message ?? String(err) });
  }
};
