/** 여러 일을 동시에 n개씩만(Graph 요청 과다를 막으려고) */
export async function pool<T, R>(items: T[], n: number, fn: (x: T) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let i = 0;
  const run = async (): Promise<void> => {
    while (i < items.length) {
      const k = i++;
      out[k] = await fn(items[k]);
    }
  };
  await Promise.all(new Array(Math.max(1, Math.min(n, items.length))).fill(0).map(run));
  return out;
}
