// What is running at the moment, so that it can end properly when Claude goes away.

const after = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

export function createCalls() {
  const running = new Set();
  const gone = new AbortController();
  return {
    /** Cuts off every request to Microsoft at the end. */
    signal: gone.signal,

    async run(work) {
      const call = work();
      running.add(call);
      try {
        return await call;
      } finally {
        running.delete(call);
      }
    },

    /** Lets quick answers out, stops the rest, and gives it a moment to remove a half-finished draft. */
    async end() {
      await after(200);
      gone.abort();
      await Promise.race([Promise.allSettled([...running]), after(1500)]);
    },
  };
}
