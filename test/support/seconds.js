/**
 * A limit of time for a test, in milliseconds. Such limits are there to notice work that grows
 * out of all proportion: that takes minutes then, not seconds. The shared machines of GitHub are
 * several times slower than a normal computer and sometimes pause, so the limits are wider there.
 */
export const seconds = (count) => count * 1000 * (process.env.CI ? 5 : 1);
