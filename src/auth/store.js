import { existsSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

// Two small files in the data folder: the sign-in itself, in the format of Microsoft's
// library, and a note of how and as whom the person signed in. Several programs can run
// at the same time (Claude Desktop, Claude Code), so nothing is kept only in memory.

const isJson = (text) => {
  try {
    return Boolean(JSON.parse(text));
  } catch {
    return false;
  }
};

/** Replaces a file in one step, so another program never reads half of it. */
function writeWhole(file, text) {
  const draft = `${file}.${process.pid}.tmp`;
  writeFileSync(draft, text, { mode: 0o600 });
  for (let attempt = 0; attempt < 5; attempt += 1) {
    try {
      renameSync(draft, file);
      return;
    } catch {
      // Windows refuses while another program has the file open for a moment
    }
  }
  rmSync(draft, { force: true });
  writeFileSync(file, text, { mode: 0o600 });
}

export function createStore(folder) {
  const cacheFile = join(folder, 'msal-cache.json');
  const noteFile = join(folder, 'sign-in.json');

  const read = (file) => {
    try {
      const text = readFileSync(file, 'utf8');
      return isJson(text) ? text : '';
    } catch {
      return '';
    }
  };

  return {
    hasCache: () => existsSync(cacheFile),

    /** Lets Microsoft's library read and write the sign-in. */
    cachePlugin: {
      async beforeCacheAccess(context) {
        // The library adds the file to what it knows already. It has to forget that first, because
        // another program may have signed out. An empty file is loaded for the same reason.
        const known = context.tokenCache.getKVStore();
        for (const key of Object.keys(known)) delete known[key];
        context.tokenCache.deserialize(read(cacheFile) || '{}');
      },
      async afterCacheAccess(context) {
        if (context.cacheHasChanged) writeWhole(cacheFile, context.tokenCache.serialize());
      },
    },

    /**
     * The tenant belongs to the app ID next to it.
     * @returns {{ appId?: string, tenant?: string, method?: 'browser' | 'code', account?: string }}
     */
    note: () => JSON.parse(read(noteFile) || '{}'),
    addToNote(changes) {
      const before = JSON.parse(read(noteFile) || '{}');
      const after = { ...before, ...changes };
      if (JSON.stringify(after) !== JSON.stringify(before)) writeWhole(noteFile, JSON.stringify(after, null, 2));
    },

    forgetSignIn() {
      rmSync(cacheFile, { force: true });
      const { account, ...rest } = JSON.parse(read(noteFile) || '{}');
      if (account) writeWhole(noteFile, JSON.stringify(rest, null, 2));
    },
  };
}
