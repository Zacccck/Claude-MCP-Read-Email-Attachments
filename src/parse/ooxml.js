import { ZipIndex } from './zip.js';
import { parseXml, kids } from './xml.js';
import { ParseError } from './errors.js';

// Shared by the Office Open XML parsers: parts, relationships, pictures.

const MAX_XML_PART = 64 * 1024 * 1024;

export class OfficePackage {
  constructor(bytes, ctx) {
    this.ctx = ctx;
    this.zip = new ZipIndex(bytes, ctx);
    this.relCache = new Map();
  }

  has(name) {
    return this.zip.has(name);
  }

  /** Parsed XML of a part, or null when the part does not exist. */
  xml(name, options = {}) {
    const bytes = this.zip.read(name, Math.min(MAX_XML_PART, this.ctx.limits.maxEntryBytes));
    if (!bytes) return null;
    return parseXml(bytes, { ctx: this.ctx, ...options });
  }

  /**
   * Relationships of a part. External targets are kept as external and never followed.
   * @returns {Map<string, { type: string, target: string | null, external: boolean }>}
   */
  rels(partName) {
    if (this.relCache.has(partName)) return this.relCache.get(partName);
    const slash = partName.lastIndexOf('/');
    const dir = slash >= 0 ? partName.slice(0, slash + 1) : '';
    const relsName = dir + '_rels/' + partName.slice(slash + 1) + '.rels';
    const map = new Map();
    let root = null;
    try {
      root = this.xml(relsName);
    } catch (error) {
      if (!(error instanceof ParseError) || error.code === 'timeout' || error.code === 'too_large') throw error;
    }
    for (const rel of kids(root, 'rel:Relationship')) {
      const type = String(rel.attrs.Type ?? '').split('/').pop();
      const external = String(rel.attrs.TargetMode ?? '').toLowerCase() === 'external';
      map.set(rel.attrs.Id, {
        type,
        external,
        target: external ? null : resolvePart(dir, rel.attrs.Target ?? ''),
      });
    }
    this.relCache.set(partName, map);
    return map;
  }

  /** Target of the first relationship of a given type. */
  relOfType(partName, type) {
    for (const rel of this.rels(partName).values()) {
      if (rel.type === type && rel.target) return rel.target;
    }
    return null;
  }

  /** Main part from the package relationships, with a fallback name. */
  mainPart(fallback) {
    const target = this.relOfType('', 'officeDocument');
    return target && this.has(target) ? target : fallback;
  }

  /** A picture part as a lazy candidate for media.sendPictures. */
  picture(target, label) {
    const entry = target ? this.zip.get(target) : null;
    if (!entry) return null;
    return {
      key: target.toLowerCase(),
      size: entry.size,
      name: target,
      label,
      load: () => this.zip.read(target, 20 * 1024 * 1024),
    };
  }
}

/** Resolves a relationship target against the folder of its source part. */
export function resolvePart(dir, target) {
  let value = String(target).replace(/\\/g, '/');
  try {
    value = decodeURIComponent(value);
  } catch {
    // keep as is
  }
  if (/^[a-z][a-z0-9+.-]*:/i.test(value)) return null; // a URL, never followed
  const parts = value.startsWith('/') ? [] : dir.split('/').filter(Boolean);
  for (const segment of value.split('/')) {
    if (!segment || segment === '.') continue;
    if (segment === '..') parts.pop();
    else parts.push(segment);
  }
  return parts.join('/');
}
