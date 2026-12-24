import { BLACK, WHITE, blend, blendsIn, readColor, TINY_POINTS } from './visible.js';

// The part of CSS that decides whether a person can see a text: which rules apply on a
// computer screen in light mode, which elements they match, and what the result hides.
// Styles loaded from elsewhere are not fetched, so what they do is not known here.

const SCREEN = { width: 1024, height: 768 };
const MAX_RULES = 20_000;
const MAX_STEPS = 4_000_000; // of matching selectors, for the whole page
const FAR = 999; // pixels; moved this far, a text is off the screen

// ---- values ----

const UNIT_PX = { px: 1, pt: 4 / 3, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, q: 96 / 101.6, vw: 10.24, vh: 7.68, vmin: 7.68, vmax: 10.24 };
const FONT_WORDS = { 'xx-small': 9, 'x-small': 10, small: 13, medium: 16, large: 18, 'x-large': 24, 'xx-large': 32, 'xxx-large': 48 };

/** A length in pixels, or null when it depends on something not known here. */
function lengthPx(value, fontPx = 16) {
  const match = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)([a-z]*)$/.exec(String(value ?? '').trim());
  if (!match) return null;
  const number = Number(match[1]);
  if (!match[2] || number === 0) return number;
  if (match[2] === 'em') return number * fontPx;
  if (match[2] === 'rem') return number * 16;
  if (match[2] === 'ex' || match[2] === 'ch') return number * fontPx * 0.5;
  return UNIT_PX[match[2]] === undefined ? null : number * UNIT_PX[match[2]];
}

function fraction(value) {
  const match = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)(%?)$/.exec(String(value ?? '').trim());
  return match ? Number(match[1]) / (match[2] ? 100 : 1) : null;
}

/** Splits at a character, but not inside quotes or brackets. */
function splitAt(text, separator) {
  const out = [];
  let depth = 0;
  let quote = '';
  let from = 0;
  for (let at = 0; at < text.length; at += 1) {
    const char = text[at];
    if (char === '\\') at += 1;
    else if (quote) {
      if (char === quote || char === '\n') quote = '';
    } else if (char === '"' || char === "'") quote = char;
    else if (char === '(' || char === '[') depth += 1;
    else if (char === ')' || char === ']') depth = Math.max(0, depth - 1);
    else if (depth === 0 && (separator === ' ' ? /\s/.test(char) : char === separator)) {
      out.push(text.slice(from, at));
      from = at + 1;
    }
  }
  out.push(text.slice(from));
  return out;
}

const words = (value) => splitAt(value, ' ').filter(Boolean);

function unescapeCss(text) {
  if (!text.includes('\\')) return text;
  return text.replace(/\\(?:([0-9a-f]{1,6})[ \t\r\n\f]?|([^\r\n\f]))/gi, (_, hex, char) => {
    if (!hex) return char;
    const code = parseInt(hex, 16);
    return code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff) ? String.fromCodePoint(code) : '�';
  });
}

function withoutComments(css) {
  let out = '';
  let at = 0;
  while (at < css.length) {
    const start = css.indexOf('/*', at);
    if (start < 0) return out + css.slice(at);
    out += css.slice(at, start);
    const end = css.indexOf('*/', start + 2);
    if (end < 0) return out;
    at = end + 2;
  }
  return out;
}

// ---- declarations ----

const GLOBAL = /^(inherit|initial|unset|revert|revert-layer)$/;
const isColor = (value) => value === 'currentcolor' || readColor(value) !== null || /^[a-z-]+\(/.test(value);
const isLength = (value) => lengthPx(value) !== null || fraction(value) !== null || /^(auto|none|normal|[a-z-]+-content)$/.test(value) || /^[a-z-]+\(/.test(value);
const oneOf = (...allowed) => (value) => allowed.includes(value);

// A browser ignores a value it does not know, and the one before it stays in force. So the
// properties that hide text are checked; for the others any value is taken.
const VALID = {
  display: (value) => /^(none|contents|(inline-|block |inline )?(block|flex|grid|table|flow|flow-root)|inline|list-item|run-in|table-[a-z-]+|ruby[a-z-]*|-(webkit|moz|ms)-[a-z-]+)$/.test(value),
  visibility: oneOf('visible', 'hidden', 'collapse'),
  opacity: (value) => fraction(value) !== null || value.includes('('),
  color: isColor,
  'background-color': isColor,
  '-webkit-text-fill-color': isColor,
  'font-size': (value) => isLength(value) || FONT_WORDS[value] !== undefined || /^(smaller|larger)$/.test(value),
  position: oneOf('static', 'relative', 'absolute', 'fixed', 'sticky', '-webkit-sticky'),
  'overflow-x': oneOf('visible', 'hidden', 'clip', 'scroll', 'auto'),
  'overflow-y': oneOf('visible', 'hidden', 'clip', 'scroll', 'auto'),
  ...Object.fromEntries(
    ['width', 'height', 'max-width', 'max-height', 'line-height', 'left', 'top', 'right', 'bottom', 'margin-left', 'margin-top', 'text-indent'].map((name) => [name, isLength])
  ),
};
const OTHERS = new Set([
  'background-image', 'background-clip', 'transform', 'scale', 'translate', 'zoom', 'clip', 'clip-path', 'mso-hide', 'filter',
  'content-visibility', 'text-shadow',
]);
const ALIAS = {
  '-webkit-background-clip': 'background-clip', '-webkit-transform': 'transform', '-ms-transform': 'transform',
  '-webkit-clip-path': 'clip-path', '-webkit-filter': 'filter',
};

/** Whether a single property matters here and a browser would take this value. */
function counts(name, value) {
  if (!value) return false;
  return VALID[name] ? VALID[name](value) || GLOBAL.test(value) : OTHERS.has(name);
}

/** One declaration as the single properties it stands for. */
function expand(name, value) {
  if (name === 'background') {
    const parts = words(value);
    const picture = parts.some((part) => /^(url|image|image-set|cross-fade|element|[a-z-]*gradient)\(/.test(part));
    const color = parts.find((part) => isColor(part) && !/^[a-z-]*(url|image|gradient)/.test(part));
    return [['background-color', color ?? 'transparent'], ['background-image', picture ? 'picture' : 'none'], ['background-clip', parts.includes('text') ? 'text' : 'border-box']];
  }
  if (name === 'font') {
    // The size may carry a line height, as in 12px/1.5. A bare 400 or 700 is the weight.
    const isSize = (part) => (lengthPx(part) !== null && !/^\d00$/.test(part)) || /%$/.test(part) || FONT_WORDS[part] !== undefined;
    const size = words(value).map((part) => part.split('/')[0]).find(isSize);
    return size === undefined ? [] : [['font-size', size]];
  }
  if (name === 'overflow') {
    const [x, y = x] = words(value);
    return [['overflow-x', x ?? ''], ['overflow-y', y ?? '']];
  }
  if (name === 'margin' || name === 'inset') {
    const [top, right = top, bottom = top, left = right] = words(value);
    return name === 'margin' ? [['margin-top', top], ['margin-left', left]] : [['top', top], ['right', right], ['bottom', bottom], ['left', left]];
  }
  return [[ALIAS[name] ?? name, value]];
}

/**
 * The declarations that can matter for seeing a text.
 * @returns {Map<string, { value: string, important: boolean }>}
 */
export function readDeclarations(css) {
  const found = new Map();
  for (const part of splitAt(withoutComments(String(css)), ';')) {
    const colon = part.indexOf(':');
    if (colon < 0) continue;
    const name = unescapeCss(part.slice(0, colon)).trim().toLowerCase();
    let value = unescapeCss(part.slice(colon + 1, colon + 2000)).replace(/\s+/g, ' ').trim().toLowerCase();
    const important = /! ?important$/.test(value);
    if (important) value = value.replace(/ ?! ?important$/, '');
    if (!value) continue;
    const add = (key, single) => {
      if (found.get(key)?.important && !important) return;
      found.set(key, { value: single, important });
    };
    if (name.startsWith('--')) {
      add(name, value);
      continue;
    }
    if (value.includes('var(')) add(name, value); // looked at once the variables are known
    else for (const [key, single] of expand(name, value)) if (counts(key, single)) add(key, single);
  }
  return found;
}

// ---- rules ----

/** true, false, or null when it cannot be known */
function mediaFeature(text) {
  const size = /^\( ?(min|max)-(?:device-)?(width|height) ?: ?([\d.]+[a-z]*) ?\)$/.exec(text);
  if (size) {
    const limit = lengthPx(size[3]);
    return limit === null ? null : size[1] === 'min' ? SCREEN[size[2]] >= limit : SCREEN[size[2]] <= limit;
  }
  const range = /^\( ?(width|height) ?([<>]=?) ?([\d.]+[a-z]*) ?\)$/.exec(text);
  if (range) {
    const limit = lengthPx(range[3]);
    return limit === null ? null : range[2].startsWith('<') ? SCREEN[range[1]] <= limit : SCREEN[range[1]] >= limit;
  }
  const word = /^\( ?([a-z-]+) ?: ?([a-z0-9./-]+) ?\)$/.exec(text);
  if (!word) return null;
  if (word[1] === 'prefers-color-scheme') return word[2] === 'light';
  if (word[1] === 'orientation') return word[2] === 'landscape';
  if (/^(any-)?hover$/.test(word[1])) return word[2] === 'hover';
  if (/^(any-)?pointer$/.test(word[1])) return word[2] === 'fine';
  if (word[1] === '-webkit-min-device-pixel-ratio') return Number(word[2]) <= 1 ? true : null;
  return null;
}

export function mediaApplies(query) {
  let result = false;
  for (const one of String(query).toLowerCase().replace(/\s+/g, ' ').slice(0, 2000).split(',')) {
    const text = one.trim();
    const negated = text.startsWith('not ');
    let applies = true;
    for (const piece of text.replace(/^(not|only) /, '').split(/ and(?= |\()/)) {
      const term = piece.trim();
      // A word other than these two is paper, speech, or nothing that exists.
      const value = term === '' || term === 'all' || term === 'screen' ? true : /^[a-z-]+$/.test(term) ? false : mediaFeature(term);
      if (value === false) applies = false;
      else if (value === null && applies) applies = null;
    }
    if (negated && applies !== null) applies = !applies;
    if (applies === true) return true;
    if (applies === null) result = null;
  }
  return result;
}

/** Rules of one style sheet. `applies` is null when it cannot be known whether a rule is in force. */
function readRules(css) {
  const text = withoutComments(String(css)).replaceAll('<!--', ' ').replaceAll('-->', ' ');
  const rules = [];
  const open = [{ kind: 'group', applies: true }];
  let from = 0;
  let quote = '';
  const close = (at) => {
    const block = open.length > 1 ? open.pop() : null;
    if (block?.kind === 'rule') {
      rules.push({ selectors: block.selectors, declarations: readDeclarations(block.text + text.slice(from, at)), applies: block.applies });
    }
  };
  for (let at = 0; at < text.length && rules.length < MAX_RULES; at += 1) {
    const char = text[at];
    if (char === '\\') at += 1;
    else if (quote) {
      if (char === quote || char === '\n') quote = '';
    } else if (char === '"' || char === "'") quote = char;
    else if (char === ';' && open[open.length - 1].kind === 'group') from = at + 1;
    else if (char === '}') {
      close(at);
      from = at + 1;
    } else if (char === '{') {
      const around = open[open.length - 1];
      let prelude = text.slice(from, at);
      let applies = around.applies;
      if (around.kind === 'rule') {
        // A rule inside a rule: what it applies to depends on the outer one.
        const cut = prelude.lastIndexOf(';') + 1;
        around.text += prelude.slice(0, cut);
        prelude = prelude.slice(cut);
        if (applies) applies = null;
      }
      const rule = /^\s*@([\w-]+)([\s\S]*)$/.exec(prelude);
      from = at + 1;
      if (around.kind === 'skip') open.push({ kind: 'skip' });
      else if (!rule) open.push({ kind: 'rule', selectors: prelude, text: '', applies });
      else {
        const name = rule[1].toLowerCase();
        const grouping = { media: () => mediaApplies(rule[2]), layer: () => true, supports: () => null, container: () => null, scope: () => null }[name];
        const inner = grouping ? grouping() : null;
        const both = applies === false || inner === false ? false : applies === null ? null : inner;
        if (!grouping) open.push({ kind: 'skip' });
        else if (around.kind === 'rule') open.push({ kind: 'rule', selectors: around.selectors, text: '', applies: both });
        else open.push({ kind: 'group', applies: both });
      }
    }
  }
  while (open.length > 1) {
    close(text.length);
    from = text.length;
  }
  return rules;
}

// ---- selectors ----

const NAME = String.raw`(?:[\w-]|[^\x00-\x7f]|\\[0-9a-fA-F]{1,6}\s?|\\[^\n])+`;
const PIECE = new RegExp(String.raw`(\*|${NAME})|\.(${NAME})|#(${NAME})|\[([^\]]*)\]|(::?)(${NAME})(\()?`, 'y');
const ATTRIBUTE = new RegExp(String.raw`^\s*(${NAME})\s*(?:([~|^$*]?=)\s*(?:"([^"]*)"|'([^']*)'|([^\s"']+))\s*[is]?\s*)?$`);
const NOT_AT_REST = /^(before|after|first-line|first-letter|hover|focus|active|visited|target|focus-within|focus-visible|checked|disabled|placeholder-shown|invalid|fullscreen|open|selection)$/;
const NEVER = Symbol('never');

/**
 * @returns {null | typeof NEVER | { parts: object[], weight: number, maybe: boolean }}
 *   null: not understood. NEVER: about a part of an element, or a state such as hover.
 *   maybe: there is a condition that is not checked here, such as :nth-child(2).
 */
function readSelector(raw) {
  const text = raw.trim();
  if (!text || text.length > 1000) return null;
  const parts = [];
  let current = null;
  let tie = '';
  let weight = 0;
  let maybe = false;
  let at = 0;
  while (at < text.length) {
    if (/[\s>+~]/.test(text[at])) {
      const from = at;
      while (at < text.length && /[\s>+~]/.test(text[at])) at += 1;
      const sign = text.slice(from, at).trim();
      if (!current || sign.length > 1 || at >= text.length) return null;
      current = null;
      tie = sign || ' ';
      continue;
    }
    PIECE.lastIndex = at;
    const match = PIECE.exec(text);
    if (!match) return null;
    if (!current) parts.push((current = { tie, tag: '', ids: [], classes: [], attributes: [] }));
    at = PIECE.lastIndex;
    const [, tag, className, id, attribute, colons, pseudo, call] = match;
    if (tag) {
      current.tag = tag === '*' ? '' : unescapeCss(tag).toLowerCase();
      weight += tag === '*' ? 0 : 1;
    } else if (id) {
      current.ids.push(unescapeCss(id).toLowerCase());
      weight += 10_000;
    } else if (className) {
      current.classes.push(unescapeCss(className).toLowerCase());
      weight += 100;
    } else if (attribute !== undefined) {
      const found = ATTRIBUTE.exec(attribute);
      if (!found) return null;
      const value = unescapeCss(found[3] ?? found[4] ?? found[5] ?? '').toLowerCase();
      current.attributes.push({ name: unescapeCss(found[1]).toLowerCase(), how: found[2] ?? '', value });
      weight += 100;
    } else {
      const name = pseudo.toLowerCase();
      if (colons === '::' || NOT_AT_REST.test(name)) return NEVER;
      if (name === 'root') current.tag = 'html';
      else if (name === 'link' || name === 'any-link') current.attributes.push({ name: 'href', how: '', value: '' });
      else maybe = true;
      weight += 100;
      if (call) {
        let depth = 1;
        while (at < text.length && depth) {
          if (text[at] === '(') depth += 1;
          else if (text[at] === ')') depth -= 1;
          at += 1;
        }
      }
    }
  }
  return current ? { parts, weight, maybe } : null;
}

const parentElement = (node) => (node.parent && node.parent.type !== 'root' ? node.parent : null);

function previousElement(node) {
  let other = node.prev;
  while (other && !other.name) other = other.prev;
  return other ?? null;
}

const classesOf = (element) => String(element.attribs?.class ?? '').toLowerCase().split(/\s+/).filter(Boolean);

function fits(part, element, count) {
  count();
  if (part.tag && part.tag !== element.name) return false;
  const attrs = element.attribs ?? {};
  if (part.ids.some((id) => id !== String(attrs.id ?? '').toLowerCase())) return false;
  if (part.classes.length) {
    const own = classesOf(element);
    if (!part.classes.every((name) => own.includes(name))) return false;
  }
  return part.attributes.every(({ name, how, value }) => {
    if (attrs[name] === undefined) return false;
    if (!how) return true;
    const own = String(attrs[name]).toLowerCase();
    if (how === '=') return own === value;
    if (how === '~=') return own.split(/\s+/).includes(value);
    if (how === '|=') return own === value || own.startsWith(value + '-');
    if (!value) return false;
    return how === '^=' ? own.startsWith(value) : how === '$=' ? own.endsWith(value) : own.includes(value);
  });
}

function matches({ parts }, element, count) {
  const test = (index, node) => {
    if (!fits(parts[index], node, count)) return false;
    if (index === 0) return true;
    const { tie } = parts[index];
    const step = tie === ' ' || tie === '>' ? parentElement : previousElement;
    for (let other = step(node); other; other = step(other)) {
      count();
      if (test(index - 1, other)) return true;
      if (tie === '>' || tie === '+') return false;
    }
    return false;
  };
  return test(parts.length - 1, element);
}

// ---- what a person sees ----

/**
 * @typedef {object} Look how the text directly inside an element appears
 * @property {boolean} gone neither the element nor anything in it is shown
 * @property {boolean} maybe a rule that could not be checked may hide it
 * @property {import('./visible.js').Color | null} color null: not known
 * @property {boolean} outlined a shadow, or a picture behind the letters, shows them whatever their colour
 * @property {import('./visible.js').Color | null} background null: a picture, or not known
 * @property {boolean} sure the background is really what lies behind the text
 */
const PLAIN = Object.freeze({
  gone: false, maybe: false, visibility: 'visible', fontPx: 16, color: BLACK, outlined: false, background: WHITE, sure: true, opacity: 1, indent: 0, vars: null,
});

const tiny = (px) => px * 0.75 <= TINY_POINTS;

function resolveVars(value, vars) {
  let out = value;
  for (let round = 0; round < 8 && out.includes('var('); round += 1) {
    out = out.replace(/var\( ?(--[^\s,()]+) ?(?:, ?([^()]*))?\)/g, (_, name, fallback) => vars?.get(name) ?? fallback ?? '');
    if (out.length > 2000) return '';
  }
  return out.trim();
}

/** Whether a transform leaves nothing to see. */
function transformedAway(value, fontPx) {
  for (const [, name, inner] of value.matchAll(/([a-z0-9]+)\(([^()]*)\)/g)) {
    const numbers = inner.split(/[\s,]+/).filter(Boolean);
    if (/^scale(x|y|3d)?$/.test(name) && numbers.slice(0, 2).some((one) => Math.abs(fraction(one) ?? 1) <= 0.05)) return true;
    if (/^translate(x|y|3d)?$/.test(name) && numbers.slice(0, 2).some((one) => Math.abs(lengthPx(one, fontPx) ?? 0) >= FAR)) return true;
    if (/^rotate[xy]$/.test(name) && /^-?(90|270)deg$/.test(numbers[0] ?? '')) return true;
    if (name === 'matrix' && Number(numbers[0]) === 0 && Number(numbers[1]) === 0) return true;
  }
  return false;
}

function clippedAway(value) {
  const call = /^([a-z]+)\(([^()]*)\)/.exec(value);
  if (!call) return false;
  const parts = call[2].split(/[\s,]+/).filter(Boolean);
  if (call[1] === 'rect') {
    const [top, right, bottom, left] = parts.map((part) => (part === 'auto' ? NaN : lengthPx(part) ?? NaN));
    return right - left <= 1 || bottom - top <= 1;
  }
  if (call[1] === 'inset') return parts.some((part) => /%$/.test(part) && (fraction(part) ?? 0) >= 0.5);
  if (call[1] === 'circle' || call[1] === 'ellipse') return parts.length > 0 && (lengthPx(parts[0]) === 0 || fraction(parts[0]) === 0);
  if (call[1] === 'polygon') return new Set(call[2].split(',').map((point) => point.trim().replace(/\s+/g, ' '))).size <= 2;
  return false;
}

/** @param {Map<string, string>} declared @param {Look} parent @returns {Look} */
function lookFrom(declared, parent, name) {
  const look = { ...parent };
  const own = [...declared].filter(([key]) => key.startsWith('--'));
  if (own.length) look.vars = new Map([...(parent.vars ?? []), ...own]);
  const settled = new Map();
  for (const [key, value] of declared) {
    if (!value.includes('var(')) settled.set(key, value);
    else for (const [single, part] of expand(key, resolveVars(value, look.vars))) if (counts(single, part)) settled.set(single, part);
  }
  const get = (key) => {
    const value = settled.get(key);
    return value === 'revert' || value === 'unset' || value === 'revert-layer' ? undefined : value;
  };

  const size = get('font-size');
  if (size !== undefined) {
    const share = /%$/.test(size) ? fraction(size) : null;
    const px = size === 'inherit' ? parent.fontPx : size === 'initial' ? 16 : FONT_WORDS[size] ?? (share !== null ? share * parent.fontPx : lengthPx(size, parent.fontPx));
    if (px !== null) look.fontPx = size === 'smaller' ? parent.fontPx * 0.8 : size === 'larger' ? parent.fontPx * 1.2 : Math.max(0, px);
    else if (/^(calc|min|max|clamp)\(/.test(size)) look.maybe = true;
  }
  const lengthOf = (key) => lengthPx(get(key), look.fontPx);

  const visibility = get('visibility');
  if (visibility !== undefined && visibility !== 'inherit') look.visibility = visibility === 'initial' ? 'visible' : visibility;
  if (get('text-indent') !== undefined) look.indent = lengthOf('text-indent') ?? 0;

  const opacity = fraction(get('opacity') ?? '1') ?? 1;
  const faded = fraction(/(?:^|\s)opacity\( ?([\d.]+%?) ?\)/.exec(get('filter') ?? '')?.[1] ?? '1') ?? 1;
  look.opacity = parent.opacity * Math.min(1, Math.max(0, opacity)) * Math.min(1, faded);

  // Colours.
  const position = get('position') ?? 'static';
  const moved = ['left', 'top', 'right', 'bottom'].map((side) => lengthOf(side) ?? 0);
  const margins = [lengthOf('margin-left') ?? 0, lengthOf('margin-top') ?? 0];
  if (position === 'absolute' || position === 'fixed' || (position !== 'static' && moved.some(Boolean)) || margins.some((one) => one < 0)) {
    look.sure = false; // it may lie on top of something else
  }
  const paint = get('background-color');
  const picture = get('background-image');
  const color = paint === undefined || GLOBAL.test(paint) ? null : readColor(paint);
  if (color && color[3] > 0.05) {
    if (color[3] >= 0.95) Object.assign(look, { background: color, sure: true });
    else look.background = look.background ? blend(color, look.background) : null;
  } else if (paint !== undefined && !color && !GLOBAL.test(paint)) look.background = null;
  if (picture !== undefined && picture !== 'none' && !GLOBAL.test(picture)) look.background = null;
  const ink = get('-webkit-text-fill-color') ?? get('color');
  if (ink !== undefined && ink !== 'inherit' && ink !== 'currentcolor') look.color = ink === 'initial' ? BLACK : readColor(ink);
  const shadow = get('text-shadow');
  if (shadow !== undefined && shadow !== 'inherit') look.outlined = shadow !== 'none' && shadow !== 'initial';
  if (get('background-clip') === 'text' && look.background === null) look.outlined = true;

  // Gone with everything inside.
  const clipped = (axis) => /^(hidden|clip|auto|scroll)$/.test(get(`overflow-${axis}`) ?? '');
  const flat = (...keys) => keys.some((key) => {
    const px = lengthOf(key);
    return px !== null && px <= 1;
  });
  look.gone =
    parent.gone ||
    get('display') === 'none' ||
    get('content-visibility') === 'hidden' ||
    (get('mso-hide') === 'all' && name !== 'a') || // on a link it belongs to a button that Outlook draws itself
    look.opacity <= 0.05 ||
    (clipped('y') && (flat('height', 'max-height') || lengthOf('line-height') === 0)) ||
    (clipped('x') && flat('width', 'max-width')) ||
    (position !== 'static' && (moved.some((one) => one <= -FAR) || moved[0] >= FAR * 5 || moved[1] >= FAR * 50)) ||
    margins.some((one) => one <= -FAR) ||
    transformedAway(get('transform') ?? '', look.fontPx) ||
    words(get('scale') ?? '').some((one) => Math.abs(fraction(one) ?? 1) <= 0.05) ||
    words(get('translate') ?? '').some((one) => Math.abs(lengthPx(one, look.fontPx) ?? 0) >= FAR) ||
    (fraction(get('zoom') ?? '1') ?? 1) <= 0.05 ||
    (position !== 'static' && clippedAway(get('clip') ?? '')) ||
    clippedAway(get('clip-path') ?? '');
  return look;
}

/** @returns {'yes' | 'no' | 'unsure'} whether a person sees the text directly inside an element */
function seen(look) {
  if (look.gone || look.visibility !== 'visible' || tiny(look.fontPx) || look.indent <= -FAR) return 'no';
  if (look.color && !look.outlined) {
    if (look.color[3] <= 0.05) return 'no';
    if (look.background && blendsIn(look.color, look.background)) return look.sure ? 'no' : 'unsure';
  }
  return look.maybe ? 'unsure' : 'yes';
}

const isStyleLink = (node) =>
  node.name === 'link' && /\bstylesheet\b/i.test(node.attribs?.rel ?? '') && !/fonts?\b|typekit/i.test(node.attribs?.href ?? '');

/** What HTML itself says about the look, before any style. */
function plainDeclarations(element) {
  const attrs = element.attribs ?? {};
  const out = new Map();
  if (attrs.hidden !== undefined || (element.name === 'dialog' && attrs.open === undefined)) out.set('display', 'none');
  if (attrs.bgcolor) out.set('background-color', /^[0-9a-f]{6}$/i.test(attrs.bgcolor) ? '#' + attrs.bgcolor : attrs.bgcolor.trim().toLowerCase());
  if (attrs.background) out.set('background-image', 'picture');
  const color = element.name === 'font' ? attrs.color : element.name === 'body' ? attrs.text : undefined;
  if (color) out.set('color', /^[0-9a-f]{6}$/i.test(color) ? '#' + color : color.trim().toLowerCase());
  if (element.name === 'a' && attrs.href !== undefined) out.set('color', '#0000ee');
  if (element.name === 'mark') out.set('background-color', '#ffff00').set('color', '#000000');
  if (element.name === 'button') out.set('background-color', '#efefef').set('color', '#000000');
  return out;
}

/**
 * Reads the style sheets of a page and answers what a person sees.
 * @param {object} document root from htmlparser2
 */
export function readStyles(document) {
  const byKey = new Map(); // '#id', '.class', 'tag' or '*' -> rules that end in it
  let order = 0;
  let page = PLAIN;
  let unsure = false; // a rule that hides something could not be read
  let steps = 0;
  let tooMany = false;

  const hides = (declarations) =>
    seen(lookFrom(new Map([...declarations].map(([name, { value }]) => [name, value])), { ...PLAIN, color: null }, '')) === 'no';

  const addSheet = (css, applies) => {
    for (const rule of readRules(css)) {
      if (!rule.declarations.size || rule.applies === false || applies === false) continue;
      const inForce = rule.applies === true && applies === true;
      for (const raw of splitAt(rule.selectors, ',').slice(0, 500)) {
        const selector = readSelector(raw);
        if (selector === NEVER) continue;
        if (!selector) {
          if (hides(rule.declarations)) unsure = true;
          continue;
        }
        if (order >= MAX_RULES) {
          unsure = true;
          return;
        }
        const last = selector.parts[selector.parts.length - 1];
        const key = last.ids.length ? '#' + last.ids[0] : last.classes.length ? '.' + last.classes[0] : last.tag || '*';
        if (!byKey.has(key)) byKey.set(key, []);
        byKey.get(key).push({ selector, declarations: rule.declarations, sure: inForce && !selector.maybe, order: (order += 1) });
      }
    }
  };

  const textOf = (node) => (node.children ?? []).map((child) => child.data ?? '').join('');
  const stack = [document];
  while (stack.length) {
    const node = stack.pop();
    if (node.name === 'style' && /^(text\/css)?$/i.test(String(node.attribs?.type ?? '').trim())) addSheet(textOf(node), mediaApplies(node.attribs?.media ?? ''));
    else if (isStyleLink(node)) page = { ...PLAIN, sure: false };
    const children = node.children ?? [];
    for (let index = children.length - 1; index >= 0; index -= 1) stack.push(children[index]);
  }

  const count = () => {
    steps += 1;
    if (steps > MAX_STEPS) throw new RangeError('too many steps');
  };

  const compute = (element, parent) => {
    const attrs = element.attribs ?? {};
    const hits = [];
    if (byKey.size && !tooMany) {
      const keys = ['*', element.name, ...new Set(classesOf(element).map((name) => '.' + name))];
      if (attrs.id) keys.push('#' + String(attrs.id).toLowerCase());
      try {
        for (const key of keys) {
          for (const rule of byKey.get(key) ?? []) if (matches(rule.selector, element, count)) hits.push(rule);
        }
      } catch {
        tooMany = true; // the rest of the page is judged without its style sheets
      }
    }
    const inline = attrs.style ? readDeclarations(attrs.style) : null;
    const plain = plainDeclarations(element);
    if (!hits.length && !inline?.size && !plain.size) return parent;

    hits.sort((a, b) => a.selector.weight - b.selector.weight || a.order - b.order);
    const cascade = (rules) => {
      const all = [...rules.map((rule) => rule.declarations), ...(inline ? [inline] : [])];
      const out = new Map(plain);
      for (const important of [false, true]) {
        for (const declarations of all) {
          for (const [name, one] of declarations) {
            if (one.important !== important) continue;
            out.delete(name); // a shorthand and its parts count in the order they were given
            out.set(name, one.value);
          }
        }
      }
      return out;
    };
    const look = lookFrom(cascade(hits.filter((rule) => rule.sure)), parent, element.name);
    if (hits.some((rule) => !rule.sure)) {
      const other = lookFrom(cascade(hits), parent, element.name);
      if (seen(other) !== 'yes' && seen(look) === 'yes') look.maybe = true;
      if (String(other.background) !== String(look.background)) look.sure = false;
    }
    return look;
  };

  const looks = new Map();
  /** @returns {Look} */
  const look = (element) => {
    const line = [];
    let node = element;
    while (node && node.type !== 'root' && !looks.has(node)) {
      line.push(node);
      node = node.parent;
    }
    let current = node && looks.has(node) ? looks.get(node) : page;
    while (line.length) {
      const next = line.pop();
      current = compute(next, current);
      looks.set(next, current);
    }
    return current;
  };

  return {
    look,
    seen: (element) => seen(look(element)),
    /** True when some rule could not be checked, so hidden text may have stayed in. */
    get unsure() {
      return unsure || tooMany;
    },
  };
}
