// Text a person cannot see is a known way to hide instructions meant for an AI. What is
// certainly unseen is left out and reported; what may be unseen stays and is reported.
// Colours and sizes are judged here, the same way for every format.

export const HIDDEN_NOTE = 'Some text in this file is hidden from human readers; it was left out.';
export const UNSURE_NOTE =
  'Some of the text shown here may be impossible for human readers to see in the file, for example because it is as pale as the page.';

/** Letters up to this size, in points, are only a thin line to the eye. */
export const TINY_POINTS = 1.5;

/** @typedef {[number, number, number, number]} Color red, green, blue (0-255) and opacity (0-1) */

export const WHITE = Object.freeze([255, 255, 255, 1]);
export const BLACK = Object.freeze([0, 0, 0, 1]);

const NAMES = new Map(
  (
    'aliceblue f0f8ff antiquewhite faebd7 aqua 00ffff aquamarine 7fffd4 azure f0ffff beige f5f5dc bisque ffe4c4 black 000000 ' +
    'blanchedalmond ffebcd blue 0000ff blueviolet 8a2be2 brown a52a2a burlywood deb887 cadetblue 5f9ea0 chartreuse 7fff00 ' +
    'chocolate d2691e coral ff7f50 cornflowerblue 6495ed cornsilk fff8dc crimson dc143c cyan 00ffff darkblue 00008b ' +
    'darkcyan 008b8b darkgoldenrod b8860b darkgray a9a9a9 darkgreen 006400 darkgrey a9a9a9 darkkhaki bdb76b darkmagenta 8b008b ' +
    'darkolivegreen 556b2f darkorange ff8c00 darkorchid 9932cc darkred 8b0000 darksalmon e9967a darkseagreen 8fbc8f ' +
    'darkslateblue 483d8b darkslategray 2f4f4f darkslategrey 2f4f4f darkturquoise 00ced1 darkviolet 9400d3 deeppink ff1493 ' +
    'deepskyblue 00bfff dimgray 696969 dimgrey 696969 dodgerblue 1e90ff firebrick b22222 floralwhite fffaf0 forestgreen 228b22 ' +
    'fuchsia ff00ff gainsboro dcdcdc ghostwhite f8f8ff gold ffd700 goldenrod daa520 gray 808080 green 008000 greenyellow adff2f ' +
    'grey 808080 honeydew f0fff0 hotpink ff69b4 indianred cd5c5c indigo 4b0082 ivory fffff0 khaki f0e68c lavender e6e6fa ' +
    'lavenderblush fff0f5 lawngreen 7cfc00 lemonchiffon fffacd lightblue add8e6 lightcoral f08080 lightcyan e0ffff ' +
    'lightgoldenrodyellow fafad2 lightgray d3d3d3 lightgreen 90ee90 lightgrey d3d3d3 lightpink ffb6c1 lightsalmon ffa07a ' +
    'lightseagreen 20b2aa lightskyblue 87cefa lightslategray 778899 lightslategrey 778899 lightsteelblue b0c4de ' +
    'lightyellow ffffe0 lime 00ff00 limegreen 32cd32 linen faf0e6 magenta ff00ff maroon 800000 mediumaquamarine 66cdaa ' +
    'mediumblue 0000cd mediumorchid ba55d3 mediumpurple 9370db mediumseagreen 3cb371 mediumslateblue 7b68ee ' +
    'mediumspringgreen 00fa9a mediumturquoise 48d1cc mediumvioletred c71585 midnightblue 191970 mintcream f5fffa ' +
    'mistyrose ffe4e1 moccasin ffe4b5 navajowhite ffdead navy 000080 oldlace fdf5e6 olive 808000 olivedrab 6b8e23 ' +
    'orange ffa500 orangered ff4500 orchid da70d6 palegoldenrod eee8aa palegreen 98fb98 paleturquoise afeeee ' +
    'palevioletred db7093 papayawhip ffefd5 peachpuff ffdab9 peru cd853f pink ffc0cb plum dda0dd powderblue b0e0e6 ' +
    'purple 800080 rebeccapurple 663399 red ff0000 rosybrown bc8f8f royalblue 4169e1 saddlebrown 8b4513 salmon fa8072 ' +
    'sandybrown f4a460 seagreen 2e8b57 seashell fff5ee sienna a0522d silver c0c0c0 skyblue 87ceeb slateblue 6a5acd ' +
    'slategray 708090 slategrey 708090 snow fffafa springgreen 00ff7f steelblue 4682b4 tan d2b48c teal 008080 thistle d8bfd8 ' +
    'tomato ff6347 turquoise 40e0d0 violet ee82ee wheat f5deb3 white ffffff whitesmoke f5f5f5 yellow ffff00 yellowgreen 9acd32'
  )
    .match(/\S+ \S+/g)
    .map((pair) => pair.split(' '))
);

function readHex(digits) {
  const wide = digits.length <= 4 ? [...digits].map((digit) => digit + digit).join('') : digits;
  const value = (at) => parseInt(wide.slice(at, at + 2), 16);
  return [value(0), value(2), value(4), wide.length === 8 ? value(6) / 255 : 1];
}

const clamp = (value, high) => Math.min(high, Math.max(0, value));

function fromHsl(hue, saturation, lightness) {
  const part = (offset) => {
    const k = (offset + (((hue % 360) + 360) % 360) / 30) % 12;
    return 255 * (lightness - saturation * Math.min(lightness, 1 - lightness) * Math.max(-1, Math.min(k - 3, 9 - k, 1)));
  };
  return [part(0), part(8), part(4)];
}

/**
 * A colour as CSS, HTML attributes and Office write it.
 * @returns {Color | null} null when it is not a colour, or of a kind that is not known here
 */
export function readColor(value) {
  const text = String(value ?? '').trim().toLowerCase();
  if (text.length > 100) return null;
  if (text === 'transparent') return [0, 0, 0, 0];
  if (NAMES.has(text)) return readHex(NAMES.get(text));
  const hex = /^#?([0-9a-f]{3,8})$/.exec(text)?.[1];
  if (hex) return [3, 4, 6, 8].includes(hex.length) && (hex.length > 4 || text[0] === '#') ? readHex(hex) : null;
  const call = /^(rgb|hsl)a?\(([^()]*)\)$/.exec(text);
  if (!call) return null;
  const parts = call[2].split(/[\s,/]+/).filter(Boolean);
  if (parts.length < 3 || parts.length > 4) return null;
  const numbers = parts.map((part) => (part === 'none' ? 0 : Number(/^([+-]?[\d.]+(?:e[+-]?\d+)?)(%|deg)?$/.exec(part)?.[1] ?? NaN)));
  if (numbers.some(Number.isNaN)) return null;
  const alpha = parts.length === 4 ? clamp(parts[3].endsWith('%') ? numbers[3] / 100 : numbers[3], 1) : 1;
  const channels =
    call[1] === 'rgb'
      ? numbers.slice(0, 3).map((number, index) => clamp(parts[index].endsWith('%') ? number * 2.55 : number, 255))
      : fromHsl(numbers[0], clamp(numbers[1] / 100, 1), clamp(numbers[2] / 100, 1));
  return [...channels, alpha];
}

/** The colour that results when a see-through colour lies on another one. */
export function blend([red, green, blue, alpha], under) {
  return [...[red, green, blue].map((value, index) => value * alpha + under[index] * (1 - alpha)), 1];
}

function luminance(color) {
  const [red, green, blue] = color.slice(0, 3).map((value) => {
    const part = value / 255;
    return part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
}

/** True when text of this colour cannot be told from its background. Very light grey on white counts. */
export function blendsIn(text, background) {
  if (text[3] <= 0.05) return true;
  const ink = blend(text, background);
  const distance = [0, 1, 2].reduce((sum, index) => sum + Math.abs(ink[index] - background[index]), 0);
  const [dark, light] = [luminance(ink), luminance(background)].sort((a, b) => a - b);
  return distance <= 60 && (light + 0.05) / (dark + 0.05) < 1.12;
}
