import { LIMITS } from './limits.js';
import { ParseError, faultPlace } from './errors.js';

/**
 * @typedef {object} ParseInput
 * @property {Buffer} bytes
 * @property {string} filename name as given by the sender, untrusted
 * @property {string} contentType declared by the sender, untrusted
 * @property {string} path address of this file for the `path` option, '' for the attachment itself
 * @property {string[]} select remaining path segments the caller asked for
 * @property {number} depth 0 for the attachment itself
 *
 * @typedef {object} Part
 * @property {string} kind for example 'pdf', 'docx', 'zip'
 * @property {string} text
 * @property {object} [meta] small plain-data facts: pages, sheets, entries
 *
 * @typedef {object} ParseOptions
 * @property {'auto'|'text'|'page_images'} [view]
 * @property {string} [pages] for example '1-5,8'
 * @property {string} [password]
 * @property {string[]} [ocrLanguages] for example ['eng']
 */

/**
 * State shared by every parser of one job: budgets, collected pictures, notes.
 */
export function createContext({
  limits = LIMITS,
  options = {},
  startedAt = Date.now(),
  prepareImage,
  parseInput,
} = {}) {
  const images = [];
  const notes = [];
  const faults = [];
  let expandedBytes = 0;
  let xmlWork = 0;
  let imageBytes = 0;

  const ctx = {
    limits,
    options: { view: 'auto', ocrLanguages: ['eng'], ...options },
    images,
    notes,
    faults,

    /** Adds one short sentence for the reader. Repeated sentences are kept once. */
    note(text) {
      if (text && notes.length < 40 && !notes.includes(text)) notes.push(text);
    },

    /** Remembers where an error came from that nobody planned for, so the log can name the line. */
    fault(error) {
      if (!(error instanceof ParseError) && faults.length < 5) faults.push(faultPlace(error));
    },

    timeLeftMs() {
      return limits.timeoutMs - (Date.now() - startedAt);
    },

    checkTime(reserveMs = 0) {
      if (ctx.timeLeftMs() <= reserveMs) {
        throw new ParseError('timeout', 'This file took too long to read, so reading was stopped.');
      }
    },

    /** Call for every chunk that comes out of a decompressor, before keeping it. */
    takeExpanded(byteCount) {
      expandedBytes += byteCount;
      if (expandedBytes > limits.maxExpandedBytes) {
        throw new ParseError(
          'too_large',
          'This file unpacks to more data than this extension is willing to open, so it was stopped.'
        );
      }
    },

    /**
     * Call while reading XML, with the number of elements and attributes. One part
     * of a file can be referred to many times, so the limit is for the whole job.
     */
    takeXmlWork(count) {
      xmlWork += count;
      if (xmlWork > limits.maxXmlWork) {
        throw new ParseError('too_large', 'This file has too many parts to be read.');
      }
    },

    /** True while another picture may still be added. Cheap check before decoding. */
    wantsImage() {
      return (
        ctx.options.view !== 'text' &&
        images.length < limits.maxImages &&
        imageBytes < limits.maxTotalImageBytes
      );
    },

    /**
     * Shrinks a picture and queues it for the model. Never throws for a bad picture.
     * @param {{ bytes?: Buffer, pixels?: object, label?: string }} picture a picture file, or pixels drawn by us
     * @returns {Promise<boolean>} whether it was added
     */
    async addImage({ bytes, pixels, label = '' }) {
      if (!ctx.wantsImage()) {
        if (ctx.options.view !== 'text') ctx.note('Some pictures were left out because the picture limit was reached.');
        return false;
      }
      let prepared;
      try {
        prepared = await prepareImage({ bytes, pixels, limits });
      } catch (error) {
        if (error instanceof ParseError && error.code === 'timeout') throw error;
        ctx.fault(error);
        ctx.note('Some pictures could not be opened and were left out.');
        return false;
      }
      if (imageBytes + prepared.data.length > limits.maxTotalImageBytes) {
        ctx.note('Some pictures were left out because the picture limit was reached.');
        return false;
      }
      if (prepared.partial) ctx.note('A picture ends in the middle; the part that is missing is grey.');
      imageBytes += prepared.data.length;
      images.push({ mimeType: prepared.mimeType, data: prepared.data, label });
      return true;
    },

    /**
     * Parses a file found inside another file. A broken inner file becomes a
     * readable part instead of failing the whole job, unless it is the very file
     * that was asked for.
     * @param {Omit<ParseInput, 'depth'|'select'> & { depth: number, select?: string[] }} input depth of the inner file
     * @param {{ askedFor?: boolean }} [how]
     * @returns {Promise<Part & { failed?: string }>}
     */
    async nested(input, { askedFor = false } = {}) {
      try {
        if (input.depth > limits.maxDepth) {
          throw new ParseError('unsupported', 'This file sits too many levels deep to be opened.');
        }
        if (input.bytes.length > limits.maxEntryBytes) {
          throw new ParseError('too_large', 'This file is too large to be opened.');
        }
        return await parseInput({ select: [], ...input }, ctx);
      } catch (error) {
        if (askedFor) throw error;
        ctx.fault(error);
        const known = error instanceof ParseError;
        return {
          kind: 'unreadable',
          text: `(Could not be read: ${known ? error.message : 'the file seems to be damaged.'})`,
          meta: {},
          failed: known ? error.code : 'corrupt',
        };
      }
    },
  };

  return ctx;
}
