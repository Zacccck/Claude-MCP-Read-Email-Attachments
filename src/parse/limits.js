// Every hard limit for reading a file lives here. Files come from strangers, so each
// number is a safety bound first and a product choice second.

const KB = 1024;
const MB = 1024 * KB;

export const LIMITS = Object.freeze({
  // Size of the attachment itself.
  maxInputBytes: 40 * MB,

  // Containers (archives, attached emails, Office files are zip containers too).
  maxDepth: 3, // zip inside an email inside a zip
  maxExpandedBytes: 250 * MB, // everything unpacked in one job, all levels together
  maxEntryBytes: 60 * MB, // one file inside a container
  maxEntriesListed: 1000,
  maxEntriesParsed: 20,
  maxEntryPreviewChars: 8_000, // per file when a whole container is summarised

  // Text.
  maxTextChars: 2_000_000,
  maxXmlWork: 6_000_000, // elements and attributes of all XML parts of a job; about 3 microseconds each
  maxSheetCells: 500_000,

  // PDF and OCR.
  maxPdfTextPages: 400,
  maxOcrPages: 10,
  ocrBudgetMs: 40_000, // some Claude apps give up on a tool after one minute
  maxOcrPixels: 12_000_000, // one rendered page

  // Pictures sent back to the model.
  maxImagePixels: 60_000_000, // decoded size of an incoming picture
  maxImageEdge: 1568,
  maxImages: 12,
  maxScanImages: 3, // pictures of scanned pages next to their OCR text
  maxPageImages: 4, // pages rendered on request
  maxImageBytes: 350 * KB,
  maxTotalImageBytes: 700 * KB,

  // The whole job.
  timeoutMs: 90_000,
  heapMb: 768,
});
