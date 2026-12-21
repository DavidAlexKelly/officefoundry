/** The editors of the suite, and the file types each opens. */
export type OfficeApp = 'docs' | 'sheets' | 'slides'

/**
 * the extensions each editor opens (its File ▸ Open list), without the dot.
 * Where two editors read a type (web pages), the first listed opens it from
 * the OS, the home window or a recent list; the other opens it from its own
 * File ▸ Open.
 */
export const OPEN_EXTENSIONS: Record<OfficeApp, readonly string[]> = {
  docs: [
    'docx',
    'docm',
    'dotx',
    'dotm',
    'doc',
    'dot',
    'odt',
    'ott',
    'hwp',
    'hwpx',
    'pdf',
    'html',
    'htm',
  ],
  sheets: ['xlsx', 'xlsm', 'xltx', 'xltm', 'xls', 'csv', 'tsv', 'ods', 'ots'],
  slides: ['pptx', 'ppt', 'odp', 'otp', 'html', 'htm'],
}

/** each extension's MIME type, for the Linux desktop entry's "open with" list */
export const MIME_TYPES: Record<string, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  docm: 'application/vnd.ms-word.document.macroEnabled.12',
  dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
  dotm: 'application/vnd.ms-word.template.macroEnabled.12',
  doc: 'application/msword',
  dot: 'application/msword',
  odt: 'application/vnd.oasis.opendocument.text',
  ott: 'application/vnd.oasis.opendocument.text-template',
  hwp: 'application/x-hwp',
  hwpx: 'application/vnd.hancom.hwpx',
  pdf: 'application/pdf',
  html: 'text/html',
  htm: 'text/html',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  xltx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
  xltm: 'application/vnd.ms-excel.template.macroEnabled.12',
  xls: 'application/vnd.ms-excel',
  csv: 'text/csv',
  tsv: 'text/tab-separated-values',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  ots: 'application/vnd.oasis.opendocument.spreadsheet-template',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
  odp: 'application/vnd.oasis.opendocument.presentation',
  otp: 'application/vnd.oasis.opendocument.presentation-template',
}
