import path from 'node:path';

export const OFFICE_FORMATS = Object.freeze({
  docx: { kind: 'word', application: 'Microsoft Word', saveFormat: 16, ooxml: true },
  doc: { kind: 'word', application: 'Microsoft Word', saveFormat: 0, ooxml: false },
  xlsx: { kind: 'excel', application: 'Microsoft Excel', saveFormat: 51, ooxml: true },
  pptx: { kind: 'powerpoint', application: 'Microsoft PowerPoint', saveFormat: 24, ooxml: true },
});

export const SUPPORTED_EXTENSIONS = Object.keys(OFFICE_FORMATS);

export function detectExtension(filePath) {
  if (typeof filePath !== 'string' || !filePath.trim()) return null;
  const ext = path.extname(filePath).replace(/^\./, '').toLowerCase();
  return Object.hasOwn(OFFICE_FORMATS, ext) ? ext : null;
}

export function getFormat(filePath) {
  const ext = detectExtension(filePath);
  if (!ext) return null;
  return { extension: ext, ...OFFICE_FORMATS[ext] };
}
