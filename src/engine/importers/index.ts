import { ResumeDocument } from '../../types/document';
import { importDocxFile } from '../docx/docxImporter';
import { importPdfFile } from '../pdf/pdfImporter';
import {
  importHtmlResume,
  importLegacyDocFile,
  importPlainTextResume,
  importRtfResume,
} from './legacyAndTextImporters';

export const MAX_UPLOAD_BYTES = 20 * 1024 * 1024; // 20 MB

export const SUPPORTED_EXTENSIONS = ['.docx', '.pdf', '.doc', '.rtf', '.html', '.htm', '.txt', '.md'];

export async function importResumeFile(file: File): Promise<ResumeDocument> {
  if (file.size === 0) {
    throw new Error('The selected file is empty.');
  }
  if (file.size > MAX_UPLOAD_BYTES) {
    throw new Error(`File exceeds the 20 MB limit (${(file.size / (1024 * 1024)).toFixed(1)} MB).`);
  }

  const nameLower = file.name.toLowerCase();
  if (nameLower.endsWith('.docx')) {
    return importDocxFile(file);
  }
  if (nameLower.endsWith('.pdf')) {
    return importPdfFile(file);
  }
  if (nameLower.endsWith('.doc')) {
    return importLegacyDocFile(file);
  }
  if (nameLower.endsWith('.rtf')) {
    const text = await file.text();
    return importRtfResume(text, file.name.replace(/\.rtf$/i, ''));
  }
  if (nameLower.endsWith('.html') || nameLower.endsWith('.htm')) {
    const text = await file.text();
    return importHtmlResume(text, file.name.replace(/\.html?$/i, ''));
  }
  if (nameLower.endsWith('.txt') || nameLower.endsWith('.md')) {
    const text = await file.text();
    const baseName = file.name.replace(/\.(txt|md)$/i, '');
    return importPlainTextResume(text, baseName, 'txt');
  }

  throw new Error(
    `Unsupported file format "${file.name}". Supported formats: ${SUPPORTED_EXTENSIONS.join(', ')}.`
  );
}
