import type { Readable } from 'node:stream';

export interface UploadedExcelFile {
  originalname: string;
  buffer: Buffer;
}

export interface StreamedExcelFile {
  originalname: string;
  createReadStream: () => Readable;
}

export type ReconciliationExcelFile = UploadedExcelFile | StreamedExcelFile;
