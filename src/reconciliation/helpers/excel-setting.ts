import { BadRequestException, Logger } from '@nestjs/common';
import ExcelJS from 'exceljs';
import { Readable } from 'node:stream';
import type { ReconciliationExcelFile } from '../../public/uploaded-excel-file.type';

enum IgnoredStatus {
  REMOVED = '2',
  EXCLUDED = 'loại bỏ',
}

const IGNORE_STATUSES = new Set<string>(Object.values(IgnoredStatus));
const logger = new Logger('ExcelSetting');

export interface DataRow {
  key: string;
  displayKey: string;
  price: number;
  fullValues: ExcelJS.CellValue[];
}

export interface RefundRow {
  key: string;
  fullValues: ExcelJS.CellValue[];
}

export interface DataSet {
  fullHeaders: string[];
  rows: DataRow[];
  refundRows: RefundRow[];
}

export interface PriceDifferenceRow {
  key: string;
  partnerRow: DataRow;
  afcRow: DataRow;
}

export interface ReconciliationMatchResult {
  refundRows: RefundRow[];
  partnerUnmatchedRows: DataRow[];
  partnerExtraRows: DataRow[];
  afcUnmatchedRows: DataRow[];
  afcExtraRows: DataRow[];
  priceDifferenceRows: PriceDifferenceRow[];
  pairedRefundAmount: number;
  partnerUnmatchedAmount: number;
  partnerExtraAmount: number;
  afcUnmatchedAmount: number;
  afcExtraAmount: number;
}

export async function readExcelRows(
  file: ReconciliationExcelFile,
  fileLabel: string,
  keyColumn: string,
  priceColumn: string,
  refundStatusColumns?: string[],
  refundStatusValues?: string[],
  ignoreStatusColumn?: string,
  ignoreFailedTransactions = false,
): Promise<DataSet> {
  if (!file.originalname.toLowerCase().endsWith('.xlsx')) {
    throw new BadRequestException(`${fileLabel} phải là file Excel .xlsx.`);
  }

  const rows: DataRow[] = [];
  const refundRows: RefundRow[] = [];
  const refundStatusSet = new Set(
    (refundStatusValues ?? []).map((status) =>
      status.trim().normalize('NFC').toLocaleLowerCase('vi-VN'),
    ),
  );
  let firstSheetFound = false;
  let headersFound = false;
  let fullHeaders: string[] = [];

  try {
    let worksheetCount = 0;
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(
      'createReadStream' in file
        ? file.createReadStream()
        : Readable.from([file.buffer]),
      {
        worksheets: 'emit',
        sharedStrings: 'cache',
        styles: 'cache',
        hyperlinks: 'ignore',
        entries: 'ignore',
      },
    );

    for await (const worksheet of reader) {
      firstSheetFound = true;
      worksheetCount++;
      if (worksheetCount > 1) {
        throw new BadRequestException(
          `File ${fileLabel} phải có đúng một sheet dữ liệu.`,
        );
      }

      let keyColumnIndex = 0;
      let priceColumnIndex = 0;
      let refundStatusColumnIndexes: number[] = [];
      let ignoreStatusColumnIndex: number | undefined;
      let fullHeaderCount = 0;

      for await (const row of worksheet) {
        if (row.number === 1) {
          const headerIndexes = new Map<string, number>();
          row.eachCell((cell, columnNumber) => {
            const normalizedHeader = normalizeHeader(cell.text);
            if (!headerIndexes.has(normalizedHeader)) {
              headerIndexes.set(normalizedHeader, columnNumber);
            }
          });
          const lastColumnNumber = headerIndexes.size
            ? Math.max(...Array.from(headerIndexes.values()))
            : 0;
          fullHeaderCount = lastColumnNumber;
          fullHeaders = Array.from(
            { length: fullHeaderCount },
            (_, index) => row.getCell(index + 1).text,
          );

          const findColumn = (headerName: string): number => {
            const columnIndex = headerIndexes.get(normalizeHeader(headerName));
            if (columnIndex === undefined) {
              throw new BadRequestException(
                `Không tìm thấy cột "${headerName}" trong dòng tiêu đề của ${fileLabel}.`,
              );
            }
            return columnIndex;
          };

          keyColumnIndex = findColumn(keyColumn);
          priceColumnIndex = findColumn(priceColumn);
          refundStatusColumnIndexes = (refundStatusColumns ?? []).map(
            findColumn,
          );
          ignoreStatusColumnIndex = ignoreStatusColumn
            ? findColumn(ignoreStatusColumn)
            : undefined;
          headersFound = true;
          continue;
        }

        if (!headersFound || !row.hasValues) {
          continue;
        }
        if (
          isIgnoredRow(
            row,
            ignoreStatusColumnIndex,
            ignoreFailedTransactions,
          )
        ) {
          continue;
        }

        if (
          handleRefundRow(
            row,
            refundStatusColumnIndexes,
            refundStatusSet,
            keyColumnIndex,
            fullHeaderCount,
            refundRows,
          )
        ) {
          continue;
        }

        rows.push(
          toDataRow(row, keyColumnIndex, priceColumnIndex, fullHeaderCount),
        );
      }
    }
  } catch (error) {
    if (error instanceof BadRequestException) {
      throw error;
    }
    logger.error(
      `Không thể đọc file ${fileLabel}: ${
        error instanceof Error ? error.message : 'Lỗi không xác định.'
      }`,
      error instanceof Error ? error.stack : undefined,
    );
    throw new BadRequestException(`Không thể đọc file ${fileLabel}.`);
  }

  if (!firstSheetFound) {
    throw new BadRequestException(`File ${fileLabel} không có sheet dữ liệu.`);
  }
  if (!headersFound) {
    throw new BadRequestException(
      `Không tìm thấy dòng tiêu đề trong file ${fileLabel}.`,
    );
  }

  return {
    fullHeaders,
    rows,
    refundRows,
  };
}

export async function writeReconciliationWorkbook(
  partnerData: DataSet,
  afcData: DataSet,
  matches: ReconciliationMatchResult,
  pairRefunds: boolean,
  partnerName: string,
  outputPath?: string,
): Promise<Buffer | void> {
  const result = new ExcelJS.Workbook();
  if (matches.refundRows.length || afcData.refundRows.length) {
    const refundHeaders = Array.from(
      new Set([...partnerData.fullHeaders, ...afcData.fullHeaders]),
    );
    const partnerHeaderIndexes = new Map(
      partnerData.fullHeaders.map((header, index) => [header, index]),
    );
    const afcHeaderIndexes = new Map(
      afcData.fullHeaders.map((header, index) => [header, index]),
    );
    const hoanTien = result.addWorksheet('Hoàn tiền');
    hoanTien.addRow(['Nguồn', ...refundHeaders]);

    const refundRowCount = Math.max(
      matches.refundRows.length,
      afcData.refundRows.length,
    );
    for (let index = 0; index < refundRowCount; index += 1) {
      const partnerRow = matches.refundRows[index];
      if (partnerRow) {
        hoanTien.addRow([
          'partnerFile',
          ...refundHeaders.map((header) => {
            const columnIndex = partnerHeaderIndexes.get(header);
            return columnIndex === undefined
              ? undefined
              : partnerRow.fullValues[columnIndex];
          }),
        ]);
      }

      const afcRow = afcData.refundRows[index];
      if (afcRow) {
        hoanTien.addRow([
          'afcFile',
          ...refundHeaders.map((header) => {
            const columnIndex = afcHeaderIndexes.get(header);
            return columnIndex === undefined
              ? undefined
              : afcRow.fullValues[columnIndex];
          }),
        ]);
      }
    }
  }

  const partnerThuDuRows = matches.partnerUnmatchedRows;
  const partnerNhieuHonAfcRows = matches.partnerExtraRows;
  const afcThuDuRows = matches.afcUnmatchedRows;
  const afcNhieuHonDoiTacRows = matches.afcExtraRows;
  const priceDifferenceRows = matches.priceDifferenceRows;

  const tongHopGiaiTrinh = result.addWorksheet('TongHopGiaiTrinh');
  tongHopGiaiTrinh.addRow([
    'STT',
    'Giải trình',
    'Chi tiết giao dịch tại',
  ]);
  tongHopGiaiTrinh.addRow([
    1,
    `AFC và Đối tác đều có giao dịch; AFC thu dư ${afcThuDuRows.length} lệnh, tổng tiền ${matches.afcUnmatchedAmount} VND`,
    'AFC thu dư',
  ]);
  tongHopGiaiTrinh.addRow([
    2,
    `Đối tác và AFC đều có giao dịch; Đối tác thu dư ${partnerThuDuRows.length} lệnh, tổng tiền ${matches.partnerUnmatchedAmount} VND`,
    'Đối tác thu dư',
  ]);
  tongHopGiaiTrinh.addRow([
    3,
    `AFC có ${afcNhieuHonDoiTacRows.length} giao dịch trị giá ${matches.afcExtraAmount} VND nhưng Đối tác không có giao dịch tương ứng`,
    'AFC nhiều hơn đối tác',
  ]);
  tongHopGiaiTrinh.addRow([
    4,
    `Đối tác có ${partnerNhieuHonAfcRows.length} giao dịch trị giá ${matches.partnerExtraAmount} VND nhưng AFC không có giao dịch tương ứng`,
    'Đối tác nhiều hơn AFC',
  ]);
  tongHopGiaiTrinh.addRow([
    5,
    `Có ${priceDifferenceRows.length} giao dịch khớp mã nhưng lệch giá`,
    'Giá lệch',
  ]);
  if (pairRefunds) {
    const refundCount = matches.refundRows.length;
    const refundAmount = matches.pairedRefundAmount.toLocaleString('vi-VN');
    const refundTransaction =
      refundCount === 1 ? 'giao dịch này' : 'các giao dịch này';
    tongHopGiaiTrinh.addRow([
      6,
      `Có ${refundCount} giao dịch trị giá ${refundAmount} VNĐ cả AFC và ${partnerName} đều hoàn tất ghi nhận giao dịch, ` +
        `nhưng ${partnerName} lại hoàn tiền cho ${refundTransaction}`,
      'Hoàn tiền',
    ]);
  }

  const giaLech =
    priceDifferenceRows.length > 0
      ? result.addWorksheet('Giá lệch')
      : undefined;
  if (giaLech) {
    giaLech.addRow([
      'Key đối soát',
      'Giá partner',
      'Giá AFC',
      'Chênh lệch (partner - AFC)',
      ...partnerData.fullHeaders.map((header) => `Partner - ${header}`),
      ...afcData.fullHeaders.map((header) => `AFC - ${header}`),
    ]);
  }

  const afcThuDu =
    afcThuDuRows.length > 0
      ? result.addWorksheet('AFC thu dư')
      : undefined;
  afcThuDu?.addRow(afcData.fullHeaders);
  const doiTacThuDu =
    partnerThuDuRows.length > 0
      ? result.addWorksheet('Đối tác thu dư')
      : undefined;
  doiTacThuDu?.addRow(partnerData.fullHeaders);
  const afcNhieuHonDoiTac =
    afcNhieuHonDoiTacRows.length > 0
      ? result.addWorksheet('AFC nhiều hơn đối tác')
      : undefined;
  afcNhieuHonDoiTac?.addRow(afcData.fullHeaders);
  const doiTacNhieuHonAfc =
    partnerNhieuHonAfcRows.length > 0
      ? result.addWorksheet('Đối tác nhiều hơn AFC')
      : undefined;
  doiTacNhieuHonAfc?.addRow(partnerData.fullHeaders);

  const outputRowCount = Math.max(
    priceDifferenceRows.length,
    afcThuDuRows.length,
    partnerThuDuRows.length,
    afcNhieuHonDoiTacRows.length,
    partnerNhieuHonAfcRows.length,
  );
  for (let index = 0; index < outputRowCount; index += 1) {
    const mismatch = priceDifferenceRows[index];
    if (mismatch && giaLech) {
      giaLech.addRow([
        mismatch.key,
        mismatch.partnerRow.price,
        mismatch.afcRow.price,
        mismatch.partnerRow.price - mismatch.afcRow.price,
        ...mismatch.partnerRow.fullValues,
        ...mismatch.afcRow.fullValues,
      ]);
    }

    const afcUnmatchedRow = afcThuDuRows[index];
    if (afcUnmatchedRow) afcThuDu?.addRow(afcUnmatchedRow.fullValues);

    const partnerUnmatchedRow = partnerThuDuRows[index];
    if (partnerUnmatchedRow) {
      doiTacThuDu?.addRow(partnerUnmatchedRow.fullValues);
    }

    const afcExtraRow = afcNhieuHonDoiTacRows[index];
    if (afcExtraRow) {
      afcNhieuHonDoiTac?.addRow(afcExtraRow.fullValues);
    }

    const partnerExtraRow = partnerNhieuHonAfcRows[index];
    if (partnerExtraRow) {
      doiTacNhieuHonAfc?.addRow(partnerExtraRow.fullValues);
    }
  }

  if (outputPath) {
    await result.xlsx.writeFile(outputPath);
    return;
  }
  return Buffer.from(await result.xlsx.writeBuffer());
}

function isIgnoredRow(
  row: ExcelJS.Row,
  statusColumnIndex: number | undefined,
  ignoreFailedTransactions: boolean,
): boolean {
  if (statusColumnIndex === undefined) {
    return false;
  }

  const status = row
    .getCell(statusColumnIndex)
    .text.trim()
    .toLocaleLowerCase('vi-VN');
  return (
    IGNORE_STATUSES.has(status) ||
    (ignoreFailedTransactions && status.includes('thất bại'))
  );
}

function isRefundRow(
  row: ExcelJS.Row,
  statusColumnIndexes: number[],
  refundStatusValues: Set<string>,
): boolean {
  return statusColumnIndexes.some((columnIndex) =>
    refundStatusValues.has(
      row
        .getCell(columnIndex)
        .text.trim()
        .normalize('NFC')
        .toLocaleLowerCase('vi-VN'),
    ),
  );
}

function handleRefundRow(
  row: ExcelJS.Row,
  statusColumnIndexes: number[],
  refundStatusValues: Set<string>,
  keyColumnIndex: number,
  fullHeaderCount: number,
  refundRows: RefundRow[],
): boolean {
  if (!isRefundRow(row, statusColumnIndexes, refundStatusValues)) {
    return false;
  }

  const keyCell = row.getCell(keyColumnIndex);
  const displayKey = readKeyAsString(keyCell.value, keyCell.text);
  refundRows.push({
    key: displayKey.toLocaleLowerCase('vi-VN'),
    fullValues: Array.from(
      { length: fullHeaderCount },
      (_, index) => row.getCell(index + 1).value,
    ),
  });
  return true;
}

function normalizeHeader(header: string): string {
  return header.trim().normalize('NFC').toLocaleLowerCase('vi-VN');
}

function toDataRow(
  row: ExcelJS.Row,
  keyColumn: number,
  priceColumn: number,
  fullHeaderCount: number,
): DataRow {
  const keyCell = row.getCell(keyColumn);
  const displayKey = readKeyAsString(keyCell.value, keyCell.text);
  const priceCell = row.getCell(priceColumn);
  return {
    key: displayKey.toLocaleLowerCase('vi-VN'),
    displayKey,
    price: parseAmount(priceCell.value, priceCell.text),
    fullValues: Array.from(
      { length: fullHeaderCount },
      (_, index) => row.getCell(index + 1).value,
    ),
  };
}

function readKeyAsString(value: ExcelJS.CellValue, text: string): string {
  if (typeof value === 'string') {
    return value.trim();
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    return numberToPlainString(value).replace(/\.0+$/, '').trim();
  }
  return text.trim();
}

function numberToPlainString(value: number): string {
  const valueText = value.toString();
  if (!/[eE]/.test(valueText)) {
    return valueText;
  }

  const [mantissa, exponentText] = valueText.toLowerCase().split('e');
  const exponent = Number(exponentText);
  const negative = mantissa.startsWith('-');
  const unsignedMantissa = negative ? mantissa.slice(1) : mantissa;
  const decimalIndex = unsignedMantissa.indexOf('.');
  const integerDigits =
    decimalIndex === -1
      ? unsignedMantissa
      : unsignedMantissa.slice(0, decimalIndex);
  const fractionDigits =
    decimalIndex === -1
      ? ''
      : unsignedMantissa.slice(decimalIndex + 1);
  const digits = integerDigits + fractionDigits;
  const shiftedDecimalIndex = integerDigits.length + exponent;
  const sign = negative ? '-' : '';

  if (shiftedDecimalIndex <= 0) {
    return `${sign}0.${'0'.repeat(-shiftedDecimalIndex)}${digits}`;
  }
  if (shiftedDecimalIndex >= digits.length) {
    return `${sign}${digits}${'0'.repeat(shiftedDecimalIndex - digits.length)}`;
  }
  return `${sign}${digits.slice(0, shiftedDecimalIndex)}.${digits.slice(shiftedDecimalIndex)}`;
}

function parseAmount(value: ExcelJS.CellValue, text: string): number {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? Math.round(value) : 0;
  }

  const normalized = text
    .trim()
    .replace(/\s+/g, '')
    .replace(/[^\d.,+-]/g, '');
  if (!normalized) {
    return 0;
  }

  const negative = normalized.startsWith('-');
  const unsignedAmount = normalized.replace(/^[+-]/, '');
  const decimalPart = /\.(\d{2})$/.exec(unsignedAmount)?.[1];
  const integerPart = decimalPart
    ? unsignedAmount.slice(0, -3)
    : unsignedAmount;
  const integerDigits = integerPart.replace(/[.,]/g, '');
  if (!/^\d+$/.test(integerDigits)) {
    return 0;
  }

  const amount = Number(
    `${negative ? '-' : ''}${integerDigits}${decimalPart ? `.${decimalPart}` : ''}`,
  );
  return Number.isFinite(amount) ? Math.round(amount) : 0;
}
