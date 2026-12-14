import { BadRequestException, Logger } from '@nestjs/common';
import ExcelJS from 'exceljs';
import { Readable } from 'node:stream';
import { RefundHandlingMode } from '../../db/models/reconciliation-config.model';
import type { PartnerStatusRule } from '../../db/models/reconciliation-config.model';
import type { ReconciliationExcelFile } from '../../public/uploaded-excel-file.type';
import workbookOutputSetup from './excel-output-setup.json';

enum IgnoredStatus {
  REMOVED = '2',
  EXCLUDED = 'loại bỏ',
}

const IGNORE_STATUSES = new Set<string>(Object.values(IgnoredStatus));
const logger = new Logger('ExcelSetting');

function formatWorkbookText(
  template: string,
  values: Record<string, string | number>,
): string {
  return template.replace(/\{(\w+)\}/g, (placeholder, key: string) => {
    const value = values[key];
    return value === undefined ? placeholder : String(value);
  });
}

export interface DataRow {
  key: string;
  displayKey: string;
  price: number;
  fullValues: ExcelJS.CellValue[];
}

export interface RefundRow {
  key: string;
  fullValues: ExcelJS.CellValue[];
  mode: RefundHandlingMode;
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
  statusRules?: PartnerStatusRule[],
  ignoreStatusColumn?: string,
  ignoreFailedTransactions = false,
): Promise<DataSet> {
  if (!file.originalname.toLowerCase().endsWith('.xlsx')) {
    throw new BadRequestException(`${fileLabel} phải là file Excel .xlsx.`);
  }

  const rows: DataRow[] = [];
  const refundRows: RefundRow[] = [];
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
      let compiledStatusRules: Array<{
        columnIndexes: number[];
        values: Set<string>;
        mode: RefundHandlingMode;
      }> = [];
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
          compiledStatusRules = (statusRules ?? []).map((rule) => ({
            columnIndexes: rule.keys.map(findColumn),
            values: new Set(
              rule.values.map((status) =>
                status.trim().normalize('NFC').toLocaleLowerCase('vi-VN'),
              ),
            ),
            mode: rule.mode,
          }));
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

        const statusMode = getMatchedStatusMode(row, compiledStatusRules);
        if (statusMode === RefundHandlingMode.IGNORE) {
          continue;
        }

        if (
          handleRefundRow(
            row,
            statusMode,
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
    const hoanTien = result.addWorksheet(workbookOutputSetup.sheetNames.refund);
    hoanTien.addRow([
      workbookOutputSetup.refund.sourceHeader,
      ...refundHeaders,
    ]);

    const refundRowCount = Math.max(
      matches.refundRows.length,
      afcData.refundRows.length,
    );
    for (let index = 0; index < refundRowCount; index += 1) {
      const partnerRow = matches.refundRows[index];
      if (partnerRow) {
        hoanTien.addRow([
          workbookOutputSetup.refund.partnerSource,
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
          workbookOutputSetup.refund.afcSource,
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

  const file = result.addWorksheet(
    workbookOutputSetup.sheetNames.summary,
  );
  file.addRow([
    workbookOutputSetup.summary.headers.sequence,
    workbookOutputSetup.summary.headers.explanation,
    workbookOutputSetup.summary.headers.details,
  ]);
  const summaryRows = [
    {
      explanation: formatWorkbookText(
        workbookOutputSetup.summary.explanations.afcUnmatched,
        {
          count: afcThuDuRows.length,
          amount: matches.afcUnmatchedAmount,
        },
      ),
      details: workbookOutputSetup.sheetNames.afcUnmatched,
    },
    {
      explanation: formatWorkbookText(
        workbookOutputSetup.summary.explanations.partnerUnmatched,
        {
          count: partnerThuDuRows.length,
          amount: matches.partnerUnmatchedAmount,
        },
      ),
      details: workbookOutputSetup.sheetNames.partnerUnmatched,
    },
    {
      explanation: formatWorkbookText(
        workbookOutputSetup.summary.explanations.afcExtra,
        {
          count: afcNhieuHonDoiTacRows.length,
          amount: matches.afcExtraAmount,
        },
      ),
      details: workbookOutputSetup.sheetNames.afcExtra,
    },
    {
      explanation: formatWorkbookText(
        workbookOutputSetup.summary.explanations.partnerExtra,
        {
          count: partnerNhieuHonAfcRows.length,
          amount: matches.partnerExtraAmount,
        },
      ),
      details: workbookOutputSetup.sheetNames.partnerExtra,
    },
    {
      explanation: formatWorkbookText(
        workbookOutputSetup.summary.explanations.priceDifference,
        { count: priceDifferenceRows.length },
      ),
      details: workbookOutputSetup.sheetNames.priceDifference,
    },
  ];
  summaryRows.forEach((row, index) => {
    file.addRow([index + 1, row.explanation, row.details]);
  });
  if (pairRefunds) {
    const refundCount = matches.refundRows.filter(
      (row) => row.mode === RefundHandlingMode.PAIR,
    ).length;
    const refundAmount = matches.pairedRefundAmount.toLocaleString('vi-VN');
    const refundTransaction =
      refundCount === 1
        ? workbookOutputSetup.summary.refundTransactionSingular
        : workbookOutputSetup.summary.refundTransactionPlural;
    file.addRow([
      summaryRows.length + 1,
      formatWorkbookText(
        workbookOutputSetup.summary.explanations.pairedRefund,
        {
          count: refundCount,
          amount: refundAmount,
          partnerName,
          refundTransaction,
        },
      ),
      workbookOutputSetup.sheetNames.refund,
    ]);
  }

  const giaLech =
    priceDifferenceRows.length > 0
      ? result.addWorksheet(workbookOutputSetup.sheetNames.priceDifference)
      : undefined;
  if (giaLech) {
    giaLech.addRow([
      workbookOutputSetup.priceDifference.headers.key,
      workbookOutputSetup.priceDifference.headers.partnerPrice,
      workbookOutputSetup.priceDifference.headers.afcPrice,
      workbookOutputSetup.priceDifference.headers.difference,
      ...partnerData.fullHeaders.map(
        (header) =>
          `${workbookOutputSetup.priceDifference.partnerHeaderPrefix}${header}`,
      ),
      ...afcData.fullHeaders.map(
        (header) =>
          `${workbookOutputSetup.priceDifference.afcHeaderPrefix}${header}`,
      ),
    ]);
  }

  const afcThuDu =
    afcThuDuRows.length > 0
      ? result.addWorksheet(workbookOutputSetup.sheetNames.afcUnmatched)
      : undefined;
  afcThuDu?.addRow(afcData.fullHeaders);
  const doiTacThuDu =
    partnerThuDuRows.length > 0
      ? result.addWorksheet(workbookOutputSetup.sheetNames.partnerUnmatched)
      : undefined;
  doiTacThuDu?.addRow(partnerData.fullHeaders);
  const afcNhieuHonDoiTac =
    afcNhieuHonDoiTacRows.length > 0
      ? result.addWorksheet(workbookOutputSetup.sheetNames.afcExtra)
      : undefined;
  afcNhieuHonDoiTac?.addRow(afcData.fullHeaders);
  const doiTacNhieuHonAfc =
    partnerNhieuHonAfcRows.length > 0
      ? result.addWorksheet(workbookOutputSetup.sheetNames.partnerExtra)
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

function getMatchedStatusMode(
  row: ExcelJS.Row,
  rules: Array<{
    columnIndexes: number[];
    values: Set<string>;
    mode: RefundHandlingMode;
  }>,
): RefundHandlingMode | undefined {
  const matchingModes = new Set<RefundHandlingMode>();
  for (const rule of rules) {
    if (
      rule.columnIndexes.some((columnIndex) =>
        rule.values.has(
          row
            .getCell(columnIndex)
            .text.trim()
            .normalize('NFC')
            .toLocaleLowerCase('vi-VN'),
        ),
      )
    ) {
      matchingModes.add(rule.mode);
    }
  }

  if (matchingModes.has(RefundHandlingMode.IGNORE)) {
    return RefundHandlingMode.IGNORE;
  }
  if (matchingModes.size > 1) {
    throw new BadRequestException(
      'Một dòng dữ liệu khớp nhiều mode xử lý trạng thái khác nhau.',
    );
  }
  return Array.from(matchingModes)[0];
}

function handleRefundRow(
  row: ExcelJS.Row,
  mode: RefundHandlingMode | undefined,
  keyColumnIndex: number,
  fullHeaderCount: number,
  refundRows: RefundRow[],
): boolean {
  if (!mode) {
    return false;
  }

  if (mode === RefundHandlingMode.IGNORE) {
    return true;
  }

  const keyCell = row.getCell(keyColumnIndex);
  const displayKey = readKeyAsString(keyCell.value, keyCell.text);
  refundRows.push({
    key: displayKey.toLocaleLowerCase('vi-VN'),
    fullValues: Array.from(
      { length: fullHeaderCount },
      (_, index) => row.getCell(index + 1).value,
    ),
    mode,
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
