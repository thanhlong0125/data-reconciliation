import {
  BadRequestException,
  Injectable,
  Logger,
} from '@nestjs/common';
import ExcelJS from 'exceljs';
import moment from 'moment-timezone';
import { Readable } from 'node:stream';
import { MongoLogService } from '../db/mongo-log.service';
import type {
  CutKeyConfig,
  RefundHandlingConfig,
  ReconciliationConfigDocument,
} from '../db/models/reconciliation-config.model';
import { UploadedExcelFile } from '../public/uploaded-excel-file.type';
import { B2StorageService } from './B2Storage.service';

export type UploadFileType = 'partner' | 'afc';

export interface ReconciliationColumns {
  key: string;
  time: string;
  price: string;
}

const FILE_TIMEZONE = 'Asia/Ho_Chi_Minh';
const CALENDAR_DATE_FORMAT = 'YYYY-MM-DD HH:mm:ss';
const REFUND_STATUSES = new Set(['hoàn tiền', 'hoàn trả', '0']);
const IGNORE_STATUSES = new Set(['2', 'loại bỏ']);

const ENGLISH_MONTH_NUMBERS: Record<string, string> = {
  jan: '01',
  january: '01',
  feb: '02',
  february: '02',
  mar: '03',
  march: '03',
  apr: '04',
  april: '04',
  may: '05',
  jun: '06',
  june: '06',
  jul: '07',
  july: '07',
  aug: '08',
  august: '08',
  sep: '09',
  september: '09',
  oct: '10',
  october: '10',
  nov: '11',
  november: '11',
  dec: '12',
  december: '12',
};
interface DataRow {
  rowNumber: number;
  key: string;
  displayKey: string;
  price: number;
  values: ExcelJS.CellValue[];
  fullValues: ExcelJS.CellValue[];
}

interface RefundRow {
  key: string;
  fullValues: ExcelJS.CellValue[];
}

interface DataSet {
  headers: string[];
  fullHeaders: string[];
  rows: DataRow[];
  refundRows: RefundRow[];
  dateColumn: string;
}

interface PriceDifferenceRow {
  key: string;
  partnerRow: DataRow;
  afcRow: DataRow;
}

interface ReconciliationMatchResult {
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

interface PreparedReconciliation {
  partner: DataSet;
  afc: DataSet;
  afcAddKey?: string;
  afcCutKey?: CutKeyConfig;
  partnerCutKey?: CutKeyConfig;
  pairRefunds: boolean;
  partnerName: string;
}

export interface DateRange {
  fromDate: string;
  toDate: string;
}

export interface BackgroundReconciliationResult {
  outputPromise: Promise<Buffer>;
}

@Injectable()
export class ReconciliationService {
  private readonly logger = new Logger(ReconciliationService.name);

  constructor(
    private readonly b2StorageService: B2StorageService,
    private readonly mongoLogService: MongoLogService,
  ) {}

  async storeUploadedFile(
    file: UploadedExcelFile,
    userKey?: string,
  ): Promise<{
    id: string;
    filename: string;
    key: string;
    links: string[];
    size: number;
    contentType: string;
  }> {
    const filename = file.originalname
      .replace(/\\/g, '/')
      .split('/')
      .pop()
      ?.replace(/[<>:"|?*\x00-\x1f]/g, '_')
      .replace(/[. ]+$/, '')
      .trim();
    if (!filename || !filename.toLowerCase().endsWith('.xlsx')) {
      throw new BadRequestException('Chỉ nhận file Excel .xlsx.');
    }

    const workbook = new ExcelJS.Workbook();
    try {
      const xlsxBuffer = new ArrayBuffer(file.buffer.byteLength);
      new Uint8Array(xlsxBuffer).set(file.buffer);
      await workbook.xlsx.load(xlsxBuffer);
    } catch {
      throw new BadRequestException('File Excel không hợp lệ hoặc bị lỗi.');
    }
    if (workbook.worksheets.length !== 1) {
      throw new BadRequestException(
        'File Excel phải có đúng một sheet dữ liệu.',
      );
    }
    if (workbook.worksheets[0].name !== 'data') {
      throw new BadRequestException(
        'Tên sheet của file Excel phải là "data".',
      );
    }

    // const outputDirectory = resolve(process.cwd(), 'uploads');
    // const metadataDirectory = resolve(outputDirectory, '.metadata');
    // await mkdir(metadataDirectory, { recursive: true });
    // const outputPath = resolve(outputDirectory, filename);
    // const metadataPath = resolve(metadataDirectory, `${filename}.json`);
    // await writeFile(outputPath, file.buffer, { flag: 'wx' });
    // await writeFile(metadataPath, JSON.stringify({ type, filename }), {
    //   flag: 'wx',
    // });
    const storedFile = await this.b2StorageService.uploadFile({
      originalname: filename,
      mimetype:
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      size: file.buffer.byteLength,
      buffer: file.buffer,
    });
    let id: string;
    try {
      id = await this.mongoLogService.recordUploadedFile({
        name: filename,
        links: [storedFile.url],
        status: 'uploaded',
        key: storedFile.key,
        userKey,
        size: storedFile.size,
        contentType: storedFile.contentType,
      });
    } catch (databaseError) {
      try {
        await this.b2StorageService.deleteFile(storedFile.key);
      } catch (cleanupError) {
        throw new AggregateError(
          [databaseError, cleanupError],
          'Không lưu được metadata MongoDB và không xóa được file trên B2.',
        );
      }
      throw databaseError;
    }
    return {
      id,
      filename,
      key: storedFile.key,
      links: [storedFile.url],
      size: storedFile.size,
      contentType: storedFile.contentType,
    };
  }

  getFile(id: string): Promise<{
    key: string;
    originalName: string;
    mimeType: string;
  }> {
    return this.mongoLogService.getUploadedFile(id);
  }

  getCodes(): Promise<
    Array<Pick<ReconciliationConfigDocument, 'code' | 'name'>>
  > {
    return this.mongoLogService.getReconciliationConfigs();
  }

  getCodeConfig(code: number): Promise<ReconciliationConfigDocument> {
    return this.mongoLogService.getReconciliationConfig(code);
  }

  checkCodeAndHandle(
    afcFile: UploadedExcelFile,
    partnerFile: UploadedExcelFile,
    code: number,
    dateRange: DateRange,
  ): Promise<Buffer>;
  checkCodeAndHandle(
    afcFile: UploadedExcelFile,
    partnerFile: UploadedExcelFile,
    code: number,
    dateRange: DateRange,
    runInBackground: true,
  ): Promise<BackgroundReconciliationResult>;
  async checkCodeAndHandle(
    afcFile: UploadedExcelFile,
    partnerFile: UploadedExcelFile,
    code: number,
    dateRange: DateRange,
    runInBackground = false,
  ): Promise<Buffer | BackgroundReconciliationResult> {
    if (!Number.isInteger(code)) {
      throw new BadRequestException(`Mã code ${code} không hợp lệ.`);
    }
    if (!dateRange) {
      throw new BadRequestException('Vui lòng chọn khoảng ngày đối soát.');
    }
    const config = await this.getCodeConfig(code);
    if (
      !config.partner.key.trim() ||
      !config.partner.price.trim() ||
      !config.partner.time.trim() ||
      !config.afc.key.trim() ||
      !config.afc.price.trim() ||
      !config.afc.time.trim()
    ) {
      throw new BadRequestException(
        `Cấu hình cột đối soát cho "${config.name}" chưa đầy đủ.`,
      );
    }
    const refundHandling = config.partner.refundHandling;
    if (refundHandling && typeof refundHandling.active !== 'boolean') {
      throw new BadRequestException(
        `Cấu hình xử lý hoàn tiền cho "${config.name}" không hợp lệ.`,
      );
    }

    const prepared = await this.prepareReconciliation(
      afcFile,
      partnerFile,
      dateRange,
      config.partner,
      config.afc,
      refundHandling?.key?.trim() || undefined,
      config.partner.ignore?.trim() || undefined,
      refundHandling,
      config.ignoreFailedPartnerTransactions,
      config.name,
    );

    if (runInBackground) {
      const outputPromise = new Promise<Buffer>((resolve, reject) => {
        setImmediate(() => {
          void this.buildReconciliationOutput(prepared).then(resolve, reject);
        });
      });
      return { outputPromise };
    }

    return this.buildReconciliationOutput(prepared);
  }

  private filterByDateRange(
    data: DataSet,
    dateColumnIndex: number,
    dateColumn: string,
    dateRange: DateRange,
    fileLabel: string,
    ignoreFailedTransactions = false,
  ): DataSet {
    const resolvedDateColumn = data.dateColumn ?? dateColumn;
    const rows = data.rows.filter((row) => {
      if (ignoreFailedTransactions) {
        const status = row.values[3];
        if (
          typeof status === 'string' &&
          status.trim().toLocaleLowerCase('vi-VN').includes('thất bại')
        ) {
          return false;
        }
      }

      return this.isInDateRange(
        row.values[dateColumnIndex],
        row.rowNumber,
        resolvedDateColumn,
        dateRange,
        fileLabel,
      );
    });

    return { ...data, rows };
  }

  private isInDateRange(
    value: ExcelJS.CellValue,
    rowNumber: number,
    dateColumn: string,
    dateRange: DateRange,
    fileLabel: string,
  ): boolean {
    if (value === null || value === undefined || value === '') {
      throw new BadRequestException(
        `Thiếu ngày ở cột "${dateColumn}", dòng ${rowNumber} của ${fileLabel}.`,
      );
    }

    const rowDate = this.toCalendarDate(value);
    if (!rowDate) {
      throw new BadRequestException(
        `Ngày không hợp lệ ở cột "${dateColumn}", dòng ${rowNumber} của ${fileLabel}.`,
      );
    }

    return rowDate >= dateRange.fromDate && rowDate <= dateRange.toDate;
  }

  private readReconciliationRows(
    file: UploadedExcelFile,
    fileLabel: string,
    columns: ReconciliationColumns,
    dateRange: DateRange,
    keyRefund?: string,
    keyIgnore?: string,
  ): Promise<DataSet> {
    const selectedColumnsForInput = [
      columns.key,
      columns.price,
      columns.time,
      ...(keyRefund ? [keyRefund] : []),
    ];

    return this.readRows(
      file,
      fileLabel,
      selectedColumnsForInput,
      columns.key,
      columns.price,
      columns.time,
      dateRange,
      keyRefund,
      keyIgnore,
    );
  }

  private toCalendarDate(value: ExcelJS.CellValue): string | undefined {
    if (value instanceof Date) {
      return Number.isNaN(value.getTime())
        ? undefined
        : moment(value).tz(FILE_TIMEZONE).format(CALENDAR_DATE_FORMAT);
    }

    let text: string;
    if (typeof value === 'number') {
      if (
        Number.isInteger(value) &&
        value >= 10000101 &&
        value <= 99991231
      ) {
        text = String(value);
      } else if (value > 0) {
        const excelDate = new Date(
          Date.UTC(1899, 11, 30) + Math.round(value * 86400000),
        );
        return Number.isNaN(excelDate.getTime())
          ? undefined
          : moment
              .utc(excelDate)
              .tz(FILE_TIMEZONE)
              .format(CALENDAR_DATE_FORMAT);
      } else {
        return undefined;
      }
    } else if (typeof value === 'string') {
      text = value.trim();
    } else {
      return undefined;
    }

    let year: string;
    let month: string;
    let day: string;
    let hourText: string | undefined;
    let minuteText: string | undefined;
    let secondText: string | undefined;
    let millisecondText: string | undefined;
    let meridiem: string | undefined;
    let timezone: string | undefined;
    const compactDate = /^(\d{4})(\d{2})(\d{2})$/.exec(text);
    const numericDateTime =
      /^(\d{1,4})[./-](\d{1,2})[./-](\d{1,4})(?:[ T,]+(\d{1,2}):(\d{2})(?::(\d{2})(?:[.,](\d{1,3}))?)?\s*(AM|PM)?\s*(Z|[+-]\d{2}:?\d{2})?)?$/i.exec(
        text,
      );
    if (compactDate) {
      [, year, month, day] = compactDate;
    } else if (numericDateTime) {
      const [
        ,
        first,
        secondPart,
        third,
        parsedHour,
        parsedMinute,
        parsedSecond,
        parsedMillisecond,
        parsedMeridiem,
        parsedTimezone,
      ] = numericDateTime;
      if (first.length === 4) {
        [year, month, day] = [first, secondPart, third];
      } else if (third.length === 4) {
        year = third;
        if (Number(first) > 12) {
          [day, month] = [first, secondPart];
        } else if (Number(secondPart) > 12) {
          [month, day] = [first, secondPart];
        } else {
          [day, month] = [first, secondPart];
        }
      } else {
        return undefined;
      }
      hourText = parsedHour;
      minuteText = parsedMinute;
      secondText = parsedSecond;
      millisecondText = parsedMillisecond;
      meridiem = parsedMeridiem;
      timezone = parsedTimezone;
    } else {
      const dayFirst =
        /^(\d{1,2})\s+([a-z]+)\s+(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/i.exec(
          text,
        );
      const monthFirst =
        /^([a-z]+)\s+(\d{1,2}),?\s+(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/i.exec(
          text,
        );
      if (dayFirst) {
        [, day, month, year, hourText, minuteText, secondText] = dayFirst;
      } else if (monthFirst) {
        [, month, day, year, hourText, minuteText, secondText] = monthFirst;
      } else {
        return undefined;
      }
      month = ENGLISH_MONTH_NUMBERS[month.toLowerCase()];
      if (!month) {
        return undefined;
      }
    }

    const numericYear = Number(year);
    const numericMonth = Number(month);
    const numericDay = Number(day);
    const calendarDate = new Date(0);
    calendarDate.setUTCHours(0, 0, 0, 0);
    calendarDate.setUTCFullYear(
      numericYear,
      numericMonth - 1,
      numericDay,
    );
    if (
      calendarDate.getUTCFullYear() !== numericYear ||
      calendarDate.getUTCMonth() !== numericMonth - 1 ||
      calendarDate.getUTCDate() !== numericDay
    ) {
      return undefined;
    }

    const dateText = `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
    if (hourText === undefined) {
      return dateText;
    }

    let hour = Number(hourText);
    const minute = Number(minuteText);
    const second = Number(secondText ?? 0);
    if (!Number.isInteger(minute)) {
      return undefined;
    }
    if (meridiem) {
      if (hour < 1 || hour > 12) {
        return undefined;
      }
      hour = (hour % 12) + (meridiem.toUpperCase() === 'PM' ? 12 : 0);
    } else if (hour > 23) {
      return undefined;
    }
    if (minute > 59 || second > 59) {
      return undefined;
    }

    const time = `${String(hour).padStart(2, '0')}:${String(minute).padStart(2, '0')}:${String(second).padStart(2, '0')}.${(millisecondText ?? '0').padEnd(3, '0')}`;
    if (!timezone) {
      const timestamp = new Date(calendarDate.getTime());
      timestamp.setUTCHours(
        hour,
        minute,
        second,
        Number((millisecondText ?? '0').padEnd(3, '0')),
      );
      return moment
        .utc(timestamp)
        .tz(FILE_TIMEZONE)
        .format(CALENDAR_DATE_FORMAT);
    }

    const normalizedTimezone =
      timezone.toUpperCase() === 'Z'
        ? 'Z'
        : timezone.includes(':')
          ? timezone
          : `${timezone.slice(0, 3)}:${timezone.slice(3)}`;
    if (normalizedTimezone !== 'Z') {
      const offset = /^([+-])(\d{2}):(\d{2})$/.exec(normalizedTimezone);
      if (!offset || Number(offset[2]) > 23 || Number(offset[3]) > 59) {
        return undefined;
      }
    }

    const timestamp = new Date(`${dateText}T${time}${normalizedTimezone}`);
    return Number.isNaN(timestamp.getTime())
      ? undefined
      : moment(timestamp).tz(FILE_TIMEZONE).format(CALENDAR_DATE_FORMAT);
  }

  private async prepareReconciliation(
    afcFile: UploadedExcelFile,
    partnerFile: UploadedExcelFile,
    dateRange: DateRange,
    partnerColumns: ReconciliationConfigDocument['partner'],
    afcColumns: ReconciliationConfigDocument['afc'],
    keyRefund: string | undefined,
    keyIgnore: string | undefined,
    refundHandling: RefundHandlingConfig | undefined,
    ignoreFailedPartnerTransactions: boolean | undefined,
    partnerName: string,
  ): Promise<PreparedReconciliation> {
    const [partner, afc] = await Promise.all([
      this.readReconciliationRows(
        partnerFile,
        'partnerFile',
        partnerColumns,
        dateRange,
        keyRefund,
        keyIgnore,
      ),
      this.readReconciliationRows(afcFile, 'afcFile', afcColumns, dateRange),
    ]);

    let filteredPartner = this.filterByDateRange(
      partner,
      2,
      partnerColumns.time,
      dateRange,
      'partnerFile',
      ignoreFailedPartnerTransactions,
    );
    let filteredAfc = this.filterByDateRange(
      afc,
      2,
      afcColumns.time,
      dateRange,
      'afcFile',
    );

    return {
      partner: filteredPartner,
      afc: filteredAfc,
      afcAddKey: afcColumns.addKey,
      afcCutKey: afcColumns.cutKey,
      partnerCutKey: partnerColumns.cutKey,
      pairRefunds:
        refundHandling?.active === true && refundHandling.mode === 'PAIR',
      partnerName,
    };
  }

  private buildReconciliationOutput(
    prepared: PreparedReconciliation,
  ): Promise<Buffer> {
    return this.recociliation(
      prepared.partner,
      prepared.afc,
      prepared.afcAddKey,
      prepared.afcCutKey,
      prepared.partnerCutKey,
      prepared.pairRefunds,
      prepared.partnerName,
    );
  }

  private async recociliation(
    partnerData: DataSet,
    afcData: DataSet,
    addKeyAFC?: string,
    cutKeyAFC?: CutKeyConfig,
    cutKeyPartner?: CutKeyConfig,
    pairRefunds = false,
    partnerName = 'Đối tác',
  ): Promise<Buffer> {
    const matches = this.matchRows(
      partnerData.rows,
      afcData.rows,
      addKeyAFC,
      cutKeyAFC,
      cutKeyPartner,
      partnerData.refundRows,
      pairRefunds,
    );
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

    const afcThuDu = result.addWorksheet('AFC thu dư');
    afcThuDu.addRow(afcData.fullHeaders);
    const doiTacThuDu = result.addWorksheet('Đối tác thu dư');
    doiTacThuDu.addRow(partnerData.fullHeaders);
    const afcNhieuHonDoiTac = result.addWorksheet('AFC nhiều hơn đối tác');
    afcNhieuHonDoiTac.addRow(afcData.fullHeaders);
    const doiTacNhieuHonAfc = result.addWorksheet('Đối tác nhiều hơn AFC');
    doiTacNhieuHonAfc.addRow(partnerData.fullHeaders);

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
      if (afcUnmatchedRow) afcThuDu.addRow(afcUnmatchedRow.fullValues);

      const partnerUnmatchedRow = partnerThuDuRows[index];
      if (partnerUnmatchedRow) {
        doiTacThuDu.addRow(partnerUnmatchedRow.fullValues);
      }

      const afcExtraRow = afcNhieuHonDoiTacRows[index];
      if (afcExtraRow) {
        afcNhieuHonDoiTac.addRow(afcExtraRow.fullValues);
      }

      const partnerExtraRow = partnerNhieuHonAfcRows[index];
      if (partnerExtraRow) {
        doiTacNhieuHonAfc.addRow(partnerExtraRow.fullValues);
      }
    }

    return Buffer.from(await result.xlsx.writeBuffer());
  }

  private cutKey(key: string, config?: CutKeyConfig): string {
    if (!config) {
      return key.trim();
    }
    const trimmedKey = key.trim();
    const delimiter = config.key.toLocaleLowerCase('vi-VN');
    if (!delimiter) {
      return trimmedKey;
    }
    const parts = trimmedKey.split(delimiter);
    return parts[config.index]?.trim() ?? trimmedKey;
  }

  private normalizePartnerKey(
    key: string,
    cutKeyPartner?: CutKeyConfig,
  ): string {
    return this.cutKey(key, cutKeyPartner);
  }

  private normalizeAfcKey(
    key: string,
    addKeyAFC?: string,
    cutKeyAFC?: CutKeyConfig,
  ): string {
    const keyAfterCut = this.cutKey(key, cutKeyAFC);
    const normalizedPrefix = addKeyAFC?.toLocaleLowerCase('vi-VN');
    if (!normalizedPrefix || keyAfterCut.startsWith(normalizedPrefix)) {
      return keyAfterCut;
    }
    return `${normalizedPrefix}${keyAfterCut}`;
  }

  private matchRows(
    partnerRows: DataRow[],
    afcRows: DataRow[],
    addKeyAFC?: string,
    cutKeyAFC?: CutKeyConfig,
    cutKeyPartner?: CutKeyConfig,
    refundRows: RefundRow[] = [],
    pairRefunds = false,
  ): ReconciliationMatchResult {
    type KeyBucket = { rows: DataRow[]; processedCount: number };

    const normalizePartnerRowKey = (row: DataRow): string =>
      this.normalizePartnerKey(row.key, cutKeyPartner);
    const normalizeAfcRowKey = (row: DataRow): string =>
      this.normalizeAfcKey(row.key, addKeyAFC, cutKeyAFC);
    const partnerRowsByKey = new Map<string, KeyBucket>();
    const afcRowsByKey = new Map<string, KeyBucket>();
    const addToBucket = (
      buckets: Map<string, KeyBucket>,
      key: string,
      row: DataRow,
    ): void => {
      let bucket = buckets.get(key);
      if (!bucket) {
        bucket = { rows: [], processedCount: 0 };
        buckets.set(key, bucket);
      }
      bucket.rows.push(row);
    };

    const rowCount = Math.max(partnerRows.length, afcRows.length);
    for (let index = 0; index < rowCount; index += 1) {
      const partnerRow = partnerRows[index];
      if (partnerRow?.key) {
        addToBucket(
          partnerRowsByKey,
          normalizePartnerRowKey(partnerRow),
          partnerRow,
        );
      }

      const afcRow = afcRows[index];
      if (afcRow?.key) {
        addToBucket(afcRowsByKey, normalizeAfcRowKey(afcRow), afcRow);
      }
    }

    const partnerExcludedRows = new Set<DataRow>();
    const afcExcludedRows = new Set<DataRow>();
    const outputRefundRows = pairRefunds ? [] : refundRows;
    let pairedRefundAmount = 0;
    if (pairRefunds) {
      const refundOccurrences = new Map<string, number>();
      for (const refundRow of refundRows) {
        if (!refundRow.key) {
          continue;
        }

        const key = this.normalizePartnerKey(refundRow.key, cutKeyPartner);
        const occurrence = refundOccurrences.get(key) ?? 0;
        refundOccurrences.set(key, occurrence + 1);
        const partnerRow = partnerRowsByKey.get(key)?.rows[occurrence];
        const afcRow = afcRowsByKey.get(key)?.rows[occurrence];
        if (partnerRow && afcRow) {
          partnerExcludedRows.add(partnerRow);
          afcExcludedRows.add(afcRow);
          outputRefundRows.push(refundRow);
          pairedRefundAmount += partnerRow.price;
        } else if (partnerRow) {
          partnerExcludedRows.add(partnerRow);
        }
      }

      const removePairedRows = (
        buckets: Map<string, KeyBucket>,
        excludedRows: Set<DataRow>,
      ): void => {
        for (const bucket of buckets.values()) {
          let writeIndex = 0;
          for (const row of bucket.rows) {
            if (!excludedRows.has(row)) {
              bucket.rows[writeIndex] = row;
              writeIndex += 1;
            }
          }
          bucket.rows.length = writeIndex;
        }
      };

      removePairedRows(partnerRowsByKey, partnerExcludedRows);
      removePairedRows(afcRowsByKey, afcExcludedRows);
    }

    const matches: ReconciliationMatchResult = {
      refundRows: outputRefundRows,
      partnerUnmatchedRows: [],
      partnerExtraRows: [],
      afcUnmatchedRows: [],
      afcExtraRows: [],
      priceDifferenceRows: [],
      pairedRefundAmount,
      partnerUnmatchedAmount: 0,
      partnerExtraAmount: 0,
      afcUnmatchedAmount: 0,
      afcExtraAmount: 0,
    };

    for (let index = 0; index < rowCount; index += 1) {
      const partnerRow = partnerRows[index];
      if (partnerRow && !partnerExcludedRows.has(partnerRow)) {
        if (!partnerRow.key) {
          matches.partnerExtraRows.push(partnerRow);
          matches.partnerExtraAmount += partnerRow.price;
        } else {
          const key = normalizePartnerRowKey(partnerRow);
          const sourceBucket = partnerRowsByKey.get(key);
          if (sourceBucket) {
            const occurrence = sourceBucket.processedCount;
            sourceBucket.processedCount += 1;
            const counterpartBucket = afcRowsByKey.get(key);
            const counterpartRow = counterpartBucket?.rows[occurrence];
            if (counterpartRow) {
              if (partnerRow.price !== counterpartRow.price) {
                matches.priceDifferenceRows.push({
                  key,
                  partnerRow,
                  afcRow: counterpartRow,
                });
              }
            } else if (counterpartBucket) {
              matches.partnerUnmatchedRows.push(partnerRow);
              matches.partnerUnmatchedAmount += partnerRow.price;
            } else {
              matches.partnerExtraRows.push(partnerRow);
              matches.partnerExtraAmount += partnerRow.price;
            }
          } else {
            matches.partnerExtraRows.push(partnerRow);
            matches.partnerExtraAmount += partnerRow.price;
          }
        }
      }

      const afcRow = afcRows[index];
      if (afcRow && !afcExcludedRows.has(afcRow)) {
        if (!afcRow.key) {
          matches.afcExtraRows.push(afcRow);
          matches.afcExtraAmount += afcRow.price;
        } else {
          const key = normalizeAfcRowKey(afcRow);
          const sourceBucket = afcRowsByKey.get(key);
          if (sourceBucket) {
            const occurrence = sourceBucket.processedCount;
            sourceBucket.processedCount += 1;
            const counterpartBucket = partnerRowsByKey.get(key);
            const counterpartRow = counterpartBucket?.rows[occurrence];
            if (!counterpartRow) {
              if (counterpartBucket) {
                matches.afcUnmatchedRows.push(afcRow);
                matches.afcUnmatchedAmount += afcRow.price;
              } else {
                matches.afcExtraRows.push(afcRow);
                matches.afcExtraAmount += afcRow.price;
              }
            }
          } else {
            matches.afcExtraRows.push(afcRow);
            matches.afcExtraAmount += afcRow.price;
          }
        }
      }
    }

    return matches;
  }

  private async readRows(
    file: UploadedExcelFile,
    fileLabel: string,
    selectedColumns: string[],
    keyColumn: string,
    priceColumn: string,
    dateColumn: string,
    dateRange: DateRange,
    refundStatusColumn?: string,
    ignoreStatusColumn?: string,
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
        Readable.from([file.buffer]),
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
        if (!('name' in worksheet) || typeof worksheet.name !== 'string') {
          throw new BadRequestException(
            `Không thể xác định tên sheet của file ${fileLabel}.`,
          );
        }
        const lowerSheetName = worksheet.name.toLocaleLowerCase();
        if (lowerSheetName !== 'data' && lowerSheetName !== 'sheet1') {
          throw new BadRequestException(
            `Tên sheet của file ${fileLabel} phải là "data" hoặc "sheet1".`,
          );
        }

        let selectedColumnIndexes: number[] = [];
        let keyColumnIndex = 0;
        let priceColumnIndex = 0;
        let dateColumnIndex = 0;
        let refundStatusColumnIndex: number | undefined;
        let ignoreStatusColumnIndex: number | undefined;
        let fullHeaderCount = 0;

        for await (const row of worksheet) {
          if (row.number === 1) {
            const headerIndexes = new Map<string, number>();
            row.eachCell((cell, columnNumber) => {
              const normalizedHeader = this.normalizeHeader(cell.text);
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
              const columnIndex = headerIndexes.get(
                this.normalizeHeader(headerName),
              );
              if (columnIndex === undefined) {
                throw new BadRequestException(
                  `Không tìm thấy cột "${headerName}" trong dòng tiêu đề của ${fileLabel}.`,
                );
              }
              return columnIndex;
            };

            selectedColumnIndexes = selectedColumns.map(findColumn);
            keyColumnIndex = findColumn(keyColumn);
            priceColumnIndex = findColumn(priceColumn);
            dateColumnIndex = findColumn(dateColumn);
            refundStatusColumnIndex = refundStatusColumn
              ? findColumn(refundStatusColumn)
              : undefined;
            ignoreStatusColumnIndex = ignoreStatusColumn
              ? findColumn(ignoreStatusColumn)
              : undefined;
            headersFound = true;
            continue;
          }

          if (!headersFound) {
            continue;
          }
          if (!row.hasValues) {
            continue;
          }
          if (this.isIgnoredRow(row, ignoreStatusColumnIndex)) {
            continue;
          }

          if (
            this.handleRefundRow(
              row,
              refundStatusColumnIndex,
              keyColumnIndex,
              dateColumnIndex,
              dateColumn,
              dateRange,
              fileLabel,
              fullHeaderCount,
              refundRows,
            )
          ) {
            continue;
          }

          rows.push(
            this.toDataRow(
              row,
              keyColumnIndex,
              priceColumnIndex,
              selectedColumnIndexes,
              fullHeaderCount,
            ),
          );
        }
      }
    } catch (error) {
      console.log(error);
      if (error instanceof BadRequestException) {
        throw error;
      }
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
      headers: [...selectedColumns],
      fullHeaders,
      rows,
      refundRows,
      dateColumn,
    };
  }

  private isIgnoredRow(
    row: ExcelJS.Row,
    statusColumnIndex: number | undefined,
  ): boolean {
    return (
      statusColumnIndex !== undefined &&
      IGNORE_STATUSES.has(
        row
          .getCell(statusColumnIndex)
          .text.trim()
          .toLocaleLowerCase('vi-VN'),
      )
    );
  }

  private isRefundRow(
    row: ExcelJS.Row,
    statusColumnIndex: number | undefined,
  ): boolean {
    return (
      statusColumnIndex !== undefined &&
      REFUND_STATUSES.has(
        row
          .getCell(statusColumnIndex)
          .text.trim()
          .toLocaleLowerCase('vi-VN'),
      )
    );
  }

  private handleRefundRow(
    row: ExcelJS.Row,
    statusColumnIndex: number | undefined,
    keyColumnIndex: number,
    dateColumnIndex: number,
    dateColumn: string,
    dateRange: DateRange,
    fileLabel: string,
    fullHeaderCount: number,
    refundRows: RefundRow[],
  ): boolean {
    if (!this.isRefundRow(row, statusColumnIndex)) {
      return false;
    }

    if (
      this.isInDateRange(
        row.getCell(dateColumnIndex).value,
        row.number,
        dateColumn,
        dateRange,
        fileLabel,
      )
    ) {
      const keyCell = row.getCell(keyColumnIndex);
      const displayKey = this.readKeyAsString(keyCell.value, keyCell.text);
      refundRows.push({
        key: displayKey.toLocaleLowerCase('vi-VN'),
        fullValues: Array.from(
          { length: fullHeaderCount },
          (_, index) => row.getCell(index + 1).value,
        ),
      });
    }

    return true;
  }

  private normalizeHeader(header: string): string {
    return header.trim().normalize('NFC').toLocaleLowerCase('vi-VN');
  }

  private toDataRow(
    row: ExcelJS.Row,
    keyColumn: number,
    priceColumn: number,
    selectedColumnIndexes: number[],
    fullHeaderCount = 0,
  ): DataRow {
    const keyCell = row.getCell(keyColumn);
    const displayKey = this.readKeyAsString(keyCell.value, keyCell.text);
    const priceCell = row.getCell(priceColumn);
    return {
      rowNumber: row.number,
      key: displayKey.toLocaleLowerCase('vi-VN'),
      displayKey,
      price: this.parseAmount(priceCell.value, priceCell.text),
      values: selectedColumnIndexes.map(
        (columnIndex) => row.getCell(columnIndex).value,
      ),
      fullValues: Array.from(
        { length: fullHeaderCount },
        (_, index) => row.getCell(index + 1).value,
      ),
    };
  }

  private readKeyAsString(value: ExcelJS.CellValue, text: string): string {
    if (typeof value === 'string') {
      return value.trim();
    }
    if (typeof value === 'number' && Number.isFinite(value)) {
      return this.numberToPlainString(value).replace(/\.0+$/, '').trim();
    }
    return text.trim();
  }

  private numberToPlainString(value: number): string {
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

  private parseAmount(value: ExcelJS.CellValue, text: string): number {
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

}
