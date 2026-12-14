import {
  BadGatewayException,
  BadRequestException,
  HttpException,
  HttpStatus,
  Injectable,
  Logger,
  NotFoundException,
} from '@nestjs/common';
import moment from 'moment-timezone';
import { randomUUID } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { MongoLogService } from '../db/mongo-log.service';
import { DirectusService } from '../db/directus.service';
import { RefundHandlingMode } from '../db/models/reconciliation-config.model';
import {
  readExcelRows,
  writeReconciliationWorkbook,
} from './helpers/excel-setting';
import type {
  CutKeyConfig,
  PartnerStatusRule,
  ReconciliationConfig,
} from '../db/models/reconciliation-config.model';
import type { ReconciliationExcelFile } from '../public/uploaded-excel-file.type';
import type {
  DataSet,
  DataRow,
  RefundRow,
  ReconciliationMatchResult,
} from './helpers/excel-setting';

type ConfigRecord = Record<string, unknown>;
type KeyBucket = { rows: DataRow[]; processedCount: number };

interface RefundRowsHandlingResult {
  refundRows: RefundRow[];
  partnerExcludedRows: Set<DataRow>;
  afcExcludedRows: Set<DataRow>;
  pairedRefundAmount: number;
}

function directusStringField(
  item: ConfigRecord,
  fieldName: string,
  required = false,
): string | undefined {
  const value = item[fieldName];
  if (value === undefined || value === null) {
    if (!required) {
      return undefined;
    }
    throw new BadGatewayException(
      `Cấu hình Directus thiếu field "${fieldName}" dạng chuỗi.`,
    );
  }
  if (typeof value !== 'string') {
    throw new BadGatewayException(
      `Field cấu hình Directus "${fieldName}" phải là chuỗi.`,
    );
  }
  return value;
}

function normalizeCutKey(
  fieldName: string,
  keyValue: unknown,
): CutKeyConfig | undefined {
  let relationValue = keyValue;
  if (Array.isArray(relationValue)) {
    if (relationValue.length === 0) {
      return undefined;
    }
    if (relationValue.length !== 1) {
      throw new BadGatewayException(
        `Cấu hình Directus "${fieldName}" chỉ hỗ trợ một quy tắc cut-key.`,
      );
    }
    relationValue = relationValue[0];
  }

  const relation =
    relationValue !== null && typeof relationValue === 'object'
      ? (relationValue as ConfigRecord)
      : undefined;
  const key = relation ? relation.key : relationValue;
  const index = relation?.index;
  if (key === undefined && index === undefined) {
    return undefined;
  }
  const indexString =
    typeof index === 'number' && Number.isInteger(index)
      ? String(index)
      : typeof index === 'string'
        ? index.trim()
        : '';
  if (
    typeof key !== 'string' ||
    !/^\d+(?:\s*,\s*\d+)*$/.test(indexString)
  ) {
    throw new BadGatewayException(
      `Cấu hình Directus "${fieldName}" cần có key và index hợp lệ (ví dụ: "1,3").`,
    );
  }
  return { key, index: indexString };
}

function normalizePartnerStatusRules(
  value: unknown,
): PartnerStatusRule[] | undefined {
  if (value === undefined || value === null) {
    return undefined;
  }
  const entries = Array.isArray(value) ? value : [value];
  if (
    entries.some(
      (entry) =>
        entry === null || typeof entry !== 'object' || Array.isArray(entry),
    )
  ) {
    throw new BadGatewayException(
      'Field cấu hình Directus "partner_refund_mode" phải là object hoặc mảng object.',
    );
  }

  const parsedEntries: Array<{
    keys: string[];
    values: string[];
    mode: RefundHandlingMode;
  }> = [];

  for (const entry of entries as ConfigRecord[]) {
    const rawKey = entry.key;
    if (rawKey === undefined || rawKey === null || rawKey === '') {
      continue;
    }
    if (typeof rawKey !== 'string') {
      throw new BadGatewayException(
        'Field cấu hình Directus "partner_refund_mode.key" phải là chuỗi.',
      );
    }
    const keys = rawKey
      .split(',')
      .map((key) => key.trim())
      .filter(Boolean);
    if (!keys.length) {
      continue;
    }

    const rawValue = entry.value;
    if (
      rawValue !== undefined &&
      rawValue !== null &&
      typeof rawValue !== 'string'
    ) {
      throw new BadGatewayException(
        'Field cấu hình Directus "partner_refund_mode.value" phải là chuỗi.',
      );
    }
    const values =
      typeof rawValue === 'string'
        ? rawValue
            .split(',')
            .map((status) =>
              status.trim().normalize('NFC').toLocaleLowerCase('vi-VN'),
            )
            .filter(Boolean)
        : [];
    const rawMode = entry.mode;
    let mode = RefundHandlingMode.REMOVE_ONLY;
    if (rawMode !== undefined && rawMode !== null && rawMode !== '') {
      if (typeof rawMode !== 'string') {
        throw new BadGatewayException(
          'Field cấu hình Directus "partner_refund_mode.mode" phải là chuỗi.',
        );
      }
      const configuredMode = Object.values(RefundHandlingMode).find(
        (validMode) => validMode === rawMode.trim(),
      );
      if (!configuredMode) {
        throw new BadGatewayException(
          `Mode xử lý trạng thái Directus "${rawMode}" không hợp lệ.`,
        );
      }
      mode = configuredMode;
    }
    if (values.length) {
      parsedEntries.push({ keys, values, mode });
    }
  }

  if (!parsedEntries.length) {
    return undefined;
  }

  const groupedRules = new Map<
    RefundHandlingMode,
    { keys: Set<string>; values: Set<string> }
  >();
  for (const entry of parsedEntries) {
    let rule = groupedRules.get(entry.mode);
    if (!rule) {
      rule = { keys: new Set<string>(), values: new Set<string>() };
      groupedRules.set(entry.mode, rule);
    }
    entry.keys.forEach((key) => rule!.keys.add(key));
    entry.values.forEach((status) => rule!.values.add(status));
  }

  return Array.from(groupedRules, ([mode, rule]) => ({
    keys: Array.from(rule.keys),
    values: Array.from(rule.values),
    mode,
  }));
}

function mapDirectusReconciliationConfig(
  item: ConfigRecord,
): ReconciliationConfig {
  const active = item.active;
  if (active !== undefined && typeof active !== 'boolean') {
    throw new BadGatewayException(
      'Field cấu hình Directus "active" phải là boolean.',
    );
  }
  const ignoreFailedPartnerTransactions =
    item.ignore_failed_partner_transactions === null
      ? undefined
      : item.ignore_failed_partner_transactions;
  if (
    ignoreFailedPartnerTransactions !== undefined &&
    typeof ignoreFailedPartnerTransactions !== 'boolean'
  ) {
    throw new BadGatewayException(
      'Field cấu hình Directus ignore_failed_partner_transactions phải là boolean.',
    );
  }
  const partnerIgnore = directusStringField(item, 'partner_ignore');
  const statusRules = normalizePartnerStatusRules(item.partner_refund_mode);
  const partnerCutKey = normalizeCutKey(
    'partner_cut_key',
    item.partner_cut_key,
  );
  const afcAddKey = directusStringField(item, 'afc_add_key');
  const afcCutKey = normalizeCutKey('afc_cut_key', item.afc_cut_key);

  return {
    name: directusStringField(item, 'id', true)!,
    partner: {
      key: directusStringField(item, 'partner_key', true)!,
      price: directusStringField(item, 'partner_price', true)!,
      time: directusStringField(item, 'partner_time', true)!,
      ...(partnerIgnore !== undefined ? { ignore: partnerIgnore } : {}),
      ...(statusRules ? { statusRules } : {}),
      ...(partnerCutKey ? { cutKey: partnerCutKey } : {}),
    },
    afc: {
      key: directusStringField(item, 'afc_key', true)!,
      price: directusStringField(item, 'afc_price', true)!,
      time: directusStringField(item, 'afc_time', true)!,
      ...(afcAddKey !== undefined ? { addKey: afcAddKey } : {}),
      ...(afcCutKey ? { cutKey: afcCutKey } : {}),
    },
    ...(ignoreFailedPartnerTransactions !== undefined
      ? { ignoreFailedPartnerTransactions }
      : {}),
    ...(active !== undefined ? { active } : {}),
  };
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

export interface ReconciliationRequestBody {
  code?: string;
  reconciliationId: string;
  validationId?: string;
  partnerFileId?: string;
  afcFileId?: string;
  supplementalFileId?: string;
}

export interface AsyncReconciliationResponse {
  success: true;
  status: 'processing';
  jobId: string;
  message: string;
}

export interface ReconciliationValidationResponse {
  success: true;
  status: 'validated';
  validationId: string;
  message: string;
}

type AsyncJobStatus = 'processing' | 'completed' | 'failed';

export interface AsyncJobStatusResponse {
  jobId: string;
  status: AsyncJobStatus;
  message: string;
  downloadUrl?: string;
  error?: string;
}

interface CachedReconciliation {
  owner: string;
  outputPath: string;
  tempDirectory: string;
  partnerFilename: string;
  afcFilename: string;
  code: string;
  expiresAt: number;
  cleanupTimer: ReturnType<typeof setTimeout>;
}

interface AsyncJob {
  owner: string;
  status: AsyncJobStatus;
  downloadUrl?: string;
  error?: string;
  expiresAt?: number;
}

interface AsyncReconciliationInput {
  outputPath: string;
  tempDirectory: string;
  partnerFilename: string;
  afcFilename: string;
  code: string;
  owner?: string;
}

const VALIDATION_TTL_MS = 10 * 60 * 1000;
const MAX_PENDING_VALIDATIONS = 2;
const JOB_RESULT_RETENTION_MS = 30 * 60 * 1000;

@Injectable()
export class ReconciliationService {
  private readonly logger = new Logger(ReconciliationService.name);
  private readonly validatedReconciliations = new Map<
    string,
    CachedReconciliation
  >();
  private readonly asyncJobs = new Map<string, AsyncJob>();
  private validationsInProgress = 0;

  constructor(
    private readonly mongoLogService: MongoLogService,
    private readonly directusService: DirectusService,
  ) {}

  async validateReconciliationFiles(
    reconciliation: ReconciliationRequestBody,
    owner?: string,
  ): Promise<ReconciliationValidationResponse> {
    this.removeExpiredValidations();
    if (
      this.validatedReconciliations.size + this.validationsInProgress >=
      MAX_PENDING_VALIDATIONS
    ) {
      throw new HttpException(
        'Đang có nhiều yêu cầu kiểm tra file. Vui lòng thử lại sau.',
        HttpStatus.TOO_MANY_REQUESTS,
      );
    }

    this.validationsInProgress++;
    let tempDirectory: string | undefined;
    try {
      const sourceRecord =  await this.directusService.getReconciliationRecordFiles( reconciliation.reconciliationId)
      if (!sourceRecord.file1 || !sourceRecord.file2) {
        throw new BadRequestException(
          'Vui lòng chọn một item reconciliation có đủ file_1 và file_2.',
        );
      }
      if (sourceRecord.file1 === sourceRecord.file2) {
        throw new BadRequestException(
          'File đối tác và file AFC phải là hai file khác nhau.',
        );
      }
      if (!sourceRecord.config) {
        throw new BadRequestException('Vui lòng chọn loại đối soát hợp lệ.');
      }
      tempDirectory = await mkdtemp(join(tmpdir(), 'reconciliation-'));
      const outputPath = join(tempDirectory, 'result.xlsx');

      const downloads = await Promise.allSettled([
         this.directusService.openReconciliationRecordFile(sourceRecord.file1),
         this.directusService.openReconciliationRecordFile(sourceRecord.file2)
      ]);

      const partnerDownload = downloads[0];
      const afcDownload = downloads[1];

      if (partnerDownload.status === 'rejected') {
        if (afcDownload.status === 'fulfilled') {
          afcDownload.value.body.destroy();
        }
        throw partnerDownload.reason;
      }
      if (afcDownload.status === 'rejected') {
        partnerDownload.value.body.destroy();
        throw afcDownload.reason;
      }
      const partnerMetadata = partnerDownload.value;
      const afcMetadata = afcDownload.value;
      const partnerFile: ReconciliationExcelFile = {
        originalname: partnerMetadata.name,
        createReadStream: () => partnerMetadata.body,
      };
      const afcFile: ReconciliationExcelFile = {
        originalname: afcMetadata.name,
        createReadStream: () => afcMetadata.body,
      };

      try {
        await this.checkCodeAndHandle(
          afcFile,
          partnerFile,
          sourceRecord.config,
          outputPath,
        );
      } finally {
        partnerMetadata.body.destroy();
        afcMetadata.body.destroy();
      }

      const validationId = randomUUID();
      const cleanupTimer = setTimeout(() => {
        const validation = this.validatedReconciliations.get(validationId);
        this.validatedReconciliations.delete(validationId);
        if (validation) {
          void this.removeTempDirectory(validation.tempDirectory);
        }
      }, VALIDATION_TTL_MS);
      cleanupTimer.unref?.();
      this.validatedReconciliations.set(validationId, {
        owner: owner || 'unknown',
        outputPath,
        tempDirectory,
        partnerFilename: partnerMetadata.name,
        afcFilename: afcMetadata.name,
        code: sourceRecord.config,
        expiresAt:Date.now() + VALIDATION_TTL_MS,
        cleanupTimer,
      });
      tempDirectory = undefined;

      return {
        success: true,
        status: 'validated',
        validationId,
        message: 'File hợp lệ. Có thể bắt đầu đối soát.',
      };
    } catch (error) {
      if (tempDirectory) {
        await this.removeTempDirectory(tempDirectory);
      }
      throw error;
    } finally {
      this.validationsInProgress--;
    }
  }

  getAsyncReconciliationStatus(
    jobId: string,
    owner?: string,
  ): AsyncJobStatusResponse {
    this.removeExpiredAsyncJobs();
    const job = this.asyncJobs.get(jobId);
    if (!job || job.owner !== (owner || 'unknown')) {
      throw new NotFoundException('Không tìm thấy job đối soát.');
    }

    if (job.status === 'completed' && job.downloadUrl) {
      return {
        jobId,
        status: job.status,
        message: 'Đối soát và upload file lên Directus đã hoàn tất.',
        downloadUrl: job.downloadUrl,
      };
    }

    return {
      jobId,
      status: job.status,
      message:
        job.status === 'failed'
          ? 'Không thể hoàn tất đối soát.'
          : 'Đang tạo workbook và upload lên Directus...',
      ...(job.error ? { error: job.error } : {}),
    };
  }

  async startReconciliationJob(
    body: ReconciliationRequestBody,
    owner?: string,
  ): Promise<AsyncReconciliationResponse> {
    const validationId = body?.validationId?.trim();
    if (!validationId) {
      throw new BadRequestException(
        'Vui lòng kiểm tra hai file Directus trước khi bắt đầu đối soát.',
      );
    }

    const validated = this.consumeValidatedReconciliation(
      validationId,
      owner,
    );
    const input: AsyncReconciliationInput = {
      outputPath: validated.outputPath,
      tempDirectory: validated.tempDirectory,
      partnerFilename: validated.partnerFilename,
      afcFilename: validated.afcFilename,
      code: validated.code,
      owner,
    };

    this.removeExpiredAsyncJobs();
    const jobId = randomUUID();
    const job: AsyncJob = {
      owner: owner || 'unknown',
      status: 'processing',
    };
    this.asyncJobs.set(jobId, job);
    void this.uploadAsyncReconciliation(input, job);

    return {
      success: true,
      status: 'processing',
      jobId,
      message: 'Đã nhận yêu cầu. Đang upload file lên Directus.',
    };
  }

  private removeExpiredValidations(): void {
    const now = Date.now();
    for (const [validationId, validation] of this.validatedReconciliations) {
      if (validation.expiresAt <= now) {
        clearTimeout(validation.cleanupTimer);
        this.validatedReconciliations.delete(validationId);
        void this.removeTempDirectory(validation.tempDirectory);
      }
    }
  }

  private consumeValidatedReconciliation(
    validationId: string,
    owner: string | undefined,
  ): CachedReconciliation {
    this.removeExpiredValidations();
    const validation = this.validatedReconciliations.get(validationId);
    if (!validation) {
      throw new BadRequestException(
        'Mã kiểm tra không hợp lệ hoặc đã hết hạn. Vui lòng kiểm tra lại file.',
      );
    }
    if (validation.owner !== (owner || 'unknown')) {
      throw new BadRequestException('Mã kiểm tra không thuộc yêu cầu này.');
    }

    clearTimeout(validation.cleanupTimer);
    this.validatedReconciliations.delete(validationId);
    return validation;
  }

  private async uploadAsyncReconciliation(
    input: AsyncReconciliationInput,
    job: AsyncJob,
  ): Promise<void> {
    try {
      const timestamp = moment()
        .tz('Asia/Ho_Chi_Minh')
        .format('YYYYMMDD-HHmmss');
      const fileName = `reconciliation-${timestamp}-${randomUUID()}.xlsx`;
      const uploaded =
        await this.directusService.uploadReconciliationOutputFileFromPath(
          input.outputPath,
          fileName,
        );
      job.downloadUrl = `/reconciliation/directus-files/${encodeURIComponent(uploaded.id)}/download`;
      job.status = 'completed';
      // void this.mongoLogService
      //   .recordUserAction(input.owner, 'reconciliation', {
      //     code: input.code,
      //     partnerFilename: input.partnerFilename,
      //     afcFilename: input.afcFilename,
      //     outputFileId: uploaded.id,
      //   })
      //   .catch((error: unknown) => {
      //     this.logger.error(
      //       `Không ghi được log đối soát: ${
      //         error instanceof Error ? error.message : 'Lỗi không xác định.'
      //       }`,
      //     );
      //   });
    } catch (error) {
      job.status = 'failed';
      job.error =
        error instanceof Error ? error.message : 'Lỗi không xác định.';
      this.logger.error(
        `Upload Directus nền cho mã ${input.code} thất bại: ${job.error}`,
      );
      try {
        await this.mongoLogService.recordSystemEvent(
          'async_reconciliation_failed',
          {
            code: input.code,
            partnerFilename: input.partnerFilename,
            afcFilename: input.afcFilename,
            userKey: input.owner,
            message: job.error,
          },
        );
      } catch (loggingError) {
        this.logger.error(
          `Không ghi được log lỗi đối soát nền: ${
            loggingError instanceof Error
              ? loggingError.message
              : 'Lỗi không xác định.'
          }`,
        );
      }
    } finally {
      job.expiresAt = Date.now() + JOB_RESULT_RETENTION_MS;
      await this.removeTempDirectory(input.tempDirectory);
    }
  }

  private async removeTempDirectory(tempDirectory: string): Promise<void> {
    try {
      await rm(tempDirectory, { recursive: true, force: true });
    } catch (error) {
      this.logger.error(
        `Không xóa được thư mục tạm ${tempDirectory}: ${
          error instanceof Error ? error.message : 'Lỗi không xác định.'
        }`,
      );
    }
  }

  private removeExpiredAsyncJobs(): void {
    const now = Date.now();
    for (const [jobId, job] of this.asyncJobs) {
      if (job.expiresAt !== undefined && job.expiresAt <= now) {
        this.asyncJobs.delete(jobId);
      }
    }
  }

  async getCodes(): Promise<Array<{ code: string; name: string }>> {
    const items = await this.directusService.listReconciliationItems();
    return items.map((item) => {
      const configId = item.config;
      if (typeof configId !== 'string' || !configId.trim()) {
        throw new BadGatewayException(
          'Collection reconciliation có item thiếu field config.',
        );
      }
      const id = configId.trim();
      return { code: id, name: id };
    });
  }

  async getCodeConfig(id: string): Promise<ReconciliationConfig> {
    const item = await this.directusService.getReconciliationConfigById(id);
    try {
      return mapDirectusReconciliationConfig(item);
    } catch (error) {
      if (error instanceof BadGatewayException) {
        const itemId = typeof item.id === 'string' ? item.id : id;
        throw new BadGatewayException(`${error.message} (ID: ${itemId})`);
      }
      throw error;
    }
  }

  async checkCodeAndHandle(
    afcFile: ReconciliationExcelFile,
    partnerFile: ReconciliationExcelFile,
    id: string,
    outputPath?: string,
  ): Promise<Buffer | void> {
    const prepared = await this.prepareCodeAndHandle(afcFile, partnerFile, id);
    return this.reconcile(
      prepared.partner,
      prepared.afc,
      prepared.afcAddKey,
      prepared.afcCutKey,
      prepared.partnerCutKey,
      prepared.pairRefunds,
      prepared.partnerName,
      outputPath,
    );
  }

  private async prepareCodeAndHandle(
    afcFile: ReconciliationExcelFile,
    partnerFile: ReconciliationExcelFile,
    id: string,
  ): Promise<PreparedReconciliation> {
    if (!id.trim()) {
      throw new BadRequestException(`ID cấu hình ${id} không hợp lệ.`);
    }
    const config = await this.getCodeConfig(id);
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
    return this.prepareReconciliation(
      afcFile,
      partnerFile,
      config.partner,
      config.afc,
      config.partner.statusRules,
      config.partner.ignore?.trim() || undefined,
      config.ignoreFailedPartnerTransactions,
      config.name,
    );
  }

  private async prepareReconciliation(
    afcFile: ReconciliationExcelFile,
    partnerFile: ReconciliationExcelFile,
    partnerColumns: ReconciliationConfig['partner'],
    afcColumns: ReconciliationConfig['afc'],
    statusRules: PartnerStatusRule[] | undefined,
    keyIgnore: string | undefined,
    ignoreFailedPartnerTransactions: boolean | undefined,
    partnerName: string,
  ): Promise<PreparedReconciliation> {
    const [partner, afc] = await Promise.all([
      readExcelRows(
        partnerFile,
        'partnerFile',
        partnerColumns.key,
        partnerColumns.price,
        statusRules,
        keyIgnore,
        ignoreFailedPartnerTransactions,
      ),
      readExcelRows(
        afcFile,
        'afcFile',
        afcColumns.key,
        afcColumns.price,
      ),
    ]);

    return {
      partner,
      afc,
      afcAddKey: afcColumns.addKey,
      afcCutKey: afcColumns.cutKey,
      partnerCutKey: partnerColumns.cutKey,
      pairRefunds: Boolean(
        statusRules?.some(
          (rule) =>
            rule.mode === RefundHandlingMode.PAIR &&
            rule.keys.length > 0 &&
            rule.values.length > 0,
        ),
      ),
      partnerName,
    };
  }

  private async reconcile(
    partnerData: DataSet,
    afcData: DataSet,
    addKeyAFC?: string,
    cutKeyAFC?: CutKeyConfig,
    cutKeyPartner?: CutKeyConfig,
    pairRefunds = false,
    partnerName = 'Đối tác',
    outputPath?: string,
  ): Promise<Buffer | void> {
    const matches = this.matchRows(
      partnerData.rows,
      afcData.rows,
      addKeyAFC,
      cutKeyAFC,
      cutKeyPartner,
      partnerData.refundRows,
    );
    return writeReconciliationWorkbook(
      partnerData,
      afcData,
      matches,
      pairRefunds,
      partnerName,
      outputPath,
    );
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
    const indexes = config.index.split(',').map((index) => Number(index.trim()));
    const selectedParts = indexes.map((index) => parts[index]?.trim());
    if (selectedParts.some((part) => part === undefined)) {
      return trimmedKey;
    }
    return selectedParts.join('');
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

  private handleRefundRows(
    refundRows: RefundRow[],
    cutKeyPartner: CutKeyConfig | undefined,
    partnerRowsByKey: Map<string, KeyBucket>,
    afcRowsByKey: Map<string, KeyBucket>,
  ): RefundRowsHandlingResult {
    const removeOnlyRows = refundRows.filter(
      (row) => row.mode === RefundHandlingMode.REMOVE_ONLY,
    );
    const pairedRows = refundRows.filter(
      (row) => row.mode === RefundHandlingMode.PAIR,
    );
    if (removeOnlyRows.length + pairedRows.length !== refundRows.length) {
      throw new BadRequestException(
        'Mode IGNORE không được phép xuất hiện trong danh sách dòng hoàn tiền.',
      );
    }

    const pairedHandling = this.handlePairedRefunds(
      pairedRows,
      cutKeyPartner,
      partnerRowsByKey,
      afcRowsByKey,
    );
    const pairedRefundRows = new Set(pairedHandling.refundRows);

    return {
      refundRows: refundRows.filter(
        (row) =>
          row.mode === RefundHandlingMode.REMOVE_ONLY ||
          pairedRefundRows.has(row),
      ),
      partnerExcludedRows: pairedHandling.partnerExcludedRows,
      afcExcludedRows: pairedHandling.afcExcludedRows,
      pairedRefundAmount: pairedHandling.pairedRefundAmount,
    };
  }

  private handlePairedRefunds(
    refundRows: RefundRow[],
    cutKeyPartner: CutKeyConfig | undefined,
    partnerRowsByKey: Map<string, KeyBucket>,
    afcRowsByKey: Map<string, KeyBucket>,
  ): RefundRowsHandlingResult {
    const partnerExcludedRows = new Set<DataRow>();
    const afcExcludedRows = new Set<DataRow>();
    const outputRefundRows: RefundRow[] = [];
    const refundOccurrences = new Map<string, number>();
    let pairedRefundAmount = 0;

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

    this.removeExcludedRowsFromBuckets(partnerRowsByKey, partnerExcludedRows);
    this.removeExcludedRowsFromBuckets(afcRowsByKey, afcExcludedRows);

    return {
      refundRows: outputRefundRows,
      partnerExcludedRows,
      afcExcludedRows,
      pairedRefundAmount,
    };
  }

  private removeExcludedRowsFromBuckets(
    buckets: Map<string, KeyBucket>,
    excludedRows: Set<DataRow>,
  ): void {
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
  }

  private matchRows(
    partnerRows: DataRow[],
    afcRows: DataRow[],
    addKeyAFC?: string,
    cutKeyAFC?: CutKeyConfig,
    cutKeyPartner?: CutKeyConfig,
    refundRows: RefundRow[] = [],
  ): ReconciliationMatchResult {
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

    const refundHandling = this.handleRefundRows(
      refundRows,
      cutKeyPartner,
      partnerRowsByKey,
      afcRowsByKey,
    );
    const { partnerExcludedRows, afcExcludedRows } = refundHandling;

    const matches: ReconciliationMatchResult = {
      refundRows: refundHandling.refundRows,
      partnerUnmatchedRows: [],
      partnerExtraRows: [],
      afcUnmatchedRows: [],
      afcExtraRows: [],
      priceDifferenceRows: [],
      pairedRefundAmount: refundHandling.pairedRefundAmount,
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

}
