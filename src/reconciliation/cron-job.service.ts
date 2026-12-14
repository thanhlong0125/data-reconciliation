import {
  Injectable,
  Logger,
  OnModuleDestroy,
  OnModuleInit,
} from '@nestjs/common';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { AuditLogService } from '../db/audit-log.service';
import { DirectusService } from '../db/directus.service';
import { ReconciliationService } from './reconciliation.service';
import { UploadedExcelFile } from '../public/uploaded-excel-file.type';

const MAX_FILE_SIZE = 70 * 1024 * 1024;
const JOB_INTERVAL = 10 * 60 * 1000;

interface SourceFilesResponse {
  partnerFileUrl: string;
  afcFileUrl: string;
}

@Injectable()
export class CronJobService implements OnModuleInit, OnModuleDestroy {
  private readonly logger = new Logger(CronJobService.name);
  private interval: ReturnType<typeof setInterval> | undefined;
  private isRunning = false;
  private readonly cronEnabled =
    process.env.RECONCILIATION_CRON_ENABLED?.trim().toLowerCase() !== 'false';

  constructor(
    private readonly reconciliationService: ReconciliationService,
    private readonly auditLogService: AuditLogService,
    private readonly directusService: DirectusService,
  ) {}

  onModuleInit(): void {
    if (!this.cronEnabled) {
      this.logger.log('Cron đối soát đang tắt theo RECONCILIATION_CRON_ENABLED.');
      return;
    }

    this.interval = setInterval(() => {
      // void this.runJob();
    }, JOB_INTERVAL);
  }

  onModuleDestroy(): void {
    this.stop();
  }

  stop(): void {
    if (this.interval) {
      clearInterval(this.interval);
      this.interval = undefined;
      this.logger.log('Đã dừng cron đối soát.');
    }
  }

  private async runJob(): Promise<void> {
    if (this.isRunning) {
      this.logger.warn('Đang chạy cron đối soát; bỏ qua lần chạy này.');
      return;
    }

    const sourceUrl = process.env.RECONCILIATION_SOURCE_URL?.trim();
    if (!sourceUrl) {
      this.logger.warn(
        'Thiếu env RECONCILIATION_SOURCE_URL',
      );
      return;
    }

    this.isRunning = true;
    let tempDirectory: string | undefined;
    try {
      const code = process.env.RECONCILIATION_CODE?.trim() ?? '';
      if (!code) {
        throw new Error('Thiếu cấu hình RECONCILIATION_CODE.');
      }
      const availableCodes = await this.reconciliationService.getCodes();
      if (!availableCodes.some((availableCode) => availableCode.code === code)) {
        throw new Error(
          'RECONCILIATION_CODE không có trong collection reconciliation.',
        );
      }

      const sourceEndpoint = new URL(sourceUrl);
      if (sourceEndpoint.protocol !== 'https:') {
        throw new Error('URL API nguồn phải sử dụng HTTPS.');
      }

      const sourceResponse = await fetch(sourceEndpoint, {
        signal: AbortSignal.timeout(60_000),
        redirect: 'error',
      });
      if (!sourceResponse.ok) {
        throw new Error(
          `API nguồn trả về HTTP ${sourceResponse.status}.`,
        );
      }

      const fileUrls = await sourceResponse.json() as Partial<SourceFilesResponse>;
      if (
        typeof fileUrls.partnerFileUrl !== 'string' ||
        typeof fileUrls.afcFileUrl !== 'string'
      ) {
        throw new Error(
          'Response API nguồn phải có partnerFileUrl và afcFileUrl.',
        );
      }

      const [partnerBuffer, afcBuffer] = await Promise.all([
        this.downloadExcel(fileUrls.partnerFileUrl),
        this.downloadExcel(fileUrls.afcFileUrl),
      ]);
      const output = await this.reconciliationService.checkCodeAndHandle(
        this.toUploadedFile('afc.xlsx', afcBuffer),
        this.toUploadedFile('partner.xlsx', partnerBuffer),
        code,
      );
      if (!Buffer.isBuffer(output)) {
        throw new Error('Không nhận được workbook kết quả đối soát.');
      }

      const timestamp = new Date().toISOString().replace(/[:.]/g, '-');
      const safeCode = code.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');
      const fileName = `reconciliation-${safeCode}-${timestamp}.xlsx`;
      tempDirectory = await mkdtemp(join(tmpdir(), 'reconciliation-cron-'));
      const outputPath = join(tempDirectory, fileName);
      await writeFile(outputPath, output);
      const uploaded =
        await this.directusService.uploadReconciliationOutputFileFromPath(
          outputPath,
          fileName,
        );
      this.logger.log(`Đã upload file đối soát lên Directus: ${uploaded.id}`);
      await this.auditLogService.recordSystemEvent('cron_success', {
        code,
        outputFileId: uploaded.id,
      });
    } catch (error) {
      const message =
        error instanceof Error ? error.message : 'Lỗi không xác định.';
      this.logger.error(`Cron đối soát thất bại: ${message}`);
      await this.auditLogService.recordSystemEvent('cron_failure', {
        message,
      });
    } finally {
      if (tempDirectory) {
        try {
          await rm(tempDirectory, { recursive: true, force: true });
        } catch (error) {
          this.logger.error(
            `Không xóa được thư mục tạm cron: ${
              error instanceof Error ? error.message : 'Lỗi không xác định.'
            }`,
          );
        }
      }
      this.isRunning = false;
    }
  }

  private async downloadExcel(url: string): Promise<Buffer> {
    const fileUrl = new URL(url);
    if (fileUrl.protocol !== 'https:') {
      throw new Error('URL tải file Excel phải sử dụng HTTPS.');
    }

    const response = await fetch(fileUrl, {
      signal: AbortSignal.timeout(60_000),
      redirect: 'error',
    });
    if (!response.ok) {
      throw new Error(`Tải file Excel thất bại: HTTP ${response.status}.`);
    }

    const contentLength = Number(response.headers.get('content-length'));
    if (contentLength > MAX_FILE_SIZE) {
      throw new Error(`File Excel tải về vượt quá giới hạn ${MAX_FILE_SIZE / (1024 * 1024)} MB.`);
    }
    if (!response.body) {
      throw new Error('Response tải file Excel không có dữ liệu.');
    }

    const reader = response.body.getReader();
    const chunks: Uint8Array[] = [];
    let totalSize = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) {
        break;
      }
      totalSize += value.byteLength;
      if (totalSize > MAX_FILE_SIZE) {
        await reader.cancel();
        throw new Error(`File Excel tải về vượt quá giới hạn ${MAX_FILE_SIZE / (1024 * 1024)} MB.`);
      }
      chunks.push(value);
    }

    const buffer = Buffer.concat(chunks);
    if (buffer.length < 4 || buffer.subarray(0, 2).toString() !== 'PK') {
      throw new Error('File tải về không phải file Excel .xlsx hợp lệ.');
    }
    return buffer;
  }

  private toUploadedFile(
    originalname: string,
    buffer: Buffer,
  ): UploadedExcelFile {
    return { originalname, buffer };
  }

}
