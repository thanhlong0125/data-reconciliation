import {
  BadRequestException,
  Body,
  Controller,
  HttpException,
  HttpCode,
  HttpStatus,
  Get,
  Logger,
  NotFoundException,
  Param,
  Post,
  Query,
  Req,
  Res,
  UploadedFile,
  UploadedFiles,
  UseInterceptors,
} from '@nestjs/common';
import {
  FileFieldsInterceptor,
  FileInterceptor,
} from '@nestjs/platform-express';
import type { Request, Response } from 'express';
import { randomUUID } from 'node:crypto';
import { parsePagination } from '../common/pagination';
import { MongoLogService } from '../db/mongo-log.service';
import { B2StorageService } from './B2Storage.service';
import { ReconciliationService } from './reconciliation.service';
import type { DateRange } from './reconciliation.service';
import { UploadedExcelFile } from '../public/uploaded-excel-file.type';

interface ReconciliationRequestBody {
  code?: string;
  fromDate?: string;
  toDate?: string;
  validationId?: string;
}

interface ReconciliationFiles {
  partnerFile?: UploadedExcelFile[];
  afcFile?: UploadedExcelFile[];
}

interface AsyncReconciliationResponse {
  success: true;
  status: 'processing';
  jobId: string;
  message: string;
}

interface ReconciliationValidationResponse {
  success: true;
  status: 'validated';
  validationId: string;
  message: string;
}

interface CachedReconciliation {
  owner: string;
  output: Buffer;
  partnerFile: UploadedExcelFile;
  afcFile: UploadedExcelFile;
  code: number;
  dateRange: DateRange;
  expiresAt: number;
  cleanupTimer: ReturnType<typeof setTimeout>;
}

type AsyncJobStatus = 'processing' | 'completed' | 'failed';

interface AsyncJob {
  owner: string;
  status: AsyncJobStatus;
  fileId?: string;
  error?: string;
  expiresAt?: number;
}

interface AsyncJobStatusResponse {
  jobId: string;
  status: AsyncJobStatus;
  message: string;
  downloadUrl?: string;
  error?: string;
}

interface AsyncReconciliationInput {
  outputPromise: Promise<Buffer>;
  partnerFile: UploadedExcelFile;
  afcFile: UploadedExcelFile;
  code: number;
  dateRange: DateRange;
  owner?: string;
}

interface ValidatedReconciliationRequest {
  partnerFile: UploadedExcelFile;
  afcFile: UploadedExcelFile;
  code: number;
  dateRange: DateRange;
}

function isValidDate(value: string): boolean {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) {
    return false;
  }

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  return (
    date.getUTCFullYear() === year &&
    date.getUTCMonth() === month - 1 &&
    date.getUTCDate() === day
  );
}

function getCurrentDateInVietnam(): string {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Ho_Chi_Minh',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).format(new Date());
}

@Controller('reconciliation')
export class ReconciliationController {
  private readonly logger = new Logger(ReconciliationController.name);
  private readonly validatedReconciliations = new Map<
    string,
    CachedReconciliation
  >();
  private readonly asyncJobs = new Map<string, AsyncJob>();
  private validationsInProgress = 0;
  private readonly validationTtlMs = 10 * 60 * 1000;
  private readonly maxPendingValidations = 2;

  constructor(
    private readonly reconciliationService: ReconciliationService,
    private readonly mongoLogService: MongoLogService,
    private readonly b2StorageService: B2StorageService,
  ) { }

  @Get('codes')
  getCodes(): Promise<Array<{ code: number; name: string }>> {
    return this.reconciliationService.getCodes();
  }

  @Get('codes/:code')
  getCodeConfig(@Param('code') codeValue: string) {
    const code = Number(codeValue);
    if (!Number.isInteger(code)) {
      throw new BadRequestException('Mã code không hợp lệ.');
    }

    return this.reconciliationService.getCodeConfig(code);
  }   

  @Post('upload')
  @UseInterceptors(
    FileInterceptor('file', {
      limits: { fileSize: 70 * 1024 * 1024, files: 1 },
    }),
  )
  async uploadFile(
    @UploadedFile() file: UploadedExcelFile | undefined,
    @Body() body: { type?: string },
    @Req() request: Request,
  ): Promise<{
    filename: string;
    id: string;
    key: string;
    links: string[];
    size: number;
    contentType: string;
  }> {
    try {
      if (!file) {
        throw new BadRequestException(
          'Vui lòng gửi một file trong field "file".',
        );
      }
      const result = await this.reconciliationService.storeUploadedFile(
        file,
        request.ip,
      );
      await this.mongoLogService.recordUserAction(
        request.ip,
        'upload_file',
        { filename: result.filename, key: result.key },
      );
      return result;
    } catch (error) {
      await this.mongoLogService.recordSystemEvent('upload_failed', {
        filename: file?.originalname,
        userKey: request.ip,
        message:
          error instanceof Error ? error.message : 'Lỗi không xác định.',
      });
      throw error;
    }
  }

  @Get('download/:id')
  async download(
    @Param('id') id: string,
    @Res() res: Response,
  ) {
    const file = await this.reconciliationService.getFile(id);

    const body = await this.b2StorageService.downloadFile(file.key);

    res.set({
      'Content-Type': file.mimeType,
      'Content-Disposition': `attachment; filename="${encodeURIComponent(file.originalName)}"`,
    });

    body.pipe(res);
  }

  @Get('list-uploaded-files')
  async listUploadedFiles(
    @Req() request: Request,
    @Query('page') page?: string,
    @Query('limit') limit?: string,
  ) {
    return this.mongoLogService.getUploadedFiles(
      request.ip,
      parsePagination(page, limit),
    );
  }

  @Post('readfile/validate')
  @UseInterceptors(
    FileFieldsInterceptor(
      [
        { name: 'partnerFile', maxCount: 1 },
        { name: 'afcFile', maxCount: 1 },
      ],
      { limits: { fileSize: 70 * 1024 * 1024, files: 2 } },
    ),
  )
  async validateReconciliationFiles(
    @UploadedFiles() files: ReconciliationFiles,
    @Body() body: ReconciliationRequestBody,
    @Req() request: Request,
  ): Promise<ReconciliationValidationResponse> {
    this.removeExpiredValidations();
    if (
      this.validatedReconciliations.size + this.validationsInProgress >=
      this.maxPendingValidations
    ) {
      throw new HttpException(
        'Đang có nhiều yêu cầu kiểm tra file. Vui lòng thử lại sau.',
        HttpStatus.TOO_MANY_REQUESTS,
      );
    }

    this.validationsInProgress++;
    try {
      const { partnerFile, afcFile, code, dateRange } =
        this.validateReconciliationRequest(files, body);
      const { outputPromise } =
        await this.reconciliationService.checkCodeAndHandle(
          afcFile,
          partnerFile,
          code,
          dateRange,
          true,
        );
      const output = await outputPromise;
      const validationId = randomUUID();
      const expiresAt = Date.now() + this.validationTtlMs;
      const cleanupTimer = setTimeout(() => {
        this.validatedReconciliations.delete(validationId);
      }, this.validationTtlMs);
      cleanupTimer.unref?.();
      this.validatedReconciliations.set(validationId, {
        owner: request.ip || 'unknown',
        output,
        partnerFile,
        afcFile,
        code,
        dateRange,
        expiresAt,
        cleanupTimer,
      });

      return {
        success: true,
        status: 'validated',
        validationId,
        message: 'File hợp lệ. Có thể bắt đầu đối soát.',
      };
    } finally {
      this.validationsInProgress--;
    }
  }

  @Post('readfile')
  @UseInterceptors(
    FileFieldsInterceptor(
      [
        { name: 'partnerFile', maxCount: 1 },
        { name: 'afcFile', maxCount: 1 },
      ],
      { limits: { fileSize: 70 * 1024 * 1024, files: 2 } },
    ),
  )

  async filterRefunds(
    @UploadedFiles() files: ReconciliationFiles,
    @Body() body: ReconciliationRequestBody,
    @Res() response: Response,
    @Req() request: Request,
  ): Promise<void> {
    const validationId = body?.validationId?.trim();
    const output = validationId
      ? await this.handleValidatedSyncReconciliationRequest(
          validationId,
          request,
        )
      : await this.handleSyncReconciliationRequest(files, body, request);
    response
      .set({
        'Content-Type':
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition':
          'attachment; filename="ket-qua-doi-soat.xlsx"',
      })
      .end(output);
  }

  @Post('readfile/async')
  // @HttpCode(HttpStatus.OK)
  @HttpCode(HttpStatus.ACCEPTED)
  @UseInterceptors(
    FileFieldsInterceptor(
      [
        { name: 'partnerFile', maxCount: 1 },
        { name: 'afcFile', maxCount: 1 },
      ],
      { limits: { fileSize: 70 * 1024 * 1024, files: 2 } },
    ),
  )

  startReconciliationJob(
    @UploadedFiles() files: ReconciliationFiles,
    @Body() body: ReconciliationRequestBody,
    @Req() request: Request,
  ): Promise<AsyncReconciliationResponse> {
    return this.handleAsyncReconciliationRequest(files, body, request);
  }

  @Get('readfile/async/:jobId')
  getAsyncReconciliationStatus(
    @Param('jobId') jobId: string,
    @Req() request: Request,
  ): AsyncJobStatusResponse {
    this.removeExpiredAsyncJobs();
    const job = this.asyncJobs.get(jobId);
    if (!job || job.owner !== (request.ip || 'unknown')) {
      throw new NotFoundException('Không tìm thấy job đối soát.');
    }

    if (job.status === 'completed' && job.fileId) {
      return {
        jobId,
        status: job.status,
        message: 'Đối soát và upload file đã hoàn tất.',
        downloadUrl: `/reconciliation/download/${job.fileId}`,
      };
    }

    return {
      jobId,
      status: job.status,
      message:
        job.status === 'failed'
          ? 'Không thể hoàn tất đối soát.'
          : 'Đang tạo workbook và upload lên B2...',
      ...(job.error ? { error: job.error } : {}),
    };
  }

  private validateReconciliationRequest(
    files: ReconciliationFiles,
    body: ReconciliationRequestBody,
  ): ValidatedReconciliationRequest {
    const partnerFile = files?.partnerFile?.[0];
    const afcFile = files?.afcFile?.[0];
    const code = Number(body?.code);
    if (!partnerFile || !afcFile) {
      throw new BadRequestException(
        'Vui lòng tải lên đủ partnerFile và afcFile.',
      );
    }
    if (!Number.isInteger(code)) {
      throw new BadRequestException('Vui lòng chọn mã đối soát hợp lệ.');
    }

    let fromDate = body?.fromDate?.trim() ?? '';
    let toDate = body?.toDate?.trim() ?? '';
    if (!isValidDate(fromDate) || !isValidDate(toDate)) {
      fromDate = '';
      toDate = getCurrentDateInVietnam();
    }
    if (fromDate > toDate) {
      throw new BadRequestException('Từ ngày không được sau ngày kết thúc.');
    }

    return {
      partnerFile,
      afcFile,
      code,
      dateRange: { fromDate, toDate },
    };
  }

  private removeExpiredValidations(): void {
    const now = Date.now();
    for (const [validationId, validation] of this.validatedReconciliations) {
      if (validation.expiresAt <= now) {
        clearTimeout(validation.cleanupTimer);
        this.validatedReconciliations.delete(validationId);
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

  private async handleSyncReconciliationRequest(
    files: ReconciliationFiles,
    body: ReconciliationRequestBody,
    request: Request,
  ): Promise<Buffer> {
    const { partnerFile, afcFile, code, dateRange } =
      this.validateReconciliationRequest(files, body);
    const output = await this.reconciliationService.checkCodeAndHandle(
      afcFile,
      partnerFile,
      code,
      dateRange,
    );
    await this.mongoLogService.recordUserAction(
      request.ip,
      'reconciliation',
      {
        code,
        fromDate: dateRange.fromDate,
        toDate: dateRange.toDate,
        partnerFilename: partnerFile.originalname,
        afcFilename: afcFile.originalname,
      },
    );
    return output;
  }

  private async handleValidatedSyncReconciliationRequest(
    validationId: string,
    request: Request,
  ): Promise<Buffer> {
    const validated = this.consumeValidatedReconciliation(
      validationId,
      request.ip,
    );
    await this.mongoLogService.recordUserAction(
      request.ip,
      'reconciliation',
      {
        code: validated.code,
        fromDate: validated.dateRange.fromDate,
        toDate: validated.dateRange.toDate,
        partnerFilename: validated.partnerFile.originalname,
        afcFilename: validated.afcFile.originalname,
      },
    );
    return validated.output;
  }

  private async handleAsyncReconciliationRequest(
    files: ReconciliationFiles,
    body: ReconciliationRequestBody,
    request: Request,
  ): Promise<AsyncReconciliationResponse> {
    const validationId = body?.validationId?.trim();
    let input: AsyncReconciliationInput;
    if (validationId) {
      const validated = this.consumeValidatedReconciliation(
        validationId,
        request.ip,
      );
      input = {
        outputPromise: Promise.resolve(validated.output),
        partnerFile: validated.partnerFile,
        afcFile: validated.afcFile,
        code: validated.code,
        dateRange: validated.dateRange,
        owner: request.ip,
      };
    } else {
      const { partnerFile, afcFile, code, dateRange } =
        this.validateReconciliationRequest(files, body);
      const { outputPromise } =
        await this.reconciliationService.checkCodeAndHandle(
          afcFile,
          partnerFile,
          code,
          dateRange,
          true,
        );
      input = {
        outputPromise,
        partnerFile,
        afcFile,
        code,
        dateRange,
        owner: request.ip,
      };
    }

    this.removeExpiredAsyncJobs();
    const jobId = randomUUID();
    const job: AsyncJob = {
      owner: request.ip || 'unknown',
      status: 'processing',
    };
    this.asyncJobs.set(jobId, job);

    void this.persistAsyncReconciliation(
      input.outputPromise,
      input.afcFile,
      input.partnerFile,
      input.code,
      input.dateRange,
      input.owner,
    )
      .then((fileId) => {
        job.fileId = fileId;
        job.status = 'completed';
        job.expiresAt = Date.now() + 30 * 60 * 1000;
      })
      .catch((error: unknown) => {
        job.status = 'failed';
        job.error =
          error instanceof Error ? error.message : 'Lỗi không xác định.';
        job.expiresAt = Date.now() + 30 * 60 * 1000;
        this.logger.error(
          `Upload nền cho mã ${input.code} thất bại: ${job.error}`,
        );
      });

    return {
      success: true,
      status: 'processing',
      jobId,
      message: 'Đã nhận yêu cầu. Đang upload file lên B2.',
    };
  }

  private removeExpiredAsyncJobs(): void {
    const now = Date.now();
    for (const [jobId, job] of this.asyncJobs) {
      if (job.expiresAt !== undefined && job.expiresAt <= now) {
        this.asyncJobs.delete(jobId);
      }
    }
  }

  private async persistAsyncReconciliation(
    outputPromise: Promise<Buffer>,
    afcFile: UploadedExcelFile,
    partnerFile: UploadedExcelFile,
    code: number,
    dateRange: DateRange,
    owner: string | undefined,
  ): Promise<string> {
    try {
      const output = await outputPromise;
      const name = `reconciliation-${randomUUID()}.xlsx`;
      const storedFile = await this.b2StorageService.uploadFile({
        originalname: name,
        mimetype:
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        size: output.byteLength,
        buffer: output,
      });

      let fileId: string;
      try {
        fileId = await this.mongoLogService.recordUploadedFile({
          name,
          links: [storedFile.url],
          status: 'reconciled',
          key: storedFile.key,
          userKey: owner,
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

      void this.mongoLogService
        .recordUserAction(owner, 'reconciliation', {
          code,
          fromDate: dateRange.fromDate,
          toDate: dateRange.toDate,
          partnerFilename: partnerFile.originalname,
          afcFilename: afcFile.originalname,
        })
        .catch((error: unknown) => {
          this.logger.error(
            `Không ghi được log đối soát: ${
              error instanceof Error ? error.message : 'Lỗi không xác định.'
            }`,
          );
        });
      return fileId;
    } catch (error) {
      const message =
        error instanceof Error ? error.message : 'Lỗi không xác định.';
      this.logger.error(
        `Đối soát nền cho mã ${code} thất bại: ${message}`,
        error instanceof Error ? error.stack : undefined,
      );
      try {
        await this.mongoLogService.recordSystemEvent(
          'async_reconciliation_failed',
          {
            code,
            fromDate: dateRange.fromDate,
            toDate: dateRange.toDate,
            partnerFilename: partnerFile.originalname,
            afcFilename: afcFile.originalname,
            userKey: owner,
            message,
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
      throw error;
    }
  }
}
