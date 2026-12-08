import {
  BadRequestException,
  Body,
  Controller,
  HttpCode,
  HttpStatus,
  Get,
  Logger,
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
}

interface ReconciliationFiles {
  partnerFile?: UploadedExcelFile[];
  afcFile?: UploadedExcelFile[];
}

interface AsyncReconciliationResponse {
  success: true;
  // status: 'uploaded';
  status: 'processing';
  message: string;
  // link: string;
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

@Controller('reconciliation')
export class ReconciliationController {
  private readonly logger = new Logger(ReconciliationController.name);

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
    const output = await this.handleSyncReconciliationRequest(
      files,
      body,
      request,
    );
    response
      .set({
        'Content-Type':
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition':
          'attachment; filename="doi-soat-1-1.xlsx"',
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

    const fromDate = body?.fromDate?.trim() ?? '';
    const toDate = body?.toDate?.trim() ?? '';
    if (!isValidDate(fromDate) || !isValidDate(toDate)) {
      throw new BadRequestException(
        'Vui lòng nhập Từ ngày và Đến ngày hợp lệ.',
      );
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

  private async handleAsyncReconciliationRequest(
    files: ReconciliationFiles,
    body: ReconciliationRequestBody,
    request: Request,
  ): Promise<AsyncReconciliationResponse> {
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
    // const link = await this.persistAsyncReconciliation(
    //   outputPromise,
    //   afcFile,
    //   partnerFile,
    //   code,
    //   dateRange,
    //   request.ip,
    // );
    void this.persistAsyncReconciliation(
      outputPromise,
      afcFile,
      partnerFile,
      code,
      dateRange,
      request.ip,
    ).catch((error: unknown) => {
      this.logger.error(
        `Upload nền cho mã ${code} thất bại: ${
          error instanceof Error ? error.message : 'Lỗi không xác định.'
        }`,
      );
    });
    // return {
    //   success: true,
    //   status: 'uploaded',
    //   message: 'Đối soát thành công, file đã được tải lên B2.',
    //   link,
    // };
    return {
      success: true,
      status: 'processing',
      message: 'Đã nhận yêu cầu. File sẽ được lưu lên B2 sau khi xử lý xong.',
    };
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

      try {
        await this.mongoLogService.recordUploadedFile({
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
      return storedFile.url;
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
