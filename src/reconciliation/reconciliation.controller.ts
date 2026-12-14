import {
  BadRequestException,
  Body,
  Controller,
  HttpCode,
  HttpStatus,
  Get,
  NotFoundException,
  Param,
  Post,
  Query,
  Req,
  Res,
} from '@nestjs/common';
import { pipeline } from 'node:stream/promises';
import type { Request, Response } from 'express';
import { parsePagination } from '../common/pagination';
import { DirectusService } from '../db/directus.service';
import { MongoLogService } from '../db/mongo-log.service';
import { ReconciliationService } from './reconciliation.service';
import type {
  AsyncJobStatusResponse,
  AsyncReconciliationResponse,
  ReconciliationRequestBody,
  ReconciliationValidationResponse,
} from './reconciliation.service';

@Controller('reconciliation')
export class ReconciliationController {
  constructor(
    private readonly reconciliationService: ReconciliationService,
    private readonly mongoLogService: MongoLogService,
    private readonly directusService: DirectusService,
  ) {}

  @Get('codes')
  getCodes(): Promise<Array<{ code: string; name: string }>> {
    return this.reconciliationService.getCodes();
  }

  @Get('records')
  listReconciliationRecords() {
    return this.directusService.listReconciliationRecordOptions();
  }

  @Get('codes/:id')
  getCodeConfig(@Param('id') idValue: string) {
    const id = idValue.trim();
    if (!id) {
      throw new BadRequestException('ID cấu hình không hợp lệ.');
    }

    return this.reconciliationService.getCodeConfig(id);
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

  @Get('directus-folders')
  listDirectusReconciliationFolders() {
    return this.directusService.listReconciliationInputFolders();
  }

  @Get('directus-files')
  listDirectusReconciliationFiles(@Query('folderId') folderId?: string) {
    const selectedFolderId = folderId?.trim();
    if (!selectedFolderId) {
      throw new BadRequestException('Vui lòng chọn thư mục Directus.');
    }
    return this.directusService.listReconciliationInputFiles(selectedFolderId);
  }

  @Get('directus-config-test/:id')
  async getDirectusConfigTestItem(
    @Param('id') id: string,
  ): Promise<Record<string, unknown>> {
    const [item] = await this.directusService.readItems<
      Record<string, unknown>
    >('reconciliation', {
      'filter[id][_eq]': id,
      limit: 1,
    });
    if (!item) {
      throw new NotFoundException(
        `Không tìm thấy item Directus reconciliation có ID ${id}.`,
      );
    }

    return item;
  }

  @Get('directus-config-test-by-id/:id')
  async getDirectusConfigByIdTest(
    @Param('id') id: string,
  ): Promise<Record<string, unknown>> {
    return this.directusService.getReconciliationConfigById(id);
  }

  @Get('directus-files/:id/download')
  async downloadDirectusReconciliationFile(
    @Param('id') id: string,
    @Res() response: Response,
  ): Promise<void> {
    const file = await this.directusService.openReconciliationOutputFile(id);
    response.set({
      'Content-Type': file.contentType,
      'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(file.name)}`,
    });
    await pipeline(file.body, response);
  }

  @Post('readfile/validate')
  async validateReconciliationFiles(
    @Body() body: ReconciliationRequestBody,
    @Req() request: Request,
  ): Promise<ReconciliationValidationResponse> {
    return this.reconciliationService.validateReconciliationFiles(
      body,
      request.ip,
    );
  }

  @Post('readfile/async')
  @HttpCode(HttpStatus.ACCEPTED)
  startReconciliationJob(
    @Body() body: ReconciliationRequestBody,
    @Req() request: Request,
  ): Promise<AsyncReconciliationResponse> {
    return this.reconciliationService.startReconciliationJob(
      body,
      request.ip,
    );
  }

  @Get('readfile/async/:jobId')
  getAsyncReconciliationStatus(
    @Param('jobId') jobId: string,
    @Req() request: Request,
  ): AsyncJobStatusResponse {
    return this.reconciliationService.getAsyncReconciliationStatus(
      jobId,
      request.ip,
    );
  }
}
