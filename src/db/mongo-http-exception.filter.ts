import {
  ArgumentsHost,
  Catch,
  ExceptionFilter,
  HttpException,
  Injectable,
  Logger,
} from '@nestjs/common';
import type { Request, Response } from 'express';
import { AuditLogService } from './audit-log.service';

@Catch()
@Injectable()
export class MongoHttpExceptionFilter implements ExceptionFilter {
  private readonly logger = new Logger(MongoHttpExceptionFilter.name);

  constructor(private readonly auditLogService: AuditLogService) {}

  async catch(exception: unknown, host: ArgumentsHost): Promise<void> {
    const context = host.switchToHttp();
    const request = context.getRequest<Request>();
    const response = context.getResponse<Response>();
    const statusCode =
      exception instanceof HttpException ? exception.getStatus() : 500;
    const message =
      exception instanceof Error ? exception.message : 'Lỗi không xác định.';
    if (statusCode >= 500) {
      this.logger.error(
        `${request.method} ${request.path} failed: ${message}`,
        exception instanceof Error ? exception.stack : undefined,
      );
    }
    const isUploadValidationError =
      statusCode < 500 &&
      (request.path === '/reconciliation/upload' ||
        request.path === '/reconciliation/readfile' ||
        request.path === '/reconciliation/readfile/validate' ||
        request.path === '/reconciliation/readfile/async');

    await this.auditLogService.recordSystemEvent(
      isUploadValidationError ? 'upload_validation_error' : 'api_error',
      {
        method: request.method,
        path: request.path,
        statusCode,
        message,
        userKey: request.ip,
      },
    );

    if (exception instanceof HttpException) {
      response.status(statusCode).json(exception.getResponse());
      return;
    }

    response
      .status(statusCode)
      .json({ statusCode, message: 'Internal server error' });
  }
}
