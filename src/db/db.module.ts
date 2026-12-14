import { Module } from '@nestjs/common';
import { AuditLogService } from './audit-log.service';
import { DirectusService } from './directus.service';
import { ApiHttpExceptionFilter } from './api-http-exception.filter';

@Module({
  providers: [
    DirectusService,
    AuditLogService,
    ApiHttpExceptionFilter,
  ],
  exports: [
    DirectusService,
    AuditLogService,
    ApiHttpExceptionFilter,
  ],
})
export class DbModule {}
