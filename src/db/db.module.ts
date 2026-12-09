import { Module } from '@nestjs/common';
import { AuditLogService } from './audit-log.service';
import { DirectusService } from './directus.service';
import { MongoHttpExceptionFilter } from './mongo-http-exception.filter';
import { MongoLogService } from './mongo-log.service';

@Module({
  providers: [
    MongoLogService,
    DirectusService,
    AuditLogService,
    MongoHttpExceptionFilter,
  ],
  exports: [
    MongoLogService,
    DirectusService,
    AuditLogService,
    MongoHttpExceptionFilter,
  ],
})
export class DbModule {}
