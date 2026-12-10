import {
  InternalServerErrorException,
  Injectable,
  Logger,
  OnModuleDestroy,
  OnModuleInit,
} from '@nestjs/common';
import { MongoClient } from 'mongodb';
import type { Db, Document } from 'mongodb';
import { createPaginatedResult } from '../common/pagination';
import type {
  PaginatedResult,
  PaginationOptions,
} from '../common/pagination';
import type { SystemLogDocument } from './models/system-log.model';
import type { UserLogDocument } from './models/user-log.model';
import type { UploadedFileDocument } from './models/uploaded-file.model';

type LogDetails = Document;
type LogDocument = UserLogDocument | SystemLogDocument;

const LOG_RETENTION_SECONDS = 10 * 24 * 60 * 60;

@Injectable()
export class MongoLogService implements OnModuleInit, OnModuleDestroy {
  private readonly logger = new Logger(MongoLogService.name);
  private client: MongoClient | undefined;
  private database: Db | undefined;

  async onModuleInit(): Promise<void> {
    const uri = process.env.MONGODB_URI?.trim();
    if (!uri) {
      this.logger.warn('MONGODB_URI chưa cấu hình; MongoDB service đang tắt.');
      return;
    }

    const client = new MongoClient(uri, { serverSelectionTimeoutMS: 10_000 });
    this.client = client;
    try {
      await client.connect();
      const database = client.db(
        process.env.MONGODB_DATABASE?.trim() || 'data-reconciliation',
      );
      this.database = database;
      await Promise.all([
        database
          .collection<UserLogDocument>('user_logs')
          .createIndex(
            { createdAt: 1 },
            { expireAfterSeconds: LOG_RETENTION_SECONDS },
          ),
        database
          .collection<SystemLogDocument>('system_logs')
          .createIndex(
            { createdAt: 1 },
            { expireAfterSeconds: LOG_RETENTION_SECONDS },
          ),
      ]);
      this.logger.log('Đã kết nối MongoDB.');
    } catch (error) {
      await client.close();
      this.client = undefined;
      this.database = undefined;
      throw error;
    }
  }

  async onModuleDestroy(): Promise<void> {
    const client = this.client;
    if (!client) {
      return;
    }

    if (
      process.env.LOG_STORAGE_PROVIDER?.trim().toLowerCase() !== 'directus'
    ) {
      await this.recordSystemEvent('application_stopped');
    }
    await client.close();
    this.client = undefined;
    this.database = undefined;
  }
  async getUploadedFiles(
    userKey: string | undefined,
    pagination: PaginationOptions,
  ): Promise<PaginatedResult<UploadedFileDocument>> {
    if (!this.database) {
      throw new InternalServerErrorException(
        'MongoDB chưa kết nối; không thể lấy danh sách file đã upload.',
      );
    }

    const collection =
      this.database.collection<UploadedFileDocument>('uploaded_files');
    const filter = { userKey: userKey || 'unknown' };
    const [files, total] = await Promise.all([
      collection
        .find(filter)
        .sort({ uploadedAt: -1, _id: -1 })
        .skip(pagination.skip)
        .limit(pagination.limit)
        .toArray(),
      collection.countDocuments(filter),
    ]);

    return createPaginatedResult(files, total, pagination);
  }

  async recordUserAction(
    userKey: string | undefined,
    action: string,
    details: LogDetails,
  ): Promise<void> {
    await this.insertLog('user_logs', {
      userKey: userKey || 'unknown',
      action,
      details,
      createdAt: new Date(),
    });
  }

  async recordSystemEvent(
    event: string,
    details: LogDetails = {},
  ): Promise<void> {
    await this.insertLog('system_logs', {
      event,
      details,
      createdAt: new Date(),
    });
  }

  private async insertLog(
    collectionName: 'user_logs' | 'system_logs',
    log: LogDocument,
  ): Promise<void> {
    if (!this.database) {
      return;
    }

    try {
      await this.database
        .collection<LogDocument>(collectionName)
        .insertOne(log);
    } catch (error) {
      const message =
        error instanceof Error ? error.message : 'Lỗi không xác định.';
      this.logger.error(`Không ghi được ${collectionName}: ${message}`);
    }
  }
}
