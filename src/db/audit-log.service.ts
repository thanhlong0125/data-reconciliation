import { Injectable, Logger } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { DirectusService } from './directus.service';
import { MongoLogService } from './mongo-log.service';

type LogProvider = 'mongo' | 'directus';

@Injectable()
export class AuditLogService {
  private readonly logger = new Logger(AuditLogService.name);
  private readonly provider: LogProvider;

  constructor(
    config: ConfigService,
    private readonly mongoLogService: MongoLogService,
    private readonly directusService: DirectusService,
  ) {
    const configuredProvider =
      config.get<string>('LOG_STORAGE_PROVIDER')?.trim().toLowerCase() ||
      'mongo';
    if (configuredProvider !== 'mongo' && configuredProvider !== 'directus') {
      throw new Error(
        'LOG_STORAGE_PROVIDER phải là "mongo" hoặc "directus".',
      );
    }
    this.provider = configuredProvider;
    if (this.provider === 'directus') {
      const directusUrl = config.get<string>('DIRECTUS_URL')?.trim();
      const directusToken = config.get<string>('DIRECTUS_TOKEN')?.trim();
      if (!directusUrl || !directusToken) {
        throw new Error(
          'LOG_STORAGE_PROVIDER=directus yêu cầu DIRECTUS_URL và DIRECTUS_TOKEN.',
        );
      }

      let endpoint: URL;
      try {
        endpoint = new URL(directusUrl);
      } catch {
        throw new Error('DIRECTUS_URL không hợp lệ.');
      }
      if (endpoint.protocol !== 'http:' && endpoint.protocol !== 'https:') {
        throw new Error('DIRECTUS_URL phải sử dụng HTTP hoặc HTTPS.');
      }
    }
  }

  async recordUserAction(
    userKey: string | undefined,
    action: string,
    details: Record<string, unknown>,
  ): Promise<void> {
    if (this.provider === 'mongo') {
      await this.mongoLogService.recordUserAction(userKey, action, details);
      return;
    }

    try {
      await this.directusService.recordUserAction(userKey, action, details);
    } catch (error) {
      this.logDirectusFailure('user action', error);
    }
  }

  async recordSystemEvent(
    event: string,
    details: Record<string, unknown> = {},
  ): Promise<void> {
    if (this.provider === 'mongo') {
      await this.mongoLogService.recordSystemEvent(event, details);
      return;
    }

    try {
      await this.directusService.recordSystemEvent(event, details);
    } catch (error) {
      this.logDirectusFailure(`system event "${event}"`, error);
    }
  }

  private logDirectusFailure(operation: string, error: unknown): void {
    const message =
      error instanceof Error ? error.message : 'Lỗi không xác định.';
    this.logger.error(`Không ghi được ${operation} lên Directus: ${message}`);
  }
}
