import {
  Injectable,
  Logger,
  OnModuleDestroy,
} from '@nestjs/common';
import { DirectusService } from './directus.service';

const LOG_COLLECTION = 'Reconciliation_logs';

@Injectable()
export class AuditLogService implements OnModuleDestroy {
  private readonly logger = new Logger(AuditLogService.name);

  constructor(private readonly directusService: DirectusService) {}

  async onModuleDestroy(): Promise<void> {
    await this.recordSystemEvent('application_stopped');
  }

  async recordUserAction(
    userKey: string | undefined,
    action: string,
    details: Record<string, unknown>,
  ): Promise<void> {
    await this.writeLog(action, {
      type: 'user_action',
      userKey: userKey || 'unknown',
      details,
    });
  }

  async recordSystemEvent(
    event: string,
    details: Record<string, unknown> = {},
  ): Promise<void> {
    await this.writeLog(event, {
      type: 'system_event',
      details,
    });
  }

  private async writeLog(
    action: string,
    description: Record<string, unknown>,
  ): Promise<void> {
    try {
      await this.directusService.createItem(LOG_COLLECTION, {
        action,
        description: JSON.stringify(description),
      });
    } catch (error) {
      const message =
        error instanceof Error ? error.message : 'Lỗi không xác định.';
      this.logger.error(
        `Không ghi được log Directus "${action}": ${message}`,
        error instanceof Error ? error.stack : undefined,
      );
    }
  }
}
