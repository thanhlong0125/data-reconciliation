import {
  BadGatewayException,
  Injectable,
  Logger,
  OnModuleDestroy,
  OnModuleInit,
  ServiceUnavailableException,
} from '@nestjs/common';
import { ConfigService } from '@nestjs/config';

interface DirectusResponse<T> {
  data: T;
}

interface DirectusErrorResponse {
  errors?: Array<{ message?: string }>;
  error?: string;
}

@Injectable()
export class DirectusService implements OnModuleInit, OnModuleDestroy {
  private readonly logger = new Logger(DirectusService.name);

  constructor(private readonly config: ConfigService) {}

  async onModuleInit(): Promise<void> {
    if (
      this.config
        .get<string>('LOG_STORAGE_PROVIDER')
        ?.trim()
        .toLowerCase() !== 'directus'
    ) {
      return;
    }

    const baseUrl = this.config.get<string>('DIRECTUS_URL')?.trim();
    const token = this.config.get<string>('DIRECTUS_TOKEN')?.trim();
    if (!baseUrl || !token) {
      throw new ServiceUnavailableException(
        'Directus chưa được cấu hình. Cần DIRECTUS_URL và DIRECTUS_TOKEN.',
      );
    }

    let healthUrl: URL;
    try {
      healthUrl = new URL(
        `${baseUrl.replace(/\/+$/, '')}/server/health`,
      );
    } catch {
      throw new ServiceUnavailableException('DIRECTUS_URL không hợp lệ.');
    }
    if (healthUrl.protocol !== 'http:' && healthUrl.protocol !== 'https:') {
      throw new ServiceUnavailableException(
        'DIRECTUS_URL phải sử dụng HTTP hoặc HTTPS.',
      );
    }

    let response: Response;
    try {
      response = await fetch(healthUrl, {
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: 'application/json',
        },
        signal: AbortSignal.timeout(15_000),
        redirect: 'error',
      });
    } catch (error) {
      const message =
        error instanceof Error ? error.message : 'Lỗi mạng không xác định.';
      this.logger.error(`Không kết nối được Directus: ${message}`);
      throw new ServiceUnavailableException(
        `Không kết nối được Directus: ${message}`,
      );
    }

    if (!response.ok) {
      this.logger.error(
        `Health check Directus thất bại: HTTP ${response.status}.`,
      );
      throw new ServiceUnavailableException(
        `Health check Directus thất bại: HTTP ${response.status}.`,
      );
    }

    this.logger.log(`Đã kết nối Directus tại ${healthUrl.origin}.`);
  }

  async onModuleDestroy(): Promise<void> {
    if (
      this.config
        .get<string>('LOG_STORAGE_PROVIDER')
        ?.trim()
        .toLowerCase() !== 'directus'
    ) {
      return;
    }

    try {
      await this.recordSystemEvent('application_stopped');
    } catch (error) {
      this.logger.error(
        `Không ghi được log tắt ứng dụng lên Directus: ${
          error instanceof Error ? error.message : 'Lỗi không xác định.'
        }`,
      );
    }
  }

  async readItems<T>(
    collection: string,
    query: Record<string, string | number | boolean> = {},
  ): Promise<T[]> {
    const search = new URLSearchParams();
    Object.entries(query).forEach(([key, value]) => {
      search.set(key, String(value));
    });
    const queryString = search.toString();
    const data = await this.request<unknown>(
      'GET',
      `/items/${this.encodeCollection(collection)}${
        queryString ? `?${queryString}` : ''
      }`,
    );
    if (!Array.isArray(data)) {
      throw new BadGatewayException(
        'Directus không trả về danh sách items hợp lệ.',
      );
    }
    return data as T[];
  }

  async createItem<T>(
    collection: string,
    item: Record<string, unknown>,
  ): Promise<T> {
    const data = await this.request<unknown>(
      'POST',
      `/items/${this.encodeCollection(collection)}`,
      item,
    );
    if (data === undefined) {
      throw new BadGatewayException('Directus không trả về item vừa tạo.');
    }
    return data as T;
  }

  async updateItem<T>(
    collection: string,
    id: string | number,
    item: Record<string, unknown>,
  ): Promise<T> {
    const data = await this.request<unknown>(
      'PATCH',
      `/items/${this.encodeCollection(collection)}/${encodeURIComponent(String(id))}`,
      item,
    );
    if (data === undefined) {
      throw new BadGatewayException('Directus không trả về item vừa cập nhật.');
    }
    return data as T;
  }

  async deleteItem(collection: string, id: string | number): Promise<void> {
    await this.request<unknown>(
      'DELETE',
      `/items/${this.encodeCollection(collection)}/${encodeURIComponent(String(id))}`,
    );
  }

  async recordUserAction(
    userKey: string | undefined,
    action: string,
    details: Record<string, unknown>,
  ): Promise<void> {
    await this.createItem('log_action', {
      log_type: 'user_action',
      user_key: userKey || 'unknown',
      action,
      details,
    });
  }

  async recordSystemEvent(
    event: string,
    details: Record<string, unknown> = {},
  ): Promise<void> {
    await this.createItem('log_action', {
      log_type: 'system_event',
      event,
      details,
      created_at: new Date().toISOString(),
    });
  }

  private async request<T>(
    method: string,
    path: string,
    item?: Record<string, unknown>,
  ): Promise<T | undefined> {
    const baseUrl = this.config.get<string>('DIRECTUS_URL')?.trim();
    const token = this.config.get<string>('DIRECTUS_TOKEN')?.trim();
    if (!baseUrl || !token) {
      throw new ServiceUnavailableException(
        'Directus chưa được cấu hình. Cần DIRECTUS_URL và DIRECTUS_TOKEN.',
      );
    }

    let endpoint: URL;
    try {
      endpoint = new URL(`${baseUrl.replace(/\/+$/, '')}${path}`);
    } catch {
      throw new ServiceUnavailableException('DIRECTUS_URL không hợp lệ.');
    }
    if (endpoint.protocol !== 'http:' && endpoint.protocol !== 'https:') {
      throw new ServiceUnavailableException(
        'DIRECTUS_URL phải sử dụng HTTP hoặc HTTPS.',
      );
    }
    const headers = new Headers({
      Authorization: `Bearer ${token}`,
      Accept: 'application/json',
    });
    const init: RequestInit = { method, headers };
    if (item) {
      headers.set('Content-Type', 'application/json');
      init.body = JSON.stringify(item);
    }

    let response: Response;
    try {
      response = await fetch(endpoint, {
        ...init,
        signal: AbortSignal.timeout(15_000),
        redirect: 'error',
      });
    } catch (error) {
      throw new BadGatewayException(
        `Không kết nối được Directus: ${
          error instanceof Error ? error.message : 'Lỗi mạng không xác định.'
        }`,
      );
    }

    if (!response.ok) {
      const responseText = await response.text();
      let directusMessage = responseText;
      try {
        const errorBody = JSON.parse(responseText) as DirectusErrorResponse;
        directusMessage =
          errorBody.errors?.map((entry) => entry.message).filter(Boolean).join('; ') ||
          errorBody.error ||
          responseText;
      } catch {
        directusMessage = responseText;
      }

      throw new BadGatewayException(
        `Directus trả về HTTP ${response.status}: ${
          directusMessage || response.statusText
        }`,
      );
    }

    if (response.status === 204) {
      return undefined;
    }

    let result: unknown;
    try {
      result = await response.json();
    } catch {
      throw new BadGatewayException(
        'Directus trả về JSON không hợp lệ.',
      );
    }
    if (
      !result ||
      typeof result !== 'object' ||
      !('data' in result)
    ) {
      throw new BadGatewayException(
        'Directus trả về response không đúng định dạng.',
      );
    }
    return (result as DirectusResponse<T>).data;
  }

  private encodeCollection(collection: string): string {
    const normalized = collection.trim();
    if (!normalized) {
      throw new ServiceUnavailableException(
        'Tên collection Directus không được để trống.',
      );
    }
    return encodeURIComponent(normalized);
  }
}
