import {
  BadGatewayException,
  Injectable,
  Logger,
  NotFoundException,
  OnModuleInit,
  ServiceUnavailableException,
} from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { createReadStream } from 'node:fs';
import { Readable } from 'node:stream';
import { randomUUID } from 'node:crypto';

interface DirectusResponse<T> {
  data: T;
}

interface DirectusErrorResponse {
  errors?: Array<{ message?: string }>;
  error?: string;
}

export interface DirectusFolder {
  id: string;
  name: string;
  parent?: string | null;
}

interface DirectusFileRecord {
  id: string;
  filename_download: string;
  title?: string | null;
  type?: string | null;
  filesize?: number | string;
  uploaded_on?: string | null;
  folder: string | null;
}

export interface DirectusExcelFile {
  id: string;
  name: string;
  size: number;
  uploadedAt: string | null;
}

export interface DirectusStoredFile {
  id: string;
  name: string;
}

export interface DirectusReconciliationRecordOption {
  id: string;
  name: string;
  config: string;
}

export interface DirectusReconciliationRecordFiles {
  config: string;
  file1: string;
  file2: string;
}

@Injectable()
export class DirectusService implements OnModuleInit {
  private readonly logger = new Logger(DirectusService.name);

  constructor(private readonly config: ConfigService) {}

  async listReconciliationItems(): Promise<Array<Record<string, unknown>>> {
    const items = await this.readItems<Record<string, unknown>>('reconciliation', {
      fields: 'config,status',
      limit: 500,
      sort: 'config',
    });
    return items.filter(
      (item) =>
        (typeof item.status !== 'string' || item.status === 'published'),
    );
  }

  async listReconciliationRecordOptions(): Promise<
    DirectusReconciliationRecordOption[]
  > {
    const items = await this.readItems<Record<string, unknown>>(
      'reconciliation',
      {
        fields: 'id,name,config,status',
        limit: 500,
        sort: '-date_created',
        'filter[status][_eq]': 'published',
      },
    );
    return items
      .filter(
        (item) =>
          typeof item.status !== 'string' || item.status === 'published',
      )
      .map((item) => {
        if (
          typeof item.id !== 'string' ||
          typeof item.name !== 'string' ||
          typeof item.config !== 'string' ||
          !item.id.trim() ||
          !item.name.trim() ||
          !item.config.trim()
        ) {
          throw new BadGatewayException(
            'Item reconciliation thiếu id, name hoặc config hợp lệ.',
          );
        }
        return {
          id: item.id.trim(),
          name: item.name.trim(),
          config: item.config.trim(),
        };
      });
  }

  async getReconciliationRecordFiles(
    id: string,
  ): Promise<DirectusReconciliationRecordFiles> {
    const search = new URLSearchParams({
      fields: 'id,status,config,file_1,file_2',
    });
    const item = await this.request<Record<string, unknown>>(
      'GET',
      `/items/reconciliation/${encodeURIComponent(id)}?${search.toString()}`,
    );
    if (!item) {
      throw new NotFoundException(
        `Không tìm thấy item reconciliation có ID "${id}".`,
      );
    }
    if (item.status !== 'published') {
      throw new NotFoundException(
        `Item reconciliation "${id}" chưa được publish hoặc đã bị tắt.`,
      );
    }
    if (typeof item.config !== 'string' || !item.config.trim()) {
      throw new BadGatewayException(
        `Item reconciliation "${id}" thiếu config hợp lệ.`,
      );
    }

    return {
      config: item.config.trim(),
      file1: this.getRelatedFileId(item.file_1, 'file_1', id),
      file2: this.getRelatedFileId(item.file_2, 'file_2', id),
    };
  }

  async openReconciliationRecordFile(
    fileId: string,
  ): Promise<{ id: string; name: string; body: Readable }> {
    const search = new URLSearchParams({
      fields: 'id,filename_download,title,type',
    });
    const file = await this.request<DirectusFileRecord>(
      'GET',
      `/files/${encodeURIComponent(fileId)}?${search.toString()}`,
    );
    if (
      !file ||
      typeof file.filename_download !== 'string' ||
      !file.filename_download.toLowerCase().endsWith('.xlsx')
    ) {
      throw new NotFoundException(
        `Không tìm thấy file Excel hợp lệ có ID "${fileId}".`,
      );
    }

    const response = await this.fetchDirectusAsset(fileId);
    if (!response.body) {
      throw new BadGatewayException('Directus trả về file rỗng.');
    }
    return {
      id: file.id,
      name: file.title?.trim() || file.filename_download,
      body: this.toNodeReadable(response.body),
    };
  }

  async getReconciliationConfigById(
    id: string,
  ): Promise<Record<string, unknown>> {
    const search = new URLSearchParams({
      fields: [
        'id',
        'status',
        'partner_key',
        'partner_time',
        'partner_price',
        'partner_cut_key.*',
        'partner_add_key',
        'afc_time',
        'afc_key',
        'afc_price',
        'afc_cut_key.*',
        'afc_add_key',
        'partner_refund_mode',
      ].join(','),
    });
    const item = await this.request<Record<string, unknown>>(
      'GET',
      `/items/${this.encodeCollection(this.getReconciliationConfigCollection())}/${encodeURIComponent(id)}?${search.toString()}`,
    );
    if (!item) {
      throw new NotFoundException(
        `Không tìm thấy cấu hình Directus có ID "${id}".`,
      );
    }
    if (typeof item.status === 'string' && item.status !== 'published') {
      throw new NotFoundException(
        `Cấu hình Directus "${id}" chưa được publish hoặc đã bị tắt.`,
      );
    }
    return item;
  }

  private async listExcelFilesInFolder(
    folderId: string,
  ): Promise<DirectusExcelFile[]> {
    const search = new URLSearchParams({
      fields: 'id,filename_download,title,type,filesize,uploaded_on,folder',
      limit: '500',
      sort: '-uploaded_on',
      'filter[folder][_eq]': folderId,
    });
    const files = await this.request<DirectusFileRecord[]>(
      'GET',
      `/files?${search.toString()}`,
    );
    if (!Array.isArray(files)) {
      throw new BadGatewayException(
        'Directus không trả về danh sách file hợp lệ.',
      );
    }

    return files
      .filter(
        (file) =>
          typeof file.id === 'string' &&
          typeof file.filename_download === 'string' &&
          file.filename_download.toLowerCase().endsWith('.xlsx'),
      )
      .map((file) => ({
        id: file.id,
        name: file.title?.trim() || file.filename_download,
        size: Number(file.filesize) || 0,
        uploadedAt: file.uploaded_on ?? null,
      }));
  }

  async listReconciliationInputFolders(): Promise<DirectusFolder[]> {
    const rootId =
      this.config
        .get<string>('DIRECTUS_RECONCILIATION_INPUT_FOLDER_ID')
        ?.trim() || ''
    const rootFields = new URLSearchParams({ fields: 'id,name,parent' });
    const rootFolder = await this.request<DirectusFolder>(
      'GET',
      `/folders/${encodeURIComponent(rootId)}?${rootFields.toString()}`,
    );
    if (!rootFolder || rootFolder.id !== rootId) {
      throw new NotFoundException(
        `Không tìm thấy thư mục Directus có ID "${rootId}".`,
      );
    }
    const search = new URLSearchParams({
      'filter[parent][_eq]': rootId,
      fields: 'id,name,parent',
      limit: '500',
      sort: 'name',
    });
    const childFolders = await this.request<DirectusFolder[]>(
      'GET',
      `/folders?${search.toString()}`,
    );
    if (!Array.isArray(childFolders)) {
      throw new BadGatewayException(
        'Directus không trả về danh sách thư mục hợp lệ.',
      );
    }
    return [rootFolder, ...childFolders];
  }

  async listReconciliationInputFiles(
    folderId: string,
  ): Promise<DirectusExcelFile[]> {
    const folders = await this.listReconciliationInputFolders();
    if (!folders.some((folder) => folder.id === folderId)) {
      throw new NotFoundException(
        'Thư mục được chọn không nằm trong thư mục Đối soát.',
      );
    }
    return this.listExcelFilesInFolder(folderId);
  }

  async openReconciliationInputFile(
    fileId: string,
    allowedFolderIds: string[],
  ): Promise<{ id: string; name: string; body: Readable }> {
    const search = new URLSearchParams({
      fields: 'id,filename_download,title,type,folder',
    });
    const file = await this.request<DirectusFileRecord>(
      'GET',
      `/files/${encodeURIComponent(fileId)}?${search.toString()}`,
    );
    if (!file || !file.folder || !allowedFolderIds.includes(file.folder)) {
      throw new NotFoundException(
        'Không tìm thấy file trong thư mục đối soát của Directus.',
      );
    }
    if (
      typeof file.filename_download !== 'string' ||
      !file.filename_download.toLowerCase().endsWith('.xlsx')
    ) {
      throw new BadGatewayException(
        'File được chọn trong Directus không có định dạng .xlsx.',
      );
    }

    const response = await this.fetchDirectusAsset(fileId);
    if (!response.body) {
      throw new BadGatewayException('Directus trả về file rỗng.');
    }
    return {
      id: file.id,
      name: file.filename_download,
      body: this.toNodeReadable(response.body),
    };
  }

  uploadReconciliationOutputFileFromPath(
    filePath: string,
    fileName: string,
  ): Promise<DirectusStoredFile> {
    return this.uploadExcelFileFromPath(
      filePath,
      fileName,
      this.getReconciliationOutputFolderId(),
    );
  }

  openReconciliationOutputFile(fileId: string): Promise<{
    body: Readable;
    name: string;
    contentType: string;
  }> {
    return this.openFile(fileId, this.getReconciliationOutputFolderId());
  }

  async openFile(
    fileId: string,
    expectedFolderId?: string,
  ): Promise<{
    body: Readable;
    name: string;
    contentType: string;
  }> {
    const search = new URLSearchParams({
      fields: 'id,filename_download,title,type,folder',
    });
    const file = await this.request<DirectusFileRecord>(
      'GET',
      `/files/${encodeURIComponent(fileId)}?${search.toString()}`,
    );
    if (!file || typeof file.filename_download !== 'string') {
      throw new NotFoundException('Không tìm thấy file trong Directus.');
    }
    if (expectedFolderId && file.folder !== expectedFolderId) {
      throw new NotFoundException(
        'Không tìm thấy file kết quả trong thư mục Directus.',
      );
    }
    const response = await this.fetchDirectusAsset(fileId);
    if (!response.body) {
      throw new BadGatewayException('Directus trả về file rỗng.');
    }
    return {
      body: this.toNodeReadable(response.body),
      name: file.filename_download,
      contentType:
        file.type ||
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    };
  }

  async uploadExcelFileFromPath(
    filePath: string,
    fileName: string,
    folderId: string,
  ): Promise<DirectusStoredFile> {
    const baseUrl = this.config.get<string>('DIRECTUS_URL')?.trim();
    const token = this.config.get<string>('DIRECTUS_TOKEN')?.trim();
    if (!baseUrl || !token) {
      throw new ServiceUnavailableException(
        'Directus chưa được cấu hình. Cần DIRECTUS_URL và DIRECTUS_TOKEN.',
      );
    }

    const boundary = `----reconciliation-${randomUUID()}`;
    const safeFileName = fileName.replace(/["\r\n]/g, '_');
    const body = Readable.from(
      (async function* () {
        yield Buffer.from(
          `--${boundary}\r\nContent-Disposition: form-data; name="folder"\r\n\r\n${folderId}\r\n`,
        );
        yield Buffer.from(
          `--${boundary}\r\nContent-Disposition: form-data; name="file"; filename="${safeFileName}"\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n`,
        );
        for await (const chunk of createReadStream(filePath)) {
          yield chunk;
        }
        yield Buffer.from(`\r\n--${boundary}--\r\n`);
      })(),
    );

    let endpoint: URL;
    try {
      endpoint = new URL(`${baseUrl.replace(/\/+$/, '')}/files`);
    } catch {
      throw new ServiceUnavailableException('DIRECTUS_URL không hợp lệ.');
    }
    if (endpoint.protocol !== 'http:' && endpoint.protocol !== 'https:') {
      throw new ServiceUnavailableException(
        'DIRECTUS_URL phải sử dụng HTTP hoặc HTTPS.',
      );
    }

    const requestInit: RequestInit & { duplex: 'half' } = {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: 'application/json',
        'Content-Type': `multipart/form-data; boundary=${boundary}`,
      },
      body: Readable.toWeb(body)  as unknown as BodyInit,
      duplex: 'half',
      signal: AbortSignal.timeout(10 * 60 * 1000),
      redirect: 'error',
    };

    let response: Response;
    try {
      response = await fetch(endpoint, requestInit);
    } catch (error) {
      throw new BadGatewayException(
        `Không upload được workbook lên Directus: ${
          error instanceof Error ? error.message : 'Lỗi mạng không xác định.'
        }`,
      );
    }

    if (!response.ok) {
      throw new BadGatewayException(
        `Directus từ chối upload file (HTTP ${response.status}): ${await this.readResponseError(response)}`,
      );
    }

    let result: unknown;
    try {
      result = await response.json();
    } catch {
      throw new BadGatewayException(
        'Directus trả về response upload file không hợp lệ.',
      );
    }
    const data =
      result && typeof result === 'object' && 'data' in result
        ? (result as DirectusResponse<DirectusFileRecord>).data
        : undefined;
    if (!data || typeof data.id !== 'string') {
      throw new BadGatewayException(
        'Directus không trả về ID file vừa upload.',
      );
    }
    return { id: data.id, name: data.title?.trim() || data.filename_download };
  }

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

  private async fetchDirectusAsset(fileId: string): Promise<Response> {
    const baseUrl = this.config.get<string>('DIRECTUS_URL')?.trim();
    const token = this.config.get<string>('DIRECTUS_TOKEN')?.trim();
    if (!baseUrl || !token) {
      throw new ServiceUnavailableException(
        'Directus chưa được cấu hình. Cần DIRECTUS_URL và DIRECTUS_TOKEN.',
      );
    }

    let endpoint: URL;
    try {
      endpoint = new URL(
        `${baseUrl.replace(/\/+$/, '')}/assets/${encodeURIComponent(fileId)}`,
      );
    } catch {
      throw new ServiceUnavailableException('DIRECTUS_URL không hợp lệ.');
    }
    if (endpoint.protocol !== 'http:' && endpoint.protocol !== 'https:') {
      throw new ServiceUnavailableException(
        'DIRECTUS_URL phải sử dụng HTTP hoặc HTTPS.',
      );
    }

    try {
      const response = await fetch(endpoint, {
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: 'application/octet-stream',
        },
        signal: AbortSignal.timeout(10 * 60 * 1000),
        redirect: 'error',
      });
      if (!response.ok) {
        throw new BadGatewayException(
          `Directus không thể tải file (HTTP ${response.status}): ${await this.readResponseError(response)}`,
        );
      }
      return response;
    } catch (error) {
      if (error instanceof BadGatewayException) {
        throw error;
      }
      throw new BadGatewayException(
        `Không tải được file từ Directus: ${
          error instanceof Error ? error.message : 'Lỗi mạng không xác định.'
        }`,
      );
    }
  }

  private toNodeReadable(body: ReadableStream<Uint8Array>): Readable {
    return Readable.from(
      (async function* () {
        const reader = body.getReader();
        try {
          while (true) {
            const chunk = await reader.read();
            if (chunk.done) {
              return;
            }
            yield chunk.value;
          }
        } finally {
          reader.releaseLock();
        }
      })(),
    );
  }

  private async readResponseError(response: Response): Promise<string> {
    const responseText = await response.text();
    try {
      const errorBody = JSON.parse(responseText) as DirectusErrorResponse;
      return (
        errorBody.errors
          ?.map((entry) => entry.message)
          .filter(Boolean)
          .join('; ') ||
        errorBody.error ||
        responseText ||
        response.statusText
      );
    } catch {
      return responseText || response.statusText;
    }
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

  private getReconciliationConfigCollection(): string {
    return (
      this.config
        .get<string>('DIRECTUS_RECONCILIATION_CONFIG_COLLECTION')
        ?.trim() || 'reconciliation_config'
    );
  }

  private getReconciliationOutputFolderId(): string {
    return (
      this.config
        .get<string>('DIRECTUS_RECONCILIATION_OUTPUT_FOLDER_ID')
        ?.trim() || ''
    );
  }

  private getRelatedFileId(
    value: unknown,
    fieldName: string,
    recordId: string,
  ): string {
    const id =
      typeof value === 'string'
        ? value
        : value && typeof value === 'object' && 'id' in value
          ? (value as { id?: unknown }).id
          : undefined;
    if (typeof id !== 'string' || !id.trim()) {
      throw new BadGatewayException(
        `Item reconciliation "${recordId}" thiếu ${fieldName} hợp lệ.`,
      );
    }
    return id.trim();
  }
}
