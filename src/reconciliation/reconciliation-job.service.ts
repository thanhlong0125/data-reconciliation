import {
  ConflictException,
  HttpException,
  HttpStatus,
  Injectable,
  Logger,
  NotFoundException,
  OnModuleDestroy,
  OnModuleInit,
} from '@nestjs/common';
import { randomUUID } from 'node:crypto';
import { MongoLogService } from '../db/mongo-log.service';
import type { UploadedExcelFile } from '../public/uploaded-excel-file.type';
import { ReconciliationService } from './reconciliation.service';
import type { DateRange } from './reconciliation.service';

type JobState = 'queued' | 'processing' | 'completed' | 'failed';

interface ReconciliationJob {
  id: string;
  owner: string;
  state: JobState;
  output?: Buffer;
  error?: string;
  expiresAt?: number;
}

interface ReconciliationJobInput {
  afcFile: UploadedExcelFile;
  partnerFile: UploadedExcelFile;
  code: number;
  dateRange: DateRange;
  owner?: string;
}

const JOB_RESULT_RETENTION_MS = 30 * 60 * 1000;
const MAX_PENDING_JOBS = 1;

interface PendingJob {
  job: ReconciliationJob;
  input: ReconciliationJobInput;
}

@Injectable()
export class ReconciliationJobService
  implements OnModuleInit, OnModuleDestroy
{
  private readonly logger = new Logger(ReconciliationJobService.name);
  private readonly jobs = new Map<string, ReconciliationJob>();
  private readonly pendingJobs: PendingJob[] = [];
  private isProcessing = false;
  private cleanupInterval: ReturnType<typeof setInterval> | undefined;

  constructor(
    private readonly reconciliationService: ReconciliationService,
    private readonly mongoLogService: MongoLogService,
  ) {}

  onModuleInit(): void {
    this.cleanupInterval = setInterval(
      () => this.removeExpiredJobs(),
      60 * 1000,
    );
    this.cleanupInterval.unref?.();
  }

  onModuleDestroy(): void {
    if (this.cleanupInterval) {
      clearInterval(this.cleanupInterval);
      this.cleanupInterval = undefined;
    }
  }

  submit(input: ReconciliationJobInput): { jobId: string; status: JobState } {
    this.removeExpiredJobs();
    if (this.pendingJobs.length >= MAX_PENDING_JOBS) {
      throw new HttpException(
        'Hàng chờ đối soát đã đầy. Vui lòng thử lại sau.',
        HttpStatus.TOO_MANY_REQUESTS,
      );
    }

    const job: ReconciliationJob = {
      id: randomUUID(),
      owner: input.owner || 'unknown',
      state: 'queued',
    };
    this.jobs.set(job.id, job);
    this.pendingJobs.push({ job, input });
    this.processNextJob();

    return { jobId: job.id, status: job.state };
  }

  getStatus(
    jobId: string,
    owner?: string,
  ): { jobId: string; status: JobState; error?: string } {
    this.removeExpiredJobs();
    const job = this.getOwnedJob(jobId, owner);
    return {
      jobId: job.id,
      status: job.state,
      ...(job.error ? { error: job.error } : {}),
    };
  }

  getOutput(jobId: string, owner?: string): Buffer {
    this.removeExpiredJobs();
    const job = this.getOwnedJob(jobId, owner);
    if (job.state !== 'completed' || !job.output) {
      throw new ConflictException('File đối soát chưa sẵn sàng để tải.');
    }
    return job.output;
  }

  private async processJob(
    job: ReconciliationJob,
    input: ReconciliationJobInput,
  ): Promise<void> {
    job.state = 'processing';
    try {
      job.output = await this.reconciliationService.checkCodeAndHandle(
        input.afcFile,
        input.partnerFile,
        input.code,
        input.dateRange,
      );
      job.state = 'completed';
      void this.mongoLogService
        .recordUserAction(input.owner, 'reconciliation', {
          code: input.code,
          fromDate: input.dateRange.fromDate,
          toDate: input.dateRange.toDate,
          partnerFilename: input.partnerFile.originalname,
          afcFilename: input.afcFile.originalname,
        })
        .catch((error: unknown) => {
          const message =
            error instanceof Error ? error.message : 'Lỗi không xác định.';
          this.logger.error(`Không ghi được log đối soát: ${message}`);
        });
    } catch (error) {
      job.state = 'failed';
      job.error =
        error instanceof Error ? error.message : 'Lỗi không xác định.';
      this.logger.error(
        `Job ${job.id} thất bại: ${job.error}`,
        error instanceof Error ? error.stack : undefined,
      );
    } finally {
      job.expiresAt = Date.now() + JOB_RESULT_RETENTION_MS;
      this.isProcessing = false;
      this.processNextJob();
    }
  }

  private processNextJob(): void {
    if (this.isProcessing) {
      return;
    }

    const pending = this.pendingJobs.shift();
    if (!pending) {
      return;
    }

    this.isProcessing = true;
    void this.processJob(pending.job, pending.input);
  }

  private getOwnedJob(jobId: string, owner?: string): ReconciliationJob {
    const job = this.jobs.get(jobId);
    if (!job || job.owner !== (owner || 'unknown')) {
      throw new NotFoundException('Không tìm thấy job đối soát.');
    }
    return job;
  }

  private removeExpiredJobs(): void {
    const now = Date.now();
    for (const [jobId, job] of this.jobs) {
      if (job.expiresAt !== undefined && job.expiresAt <= now) {
        this.jobs.delete(jobId);
      }
    }
  }
}
