import { Module } from '@nestjs/common';
import { DbModule } from '../db/db.module';
import { ReconciliationController } from './reconciliation.controller';
import { CronJobService } from './cron-job.service';
import { ReconciliationService } from './reconciliation.service';
import { ReconciliationJobService } from './reconciliation-job.service';

@Module({
  imports: [DbModule],
  controllers: [ReconciliationController],
  providers: [
    ReconciliationService,
    ReconciliationJobService,
  ], //CronJobService
})
export class ReconciliationModule {}
