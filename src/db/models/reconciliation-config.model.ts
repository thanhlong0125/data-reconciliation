import type { Document, ObjectId } from 'mongodb';

export interface CutKeyConfig {
  key: string;
  index: number;
}

export type RefundHandlingMode = 'REMOVE_ONLY' | 'PAIR';

export interface RefundHandlingConfig {
  key?: string;
  active: boolean;
  mode?: RefundHandlingMode;
}

export interface ReconciliationConfigDocument extends Document {
  _id?: ObjectId;
  code: number;
  name: string;
  partner: {
    key: string;
    price: string;
    time: string;
    ignore?: string;
    refundHandling?: RefundHandlingConfig;
    cutKey?: CutKeyConfig;
  };
  afc: {
    key: string;
    price: string;
    time: string;
    addKey?: string;
    cutKey?: CutKeyConfig;
  };
  ignoreFailedPartnerTransactions?: boolean;
  active: boolean;
}
