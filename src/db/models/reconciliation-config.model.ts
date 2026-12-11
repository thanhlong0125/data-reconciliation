import type { Document, ObjectId } from 'mongodb';

export interface CutKeyConfig {
  key: string;
  index: number;
}

export enum RefundHandlingMode {
  REMOVE_ONLY = 'REMOVE_ONLY',
  PAIR = 'PAIR',
}

export interface ReconciliationConfig {
  name: string;
  partner: {
    key: string;
    price: string;
    time: string;
    ignore?: string;
    refundKeys?: string[];
    refundValues?: string[];
    refundMode?: RefundHandlingMode;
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
  active?: boolean;
}

export interface ReconciliationConfigDocument
  extends Document,
    ReconciliationConfig {
  _id?: ObjectId;
  code: number;
  active: boolean;
}
