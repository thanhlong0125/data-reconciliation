import type { Document, ObjectId } from 'mongodb';

export interface CutKeyConfig {
  key: string;
  index: string;
}

export enum RefundHandlingMode {
  REMOVE_ONLY = 'REMOVE_ONLY',
  PAIR = 'PAIR',
  IGNORE = 'IGNORE',
}

export interface PartnerStatusRule {
  keys: string[];
  values: string[];
  mode: RefundHandlingMode;
}

export interface ReconciliationConfig {
  name: string;
  partner: {
    key: string;
    price: string;
    time: string;
    ignore?: string;
    statusRules?: PartnerStatusRule[];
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
