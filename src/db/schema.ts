import {
  bigint,
  boolean,
  index,
  integer,
  jsonb,
  pgTable,
  serial,
  text,
  timestamp,
} from 'drizzle-orm/pg-core';

export const cloudUsers = pgTable('cloud_users', {
  id: serial('id').primaryKey(),
  uid: text('uid').notNull().unique(),
  email: text('email').notNull().unique(),
  displayName: text('display_name').notNull().default(''),
  isAdmin: boolean('is_admin').notNull().default(false),
  createdAt: timestamp('created_at').defaultNow().notNull(),
  updatedAt: timestamp('updated_at').defaultNow().notNull(),
});

export const authorizedEmails = pgTable('authorized_emails', {
  email: text('email').primaryKey(),
  note: text('note').notNull().default(''),
  addedByUid: text('added_by_uid').notNull(),
  createdAt: timestamp('created_at').defaultNow().notNull(),
});

export const workspaceMeta = pgTable('workspace_meta', {
  workspaceId: text('workspace_id').primaryKey(),
  sohSyncDate: text('soh_sync_date').notNull().default('2026-12-16'),
  prgrSyncDate: text('prgr_sync_date').notNull().default('2026-12-16'),
  hasStartStock: boolean('has_start_stock').notNull().default(false),
  sohBaselineEpoch: bigint('soh_baseline_epoch', { mode: 'number' }),
  sohSourceRowCount: integer('soh_source_row_count'),
  masterPartCount: integer('master_part_count').notNull().default(0),
  prgrCount: integer('prgr_count').notNull().default(0),
  employeeCount: integer('employee_count').notNull().default(0),
  equipCount: integer('equip_count').notNull().default(0),
  warehouseStaff: jsonb('warehouse_staff').$type<string[]>().notNull().default([]),
  signatories: jsonb('signatories').$type<{
    createdBy: string;
    checkedBy: string;
    acknowledgedBy: string;
  }>(),
  moduleUpdates: jsonb('module_updates').$type<Record<string, unknown>>(),
  crewPhoto: text('crew_photo').notNull().default(''),
  supervisorPin: text('supervisor_pin').notNull().default(''),
  updatedByUid: text('updated_by_uid').notNull().default(''),
  updatedAt: timestamp('updated_at').defaultNow().notNull(),
});

export const operatorAccounts = pgTable(
  'operator_accounts',
  {
    username: text('username').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    name: text('name').notNull(),
    role: text('role').notNull(),
    shift: text('shift').notNull().default('DAY SHIFT'),
    pin: text('pin').notNull(),
    signatureUrl: text('signature_url').notNull().default(''),
    updatedByUid: text('updated_by_uid').notNull().default(''),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [index('operator_accounts_ws_idx').on(table.workspaceId)]
);

export const masterParts = pgTable(
  'master_parts',
  {
    id: serial('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    itemNumber: text('item_number').notNull().default(''),
    payload: jsonb('payload').$type<Record<string, unknown>>().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [
    index('master_parts_ws_idx').on(table.workspaceId),
    index('master_parts_item_idx').on(table.workspaceId, table.itemNumber),
  ]
);

export const prgrItems = pgTable(
  'prgr_items',
  {
    id: serial('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    poNumber: text('po_number').notNull().default(''),
    itemNumber: text('item_number').notNull().default(''),
    payload: jsonb('payload').$type<Record<string, unknown>>().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [
    index('prgr_items_ws_idx').on(table.workspaceId),
    index('prgr_items_po_idx').on(table.workspaceId, table.poNumber),
  ]
);

export const employees = pgTable(
  'employees',
  {
    id: serial('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    smaId: text('sma_id').notNull().default(''),
    payload: jsonb('payload').$type<Record<string, unknown>>().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [index('employees_ws_idx').on(table.workspaceId)]
);

export const equipment = pgTable(
  'equipment',
  {
    id: serial('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    eqNumber: text('eq_number').notNull().default(''),
    payload: jsonb('payload').$type<Record<string, unknown>>().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [index('equipment_ws_idx').on(table.workspaceId)]
);

export const grTransactions = pgTable(
  'gr_transactions',
  {
    id: text('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    txDate: text('tx_date').notNull().default(''),
    status: text('status').notNull().default('ACTIVE'),
    createdEpoch: bigint('created_epoch', { mode: 'number' }),
    payload: jsonb('payload').$type<Record<string, unknown>>().notNull(),
    createdByUid: text('created_by_uid').notNull().default(''),
    updatedByUid: text('updated_by_uid').notNull().default(''),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [
    index('gr_tx_ws_idx').on(table.workspaceId),
    index('gr_tx_date_idx').on(table.workspaceId, table.txDate),
  ]
);

export const giTransactions = pgTable(
  'gi_transactions',
  {
    id: text('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    txDate: text('tx_date').notNull().default(''),
    status: text('status').notNull().default('ACTIVE'),
    createdEpoch: bigint('created_epoch', { mode: 'number' }),
    payload: jsonb('payload').$type<Record<string, unknown>>().notNull(),
    createdByUid: text('created_by_uid').notNull().default(''),
    updatedByUid: text('updated_by_uid').notNull().default(''),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [
    index('gi_tx_ws_idx').on(table.workspaceId),
    index('gi_tx_date_idx').on(table.workspaceId, table.txDate),
  ]
);

export const tandaTerima = pgTable(
  'tanda_terima',
  {
    id: text('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    docNumber: text('doc_number').notNull().default(''),
    txDate: text('tx_date').notNull().default(''),
    status: text('status').notNull().default('ACTIVE'),
    payload: jsonb('payload').$type<Record<string, unknown>>().notNull(),
    createdByUid: text('created_by_uid').notNull().default(''),
    updatedByUid: text('updated_by_uid').notNull().default(''),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [index('ttb_ws_idx').on(table.workspaceId)]
);

export const auditLogs = pgTable(
  'audit_logs',
  {
    id: serial('id').primaryKey(),
    workspaceId: text('workspace_id').notNull().default('site_gag'),
    timestamp: text('timestamp').notNull(),
    action: text('action').notNull(),
    reference: text('reference').notNull(),
    actor: text('actor').notNull(),
    details: text('details').notNull(),
    createdByUid: text('created_by_uid').notNull().default(''),
    createdAt: timestamp('created_at').defaultNow().notNull(),
  },
  (table) => [index('audit_logs_ws_idx').on(table.workspaceId)]
);

export const workspaceModules = pgTable('workspace_modules', {
  workspaceId: text('workspace_id').primaryKey(),
  lubricantData: jsonb('lubricant_data').$type<Record<string, unknown> | null>(),
  fuelData: jsonb('fuel_data').$type<Record<string, unknown> | null>(),
  extraData: jsonb('extra_data').$type<Record<string, unknown> | null>(),
  updatedByUid: text('updated_by_uid').notNull().default(''),
  updatedAt: timestamp('updated_at').defaultNow().notNull(),
});
