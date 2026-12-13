import { createContext, useContext } from 'react';
import type {
  ExcelSheetsMap,
  LainLainRangeConfig,
  MonitoringColumnsConfig,
  ParColumnsConfig,
  PencairanColumnsConfig,
  RekapSheetConfig,
  TableCustomizationEntry,
  TableCustomizationsMap,
  UserProfile,
} from '../types/branch';

export interface TableCustomizationBranchOverrides {
  parColumns?: ParColumnsConfig;
  monitoringColumns?: MonitoringColumnsConfig;
  pencairanColumns?: PencairanColumnsConfig;
  bulananConfig?: RekapSheetConfig;
  tahunanConfig?: RekapSheetConfig;
  lainLainRange?: LainLainRangeConfig;
}

export interface TableCustomizationContextValue {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  cloudAccessStatus?: string;
  /** Strictly true ONLY for Manajer Cabang (hidden from Staf Lapang, Asmen, MSA/FSA, Tamu) */
  canCustomizeTables: boolean;
  tableCustomizations: TableCustomizationsMap;
  saveTableCustomization: (
    tableId: string,
    entry: TableCustomizationEntry,
    extraConfig?: TableCustomizationBranchOverrides
  ) => Promise<void> | void;
  resetTableCustomization: (
    tableId: string,
    extraConfig?: TableCustomizationBranchOverrides
  ) => Promise<void> | void;
  getCustomHeader: (
    tableId: string,
    colKey: string,
    defaultLabel: string
  ) => string;
}

const DEFAULT_EMPTY_SHEETS: ExcelSheetsMap = {
  'DETAIL PAR': [],
  'DETAIL MONITORING': [],
  'DETAIL PENCAIRAN DAN TPK': [],
  ADM: [],
  BULANAN: [],
  TAHUNAN: [],
  'LAIN-LAIN': [],
  SPL: [],
  CTAP: [],
  MASTER: [],
};

const DEFAULT_EMPTY_PROFILE: UserProfile = {
  name: '',
  nik: '',
  position: '',
  idTitle: '',
  role: '',
  accessMode: 'SELECTED',
  assignedStaff: '',
  saveSession: false,
  motivation: '',
  lastUpdate: '',
};

const defaultContextValue: TableCustomizationContextValue = {
  sheets: DEFAULT_EMPTY_SHEETS,
  profile: DEFAULT_EMPTY_PROFILE,
  cloudAccessStatus: undefined,
  canCustomizeTables: false,
  tableCustomizations: {},
  saveTableCustomization: () => {},
  resetTableCustomization: () => {},
  getCustomHeader: (_tableId, _colKey, defaultLabel) => defaultLabel,
};

export const TableCustomizationContext =
  createContext<TableCustomizationContextValue>(defaultContextValue);

export function useTableCustomization() {
  return useContext(TableCustomizationContext);
}
