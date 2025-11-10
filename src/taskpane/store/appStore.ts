import { create } from "zustand";
import { DocumentScannerResult, Finding, ScanStatus, ScanSummary } from "../types";

interface AppStoreState {
  scanStatus: ScanStatus;
  summary: ScanSummary;
  findings: Finding[];
  hints: string[];
  errorMessage: string | null;
  lastRun: string | null;
  startScan: () => void;
  completeScan: (result: DocumentScannerResult) => void;
  failScan: (message: string) => void;
  reset: () => void;
}

const createDefaultSummary = (): ScanSummary => ({
  tableCount: 0,
  imageCount: 0,
  referenceCount: 0,
});

const useAppStore = create<AppStoreState>((set) => ({
  scanStatus: "idle",
  summary: createDefaultSummary(),
  findings: [],
  hints: [],
  errorMessage: null,
  lastRun: null,
  startScan: () =>
    set((state) => ({
      ...state,
      scanStatus: "scanning",
      errorMessage: null,
    })),
  completeScan: (result) =>
    set({
      scanStatus: "ready",
      summary: result.summary,
      findings: result.findings,
      hints: result.hints,
      errorMessage: null,
      lastRun: new Date().toLocaleString(),
    }),
  failScan: (message) =>
    set((state) => ({
      ...state,
      scanStatus: "error",
      errorMessage: message,
    })),
  reset: () =>
    set({
      scanStatus: "idle",
      summary: createDefaultSummary(),
      findings: [],
      hints: [],
      errorMessage: null,
      lastRun: null,
    }),
}));

export default useAppStore;
