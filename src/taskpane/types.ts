export type FindingCategory = "table" | "image" | "reference" | "document" | "ai";

export type FindingSeverity = "info" | "warning" | "error";

export interface Finding {
  id: string;
  category: FindingCategory;
  severity: FindingSeverity;
  title: string;
  description: string;
  targetLabel: string;
  suggestion?: string;
}

export interface ScanSummary {
  tableCount: number;
  imageCount: number;
  referenceCount: number;
}

export interface DocumentScannerResult {
  summary: ScanSummary;
  findings: Finding[];
  hints: string[];
}

export type ScanStatus = "idle" | "scanning" | "ready" | "error";
