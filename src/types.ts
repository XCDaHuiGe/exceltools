export type Tab = "merge" | "split";

export interface MergeFile {
  file: File;
  id: string;
}

export interface SplitConfig {
  sheetName: string;
  startRow: number;
  columnIdx: number;
}

export interface ProgressState {
  percent: number;
  message: string;
}

export type UpdateProgress = (percent: number, message: string) => void;
