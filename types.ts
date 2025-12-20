
export interface EvaluationMetadata {
  category: string;
  region: string;
  month: string;
  date: string;
  supervisor: string;
  reportCount: string;
  preparedBy?: string;
}

export interface ActivityRow {
  index: string | number;
  activity: string;
  maxScore: number;
  excellent: number;
  good: number;
  low: number;
  bad: number;
  awardedScore: number;
  dailyScores: (string | number)[];
}

export interface EvaluationData {
  sheetName: string;
  metadata: EvaluationMetadata;
  activities: ActivityRow[];
  totalAwarded: number;
  notes: string;
}

export interface HeaderItemConfig {
  label: string;
  color: string;
  textColor: string;
}

export interface TableHeaderConfig {
  activity: HeaderItemConfig;
  max: HeaderItemConfig;
  excellent: HeaderItemConfig;
  good: HeaderItemConfig;
  low: HeaderItemConfig;
  bad: HeaderItemConfig;
  awarded: HeaderItemConfig;
  days: HeaderItemConfig;
}

export type ReportLayoutType = 'horizontal' | 'vertical';
