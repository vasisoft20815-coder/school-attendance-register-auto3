export type SessionStatus = 'P' | 'A' | 'WH' | 'GH' | 'OH' | '';

export interface DayAttendance {
  fn: SessionStatus;
  an: SessionStatus;
}

export interface Student {
  id: string; // unique identifier (could be admNo + name)
  sNo: string;
  admNo: string;
  name: string;
  standard: string;
  section: string;
  attendance: Record<number, DayAttendance>;
}
