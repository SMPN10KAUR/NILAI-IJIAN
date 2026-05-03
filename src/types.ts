export interface Student {
  id: string;
  name: string;
  nisn: string;
  school: string;
  class?: string;
  gender?: 'L' | 'P';
}

export interface RaporScore {
  subject: string;
  sumatif: number;
  uts: number;
  harian: number;
  tugas: number;
  average?: number;
}

export interface IjazahScore {
  subject: string;
  tertulis: number;
  performa: number;
  portofolio: number;
  kombinasi: number;
  average?: number;
}
