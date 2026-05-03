import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import { Student, RaporScore, IjazahScore } from './types';

export const exportRaporToPDF = (student: Student, scores: RaporScore[]) => {
  const doc = new jsPDF();
  
  doc.setFontSize(18);
  doc.text('LAPORAN NILAI RAPOR SEMESTER 6', 105, 15, { align: 'center' });
  
  doc.setFontSize(12);
  doc.text(`Nama: ${student.name}`, 14, 30);
  doc.text(`Kelas: ${student.class || '-'}`, 14, 37);
  doc.text(`NISN: ${student.nisn}`, 14, 44);
  doc.text(`Sekolah: ${student.school}`, 14, 51);

  const tableData = scores.map(s => [
    s.subject,
    s.sumatif,
    s.uts,
    s.harian,
    s.tugas,
    s.average?.toFixed(2) || '0'
  ]);

  autoTable(doc, {
    startY: 60,
    head: [['Mata Pelajaran', 'Sumatif', 'UTS', 'Harian', 'Tugas', 'Rata-rata']],
    body: tableData,
  });

  doc.save(`Rapor_${student.name}.pdf`);
};

export const exportIjazahToPDF = (student: Student, scores: IjazahScore[]) => {
  const doc = new jsPDF();
  
  doc.setFontSize(18);
  doc.text('LAPORAN NILAI IJAZAH', 105, 15, { align: 'center' });
  
  doc.setFontSize(12);
  doc.text(`Nama: ${student.name}`, 14, 30);
  doc.text(`Kelas: ${student.class || '-'}`, 14, 37);
  doc.text(`NISN: ${student.nisn}`, 14, 44);
  doc.text(`Sekolah: ${student.school}`, 14, 51);

  const tableData = scores.map(s => [
    s.subject,
    s.tertulis,
    s.performa,
    s.portofolio,
    s.kombinasi,
    s.average?.toFixed(2) || '0'
  ]);

  autoTable(doc, {
    startY: 60,
    head: [['Mata Pelajaran', 'Tertulis', 'Performa', 'Portofolio', 'Kombinasi', 'Rata-rata']],
    body: tableData,
  });

  doc.save(`Ijazah_${student.name}.pdf`);
};
