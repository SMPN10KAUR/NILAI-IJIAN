import { useState, useRef } from 'react';
import { 
  GraduationCap, 
  FileText, 
  User, 
  Download, 
  Info, 
  Search, 
  LogOut, 
  LayoutDashboard, 
  Users, 
  Menu, 
  BookOpen, 
  Award, 
  ChevronRight, 
  ShieldCheck, 
  School,
  Save,
  Upload,
  Printer,
  CheckCircle2,
  Filter,
  Moon,
  Sun,
  FileSpreadsheet
} from 'lucide-react';
import { motion, AnimatePresence } from 'framer-motion';
import * as XLSX from 'xlsx';
import { Student, RaporScore, IjazahScore } from './types';
import { exportRaporToPDF, exportIjazahToPDF } from './utils';
import { STUDENTS_LIST, StudentData } from './data';

const SUBJECTS = [
  'BAHASA INDONESIA',
  'PABP',
  'MATEMATIKA',
  'PKN',
  'IPA',
  'PRAKARYA',
  'BAHASA INGGRIS',
  'INFORMATIKA',
  'MULOK',
  'IPS',
  'PJOK'
];

const SUBJECT_ABBR: Record<string, string> = {
  'BAHASA INDONESIA': 'B.IND',
  'PABP': 'PABP',
  'MATEMATIKA': 'MTK',
  'PKN': 'PKN',
  'IPA': 'IPA',
  'PRAKARYA': 'PRK',
  'BAHASA INGGRIS': 'B.ING',
  'INFORMATIKA': 'INF',
  'MULOK': 'MLK',
  'IPS': 'IPS',
  'PJOK': 'PJOK'
};

function App() {
  const [isLoggedIn, setIsLoggedIn] = useState(false);
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [loginError, setLoginError] = useState('');
  
  const [activeTab, setActiveTab] = useState<'dashboard' | 'rapor' | 'ijazah' | 'students' | 'rekap'>('dashboard');
  const [rekapType, setRekapType] = useState<'rapor' | 'ijazah'>('rapor');
  const [isSidebarOpen, setIsSidebarOpen] = useState(true);
  const [darkMode, setDarkMode] = useState(false);
  
  const [searchTerm, setSearchTerm] = useState('');
  const [showResults, setShowResults] = useState(false);
  const [selectedClassFilter, setSelectedClassFilter] = useState<string>('SEMUA');
  const [showSaveToast, setShowSaveToast] = useState(false);
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  
  const [student, setStudent] = useState<Student>({
    id: '1',
    name: '',
    nisn: '',
    school: 'SMPN 10 KAUR',
    class: ''
  });

  // Global scores state with LocalStorage persistence
  const [allRaporScores, setAllRaporScores] = useState<Record<string, RaporScore[]>>(() => {
    const saved = localStorage.getItem('smpn10_rapor_data');
    return saved ? JSON.parse(saved) : {};
  });
  
  const [allIjazahScores, setAllIjazahScores] = useState<Record<string, IjazahScore[]>>(() => {
    const saved = localStorage.getItem('smpn10_ijazah_data');
    return saved ? JSON.parse(saved) : {};
  });

  const handleSave = () => {
    if (!student.nisn) return;

    let updatedRapor = { ...allRaporScores };
    let updatedIjazah = { ...allIjazahScores };

    if (activeTab === 'rapor') {
      updatedRapor[student.nisn] = [...raporScores];
      setAllRaporScores(updatedRapor);
      localStorage.setItem('smpn10_rapor_data', JSON.stringify(updatedRapor));
    } else if (activeTab === 'ijazah') {
      updatedIjazah[student.nisn] = [...ijazahScores];
      setAllIjazahScores(updatedIjazah);
      localStorage.setItem('smpn10_ijazah_data', JSON.stringify(updatedIjazah));
    }

    setShowSaveToast(true);
    setTimeout(() => setShowSaveToast(false), 3000);
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws);
      
      console.log('Imported Data:', data);
      alert('Berhasil mengimpor ' + data.length + ' data nilai siswa.');
    };
    reader.readAsBinaryString(file);
  };

  const [raporScores, setRaporScores] = useState<RaporScore[]>(
    SUBJECTS.map(subject => ({
      subject,
      sumatif: 0,
      uts: 0,
      harian: 0,
      tugas: 0,
      average: 0
    }))
  );

  const [ijazahScores, setIjazahScores] = useState<IjazahScore[]>(
    SUBJECTS.map(subject => ({
      subject,
      tertulis: 0,
      performa: 0,
      portofolio: 0,
      kombinasi: 0,
      average: 0
    }))
  );

  const handleLogin = (e: React.FormEvent) => {
    e.preventDefault();
    if (username === 'admin' && password === 'smpn10kaur') {
      setIsLoggedIn(true);
      setLoginError('');
    } else {
      setLoginError('Username atau password salah!');
    }
  };

  const handleLogout = () => {
    setIsLoggedIn(false);
    setActiveTab('dashboard');
  };

  const updateRaporScore = (index: number, field: keyof RaporScore, value: string) => {
    const numValue = parseFloat(value) || 0;
    const newScores = [...raporScores];
    newScores[index] = { ...newScores[index], [field]: numValue };
    const s = newScores[index];
    newScores[index].average = (s.sumatif + s.uts + s.harian + s.tugas) / 4;
    setRaporScores(newScores);
  };

  const updateIjazahScore = (index: number, field: keyof IjazahScore, value: string) => {
    const numValue = parseFloat(value) || 0;
    const newScores = [...ijazahScores];
    newScores[index] = { ...newScores[index], [field]: numValue };
    const s = newScores[index];
    newScores[index].average = (s.tertulis + s.performa + s.portofolio + s.kombinasi) / 4;
    setIjazahScores(newScores);
  };

  const filteredStudents = STUDENTS_LIST.filter(s => 
    s.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
    s.nisn.includes(searchTerm) ||
    s.class.toLowerCase().includes(searchTerm.toLowerCase())
  ).slice(0, 10);

  const selectStudent = (s: StudentData) => {
    setStudent({
      ...student,
      name: s.name,
      nisn: s.nisn,
      class: s.class
    });
    setSearchTerm(s.name);
    setShowResults(false);
  };

  if (!isLoggedIn) {
    return (
      <div className="min-h-screen bg-slate-900 flex items-center justify-center p-4 relative overflow-hidden">
        {/* Background Decorative Circles */}
        <div className="absolute top-[-10%] left-[-10%] w-[40%] h-[40%] bg-blue-600/20 rounded-full blur-3xl animate-pulse"></div>
        <div className="absolute bottom-[-10%] right-[-10%] w-[40%] h-[40%] bg-indigo-600/20 rounded-full blur-3xl animate-pulse" style={{ animationDelay: '1s' }}></div>
        
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="max-w-md w-full"
        >
          <div className="bg-white/10 backdrop-blur-xl border border-white/20 p-8 rounded-3xl shadow-2xl">
            <div className="text-center mb-10">
              <div className="bg-indigo-600 w-20 h-20 rounded-2xl flex items-center justify-center mx-auto mb-6 shadow-lg shadow-indigo-500/50">
                <School className="h-10 w-10 text-white" />
              </div>
              <h1 className="text-3xl font-black text-white tracking-tight mb-2">E-SCORE</h1>
              <p className="text-slate-400 font-medium">SMP NEGERI 10 KAUR</p>
            </div>
            
            <form onSubmit={handleLogin} className="space-y-6">
              <div>
                <label className="block text-sm font-semibold text-slate-300 mb-2">Username Admin</label>
                <div className="relative">
                  <User className="absolute left-3 top-3 h-5 w-5 text-slate-500" />
                  <input 
                    type="text" 
                    value={username}
                    onChange={(e) => setUsername(e.target.value)}
                    className="w-full pl-10 pr-4 py-3 bg-white/5 border border-white/10 rounded-xl focus:ring-2 focus:ring-indigo-500 text-white outline-none transition-all placeholder:text-slate-600"
                    placeholder="Masukkan username"
                    required
                  />
                </div>
              </div>
              
              <div>
                <label className="block text-sm font-semibold text-slate-300 mb-2">Password</label>
                <div className="relative">
                  <ShieldCheck className="absolute left-3 top-3 h-5 w-5 text-slate-500" />
                  <input 
                    type="password" 
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    className="w-full pl-10 pr-4 py-3 bg-white/5 border border-white/10 rounded-xl focus:ring-2 focus:ring-indigo-500 text-white outline-none transition-all placeholder:text-slate-600"
                    placeholder="••••••••"
                    required
                  />
                </div>
              </div>

              {loginError && (
                <motion.p 
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  className="text-red-400 text-sm font-medium text-center"
                >
                  {loginError}
                </motion.p>
              )}

              <button 
                type="submit"
                className="w-full bg-indigo-600 hover:bg-indigo-700 text-white font-bold py-4 rounded-xl transition-all shadow-lg shadow-indigo-600/30 active:scale-95 flex items-center justify-center gap-2"
              >
                MASUK KE SISTEM
                <ChevronRight className="h-5 w-5" />
              </button>
            </form>
            
            <div className="mt-10 text-center text-slate-500 text-xs font-medium uppercase tracking-widest">
              Sistem Penilaian Digital &copy; 2024
            </div>
          </div>
        </motion.div>
      </div>
    );
  }

  return (
    <div className={`min-h-screen flex font-sans transition-colors duration-300 ${darkMode ? 'bg-slate-950 text-slate-100' : 'bg-[#f8fafc] text-slate-900'}`}>
      <style>{`
        @media print {
          body * { visibility: hidden; }
          .print-area, .print-area * { visibility: visible; }
          .print-area { 
            position: absolute; 
            left: 0; 
            top: 0; 
            width: 100%; 
            padding: 20px;
          }
          .no-print { display: none !important; }
          @page { size: A4 landscape; margin: 1cm; }
          table { width: 100%; border-collapse: collapse; margin-bottom: 20px; }
          th, td { border: 1px solid black !important; padding: 4px; text-align: left; font-size: 8pt; }
          th { background-color: #f2f2f2 !important; -webkit-print-color-adjust: exact; }
          h2, h3 { text-align: center; margin-bottom: 10px; }
          .header-info { margin-bottom: 20px; }
          .footer-sign { margin-top: 50px; display: flex; justify-content: flex-end; }
          .sign-box { text-align: center; width: 200px; }
        }
      `}</style>
      
      {/* Sidebar */}
      <aside className={`fixed inset-y-0 left-0 z-50 w-72 bg-slate-900 text-white transition-transform duration-300 ease-in-out lg:relative lg:translate-x-0 no-print ${isSidebarOpen ? 'translate-x-0' : '-translate-x-full'}`}>
        <div className="h-full flex flex-col p-6">
          <div className="flex items-center gap-3 mb-10 px-2">
            <div className="bg-indigo-600 p-2 rounded-lg shadow-lg shadow-indigo-600/20">
              <School className="h-6 w-6 text-white" />
            </div>
            <div>
              <h2 className="text-xl font-black tracking-tight leading-tight">SMPN 10</h2>
              <p className="text-[10px] text-indigo-400 font-bold uppercase tracking-wider">Kabupaten Kaur</p>
            </div>
          </div>

          <nav className="flex-1 space-y-1">
            <NavItem 
              icon={<LayoutDashboard className="h-5 w-5" />} 
              label="Dashboard" 
              active={activeTab === 'dashboard'} 
              onClick={() => setActiveTab('dashboard')} 
            />
            <div className="py-4 px-3 text-[10px] font-black text-slate-500 uppercase tracking-[0.2em]">Penilaian</div>
            <NavItem 
              icon={<FileText className="h-5 w-5" />} 
              label="Rapor Semester 6" 
              active={activeTab === 'rapor'} 
              onClick={() => setActiveTab('rapor')} 
            />
            <NavItem 
              icon={<GraduationCap className="h-5 w-5" />} 
              label="Nilai Ijazah" 
              active={activeTab === 'ijazah'} 
              onClick={() => setActiveTab('ijazah')} 
            />
            <div className="py-4 px-3 text-[10px] font-black text-slate-500 uppercase tracking-[0.2em]">Data Utama</div>
            <NavItem 
              icon={<Users className="h-5 w-5" />} 
              label="Database Siswa" 
              active={activeTab === 'students'} 
              onClick={() => setActiveTab('students')} 
            />
            <NavItem 
              icon={<FileSpreadsheet className="h-5 w-5" />} 
              label="Rekap Nilai" 
              active={activeTab === 'rekap'} 
              onClick={() => setActiveTab('rekap')} 
            />
          </nav>

          <div className="mt-auto pt-6 border-t border-slate-800">
            <button 
              onClick={handleLogout}
              className="flex items-center gap-3 w-full px-4 py-3 rounded-xl text-slate-400 hover:bg-red-500/10 hover:text-red-400 transition-all font-medium"
            >
              <LogOut className="h-5 w-5" />
              Keluar Sistem
            </button>
          </div>
        </div>
      </aside>

      {/* Main Content */}
      <div className="flex-1 flex flex-col min-h-screen relative overflow-hidden">
        {/* Navbar */}
        <header className="sticky top-0 z-40 bg-white/80 backdrop-blur-md border-b border-slate-200 px-6 py-4 flex items-center justify-between">
          <div className="flex items-center gap-4">
            <button 
              onClick={() => setIsSidebarOpen(!isSidebarOpen)}
              className="p-2 hover:bg-slate-100 rounded-lg lg:hidden"
            >
              <Menu className="h-5 w-5 text-slate-600" />
            </button>
            <h1 className="text-lg font-bold text-slate-800 capitalize">
              {activeTab === 'dashboard' ? 'Overview Dashboard' : activeTab.replace('_', ' ')}
            </h1>
          </div>

          <div className="flex items-center gap-6">
            <button 
              onClick={() => setDarkMode(!darkMode)}
              className={`p-2 rounded-xl transition-all ${darkMode ? 'bg-slate-800 text-yellow-400' : 'bg-slate-100 text-slate-600'}`}
              title={darkMode ? 'Aktifkan Light Mode' : 'Aktifkan Dark Mode'}
            >
              {darkMode ? <Sun className="h-5 w-5" /> : <Moon className="h-5 w-5" />}
            </button>
            <div className={`hidden md:flex items-center gap-2 px-3 py-1.5 rounded-full ${darkMode ? 'bg-indigo-900/30 border-indigo-800' : 'bg-indigo-50 border-indigo-100'}`}>
              <span className="w-2 h-2 bg-indigo-500 rounded-full animate-pulse"></span>
              <span className={`text-[10px] font-bold uppercase ${darkMode ? 'text-indigo-300' : 'text-indigo-700'}`}>Admin Mode</span>
            </div>
            <div className={`flex items-center gap-3 pl-6 border-l ${darkMode ? 'border-slate-800' : 'border-slate-200'}`}>
              <div className="text-right hidden sm:block">
                <p className="text-xs font-bold text-slate-800">Administrator</p>
                <p className="text-[10px] text-slate-500">Super Admin</p>
              </div>
              <div className="w-10 h-10 bg-indigo-100 rounded-xl flex items-center justify-center border border-indigo-200">
                <User className="h-5 w-5 text-indigo-600" />
              </div>
            </div>
          </div>
        </header>

        {/* Hidden Print Content */}
        <div className="hidden">
          <div className="print-area">
            <div className="text-center mb-6">
              <h2 className="text-xl font-bold uppercase">Laporan Penilaian Peserta Didik</h2>
              <h3 className="text-lg font-bold uppercase">SMP NEGERI 10 KAUR</h3>
            </div>
            
            <div className="header-info grid grid-cols-2 gap-4 mb-6">
              <div>
                <table className="!border-none !m-0">
                  <tbody className="!border-none">
                    <tr className="!border-none"><td className="!border-none !p-1 w-32">Nama Siswa</td><td className="!border-none !p-1">: {student.name}</td></tr>
                    <tr className="!border-none"><td className="!border-none !p-1">NISN</td><td className="!border-none !p-1">: {student.nisn}</td></tr>
                  </tbody>
                </table>
              </div>
              <div>
                <table className="!border-none !m-0">
                  <tbody className="!border-none">
                    <tr className="!border-none"><td className="!border-none !p-1 w-32">Kelas</td><td className="!border-none !p-1">: {student.class}</td></tr>
                    <tr className="!border-none"><td className="!border-none !p-1">Tahun Pelajaran</td><td className="!border-none !p-1">: 2023/2024</td></tr>
                  </tbody>
                </table>
              </div>
            </div>

            <table className="w-full border-collapse border border-black">
              <thead>
                <tr>
                  <th className="border border-black p-2 text-center w-10">No</th>
                  <th className="border border-black p-2 text-left">Mata Pelajaran</th>
                  {activeTab === 'rapor' ? (
                    <>
                      <th className="border border-black p-2 text-center">Sumatif</th>
                      <th className="border border-black p-2 text-center">UTS</th>
                      <th className="border border-black p-2 text-center">Harian</th>
                      <th className="border border-black p-2 text-center">Tugas</th>
                    </>
                  ) : (
                    <>
                      <th className="border border-black p-2 text-center">Tertulis</th>
                      <th className="border border-black p-2 text-center">Performa</th>
                      <th className="border border-black p-2 text-center">Portofolio</th>
                      <th className="border border-black p-2 text-center">Kombinasi</th>
                    </>
                  )}
                  <th className="border border-black p-2 text-center">Rata-rata</th>
                </tr>
              </thead>
              <tbody>
                {(activeTab === 'rapor' ? raporScores : ijazahScores).map((s: any, idx) => (
                  <tr key={idx}>
                    <td className="border border-black p-2 text-center">{idx + 1}</td>
                    <td className="border border-black p-2">{s.subject}</td>
                    {activeTab === 'rapor' ? (
                      <>
                        <td className="border border-black p-2 text-center">{s.sumatif}</td>
                        <td className="border border-black p-2 text-center">{s.uts}</td>
                        <td className="border border-black p-2 text-center">{s.harian}</td>
                        <td className="border border-black p-2 text-center">{s.tugas}</td>
                      </>
                    ) : (
                      <>
                        <td className="border border-black p-2 text-center">{s.tertulis}</td>
                        <td className="border border-black p-2 text-center">{s.performa}</td>
                        <td className="border border-black p-2 text-center">{s.portofolio}</td>
                        <td className="border border-black p-2 text-center">{s.kombinasi}</td>
                      </>
                    )}
                    <td className="border border-black p-2 text-center font-bold">{s.average?.toFixed(2)}</td>
                  </tr>
                ))}
                <tr>
                  <td colSpan={activeTab === 'rapor' ? 6 : 6} className="border border-black p-3 text-right font-bold uppercase">Rata-Rata Akhir</td>
                  <td className="border border-black p-3 text-center font-black bg-gray-100">
                    {(activeTab === 'rapor' 
                      ? raporScores.reduce((acc, curr) => acc + (curr.average || 0), 0) / raporScores.length
                      : ijazahScores.reduce((acc, curr) => acc + (curr.average || 0), 0) / ijazahScores.length
                    ).toFixed(2)}
                  </td>
                </tr>
              </tbody>
            </table>

            <div className="footer-sign">
              <div className="sign-box">
                <p>Kaur, {new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })}</p>
                <p className="mb-20">Kepala Sekolah,</p>
                <p className="font-bold underline">__________________________</p>
                <p>NIP. .............................</p>
              </div>
            </div>
          </div>
        </div>

        {/* Save Toast Notification */}
        <AnimatePresence>
          {showSaveToast && (
            <motion.div 
              initial={{ opacity: 0, y: -50 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -50 }}
              className="fixed top-24 left-1/2 -translate-x-1/2 z-[60] bg-emerald-600 text-white px-6 py-3 rounded-2xl shadow-2xl flex items-center gap-3 font-bold"
            >
              <CheckCircle2 className="h-5 w-5" />
              Data Nilai Berhasil Disimpan ke Sistem!
            </motion.div>
          )}
        </AnimatePresence>

        <main className="flex-1 p-6 lg:p-8">
          <AnimatePresence mode="wait">
            {activeTab === 'dashboard' && (
              <motion.div 
                key="dashboard"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="space-y-8"
              >
                {/* Welcome Card */}
                <div className="relative overflow-hidden bg-indigo-700 rounded-[2rem] p-8 text-white shadow-2xl shadow-indigo-200">
                  <div className="absolute top-0 right-0 w-64 h-64 bg-indigo-600/30 rounded-full -translate-y-32 translate-x-32 blur-3xl"></div>
                  <div className="relative z-10 flex flex-col md:flex-row items-center justify-between gap-8">
                    <div className="text-center md:text-left">
                      <h2 className="text-3xl font-black mb-2">Selamat Datang di E-Score!</h2>
                      <p className="text-indigo-100 opacity-80 max-w-lg mb-6">
                        Sistem manajemen nilai terpadu SMP Negeri 10 Kaur. Kelola nilai rapor semester 6 dan ijazah siswa dengan lebih cepat, akurat, dan profesional.
                      </p>
                      <div className="flex flex-wrap gap-4 justify-center md:justify-start">
                        <button 
                          onClick={() => setActiveTab('rapor')}
                          className="bg-white text-indigo-700 px-6 py-2.5 rounded-xl font-bold text-sm shadow-xl shadow-indigo-900/20 hover:scale-105 transition-transform"
                        >
                          Input Nilai Rapor
                        </button>
                        <button 
                          onClick={() => setActiveTab('ijazah')}
                          className="bg-indigo-600/50 backdrop-blur-md text-white border border-indigo-400/30 px-6 py-2.5 rounded-xl font-bold text-sm hover:bg-indigo-500 transition-colors"
                        >
                          Input Nilai Ijazah
                        </button>
                      </div>
                    </div>
                    <div className="hidden lg:block">
                      <div className="grid grid-cols-2 gap-4">
                        <StatCard icon={<Users className="h-5 w-5" />} label="Total Siswa" value="69" />
                        <StatCard icon={<Award className="h-5 w-5" />} label="Tingkatan" value="Kelas IX" />
                      </div>
                    </div>
                  </div>
                </div>

                {/* Quick Stats */}
                <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                  <QuickStat icon={<FileText className="text-blue-500" />} label="Rapor Terproses" value="24" color="bg-blue-500/10" />
                  <QuickStat icon={<GraduationCap className="text-purple-500" />} label="Ijazah Selesai" value="18" color="bg-purple-500/10" />
                  <QuickStat icon={<BookOpen className="text-emerald-500" />} label="Mata Pelajaran" value="11" color="bg-emerald-500/10" />
                </div>

                {/* Recent Activity Section */}
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                  <div className="lg:col-span-2 bg-white rounded-[2rem] p-8 border border-slate-200 shadow-sm">
                    <div className="flex items-center justify-between mb-8">
                      <h3 className="text-xl font-black text-slate-800">Daftar Siswa Kelas IX</h3>
                      <button onClick={() => setActiveTab('students')} className="text-indigo-600 font-bold text-xs uppercase tracking-wider hover:underline">Lihat Semua</button>
                    </div>
                    <div className="space-y-4">
                      {STUDENTS_LIST.slice(0, 5).map((s, i) => (
                        <div key={i} className="flex items-center justify-between p-4 rounded-2xl hover:bg-slate-50 transition-colors group">
                          <div className="flex items-center gap-4">
                            <div className="w-12 h-12 rounded-xl bg-slate-100 flex items-center justify-center font-bold text-slate-500 group-hover:bg-indigo-100 group-hover:text-indigo-600 transition-colors">
                              {s.name.charAt(0)}
                            </div>
                            <div>
                              <p className="font-bold text-slate-800">{s.name}</p>
                              <p className="text-xs text-slate-500">NISN: {s.nisn} • Kelas {s.class}</p>
                            </div>
                          </div>
                          <button 
                            onClick={() => {
                              selectStudent(s);
                              setActiveTab('rapor');
                            }}
                            className="p-2 bg-slate-100 text-slate-400 rounded-lg group-hover:bg-indigo-600 group-hover:text-white transition-all"
                          >
                            <ChevronRight className="h-5 w-5" />
                          </button>
                        </div>
                      ))}
                    </div>
                  </div>

                  <div className="bg-white rounded-[2rem] p-8 border border-slate-200 shadow-sm">
                    <h3 className="text-xl font-black text-slate-800 mb-8">Panduan Sistem</h3>
                    <div className="space-y-6">
                      <TipStep number="1" title="Cari Siswa" text="Gunakan fitur pencarian untuk memilih siswa dari database IX-A, B, atau C." />
                      <TipStep number="2" title="Input Nilai" text="Masukkan nilai sesuai kategori (Sumatif, UTS, Harian, dll)." />
                      <TipStep number="3" title="Simpan & Cetak" text="Tinjau hasil perhitungan rata-rata lalu unduh dalam format PDF resmi." />
                    </div>
                  </div>
                </div>
              </motion.div>
            )}

            {(activeTab === 'rapor' || activeTab === 'ijazah') && (
              <motion.div 
                key={activeTab}
                initial={{ opacity: 0, x: 20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: -20 }}
                className="grid grid-cols-1 lg:grid-cols-4 gap-8"
              >
                {/* Selection & Info Panel */}
                <div className="lg:col-span-1 space-y-6">
                  <div className={`rounded-[2rem] shadow-sm border overflow-hidden ${darkMode ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200'}`}>
                    <div className={`p-6 border-b ${darkMode ? 'border-slate-800 bg-slate-800/50' : 'border-slate-100 bg-slate-50/50'}`}>
                      <h2 className={`text-lg font-bold flex items-center gap-2 ${darkMode ? 'text-slate-100' : 'text-slate-800'}`}>
                        <Users className="h-5 w-5 text-indigo-600" />
                        Pilih Peserta Didik
                      </h2>
                    </div>
                    <div className="p-6 space-y-6">
                      <div className="relative">
                        <label className="block text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] mb-2">Cari Nama/Kelas</label>
                        <div className="relative">
                          <input 
                            type="text" 
                            value={searchTerm}
                            onChange={(e) => {
                              setSearchTerm(e.target.value);
                              setShowResults(true);
                            }}
                            onFocus={() => setShowResults(true)}
                            placeholder="Contoh: Ade / IX-A..."
                            className="w-full pl-10 pr-4 py-3 bg-slate-100 border-none rounded-2xl focus:ring-2 focus:ring-indigo-500 text-sm outline-none transition-all placeholder:text-slate-400"
                          />
                          <Search className="absolute left-3.5 top-3.5 h-4 w-4 text-slate-400" />
                        </div>
                        
                        {showResults && searchTerm && (
                          <div className="absolute z-50 w-full mt-2 bg-white border border-slate-200 rounded-2xl shadow-2xl max-h-80 overflow-y-auto">
                            {filteredStudents.length > 0 ? (
                              filteredStudents.map((s, i) => (
                                <button
                                  key={i}
                                  onClick={() => selectStudent(s)}
                                  className="w-full text-left px-4 py-4 hover:bg-indigo-50 border-b border-slate-50 last:border-0 transition-colors"
                                >
                                  <div className="font-bold text-slate-800 text-sm">{s.name}</div>
                                  <div className="text-[10px] text-slate-500 flex justify-between mt-1">
                                    <span>NISN: {s.nisn}</span>
                                    <span className="font-bold text-indigo-600">KLS {s.class}</span>
                                  </div>
                                </button>
                              ))
                            ) : (
                              <div className="p-6 text-xs text-slate-500 text-center italic">Tidak ditemukan</div>
                            )}
                          </div>
                        )}
                      </div>

                      <div className="pt-6 border-t border-slate-100">
                        <div className="bg-slate-50 rounded-2xl p-4 space-y-3">
                          <InfoRow label="NAMA" value={student.name || '-'} />
                          <InfoRow label="NISN" value={student.nisn || '-'} />
                          <InfoRow label="KELAS" value={student.class || '-'} />
                        </div>
                      </div>
                    </div>
                  </div>

                  <div className={`rounded-[2rem] p-6 border transition-all ${activeTab === 'rapor' ? 'bg-blue-50 border-blue-100 text-blue-800' : 'bg-purple-50 border-purple-100 text-purple-800'}`}>
                    <h3 className="text-sm font-black mb-4 flex items-center gap-2 uppercase tracking-wider">
                      <FileSpreadsheet className="h-4 w-4" />
                      Upload Masal Kelas
                    </h3>
                    <div className="space-y-3">
                      <select 
                        id="batchClassSelect"
                        className="w-full bg-white/50 border-none rounded-xl px-3 py-2 text-xs font-bold outline-none"
                      >
                        <option value="IX-A">KELAS IX-A</option>
                        <option value="IX-B">KELAS IX-B</option>
                        <option value="IX-C">KELAS IX-C</option>
                      </select>
                      <button 
                        onClick={() => {
                          const cls = (document.getElementById('batchClassSelect') as HTMLSelectElement).value;
                          const classStudents = STUDENTS_LIST.filter(s => s.class === cls);
                          
                          const templateData: any[] = [];
                          classStudents.forEach(student => {
                            SUBJECTS.forEach(subject => {
                              if (activeTab === 'rapor') {
                                templateData.push({
                                  'NISN': student.nisn,
                                  'Nama': student.name,
                                  'Mata Pelajaran': subject,
                                  'Sumatif': 0,
                                  'UTS': 0,
                                  'Harian': 0,
                                  'Tugas': 0
                                });
                              } else {
                                templateData.push({
                                  'NISN': student.nisn,
                                  'Nama': student.name,
                                  'Mata Pelajaran': subject,
                                  'Tertulis': 0,
                                  'Performa': 0,
                                  'Portofolio': 0,
                                  'Kombinasi': 0
                                });
                              }
                            });
                          });

                          const ws = XLSX.utils.json_to_sheet(templateData);
                          const wb = XLSX.utils.book_new();
                          XLSX.utils.book_append_sheet(wb, ws, "Template");
                          XLSX.writeFile(wb, `Template_${activeTab}_${cls}.xlsx`);
                        }}
                        className={`w-full py-2 rounded-xl text-[10px] font-black uppercase tracking-widest transition-all shadow-sm flex items-center justify-center gap-2 mb-2 ${activeTab === 'rapor' ? 'bg-blue-100 text-blue-700 hover:bg-blue-200' : 'bg-purple-100 text-purple-700 hover:bg-purple-200'}`}
                      >
                        <Download className="h-3 w-3" />
                        Download Template
                      </button>
                      <button 
                        onClick={() => {
                          const cls = (document.getElementById('batchClassSelect') as HTMLSelectElement).value;
                          const input = document.createElement('input');
                          input.type = 'file';
                          input.accept = '.xlsx, .xls, .csv';
                          input.onchange = (e: any) => {
                            const file = e.target.files[0];
                            const reader = new FileReader();
                            reader.onload = (evt) => {
                              const bstr = evt.target?.result;
                              const wb = XLSX.read(bstr, { type: 'binary' });
                              const ws = wb.Sheets[wb.SheetNames[0]];
                              const data: any[] = XLSX.utils.sheet_to_json(ws);
                              
                              const newRaporScores = { ...allRaporScores };
                              const newIjazahScores = { ...allIjazahScores };
                              
                              // Filter students of selected class
                              const classStudents = STUDENTS_LIST.filter(s => s.class === cls);
                              
                              data.forEach(row => {
                                const nisn = row.NISN?.toString();
                                const subject = row['Mata Pelajaran'] || row['Mapel'];
                                if (!nisn || !subject) return;
                                
                                // Verify student belongs to selected class
                                if (!classStudents.find(s => s.nisn === nisn)) return;

                                if (activeTab === 'rapor') {
                                  if (!newRaporScores[nisn]) {
                                    newRaporScores[nisn] = SUBJECTS.map(s => ({ subject: s, sumatif: 0, uts: 0, harian: 0, tugas: 0, average: 0 }));
                                  }
                                  const scoreIdx = newRaporScores[nisn].findIndex(s => s.subject === subject);
                                  if (scoreIdx !== -1) {
                                    const s = parseFloat(row['Sumatif']) || 0;
                                    const u = parseFloat(row['UTS']) || 0;
                                    const h = parseFloat(row['Harian']) || 0;
                                    const t = parseFloat(row['Tugas']) || 0;
                                    newRaporScores[nisn][scoreIdx] = {
                                      subject, sumatif: s, uts: u, harian: h, tugas: t,
                                      average: (s + u + h + t) / 4
                                    };
                                  }
                                } else {
                                  if (!newIjazahScores[nisn]) {
                                    newIjazahScores[nisn] = SUBJECTS.map(s => ({ subject: s, tertulis: 0, performa: 0, portofolio: 0, kombinasi: 0, average: 0 }));
                                  }
                                  const scoreIdx = newIjazahScores[nisn].findIndex(s => s.subject === subject);
                                  if (scoreIdx !== -1) {
                                    const t = parseFloat(row['Tertulis']) || 0;
                                    const p = parseFloat(row['Performa']) || 0;
                                    const po = parseFloat(row['Portofolio']) || 0;
                                    const k = parseFloat(row['Kombinasi']) || 0;
                                    newIjazahScores[nisn][scoreIdx] = {
                                      subject, tertulis: t, performa: p, portofolio: po, kombinasi: k,
                                      average: (t + p + po + k) / 4
                                    };
                                  }
                                }
                              });
                              
                              if (activeTab === 'rapor') setAllRaporScores(newRaporScores);
                              else setAllIjazahScores(newIjazahScores);
                              alert(`Berhasil upload nilai ${activeTab} untuk ${cls}!`);
                            };
                            reader.readAsBinaryString(file);
                          };
                          input.click();
                        }}
                        className={`w-full py-2 rounded-xl text-[10px] font-black uppercase tracking-widest transition-all shadow-sm flex items-center justify-center gap-2 ${activeTab === 'rapor' ? 'bg-blue-600 text-white hover:bg-blue-700' : 'bg-purple-600 text-white hover:bg-purple-700'}`}
                      >
                        <Upload className="h-3 w-3" />
                        Upload Kelas Ini
                      </button>
                    </div>
                  </div>

                  <div className={`rounded-[2rem] p-6 border transition-all ${activeTab === 'rapor' ? 'bg-blue-50 border-blue-100 text-blue-800' : 'bg-purple-50 border-purple-100 text-purple-800'}`}>
                    <h3 className="text-sm font-black mb-2 flex items-center gap-2 uppercase tracking-wider">
                      <Info className="h-4 w-4" />
                      Rumus Penilaian
                    </h3>
                    <p className="text-xs opacity-80 leading-relaxed font-medium">
                      {activeTab === 'rapor' 
                        ? "Nilai Rapor (Semester 6) = (Sumatif + UTS + Harian + Tugas) / 4"
                        : "Nilai Ijazah = (Tertulis + Performa + Portofolio + Kombinasi) / 4"}
                    </p>
                  </div>
                </div>

                {/* Main Entry Panel */}
                <div className="lg:col-span-3 space-y-6">
                  <div className={`rounded-[2rem] shadow-sm border overflow-hidden ${darkMode ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200'}`}>
                    <div className={`p-6 border-b flex items-center justify-between sticky top-0 z-10 ${darkMode ? 'border-slate-800 bg-slate-900' : 'border-slate-100 bg-white'}`}>
                      <h2 className={`text-xl font-black flex items-center gap-3 ${darkMode ? 'text-slate-100' : 'text-slate-800'}`}>
                        {activeTab === 'rapor' ? <FileText className="h-6 w-6 text-blue-500" /> : <GraduationCap className="h-6 w-6 text-purple-500" />}
                        Entry Nilai {activeTab === 'rapor' ? 'Semester 6' : 'Ijazah'}
                      </h2>
                      <div className="flex flex-wrap gap-2">
                        <button 
                          onClick={() => {
                            const input = document.createElement('input');
                            input.type = 'file';
                            input.accept = '.xlsx, .xls, .csv';
                            input.onchange = (e: any) => {
                              const file = e.target.files[0];
                              const reader = new FileReader();
                              reader.onload = (evt) => {
                                const bstr = evt.target?.result;
                                const wb = XLSX.read(bstr, { type: 'binary' });
                                const ws = wb.Sheets[wb.SheetNames[0]];
                                const data: any[] = XLSX.utils.sheet_to_json(ws);
                                
                                if (activeTab === 'rapor') {
                                  const newScores = SUBJECTS.map(sub => {
                                    const match = data.find(d => d['Mata Pelajaran'] === sub || d['Mapel'] === sub);
                                    return {
                                      subject: sub,
                                      sumatif: match?.['Sumatif'] || 0,
                                      uts: match?.['UTS'] || 0,
                                      harian: match?.['Harian'] || 0,
                                      tugas: match?.['Tugas'] || 0,
                                      average: ( (match?.['Sumatif'] || 0) + (match?.['UTS'] || 0) + (match?.['Harian'] || 0) + (match?.['Tugas'] || 0) ) / 4
                                    };
                                  });
                                  setRaporScores(newScores);
                                } else {
                                  const newScores = SUBJECTS.map(sub => {
                                    const match = data.find(d => d['Mata Pelajaran'] === sub || d['Mapel'] === sub);
                                    return {
                                      subject: sub,
                                      tertulis: match?.['Tertulis'] || 0,
                                      performa: match?.['Performa'] || 0,
                                      portofolio: match?.['Portofolio'] || 0,
                                      kombinasi: match?.['Kombinasi'] || 0,
                                      average: ( (match?.['Tertulis'] || 0) + (match?.['Performa'] || 0) + (match?.['Portofolio'] || 0) + (match?.['Kombinasi'] || 0) ) / 4
                                    };
                                  });
                                  setIjazahScores(newScores);
                                }
                                alert('Impor Nilai Berhasil!');
                              };
                              reader.readAsBinaryString(file);
                            };
                            input.click();
                          }}
                          disabled={!student.name}
                          className="flex items-center gap-2 bg-indigo-100 hover:bg-indigo-200 text-indigo-700 px-4 py-2 rounded-xl text-xs font-bold transition-all shadow-sm"
                        >
                          <Upload className="h-4 w-4" />
                          UPLOAD NILAI
                        </button>
                        <button 
                          onClick={handleSave}
                          disabled={!student.name}
                          className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white px-4 py-2 rounded-xl text-xs font-bold transition-all shadow-lg shadow-emerald-200"
                        >
                          <Save className="h-4 w-4" />
                          SIMPAN DATA
                        </button>
                        <button 
                          onClick={() => window.print()}
                          disabled={!student.name}
                          className="flex items-center gap-2 bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white px-4 py-2 rounded-xl text-xs font-bold transition-all shadow-lg shadow-blue-200"
                        >
                          <Printer className="h-4 w-4" />
                          PRINT
                        </button>
                        <button 
                          onClick={() => activeTab === 'rapor' ? exportRaporToPDF(student, raporScores) : exportIjazahToPDF(student, ijazahScores)}
                          disabled={!student.name}
                          className="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white px-4 py-2 rounded-xl text-xs font-bold transition-all shadow-lg shadow-indigo-200"
                        >
                          <Download className="h-4 w-4" />
                          PDF
                        </button>
                        <button 
                          onClick={() => {
                            const data = (activeTab === 'rapor' ? raporScores : ijazahScores).map(s => {
                              const base = { 'Mata Pelajaran': s.subject };
                              if (activeTab === 'rapor') {
                                const r = s as RaporScore;
                                return { ...base, 'Sumatif': r.sumatif, 'UTS': r.uts, 'Harian': r.harian, 'Tugas': r.tugas, 'Rata-rata': r.average };
                              } else {
                                const i = s as IjazahScore;
                                return { ...base, 'Tertulis': i.tertulis, 'Performa': i.performa, 'Portofolio': i.portofolio, 'Kombinasi': i.kombinasi, 'Rata-rata': i.average };
                              }
                            });
                            
                            const ws = XLSX.utils.json_to_sheet(data);
                            const wb = XLSX.utils.book_new();
                            XLSX.utils.book_append_sheet(wb, ws, "Nilai");
                            XLSX.writeFile(wb, `Nilai_${student.name}_${activeTab}.xlsx`);
                          }}
                          disabled={!student.name}
                          className="flex items-center gap-2 bg-blue-500 hover:bg-blue-600 disabled:opacity-50 text-white px-4 py-2 rounded-xl text-xs font-bold transition-all shadow-lg shadow-blue-100"
                        >
                          <FileSpreadsheet className="h-4 w-4" />
                          EXCEL
                        </button>
                        <button 
                          onClick={() => {
                            if(confirm('Reset semua input nilai?')) {
                              setRaporScores(SUBJECTS.map(s => ({ subject: s, sumatif: 0, uts: 0, harian: 0, tugas: 0, average: 0 })));
                              setIjazahScores(SUBJECTS.map(s => ({ subject: s, tertulis: 0, performa: 0, portofolio: 0, kombinasi: 0, average: 0 })));
                            }
                          }}
                          className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-600 rounded-xl text-xs font-bold transition-all"
                        >
                          RESET
                        </button>
                      </div>
                    </div>

                    <div className="overflow-x-auto">
                      <table className="w-full text-left border-collapse">
                        <thead>
                          <tr className="bg-slate-50/50 text-slate-400 text-[10px] font-black uppercase tracking-[0.2em]">
                            <th className="px-8 py-5 border-b">Mata Pelajaran</th>
                            {activeTab === 'rapor' ? (
                              <>
                                <th className="px-4 py-5 border-b text-center">Sumatif</th>
                                <th className="px-4 py-5 border-b text-center">UTS</th>
                                <th className="px-4 py-5 border-b text-center">Harian</th>
                                <th className="px-4 py-5 border-b text-center">Tugas</th>
                              </>
                            ) : (
                              <>
                                <th className="px-4 py-5 border-b text-center">Tertulis</th>
                                <th className="px-4 py-5 border-b text-center">Performa</th>
                                <th className="px-4 py-5 border-b text-center">Portofolio</th>
                                <th className="px-4 py-5 border-b text-center">Kombinasi</th>
                              </>
                            )}
                            <th className="px-8 py-5 border-b text-center bg-indigo-50/50 text-indigo-700">Rata-Rata</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {activeTab === 'rapor' ? (
                            raporScores.map((score, idx) => (
                              <tr key={idx} className="hover:bg-slate-50/30 transition-colors group">
                                <td className="px-8 py-4 font-bold text-slate-700 text-sm">{score.subject}</td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.sumatif || ''}
                                    onChange={(e) => updateRaporScore(idx, 'sumatif', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.uts || ''}
                                    onChange={(e) => updateRaporScore(idx, 'uts', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.harian || ''}
                                    onChange={(e) => updateRaporScore(idx, 'harian', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.tugas || ''}
                                    onChange={(e) => updateRaporScore(idx, 'tugas', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-8 py-4 text-center font-black text-indigo-600 bg-indigo-50/30 text-base">
                                  {score.average?.toFixed(2)}
                                </td>
                              </tr>
                            ))
                          ) : (
                            ijazahScores.map((score, idx) => (
                              <tr key={idx} className="hover:bg-slate-50/30 transition-colors group">
                                <td className="px-8 py-4 font-bold text-slate-700 text-sm">{score.subject}</td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.tertulis || ''}
                                    onChange={(e) => updateIjazahScore(idx, 'tertulis', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.performa || ''}
                                    onChange={(e) => updateIjazahScore(idx, 'performa', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.portofolio || ''}
                                    onChange={(e) => updateIjazahScore(idx, 'portofolio', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-2 py-4 text-center">
                                  <input 
                                    type="number" 
                                    value={score.kombinasi || ''}
                                    onChange={(e) => updateIjazahScore(idx, 'kombinasi', e.target.value)}
                                    className="w-16 px-2 py-2 bg-slate-50 group-hover:bg-white border-2 border-transparent focus:border-indigo-400 rounded-xl text-center font-bold text-slate-800 outline-none transition-all"
                                  />
                                </td>
                                <td className="px-8 py-4 text-center font-black text-indigo-600 bg-indigo-50/30 text-base">
                                  {score.average?.toFixed(2)}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                        <tfoot>
                          <tr className="bg-slate-900 text-white font-black">
                            <td className="px-8 py-6 text-xs uppercase tracking-widest" colSpan={5}>
                              RATA-RATA AKHIR KESELURUHAN
                            </td>
                            <td className="px-8 py-6 text-center text-xl bg-indigo-600">
                              {(activeTab === 'rapor' 
                                ? raporScores.reduce((acc, curr) => acc + (curr.average || 0), 0) / raporScores.length
                                : ijazahScores.reduce((acc, curr) => acc + (curr.average || 0), 0) / ijazahScores.length
                              ).toFixed(2)}
                            </td>
                          </tr>
                        </tfoot>
                      </table>
                    </div>
                  </div>
                </div>
              </motion.div>
            )}

            {activeTab === 'rekap' && (
              <motion.div 
                key="rekap"
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                className={`rounded-[2rem] p-8 border shadow-sm ${darkMode ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200'}`}
              >
                <div className="flex flex-col md:flex-row items-center justify-between mb-8 gap-4">
                  <div>
                    <h3 className={`text-2xl font-black ${darkMode ? 'text-white' : 'text-slate-800'}`}>Rekap Nilai {rekapType === 'rapor' ? 'Rapor (Sem 6)' : 'Ijazah'}</h3>
                    <p className="text-slate-500 text-sm">Tampilan rekapitulasi nilai per kelas (Landscape).</p>
                  </div>
                  <div className="flex flex-wrap gap-4">
                    <div className="flex p-1 bg-slate-100 dark:bg-slate-800 rounded-xl">
                      <button 
                        onClick={() => setRekapType('rapor')}
                        className={`px-4 py-1.5 rounded-lg text-xs font-bold transition-all ${rekapType === 'rapor' ? 'bg-white dark:bg-slate-700 shadow-sm text-indigo-600' : 'text-slate-500'}`}
                      >
                        RAPOR
                      </button>
                      <button 
                        onClick={() => setRekapType('ijazah')}
                        className={`px-4 py-1.5 rounded-lg text-xs font-bold transition-all ${rekapType === 'ijazah' ? 'bg-white dark:bg-slate-700 shadow-sm text-indigo-600' : 'text-slate-500'}`}
                      >
                        IJAZAH
                      </button>
                    </div>
                    
                    <div className="flex items-center gap-2 bg-slate-100 px-3 py-2 rounded-xl border border-slate-200 dark:bg-slate-800 dark:border-slate-700">
                      <Filter className="h-4 w-4 text-slate-400" />
                      <select 
                        value={selectedClassFilter}
                        onChange={(e) => setSelectedClassFilter(e.target.value)}
                        className="bg-transparent text-xs font-bold text-slate-600 dark:text-slate-300 outline-none cursor-pointer"
                      >
                        <option value="SEMUA">SEMUA KELAS</option>
                        <option value="IX-A">KELAS IX-A</option>
                        <option value="IX-B">KELAS IX-B</option>
                        <option value="IX-C">KELAS IX-C</option>
                      </select>
                    </div>
                    <button 
                      onClick={() => {
                        const data = STUDENTS_LIST.filter(s => selectedClassFilter === 'SEMUA' || s.class === selectedClassFilter).map((s, i) => {
                          const savedScores = rekapType === 'rapor' ? allRaporScores[s.nisn] : allIjazahScores[s.nisn];
                          const totalAvg = savedScores ? savedScores.reduce((acc, curr) => acc + (curr.average || 0), 0) / savedScores.length : 0;
                          
                          const row: any = {
                            'NO': i + 1,
                            'NISN': s.nisn,
                            'NAMA SISWA': s.name,
                            'L/P': s.gender,
                          };

                          SUBJECTS.forEach(sub => {
                            const scoreObj = savedScores?.find(score => score.subject === sub);
                            row[SUBJECT_ABBR[sub] || sub] = scoreObj ? scoreObj.average?.toFixed(2) : '-';
                          });

                          row['RATA-RATA'] = totalAvg ? totalAvg.toFixed(2) : '-';
                          return row;
                        });

                        const ws = XLSX.utils.json_to_sheet(data);
                        const wb = XLSX.utils.book_new();
                        XLSX.utils.book_append_sheet(wb, ws, "Rekap");
                        XLSX.writeFile(wb, `Rekap_${rekapType}_${selectedClassFilter}.xlsx`);
                      }}
                      className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-700 text-white px-6 py-2 rounded-xl text-sm font-bold shadow-lg shadow-emerald-200"
                    >
                      <FileSpreadsheet className="h-4 w-4" />
                      EXCEL
                    </button>
                    <button 
                      onClick={() => {
                        const type = rekapType;
                        const input = document.createElement('input');
                        input.type = 'file';
                        input.accept = '.xlsx, .xls, .csv';
                        input.onchange = (e: any) => {
                          const file = e.target.files[0];
                          const reader = new FileReader();
                          reader.onload = (evt) => {
                            const bstr = evt.target?.result;
                            const wb = XLSX.read(bstr, { type: 'binary' });
                            const ws = wb.Sheets[wb.SheetNames[0]];
                            const data: any[] = XLSX.utils.sheet_to_json(ws);
                            
                            const newRaporScores = { ...allRaporScores };
                            const newIjazahScores = { ...allIjazahScores };
                            
                            data.forEach(row => {
                              const nisn = row.NISN?.toString();
                              const subject = row['Mata Pelajaran'] || row['Mapel'];
                              if (!nisn || !subject) return;
                              
                              if (type === 'rapor') {
                                if (!newRaporScores[nisn]) {
                                  newRaporScores[nisn] = SUBJECTS.map(s => ({ subject: s, sumatif: 0, uts: 0, harian: 0, tugas: 0, average: 0 }));
                                }
                                const scoreIdx = newRaporScores[nisn].findIndex(s => s.subject === subject);
                                if (scoreIdx !== -1) {
                                  const s = parseFloat(row['Sumatif']) || 0;
                                  const u = parseFloat(row['UTS']) || 0;
                                  const h = parseFloat(row['Harian']) || 0;
                                  const t = parseFloat(row['Tugas']) || 0;
                                  newRaporScores[nisn][scoreIdx] = {
                                    subject, sumatif: s, uts: u, harian: h, tugas: t,
                                    average: (s + u + h + t) / 4
                                  };
                                }
                              } else {
                                if (!newIjazahScores[nisn]) {
                                  newIjazahScores[nisn] = SUBJECTS.map(s => ({ subject: s, tertulis: 0, performa: 0, portofolio: 0, kombinasi: 0, average: 0 }));
                                }
                                const scoreIdx = newIjazahScores[nisn].findIndex(s => s.subject === subject);
                                if (scoreIdx !== -1) {
                                  const t = parseFloat(row['Tertulis']) || 0;
                                  const p = parseFloat(row['Performa']) || 0;
                                  const po = parseFloat(row['Portofolio']) || 0;
                                  const k = parseFloat(row['Kombinasi']) || 0;
                                  newIjazahScores[nisn][scoreIdx] = {
                                    subject, tertulis: t, performa: p, portofolio: po, kombinasi: k,
                                    average: (t + p + po + k) / 4
                                  };
                                }
                              }
                            });
                            
                            if (type === 'rapor') setAllRaporScores(newRaporScores);
                            else setAllIjazahScores(newIjazahScores);
                            alert(`Berhasil mengunggah data nilai ${type} masal!`);
                          };
                          reader.readAsBinaryString(file);
                        };
                        input.click();
                      }}
                      className="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-2 rounded-xl text-sm font-bold shadow-lg shadow-indigo-200"
                    >
                      <Upload className="h-4 w-4" />
                      UPLOAD MASAL
                    </button>
                    <button 
                      onClick={() => window.print()}
                      className="flex items-center gap-2 bg-blue-600 hover:bg-blue-700 text-white px-6 py-2 rounded-xl text-sm font-bold shadow-lg shadow-blue-200"
                    >
                      <Printer className="h-4 w-4" />
                      CETAK REKAP
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto print-area">
                  <table className="w-full border-collapse border border-slate-300">
                    <thead>
                      <tr className="bg-slate-100 dark:bg-slate-800 text-[10px] font-black uppercase text-slate-600 dark:text-slate-400">
                        <th className="border border-slate-300 p-2 text-center" rowSpan={3}>URUT</th>
                        <th className="border border-slate-300 p-2 text-center" colSpan={2}>NOMOR</th>
                        <th className="border border-slate-300 p-2 text-center" rowSpan={3}>NAMA SISWA</th>
                        <th className="border border-slate-300 p-2 text-center" rowSpan={3}>L/P</th>
                        <th className="border border-slate-300 p-2 text-center" colSpan={SUBJECTS.length}>{rekapType === 'rapor' ? 'RAPOR SEM 6' : 'IJAZAH'}</th>
                        <th className="border border-slate-300 p-2 text-center" rowSpan={3}>RATA-RATA</th>
                      </tr>
                      <tr className="bg-slate-100 dark:bg-slate-800 text-[10px] font-black uppercase text-slate-600 dark:text-slate-400">
                        <th className="border border-slate-300 p-2 text-center" rowSpan={2}>NISN / NIS</th>
                        <th className="border border-slate-300 p-2 text-center invisible">.</th>
                        <th className="border border-slate-300 p-2 text-center" colSpan={SUBJECTS.length}>MAPEL</th>
                      </tr>
                      <tr className="bg-slate-50 dark:bg-slate-900 text-[8px] font-black uppercase text-slate-500 dark:text-slate-400">
                        <th className="border border-slate-300 p-1 text-center invisible">.</th>
                        {SUBJECTS.map((s, idx) => (
                          <th key={idx} className="border border-slate-300 p-1 text-center min-w-[50px]">{SUBJECT_ABBR[s] || s}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {STUDENTS_LIST.filter(s => selectedClassFilter === 'SEMUA' || s.class === selectedClassFilter).map((s, i) => {
                        const savedScores = rekapType === 'rapor' ? allRaporScores[s.nisn] : allIjazahScores[s.nisn];
                        const totalAvg = savedScores ? savedScores.reduce((acc, curr) => acc + (curr.average || 0), 0) / savedScores.length : 0;
                        
                        return (
                          <tr key={i} className={`text-[10px] ${darkMode ? 'text-slate-300 border-slate-800' : 'text-slate-700 border-slate-200 hover:bg-slate-50'}`}>
                            <td className="border border-slate-300 p-2 text-center font-bold">{i + 1}</td>
                            <td className="border border-slate-300 p-2 text-center font-mono">{s.nisn}</td>
                            <td className="border border-slate-300 p-2 text-center font-mono">{4475 + i}</td>
                            <td className="border border-slate-300 p-2 font-bold uppercase truncate max-w-[150px]">{s.name}</td>
                            <td className="border border-slate-300 p-2 text-center">{s.gender}</td>
                            
                            {SUBJECTS.map((sub, idx) => {
                              const scoreObj = savedScores?.find(score => score.subject === sub);
                              return (
                                <td key={idx} className="border border-slate-300 p-2 text-center">
                                  {scoreObj ? scoreObj.average?.toFixed(2) : '-'}
                                </td>
                              );
                            })}
                            
                            <td className={`border border-slate-300 p-2 text-center font-black ${darkMode ? 'bg-slate-800' : 'bg-slate-50'}`}>
                              {totalAvg ? totalAvg.toFixed(2) : '-'}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                  <div className="mt-6 text-[10px] text-slate-400 italic">
                    * Keterangan Mapel: {SUBJECTS.map(s => `${SUBJECT_ABBR[s]}=${s}`).join(', ')}
                  </div>
                </div>
              </motion.div>
            )}

            {activeTab === 'students' && (
              <motion.div 
                key="students"
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                className={`rounded-[2rem] p-8 border shadow-sm ${darkMode ? 'bg-slate-900 border-slate-800' : 'bg-white border-slate-200'}`}
              >
                <div className="flex flex-col md:flex-row items-center justify-between mb-8 gap-4">
                  <div>
                    <h3 className="text-2xl font-black text-slate-800">Database Siswa</h3>
                    <p className="text-slate-500 text-sm">Kelola data siswa per kelas dan impor nilai massal.</p>
                  </div>
                  <div className="flex flex-wrap gap-3 w-full md:w-auto">
                    <input 
                      type="file" 
                      ref={fileInputRef} 
                      onChange={handleFileUpload} 
                      accept=".xlsx, .xls, .csv" 
                      className="hidden" 
                    />
                    <button 
                      onClick={() => fileInputRef.current?.click()}
                      className="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2 rounded-xl text-xs font-bold transition-all shadow-lg shadow-indigo-200"
                    >
                      <Upload className="h-4 w-4" />
                      IMPORT EXCEL/CSV
                    </button>
                    
                    <div className="relative flex-1 md:w-64">
                      <input 
                        type="text" 
                        placeholder="Cari nama..." 
                        className="w-full pl-10 pr-4 py-2 bg-slate-100 border-none rounded-xl text-sm outline-none"
                        onChange={(e) => setSearchTerm(e.target.value)}
                      />
                      <Search className="absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
                    </div>

                    <div className="flex items-center gap-2 bg-slate-100 px-3 py-2 rounded-xl border border-slate-200">
                      <Filter className="h-4 w-4 text-slate-400" />
                      <select 
                        value={selectedClassFilter}
                        onChange={(e) => setSelectedClassFilter(e.target.value)}
                        className="bg-transparent text-xs font-bold text-slate-600 outline-none cursor-pointer"
                      >
                        <option value="SEMUA">SEMUA KELAS</option>
                        <option value="IX-A">KELAS IX-A</option>
                        <option value="IX-B">KELAS IX-B</option>
                        <option value="IX-C">KELAS IX-C</option>
                      </select>
                    </div>
                  </div>
                </div>
                
                <div className="overflow-x-auto">
                  <table className="w-full text-left">
                    <thead>
                      <tr className="text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">
                        <th className="px-6 py-4">Nama Lengkap</th>
                        <th className="px-6 py-4">NISN</th>
                        <th className="px-6 py-4">Kelas</th>
                        <th className="px-6 py-4 text-center">Tindakan</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {STUDENTS_LIST.filter(s => {
                        const matchesName = s.name.toLowerCase().includes(searchTerm.toLowerCase());
                        const matchesClass = selectedClassFilter === 'SEMUA' || s.class === selectedClassFilter;
                        return matchesName && matchesClass;
                      }).map((s, i) => (
                        <tr key={i} className={`hover:bg-slate-50 transition-colors group ${darkMode ? 'hover:bg-slate-800/50' : 'hover:bg-slate-50'}`}>
                          <td className={`px-6 py-4 font-bold ${darkMode ? 'text-slate-200' : 'text-slate-700'}`}>{s.name}</td>
                          <td className="px-6 py-4 text-slate-500 font-mono text-xs">{s.nisn}</td>
                          <td className="px-6 py-4">
                            <button 
                              onClick={(e) => {
                                e.stopPropagation();
                                setSelectedClassFilter(s.class);
                              }}
                              className={`px-3 py-1 rounded-full text-[10px] font-black transition-transform hover:scale-110 ${
                                s.class === 'IX-A' ? 'bg-blue-100 text-blue-600 dark:bg-blue-900/30 dark:text-blue-400' :
                                s.class === 'IX-B' ? 'bg-emerald-100 text-emerald-600 dark:bg-emerald-900/30 dark:text-emerald-400' :
                                'bg-purple-100 text-purple-600 dark:bg-purple-900/30 dark:text-purple-400'
                              }`}
                            >
                              {s.class}
                            </button>
                          </td>
                          <td className="px-6 py-4">
                             <div className="flex justify-center gap-2">
                               <button 
                                onClick={() => { selectStudent(s); setActiveTab('rapor'); }}
                                className="flex items-center gap-2 px-4 py-2 bg-blue-50 text-blue-600 rounded-xl text-[10px] font-black hover:bg-blue-600 hover:text-white transition-all shadow-sm"
                               >
                                 <FileText className="h-3 w-3" />
                                 PROSES RAPOR
                               </button>
                               <button 
                                onClick={() => { selectStudent(s); setActiveTab('ijazah'); }}
                                className="flex items-center gap-2 px-4 py-2 bg-purple-50 text-purple-600 rounded-xl text-[10px] font-black hover:bg-purple-600 hover:text-white transition-all shadow-sm"
                               >
                                 <GraduationCap className="h-3 w-3" />
                                 PROSES IJAZAH
                               </button>
                             </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </main>
      </div>
    </div>
  );
}

// Sub-components
const NavItem = ({ icon, label, active, onClick }: { icon: any, label: string, active: boolean, onClick: () => void }) => (
  <button 
    onClick={onClick}
    className={`w-full flex items-center gap-4 px-4 py-3.5 rounded-2xl transition-all font-bold text-sm ${active ? 'bg-indigo-600 text-white shadow-lg shadow-indigo-600/30' : 'text-slate-400 hover:bg-white/5 hover:text-white'}`}
  >
    {icon}
    {label}
  </button>
);

const StatCard = ({ icon, label, value }: { icon: any, label: string, value: string }) => (
  <div className="bg-indigo-600/30 backdrop-blur-md border border-indigo-400/20 p-4 rounded-2xl min-w-[120px]">
    <div className="p-2 bg-indigo-500 rounded-lg w-fit mb-3">{icon}</div>
    <p className="text-[10px] text-indigo-200 uppercase font-black tracking-widest">{label}</p>
    <p className="text-xl font-black">{value}</p>
  </div>
);

const QuickStat = ({ icon, label, value, color }: { icon: any, label: string, value: string, color: string }) => (
  <div className="bg-white p-6 rounded-[2rem] border border-slate-200 shadow-sm flex items-center gap-6">
    <div className={`w-14 h-14 rounded-2xl ${color} flex items-center justify-center`}>
      {icon}
    </div>
    <div>
      <p className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-1">{label}</p>
      <p className="text-2xl font-black text-slate-800">{value}</p>
    </div>
  </div>
);

const TipStep = ({ number, title, text }: { number: string, title: string, text: string }) => (
  <div className="flex gap-4">
    <div className="w-8 h-8 rounded-full bg-slate-100 flex-shrink-0 flex items-center justify-center text-xs font-black text-slate-500">{number}</div>
    <div>
      <h4 className="font-bold text-slate-800 text-sm mb-1">{title}</h4>
      <p className="text-xs text-slate-500 leading-relaxed">{text}</p>
    </div>
  </div>
);

const InfoRow = ({ label, value }: { label: string, value: string }) => (
  <div className="flex justify-between items-center gap-4">
    <span className="text-[9px] font-black text-slate-400 uppercase tracking-widest">{label}</span>
    <span className="text-xs font-bold text-slate-700 truncate max-w-[140px]">{value}</span>
  </div>
);

export default App;
