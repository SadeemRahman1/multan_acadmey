import React, { useState, useRef, useEffect } from 'react';
import { createRoot } from 'react-dom/client';
import * as XLSX from 'xlsx';
import { 
  User, 
  Lock, 
  Search, 
  LogOut, 
  FileText, 
  CheckCircle, 
  XCircle, 
  ShieldCheck, 
  Upload, 
  Download, 
  GraduationCap, 
  CalendarDays, 
  Percent, 
  Printer, 
  FileDown, 
  Award, 
  Phone,
  ArrowLeft,
  Loader2,
  FileSpreadsheet,
  BadgeCheck,
  MapPin,
  Edit3,
  Trash2,
  Plus,
  X,
  AlertTriangle
} from 'lucide-react';

// --- Types ---
interface SubjectMarks {
  obt: number;
  max: number;
}

interface RoundData {
  round: string;
  subjects: {
    [key: string]: SubjectMarks;
  };
  roundObt: number;
  roundMax: number;
}

interface Student {
  rollNo: string;
  paws: string;
  name: string;
  fatherName: string;
  fscMarks: string;
  age: string;
  class: string;
  section: string;
  gender: string;
  shift: string;
  contact: string;
  rounds: RoundData[];
  grandObt: number;
  grandMax: number;
}

// --- Components ---

const AcademyBanner = () => (
  <div className="w-full bg-[#FFCC00] text-black p-4 flex flex-col items-center justify-between relative overflow-hidden min-h-[150px] md:min-h-[175px] border-b-[6px] border-[#291768] banner-print">
    <div className="flex flex-row items-center justify-between w-full z-10 px-4 gap-4">
      
      {/* Left: Circular Logo */}
      <div className="flex flex-col items-center justify-center shrink-0">
        <div className="w-20 h-20 md:w-28 md:h-28 rounded-full border-[5px] border-[#FA394A] flex items-center justify-center bg-white shadow-xl relative p-1 overflow-hidden">
           <div className="absolute inset-0 border-[3px] border-dotted border-[#FA394A]/40 rounded-full animate-spin-slow"></div>
           <div className="flex flex-col items-center text-center">
             <GraduationCap className="text-[#FA394A]" size={28} />
             <div className="text-[#291768] font-black text-[9px] md:text-[11px] uppercase leading-tight">Best<br/>Academy</div>
             <div className="text-[#FA394A] font-bold text-[6px] md:text-[7px] uppercase">Entry Test Preparations</div>
           </div>
        </div>
      </div>

      <div className="flex flex-col items-center justify-center flex-1 min-w-0">
        <div className="flex items-center gap-3 md:gap-4 w-full justify-center">
          <h1 className="text-4xl md:text-6xl lg:text-7xl font-black tracking-tighter drop-shadow-sm whitespace-nowrap">BEST</h1>
          <div className="h-10 md:h-16 w-1 bg-black shrink-0"></div>
          <div className="flex flex-col text-left leading-none min-w-0">
            <span className="text-xl md:text-4xl font-black uppercase truncate">ACADEMY</span>
            <span className="text-sm md:text-2xl font-bold tracking-widest uppercase truncate">MULTAN</span>
          </div>
        </div>
        <p className="mt-3 md:mt-4 text-[13px] md:text-xl font-black italic tracking-wide text-center" style={{ direction: 'rtl' }}>
          انٹری ٹیسٹ کی تیاری کے لیے بہترین ادارہ
        </p>
      </div>

      <div className="flex flex-col items-end justify-center shrink-0">
        <div className="flex flex-col items-center">
          <div className="bg-[#FA394A] text-white px-3 md:px-5 py-1.5 rounded shadow-lg">
             <span className="text-sm md:text-3xl font-black uppercase tracking-tight">ENTRY TEST</span>
          </div>
          <span className="text-[11px] md:text-2xl font-black text-[#FA394A] uppercase tracking-tighter mt-1">PREPARATION</span>
        </div>
        <p className="mt-2 text-[11px] md:text-xl font-black italic text-black" style={{ direction: 'rtl' }}>
          بڑے خواب کی تعبیر
        </p>
      </div>
    </div>

    <div className="absolute bottom-0 left-0 right-0 bg-black/10 py-1.5 border-t border-black/20 ticker-print">
       <div className="flex justify-center gap-4 md:gap-7 text-[9px] md:text-[13px] font-black text-[#291768] uppercase tracking-widest whitespace-nowrap overflow-hidden">
          <span>MDCAT</span> | <span>NUMS</span> | <span>AKU</span> | <span>ECAT</span> | <span>NET</span> | <span>FUNG</span> | <span>GIKI</span> | <span>PIEAS</span> | <span>F.Sc</span> | <span>ICS</span>
       </div>
    </div>
  </div>
);

// --- Utils ---

const cleanValue = (val: any) => {
  if (val === null || val === undefined) return '';
  return val.toString().split('.')[0].toLowerCase().trim().replace(/\s+/g, '');
};

const emptyRounds = () => Array.from({ length: 12 }, (_, i) => ({
  round: `R-${i + 1}`,
  subjects: {
    Biology: { obt: 0, max: 60 },
    Chemistry: { obt: 0, max: 60 },
    Physics: { obt: 0, max: 60 },
    English: { obt: 0, max: 40 },
    Logical: { obt: 0, max: 60 }
  },
  roundObt: 0,
  roundMax: 280
}));
export async function fetchStudentsFromCSV(): Promise<Student[]> {
  // Aapka diya gaya CSV URL
  const CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vR4sOIU3h2lFttM_YbGdBbLhK0NXi4H91rQrSx9_OAPvS9cYcW-vgTi8VNNpMUv9NFyTcxqXuZx_bPh/pub?gid=0&single=true&output=csv";

  try {
    const response = await fetch(CSV_URL);
    const text = await response.text();
    
    // CSV lines ko array mein convert karna
    const lines = text.split('\n').map(line => line.split(','));
    const dataRows = lines.slice(1); // Pehli row (Headers) chor kar

    return dataRows.map((row): Student => {
      const rounds = [];
      
      // Har round ke 10 columns hain, index 10 se shuru ho rahay hain
      for (let i = 0; i < 12; i++) {
        const s = 10 + (i * 10); 
        rounds.push({
          id: `Round ${i + 1}`,
          subjects: {
            Biology:   { max: Number(row[s] || 0),   obt: Number(row[s+1] || 0) },
            Chemistry: { max: Number(row[s+2] || 0), obt: Number(row[s+3] || 0) },
            Physics:   { max: Number(row[s+4] || 0), obt: Number(row[s+5] || 0) },
            English:   { max: Number(row[s+6] || 0), obt: Number(row[s+7] || 0) },
            Logical:   { max: Number(row[s+8] || 0), obt: Number(row[s+9] || 0) },
          },
          roundObt: Number(row[s+1]||0) + Number(row[s+3]||0) + Number(row[s+5]||0) + Number(row[s+7]||0) + Number(row[s+9]||0),
          roundMax: Number(row[s]||0) + Number(row[s+2]||0) + Number(row[s+4]||0) + Number(row[s+6]||0) + Number(row[s+8]||0),
        });
      }

      return {
        rollNo: row[0],
        paws: row[1],
        name: row[2],
        fatherName: row[3],
        gender: row[4],
        class: row[5],
        section: row[6],
        shift: row[7],
        contact: row[8],
        fscMarks: row[9],
        rounds: rounds,
        grandObt: rounds.reduce((a, r) => a + r.roundObt, 0),
        grandMax: rounds.reduce((a, r) => a + r.roundMax, 0)
      };
    });
  } catch (e) {
    console.error("Data load nahi ho saka", e);
    return [];
  }
}

const App = () => {
  const [view, setView] = useState<'student-front' | 'admin-login' | 'admin-dash' | 'result-view'>('student-front');
  
  // 1. Students state ko khali array se shuru karein
  const [students, setStudents] = useState<Student[]>([]);
  const [isDataLoading, setIsDataLoading] = useState(true);

  // 2. Google Sheet se data fetch karne ka effect
  useEffect(() => {
    const loadRealTimeData = async () => {
      try {
        setIsDataLoading(true);
        const sheetData = await fetchStudentsFromCSV();
        
        if (sheetData && sheetData.length > 0) {
          setStudents(sheetData);
          // Optional: Backup ke liye local storage update kar dein
          localStorage.setItem('mdcat_db_final_v5', JSON.stringify(sheetData));
        }
      } catch (err) {
        console.error("Sheet loading failed, using backup.", err);
        // Agar net slow ho ya error aaye to local storage se utha lein
        const saved = localStorage.getItem('mdcat_db_final_v5');
        if (saved) setStudents(JSON.parse(saved));
      } finally {
        setIsDataLoading(false);
      }
    };

    loadRealTimeData();
  }, []);
  
  const [rollNo, setRollNo] = useState('');
  const [pawsInput, setPawsInput] = useState('');
  const [searchResult, setSearchResult] = useState<Student | null>(null);
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);
  const [isDownloading, setIsDownloading] = useState(false);
  
  const [adminUser, setAdminUser] = useState('');
  const [adminPass, setAdminPass] = useState('');
  const [adminError, setAdminError] = useState('');
  const [uploadStatus, setUploadStatus] = useState<{message: string, type: 'success' | 'error' | null}>({message: '', type: null});
  const [scale, setScale] = useState(1);
  
  // Admin Search & Edit State
  const [adminSearchTerm, setAdminSearchTerm] = useState('');
  const [isEditingModalOpen, setIsEditingModalOpen] = useState(false);
  const [currentEditStudent, setCurrentEditStudent] = useState<Student | null>(null);

  // Delete Confirmation State
  const [isDeleteModalOpen, setIsDeleteModalOpen] = useState(false);
  const [studentToDelete, setStudentToDelete] = useState<Student | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const transcriptRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    localStorage.setItem('mdcat_db_final_v5', JSON.stringify(students));
  }, [students]);

  useEffect(() => {
    const handleResize = () => {
      if (view === 'result-view' && transcriptRef.current) {
        const viewportWidth = window.innerWidth;
        const padding = viewportWidth < 640 ? 10 : 40;
        const transcriptWidthInPixels = 794; 
        const availableWidth = viewportWidth - (padding * 2);
        
        if (availableWidth < transcriptWidthInPixels) {
          const newScale = availableWidth / transcriptWidthInPixels;
          setScale(newScale);
        } else {
          setScale(1);
        }
      }
    };

    handleResize();
    window.addEventListener('resize', handleResize);
    return () => window.removeEventListener('resize', handleResize);
  }, [view]);

  const handleGetResult = (e: React.FormEvent) => {
    e.preventDefault();
    setError('');
    setLoading(true);

    setTimeout(() => {
      const student = students.find(s => 
        cleanValue(s.rollNo) === cleanValue(rollNo) &&
        cleanValue(s.paws) === cleanValue(pawsInput)
      );

      if (student) {
        setSearchResult(student);
        setView('result-view');
      } else {
        setError('Invalid Roll Number or Password.');
      }
      setLoading(false);
    }, 800);
  };

  const handleAdminLogin = (e: React.FormEvent) => {
    e.preventDefault();
    // Case sensitivity ka khayal rakhein
    if (adminUser.trim() === 'admin' && adminPass === 'Fa12345@#') {
      setAdminError('');
      setView('admin-dash');
    } else {
      setAdminError('Invalid Admin ID or Access Key.');
    }
  };

  const handleLogout = () => {
    setView('student-front');
    setAdminUser('');
    setAdminPass('');
    setSearchResult(null);
    setRollNo('');
    setPawsInput('');
    setUploadStatus({message: '', type: null});
  };

  const initiateDelete = (student: Student) => {
    setStudentToDelete(student);
    setIsDeleteModalOpen(true);
  };

  const confirmDelete = () => {
    if (studentToDelete) {
      setStudents(prev => prev.filter(s => s.rollNo !== studentToDelete.rollNo));
      setIsDeleteModalOpen(false);
      setStudentToDelete(null);
      setUploadStatus({message: 'Student record deleted successfully.', type: 'success'});
    }
  };

  const handleOpenAddModal = () => {
    setCurrentEditStudent({
      rollNo: '',
      paws: '',
      name: '',
      fatherName: '',
      fscMarks: '',
      age: '',
      class: 'MDCAT Repter',
      section: '',
      gender: 'Male',
      shift: 'Morning',
      contact: '',
      rounds: emptyRounds(),
      grandObt: 0,
      grandMax: 3360
    });
    setIsEditingModalOpen(true);
  };

  const handleOpenEditModal = (student: Student) => {
    setCurrentEditStudent(JSON.parse(JSON.stringify(student))); // Deep copy
    setIsEditingModalOpen(true);
  };

  const handleSaveStudent = (e: React.FormEvent) => {
    e.preventDefault();
    if (!currentEditStudent) return;

    // Validation
    if (!currentEditStudent.rollNo || !currentEditStudent.name) {
      alert('Roll No and Name are required');
      return;
    }

    // Calculate totals
    const updatedRounds = currentEditStudent.rounds.map(r => {
      const rObt = Object.values(r.subjects).reduce((acc, sub) => acc + Number(sub.obt || 0), 0);
      const rMax = Object.values(r.subjects).reduce((acc, sub) => acc + Number(sub.max || 0), 0);
      return { ...r, roundObt: rObt, roundMax: rMax };
    });

    const grandObt = updatedRounds.reduce((acc, r) => acc + r.roundObt, 0);
    const grandMax = updatedRounds.reduce((acc, r) => acc + r.roundMax, 0);

    const updatedStudent = {
      ...currentEditStudent,
      rounds: updatedRounds,
      grandObt,
      grandMax
    };

    setStudents(prev => {
      const exists = prev.some(s => s.rollNo === updatedStudent.rollNo);
      if (exists) {
        return prev.map(s => s.rollNo === updatedStudent.rollNo ? updatedStudent : s);
      }
      return [...prev, updatedStudent];
    });

    setIsEditingModalOpen(false);
    setCurrentEditStudent(null);
    setUploadStatus({message: 'Student record saved successfully!', type: 'success'});
  };

  const handleExportExcel = () => {
    if (students.length === 0) return;
    const headers = [
      "Roll Number", "password", "Name", "Father name", "Gender", "Class", "Section", "Shift", "Contect number", "FSC Marks"
    ];
    const subjectsConfig = [
      { key: 'Biology', prefix: 'B', obtSuffix: 'Obt' },
      { key: 'Chemistry', prefix: 'C', obtSuffix: 'OCt' },
      { key: 'Physics', prefix: 'P', obtSuffix: 'OPt' },
      { key: 'English', prefix: 'E', obtSuffix: 'OEt' },
      { key: 'Logical', prefix: 'LR', obtSuffix: 'OLRt' }
    ];
    for (let r = 1; r <= 12; r++) {
      subjectsConfig.forEach(sub => {
        headers.push(`${sub.prefix}-${r} Total`);
        headers.push(`${sub.prefix}-${r} ${sub.obtSuffix}`);
      });
    }
    const dataRows = students.map(s => {
      const row: any[] = [
        s.rollNo, s.paws, s.name, s.fatherName, s.gender, s.class, s.section, s.shift, s.contact, s.fscMarks
      ];
      s.rounds.forEach(round => {
        subjectsConfig.forEach(sub => {
          const m = round.subjects[sub.key];
          row.push(m.max);
          row.push(m.obt === 0 ? 'N/A' : m.obt);
        });
      });
      return row;
    });
    const worksheet = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Students Data");
    XLSX.writeFile(workbook, `Student_Database.xlsx`);
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

        if (rows.length < 2) {
          setUploadStatus({message: 'Excel file must have data rows.', type: 'error'});
          return;
        }

        let headerRowIndex = 0;
        for (let i = 0; i < rows.length; i++) {
          if (rows[i].some(cell => cell !== null && cell !== undefined && cell !== '')) {
            headerRowIndex = i;
            break;
          }
        }

        const headersRaw = rows[headerRowIndex] || [];
        const headers = headersRaw.map(h => cleanValue(h));
        
        const findColIdx = (keywords: string[]) => {
          const cleanedKeywords = keywords.map(k => cleanValue(k));
          let idx = headers.findIndex(h => cleanedKeywords.some(k => h === k));
          if (idx !== -1) return idx;
          return headers.findIndex(h => cleanedKeywords.some(k => h.includes(k)));
        };

        const colMap = {
          roll: findColIdx(['rollnumber', 'rollno', 'roll']),
          paws: findColIdx(['password', 'paws', 'pass', 'pw']),
          name: findColIdx(['name', 'studentname']),
          father: findColIdx(['fathername', 'father', 'so']),
          fsc: findColIdx(['fscmarks', 'fsc']),
          gender: findColIdx(['gender', 'sex']),
          class: findColIdx(['class', 'grade', 'repoter', 'repter']),
          section: findColIdx(['section', 'sec']),
          shift: findColIdx(['shift', 'time']),
          contact: findColIdx(['contectnumber', 'contactnumber', 'contect', 'contact', 'phone', 'cell', 'mobile'])
        };

        if (colMap.roll === -1) {
          setUploadStatus({message: 'Could find "Roll Number" column.', type: 'error'});
          return;
        }

        const subjectsConfig = [
          { key: 'Biology', prefix: 'b', obtSuffix: 'obt' },
          { key: 'Chemistry', prefix: 'c', obtSuffix: 'oct' },
          { key: 'Physics', prefix: 'p', obtSuffix: 'opt' },
          { key: 'English', prefix: 'e', obtSuffix: 'oet' },
          { key: 'Logical', prefix: 'lr', obtSuffix: 'olrt' }
        ];

        const imported: Student[] = rows.slice(headerRowIndex + 1).map((row) => {
          const rollValue = row[colMap.roll];
          if (rollValue === undefined || rollValue === null || rollValue === '') return null;

          let grandObt = 0;
          let grandMax = 0;

          const rounds: RoundData[] = Array.from({ length: 12 }, (_, rIdx) => {
            const rNum = rIdx + 1;
            const roundSubjects: { [key: string]: SubjectMarks } = {};
            let rObt = 0;
            let rMax = 0;

            subjectsConfig.forEach(sub => {
              const totalPattern = cleanValue(`${sub.prefix}-${rNum}Total`);
              const obtPattern = cleanValue(`${sub.prefix}-${rNum}${sub.obtSuffix}`);

              const totalCol = headers.findIndex(h => h === totalPattern || h.includes(totalPattern));
              const obtCol = headers.findIndex(h => h === obtPattern || h.includes(obtPattern));

              const maxVal = totalCol !== -1 ? row[totalCol] : null;
              const max = (maxVal !== null && !isNaN(parseFloat(maxVal))) ? parseFloat(maxVal) : (sub.key === 'English' ? 40 : 60);
              
              let obt = 0;
              if (obtCol !== -1) {
                const val = row[obtCol];
                if (val === 'N/A' || val === null || val === undefined || val === '') obt = 0;
                else obt = isNaN(parseFloat(val)) ? 0 : parseFloat(val);
              }

              roundSubjects[sub.key] = { obt, max };
              rObt += obt;
              rMax += max;
            });

            grandObt += rObt;
            grandMax += rMax;
            return { round: `R-${rNum}`, subjects: roundSubjects, roundObt: rObt, roundMax: rMax };
          });

          return {
            rollNo: rollValue.toString().trim(),
            paws: (colMap.paws !== -1 && row[colMap.paws]) ? row[colMap.paws].toString().trim() : '123456',
            name: (colMap.name !== -1 && row[colMap.name]) ? row[colMap.name].toString().toUpperCase() : 'STUDENT',
            fatherName: (colMap.father !== -1 && row[colMap.father]) ? row[colMap.father].toString() : '',
            fscMarks: (colMap.fsc !== -1 && row[colMap.fsc]) ? row[colMap.fsc].toString() : '',
            age: '',
            class: (colMap.class !== -1 && row[colMap.class]) ? row[colMap.class].toString() : 'MDCAT Repter',
            section: (colMap.section !== -1 && row[colMap.section]) ? row[colMap.section].toString() : 'A',
            gender: (colMap.gender !== -1 && row[colMap.gender]) ? row[colMap.gender].toString() : 'Male',
            shift: (colMap.shift !== -1 && row[colMap.shift]) ? row[colMap.shift].toString() : 'Morning',
            contact: (colMap.contact !== -1 && row[colMap.contact]) ? row[colMap.contact].toString().trim() : '---',
            rounds,
            grandObt,
            grandMax
          };
        }).filter((s): s is Student => s !== null);

        if (imported.length > 0) {
          setStudents(imported);
          setUploadStatus({message: `Success! ${imported.length} records updated.`, type: 'success'});
        } else {
          setUploadStatus({message: 'No valid data found.', type: 'error'});
        }
      } catch (err) {
        setUploadStatus({message: 'Error parsing file.', type: 'error'});
      }
      if (fileInputRef.current) fileInputRef.current.value = '';
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDownloadPDF = async () => {
    if (!searchResult) return;
    setIsDownloading(true);
    const element = document.getElementById('result-transcript');
    if (!element) {
      setIsDownloading(false);
      return;
    }
    
    const opt = {
      margin: 0,
      filename: `Best_Academy_Result_${searchResult.rollNo}.pdf`,
      image: { type: 'jpeg', quality: 1.0 },
      html2canvas: { 
        scale: 3, 
        useCORS: true, 
        backgroundColor: '#ffffff',
        logging: false,
        letterRendering: true,
        allowTaint: true
      },
      jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait', compress: true }
    };
    
    try {
      // @ts-ignore
      await html2pdf().from(element).set(opt).save();
    } catch (err) {
      console.error('PDF Generation failed', err);
      alert('Failed to generate PDF. Please try again.');
    } finally {
      setIsDownloading(false);
    }
  };

  const filteredStudents = students.filter(s => 
    s.name.toLowerCase().includes(adminSearchTerm.toLowerCase()) || 
    s.rollNo.includes(adminSearchTerm)
  );

  return (
    <div className="min-h-screen bg-[#f1f5f9] text-slate-900 selection:bg-purple-100 font-sans overflow-x-hidden">
      
      {/* Search Page */}
      {view === 'student-front' && (
        <div className="min-h-screen flex flex-col items-center justify-center p-4 md:p-6 bg-gradient-to-br from-slate-100 to-[#e2e8f0]">
          <div className="w-full max-w-md animate-in fade-in zoom-in duration-700">
            <div className="text-center mb-6 md:mb-10">
              <h1 className="text-3xl md:text-5xl font-black text-[#291768] tracking-tight mb-2 uppercase drop-shadow-sm">Result Portal</h1>
              <p className="text-slate-500 font-bold text-[12px] md:text-sm tracking-widest uppercase px-4">Best Academy Entry Test Preparations</p>
            </div>

            <div className="bg-white rounded-[2rem] md:rounded-[3rem] shadow-[0_30px_60px_rgba(41,23,104,0.15)] border border-slate-100 p-8 md:p-12">
              <form onSubmit={handleGetResult} className="space-y-5 md:space-y-8">
                <div className="space-y-2">
                  <label className="text-[11px] md:text-[12px] font-black text-slate-400 uppercase tracking-[0.3em] ml-1">Roll Number</label>
                  <input 
                    type="text" 
                    value={rollNo} 
                    onChange={(e) => setRollNo(e.target.value)} 
                    placeholder="Enter Roll No" 
                    required 
                    className="w-full h-14 md:h-16 px-6 rounded-2xl md:rounded-3xl border-[3px] border-slate-100 bg-slate-50 focus:bg-white focus:border-[#291768] outline-none transition-all font-black text-lg md:text-xl"
                  />
                </div>
                <div className="space-y-2">
                  <label className="text-[11px] md:text-[12px] font-black text-slate-400 uppercase tracking-[0.3em] ml-1">Password</label>
                  <input 
                    type="password" 
                    value={pawsInput} 
                    onChange={(e) => setPawsInput(e.target.value)} 
                    placeholder="••••••••" 
                    required 
                    className="w-full h-14 md:h-16 px-6 rounded-2xl md:rounded-3xl border-[3px] border-slate-100 bg-slate-50 focus:bg-white focus:border-[#291768] outline-none transition-all font-black text-lg md:text-xl"
                  />
                </div>
                {error && <div className="p-4 bg-red-50 text-red-600 rounded-2xl text-[12px] md:text-sm font-black flex items-center gap-3 border-2 border-red-100"><XCircle size={20} /> {error}</div>}
                <button type="submit" disabled={loading} className="w-full h-14 md:h-16 bg-[#291768] hover:bg-[#1a0f44] text-white rounded-2xl md:rounded-3xl font-black text-lg md:text-xl shadow-2xl shadow-[#291768]/30 transition-all active:scale-[0.98] flex items-center justify-center gap-4">
                  {loading ? <Loader2 size={28} className="animate-spin" /> : 'GET RESULT'}
                </button>
              </form>
            </div>
            <div className="mt-8 md:mt-12 text-center">
              <button onClick={() => setView('admin-login')} className="text-slate-400 hover:text-[#291768] font-black text-[10px] md:text-[12px] uppercase tracking-[0.4em] transition-colors">
                <ShieldCheck size={16} className="inline mr-2" /> Admin Access
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Result View */}
      {view === 'result-view' && searchResult && (
        <div className="w-full max-w-7xl mx-auto p-4 md:p-12 space-y-8 animate-in fade-in duration-700">
          <div className="flex flex-col sm:flex-row justify-between items-center no-print px-4 gap-6">
            <button onClick={() => setView('student-front')} className="flex items-center gap-3 text-slate-500 font-black text-sm uppercase tracking-widest hover:text-[#291768] transition-colors">
              <ArrowLeft size={20} /> New Search
            </button>
            <div className="flex w-full sm:w-auto gap-4">
              <button 
                onClick={handleDownloadPDF} 
                disabled={isDownloading}
                className="flex-1 sm:flex-none bg-[#291768] text-white px-8 md:px-12 py-4 rounded-full text-xs md:text-sm font-black uppercase tracking-[0.2em] flex items-center justify-center gap-3 hover:bg-[#1a0f44] transition-all shadow-2xl shadow-purple-200 active:scale-95 disabled:opacity-50"
              >
                {isDownloading ? <Loader2 size={20} className="animate-spin" /> : <FileDown size={22} />}
                {isDownloading ? 'Saving...' : 'Download PDF Result'}
              </button>
            </div>
          </div>

          <div className="flex justify-center w-full overflow-hidden pb-12 md:pb-24 no-scrollbar items-start">
            <div 
              style={{ 
                transform: `scale(${scale})`, 
                transformOrigin: 'top center',
                width: '210mm',
                marginBottom: scale < 1 ? `calc(-297mm * ${1 - scale} - 80px)` : '0'
              }}
              className="transition-transform duration-300 flex justify-center"
            >
              <div 
                id="result-transcript" 
                ref={transcriptRef}
                className="bg-white shadow-[0_40px_120px_rgba(0,0,0,0.15)] overflow-visible transcript-container border-[12px] border-[#291768] flex flex-col shrink-0"
                style={{ width: '210mm', minHeight: '297mm', boxSizing: 'border-box' }}
              >
                <AcademyBanner />

                <div className="bg-[#291768] text-white py-4 px-12 text-center uppercase font-black tracking-[0.6em] text-[12px] title-header-print">
                   Detailed Statement of Academic Performance
                </div>

                <div className="px-10 py-10 bg-[#f8fafc] border-b-2 border-slate-200 info-bar-print">
                   <div className="flex justify-between items-center">
                      <div className="space-y-4">
                        <div className="flex items-center gap-5">
                            <BadgeCheck className="text-[#FA394A]" size={36} />
                            <h2 className="text-4xl md:text-5xl font-black text-[#291768] uppercase leading-none tracking-tighter">{searchResult.name}</h2>
                        </div>
                        <div className="flex gap-8 items-center">
                            <div className="flex flex-col">
                                <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Father's Name</span>
                                <span className="text-base md:text-lg font-black text-slate-800 tracking-tight">{searchResult.fatherName}</span>
                            </div>
                            <div className="w-px h-10 bg-slate-300"></div>
                            <div className="flex flex-col">
                                <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Enrollment Status</span>
                                <span className="text-base md:text-lg font-black text-emerald-600 uppercase tracking-tight">{searchResult.class}</span>
                            </div>
                        </div>
                      </div>
                      <div className="bg-white p-6 rounded-3xl border-[6px] border-[#FA394A] shadow-2xl flex flex-col items-center justify-center min-w-[160px] roll-badge-print">
                        <p className="text-[12px] font-black text-slate-300 uppercase tracking-[0.3em] mb-1">Roll No</p>
                        <p className="text-3xl md:text-4xl font-black text-black tracking-tighter">{searchResult.rollNo}</p>
                      </div>
                   </div>
                </div>

                <div className="px-10 py-10 space-y-10 content-area-print flex-grow">
                  <div className="grid grid-cols-3 gap-6">
                    {[
                      { label: "FSC Marks", value: searchResult.fscMarks || '---' },
                      { label: "Section", value: searchResult.section || '---' },
                      { label: "Gender", value: searchResult.gender || '---' },
                      { label: "Shift", value: searchResult.shift || '---' },
                      { label: "Academic Cycle", value: "2024-25" },
                      { label: "Contact Info", value: searchResult.contact || '---' }
                    ].map((item, idx) => (
                      <div key={idx} className="bg-slate-50 p-5 border-2 border-slate-200 info-card-print rounded-xl shadow-sm">
                        <p className="text-[9px] font-black text-slate-400 uppercase tracking-[0.25em] mb-1.5">{item.label}</p>
                        <p className="text-sm font-black text-[#291768] tracking-tight">{item.value}</p>
                      </div>
                    ))}
                  </div>

                  <div className="bg-white border-[3px] border-slate-900 overflow-hidden table-container-print rounded-lg">
                    <table className="w-full text-center border-collapse table-fixed">
                      <thead>
                        <tr className="bg-[#291768] text-white text-[10px] font-black uppercase tracking-widest table-header-print">
                          <th className="py-5 border-r border-white/20 w-[10%]">Round</th>
                          {['Biology', 'Chemistry', 'Physics', 'English', 'Logical'].map(s => <th key={s} colSpan={2} className="border-r border-white/20 px-1">{s}</th>)}
                          <th className="border-r border-white/20 w-[14%]">Total Score</th>
                          <th className="w-[12%]">Result%</th>
                        </tr>
                        <tr className="bg-[#1a0f44] text-white text-[9px] font-black uppercase border-b border-white/10 table-sub-header-print">
                          <th className="border-r border-white/10"></th>
                          {[...Array(5)].map((_, i) => (
                            <React.Fragment key={i}>
                              <th className="py-2">OBT</th>
                              <th className="border-r border-white/10">MAX</th>
                            </React.Fragment>
                          ))}
                          <th className="border-r border-white/10"></th>
                          <th></th>
                        </tr>
                      </thead>
                      <tbody className="text-[11px] font-black">
                        {searchResult.rounds.map((r, i) => {
                          const rowPercentage = ((r.roundObt / r.roundMax) * 100).toFixed(1);
                          return (
                            <tr key={i} className={`${i % 2 === 0 ? 'bg-white' : 'bg-slate-50'} border-b-2 border-slate-200 table-row-print`}>
                              <td className="py-2.5 border-r-2 border-slate-200 text-slate-500 font-black">{r.round}</td>
                              {['Biology', 'Chemistry', 'Physics', 'English', 'Logical'].map(s => (
                                <React.Fragment key={s}>
                                  <td className="px-1 text-black font-black text-[12px]">{r.subjects[s].obt || '0'}</td>
                                  <td className="px-1 border-r border-slate-200 text-slate-400 font-bold text-[10px]">{r.subjects[s].max}</td>
                                </React.Fragment>
                              ))}
                              <td className="bg-[#f1f5f9] font-black border-r-2 border-slate-200 text-slate-900 px-1">
                                <span className="text-[12px]">{r.roundObt || '0'}</span> <span className="text-[9px] text-slate-400 font-bold">/ {r.roundMax}</span>
                              </td>
                              <td className={`font-black px-1 text-[12px] ${parseFloat(rowPercentage) >= 80 ? 'text-emerald-600' : 'text-[#291768]'}`}>
                                {r.roundObt ? `${rowPercentage}%` : '-'}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                      <tfoot className="bg-[#291768] text-white font-black table-footer-print">
                        <tr>
                          <td className="py-5 border-r border-white/10 text-[9px] uppercase tracking-tighter px-1 font-black leading-tight">OVERALL<br/>SCORE</td>
                          {['Biology', 'Chemistry', 'Physics', 'English', 'Logical'].map(s => {
                            const tObt = searchResult.rounds.reduce((acc, r) => acc + r.subjects[s].obt, 0);
                            const tMax = searchResult.rounds.reduce((acc, r) => acc + r.subjects[s].max, 0);
                            return (
                              <React.Fragment key={s}>
                                <td className="text-[13px] text-white font-black px-1">{tObt}</td>
                                <td className="text-[8px] text-white/40 border-r border-white/10 font-bold px-1">{tMax}</td>
                              </React.Fragment>
                            );
                          })}
                          <td className="bg-[#1a0f44] text-[15px] border-r border-white/10 px-1 py-5">
                            {searchResult.grandObt} <span className="text-[9px] opacity-40">/ {searchResult.grandMax}</span>
                          </td>
                          <td className="bg-[#FA394A] text-[17px] tracking-tighter px-2 py-5 footer-pct-print">
                            {searchResult.grandObt ? `${((searchResult.grandObt / searchResult.grandMax) * 100).toFixed(2)}%` : '-'}
                          </td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>

                  <div className="pt-8 flex justify-between items-end border-t-2 border-slate-200 mt-auto">
                      <div className="space-y-1 text-left">
                          <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Date of Issue</p>
                          <p className="text-sm font-black text-slate-800 tracking-tight">{new Date().toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' })}</p>
                      </div>
                      <p className="text-[10px] font-black text-slate-400 italic text-center">result generated by https://bestacademymultan.com/</p>
                  </div>
                </div>

                <div className="w-full bg-[#FFFC00] border-t-[4px] border-[#291768] py-5 px-10 flex items-center justify-between no-print-force banner-print">
                   <div className="flex items-center gap-8">
                      <div className="flex items-center gap-4">
                         <div className="w-10 h-10 bg-[#FA394A] rounded-full flex items-center justify-center shadow-lg border-2 border-white">
                            <Phone size={18} className="text-white fill-current" />
                         </div>
                         <span className="text-sm md:text-lg font-black text-black tracking-tighter whitespace-nowrap">0306 6314490 , 0333-3345667</span>
                      </div>
                   </div>
                   <div className="flex items-center gap-4">
                      <div className="w-10 h-10 bg-[#FA394A] rounded-full flex items-center justify-center shadow-lg border-2 border-white">
                         <MapPin size={20} className="text-white fill-current" />
                      </div>
                      <span className="text-sm md:text-lg font-black text-black tracking-tighter whitespace-nowrap">Near Bosan road, Multan</span>
                   </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Admin Auth Panel */}
      {view === 'admin-login' && (
        <div className="min-h-screen bg-[#1e1e2d] flex items-center justify-center p-4">
          <div className="w-full max-w-sm bg-white rounded-[2rem] p-10 md:p-14 shadow-2xl relative overflow-hidden border-[6px] border-[#291768]">
            <div className="absolute top-0 right-0 p-4 opacity-5"><ShieldCheck size={120} /></div>
            <h2 className="text-3xl font-black mb-10 text-center text-[#291768] uppercase tracking-tighter">Admin Lock</h2>
            <form onSubmit={handleAdminLogin} className="space-y-6">
              <input type="text" placeholder="Admin ID" value={adminUser} onChange={(e) => setAdminUser(e.target.value)} required className="w-full h-14 px-6 bg-slate-50 rounded-2xl border-[3px] border-slate-100 font-black focus:bg-white transition-all outline-none text-lg" />
              <input type="password" placeholder="Access Key" value={adminPass} onChange={(e) => setAdminPass(e.target.value)} required className="w-full h-14 px-6 bg-slate-50 rounded-2xl border-[3px] border-slate-100 font-black focus:bg-white transition-all outline-none text-lg" />
              <div className="flex flex-col sm:flex-row gap-4 pt-6">
                <button type="button" onClick={() => setView('student-front')} className="order-2 sm:order-1 flex-1 h-14 bg-slate-100 rounded-2xl font-black text-slate-500 uppercase text-[12px] tracking-widest transition-all hover:bg-slate-200">Back</button>
                <button type="submit" className="order-1 sm:order-2 flex-[2] h-14 bg-[#291768] text-white rounded-2xl font-black uppercase text-[12px] tracking-widest shadow-xl active:scale-95 transition-all">Authenticate</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {view === 'admin-dash' && (
        <div className="min-h-screen bg-[#f8fafc] p-4 md:p-10 flex flex-col items-center">
          <div className="w-full max-w-6xl space-y-8 animate-in fade-in duration-500">
            {/* Header */}
            <div className="flex flex-col sm:flex-row justify-between items-center bg-white p-8 rounded-[2rem] shadow-xl border-4 border-slate-50 gap-6">
              <div>
                <h1 className="text-3xl md:text-4xl font-black text-[#291768] uppercase tracking-tighter">Admin Dashboard</h1>
                <p className="text-slate-400 font-black text-xs uppercase mt-1 tracking-widest opacity-60">System & Record Management</p>
              </div>
              <div className="flex gap-4 w-full sm:w-auto">
                <button onClick={handleOpenAddModal} className="flex-1 sm:flex-none bg-[#291768] text-white px-8 py-3 rounded-full font-black text-[12px] uppercase tracking-widest flex items-center justify-center gap-2 shadow-lg active:scale-95 transition-all">
                  <Plus size={18} /> Add New Student
                </button>
                <button onClick={handleLogout} className="flex-1 sm:flex-none bg-[#FA394A]/10 text-[#FA394A] px-8 py-3 rounded-full font-black text-[12px] uppercase tracking-widest flex items-center justify-center gap-2 hover:bg-[#FA394A] hover:text-white transition-all border-2 border-[#FA394A]/20">
                  <LogOut size={18}/> Sign Out
                </button>
              </div>
            </div>
            
            {/* Quick Actions & Database Status */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
               <div className="md:col-span-2 bg-white p-8 rounded-[2.5rem] shadow-lg border-2 border-slate-50 flex flex-col sm:flex-row items-center gap-8">
                  <div className="flex-1 text-center sm:text-left">
                    <h3 className="text-xl font-black text-[#291768] uppercase tracking-tight">Bulk Actions</h3>
                    <p className="text-slate-400 text-sm font-bold">Import or Export entire database</p>
                  </div>
                  <div className="flex flex-col sm:flex-row gap-4 w-full sm:w-auto">
                    <button onClick={handleExportExcel} className="flex-1 flex items-center justify-center gap-2 bg-slate-50 border-2 border-slate-200 text-slate-700 px-6 py-3 rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-[#291768] hover:text-white transition-all">
                      <FileSpreadsheet size={18} /> Export
                    </button>
                    <button onClick={() => fileInputRef.current?.click()} className="flex-1 flex items-center justify-center gap-2 bg-[#FA394A] text-white px-6 py-3 rounded-2xl font-black text-xs uppercase tracking-widest shadow-lg shadow-red-200 hover:shadow-xl transition-all">
                      <Upload size={18} /> Import
                      <input type="file" accept=".xlsx, .xls" onChange={handleFileUpload} ref={fileInputRef} className="hidden" />
                    </button>
                  </div>
               </div>

               <div className="bg-white p-8 rounded-[2.5rem] shadow-lg border-2 border-slate-50 flex flex-col justify-center items-center text-center">
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1">Total Records</p>
                  <p className="text-5xl font-black text-[#291768] tracking-tighter">{students.length}</p>
                  <p className="text-[10px] font-black text-emerald-500 uppercase tracking-widest mt-2 flex items-center gap-1">
                    <CheckCircle size={12}/> System Active
                  </p>
               </div>
            </div>

            {/* Student Management Table */}
            <div className="bg-white rounded-[2.5rem] shadow-xl border-2 border-slate-50 overflow-hidden flex flex-col">
              <div className="p-8 border-b border-slate-100 flex flex-col sm:flex-row justify-between items-center gap-6">
                <h3 className="text-xl font-black text-[#291768] uppercase tracking-tight">Student Records</h3>
                <div className="relative w-full sm:w-96">
                  <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={20} />
                  <input 
                    type="text" 
                    placeholder="Search by name or roll number..."
                    value={adminSearchTerm}
                    onChange={(e) => setAdminSearchTerm(e.target.value)}
                    className="w-full bg-slate-50 border-2 border-slate-100 rounded-2xl h-12 pl-12 pr-6 font-bold outline-none focus:border-[#291768] transition-all"
                  />
                </div>
              </div>
              
              <div className="overflow-x-auto">
                <table className="w-full text-left">
                  <thead>
                    <tr className="bg-slate-50 text-[10px] font-black text-slate-400 uppercase tracking-widest border-b border-slate-100">
                      <th className="px-8 py-5">Roll No</th>
                      <th className="px-8 py-5">Name / Father</th>
                      <th className="px-8 py-5">Class / Section</th>
                      <th className="px-8 py-5">Avg %</th>
                      <th className="px-8 py-5 text-center">Actions</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-50">
                    {filteredStudents.length > 0 ? filteredStudents.map((s, idx) => (
                      <tr key={idx} className="hover:bg-slate-50/50 transition-colors">
                        <td className="px-8 py-5 font-black text-slate-700">{s.rollNo}</td>
                        <td className="px-8 py-5">
                          <p className="font-black text-slate-900 leading-none">{s.name}</p>
                          <p className="text-[11px] font-bold text-slate-400 mt-1 uppercase tracking-tight">{s.fatherName || 'No Father Name'}</p>
                        </td>
                        <td className="px-8 py-5">
                          <p className="font-black text-[#291768] text-[11px] leading-none uppercase">{s.class}</p>
                          <p className="text-[10px] font-bold text-slate-400 mt-1 uppercase tracking-tight">Section: {s.section || '---'}</p>
                        </td>
                        <td className="px-8 py-5">
                          <span className="font-black text-emerald-600 bg-emerald-50 px-3 py-1 rounded-full text-xs">
                            {s.grandObt ? `${((s.grandObt / s.grandMax) * 100).toFixed(1)}%` : '0%'}
                          </span>
                        </td>
                        <td className="px-8 py-5">
                          <div className="flex justify-center gap-3">
                            <button onClick={() => handleOpenEditModal(s)} className="p-2 text-slate-400 hover:text-[#291768] transition-colors"><Edit3 size={18}/></button>
                            <button onClick={() => initiateDelete(s)} className="p-2 text-slate-400 hover:text-red-500 transition-colors"><Trash2 size={18}/></button>
                          </div>
                        </td>
                      </tr>
                    )) : (
                      <tr>
                        <td colSpan={5} className="px-8 py-20 text-center font-black text-slate-300 uppercase tracking-widest italic text-sm">No records found matching your search</td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {uploadStatus.message && (
              <div className={`p-6 rounded-[2rem] font-black text-center text-sm border-2 animate-in slide-in-from-bottom-4 ${uploadStatus.type === 'success' ? 'bg-emerald-50 border-emerald-200 text-emerald-800' : 'bg-red-50 border-red-200 text-red-800'}`}>
                  {uploadStatus.message}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Delete Confirmation Modal */}
      {isDeleteModalOpen && studentToDelete && (
        <div className="fixed inset-0 z-[110] flex items-center justify-center p-4 bg-slate-900/70 backdrop-blur-md animate-in fade-in duration-300">
          <div className="bg-white w-full max-w-md rounded-[2.5rem] shadow-2xl p-8 md:p-10 border-4 border-[#FA394A] scale-in">
            <div className="flex flex-col items-center text-center">
              <div className="w-20 h-20 bg-red-50 rounded-full flex items-center justify-center mb-6">
                <AlertTriangle size={40} className="text-[#FA394A]" />
              </div>
              <h3 className="text-2xl font-black text-slate-900 uppercase tracking-tight mb-3">Confirm Deletion</h3>
              <p className="text-slate-500 font-medium mb-8 leading-relaxed">
                Are you sure you want to delete the record for <span className="font-black text-slate-900">{studentToDelete.name}</span> (Roll No: {studentToDelete.rollNo})? This action cannot be undone.
              </p>
              <div className="flex gap-4 w-full">
                <button 
                  onClick={() => setIsDeleteModalOpen(false)} 
                  className="flex-1 py-4 rounded-2xl font-black text-slate-400 uppercase text-xs tracking-widest hover:bg-slate-100 transition-colors"
                >
                  Cancel
                </button>
                <button 
                  onClick={confirmDelete} 
                  className="flex-1 bg-[#FA394A] text-white py-4 rounded-2xl font-black uppercase text-xs tracking-widest shadow-xl shadow-red-200 active:scale-95 transition-all"
                >
                  Yes, Delete
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Edit/Add Modal */}
      {isEditingModalOpen && currentEditStudent && (
        <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-sm animate-in fade-in duration-300">
          <div className="bg-white w-full max-w-5xl rounded-[2.5rem] shadow-2xl flex flex-col max-h-[90vh] overflow-hidden border-4 border-[#291768] scale-in">
            {/* Modal Header */}
            <div className="p-8 border-b border-slate-100 flex justify-between items-center bg-[#291768] text-white">
              <div>
                <h2 className="text-2xl font-black uppercase tracking-tight">{currentEditStudent.rollNo ? 'Edit Student Record' : 'Add New Student'}</h2>
                <p className="text-white/60 font-bold text-xs uppercase tracking-widest mt-1">Fill in the student details and academic performance</p>
              </div>
              <button onClick={() => setIsEditingModalOpen(false)} className="p-2 hover:bg-white/10 rounded-full transition-colors"><X size={28}/></button>
            </div>

            {/* Modal Form */}
            <form onSubmit={handleSaveStudent} className="flex-grow overflow-y-auto p-8 space-y-10 scrollbar-thin scrollbar-thumb-slate-200">
              
              {/* Basic Info Section */}
              <div className="space-y-6">
                <div className="flex items-center gap-3 text-[#291768]">
                  <User size={24}/>
                  <h4 className="font-black uppercase tracking-widest text-sm">Basic Personal Information</h4>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-6">
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Roll Number *</label>
                    <input type="text" value={currentEditStudent.rollNo} onChange={e => setCurrentEditStudent({...currentEditStudent, rollNo: e.target.value})} placeholder="30101" className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all" />
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Full Name *</label>
                    <input type="text" value={currentEditStudent.name} onChange={e => setCurrentEditStudent({...currentEditStudent, name: e.target.value.toUpperCase()})} placeholder="AHMAD RAFIQ" className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all" />
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Access Password</label>
                    <input type="text" value={currentEditStudent.paws} onChange={e => setCurrentEditStudent({...currentEditStudent, paws: e.target.value})} placeholder="123456" className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all" />
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Father's Name</label>
                    <input type="text" value={currentEditStudent.fatherName} onChange={e => setCurrentEditStudent({...currentEditStudent, fatherName: e.target.value})} placeholder="MUHAMMAD RAFIQ" className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all" />
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">FSc Marks</label>
                    <input type="text" value={currentEditStudent.fscMarks} onChange={e => setCurrentEditStudent({...currentEditStudent, fscMarks: e.target.value})} placeholder="1050/1100" className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all" />
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Contact Number</label>
                    <input type="text" value={currentEditStudent.contact} onChange={e => setCurrentEditStudent({...currentEditStudent, contact: e.target.value})} placeholder="03091234567" className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all" />
                  </div>
                </div>
              </div>

              {/* Enrollment Info Section */}
              <div className="space-y-6">
                <div className="flex items-center gap-3 text-[#291768]">
                  <FileText size={24}/>
                  <h4 className="font-black uppercase tracking-widest text-sm">Enrollment & Classification</h4>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-4 gap-6">
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Class/Program</label>
                    <select value={currentEditStudent.class} onChange={e => setCurrentEditStudent({...currentEditStudent, class: e.target.value})} className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all">
                      <option>MDCAT Repter</option>
                      <option>MDCAT Fresher</option>
                      <option>NUMS</option>
                      <option>ECAT</option>
                    </select>
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Section</label>
                    <input type="text" value={currentEditStudent.section} onChange={e => setCurrentEditStudent({...currentEditStudent, section: e.target.value})} placeholder="BR-1" className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all" />
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Gender</label>
                    <select value={currentEditStudent.gender} onChange={e => setCurrentEditStudent({...currentEditStudent, gender: e.target.value})} className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all">
                      <option>Male</option>
                      <option>Female</option>
                    </select>
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Shift</label>
                    <select value={currentEditStudent.shift} onChange={e => setCurrentEditStudent({...currentEditStudent, shift: e.target.value})} className="w-full h-12 bg-slate-50 border-2 border-slate-100 rounded-xl px-4 font-bold outline-none focus:border-[#291768] transition-all">
                      <option>Morning</option>
                      <option>Evening</option>
                    </select>
                  </div>
                </div>
              </div>

              {/* Marks Entry Section */}
              <div className="space-y-6 pb-10">
                <div className="flex items-center gap-3 text-[#291768]">
                  <Award size={24}/>
                  <h4 className="font-black uppercase tracking-widest text-sm">Round Performance Marks</h4>
                </div>
                <div className="space-y-8">
                  {currentEditStudent.rounds.map((round, rIdx) => (
                    <div key={rIdx} className="bg-slate-50/50 p-6 rounded-[2rem] border-2 border-slate-100">
                      <div className="flex justify-between items-center mb-4 px-2">
                        <span className="font-black text-[#291768] uppercase text-lg">{round.round}</span>
                        <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Subject Scores (Obtained / Maximum)</div>
                      </div>
                      <div className="grid grid-cols-2 md:grid-cols-5 gap-4">
                        {Object.keys(round.subjects).map(subKey => (
                          <div key={subKey} className="space-y-1.5">
                            <label className="text-[9px] font-black text-slate-500 uppercase tracking-widest ml-1">{subKey}</label>
                            <div className="flex gap-1">
                              <input 
                                type="number" 
                                value={round.subjects[subKey].obt || ''} 
                                onChange={e => {
                                  const newRounds = [...currentEditStudent.rounds];
                                  newRounds[rIdx].subjects[subKey].obt = Number(e.target.value);
                                  setCurrentEditStudent({...currentEditStudent, rounds: newRounds});
                                }}
                                placeholder="Obt"
                                className="w-full h-10 bg-white border-2 border-slate-100 rounded-lg px-2 text-center font-bold text-xs" 
                              />
                              <input 
                                type="number" 
                                value={round.subjects[subKey].max || ''} 
                                onChange={e => {
                                  const newRounds = [...currentEditStudent.rounds];
                                  newRounds[rIdx].subjects[subKey].max = Number(e.target.value);
                                  setCurrentEditStudent({...currentEditStudent, rounds: newRounds});
                                }}
                                placeholder="Max"
                                className="w-16 h-10 bg-slate-100 border-2 border-transparent rounded-lg px-2 text-center font-bold text-xs text-slate-500" 
                              />
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </form>

            {/* Modal Footer */}
            <div className="p-8 border-t border-slate-100 bg-slate-50 flex justify-end gap-4">
              <button onClick={() => setIsEditingModalOpen(false)} className="px-8 py-3 rounded-xl font-black text-slate-400 uppercase text-xs tracking-widest hover:bg-slate-200 transition-colors">Discard Changes</button>
              <button onClick={handleSaveStudent} className="bg-[#FA394A] text-white px-12 py-3 rounded-xl font-black uppercase text-xs tracking-widest shadow-lg shadow-red-100 active:scale-95 transition-all">Save Student Record</button>
            </div>
          </div>
        </div>
      )}

      <style>{`
        @media print {
          @page { margin: 0 !important; size: A4 portrait !important; }
          body { background: white !important; margin: 0 !important; padding: 0 !important; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
          #root { display: block !important; }
          .no-print { display: none !important; }
          .transcript-container { width: 210mm !important; height: 297mm !important; margin: 0 auto !important; border: 12px solid #291768 !important; box-shadow: none !important; overflow: hidden !important; background-color: white !important; display: flex !important; flex-direction: column !important; position: relative !important; transform: none !important; }
          .banner-print { background-color: #FFCC00 !important; color: black !important; }
          .title-header-print { background-color: #291768 !important; color: white !important; }
          .info-bar-print { background-color: #f8fafc !important; }
          .table-header-print { background-color: #291768 !important; color: white !important; }
          .table-sub-header-print { background-color: #1a0f44 !important; color: white !important; }
          .table-footer-print { background-color: #291768 !important; color: white !important; }
          .footer-pct-print { background-color: #FA394A !important; color: white !important; }
        }

        .no-scrollbar::-webkit-scrollbar { display: none; }
        .no-scrollbar { -ms-overflow-style: none; scrollbar-width: none; }

        @keyframes spin-slow { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }
        .animate-spin-slow { animation: spin-slow 12s linear infinite; }

        .scale-in { animation: scale-in 0.3s ease-out; }
        @keyframes scale-in { from { transform: scale(0.9); opacity: 0; } to { transform: scale(1); opacity: 1; } }

        /* Custom scrollbar */
        .scrollbar-thin::-webkit-scrollbar { width: 6px; }
        .scrollbar-thin::-webkit-scrollbar-track { background: transparent; }
        .scrollbar-thin::-webkit-scrollbar-thumb { background: #e2e8f0; border-radius: 10px; }
        .scrollbar-thin::-webkit-scrollbar-thumb:hover { background: #cbd5e1; }
      `}</style>
    </div>
  );
};

const init = () => {
  const container = document.getElementById('root');
  if (container) createRoot(container).render(<App />);
};
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
else init();
