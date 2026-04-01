import React, { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { format } from 'date-fns';
import { FileUp, Printer, LayoutDashboard, Calendar, ClipboardList } from 'lucide-react';

type HolidayType = 'WH' | 'GH' | 'OH' | null;
type SessionState = 'P' | 'A' | 'WH' | 'GH' | 'OH' | '' | null;

interface DailyRecord {
  fn: SessionState;
  an: SessionState;
}

interface Student {
  sno: string;
  admNo: string;
  name: string;
  standard: string;
  section: string;
  attendance: Record<number, DailyRecord>;
}

export default function App() {
  const [activeTab, setActiveTab] = useState<'register' | 'daily' | 'monthly'>('register');
  const [monthYear, setMonthYear] = useState(format(new Date(), 'yyyy-MM'));
  const [standard, setStandard] = useState('');
  const [section, setSection] = useState('');
  const [globalHolidays, setGlobalHolidays] = useState<Record<number, HolidayType>>({});
  const [students, setStudents] = useState<Student[]>([]);
  const [reportDate, setReportDate] = useState<number>(1);

  const [year, month] = monthYear.split('-').map(Number);
  const daysInMonth = new Date(year, month, 0).getDate();
  const daysArray = Array.from({ length: daysInMonth }, (_, i) => i + 1);

  const totalWorkingDays = daysArray.reduce((acc, d) => acc + (globalHolidays[d] ? 0 : 1), 0);

  // Default setup
  useEffect(() => {
    if (students.length === 0) {
      // Provide some dummy data to show the layout immediately
      setStudents([
        { sno: '1', admNo: '1001', name: 'JOHN DOE', standard: '12', section: 'A', attendance: {} },
        { sno: '2', admNo: '1002', name: 'JANE SMITH', standard: '12', section: 'A', attendance: {} },
      ]);
    }
  }, []);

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
      
      const parsedStudents: Student[] = data.map((row: any, idx) => ({
        sno: row['S.NO']?.toString() || row['S.No']?.toString() || (idx + 1).toString(),
        admNo: row['ADM NO']?.toString() || row['Adm No']?.toString() || row['ADM_NO']?.toString() || '',
        name: row['NAME']?.toString() || row['Name']?.toString() || '',
        standard: row['STANDARD']?.toString() || row['Standard']?.toString() || '',
        section: row['SECTION']?.toString() || row['Section']?.toString() || '',
        attendance: {}
      })).filter(s => s.name);

      if (parsedStudents.length > 0) {
         if (!standard) setStandard(parsedStudents[0].standard);
         if (!section) setSection(parsedStudents[0].section);
         setStudents(parsedStudents);
      }
    };
    reader.readAsBinaryString(file);
  };

  const toggleGlobalHoliday = (d: number) => {
    const current = globalHolidays[d];
    let next: HolidayType = null;
    if (!current) next = 'WH';
    else if (current === 'WH') next = 'GH';
    else if (current === 'GH') next = 'OH';
    else next = null;
    
    setGlobalHolidays(prev => {
      const updated = { ...prev };
      if (next) updated[d] = next;
      else delete updated[d];
      return updated;
    });
    
    setStudents(prev => prev.map(s => {
      const updated = { ...s };
      updated.attendance[d] = next 
        ? { fn: next, an: next }
        : { fn: 'P', an: 'P' };
      return updated;
    }));
  };

  const handleAttend = (sno: string, day: number, session: 'fn' | 'an', value: string) => {
     setStudents(prev => prev.map(s => {
        if (s.sno !== sno) return s;
        const att = { ...(s.attendance[day] || {fn:'', an:''}) };
        att[session] = value as SessionState;
        return { ...s, attendance: { ...s.attendance, [day]: att } };
     }));
  };

  const calculateStudentStats = (student: Student) => {
    let presentDays = 0;
    daysArray.forEach(d => {
      if (globalHolidays[d]) return; // ignore holiday rules completely
      const record = student.attendance[d];
      let fnScore = 0, anScore = 0;
      if (record?.fn === 'P') fnScore = 0.5;
      if (record?.an === 'P') anScore = 0.5;
      presentDays += (fnScore + anScore);
    });
    const absentDays = Math.max(0, totalWorkingDays - presentDays);
    const percentage = totalWorkingDays > 0 ? (presentDays / totalWorkingDays) * 100 : 0;
    return { presentDays, absentDays, percentage };
  };

  const calculateDailySummaries = (day: number) => {
    if (globalHolidays[day]) return { fnP: 0, fnA: 0, anP: 0, anA: 0 };
    let fnP = 0, fnA = 0, anP = 0, anA = 0;
    students.forEach(s => {
      const r = s.attendance[day];
      if (r?.fn === 'P') fnP++;
      else if (r?.fn === 'A') fnA++;
      
      if (r?.an === 'P') anP++;
      else if (r?.an === 'A') anA++;
    });
    return { fnP, fnA, anP, anA };
  };

  const getCellColor = (val?: string | null) => {
    if (val === 'A') return 'bg-red-100 text-red-800';
    if (val === 'P') return 'bg-green-100 text-green-800';
    if (['WH', 'GH', 'OH'].includes(val || '')) return 'bg-gray-400 text-white';
    return '';
  };

  const renderRegister = () => (
    <div className="overflow-x-auto w-full border border-gray-400 p-2 shadow-sm bg-white print:p-0 print:shadow-none print:border-none">
      <div className="flex justify-between items-center mb-4 print:mb-2">
        <div className="text-xl font-bold flex items-center">
           REGISTER OF ATTENDANCE FOR MONTH OF : 
           <input 
             type="month" 
             value={monthYear} 
             onChange={e => setMonthYear(e.target.value)}
             className="ml-2 border border-gray-300 rounded px-2 py-1 print:hidden"
           />
           <span className="hidden print:inline-block ml-2">{format(new Date(year, month - 1), 'MMMM yyyy')}</span>
        </div>
        <div className="flex gap-4 font-bold">
           <div>Standard: <input value={standard} onChange={e=>setStandard(e.target.value)} className="w-16 border px-1 print:border-none print:w-auto ml-1" placeholder="-" /></div>
           <div>Section: <input value={section} onChange={e=>setSection(e.target.value)} className="w-16 border px-1 print:border-none print:w-auto ml-1" placeholder="-" /></div>
           <div>Total Working Days: <span className="ml-1 px-3 border print:border-none">{totalWorkingDays}</span></div>
        </div>
      </div>
      
      <div className="font-bold text-lg mb-2">
        Name of the Institution: GOVT HR SEC SCHOOL PANNAIPURAM
      </div>

      <table className="w-full border-collapse border border-black text-center text-xs print:text-[10px]">
        <thead>
          <tr>
            <th rowSpan={3} className="border border-black p-1 w-10">S.NO</th>
            <th rowSpan={3} className="border border-black p-1 w-16">ADM NO</th>
            <th rowSpan={3} className="border border-black p-1 w-40 text-left">NAME</th>
            <th colSpan={daysInMonth * 2} className="border border-black p-1 tracking-widest bg-gray-100">DATE</th>
            <th rowSpan={3} className="border border-black p-1 w-16 text-xs whitespace-normal">No of Days Present</th>
            <th rowSpan={3} className="border border-black p-1 w-16 text-xs whitespace-normal">No of Days Absent</th>
          </tr>
          <tr>
            {daysArray.map(d => (
              <th 
                key={d} 
                colSpan={2} 
                onClick={() => toggleGlobalHoliday(d)} 
                className={`border border-black p-0 cursor-pointer hover:bg-yellow-100 print:hover:bg-transparent transition-colors ${globalHolidays[d] ? 'bg-gray-400 text-white' : 'bg-gray-50'}`}
                title="Click to toggle WH/GH/OH"
              >
                {d}
                {globalHolidays[d] && <div className="text-[8px] leading-tight">{globalHolidays[d]}</div>}
              </th>
            ))}
          </tr>
          <tr>
            {daysArray.map(d => (
              <React.Fragment key={d}>
                <th className="border border-black font-normal text-[10px] w-6 bg-gray-50">FN</th>
                <th className="border border-black font-normal text-[10px] w-6 bg-gray-50">AN</th>
              </React.Fragment>
            ))}
          </tr>
        </thead>
        <tbody>
          {students.map(s => {
            const stats = calculateStudentStats(s);
            return (
              <tr key={s.sno} className="hover:bg-blue-50 transition-colors">
                <td className="border border-black p-1 font-semibold">{s.sno}</td>
                <td className="border border-black p-1">{s.admNo}</td>
                <td className="border border-black p-1 text-left whitespace-nowrap overflow-hidden text-ellipsis max-w-[150px]" title={s.name}>{s.name}</td>
                {daysArray.map(d => (
                  <React.Fragment key={d}>
                    <td className={`border border-black p-0 ${getCellColor(s.attendance[d]?.fn)}`}>
                      {globalHolidays[d] ? (
                         <div className="w-full h-full text-[8px] flex items-center justify-center print:text-[8px]">{globalHolidays[d]}</div>
                      ) : (
                         <select 
                           value={s.attendance[d]?.fn || ''} 
                           onChange={e => handleAttend(s.sno, d, 'fn', e.target.value)}
                           className="w-full h-full text-[10px] text-center bg-transparent appearance-none outline-none print:appearance-none cursor-pointer"
                         >
                           <option value=""></option>
                           <option value="P">P</option>
                           <option value="A">A</option>
                           <option value="WH">WH</option>
                           <option value="GH">GH</option>
                           <option value="OH">OH</option>
                         </select>
                      )}
                    </td>
                    <td className={`border border-black p-0 ${getCellColor(s.attendance[d]?.an)}`}>
                      {globalHolidays[d] ? (
                         <div className="w-full h-full text-[8px] flex items-center justify-center print:text-[8px]">{globalHolidays[d]}</div>
                      ) : (
                         <select 
                           value={s.attendance[d]?.an || ''} 
                           onChange={e => handleAttend(s.sno, d, 'an', e.target.value)}
                           className="w-full h-full text-[10px] text-center bg-transparent appearance-none outline-none print:appearance-none cursor-pointer"
                         >
                           <option value=""></option>
                           <option value="P">P</option>
                           <option value="A">A</option>
                           <option value="WH">WH</option>
                           <option value="GH">GH</option>
                           <option value="OH">OH</option>
                         </select>
                      )}
                    </td>
                  </React.Fragment>
                ))}
                <td className="border border-black p-1 font-bold bg-green-50 text-green-800">{stats.presentDays}</td>
                <td className="border border-black p-1 font-bold bg-red-50 text-red-800">{stats.absentDays}</td>
              </tr>
            );
          })}
          
          {/* Summary Rows */}
          <tr><td colSpan={daysInMonth * 2 + 5} className="border-none h-2"></td></tr>
          
          <tr className="bg-gray-100 font-bold">
            <td colSpan={3} className="border border-black text-right p-1 uppercase tracking-wider">No Present - Daily <span className="ml-4 mr-2">Morning (FN)</span></td>
            {daysArray.map(d => {
              const sum = calculateDailySummaries(d);
              return (
                <td key={`fn-${d}`} colSpan={2} className={`border border-black p-1 text-[10px] ${globalHolidays[d] ? 'bg-gray-400 text-white' : ''}`}>
                  {globalHolidays[d] ? 'HOL' : `${sum.fnP} / ${sum.fnA}`}
                </td>
              )
            })}
            <td colSpan={2} className="border border-black"></td>
          </tr>
          <tr className="bg-gray-100 font-bold">
            <td colSpan={3} className="border border-black text-right p-1 uppercase tracking-wider"><span className="mr-2">Evening (AN)</span></td>
            {daysArray.map(d => {
              const sum = calculateDailySummaries(d);
              return (
                <td key={`an-${d}`} colSpan={2} className={`border border-black p-1 text-[10px] ${globalHolidays[d] ? 'bg-gray-400 text-white' : ''}`}>
                  {globalHolidays[d] ? 'HOL' : `${sum.anP} / ${sum.anA}`}
                </td>
              )
            })}
            <td colSpan={2} className="border border-black"></td>
          </tr>
        </tbody>
      </table>

      <div className="mt-8 text-xs max-w-2xl bg-white border border-dashed border-gray-400 p-4 print:mt-4">
        <h3 className="font-bold underline mb-2">Rules & Instructions:</h3>
        <ul className="grid grid-cols-2 gap-2">
          <li><strong>P:</strong> Present (Value: 0.5 per session)</li>
          <li><strong>A:</strong> Absent (Value: 0 per session)</li>
          <li><strong>WH:</strong> Weekend Holiday (Excluded)</li>
          <li><strong>GH:</strong> Govt Holiday (Excluded)</li>
          <li><strong>OH / OT:</strong> Other Holiday (Excluded)</li>
          <li className="col-span-2 text-blue-600 mt-2">
             * Click on the Day Numbers (1, 2, 3...) to globally assign a Holiday to the entire class.
          </li>
        </ul>
      </div>
    </div>
  );

  const renderDailyReport = () => {
    return (
      <div className="max-w-4xl mx-auto bg-white p-8 shadow-md rounded-lg mt-6 report-container relative">
        <div className="print-only text-center mb-6">
          <h1 className="text-3xl font-black text-black tracking-wide uppercase">Govt Hr sec School Pannaipuram</h1>
          <h2 className="text-2xl font-bold text-gray-800 mt-2">Daily Attendance Report - Day {reportDate}</h2>
        </div>
        <div className="flex justify-between items-center mb-6 border-b pb-4 no-print">
          <h2 className="text-2xl font-bold text-gray-800">Daily Attendance Report</h2>
          <div className="flex items-center text-sm font-normal">
             Select Date: 
             <select 
               value={reportDate} 
               onChange={e => setReportDate(Number(e.target.value))}
               className="ml-2 border border-gray-300 rounded px-2 py-1 bg-gray-50 font-bold text-lg"
             >
               {daysArray.map(d => <option key={d} value={d}>{d}</option>)}
             </select>
          </div>
        </div>
        
        {globalHolidays[reportDate] ? (
          <div className="p-8 text-center bg-gray-100 border-2 border-dashed border-gray-400 rounded-lg text-gray-600 font-bold text-xl">
             This date ({reportDate}) is marked as a {globalHolidays[reportDate]} (Holiday).<br/> No attendance recorded.
          </div>
        ) : (
          <table className="w-full border-collapse text-left">
            <thead>
              <tr className="bg-blue-50 border-b-2 border-blue-200">
                <th className="p-3">S.No</th>
                <th className="p-3">Student Name</th>
                <th className="p-3">FN Status (P/A)</th>
                <th className="p-3">AN Status (P/A)</th>
              </tr>
            </thead>
            <tbody>
              {students.map((s, i) => (
                <tr key={s.sno} className={i % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                  <td className="p-3 border-b">{s.sno}</td>
                  <td className="p-3 border-b font-semibold">{s.name}</td>
                  <td className="p-3 border-b">
                    <span className={`px-2 py-1 rounded font-bold ${s.attendance[reportDate]?.fn === 'P' ? 'bg-green-100 text-green-800' : s.attendance[reportDate]?.fn === 'A' ? 'bg-red-100 text-red-800' : 'bg-gray-100'}`}>
                      {s.attendance[reportDate]?.fn || '-'}
                    </span>
                  </td>
                  <td className="p-3 border-b">
                    <span className={`px-2 py-1 rounded font-bold ${s.attendance[reportDate]?.an === 'P' ? 'bg-green-100 text-green-800' : s.attendance[reportDate]?.an === 'A' ? 'bg-red-100 text-red-800' : 'bg-gray-100'}`}>
                      {s.attendance[reportDate]?.an || '-'}
                    </span>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    );
  };

  const renderMonthlyReport = () => {
    return (
      <div className="max-w-5xl mx-auto bg-white p-8 shadow-md rounded-lg mt-6 report-container relative">
        <div className="print-only text-center mb-6">
          <h1 className="text-3xl font-black text-black tracking-wide uppercase">Govt Hr sec School Pannaipuram</h1>
          <h2 className="text-2xl font-bold text-gray-800 mt-2">Monthly Attendance Report - {format(new Date(year, month - 1), 'MMMM yyyy')}</h2>
        </div>
        <div className="flex justify-between items-center border-b pb-4 mb-6 no-print">
          <h2 className="text-2xl font-bold">Monthly Attendance Report</h2>
          <div className="text-right text-gray-600">
            <div>Month: <span className="font-bold text-black">{format(new Date(year, month - 1), 'MMMM yyyy')}</span></div>
            <div>Total Working Days: <span className="font-bold text-black">{totalWorkingDays}</span></div>
          </div>
        </div>
        
        <table className="w-full border-collapse text-left text-sm">
          <thead>
            <tr className="bg-purple-50 border-b-2 border-purple-200">
              <th className="p-3">S.No</th>
              <th className="p-3">Student Name</th>
              <th className="p-3 text-center">Days Present</th>
              <th className="p-3 text-center">Days Absent</th>
              <th className="p-3 text-center">Attendance %</th>
              <th className="p-3 text-center">Status</th>
            </tr>
          </thead>
          <tbody>
            {students.map((s, i) => {
              const stats = calculateStudentStats(s);
              const statusColor = stats.percentage > 75 ? 'text-green-700 bg-green-100' : stats.percentage >= 50 ? 'text-yellow-700 bg-yellow-100' : 'text-red-700 bg-red-100';
              const statusText = stats.percentage > 75 ? 'Good' : stats.percentage >= 50 ? 'Average' : 'Poor';
              
              return (
                <tr key={s.sno} className={i % 2 === 0 ? 'bg-white hover:bg-gray-50' : 'bg-gray-50 hover:bg-gray-100'}>
                  <td className="p-3 border-b">{s.sno}</td>
                  <td className="p-3 border-b font-bold">{s.name}</td>
                  <td className="p-3 border-b text-center font-semibold text-green-700">{stats.presentDays}</td>
                  <td className="p-3 border-b text-center font-semibold text-red-700">{stats.absentDays}</td>
                  <td className="p-3 border-b text-center font-bold">{stats.percentage.toFixed(1)}%</td>
                  <td className="p-3 border-b text-center">
                    <span className={`px-3 py-1 rounded-full text-xs font-bold uppercase tracking-wider ${statusColor}`}>
                      {statusText}
                    </span>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    );
  };

  return (
    <div className="min-h-screen bg-gray-100 font-sans print:bg-white text-sm">
      <header className="bg-slate-800 text-white p-4 no-print-top shadow-md sticky top-0 z-50">
        <div className="max-w-[1600px] mx-auto flex flex-col md:flex-row justify-between items-center gap-4">
          <div className="flex items-center gap-3">
            <div className="bg-blue-600 p-2 rounded-lg"><ClipboardList className="w-6 h-6" /></div>
            <h1 className="text-xl font-bold tracking-wider">ATTENDANCE SYSTEM PRO</h1>
          </div>
          
          <div className="flex flex-wrap items-center gap-2 md:gap-4 bg-slate-700 p-1 rounded-lg">
            <button 
              onClick={() => setActiveTab('register')}
              className={`flex items-center gap-2 px-4 py-2 rounded-md transition-colors ${activeTab === 'register' ? 'bg-blue-600 text-white font-bold shadow-sm' : 'hover:bg-slate-600'}`}
            >
              <LayoutDashboard size={18} /> Register View
            </button>
            <button 
              onClick={() => setActiveTab('daily')}
              className={`flex items-center gap-2 px-4 py-2 rounded-md transition-colors ${activeTab === 'daily' ? 'bg-blue-600 text-white font-bold shadow-sm' : 'hover:bg-slate-600'}`}
            >
              <Calendar size={18} /> Daily Report
            </button>
            <button 
              onClick={() => setActiveTab('monthly')}
              className={`flex items-center gap-2 px-4 py-2 rounded-md transition-colors ${activeTab === 'monthly' ? 'bg-blue-600 text-white font-bold shadow-sm' : 'hover:bg-slate-600'}`}
            >
              <ClipboardList size={18} /> Monthly Report
            </button>
          </div>

          <div className="flex gap-3">
            <label className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-500 transition px-4 py-2 rounded cursor-pointer font-semibold shadow-sm">
              <FileUp size={18} />
              Import Excel
              <input type="file" accept=".xlsx, .xls, .csv" onChange={handleFileUpload} className="hidden" />
            </label>
            <button onClick={() => window.print()} className="flex items-center gap-2 bg-white text-slate-800 hover:bg-gray-200 transition px-4 py-2 rounded font-semibold shadow-sm">
              <Printer size={18} />
              Print
            </button>
          </div>
        </div>
      </header>

      <main className="p-4 md:p-8 print:p-0 max-w-[1600px] mx-auto overflow-x-hidden">
        {activeTab === 'register' && renderRegister()}
        {activeTab === 'daily' && renderDailyReport()}
        {activeTab === 'monthly' && renderMonthlyReport()}
      </main>
    </div>
  );
}
