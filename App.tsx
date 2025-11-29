
import React, { useState, useEffect } from 'react';
import { Doctor, DailySchedule, ScheduleConfig } from './types';
import DoctorManager from './components/DoctorManager';
import ConfigPanel from './components/ConfigPanel';
import ScheduleTable from './components/ScheduleTable';
import { generateScheduleWithGemini } from './services/geminiService';
import { exportToPDF, exportToDocx } from './utils/exportUtils';
import { getDaysInMonth, isWeekend, format } from 'date-fns';
import { Sparkles, FileText, Download, Activity, CalendarDays, Users, LayoutDashboard, ChevronLeft, ChevronRight } from 'lucide-react';
import { th } from 'date-fns/locale';

type View = 'schedule' | 'doctors' | 'holidays';

const App: React.FC = () => {
  const [currentView, setCurrentView] = useState<View>('schedule');
  const [doctors, setDoctors] = useState<Doctor[]>([]);
  const [config, setConfig] = useState<ScheduleConfig>({
    year: new Date().getFullYear(),
    month: new Date().getMonth(),
    customHolidays: []
  });
  const [schedule, setSchedule] = useState<DailySchedule[]>([]);
  const [isGenerating, setIsGenerating] = useState(false);
  const [isExporting, setIsExporting] = useState(false);

  // Initialize schedule structure when config changes
  useEffect(() => {
    const daysInMonth = getDaysInMonth(new Date(config.year, config.month));
    const newSchedule: DailySchedule[] = [];

    for (let i = 1; i <= daysInMonth; i++) {
      const date = new Date(config.year, config.month, i);
      const dateStr = format(date, 'yyyy-MM-dd');
      const dayOfWeek = date.getDay();
      const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
      const customHoliday = config.customHolidays.find(h => h.date === dateStr);
      const isHoliday = isWeekend || !!customHoliday;

      // Preserve existing data if date matches
      const existing = schedule.find(s => s.date === dateStr);
      if (existing) {
        newSchedule.push({ 
          ...existing, 
          isHoliday,
          holidayName: customHoliday?.name 
        });
      } else {
        newSchedule.push({
          date: dateStr,
          isHoliday: isHoliday,
          holidayName: customHoliday?.name,
          shifts: {
            morning: isHoliday ? { icu: null, general: null } : undefined,
            afternoon: { icu: null, general: null },
            night: { icu: null, general: null }
          }
        });
      }
    }
    setSchedule(newSchedule);
  }, [config.year, config.month, config.customHolidays]);

  const updateSchedule = (date: string, shift: 'morning' | 'afternoon' | 'night', type: 'icu' | 'general', doctorId: string) => {
    setSchedule(prev => prev.map(day => {
      if (day.date === date) {
        const newShifts = { ...day.shifts };
        
        // 1. Update the selected shift
        if (shift === 'morning' && newShifts.morning) {
          newShifts.morning = { ...newShifts.morning, [type]: doctorId };
          
          // RULE: Holiday Cross-Ward Chaining
          // If General Morning -> Set ICU Afternoon & Night to same
          if (type === 'general') {
             newShifts.afternoon = { ...newShifts.afternoon, icu: doctorId };
             newShifts.night = { ...newShifts.night, icu: doctorId };
          }
          // If ICU Morning -> Set General Afternoon & Night to same
          else if (type === 'icu') {
             newShifts.afternoon = { ...newShifts.afternoon, general: doctorId };
             newShifts.night = { ...newShifts.night, general: doctorId };
          }

        } else if (shift === 'afternoon') {
          newShifts.afternoon = { ...newShifts.afternoon, [type]: doctorId };
          // RULE: Auto-sync Night shift when Afternoon is set (Continuity)
          // Unless explicitly changed later, Afternoon and Night are usually same person
          newShifts.night = { ...newShifts.night, [type]: doctorId };
        } else {
          newShifts.night = { ...newShifts.night, [type]: doctorId };
        }

        return { ...day, shifts: newShifts };
      }
      return day;
    }));
  };

  const handleGenerate = async () => {
    if (doctors.filter(d => d.active).length < 2) {
      alert("กรุณาเพิ่มรายชื่อแพทย์ (Active) อย่างน้อย 2 ท่าน");
      return;
    }

    // Check availability of API key
    if (!process.env.API_KEY) {
      alert("API Key not found in environment variables.");
      return;
    }

    setIsGenerating(true);
    try {
      const generated = await generateScheduleWithGemini(process.env.API_KEY, doctors, config);
      
      // Merge generated shifts with local structure (to keep holiday names etc)
      setSchedule(prev => prev.map(day => {
        const genDay = generated.find(g => g.date === day.date);
        if (!genDay) return day;
        return {
          ...day,
          shifts: genDay.shifts
        };
      }));
    } catch (error) {
      console.error(error);
      alert("เกิดข้อผิดพลาดในการสร้างตาราง: " + error);
    } finally {
      setIsGenerating(false);
    }
  };

  const handleExportPDF = async () => {
    setIsExporting(true);
    try {
      await exportToPDF(schedule, doctors, config);
    } catch (error) {
      console.error("PDF Export failed:", error);
      alert("เกิดข้อผิดพลาดในการ Export PDF");
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportDocx = async () => {
    setIsExporting(true);
    try {
      await exportToDocx(schedule, doctors, config);
    } catch (error) {
      console.error("Docx Export failed:", error);
      alert("เกิดข้อผิดพลาดในการ Export Word");
    } finally {
      setIsExporting(false);
    }
  };

  const cycleMonth = (direction: 'prev' | 'next') => {
    let newMonth = config.month + (direction === 'next' ? 1 : -1);
    let newYear = config.year;

    if (newMonth > 11) {
      newMonth = 0;
      newYear++;
    } else if (newMonth < 0) {
      newMonth = 11;
      newYear--;
    }
    setConfig({ ...config, month: newMonth, year: newYear });
  };

  const monthName = format(new Date(config.year, config.month), 'MMMM', { locale: th });
  const buddhistYear = config.year + 543;

  return (
    <div className="min-h-screen bg-gray-50 font-sarabun text-slate-900 pb-20 md:pb-0">
      
      {/* Top Header */}
      <header className="bg-white border-b border-gray-200 sticky top-0 z-30 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
           <div className="flex items-center gap-2">
             <div className="w-8 h-8 bg-medical-600 rounded-lg flex items-center justify-center text-white">
               <Activity size={20} />
             </div>
             <div>
               <h1 className="text-xl font-bold text-gray-800 leading-tight">MediSchedule AI</h1>
               <p className="text-[10px] text-gray-500 font-medium">ระบบจัดตารางเวรแพทย์อัจฉริยะ</p>
             </div>
           </div>

           {/* View Switcher (Desktop) */}
           <nav className="hidden md:flex bg-gray-100 p-1 rounded-lg">
              <button 
                onClick={() => setCurrentView('schedule')}
                className={`px-4 py-1.5 rounded-md text-sm font-medium transition-all ${currentView === 'schedule' ? 'bg-white text-medical-700 shadow-sm' : 'text-gray-500 hover:text-gray-700'}`}
              >
                ตารางเวร
              </button>
              <button 
                onClick={() => setCurrentView('doctors')}
                className={`px-4 py-1.5 rounded-md text-sm font-medium transition-all ${currentView === 'doctors' ? 'bg-white text-medical-700 shadow-sm' : 'text-gray-500 hover:text-gray-700'}`}
              >
                รายชื่อแพทย์
              </button>
              <button 
                onClick={() => setCurrentView('holidays')}
                className={`px-4 py-1.5 rounded-md text-sm font-medium transition-all ${currentView === 'holidays' ? 'bg-white text-medical-700 shadow-sm' : 'text-gray-500 hover:text-gray-700'}`}
              >
                ตั้งค่าวันหยุด
              </button>
           </nav>
        </div>
      </header>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        
        {currentView === 'schedule' && (
          <div className="space-y-6">
            
            {/* Toolbar */}
            <div className="flex flex-col md:flex-row justify-between items-center gap-4 bg-white p-4 rounded-xl border border-gray-200 shadow-sm">
              <div className="flex items-center gap-4 w-full md:w-auto justify-between md:justify-start">
                 <button onClick={() => cycleMonth('prev')} className="p-2 hover:bg-gray-100 rounded-full text-gray-500"><ChevronLeft size={20}/></button>
                 <h2 className="text-lg font-bold text-gray-800">
                    ตารางเวรแพทย์อายุรกรรม {monthName} {buddhistYear}
                 </h2>
                 <button onClick={() => cycleMonth('next')} className="p-2 hover:bg-gray-100 rounded-full text-gray-500"><ChevronRight size={20}/></button>
              </div>

              <div className="flex flex-wrap items-center gap-2 w-full md:w-auto justify-center md:justify-end">
                <button
                  onClick={handleGenerate}
                  disabled={isGenerating}
                  className="flex items-center gap-2 px-4 py-2 bg-gradient-to-r from-medical-600 to-medical-500 text-white rounded-lg hover:from-medical-700 hover:to-medical-600 transition shadow-sm disabled:opacity-70 text-sm font-semibold"
                >
                  <Sparkles size={16} className={isGenerating ? "animate-spin" : ""} />
                  {isGenerating ? 'กำลังสร้าง...' : 'สร้างตาราง (AI)'}
                </button>
                <div className="h-8 w-px bg-gray-300 hidden md:block mx-2"></div>
                <button
                  onClick={handleExportPDF}
                  disabled={isExporting}
                  className="flex items-center gap-2 px-4 py-2 bg-white border border-gray-300 text-gray-700 rounded-lg hover:bg-gray-50 transition text-sm font-medium"
                >
                  <FileText size={16} className="text-red-500" /> PDF
                </button>
                <button
                  onClick={handleExportDocx}
                  disabled={isExporting}
                  className="flex items-center gap-2 px-4 py-2 bg-white border border-gray-300 text-gray-700 rounded-lg hover:bg-gray-50 transition text-sm font-medium"
                >
                  <FileText size={16} className="text-blue-600" /> Word
                </button>
              </div>
            </div>

            <ScheduleTable 
              schedule={schedule} 
              doctors={doctors} 
              updateSchedule={updateSchedule} 
            />
          </div>
        )}

        {currentView === 'doctors' && (
          <DoctorManager 
            doctors={doctors} 
            setDoctors={setDoctors} 
            config={config}
          />
        )}

        {currentView === 'holidays' && (
          <ConfigPanel 
            config={config} 
            setConfig={setConfig} 
          />
        )}

      </main>

      {/* Mobile Navigation Bar */}
      <div className="fixed bottom-0 left-0 right-0 bg-white border-t border-gray-200 md:hidden flex justify-around p-2 z-50 shadow-[0_-4px_6px_-1px_rgba(0,0,0,0.05)]">
        <button 
          onClick={() => setCurrentView('schedule')}
          className={`flex flex-col items-center p-2 rounded-lg ${currentView === 'schedule' ? 'text-medical-600' : 'text-gray-400'}`}
        >
          <LayoutDashboard size={20} />
          <span className="text-[10px] mt-1 font-medium">ตารางเวร</span>
        </button>
        <button 
           onClick={() => setCurrentView('doctors')}
           className={`flex flex-col items-center p-2 rounded-lg ${currentView === 'doctors' ? 'text-medical-600' : 'text-gray-400'}`}
        >
          <Users size={20} />
          <span className="text-[10px] mt-1 font-medium">แพทย์</span>
        </button>
        <button 
           onClick={() => setCurrentView('holidays')}
           className={`flex flex-col items-center p-2 rounded-lg ${currentView === 'holidays' ? 'text-medical-600' : 'text-gray-400'}`}
        >
          <CalendarDays size={20} />
          <span className="text-[10px] mt-1 font-medium">วันหยุด</span>
        </button>
      </div>

    </div>
  );
};

export default App;
