import { useState, useEffect, useCallback } from 'react';
import { format, addWeeks, subWeeks, startOfWeek, endOfWeek } from 'date-fns';
import { ja } from 'date-fns/locale';
import { ChevronLeft, ChevronRight, CalendarDays, RefreshCw, Plus } from 'lucide-react';
import type { Employee, EmployeeFormData, Shift, ShiftFormData } from './types';
import * as api from './api';
import WeeklyCalendar from './components/WeeklyCalendar';
import EmployeeSidebar from './components/EmployeeSidebar';
import EmployeeModal from './components/EmployeeModal';
import ShiftModal from './components/ShiftModal';
import StatsCard from './components/StatsCard';

type ModalState =
  | { type: 'none' }
  | { type: 'addEmployee' }
  | { type: 'editEmployee'; employee: Employee }
  | { type: 'addShift'; date: string }
  | { type: 'editShift'; shift: Shift };

export default function App() {
  const [currentWeek, setCurrentWeek] = useState(new Date());
  const [employees, setEmployees] = useState<Employee[]>([]);
  const [shifts, setShifts] = useState<Shift[]>([]);
  const [modal, setModal] = useState<ModalState>({ type: 'none' });
  const [loading, setLoading] = useState(true);

  const weekStart = startOfWeek(currentWeek, { weekStartsOn: 1 });
  const weekEnd = endOfWeek(currentWeek, { weekStartsOn: 1 });

  const fetchData = useCallback(async () => {
    setLoading(true);
    try {
      const [emps, shfs] = await Promise.all([
        api.getEmployees(),
        api.getShifts({
          start: format(weekStart, 'yyyy-MM-dd'),
          end: format(weekEnd, 'yyyy-MM-dd'),
        }),
      ]);
      setEmployees(emps);
      setShifts(shfs);
    } catch (err) {
      console.error('データ取得エラー:', err);
    } finally {
      setLoading(false);
    }
  }, [currentWeek]);

  useEffect(() => {
    fetchData();
  }, [fetchData]);

  const handleSaveEmployee = async (data: EmployeeFormData) => {
    try {
      if (modal.type === 'editEmployee') {
        await api.updateEmployee(modal.employee.id, data);
      } else {
        await api.createEmployee(data);
      }
      setModal({ type: 'none' });
      fetchData();
    } catch (err) {
      console.error('従業員保存エラー:', err);
    }
  };

  const handleDeleteEmployee = async (id: number) => {
    if (!confirm('この従業員を削除しますか？関連するシフトも削除されます。')) return;
    try {
      await api.deleteEmployee(id);
      fetchData();
    } catch (err) {
      console.error('従業員削除エラー:', err);
    }
  };

  const handleSaveShift = async (data: ShiftFormData) => {
    try {
      if (modal.type === 'editShift') {
        await api.updateShift(modal.shift.id, data);
      } else {
        await api.createShift(data);
      }
      setModal({ type: 'none' });
      fetchData();
    } catch (err) {
      console.error('シフト保存エラー:', err);
    }
  };

  const handleDeleteShift = async (id: number) => {
    if (!confirm('このシフトを削除しますか？')) return;
    try {
      await api.deleteShift(id);
      fetchData();
    } catch (err) {
      console.error('シフト削除エラー:', err);
    }
  };

  const weekLabel = `${format(weekStart, 'yyyy年M月d日', { locale: ja })} 〜 ${format(weekEnd, 'M月d日（E）', { locale: ja })}`;

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-100 to-indigo-50">
      <header className="bg-white border-b border-gray-200 shadow-sm sticky top-0 z-40">
        <div className="max-w-7xl mx-auto px-4 py-4 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-indigo-600 p-2 rounded-xl">
              <CalendarDays className="text-white" size={22} />
            </div>
            <div>
              <h1 className="text-xl font-bold text-gray-900">シフト管理</h1>
              <p className="text-xs text-gray-500">Shift Management System</p>
            </div>
          </div>
          <button
            onClick={fetchData}
            className="p-2 hover:bg-gray-100 rounded-lg transition-colors text-gray-500"
            title="更新"
          >
            <RefreshCw size={18} className={loading ? 'animate-spin' : ''} />
          </button>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 py-6 space-y-6">
        <StatsCard shifts={shifts} employees={employees} currentWeek={currentWeek} />

        <div className="flex gap-6">
          <div className="w-56 flex-shrink-0">
            <EmployeeSidebar
              employees={employees}
              onAdd={() => setModal({ type: 'addEmployee' })}
              onEdit={emp => setModal({ type: 'editEmployee', employee: emp })}
              onDelete={handleDeleteEmployee}
            />
          </div>

          <div className="flex-1 min-w-0">
            <div className="flex items-center justify-between mb-4">
              <div className="flex items-center gap-2">
                <button
                  onClick={() => setCurrentWeek(w => subWeeks(w, 1))}
                  className="p-2 hover:bg-white rounded-lg transition-colors shadow-sm border border-gray-200 bg-white"
                >
                  <ChevronLeft size={18} className="text-gray-600" />
                </button>
                <button
                  onClick={() => setCurrentWeek(new Date())}
                  className="px-3 py-1.5 text-sm bg-white border border-gray-200 rounded-lg hover:bg-gray-50 transition-colors shadow-sm text-gray-700 font-medium"
                >
                  今週
                </button>
                <button
                  onClick={() => setCurrentWeek(w => addWeeks(w, 1))}
                  className="p-2 hover:bg-white rounded-lg transition-colors shadow-sm border border-gray-200 bg-white"
                >
                  <ChevronRight size={18} className="text-gray-600" />
                </button>
              </div>
              <div className="text-sm font-semibold text-gray-700 bg-white px-4 py-2 rounded-xl shadow-sm border border-gray-100">
                {weekLabel}
              </div>
              <button
                onClick={() => setModal({ type: 'addShift', date: format(new Date(), 'yyyy-MM-dd') })}
                className="px-4 py-2 bg-indigo-600 text-white rounded-xl hover:bg-indigo-700 transition-colors font-medium text-sm shadow-sm flex items-center gap-2 disabled:opacity-50 disabled:cursor-not-allowed"
                disabled={employees.length === 0}
              >
                <Plus size={16} />
                シフト追加
              </button>
            </div>

            {loading ? (
              <div className="bg-white rounded-2xl shadow-sm border border-gray-100 flex items-center justify-center h-64">
                <div className="text-gray-400 flex items-center gap-2">
                  <RefreshCw size={20} className="animate-spin" />
                  読み込み中...
                </div>
              </div>
            ) : (
              <WeeklyCalendar
                currentWeek={currentWeek}
                shifts={shifts}
                employees={employees}
                onAddShift={date => {
                  if (employees.length > 0) setModal({ type: 'addShift', date });
                }}
                onEditShift={shift => setModal({ type: 'editShift', shift })}
                onDeleteShift={handleDeleteShift}
              />
            )}
          </div>
        </div>
      </main>

      {(modal.type === 'addEmployee' || modal.type === 'editEmployee') && (
        <EmployeeModal
          employee={modal.type === 'editEmployee' ? modal.employee : null}
          onSave={handleSaveEmployee}
          onClose={() => setModal({ type: 'none' })}
        />
      )}
      {(modal.type === 'addShift' || modal.type === 'editShift') && (
        <ShiftModal
          shift={modal.type === 'editShift' ? modal.shift : null}
          employees={employees}
          defaultDate={modal.type === 'addShift' ? modal.date : undefined}
          onSave={handleSaveShift}
          onClose={() => setModal({ type: 'none' })}
        />
      )}
    </div>
  );
}
