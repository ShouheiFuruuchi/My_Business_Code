import { format, startOfWeek, addDays, isSameDay, parseISO } from 'date-fns';
import { ja } from 'date-fns/locale';
import { Plus, Pencil, Trash2 } from 'lucide-react';
import type { Employee, Shift } from '../types';

interface Props {
  currentWeek: Date;
  shifts: Shift[];
  employees: Employee[];
  onAddShift: (date: string) => void;
  onEditShift: (shift: Shift) => void;
  onDeleteShift: (id: number) => void;
}

const DAY_LABELS = ['月', '火', '水', '木', '金', '土', '日'];

function calcHours(start: string, end: string): number {
  const [sh, sm] = start.split(':').map(Number);
  const [eh, em] = end.split(':').map(Number);
  return (eh * 60 + em - (sh * 60 + sm)) / 60;
}

export default function WeeklyCalendar({
  currentWeek,
  shifts,
  employees,
  onAddShift,
  onEditShift,
  onDeleteShift,
}: Props) {
  const weekStart = startOfWeek(currentWeek, { weekStartsOn: 1 });
  const days = Array.from({ length: 7 }, (_, i) => addDays(weekStart, i));
  const today = new Date();

  const shiftsForDay = (date: Date) =>
    shifts.filter(s => isSameDay(parseISO(s.date), date));

  return (
    <div className="bg-white rounded-2xl shadow-sm border border-gray-100 overflow-hidden">
      {/* Header */}
      <div className="grid grid-cols-7 border-b border-gray-100">
        {days.map((day, i) => {
          const isToday = isSameDay(day, today);
          const isSat = i === 5;
          const isSun = i === 6;
          return (
            <div
              key={i}
              className={`p-3 text-center border-r last:border-r-0 border-gray-100 ${
                isToday ? 'bg-indigo-50' : ''
              }`}
            >
              <div className={`text-xs font-medium mb-1 ${
                isSun ? 'text-red-500' : isSat ? 'text-blue-500' : 'text-gray-500'
              }`}>
                {DAY_LABELS[i]}
              </div>
              <div className={`text-lg font-bold ${
                isToday
                  ? 'bg-indigo-600 text-white rounded-full w-8 h-8 flex items-center justify-center mx-auto'
                  : isSun ? 'text-red-500' : isSat ? 'text-blue-500' : 'text-gray-800'
              }`}>
                {format(day, 'd')}
              </div>
              <div className="text-xs text-gray-400 mt-1">
                {format(day, 'M/d')}
              </div>
            </div>
          );
        })}
      </div>

      {/* Shift rows per employee */}
      <div className="divide-y divide-gray-50">
        {employees.map(emp => (
          <div key={emp.id} className="grid grid-cols-7 min-h-[80px]">
            {days.map((day, di) => {
              const dayShifts = shiftsForDay(day).filter(s => s.employee_id === emp.id);
              const isSat = di === 5;
              const isSun = di === 6;
              return (
                <div
                  key={di}
                  className={`p-1.5 border-r last:border-r-0 border-gray-100 relative group cursor-pointer hover:bg-gray-50 transition-colors ${
                    isSun ? 'bg-red-50/30' : isSat ? 'bg-blue-50/30' : ''
                  }`}
                  onClick={() => onAddShift(format(day, 'yyyy-MM-dd'))}
                >
                  {dayShifts.map(shift => (
                    <div
                      key={shift.id}
                      className="shift-bar rounded-lg p-1.5 mb-1 text-white text-xs"
                      style={{ backgroundColor: emp.color }}
                      onClick={e => e.stopPropagation()}
                    >
                      <div className="font-semibold">
                        {shift.start_time}〜{shift.end_time}
                      </div>
                      <div className="text-white/80">
                        {calcHours(shift.start_time, shift.end_time).toFixed(1)}h
                      </div>
                      {shift.notes && (
                        <div className="text-white/70 truncate">{shift.notes}</div>
                      )}
                      <div className="flex gap-1 mt-1 opacity-0 group-hover:opacity-100 transition-opacity">
                        <button
                          onClick={e => { e.stopPropagation(); onEditShift(shift); }}
                          className="p-0.5 hover:bg-white/20 rounded"
                        >
                          <Pencil size={10} />
                        </button>
                        <button
                          onClick={e => { e.stopPropagation(); onDeleteShift(shift.id); }}
                          className="p-0.5 hover:bg-white/20 rounded"
                        >
                          <Trash2 size={10} />
                        </button>
                      </div>
                    </div>
                  ))}
                  {dayShifts.length === 0 && (
                    <div className="absolute inset-0 flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity">
                      <Plus size={16} className="text-gray-400" />
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        ))}
        {employees.length === 0 && (
          <div className="col-span-7 py-12 text-center text-gray-400">
            従業員を追加してシフトを管理しましょう
          </div>
        )}
      </div>
    </div>
  );
}
