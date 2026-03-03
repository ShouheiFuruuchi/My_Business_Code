import type { Shift, Employee } from '../types';
import { startOfWeek, endOfWeek, parseISO, isWithinInterval } from 'date-fns';

interface Props {
  shifts: Shift[];
  employees: Employee[];
  currentWeek: Date;
}

function calcHours(start: string, end: string): number {
  const [sh, sm] = start.split(':').map(Number);
  const [eh, em] = end.split(':').map(Number);
  return (eh * 60 + em - (sh * 60 + sm)) / 60;
}

export default function StatsCard({ shifts, employees, currentWeek }: Props) {
  const weekStart = startOfWeek(currentWeek, { weekStartsOn: 1 });
  const weekEnd = endOfWeek(currentWeek, { weekStartsOn: 1 });

  const weekShifts = shifts.filter(s => {
    const d = parseISO(s.date);
    return isWithinInterval(d, { start: weekStart, end: weekEnd });
  });

  const totalHours = weekShifts.reduce((sum, s) => sum + calcHours(s.start_time, s.end_time), 0);
  const totalShifts = weekShifts.length;
  const activeEmployees = new Set(weekShifts.map(s => s.employee_id)).size;

  const stats = [
    { label: '週間シフト数', value: totalShifts, unit: '件', color: 'text-indigo-600' },
    { label: '総労働時間', value: totalHours.toFixed(1), unit: '時間', color: 'text-emerald-600' },
    { label: '出勤人数', value: activeEmployees, unit: '名', color: 'text-violet-600' },
    { label: '登録従業員', value: employees.length, unit: '名', color: 'text-orange-600' },
  ];

  return (
    <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
      {stats.map((s, i) => (
        <div key={i} className="bg-white rounded-2xl shadow-sm border border-gray-100 p-4">
          <div className="text-xs text-gray-500 mb-1">{s.label}</div>
          <div className={`text-2xl font-bold ${s.color}`}>
            {s.value}
            <span className="text-sm font-normal text-gray-500 ml-1">{s.unit}</span>
          </div>
        </div>
      ))}
    </div>
  );
}
