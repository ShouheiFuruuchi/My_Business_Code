import { useState, useEffect } from 'react';
import { X } from 'lucide-react';
import type { Employee, Shift, ShiftFormData } from '../types';

interface Props {
  shift?: Shift | null;
  employees: Employee[];
  defaultDate?: string;
  onSave: (data: ShiftFormData) => void;
  onClose: () => void;
}

export default function ShiftModal({ shift, employees, defaultDate, onSave, onClose }: Props) {
  const [form, setForm] = useState<ShiftFormData>({
    employee_id: employees[0]?.id || 0,
    date: defaultDate || new Date().toISOString().split('T')[0],
    start_time: '09:00',
    end_time: '18:00',
    notes: '',
  });

  useEffect(() => {
    if (shift) {
      setForm({
        employee_id: shift.employee_id,
        date: shift.date,
        start_time: shift.start_time,
        end_time: shift.end_time,
        notes: shift.notes || '',
      });
    } else if (employees.length > 0 && !form.employee_id) {
      setForm(f => ({ ...f, employee_id: employees[0].id }));
    }
  }, [shift, employees]);

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (form.start_time >= form.end_time) {
      alert('終了時間は開始時間より後に設定してください');
      return;
    }
    onSave(form);
  };

  return (
    <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-md">
        <div className="flex items-center justify-between p-6 border-b border-gray-100">
          <h2 className="text-xl font-bold text-gray-800">
            {shift ? 'シフトを編集' : 'シフトを追加'}
          </h2>
          <button onClick={onClose} className="p-2 hover:bg-gray-100 rounded-lg transition-colors">
            <X size={20} />
          </button>
        </div>
        <form onSubmit={handleSubmit} className="p-6 space-y-4">
          <div>
            <label className="block text-sm font-medium text-gray-700 mb-1">従業員 *</label>
            <select
              required
              value={form.employee_id}
              onChange={e => setForm(f => ({ ...f, employee_id: Number(e.target.value) }))}
              className="w-full border border-gray-300 rounded-lg px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500"
            >
              {employees.map(emp => (
                <option key={emp.id} value={emp.id}>{emp.name} ({emp.role})</option>
              ))}
            </select>
          </div>
          <div>
            <label className="block text-sm font-medium text-gray-700 mb-1">日付 *</label>
            <input
              type="date"
              required
              value={form.date}
              onChange={e => setForm(f => ({ ...f, date: e.target.value }))}
              className="w-full border border-gray-300 rounded-lg px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500"
            />
          </div>
          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">開始時間 *</label>
              <input
                type="time"
                required
                value={form.start_time}
                onChange={e => setForm(f => ({ ...f, start_time: e.target.value }))}
                className="w-full border border-gray-300 rounded-lg px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500"
              />
            </div>
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">終了時間 *</label>
              <input
                type="time"
                required
                value={form.end_time}
                onChange={e => setForm(f => ({ ...f, end_time: e.target.value }))}
                className="w-full border border-gray-300 rounded-lg px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500"
              />
            </div>
          </div>
          <div>
            <label className="block text-sm font-medium text-gray-700 mb-1">メモ</label>
            <textarea
              value={form.notes}
              onChange={e => setForm(f => ({ ...f, notes: e.target.value }))}
              className="w-full border border-gray-300 rounded-lg px-3 py-2 focus:outline-none focus:ring-2 focus:ring-indigo-500"
              rows={2}
              placeholder="備考があれば入力してください"
            />
          </div>
          <div className="flex gap-3 pt-2">
            <button
              type="button"
              onClick={onClose}
              className="flex-1 px-4 py-2 border border-gray-300 rounded-lg text-gray-700 hover:bg-gray-50 transition-colors"
            >
              キャンセル
            </button>
            <button
              type="submit"
              className="flex-1 px-4 py-2 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition-colors font-medium"
            >
              {shift ? '更新' : '追加'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
