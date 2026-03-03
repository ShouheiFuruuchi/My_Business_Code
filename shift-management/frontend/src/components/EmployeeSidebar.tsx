import { Plus, Pencil, Trash2, User } from 'lucide-react';
import type { Employee } from '../types';

interface Props {
  employees: Employee[];
  onAdd: () => void;
  onEdit: (employee: Employee) => void;
  onDelete: (id: number) => void;
}

export default function EmployeeSidebar({ employees, onAdd, onEdit, onDelete }: Props) {
  return (
    <div className="bg-white rounded-2xl shadow-sm border border-gray-100 p-4">
      <div className="flex items-center justify-between mb-4">
        <h2 className="font-bold text-gray-800 flex items-center gap-2">
          <User size={18} className="text-indigo-600" />
          従業員一覧
        </h2>
        <button
          onClick={onAdd}
          className="p-1.5 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition-colors"
          title="従業員を追加"
        >
          <Plus size={16} />
        </button>
      </div>
      <div className="space-y-2">
        {employees.map(emp => (
          <div
            key={emp.id}
            className="flex items-center gap-3 p-3 rounded-xl hover:bg-gray-50 transition-colors group"
          >
            <div
              className="w-3 h-8 rounded-full flex-shrink-0"
              style={{ backgroundColor: emp.color }}
            />
            <div className="flex-1 min-w-0">
              <div className="font-medium text-gray-800 text-sm truncate">{emp.name}</div>
              <div className="text-xs text-gray-500 truncate">{emp.role}</div>
            </div>
            <div className="flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
              <button
                onClick={() => onEdit(emp)}
                className="p-1 hover:bg-gray-200 rounded-lg transition-colors"
                title="編集"
              >
                <Pencil size={12} className="text-gray-600" />
              </button>
              <button
                onClick={() => onDelete(emp.id)}
                className="p-1 hover:bg-red-100 rounded-lg transition-colors"
                title="削除"
              >
                <Trash2 size={12} className="text-red-500" />
              </button>
            </div>
          </div>
        ))}
        {employees.length === 0 && (
          <p className="text-sm text-gray-400 text-center py-4">
            従業員がいません
          </p>
        )}
      </div>
    </div>
  );
}
