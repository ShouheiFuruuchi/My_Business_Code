export interface Employee {
  id: number;
  name: string;
  role: string;
  color: string;
  email?: string;
  phone?: string;
  created_at?: string;
}

export interface Shift {
  id: number;
  employee_id: number;
  employee_name?: string;
  employee_color?: string;
  employee_role?: string;
  date: string; // YYYY-MM-DD
  start_time: string; // HH:MM
  end_time: string; // HH:MM
  notes?: string;
  created_at?: string;
}

export interface ShiftFormData {
  employee_id: number;
  date: string;
  start_time: string;
  end_time: string;
  notes?: string;
}

export interface EmployeeFormData {
  name: string;
  role: string;
  color: string;
  email?: string;
  phone?: string;
}
