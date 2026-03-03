import axios from 'axios';
import type { Employee, EmployeeFormData, Shift, ShiftFormData } from '../types';

const api = axios.create({ baseURL: '/api' });

// Employees
export const getEmployees = () => api.get<Employee[]>('/employees').then(r => r.data);
export const createEmployee = (data: EmployeeFormData) => api.post<Employee>('/employees', data).then(r => r.data);
export const updateEmployee = (id: number, data: EmployeeFormData) => api.put<Employee>(`/employees/${id}`, data).then(r => r.data);
export const deleteEmployee = (id: number) => api.delete(`/employees/${id}`);

// Shifts
export const getShifts = (params?: { start?: string; end?: string; employee_id?: number }) =>
  api.get<Shift[]>('/shifts', { params }).then(r => r.data);
export const createShift = (data: ShiftFormData) => api.post<Shift>('/shifts', data).then(r => r.data);
export const updateShift = (id: number, data: ShiftFormData) => api.put<Shift>(`/shifts/${id}`, data).then(r => r.data);
export const deleteShift = (id: number) => api.delete(`/shifts/${id}`);
