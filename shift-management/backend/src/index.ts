import express from 'express';
import cors from 'cors';
import db from './db';

const app = express();
const PORT = process.env.PORT || 3001;

app.use(cors());
app.use(express.json());

// =====================
// EMPLOYEES
// =====================

app.get('/api/employees', (_req, res) => {
  const employees = db.prepare('SELECT * FROM employees ORDER BY name').all();
  res.json(employees);
});

app.post('/api/employees', (req, res) => {
  const { name, role, color, email, phone } = req.body;
  if (!name || !role) {
    res.status(400).json({ error: '氏名と役職は必須です' });
    return;
  }
  const result = db.prepare(
    'INSERT INTO employees (name, role, color, email, phone) VALUES (?, ?, ?, ?, ?)'
  ).run(name, role, color || '#6366f1', email || null, phone || null);

  const employee = db.prepare('SELECT * FROM employees WHERE id = ?').get(result.lastInsertRowid);
  res.status(201).json(employee);
});

app.put('/api/employees/:id', (req, res) => {
  const { id } = req.params;
  const { name, role, color, email, phone } = req.body;
  if (!name || !role) {
    res.status(400).json({ error: '氏名と役職は必須です' });
    return;
  }
  db.prepare(
    'UPDATE employees SET name=?, role=?, color=?, email=?, phone=? WHERE id=?'
  ).run(name, role, color || '#6366f1', email || null, phone || null, id);

  const employee = db.prepare('SELECT * FROM employees WHERE id = ?').get(id);
  if (!employee) {
    res.status(404).json({ error: '従業員が見つかりません' });
    return;
  }
  res.json(employee);
});

app.delete('/api/employees/:id', (req, res) => {
  const { id } = req.params;
  const result = db.prepare('DELETE FROM employees WHERE id = ?').run(id);
  if (result.changes === 0) {
    res.status(404).json({ error: '従業員が見つかりません' });
    return;
  }
  res.json({ success: true });
});

// =====================
// SHIFTS
// =====================

const shiftWithEmployee = `
  SELECT s.*, e.name as employee_name, e.color as employee_color, e.role as employee_role
  FROM shifts s
  JOIN employees e ON s.employee_id = e.id
`;

app.get('/api/shifts', (req, res) => {
  const { start, end, employee_id } = req.query;
  let query = shiftWithEmployee;
  const params: (string | number)[] = [];
  const conditions: string[] = [];

  if (start) { conditions.push('s.date >= ?'); params.push(start as string); }
  if (end) { conditions.push('s.date <= ?'); params.push(end as string); }
  if (employee_id) { conditions.push('s.employee_id = ?'); params.push(Number(employee_id)); }

  if (conditions.length > 0) {
    query += ' WHERE ' + conditions.join(' AND ');
  }
  query += ' ORDER BY s.date, s.start_time';

  const shifts = db.prepare(query).all(...params);
  res.json(shifts);
});

app.post('/api/shifts', (req, res) => {
  const { employee_id, date, start_time, end_time, notes } = req.body;
  if (!employee_id || !date || !start_time || !end_time) {
    res.status(400).json({ error: '必須項目が不足しています' });
    return;
  }
  const result = db.prepare(
    'INSERT INTO shifts (employee_id, date, start_time, end_time, notes) VALUES (?, ?, ?, ?, ?)'
  ).run(employee_id, date, start_time, end_time, notes || null);

  const shift = db.prepare(`${shiftWithEmployee} WHERE s.id = ?`).get(result.lastInsertRowid);
  res.status(201).json(shift);
});

app.put('/api/shifts/:id', (req, res) => {
  const { id } = req.params;
  const { employee_id, date, start_time, end_time, notes } = req.body;
  if (!employee_id || !date || !start_time || !end_time) {
    res.status(400).json({ error: '必須項目が不足しています' });
    return;
  }
  db.prepare(
    'UPDATE shifts SET employee_id=?, date=?, start_time=?, end_time=?, notes=? WHERE id=?'
  ).run(employee_id, date, start_time, end_time, notes || null, id);

  const shift = db.prepare(`${shiftWithEmployee} WHERE s.id = ?`).get(id);
  if (!shift) {
    res.status(404).json({ error: 'シフトが見つかりません' });
    return;
  }
  res.json(shift);
});

app.delete('/api/shifts/:id', (req, res) => {
  const { id } = req.params;
  const result = db.prepare('DELETE FROM shifts WHERE id = ?').run(id);
  if (result.changes === 0) {
    res.status(404).json({ error: 'シフトが見つかりません' });
    return;
  }
  res.json({ success: true });
});

app.listen(PORT, () => {
  console.log(`✅ バックエンドサーバー起動中: http://localhost:${PORT}`);
});
