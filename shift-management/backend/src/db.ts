import Database from 'better-sqlite3';
import path from 'path';

const DB_PATH = path.join(__dirname, '../../data/shift.db');

// Ensure data directory exists
import fs from 'fs';
const dataDir = path.dirname(DB_PATH);
if (!fs.existsSync(dataDir)) {
  fs.mkdirSync(dataDir, { recursive: true });
}

const db = new Database(DB_PATH);

// Enable WAL mode for better performance
db.pragma('journal_mode = WAL');
db.pragma('foreign_keys = ON');

// Create tables
db.exec(`
  CREATE TABLE IF NOT EXISTS employees (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    role TEXT NOT NULL,
    color TEXT NOT NULL DEFAULT '#6366f1',
    email TEXT,
    phone TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS shifts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    employee_id INTEGER NOT NULL,
    date TEXT NOT NULL,
    start_time TEXT NOT NULL,
    end_time TEXT NOT NULL,
    notes TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (employee_id) REFERENCES employees(id) ON DELETE CASCADE
  );

  CREATE INDEX IF NOT EXISTS idx_shifts_date ON shifts(date);
  CREATE INDEX IF NOT EXISTS idx_shifts_employee ON shifts(employee_id);
`);

// Seed sample data if empty
const empCount = (db.prepare('SELECT COUNT(*) as cnt FROM employees').get() as { cnt: number }).cnt;
if (empCount === 0) {
  const insertEmp = db.prepare(
    'INSERT INTO employees (name, role, color) VALUES (?, ?, ?)'
  );
  const emp1 = insertEmp.run('山田 太郎', 'マネージャー', '#6366f1');
  const emp2 = insertEmp.run('鈴木 花子', 'スタッフ', '#22c55e');
  const emp3 = insertEmp.run('田中 次郎', 'パートタイム', '#f97316');

  const today = new Date().toISOString().split('T')[0];
  const insertShift = db.prepare(
    'INSERT INTO shifts (employee_id, date, start_time, end_time, notes) VALUES (?, ?, ?, ?, ?)'
  );
  insertShift.run(emp1.lastInsertRowid, today, '09:00', '18:00', 'レギュラー');
  insertShift.run(emp2.lastInsertRowid, today, '10:00', '17:00', null);
  insertShift.run(emp3.lastInsertRowid, today, '13:00', '20:00', null);
}

export default db;
