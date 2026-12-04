// Student list parsing: Ninova text / .txt, CSV/TSV, and .xlsx (via ExcelJS).
// Port of _load_student_ids / _format_long_name from seating_plan_generator.py.

const MAX_NAME_LEN = 16;

// Names longer than 16 chars get middle names abbreviated to initials;
// if still too long, the initials lose their separating spaces.
export function formatLongName(fullName) {
  if (fullName.length <= MAX_NAME_LEN) return fullName;
  const parts = fullName.split(/\s+/).filter(Boolean);
  if (parts.length <= 2) return fullName;
  const first = parts[0];
  const last = parts[parts.length - 1];
  const middles = parts.slice(1, -1);
  let initials = middles.map((p) => p[0] + '.').join(' ');
  let formatted = `${first} ${initials} ${last}`;
  if (formatted.length > MAX_NAME_LEN) {
    initials = middles.map((p) => p[0] + '.').join('');
    formatted = `${first} ${initials} ${last}`;
  }
  return formatted;
}

// Internal whitespace is kept as it is in the list (the CLI only strips the
// ends), so a double space inside a name comes out the same in both tools.
function makeStudent(id, rawName, average = null) {
  const clean = rawName.trim();
  const avg = typeof average === 'number' && Number.isFinite(average) ? average : null;
  return { id: id.trim(), rawName: clean, name: formatLongName(clean), average: avg };
}

function normalizeHeader(text) {
  return String(text ?? '')
    .trim()
    .replace(/İ/g, 'i')
    .replace(/I/g, 'ı')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/ı/g, 'i');
}

function parseAverage(raw) {
  if (raw == null) return null;
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;
  const s = String(raw).trim();
  if (!s || s === '-' || s === '—' || /^(n\/a|na|g|girmedi)$/i.test(s)) return null;
  const num = Number(s.replace(',', '.'));
  return Number.isFinite(num) ? num : null;
}

const ID_HEADERS = new Set(['ogrenci no', 'ogrenci numarasi', 'no', 'numara', 'okul no', 'student id', 'id']);
const NAME_HEADERS = new Set(['ad soyad', 'adi soyadi', 'ad-soyad', 'isim', 'name', 'full name', 'student name']);
const AVG_HEADERS = new Set(['ortalama', 'genel ortalama', 'ort', 'ort.', 'average', 'avg']);

// Ninova format: one student per line, "150220722   Ahmet Yılmaz (yilmaza22)".
// The Python original sliced up to rfind("(") which chopped the last character
// when no nickname was present; here a missing "(" keeps the whole rest.
export function parseNinovaText(text) {
  const students = [];
  for (const rawLine of text.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line) continue;
    const id = line.split(/\s+/)[0];
    if (!id) continue;
    const paren = line.lastIndexOf('(');
    const name = line.slice(id.length, paren === -1 ? undefined : paren).trim();
    if (!name) continue;
    students.push(makeStudent(id, name));
  }
  return students;
}

// CSV/TSV: first column = ID, second = name (or name split over the remaining
// columns). Delimiter sniffed per file; quoted fields supported. A header row
// (non-numeric first cell) is skipped.
export function parseCsv(text) {
  const firstLine = text.slice(0, text.indexOf('\n') === -1 ? undefined : text.indexOf('\n'));
  const delim = [';', '\t', ','].find((d) => firstLine.includes(d)) || ',';

  const rows = [];
  let row = [];
  let cell = '';
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') inQuotes = false;
      else cell += ch;
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delim) {
      row.push(cell); cell = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); cell = '';
      rows.push(row); row = [];
    } else {
      cell += ch;
    }
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }

  return rowsToStudents(rows);
}

// Shared for CSV and xlsx: rows of cells -> students.
// Supports both 2-column lists (ID, Name) and Kepler gradebook exports where
// any number of grade columns precede an "Ortalama" (Average) column.
export function rowsToStudents(rows) {
  let idCol = 0;
  let nameCol = 1;
  let avgCol = -1;
  let startIdx = 0;

  for (let i = 0; i < rows.length; i++) {
    const trimmed = rows[i].map((c) => String(c ?? '').trim());
    if (!trimmed.some(Boolean)) continue;
    const normed = trimmed.map(normalizeHeader);
    const foundId = normed.findIndex((h) => ID_HEADERS.has(h));
    const foundName = normed.findIndex((h) => NAME_HEADERS.has(h));
    const foundAvg = normed.findIndex((h) => AVG_HEADERS.has(h));
    if (foundId !== -1 || foundName !== -1 || foundAvg !== -1) {
      if (foundId !== -1) idCol = foundId;
      if (foundName !== -1) nameCol = foundName;
      if (foundAvg !== -1) avgCol = foundAvg;
      startIdx = i + 1;
      break;
    }
    if (/\d/.test(trimmed[0])) {
      startIdx = i;
      break;
    }
  }

  const students = [];
  for (let i = startIdx; i < rows.length; i++) {
    const trimmed = rows[i].map((c) => String(c ?? '').trim());
    if (!trimmed.some(Boolean)) continue;
    const id = trimmed[idCol] ?? '';
    if (!id || !/\d/.test(id)) continue;

    let name = '';
    if (avgCol !== -1) {
      name = trimmed[nameCol] ?? '';
    } else if (trimmed.length > 2 && nameCol === 1 && idCol === 0) {
      name = trimmed.slice(1).filter(Boolean).join(' ');
    } else {
      name = trimmed[nameCol] ?? '';
    }
    if (!name) continue;

    const avg = avgCol !== -1 ? parseAverage(trimmed[avgCol]) : null;
    students.push(makeStudent(id, name, avg));
  }
  return students;
}

// .xlsx via ExcelJS (loaded globally from vendor/). First sheet only.
export async function parseXlsx(arrayBuffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(arrayBuffer);
  const ws = wb.worksheets[0];
  if (!ws) return [];
  const rows = [];
  ws.eachRow((row) => {
    const cells = [];
    row.eachCell({ includeEmpty: true }, (cell) => {
      let v = cell.value;
      if (v && typeof v === 'object') v = v.richText ? v.richText.map((r) => r.text).join('') : (v.result ?? v.text ?? '');
      cells.push(v == null ? '' : String(v));
    });
    rows.push(cells);
  });
  return rowsToStudents(rows);
}
