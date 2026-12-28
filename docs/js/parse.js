// Student list parsing: Ninova text / .txt, CSV/TSV, .xlsx (via ExcelJS) and
// Ninova's grade export (an HTML page named .xls).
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

// Most specific first: a sheet may hold both a row-number column ("No") and
// the student number ("Öğrenci No"). Ninova's grade export heads it "Öğrenciler".
const ID_HEADERS = ['ogrenci no', 'ogrenci numarasi', 'ogrenciler', 'okul no', 'student id', 'numara', 'no', 'id'];
const NAME_HEADERS = ['ad soyad', 'adi soyadi', 'ad-soyad', 'isim', 'name', 'full name', 'student name'];
const FIRST_NAME_HEADERS = ['ad', 'adi'];
const SURNAME_HEADERS = ['soyad', 'soyadi'];
const AVG_HEADERS = ['ortalama', 'genel ortalama', 'ort', 'ort.', 'average', 'avg'];
const HEADER_SEARCH_ROWS = 20;

// Finds the header row: an ID column plus a name or average column. Looking
// for both lets title rows above it ("BLG102E Not Dökümü") pass by. Returns
// {row, id, names, avg} (names: column list, empty when the table has no
// names; avg: -1 when absent) or null.
function findHeader(rows) {
  for (let i = 0; i < Math.min(rows.length, HEADER_SEARCH_ROWS); i++) {
    const cells = rows[i].map(normalizeHeader);
    const find = (wanted) => {
      for (const h of wanted) {
        const at = cells.indexOf(h);
        if (at !== -1) return at;
      }
      return -1;
    };
    const id = find(ID_HEADERS);
    const name = find(NAME_HEADERS);
    const first = find(FIRST_NAME_HEADERS);
    const last = find(SURNAME_HEADERS);
    const avg = find(AVG_HEADERS);
    let names = [];
    if (name !== -1) names = [name];
    else if (first !== -1 && last !== -1) names = [first, last];
    if (id === -1 || (!names.length && avg === -1)) continue;
    // An unknown heading next to the ID is still the name if it holds names;
    // in Ninova's grade export that column is the first grade.
    if (!names.length && holdsNames(rows.slice(i + 1), id + 1)) names = [id + 1];
    return { row: i, id, names, avg };
  }
  return null;
}

// True when most cells of a column are at least two words of letters.
function holdsNames(rows, col) {
  const named = rows.filter((cells) => /\p{L}\s+\p{L}/u.test(String(cells[col] ?? '')));
  return named.length * 2 > rows.length;
}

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
// columns), unless a header row says otherwise. Delimiter sniffed per file;
// quoted fields supported. A header row (non-numeric first cell) is skipped.
export function parseCsv(text) {
  return rowsToStudents(splitRows(text));
}

// The paste box takes Ninova lists first and foremost. Those are tab-separated
// too ("150220722<TAB>Ahmet Yılmaz (yilmaza22)"), so a tab alone does not make
// a table. A gradebook header does, and so does a list split by "," or ";".
export function parsePasted(text) {
  const rows = splitRows(text);
  const header = findHeader(rows);
  const isTable = header
    ? header.avg !== -1 || !text.includes('\t')
    : /^\s*\d+\s*[;,]/.test(text);
  if (isTable) {
    const students = rowsToStudents(rows);
    if (students.length) return students;
  }
  return parseNinovaText(text);
}

function splitRows(text) {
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

  return rows;
}

// Shared for CSV and xlsx: rows of cells -> students.
// A Kepler gradebook is read by its header row, with any number of grade
// columns before "Ortalama". Without an average column the plain list rules
// apply: ID, then the name (possibly split over the remaining columns). A
// gradebook without names (Ninova's) gives students with an empty name.
export function rowsToStudents(rows) {
  const header = findHeader(rows);
  const idCol = header ? header.id : 0;
  const plain = !header || (header.avg === -1 && idCol === 0 && header.names[0] === 1);

  const students = [];
  for (const cells of header ? rows.slice(header.row + 1) : rows) {
    const trimmed = cells.map((c) => String(c ?? '').trim());
    const id = trimmed[idCol];
    const nameCells = plain ? trimmed.slice(1) : header.names.map((c) => trimmed[c]);
    const name = nameCells.filter(Boolean).join(' ');
    if (!id || (!name && (!header || header.names.length))) continue;
    if (!/\d/.test(id)) continue; // header or summary row ("Öğrenci No", "Ortalama", …)
    students.push(makeStudent(id, name, header && header.avg !== -1 ? parseAverage(trimmed[header.avg]) : null));
  }
  return students;
}

// Adds the averages of `graded` to the same student numbers in `students`.
// Returns {students, matched, unknown}; unknown: how many graded students are
// not in the list (they are left out: the list decides who sits the exam).
export function addAverages(students, graded) {
  const averages = new Map(graded.map((st) => [st.id, st.average]));
  const ids = new Set(students.map((st) => st.id));
  return {
    students: students.map((st) => (averages.has(st.id) ? { ...st, average: averages.get(st.id) } : st)),
    matched: students.filter((st) => averages.has(st.id)).length,
    unknown: graded.filter((st) => !ids.has(st.id)).length,
  };
}

// Any spreadsheet upload. Told apart by content, not by name: Ninova's grade
// export is an HTML page called .xls, a real .xlsx is a zip.
export async function parseSpreadsheet(arrayBuffer) {
  const start = new TextDecoder().decode(arrayBuffer.slice(0, 64)).trimStart();
  return start.startsWith('<')
    ? parseHtmlTable(new TextDecoder().decode(arrayBuffer))
    : parseXlsx(arrayBuffer);
}

// The first table with a known header row. DOMParser builds an inert document:
// nothing in the file runs or loads.
export function parseHtmlTable(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  for (const table of doc.querySelectorAll('table')) {
    const rows = Array.from(table.rows, (row) =>
      Array.from(row.cells, (cell) => cell.textContent.replace(/\s+/g, ' ').trim()));
    if (findHeader(rows)) return rowsToStudents(rows);
  }
  return [];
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
