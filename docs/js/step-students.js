// Step 1: exam name and student list (pasted from Ninova or uploaded as
// .txt / .xls / .xlsx / .csv), with a live preview of what was read. Ninova's
// grade export has no names, so it is matched to the list by student number.

import { getState, set, update, dropPlan } from './store.js';
import { t } from './i18n.js';
import { parseNinovaText, parsePasted, parseCsv, parseSpreadsheet, addAverages } from './parse.js';
import { confirmDropPlan, showToast, wireDropzone, el } from './ui.js';

let parseFailed = false; // the last input was non-empty but gave no students
let fileName = '';
let lastPaste = '';
let listSignature = null;

export function initStudents() {
  const name = document.getElementById('exam-name');
  name.addEventListener('input', () => set({ examName: name.value.trim() }));

  document.querySelectorAll('[data-input-tab]').forEach((tab) => {
    tab.addEventListener('click', () => {
      document.querySelectorAll('[data-input-tab]').forEach((other) => {
        const on = other === tab;
        other.classList.toggle('active', on);
        other.setAttribute('aria-selected', String(on));
      });
      document.querySelectorAll('[data-input-panel]').forEach((panel) => {
        panel.hidden = panel.dataset.inputPanel !== tab.dataset.inputTab;
      });
    });
  });

  const area = document.getElementById('paste-area');
  let debounce;
  area.addEventListener('input', () => {
    clearTimeout(debounce);
    debounce = setTimeout(() => applyPaste(area), 250);
  });

  wireDropzone(
    document.getElementById('student-drop'),
    document.getElementById('student-file'),
    loadFile,
  );

  document.getElementById('students-clear').addEventListener('click', async () => {
    if (!(await confirmDropPlan())) return;
    area.value = '';
    lastPaste = '';
    fileName = '';
    parseFailed = false;
    replaceStudents([]);
  });
}

// Settings arrived from elsewhere (restore, template): write them into the form.
export function hydrateStudents(s) {
  document.getElementById('exam-name').value = s.examName;
}

// A template replaced the student list: the pasted text or file name on
// screen no longer describes it.
export function resetStudentInputs() {
  document.getElementById('paste-area').value = '';
  lastPaste = '';
  fileName = '';
  parseFailed = false;
}

function replaceStudents(students) {
  update((s) => {
    s.students = students;
    dropPlan(s);
  });
}

const isNameless = (students) => students.length > 0 && students.every((st) => !st.rawName);
const isNamed = (students) => students.some((st) => st.rawName);

// Puts a newly read list in place. Grades without names and a list with names
// belong together, whichever comes first: the averages go to the same student
// numbers. Returns false when the current list was kept as it was.
function loadStudents(incoming) {
  const current = getState().students;
  const gradesArrived = isNameless(incoming) && isNamed(current);
  const namesArrived = isNamed(incoming) && isNameless(current);
  if (!gradesArrived && !namesArrived) {
    replaceStudents(incoming);
    if (isNameless(incoming)) showToast(t('gradesNoNames'));
    return true;
  }

  const [list, graded] = gradesArrived ? [current, incoming] : [incoming, current];
  const { students, matched, unknown } = addAverages(list, graded);
  if (!matched) {
    if (namesArrived) replaceStudents(incoming); // an unrelated list
    else showToast(t('gradesNoMatch'), true);
    return namesArrived;
  }
  replaceStudents(students);
  const messages = [t('gradesMatched', { n: matched, total: list.length })];
  if (unknown) messages.push(t('gradesUnknown', { n: unknown }));
  showToast(messages.join(' · '), unknown > 0);
  return true;
}

async function applyPaste(area) {
  const text = area.value;
  if (text === lastPaste) return;
  if (!(await confirmDropPlan())) {
    area.value = lastPaste;
    return;
  }
  lastPaste = text;
  fileName = '';
  const students = text.trim() ? parsePasted(text) : [];
  parseFailed = text.trim() !== '' && students.length === 0;
  loadStudents(students);
}

async function loadFile(file) {
  let students;
  try {
    if (/\.txt$/i.test(file.name)) students = parseNinovaText(await file.text());
    else if (/\.(csv|tsv)$/i.test(file.name)) students = parseCsv(await file.text());
    else students = await parseSpreadsheet(await file.arrayBuffer());
  } catch (err) {
    console.error(err);
    showToast(t('parseError'), true);
    return;
  }
  if (!(await confirmDropPlan())) return;
  parseFailed = students.length === 0;
  if (loadStudents(students)) fileName = students.length ? file.name : '';
  renderStudents(getState());
}

export function renderStudents(s) {
  const n = s.students.length;
  const count = document.getElementById('student-count');
  count.textContent = String(n);
  count.classList.toggle('zero', n === 0);
  document.getElementById('students-clear').hidden = n === 0;

  const empty = document.getElementById('student-empty');
  const list = document.getElementById('student-list');
  empty.hidden = n > 0;
  list.hidden = n === 0;
  empty.classList.toggle('error', parseFailed);
  document.getElementById('student-empty-text').textContent = t(parseFailed ? 'parseError' : 'noStudents');
  document.getElementById('student-file-name').textContent = fileName ? t('fileLoaded', { name: fileName }) : '';

  // Rebuild the preview only when the list itself changed, not on every
  // keystroke in the exam name.
  const signature = s.students.map((st) => `${st.id}\u0001${st.rawName}\u0001${st.average ?? ''}`).join('\u0002');
  if (signature === listSignature) return;
  listSignature = signature;
  const hasAvg = s.students.some((st) => st.average != null);
  list.classList.toggle('has-avg', hasAvg);
  const frag = document.createDocumentFragment();
  s.students.forEach((st, i) => {
    const row = el('div', 'st-row');
    row.appendChild(el('span', 'st-n', String(i + 1)));
    row.appendChild(el('span', 'st-id', st.id));
    const nameCell = el('span', 'st-name', st.rawName);
    nameCell.title = st.rawName;
    row.appendChild(nameCell);
    if (hasAvg) {
      row.appendChild(el('span', 'st-avg', st.average != null ? String(st.average) : '—'));
    }
    frag.appendChild(row);
  });
  list.replaceChildren(frag);
}
