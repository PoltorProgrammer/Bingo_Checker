'use strict';

/********************************************
 * Bingo Checker
 * Table data is loaded from data/tables.json,
 * which is generated from data/tables.xlsx by
 * tools/build_tables.py (see README.md).
 ********************************************/

const STORAGE_KEY = 'bingoChecker.calledNumbers';
const HISTORY_KEY = 'bingoChecker.history';
const MAX_HISTORY = 500;   // how many changes the back arrow can step through
const MAX_NUMBER = 90;
const TABLES_URL = 'data/tables.json';

/********************************************
 * 1) SECTION DEFINITIONS
 ********************************************/
const sectionsDefinition = [
  { rowStart: 0, rowEnd: 2, colStart: 0, colEnd: 4, lighter: true  }, // #1
  { rowStart: 0, rowEnd: 2, colStart: 5, colEnd: 9, lighter: false }, // #2
  { rowStart: 3, rowEnd: 5, colStart: 0, colEnd: 4, lighter: false }, // #3
  { rowStart: 3, rowEnd: 5, colStart: 5, colEnd: 9, lighter: true  }, // #4
  { rowStart: 6, rowEnd: 8, colStart: 0, colEnd: 4, lighter: true  }, // #5
  { rowStart: 6, rowEnd: 8, colStart: 5, colEnd: 9, lighter: false }, // #6
];

// Where each section sits on a card, in the same order as sectionsDefinition.
const SECTION_NAMES = ['top left', 'top right', 'middle left', 'middle right', 'bottom left', 'bottom right'];
const TOP_CLOSEST = 5;   // how many cards the "closest to winning" summary lists
const RECENT_COUNT = 5;  // how many of the latest called numbers are highlighted

function getSectionIndex(row, col) {
  return sectionsDefinition.findIndex(s =>
    row >= s.rowStart && row <= s.rowEnd &&
    col >= s.colStart && col <= s.colEnd
  );
}

/********************************************
 * 2) DOM ELEMENTS + STATE
 ********************************************/
const singleNumberInput = document.getElementById('singleNumberInput');
const undoBtn = document.getElementById('undoBtn');
const clearNumbersBtn = document.getElementById('clearNumbersBtn');
const warningMsg = document.getElementById('warningMsg');
const calledNumbersContainer = document.getElementById('calledNumbersContainer');
const closestNote = document.getElementById('closestNote');
const winnerPanel = document.getElementById('winnerPanel');
const BASE_TITLE = document.title;
const closestContainer = document.getElementById('closestContainer');
const tablesContainer = document.getElementById('tablesContainer');

// Called numbers, in the order they were called (numbers, not strings).
let called = [];
let calledSet = new Set();

/*
  What the back arrow undoes: one entry per change, newest last.
    { type: 'add',    num }            a number was typed in
    { type: 'remove', num, index }     a chip was clicked away (index = its place in `called`)
    { type: 'clear',  numbers: [...] } "Clear All" (numbers = everything that was called)
*/
let undoStack = [];

/*
  Per-table view model, built once:
    sections : 6 arrays of the numbers in each subsection
    cells    : [{ td, num, section }] for every cell
    wrapper / status : DOM nodes we update in place
*/
let tables = [];

function createTableModels(tableObjects) {
  return tableObjects.map((obj, index) => ({
    index,
    name: obj.name,
    // Colours alternate by position, so they don't need to be stored in the data.
    colorClass: index % 2 === 0 ? 'table-odd' : 'table-even',
    data: obj.data,
    sections: sectionsDefinition.map(s => {
      const nums = [];
      for (let r = s.rowStart; r <= s.rowEnd; r++) {
        for (let c = s.colStart; c <= s.colEnd; c++) nums.push(obj.data[r][c]);
      }
      return nums;
    }),
    cells: [],
    wrapper: null,
    status: null,
    score: Infinity,
    uncalled: [],       // per section: how many of its numbers are still missing
    wonSections: [],
  }));
}

async function loadTables() {
  const response = await fetch(TABLES_URL, { cache: 'no-cache' });
  if (!response.ok) throw new Error(`HTTP ${response.status} loading ${TABLES_URL}`);
  const json = await response.json();
  if (!json || !Array.isArray(json.tables) || json.tables.length === 0) {
    throw new Error(`${TABLES_URL} contains no tables`);
  }
  return json.tables;
}

function showLoadError(err) {
  const onFile = window.location.protocol === 'file:';
  tablesContainer.innerHTML = '';
  const p = document.createElement('p');
  p.className = 'load-error';
  p.textContent = onFile
    ? 'Could not load the table data. Browsers block loading files when the page is opened ' +
      'directly from disk - run "python -m http.server" in this folder and open ' +
      'http://localhost:8000 instead.'
    : `Could not load the table data (${err.message}).`;
  tablesContainer.appendChild(p);
}

/********************************************
 * 3) PERSISTENCE
 ********************************************/
function saveState() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(called));
    localStorage.setItem(HISTORY_KEY, JSON.stringify(undoStack));
  } catch (e) {
    // Storage may be unavailable (private mode, quota) - the app still works.
  }
}

function isValidNumber(n) {
  return Number.isInteger(n) && n >= 1 && n <= MAX_NUMBER;
}

function isValidAction(a) {
  if (!a || typeof a !== 'object') return false;
  if (a.type === 'add') return isValidNumber(a.num);
  if (a.type === 'remove') return isValidNumber(a.num) && Number.isInteger(a.index) && a.index >= 0;
  if (a.type === 'clear') return Array.isArray(a.numbers) && a.numbers.every(isValidNumber);
  return false;
}

function loadState() {
  try {
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY));
    if (Array.isArray(saved)) {
      saved.forEach(n => {
        if (isValidNumber(n) && !calledSet.has(n)) {
          called.push(n);
          calledSet.add(n);
        }
      });
    }
  } catch (e) {
    // Corrupt or missing data: start fresh.
  }

  try {
    const savedHistory = JSON.parse(localStorage.getItem(HISTORY_KEY));
    if (Array.isArray(savedHistory) && savedHistory.every(isValidAction)) {
      undoStack = savedHistory.slice(-MAX_HISTORY);
      return;
    }
  } catch (e) {
    // fall through to the rebuilt history below
  }
  // No usable history (e.g. numbers saved by an older version): treat each number as one "add".
  undoStack = called.map(num => ({ type: 'add', num }));
}

/********************************************
 * 4) BUILD TABLES (once)
 ********************************************/
function buildTables() {
  tablesContainer.innerHTML = '';

  tables.forEach(t => {
    const wrapper = document.createElement('div');
    wrapper.className = 'table-wrapper';

    const tableEl = document.createElement('table');
    tableEl.classList.add('bingo-table', t.colorClass);

    const caption = document.createElement('caption');
    const nameEl = document.createElement('span');
    nameEl.textContent = t.name;
    const status = document.createElement('span');
    status.className = 'table-status';
    const captionRow = document.createElement('div');   // flex lives here, not on the <caption>
    captionRow.className = 'caption-row';
    captionRow.append(nameEl, status);
    caption.appendChild(captionRow);
    tableEl.appendChild(caption);

    t.data.forEach((rowData, row) => {
      const rowEl = document.createElement('tr');
      rowData.forEach((num, col) => {
        const td = document.createElement('td');
        td.textContent = num;
        const section = getSectionIndex(row, col);
        td.classList.add(sectionsDefinition[section].lighter ? 'sub-lighter' : 'sub-normal');
        if (col === 4) td.classList.add('sec-gap-right');                 // wider line between sections
        if (row % 3 === 2 && row < 8) td.classList.add('sec-gap-bottom');
        t.cells.push({ td, num, section });
        rowEl.appendChild(td);
      });
      tableEl.appendChild(rowEl);
    });

    wrapper.appendChild(tableEl);
    t.wrapper = wrapper;
    t.status = status;
    tablesContainer.appendChild(wrapper);
  });
}

/********************************************
 * 5) REFRESH (update everything from state)
 ********************************************/
function refreshTables() {
  tables.forEach(t => {
    // Uncalled count per section; score = best (lowest) section.
    const uncalled = t.sections.map(nums => nums.filter(n => !calledSet.has(n)).length);
    t.uncalled = uncalled;
    t.score = Math.min(...uncalled);
    t.wonSections = uncalled.map(u => u === 0);

    t.cells.forEach(({ td, num, section }) => {
      td.classList.toggle('highlight', calledSet.has(num));
      td.classList.toggle('section-won', t.wonSections[section]);
    });

    const isWinner = t.score === 0;
    t.wrapper.classList.toggle('has-winner', isWinner);
    t.status.textContent = isWinner ? 'WINNER' : `${t.score} left`;
  });

  // Closest to winning first; ties keep their original order.
  const sorted = [...tables].sort((a, b) => a.score - b.score || a.index - b.index);
  sorted.forEach(t => tablesContainer.appendChild(t.wrapper));

  return sorted;
}

function renderCalledNumbers() {
  undoBtn.disabled = undoStack.length === 0;
  clearNumbersBtn.disabled = called.length === 0;

  calledNumbersContainer.innerHTML = '';
  if (called.length === 0) {
    calledNumbersContainer.innerHTML = '<p>No numbers called yet.</p>';
    return;
  }

  // The last RECENT_COUNT numbers called, newest = 1, get a fading highlight (recent-1 ... recent-5)
  const recentRank = new Map();
  called.slice(-RECENT_COUNT).reverse().forEach((num, i) => recentRank.set(num, i + 1));

  // Shown in ascending order; `called` itself stays in call order.
  // Clicking a chip removes it (the back arrow brings it back).
  [...called].sort((a, b) => a - b).forEach(num => {
    const tag = document.createElement('button');
    tag.type = 'button';
    tag.className = 'called-number-tag';
    if (recentRank.has(num)) tag.classList.add('recent', `recent-${recentRank.get(num)}`);
    tag.title = `Click to remove ${num}`;
    tag.setAttribute('aria-label', `Remove called number ${num}`);
    tag.textContent = num;

    tag.addEventListener('click', () => removeCalledNumber(num));
    calledNumbersContainer.appendChild(tag);
  });
}

let winnerCount = 0;   // winning sections after the last render (used to spot a NEW bingo)

function renderResults(sortedTables) {
  const winners = [];   // one entry per winning section
  sortedTables.forEach(t => {
    t.wonSections.forEach((won, i) => {
      if (won) winners.push({ table: t, section: i });
    });
  });

  winnerCount = winners.length;
  const winning = winners.length > 0;
  document.body.classList.toggle('winning', winning);   // switches the whole page theme
  winnerPanel.hidden = !winning;
  winnerPanel.innerHTML = '';

  if (!winning) {
    document.title = BASE_TITLE;
    return;
  }

  document.title = `BINGO! Card ${shortName(winners[0].table.name)} - ${BASE_TITLE}`;

  const heading = document.createElement('h2');
  heading.className = 'win-title';
  heading.textContent = 'BINGO!';
  const sub = document.createElement('p');
  sub.className = 'win-sub';
  sub.textContent = winners.length === 1 ? '1 winning section' : `${winners.length} winning sections`;
  const tiles = document.createElement('div');
  tiles.className = 'win-tiles';

  winners.forEach(({ table, section }) => {
    const card = shortName(table.name);
    const tile = document.createElement('button');
    tile.type = 'button';
    tile.className = 'win-tile';
    tile.title = 'Click to jump to this card';
    tile.setAttribute('aria-label',
      `Card ${card}, section ${section + 1}, ${SECTION_NAMES[section]}. Jump to this card.`);

    // small map of the card: 2 columns x 3 rows, the winning section lit up
    const map = document.createElement('span');
    map.className = 'win-map';
    map.setAttribute('aria-hidden', 'true');
    SECTION_NAMES.forEach((_, i) => {
      const cell = document.createElement('span');
      if (i === section) cell.className = 'on';
      map.appendChild(cell);
    });

    const text = document.createElement('span');
    text.className = 'win-text';
    const cardEl = document.createElement('span');
    cardEl.className = 'win-card';
    cardEl.textContent = `Card ${card}`;
    const where = document.createElement('span');
    where.className = 'win-where';
    where.textContent = `Section ${section + 1} \u2013 ${SECTION_NAMES[section]}`;
    text.append(cardEl, where);

    tile.append(map, text);
    tile.addEventListener('click', () => jumpToCard(table));
    tiles.appendChild(tile);
  });

  winnerPanel.append(heading, sub, tiles);
}

// Scroll to a card in the Tables list and make it flash so it's easy to spot.
function jumpToCard(table) {
  table.wrapper.scrollIntoView({ behavior: 'smooth', block: 'center' });
  table.wrapper.classList.remove('flash');
  void table.wrapper.offsetWidth;   // restart the animation if it was already running
  table.wrapper.classList.add('flash');
  setTimeout(() => table.wrapper.classList.remove('flash'), 2200);
}

// "Table 49" -> "49"
function shortName(name) {
  return name.replace(/^Table\s+/i, '');
}

/*
  "Closest to winning": the TOP_CLOSEST tables that haven't won yet, with the section(s)
  that are nearest to complete and the numbers still missing in them. If more tables are
  tied with the last one shown, say how many were left out.
*/
function renderClosest(sortedTables) {
  closestContainer.innerHTML = '';
  closestNote.textContent = '';

  const contenders = sortedTables.filter(t => t.score > 0);
  if (called.length === 0 || contenders.length === 0) {
    const p = document.createElement('p');
    p.textContent = called.length === 0
      ? 'Call a number to see which cards are closest.'
      : 'Every card has a winning section.';
    closestContainer.appendChild(p);
    return;
  }

  const shown = contenders.slice(0, TOP_CLOSEST);
  const table = document.createElement('table');
  table.className = 'closest-table';
  const head = table.createTHead().insertRow();
  ['Card', 'Section', 'Left', 'Missing'].forEach(h => {
    const th = document.createElement('th');
    th.textContent = h;
    head.appendChild(th);
  });

  // Closest card goes LAST so it sits right above the Add Number input
  const body = table.createTBody();
  [...shown].reverse().forEach(t => {
    // every section that is as close as the card's best one (usually just one)
    const bestSections = t.uncalled
      .map((count, i) => (count === t.score ? i : -1))
      .filter(i => i >= 0);

    bestSections.forEach((sectionIdx, k) => {
      const row = body.insertRow();
      if (k === 0) row.className = 'first-of-card';

      const cardCell = row.insertCell();
      // the card number is on every row (so a row is never anonymous); the repeats are paler
      const badge = document.createElement('span');
      badge.className = 'card-badge' + (k === 0 ? '' : ' card-badge-repeat');
      badge.textContent = shortName(t.name);
      cardCell.appendChild(badge);

      const sectionCell = row.insertCell();
      sectionCell.textContent = `${sectionIdx + 1} `;
      const where = document.createElement('span');
      where.className = 'section-where';
      where.textContent = `(${SECTION_NAMES[sectionIdx]})`;
      sectionCell.appendChild(where);

      const leftPill = document.createElement('span');
      leftPill.className = 'left-pill' + (t.score === 1 ? ' left-one' : '');   // 1 left = about to win
      leftPill.textContent = t.score;
      row.insertCell().appendChild(leftPill);

      const missingCell = row.insertCell();
      t.sections[sectionIdx]
        .filter(n => !calledSet.has(n))
        .sort((a, b) => a - b)
        .forEach(n => {
          const chip = document.createElement('span');
          chip.className = 'missing-num';
          chip.textContent = n;
          missingCell.append(chip, ' ');   // the space keeps copied/spoken text readable
        });
    });
  });

  // The left-out cards tie with the farthest one shown (top row); the note sits by the title
  const lastScore = shown[shown.length - 1].score;
  const tiedLeftOut = contenders.slice(TOP_CLOSEST).filter(t => t.score === lastScore).length;
  if (tiedLeftOut > 0) {
    closestNote.textContent = `+ ${tiedLeftOut} more card${tiedLeftOut === 1 ? '' : 's'} also ${lastScore} left.`;
  }
  closestContainer.appendChild(table);
}

function refreshAll() {
  const sorted = refreshTables();
  renderCalledNumbers();
  renderResults(sorted);
  renderClosest(sorted);
  saveState();
}

/********************************************
 * 6) ACTIONS
 ********************************************/
function showWarning(msg) {
  warningMsg.textContent = msg;
}

function addCalledNumber() {
  showWarning('');

  const raw = singleNumberInput.value.trim();
  if (!raw) return;

  if (!/^\d{1,2}$/.test(raw) || Number(raw) < 1 || Number(raw) > MAX_NUMBER) {
    showWarning(`Use a number from 1 to ${MAX_NUMBER}!`);
    singleNumberInput.select();
    return;
  }

  const num = Number(raw); // "07" -> 7
  if (calledSet.has(num)) {
    showWarning(`"${num}" already called!`);
    singleNumberInput.select();
    return;
  }

  called.push(num);
  calledSet.add(num);
  recordChange({ type: 'add', num });
  singleNumberInput.value = '';
  singleNumberInput.focus();
  const winnersBefore = winnerCount;
  refreshAll();
  // This number completed a section: go to the top so the BINGO! box is in view
  if (winnerCount > winnersBefore) scrollToTop();
}

function scrollToTop() {
  // On a phone the open keyboard keeps the focused input in view, which fights the scroll
  // and leaves the BINGO! box half cut off. Dropping the focus (and so the keyboard) lets
  // the page go all the way up; tap the input again to carry on. Desktop keeps the focus.
  const touch = window.matchMedia && window.matchMedia('(pointer: coarse)').matches;
  if (touch) singleNumberInput.blur();

  const calm = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  window.scrollTo({ top: 0, behavior: calm ? 'auto' : 'smooth' });

  // If anything pulled the page back down meanwhile (keyboard closing, layout shifting), finish the job
  setTimeout(() => { if (window.scrollY > 0) window.scrollTo({ top: 0, behavior: 'auto' }); }, 600);
}

function recordChange(action) {
  undoStack.push(action);
  if (undoStack.length > MAX_HISTORY) undoStack.shift();
}

function removeCalledNumber(num) {
  const index = called.indexOf(num);
  if (index === -1) return;
  called.splice(index, 1);
  calledSet.delete(num);
  recordChange({ type: 'remove', num, index });
  showWarning('');
  refreshAll();
}

/* The back arrow: reverse the most recent change (add, remove or clear). */
function undoLastChange() {
  const action = undoStack.pop();
  if (!action) return;

  if (action.type === 'add') {
    const i = called.indexOf(action.num);
    if (i !== -1) called.splice(i, 1);
  } else if (action.type === 'remove') {
    if (!calledSet.has(action.num)) called.splice(Math.min(action.index, called.length), 0, action.num);
  } else if (action.type === 'clear') {
    called = [...action.numbers];
  }
  calledSet = new Set(called);

  showWarning('');
  refreshAll();
}

function clearAllNumbers() {
  if (called.length === 0) return;
  if (!window.confirm('Are you sure you want to clear all called numbers?')) return;
  recordChange({ type: 'clear', numbers: [...called] });
  called = [];
  calledSet = new Set();
  showWarning('');
  refreshAll();
}

/********************************************
 * 7) EVENT LISTENERS + STARTUP
 ********************************************/
undoBtn.addEventListener('click', undoLastChange);
clearNumbersBtn.addEventListener('click', clearAllNumbers);
singleNumberInput.addEventListener('keydown', e => {
  if (e.key === 'Enter') addCalledNumber();
});

loadState();
renderCalledNumbers(); // show saved numbers right away, before the tables arrive
loadTables()
  .then(tableObjects => {
    tables = createTableModels(tableObjects);
    buildTables();
    refreshAll();
  })
  .catch(showLoadError);
