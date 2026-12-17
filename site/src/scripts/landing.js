const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));
const reduceMotion = window.matchMedia('(prefers-reduced-motion: reduce)');
const liveVersion = $('#content').dataset.liveVersion;

const escapeHtml = text =>
  String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const escapeAttr = text => escapeHtml(text).replace(/'/g, '&#39;').replace(/"/g, '&quot;');

let toastTimer;
const toast = (message, error = false) => {
  const element = $('#toast');
  element.textContent = message;
  element.classList.toggle('error', error);
  element.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => element.classList.remove('show'), 3200);
};

const copyText = async (text, button) => {
  try {
    await navigator.clipboard.writeText(text);
    if (button) {
      button.dataset.state = 'done';
      setTimeout(() => delete button.dataset.state, 1400);
    }
    toast('Copied to clipboard.');
  } catch {
    toast('Copy failed. Select the text and copy it manually.', true);
  }
};

const easeOut = t => 1 - Math.pow(2, -10 * t);

const settle = ({ element, from, to, indicator, onDone }) => {
  if (reduceMotion.matches || from === to) {
    element.textContent = to.toFixed(1);
    indicator.dataset.state = 'stable';
    onDone?.();
    return;
  }
  indicator.dataset.state = 'settling';
  const start = performance.now();
  const duration = 640;
  const run = (element.settleRun = {});
  const finish = () => {
    if (run.finished || element.settleRun !== run) return;
    run.finished = true;
    element.textContent = to.toFixed(1);
    indicator.dataset.state = 'stable';
    onDone?.();
  };
  const frame = now => {
    if (run.finished || element.settleRun !== run) return;
    const t = Math.min(1, (now - start) / duration);
    if (t >= 1) return finish();
    const wobble = Math.sin(t * 18) * (1 - t) * Math.abs(to - from) * 0.04;
    element.textContent = Math.max(0, from + (to - from) * easeOut(t) + wobble).toFixed(1);
    requestAnimationFrame(frame);
  };
  requestAnimationFrame(frame);
  setTimeout(finish, duration + 120);
};

const reading = $('[data-reading]');
const readingImport = $('[data-reading-import]');
const readingLive = $('[data-reading-live]');
const indicator = $('[data-indicator]');
const indicatorText = $('[data-indicator-text]');
let current = Number(reading.textContent);

$$('input[name="weigh-import"]').forEach(input =>
  input.addEventListener('change', () => {
    const target = Number(input.dataset.kb);
    readingImport.textContent = `import ${input.dataset.imports}`;
    indicatorText.textContent = 'Settling';
    settle({
      element: reading,
      from: current,
      to: target,
      indicator,
      onDone: () => {
        indicatorText.textContent = 'Stable';
        readingLive.textContent = `${input.dataset.label} weighs ${input.dataset.kb} KB, min+gzip.`;
      },
    });
    current = target;
  })
);

const INSTALL = { npm: 'npm i', pnpm: 'pnpm add', yarn: 'yarn add', bun: 'bun add' };
const applyPackageManager = name => {
  const manager = INSTALL[name] ? name : 'npm';
  const command = `${INSTALL[manager]} excel-bridge`;
  $$('[data-install]').forEach(block => {
    $('.verb', block).textContent = INSTALL[manager];
    $('.install-copy', block).dataset.copy = command;
    const radio = $(`input[value='${manager}']`, block);
    if (radio) radio.checked = true;
  });
  try {
    localStorage.setItem('excel-bridge:pm', manager);
  } catch {}
};
$$('.pm input').forEach(radio =>
  radio.addEventListener('change', () => applyPackageManager(radio.value))
);
let savedManager = 'npm';
try {
  savedManager = localStorage.getItem('excel-bridge:pm') || 'npm';
} catch {}
applyPackageManager(savedManager);
$$('[data-copy]').forEach(button =>
  button.addEventListener('click', () => copyText(button.dataset.copy, button))
);

const tabs = $$('.code-tabs [role="tab"]');
const panels = tabs.map(tab => document.getElementById(tab.getAttribute('aria-controls')));
let activeSample = 0;
const selectSample = (index, focus = false) => {
  activeSample = index;
  tabs.forEach((tab, tabIndex) => {
    const selected = tabIndex === index;
    tab.setAttribute('aria-selected', String(selected));
    tab.tabIndex = selected ? 0 : -1;
    panels[tabIndex].hidden = !selected;
  });
  if (focus) tabs[index].focus();
};
const nextTabIndex = (key, currentIndex, count) => {
  if (key === 'ArrowRight') return (currentIndex + 1) % count;
  if (key === 'ArrowLeft') return (currentIndex - 1 + count) % count;
  if (key === 'Home') return 0;
  if (key === 'End') return count - 1;
  return -1;
};
tabs.forEach((tab, index) => {
  tab.addEventListener('click', () => selectSample(index));
  tab.addEventListener('keydown', event => {
    const next = nextTabIndex(event.key, index, tabs.length);
    if (next < 0) return;
    event.preventDefault();
    selectSample(next, true);
  });
});
const copySample = $('[data-copy-sample]');
copySample?.addEventListener('click', async () => {
  await copyText(panels[activeSample].textContent, copySample);
});

const COLS = ['Product', 'Q1', 'Q2', 'Q3', 'Total'];
const CREDIT = ['Made with', 'excel-bridge'];
const CREDIT_URL = 'https://github.com/KevinArce98/excel-bridge';
const FILTER_RANGE = 'A1:E5';
const FILE_NAME = 'sales-report.xlsx';
const seed = [
  ['Laptops', 45000, 52000, 48000],
  ['Monitors', 18000, 21000, 19500],
  ['Keyboards', 9000, 11000, 10500],
  ['Mice', 6000, 7200, 6800],
];
let rows = seed.map(row => row.slice());
let lastBlob = null;
let lastFileKb = 0;

const FILTER_BTN =
  "<span class='filter-btn' aria-hidden='true'><svg viewBox='0 0 10 10'><path d='M2.5 3.8 5 6.3 7.5 3.8'/></svg></span>";
const fmt = value => value.toLocaleString('en-US');
const colLetter = index => {
  let letters = '';
  let n = index + 1;
  while (n > 0) {
    const remainder = (n - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
};

const lerpHex = (a, b, t) => {
  const pa = [1, 3, 5].map(i => parseInt(a.slice(i, i + 2), 16));
  const pb = [1, 3, 5].map(i => parseInt(b.slice(i, i + 2), 16));
  return `#${pa
    .map((v, i) =>
      Math.round(v + (pb[i] - v) * t)
        .toString(16)
        .padStart(2, '0')
    )
    .join('')}`;
};
const SCALE = ['#f8696b', '#ffeb84', '#63be7b'];
const scaleColor = (value, min, max) => {
  if (max === min) return SCALE[1];
  const t = (value - min) / (max - min);
  return t <= 0.5 ? lerpHex(SCALE[0], SCALE[1], t * 2) : lerpHex(SCALE[1], SCALE[2], (t - 0.5) * 2);
};
const rowTotal = row => row[1] + row[2] + row[3];
const colTotal = column => rows.reduce((sum, row) => sum + row[column], 0);

const renderWriteGrid = () => {
  const grid = $('#writeGrid');
  const quarters = rows.flatMap(row => [row[1], row[2], row[3]]);
  const min = Math.min(...quarters);
  const max = Math.max(...quarters);
  let html = "<thead><tr><th class='corner rowh' aria-hidden='true'></th>";
  COLS.forEach((_, index) => (html += `<th class='colh' scope='col'>${colLetter(index)}</th>`));
  html += "</tr></thead><tbody><tr class='headrow'><td class='rowh'>1</td>";
  COLS.forEach(
    (column, index) =>
      (html += `<td class='cell has-filter${index === 0 ? '' : ' num'}'><span class='cval'>${column}</span>${FILTER_BTN}</td>`)
  );
  html += '</tr>';
  rows.forEach((row, rowIndex) => {
    const sheetRow = rowIndex + 2;
    html += `<tr><td class='rowh'>${sheetRow}</td>`;
    html += `<td class='cell'><input type='text' value='${escapeAttr(row[0])}' data-r='${rowIndex}' data-c='0' aria-label='Product, row ${sheetRow}' /></td>`;
    for (let column = 1; column <= 3; column++) {
      html += `<td class='cell num' style='background:${scaleColor(row[column], min, max)}'><input type='text' inputmode='numeric' value='${row[column]}' data-r='${rowIndex}' data-c='${column}' aria-label='${COLS[column]} for ${escapeAttr(row[0])}' /></td>`;
    }
    html += `<td class='cell num formula' title='=SUM(B${sheetRow}:D${sheetRow})'><span class='cval'>${fmt(rowTotal(row))}</span></td></tr>`;
  });
  html +=
    "<tr class='totalrow'><td class='rowh'>6</td><td class='cell'><span class='cval'>Total</span></td>";
  for (let column = 1; column <= 3; column++)
    html += `<td class='cell num formula' title='=SUM(${colLetter(column)}2:${colLetter(column)}5)'><span class='cval'>${fmt(colTotal(column))}</span></td>`;
  html += `<td class='cell num formula' title='=SUM(E2:E5)'><span class='cval'>${fmt(rows.reduce((sum, row) => sum + rowTotal(row), 0))}</span></td></tr>`;
  html += `<tr><td class='rowh'>7</td><td class='cell'><span class='cval'>${CREDIT[0]}</span></td><td class='cell link' title='${CREDIT_URL}'><span class='cval'>${CREDIT[1]}</span></td><td class='cell'></td><td class='cell'></td><td class='cell'></td></tr></tbody>`;
  grid.innerHTML = html;
  $$('#writeGrid input').forEach(input => {
    input.addEventListener('input', onCellInput);
    input.addEventListener('focus', () => input.select());
  });
};

const updateComputed = () => {
  const body = $('#writeGrid').tBodies[0];
  const quarters = rows.flatMap(row => [row[1], row[2], row[3]]);
  const min = Math.min(...quarters);
  const max = Math.max(...quarters);
  rows.forEach((row, rowIndex) => {
    const tr = body.rows[rowIndex + 1];
    for (let column = 1; column <= 3; column++)
      tr.cells[column + 1].style.background = scaleColor(row[column], min, max);
    tr.cells[5].querySelector('.cval').textContent = fmt(rowTotal(row));
  });
  const totalRow = body.rows[rows.length + 1];
  for (let column = 1; column <= 3; column++)
    totalRow.cells[column + 1].querySelector('.cval').textContent = fmt(colTotal(column));
  totalRow.cells[5].querySelector('.cval').textContent = fmt(
    rows.reduce((sum, row) => sum + rowTotal(row), 0)
  );
};

function onCellInput(event) {
  const row = Number(event.target.dataset.r);
  const column = Number(event.target.dataset.c);
  if (column === 0) {
    rows[row][0] = event.target.value;
    return;
  }
  const value = parseFloat(event.target.value.replace(/[^0-9.-]/g, ''));
  rows[row][column] = Number.isNaN(value) ? 0 : value;
  updateComputed();
}

const buildSheet = () => {
  const data = [COLS.slice()];
  rows.forEach((row, index) => {
    const sheetRow = index + 2;
    data.push([row[0], row[1], row[2], row[3], { formula: `SUM(B${sheetRow}:D${sheetRow})` }]);
  });
  data.push([
    'Total',
    { formula: 'SUM(B2:B5)' },
    { formula: 'SUM(C2:C5)' },
    { formula: 'SUM(D2:D5)' },
    { formula: 'SUM(E2:E5)' },
  ]);
  data.push(CREDIT.slice());
  const styles = {};
  for (let column = 0; column < 5; column++)
    styles[`0-${column}`] = {
      background: '#22C55E',
      color: '#08260F',
      bold: true,
      align: column === 0 ? 'left' : 'right',
    };
  for (let column = 0; column < 5; column++)
    styles[`5-${column}`] = {
      background: '#ECFDF5',
      bold: true,
      align: column === 0 ? 'left' : 'right',
      numberFormat: column === 0 ? undefined : '#,##0',
    };
  for (let row = 1; row <= 4; row++)
    for (let column = 1; column <= 4; column++)
      styles[`${row}-${column}`] = { numberFormat: '#,##0', align: 'right' };
  return {
    data,
    styles,
    conditionalFormats: [
      { type: 'colorScale', range: 'B2:D5', colors: ['#F8696B', '#FFEB84', '#63BE7B'] },
    ],
    hyperlinks: [{ range: 'B7', url: CREDIT_URL, tooltip: 'excel-bridge on GitHub' }],
    options: {
      name: 'Sales',
      freezePane: { row: 1 },
      autoFilter: { range: FILTER_RANGE },
      autoWidth: true,
    },
  };
};

const setStatus = (text, state) => {
  const status = $('[data-status]');
  status.textContent = text;
  status.dataset.state = state;
};

const printSlip = ({ kb, rowsCount, colsCount, formulas }) => {
  const time = new Date().toLocaleTimeString('en-GB', {
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  });
  const date = new Date().toISOString().slice(0, 10);
  const slot = $('[data-slip]');
  slot.innerHTML = `
    <article class="slip" aria-label="Weighing slip for ${FILE_NAME}, ${kb} KB">
      <p class="slip-head"><span>excel-bridge ${escapeHtml(liveVersion)}</span><span>GLP</span></p>
      <dl>
        <div><dt>Date</dt><dd>${date}</dd></div>
        <div><dt>Time</dt><dd>${time}</dd></div>
        <div><dt>File</dt><dd>${FILE_NAME}</dd></div>
        <div><dt>Sheet</dt><dd>Sales · ${rowsCount}×${colsCount}</dd></div>
        <div><dt>Filter</dt><dd>${FILTER_RANGE}</dd></div>
        <div><dt>Contents</dt><dd>styles, ${formulas} formulas, color scale, 1 link</dd></div>
      </dl>
      <p class="slip-net"><span>Net</span><b>${kb} KB</b></p>
      <p class="slip-sign">Weighed in your browser. Nothing uploaded.</p>
    </article>`;
  if (!reduceMotion.matches) {
    slot.classList.remove('feeding');
    void slot.offsetWidth;
    slot.classList.add('feeding');
  }
};

let EB = null;

const download = () => {
  if (!EB) {
    toast('The live library failed to load. The code samples below still apply.', true);
    return;
  }
  const sheet = buildSheet();
  let blob;
  try {
    blob = new EB.Writer({ creator: 'excel-bridge demo', title: 'Sales Report' }).createWorkbook([
      sheet,
    ]);
  } catch (error) {
    toast(`Could not build the workbook: ${error.message}`, true);
    return;
  }
  lastBlob = blob;
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = FILE_NAME;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);

  const kbValue = blob.size / 1000;
  const kb = kbValue.toFixed(1);
  const formulas = sheet.data
    .flat()
    .filter(
      value => value !== null && typeof value === 'object' && typeof value.formula === 'string'
    ).length;
  const fileIndicator = $('[data-file-indicator]');
  $('span', fileIndicator).textContent = 'Settling';
  settle({
    element: $('[data-file-reading]'),
    from: lastFileKb,
    to: Number(kb),
    indicator: fileIndicator,
    onDone: () => ($('span', fileIndicator).textContent = 'Stable'),
  });
  lastFileKb = Number(kb);
  printSlip({ kb, rowsCount: sheet.data.length, colsCount: COLS.length, formulas });
  setStatus(`weighed · ${FILE_NAME} · ${kb} KB`, 'ready');
  $('#roundtripBtn').disabled = false;
  toast(`${FILE_NAME} weighs ${kb} KB. It is in your downloads.`);
};

const resetData = () => {
  rows = seed.map(row => row.slice());
  renderWriteGrid();
  toast('Sample data reset.');
};

const safeColor = color =>
  typeof color === 'string' && /^#[0-9a-f]{3,8}$/i.test(color) ? color : '';
const colIndex = letters =>
  letters
    .toUpperCase()
    .split('')
    .reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
const firstCellKey = range => {
  const match = /^\$?([A-Z]+)\$?(\d+)/i.exec(String(range || ''));
  return match ? `${Number(match[2]) - 1}-${colIndex(match[1])}` : null;
};
const filterHeaderKeys = autoFilter => {
  const match =
    autoFilter &&
    /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?\d+)?$/i.exec(String(autoFilter.range || ''));
  if (!match) return {};
  const keys = {};
  for (let column = colIndex(match[1]); column <= colIndex(match[3] || match[1]); column++)
    keys[`${Number(match[2]) - 1}-${column}`] = true;
  return keys;
};

const cellDisplay = cell => {
  if (!cell) return { text: '', cls: 'empty' };
  if (cell.formula && (cell.value === null || cell.value === undefined || cell.value === ''))
    return { text: `=${cell.formula}`, cls: 'formula' };
  switch (cell.type) {
    case 'number':
      return {
        text:
          typeof cell.value === 'number' ? cell.value.toLocaleString('en-US') : String(cell.value),
        cls: 'num type-num',
      };
    case 'date': {
      const date = cell.value instanceof Date ? cell.value : new Date(cell.value);
      return {
        text: Number.isNaN(date.getTime())
          ? String(cell.value)
          : date.toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' }),
        cls: 'type-date',
      };
    }
    case 'boolean':
      return { text: cell.value ? 'TRUE' : 'FALSE', cls: 'num type-bool' };
    case 'empty':
      return { text: '', cls: 'empty' };
    default:
      return { text: cell.value == null ? '' : String(cell.value), cls: '' };
  }
};

const renderParsed = (workbook, name) => {
  const out = $('#readOut');
  if (!workbook?.sheets?.length) {
    out.innerHTML = `<p class='read-error'>No sheets found in <b>${escapeHtml(name)}</b>.</p>`;
    return;
  }
  let active = 0;
  const draw = () => {
    const sheet = workbook.sheets[active];
    const data = sheet.data || [];
    const maxCols = data.reduce((max, row) => Math.max(max, row ? row.length : 0), 0);
    const shown = Math.min(data.length, 60);
    const counts = { string: 0, number: 0, date: 0, formula: 0 };
    data.forEach(row =>
      row?.forEach(cell => {
        if (!cell) return;
        if (cell.formula) counts.formula++;
        else if (counts[cell.type] !== undefined) counts[cell.type]++;
      })
    );
    const links = sheet.hyperlinks || [];
    const facts = [
      ['File', name],
      ['Sheet', sheet.name || 'Sheet1'],
      ['Size', `${data.length}×${maxCols}`],
      ...(workbook.metadata?.creator ? [['Creator', String(workbook.metadata.creator)]] : []),
      ...(counts.string ? [['Text', counts.string]] : []),
      ...(counts.number ? [['Numbers', counts.number]] : []),
      ...(counts.date ? [['Dates', counts.date]] : []),
      ...(counts.formula ? [['Formulas', counts.formula]] : []),
      ...(sheet.autoFilter ? [['Filter', sheet.autoFilter.range]] : []),
      ...(links.length ? [['Links', links.length]] : []),
    ];
    let html = `<dl class='read-facts'>${facts.map(([term, value]) => `<div><dt>${term}</dt><dd>${escapeHtml(value)}</dd></div>`).join('')}</dl>`;
    const linkAt = {};
    links.forEach(link => {
      const key = firstCellKey(link.range);
      if (key) linkAt[key] = link.url || `#${link.location}`;
    });
    const filterHead = filterHeaderKeys(sheet.autoFilter);
    if (workbook.sheets.length > 1) {
      html += `<div class='sheet-tabs' role='tablist' aria-label='Sheets'>${workbook.sheets
        .map(
          (entry, index) =>
            `<button type='button' class='sheet-tab' data-i='${index}' role='tab' aria-selected='${index === active}' tabindex='${index === active ? 0 : -1}'>${escapeHtml(entry.name || `Sheet${index + 1}`)}</button>`
        )
        .join('')}</div>`;
    }
    html += `<div class='sheet-shell'><div class='grid-scroll'><table class='xl readonly' aria-label='Read spreadsheet ${escapeAttr(sheet.name || '')}'><thead><tr><th class='corner rowh'></th>`;
    for (let column = 0; column < maxCols; column++)
      html += `<th class='colh'>${colLetter(column)}</th>`;
    html += '</tr></thead><tbody>';
    for (let rowIndex = 0; rowIndex < shown; rowIndex++) {
      const row = data[rowIndex] || [];
      html += `<tr><td class='rowh'>${rowIndex + 1}</td>`;
      for (let column = 0; column < maxCols; column++) {
        const cell = row[column];
        const display = cellDisplay(cell);
        const key = `${rowIndex}-${column}`;
        const style = (sheet.styles && sheet.styles[key]) || {};
        let css = '';
        if (safeColor(style.background)) css += `background:${safeColor(style.background)};`;
        if (safeColor(style.color)) css += `color:${safeColor(style.color)};`;
        if (style.bold) css += 'font-weight:700;';
        if (style.underline) css += 'text-decoration:underline;text-underline-offset:3px;';
        const tip = linkAt[key] || (cell?.formula ? `=${cell.formula}` : '');
        const title = tip ? ` title='${escapeAttr(tip)}'` : '';
        const caret = filterHead[key] ? FILTER_BTN : '';
        html += `<td class='cell ${display.cls}${caret ? ' has-filter' : ''}'${css ? ` style='${css}'` : ''}${title}><span class='cval'>${escapeHtml(display.text)}</span>${caret}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody></table></div>';
    if (data.length > shown)
      html += `<p class='more-rows'>Showing the first ${shown} of ${data.length} rows.</p>`;
    html += '</div>';
    out.innerHTML = html;
    const selectSheet = index => {
      active = index;
      draw();
      $(`.sheet-tab[data-i='${active}']`, out)?.focus();
    };
    $$('.sheet-tab', out).forEach(button =>
      button.addEventListener('click', () => selectSheet(Number(button.dataset.i)))
    );
    $('.sheet-tabs', out)?.addEventListener('keydown', event => {
      const next = nextTabIndex(event.key, active, workbook.sheets.length);
      if (next < 0) return;
      event.preventDefault();
      selectSheet(next);
    });
  };
  draw();
  const rowCount = workbook.sheets.reduce(
    (sum, sheet) => sum + (sheet.data ? sheet.data.length : 0),
    0
  );
  setStatus(
    `read · ${name} · ${workbook.sheets.length} sheet${workbook.sheets.length === 1 ? '' : 's'}, ${rowCount} rows`,
    'ready'
  );
};

const readFromFile = async file => {
  if (!EB) {
    toast('The live library failed to load.', true);
    return;
  }
  if (!/\.xlsx$/i.test(file.name)) {
    $('#readOut').innerHTML =
      `<p class='read-error'><b>${escapeHtml(file.name)}</b> is not an .xlsx file. This reader handles Office Open XML spreadsheets (.xlsx).</p>`;
    return;
  }
  $('#readOut').innerHTML = `<p class='read-empty'>Reading ${escapeHtml(file.name)}…</p>`;
  try {
    renderParsed(await EB.readFromFile(file), file.name);
  } catch (error) {
    $('#readOut').innerHTML =
      `<p class='read-error'>Could not read <b>${escapeHtml(file.name)}</b>: ${escapeHtml(error.message || String(error))}</p>`;
  }
};

const readGenerated = async () => {
  if (!EB || !lastBlob) return;
  try {
    renderParsed(EB.read(new Uint8Array(await lastBlob.arrayBuffer())), FILE_NAME);
    $('#readOut').scrollIntoView({
      behavior: reduceMotion.matches ? 'auto' : 'smooth',
      block: 'nearest',
    });
  } catch (error) {
    toast(`Round trip failed: ${error.message}`, true);
  }
};

renderWriteGrid();
$('#downloadBtn').addEventListener('click', download);
$('#resetBtn').addEventListener('click', resetData);
$('#roundtripBtn').addEventListener('click', readGenerated);

const drop = $('#drop');
const fileInput = $('#fileInput');
drop.addEventListener('click', () => fileInput.click());
drop.addEventListener('keydown', event => {
  if (event.key === 'Enter' || event.key === ' ') {
    event.preventDefault();
    fileInput.click();
  }
});
fileInput.addEventListener('change', event => {
  if (event.target.files[0]) readFromFile(event.target.files[0]);
});
['dragenter', 'dragover'].forEach(type =>
  drop.addEventListener(type, event => {
    event.preventDefault();
    drop.classList.add('over');
  })
);
['dragleave', 'drop'].forEach(type =>
  drop.addEventListener(type, event => {
    event.preventDefault();
    if (type === 'dragleave' && drop.contains(event.relatedTarget)) return;
    drop.classList.remove('over');
  })
);
drop.addEventListener('drop', event => {
  const file = event.dataTransfer.files[0];
  if (file) readFromFile(file);
});

const url = `https://cdn.jsdelivr.net/npm/excel-bridge@${liveVersion}/+esm`;
import(/* @vite-ignore */ url)
  .then(module => {
    EB = module.ExcelBridge || module.default?.ExcelBridge || module;
    setStatus(`live · excel-bridge@${liveVersion} from jsDelivr`, 'ready');
  })
  .catch(() => {
    setStatus('offline · the live library could not load', 'offline');
    toast('Live demo offline. Showing static content.', true);
    $('#downloadBtn').disabled = true;
  });
