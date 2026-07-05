const excelInput = document.getElementById('excelInput');
const dropZone = document.getElementById('dropZone');
const statusBox = document.getElementById('status');
const fileName = document.getElementById('fileName');
const sheetCount = document.getElementById('sheetCount');
const rowCount = document.getElementById('rowCount');
const sheetButtons = document.getElementById('sheetButtons');
const previewTitle = document.getElementById('previewTitle');
const emptyState = document.getElementById('emptyState');
const tableWrap = document.getElementById('tableWrap');
const previewTable = document.getElementById('previewTable');
const downloadCsv = document.getElementById('downloadCsv');

let workbook = null;
let activeSheetName = '';
let playerPointsMap = new Map();
let emailTeamMap = new Map();
let teamTotalPointsMap = new Map();

const setStatus = (message, type = '') => {
  statusBox.textContent = message;
  statusBox.className = `status ${type}`.trim();
};

const formatCount = (count, singular, plural) => `${count} ${count === 1 ? singular : plural}`;

const getSheetRows = (sheetName) => {
  const worksheet = workbook.Sheets[sheetName];
  return XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
};

const normalizeHeader = (header) => String(header).trim().toLowerCase().replace(/\s+/g, ' ');

const findColumnIndex = (headers, columnNames, fallbackIndex = -1) => {
  const normalizedColumnNames = columnNames.map(normalizeHeader);
  const columnIndex = headers.findIndex((header) => normalizedColumnNames.includes(normalizeHeader(header)));

  return columnIndex >= 0 ? columnIndex : fallbackIndex;
};

const splitPlayerNames = (value) => String(value)
  .split(',')
  .map((player) => player.trim())
  .filter(Boolean);

const normalizePlayerName = (player) => String(player).trim().toLowerCase().replace(/\s+/g, ' ');

const createEmailTeamMapFromFirstSheet = (loadedWorkbook) => {
  const firstSheetName = loadedWorkbook.SheetNames[0];

  if (!firstSheetName) {
    return new Map();
  }

  const worksheet = loadedWorkbook.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });

  if (rows.length < 2) {
    return new Map();
  }

  const headers = rows[0];
  const emailColumnIndex = findColumnIndex(headers, ['email', 'email address', 'mail', 'mail id']);
  const wkColumnIndex = findColumnIndex(headers, ['wk', 'wicket keeper', 'wicketkeeper']);
  const batsmanColumnIndex = findColumnIndex(headers, ['batsman', 'batter', 'batters']);
  const bowlerColumnIndex = findColumnIndex(headers, ['bowler', 'bowlers']);
  const allrounderColumnIndex = findColumnIndex(headers, ['all rounder', 'allrounder', 'all-rounder']);
  const capColumnIndex = findColumnIndex(headers, ['c', 'cap', 'captain']);
  const vcColumnIndex = findColumnIndex(headers, ['vc', 'vice captain', 'vice-captain']);
  const teamByEmail = new Map();

  if (emailColumnIndex === -1) {
    return teamByEmail;
  }

  rows.slice(1).forEach((row) => {
    const email = String(row[emailColumnIndex]).trim();

    if (!email) {
      return;
    }

    const team = [wkColumnIndex, batsmanColumnIndex, bowlerColumnIndex, allrounderColumnIndex]
      .filter((columnIndex) => columnIndex !== -1)
      .flatMap((columnIndex) => splitPlayerNames(row[columnIndex]));

    teamByEmail.set(email, {
      team,
      cap: capColumnIndex === -1 ? '' : String(row[capColumnIndex]).trim(),
      vc: vcColumnIndex === -1 ? '' : String(row[vcColumnIndex]).trim(),
    });
  });

  return teamByEmail;
};

const createPlayerPointsMapFromSecondSheet = (loadedWorkbook) => {
  const secondSheetName = loadedWorkbook.SheetNames[1];

  if (!secondSheetName) {
    return new Map();
  }

  const worksheet = loadedWorkbook.Sheets[secondSheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });

  if (rows.length < 2) {
    return new Map();
  }

  const headers = rows[0];
  const playerColumnIndex = findColumnIndex(headers, ['player'], 0);
  const pointsColumnIndex = findColumnIndex(headers, ['points'], 1);
  const pointsByPlayer = new Map();

  rows.slice(1).forEach((row) => {
    const player = String(row[playerColumnIndex]).trim();
    const points = Number(row[pointsColumnIndex]);

    if (player) {
      pointsByPlayer.set(player, Number.isNaN(points) ? row[pointsColumnIndex] : points);
    }
  });

  return pointsByPlayer;
};

const getPlayerPoints = (player, pointsByPlayer) => {
  if (pointsByPlayer.has(player)) {
    return Number(pointsByPlayer.get(player)) || 0;
  }

  const normalizedPlayer = normalizePlayerName(player);
  const matchedEntry = Array.from(pointsByPlayer.entries())
    .find(([playerName]) => normalizePlayerName(playerName) === normalizedPlayer);

  return matchedEntry ? Number(matchedEntry[1]) || 0 : 0;
};

const calculateTeamTotalPointsMap = (teamsByEmail, pointsByPlayer) => {
  const totalsByEmail = new Map();

  teamsByEmail.forEach((teamDetails, email) => {
    const captain = normalizePlayerName(teamDetails.cap);
    const viceCaptain = normalizePlayerName(teamDetails.vc);
    const totalPoints = teamDetails.team.reduce((total, player) => {
      const normalizedPlayer = normalizePlayerName(player);
      const playerPoints = getPlayerPoints(player, pointsByPlayer);

      if (normalizedPlayer === captain) {
        return total + (playerPoints * 2);
      }

      if (normalizedPlayer === viceCaptain) {
        return total + (playerPoints * 1.5);
      }

      return total + playerPoints;
    }, 0);

    totalsByEmail.set(email, totalPoints);
  });

  return totalsByEmail;
};

const addTeamTotalPointsSheet = (loadedWorkbook, totalsByEmail) => {
  const sheetName = 'Team Total Points';
  const rows = [['Email ID', 'Total Points'], ...Array.from(totalsByEmail.entries())];
  const worksheet = XLSX.utils.aoa_to_sheet(rows);

  if (loadedWorkbook.Sheets[sheetName]) {
    loadedWorkbook.SheetNames = loadedWorkbook.SheetNames.filter((name) => name !== sheetName);
    delete loadedWorkbook.Sheets[sheetName];
  }

  XLSX.utils.book_append_sheet(loadedWorkbook, worksheet, sheetName);
  loadedWorkbook.SheetNames = loadedWorkbook.SheetNames.filter((name) => name !== sheetName);
  loadedWorkbook.SheetNames.splice(2, 0, sheetName);
};

const downloadWorkbook = (loadedWorkbook, uploadedFileName) => {
  const baseName = uploadedFileName.replace(/\.[^.]+$/, '') || 'team-points';
  XLSX.writeFile(loadedWorkbook, `${baseName}-with-total-points.xlsx`);
};

const renderSheetButtons = () => {
  sheetButtons.innerHTML = '';

  workbook.SheetNames.forEach((sheetName) => {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = `sheet-button${sheetName === activeSheetName ? ' active' : ''}`;
    button.textContent = sheetName;
    button.addEventListener('click', () => showSheet(sheetName));
    sheetButtons.appendChild(button);
  });
};

const renderTable = (rows) => {
  previewTable.innerHTML = '';

  const visibleRows = rows.slice(0, 101);
  const columnCount = visibleRows.reduce((max, row) => Math.max(max, row.length), 0);

  if (!columnCount) {
    emptyState.style.display = 'grid';
    tableWrap.style.display = 'none';
    downloadCsv.style.display = 'none';
    emptyState.innerHTML = '<p>This sheet is empty.</p>';
    return;
  }

  const thead = document.createElement('thead');
  const headerRow = document.createElement('tr');
  const firstRow = visibleRows[0] || [];

  for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
    const th = document.createElement('th');
    th.textContent = firstRow[columnIndex] || `Column ${columnIndex + 1}`;
    headerRow.appendChild(th);
  }

  thead.appendChild(headerRow);
  previewTable.appendChild(thead);

  const tbody = document.createElement('tbody');
  visibleRows.slice(1).forEach((row) => {
    const tr = document.createElement('tr');

    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      const td = document.createElement('td');
      td.textContent = row[columnIndex] ?? '';
      tr.appendChild(td);
    }

    tbody.appendChild(tr);
  });

  previewTable.appendChild(tbody);
  emptyState.style.display = 'none';
  tableWrap.style.display = 'block';
  downloadCsv.style.display = 'inline-flex';
};

const showSheet = (sheetName) => {
  activeSheetName = sheetName;
  const rows = getSheetRows(sheetName);

  previewTitle.textContent = sheetName;
  rowCount.textContent = formatCount(Math.max(rows.length - 1, 0), 'row', 'rows');
  renderSheetButtons();
  renderTable(rows);
};

const handleFile = async (file) => {
  if (!file) return;

  const allowedExtensions = ['xlsx', 'xls', 'csv'];
  const extension = file.name.split('.').pop().toLowerCase();

  if (!allowedExtensions.includes(extension)) {
    setStatus('Please upload a .xlsx, .xls, or .csv file.', 'error');
    return;
  }

  setStatus('Reading spreadsheet...');
  fileName.textContent = file.name;

  try {
    const buffer = await file.arrayBuffer();
    workbook = XLSX.read(buffer, { type: 'array' });
    activeSheetName = workbook.SheetNames[0] || '';
    emailTeamMap = createEmailTeamMapFromFirstSheet(workbook);
    playerPointsMap = createPlayerPointsMapFromSecondSheet(workbook);
    teamTotalPointsMap = calculateTeamTotalPointsMap(emailTeamMap, playerPointsMap);
    addTeamTotalPointsSheet(workbook, teamTotalPointsMap);
    window.emailTeamMap = emailTeamMap;
    window.playerPointsMap = playerPointsMap;
    window.teamTotalPointsMap = teamTotalPointsMap;
    console.log('Email team map:', emailTeamMap);
    console.log('Player points map:', playerPointsMap);
    console.log('Team total points map:', teamTotalPointsMap);

    sheetCount.textContent = formatCount(workbook.SheetNames.length, 'sheet', 'sheets');

    if (!activeSheetName) {
      setStatus('The workbook has no sheets.', 'error');
      return;
    }

    setStatus('Spreadsheet loaded successfully.', 'success');
    showSheet(activeSheetName);
    downloadWorkbook(workbook, file.name);
  } catch (error) {
    workbook = null;
    activeSheetName = '';
    console.error(error);
    setStatus('Could not read that spreadsheet. Try another file.', 'error');
  }
};

downloadCsv.addEventListener('click', () => {
  if (!workbook || !activeSheetName) return;

  const csv = XLSX.utils.sheet_to_csv(workbook.Sheets[activeSheetName]);
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  const baseName = activeSheetName.replace(/[^a-z0-9_-]+/gi, '_').replace(/^_+|_+$/g, '') || 'sheet';

  link.href = URL.createObjectURL(blob);
  link.download = `${baseName}.csv`;
  link.click();
  URL.revokeObjectURL(link.href);
});

excelInput.addEventListener('change', (event) => {
  handleFile(event.target.files[0]);
});

['dragenter', 'dragover'].forEach((eventName) => {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add('is-dragover');
  });
});

['dragleave', 'drop'].forEach((eventName) => {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove('is-dragover');
  });
});

dropZone.addEventListener('drop', (event) => {
  handleFile(event.dataTransfer.files[0]);
});
