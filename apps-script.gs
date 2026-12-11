const SHEET_NAME = 'Registros';
const USERS_SHEET_NAME = 'Usuarios';
const WEEKLY_BONUSES_SHEET_NAME = 'Bonificaciones';
const WEEKLY_BONUSES_HEADERS = ['weekKey', 'owner', 'userKey', 'amount'];
const HEADERS = ['date', 'team', 'owner', 'safety', 'attendance', 'base', 'performance', 'quality', 'cost', 'motivation', 'message', 'cause', 'planAccion', 'laborType', 'userKey', 'groupPerformance', 'groupQuality', 'bonificacion'];
const USER_HEADERS = ['username', 'name', 'passwordHash', 'initialPassword', 'active'];
const SESSION_TTL_SECONDS = 21600;
const USER_AUTH_CACHE_KEY = 'user_auth_index_v1';
const USER_AUTH_CACHE_TTL_SECONDS = 300;
const USER_NAMES = [
  'Natalia Amariles', 'Erika Arango', 'Valentina Arango', 'Dayana Argumedo', 'Anyelis Avila', 'Daniela Blanco', 'Ivan Bravo', 'Frainz Cambar',
  'Ronald Cardoza', 'Sebastian Carmona', 'Raul Casadiego', 'Diana Ciro', 'Yeinys Contreras', 'Adriana De Avila', 'Yudis Florez', 'Pedro Fuentes', 'Jaiber Galvan', 'Claudia Garcia', 'Luiza Giraldo', 'Carolina Gonzalez', 'Libardo Grisales', 'Mario Hernandez', 'Geraldine Lopez', 'Bernardo Martinez', 'Duner Mendoza', 'Danilson Mendoza', 'Alba Muñoz', 'Fanelis Narvaez', 'Jose Ochoa', 'Sophia Pacheco', 'Jorge Mario Pereira', 'Margara Piedrahita', 'Jesus Quiceno', 'Yurianys Serna', 'Ana Utria', 'Yeisly Valladares'
];

function getSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  return sheet;
}

function getUsersSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(USERS_SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(USER_HEADERS);
  return sheet;
}

function getWeeklyBonusesSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(WEEKLY_BONUSES_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(WEEKLY_BONUSES_SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(WEEKLY_BONUSES_HEADERS);
  return sheet;
}

function setupUsers() {
  const sheet = getUsersSheet();
  const existing = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, USER_HEADERS.length).getValues() : [];
  const existingNames = new Set(existing.map((row) => String(row[1] || '')));
  const existingUsernames = new Set(existing.map((row) => String(row[0] || '')));
  const rows = USER_NAMES.filter((name) => !existingNames.has(name)).map((name) => {
    const username = uniqueUsername(name, existingUsernames);
    const password = numericPassword();
    existingUsernames.add(username);
    return [username, name, hashPassword(password), password, true];
  });
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, USER_HEADERS.length).setValues(rows);
  invalidateUserAuthCache();
  return `Usuarios creados: ${rows.length}. Revisá la hoja ${USERS_SHEET_NAME} para entregar las credenciales iniciales.`;
}

function resetUserPasswords() {
  const sheet = getUsersSheet();
  if (sheet.getLastRow() < 2) return 'No hay usuarios para actualizar.';
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, USER_HEADERS.length).getValues();
  const used = new Set();
  const updated = rows.map((row) => {
    let password = numericPassword();
    while (used.has(password)) password = numericPassword();
    used.add(password);
    row[2] = hashPassword(password);
    row[3] = password;
    return row;
  });
  sheet.getRange(2, 1, updated.length, USER_HEADERS.length).setValues(updated);
  invalidateUserAuthCache();
  return `Contraseñas actualizadas: ${updated.length}.`;
}

function numericPassword() {
  return String(Math.floor(1000 + Math.random() * 9000));
}

function uniqueUsername(name, used) {
  const preferredUsernames = { dunermendoza: 'dumendoza', danilsonmendoza: 'damendoza' };
  const preferredUsername = preferredUsernames[normalize(name).replace(/[^a-z0-9]/g, '')];
  if (preferredUsername && !used.has(preferredUsername)) return preferredUsername;
  const base = normalize(name).replace(/[^a-z0-9]+/g, '.').replace(/^\.|\.$/g, '');
  let username = base;
  let suffix = 2;
  while (used.has(username)) username = `${base}${suffix++}`;
  return username;
}

function normalize(value) {
  return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
}

function samePerson(firstName, secondName) {
  const firstTokens = normalize(firstName).split(/[^a-z0-9]+/).filter(Boolean);
  const secondTokens = normalize(secondName).split(/[^a-z0-9]+/).filter(Boolean);
  return firstTokens.length > 0 && secondTokens.length > 0 && firstTokens.every((token) => secondTokens.includes(token));
}

function canonicalNameFor(name) {
  const sheet = getUsersSheet();
  if (sheet.getLastRow() < 2) return String(name || '').trim();
  const row = sheet.getRange(2, 1, sheet.getLastRow() - 1, USER_HEADERS.length).getValues().find((item) => samePerson(name, item[1]));
  return row ? String(row[1]) : String(name || '').trim();
}

function usernameForName(name) {
  const sheet = getUsersSheet();
  if (sheet.getLastRow() < 2) return '';
  const row = sheet.getRange(2, 1, sheet.getLastRow() - 1, USER_HEADERS.length).getValues().find((item) => samePerson(name, item[1]));
  return row ? String(row[0]) : '';
}

function valueOrEmpty(value) {
  return value === null || value === undefined ? '' : value;
}

function recordValues(record, groupPerformance, groupQuality) {
  const owner = canonicalNameFor(record.owner);
  return HEADERS.map((header) => {
    if (header === 'owner') return owner;
    if (header === 'userKey') return usernameForName(owner);
    if (header === 'groupPerformance') return valueOrEmpty(groupPerformance);
    if (header === 'groupQuality') return valueOrEmpty(groupQuality);
    return valueOrEmpty(record[header]);
  });
}

function repairExistingRecords() {
  const sheet = getSheet();
  if (sheet.getLastRow() < 2) return 'No hay registros para reparar.';
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues();
  const productiveByDate = {};
  rows.forEach((row) => {
    const date = valueFor('date', row[0]);
    if (!date || String(row[13] || '') === 'attendance') return;
    if (!productiveByDate[date]) productiveByDate[date] = { performance: 0, quality: 0 };
    productiveByDate[date].performance += Number(row[6] || 0);
    productiveByDate[date].quality += Number(row[7] || 0);
  });
  const productiveBase = USER_NAMES.filter((name) => name !== 'Paola Ferreira').length;
  const repaired = rows.map((row) => {
    const date = valueFor('date', row[0]);
    const totals = productiveByDate[date] || { performance: 0, quality: 0 };
    row[2] = canonicalNameFor(row[2]);
    row[13] = row[13] || 'productive';
    row[14] = usernameForName(row[2]);
    if (row[13] !== 'group') {
      row[15] = (totals.performance / productiveBase).toFixed(2);
      row[16] = (totals.quality / productiveBase).toFixed(2);
    }
    return row;
  });
  sheet.getRange(2, 1, repaired.length, HEADERS.length).setValues(repaired);
  return `Registros reparados: ${repaired.length}.`;
}

function updateGroupIndicators(date, performance, quality) {
  const sheet = getSheet();
  const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues() : [];
  const matchingRows = rows.map((row, index) => ({ row, number: index + 2 })).filter(({ row }) => valueFor('date', row[0]) === date && String(row[13] || '') === 'group');
  if (matchingRows.length) {
    matchingRows.forEach(({ number }) => sheet.getRange(number, 16, 1, 2).setValues([[String(performance), String(quality)]]));
    return `Indicadores grupales actualizados para ${date}: rendimiento ${performance}, calidad ${quality}.`;
  }
  const row = recordValues({ date, team: 'Grupo de cosecha de Nay', laborType: 'group' }, performance, quality);
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, HEADERS.length).setValues([row]);
  return `Fila grupal creada para ${date}: rendimiento ${performance}, calidad ${quality}.`;
}

function updateOctober8GroupIndicators() {
  return updateGroupIndicators('2026-10-08', 1233, 87.5);
}

function updateOctober8DunerRecord() {
  const date = '2026-10-08';
  const owner = 'Duner Mendoza';
  const performance = '623';
  const quality = '91';
  const sheet = getSheet();
  const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues() : [];
  const matchingRows = rows.map((row, index) => ({ row, number: index + 2 })).filter(({ row }) => valueFor('date', row[0]) === date && row[13] !== 'group' && samePerson(row[2], owner));
  if (matchingRows.length) {
    matchingRows.forEach(({ number }) => {
      sheet.getRange(number, 3).setValue(owner);
      sheet.getRange(number, 7, 1, 2).setValues([[performance, quality]]);
      sheet.getRange(number, 15).setValue(usernameForName(owner));
    });
    return `Registro de ${owner} actualizado para ${date}: rendimiento ${performance}, calidad ${quality}.`;
  }
  const row = recordValues({ date, team: 'Grupo de cosecha de Nay', owner, performance, quality, laborType: 'productive' }, '', '');
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, HEADERS.length).setValues([row]);
  return `Registro de ${owner} creado para ${date}: rendimiento ${performance}, calidad ${quality}.`;
}

function fixMendozaUsernames() {
  const usernameByName = { 'Duner Mendoza': 'dumendoza', 'Danilson Mendoza': 'damendoza' };
  const usersSheet = getUsersSheet();
  if (usersSheet.getLastRow() < 2) return 'No hay usuarios para corregir.';
  const userRows = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, USER_HEADERS.length).getValues();
  let usersUpdated = 0;
  userRows.forEach((row) => {
    const name = Object.keys(usernameByName).find((candidate) => samePerson(candidate, row[1]));
    if (name && row[0] !== usernameByName[name]) {
      row[0] = usernameByName[name];
      usersUpdated += 1;
    }
  });
  usersSheet.getRange(2, 1, userRows.length, USER_HEADERS.length).setValues(userRows);
  const recordsSheet = getSheet();
  const recordRows = recordsSheet.getLastRow() > 1 ? recordsSheet.getRange(2, 1, recordsSheet.getLastRow() - 1, HEADERS.length).getValues() : [];
  let recordsUpdated = 0;
  recordRows.forEach((row) => {
    const name = Object.keys(usernameByName).find((candidate) => samePerson(candidate, row[2]));
    if (name && row[14] !== usernameByName[name]) {
      row[14] = usernameByName[name];
      recordsUpdated += 1;
    }
  });
  if (recordRows.length) recordsSheet.getRange(2, 1, recordRows.length, HEADERS.length).setValues(recordRows);
  return `Usuarios actualizados: ${usersUpdated}. Registros actualizados: ${recordsUpdated}.`;
}

function hashPassword(password) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password), Utilities.Charset.UTF_8);
  return bytes.map((byte) => (byte < 0 ? byte + 256 : byte).toString(16).padStart(2, '0')).join('');
}

function doGet(event) {
  if (event.parameter.action !== 'list' && event.parameter.action !== 'weeklyBonuses') return json({ ok: true, message: 'Tablero de comunicaciones activo' });
  const session = getSession(event.parameter.token);
  if (!session) return json({ ok: false, message: 'Sesión no autorizada.' });
  if (event.parameter.action === 'weeklyBonuses') return listWeeklyBonuses(session);
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  const allRecords = rows.slice(1).map((row, rowIndex) => {
    const record = { id: String(rowIndex + 2), ...Object.fromEntries(HEADERS.map((header, index) => [header, valueFor(header, row[index])])) };
    if (!record.userKey && record.owner && samePerson(record.owner, session.name)) record.userKey = session.username;
    return record;
  }).filter((record) => record.date);
  if (session.role === 'admin') return json(allRecords);
  const ownRecords = allRecords.filter((record) => record.laborType !== 'group' && (record.userKey === session.username || samePerson(record.owner, session.name)));
  const groupRecords = buildGroupRecords(allRecords);
  return json([...groupRecords, ...ownRecords]);
}

function listWeeklyBonuses(session) {
  const sheet = getWeeklyBonusesSheet();
  if (sheet.getLastRow() < 2) return json([]);
  const bonuses = sheet.getRange(2, 1, sheet.getLastRow() - 1, WEEKLY_BONUSES_HEADERS.length).getValues()
    .map((row) => ({ weekKey: String(row[0]), owner: String(row[1]), userKey: String(row[2]), amount: String(row[3] ?? '') }))
    .filter((bonus) => session.role === 'admin' || bonus.userKey === session.username);
  return json(bonuses.map(({ weekKey, owner, amount }) => ({ weekKey, owner, amount })));
}

function buildGroupRecords(records) {
  const byDate = {};
  records.forEach((record) => {
    if (!byDate[record.date]) byDate[record.date] = [];
    byDate[record.date].push(record);
  });
  return Object.entries(byDate).map(([date, dateRecords]) => {
    const savedGroup = dateRecords.find((record) => record.laborType === 'group');
    const productiveRecords = dateRecords.filter((record) => record.laborType !== 'attendance' && record.owner);
    const attendanceRecords = dateRecords.filter((record) => Number.isFinite(Number(record.attendance)));
    const productiveBase = USER_NAMES.filter((name) => name !== 'Paola Ferreira').length;
    const average = (items, field, denominator = items.length) => {
      const total = items.reduce((sum, record) => sum + (Number.isFinite(Number(record[field])) ? Number(record[field]) : 0), 0);
      return denominator ? (total / denominator).toFixed(2) : '';
    };
    const calculatedPerformance = average(productiveRecords, 'performance', productiveBase);
    const calculatedQuality = average(productiveRecords, 'quality', productiveBase);
    const calculatedAttendance = average(attendanceRecords, 'attendance');
    return {
      ...(savedGroup || {}),
      id: savedGroup?.id || `group-${date}`,
      date,
      team: savedGroup?.team || productiveRecords[0]?.team || dateRecords[0]?.team || '',
      owner: '',
      safety: savedGroup?.safety || dateRecords.find((record) => record.safety)?.safety || '',
      attendance: savedGroup?.attendance || calculatedAttendance,
      base: savedGroup?.base || dateRecords.find((record) => record.base)?.base || '',
      performance: '',
      quality: '',
      cost: savedGroup?.cost || dateRecords.find((record) => record.cost)?.cost || '',
      motivation: savedGroup?.motivation || dateRecords.find((record) => record.motivation)?.motivation || '',
      laborType: 'group',
      userKey: '',
      groupPerformance: savedGroup?.groupPerformance || calculatedPerformance,
      groupQuality: savedGroup?.groupQuality || calculatedQuality
    };
  });
}

function valueFor(header, value) {
  if (header === 'date' && value) return Utilities.formatDate(new Date(value), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(value ?? '');
}

function doPost(event) {
  const payload = JSON.parse(event.postData.contents);
  if (payload.action === 'login') return login(payload);
  const session = getSession(payload.token);
  if (!session) return json({ ok: false, message: 'Sesión no autorizada.' });
  if (payload.action === 'changePassword') return changePassword(session, payload);
  if (session.role !== 'admin') return json({ ok: false, message: 'Sesión no autorizada.' });
  if (payload.action === 'saveWeeklyBonuses') return saveWeeklyBonuses(payload);
  const sheet = getSheet();
  if (payload.action === 'save') {
    sheet.appendRow(recordValues(payload.record, payload.record.groupPerformance, payload.record.groupQuality));
    return json({ ok: true, id: String(sheet.getLastRow()) });
  }
  else if (payload.action === 'bulkSave') {
    const records = Array.isArray(payload.records) ? payload.records : [];
    if (!records.length) return json({ ok: false, message: 'No se recibieron filas para cargar.' });
    const productiveRecords = records.filter((record) => record.laborType !== 'attendance');
    const groupPerformance = productiveRecords.reduce((sum, record) => sum + Number(record.performance || 0), 0) / USER_NAMES.filter((name) => name !== 'Paola Ferreira').length;
    const groupQuality = productiveRecords.reduce((sum, record) => sum + Number(record.quality || 0), 0) / USER_NAMES.filter((name) => name !== 'Paola Ferreira').length;
    const rows = records.map((record) => recordValues(record, groupPerformance.toFixed(2), groupQuality.toFixed(2)));
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    return json({ ok: true, count: rows.length });
  }
  else if (payload.action === 'update') updateRecord(sheet, payload.id, payload.record);
  else if (payload.action === 'delete') deleteRecord(sheet, payload.id);
  else return json({ ok: false, message: 'Acción no válida.' });
  return json({ ok: true });
}

function saveWeeklyBonuses(payload) {
  const weekKey = String(payload.weekKey || '').trim();
  const bonuses = Array.isArray(payload.bonuses) ? payload.bonuses : [];
  if (!/^\d{4}-\d{2}$/.test(weekKey)) return json({ ok: false, message: 'La semana seleccionada no es válida.' });
  if (!bonuses.length) return json({ ok: false, message: 'No se recibieron bonificaciones para guardar.' });
  const sheet = getWeeklyBonusesSheet();
  const existing = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, WEEKLY_BONUSES_HEADERS.length).getValues()
    : [];
  const rowByKey = new Map();
  existing.forEach((row, index) => rowByKey.set(`${row[0]}:${row[2]}`, index));
  const updatedRows = existing.slice();
  const additions = [];
  const seenUsers = new Set();
  for (const bonus of bonuses) {
    const owner = canonicalNameFor(bonus.owner);
    const userKey = usernameForName(owner);
    const rawAmount = String(bonus.amount ?? '').trim();
    const amount = rawAmount === '' ? '' : Number(rawAmount);
    if (!userKey) return json({ ok: false, message: `No se encontró el usuario de ${owner}.` });
    if (rawAmount !== '' && (!Number.isFinite(amount) || amount < 0)) return json({ ok: false, message: `La bonificación de ${owner} debe ser un importe válido igual o mayor que cero.` });
    if (seenUsers.has(userKey)) return json({ ok: false, message: `La persona ${owner} aparece más de una vez.` });
    seenUsers.add(userKey);
    const row = [weekKey, owner, userKey, amount === '' ? '' : String(amount)];
    const key = `${weekKey}:${userKey}`;
    if (rowByKey.has(key)) updatedRows[rowByKey.get(key)] = row;
    else additions.push(row);
  }
  if (updatedRows.length) sheet.getRange(2, 1, updatedRows.length, WEEKLY_BONUSES_HEADERS.length).setValues(updatedRows);
  if (additions.length) sheet.getRange(sheet.getLastRow() + 1, 1, additions.length, WEEKLY_BONUSES_HEADERS.length).setValues(additions);
  return json({ ok: true, count: bonuses.length });
}

function changePassword(session, payload) {
  if (session.role !== 'user') return json({ ok: false, message: 'El cambio de PIN de administrador se gestiona en las propiedades del script.' });
  const currentPassword = String(payload.currentPassword || '').trim();
  const newPassword = String(payload.newPassword || '').trim();
  const confirmation = String(payload.confirmation || '').trim();
  if (!/^\d{4}$/.test(currentPassword) || !/^\d{4}$/.test(newPassword)) return json({ ok: false, message: 'El PIN debe tener exactamente 4 dígitos.' });
  if (newPassword !== confirmation) return json({ ok: false, message: 'La confirmación no coincide con el nuevo PIN.' });
  const sheet = getUsersSheet();
  if (sheet.getLastRow() < 2) return json({ ok: false, message: 'No se encontró el usuario.' });
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, USER_HEADERS.length).getValues();
  const rowIndex = rows.findIndex((row) => String(row[0]).trim().toLowerCase() === String(session.username).trim().toLowerCase());
  if (rowIndex < 0 || hashPassword(currentPassword) !== String(rows[rowIndex][2])) return json({ ok: false, message: 'El PIN actual no es correcto.' });
  rows[rowIndex][2] = hashPassword(newPassword);
  rows[rowIndex][3] = newPassword;
  sheet.getRange(rowIndex + 2, 1, 1, USER_HEADERS.length).setValues([rows[rowIndex]]);
  invalidateUserAuthCache();
  return json({ ok: true, message: 'PIN actualizado correctamente.' });
}

function rowNumber(id, sheet) {
  const row = Number(id);
  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) throw new Error('Registro no válido.');
  return row;
}

function updateRecord(sheet, id, record) {
  sheet.getRange(rowNumber(id, sheet), 1, 1, HEADERS.length).setValues([HEADERS.map((header) => record[header] || '')]);
}

function deleteRecord(sheet, id) {
  sheet.deleteRow(rowNumber(id, sheet));
}

function login(payload) {
  const properties = PropertiesService.getScriptProperties();
  const username = properties.getProperty('ADMIN_USERNAME');
  const password = properties.getProperty('ADMIN_PASSWORD');
  let session;
  const submittedUsername = String(payload.username || '').trim();
  const submittedPassword = String(payload.password || '').trim();
  if (username && password && submittedUsername.toLowerCase() === String(username).trim().toLowerCase() && submittedPassword === String(password).trim()) session = { role: 'admin', username, name: 'Administrador' };
  else session = findUser(submittedUsername, submittedPassword);
  if (!session) return json({ ok: false, message: 'Usuario o contraseña incorrectos.' });
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(`session_${token}`, JSON.stringify(session), SESSION_TTL_SECONDS);
  return json({ ok: true, token, role: session.role, name: session.name });
}

function findUser(username, password) {
  if (!username || !/^\d{4}$/.test(String(password).trim())) return null;
  const cache = CacheService.getScriptCache();
  const cachedUsers = cache.get(USER_AUTH_CACHE_KEY);
  let users;
  if (cachedUsers) users = JSON.parse(cachedUsers);
  else {
    const sheet = getUsersSheet();
    users = sheet.getLastRow() < 2 ? [] : sheet.getRange(2, 1, sheet.getLastRow() - 1, USER_HEADERS.length).getValues();
    cache.put(USER_AUTH_CACHE_KEY, JSON.stringify(users), USER_AUTH_CACHE_TTL_SECONDS);
  }
  const normalizedUsername = String(username).trim().toLowerCase();
  const row = users.find((item) => {
    const matchesIdentity = String(item[0]).trim().toLowerCase() === normalizedUsername || normalize(item[1]) === normalize(username);
    return matchesIdentity && item[4] !== false && item[4] !== 'false';
  });
  return row && hashPassword(String(password).trim()) === String(row[2]) ? { role: 'user', username: row[0], name: row[1] } : null;
}

function invalidateUserAuthCache() {
  CacheService.getScriptCache().remove(USER_AUTH_CACHE_KEY);
}

function getSession(token) {
  if (!token) return null;
  const value = CacheService.getScriptCache().get(`session_${token}`);
  if (!value) return null;
  try { return JSON.parse(value); } catch (error) { return null; }
}

function json(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
