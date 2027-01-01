/**
 * TEAM TRACKER - Code.gs
 *
 * Paste this whole file over everything in Code.gs.
 * Then reload the Google Sheet and use the "Team Tracker" menu.
 *
 * How it is protected:
 * - The web page can only reach one useful function here: api(). Every function
 *   whose name ends in "_" is private and cannot be called from the web page.
 * - api() checks the login and the permission again for every single action.
 * - Passwords are kept only as salted hashes in Script Properties, never in the Sheet.
 */

const TZ = 'Asia/Kolkata';
const SESSION_MS = 12 * 60 * 60 * 1000;   // a login ends after 12 hours
const MAX_TRIES = 5;                      // wrong passwords before a login locks
const LOCKOUT_MS = 15 * 60 * 1000;        // how long it stays locked
const DONE_DAYS_SHOWN = 60;               // older done tasks load only when asked for
const COMMENTS_SHOWN = 100;                // the newest ones. A button on the page brings the rest
const TABS_VERSION = '6';                 // goes up when a new version needs new tabs or columns

const PRIORITIES = ['High', 'Medium', 'Low'];
const STATUSES = ['To do', 'In progress', 'Waiting', 'Done'];
const REPEATS = ['None', 'Daily', 'Monday to Saturday', 'Weekly', 'Monthly'];

// From the top down. Each person reports to someone higher up: the admin, a team leader or a sub-team leader.
const ROLES = ['Team member', 'Sub-team leader', 'Team leader', 'Admin'];

// What an appreciation can be for. A reply has no reason.
const REASONS = ['Great work', 'On time', 'Extra effort', 'Good teamwork', 'Smart idea', 'Happy client'];

const THEMES = ['classic', 'spring', 'summer', 'monsoon', 'autumn', 'winter', 'rose', 'lavender', 'marigold', 'lotus', 'sunset', 'forest', 'coffee', 'midnight'];

const TASK_TAB = 'Tasks';
const PEOPLE_TAB = 'People';
const CLIENT_TAB = 'Clients';
const HISTORY_TAB = 'History';
const COMMENT_TAB = 'Comments';

const TASK_COLUMNS = [
  ['id', 'Task ID'], ['title', 'Title'], ['details', 'Details'], ['person', 'Person ID'],
  ['due', 'Due date'], ['priority', 'Priority'], ['status', 'Status'], ['repeat', 'Repeats'],
  ['lastNote', 'Latest note'], ['addedBy', 'Added by ID'], ['created', 'Added on'],
  ['updated', 'Last changed'], ['doneAt', 'Done on'], ['monthDay', 'Monthly repeat day'],
  ['nextId', 'Next repeat task ID'], ['client', 'Client ID']
];
const PEOPLE_COLUMNS = [['id', 'User ID'], ['name', 'Name'], ['role', 'Role'], ['login', 'Login'], ['created', 'Added on'], ['leader', 'Reports to ID']];
const CLIENT_COLUMNS = [['id', 'Client ID'], ['name', 'Client name'], ['inUse', 'In use'], ['created', 'Added on']];
const HISTORY_COLUMNS = [['time', 'Time'], ['taskId', 'Task ID'], ['title', 'Task title'], ['by', 'Changed by ID'], ['kind', 'Type'], ['text', 'What changed']];
const COMMENT_COLUMNS = [['id', 'Comment ID'], ['time', 'Time'], ['from', 'From ID'], ['to', 'To ID'], ['taskId', 'Task ID'], ['title', 'Task title'], ['text', 'Comment'], ['seen', 'Seen on'], ['reason', 'Appreciated for'], ['byRole', 'Role of sender']];


/* ==================== WEB PAGE ==================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Team Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


/* ==================== SHEET MENU ==================== */
/* These functions stop at getUi() if anyone tries to call them from the web page. */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Team Tracker')
    .addItem('1. Set up the tabs', 'menuSetUp')
    .addItem('2. Create my admin login', 'menuCreateAdmin')
    .addSeparator()
    .addItem('Reset my admin password', 'menuResetAdmin')
    .addItem('Change my admin user ID', 'menuChangeAdminId')
    .addToUi();
}

function menuSetUp() {
  const ui = SpreadsheetApp.getUi();
  withLock_(setUpTabs_);
  ui.alert('The tabs are ready. Next, choose Team Tracker > 2. Create my admin login.');
}

function menuCreateAdmin() {
  const ui = SpreadsheetApp.getUi();
  if (props_().getProperty('ADMIN_ID')) {
    ui.alert('You already have an admin login. If you forgot the password, choose Team Tracker > Reset my admin password.');
    return;
  }
  const answer = ui.prompt('Create my admin login', 'Type your name:', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  let made;
  try {
    withLock_(setUpTabs_);
    const name = cleanName_(answer.getResponseText());
    const secret = newPasswordRecord_();
    made = withLock_(function () {
      if (props_().getProperty('ADMIN_ID')) fail_('An admin login was already created.');
      const id = createPerson_(name, 'Admin', '', secret.record);
      props_().setProperty('ADMIN_ID', id);
      return { id: id, password: secret.password };
    });
  } catch (e) {
    ui.alert(e && e.friendly ? e.message : 'That did not work: ' + e);
    return;
  }
  showLoginInSheet_(ui, 'Your admin login', made.id, made.password);
}

function menuResetAdmin() {
  const ui = SpreadsheetApp.getUi();
  const id = props_().getProperty('ADMIN_ID');
  if (!id) {
    ui.alert('There is no admin login yet. Choose Team Tracker > 2. Create my admin login.');
    return;
  }
  const answer = ui.alert('Reset my admin password', 'Your old password will stop working and you will be logged out everywhere. Continue?', ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;
  const secret = newPasswordRecord_();
  withLock_(function () { replacePassword_(id, secret.record); });
  showLoginInSheet_(ui, 'Your new admin password', id, secret.password);
}

function menuChangeAdminId() {
  const ui = SpreadsheetApp.getUi();
  const old = props_().getProperty('ADMIN_ID');
  if (!old) {
    ui.alert('There is no admin login yet. Choose Team Tracker > 2. Create my admin login.');
    return;
  }
  const answer = ui.prompt('Change my admin user ID', 'Your user ID is ' + old + ' now. Type the new one:', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  const id = answer.getResponseText().trim().toLowerCase();
  try {
    withLock_(function () { changeAdminId_(old, id); });
  } catch (e) {
    ui.alert(e && e.friendly ? e.message : 'That did not work: ' + e);
    return;
  }
  ui.alert('Your user ID is now ' + id + '. Your password stays the same. Please log in again.');
}

/** Moves the admin login to a new user ID, and changes the ID everywhere it is used. */
function changeAdminId_(old, id) {
  if (!/^[a-z0-9.]{3,40}$/.test(id)) fail_('Use 3 to 40 letters, numbers or dots for the user ID.');
  if (props_().getProperty('ADMIN_ID') !== old) fail_('The admin user ID was just changed. Please try again.');
  if (id === old) return;
  if (readLogin_(id) || readRows_(PEOPLE_TAB, PEOPLE_COLUMNS).some(function (p) { return p.id === id; })) fail_('Someone already has that user ID.');
  [[TASK_TAB, TASK_COLUMNS], [HISTORY_TAB, HISTORY_COLUMNS], [COMMENT_TAB, COMMENT_COLUMNS]].forEach(function (t) { readRows_(t[0], t[1]); });   // checks every tab before changing any
  writeLogin_(id, readLogin_(old));
  const all = props_().getProperties();
  Object.keys(all).forEach(function (key) {
    if (key.indexOf('login:') !== 0) return;
    const login = JSON.parse(all[key]);
    if (login.leader === old) { login.leader = id; writeLogin_(key.slice(6), login); }
  });
  if (all['theme:' + old]) props_().setProperty('theme:' + id, all['theme:' + old]);
  props_().setProperty('ADMIN_ID', id);
  [[PEOPLE_TAB, PEOPLE_COLUMNS, ['id', 'leader']], [TASK_TAB, TASK_COLUMNS, ['person', 'addedBy']], [HISTORY_TAB, HISTORY_COLUMNS, ['by']], [COMMENT_TAB, COMMENT_COLUMNS, ['from', 'to']]].forEach(function (t) {
    const sheet = sheet_(t[0]), rows = sheet.getLastRow() - 1;
    if (rows < 1) return;
    t[2].forEach(function (key) {
      const at = t[1].findIndex(function (c) { return c[0] === key; }) + 1;
      const range = sheet.getRange(2, at, rows, 1);
      range.setNumberFormat('@').setValues(range.getValues().map(function (r) { const v = fromCell_(r[0]); return [toCell_(v === old ? id : v)]; }));
    });
  });
  props_().deleteProperty('theme:' + old);
  props_().deleteProperty('login:' + old);        // ends the old ID and every login that used it
}

function showLoginInSheet_(ui, title, id, password) {
  // The ID and password are made here from plain letters, digits, dots and dashes only.
  const html =
    '<div style="font:15px/1.5 Arial,sans-serif;color:#1a1a19">' +
    '<p style="margin:0 0 12px">Copy this now. The password is shown only once.</p>' +
    '<textarea id="t" readonly rows="2" style="width:100%;box-sizing:border-box;font:16px/1.6 monospace;padding:10px;resize:none">' +
    'User ID: ' + id + '\nOne-time password: ' + password + '</textarea>' +
    '<p style="margin:12px 0"><button id="c" style="font:15px Arial;padding:9px 18px;cursor:pointer">Copy</button> <span id="m"></span></p>' +
    '<p style="margin:0">You will choose your own password when you first log in.</p></div>' +
    '<script>document.getElementById("c").onclick=function(){var t=document.getElementById("t");t.focus();t.select();' +
    'var ok=document.execCommand("copy");document.getElementById("m").textContent=ok?"Copied":"Press Ctrl+C to copy";};</script>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(420).setHeight(250), title);
}

function setUpTabs_() {
  const book = book_();
  book.setSpreadsheetTimeZone(TZ);
  props_().setProperty('SHEET_ID', book.getId());
  if (!props_().getProperty('HASH_ROUNDS')) props_().setProperty('HASH_ROUNDS', String(chooseHashRounds_()));
  addLastColumn_(book.getSheetByName(TASK_TAB), TASK_TAB, TASK_COLUMNS);
  addLastColumn_(book.getSheetByName(PEOPLE_TAB), PEOPLE_TAB, PEOPLE_COLUMNS);
  [9, 10].forEach(function (n) { addLastColumn_(book.getSheetByName(COMMENT_TAB), COMMENT_TAB, COMMENT_COLUMNS.slice(0, n)); });
  [[TASK_TAB, TASK_COLUMNS], [CLIENT_TAB, CLIENT_COLUMNS], [PEOPLE_TAB, PEOPLE_COLUMNS], [HISTORY_TAB, HISTORY_COLUMNS], [COMMENT_TAB, COMMENT_COLUMNS]].forEach(function (pair) {
    if (book.getSheetByName(pair[0])) return;   // a tab that already exists is left as it is
    const sheet = book.insertSheet(pair[0]);
    const width = pair[1].length;
    sheet.getRange(1, 1, sheet.getMaxRows(), width).setNumberFormat('@');
    sheet.getRange(1, 1, 1, width).setValues([pair[1].map(function (c) { return c[1]; })]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.protect().setDescription('Team Tracker fills this tab. Please make changes in the tracker.').setWarningOnly(true);
  });
  props_().setProperty('TABS_VERSION', TABS_VERSION);
  SpreadsheetApp.flush();
}

/** Earlier versions had no clients and no leaders. This adds the missing last column and keeps every row. */
function addLastColumn_(sheet, tab, columns) {
  if (!sheet) return;
  const at = columns.length;
  const heading = columns[at - 1][1];
  const first = sheet.getRange(1, 1, 1, at - 1).getValues()[0];
  checkHeadings_(first, columns.slice(0, at - 1), tab);
  if (sheet.getMaxColumns() >= at && String(sheet.getRange(1, at, 1, 1).getValues()[0][0]) === heading) return;
  sheet.insertColumnAfter(at - 1);                // anything you typed further right moves along safely
  sheet.getRange(1, at, sheet.getMaxRows(), 1).setNumberFormat('@');
  sheet.getRange(1, at, 1, 1).setValues([[heading]]).setFontWeight('bold');
}

/** After newer code is pasted in, the tabs are brought up to date by themselves the first time someone opens the page. */
function upgradeTabs_() {
  const behind = function () { return props_().getProperty('SHEET_ID') && props_().getProperty('TABS_VERSION') !== TABS_VERSION; };
  if (!behind()) return;
  withLock_(function () { if (behind()) setUpTabs_(); });
}


/* ==================== THE ONE DOOR FROM THE WEB PAGE ==================== */

/**
 * who:  'anyone' = no login needed, 'member' = any login, 'manager' = the admin and team leaders.
 *       A team leader manages only their own team. Each action checks that itself.
 * save: true = runs under the lock and sends back fresh data afterwards
 */
function actions_() {
  return {
    login:          { who: 'anyone', run: login_ },
    logout:         { who: 'anyone', run: logout_ },
    setTheme:       { who: 'member', run: setTheme_ },
    changePassword: { who: 'member', run: changePassword_, beforeOwnPassword: true },
    load:           { who: 'member', run: load_ },
    task:           { who: 'member', run: taskHistory_ },
    addTask:        { who: 'member', run: addTask_, save: true },
    editTask:       { who: 'member', run: editTask_, save: true },
    setStatus:      { who: 'member', run: setStatus_, save: true },
    addNote:        { who: 'member', run: addNote_, save: true },
    addComment:     { who: 'member', run: addComment_, save: true },
    seenComments:   { who: 'member', run: seenComments_, save: true },
    deleteTask:     { who: 'manager', run: deleteTask_, save: true },
    addClients:     { who: 'manager', run: addClients_, save: true },
    renameClient:   { who: 'manager', run: renameClient_, save: true },
    setClient:      { who: 'manager', run: setClient_, save: true },
    addPerson:      { who: 'manager', run: addPerson_, save: true, prepare: newPasswordRecord_ },
    setRole:        { who: 'manager', run: setRole_, save: true },
    renamePerson:   { who: 'manager', run: renamePerson_, save: true },
    resetPassword:  { who: 'manager', run: resetPassword_, save: true, prepare: newPasswordRecord_ },
    setLogin:       { who: 'manager', run: setLogin_, save: true }
  };
}

/** Always returns JSON text: {ok:true,data} or {ok:false,code,message}. */
function api(request) {
  try {
    const req = request && typeof request === 'object' ? request : {};
    const table = actions_();
    const name = String(req.action || '');
    if (!Object.prototype.hasOwnProperty.call(table, name)) fail_('Unknown action.');
    const action = table[name];
    const input = req.data && typeof req.data === 'object' ? req.data : {};

    upgradeTabs_();
    if (action.who === 'anyone') return ok_(action.run(input, null, req.token));

    const me = checkAccess_(req.token, action);
    if (!action.save) return ok_(action.run(input, me, req.token));

    const prepared = action.prepare ? action.prepare() : null;   // slow hashing stays outside the lock
    return ok_(withLock_(function () {
      const meNow = checkAccess_(req.token, action);             // still allowed, now that it is our turn?
      const result = action.run(input, meNow, prepared) || {};
      result.fresh = load_(input, readSession_(req.token));      // read again, because the save may have changed the team
      return result;
    }));
  } catch (e) {
    if (e && e.friendly) return JSON.stringify({ ok: false, code: e.code, message: e.message });
    console.error(e && e.stack ? e.stack : e);
    return JSON.stringify({ ok: false, code: 'ERROR', message: 'Something went wrong. Please try again.' });
  }
}

function ok_(data) { return JSON.stringify({ ok: true, data: data || {} }); }

function fail_(message, code) {
  const e = new Error(message);
  e.friendly = true;
  e.code = code || 'INVALID';
  throw e;
}

function checkAccess_(token, action) {
  const me = readSession_(token);
  if (me.mustChange && !action.beforeOwnPassword) fail_('Choose your own password first.', 'MUST_CHANGE');
  if (action.who === 'manager' && !me.manager) fail_('Only the admin or a team leader can do that.', 'DENIED');
  return me;
}

/** Only one person can save at a time. Everyone else waits their turn. */
function withLock_(work) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) fail_('The tracker is busy. Please try again in a moment.', 'BUSY');
  try {
    const result = work();
    SpreadsheetApp.flush();     // finish writing before the next person starts
    return result;
  } finally {
    lock.releaseLock();
  }
}


/* ==================== LOGINS ==================== */
/* Kept in Script Properties:
 *   login:<user id>    {salt, hash, rounds, version, mustChange, tries, lockedUntil, off, role, leader}
 *   session:<hash>     {id, version, ends}   - only a hash of the login token is stored
 */

function readLogin_(id) {
  const text = props_().getProperty('login:' + id);
  return text ? JSON.parse(text) : null;
}

function writeLogin_(id, login) { props_().setProperty('login:' + id, JSON.stringify(login)); }

function login_(input) {
  const id = text_(input.userId).trim().toLowerCase();
  const password = text_(input.password);
  if (!id || !password) fail_('Type your user ID and password.');
  const login = checkPassword_(id, password);
  if (login.off) fail_('Your login is switched off. Please ask your admin.', 'OFF');
  return startSession_(id);
}

/**
 * A try is counted before the password is checked, so many guesses sent
 * at the same moment cannot get past the limit.
 */
function checkPassword_(id, password) {
  const known = /^[a-z0-9.]{3,40}$/.test(id) && readLogin_(id);
  if (!known) {
    // Behave the same as a real login, so nobody can find out which user IDs exist.
    const cache = CacheService.getScriptCache();
    const key = 'unknown:' + sha256Hex_(id);
    const now = now_().getTime();
    const past = JSON.parse(cache.get(key) || '{"tries":0,"until":0}');
    if (past.until > now) failLocked_(past.until - now);
    const tries = past.until ? 1 : past.tries + 1;
    cache.put(key, JSON.stringify({ tries: tries, until: tries >= MAX_TRIES ? now + LOCKOUT_MS : 0 }), 21600);
    hashPassword_(password, '00000000000000000000000000000000', hashRounds_());
    if (tries === MAX_TRIES) failLocked_(LOCKOUT_MS);
    fail_('Wrong user ID or password. After 5 wrong tries a login locks for 15 minutes.', 'WRONG');
  }

  const login = withLock_(function () {
    const l = readLogin_(id);
    const now = now_().getTime();
    if (l.lockedUntil > now) failLocked_(l.lockedUntil - now);
    if (l.lockedUntil) { l.lockedUntil = 0; l.tries = 0; }
    l.tries++;
    if (l.tries >= MAX_TRIES) l.lockedUntil = now + LOCKOUT_MS;
    writeLogin_(id, l);
    return l;
  });

  if (!sameText_(hashPassword_(password, login.salt, login.rounds), login.hash)) {
    if (login.tries >= MAX_TRIES) failLocked_(LOCKOUT_MS);
    fail_('Wrong user ID or password. After 5 wrong tries a login locks for 15 minutes.', 'WRONG');
  }

  return withLock_(function () {
    const l = readLogin_(id);
    if (l.version !== login.version) fail_('Your password was just changed. Please log in again.', 'WRONG');
    l.tries = 0;
    l.lockedUntil = 0;
    writeLogin_(id, l);
    return l;
  });
}

function failLocked_(ms) {
  const minutes = Math.max(1, Math.ceil(ms / 60000));
  fail_('Too many wrong tries. This login is locked. Try again in ' + minutes + (minutes === 1 ? ' minute.' : ' minutes.'), 'LOCKED');
}

function startSession_(id) {
  const token = randomHex_();
  const now = now_().getTime();
  return withLock_(function () {
    const login = readLogin_(id);
    if (!login || login.off) fail_('Your login is switched off. Please ask your admin.', 'OFF');
    const all = props_().getProperties();
    Object.keys(all).forEach(function (key) {      // clear out logins that have ended
      if (key.indexOf('session:') === 0 && JSON.parse(all[key]).ends <= now) props_().deleteProperty(key);
    });
    props_().setProperty('session:' + sha256Hex_(token), JSON.stringify({ id: id, version: login.version, ends: now + SESSION_MS }));
    return { token: token, mustChange: !!login.mustChange };
  });
}

function readSession_(token) {
  const ended = 'Your login has ended. Please log in again.';
  if (typeof token !== 'string' || !/^[0-9a-f]{64}$/.test(token)) fail_(ended, 'LOGIN');
  const text = props_().getProperty('session:' + sha256Hex_(token));
  if (!text) fail_(ended, 'LOGIN');
  const session = JSON.parse(text);
  if (session.ends <= now_().getTime()) fail_(ended, 'LOGIN');
  const login = readLogin_(session.id);
  // The version goes up on every password change or switch-off, which ends older logins at once.
  if (!login || login.off || login.version !== session.version) fail_(ended, 'LOGIN');
  const adminId = props_().getProperty('ADMIN_ID');
  const me = { id: session.id, admin: session.id === adminId, role: roleOf_(login), mustChange: !!login.mustChange, team: {} };
  me.leader = !me.admin && ROLES.indexOf(me.role) > 0;
  me.manager = me.admin || me.role === 'Team leader';
  if (me.leader) me.team = teamOf_(me.id, readPlaces_());     // read fresh every time, so a change of team counts at once
  return me;
}

function logout_(input, me, token) {
  if (typeof token === 'string' && /^[0-9a-f]{64}$/.test(token)) props_().deleteProperty('session:' + sha256Hex_(token));
  return {};
}

function changePassword_(input, me) {
  const next = text_(input.newPassword);
  if (next.length < 8) fail_('Use at least 8 characters.');
  if (next.length > 100) fail_('Use 100 characters or fewer.');
  if (next.toLowerCase().indexOf(me.id) >= 0) fail_('Your password must not contain your user ID.');
  if (!me.mustChange) checkPassword_(me.id, text_(input.currentPassword));
  const old = readLogin_(me.id);
  if (sameText_(hashPassword_(next, old.salt, old.rounds), old.hash)) fail_('Choose a password that is different from the current one.');
  const record = passwordRecord_(next, false);
  withLock_(function () {
    if (readLogin_(me.id).version !== old.version) fail_('Your password was just changed. Please log in again.', 'LOGIN');
    replacePassword_(me.id, record);
  });
  return startSession_(me.id);
}

/** Each person's own choice of colours, kept with their login. */
function setTheme_(input, me) {
  if (THEMES.indexOf(input.theme) < 0) fail_('Choose a theme from the list.');
  props_().setProperty('theme:' + me.id, input.theme);
  return {};
}

/** Puts a new password in place, clears any lock and ends every older login. */
function replacePassword_(id, record) {
  const old = readLogin_(id);
  if (!old) fail_('That person was not found.');
  record.version = old.version + 1;
  record.off = !!old.off;
  record.role = old.role;
  record.leader = old.leader;
  writeLogin_(id, record);
}

function newPasswordRecord_() {
  const letters = 'abcdefghjkmnpqrstuvwxyz234567892';   // 32 signs, without look-alikes such as 0/o and 1/l
  const hex = randomHex_();
  let password = '';
  for (let i = 0; i < 12; i++) {
    if (i && i % 4 === 0) password += '-';
    password += letters[parseInt(hex.substr(i * 2, 2), 16) % 32];
  }
  return { password: password, record: passwordRecord_(password, true) };
}

function passwordRecord_(password, mustChange) {
  const salt = randomHex_().slice(0, 32);
  const rounds = hashRounds_();
  return { salt: salt, hash: hashPassword_(password, salt, rounds), rounds: rounds, version: 1, mustChange: mustChange, tries: 0, lockedUntil: 0, off: false };
}


/* ==================== APPRECIATION ==================== */
/* A leader appreciates someone below them with a comment, and that person can reply. Comments are kept for good: nothing here changes or
 * deletes one, and both people keep seeing it after a change of team or role, or after the task is deleted. */

function addComment_(input, me) {
  const text = cleanText_(input.text);
  if (!text) fail_('Type a message first.');
  if (text.length > 2000) fail_('Use 2,000 characters or fewer for a message.');
  const row = { id: '', time: stamp_(), from: me.id, to: '', taskId: '', title: '', text: text, seen: '', reason: '', byRole: '' };
  if (input.replyTo !== undefined) {
    const old = readRows_(COMMENT_TAB, COMMENT_COLUMNS).filter(function (c) { return c.id === text_(input.replyTo) && c.to === me.id; })[0];
    if (!old) fail_('That message was not found.', 'GONE');
    row.to = old.from;
    row.taskId = old.taskId;
    row.title = old.title;
  } else {
    row.to = text_(input.to);
    if (!me.admin && !me.leader) fail_('You can reply to an appreciation, but only a leader can give one.', 'DENIED');
    row.reason = input.reason === undefined ? REASONS[0] : text_(input.reason);
    if (REASONS.indexOf(row.reason) < 0) fail_('Choose what it is for.');
    row.byRole = me.admin ? 'Admin' : me.role;         // kept, so the certificate stays the same after a change of role
    if (row.to === me.id || !(me.admin || me.team[row.to])) fail_('Choose someone in your team.', 'DENIED');
    if (text_(input.taskId)) {
      const task = findTask_(readRows_(TASK_TAB, TASK_COLUMNS), input.taskId, me);
      if (task.person !== row.to) fail_('That task is with someone else now. Choose another task, or no task.');
      row.taskId = task.id;
      row.title = task.title;
    }
  }
  const login = readLogin_(row.to);
  if (!login) fail_('That person was not found.');
  if (login.off) fail_('That person\'s login is switched off, so they cannot read it now.');
  row.id = newIds_('LAST_COMMENT', 'M', 1)[0];
  appendRows_(COMMENT_TAB, COMMENT_COLUMNS, [row]);
  return { id: row.id };
}

/** Records when someone first saw the comments they got. The person who wrote them can see that time. */
/** Answers with the ones seen for the first time just now. The page celebrates only those, so it happens once on all devices together. */
function seenComments_(input, me) {
  const ids = Array.isArray(input.ids) ? input.ids.map(text_) : [], first = [];
  readRows_(COMMENT_TAB, COMMENT_COLUMNS).forEach(function (c) {
    if (c.to !== me.id || c.seen || ids.indexOf(c.id) < 0) return;
    c.seen = stamp_();
    writeRow_(COMMENT_TAB, COMMENT_COLUMNS, c);
    first.push(c.id);
  });
  return { first: first };
}

/** The two people and the admin see it. A team leader also sees what the people below them gave, and the replies inside the team. */
function canSeeComment_(me, c) {
  if (me.admin || c.from === me.id || c.to === me.id) return true;
  return me.manager && !!me.team[c.from] && (!!c.reason || !!me.team[c.to]);
}

/** The newest come first, and older ones when asked for. */
function commentsFor_(me, nameOf, tasksSeen, all) {
  const rows = all ? readRows_(COMMENT_TAB, COMMENT_COLUMNS) : readLastRows_(COMMENT_TAB, COMMENT_COLUMNS, 3000);
  const mine = rows.filter(function (c) { return canSeeComment_(me, c); }).reverse();
  const shown = all ? mine : mine.slice(0, COMMENTS_SHOWN);
  return {
    comments: shown.map(function (c) {
      return {
        id: c.id, time: c.time, fromMe: c.from === me.id, toMe: c.to === me.id, fromName: nameOf(c.from), toName: nameOf(c.to),
        taskId: tasksSeen[c.taskId] ? c.taskId : '', title: c.title, text: c.text, seen: c.seen, reason: c.reason, byRole: c.byRole
      };
    }),
    newComments: mine.filter(function (c) { return c.to === me.id && !c.seen; }).length,
    olderComments: shown.length < mine.length || (!all && rows.length === 3000)
  };
}


/* ==================== TEAMS ==================== */
/* Someone's role and leader are kept with their login, so changing the Sheet by hand cannot give anyone more rights. */

function roleOf_(login) { return ROLES.indexOf(login.role) < 0 ? ROLES[0] : login.role; }

/** Everyone's role and leader: {id: {role, leader, on}}. People from before there were leaders report to the admin. */
function readPlaces_() {
  const all = props_().getProperties();
  const places = {};
  Object.keys(all).forEach(function (key) {
    if (key.indexOf('login:') !== 0) return;
    const id = key.slice(6), login = JSON.parse(all[key]);
    const admin = id === all.ADMIN_ID;
    places[id] = { role: admin ? 'Admin' : roleOf_(login), leader: admin ? '' : login.leader || all.ADMIN_ID, on: !login.off };
  });
  return places;
}

/** Everyone below this person, at every level: {id: true}. */
function teamOf_(id, places) {
  const team = {};
  let next = [id];
  while (next.length) {
    next = Object.keys(places).filter(function (p) { return next.indexOf(places[p].leader) >= 0 && !team[p] && p !== id; });
    next.forEach(function (p) { team[p] = true; });
  }
  return team;
}

/** Checks a role and leader before they are saved. A leader must always be higher up than the people below. */
function checkPlace_(role, leader, places) {
  const level = ROLES.indexOf(role);
  if (level < 0 || role === 'Admin') fail_('Choose a role.');
  const above = Object.prototype.hasOwnProperty.call(places, leader) && places[leader];
  if (!above) fail_('Choose a team.');
  if (ROLES.indexOf(above.role) <= level) fail_('A ' + role.toLowerCase() + ' must be in the team of someone higher up.');
}

/** A team leader can put people only into their own team or a team below them. */
function checkMyTeam_(me, leader) {
  if (!me.admin && leader !== me.id && !me.team[leader]) fail_('Choose a team below you.', 'DENIED');
}

/** Changes someone's role, their team, or both. The team is named by its leader. */
function setRole_(input, me) {
  const people = readRows_(PEOPLE_TAB, PEOPLE_COLUMNS);
  const person = findPerson_(people, input.userId, me);
  if (person.id === me.id) fail_('The admin role cannot be changed.');
  const places = readPlaces_();
  const now = places[person.id];
  if (!now) fail_('That person was not found.');
  const role = input.role === undefined ? now.role : text_(input.role);
  const leader = input.leader === undefined ? now.leader : text_(input.leader);
  if (leader === person.id) fail_('Choose a team.');
  checkMyTeam_(me, leader);
  checkPlace_(role, leader, places);
  // Someone who becomes a team member, for example, cannot keep a team. Those people need a new leader in the same step.
  const stuck = people.filter(function (p) {
    return places[p.id] && places[p.id].leader === person.id && ROLES.indexOf(places[p.id].role) >= ROLES.indexOf(role);
  });
  const teamTo = text_(input.teamTo);
  if (stuck.length && (!teamTo || teamTo === person.id)) {
    fail_(person.name + ' still leads ' + stuck.map(function (p) { return p.name; }).join(', ') + '. Choose a new team for them.');
  }
  if (stuck.length) checkMyTeam_(me, teamTo);
  stuck.forEach(function (p) { checkPlace_(places[p.id].role, teamTo, places); });    // check everyone before changing anyone
  stuck.forEach(function (p) { savePlace_(p, places[p.id].role, teamTo); });
  savePlace_(person, role, leader);
}

function savePlace_(person, role, leader) {
  const login = readLogin_(person.id);
  login.role = role;
  login.leader = leader;
  writeLogin_(person.id, login);
  person.role = role;
  person.leader = leader;
  writeRow_(PEOPLE_TAB, PEOPLE_COLUMNS, person);
}


/* ==================== PEOPLE (THE ADMIN, AND TEAM LEADERS FOR THEIR OWN TEAM) ==================== */

function addPerson_(input, me, secret) {
  const role = input.role === undefined ? ROLES[0] : text_(input.role);
  const leader = input.leader === undefined ? me.id : text_(input.leader);
  checkMyTeam_(me, leader);
  checkPlace_(role, leader, readPlaces_());
  const id = createPerson_(cleanName_(input.name), role, leader, secret.record);
  return { userId: id, password: secret.password };
}

function createPerson_(name, role, leader, record) {
  const people = readRows_(PEOPLE_TAB, PEOPLE_COLUMNS);
  checkNameFree_(people, name, '');
  const first = name.normalize('NFKD').toLowerCase().replace(/[^a-z ]/g, '').trim().split(' ')[0].slice(0, 12) || 'user';
  let id;
  do {
    id = first + '.' + (1000 + parseInt(randomHex_().slice(0, 8), 16) % 9000);
  } while (readLogin_(id) || people.some(function (p) { return p.id === id; }));
  record.role = role;
  record.leader = leader;
  writeLogin_(id, record);
  appendRows_(PEOPLE_TAB, PEOPLE_COLUMNS, [{ id: id, name: name, role: role, login: 'On', created: stamp_(), leader: leader }]);
  return id;
}

function renamePerson_(input, me) {
  const people = readRows_(PEOPLE_TAB, PEOPLE_COLUMNS);
  const person = findPerson_(people, input.userId, me);
  const name = cleanName_(input.name);
  checkNameFree_(people, name, person.id);
  person.name = name;
  writeRow_(PEOPLE_TAB, PEOPLE_COLUMNS, person);
}

function resetPassword_(input, me, secret) {
  const person = findPerson_(readRows_(PEOPLE_TAB, PEOPLE_COLUMNS), input.userId, me);
  if (person.id === me.id) fail_('To change your own password, use Change password.');
  replacePassword_(person.id, secret.record);
  return { userId: person.id, password: secret.password };
}

function setLogin_(input, me) {
  const person = findPerson_(readRows_(PEOPLE_TAB, PEOPLE_COLUMNS), input.userId, me);
  if (person.id === me.id) fail_('You cannot switch off your own login.');
  if (typeof input.on !== 'boolean') fail_('Choose on or off.');
  const login = readLogin_(person.id);
  if (!login) fail_('That person was not found.');
  if (login.off === !input.on) return;
  login.off = !input.on;
  login.version++;
  writeLogin_(person.id, login);
  person.login = input.on ? 'On' : 'Off';
  writeRow_(PEOPLE_TAB, PEOPLE_COLUMNS, person);
}

/** A team leader finds only the people below them. For anyone else the answer is the same as for a wrong ID. */
function findPerson_(people, id, me) {
  const found = people.filter(function (p) { return p.id === text_(id) && (me.admin || me.team[p.id]); })[0];
  if (!found) fail_('That person was not found.');
  return found;
}

function cleanName_(value) {
  const name = cleanLine_(value);
  if (!name) fail_('Type a name.');
  if (name.length > 60) fail_('Use 60 characters or fewer for the name.');
  return name;
}

function checkNameFree_(people, name, exceptId) {
  const taken = people.some(function (p) { return p.id !== exceptId && p.name.toLowerCase() === name.toLowerCase(); });
  if (taken) fail_('Someone already has that name. Add a surname or initial.');
}


/* ==================== CLIENTS (ONLY THE ADMIN CAN CHANGE THE LIST) ==================== */

/** Adds one or many clients. A name that is already there is not added twice. */
function addClients_(input) {
  const typed = Array.isArray(input.names) ? input.names : [];
  const names = typed.map(cleanLine_).filter(Boolean);
  if (!names.length) fail_('Type a client name.');
  if (names.length > 500) fail_('Add up to 500 clients at a time.');
  names.forEach(checkClientName_);
  const clients = readRows_(CLIENT_TAB, CLIENT_COLUMNS);
  const byName = {};
  clients.forEach(function (c) { byName['n:' + c.name.toLowerCase()] = c; });
  const fresh = [], result = [];
  names.forEach(function (name) {
    const key = 'n:' + name.toLowerCase();
    const old = byName[key];
    if (!old) {
      const client = { id: '', name: name, inUse: 'Yes', created: stamp_() };
      byName[key] = client;
      fresh.push(client);
      result.push({ client: client, was: 'new' });
    } else if (old.inUse === 'No') {
      old.inUse = 'Yes';
      writeRow_(CLIENT_TAB, CLIENT_COLUMNS, old);
      result.push({ client: old, was: 'stopped' });
    } else {
      result.push({ client: old, was: 'there' });
    }
  });
  if (fresh.length) {
    const ids = newIds_('LAST_CLIENT', 'C', fresh.length);
    fresh.forEach(function (c, i) { c.id = ids[i]; });
    appendRows_(CLIENT_TAB, CLIENT_COLUMNS, fresh);
  }
  return { clients: result.map(function (r) { return { id: r.client.id, name: r.client.name, was: r.was }; }) };
}

function renameClient_(input) {
  const clients = readRows_(CLIENT_TAB, CLIENT_COLUMNS);
  const client = findClient_(clients, input.clientId);
  const name = checkClientName_(cleanLine_(input.name));
  if (clients.some(function (c) { return c.id !== client.id && c.name.toLowerCase() === name.toLowerCase(); })) fail_('There is already a client with that name.');
  client.name = name;
  writeRow_(CLIENT_TAB, CLIENT_COLUMNS, client);
}

/** A client no longer in use leaves the list for new tasks. Its old tasks stay. */
function setClient_(input) {
  if (typeof input.on !== 'boolean') fail_('Choose on or off.');
  const client = findClient_(readRows_(CLIENT_TAB, CLIENT_COLUMNS), input.clientId);
  client.inUse = input.on ? 'Yes' : 'No';
  writeRow_(CLIENT_TAB, CLIENT_COLUMNS, client);
}

function findClient_(clients, id) {
  const found = clients.filter(function (c) { return c.id === text_(id); })[0];
  if (!found) fail_('That client was not found.');
  return found;
}

function checkClientName_(name) {
  if (!name) fail_('Type a client name.');
  if (name.length > 100) fail_('Use 100 characters or fewer for a client name.');
  return name;
}

/** Every new task needs a client from the admin's list, whoever adds it. */
function checkClient_(id) {
  if (!text_(id)) fail_('Choose a client for this task.');
  const client = readRows_(CLIENT_TAB, CLIENT_COLUMNS).filter(function (c) { return c.id === text_(id); })[0];
  if (!client || client.inUse === 'No') fail_('Choose a client from the list.');
  return client.id;
}


/* ==================== READING TASKS ==================== */

function load_(input, me) {
  const people = readRows_(PEOPLE_TAB, PEOPLE_COLUMNS);
  const names = {};
  people.forEach(function (p) { names[p.id] = p.name; });
  const nameOf = function (id) { return names[id] || id; };
  const clients = readRows_(CLIENT_TAB, CLIENT_COLUMNS);
  const clientNames = {}, clientSeen = {};
  clients.forEach(function (c) { clientNames[c.id] = c.name; });
  const today = today_();
  const oldest = addDays_(today, -DONE_DAYS_SHOWN);
  const seen = {};
  let hidden = 0;

  const tasks = readRows_(TASK_TAB, TASK_COLUMNS).filter(function (t) {
    if (!canSee_(me, t)) return false;
    clientSeen[t.client] = true;
    seen[t.id] = true;
    if (!input.allDone && t.status === 'Done' && t.doneAt.slice(0, 10) < oldest) { hidden++; return false; }
    return true;
  }).map(function (t) {
    return {
      id: t.id, title: t.title, details: t.details, person: t.person, due: t.due, priority: t.priority,
      status: t.status, repeat: t.repeat, lastNote: t.lastNote, created: t.created, updated: t.updated, doneAt: t.doneAt,
      client: t.client, clientName: clientNames[t.client] || t.client,
      personName: nameOf(t.person), addedByName: nameOf(t.addedBy),
      addedByOther: t.addedBy !== me.id, canEdit: canEdit_(me, t), canMove: canMove_(me, t)
    };
  });

  const data = { me: { id: me.id, name: nameOf(me.id), admin: me.admin, manager: me.manager, role: me.admin ? 'Admin' : me.role, theme: props_().getProperty('theme:' + me.id) || THEMES[0] }, today: today, tasks: tasks, hiddenDone: hidden };
  // Team members get the clients they can choose, plus any stopped one that is on their own tasks.
  data.clients = clients.filter(function (c) { return me.manager || c.inUse !== 'No' || clientSeen[c.id]; })
    .map(function (c) { return { id: c.id, name: c.name, on: c.inUse !== 'No' }; });
  Object.assign(data, commentsFor_(me, nameOf, seen, !!input.allComments));
  if (me.admin || me.leader) {
    // The admin gets everyone. A leader gets only themselves and the people below them.
    const places = readPlaces_();
    data.people = people.filter(function (p) { return me.admin || p.id === me.id || me.team[p.id]; }).map(function (p) {
      const place = places[p.id] || { role: ROLES[0], leader: '', on: false };
      return { id: p.id, name: p.name, admin: place.role === 'Admin', role: place.role, leader: p.id === me.id ? '' : place.leader, on: place.on };
    });
    data.updates = readLastRows_(HISTORY_TAB, HISTORY_COLUMNS, me.admin ? 200 : 600).reverse()
      .filter(function (r) { return me.admin || seen[r.taskId]; }).slice(0, 200).map(function (r) {
        return { time: r.time, taskId: r.taskId, title: r.title, by: me.admin || r.by === me.id || me.team[r.by] ? r.by : '', byName: nameOf(r.by), kind: r.kind, text: r.text };
      });
  }
  return data;
}

function taskHistory_(input, me) {
  const task = findTask_(readRows_(TASK_TAB, TASK_COLUMNS), input.id, me);
  const names = {};
  readRows_(PEOPLE_TAB, PEOPLE_COLUMNS).forEach(function (p) { names[p.id] = p.name; });
  const history = readRows_(HISTORY_TAB, HISTORY_COLUMNS).filter(function (r) { return r.taskId === task.id; }).reverse()
    .map(function (r) { return { time: r.time, byName: names[r.by] || r.by, kind: r.kind, text: r.text }; });
  return { id: task.id, history: history };
}


/* ==================== WHO MAY DO WHAT ==================== */

/* The admin can do everything. A team leader can do everything inside their own team. A sub-team leader looks after their own tasks and those of everyone below them.
 * A team member has only their own tasks. */

function canSee_(me, task) { return me.admin || task.person === me.id || !!me.team[task.person]; }

/** Changing the title, date and so on. Below team leader: only if you, or someone below you, added the task. */
function canEdit_(me, task) { return me.admin || (canSee_(me, task) && (me.manager || task.addedBy === me.id || !!me.team[task.addedBy])); }

/** Giving a task to someone else: leaders can do this inside their own team, also for a task that came from above. */
function canMove_(me, task) { return me.admin || (me.leader && canSee_(me, task)); }

/** Who this person may give a task to. */
function checkCanGive_(me, person) {
  if (me.admin || person === me.id || me.team[person]) return;
  fail_(me.leader ? 'You can give tasks only to yourself and your own team.' : 'You can add tasks only for yourself.', 'DENIED');
}

/** A task someone may not see gives the same answer as a task that does not exist. */
function findTask_(tasks, id, me) {
  const found = tasks.filter(function (t) { return t.id === text_(id); })[0];
  if (!found || !canSee_(me, found)) fail_('That task was not found. It may have been deleted or given to someone else.', 'GONE');
  return found;
}


/* ==================== CHANGING TASKS ==================== */

function addTask_(input, me) {
  const f = input.fields && typeof input.fields === 'object' ? input.fields : {};
  const person = f.person === undefined || f.person === '' ? me.id : text_(f.person);
  checkCanGive_(me, person);
  checkCanReceive_(person);
  const client = checkClient_(f.client);
  const comment = checkNote_(f.comment);
  const task = {
    id: newTaskId_(), title: checkField_('title', f.title), details: checkField_('details', f.details), person: person,
    due: checkField_('due', f.due), priority: checkField_('priority', f.priority || 'Medium'), status: 'To do',
    repeat: checkField_('repeat', f.repeat || 'None'), lastNote: comment, addedBy: me.id, created: stamp_(), updated: stamp_(),
    doneAt: '', monthDay: '', nextId: '', client: client
  };
  checkRepeat_(task);
  task.monthDay = task.due ? String(Number(task.due.slice(8))) : '';
  appendRows_(TASK_TAB, TASK_COLUMNS, [task]);
  log_(task, me, 'added', 'Added the task');
  if (comment) log_(task, me, 'note', comment);
  return { id: task.id };
}

/**
 * The page sends each changed field with the value it had when the form was opened.
 * If someone else changed that same field meanwhile, nothing is saved and the person is told.
 */
function editTask_(input, me) {
  const task = findTask_(readRows_(TASK_TAB, TASK_COLUMNS), input.id, me);
  const canEdit = canEdit_(me, task), canMove = canMove_(me, task);
  if (!canEdit && !canMove) fail_('You can edit only the tasks you added yourself.', 'DENIED');
  const fields = input.fields && typeof input.fields === 'object' ? input.fields : {};
  const before = input.before && typeof input.before === 'object' ? input.before : {};
  const labels = { client: 'client', title: 'title', details: 'details', person: 'person', due: 'due date', priority: 'priority', repeat: 'repeat' };
  const changes = [];

  Object.keys(labels).concat('status').forEach(function (key) {
    if (!Object.prototype.hasOwnProperty.call(fields, key)) return;
    const value = key === 'person' || key === 'client' ? text_(fields[key]) : checkField_(key, fields[key]);
    if (value === task[key]) return;
    if (key === 'person' && !canMove) fail_('Only a leader or the admin can give a task to someone else.', 'DENIED');
    if (key !== 'person' && key !== 'status' && !canEdit) fail_('This task came from above, so you can change only the person and the status.', 'DENIED');
    if (text_(before[key]) !== task[key]) {
      fail_('Someone else changed the ' + (labels[key] || key) + ' while you had this open. Close it and open it again to see the latest.', 'CONFLICT');
    }
    if (key === 'person') {
      checkCanGive_(me, value);
      checkCanReceive_(value);
    }
    if (key === 'client') checkClient_(value);
    if (key !== 'status') changes.push({ key: key, from: task[key], to: value });
  });
  if (!changes.length && (fields.status === undefined || fields.status === task.status)) return { id: task.id };

  changes.forEach(function (c) { task[c.key] = c.to; });
  if (changes.some(function (c) { return c.key === 'due' || c.key === 'repeat'; })) checkRepeat_(task);
  if (changes.some(function (c) { return c.key === 'due'; })) task.monthDay = task.due ? String(Number(task.due.slice(8))) : '';

  const people = changes.some(function (c) { return c.key === 'person'; }) ? readRows_(PEOPLE_TAB, PEOPLE_COLUMNS) : [];
  const clients = changes.some(function (c) { return c.key === 'client'; }) ? readRows_(CLIENT_TAB, CLIENT_COLUMNS) : [];
  const show = function (key, value) {
    if (key === 'client') return value ? (clients.filter(function (c) { return c.id === value; })[0] || { name: value }).name : 'no client';
    if (key === 'person') return (people.filter(function (p) { return p.id === value; })[0] || { name: value }).name;
    if (key === 'due') return value ? niceDate_(value) : 'no date';
    return value ? '"' + (value.length > 200 ? value.slice(0, 200) + '...' : value) + '"' : 'empty';
  };
  const lines = changes.map(function (c) {
    return ['changed', 'Changed the ' + labels[c.key] + ' from ' + show(c.key, c.from) + ' to ' + show(c.key, c.to)];
  });
  saveTask_(task, me, fields.status, lines);
  return { id: task.id };
}

function setStatus_(input, me) {
  const task = findTask_(readRows_(TASK_TAB, TASK_COLUMNS), input.id, me);
  const status = checkField_('status', input.status);
  if (status === task.status) return { id: task.id };
  if (text_(input.before) !== task.status) fail_('Someone else just changed this to ' + task.status + '. Please check it and try again.', 'CONFLICT');
  saveTask_(task, me, status, []);
  return { id: task.id };
}

/** Saves the row, changes the status if asked, and adds the next task when a repeating one is done. */
function saveTask_(task, me, newStatus, lines) {
  const status = newStatus === undefined ? task.status : checkField_('status', newStatus);
  let next = null;
  if (status !== task.status) {
    lines.push(['status', 'Changed the status from ' + task.status + ' to ' + status]);
    task.status = status;
    task.doneAt = status === 'Done' ? stamp_() : '';
    // nextId makes sure a task that is reopened and finished again does not repeat twice.
    if (status === 'Done' && task.repeat !== 'None' && task.due && !task.nextId) {
      next = {
        id: newTaskId_(), title: task.title, details: task.details, person: task.person,
        due: nextDue_(task.due, task.repeat, Number(task.monthDay), today_()), priority: task.priority, status: 'To do',
        repeat: task.repeat, lastNote: '', addedBy: task.addedBy, created: stamp_(), updated: stamp_(), doneAt: '',
        monthDay: task.monthDay, nextId: '', client: task.client
      };
      task.nextId = next.id;
    }
  }
  task.updated = stamp_();
  writeRow_(TASK_TAB, TASK_COLUMNS, task);
  if (next) appendRows_(TASK_TAB, TASK_COLUMNS, [next]);
  lines.forEach(function (line) { log_(task, me, line[0], line[1]); });
  if (next) log_(next, me, 'repeat', 'Next repeat, due ' + niceDate_(next.due) + ', added when the last one was marked done');
}

function checkNote_(value) {
  const note = cleanText_(value);
  if (note.length > 2000) fail_('Use 2,000 characters or fewer for a comment.');
  return note;
}

function addNote_(input, me) {
  const task = findTask_(readRows_(TASK_TAB, TASK_COLUMNS), input.id, me);
  const note = checkNote_(input.note);
  if (!note) fail_('Type a comment first.');
  task.lastNote = note;
  task.updated = stamp_();
  writeRow_(TASK_TAB, TASK_COLUMNS, task);
  log_(task, me, 'note', note);
  return { id: task.id };
}

function deleteTask_(input, me) {
  const task = findTask_(readRows_(TASK_TAB, TASK_COLUMNS), input.id, me);
  sheet_(TASK_TAB).deleteRow(task._row);
  log_(task, me, 'deleted', 'Deleted the task');
  return {};
}

function log_(task, me, kind, text) {
  appendRows_(HISTORY_TAB, HISTORY_COLUMNS, [{ time: stamp_(), taskId: task.id, title: task.title, by: me.id, kind: kind, text: text }]);
}

function newTaskId_() { return newIds_('LAST_TASK', 'T', 1)[0]; }

/** The next numbers in a row, such as T0012. Always called under the lock. */
function newIds_(counter, letter, count) {
  const last = Number(props_().getProperty(counter) || 0);
  props_().setProperty(counter, String(last + count));
  const ids = [];
  for (let n = last + 1; n <= last + count; n++) ids.push(letter + ('0000' + n).slice(-Math.max(4, String(n).length)));
  return ids;
}


/* ==================== CHECKING WHAT PEOPLE TYPE ==================== */

function checkField_(key, value) {
  if (key === 'title') {
    const title = cleanLine_(value);
    if (!title) fail_('Type a title for the task.');
    if (title.length > 200) fail_('Use 200 characters or fewer for the title.');
    return title;
  }
  if (key === 'details') {
    const details = cleanText_(value);
    if (details.length > 5000) fail_('Use 5,000 characters or fewer for the details.');
    return details;
  }
  if (key === 'due') {
    const due = text_(value);
    if (due && !isDate_(due)) fail_('Choose a valid due date.');
    return due;
  }
  const allowed = { priority: PRIORITIES, status: STATUSES, repeat: REPEATS }[key];
  if (!allowed || allowed.indexOf(value) < 0) fail_('Choose a valid ' + key + '.');
  return value;
}

function checkRepeat_(task) {
  if (task.repeat === 'None') return;
  if (!task.due) fail_('A repeating task needs a due date.');
  if (task.repeat === 'Monday to Saturday' && weekday_(task.due) === 0) fail_('This task repeats Monday to Saturday, so the due date cannot be a Sunday.');
}

function checkCanReceive_(id) {
  const login = readLogin_(id);
  if (!login) fail_('Choose a person for this task.');
  if (login.off) fail_('That person\'s login is switched off. Choose someone else.');
}

function text_(value) { return typeof value === 'string' ? value : ''; }

/** Removes hidden control characters. Keeps line breaks and every language. */
function cleanText_(value) {
  return text_(value).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B-\u001F\u007F\u200B\uFEFF]/g, '').trim();
}

function cleanLine_(value) { return cleanText_(value).replace(/\s+/g, ' '); }


/* ==================== DATES (always India time) ==================== */
/* Due dates are text like 2027-01-31, so no time zone can shift them. */

function now_() { return new Date(); }
function today_() { return Utilities.formatDate(now_(), TZ, 'yyyy-MM-dd'); }
function stamp_() { return Utilities.formatDate(now_(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function dayNumber_(date) { return Date.UTC(+date.slice(0, 4), +date.slice(5, 7) - 1, +date.slice(8, 10)) / 86400000; }
function fromDayNumber_(n) { return new Date(n * 86400000).toISOString().slice(0, 10); }
function addDays_(date, days) { return fromDayNumber_(dayNumber_(date) + days); }
function weekday_(date) { return new Date(dayNumber_(date) * 86400000).getUTCDay(); }   // 0 = Sunday

function isDate_(text) {
  return /^20\d\d-\d\d-\d\d$/.test(text) && !isNaN(dayNumber_(text)) && fromDayNumber_(dayNumber_(text)) === text;
}

function niceDate_(date) {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return Number(date.slice(8, 10)) + ' ' + months[Number(date.slice(5, 7)) - 1] + ' ' + date.slice(0, 4);
}

/**
 * The next date in the pattern that is after the old due date and not already in the past.
 * A monthly task due on the 31st uses the last day of shorter months, then goes back to the 31st.
 */
function nextDue_(due, repeat, monthDay, today) {
  let next = due;
  let months = 0;
  do {
    if (repeat === 'Monthly') {
      months++;
      const y = +due.slice(0, 4), m = +due.slice(5, 7) - 1 + months;
      const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
      next = new Date(Date.UTC(y, m, Math.min(monthDay || +due.slice(8, 10), last))).toISOString().slice(0, 10);
    } else {
      next = addDays_(next, repeat === 'Weekly' ? 7 : 1);
      if (repeat === 'Monday to Saturday' && weekday_(next) === 0) next = addDays_(next, 1);
    }
  } while (next < today);
  return next;
}


/* ==================== THE SHEET ==================== */

function props_() { return PropertiesService.getScriptProperties(); }

function book_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(props_().getProperty('SHEET_ID'));
}

function sheet_(name) {
  const sheet = book_().getSheetByName(name);
  if (!sheet) fail_('The "' + name + '" tab is missing. The admin should open the Sheet and choose Team Tracker > 1. Set up the tabs.');
  return sheet;
}

/**
 * Text that does not start with a letter gets an invisible mark in front (removed again on reading),
 * so the Sheet can never treat it as a formula, number or date.
 */
function toCell_(value) {
  const text = String(value === undefined || value === null ? '' : value);
  return text && !/^\p{L}/u.test(text) ? '\u200B' + text : text;
}

function fromCell_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]') {
    const text = Utilities.formatDate(value, TZ, 'yyyy-MM-dd HH:mm:ss');
    return text.slice(11) === '00:00:00' ? text.slice(0, 10) : text;
  }
  return String(value === undefined || value === null ? '' : value).replace(/^\u200B/, '');
}

function toObjects_(values, columns, firstRow) {
  const rows = [];
  values.forEach(function (cells, i) {
    const row = { _row: firstRow + i };
    columns.forEach(function (c, j) { row[c[0]] = fromCell_(cells[j]); });
    if (row[columns[0][0]]) rows.push(row);
  });
  return rows;
}

function checkHeadings_(headings, columns, tab) {
  columns.forEach(function (c, j) {
    if (String(headings[j]) !== c[1]) fail_('The columns in the "' + tab + '" tab were moved or renamed. Column ' + (j + 1) + ' should be "' + c[1] + '".');
  });
}

function readRows_(tab, columns) {
  const sheet = sheet_(tab);
  const values = sheet.getRange(1, 1, Math.max(1, sheet.getLastRow()), columns.length).getValues();
  checkHeadings_(values[0], columns, tab);
  return toObjects_(values.slice(1), columns, 2);
}

function readLastRows_(tab, columns, count) {
  const sheet = sheet_(tab);
  const last = sheet.getLastRow();
  const first = Math.max(2, last - count + 1);
  return last < 2 ? [] : toObjects_(sheet.getRange(first, 1, last - first + 1, columns.length).getValues(), columns, first);
}

function putRows_(sheet, columns, firstRow, rows) {
  const values = rows.map(function (row) { return columns.map(function (c) { return toCell_(row[c[0]]); }); });
  sheet.getRange(firstRow, 1, rows.length, columns.length).setNumberFormat('@').setValues(values);
}

function writeRow_(tab, columns, row) { putRows_(sheet_(tab), columns, row._row, [row]); }

function appendRows_(tab, columns, rows) {
  const sheet = sheet_(tab);
  const first = sheet.getLastRow() + 1;
  const missing = first + rows.length - 1 - sheet.getMaxRows();
  if (missing > 0) sheet.insertRowsAfter(sheet.getMaxRows(), missing + 200);
  putRows_(sheet, columns, first, rows);
}


/* ==================== HASHING ==================== */
/* PBKDF2 with HMAC-SHA-256: the standard slow, salted way to store passwords. */

function hashRounds_() { return Number(props_().getProperty('HASH_ROUNDS')) || 20000; }

/** Picks as many rounds as Google's server can do in about half a second. */
function chooseHashRounds_() {
  hashPassword_('warm up', '00', 1000);
  const start = Date.now();
  hashPassword_('measure', '00', 4000);
  const perRound = Math.max(1, Date.now() - start) / 4000;
  return Math.min(200000, Math.max(20000, Math.round(500 / perRound / 1000) * 1000));
}

function hashPassword_(password, saltHex, rounds) {
  let key = utf8_(password.normalize('NFC'));
  if (key.length > 64) key = wordsToBytes_(sha256Words_(key));
  const inner = [], outer = [];
  for (let i = 0; i < 64; i++) {
    inner.push((key[i] || 0) ^ 0x36);
    outer.push((key[i] || 0) ^ 0x5c);
  }
  const innerState = compress_(SHA_START_.slice(), bytesToWords_(inner));
  const outerState = compress_(SHA_START_.slice(), bytesToWords_(outer));

  const block = new Int32Array(16);
  const finish = function (state) {                  // hashes 32 bytes that follow a 64-byte key block
    for (let i = 0; i < 8; i++) block[i] = state[i];
    block[8] = 0x80000000 | 0;
    for (let i = 9; i < 15; i++) block[i] = 0;
    block[15] = 768;
    return block;
  };

  const salt = [];
  for (let i = 0; i < saltHex.length; i += 2) salt.push(parseInt(saltHex.substr(i, 2), 16));
  const first = salt.concat([0, 0, 0, 1]);
  let u = compress_(outerState.slice(), finish(sha256Words_(inner.concat(first))));
  const total = u.slice();
  for (let round = 1; round < rounds; round++) {
    u = compress_(outerState.slice(), finish(compress_(innerState.slice(), finish(u))));
    for (let i = 0; i < 8; i++) total[i] ^= u[i];
  }
  return wordsToHex_(total);
}

const SHA_START_ = new Int32Array([0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19]);
const SHA_K_ = new Int32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2
]);
const SHA_W_ = new Int32Array(64);

function compress_(state, block) {
  const w = SHA_W_, k = SHA_K_;
  for (let i = 0; i < 16; i++) w[i] = block[i];
  for (let i = 16; i < 64; i++) {
    const x = w[i - 15], y = w[i - 2];
    const s0 = ((x >>> 7) | (x << 25)) ^ ((x >>> 18) | (x << 14)) ^ (x >>> 3);
    const s1 = ((y >>> 17) | (y << 15)) ^ ((y >>> 19) | (y << 13)) ^ (y >>> 10);
    w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0;
  }
  let a = state[0], b = state[1], c = state[2], d = state[3], e = state[4], f = state[5], g = state[6], h = state[7];
  for (let i = 0; i < 64; i++) {
    const s1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
    const t1 = (h + s1 + ((e & f) ^ (~e & g)) + k[i] + w[i]) | 0;
    const s0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
    const t2 = (s0 + ((a & b) ^ (a & c) ^ (b & c))) | 0;
    h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
  }
  state[0] += a; state[1] += b; state[2] += c; state[3] += d; state[4] += e; state[5] += f; state[6] += g; state[7] += h;
  return state;
}

function sha256Words_(bytes) {
  const padded = bytes.slice();
  padded.push(0x80);
  while (padded.length % 64 !== 56) padded.push(0);
  const bits = bytes.length * 8;
  padded.push(0, 0, 0, 0, (bits >>> 24) & 255, (bits >>> 16) & 255, (bits >>> 8) & 255, bits & 255);
  const state = SHA_START_.slice();
  for (let i = 0; i < padded.length; i += 64) compress_(state, bytesToWords_(padded.slice(i, i + 64)));
  return state;
}

function sha256Hex_(text) { return wordsToHex_(sha256Words_(utf8_(text))); }

function bytesToWords_(bytes) {
  const words = new Int32Array(16);
  for (let i = 0; i < 64; i++) words[i >> 2] |= bytes[i] << (24 - (i % 4) * 8);
  return words;
}

function wordsToBytes_(words) {
  const bytes = [];
  words.forEach(function (x) { bytes.push((x >>> 24) & 255, (x >>> 16) & 255, (x >>> 8) & 255, x & 255); });
  return bytes;
}

function wordsToHex_(words) {
  return wordsToBytes_(words).map(function (b) { return ('0' + b.toString(16)).slice(-2); }).join('');
}

function utf8_(text) {
  const safe = encodeURIComponent(text.replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '$1?'));
  const bytes = [];
  for (let i = 0; i < safe.length; i++) {
    if (safe[i] === '%') { bytes.push(parseInt(safe.substr(i + 1, 2), 16)); i += 2; }
    else bytes.push(safe.charCodeAt(i));
  }
  return bytes;
}

/** 64 random signs from Google's secure random IDs. */
function randomHex_() { return sha256Hex_(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()); }

/** Compares without stopping early, so timing gives nothing away. */
function sameText_(a, b) {
  let different = a.length ^ b.length;
  for (let i = 0; i < a.length; i++) different |= a.charCodeAt(i) ^ b.charCodeAt(i % (b.length || 1));
  return different === 0;
}
