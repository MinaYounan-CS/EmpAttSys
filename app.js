/* =========================================================
   Attendance System - Multi-language (AR / EN / DE)
   Pure HTML + CSS + JS  |  Excel / Google Sheets as data source
   Version 2 (reviewed & fixed)
   ========================================================= */
'use strict';

// ===================== CONFIG =====================
const CONFIG = {
  // Optional shared data sources, loaded automatically on every page load.
  // Without them, uploaded data lives only in the browser of the person who uploaded it
  // (localStorage is per browser / per device), so employees on OTHER devices could not log in.
  usersSheetUrl: '',        // Google Sheets link (shared: "Anyone with the link can view")
  attendanceSheetUrl: '',   // Google Sheets link
  usersFileUrl: '',         // OPTIONAL shared employees file next to index.html, e.g. 'users.xlsx' (http/https only). Empty = only what the admin uploads
  attendanceFileUrls: [],   // e.g. ['attendance_2024_10.xlsx']

  maxLoginAttempts: 5,      // failed attempts before a temporary lock
  lockoutSeconds: 60,
  minPasswordLength: 6,
  maxLogoBytes: 2 * 1024 * 1024
};

// Built-in accounts (admin + developer). Passwords are stored as salted SHA-256 hashes,
// never as plain text. Employees come from the Excel file uploaded by the admin.
const BUILTIN = [
  { id: 'ADMIN001', name: 'Tarek Admin',    email: 'tarek@asb.com',      role: 'admin',
    salt: 'b1-admin', hash: 'a24f142d8b6844beba632f40c963c4827b7a6bf5f73b6fc6c12461b141dee39f' },
  { id: 'DEV001',   name: 'Mina Developer', email: 'mina@intelsoft.com', role: 'developer',
    salt: 'b1-dev',   hash: '92bf9ac03774e5e8fed960aed399ac51a4f2a7b045fee436a96d828de7f27be5' }
];

// ===================== Small helpers =====================
const LANGS = ['ar', 'en', 'de'];
const norm = v => String(v === null || v === undefined ? '' : v).trim().toLowerCase();
const pad2 = n => String(n).padStart(2, '0');
const esc = v => String(v === null || v === undefined ? '' : v)
  .replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

// localStorage / sessionStorage wrappers (never throw: storage can be full or blocked)
const store = {
  get(k, fb = null) { try { const v = localStorage.getItem(k); return v === null ? fb : v; } catch (e) { return fb; } },
  set(k, v) { try { localStorage.setItem(k, v); return true; } catch (e) { console.error('Storage error', e); return false; } },
  remove(k) { try { localStorage.removeItem(k); } catch (e) { /* ignore */ } },
  getJSON(k, fb) { try { const v = store.get(k); return v ? JSON.parse(v) : fb; } catch (e) { return fb; } },
  setJSON(k, v) { return store.set(k, JSON.stringify(v)); }
};
const session = {
  get() { try { return sessionStorage.getItem('att_session'); } catch (e) { return null; } },
  set(v) { try { sessionStorage.setItem('att_session', v); } catch (e) { /* ignore */ } },
  clear() { try { sessionStorage.removeItem('att_session'); } catch (e) { /* ignore */ } }
};

// ===================== SHA-256 (pure JS, works on file:// and http://) =====================
const sha256 = (() => {
  const K = [], H0 = [];
  const isPrime = n => { for (let i = 2; i * i <= n; i++) if (n % i === 0) return false; return true; };
  const frac = x => Math.floor((x - Math.floor(x)) * 4294967296);
  for (let n = 2, c = 0; c < 64; n++) {
    if (!isPrime(n)) continue;
    if (c < 8) H0[c] = frac(Math.sqrt(n));
    K[c] = frac(Math.cbrt(n));
    c++;
  }
  const rotr = (x, n) => (x >>> n) | (x << (32 - n));
  return function (msg) {
    const bytes = Array.from(new TextEncoder().encode(String(msg)));
    const bitLen = bytes.length * 8;
    bytes.push(0x80);
    while (bytes.length % 64 !== 56) bytes.push(0);
    const hi = Math.floor(bitLen / 4294967296), lo = bitLen >>> 0;
    for (let i = 24; i >= 0; i -= 8) bytes.push((hi >>> i) & 255);
    for (let i = 24; i >= 0; i -= 8) bytes.push((lo >>> i) & 255);
    const H = H0.slice(), w = new Array(64);
    for (let off = 0; off < bytes.length; off += 64) {
      for (let i = 0; i < 16; i++) {
        w[i] = (bytes[off + 4 * i] << 24) | (bytes[off + 4 * i + 1] << 16) |
               (bytes[off + 4 * i + 2] << 8) | bytes[off + 4 * i + 3];
      }
      for (let i = 16; i < 64; i++) {
        const s0 = rotr(w[i - 15], 7) ^ rotr(w[i - 15], 18) ^ (w[i - 15] >>> 3);
        const s1 = rotr(w[i - 2], 17) ^ rotr(w[i - 2], 19) ^ (w[i - 2] >>> 10);
        w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0;
      }
      let [a, b, c, d, e, f, g, h] = H;
      for (let i = 0; i < 64; i++) {
        const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
        const ch = (e & f) ^ (~e & g);
        const t1 = (h + S1 + ch + K[i] + w[i]) | 0;
        const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
        const maj = (a & b) ^ (a & c) ^ (b & c);
        const t2 = (S0 + maj) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
      H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
    }
    return H.map(x => (x >>> 0).toString(16).padStart(8, '0')).join('');
  };
})();

function randomSalt() {
  try {
    return Array.from(crypto.getRandomValues(new Uint8Array(8))).map(b => pad2(b.toString(16))).join('');
  } catch (e) {
    return Math.random().toString(16).slice(2, 10) + Date.now().toString(16);
  }
}
const hashWith = (salt, password) => sha256(salt + '|' + password);
function makeCredential(password) {
  const salt = randomSalt();
  return { salt, hash: hashWith(salt, password) };
}

// ===================== App state =====================
const APP = {
  lang: LANGS.includes(store.get('att_lang')) ? store.get('att_lang') : 'en',
  currentUser: null,
  view: null,
  users: [],               // imported / manually added users (no plain-text passwords)
  attendance: [],
  builtinOverrides: {},    // password changes made by the developer for built-in accounts
  settings: {
    companyName: store.get('att_company') || 'Attendance System',
    logo: store.get('att_logo') || null
  },
  logoDims: null,
  ready: Promise.resolve()
};

// ===================== i18n =====================
const i18n = {
  en: {
    login_title: 'Login', email_or_id: 'Email or Employee ID', password: 'Password',
    login_btn: 'Login', user_type: 'User Type', home: 'Home', logout: 'Logout', menu: 'Menu',
    nav_dashboard: 'Dashboard', nav_upload: 'Upload Data', nav_settings: 'Settings',
    nav_users: 'Manage Users', nav_mydata: 'My Attendance', nav_alldata: 'All Attendance',
    welcome: 'Welcome', upload_users: 'Upload Users File', upload_attendance: 'Upload Attendance File',
    or_gsheet: 'Or paste Google Sheets URL', load_gsheet: 'Load from Google Sheets',
    company_name: 'Company Name', company_logo: 'Company Logo', save_settings: 'Save Settings',
    reset_logo: 'Use default logo', from_date: 'From', to_date: 'To', filter: 'Filter',
    reset_filter: 'Reset', export_pdf: 'Export PDF', no_data: 'No data found for the selected period.',
    employee_id: 'Employee ID', day: 'Day', from: 'From', to: 'To', breaks: 'Breaks',
    cost_center: 'Cost Center', night: 'Night', sunday_holiday: 'Sun/Holiday', sick: 'Sick',
    vacation: 'Vacation/Training', remark: 'Remark', total_days: 'Total Days',
    total_hours: 'Approx. Hours', sick_days: 'Sick Days', vacation_days: 'Vacation Days',
    name: 'Name', email: 'Email', role: 'Role', actions: 'Actions', edit: 'Edit', delete: 'Delete',
    save: 'Save', cancel: 'Cancel', add_user: 'Add User', success_login: 'Logged in successfully',
    error_login: 'Invalid credentials', success_upload: 'File uploaded successfully',
    error_upload: 'Error reading file', success_save: 'Saved successfully', success_pdf: 'PDF generated',
    confirm_delete: 'Are you sure you want to delete this user?',
    role_admin: 'Admin', role_employee: 'Employee', role_developer: 'Developer',
    drop_file: 'Click or drag Excel file here (.xlsx / .xls)',
    gsheet_hint: 'Make sure the Google Sheet is shared as "Anyone with the link can view"',
    clear_data: 'Clear All Attendance Data', confirm_clear: 'Delete all attendance records?',
    all_employees: 'All Employees', total_records: 'Total Records', admin_panel: 'Admin Panel',
    developer_tools: 'Developer Tools', change_pass: 'Change Password', dev_account: 'Account',
    current_pass: 'Current Password', new_pass: 'New Password', confirm_pass: 'Confirm Password',
    update_pass: 'Update Password', no_users: 'No users loaded. Please upload users.xlsx first.',
    no_attendance: 'No attendance data. Please upload an attendance file.',
    yes: 'Yes', no: 'No', filter_by_emp: 'Filter by Employee', all: 'All',
    logged_in_as: 'Logged in as', builtin_account: 'Built-in account',
    pass_blank_keep: 'Leave blank to keep the current password',
    err_lib_xlsx: 'Excel library failed to load. Check your internet connection.',
    err_lib_pdf: 'PDF library failed to load. Check your internet connection.',
    err_permission: 'You do not have permission for this action',
    err_id_name: 'ID and Name are required', err_pass_required: 'Password is required for a new user',
    err_pass_mismatch: 'Passwords do not match', err_pass_short: 'Password must be at least {n} characters',
    err_dup_user: 'A user with the same ID or email already exists',
    err_locked: 'Too many failed attempts. Try again in {n} seconds',
    err_file_type: 'Please choose an Excel file (.xlsx / .xls)',
    err_no_rows: 'No valid rows found in the file', err_missing_cols: 'Missing required columns: ',
    err_logo: 'Please choose an image smaller than 2 MB',
    err_storage: 'Could not save data in this browser (storage full or disabled)',
    err_gsheet: 'Cannot fetch the sheet. Make sure it is shared publicly.',
    err_no_users_device: 'No users are loaded on this device. Ask the admin to upload users.xlsx on this device, or to publish it on the server.',
    sum_users: 'Users: {a} added, {u} updated, {r} removed, {s} skipped',
    sum_att: 'Attendance: {a} added, {u} updated, {s} skipped'
  },
  ar: {
    login_title: 'تسجيل الدخول', email_or_id: 'البريد الإلكتروني أو كود الموظف', password: 'كلمة المرور',
    login_btn: 'دخول', user_type: 'نوع المستخدم', home: 'الرئيسية', logout: 'خروج', menu: 'القائمة',
    nav_dashboard: 'لوحة التحكم', nav_upload: 'رفع البيانات', nav_settings: 'الإعدادات',
    nav_users: 'إدارة المستخدمين', nav_mydata: 'حضوري', nav_alldata: 'كل الحضور',
    welcome: 'مرحباً', upload_users: 'رفع ملف المستخدمين', upload_attendance: 'رفع ملف الحضور',
    or_gsheet: 'أو الصق رابط Google Sheets', load_gsheet: 'تحميل من Google Sheets',
    company_name: 'اسم الشركة', company_logo: 'شعار الشركة', save_settings: 'حفظ الإعدادات',
    reset_logo: 'استخدام الشعار الافتراضي', from_date: 'من', to_date: 'إلى', filter: 'تصفية',
    reset_filter: 'إعادة تعيين', export_pdf: 'تصدير PDF', no_data: 'لا توجد بيانات للفترة المحددة.',
    employee_id: 'كود الموظف', day: 'اليوم', from: 'من', to: 'إلى', breaks: 'الاستراحات',
    cost_center: 'مركز التكلفة', night: 'ليلي', sunday_holiday: 'أحد/عطلة', sick: 'مرض',
    vacation: 'إجازة/تدريب', remark: 'ملاحظات', total_days: 'إجمالي الأيام',
    total_hours: 'ساعات تقريبية', sick_days: 'أيام مرضية', vacation_days: 'أيام إجازة',
    name: 'الاسم', email: 'البريد', role: 'الدور', actions: 'إجراءات', edit: 'تعديل', delete: 'حذف',
    save: 'حفظ', cancel: 'إلغاء', add_user: 'إضافة مستخدم', success_login: 'تم تسجيل الدخول بنجاح',
    error_login: 'بيانات الدخول غير صحيحة', success_upload: 'تم رفع الملف بنجاح',
    error_upload: 'خطأ في قراءة الملف', success_save: 'تم الحفظ بنجاح', success_pdf: 'تم إنشاء ملف PDF',
    confirm_delete: 'هل أنت متأكد من حذف هذا المستخدم؟',
    role_admin: 'مدير', role_employee: 'موظف', role_developer: 'مطور',
    drop_file: 'اضغط أو اسحب ملف Excel هنا (.xlsx / .xls)',
    gsheet_hint: 'تأكد أن الملف مشارك كـ "أي شخص لديه الرابط يمكنه العرض"',
    clear_data: 'مسح كل بيانات الحضور', confirm_clear: 'حذف جميع سجلات الحضور؟',
    all_employees: 'كل الموظفين', total_records: 'إجمالي السجلات', admin_panel: 'لوحة المدير',
    developer_tools: 'أدوات المطور', change_pass: 'تغيير كلمة المرور', dev_account: 'الحساب',
    current_pass: 'كلمة المرور الحالية', new_pass: 'كلمة المرور الجديدة', confirm_pass: 'تأكيد كلمة المرور',
    update_pass: 'تحديث كلمة المرور', no_users: 'لا يوجد مستخدمين. يرجى رفع ملف users.xlsx أولاً.',
    no_attendance: 'لا توجد بيانات حضور. يرجى رفع ملف الحضور.',
    yes: 'نعم', no: 'لا', filter_by_emp: 'تصفية حسب الموظف', all: 'الكل',
    logged_in_as: 'تم الدخول بصفة', builtin_account: 'حساب أساسي',
    pass_blank_keep: 'اتركه فارغاً للإبقاء على كلمة المرور الحالية',
    err_lib_xlsx: 'تعذر تحميل مكتبة Excel. تحقق من اتصال الإنترنت.',
    err_lib_pdf: 'تعذر تحميل مكتبة PDF. تحقق من اتصال الإنترنت.',
    err_permission: 'ليس لديك صلاحية لهذا الإجراء',
    err_id_name: 'الكود والاسم مطلوبان', err_pass_required: 'كلمة المرور مطلوبة للمستخدم الجديد',
    err_pass_mismatch: 'كلمتا المرور غير متطابقتين', err_pass_short: 'يجب ألا تقل كلمة المرور عن {n} أحرف',
    err_dup_user: 'يوجد مستخدم بنفس الكود أو البريد',
    err_locked: 'محاولات خاطئة كثيرة. أعد المحاولة بعد {n} ثانية',
    err_file_type: 'يرجى اختيار ملف Excel (.xlsx / .xls)',
    err_no_rows: 'لم يتم العثور على صفوف صالحة في الملف', err_missing_cols: 'أعمدة مطلوبة مفقودة: ',
    err_logo: 'يرجى اختيار صورة أقل من 2 ميجابايت',
    err_storage: 'تعذر حفظ البيانات في هذا المتصفح (المساحة ممتلئة أو معطلة)',
    err_gsheet: 'تعذر جلب الملف. تأكد أنه مشارك للعامة.',
    err_no_users_device: 'لا توجد بيانات مستخدمين على هذا الجهاز. اطلب من المدير رفع users.xlsx على هذا الجهاز أو نشره على الخادم.',
    sum_users: 'المستخدمون: {a} مضاف، {u} محدّث، {r} محذوف، {s} متجاهل',
    sum_att: 'الحضور: {a} مضاف، {u} محدّث، {s} متجاهل'
  },
  de: {
    login_title: 'Anmelden', email_or_id: 'E-Mail oder Mitarbeiter-ID', password: 'Passwort',
    login_btn: 'Anmelden', user_type: 'Benutzertyp', home: 'Startseite', logout: 'Abmelden', menu: 'Menü',
    nav_dashboard: 'Dashboard', nav_upload: 'Daten hochladen', nav_settings: 'Einstellungen',
    nav_users: 'Benutzer verwalten', nav_mydata: 'Meine Anwesenheit', nav_alldata: 'Alle Anwesenheiten',
    welcome: 'Willkommen', upload_users: 'Benutzerdatei hochladen', upload_attendance: 'Anwesenheitsdatei hochladen',
    or_gsheet: 'Oder Google Sheets URL einfügen', load_gsheet: 'Von Google Sheets laden',
    company_name: 'Firmenname', company_logo: 'Firmenlogo', save_settings: 'Einstellungen speichern',
    reset_logo: 'Standardlogo verwenden', from_date: 'Von', to_date: 'Bis', filter: 'Filtern',
    reset_filter: 'Zurücksetzen', export_pdf: 'PDF exportieren',
    no_data: 'Keine Daten für den ausgewählten Zeitraum gefunden.',
    employee_id: 'Mitarbeiter-ID', day: 'Tag', from: 'Von', to: 'Bis', breaks: 'Pausen',
    cost_center: 'Kostenstelle', night: 'Nacht', sunday_holiday: 'So./Feiertag', sick: 'Krank',
    vacation: 'Urlaub/Fortbildung', remark: 'Bemerkung', total_days: 'Gesamttage',
    total_hours: 'Ca. Stunden', sick_days: 'Krankheitstage', vacation_days: 'Urlaubstage',
    name: 'Name', email: 'E-Mail', role: 'Rolle', actions: 'Aktionen', edit: 'Bearbeiten', delete: 'Löschen',
    save: 'Speichern', cancel: 'Abbrechen', add_user: 'Benutzer hinzufügen',
    success_login: 'Erfolgreich angemeldet', error_login: 'Ungültige Anmeldedaten',
    success_upload: 'Datei erfolgreich hochgeladen', error_upload: 'Fehler beim Lesen der Datei',
    success_save: 'Erfolgreich gespeichert', success_pdf: 'PDF erstellt',
    confirm_delete: 'Möchten Sie diesen Benutzer wirklich löschen?',
    role_admin: 'Admin', role_employee: 'Mitarbeiter', role_developer: 'Entwickler',
    drop_file: 'Klicken oder Excel-Datei hierher ziehen (.xlsx / .xls)',
    gsheet_hint: 'Stellen Sie sicher, dass das Sheet als "Jeder mit dem Link kann ansehen" freigegeben ist',
    clear_data: 'Alle Anwesenheitsdaten löschen', confirm_clear: 'Alle Anwesenheitsdatensätze löschen?',
    all_employees: 'Alle Mitarbeiter', total_records: 'Gesamteinträge', admin_panel: 'Admin-Bereich',
    developer_tools: 'Entwickler-Tools', change_pass: 'Passwort ändern', dev_account: 'Konto',
    current_pass: 'Aktuelles Passwort', new_pass: 'Neues Passwort', confirm_pass: 'Passwort bestätigen',
    update_pass: 'Passwort aktualisieren', no_users: 'Keine Benutzer geladen. Bitte zuerst users.xlsx hochladen.',
    no_attendance: 'Keine Anwesenheitsdaten. Bitte eine Anwesenheitsdatei hochladen.',
    yes: 'Ja', no: 'Nein', filter_by_emp: 'Nach Mitarbeiter filtern', all: 'Alle',
    logged_in_as: 'Angemeldet als', builtin_account: 'Systemkonto',
    pass_blank_keep: 'Leer lassen, um das aktuelle Passwort zu behalten',
    err_lib_xlsx: 'Excel-Bibliothek konnte nicht geladen werden. Internetverbindung prüfen.',
    err_lib_pdf: 'PDF-Bibliothek konnte nicht geladen werden. Internetverbindung prüfen.',
    err_permission: 'Keine Berechtigung für diese Aktion',
    err_id_name: 'ID und Name sind erforderlich', err_pass_required: 'Für neue Benutzer ist ein Passwort erforderlich',
    err_pass_mismatch: 'Passwörter stimmen nicht überein', err_pass_short: 'Das Passwort muss mindestens {n} Zeichen haben',
    err_dup_user: 'Ein Benutzer mit gleicher ID oder E-Mail existiert bereits',
    err_locked: 'Zu viele Fehlversuche. Erneut versuchen in {n} Sekunden',
    err_file_type: 'Bitte eine Excel-Datei wählen (.xlsx / .xls)',
    err_no_rows: 'Keine gültigen Zeilen in der Datei gefunden', err_missing_cols: 'Fehlende Pflichtspalten: ',
    err_logo: 'Bitte ein Bild unter 2 MB wählen',
    err_storage: 'Daten konnten in diesem Browser nicht gespeichert werden (Speicher voll oder deaktiviert)',
    err_gsheet: 'Tabelle konnte nicht geladen werden. Sie muss öffentlich freigegeben sein.',
    err_no_users_device: 'Auf diesem Gerät sind keine Benutzer geladen. Der Admin muss users.xlsx auf diesem Gerät hochladen oder auf dem Server veröffentlichen.',
    sum_users: 'Benutzer: {a} hinzugefügt, {u} aktualisiert, {r} entfernt, {s} übersprungen',
    sum_att: 'Anwesenheit: {a} hinzugefügt, {u} aktualisiert, {s} übersprungen'
  }
};

function t(key, vars, lang) {
  const l = lang || APP.lang;
  let s = (i18n[l] && i18n[l][key]) || i18n.en[key] || key;
  if (vars) for (const k in vars) s = s.replace('{' + k + '}', vars[k]);
  return s;
}
const tEn = (key, vars) => t(key, vars, 'en');   // PDF export is always English (jsPDF has no Arabic font)

function applyLanguage() {
  document.documentElement.lang = APP.lang;
  document.documentElement.dir = APP.lang === 'ar' ? 'rtl' : 'ltr';
  document.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = t(el.getAttribute('data-i18n')); });
  document.querySelectorAll('.lang-btn').forEach(btn => btn.classList.toggle('active', btn.dataset.lang === APP.lang));
  const menuBtn = document.getElementById('menu-btn');
  if (menuBtn) menuBtn.title = t('menu');
  updateBranding();
  if (APP.currentUser) { renderSidebar(); renderView(); }   // re-render so the open page changes language too
}

// ===================== Storage =====================
function saveUsers() { if (!store.setJSON('att_users', APP.users)) showToast(t('err_storage'), 'error'); }
function saveAttendance() { if (!store.setJSON('att_attendance', APP.attendance)) showToast(t('err_storage'), 'error'); }

function isBuiltin(id, email) {
  return BUILTIN.some(b => norm(b.id) === norm(id) || (email && norm(b.email) === norm(email)));
}

function normRole(v) {
  const r = norm(v);
  if (['admin', 'administrator', 'مدير', 'adm'].includes(r)) return 'admin';
  if (['developer', 'dev', 'مطور', 'entwickler'].includes(r)) return 'developer';
  return 'employee';   // unknown / empty roles always fall back to the least-privileged role
}

// Users exist ONLY if they came from the uploaded Excel file (or were added by the developer/admin
// in "Manage Users"). Nothing is hard-coded except the built-in admin and developer accounts.
// Old data saved by earlier versions (plain-text users such as test accounts) is discarded once.
const DATA_VERSION = '2';
function loadUsers() {
  if (store.get('att_data_v') !== DATA_VERSION) {
    store.remove('att_users');
    store.remove('att_users_fp');
    store.set('att_data_v', DATA_VERSION);
  }
  let list = store.getJSON('att_users', []);
  if (!Array.isArray(list)) list = [];
  let dirty = false;
  const seen = new Set();
  APP.users = [];
  list.forEach(u => {
    if (!u || typeof u !== 'object') { dirty = true; return; }
    const o = {
      'Employee ID': String(u['Employee ID'] || '').trim(),
      Name: String(u.Name || '').trim(),
      Email: String(u.Email || '').trim(),
      Role: normRole(u.Role),
      Salt: u.Salt || '',
      PasswordHash: u.PasswordHash || ''
    };
    if (u.Src) o.Src = u.Src;
    if (o.Src === 'file' && !CONFIG.usersFileUrl) { dirty = true; return; }   // leftover from a shared file that is no longer configured
    const key = norm(o['Employee ID']);
    if (!key || !o.PasswordHash || isBuiltin(o['Employee ID'], o.Email) || seen.has(key)) { dirty = true; return; }
    seen.add(key);
    APP.users.push(o);
  });
  if (dirty) saveUsers();
}

function loadAttendance() {
  const list = store.getJSON('att_attendance', []);
  APP.attendance = Array.isArray(list) ? list.filter(r => r && typeof r === 'object') : [];
}

function loadBuiltinOverrides() {
  const o = store.getJSON('att_builtin', {});
  APP.builtinOverrides = (o && typeof o === 'object') ? o : {};
}

function saveSettings() {
  const ok1 = store.set('att_company', APP.settings.companyName);
  let ok2 = true;
  if (APP.settings.logo) ok2 = store.set('att_logo', APP.settings.logo); else store.remove('att_logo');
  updateBranding();
  return ok1 && ok2;
}

function currentLogo() { return APP.settings.logo || (window.ASSETS && window.ASSETS.defaultLogo) || ''; }

function updateBranding() {
  const name = APP.settings.companyName || 'Attendance System';
  const set = (id, fn) => { const el = document.getElementById(id); if (el) fn(el); };
  set('company-title', el => { el.textContent = name; });
  set('header-company', el => { el.textContent = name; });
  document.title = name + ' | Attendance';

  const logo = currentLogo();
  ['login-logo', 'header-logo'].forEach(id => set(id, el => {
    if (logo) { el.src = logo; el.style.display = 'inline-block'; } else { el.style.display = 'none'; }
  }));
  if (logo) {
    const im = new Image();
    im.onload = () => { APP.logoDims = { w: im.naturalWidth, h: im.naturalHeight }; };
    im.src = logo;
  }
  document.querySelectorAll('[data-asset="intelsoft"]').forEach(img => {
    if (window.ASSETS && window.ASSETS.intelsoft) img.src = window.ASSETS.intelsoft;
  });
}

// ===================== Toast =====================
let toastTimer = null;
function showToast(msg, type = '') {
  const el = document.getElementById('toast');
  if (!el) return;
  el.textContent = msg;
  el.className = 'toast show ' + type;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), 3500);
}

// ===================== Auth =====================
function builtinCred(b) { return APP.builtinOverrides[b.id] || { salt: b.salt, hash: b.hash }; }

function accountPool() {
  const pool = BUILTIN.map(b => {
    const c = builtinCred(b);
    return { id: b.id, name: b.name, email: b.email, role: b.role, salt: c.salt, hash: c.hash, builtin: true };
  });
  APP.users.forEach(u => pool.push({
    id: u['Employee ID'], name: u.Name, email: u.Email, role: u.Role, salt: u.Salt, hash: u.PasswordHash
  }));
  return pool;
}

function sessionProof(acc) { return sha256('sess|' + acc.id + '|' + acc.hash); }
function publicUser(acc) { return { id: acc.id, name: acc.name || acc.id, email: acc.email, role: acc.role }; }
function saveSession(acc) { session.set(JSON.stringify({ id: acc.id, proof: sessionProof(acc) })); }

function authenticate(idOrEmail, password, role) {
  const key = norm(idOrEmail);
  if (!key || !password) return null;
  const ok = accountPool().filter(a =>
    (norm(a.id) === key || (a.email && norm(a.email) === key)) &&
    a.hash && a.hash === hashWith(a.salt, password));
  if (!ok.length) return null;
  return ok.find(a => a.role === role) || ok[0];   // tolerant: wrong role in the dropdown still logs in with the real role
}

function lockRemaining() {
  const l = store.getJSON('att_lock', { n: 0, until: 0 });
  const left = Math.ceil(((l && l.until) || 0) - Date.now()) / 1000;
  return left > 0 ? Math.ceil(left) : 0;
}
function registerFailure() {
  const l = store.getJSON('att_lock', { n: 0, until: 0 }) || { n: 0, until: 0 };
  l.n = (l.n || 0) + 1;
  if (l.n >= CONFIG.maxLoginAttempts) { l.n = 0; l.until = Date.now() + CONFIG.lockoutSeconds * 1000; }
  store.setJSON('att_lock', l);
}

function login(idOrEmail, password, role) {
  const acc = authenticate(idOrEmail, password, role);
  if (!acc) return false;
  store.remove('att_lock');
  APP.currentUser = publicUser(acc);
  saveSession(acc);
  if (acc.role !== role) showToast(`${t('logged_in_as')}: ${t('role_' + acc.role)}`, 'success');
  return true;
}

function logout() {
  APP.currentUser = null;
  APP.view = null;
  window._lastFiltered = null;
  session.clear();
  const sb = document.getElementById('sidebar'); if (sb) { sb.innerHTML = ''; sb.classList.remove('open'); }
  const ui = document.getElementById('user-info'); if (ui) ui.textContent = '';
  const mc = document.getElementById('main-content'); if (mc) mc.innerHTML = '';
  const pw = document.getElementById('login-password'); if (pw) pw.value = '';
  showScreen('login');
}

// Restores the session only if it is still valid for an existing account (not just a client-side flag)
function checkSession() {
  const raw = session.get();
  if (!raw) return false;
  try {
    const s = JSON.parse(raw);
    const acc = accountPool().find(a => a.id === s.id);
    if (!acc || sessionProof(acc) !== s.proof) { session.clear(); return false; }
    APP.currentUser = publicUser(acc);
    showScreen('app');
    goHome();
    return true;
  } catch (e) { session.clear(); return false; }
}

function requireRole(roles) {
  if (APP.currentUser && roles.includes(APP.currentUser.role)) return true;
  showToast(t('err_permission'), 'error');
  return false;
}

// ===================== Screens / navigation =====================
function showScreen(name) {
  document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
  document.getElementById(name === 'login' ? 'login-screen' : 'app-screen').classList.add('active');
}

const STAFF = ['admin', 'developer'];
const VIEWS = {
  dashboard: { roles: STAFF,         label: 'nav_dashboard', render: () => showDashboard() },
  upload:    { roles: STAFF,         label: 'nav_upload',    render: () => showUpload() },
  alldata:   { roles: STAFF,         label: 'nav_alldata',   render: () => showAllData() },
  settings:  { roles: STAFF,         label: 'nav_settings',  render: () => showSettings() },
  users:     { roles: STAFF,         label: 'nav_users',     render: () => showUsers() },
  devtools:  { roles: ['developer'], label: 'developer_tools', render: () => showDevTools() },
  mydata:    { roles: ['employee'],  label: 'nav_mydata',    render: () => showMyData() }
};

function defaultView() { return APP.currentUser.role === 'employee' ? 'mydata' : 'dashboard'; }

function navigate(view) {
  const def = VIEWS[view];
  if (!APP.currentUser || !def || !def.roles.includes(APP.currentUser.role)) {
    showToast(t('err_permission'), 'error');
    return;
  }
  APP.view = view;
  const sb = document.getElementById('sidebar');
  if (sb) {
    sb.querySelectorAll('.nav-item[data-view]').forEach(b => b.classList.toggle('active', b.dataset.view === view));
    sb.classList.remove('open');
  }
  def.render();
}

function renderView() {
  if (!APP.currentUser) return;
  const def = VIEWS[APP.view];
  if (def && def.roles.includes(APP.currentUser.role)) def.render(); else navigate(defaultView());
}

function goHome() {
  if (!APP.currentUser) return;
  renderSidebar();
  navigate(defaultView());
}

function renderSidebar() {
  const sidebar = document.getElementById('sidebar');
  const role = APP.currentUser.role;
  let html = '';
  Object.keys(VIEWS).forEach(v => {
    if (VIEWS[v].roles.includes(role)) {
      html += `<button class="nav-item${APP.view === v ? ' active' : ''}" data-view="${v}">${esc(t(VIEWS[v].label))}</button>`;
    }
  });
  html += `<button class="nav-item nav-logout" id="sidebar-logout">🚪 ${esc(t('logout'))}</button>`;
  sidebar.innerHTML = html;
  sidebar.querySelectorAll('.nav-item[data-view]').forEach(btn => btn.addEventListener('click', () => navigate(btn.dataset.view)));
  document.getElementById('sidebar-logout').addEventListener('click', logout);
  document.getElementById('user-info').textContent = `${APP.currentUser.name} (${t('role_' + APP.currentUser.role)})`;
}

// ===================== Excel normalisation =====================
const ATT_COLS = {
  id: 'Employee ID', day: 'Tag (Day)', from: 'von (from)', to: 'bis (to)', breaks: 'Pausen (Breaks)',
  cc: 'Haupt.-KST (Main Cost Center)', night: 'Nacht (Night)', hol: 'Sonn-/Feiertag (Sunday/Public Holiday)',
  sick: 'Krank (Sick)', vac: 'Urlaub/Fortbildung (Vacation/Training)', remark: 'Bemerkung (Remark)'
};
const ATT_MATCHERS = [
  ['id',     /^(employeeid|empid|employeecode|mitarbeiterid|personalnummer|id|code)/],
  ['day',    /^(tag|day|date|datum)/],
  ['from',   /^(von|from|start|beginn)/],
  ['to',     /^(bis|to|end|ende)/],
  ['breaks', /^(pausen|pause|breaks?)/],
  ['cc',     /^(hauptkst|kst|maincostcenter|costcenter|kostenstelle)/],
  ['night',  /^(nacht|night)/],
  ['hol',    /^(sonn|sunday|holiday|feiertag)/],
  ['sick',   /^(krank|sick)/],
  ['vac',    /^(urlaub|vacation|training|fortbildung)/],
  ['remark', /^(bemerkung|remark|note|comment)/]
];
const USER_MATCHERS = [
  ['id',       /^(employeeid|empid|employeecode|id|code)/],
  ['name',     /^(fullname|employeename|name)/],
  ['email',    /^(email|mail)/],
  ['password', /^(password|passwort|pass|pwd)/],
  ['role',     /^(role|rolle|usertype|type)/]
];
const headerKey = h => String(h === null || h === undefined ? '' : h).toLowerCase().replace(/[^a-z0-9]/g, '');

function mapHeaders(row, matchers) {
  const map = {};
  Object.keys(row).forEach(h => {
    const k = headerKey(h);
    if (!k) return;
    for (const [name, re] of matchers) {
      if (!map[name] && re.test(k)) { map[name] = h; break; }
    }
  });
  return map;
}

function normDate(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return isNaN(v) ? '' : `${v.getFullYear()}-${pad2(v.getMonth() + 1)}-${pad2(v.getDate())}`;
  if (typeof v === 'number') {
    if (v >= 20000 && typeof XLSX !== 'undefined' && XLSX.SSF) {
      const d = XLSX.SSF.parse_date_code(v);
      if (d) return `${d.y}-${pad2(d.m)}-${pad2(d.d)}`;
    }
    return String(v);
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/);          // day-first (dd.mm.yyyy / dd/mm/yyyy)
  if (m) return `${m[3]}-${pad2(m[2])}-${pad2(m[1])}`;
  m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2})$/);
  if (m) return `20${m[3]}-${pad2(m[2])}-${pad2(m[1])}`;
  return s;
}
function validDate(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (!m) return false;
  const d = new Date(+m[1], +m[2] - 1, +m[3]);
  return d.getFullYear() === +m[1] && d.getMonth() === +m[2] - 1 && d.getDate() === +m[3];
}

function normTime(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return isNaN(v) ? '' : `${pad2(v.getHours())}:${pad2(v.getMinutes())}`;
  if (typeof v === 'number') {
    if (Number.isInteger(v) && v >= 1 && v <= 24) return `${pad2(v % 24)}:00`;   // "8" -> 08:00
    const mins = Math.round((v - Math.floor(v)) * 1440);                         // Excel time fraction
    return `${pad2(Math.floor(mins / 60) % 24)}:${pad2(mins % 60)}`;
  }
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})[:.](\d{2})(?::\d{2})?\s*(am|pm)?$/i);
  if (m) {
    let h = +m[1]; const ap = (m[3] || '').toLowerCase();
    if (ap === 'pm' && h < 12) h += 12;
    if (ap === 'am' && h === 12) h = 0;
    return `${pad2(h)}:${m[2]}`;
  }
  return s;
}
const parseHM = s => { const m = /^(\d{1,2}):(\d{2})/.exec(String(s || '')); return m ? (+m[1]) * 60 + (+m[2]) : null; };

// Breaks -> hours. Understands "0.5h", "30min", "0:30", "45" (minutes) and "0.5" (hours)
function parseBreakHours(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v <= 3 ? v : v / 60;
  const s = String(v).trim().toLowerCase().replace(',', '.');
  let m = s.match(/^(\d{1,2}):(\d{2})$/);
  if (m) return +m[1] + (+m[2]) / 60;
  m = s.match(/(\d+(?:\.\d+)?)\s*(min|minute|minuten|m\b)/);
  if (m) return parseFloat(m[1]) / 60;
  m = s.match(/(\d+(?:\.\d+)?)\s*(h|hr|std|stunde|stunden)?/);
  if (m) { const n = parseFloat(m[1]); return m[2] ? n : (n <= 3 ? n : n / 60); }
  return 0;
}

function calcHours(from, to, breaks) {
  const a = parseHM(from), b = parseHM(to);
  if (a === null || b === null) return 0;
  let mins = b - a;
  if (mins < 0) mins += 24 * 60;                 // overnight shift
  return Math.max(0, (mins - parseBreakHours(breaks) * 60) / 60);
}

const isYes = v => v === true || v === 1 || ['yes', 'y', 'ja', 'j', 'true', '1', 'x', 'نعم', '✓', '✔'].includes(norm(v));
const yn = v => (isYes(v) ? 'Yes' : 'No');

function normalizeAttendanceRows(rows) {
  const out = { records: [], skipped: 0 };
  if (!rows.length) return out;
  const map = mapHeaders(rows[0], ATT_MATCHERS);
  const missing = ['id', 'day'].filter(k => !map[k]).map(k => ATT_COLS[k]);
  if (missing.length) throw new Error(t('err_missing_cols') + missing.join(', '));
  const get = (r, k) => (map[k] !== undefined ? r[map[k]] : '');

  rows.forEach(r => {
    const blank = Object.values(r).every(v => v === '' || v === null || v === undefined);
    if (blank) return;
    const id = String(get(r, 'id') === null ? '' : get(r, 'id')).trim();
    const day = normDate(get(r, 'day'));
    if (!id || !validDate(day)) { out.skipped++; return; }
    out.records.push({
      [ATT_COLS.id]: id,
      [ATT_COLS.day]: day,
      [ATT_COLS.from]: normTime(get(r, 'from')),
      [ATT_COLS.to]: normTime(get(r, 'to')),
      [ATT_COLS.breaks]: String(get(r, 'breaks') === null ? '' : get(r, 'breaks')).trim(),
      [ATT_COLS.cc]: String(get(r, 'cc') === null ? '' : get(r, 'cc')).trim(),
      [ATT_COLS.night]: yn(get(r, 'night')),
      [ATT_COLS.hol]: yn(get(r, 'hol')),
      [ATT_COLS.sick]: yn(get(r, 'sick')),
      [ATT_COLS.vac]: yn(get(r, 'vac')),
      [ATT_COLS.remark]: String(get(r, 'remark') === null ? '' : get(r, 'remark')).trim()
    });
  });
  return out;
}

const attKey = r => `${norm(r[ATT_COLS.id])}|${r[ATT_COLS.day]}|${r[ATT_COLS.from]}`;

// Upsert: a corrected row for the same employee/day/start-time replaces the old one
function mergeAttendance(records) {
  const index = new Map();
  APP.attendance.forEach((r, i) => index.set(attKey(r), i));
  let added = 0, updated = 0;
  records.forEach(rec => {
    const k = attKey(rec);
    if (index.has(k)) { APP.attendance[index.get(k)] = rec; updated++; }
    else { index.set(k, APP.attendance.length); APP.attendance.push(rec); added++; }
  });
  APP.attendance.sort((a, b) =>
    (a[ATT_COLS.day] + a[ATT_COLS.from]).localeCompare(b[ATT_COLS.day] + b[ATT_COLS.from]) ||
    norm(a[ATT_COLS.id]).localeCompare(norm(b[ATT_COLS.id])));
  return { added, updated };
}

function importAttendanceRows(rows) {
  const { records, skipped } = normalizeAttendanceRows(rows);
  if (!records.length) throw new Error(t('err_no_rows'));
  const { added, updated } = mergeAttendance(records);
  return { added, updated, skipped };
}

// The uploaded file is the single source of truth for employees: employees that are not in the file are removed.
// Admin/developer accounts (never imported by an admin) are untouched.
function replaceEmployees(ids) {
  const before = APP.users.length;
  APP.users = APP.users.filter(u => u.Role !== 'employee' || ids.has(norm(u['Employee ID'])));
  return before - APP.users.length;
}

function importUsersRows(rows, allowedRoles, src) {
  if (!rows.length) throw new Error(t('err_no_rows'));
  const map = mapHeaders(rows[0], USER_MATCHERS);
  const missing = ['id', 'password'].filter(k => !map[k]).map(k => k === 'id' ? 'Employee ID' : 'Password');
  if (missing.length) throw new Error(t('err_missing_cols') + missing.join(', '));
  const get = (r, k) => (map[k] !== undefined && r[map[k]] !== null && r[map[k]] !== undefined ? String(r[map[k]]).trim() : '');

  let added = 0, updated = 0, skipped = 0;
  const ids = new Set();
  rows.forEach(r => {
    const id = get(r, 'id'), email = get(r, 'email'), pass = get(r, 'password');
    if (!id) { if (Object.values(r).some(v => String(v).trim() !== '')) skipped++; return; }
    const role = normRole(get(r, 'role'));
    if (isBuiltin(id, email) || !allowedRoles.includes(role)) { skipped++; return; }
    ids.add(norm(id));

    const idx = APP.users.findIndex(u =>
      norm(u['Employee ID']) === norm(id) || (email && u.Email && norm(u.Email) === norm(email)));
    if (idx >= 0) {
      const cur = APP.users[idx];
      if (!allowedRoles.includes(cur.Role)) { skipped++; return; }   // an admin cannot overwrite a developer/admin account
      cur['Employee ID'] = id; cur.Name = get(r, 'name') || cur.Name; cur.Email = email || cur.Email; cur.Role = role;
      if (pass) { const c = makeCredential(pass); cur.Salt = c.salt; cur.PasswordHash = c.hash; }
      if (src) cur.Src = src;
      updated++;
    } else {
      if (!pass) { skipped++; return; }
      const c = makeCredential(pass);
      const nu = { 'Employee ID': id, Name: get(r, 'name') || id, Email: email, Role: role, Salt: c.salt, PasswordHash: c.hash };
      if (src) nu.Src = src;
      APP.users.push(nu);
      added++;
    }
  });
  if (!added && !updated) throw new Error(t('err_no_rows'));
  return { added, updated, skipped, ids };
}

// ===================== File reading =====================
function readWorkbookFile(file) {
  return new Promise((resolve, reject) => {
    if (typeof XLSX === 'undefined') return reject(new Error(t('err_lib_xlsx')));
    if (!/\.(xlsx|xls|csv)$/i.test(file.name || '')) return reject(new Error(t('err_file_type')));
    const reader = new FileReader();
    reader.onload = e => { try { resolve(XLSX.read(e.target.result, { type: 'array' })); } catch (err) { reject(err); } };
    reader.onerror = () => reject(new Error(t('error_upload')));
    reader.readAsArrayBuffer(file);
  });
}
function workbookRows(wb, opts) {
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], Object.assign({ defval: '' }, opts));
    if (rows.length) return rows;      // first non-empty sheet
  }
  return [];
}

async function handleUsersFile(files) {
  if (!requireRole(STAFF)) return;
  const file = files && files[0];
  if (!file) return;
  try {
    const wb = await readWorkbookFile(file);
    const allowed = APP.currentUser.role === 'developer' ? ['employee', 'admin', 'developer'] : ['employee'];
    const res = importUsersRows(workbookRows(wb, { raw: false }), allowed);
    res.removed = replaceEmployees(res.ids);
    saveUsers();
    showToast(t('sum_users', { a: res.added, u: res.updated, s: res.skipped, r: res.removed }), 'success');
  } catch (err) {
    console.error('Users upload error:', err);
    showToast(t('error_upload') + ': ' + err.message, 'error');
  }
}

async function handleAttendanceFiles(files) {
  if (!requireRole(STAFF)) return;
  const list = Array.from(files || []);
  if (!list.length) return;
  const total = { added: 0, updated: 0, skipped: 0 };
  let okFiles = 0;
  for (const file of list) {                    // each file is processed on its own: one bad file does not block the rest
    try {
      const wb = await readWorkbookFile(file);
      const r = importAttendanceRows(workbookRows(wb, {}));
      total.added += r.added; total.updated += r.updated; total.skipped += r.skipped; okFiles++;
    } catch (err) {
      console.error('Attendance upload error (' + file.name + '):', err);
      showToast(`${file.name}: ${err.message}`, 'error');
    }
  }
  if (okFiles) {
    saveAttendance();
    showToast(t('sum_att', { a: total.added, u: total.updated, s: total.skipped }), 'success');
  }
}

function sheetCsvUrls(url) {
  const idm = url.match(/\/d\/([a-zA-Z0-9-_]+)/) || url.match(/[?&]id=([a-zA-Z0-9-_]+)/);
  if (!idm) throw new Error('Invalid URL');
  const gid = (url.match(/[#?&]gid=(\d+)/) || [])[1];
  const g = gid ? '&gid=' + gid : '';
  return [
    `https://docs.google.com/spreadsheets/d/${idm[1]}/gviz/tq?tqx=out:csv${g}`,
    `https://docs.google.com/spreadsheets/d/${idm[1]}/export?format=csv${g}`
  ];
}
async function fetchSheetRows(url, rawValues) {
  if (typeof XLSX === 'undefined') throw new Error(t('err_lib_xlsx'));
  let text = null, lastErr = null;
  for (const u of sheetCsvUrls(url)) {
    try {
      const resp = await fetch(u);
      if (resp.ok) { text = await resp.text(); break; }
      lastErr = new Error('HTTP ' + resp.status);
    } catch (e) { lastErr = e; }
  }
  if (text === null) { console.error(lastErr); throw new Error(t('err_gsheet')); }
  return workbookRows(XLSX.read(text, { type: 'string' }), { raw: rawValues });
}

async function loadGoogleSheet(url, type) {
  if (!requireRole(STAFF)) return;
  try {
    if (type === 'users') {
      const allowed = APP.currentUser.role === 'developer' ? ['employee', 'admin', 'developer'] : ['employee'];
      const res = importUsersRows(await fetchSheetRows(url, false), allowed);
      res.removed = replaceEmployees(res.ids);
      saveUsers();
      showToast(t('sum_users', { a: res.added, u: res.updated, s: res.skipped, r: res.removed }), 'success');
    } else {
      const res = importAttendanceRows(await fetchSheetRows(url, true));
      saveAttendance();
      showToast(t('sum_att', { a: res.added, u: res.updated, s: res.skipped }), 'success');
    }
  } catch (err) {
    console.error(err);
    showToast(t('error_upload') + ': ' + err.message, 'error');
  }
}

// Optional shared data (see CONFIG). Runs on every page load.
function fingerprint(buf) {
  const b = new Uint8Array(buf);
  let h = 2166136261;
  for (let i = 0; i < b.length; i++) { h ^= b[i]; h = Math.imul(h, 16777619) >>> 0; }
  return b.length + ':' + h;
}
const sharedDataEnabled = () => !!(CONFIG.usersSheetUrl || CONFIG.attendanceSheetUrl ||
  ((CONFIG.usersFileUrl || (CONFIG.attendanceFileUrls || []).length) && location.protocol !== 'file:'));

async function fetchBuffer(url) {
  const resp = await fetch(url, { cache: 'no-store' });
  if (!resp.ok) throw new Error('HTTP ' + resp.status + ' for ' + url);
  return resp.arrayBuffer();
}

// The users file is re-imported only when its content changed, so manual edits made in
// "Manage Users" are kept until the file is replaced. Employees that came from the file and
// were removed from it are removed here too.
function syncUsersFromBuffer(buf) {
  const fp = fingerprint(buf);
  if (store.get('att_users_fp') === fp) return;
  const rows = workbookRows(XLSX.read(buf, { type: 'array' }), { raw: false });
  const res = importUsersRows(rows, ['employee'], 'file');
  APP.users = APP.users.filter(u => u.Src !== 'file' || res.ids.has(norm(u['Employee ID'])));
  saveUsers();
  store.set('att_users_fp', fp);
}

async function autoLoadSharedData() {
  if (!sharedDataEnabled()) return;
  try {
    if (CONFIG.usersSheetUrl) {
      importUsersRows(await fetchSheetRows(CONFIG.usersSheetUrl, false), ['employee']); saveUsers();
    } else if (CONFIG.usersFileUrl && location.protocol !== 'file:') {
      if (typeof XLSX === 'undefined') throw new Error(t('err_lib_xlsx'));
      syncUsersFromBuffer(await fetchBuffer(CONFIG.usersFileUrl));
    }
  } catch (e) { console.warn('Shared users not loaded:', e.message); }
  try {
    if (CONFIG.attendanceSheetUrl) { importAttendanceRows(await fetchSheetRows(CONFIG.attendanceSheetUrl, true)); saveAttendance(); }
    if (location.protocol !== 'file:' && typeof XLSX !== 'undefined') {
      for (const u of CONFIG.attendanceFileUrls || []) {
        const buf = await fetchBuffer(u);
        const fp = fingerprint(buf), key = 'att_fp_' + u;
        if (store.get(key) === fp) continue;
        importAttendanceRows(workbookRows(XLSX.read(buf, { type: 'array' }), {}));
        saveAttendance(); store.set(key, fp);
      }
    }
  } catch (e) { console.warn('Shared attendance not loaded:', e.message); }
}

// ===================== Views =====================
function showDashboard() {
  const content = document.getElementById('main-content');
  const employees = APP.users.filter(u => u.Role === 'employee').length;
  const uniqueEmps = new Set(APP.attendance.map(r => norm(r[ATT_COLS.id]))).size;
  content.innerHTML = `
    <div class="card">
      <h2>${esc(t('welcome'))}, ${esc(APP.currentUser.name)}!</h2>
      <p style="color:var(--text-muted);margin-bottom:20px;">${esc(t('admin_panel'))}</p>
      <div class="stats-grid">
        <div class="stat-card"><div class="value">${employees}</div><div class="label">${esc(t('all_employees'))}</div></div>
        <div class="stat-card"><div class="value">${APP.attendance.length}</div><div class="label">${esc(t('total_records'))}</div></div>
        <div class="stat-card"><div class="value">${uniqueEmps}</div><div class="label">${esc(t('employee_id'))}</div></div>
      </div>
      ${employees === 0 ? `<div class="empty-state"><p>${esc(t('no_users'))}</p></div>` : ''}
      ${APP.attendance.length === 0 ? `<div class="empty-state"><p>${esc(t('no_attendance'))}</p></div>` : ''}
    </div>`;
}

function showUpload() {
  const content = document.getElementById('main-content');
  content.innerHTML = `
    <div class="card">
      <h2>${esc(t('upload_users'))}</h2>
      <div class="upload-zone" id="users-zone">
        <p>${esc(t('drop_file'))}</p>
        <input type="file" id="users-file" accept=".xlsx,.xls,.csv">
      </div>
      <div style="margin-top:16px;">
        <label>${esc(t('or_gsheet'))}</label>
        <div class="form-row" style="margin-top:8px;">
          <input type="url" id="users-gsheet" placeholder="https://docs.google.com/spreadsheets/d/...">
          <button class="btn btn-primary btn-sm" id="load-users-gsheet">${esc(t('load_gsheet'))}</button>
        </div>
        <p class="hint">${esc(t('gsheet_hint'))}</p>
      </div>
    </div>

    <div class="card">
      <h2>${esc(t('upload_attendance'))}</h2>
      <div class="upload-zone" id="att-zone">
        <p>${esc(t('drop_file'))}</p>
        <input type="file" id="att-file" accept=".xlsx,.xls,.csv" multiple>
      </div>
      <div style="margin-top:16px;">
        <label>${esc(t('or_gsheet'))}</label>
        <div class="form-row" style="margin-top:8px;">
          <input type="url" id="att-gsheet" placeholder="https://docs.google.com/spreadsheets/d/...">
          <button class="btn btn-primary btn-sm" id="load-att-gsheet">${esc(t('load_gsheet'))}</button>
        </div>
        <p class="hint">${esc(t('gsheet_hint'))}</p>
      </div>
      <div style="margin-top:20px;">
        <button class="btn btn-danger btn-sm" id="clear-att">${esc(t('clear_data'))}</button>
      </div>
    </div>`;

  setupUploadZone('users-zone', 'users-file', handleUsersFile);
  setupUploadZone('att-zone', 'att-file', handleAttendanceFiles);
  document.getElementById('load-users-gsheet').onclick = () => {
    const url = document.getElementById('users-gsheet').value.trim();
    if (url) loadGoogleSheet(url, 'users');
  };
  document.getElementById('load-att-gsheet').onclick = () => {
    const url = document.getElementById('att-gsheet').value.trim();
    if (url) loadGoogleSheet(url, 'attendance');
  };
  document.getElementById('clear-att').onclick = () => {
    if (!requireRole(STAFF)) return;
    if (confirm(t('confirm_clear'))) {
      APP.attendance = [];
      saveAttendance();
      showToast(t('success_save'), 'success');
    }
  };
}

function setupUploadZone(zoneId, inputId, handler) {
  const zone = document.getElementById(zoneId);
  const input = document.getElementById(inputId);
  zone.onclick = () => input.click();
  zone.ondragover = e => { e.preventDefault(); zone.classList.add('dragover'); };
  zone.ondragleave = () => zone.classList.remove('dragover');
  zone.ondrop = e => {
    e.preventDefault();
    zone.classList.remove('dragover');
    if (e.dataTransfer && e.dataTransfer.files.length) handler(e.dataTransfer.files);
  };
  input.onclick = e => e.stopPropagation();
  input.onchange = async () => {
    if (input.files.length) await handler(input.files);
    input.value = '';      // allows choosing the same file again
  };
}

// ----- Settings -----
function readLogoFile(file, cb) {
  if (!file || !/^image\//.test(file.type) || file.size > CONFIG.maxLogoBytes) { showToast(t('err_logo'), 'error'); return; }
  const reader = new FileReader();
  reader.onload = e => {
    const img = new Image();
    img.onload = () => {
      const scale = Math.min(1, 400 / img.width);             // keep localStorage small
      const c = document.createElement('canvas');
      c.width = Math.max(1, Math.round(img.width * scale));
      c.height = Math.max(1, Math.round(img.height * scale));
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      cb(c.toDataURL('image/png'));
    };
    img.onerror = () => showToast(t('err_logo'), 'error');
    img.src = e.target.result;
  };
  reader.onerror = () => showToast(t('err_logo'), 'error');
  reader.readAsDataURL(file);
}

function showSettings() {
  const content = document.getElementById('main-content');
  let pendingLogo = APP.settings.logo;
  const preview = () => {
    const l = pendingLogo || (window.ASSETS && window.ASSETS.defaultLogo) || '';
    return l ? `<img src="${esc(l)}" class="preview-logo" id="logo-preview" alt="">` : '<div id="logo-preview"></div>';
  };
  content.innerHTML = `
    <div class="card">
      <h2>${esc(t('nav_settings'))}</h2>
      <div class="form-group">
        <label>${esc(t('company_name'))}</label>
        <input type="text" id="set-company" value="${esc(APP.settings.companyName || '')}" maxlength="80">
      </div>
      <div class="form-group">
        <label>${esc(t('company_logo'))}</label>
        <input type="file" id="set-logo" accept="image/*">
        <div id="logo-preview-wrap">${preview()}</div>
        <button class="btn btn-outline btn-sm" id="reset-logo" style="margin-top:8px;">${esc(t('reset_logo'))}</button>
      </div>
      <button class="btn btn-primary" id="save-settings" style="width:auto;margin-top:12px;">${esc(t('save_settings'))}</button>
    </div>`;
  const refresh = () => { document.getElementById('logo-preview-wrap').innerHTML = preview(); };

  document.getElementById('set-logo').onchange = e => {
    const file = e.target.files[0];
    if (!file) return;
    readLogoFile(file, data => { pendingLogo = data; refresh(); });
  };
  document.getElementById('reset-logo').onclick = () => { pendingLogo = null; document.getElementById('set-logo').value = ''; refresh(); };
  document.getElementById('save-settings').onclick = () => {
    APP.settings.companyName = document.getElementById('set-company').value.trim() || 'Attendance System';
    APP.settings.logo = pendingLogo;
    if (saveSettings()) showToast(t('success_save'), 'success'); else showToast(t('err_storage'), 'error');
  };
}

// ----- Users (developer only) -----
const isDev = () => APP.currentUser && APP.currentUser.role === 'developer';
// Admin may manage employees only; the developer sees and manages everything
const canManage = u => !!u && (isDev() || u.Role === 'employee');

function showUsers() {
  if (!requireRole(STAFF)) return;
  const content = document.getElementById('main-content');
  const builtinRows = !isDev() ? '' : BUILTIN.map(b => `
    <tr>
      <td>${esc(b.id)}</td><td>${esc(b.name)}</td><td>${esc(b.email)}</td><td>${esc(t('role_' + b.role))}</td>
      <td><span class="badge badge-no">${esc(t('builtin_account'))}</span></td>
    </tr>`).join('');
  const rows = APP.users.map((u, idx) => !canManage(u) ? '' : `
    <tr>
      <td>${esc(u['Employee ID'])}</td><td>${esc(u.Name)}</td><td>${esc(u.Email)}</td><td>${esc(t('role_' + u.Role))}</td>
      <td>
        <button class="btn btn-sm btn-outline" data-act="edit" data-idx="${idx}">${esc(t('edit'))}</button>
        <button class="btn btn-sm btn-danger" data-act="del" data-idx="${idx}">${esc(t('delete'))}</button>
      </td>
    </tr>`).join('');

  content.innerHTML = `
    <div class="card">
      <div class="card-header">
        <h2>${esc(t('nav_users'))}</h2>
        <button class="btn btn-primary btn-sm" id="add-user-btn" style="width:auto;margin-top:0;">${esc(t('add_user'))}</button>
      </div>
      <div class="table-wrapper">
        <table>
          <thead><tr>
            <th>${esc(t('employee_id'))}</th><th>${esc(t('name'))}</th><th>${esc(t('email'))}</th>
            <th>${esc(t('role'))}</th><th>${esc(t('actions'))}</th>
          </tr></thead>
          <tbody id="users-tbody">${builtinRows}${rows}</tbody>
        </table>
      </div>
      ${!APP.users.some(canManage) ? `<div class="empty-state"><p>${esc(t('no_users'))}</p></div>` : ''}
    </div>
    <div id="user-edit-modal" style="display:none;" class="card">
      <h3 id="edit-title">${esc(t('edit'))}</h3>
      <div class="form-row">
        <div class="form-group"><label>${esc(t('employee_id'))}</label><input id="edit-id" autocomplete="off"></div>
        <div class="form-group"><label>${esc(t('name'))}</label><input id="edit-name" autocomplete="off"></div>
        <div class="form-group"><label>${esc(t('email'))}</label><input id="edit-email" autocomplete="off"></div>
        <div class="form-group"><label>${esc(t('password'))}</label>
          <input id="edit-pass" type="password" autocomplete="new-password">
          <small class="hint" id="edit-pass-hint"></small></div>
        <div class="form-group">
          <label>${esc(t('role'))}</label>
          <select id="edit-role">
            <option value="employee">${esc(t('role_employee'))}</option>
            ${isDev() ? `<option value="admin">${esc(t('role_admin'))}</option>
            <option value="developer">${esc(t('role_developer'))}</option>` : ''}
          </select>
        </div>
      </div>
      <button class="btn btn-primary btn-sm" id="save-user-btn" style="width:auto;margin-top:0;">${esc(t('save'))}</button>
      <button class="btn btn-outline btn-sm" id="cancel-user-btn">${esc(t('cancel'))}</button>
    </div>`;

  document.getElementById('add-user-btn').onclick = () => openUserEdit(-1);
  document.getElementById('save-user-btn').onclick = saveUserEdit;
  document.getElementById('cancel-user-btn').onclick = () => { document.getElementById('user-edit-modal').style.display = 'none'; };
  document.getElementById('users-tbody').onclick = e => {
    const btn = e.target.closest('button[data-act]');
    if (!btn) return;
    const idx = Number(btn.dataset.idx);
    if (btn.dataset.act === 'edit') openUserEdit(idx); else deleteUser(idx);
  };
}

let editingUserIdx = -1;
function openUserEdit(idx) {
  if (idx >= 0 && !canManage(APP.users[idx])) return showToast(t('err_permission'), 'error');
  editingUserIdx = idx;
  const u = idx >= 0 ? APP.users[idx] : null;
  document.getElementById('user-edit-modal').style.display = 'block';
  document.getElementById('edit-id').value = u ? u['Employee ID'] : '';
  document.getElementById('edit-name').value = u ? u.Name : '';
  document.getElementById('edit-email').value = u ? u.Email : '';
  document.getElementById('edit-pass').value = '';
  document.getElementById('edit-pass-hint').textContent = u ? t('pass_blank_keep') : '';
  document.getElementById('edit-role').value = u ? u.Role : 'employee';
  document.getElementById('edit-id').focus();
}

function saveUserEdit() {
  if (!requireRole(STAFF)) return;
  if (editingUserIdx >= 0 && !canManage(APP.users[editingUserIdx])) return showToast(t('err_permission'), 'error');
  const id = document.getElementById('edit-id').value.trim();
  const name = document.getElementById('edit-name').value.trim();
  const email = document.getElementById('edit-email').value.trim();
  const pass = document.getElementById('edit-pass').value;
  const role = isDev() ? normRole(document.getElementById('edit-role').value) : 'employee';   // admin can only handle employees
  if (!id || !name) return showToast(t('err_id_name'), 'error');
  const isNew = editingUserIdx < 0;
  if (isNew && !pass) return showToast(t('err_pass_required'), 'error');
  if (pass && pass.length < CONFIG.minPasswordLength) return showToast(t('err_pass_short', { n: CONFIG.minPasswordLength }), 'error');

  const dup = isBuiltin(id, email) || APP.users.some((u, i) => i !== editingUserIdx &&
    (norm(u['Employee ID']) === norm(id) || (email && u.Email && norm(u.Email) === norm(email))));
  if (dup) return showToast(t('err_dup_user'), 'error');

  const obj = isNew ? { Salt: '', PasswordHash: '' } : Object.assign({}, APP.users[editingUserIdx]);
  obj['Employee ID'] = id; obj.Name = name; obj.Email = email; obj.Role = role;
  if (pass) { const c = makeCredential(pass); obj.Salt = c.salt; obj.PasswordHash = c.hash; }
  delete obj.Src;     // a manual change takes the user out of the "owned by the shared file" group
  if (isNew) APP.users.push(obj); else APP.users[editingUserIdx] = obj;
  saveUsers();
  showToast(t('success_save'), 'success');
  showUsers();
}

function deleteUser(idx) {
  if (!requireRole(STAFF)) return;
  if (idx < 0 || idx >= APP.users.length) return;
  if (!canManage(APP.users[idx])) return showToast(t('err_permission'), 'error');
  if (confirm(t('confirm_delete'))) {
    APP.users.splice(idx, 1);
    saveUsers();
    showToast(t('success_save'), 'success');
    showUsers();
  }
}

// ----- Developer tools: change password of a built-in account -----
function showDevTools() {
  const content = document.getElementById('main-content');
  content.innerHTML = `
    <div class="card">
      <h2>${esc(t('developer_tools'))}</h2>
      <h3>${esc(t('change_pass'))}</h3>
      <div class="form-group">
        <label>${esc(t('dev_account'))}</label>
        <select id="dev-account">
          ${BUILTIN.map(b => `<option value="${esc(b.id)}">${esc(b.name)} (${esc(t('role_' + b.role))})</option>`).join('')}
        </select>
      </div>
      <div class="form-group"><label>${esc(t('current_pass'))}</label><input type="password" id="dev-cur-pass" autocomplete="current-password"></div>
      <div class="form-group"><label>${esc(t('new_pass'))}</label><input type="password" id="dev-new-pass" autocomplete="new-password"></div>
      <div class="form-group"><label>${esc(t('confirm_pass'))}</label><input type="password" id="dev-conf-pass" autocomplete="new-password"></div>
      <button class="btn btn-primary" id="dev-update-pass" style="width:auto;">${esc(t('update_pass'))}</button>
    </div>`;

  document.getElementById('dev-update-pass').onclick = () => {
    if (!requireRole(['developer'])) return;
    const b = BUILTIN.find(x => x.id === document.getElementById('dev-account').value);
    const cur = document.getElementById('dev-cur-pass').value;
    const neu = document.getElementById('dev-new-pass').value;
    const conf = document.getElementById('dev-conf-pass').value;
    if (!b) return;
    const cred = builtinCred(b);
    if (hashWith(cred.salt, cur) !== cred.hash) return showToast(t('error_login'), 'error');
    if (neu.length < CONFIG.minPasswordLength) return showToast(t('err_pass_short', { n: CONFIG.minPasswordLength }), 'error');
    if (neu !== conf) return showToast(t('err_pass_mismatch'), 'error');

    APP.builtinOverrides[b.id] = makeCredential(neu);
    if (!store.setJSON('att_builtin', APP.builtinOverrides)) return showToast(t('err_storage'), 'error');
    if (APP.currentUser && APP.currentUser.id === b.id) {
      const acc = accountPool().find(a => a.id === b.id);
      if (acc) saveSession(acc);        // keep the current session valid after changing our own password
    }
    ['dev-cur-pass', 'dev-new-pass', 'dev-conf-pass'].forEach(id => { document.getElementById(id).value = ''; });
    showToast(t('success_save'), 'success');
  };
}

// ----- Attendance views -----
function renderAttendanceTable(records) {
  if (!records.length) return `<div class="empty-state"><p>${esc(t('no_data'))}</p></div>`;

  const hoursOf = r => calcHours(r[ATT_COLS.from], r[ATT_COLS.to], r[ATT_COLS.breaks]);
  const totalHours = records.reduce((s, r) => s + hoursOf(r), 0);
  const sickDays = records.filter(r => isYes(r[ATT_COLS.sick])).length;
  const vacDays = records.filter(r => isYes(r[ATT_COLS.vac])).length;
  const badge = (val, cls) => `<span class="badge ${isYes(val) ? cls : 'badge-no'}">${esc(isYes(val) ? t('yes') : t('no'))}</span>`;

  const rows = records.map(r => `<tr>
      <td>${esc(r[ATT_COLS.id])}</td>
      <td>${esc(r[ATT_COLS.day])}</td>
      <td>${esc(r[ATT_COLS.from])}</td>
      <td>${esc(r[ATT_COLS.to])}</td>
      <td>${esc(r[ATT_COLS.breaks])}</td>
      <td>${esc(r[ATT_COLS.cc])}</td>
      <td>${badge(r[ATT_COLS.night], 'badge-yes')}</td>
      <td>${badge(r[ATT_COLS.hol], 'badge-yes')}</td>
      <td>${badge(r[ATT_COLS.sick], 'badge-sick')}</td>
      <td>${badge(r[ATT_COLS.vac], 'badge-vacation')}</td>
      <td>${esc(r[ATT_COLS.remark])}</td>
    </tr>`).join('');

  return `
    <div class="stats-grid">
      <div class="stat-card"><div class="value">${records.length}</div><div class="label">${esc(t('total_days'))}</div></div>
      <div class="stat-card"><div class="value">${totalHours.toFixed(1)}</div><div class="label">${esc(t('total_hours'))}</div></div>
      <div class="stat-card"><div class="value">${sickDays}</div><div class="label">${esc(t('sick_days'))}</div></div>
      <div class="stat-card"><div class="value">${vacDays}</div><div class="label">${esc(t('vacation_days'))}</div></div>
    </div>
    <div class="table-wrapper">
      <table id="att-table">
        <thead><tr>
          <th>${esc(t('employee_id'))}</th><th>${esc(t('day'))}</th><th>${esc(t('from'))}</th><th>${esc(t('to'))}</th>
          <th>${esc(t('breaks'))}</th><th>${esc(t('cost_center'))}</th><th>${esc(t('night'))}</th>
          <th>${esc(t('sunday_holiday'))}</th><th>${esc(t('sick'))}</th><th>${esc(t('vacation'))}</th><th>${esc(t('remark'))}</th>
        </tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </div>`;
}

function filterRecords(base, emp, from, to) {
  return base.filter(r =>
    (!emp || norm(r[ATT_COLS.id]) === norm(emp)) &&
    (!from || r[ATT_COLS.day] >= from) &&
    (!to || r[ATT_COLS.day] <= to));
}

// Shared by "My Attendance" and "All Attendance"
function mountAttendanceView(title, baseRecords, withEmployeeFilter, isPersonal) {
  const content = document.getElementById('main-content');
  const emps = withEmployeeFilter ? [...new Set(baseRecords.map(r => r[ATT_COLS.id]))].sort() : [];
  content.innerHTML = `
    <div class="card">
      <div class="card-header">
        <h2>${esc(title)}</h2>
        <button class="btn btn-success btn-sm" id="export-pdf-btn">${esc(t('export_pdf'))}</button>
      </div>
      <div class="filters">
        ${withEmployeeFilter ? `<div class="form-group">
          <label>${esc(t('filter_by_emp'))}</label>
          <select id="filter-emp"><option value="">${esc(t('all'))}</option>
            ${emps.map(e => `<option value="${esc(e)}">${esc(e)}</option>`).join('')}</select>
        </div>` : ''}
        <div class="form-group"><label>${esc(t('from_date'))}</label><input type="date" id="filter-from"></div>
        <div class="form-group"><label>${esc(t('to_date'))}</label><input type="date" id="filter-to"></div>
        <button class="btn btn-primary btn-sm" id="apply-filter" style="width:auto;margin-top:0;">${esc(t('filter'))}</button>
        <button class="btn btn-outline btn-sm" id="reset-filter">${esc(t('reset_filter'))}</button>
      </div>
      <div id="att-results"></div>
    </div>`;

  const apply = () => {
    const emp = withEmployeeFilter ? document.getElementById('filter-emp').value : '';
    const filtered = filterRecords(baseRecords, emp, document.getElementById('filter-from').value, document.getElementById('filter-to').value);
    document.getElementById('att-results').innerHTML = renderAttendanceTable(filtered);
    window._lastFiltered = filtered;
  };
  document.getElementById('apply-filter').onclick = apply;
  document.getElementById('reset-filter').onclick = () => {
    document.getElementById('filter-from').value = '';
    document.getElementById('filter-to').value = '';
    if (withEmployeeFilter) document.getElementById('filter-emp').value = '';
    apply();
  };
  ['filter-from', 'filter-to', 'filter-emp'].forEach(id => {
    const el = document.getElementById(id); if (el) el.onchange = apply;
  });
  document.getElementById('export-pdf-btn').onclick = () => exportPDF(window._lastFiltered || baseRecords, isPersonal);
  apply();      // by default show everything (the old "current month" default hid all older data)
}

function showMyData() {
  const myId = norm(APP.currentUser.id);
  mountAttendanceView(t('nav_mydata'), APP.attendance.filter(r => norm(r[ATT_COLS.id]) === myId), false, true);
}
function showAllData() {
  if (!requireRole(STAFF)) return;
  mountAttendanceView(t('nav_alldata'), APP.attendance, true, false);
}

// ===================== PDF export (always English: jsPDF has no Arabic font) =====================
function exportPDF(records, isPersonal) {
  if (!records || !records.length) { showToast(t('no_data'), 'error'); return; }
  if (!window.jspdf || !window.jspdf.jsPDF) { showToast(t('err_lib_pdf'), 'error'); return; }
  const doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  if (typeof doc.autoTable !== 'function') { showToast(t('err_lib_pdf'), 'error'); return; }

  const pageWidth = doc.internal.pageSize.getWidth();
  let y = 15;
  const logo = currentLogo();
  if (logo) {
    try {
      const ratio = APP.logoDims ? APP.logoDims.w / APP.logoDims.h : 2;
      const h = 14;
      doc.addImage(logo, undefined, 10, 8, h * ratio, h);      // format auto-detected, aspect ratio kept
    } catch (e) { console.warn('Logo not added to PDF', e); }
  }

  const ascii = s => /^[\x20-\x7E]*$/.test(s || '');
  const company = ascii(APP.settings.companyName) ? APP.settings.companyName : 'Attendance System';
  doc.setFontSize(16); doc.setFont(undefined, 'bold');
  doc.text(company || 'Attendance System', pageWidth / 2, y, { align: 'center' });
  y += 8;
  doc.setFontSize(12); doc.setFont(undefined, 'normal');
  const who = ascii(APP.currentUser.name) ? `${APP.currentUser.name} (${APP.currentUser.id})` : APP.currentUser.id;
  doc.text(isPersonal ? `${tEn('nav_mydata')} - ${who}` : tEn('nav_alldata'), pageWidth / 2, y, { align: 'center' });
  y += 6;
  doc.setFontSize(9);
  doc.text(`Generated: ${new Date().toLocaleString('en-GB')}`, pageWidth / 2, y, { align: 'center' });
  y += 8;

  const head = [[tEn('employee_id'), tEn('day'), tEn('from'), tEn('to'), tEn('breaks'), tEn('cost_center'),
    tEn('night'), tEn('sunday_holiday'), tEn('sick'), tEn('vacation'), tEn('remark')]];
  const body = records.map(r => [
    r[ATT_COLS.id], r[ATT_COLS.day], r[ATT_COLS.from], r[ATT_COLS.to], r[ATT_COLS.breaks], r[ATT_COLS.cc],
    r[ATT_COLS.night], r[ATT_COLS.hol], r[ATT_COLS.sick], r[ATT_COLS.vac], r[ATT_COLS.remark]
  ].map(v => (v === undefined || v === null) ? '' : String(v)));

  doc.autoTable({
    startY: y, head, body,
    styles: { fontSize: 7, cellPadding: 1.5 },
    headStyles: { fillColor: [37, 99, 235], textColor: 255 },
    alternateRowStyles: { fillColor: [241, 245, 249] },
    margin: { left: 10, right: 10 }
  });

  const totalHours = records.reduce((s, r) => s + calcHours(r[ATT_COLS.from], r[ATT_COLS.to], r[ATT_COLS.breaks]), 0);
  doc.setFontSize(9);
  doc.text(`${tEn('total_days')}: ${records.length}   |   ${tEn('total_hours')}: ${totalHours.toFixed(1)}`, 14, doc.lastAutoTable.finalY + 8);

  const stamp = new Date().toISOString().slice(0, 10);
  const safeId = String(APP.currentUser.id).replace(/[^\w-]/g, '_');
  doc.save(isPersonal ? `attendance_${safeId}_${stamp}.pdf` : `attendance_all_${stamp}.pdf`);
  showToast(t('success_pdf'), 'success');
}

// ===================== Init =====================
function init() {
  document.querySelectorAll('.lang-btn').forEach(btn => btn.addEventListener('click', () => {
    APP.lang = btn.dataset.lang;
    store.set('att_lang', APP.lang);
    applyLanguage();
  }));

  document.getElementById('login-form').addEventListener('submit', async e => {
    e.preventDefault();
    await APP.ready;          // make sure the shared users file has been loaded
    const left = lockRemaining();
    if (left > 0) return showToast(t('err_locked', { n: left }), 'error');
    const id = document.getElementById('login-id').value.trim();
    const pass = document.getElementById('login-password').value;
    const role = document.getElementById('login-role').value;
    if (login(id, pass, role)) {
      showToast(t('success_login'), 'success');
      showScreen('app');
      goHome();
    } else {
      registerFailure();
      const l2 = lockRemaining();
      showToast(l2 > 0 ? t('err_locked', { n: l2 }) : (APP.users.length === 0 ? t('error_login') + ' - ' + t('err_no_users_device') : t('error_login')), 'error');
    }
  });

  document.getElementById('home-btn').addEventListener('click', goHome);
  document.getElementById('logout-btn').addEventListener('click', logout);
  const menuBtn = document.getElementById('menu-btn');
  if (menuBtn) menuBtn.addEventListener('click', () => document.getElementById('sidebar').classList.toggle('open'));

  loadBuiltinOverrides();
  loadUsers();
  loadAttendance();
  applyLanguage();
  APP.ready = autoLoadSharedData().catch(() => {});
  if (sharedDataEnabled()) {
    showScreen('login');      // restore the session only after the shared users are loaded
    APP.ready.then(() => { if (!APP.currentUser && !checkSession()) showScreen('login'); else if (APP.currentUser) renderView(); });
  } else if (!checkSession()) showScreen('login');
}

document.addEventListener('DOMContentLoaded', init);
