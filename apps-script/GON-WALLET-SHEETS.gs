/**
 * GON WALLET → GOOGLE SHEETS
 * Sincronización de solo lectura: Supabase es el registro oficial.
 * Hojas: CLIENTES, SALDOS, MOVIMIENTOS, NEGOCIOS, PAGOS, CONFIGURACIÓN.
 *
 * Instalación:
 * 1) Pega este archivo en Extensiones > Apps Script de GON CENTRAL.
 * 2) Ejecuta configurarAccesoGonWallet() y guarda el correo/contraseña del administrador.
 * 3) Ejecuta prepararHojasGonWallet().
 * 4) Ejecuta sincronizarGonWallet().
 * 5) Ejecuta activarSincronizacionAutomaticaGonWallet() para actualizar cada 15 min.
 */

const GONW = {
  PROJECT_URL: 'https://iehqzhhxalgzcmfyfjte.supabase.co',
  PUBLISHABLE_KEY: 'sb_publishable_4MgRrq5pfrVj5A0Ee6v-RA_I-rFffi_',
  SPREADSHEET_ID: '1AFGqDAqmF-n8I3VY8MjYh2eMBZvwfmcZCuW28soxCrI',
  ADMIN_EMAIL: 'gonlpmlop@gmail.com',
  SHEETS: {
    CLIENTES: ['ID usuario', 'Correo electrónico', 'Nombre completo', 'Teléfono', 'Fecha de alta'],
    SALDOS: ['ID cuenta', 'Tipo de cuenta', 'Titular', 'ID usuario', 'ID negocio', 'Saldo (€)', 'Fecha de creación'],
    MOVIMIENTOS: ['ID movimiento', 'Fecha', 'Tipo', 'Importe (€)', 'Desde', 'Hacia', 'Concepto', 'Referencia', 'Creado por'],
    NEGOCIOS: ['ID negocio', 'Nombre', 'Activo', 'Fecha de alta'],
    PAGOS: ['ID solicitud', 'Fecha', 'Negocio', 'ID negocio', 'Importe (€)', 'Concepto', 'Estado', 'ID cliente', 'ID movimiento', 'Caduca'],
    'CONFIGURACIÓN': ['Parámetro', 'Valor']
  }
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('GON WALLET')
    .addItem('Configurar acceso de administrador', 'configurarAccesoGonWallet')
    .addItem('Preparar hojas', 'prepararHojasGonWallet')
    .addSeparator()
    .addItem('Sincronizar ahora', 'sincronizarGonWallet')
    .addItem('Activar sincronización automática (15 min)', 'activarSincronizacionAutomaticaGonWallet')
    .addToUi();
}

function configurarAccesoGonWallet() {
  const ui = SpreadsheetApp.getUi();
  const email = ui.prompt('GON WALLET', 'Correo del administrador:', ui.ButtonSet.OK_CANCEL);
  if (email.getSelectedButton() !== ui.Button.OK) return;
  const password = ui.prompt('GON WALLET', 'Contraseña de la cuenta administradora de GON WALLET:', ui.ButtonSet.OK_CANCEL);
  if (password.getSelectedButton() !== ui.Button.OK) return;
  const e = email.getResponseText().trim().toLowerCase();
  const p = password.getResponseText();
  if (!e || !p) throw new Error('Debes introducir correo y contraseña.');
  PropertiesService.getScriptProperties().setProperties({
    GON_WALLET_ADMIN_EMAIL: e,
    GON_WALLET_ADMIN_PASSWORD: p
  }, true);
  ui.alert('Acceso guardado en las propiedades privadas de este proyecto de Apps Script.');
}

function prepararHojasGonWallet() {
  const ss = SpreadsheetApp.openById(GONW.SPREADSHEET_ID);
  Object.keys(GONW.SHEETS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const headers = GONW.SHEETS[name];
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground('#101827').setFontColor('#ffffff')
      .setFontWeight('bold').setWrap(true);
    sh.setRowHeight(1, 34);
    if (sh.getFilter()) sh.getFilter().remove();
    const lastRow = Math.max(sh.getLastRow(), 1);
    sh.getRange(1, 1, lastRow, headers.length).createFilter();
    sh.autoResizeColumns(1, headers.length);
  });
  SpreadsheetApp.getUi().alert('Las seis hojas de GON WALLET están preparadas.');
}

function sincronizarGonWallet() {
  const ss = SpreadsheetApp.openById(GONW.SPREADSHEET_ID);
  const credentials = PropertiesService.getScriptProperties().getProperties();
  if (!credentials.GON_WALLET_ADMIN_EMAIL || !credentials.GON_WALLET_ADMIN_PASSWORD) {
    throw new Error('Primero ejecuta configurarAccesoGonWallet().');
  }

  const auth = gonwRequest_('/auth/v1/token?grant_type=password', 'post', {
    email: credentials.GON_WALLET_ADMIN_EMAIL,
    password: credentials.GON_WALLET_ADMIN_PASSWORD
  }, null, true);
  if (!auth.access_token) throw new Error('No se pudo iniciar sesión. Revisa correo, contraseña y confirmación de correo en Supabase.');

  const token = auth.access_token;
  const isAdmin = gonwRequest_('/rest/v1/rpc/wallet_is_admin', 'post', {}, token);
  if (isAdmin !== true) throw new Error('La cuenta ha iniciado sesión, pero todavía no tiene permisos de administrador.');

  const profiles = gonwGet_('wallet_profiles?select=user_id,email,full_name,phone,created_at&order=created_at.desc', token);
  const accounts = gonwGet_('wallet_accounts?select=id,owner_user_id,business_id,balance,created_at&order=created_at.desc', token);
  const transactions = gonwGet_('wallet_transactions?select=id,from_account_id,to_account_id,amount,kind,reference,description,created_by,created_at&order=created_at.desc', token);
  const businesses = gonwGet_('wallet_businesses?select=id,name,active,created_at&order=name.asc', token);
  const payments = gonwGet_('wallet_payment_requests?select=id,business_id,amount,description,status,customer_user_id,transaction_id,created_at,expires_at&order=created_at.desc', token);

  const profileById = {};
  profiles.forEach(x => profileById[x.user_id] = x);
  const businessById = {};
  businesses.forEach(x => businessById[x.id] = x);
  const accountById = {};
  accounts.forEach(x => accountById[x.id] = x);

  const clientsRows = profiles.map(x => [
    x.user_id, x.email || '', x.full_name || '', x.phone || '', gonwDate_(x.created_at)
  ]);

  const balancesRows = accounts.map(x => {
    const p = x.owner_user_id ? profileById[x.owner_user_id] : null;
    const b = x.business_id ? businessById[x.business_id] : null;
    return [
      x.id, x.owner_user_id ? 'CLIENTE' : 'NEGOCIO',
      p ? p.full_name : (b ? b.name : 'Cuenta'),
      x.owner_user_id || '', x.business_id || '', Number(x.balance || 0),
      gonwDate_(x.created_at)
    ];
  });

  const movementsRows = transactions.map(x => {
    const from = x.from_account_id ? accountById[x.from_account_id] : null;
    const to = x.to_account_id ? accountById[x.to_account_id] : null;
    return [
      x.id, gonwDate_(x.created_at), x.kind || '', Number(x.amount || 0),
      gonwHolder_(from, profileById, businessById),
      gonwHolder_(to, profileById, businessById),
      x.description || '', x.reference || '', x.created_by || ''
    ];
  });

  const businessesRows = businesses.map(x => [
    x.id, x.name || '', x.active ? 'Sí' : 'No', gonwDate_(x.created_at)
  ]);

  const paymentsRows = payments.map(x => {
    const b = businessById[x.business_id];
    return [
      x.id, gonwDate_(x.created_at), b ? b.name : '',
      x.business_id || '', Number(x.amount || 0), x.description || '',
      x.status || '', x.customer_user_id || '', x.transaction_id || '',
      gonwDate_(x.expires_at)
    ];
  });

  const totalBalance = accounts.reduce((sum, x) => sum + Number(x.balance || 0), 0);
  const settingsRows = [
    ['Sistema', 'GON WALLET'],
    ['Origen oficial de datos', 'Supabase'],
    ['Última sincronización', new Date()],
    ['Clientes registrados', profiles.length],
    ['Cuentas', accounts.length],
    ['Saldo total (€)', totalBalance],
    ['Movimientos', transactions.length],
    ['Negocios activos', businesses.filter(x => x.active).length],
    ['Solicitudes de pago', payments.length],
    ['Frecuencia automática', 'Cada 15 minutos']
  ];

  gonwWrite_(ss, 'CLIENTES', clientsRows);
  gonwWrite_(ss, 'SALDOS', balancesRows);
  gonwWrite_(ss, 'MOVIMIENTOS', movementsRows);
  gonwWrite_(ss, 'NEGOCIOS', businessesRows);
  gonwWrite_(ss, 'PAGOS', paymentsRows);
  gonwWrite_(ss, 'CONFIGURACIÓN', settingsRows);

  const config = ss.getSheetByName('CONFIGURACIÓN');
  config.getRange(4, 2).setNumberFormat('dd/mm/yyyy hh:mm:ss');
  config.getRange(7, 2).setNumberFormat('#,##0.00 €');
  const saldo = ss.getSheetByName('SALDOS');
  if (balancesRows.length) saldo.getRange(2, 6, balancesRows.length, 1).setNumberFormat('#,##0.00 €');
  const mov = ss.getSheetByName('MOVIMIENTOS');
  if (movementsRows.length) mov.getRange(2, 4, movementsRows.length, 1).setNumberFormat('#,##0.00 €');
  const pag = ss.getSheetByName('PAGOS');
  if (paymentsRows.length) pag.getRange(2, 5, paymentsRows.length, 1).setNumberFormat('#,##0.00 €');

  PropertiesService.getScriptProperties().setProperty('GON_WALLET_LAST_SYNC', new Date().toISOString());
  Logger.log('Sincronización completada: ' + profiles.length + ' clientes, ' + accounts.length + ' cuentas, ' + transactions.length + ' movimientos.');
}

function activarSincronizacionAutomaticaGonWallet() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sincronizarGonWallet') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sincronizarGonWallet').timeBased().everyMinutes(15).create();
  SpreadsheetApp.getUi().alert('Sincronización automática activada: cada 15 minutos.');
}

function gonwGet_(path, token) {
  return gonwRequest_('/rest/v1/' + path, 'get', null, token);
}

function gonwRequest_(path, method, body, token, authEndpoint) {
  const headers = { apikey: GONW.PUBLISHABLE_KEY };
  if (token) headers.Authorization = 'Bearer ' + token;
  const options = {
    method: method,
    headers: headers,
    muteHttpExceptions: true
  };
  if (body !== null && body !== undefined) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(body);
  }
  const response = UrlFetchApp.fetch(GONW.PROJECT_URL + path, options);
  const code = response.getResponseCode();
  const text = response.getContentText();
  if (code < 200 || code >= 300) {
    let detail = text;
    try { const parsed = JSON.parse(text); detail = parsed.msg || parsed.message || parsed.error_description || parsed.error || text; } catch (e) {}
    throw new Error('GON WALLET respondió ' + code + ': ' + detail);
  }
  if (!text) return null;
  return JSON.parse(text);
}

function gonwHolder_(account, profiles, businesses) {
  if (!account) return '';
  if (account.owner_user_id && profiles[account.owner_user_id]) return profiles[account.owner_user_id].full_name || account.owner_user_id;
  if (account.business_id && businesses[account.business_id]) return businesses[account.business_id].name || account.business_id;
  return 'Cuenta';
}

function gonwDate_(value) {
  return value ? new Date(value) : '';
}

function gonwWrite_(ss, name, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const headers = GONW.SHEETS[name];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  const oldRows = sh.getLastRow();
  if (oldRows > 1) sh.getRange(2, 1, oldRows - 1, headers.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, headers.length).setBackground('#101827').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  sh.setRowHeight(1, 34);
  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), headers.length).createFilter();
  sh.autoResizeColumns(1, headers.length);
}
