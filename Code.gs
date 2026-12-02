/**
 * ============================================================================
 * NIRMAN FINANCE LTD — BACKEND SYSTEM (Google Apps Script)
 * ============================================================================
 * Professional Financial Management Platform
 * Database: Google Sheets
 * 
 * Sheets:
 * 1. Shareholders
 * 2. Deposits
 * 3. Withdrawals
 * 4. Borrowers
 * 5. Loans
 * 6. Loan_Installments
 * 7. Loan_Payments
 * 8. Transactions
 * 9. Audit_Logs
 * 10. Settings
 * 11. Users (Auth & Access Control)
 * ============================================================================
 */

let CURRENT_AUTH_USER = null;

// Configuration Constants
const CONFIG = {
  SPREADSHEET_ID: '', // Optional: Leave empty if script is created via Extensions > Apps Script inside your Google Sheet
  SHARE_UNIT_PRICE: 1000, // ৳ 1,000 per share
  DEFAULT_TIMEZONE: 'Asia/Dhaka',
  LOCK_TIMEOUT_MS: 20000,
  AUTH: {
    SESSION_HOURS: 8,
    REMEMBER_DAYS: 7,
    MAX_FAILED_ATTEMPTS: 5,
    LOCKOUT_MINUTES: 5,
    HASH_ITERATIONS: 250
  },
  SHEET_NAMES: {
    SHAREHOLDERS: 'Shareholders',
    DEPOSITS: 'Deposits',
    WITHDRAWALS: 'Withdrawals',
    BORROWERS: 'Borrowers',
    LOANS: 'Loans',
    INSTALLMENTS: 'Loan_Installments',
    PAYMENTS: 'Loan_Payments',
    TRANSACTIONS: 'Transactions',
    AUDIT_LOGS: 'Audit_Logs',
    SETTINGS: 'Settings',
    USERS: 'Users'
  }
};

/**
 * Web App entry point
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'ping') {
    let bound = false;
    try { bound = Boolean(getDB()); } catch (err) { bound = false; }
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Nirman Finance API online',
      apiVersion: '2.1.0',
      spreadsheetBound: bound,
      timestamp: new Date().toISOString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Nirman Finance LTD — Financial Management Platform')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * REST API Endpoint for external frontend hosting (e.g., Vercel, Netlify)
 */
function doPost(e) {
  let responseObj = { success: false, message: 'Invalid request' };
  try {
    let payload = {};
    if (e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else if (e && e.parameter) {
      payload = e.parameter;
    }
    responseObj = handleApiRequest(payload);
  } catch (err) {
    responseObj = { success: false, message: err.toString(), stack: err.stack };
  }

  return ContentService.createTextOutput(JSON.stringify(responseObj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Unified Auth-Gated Request Dispatcher (used by both doPost and google.script.run)
 */
function handleApiRequest(payload) {
  try {
    payload = payload || {};
    const action = String(payload.action || '').trim();
    const data = payload.data;
    const token = payload.authToken || '';

    // Public Auth & Health Endpoints
    switch (action) {
      case 'ping':
        return { success: true, message: 'Nirman Finance API online', apiVersion: '2.1.0', timestamp: new Date().toISOString() };
      case 'getAuthStatus':
        return getAuthStatus();
      case 'setupInitialAdmin':
        return setupInitialAdmin(data);
      case 'login':
        return loginUser(data);
      case 'logout':
        return logoutUser(token);
      default:
        break;
    }

    // Protected Endpoints: Validate Cryptographic Session Token
    const sessionUser = verifySessionToken_(token);
    if (!sessionUser) {
      return {
        success: false,
        authRequired: true,
        error: 'Session expired or unauthorized. Please sign in again.'
      };
    }

    if (action === 'verifySession') {
      return { success: true, data: { user: sessionUser } };
    }

    // Role Guard: Admin-Only Administrative & Security Operations
    const adminActions = [
      'getUsers', 'addUser', 'toggleUserStatus', 'resetUserPassword',
      'revokeAllSessions', 'updateSettings', 'initializeDatabase',
      'seedDemoData', 'validateDatabaseIntegrity'
    ];
    if (adminActions.indexOf(action) !== -1 && sessionUser.Role !== 'Admin') {
      return { success: false, error: 'Administrator privileges required for this action.' };
    }

    CURRENT_AUTH_USER = sessionUser;
    try {
      return executeAction_(action, data);
    } finally {
      CURRENT_AUTH_USER = null;
    }
  } catch (err) {
    return { success: false, error: err.message || String(err) };
  }
}

function executeAction_(action, data) {
  switch (action) {
    case 'initializeDatabase':
      return initializeDatabase();
    case 'seedDemoData':
      return seedDemoData();
    case 'validateDatabaseIntegrity':
      return validateDatabaseIntegrity();
    case 'changePassword':
      return changeOwnPassword_(data);
    case 'getUsers':
      return getUsersList_();
    case 'addUser':
      return createUserAccount_(data);
    case 'toggleUserStatus':
      return toggleUserAccountStatus_(data);
    case 'resetUserPassword':
      return adminResetUserPassword_(data);
    case 'revokeAllSessions':
      return revokeAllSessions_();
    case 'getDashboardData':
      return getDashboardData();
    case 'getShareholders':
      return getShareholders();
    case 'addShareholder':
      return addShareholder(data);
    case 'updateShareholder':
      return updateShareholder(data);
    case 'getShareholderDetails':
      return getShareholderDetails(data);
    case 'getDeposits':
      return getDeposits();
    case 'addDeposit':
      return addDeposit(data);
    case 'updateDeposit':
      return updateDeposit(data);
    case 'deleteDeposit':
      return deleteDeposit(data);
    case 'getWithdrawals':
      return getWithdrawals();
    case 'addWithdrawal':
      return addWithdrawal(data);
    case 'updateWithdrawal':
      return updateWithdrawal(data);
    case 'deleteWithdrawal':
      return deleteWithdrawal(data);
    case 'getBorrowers':
      return getBorrowers();
    case 'addBorrower':
      return addBorrower(data);
    case 'updateBorrower':
      return updateBorrower(data);
    case 'getLoans':
      return getLoans();
    case 'addLoan':
      return addLoan(data);
    case 'updateLoan':
      return updateLoan(data);
    case 'deleteLoan':
      return deleteLoan(data);
    case 'getLoanDetails':
      return getLoanDetails(data);
    case 'getInstallments':
      return getInstallments();
    case 'recordInstallmentPayment':
      return recordInstallmentPayment(data);
    case 'getTransactions':
      return getTransactions(data);
    case 'getReportData':
      return getReportData(data);
    case 'getSettings':
      return getSettings();
    case 'updateSettings':
      return updateSettings(data);
    default:
      return { success: false, message: 'Unknown action: ' + action };
  }
}

/**
 * HTML include helper for modular files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Helper to get the active spreadsheet safely
 */
function getDB() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (err) {}
  if (CONFIG.SPREADSHEET_ID && String(CONFIG.SPREADSHEET_ID).trim() !== '') {
    return SpreadsheetApp.openById(String(CONFIG.SPREADSHEET_ID).trim());
  }
  throw new Error('Spreadsheet not bound. Please attach this script to a Google Sheet (Extensions > Apps Script) or specify CONFIG.SPREADSHEET_ID in Code.gs.');
}

/**
 * Get or create sheet by name with formatting
 */
function getOrCreateSheet(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (headers && headers.length > 0) {
      sheet.appendRow(headers);
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#174879');
      headerRange.setFontColor('#FFFFFF');
      headerRange.setFontWeight('bold');
      headerRange.setFontFamily('Arial');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

/**
 * Initialize all database sheets with headers and formatting
 */
function initializeDatabase() {
  const ss = getDB();
  
  const schemas = [
    {
      name: CONFIG.SHEET_NAMES.SHAREHOLDERS,
      headers: [
        'Shareholder_ID', 'Full_Name', 'Phone', 'Email', 'Address', 
        'NID_Number', 'Joining_Date', 'Total_Deposited', 'Total_Withdrawn', 
        'Available_Balance', 'Number_Of_Shares', 'Total_Share_Value', 'Status', 'Notes', 'Created_At'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.DEPOSITS,
      headers: [
        'Deposit_ID', 'Shareholder_ID', 'Shareholder_Name', 'Amount', 
        'Deposit_Date', 'Reference_No', 'Notes', 'Created_At'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.WITHDRAWALS,
      headers: [
        'Withdrawal_ID', 'Shareholder_ID', 'Shareholder_Name', 'Amount', 
        'Withdrawal_Date', 'Reference_No', 'Notes', 'Created_At'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.BORROWERS,
      headers: [
        'Borrower_ID', 'Borrower_Type', 'Full_Name', 'Phone', 'Email', 
        'Address', 'NID_Or_Reg_No', 'Contact_Person', 'Registration_Date', 
        'Status', 'Notes', 'Created_At'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.LOANS,
      headers: [
        'Loan_ID', 'Borrower_ID', 'Borrower_Name', 'Borrower_Type', 
        'Loan_Amount', 'Loan_Date', 'Duration_Months', 'Monthly_Installment', 
        'First_Installment_Date', 'Total_Paid', 'Remaining_Amount', 
        'Loan_Status', 'Notes', 'Created_At'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.INSTALLMENTS,
      headers: [
        'Installment_ID', 'Loan_ID', 'Borrower_ID', 'Borrower_Name', 
        'Installment_Number', 'Due_Date', 'Due_Amount', 'Paid_Amount', 
        'Balance_Due', 'Status', 'Paid_Date', 'Payment_Reference'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.PAYMENTS,
      headers: [
        'Payment_ID', 'Loan_ID', 'Borrower_ID', 'Borrower_Name', 
        'Installment_ID', 'Amount_Paid', 'Payment_Date', 'Reference_No', 
        'Notes', 'Created_At'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.TRANSACTIONS,
      headers: [
        'Transaction_ID', 'Date', 'Type', 'Category', 'Entity_Type', 
        'Entity_ID', 'Entity_Name', 'Amount', 'Direction', 'Reference_No', 
        'Notes', 'Created_At'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.AUDIT_LOGS,
      headers: [
        'Log_ID', 'Timestamp', 'Action', 'Entity', 'Entity_ID', 
        'User', 'Details'
      ]
    },
    {
      name: CONFIG.SHEET_NAMES.SETTINGS,
      headers: ['Setting_Key', 'Setting_Value', 'Description']
    },
    {
      name: CONFIG.SHEET_NAMES.USERS,
      headers: [
        'User_ID', 'Username', 'Full_Name', 'Role', 'Password_Salt',
        'Password_Hash', 'Status', 'Created_At', 'Last_Login'
      ]
    }
  ];

  schemas.forEach(s => {
    getOrCreateSheet(ss, s.name, s.headers);
  });

  // Initialize Default Settings if empty
  const settingsSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SETTINGS);
  if (settingsSheet.getLastRow() <= 1) {
    const defaultSettings = [
      ['ORG_NAME', 'Nirman Finance LTD', 'Company official name'],
      ['ORG_PHONE', '+880 1712-345678', 'Official phone number'],
      ['ORG_EMAIL', 'info@nirmanfinance.com', 'Official email address'],
      ['ORG_ADDRESS', 'Level 7, Corporate Tower, Gulshan-2, Dhaka 1212', 'Registered office address'],
      ['CURRENCY_SYMBOL', '৳', 'Official currency symbol'],
      ['SHARE_PRICE', '1000', 'Fixed value per share in BDT'],
      ['LOAN_INTEREST_RATE', '0%', 'Fixed 0% interest loan policy'],
      ['SYSTEM_VERSION', '2.1.0', 'Platform build version']
    ];
    defaultSettings.forEach(row => settingsSheet.appendRow(row));
  }

  applySheetValidationAndFormatting_(ss);

  logAudit('INITIALIZE_DB', 'SYSTEM', 'SYS-001', 'Admin', 'Database schema initialized and validated successfully');

  return {
    success: true,
    message: 'Database initialized successfully with all 11 standard tables, validations, and corporate formatting.'
  };
}

/**
 * Apply Google Sheets Data Validations & Number Formats
 */
function applySheetValidationAndFormatting_(ss) {
  const applyListRule = (sheetName, col, values, allowInvalid) => {
    try {
      const sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getMaxRows() < 2) return;
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(values, true)
        .setAllowInvalid(Boolean(allowInvalid))
        .build();
      sh.getRange(2, col, sh.getMaxRows() - 1, 1).setDataValidation(rule);
    } catch (e) {}
  };

  const applyPosNumFormat = (sheetName, cols, requirePos) => {
    try {
      const sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getMaxRows() < 2) return;
      const numRows = sh.getMaxRows() - 1;
      cols.forEach(col => {
        const range = sh.getRange(2, col, numRows, 1);
        range.setNumberFormat('#,##0');
        if (requirePos) {
          const rule = SpreadsheetApp.newDataValidation()
            .requireNumberGreaterThan(0)
            .setAllowInvalid(false)
            .setHelpText('Amount must be greater than zero.')
            .build();
          range.setDataValidation(rule);
        }
      });
    } catch (e) {}
  };

  applyListRule(CONFIG.SHEET_NAMES.SHAREHOLDERS, 13, ['Active', 'Inactive'], false);
  applyListRule(CONFIG.SHEET_NAMES.BORROWERS, 2, ['Shareholder', 'Outside Individual', 'Company / Business'], false);
  applyListRule(CONFIG.SHEET_NAMES.BORROWERS, 10, ['Active', 'Inactive'], false);
  applyListRule(CONFIG.SHEET_NAMES.LOANS, 12, ['Active', 'Completed', 'Defaulted'], false);
  applyListRule(CONFIG.SHEET_NAMES.INSTALLMENTS, 10, ['Pending', 'Partially Paid', 'Paid', 'Overdue'], false);
  applyListRule(CONFIG.SHEET_NAMES.TRANSACTIONS, 9, ['IN', 'OUT'], false);
  applyListRule(CONFIG.SHEET_NAMES.USERS, 4, ['Admin', 'Operator'], false);
  applyListRule(CONFIG.SHEET_NAMES.USERS, 7, ['Active', 'Disabled'], false);

  applyPosNumFormat(CONFIG.SHEET_NAMES.SHAREHOLDERS, [8, 9, 10, 12], false);
  applyPosNumFormat(CONFIG.SHEET_NAMES.DEPOSITS, [4], true);
  applyPosNumFormat(CONFIG.SHEET_NAMES.WITHDRAWALS, [4], true);
  applyPosNumFormat(CONFIG.SHEET_NAMES.LOANS, [5], true);
  applyPosNumFormat(CONFIG.SHEET_NAMES.LOANS, [8, 10, 11], false);
  applyPosNumFormat(CONFIG.SHEET_NAMES.INSTALLMENTS, [7, 8, 9], false);
  applyPosNumFormat(CONFIG.SHEET_NAMES.PAYMENTS, [6], true);
  applyPosNumFormat(CONFIG.SHEET_NAMES.TRANSACTIONS, [8], true);

  try {
    const lnSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS);
    if (lnSheet && lnSheet.getMaxRows() >= 2) {
      const durRule = SpreadsheetApp.newDataValidation()
        .requireNumberBetween(1, 120)
        .setAllowInvalid(false)
        .setHelpText('Duration must be between 1 and 120 months.')
        .build();
      lnSheet.getRange(2, 7, lnSheet.getMaxRows() - 1, 1).setDataValidation(durRule);
    }
  } catch (e) {}
}

/**
 * Generate Next Unique Sequential ID (e.g. SH-1001, LN-1001)
 */
function getNextID(sheet, prefix, startNum = 1001) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return `${prefix}-${startNum}`;
  
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxId = startNum - 1;
  
  for (let i = 0; i < values.length; i++) {
    const val = String(values[i][0] || '').trim();
    if (val.startsWith(`${prefix}-`)) {
      const numPart = parseInt(val.replace(`${prefix}-`, ''), 10);
      if (!isNaN(numPart) && numPart > maxId) {
        maxId = numPart;
      }
    }
  }
  return `${prefix}-${maxId + 1}`;
}

/**
 * Audit Logger
 */
function logAudit(action, entity, entityId, user, details) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.AUDIT_LOGS);
    if (!sheet) return;

    const actor = (user && user !== 'Admin')
      ? user
      : (CURRENT_AUTH_USER ? `${CURRENT_AUTH_USER.Username} (${CURRENT_AUTH_USER.Role})` : (user || 'Admin'));
    const logId = getNextID(sheet, 'LOG', 10001);
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([logId, now, action, entity, entityId, actor, details || '']);
  } catch (e) {
    Logger.log('Audit log error: ' + e.message);
  }
}

/**
 * Record Central Transaction
 */
function recordTransaction(type, category, entityType, entityId, entityName, amount, direction, refNo, notes, dateStr) {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);
  const txnId = getNextID(sheet, 'TXN', 5001);
  const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const txnDate = dateStr || Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
  
  sheet.appendRow([
    txnId,
    txnDate,
    type,
    category,
    entityType,
    entityId,
    entityName,
    Number(amount) || 0,
    direction,
    refNo || '',
    notes || '',
    now
  ]);
  return txnId;
}

/**
 * Helper: Convert Sheet to Array of JSON Objects
 */
function sheetToJSON(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol < 1) return [];
  
  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0].map(h => String(h).trim());
  const rows = [];
  
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      let val = row[c];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
      }
      obj[headers[c]] = val;
    }
    rows.push(obj);
  }
  return rows;
}

/**
 * ============================================================================
 * DASHBOARD API
 * ============================================================================
 */
function getDashboardData() {
  const ss = getDB();
  
  // Fetch required datasets
  const shareholders = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS));
  const deposits = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS));
  const withdrawals = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS));
  const loans = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS));
  const installments = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS));
  const payments = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.PAYMENTS));
  const transactions = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS));

  // Compute Metrics robustly across both primary ledger sheets and aggregate columns
  let totalShareholders = shareholders.length;
  let totalShares = shareholders.reduce((s, x) => s + (Number(x.Number_Of_Shares) || 0), 0);

  // Deposits: use primary Deposits sheet if populated, fallback to shareholders Total_Deposited
  const depSheetTotal = deposits.reduce((s, x) => s + (Number(x.Amount) || 0), 0);
  const shDepTotal = shareholders.reduce((s, x) => s + (Number(s.Total_Deposited) || 0), 0);
  const totalDeposits = depSheetTotal > 0 ? depSheetTotal : shDepTotal;

  // Withdrawals: use primary Withdrawals sheet if populated, fallback to shareholders Total_Withdrawn
  const wthSheetTotal = withdrawals.reduce((s, x) => s + (Number(x.Amount) || 0), 0);
  const shWthTotal = shareholders.reduce((s, x) => s + (Number(s.Total_Withdrawn) || 0), 0);
  const totalWithdrawals = wthSheetTotal > 0 ? wthSheetTotal : shWthTotal;

  // Member Equity (Total Member Capital = Deposits - Withdrawals)
  const totalMemberEquity = totalDeposits - totalWithdrawals;

  // Loans: Disbursed, Repaid, Outstanding
  let totalLoanAmount = 0;
  let totalLoanRepaid = 0;
  let totalOutstandingLoanAmount = 0;
  let totalActiveLoans = 0;

  loans.forEach(l => {
    const loanAmt = Number(l.Loan_Amount) || 0;
    const paidAmt = Number(l.Total_Paid) || 0;
    const remainingAmt = (l.Remaining_Amount !== undefined && l.Remaining_Amount !== null && String(l.Remaining_Amount).trim() !== '')
      ? Number(l.Remaining_Amount)
      : Math.max(0, loanAmt - paidAmt);

    totalLoanAmount += loanAmt;
    totalLoanRepaid += paidAmt;
    totalOutstandingLoanAmount += remainingAmt;

    if (String(l.Loan_Status).toLowerCase() === 'active') {
      totalActiveLoans++;
    }
  });

  // Cross-check repayments with Payments sheet
  const paymentsTotal = payments.reduce((s, x) => s + (Number(x.Amount_Paid) || 0), 0);
  if (paymentsTotal > totalLoanRepaid) {
    totalLoanRepaid = paymentsTotal;
    totalOutstandingLoanAmount = Math.max(0, totalLoanAmount - totalLoanRepaid);
  }

  // Net Liquidity = Actual Cash in Hand/Bank
  // Total Cash Inflows (Deposits + Loan Repayments) - Total Cash Outflows (Withdrawals + Loan Disbursements)
  // = totalMemberEquity - totalOutstandingLoanAmount
  const netLiquidity = (totalDeposits + totalLoanRepaid) - (totalWithdrawals + totalLoanAmount);

  // Monthly trends (Last 6 Months)
  const monthlyData = getMonthlyTrends(deposits, withdrawals, loans);

  // Recent 6 Transactions
  const sortedTxns = transactions.slice(-10).reverse();

  // Upcoming & Overdue Installments
  const today = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
  const pendingInstallments = installments
    .filter(ins => ins.Status !== 'Paid')
    .sort((a, b) => new Date(a.Due_Date) - new Date(b.Due_Date))
    .slice(0, 8);

  return {
    success: true,
    data: {
      metrics: {
        totalShareholders,
        totalShares,
        totalDeposits,
        totalWithdrawals,
        totalAvailableBalance: netLiquidity,
        netLiquidity,
        totalMemberEquity,
        totalActiveLoans,
        totalLoanAmount,
        totalLoanRepaid,
        totalOutstandingLoanAmount
      },
      charts: monthlyData,
      recentTransactions: sortedTxns,
      upcomingInstallments: pendingInstallments
    }
  };
}

/**
 * Monthly trend calculation for charts
 */
function getMonthlyTrends(deposits, withdrawals, loans) {
  const months = [];
  const d = new Date();
  for (let i = 5; i >= 0; i--) {
    const past = new Date(d.getFullYear(), d.getMonth() - i, 1);
    const key = Utilities.formatDate(past, CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM');
    const label = Utilities.formatDate(past, CONFIG.DEFAULT_TIMEZONE, 'MMM yyyy');
    months.push({ key, label, deposits: 0, withdrawals: 0, loanDisbursed: 0 });
  }

  deposits.forEach(dep => {
    const mKey = String(dep.Deposit_Date || '').substring(0, 7);
    const item = months.find(m => m.key === mKey);
    if (item) item.deposits += Number(dep.Amount) || 0;
  });

  withdrawals.forEach(wth => {
    const mKey = String(wth.Withdrawal_Date || '').substring(0, 7);
    const item = months.find(m => m.key === mKey);
    if (item) item.withdrawals += Number(wth.Amount) || 0;
  });

  loans.forEach(ln => {
    const mKey = String(ln.Loan_Date || '').substring(0, 7);
    const item = months.find(m => m.key === mKey);
    if (item) item.loanDisbursed += Number(ln.Loan_Amount) || 0;
  });

  return months;
}

/**
 * ============================================================================
 * SHAREHOLDER MANAGEMENT
 * ============================================================================
 */
function getShareholders() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
  return { success: true, data: sheetToJSON(sheet) };
}

function addShareholder(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    
    // Check duplicate phone or NID only when provided
    const existing = sheetToJSON(sheet);
    if (data.NID_Number && String(data.NID_Number).trim() !== '') {
      const nidTrim = String(data.NID_Number).trim();
      if (existing.some(s => s.NID_Number && String(s.NID_Number).trim() === nidTrim)) {
        return { success: false, error: 'A shareholder with this NID already exists.' };
      }
    }
    if (data.Phone && String(data.Phone).trim() !== '') {
      const phoneTrim = String(data.Phone).trim();
      if (existing.some(s => s.Phone && String(s.Phone).trim() === phoneTrim)) {
        return { success: false, error: 'A shareholder with this Phone number already exists.' };
      }
    }

    const id = getNextID(sheet, 'SH', 1001);
    const initialShares = Number(data.Number_Of_Shares) || 0;
    const initialDeposited = initialShares * CONFIG.SHARE_UNIT_PRICE;
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const joinDate = data.Joining_Date || Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');

    sheet.appendRow([
      id,
      data.Full_Name || '',
      data.Phone || '',
      data.Email || '',
      data.Address || '',
      data.NID_Number || '',
      joinDate,
      initialDeposited, // Total_Deposited
      0,                // Total_Withdrawn
      initialDeposited, // Available_Balance
      initialShares,    // Number_Of_Shares
      initialDeposited, // Total_Share_Value
      data.Status || 'Active',
      data.Notes || '',
      now
    ]);

    // If initial shares were purchased with money, record initial deposit & transaction
    if (initialDeposited > 0) {
      const depSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS);
      const depId = getNextID(depSheet, 'DEP', 2001);
      depSheet.appendRow([
        depId, id, data.Full_Name, initialDeposited, joinDate, 'INITIAL-SHARE', 'Initial share capital deposit', now
      ]);
      recordTransaction('DEPOSIT', 'Share Capital', 'Shareholder', id, data.Full_Name, initialDeposited, 'IN', 'INITIAL-SHARE', 'Initial share subscription', joinDate);
    }

    logAudit('CREATE_SHAREHOLDER', 'Shareholders', id, 'Admin', `Added shareholder ${data.Full_Name} with ${initialShares} shares`);

    return { success: true, message: 'Shareholder added successfully!', id: id };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function updateShareholder(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, error: 'No shareholders found' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let rowIndex = -1;
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === data.Shareholder_ID) {
        rowIndex = i + 2;
        break;
      }
    }

    if (rowIndex === -1) {
      return { success: false, error: 'Shareholder not found' };
    }

    // Check duplicate phone or NID with other shareholders (excluding self) only when provided
    const existing = sheetToJSON(sheet);
    if (data.NID_Number && String(data.NID_Number).trim() !== '') {
      const nidTrim = String(data.NID_Number).trim();
      if (existing.some(s => s.Shareholder_ID !== data.Shareholder_ID && s.NID_Number && String(s.NID_Number).trim() === nidTrim)) {
        return { success: false, error: 'Another shareholder with this NID already exists.' };
      }
    }
    if (data.Phone && String(data.Phone).trim() !== '') {
      const phoneTrim = String(data.Phone).trim();
      if (existing.some(s => s.Shareholder_ID !== data.Shareholder_ID && s.Phone && String(s.Phone).trim() === phoneTrim)) {
        return { success: false, error: 'Another shareholder with this Phone number already exists.' };
      }
    }

    // Editable basic fields: Full_Name, Phone, Email, Address, NID_Number, Status, Notes
    sheet.getRange(rowIndex, 2).setValue(data.Full_Name || '');
    sheet.getRange(rowIndex, 3).setValue(data.Phone || '');
    sheet.getRange(rowIndex, 4).setValue(data.Email || '');
    sheet.getRange(rowIndex, 5).setValue(data.Address || '');
    sheet.getRange(rowIndex, 6).setValue(data.NID_Number || '');
    sheet.getRange(rowIndex, 13).setValue(data.Status || 'Active');
    sheet.getRange(rowIndex, 14).setValue(data.Notes || '');

    logAudit('UPDATE_SHAREHOLDER', 'Shareholders', data.Shareholder_ID, 'Admin', `Updated profile of ${data.Full_Name}`);

    return { success: true, message: 'Shareholder profile updated successfully!' };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getShareholderDetails(shareholderId) {
  const ss = getDB();
  const shareholders = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS));
  const sh = shareholders.find(s => s.Shareholder_ID === shareholderId);
  if (!sh) return { success: false, error: 'Shareholder not found' };

  const deposits = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS))
    .filter(d => d.Shareholder_ID === shareholderId);
  const withdrawals = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS))
    .filter(w => w.Shareholder_ID === shareholderId);

  return {
    success: true,
    data: {
      profile: sh,
      deposits: deposits.reverse(),
      withdrawals: withdrawals.reverse()
    }
  };
}

/**
 * ============================================================================
 * DEPOSIT MANAGEMENT
 * ============================================================================
 */
function getDeposits() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS);
  return { success: true, data: sheetToJSON(sheet).reverse() };
}

function addDeposit(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const amount = Number(data.Amount);
    if (!amount || amount <= 0) {
      return { success: false, error: 'Deposit amount must be a positive number.' };
    }

    const ss = getDB();
    const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const shList = sheetToJSON(shSheet);
    const shIndex = shList.findIndex(s => s.Shareholder_ID === data.Shareholder_ID);

    if (shIndex === -1) {
      return { success: false, error: 'Invalid Shareholder ID selected.' };
    }

    const sh = shList[shIndex];
    const rowNumber = shIndex + 2;

    const newTotalDeposited = (Number(sh.Total_Deposited) || 0) + amount;
    const currentWithdrawn = Number(sh.Total_Withdrawn) || 0;
    const newAvailableBalance = newTotalDeposited - currentWithdrawn;
    const newShares = Math.floor(newAvailableBalance / CONFIG.SHARE_UNIT_PRICE);
    const newShareValue = newShares * CONFIG.SHARE_UNIT_PRICE;

    // Update Shareholder balance & shares
    shSheet.getRange(rowNumber, 8).setValue(newTotalDeposited);
    shSheet.getRange(rowNumber, 10).setValue(newAvailableBalance);
    shSheet.getRange(rowNumber, 11).setValue(newShares);
    shSheet.getRange(rowNumber, 12).setValue(newShareValue);

    // Record Deposit
    const depSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS);
    const depId = getNextID(depSheet, 'DEP', 2001);
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const depDate = data.Deposit_Date || Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');

    depSheet.appendRow([
      depId,
      sh.Shareholder_ID,
      sh.Full_Name,
      amount,
      depDate,
      data.Reference_No || '',
      data.Notes || '',
      now
    ]);

    // Central Transaction
    recordTransaction('DEPOSIT', 'Shareholder Deposit', 'Shareholder', sh.Shareholder_ID, sh.Full_Name, amount, 'IN', data.Reference_No, data.Notes, depDate);
    logAudit('CREATE_DEPOSIT', 'Deposits', depId, 'Admin', `Deposit of ৳ ${amount} recorded for ${sh.Full_Name}`);

    return {
      success: true,
      message: `Deposit of ৳ ${amount.toLocaleString()} recorded successfully! New shares: ${newShares}.`,
      depositId: depId
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function updateDeposit(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const depId = data.Deposit_ID;
    const newAmount = Number(data.Amount);
    if (!depId) {
      return { success: false, error: 'Deposit ID is required for editing.' };
    }
    if (!newAmount || newAmount <= 0) {
      return { success: false, error: 'Deposit amount must be a positive number.' };
    }

    const ss = getDB();
    const depSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS);
    const depList = sheetToJSON(depSheet);
    const depIndex = depList.findIndex(d => d.Deposit_ID === depId);

    if (depIndex === -1) {
      return { success: false, error: 'Deposit record not found.' };
    }

    const oldDep = depList[depIndex];
    const oldAmount = Number(oldDep.Amount) || 0;
    const oldShId = oldDep.Shareholder_ID;
    const newShId = data.Shareholder_ID || oldShId;

    const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const shList = sheetToJSON(shSheet);
    const newShIndex = shList.findIndex(s => s.Shareholder_ID === newShId);
    if (newShIndex === -1) {
      return { success: false, error: 'Target Shareholder not found.' };
    }
    const newSh = shList[newShIndex];

    const depRowNumber = depIndex + 2;
    const newDate = data.Deposit_Date || oldDep.Deposit_Date;
    const newRef = (data.Reference_No !== undefined) ? data.Reference_No : oldDep.Reference_No;
    const newNotes = (data.Notes !== undefined) ? data.Notes : oldDep.Notes;

    depSheet.getRange(depRowNumber, 2).setValue(newSh.Shareholder_ID);
    depSheet.getRange(depRowNumber, 3).setValue(newSh.Full_Name);
    depSheet.getRange(depRowNumber, 4).setValue(newAmount);
    depSheet.getRange(depRowNumber, 5).setValue(newDate);
    depSheet.getRange(depRowNumber, 6).setValue(newRef);
    depSheet.getRange(depRowNumber, 7).setValue(newNotes);

    if (oldShId === newShId) {
      const diff = newAmount - oldAmount;
      const curDeposited = Number(newSh.Total_Deposited) || 0;
      const curWithdrawn = Number(newSh.Total_Withdrawn) || 0;
      const updatedDeposited = Math.max(0, curDeposited + diff);
      const updatedBalance = updatedDeposited - curWithdrawn;
      const updatedShares = Math.floor(updatedBalance / CONFIG.SHARE_UNIT_PRICE);
      const updatedShareVal = updatedShares * CONFIG.SHARE_UNIT_PRICE;

      const shRow = newShIndex + 2;
      shSheet.getRange(shRow, 8).setValue(updatedDeposited);
      shSheet.getRange(shRow, 10).setValue(updatedBalance);
      shSheet.getRange(shRow, 11).setValue(updatedShares);
      shSheet.getRange(shRow, 12).setValue(updatedShareVal);
    } else {
      const oldShIndex = shList.findIndex(s => s.Shareholder_ID === oldShId);
      if (oldShIndex !== -1) {
        const oldSh = shList[oldShIndex];
        const oldDepTotal = Math.max(0, (Number(oldSh.Total_Deposited) || 0) - oldAmount);
        const oldBal = oldDepTotal - (Number(oldSh.Total_Withdrawn) || 0);
        const oldShares = Math.floor(oldBal / CONFIG.SHARE_UNIT_PRICE);
        const oldRow = oldShIndex + 2;
        shSheet.getRange(oldRow, 8).setValue(oldDepTotal);
        shSheet.getRange(oldRow, 10).setValue(oldBal);
        shSheet.getRange(oldRow, 11).setValue(oldShares);
        shSheet.getRange(oldRow, 12).setValue(oldShares * CONFIG.SHARE_UNIT_PRICE);
      }
      const newDepTotal = (Number(newSh.Total_Deposited) || 0) + newAmount;
      const newBal = newDepTotal - (Number(newSh.Total_Withdrawn) || 0);
      const newShares = Math.floor(newBal / CONFIG.SHARE_UNIT_PRICE);
      const newRow = newShIndex + 2;
      shSheet.getRange(newRow, 8).setValue(newDepTotal);
      shSheet.getRange(newRow, 10).setValue(newBal);
      shSheet.getRange(newRow, 11).setValue(newShares);
      shSheet.getRange(newRow, 12).setValue(newShares * CONFIG.SHARE_UNIT_PRICE);
    }

    const txnSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);
    const txnList = sheetToJSON(txnSheet);
    const txnIdx = txnList.findIndex(t => t.Type === 'DEPOSIT' && (t.Reference_No === oldDep.Reference_No || t.Reference_No === depId || (t.Entity_ID === oldShId && Math.abs(Number(t.Amount) - oldAmount) < 0.01)));
    if (txnIdx !== -1) {
      const tRow = txnIdx + 2;
      txnSheet.getRange(tRow, 2).setValue(newDate);
      txnSheet.getRange(tRow, 6).setValue(newSh.Shareholder_ID);
      txnSheet.getRange(tRow, 7).setValue(newSh.Full_Name);
      txnSheet.getRange(tRow, 8).setValue(newAmount);
      txnSheet.getRange(tRow, 10).setValue(newRef);
      txnSheet.getRange(tRow, 11).setValue(newNotes);
    }

    logAudit('UPDATE_DEPOSIT', 'Deposits', depId, 'Admin', `Deposit ${depId} updated: ৳ ${oldAmount} -> ৳ ${newAmount}`);
    return { success: true, message: `Deposit ${depId} updated successfully!` };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteDeposit(depositId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    if (!depositId) return { success: false, error: 'Deposit ID required.' };

    const ss = getDB();
    const depSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS);
    const depList = sheetToJSON(depSheet);
    const depIndex = depList.findIndex(d => d.Deposit_ID === depositId);

    if (depIndex === -1) return { success: false, error: 'Deposit record not found.' };

    const dep = depList[depIndex];
    const amount = Number(dep.Amount) || 0;
    const shId = dep.Shareholder_ID;

    // Delete deposit row
    depSheet.deleteRow(depIndex + 2);

    // Reverse shareholder balance & shares
    const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const shList = sheetToJSON(shSheet);
    const shIndex = shList.findIndex(s => s.Shareholder_ID === shId);
    if (shIndex !== -1) {
      const sh = shList[shIndex];
      const newTotalDeposited = Math.max(0, (Number(sh.Total_Deposited) || 0) - amount);
      const newBalance = newTotalDeposited - (Number(sh.Total_Withdrawn) || 0);
      const newShares = Math.floor(newBalance / CONFIG.SHARE_UNIT_PRICE);
      const shRow = shIndex + 2;
      shSheet.getRange(shRow, 8).setValue(newTotalDeposited);
      shSheet.getRange(shRow, 10).setValue(newBalance);
      shSheet.getRange(shRow, 11).setValue(newShares);
      shSheet.getRange(shRow, 12).setValue(newShares * CONFIG.SHARE_UNIT_PRICE);
    }

    // Delete matching transaction row
    const txnSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);
    const txnList = sheetToJSON(txnSheet);
    const txnIdx = txnList.findIndex(t => t.Type === 'DEPOSIT' && (t.Reference_No === dep.Reference_No || t.Reference_No === depositId || (t.Entity_ID === shId && Math.abs(Number(t.Amount) - amount) < 0.01)));
    if (txnIdx !== -1) {
      txnSheet.deleteRow(txnIdx + 2);
    }

    logAudit('DELETE_DEPOSIT', 'Deposits', depositId, 'Admin', `Deposit ${depositId} of ৳ ${amount} deleted/reversed for ${dep.Shareholder_Name}`);
    return { success: true, message: `Deposit ${depositId} deleted. ৳ ${amount.toLocaleString()} reversed from balance.` };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * WITHDRAWAL MANAGEMENT
 * ============================================================================
 */
function getWithdrawals() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS);
  return { success: true, data: sheetToJSON(sheet).reverse() };
}

function addWithdrawal(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const amount = Number(data.Amount);
    if (!amount || amount <= 0) {
      return { success: false, error: 'Withdrawal amount must be a positive number.' };
    }

    const ss = getDB();
    const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const shList = sheetToJSON(shSheet);
    const shIndex = shList.findIndex(s => s.Shareholder_ID === data.Shareholder_ID);

    if (shIndex === -1) {
      return { success: false, error: 'Invalid Shareholder ID selected.' };
    }

    const sh = shList[shIndex];
    const rowNumber = shIndex + 2;

    const currentDeposited = Number(sh.Total_Deposited) || 0;
    const currentWithdrawn = Number(sh.Total_Withdrawn) || 0;
    const currentAvailable = currentDeposited - currentWithdrawn;

    // Strict validation: Never allow withdrawal exceeding available balance
    if (amount > currentAvailable) {
      return {
        success: false,
        error: `Insufficient balance! Shareholder ${sh.Full_Name} has only ৳ ${currentAvailable.toLocaleString()} available.`
      };
    }

    const newTotalWithdrawn = currentWithdrawn + amount;
    const newAvailableBalance = currentDeposited - newTotalWithdrawn;
    const newShares = Math.floor(newAvailableBalance / CONFIG.SHARE_UNIT_PRICE);
    const newShareValue = newShares * CONFIG.SHARE_UNIT_PRICE;

    // Update Shareholder
    shSheet.getRange(rowNumber, 9).setValue(newTotalWithdrawn);
    shSheet.getRange(rowNumber, 10).setValue(newAvailableBalance);
    shSheet.getRange(rowNumber, 11).setValue(newShares);
    shSheet.getRange(rowNumber, 12).setValue(newShareValue);

    // Record Withdrawal
    const wthSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS);
    const wthId = getNextID(wthSheet, 'WTH', 3001);
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const wthDate = data.Withdrawal_Date || Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');

    wthSheet.appendRow([
      wthId,
      sh.Shareholder_ID,
      sh.Full_Name,
      amount,
      wthDate,
      data.Reference_No || '',
      data.Notes || '',
      now
    ]);

    // Central Transaction
    recordTransaction('WITHDRAWAL', 'Shareholder Withdrawal', 'Shareholder', sh.Shareholder_ID, sh.Full_Name, amount, 'OUT', data.Reference_No, data.Notes, wthDate);
    logAudit('CREATE_WITHDRAWAL', 'Withdrawals', wthId, 'Admin', `Withdrawal of ৳ ${amount} processed for ${sh.Full_Name}`);

    return {
      success: true,
      message: `Withdrawal of ৳ ${amount.toLocaleString()} processed successfully! Remaining shares: ${newShares}.`,
      withdrawalId: wthId
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function updateWithdrawal(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const wthId = data.Withdrawal_ID;
    const newAmount = Number(data.Amount);
    if (!wthId) {
      return { success: false, error: 'Withdrawal ID is required for editing.' };
    }
    if (!newAmount || newAmount <= 0) {
      return { success: false, error: 'Withdrawal amount must be a positive number.' };
    }

    const ss = getDB();
    const wthSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS);
    const wthList = sheetToJSON(wthSheet);
    const wthIndex = wthList.findIndex(w => w.Withdrawal_ID === wthId);

    if (wthIndex === -1) {
      return { success: false, error: 'Withdrawal record not found.' };
    }

    const oldWth = wthList[wthIndex];
    const oldAmount = Number(oldWth.Amount) || 0;
    const oldShId = oldWth.Shareholder_ID;
    const newShId = data.Shareholder_ID || oldShId;

    const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const shList = sheetToJSON(shSheet);
    const newShIndex = shList.findIndex(s => s.Shareholder_ID === newShId);
    if (newShIndex === -1) {
      return { success: false, error: 'Target Shareholder not found.' };
    }
    const newSh = shList[newShIndex];

    const currentDeposited = Number(newSh.Total_Deposited) || 0;
    const currentWithdrawn = Number(newSh.Total_Withdrawn) || 0;
    const adjustedWithdrawn = (oldShId === newShId) ? (currentWithdrawn - oldAmount + newAmount) : (currentWithdrawn + newAmount);
    if (adjustedWithdrawn > currentDeposited) {
      return { success: false, error: `Withdrawal exceeds available balance (Available: ৳ ${(currentDeposited - (currentWithdrawn - (oldShId === newShId ? oldAmount : 0))).toLocaleString()})` };
    }

    const wthRowNumber = wthIndex + 2;
    const newDate = data.Withdrawal_Date || oldWth.Withdrawal_Date;
    const newRef = (data.Reference_No !== undefined) ? data.Reference_No : oldWth.Reference_No;
    const newNotes = (data.Notes !== undefined) ? data.Notes : oldWth.Notes;

    wthSheet.getRange(wthRowNumber, 2).setValue(newSh.Shareholder_ID);
    wthSheet.getRange(wthRowNumber, 3).setValue(newSh.Full_Name);
    wthSheet.getRange(wthRowNumber, 4).setValue(newAmount);
    wthSheet.getRange(wthRowNumber, 5).setValue(newDate);
    wthSheet.getRange(wthRowNumber, 6).setValue(newRef);
    wthSheet.getRange(wthRowNumber, 7).setValue(newNotes);

    if (oldShId === newShId) {
      const newBal = currentDeposited - adjustedWithdrawn;
      const newShares = Math.floor(newBal / CONFIG.SHARE_UNIT_PRICE);
      const shRow = newShIndex + 2;
      shSheet.getRange(shRow, 9).setValue(adjustedWithdrawn);
      shSheet.getRange(shRow, 10).setValue(newBal);
      shSheet.getRange(shRow, 11).setValue(newShares);
      shSheet.getRange(shRow, 12).setValue(newShares * CONFIG.SHARE_UNIT_PRICE);
    } else {
      const oldShIndex = shList.findIndex(s => s.Shareholder_ID === oldShId);
      if (oldShIndex !== -1) {
        const oldSh = shList[oldShIndex];
        const restoredWithdrawn = Math.max(0, (Number(oldSh.Total_Withdrawn) || 0) - oldAmount);
        const restoredBal = (Number(oldSh.Total_Deposited) || 0) - restoredWithdrawn;
        const restoredShares = Math.floor(restoredBal / CONFIG.SHARE_UNIT_PRICE);
        const oldRow = oldShIndex + 2;
        shSheet.getRange(oldRow, 9).setValue(restoredWithdrawn);
        shSheet.getRange(oldRow, 10).setValue(restoredBal);
        shSheet.getRange(oldRow, 11).setValue(restoredShares);
        shSheet.getRange(oldRow, 12).setValue(restoredShares * CONFIG.SHARE_UNIT_PRICE);
      }
      const newBal = currentDeposited - adjustedWithdrawn;
      const newShares = Math.floor(newBal / CONFIG.SHARE_UNIT_PRICE);
      const newRow = newShIndex + 2;
      shSheet.getRange(newRow, 9).setValue(adjustedWithdrawn);
      shSheet.getRange(newRow, 10).setValue(newBal);
      shSheet.getRange(newRow, 11).setValue(newShares);
      shSheet.getRange(newRow, 12).setValue(newShares * CONFIG.SHARE_UNIT_PRICE);
    }

    const txnSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);
    const txnList = sheetToJSON(txnSheet);
    const txnIdx = txnList.findIndex(t => t.Type === 'WITHDRAWAL' && (t.Reference_No === oldWth.Reference_No || t.Reference_No === wthId || (t.Entity_ID === oldShId && Math.abs(Number(t.Amount) - oldAmount) < 0.01)));
    if (txnIdx !== -1) {
      const tRow = txnIdx + 2;
      txnSheet.getRange(tRow, 2).setValue(newDate);
      txnSheet.getRange(tRow, 6).setValue(newSh.Shareholder_ID);
      txnSheet.getRange(tRow, 7).setValue(newSh.Full_Name);
      txnSheet.getRange(tRow, 8).setValue(newAmount);
      txnSheet.getRange(tRow, 10).setValue(newRef);
      txnSheet.getRange(tRow, 11).setValue(newNotes);
    }

    logAudit('UPDATE_WITHDRAWAL', 'Withdrawals', wthId, 'Admin', `Withdrawal ${wthId} updated: ৳ ${oldAmount} -> ৳ ${newAmount}`);
    return { success: true, message: `Withdrawal ${wthId} updated successfully!` };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteWithdrawal(withdrawalId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    if (!withdrawalId) return { success: false, error: 'Withdrawal ID required.' };

    const ss = getDB();
    const wthSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS);
    const wthList = sheetToJSON(wthSheet);
    const wthIndex = wthList.findIndex(w => w.Withdrawal_ID === withdrawalId);

    if (wthIndex === -1) return { success: false, error: 'Withdrawal record not found.' };

    const wth = wthList[wthIndex];
    const amount = Number(wth.Amount) || 0;
    const shId = wth.Shareholder_ID;

    // Delete withdrawal row
    wthSheet.deleteRow(wthIndex + 2);

    // Reverse shareholder balance & shares
    const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const shList = sheetToJSON(shSheet);
    const shIndex = shList.findIndex(s => s.Shareholder_ID === shId);
    if (shIndex !== -1) {
      const sh = shList[shIndex];
      const newTotalWithdrawn = Math.max(0, (Number(sh.Total_Withdrawn) || 0) - amount);
      const newBalance = (Number(sh.Total_Deposited) || 0) - newTotalWithdrawn;
      const newShares = Math.floor(newBalance / CONFIG.SHARE_UNIT_PRICE);
      const shRow = shIndex + 2;
      shSheet.getRange(shRow, 9).setValue(newTotalWithdrawn);
      shSheet.getRange(shRow, 10).setValue(newBalance);
      shSheet.getRange(shRow, 11).setValue(newShares);
      shSheet.getRange(shRow, 12).setValue(newShares * CONFIG.SHARE_UNIT_PRICE);
    }

    // Delete matching transaction row
    const txnSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);
    const txnList = sheetToJSON(txnSheet);
    const txnIdx = txnList.findIndex(t => t.Type === 'WITHDRAWAL' && (t.Reference_No === wth.Reference_No || t.Reference_No === withdrawalId || (t.Entity_ID === shId && Math.abs(Number(t.Amount) - amount) < 0.01)));
    if (txnIdx !== -1) {
      txnSheet.deleteRow(txnIdx + 2);
    }

    logAudit('DELETE_WITHDRAWAL', 'Withdrawals', withdrawalId, 'Admin', `Withdrawal ${withdrawalId} of ৳ ${amount} deleted/reversed for ${wth.Shareholder_Name}`);
    return { success: true, message: `Withdrawal ${withdrawalId} deleted. ৳ ${amount.toLocaleString()} restored to balance.` };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * BORROWER MANAGEMENT
 * ============================================================================
 */
function getBorrowers() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.BORROWERS);
  return { success: true, data: sheetToJSON(sheet) };
}

function addBorrower(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.BORROWERS);

    if (!data.Full_Name || !data.Borrower_Type) {
      return { success: false, error: 'Borrower Name and Borrower Type are required.' };
    }

    const id = getNextID(sheet, 'BR', 1001);
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const regDate = data.Registration_Date || Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');

    sheet.appendRow([
      id,
      data.Borrower_Type,
      data.Full_Name,
      data.Phone || '',
      data.Email || '',
      data.Address || '',
      data.NID_Or_Reg_No || '',
      data.Contact_Person || '',
      regDate,
      data.Status || 'Active',
      data.Notes || '',
      now
    ]);

    logAudit('CREATE_BORROWER', 'Borrowers', id, 'Admin', `Added ${data.Borrower_Type}: ${data.Full_Name}`);

    return { success: true, message: 'Borrower registered successfully!', id: id };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function updateBorrower(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.BORROWERS);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, error: 'No borrowers found' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let rowIndex = -1;
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === data.Borrower_ID) {
        rowIndex = i + 2;
        break;
      }
    }

    if (rowIndex === -1) {
      return { success: false, error: 'Borrower not found' };
    }

    sheet.getRange(rowIndex, 2).setValue(data.Borrower_Type);
    sheet.getRange(rowIndex, 3).setValue(data.Full_Name || '');
    sheet.getRange(rowIndex, 4).setValue(data.Phone || '');
    sheet.getRange(rowIndex, 5).setValue(data.Email || '');
    sheet.getRange(rowIndex, 6).setValue(data.Address || '');
    sheet.getRange(rowIndex, 7).setValue(data.NID_Or_Reg_No || '');
    sheet.getRange(rowIndex, 8).setValue(data.Contact_Person || '');
    sheet.getRange(rowIndex, 10).setValue(data.Status || 'Active');
    sheet.getRange(rowIndex, 11).setValue(data.Notes || '');

    logAudit('UPDATE_BORROWER', 'Borrowers', data.Borrower_ID, 'Admin', `Updated details for ${data.Full_Name}`);

    return { success: true, message: 'Borrower details updated successfully!' };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * LOAN MANAGEMENT (0% Interest, Validated Across All Sheets)
 * ============================================================================
 */
function normalizeIsoDate_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  const match = str.match(/^(\d{4}-\d{2}-\d{2})/);
  if (match) return match[1];
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
  }
  return '';
}

function addMonthsClamped_(isoDateStr, monthsOffset) {
  const parts = String(isoDateStr).split('-').map(Number);
  if (parts.length !== 3 || parts.some(isNaN)) return isoDateStr;
  const totalMonths = (parts[0] * 12) + (parts[1] - 1) + monthsOffset;
  const targetYear = Math.floor(totalMonths / 12);
  const targetMonth = totalMonths % 12;
  const maxDay = new Date(targetYear, targetMonth + 1, 0).getDate();
  const clampedDay = Math.min(parts[2], maxDay);
  return `${targetYear}-${String(targetMonth + 1).padStart(2, '0')}-${String(clampedDay).padStart(2, '0')}`;
}

function validateLoanPayload_(ss, data, existingLoan) {
  const amount = Number(data.Loan_Amount);
  const duration = parseInt(data.Duration_Months, 10);
  const borrowerId = String(data.Borrower_ID || '').trim();

  if (!borrowerId) {
    return { valid: false, error: 'Please select a valid borrower.' };
  }
  if (!isFinite(amount) || amount <= 0) {
    return { valid: false, error: 'Loan amount must be greater than zero.' };
  }
  if (isNaN(duration) || duration < 1 || duration > 120) {
    return { valid: false, error: 'Repayment duration must be between 1 and 120 months.' };
  }

  const loanDate = normalizeIsoDate_(data.Loan_Date || new Date());
  const firstInstDate = normalizeIsoDate_(data.First_Installment_Date || loanDate);
  if (!loanDate || !firstInstDate) {
    return { valid: false, error: 'Valid disbursement and first repayment dates are required.' };
  }
  if (firstInstDate < loanDate) {
    return { valid: false, error: 'First repayment date cannot be earlier than the loan disbursement date.' };
  }

  const brSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.BORROWERS);
  const brList = sheetToJSON(brSheet);
  const borrower = brList.find(b => b.Borrower_ID === borrowerId);
  if (!borrower) {
    return { valid: false, error: 'Selected borrower does not exist in the Borrowers sheet.' };
  }

  if (existingLoan) {
    const totalPaid = Number(existingLoan.Total_Paid) || 0;
    if (amount < totalPaid) {
      return {
        valid: false,
        error: `New loan amount (৳ ${amount.toLocaleString()}) cannot be less than already repaid amount (৳ ${totalPaid.toLocaleString()}).`
      };
    }
  }

  return {
    valid: true,
    borrower,
    amount,
    duration,
    loanDate,
    firstInstDate
  };
}

function buildLoanScheduleRows_(loanId, borrower, amount, duration, firstInstDate, totalPaidPool, paidMeta) {
  const reg = Math.floor(amount / duration);
  const last = amount - (reg * (duration - 1));
  let pool = Number(totalPaidPool) || 0;
  const rows = [];

  for (let i = 1; i <= duration; i++) {
    const instId = `${loanId}-INS-${String(i).padStart(2, '0')}`;
    const dueDateFormatted = addMonthsClamped_(firstInstDate, i - 1);
    const dueAmount = (i === duration) ? last : reg;
    const paidHere = Math.min(dueAmount, Math.max(0, pool));
    pool -= paidHere;
    const balanceDue = Math.max(0, dueAmount - paidHere);
    const status = balanceDue === 0 ? 'Paid' : (paidHere > 0 ? 'Partially Paid' : 'Pending');

    rows.push([
      instId,
      loanId,
      borrower.Borrower_ID,
      borrower.Full_Name,
      i,
      dueDateFormatted,
      dueAmount,
      paidHere,
      balanceDue,
      status,
      paidHere > 0 && paidMeta ? (paidMeta.Payment_Date || '') : '',
      paidHere > 0 && paidMeta ? (paidMeta.Reference_No || '') : ''
    ]);
  }
  return rows;
}

function deleteMatchingRowsBottomUp_(sheet, rowsData, predicateFn) {
  let deleted = 0;
  for (let i = rowsData.length - 1; i >= 0; i--) {
    if (predicateFn(rowsData[i], i)) {
      sheet.deleteRow(i + 2);
      deleted++;
    }
  }
  return deleted;
}

function getLoans() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS);
  return { success: true, data: sheetToJSON(sheet).reverse() };
}

function addLoan(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    const check = validateLoanPayload_(ss, data, null);
    if (!check.valid) {
      return { success: false, error: check.error };
    }

    const { borrower, amount, duration, loanDate, firstInstDate } = check;
    const loanSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS);
    const instSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS);

    const loanId = getNextID(loanSheet, 'LN', 4001);
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const regularInstallment = Math.floor(amount / duration);

    loanSheet.appendRow([
      loanId,
      borrower.Borrower_ID,
      borrower.Full_Name,
      borrower.Borrower_Type || 'Outside Individual',
      amount,
      loanDate,
      duration,
      regularInstallment,
      firstInstDate,
      0,                  // Total_Paid
      amount,             // Remaining_Amount
      'Active',           // Loan_Status
      data.Notes || '',
      now
    ]);

    // Generate validated installment rows cleanly in one batch write
    const scheduleRows = buildLoanScheduleRows_(loanId, borrower, amount, duration, firstInstDate, 0, null);
    if (scheduleRows.length > 0) {
      const startRow = instSheet.getLastRow() + 1;
      instSheet.getRange(startRow, 1, scheduleRows.length, 12).setValues(scheduleRows);
    }

    // Record Central Transaction for Loan Disbursement
    recordTransaction('LOAN_DISBURSEMENT', '0% Interest Loan', borrower.Borrower_Type || 'Borrower', borrower.Borrower_ID, borrower.Full_Name, amount, 'OUT', loanId, `Disbursement of 0% interest loan for ${duration} months`, loanDate);
    logAudit('CREATE_LOAN', 'Loans', loanId, 'Admin', `Disbursed ৳ ${amount} loan to ${borrower.Full_Name} for ${duration} months`);

    return {
      success: true,
      message: `Loan ${loanId} created successfully for ৳ ${amount.toLocaleString()} (${duration} months).`,
      loanId: loanId
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function updateLoan(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const loanId = String(data.Loan_ID || '').trim();
    if (!loanId) {
      return { success: false, error: 'Loan ID is required for editing.' };
    }

    const ss = getDB();
    const loanSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS);
    const instSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS);
    const paySheet = ss.getSheetByName(CONFIG.SHEET_NAMES.PAYMENTS);
    const txnSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);

    const loanList = sheetToJSON(loanSheet);
    const loanIndex = loanList.findIndex(l => l.Loan_ID === loanId);
    if (loanIndex === -1) {
      return { success: false, error: 'Loan record not found.' };
    }

    const oldLoan = loanList[loanIndex];
    const check = validateLoanPayload_(ss, data, oldLoan);
    if (!check.valid) {
      return { success: false, error: check.error };
    }

    const { borrower, amount, duration, loanDate, firstInstDate } = check;
    const oldAmount = Number(oldLoan.Loan_Amount) || 0;
    const oldDuration = parseInt(oldLoan.Duration_Months, 10) || 1;
    const oldBorrowerId = oldLoan.Borrower_ID;
    const oldFirstInstDate = normalizeIsoDate_(oldLoan.First_Installment_Date);
    const totalPaid = Number(oldLoan.Total_Paid) || 0;

    const regularInstallment = Math.floor(amount / duration);
    const newRemaining = Math.max(0, amount - totalPaid);
    const requestedStatus = (data.Loan_Status === 'Defaulted') ? 'Defaulted' : 'Active';
    const newStatus = (newRemaining === 0) ? 'Completed' : requestedStatus;
    const newNotes = (data.Notes !== undefined) ? String(data.Notes) : (oldLoan.Notes || '');

    // Update Loans row (columns 2..13) in one atomic range write
    const loanRow = loanIndex + 2;
    loanSheet.getRange(loanRow, 2, 1, 12).setValues([[
      borrower.Borrower_ID,
      borrower.Full_Name,
      borrower.Borrower_Type || 'Outside Individual',
      amount,
      loanDate,
      duration,
      regularInstallment,
      firstInstDate,
      totalPaid,
      newRemaining,
      newStatus,
      newNotes
    ]]);

    // Sync Loan_Installments
    const instList = sheetToJSON(instSheet);
    const loanInstCount = instList.filter(i => i.Loan_ID === loanId).length;
    const scheduleChanged = (Math.abs(amount - oldAmount) > 0.001) ||
      (duration !== oldDuration) ||
      (firstInstDate !== oldFirstInstDate) ||
      loanInstCount === 0;

    const payList = sheetToJSON(paySheet);
    const loanPayments = payList.filter(p => p.Loan_ID === loanId);

    if (!scheduleChanged) {
      // Only Borrower/Loan_Date/Notes changed: update Borrower_ID & Borrower_Name in place
      if (oldBorrowerId !== borrower.Borrower_ID || oldLoan.Borrower_Name !== borrower.Full_Name) {
        instList.forEach((ins, idx) => {
          if (ins.Loan_ID === loanId) {
            instSheet.getRange(idx + 2, 3, 1, 2).setValues([[borrower.Borrower_ID, borrower.Full_Name]]);
          }
        });
      }
    } else {
      // Delete existing installments bottom-to-top and regenerate validated schedule preserving Total_Paid
      deleteMatchingRowsBottomUp_(instSheet, instList, ins => ins.Loan_ID === loanId);
      const latestPay = loanPayments.length > 0 ? loanPayments[loanPayments.length - 1] : null;
      const newSchedule = buildLoanScheduleRows_(loanId, borrower, amount, duration, firstInstDate, totalPaid, latestPay);
      if (newSchedule.length > 0) {
        const startRow = instSheet.getLastRow() + 1;
        instSheet.getRange(startRow, 1, newSchedule.length, 12).setValues(newSchedule);
      }
    }

    // Sync Borrower info on Loan_Payments rows
    if (oldBorrowerId !== borrower.Borrower_ID || oldLoan.Borrower_Name !== borrower.Full_Name) {
      payList.forEach((p, idx) => {
        if (p.Loan_ID === loanId) {
          paySheet.getRange(idx + 2, 3, 1, 2).setValues([[borrower.Borrower_ID, borrower.Full_Name]]);
        }
      });
    }

    // Sync Central Transactions Ledger (LOAN_DISBURSEMENT and linked LOAN_REPAYMENT entries)
    const txnList = sheetToJSON(txnSheet);
    const disbTxnIdx = txnList.findIndex(t =>
      t.Type === 'LOAN_DISBURSEMENT' &&
      (String(t.Reference_No).trim() === loanId ||
        (t.Entity_ID === oldBorrowerId && Math.abs(Number(t.Amount) - oldAmount) < 0.01))
    );
    if (disbTxnIdx !== -1) {
      const tRow = disbTxnIdx + 2;
      txnSheet.getRange(tRow, 2).setValue(loanDate);
      txnSheet.getRange(tRow, 5, 1, 4).setValues([[
        borrower.Borrower_Type || 'Borrower',
        borrower.Borrower_ID,
        borrower.Full_Name,
        amount
      ]]);
      txnSheet.getRange(tRow, 10, 1, 2).setValues([[
        loanId,
        `Disbursement of 0% interest loan for ${duration} months`
      ]]);
    } else {
      recordTransaction('LOAN_DISBURSEMENT', '0% Interest Loan', borrower.Borrower_Type || 'Borrower', borrower.Borrower_ID, borrower.Full_Name, amount, 'OUT', loanId, `Disbursement of 0% interest loan for ${duration} months`, loanDate);
    }

    if (oldBorrowerId !== borrower.Borrower_ID || oldLoan.Borrower_Name !== borrower.Full_Name) {
      const paymentKeys = loanPayments.map(p => String(p.Payment_ID || '').trim());
      txnList.forEach((t, idx) => {
        if (
          t.Type === 'LOAN_REPAYMENT' &&
          t.Entity_ID === oldBorrowerId &&
          (String(t.Notes).indexOf(loanId) !== -1 || paymentKeys.indexOf(String(t.Reference_No).trim()) !== -1)
        ) {
          txnSheet.getRange(idx + 2, 5, 1, 3).setValues([[
            borrower.Borrower_Type || 'Borrower',
            borrower.Borrower_ID,
            borrower.Full_Name
          ]]);
        }
      });
    }

    logAudit(
      'UPDATE_LOAN',
      'Loans',
      loanId,
      'Admin',
      `Updated loan ${loanId}: ${oldLoan.Borrower_Name} (৳ ${oldAmount}) -> ${borrower.Full_Name} (৳ ${amount}, ${duration} mos)`
    );

    return {
      success: true,
      message: `Loan ${loanId} updated and validated across Loans, Schedules & Ledger!`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteLoan(loanId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const targetId = String(loanId || '').trim();
    if (!targetId) return { success: false, error: 'Loan ID is required.' };

    const ss = getDB();
    const loanSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS);
    const instSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS);
    const paySheet = ss.getSheetByName(CONFIG.SHEET_NAMES.PAYMENTS);
    const txnSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);

    const loanList = sheetToJSON(loanSheet);
    const loanIndex = loanList.findIndex(l => l.Loan_ID === targetId);
    if (loanIndex === -1) {
      return { success: false, error: 'Loan record not found.' };
    }

    const loan = loanList[loanIndex];
    const loanAmount = Number(loan.Loan_Amount) || 0;
    const borrowerId = loan.Borrower_ID;
    const loanDateIso = normalizeIsoDate_(loan.Loan_Date);

    // 1. Delete Loan row
    loanSheet.deleteRow(loanIndex + 2);

    // 2. Cascade delete Loan_Installments (bottom-to-top)
    const instList = sheetToJSON(instSheet);
    const deletedInst = deleteMatchingRowsBottomUp_(instSheet, instList, ins => ins.Loan_ID === targetId);

    // 3. Collect and delete Loan_Payments (bottom-to-top)
    const payList = sheetToJSON(paySheet);
    const matchingPays = payList.filter(p => p.Loan_ID === targetId);
    const deletedPays = deleteMatchingRowsBottomUp_(paySheet, payList, p => p.Loan_ID === targetId);

    // 4. Cascade delete matching Disbursement & Repayment entries in Transactions
    const txnList = sheetToJSON(txnSheet);
    deleteMatchingRowsBottomUp_(txnSheet, txnList, t => {
      if (t.Type === 'LOAN_DISBURSEMENT') {
        return String(t.Reference_No).trim() === targetId ||
          (t.Entity_ID === borrowerId && Math.abs(Number(t.Amount) - loanAmount) < 0.01 && normalizeIsoDate_(t.Date) === loanDateIso);
      }
      if (t.Type === 'LOAN_REPAYMENT' && t.Entity_ID === borrowerId) {
        if (String(t.Notes).indexOf(targetId) !== -1) return true;
        return matchingPays.some(p =>
          (String(p.Payment_ID).trim() && String(t.Reference_No).trim() === String(p.Payment_ID).trim()) ||
          (String(p.Reference_No).trim() && String(t.Reference_No).trim() === String(p.Reference_No).trim() && Math.abs(Number(t.Amount) - Number(p.Amount_Paid)) < 0.01)
        );
      }
      return false;
    });

    logAudit(
      'DELETE_LOAN',
      'Loans',
      targetId,
      'Admin',
      `Deleted loan ${targetId} (৳ ${loanAmount}) for ${loan.Borrower_Name} with ${deletedInst} installments and ${deletedPays} payment receipts`
    );

    return {
      success: true,
      message: `Loan ${targetId} deleted. Removed ${deletedInst} schedule rows, ${deletedPays} payment receipts & synced ledger.`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Full Cross-Sheet Integrity Validation & Synchronization Utility
 */
function validateDatabaseIntegrity() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    initializeDatabase();

    const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
    const depList = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS));
    const wthList = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS));
    const loanSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS);
    const loanList = sheetToJSON(loanSheet);
    const instList = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS));
    const payList = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.PAYMENTS));

    let fixedShareholders = 0;
    let fixedLoans = 0;
    const warnings = [];

    // 1. Validate & sync Shareholders from Deposits + Withdrawals
    const shList = sheetToJSON(shSheet);
    shList.forEach((sh, idx) => {
      const calcDep = depList.filter(d => d.Shareholder_ID === sh.Shareholder_ID).reduce((s, d) => s + (Number(d.Amount) || 0), 0);
      const calcWth = wthList.filter(w => w.Shareholder_ID === sh.Shareholder_ID).reduce((s, w) => s + (Number(w.Amount) || 0), 0);
      const effDep = depList.length > 0 ? calcDep : (Number(sh.Total_Deposited) || 0);
      const effWth = wthList.length > 0 ? calcWth : (Number(sh.Total_Withdrawn) || 0);
      const calcBal = effDep - effWth;
      const calcShares = Math.floor(Math.max(0, calcBal) / CONFIG.SHARE_UNIT_PRICE);
      const calcShareVal = calcShares * CONFIG.SHARE_UNIT_PRICE;

      if (
        Number(sh.Total_Deposited) !== effDep ||
        Number(sh.Total_Withdrawn) !== effWth ||
        Number(sh.Available_Balance) !== calcBal ||
        Number(sh.Number_Of_Shares) !== calcShares
      ) {
        const r = idx + 2;
        shSheet.getRange(r, 8, 1, 5).setValues([[effDep, effWth, calcBal, calcShares, calcShareVal]]);
        fixedShareholders++;
      }
    });

    // 2. Validate & sync Loans from Payments / Installments
    const validLoanIds = {};
    loanList.forEach((ln, idx) => {
      validLoanIds[ln.Loan_ID] = true;
      const loanAmt = Number(ln.Loan_Amount) || 0;
      const paySum = payList.filter(p => p.Loan_ID === ln.Loan_ID).reduce((s, p) => s + (Number(p.Amount_Paid) || 0), 0);
      const instSum = instList.filter(i => i.Loan_ID === ln.Loan_ID).reduce((s, i) => s + (Number(i.Paid_Amount) || 0), 0);
      const calcPaid = paySum > 0 ? paySum : (instSum > 0 ? instSum : (Number(ln.Total_Paid) || 0));
      const calcRem = Math.max(0, loanAmt - calcPaid);
      const calcStatus = (calcRem === 0 && loanAmt > 0) ? 'Completed' : (ln.Loan_Status === 'Defaulted' ? 'Defaulted' : 'Active');

      if (
        Number(ln.Total_Paid) !== calcPaid ||
        Number(ln.Remaining_Amount) !== calcRem ||
        ln.Loan_Status !== calcStatus
      ) {
        loanSheet.getRange(idx + 2, 10, 1, 3).setValues([[calcPaid, calcRem, calcStatus]]);
        fixedLoans++;
      }
    });

    // 3. Check for orphan installments or payments
    const orphanInsts = instList.filter(i => !validLoanIds[i.Loan_ID]).length;
    const orphanPays = payList.filter(p => !validLoanIds[p.Loan_ID]).length;
    if (orphanInsts > 0) warnings.push(`${orphanInsts} orphaned installment row(s) without parent Loan ID.`);
    if (orphanPays > 0) warnings.push(`${orphanPays} orphaned payment row(s) without parent Loan ID.`);

    logAudit('VALIDATE_DB', 'SYSTEM', 'SYS-VAL', 'Admin', `Validated sheets: fixed ${fixedShareholders} shareholders, ${fixedLoans} loans; warnings=${warnings.length}`);

    return {
      success: true,
      message: `Google Sheets validated! Synced ${fixedShareholders} shareholder(s) & ${fixedLoans} loan(s).${warnings.length ? ' Warnings: ' + warnings.join(' ') : ' Zero integrity errors.'}`,
      data: { fixedShareholders, fixedLoans, warnings }
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getLoanDetails(loanId) {
  const ss = getDB();
  const loans = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS));
  const loan = loans.find(l => l.Loan_ID === loanId);
  if (!loan) return { success: false, error: 'Loan record not found' };

  const installments = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS))
    .filter(ins => ins.Loan_ID === loanId)
    .sort((a, b) => Number(a.Installment_Number) - Number(b.Installment_Number));

  const payments = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.PAYMENTS))
    .filter(p => p.Loan_ID === loanId)
    .reverse();

  return {
    success: true,
    data: {
      loan,
      installments,
      payments
    }
  };
}

/**
 * ============================================================================
 * INSTALLMENT & PAYMENT MANAGEMENT
 * ============================================================================
 */
function getInstallments() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS);
  const rows = sheetToJSON(sheet);

  // Check and dynamically tag overdue installments
  const today = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
  rows.forEach(row => {
    if (row.Status !== 'Paid' && row.Due_Date < today) {
      row.Is_Overdue = true;
      if (row.Status === 'Pending') {
        row.Status = 'Overdue';
      }
    } else {
      row.Is_Overdue = false;
    }
  });

  return { success: true, data: rows };
}

function recordInstallmentPayment(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const amountPaid = Number(data.Amount_Paid);
    if (!amountPaid || amountPaid <= 0) {
      return { success: false, error: 'Payment amount must be greater than zero.' };
    }

    const ss = getDB();
    const instSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS);
    const loanSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS);
    const paySheet = ss.getSheetByName(CONFIG.SHEET_NAMES.PAYMENTS);

    const instList = sheetToJSON(instSheet);
    const targetInstIndex = instList.findIndex(i => i.Installment_ID === data.Installment_ID);
    if (targetInstIndex === -1) {
      return { success: false, error: 'Installment not found' };
    }

    const targetInst = instList[targetInstIndex];
    const instRow = targetInstIndex + 2;
    const loanId = targetInst.Loan_ID;

    // Find loan row
    const loanList = sheetToJSON(loanSheet);
    const loanIndex = loanList.findIndex(l => l.Loan_ID === loanId);
    if (loanIndex === -1) {
      return { success: false, error: 'Associated loan record not found.' };
    }
    const loan = loanList[loanIndex];
    const loanRow = loanIndex + 2;

    const paymentDate = data.Payment_Date || Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd');
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    // Calculate installment balance
    const currentInstPaid = Number(targetInst.Paid_Amount) || 0;
    const dueAmount = Number(targetInst.Due_Amount) || 0;
    const newInstPaid = currentInstPaid + amountPaid;
    const newInstBalance = Math.max(0, dueAmount - newInstPaid);

    let newStatus = 'Partially Paid';
    if (newInstBalance === 0) {
      newStatus = 'Paid';
    }

    // Update Installment Row: Paid_Amount (col 8), Balance_Due (col 9), Status (col 10), Paid_Date (col 11), Payment_Reference (col 12)
    instSheet.getRange(instRow, 8).setValue(newInstPaid);
    instSheet.getRange(instRow, 9).setValue(newInstBalance);
    instSheet.getRange(instRow, 10).setValue(newStatus);
    instSheet.getRange(instRow, 11).setValue(paymentDate);
    instSheet.getRange(instRow, 12).setValue(data.Reference_No || '');

    // Update Loan Row: Total_Paid (col 10), Remaining_Amount (col 11), Loan_Status (col 12)
    const newTotalLoanPaid = (Number(loan.Total_Paid) || 0) + amountPaid;
    const newRemainingAmount = Math.max(0, (Number(loan.Loan_Amount) || 0) - newTotalLoanPaid);
    const newLoanStatus = (newRemainingAmount === 0) ? 'Completed' : 'Active';

    loanSheet.getRange(loanRow, 10).setValue(newTotalLoanPaid);
    loanSheet.getRange(loanRow, 11).setValue(newRemainingAmount);
    loanSheet.getRange(loanRow, 12).setValue(newLoanStatus);

    // Record Payment
    const paymentId = getNextID(paySheet, 'PAY', 6001);
    paySheet.appendRow([
      paymentId,
      loanId,
      loan.Borrower_ID,
      loan.Borrower_Name,
      targetInst.Installment_ID,
      amountPaid,
      paymentDate,
      data.Reference_No || '',
      data.Notes || '',
      now
    ]);

    // Record Central Transaction
    recordTransaction('LOAN_REPAYMENT', 'Installment Collection', loan.Borrower_Type, loan.Borrower_ID, loan.Borrower_Name, amountPaid, 'IN', data.Reference_No || paymentId, `Installment #${targetInst.Installment_Number} Payment for Loan ${loanId}`, paymentDate);
    logAudit('RECORD_PAYMENT', 'Loan_Payments', paymentId, 'Admin', `Received ৳ ${amountPaid} payment for Loan ${loanId} (${newStatus})`);

    return {
      success: true,
      message: `Payment of ৳ ${amountPaid.toLocaleString()} recorded successfully! Installment status: ${newStatus}.`,
      paymentId: paymentId
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * TRANSACTIONS LEDGER
 * ============================================================================
 */
function getTransactions(filters) {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TRANSACTIONS);
  let rows = sheetToJSON(sheet).reverse();

  if (filters) {
    if (filters.type && filters.type !== 'ALL') {
      rows = rows.filter(r => r.Type === filters.type);
    }
    if (filters.direction && filters.direction !== 'ALL') {
      rows = rows.filter(r => r.Direction === filters.direction);
    }
    if (filters.dateFrom) {
      rows = rows.filter(r => r.Date >= filters.dateFrom);
    }
    if (filters.dateTo) {
      rows = rows.filter(r => r.Date <= filters.dateTo);
    }
    if (filters.search) {
      const q = filters.search.toLowerCase();
      rows = rows.filter(r => 
        String(r.Transaction_ID).toLowerCase().includes(q) ||
        String(r.Entity_Name).toLowerCase().includes(q) ||
        String(r.Reference_No).toLowerCase().includes(q)
      );
    }
  }

  return { success: true, data: rows };
}

/**
 * ============================================================================
 * REPORTS ENGINE
 * ============================================================================
 */
function getReportData(reportTypeOrParams, dateFrom, dateTo) {
  const ss = getDB();

  let reportType = reportTypeOrParams;
  let dFrom = dateFrom;
  let dTo = dateTo;

  if (typeof reportTypeOrParams === 'object' && reportTypeOrParams !== null) {
    reportType = reportTypeOrParams.type;
    dFrom = reportTypeOrParams.dateFrom;
    dTo = reportTypeOrParams.dateTo;
  }

  switch (reportType) {
    case 'shareholders': {
      const data = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS));
      return { success: true, data };
    }
    case 'deposits': {
      let data = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS));
      if (dFrom) data = data.filter(d => d.Deposit_Date >= dFrom);
      if (dTo) data = data.filter(d => d.Deposit_Date <= dTo);
      return { success: true, data };
    }
    case 'withdrawals': {
      let data = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS));
      if (dFrom) data = data.filter(w => w.Withdrawal_Date >= dFrom);
      if (dTo) data = data.filter(w => w.Withdrawal_Date <= dTo);
      return { success: true, data };
    }
    case 'loans': {
      let data = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS));
      if (dFrom) data = data.filter(l => l.Loan_Date >= dFrom);
      if (dTo) data = data.filter(l => l.Loan_Date <= dTo);
      return { success: true, data };
    }
    case 'borrowers': {
      const borrowers = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.BORROWERS));
      const loans = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS));
      
      const enriched = borrowers.map(b => {
        const bLoans = loans.filter(l => l.Borrower_ID === b.Borrower_ID);
        const totalBorrowed = bLoans.reduce((sum, l) => sum + (Number(l.Loan_Amount) || 0), 0);
        const totalRepaid = bLoans.reduce((sum, l) => sum + (Number(l.Total_Paid) || 0), 0);
        const currentBalance = totalBorrowed - totalRepaid;
        return {
          ...b,
          Total_Loans: bLoans.length,
          Total_Borrowed: totalBorrowed,
          Total_Repaid: totalRepaid,
          Current_Exposure: currentBalance
        };
      });
      return { success: true, data: enriched };
    }
    case 'installments': {
      let data = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS));
      if (dFrom) data = data.filter(i => i.Due_Date >= dFrom);
      if (dTo) data = data.filter(i => i.Due_Date <= dTo);
      return { success: true, data };
    }
    case 'outstanding': {
      const loans = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS));
      const outstanding = loans.filter(l => Number(l.Remaining_Amount) > 0);
      return { success: true, data: outstanding };
    }
    case 'financial_summary': {
      let deps = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS));
      let wths = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS));
      let loans = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.LOANS));
      let payments = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.PAYMENTS));

      if (dFrom) {
        deps = deps.filter(d => d.Deposit_Date >= dFrom);
        wths = wths.filter(w => w.Withdrawal_Date >= dFrom);
        loans = loans.filter(l => l.Loan_Date >= dFrom);
        payments = payments.filter(p => p.Payment_Date >= dFrom);
      }
      if (dTo) {
        deps = deps.filter(d => d.Deposit_Date <= dTo);
        wths = wths.filter(w => w.Withdrawal_Date <= dTo);
        loans = loans.filter(l => l.Loan_Date <= dTo);
        payments = payments.filter(p => p.Payment_Date <= dTo);
      }

      const depTotal = deps.reduce((s, x) => s + (Number(String(x.Amount || 0).replace(/[^0-9.-]+/g, '')) || 0), 0);
      const wthTotal = wths.reduce((s, x) => s + (Number(String(x.Amount || 0).replace(/[^0-9.-]+/g, '')) || 0), 0);
      const loanTotal = loans.reduce((s, x) => s + (Number(String(x.Loan_Amount || 0).replace(/[^0-9.-]+/g, '')) || 0), 0);
      const repayTotal = payments.reduce((s, x) => s + (Number(String(x.Amount_Paid || 0).replace(/[^0-9.-]+/g, '')) || 0), 0);

      const totalInflow = depTotal + repayTotal;
      const totalOutflow = wthTotal + loanTotal;

      return {
        success: true,
        data: {
          totalInflow,
          totalOutflow,
          netLiquidity: totalInflow - totalOutflow,
          breakdown: {
            deposits: depTotal,
            repayments: repayTotal,
            withdrawals: wthTotal,
            disbursements: loanTotal
          },
          transactionCount: deps.length + wths.length + loans.length + payments.length
        }
      };
    }
    case 'individual_member': {
      const memberId = (typeof reportTypeOrParams === 'object' && reportTypeOrParams !== null) ? reportTypeOrParams.memberId : null;
      const shList = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS));
      const member = shList.find(s => s.Shareholder_ID === memberId);
      if (!member) {
        return { success: false, error: 'Please choose a member from the dropdown.' };
      }
      let deps = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.DEPOSITS)).filter(d => d.Shareholder_ID === memberId);
      let wths = sheetToJSON(ss.getSheetByName(CONFIG.SHEET_NAMES.WITHDRAWALS)).filter(w => w.Shareholder_ID === memberId);
      if (dFrom) {
        deps = deps.filter(d => d.Deposit_Date >= dFrom);
        wths = wths.filter(w => w.Withdrawal_Date >= dFrom);
      }
      if (dTo) {
        deps = deps.filter(d => d.Deposit_Date <= dTo);
        wths = wths.filter(w => w.Withdrawal_Date <= dTo);
      }

      let ledger = [];
      deps.forEach(d => {
        ledger.push({
          Date: d.Deposit_Date,
          Transaction_ID: d.Deposit_ID,
          Type: 'DEPOSIT',
          Reference: d.Reference_No || '-',
          Notes: d.Notes || '-',
          Inflow: Number(d.Amount) || 0,
          Outflow: 0
        });
      });
      wths.forEach(w => {
        ledger.push({
          Date: w.Withdrawal_Date,
          Transaction_ID: w.Withdrawal_ID,
          Type: 'WITHDRAWAL',
          Reference: w.Reference_No || '-',
          Notes: w.Notes || '-',
          Inflow: 0,
          Outflow: Number(w.Amount) || 0
        });
      });
      ledger.sort((a, b) => (a.Date > b.Date ? 1 : -1));

      let running = 0;
      ledger.forEach(entry => {
        running += (entry.Inflow - entry.Outflow);
        entry.Balance = running;
      });

      return {
        success: true,
        data: {
          member,
          ledger,
          totalInflow: deps.reduce((s, x) => s + (Number(x.Amount) || 0), 0),
          totalOutflow: wths.reduce((s, x) => s + (Number(x.Amount) || 0), 0),
          netBalance: member.Available_Balance
        }
      };
    }
    default:
      return { success: false, error: 'Unknown report type requested' };
  }
}

/**
 * ============================================================================
 * SETTINGS API
 * ============================================================================
 */
function getSettings() {
  const ss = getDB();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SETTINGS);
  const rows = sheetToJSON(sheet);
  const map = {};
  rows.forEach(r => {
    map[r.Setting_Key] = r.Setting_Value;
  });
  return { success: true, data: map };
}

function updateSettings(settingsMap) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SETTINGS);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: false, error: 'Settings sheet is empty' };

    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      const key = keys[i][0];
      if (settingsMap[key] !== undefined) {
        sheet.getRange(i + 2, 2).setValue(settingsMap[key]);
      }
    }

    logAudit('UPDATE_SETTINGS', 'Settings', 'CONFIG', 'Admin', 'Updated platform configuration values');
    return { success: true, message: 'Settings saved successfully!' };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * SEED DEMO DATA (Optional Administrator Helper)
 * ============================================================================
 */
function seedDemoData() {
  initializeDatabase();
  const ss = getDB();

  // Check if shareholders already exist
  const shSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.SHAREHOLDERS);
  if (shSheet.getLastRow() > 1) {
    return { success: false, message: 'Database already contains data. Seeding skipped to preserve existing records.' };
  }

  // 1. Add Realistic Shareholders (Total Shares: 450 = ৳ 450,000 Capital)
  addShareholder({
    Full_Name: 'Mohammad Rafiqul Islam',
    Phone: '+880 1711-234567',
    Email: 'rafiqul.islam@gmail.com',
    Address: 'House 42, Road 11, Banani, Dhaka',
    NID_Number: '19822694580001234',
    Joining_Date: '2026-01-10',
    Number_Of_Shares: 150,
    Status: 'Active',
    Notes: 'Founding member and director'
  });

  addShareholder({
    Full_Name: 'Begum Shamsun Nahar',
    Phone: '+880 1819-876543',
    Email: 'nahar.shamsun@yahoo.com',
    Address: 'Flat 4B, Concord Tower, Dhanmondi, Dhaka',
    NID_Number: '19792694580005678',
    Joining_Date: '2026-02-01',
    Number_Of_Shares: 200,
    Status: 'Active',
    Notes: 'Senior investor'
  });

  addShareholder({
    Full_Name: 'Engr. Tanvir Ahmed',
    Phone: '+880 1912-334455',
    Email: 'tanvir.ahmed@primeconsult.com',
    Address: 'Plot 15, Sector 4, Uttara, Dhaka',
    NID_Number: '19882694580009988',
    Joining_Date: '2026-03-15',
    Number_Of_Shares: 100,
    Status: 'Active',
    Notes: 'Advisory committee'
  });

  // Sample capital withdrawal of ৳ 20,000
  addWithdrawal({
    Shareholder_ID: 'SH-1002',
    Amount: 20000,
    Withdrawal_Date: '2026-04-05',
    Reference_No: 'BANK-CHQ-1049',
    Notes: 'Partial share capital withdrawal'
  });

  // 2. Add Borrowers
  addBorrower({
    Borrower_Type: 'Company / Business',
    Full_Name: 'Apex Logistics & Transport LTD',
    Phone: '+880 1713-998877',
    Email: 'finance@apexlogistics-bd.com',
    Address: 'Tejgaon I/A, Dhaka',
    NID_Or_Reg_No: 'C-184920/2021',
    Contact_Person: 'Kazi Mahmudul Hasan (CFO)',
    Registration_Date: '2026-04-01',
    Status: 'Active',
    Notes: 'Fleet expansion loan application'
  });

  addBorrower({
    Borrower_Type: 'Outside Individual',
    Full_Name: 'Farhan Kabir Chowdhury',
    Phone: '+880 1612-445566',
    Email: 'farhan.kabir@outlook.com',
    Address: 'Mirpur DOHS, Road 6, Dhaka',
    NID_Or_Reg_No: '19902694580007711',
    Contact_Person: '',
    Registration_Date: '2026-04-10',
    Status: 'Active',
    Notes: 'Small enterprise trader'
  });

  // 3. Issue Realistic Loans within capital (Total Disbursed: ৳ 250,000)
  const loan1 = addLoan({
    Borrower_ID: 'BR-1001',
    Borrower_Name: 'Apex Logistics & Transport LTD',
    Borrower_Type: 'Company / Business',
    Loan_Amount: 150000,
    Loan_Date: '2026-04-15',
    Duration_Months: 6,
    First_Installment_Date: '2026-05-15',
    Notes: '0% Interest commercial transport loan'
  });

  const loan2 = addLoan({
    Borrower_ID: 'BR-1002',
    Borrower_Name: 'Farhan Kabir Chowdhury',
    Borrower_Type: 'Outside Individual',
    Loan_Amount: 100000,
    Loan_Date: '2026-05-01',
    Duration_Months: 5,
    First_Installment_Date: '2026-06-01',
    Notes: '0% Interest trade supply finance'
  });

  // 4. Record sample installment payment
  const instSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.INSTALLMENTS);
  const instData = sheetToJSON(instSheet);
  if (instData.length > 0) {
    const firstInst = instData[0];
    recordInstallmentPayment({
      Installment_ID: firstInst.Installment_ID,
      Amount_Paid: Number(firstInst.Due_Amount),
      Payment_Date: '2026-05-14',
      Reference_No: 'CHQ-778901',
      Notes: 'First monthly installment paid via Account Payee Cheque'
    });
  }

  return { success: true, message: 'Demo data seeded successfully with realistic Bangladeshi corporate financial records!' };
}

/**
 * ============================================================================
 * SECURE AUTHENTICATION & ACCESS CONTROL ENGINE
 * (Salted Iterated SHA-256, Cryptographic Tokens, Brute-Force Lockout)
 * ============================================================================
 */
function ensureUsersSheet_(ss) {
  return getOrCreateSheet(ss, CONFIG.SHEET_NAMES.USERS, [
    'User_ID', 'Username', 'Full_Name', 'Role', 'Password_Salt',
    'Password_Hash', 'Status', 'Created_At', 'Last_Login'
  ]);
}

function bytesToHex_(bytes) {
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function hashPassword_(password, salt) {
  let digest = String(password || '');
  const iterations = (CONFIG.AUTH && CONFIG.AUTH.HASH_ITERATIONS) || 250;
  for (let i = 0; i < iterations; i++) {
    const raw = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      salt + ':' + digest,
      Utilities.Charset.UTF_8
    );
    digest = bytesToHex_(raw);
  }
  return digest;
}

function constantTimeEqual_(a, b) {
  const s1 = String(a || '');
  const s2 = String(b || '');
  let diff = s1.length ^ s2.length;
  const maxLen = Math.max(s1.length, s2.length);
  for (let i = 0; i < maxLen; i++) {
    const c1 = i < s1.length ? s1.charCodeAt(i) : 0;
    const c2 = i < s2.length ? s2.charCodeAt(i) : 0;
    diff |= (c1 ^ c2);
  }
  return diff === 0;
}

function checkLoginRateLimit_(usernameKey) {
  try {
    const cache = CacheService.getScriptCache();
    const raw = cache.get('AUTH_FAIL_' + usernameKey);
    if (!raw) return { blocked: false };
    const info = JSON.parse(raw);
    const now = Date.now();
    if (info.lockUntilMs && info.lockUntilMs > now) {
      const remSec = Math.ceil((info.lockUntilMs - now) / 1000);
      return { blocked: true, remainingSeconds: remSec };
    }
    return { blocked: false };
  } catch (e) {
    return { blocked: false };
  }
}

function recordFailedLogin_(usernameKey) {
  try {
    const cache = CacheService.getScriptCache();
    const key = 'AUTH_FAIL_' + usernameKey;
    const raw = cache.get(key);
    const info = raw ? JSON.parse(raw) : { count: 0, lockUntilMs: 0 };
    info.count = (info.count || 0) + 1;
    const maxAttempts = (CONFIG.AUTH && CONFIG.AUTH.MAX_FAILED_ATTEMPTS) || 5;
    const lockMin = (CONFIG.AUTH && CONFIG.AUTH.LOCKOUT_MINUTES) || 5;
    if (info.count >= maxAttempts) {
      info.lockUntilMs = Date.now() + (lockMin * 60 * 1000);
    }
    cache.put(key, JSON.stringify(info), lockMin * 60 + 60);
    return info;
  } catch (e) {
    return { count: 1 };
  }
}

function clearLoginFailures_(usernameKey) {
  try {
    CacheService.getScriptCache().remove('AUTH_FAIL_' + usernameKey);
  } catch (e) {}
}

function getStoredSessions_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('NIRMAN_AUTH_SESSIONS');
    const parsed = raw ? JSON.parse(raw) : {};
    const now = Date.now();
    const clean = {};
    Object.keys(parsed).forEach(tok => {
      if (parsed[tok] && parsed[tok].expiresAt > now) {
        clean[tok] = parsed[tok];
      }
    });
    return clean;
  } catch (e) {
    return {};
  }
}

function saveStoredSessions_(sessionsMap) {
  try {
    // Keep up to 20 most recent active sessions so property size stays small
    const entries = Object.keys(sessionsMap).map(k => ({ k, v: sessionsMap[k] }))
      .sort((a, b) => (b.v.createdAt || 0) - (a.v.createdAt || 0))
      .slice(0, 20);
    const trimmed = {};
    entries.forEach(item => { trimmed[item.k] = item.v; });
    PropertiesService.getScriptProperties().setProperty('NIRMAN_AUTH_SESSIONS', JSON.stringify(trimmed));
  } catch (e) {}
}

function createSession_(userRow, rememberMe) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const now = Date.now();
  const ttlMs = rememberMe
    ? (((CONFIG.AUTH && CONFIG.AUTH.REMEMBER_DAYS) || 7) * 24 * 60 * 60 * 1000)
    : (((CONFIG.AUTH && CONFIG.AUTH.SESSION_HOURS) || 8) * 60 * 60 * 1000);

  const sessionObj = {
    User_ID: userRow.User_ID,
    Username: userRow.Username,
    Full_Name: userRow.Full_Name,
    Role: userRow.Role || 'Operator',
    createdAt: now,
    expiresAt: now + ttlMs
  };

  try {
    const cacheTtlSec = Math.min(21600, Math.floor(ttlMs / 1000));
    CacheService.getScriptCache().put('AUTH_TOK_' + token, JSON.stringify(sessionObj), cacheTtlSec);
  } catch (e) {}

  const sessions = getStoredSessions_();
  sessions[token] = sessionObj;
  saveStoredSessions_(sessions);

  return {
    token,
    expiresAt: sessionObj.expiresAt,
    user: {
      User_ID: sessionObj.User_ID,
      Username: sessionObj.Username,
      Full_Name: sessionObj.Full_Name,
      Role: sessionObj.Role
    }
  };
}

function verifySessionToken_(token) {
  const tok = String(token || '').trim();
  if (!tok || tok.length < 16) return null;

  let session = null;
  try {
    const cached = CacheService.getScriptCache().get('AUTH_TOK_' + tok);
    if (cached) session = JSON.parse(cached);
  } catch (e) {}

  if (!session) {
    const sessions = getStoredSessions_();
    session = sessions[tok] || null;
    if (session && session.expiresAt > Date.now()) {
      try {
        CacheService.getScriptCache().put('AUTH_TOK_' + tok, JSON.stringify(session), 3600);
      } catch (e) {}
    }
  }

  if (!session || !session.expiresAt || session.expiresAt <= Date.now()) {
    return null;
  }

  // Ensure user still exists and remains Active in Google Sheet (read-only)
  try {
    const ss = getDB();
    const usersSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.USERS);
    if (!usersSheet) return null;
    const users = sheetToJSON(usersSheet);
    const matched = users.find(u => u.User_ID === session.User_ID || String(u.Username).toLowerCase() === String(session.Username).toLowerCase());
    if (!matched || String(matched.Status).toLowerCase() !== 'active') {
      invalidateSession_(tok);
      return null;
    }
    return {
      User_ID: matched.User_ID,
      Username: matched.Username,
      Full_Name: matched.Full_Name,
      Role: matched.Role || 'Operator'
    };
  } catch (e) {
    return null;
  }
}

function invalidateSession_(token) {
  const tok = String(token || '').trim();
  if (!tok) return;
  try {
    CacheService.getScriptCache().remove('AUTH_TOK_' + tok);
  } catch (e) {}
  const sessions = getStoredSessions_();
  if (sessions[tok]) {
    delete sessions[tok];
    saveStoredSessions_(sessions);
  }
}

function getAuthStatus() {
  try {
    const ss = getDB();
    const usersSheet = ensureUsersSheet_(ss);
    const users = sheetToJSON(usersSheet);
    return {
      success: true,
      data: {
        hasUsers: users.length > 0,
        mode: 'GAS',
        apiVersion: '2.1.0'
      }
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function setupInitialAdmin(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const ss = getDB();
    const usersSheet = ensureUsersSheet_(ss);
    const existing = sheetToJSON(usersSheet);

    if (existing.length > 0) {
      return { success: false, error: 'Master administrator already exists. Please sign in.' };
    }

    const fullName = String((data && data.Full_Name) || '').trim();
    const username = String((data && data.Username) || '').trim();
    const password = String((data && data.Password) || '');

    if (!fullName) return { success: false, error: 'Full Name is required.' };
    if (!/^[a-zA-Z0-9_.-]{3,32}$/.test(username)) {
      return { success: false, error: 'Username must be 3-32 characters (letters, numbers, dot, underscore, hyphen).' };
    }
    if (password.length < 6) {
      return { success: false, error: 'Password must be at least 6 characters long.' };
    }

    const userId = getNextID(usersSheet, 'USR', 1001);
    const salt = Utilities.getUuid().replace(/-/g, '');
    const hash = hashPassword_(password, salt);
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    usersSheet.appendRow([
      userId, username, fullName, 'Admin', salt, hash, 'Active', now, now
    ]);

    logAudit('ADMIN_SETUP', 'Users', userId, username, `Initial Master Admin account '${username}' created`);

    const sessionData = createSession_({ User_ID: userId, Username: username, Full_Name: fullName, Role: 'Admin' }, false);
    return { success: true, message: 'Master Admin account created successfully!', data: sessionData };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function loginUser(data) {
  try {
    const username = String((data && data.Username) || '').trim();
    const password = String((data && data.Password) || '');
    const rememberMe = Boolean(data && data.RememberMe);

    if (!username || !password) {
      return { success: false, error: 'Username and password are required.' };
    }

    const usernameKey = username.toLowerCase();
    const rate = checkLoginRateLimit_(usernameKey);
    if (rate.blocked) {
      const mins = Math.ceil(rate.remainingSeconds / 60);
      return {
        success: false,
        locked: true,
        remainingSeconds: rate.remainingSeconds,
        error: `Too many failed login attempts. Try again in ~${mins} minute(s).`
      };
    }

    const ss = getDB();
    const usersSheet = ensureUsersSheet_(ss);
    const users = sheetToJSON(usersSheet);

    if (users.length === 0) {
      return { success: false, setupRequired: true, error: 'No admin account exists yet. Complete initial setup.' };
    }

    const userIdx = users.findIndex(u => String(u.Username || '').trim().toLowerCase() === usernameKey);
    if (userIdx === -1) {
      recordFailedLogin_(usernameKey);
      return { success: false, error: 'Invalid username or password.' };
    }

    const userRow = users[userIdx];
    if (String(userRow.Status).toLowerCase() !== 'active') {
      return { success: false, error: 'This account is currently disabled. Contact an Administrator.' };
    }

    const computedHash = hashPassword_(password, String(userRow.Password_Salt || ''));
    if (!constantTimeEqual_(computedHash, String(userRow.Password_Hash || ''))) {
      const info = recordFailedLogin_(usernameKey);
      logAudit('LOGIN_FAILED', 'Users', userRow.User_ID, username, `Failed password attempt #${info.count}`);
      const maxAttempts = (CONFIG.AUTH && CONFIG.AUTH.MAX_FAILED_ATTEMPTS) || 5;
      if (info.count >= maxAttempts) {
        return {
          success: false,
          locked: true,
          error: `Account temporarily locked after ${maxAttempts} failed attempts. Please wait ${(CONFIG.AUTH && CONFIG.AUTH.LOCKOUT_MINUTES) || 5} minutes.`
        };
      }
      return {
        success: false,
        error: `Invalid username or password (${maxAttempts - info.count} attempt(s) remaining before temporary lock).`
      };
    }

    clearLoginFailures_(usernameKey);

    // Update Last_Login timestamp
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    usersSheet.getRange(userIdx + 2, 9).setValue(now);

    const sessionData = createSession_(userRow, rememberMe);
    logAudit('LOGIN_SUCCESS', 'Users', userRow.User_ID, `${userRow.Username} (${userRow.Role})`, 'Authenticated session started');

    return { success: true, message: `Welcome back, ${userRow.Full_Name}!`, data: sessionData };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function logoutUser(token) {
  try {
    const user = verifySessionToken_(token);
    invalidateSession_(token);
    if (user) {
      logAudit('LOGOUT', 'Users', user.User_ID, `${user.Username} (${user.Role})`, 'Signed out of session');
    }
    return { success: true, message: 'Signed out securely.' };
  } catch (e) {
    return { success: true };
  }
}

function changeOwnPassword_(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    if (!CURRENT_AUTH_USER) return { success: false, authRequired: true, error: 'Not authenticated.' };

    const currentPass = String((data && data.CurrentPassword) || '');
    const newPass = String((data && data.NewPassword) || '');
    if (newPass.length < 6) {
      return { success: false, error: 'New password must be at least 6 characters long.' };
    }

    const ss = getDB();
    const usersSheet = ensureUsersSheet_(ss);
    const users = sheetToJSON(usersSheet);
    const idx = users.findIndex(u => u.User_ID === CURRENT_AUTH_USER.User_ID);
    if (idx === -1) return { success: false, error: 'User record not found.' };

    const u = users[idx];
    const oldHash = hashPassword_(currentPass, String(u.Password_Salt || ''));
    if (!constantTimeEqual_(oldHash, String(u.Password_Hash || ''))) {
      return { success: false, error: 'Current password is incorrect.' };
    }

    const newSalt = Utilities.getUuid().replace(/-/g, '');
    const newHash = hashPassword_(newPass, newSalt);
    usersSheet.getRange(idx + 2, 5, 1, 2).setValues([[newSalt, newHash]]);

    logAudit('CHANGE_PASSWORD', 'Users', u.User_ID, 'Admin', `Password changed for user '${u.Username}'`);
    return { success: true, message: 'Password updated securely!' };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function getUsersList_() {
  const ss = getDB();
  const users = sheetToJSON(ensureUsersSheet_(ss));
  const safeUsers = users.map(u => ({
    User_ID: u.User_ID,
    Username: u.Username,
    Full_Name: u.Full_Name,
    Role: u.Role,
    Status: u.Status,
    Created_At: u.Created_At,
    Last_Login: u.Last_Login
  }));
  return { success: true, data: safeUsers };
}

function createUserAccount_(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const fullName = String((data && data.Full_Name) || '').trim();
    const username = String((data && data.Username) || '').trim();
    const password = String((data && data.Password) || '');
    const role = (data && data.Role === 'Admin') ? 'Admin' : 'Operator';

    if (!fullName) return { success: false, error: 'Full Name is required.' };
    if (!/^[a-zA-Z0-9_.-]{3,32}$/.test(username)) {
      return { success: false, error: 'Username must be 3-32 characters (letters, numbers, dot, underscore, hyphen).' };
    }
    if (password.length < 6) {
      return { success: false, error: 'Password must be at least 6 characters long.' };
    }

    const ss = getDB();
    const usersSheet = ensureUsersSheet_(ss);
    const existing = sheetToJSON(usersSheet);
    if (existing.some(u => String(u.Username).toLowerCase() === username.toLowerCase())) {
      return { success: false, error: `Username '${username}' already exists.` };
    }

    const userId = getNextID(usersSheet, 'USR', 1001);
    const salt = Utilities.getUuid().replace(/-/g, '');
    const hash = hashPassword_(password, salt);
    const now = Utilities.formatDate(new Date(), CONFIG.DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    usersSheet.appendRow([userId, username, fullName, role, salt, hash, 'Active', now, 'Never']);
    logAudit('CREATE_USER', 'Users', userId, 'Admin', `Created ${role} user '${username}' (${fullName})`);
    return { success: true, message: `User '${username}' (${role}) created successfully!` };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function toggleUserAccountStatus_(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const targetId = String((data && data.User_ID) || '').trim();
    const ss = getDB();
    const usersSheet = ensureUsersSheet_(ss);
    const users = sheetToJSON(usersSheet);
    const idx = users.findIndex(u => u.User_ID === targetId);
    if (idx === -1) return { success: false, error: 'User not found.' };

    const target = users[idx];
    if (CURRENT_AUTH_USER && CURRENT_AUTH_USER.User_ID === target.User_ID) {
      return { success: false, error: 'You cannot disable your own active admin account.' };
    }

    const newStatus = (String(target.Status).toLowerCase() === 'active') ? 'Disabled' : 'Active';
    if (newStatus === 'Disabled' && target.Role === 'Admin') {
      const activeAdmins = users.filter(u => u.Role === 'Admin' && String(u.Status).toLowerCase() === 'active').length;
      if (activeAdmins <= 1) {
        return { success: false, error: 'Cannot disable the last active Administrator account.' };
      }
    }

    usersSheet.getRange(idx + 2, 7).setValue(newStatus);
    logAudit('TOGGLE_USER_STATUS', 'Users', targetId, 'Admin', `User '${target.Username}' set to ${newStatus}`);
    return { success: true, message: `User '${target.Username}' is now ${newStatus}.` };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function adminResetUserPassword_(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);
    const targetId = String((data && data.User_ID) || '').trim();
    const newPass = String((data && data.NewPassword) || '');
    if (newPass.length < 6) {
      return { success: false, error: 'New password must be at least 6 characters long.' };
    }

    const ss = getDB();
    const usersSheet = ensureUsersSheet_(ss);
    const users = sheetToJSON(usersSheet);
    const idx = users.findIndex(u => u.User_ID === targetId);
    if (idx === -1) return { success: false, error: 'User not found.' };

    const salt = Utilities.getUuid().replace(/-/g, '');
    const hash = hashPassword_(newPass, salt);
    usersSheet.getRange(idx + 2, 5, 1, 2).setValues([[salt, hash]]);

    logAudit('ADMIN_RESET_PASSWORD', 'Users', targetId, 'Admin', `Reset password for '${users[idx].Username}'`);
    return { success: true, message: `Password reset for '${users[idx].Username}'.` };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function revokeAllSessions_() {
  try {
    const sessions = getStoredSessions_();
    const cache = CacheService.getScriptCache();
    Object.keys(sessions).forEach(tok => {
      try { cache.remove('AUTH_TOK_' + tok); } catch (e) {}
    });
    PropertiesService.getScriptProperties().deleteProperty('NIRMAN_AUTH_SESSIONS');
    logAudit('REVOKE_ALL_SESSIONS', 'SYSTEM', 'AUTH', 'Admin', 'Revoked all active user sessions');
    return { success: true, authRequired: true, message: 'All active sessions revoked. Please sign in again.' };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Emergency Owner Recovery Helper (Run ONLY manually from Google Apps Script Editor)
 */
function resetAdminPassword(username, newPassword) {
  if (!username || !newPassword || String(newPassword).length < 6) {
    throw new Error('Provide a valid username and password of at least 6 characters.');
  }
  const ss = getDB();
  const usersSheet = ensureUsersSheet_(ss);
  const users = sheetToJSON(usersSheet);
  const idx = users.findIndex(u => String(u.Username).toLowerCase() === String(username).trim().toLowerCase());
  if (idx === -1) throw new Error('User not found: ' + username);
  const salt = Utilities.getUuid().replace(/-/g, '');
  const hash = hashPassword_(String(newPassword), salt);
  usersSheet.getRange(idx + 2, 5, 1, 2).setValues([[salt, hash]]);
  usersSheet.getRange(idx + 2, 7).setValue('Active');
  clearLoginFailures_(String(username).trim().toLowerCase());
  Logger.log('Password reset successfully for ' + username);
}
