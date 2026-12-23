/**
 * Donation & Monthwise Balance Tracker — Google Apps Script Backend
 * Production-hardened with Script Properties config, LockService concurrency,
 * optimistic Sl No guards, formula-injection sanitization, and PDF statement export.
 */

const MAX_DONOR_NAME_LEN = 200;
const MAX_REMARKS_LEN = 500;
const LOCK_TIMEOUT_MS = 15000;
const ADMIN_TEAM_NAME = 'Jai Jagannath Admin Team';
const ACCESS_DENIED_PREFIX = '[ACCESS_DENIED] ';
const MAX_CLIENT_LOG_LEN = 400;
const OTP_TTL_SECONDS = 600;          // 10 minutes
const OTP_RESEND_COOLDOWN_SECONDS = 60;
const OTP_MAX_ATTEMPTS = 5;
const SESSION_TTL_MS = 30 * 24 * 60 * 60 * 1000; // 30 days

/**
 * Generates a short human-readable reference ID for correlating user errors with Cloud Logs.
 * @returns {string}
 * @private
 */
function makeErrorRef_() {
  return 'ERR-' + Math.floor(1000 + Math.random() * 9000) + '-' + Date.now().toString(36).slice(-4).toUpperCase();
}

/**
 * Writes a structured single-line log to Apps Script Cloud Logs (Executions tab)
 * and optionally appends a row to the sheet configured by Script Property AUDIT_LOG_SHEET.
 * Never throws, so logging failures can never break user workflows.
 * @param {string} level 'INFO' | 'WARN' | 'ERROR'
 * @param {string} action Short action identifier.
 * @param {string} message Human-readable details.
 * @param {Object=} meta Optional metadata (userEmail, ref, extra).
 * @private
 */
function logEvent_(level, action, message, meta) {
  try {
    const lvl = String(level || 'INFO').toUpperCase();
    const info = meta || {};
    const parts = [
      '[' + lvl + ']',
      '[' + String(action || 'APP') + ']',
      info.ref ? ('ref=' + info.ref) : '',
      info.userEmail ? ('user=' + info.userEmail) : '',
      String(message || '')
    ].filter(Boolean);
    const line = parts.join(' | ');

    if (lvl === 'ERROR') {
      console.error(line);
    } else if (lvl === 'WARN') {
      console.warn(line);
    } else {
      console.log(line);
    }

    // Optional persistent sheet Audit Log (only if AUDIT_LOG_SHEET property is explicitly set)
    if (info.props && info.props.AUDIT_LOG_SHEET && info.props.SPREADSHEET_ID) {
      appendAuditLogRow_(info.props, lvl, action, info.userEmail || '', info.ref || '', message);
    }
  } catch (ignore) {
    // Logging must never interrupt execution
  }
}

/**
 * Best-effort append to an optional Audit Log sheet tab.
 * Silently skips if caller only has View access to the Google Sheet.
 * @private
 */
function appendAuditLogRow_(props, level, action, userEmail, ref, message) {
  try {
    const logSheetName = String(props.AUDIT_LOG_SHEET || '').trim();
    const ssId = String(props.SPREADSHEET_ID || '').trim();
    if (!logSheetName || !ssId) return;
    const ss = SpreadsheetApp.openById(ssId);
    let sheet = ss.getSheetByName(logSheetName);
    if (!sheet) {
      sheet = ss.insertSheet(logSheetName);
      sheet.appendRow(['Timestamp', 'Level', 'Action', 'User', 'Ref', 'Message']);
    }
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const ts = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    const safeMsg = sanitizeCellText_(String(message || '').slice(0, 500));
    sheet.appendRow([ts, level, action, userEmail || '(unknown)', ref || '', safeMsg]);
  } catch (ignore) {
    // View-only users or locked sheets cannot write audit rows; Cloud Logs still capture everything
  }
}

/**
 * Handles errors consistently across RPC functions: logs full details with a reference ID
 * and rethrows a clean, user-friendly error message without exposing internal stack traces.
 * @param {string} action RPC function name.
 * @param {Error} err Caught error.
 * @param {string} fallbackMsg Friendly fallback message.
 * @param {string=} userEmail Authenticated caller email if known.
 * @param {Object=} props Preloaded Script Properties map if available.
 * @private
 */
function handleServerError_(action, err, fallbackMsg, userEmail, props) {
  if (err && err.isAuthError) {
    logEvent_('WARN', action + '_AUTH_DENIED', err.message, { userEmail: err.userEmail || userEmail || '', props: props });
    throw new Error(err.message);
  }
  if (err && err.isValidationError) {
    logEvent_('WARN', action + '_VALIDATION', err.message, { userEmail: userEmail || '', props: props });
    throw new Error(err.message);
  }
  const ref = makeErrorRef_();
  const detail = err && err.stack ? err.stack : String(err || '');
  logEvent_('ERROR', action + '_FAILED', detail, { ref: ref, userEmail: userEmail || '', props: props });
  const rawMsg = err && err.message ? String(err.message) : fallbackMsg;
  throw new Error(rawMsg + ' (Ref: ' + ref + '). If this persists, contact the ' + ADMIN_TEAM_NAME + ' with this reference.');
}

/**
 * Optional client-side error reporter so frontend issues (PDF, PNG, print, runtime)
 * are recorded inside Apps Script Cloud Logs with context.
 * @param {string} level 'WARN' | 'ERROR' | 'INFO'
 * @param {string} context Short label (e.g., 'CLIENT_RUNTIME', 'PRINT_ERROR').
 * @param {string} message Error description.
 */
/**
 * Logs a client-side event into Apps Script Cloud Logs with context.
 * @param {string} level 'WARN' | 'ERROR' | 'INFO'
 * @param {string} context Short label (e.g., 'RUNTIME', 'PRINT_PREP').
 * @param {string} message Error description.
 * @param {string=} authToken Optional session token to attribute log to caller email.
 */
function logClientEvent(level, context, message, authToken) {
  try {
    let callerEmail = '(unauthenticated)';
    if (authToken) {
      const props = readScriptProperties_();
      const verified = verifySessionToken_(authToken, props);
      if (verified) callerEmail = verified;
    }
    const safeLvl = (level === 'ERROR' || level === 'WARN') ? level : 'INFO';
    const safeCtx = String(context || 'CLIENT').replace(/[^A-Za-z0-9_.-]/g, '').slice(0, 40) || 'CLIENT';
    const safeMsg = String(message || '').replace(/[\r\n]+/g, ' ').slice(0, MAX_CLIENT_LOG_LEN);
    logEvent_(safeLvl, 'CLIENT_' + safeCtx, safeMsg, { userEmail: callerEmail });
  } catch (ignore) {
    // Never fail client calls due to logging
  }
}

/**
 * Safely reads all Script Properties once per request.
 * @returns {Object<string, string>}
 * @private
 */
function readScriptProperties_() {
  return PropertiesService.getScriptProperties().getProperties() || {};
}

/**
 * Normalizes an email address for case-insensitive comparison.
 * @param {string} email Raw email value.
 * @returns {string}
 * @private
 */
function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

/**
 * Reads boolean Script Property ENABLE_EMAIL_OTP.
 * Defaults to false (simple ALLOWED_USERS email login) when unset.
 * Set ENABLE_EMAIL_OTP = true to enable 6-digit Email OTP verification.
 * @param {Object<string, string>} props Script properties map.
 * @returns {boolean}
 * @private
 */
function isEmailOtpEnabled_(props) {
  const raw = props && props.ENABLE_EMAIL_OTP !== undefined
    ? String(props.ENABLE_EMAIL_OTP).trim().toLowerCase()
    : '';
  if (!raw) return false;
  return raw === 'true' || raw === '1' || raw === 'yes' || raw === 'on';
}

/**
 * Attempts silent auto-login ONLY when Google confirms the caller is the script owner
 * (activeEmail === effectiveEmail, or matches optional Script Property OWNER_EMAIL).
 * Never throws and never affects non-owner visitors.
 * @param {Object<string, string>} props Script properties map.
 * @returns {{token: string, email: string, expiresAt: number}|null}
 * @private
 */
function tryAutoLoginOwner_(props) {
  try {
    if (typeof Session === 'undefined' || !Session.getActiveUser || !Session.getEffectiveUser) {
      return null;
    }
    const activeEmail = normalizeEmail_(Session.getActiveUser().getEmail());
    const effectiveEmail = normalizeEmail_(Session.getEffectiveUser().getEmail());
    const configuredOwner = normalizeEmail_(props && props.OWNER_EMAIL ? props.OWNER_EMAIL : '');
    const ownerEmail = configuredOwner || effectiveEmail;
    if (!activeEmail || !ownerEmail || activeEmail !== ownerEmail) {
      return null;
    }
    const allowedUsers = getAllowedUsers_(props);
    if (allowedUsers.length > 0 && allowedUsers.indexOf(activeEmail) === -1) {
      return null;
    }
    const session = issueSessionToken_(activeEmail, props);
    logEvent_('INFO', 'OWNER_AUTO_LOGIN', 'Auto-opened session for script owner', { userEmail: activeEmail, props: props });
    return session;
  } catch (ignore) {
    // If userinfo.email scope is not approved yet or Google hides email, fall back smoothly to login form
    return null;
  }
}

/**
 * Returns non-sensitive authentication mode config for the login screen,
 * plus an auto-issued session when the verified script owner opens the app.
 * @returns {{otpEnabled: boolean, autoSession: Object|null}}
 */
function getAuthConfig() {
  try {
    const props = readScriptProperties_();
    const otpEnabled = isEmailOtpEnabled_(props);
    const autoSession = tryAutoLoginOwner_(props);
    return { otpEnabled: otpEnabled, autoSession: autoSession };
  } catch (err) {
    logEvent_('ERROR', 'GET_AUTH_CONFIG_FAILED', err && err.message ? err.message : String(err));
    return { otpEnabled: false, autoSession: null };
  }
}

/**
 * Simple allowlist login used ONLY when Script Property ENABLE_EMAIL_OTP is false.
 * Strictly blocked when ENABLE_EMAIL_OTP is true so OTP cannot be bypassed.
 * @param {string} rawEmail User-entered email address.
 * @returns {{token: string, email: string, expiresAt: number}}
 */
function loginWithEmail(rawEmail) {
  try {
    const props = readScriptProperties_();
    if (isEmailOtpEnabled_(props)) {
      logEvent_('WARN', 'SIMPLE_LOGIN_BLOCKED', 'Attempted simple login while ENABLE_EMAIL_OTP=true', { props: props });
      throw validationError_('Email OTP verification is enabled. Please request a 6-digit verification code.');
    }

    const email = normalizeEmail_(rawEmail);
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      throw validationError_('Please enter a valid email address.');
    }

    const allowedUsers = getAllowedUsers_(props);
    if (allowedUsers.length === 0) {
      logEvent_('WARN', 'SIMPLE_LOGIN_DENIED_EMPTY_LIST', 'ALLOWED_USERS not configured', { userEmail: email, props: props });
      throw authError_(
        'Access is not configured yet (ALLOWED_USERS is empty). Please connect with the ' + ADMIN_TEAM_NAME + '.',
        email
      );
    }

    if (allowedUsers.indexOf(email) === -1) {
      logEvent_('WARN', 'SIMPLE_LOGIN_DENIED_NOT_LISTED', 'Unlisted email tried simple login', { userEmail: email, props: props });
      throw authError_(
        'You do not have access with ' + email + '. Please connect with the ' + ADMIN_TEAM_NAME + ' to request access.',
        email
      );
    }

    const session = issueSessionToken_(email, props);
    logEvent_('INFO', 'SIMPLE_LOGIN_SUCCESS', 'Issued 30-day session token (OTP disabled)', { userEmail: email, props: props });
    return session;
  } catch (err) {
    handleServerError_('SIMPLE_LOGIN', err, 'Unable to sign in right now.');
  }
}

/**
 * Parses comma-separated emails from ALLOWED_USERS Script Property.
 * @param {Object<string, string>} props Script properties map.
 * @returns {Array<string>}
 * @private
 */
function getAllowedUsers_(props) {
  const raw = props && props.ALLOWED_USERS ? String(props.ALLOWED_USERS) : '';
  if (!raw.trim()) return [];
  return raw
    .split(',')
    .map(normalizeEmail_)
    .filter(function (e) { return e.length > 0 && e.indexOf('@') > 0; });
}

/**
 * Safely reads an email from a GoogleAppsScript User object without throwing.
 * @param {GoogleAppsScript.Base.User} userObj User returned by Session.
 * @returns {string}
 * @private
 */
function safeGetUserEmail_(userObj) {
  try {
    return userObj && typeof userObj.getEmail === 'function' ? normalizeEmail_(userObj.getEmail()) : '';
  } catch (err) {
    return '';
  }
}

/**
 * Constant-time string comparison to avoid timing side channels on HMAC/OTP checks.
 * @private
 */
function constantTimeEquals_(a, b) {
  const s1 = String(a || '');
  const s2 = String(b || '');
  if (s1.length !== s2.length) return false;
  let diff = 0;
  for (let i = 0; i < s1.length; i++) {
    diff |= s1.charCodeAt(i) ^ s2.charCodeAt(i);
  }
  return diff === 0;
}

/**
 * Computes a short safe cache key hash for an email address.
 * @private
 */
function emailCacheKey_(prefix, email) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, normalizeEmail_(email));
  const hex = digest.slice(0, 12).map(function (b) {
    return ('0' + (b & 0xff).toString(16)).slice(-2);
  }).join('');
  return prefix + hex;
}

/**
 * Reads or lazily generates the HMAC signing secret stored in Script Properties.
 * @private
 */
function getOrCreateAuthSecret_(props) {
  const existing = props && props.AUTH_SECRET ? String(props.AUTH_SECRET).trim() : '';
  if (existing.length >= 24) return existing;
  const generated = Utilities.getUuid() + '-' + Utilities.getUuid();
  try {
    PropertiesService.getScriptProperties().setProperty('AUTH_SECRET', generated);
    if (props) props.AUTH_SECRET = generated;
  } catch (err) {
    logEvent_('ERROR', 'AUTH_SECRET_SAVE_FAILED', String(err && err.message ? err.message : err));
    throw new Error('Unable to initialize signing secret in Script Properties.');
  }
  return generated;
}

/**
 * Encodes UTF-8 string or bytes as URL-safe Base64 without padding.
 * @private
 */
function toBase64Url_(input) {
  const b64 = typeof input === 'string'
    ? Utilities.base64EncodeWebSafe(input, Utilities.Charset.UTF_8)
    : Utilities.base64EncodeWebSafe(input);
  return b64.replace(/=+$/g, '');
}

/**
 * Generates a 6-digit numeric OTP using UUID randomness.
 * @private
 */
function generateOtpCode_() {
  const raw = Utilities.getUuid().replace(/[^0-9]/g, '');
  let digits = raw.slice(0, 6);
  while (digits.length < 6) {
    digits += String(Math.floor(Math.random() * 10));
  }
  return digits;
}

/**
 * Issues a signed 30-day HMAC-SHA256 session token for an authorized email.
 * @private
 */
function issueSessionToken_(email, props) {
  const normalized = normalizeEmail_(email);
  const now = Date.now();
  const exp = now + SESSION_TTL_MS;
  const payloadJson = JSON.stringify({ email: normalized, iat: now, exp: exp });
  const payloadB64 = toBase64Url_(payloadJson);
  const secret = getOrCreateAuthSecret_(props);
  const sigBytes = Utilities.computeHmacSha256Signature(payloadB64, secret);
  const sigB64 = toBase64Url_(sigBytes);
  return { token: payloadB64 + '.' + sigB64, email: normalized, expiresAt: exp };
}

/**
 * Verifies a signed session token's signature and expiration.
 * Returns normalized email if valid, or empty string otherwise.
 * @private
 */
function verifySessionToken_(token, props) {
  try {
    const raw = String(token || '').trim();
    const parts = raw.split('.');
    if (parts.length !== 2 || !parts[0] || !parts[1]) return '';
    const secret = props && props.AUTH_SECRET ? String(props.AUTH_SECRET).trim() : '';
    if (!secret) return '';
    const expectedSig = toBase64Url_(Utilities.computeHmacSha256Signature(parts[0], secret));
    if (!constantTimeEquals_(parts[1], expectedSig)) return '';

    const padded = parts[0] + new Array((4 - (parts[0].length % 4)) % 4 + 1).join('=');
    const jsonStr = Utilities.newBlob(Utilities.base64DecodeWebSafe(padded)).getDataAsString('UTF-8');
    const payload = JSON.parse(jsonStr);
    if (!payload || !payload.email || !payload.exp || Date.now() > Number(payload.exp)) {
      return '';
    }
    return normalizeEmail_(payload.email);
  } catch (ignore) {
    return '';
  }
}

/**
 * One-click helper to trigger Google OAuth consent for required scopes
 * (spreadsheets + script.send_mail) inside the Apps Script Editor.
 * Run once after updating Code.gs and appsscript.json.
 */
function authorizeApp() {
  const props = readScriptProperties_();
  const cfg = getConfig_(props);
  const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
  const otpEnabled = isEmailOtpEnabled_(props);
  const allowed = getAllowedUsers_(props);
  getOrCreateAuthSecret_(props);
  let mailInfo = 'skipped (ENABLE_EMAIL_OTP=false)';
  if (otpEnabled) {
    mailInfo = String(MailApp.getRemainingDailyQuota());
  }
  logEvent_('INFO', 'AUTHORIZE_APP', 'OK | otpEnabled=' + otpEnabled + ' | sheet="' + ss.getName() + '" | mailQuota=' + mailInfo + ' | allowedUsers=' + allowed.length, { props: props });
}

/**
 * Diagnostic helper to inspect auth mode, ALLOWED_USERS count, Mail quota, and Sheet access.
 * Never prints other users' emails.
 */
function debugAuthStatus() {
  const props = readScriptProperties_();
  const otpEnabled = isEmailOtpEnabled_(props);
  const allowedUsers = getAllowedUsers_(props);
  let sheetStatus = 'NOT CHECKED';
  let mailQuota = otpEnabled ? 'UNKNOWN' : 'N/A (OTP disabled)';
  try {
    const cfg = getConfig_(props);
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    sheetStatus = 'OK ("' + ss.getName() + '")';
  } catch (err) {
    sheetStatus = 'ERROR: ' + (err && err.message ? err.message : err);
  }
  if (otpEnabled) {
    try {
      mailQuota = String(MailApp.getRemainingDailyQuota());
    } catch (err) {
      mailQuota = 'ERROR: ' + (err && err.message ? err.message : err);
    }
  }
  console.log(
    'debugAuthStatus | authMode=' + (otpEnabled ? 'EMAIL_OTP' : 'SIMPLE_ALLOWLIST') +
    ' | allowedUsersCount=' + allowedUsers.length +
    ' | hasAuthSecret=' + Boolean(props.AUTH_SECRET) +
    ' | mailQuotaRemaining=' + mailQuota +
    ' | sheetAccess=' + sheetStatus
  );
}

/**
 * Checks whether a stored client session token is valid and still in ALLOWED_USERS.
 * @param {string} authToken Signed session token.
 * @returns {{authenticated: boolean, email: string, reason: string}}
 */
function checkSession(authToken) {
  try {
    const props = readScriptProperties_();
    const allowedUsers = getAllowedUsers_(props);
    const email = verifySessionToken_(authToken, props);
    if (!email) {
      return { authenticated: false, email: '', reason: '' };
    }
    if (allowedUsers.length === 0) {
      return {
        authenticated: false,
        email: email,
        reason: 'Authorized users list (ALLOWED_USERS) is not configured yet. Please connect with the ' + ADMIN_TEAM_NAME + '.'
      };
    }
    if (allowedUsers.indexOf(email) === -1) {
      logEvent_('WARN', 'SESSION_REVOKED', 'User no longer in ALLOWED_USERS', { userEmail: email, props: props });
      return {
        authenticated: false,
        email: email,
        reason: 'Access for ' + email + ' is no longer active. Please connect with the ' + ADMIN_TEAM_NAME + '.'
      };
    }
    return { authenticated: true, email: email, reason: '' };
  } catch (err) {
    logEvent_('ERROR', 'CHECK_SESSION_FAILED', err && err.message ? err.message : String(err));
    return { authenticated: false, email: '', reason: 'Unable to verify session right now. Please sign in again.' };
  }
}

/**
 * Step 1 of Email OTP login: checks ALLOWED_USERS, rate-limits resend,
 * stores a 6-digit OTP in CacheService for 10 minutes, and emails the code.
 * @param {string} rawEmail User-entered email address.
 * @returns {{sent: boolean, email: string, expiresInMinutes: number}}
 */
function requestLoginOtp(rawEmail) {
  try {
    const email = normalizeEmail_(rawEmail);
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      throw validationError_('Please enter a valid email address.');
    }

    const props = readScriptProperties_();
    if (!isEmailOtpEnabled_(props)) {
      throw validationError_('Email OTP is turned off. Please use simple email sign in.');
    }
    const allowedUsers = getAllowedUsers_(props);

    if (allowedUsers.length === 0) {
      logEvent_('WARN', 'OTP_DENIED_EMPTY_LIST', 'ALLOWED_USERS not configured', { userEmail: email, props: props });
      throw authError_(
        'Access is not configured yet (ALLOWED_USERS is empty). Please connect with the ' + ADMIN_TEAM_NAME + '.',
        email
      );
    }

    if (allowedUsers.indexOf(email) === -1) {
      logEvent_('WARN', 'OTP_DENIED_NOT_LISTED', 'Unlisted email requested OTP', { userEmail: email, props: props });
      throw authError_(
        'You do not have access with ' + email + '. Please connect with the ' + ADMIN_TEAM_NAME + ' to request access.',
        email
      );
    }

    const cache = CacheService.getScriptCache();
    const rlKey = emailCacheKey_('otp_rl_', email);
    if (cache.get(rlKey)) {
      throw validationError_('A verification code was just sent. Please wait 60 seconds before requesting another.');
    }

    const code = generateOtpCode_();
    const otpKey = emailCacheKey_('otp_', email);
    const record = JSON.stringify({ code: code, attempts: 0, createdAt: Date.now() });

    const htmlBody =
      '<div style="font-family:Arial,Helvetica,sans-serif;max-width:460px;margin:0 auto;padding:24px;border:1px solid #cbd5e1;border-radius:12px;color:#0f172a;">' +
        '<h2 style="margin:0 0 8px;color:#312e81;">Donation &amp; Balance Tracker</h2>' +
        '<p style="margin:0 0 16px;font-size:15px;color:#334155;">Use this one-time verification code to sign in:</p>' +
        '<div style="font-size:32px;font-weight:800;letter-spacing:8px;text-align:center;background:#eef2ff;color:#312e81;padding:16px;border-radius:10px;border:1.5px solid #a5b4fc;margin:0 0 16px;">' +
          code +
        '</div>' +
        '<p style="margin:0 0 8px;font-size:13px;color:#475569;">This code expires in <strong>10 minutes</strong> and can only be used once.</p>' +
        '<p style="margin:0;font-size:12px;color:#64748b;">If you did not request this code, you can safely ignore this email. &bull; ' + escapeXml_(ADMIN_TEAM_NAME) + '</p>' +
      '</div>';

    MailApp.sendEmail({
      to: email,
      subject: 'Your Verification Code: ' + code + ' — Donation & Balance Tracker',
      body: 'Your one-time verification code is ' + code + '. It expires in 10 minutes. — ' + ADMIN_TEAM_NAME,
      htmlBody: htmlBody,
      name: ADMIN_TEAM_NAME
    });

    cache.put(otpKey, record, OTP_TTL_SECONDS);
    cache.put(rlKey, '1', OTP_RESEND_COOLDOWN_SECONDS);
    logEvent_('INFO', 'OTP_SENT', 'Sent 6-digit login code', { userEmail: email, props: props });

    return { sent: true, email: email, expiresInMinutes: 10 };
  } catch (err) {
    handleServerError_('REQUEST_OTP', err, 'Unable to send verification code right now.');
  }
}

/**
 * Step 2 of Email OTP login: verifies the 6-digit code, enforces attempt limits,
 * re-checks ALLOWED_USERS, and returns a signed 30-day session token.
 * @param {string} rawEmail User email address.
 * @param {string} rawCode User-entered 6-digit OTP code.
 * @returns {{token: string, email: string, expiresAt: number}}
 */
function verifyLoginOtp(rawEmail, rawCode) {
  try {
    const email = normalizeEmail_(rawEmail);
    const code = String(rawCode || '').replace(/\D/g, '').trim();

    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      throw validationError_('Please enter a valid email address.');
    }
    if (code.length !== 6) {
      throw validationError_('Please enter the 6-digit verification code from your email.');
    }

    const props = readScriptProperties_();
    if (!isEmailOtpEnabled_(props)) {
      throw validationError_('Email OTP is turned off. Please use simple email sign in.');
    }
    const allowedUsers = getAllowedUsers_(props);
    if (allowedUsers.indexOf(email) === -1) {
      throw authError_(
        'You do not have access with ' + email + '. Please connect with the ' + ADMIN_TEAM_NAME + ' to request access.',
        email
      );
    }

    const cache = CacheService.getScriptCache();
    const otpKey = emailCacheKey_('otp_', email);
    const rawRecord = cache.get(otpKey);
    if (!rawRecord) {
      throw validationError_('This verification code has expired or was not requested. Please tap Resend Code.');
    }

    const record = JSON.parse(rawRecord);
    const attempts = Number(record.attempts || 0) + 1;

    if (!constantTimeEquals_(code, String(record.code || ''))) {
      if (attempts >= OTP_MAX_ATTEMPTS) {
        cache.remove(otpKey);
        logEvent_('WARN', 'OTP_LOCKED', 'Max attempts reached; code invalidated', { userEmail: email, props: props });
        throw validationError_('Too many incorrect attempts. For your security, this code has been cleared. Please request a new code.');
      }
      record.attempts = attempts;
      cache.put(otpKey, JSON.stringify(record), OTP_TTL_SECONDS);
      const remaining = OTP_MAX_ATTEMPTS - attempts;
      logEvent_('WARN', 'OTP_WRONG_CODE', 'Invalid attempt ' + attempts + '/' + OTP_MAX_ATTEMPTS, { userEmail: email, props: props });
      throw validationError_('Incorrect code. Please try again (' + remaining + ' attempt' + (remaining === 1 ? '' : 's') + ' left).');
    }

    // Single-use OTP: invalidate immediately upon success
    cache.remove(otpKey);
    const session = issueSessionToken_(email, props);
    logEvent_('INFO', 'OTP_LOGIN_SUCCESS', 'Issued 30-day session token', { userEmail: email, props: props });
    return session;
  } catch (err) {
    handleServerError_('VERIFY_OTP', err, 'Unable to verify code right now.');
  }
}

/**
 * Verifies the caller's signed session token and live ALLOWED_USERS membership.
 * Never depends on Session.getActiveUser(), so multi-account Chrome/Firefox works 100%.
 * @param {string} authToken Signed session token from client.
 * @param {Object<string, string>=} preloadedProps Optional Script Properties map.
 * @returns {{email: string, props: Object<string, string>}}
 * @private
 */
function requireAuthorizedUser_(authToken, preloadedProps) {
  const props = preloadedProps || readScriptProperties_();
  const allowedUsers = getAllowedUsers_(props);
  const email = verifySessionToken_(authToken, props);

  if (!email) {
    throw authError_('Your session has expired or you are not signed in. Please verify your email to continue.', '');
  }
  if (allowedUsers.length === 0) {
    throw authError_('Authorized users list (ALLOWED_USERS) is not configured. Please connect with the ' + ADMIN_TEAM_NAME + '.', email);
  }
  if (allowedUsers.indexOf(email) === -1) {
    throw authError_('You do not have access with ' + email + '. Please connect with the ' + ADMIN_TEAM_NAME + ' to request access.', email);
  }
  return { email: email, props: props };
}

/**
 * Safely retrieves the deployed Web App URL so "Switch Google Account" returns
 * the user directly back to this app instead of dumping them on myaccount.google.com.
 * @returns {string}
 * @private
 */
function safeGetWebAppUrl_() {
  try {
    return (typeof ScriptApp !== 'undefined' && ScriptApp.getService)
      ? String(ScriptApp.getService().getUrl() || '').trim()
      : '';
  } catch (ignore) {
    return '';
  }
}

/**
 * Builds a clean, accessible, senior-friendly Access Denied HTML page showing
 * who attempted access, exact denial status, reason, and helpful next step.
 * Never reveals other users' emails.
 * @param {string} rawMessage Denial explanation.
 * @param {string=} userEmail Signed-in email if available.
 * @param {Object=} diagnostics Optional non-sensitive diagnostic object.
 * @returns {string} HTML string.
 * @private
 */
function buildAccessDeniedHtml_(rawMessage, userEmail, diagnostics) {
  const cleanMsg = String(rawMessage || '').replace(ACCESS_DENIED_PREFIX, '').trim() ||
    ('You do not have access. Please connect with the ' + ADMIN_TEAM_NAME + '.');
  const diag = diagnostics || {};
  const detectedAccount = userEmail
    ? escapeXml_(userEmail)
    : 'Not provided by Google (empty email)';
  const reasonText = diag.reason
    ? escapeXml_(diag.reason)
    : escapeXml_(cleanMsg);
  const hintText = diag.hint
    ? escapeXml_(diag.hint)
    : escapeXml_('Try opening this link in an Incognito window with only your authorized Google account, or contact the ' + ADMIN_TEAM_NAME + '.');
  const allowlistStatus = (typeof diag.allowedCount === 'number')
    ? (diag.allowedCount > 0 ? ('Configured (' + diag.allowedCount + (diag.allowedCount === 1 ? ' user)' : ' users)')) : 'Not configured (0 users)')
    : 'Checked on server';
  const appUrl = safeGetWebAppUrl_();
  const switchBtnHtml = appUrl
    ? '<a class="btn btn-primary" href="' + escapeXml_('https://accounts.google.com/AccountChooser?continue=' + encodeURIComponent(appUrl)) + '" target="_top" rel="noopener noreferrer">Switch Google Account</a>'
    : '';

  return '<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<title>Access Denied — Donation &amp; Balance Tracker</title>' +
    '<style>' +
      'body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:20px;' +
      'font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;background:#090e1a;color:#f8fafc;box-sizing:border-box;}' +
      '*{box-sizing:border-box;}' +
      '.card{max-width:520px;width:100%;background:#111827;border:1.5px solid #475569;border-radius:18px;padding:26px 22px;text-align:center;' +
      'box-shadow:0 12px 32px rgba(0,0,0,0.45);}' +
      '.icon{width:54px;height:54px;margin:0 auto 12px;border-radius:14px;background:rgba(239,68,68,0.18);border:1.5px solid #f87171;' +
      'color:#fca5a5;display:grid;place-items:center;}' +
      '.status-chip{display:inline-block;padding:3px 10px;border-radius:999px;background:rgba(239,68,68,0.2);border:1px solid #f87171;' +
      'color:#fca5a5;font-size:11px;font-weight:800;letter-spacing:0.06em;text-transform:uppercase;margin-bottom:8px;}' +
      'h1{font-size:21px;margin:0 0 8px;line-height:1.25;}' +
      '.msg{font-size:15px;line-height:1.5;color:#e2e8f0;margin:0 0 14px;}' +
      '.diag{text-align:left;background:#0f172a;border:1px solid #334155;border-radius:12px;padding:12px 14px;margin:0 0 14px;font-size:13px;line-height:1.45;}' +
      '.diag-row{padding:5px 0;border-bottom:1px solid rgba(148,163,184,0.16);word-break:break-word;}' +
      '.diag-row:last-child{border-bottom:none;padding-bottom:0;}' +
      '.diag-k{color:#94a3b8;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.04em;display:block;margin-bottom:1px;}' +
      '.diag-v{color:#f8fafc;font-weight:600;}' +
      '.diag-v.warn{color:#fcd34d;}' +
      '.hint{font-size:13px;line-height:1.45;color:#cbd5e1;background:rgba(99,102,241,0.12);border:1px solid rgba(129,140,248,0.35);' +
      'border-radius:10px;padding:10px 12px;margin:0 0 16px;text-align:left;}' +
      '.actions{display:flex;flex-direction:column;gap:10px;}' +
      'a.btn,button.btn{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:10px 16px;border-radius:10px;' +
      'font-size:15px;font-weight:700;text-decoration:none;cursor:pointer;border:none;font-family:inherit;}' +
      '.btn-primary{background:linear-gradient(135deg,#3730a3,#4338ca);color:#ffffff;}' +
      '.btn-ghost{background:#1e293b;color:#f8fafc;border:1.5px solid #475569;}' +
      '.foot{margin-top:14px;font-size:12px;color:#94a3b8;}' +
    '</style></head><body>' +
    '<main class="card" role="alert">' +
      '<div class="icon" aria-hidden="true">' +
        '<svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">' +
          '<rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/>' +
        '</svg>' +
      '</div>' +
      '<span class="status-chip">No Access</span>' +
      '<h1>Access Denied</h1>' +
      '<p class="msg">' + escapeXml_(cleanMsg) + '</p>' +
      '<div class="diag">' +
        '<div class="diag-row"><span class="diag-k">User Account Detected</span><span class="diag-v' + (userEmail ? '' : ' warn') + '">' + detectedAccount + '</span></div>' +
        '<div class="diag-row"><span class="diag-k">Access Status</span><span class="diag-v" style="color:#fca5a5;">Denied (No Access)</span></div>' +
        '<div class="diag-row"><span class="diag-k">Why It Failed</span><span class="diag-v">' + reasonText + '</span></div>' +
        '<div class="diag-row"><span class="diag-k">Allowlist Status</span><span class="diag-v">' + escapeXml_(allowlistStatus) + '</span></div>' +
      '</div>' +
      '<div class="hint"><strong>What to try:</strong> ' + hintText + '</div>' +
      '<div class="actions">' +
        switchBtnHtml +
        '<button type="button" class="btn ' + (appUrl ? 'btn-ghost' : 'btn-primary') + '" onclick="window.location.reload()">Try Again</button>' +
      '</div>' +
      '<p class="foot">' + escapeXml_(ADMIN_TEAM_NAME) + ' &bull; Donation &amp; Balance Tracker</p>' +
    '</main></body></html>';
}

/**
 * Reads all application configuration from Project Settings (Script Properties).
 * @param {Object<string, string>=} preloadedProps Optional preloaded Script Properties map.
 * @returns {Object} Validated configuration object.
 * @private
 */
function getConfig_(preloadedProps) {
  const props = preloadedProps || readScriptProperties_();
  const required = [
    'SPREADSHEET_ID',
    'SHEET_ENTRIES',
    'DATA_START_ROW',
    'DONOR_TYPES'
  ];

  const missing = required.filter(function (key) {
    return !props[key] || !String(props[key]).trim();
  });

  if (missing.length > 0) {
    throw new Error(
      'Missing Script Properties in Project Settings: ' + missing.join(', ') +
      '. Add them under Project Settings > Script Properties.'
    );
  }

  const dataStartRow = Number(props.DATA_START_ROW);
  if (!Number.isInteger(dataStartRow) || dataStartRow < 2) {
    throw new Error('Script Property DATA_START_ROW must be an integer >= 2.');
  }

  const donorTypes = String(props.DONOR_TYPES)
    .split(',')
    .map(function (t) { return t.trim(); })
    .filter(function (t) { return t.length > 0; });

  if (donorTypes.length === 0) {
    throw new Error('Script Property DONOR_TYPES must contain at least one comma-separated donor type.');
  }

  return {
    spreadsheetId: String(props.SPREADSHEET_ID).trim(),
    sheetEntries: String(props.SHEET_ENTRIES).trim(),
    dataStartRow: dataStartRow,
    donorTypes: donorTypes
  };
}

/**
 * Creates a tagged validation Error so expected user-input errors log as warnings.
 * @param {string} message Validation failure message.
 * @returns {Error}
 * @private
 */
function validationError_(message) {
  const err = new Error(message);
  err.isValidationError = true;
  return err;
}

/**
 * Acquires the script lock with a user-friendly error on timeout.
 * @returns {GoogleAppsScript.Lock.Lock}
 * @private
 */
function acquireScriptLock_() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(LOCK_TIMEOUT_MS);
    return lock;
  } catch (err) {
    throw validationError_('Another user is currently saving an entry. Please wait a few seconds and try again.');
  }
}

/**
 * Prevents spreadsheet formula injection (CSV/Sheet injection) by neutralizing
 * leading =, +, -, @, tab, or carriage-return characters.
 * @param {string} text Raw text input.
 * @returns {string} Safe cell string.
 * @private
 */
function sanitizeCellText_(text) {
  const str = String(text || '').trim();
  if (!str) return '';
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

/**
 * Serves the responsive Donation & Balance Tracker web app after verifying email allowlist access.
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function authError_(message, email, diagnostics) {
  const err = new Error(ACCESS_DENIED_PREFIX + message);
  err.isAuthError = true;
  err.userEmail = email || '';
  err.diagnostics = diagnostics || null;
  return err;
}

/**
 * Serves the responsive Donation & Balance Tracker web app.
 * Authentication is handled cleanly inside the app via Email OTP + signed 30-day tokens.
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  try {
    logEvent_('INFO', 'DO_GET', 'Serving web app shell (OTP login gate)');
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Donation & Balance Tracker')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    if (err && err.isAuthError) {
      logEvent_('WARN', 'DO_GET_AUTH_DENIED', err.message, { userEmail: err.userEmail || '' });
      return HtmlService.createHtmlOutput(buildAccessDeniedHtml_(err.message, err.userEmail, err.diagnostics))
        .setTitle('Access Denied — Donation & Balance Tracker')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    const ref = makeErrorRef_();
    logEvent_('ERROR', 'DO_GET_FAILED', err && err.stack ? err.stack : String(err || ''), { ref: ref });
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><body style="font-family:-apple-system,BlinkMacSystemFont,Segoe UI,Arial,sans-serif;padding:24px;background:#090e1a;color:#f8fafc;">' +
      '<div style="max-width:500px;margin:40px auto;background:#111827;border:1.5px solid #f87171;border-radius:16px;padding:24px;text-align:center;">' +
      '<h2 style="margin:0 0 10px;">Unable to load Donation &amp; Balance Tracker</h2>' +
      '<p style="color:#e2e8f0;line-height:1.5;">A temporary error occurred while opening the tracker. Please try again shortly or contact the ' + escapeXml_(ADMIN_TEAM_NAME) + '.</p>' +
      '<p style="font-size:13px;color:#fcd34d;background:#0f172a;border:1px solid #334155;border-radius:8px;padding:8px 12px;">Error Reference: <strong>' + escapeXml_(ref) + '</strong></p>' +
      '<button type="button" onclick="window.location.reload()" style="margin-top:10px;padding:10px 18px;border:none;border-radius:10px;background:#4338ca;color:#fff;font-weight:700;cursor:pointer;">Try Again</button>' +
      '</div></body></html>'
    ).setTitle('Application Error').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
}

/**
 * Reads all donation entries from the Donations Entry sheet using an open Spreadsheet instance.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Open spreadsheet instance.
 * @param {Object} cfg Validated application config.
 * @returns {{entries: Array<Object>, tz: string}}
 * @private
 */
function readDonationEntries_(ss, cfg) {
  const sheet = ss.getSheetByName(cfg.sheetEntries);
  if (!sheet) {
    throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
  }

  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const lastRow = sheet.getLastRow();
  const entries = [];
  const defaultDonorType = cfg.donorTypes[0];

  if (lastRow >= cfg.dataStartRow) {
    const numRows = lastRow - cfg.dataStartRow + 1;
    const values = sheet.getRange(cfg.dataStartRow, 2, numRows, 8).getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const slNo = row[0];
      const rawDate = row[1];
      const donorName = String(row[2] || '').trim();
      const cash = parseAmount_(row[3]);
      const bank = parseAmount_(row[4]);
      const remarks = String(row[6] || '').trim();
      const donorType = String(row[7] || defaultDonorType).trim() || defaultDonorType;

      // Skip blank formatted rows
      if (!slNo && !rawDate && !donorName && cash === 0 && bank === 0) {
        continue;
      }

      const dateStr = formatDateIso_(rawDate, tz);
      if (!dateStr) {
        console.warn('readDonationEntries_: Row ' + (cfg.dataStartRow + i) + ' has an unrecognized or empty date.');
      }

      entries.push({
        rowNumber: cfg.dataStartRow + i,
        slNo: Number(slNo) || (entries.length + 1),
        date: dateStr,
        donorName: donorName,
        cash: cash,
        bank: bank,
        total: cash + bank,
        remarks: remarks,
        donorType: donorType
      });
    }
  }

  return { entries: entries, tz: tz };
}

/**
 * Builds the full app payload from an already-open Spreadsheet instance.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Open spreadsheet instance.
 * @param {Object} cfg Validated application config.
 * @returns {Object} Structured entries, KPIs, and analytics.
 * @private
 */
function buildAppData_(ss, cfg) {
  const result = readDonationEntries_(ss, cfg);
  const payload = buildAnalyticsPayload_(result.entries, cfg.donorTypes);
  console.log('buildAppData_: Loaded ' + result.entries.length + ' entries.');
  return payload;
}

/**
 * Fetches all donation entries and computed views/analytics for an authorized user.
 * @returns {Object} Structured entries, summary KPIs, monthly breakdown, donor-type breakdown, and currentUser.
 */
function getAppData(authToken) {
  let auth = null;
  try {
    auth = requireAuthorizedUser_(authToken);
    const cfg = getConfig_(auth.props);
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const payload = buildAppData_(ss, cfg);
    payload.currentUser = auth.email;
    logEvent_('INFO', 'GET_APP_DATA', 'Loaded ' + payload.summary.totalCount + ' entries', { userEmail: auth.email, props: auth.props });
    return payload;
  } catch (err) {
    handleServerError_('GET_APP_DATA', err, 'Failed to load tracker data.', auth ? auth.email : '', auth ? auth.props : null);
  }
}

/**
 * Generates a formatted PDF monthly/daily summary statement for the selected Donation View filter.
 * @param {string} monthKey 'ALL' or 'YYYY-MM'
 * @param {string} donorType 'ALL' or specific donor type
 * @param {string=} dateFilter Optional 'ALL' or 'YYYY-MM-DD' for daily statements
 * @returns {{filename: string, base64: string}} Base64-encoded PDF file payload
 */
function exportDonationViewPdf(monthKey, donorType, dateFilter, authToken) {
  let auth = null;
  try {
    auth = requireAuthorizedUser_(authToken);
    const selectedMonth = String(monthKey || 'ALL').trim();
    const selectedType = String(donorType || 'ALL').trim();
    const selectedDate = String(dateFilter || '').trim();
    const hasDateFilter = Boolean(selectedDate && selectedDate !== 'ALL');

    if (hasDateFilter && !isValidIsoDate_(selectedDate)) {
      throw validationError_('Please select a valid date (YYYY-MM-DD) for PDF export.');
    }

    const cfg = getConfig_(auth.props);
    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const result = readDonationEntries_(ss, cfg);

    if (selectedMonth !== 'ALL' && !/^\d{4}-\d{2}$/.test(selectedMonth)) {
      throw validationError_('Please select a valid month (YYYY-MM) for PDF export.');
    }

    const filtered = result.entries.filter(function (e) {
      if (hasDateFilter) {
        if (e.date !== selectedDate) return false;
      } else if (selectedMonth !== 'ALL' && (!e.date || e.date.slice(0, 7) !== selectedMonth)) {
        return false;
      }
      if (selectedType !== 'ALL' && e.donorType !== selectedType) {
        return false;
      }
      return true;
    }).sort(function (a, b) {
      const da = a.date || '';
      const db = b.date || '';
      if (da !== db) return da < db ? -1 : 1;
      return (a.slNo || 0) - (b.slNo || 0);
    });

    if (filtered.length === 0) {
      throw validationError_('No donations match the selected date/month and donor type.');
    }

    let totalCash = 0;
    let totalBank = 0;
    let totalAll = 0;
    const typeTotalsMap = {};

    const tableRowsHtml = filtered.map(function (e, idx) {
      totalCash += e.cash;
      totalBank += e.bank;
      totalAll += e.total;
      const tKey = e.donorType || 'Other';
      if (!typeTotalsMap[tKey]) {
        typeTotalsMap[tKey] = { type: tKey, count: 0, cash: 0, bank: 0, total: 0 };
      }
      typeTotalsMap[tKey].count += 1;
      typeTotalsMap[tKey].cash += e.cash;
      typeTotalsMap[tKey].bank += e.bank;
      typeTotalsMap[tKey].total += e.total;

      const rowBg = idx % 2 === 1 ? 'background:#f8fafc;' : '';
      const cashCell = e.cash > 0 ? formatNumberServer_(e.cash) : '&mdash;';
      const bankCell = e.bank > 0 ? formatNumberServer_(e.bank) : '&mdash;';
      const remarksText = e.remarks ? escapeXml_(e.remarks) : '&mdash;';
      return '<tr style="' + rowBg + '">' +
        '<td class="center muted">' + (idx + 1) + '</td>' +
        '<td class="nowrap">' + escapeXml_(e.date || '&mdash;') + '</td>' +
        '<td>' + escapeXml_(e.donorName) + '</td>' +
        '<td>' + escapeXml_(tKey) + '</td>' +
        '<td class="num nowrap">' + cashCell + '</td>' +
        '<td class="num nowrap">' + bankCell + '</td>' +
        '<td class="num bold nowrap">' + formatNumberServer_(e.total) + '</td>' +
        '<td class="small">' + remarksText + '</td>' +
      '</tr>';
    }).join('');

    const avgGift = filtered.length > 0 ? Math.round(totalAll / filtered.length) : 0;
    const cashPct = totalAll > 0 ? ((totalCash / totalAll) * 100).toFixed(1) : '0.0';
    const bankPct = totalAll > 0 ? ((totalBank / totalAll) * 100).toFixed(1) : '0.0';

    let typeSummaryHtml = '';
    const typeKeys = Object.keys(typeTotalsMap).sort(function (a, b) {
      return typeTotalsMap[b].total - typeTotalsMap[a].total;
    });
    if (selectedType === 'ALL' && typeKeys.length > 1) {
      const tRows = typeKeys.map(function (k) {
        const t = typeTotalsMap[k];
        const share = totalAll > 0 ? ((t.total / totalAll) * 100).toFixed(1) : '0.0';
        return '<tr>' +
          '<td>' + escapeXml_(t.type) + '</td>' +
          '<td class="num">' + t.count + '</td>' +
          '<td class="num nowrap">' + (t.cash > 0 ? formatNumberServer_(t.cash) : '&mdash;') + '</td>' +
          '<td class="num nowrap">' + (t.bank > 0 ? formatNumberServer_(t.bank) : '&mdash;') + '</td>' +
          '<td class="num bold nowrap">' + formatRsServer_(t.total) + '</td>' +
          '<td class="num">' + share + '%</td>' +
        '</tr>';
      }).join('');
      typeSummaryHtml =
        '<div class="section-label">Summary by Donor Type</div>' +
        '<table class="summary-table">' +
          '<thead><tr>' +
            '<th style="width:32%;">Donor Type</th>' +
            '<th class="num" style="width:10%;">Count</th>' +
            '<th class="num" style="width:14%;">Cash</th>' +
            '<th class="num" style="width:16%;">Bank / UPI</th>' +
            '<th class="num" style="width:18%;">Total</th>' +
            '<th class="num" style="width:10%;">Share</th>' +
          '</tr></thead>' +
          '<tbody>' + tRows + '</tbody>' +
        '</table>';
    }

    const reportHeading = hasDateFilter ? 'Daily Donation Statement' : 'Monthly Donation Statement';
    const monthLabel = hasDateFilter
      ? selectedDate
      : (selectedMonth === 'ALL' ? 'All Months' : formatMonthLabel_(selectedMonth));
    const typeLabel = selectedType === 'ALL' ? 'All Donor Types' : selectedType;
    const generatedDate = Utilities.formatDate(new Date(), result.tz, 'yyyy-MM-dd');

    const html =
      '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
      '@page { size: A4 portrait; margin: 10mm 10mm 11mm 10mm; }' +
      'body { font-family: Arial, Helvetica, sans-serif; color: #0f172a; margin: 0; padding: 0; font-size: 8.5px; line-height: 1.28; }' +
      '.header { border-bottom: 1.8px solid #1e293b; padding-bottom: 5px; margin-bottom: 8px; }' +
      '.header-tbl { width: 100%; border-collapse: collapse; }' +
      '.header-tbl td { border: none; padding: 0; vertical-align: bottom; }' +
      '.header h1 { font-size: 13.5px; margin: 0 0 2px 0; color: #0f172a; letter-spacing: 0.01em; }' +
      '.meta { font-size: 8.2px; color: #475569; margin: 0; }' +
      '.right { text-align: right; }' +
      '.kpi-table { width: 100%; border-collapse: separate; border-spacing: 4px 0; margin: 0 -4px 8px -4px; table-layout: fixed; page-break-inside: avoid; }' +
      '.kpi-cell { border: 1px solid #cbd5e1; border-top: 2.5px solid #475569; border-radius: 3px; padding: 5px 7px; background: #f8fafc; vertical-align: top; }' +
      '.kpi-cell.highlight { background: #eef2ff; border-color: #a5b4fc; border-top-color: #3730a3; }' +
      '.kpi-cell.cash { border-top-color: #047857; }' +
      '.kpi-cell.bank { border-top-color: #0369a1; }' +
      '.kpi-cell.donors { border-top-color: #b45309; }' +
      '.kpi-label { font-size: 7.2px; text-transform: uppercase; color: #475569; font-weight: bold; margin-bottom: 1px; }' +
      '.kpi-val { font-size: 11px; font-weight: bold; color: #0f172a; }' +
      '.kpi-cell.highlight .kpi-val { color: #312e81; }' +
      '.kpi-sub { font-size: 7.1px; color: #64748b; margin-top: 1px; }' +
      '.data-table { width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 8.2px; }' +
      '.data-table thead { display: table-header-group; }' +
      '.data-table th, .data-table td { border: 0.75px solid #cbd5e1; padding: 3.5px 4px; vertical-align: top; word-wrap: break-word; overflow-wrap: break-word; }' +
      '.data-table th { background: #1e293b; color: #ffffff; font-size: 7.3px; text-transform: uppercase; text-align: left; font-weight: bold; letter-spacing: 0.02em; }' +
      '.data-table th.num, .data-table td.num { text-align: right; }' +
      '.data-table th.center, .data-table td.center { text-align: center; }' +
      '.data-table tr { page-break-inside: avoid; break-inside: avoid; }' +
      '.nowrap { white-space: nowrap; }' +
      '.muted { color: #64748b; }' +
      '.small { font-size: 7.6px; color: #334155; }' +
      '.bold { font-weight: bold; }' +
      '.total-row td { background: #e2e8f0; font-weight: bold; border-top: 1.6px solid #334155; font-size: 8.5px; padding: 4px 4px; }' +
      '.section-label { font-size: 8px; font-weight: bold; text-transform: uppercase; color: #1e293b; margin: 9px 0 3px 0; letter-spacing: 0.04em; page-break-after: avoid; }' +
      '.summary-table { width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 8px; page-break-inside: avoid; }' +
      '.summary-table th, .summary-table td { border: 0.75px solid #cbd5e1; padding: 3px 5px; }' +
      '.summary-table th { background: #f1f5f9; color: #1e293b; font-size: 7.2px; text-transform: uppercase; text-align: left; }' +
      '.summary-table th.num, .summary-table td.num { text-align: right; }' +
      '.footer { margin-top: 8px; padding-top: 4px; border-top: 0.75px solid #cbd5e1; font-size: 7.2px; color: #64748b; }' +
      '.footer-tbl { width: 100%; border-collapse: collapse; }' +
      '.footer-tbl td { border: none; padding: 0; }' +
      '</style></head><body>' +
      '<div class="header">' +
        '<table class="header-tbl"><tr>' +
          '<td><h1>' + escapeXml_(reportHeading) + '</h1>' +
          '<p class="meta">Period: <strong>' + escapeXml_(monthLabel) + '</strong> &nbsp;|&nbsp; Donor Type: <strong>' + escapeXml_(typeLabel) + '</strong></p></td>' +
          '<td class="right meta">Generated: <strong>' + escapeXml_(generatedDate) + '</strong><br>' + filtered.length + ' record' + (filtered.length === 1 ? '' : 's') + ' &bull; A4 Compact</td>' +
        '</tr></table>' +
      '</div>' +
      '<table class="kpi-table"><tr>' +
        '<td class="kpi-cell highlight"><div class="kpi-label">Total Received</div><div class="kpi-val">' + formatRsServer_(totalAll) + '</div><div class="kpi-sub">Combined total</div></td>' +
        '<td class="kpi-cell cash"><div class="kpi-label">Cash</div><div class="kpi-val">' + formatRsServer_(totalCash) + '</div><div class="kpi-sub">' + cashPct + '% share</div></td>' +
        '<td class="kpi-cell bank"><div class="kpi-label">Bank / UPI</div><div class="kpi-val">' + formatRsServer_(totalBank) + '</div><div class="kpi-sub">' + bankPct + '% share</div></td>' +
        '<td class="kpi-cell donors"><div class="kpi-label">Donors</div><div class="kpi-val">' + filtered.length + '</div><div class="kpi-sub">Avg: ' + formatRsServer_(avgGift) + '</div></td>' +
      '</tr></table>' +
      '<table class="data-table">' +
        '<thead><tr>' +
          '<th class="center" style="width:4%;">Sl</th>' +
          '<th style="width:10%;">Date</th>' +
          '<th style="width:31%;">Donor Name &amp; Address</th>' +
          '<th style="width:12%;">Type</th>' +
          '<th class="num" style="width:9%;">Cash</th>' +
          '<th class="num" style="width:10%;">Bank/UPI</th>' +
          '<th class="num" style="width:10%;">Total</th>' +
          '<th style="width:14%;">Remarks</th>' +
        '</tr></thead>' +
        '<tbody>' +
          tableRowsHtml +
          '<tr class="total-row">' +
            '<td colspan="4">TOTAL (' + filtered.length + ' record' + (filtered.length === 1 ? '' : 's') + ')</td>' +
            '<td class="num nowrap">' + formatRsServer_(totalCash) + '</td>' +
            '<td class="num nowrap">' + formatRsServer_(totalBank) + '</td>' +
            '<td class="num nowrap">' + formatRsServer_(totalAll) + '</td>' +
            '<td></td>' +
          '</tr>' +
        '</tbody>' +
      '</table>' +
      typeSummaryHtml +
      '<div class="footer">' +
        '<table class="footer-tbl"><tr>' +
          '<td>' + escapeXml_(ADMIN_TEAM_NAME) + ' &bull; Donation &amp; Balance Tracker</td>' +
          '<td class="right">Compact A4 Statement &bull; Amounts in INR (Rs.)</td>' +
        '</tr></table>' +
      '</div>' +
      '</body></html>';

    const safePeriodPart = (hasDateFilter ? selectedDate : (selectedMonth === 'ALL' ? 'All_Months' : selectedMonth)).replace(/[^a-zA-Z0-9_-]/g, '');
    const filename = 'Donation_Summary_' + (safePeriodPart || 'Report') + '.pdf';
    const pdfBlob = Utilities.newBlob(html, 'text/html', 'summary.html').getAs('application/pdf');
    pdfBlob.setName(filename);

    logEvent_('INFO', 'EXPORT_PDF', 'Generated ' + filename + ' (' + filtered.length + ' rows)', { userEmail: auth.email, props: auth.props });
    return {
      filename: filename,
      base64: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    handleServerError_('EXPORT_PDF', err, 'Failed to generate PDF.', auth ? auth.email : '', auth ? auth.props : null);
  }
}

/**
 * Adds a new donation row to the Donations Entry sheet.
 * @param {Object} payload Donation fields from the web app form.
 * @returns {Object} Updated app data payload.
 */
function addDonation(payload, authToken) {
  let lock = null;
  let auth = null;
  try {
    auth = requireAuthorizedUser_(authToken);
    const cfg = getConfig_(auth.props);
    const clean = validatePayload_(payload, cfg.donorTypes);
    lock = acquireScriptLock_();

    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    appendDonationRow_(ss, clean, cfg);
    SpreadsheetApp.flush();
    logEvent_('INFO', 'ADD_DONATION', 'Added total=' + (clean.cash + clean.bank) + ' type=' + clean.donorType, { userEmail: auth.email, props: auth.props });
    const data = buildAppData_(ss, cfg);
    data.currentUser = auth.email;
    return data;
  } catch (err) {
    handleServerError_('ADD_DONATION', err, 'Failed to add donation.', auth ? auth.email : '', auth ? auth.props : null);
  } finally {
    if (lock && lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Updates an existing donation row in the Donations Entry sheet.
 * @param {Object} payload Donation fields including rowNumber and optional slNo verification.
 * @returns {Object} Updated app data payload.
 */
function updateDonation(payload, authToken) {
  let lock = null;
  let auth = null;
  try {
    auth = requireAuthorizedUser_(authToken);
    const cfg = getConfig_(auth.props);
    const rowNumber = Number(payload && payload.rowNumber);
    if (!Number.isInteger(rowNumber) || rowNumber < cfg.dataStartRow) {
      throw validationError_('Invalid row number for update.');
    }

    const clean = validatePayload_(payload, cfg.donorTypes);
    lock = acquireScriptLock_();

    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const sheet = ss.getSheetByName(cfg.sheetEntries);
    if (!sheet) {
      throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
    }

    if (rowNumber > sheet.getLastRow()) {
      throw validationError_('Target row no longer exists. Please refresh and try again.');
    }

    if (payload && payload.slNo !== undefined && payload.slNo !== null && payload.slNo !== '') {
      const actualSlNo = Number(sheet.getRange(rowNumber, 2).getValue());
      if (actualSlNo !== Number(payload.slNo)) {
        throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
      }
    }

    const dateObj = parseIsoDate_(clean.date);
    const rowValues = [
      dateObj,
      sanitizeCellText_(clean.donorName),
      clean.cash > 0 ? clean.cash : '',
      clean.bank > 0 ? clean.bank : '',
      '=E' + rowNumber + '+F' + rowNumber,
      sanitizeCellText_(clean.remarks),
      clean.donorType
    ];

    sheet.getRange(rowNumber, 3, 1, 7).setValues([rowValues]);
    sheet.getRange(rowNumber, 3).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    logEvent_('INFO', 'UPDATE_DONATION', 'Updated row=' + rowNumber + ' total=' + (clean.cash + clean.bank), { userEmail: auth.email, props: auth.props });
    const data = buildAppData_(ss, cfg);
    data.currentUser = auth.email;
    return data;
  } catch (err) {
    handleServerError_('UPDATE_DONATION', err, 'Failed to update donation.', auth ? auth.email : '', auth ? auth.props : null);
  } finally {
    if (lock && lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Deletes a donation row and renumbers Sl No sequentially.
 * @param {number} rowNumber 1-based sheet row index to delete.
 * @param {number=} expectedSlNo Optional Sl No to guard against stale-row deletes.
 * @returns {Object} Updated app data payload.
 */
function deleteDonation(rowNumber, expectedSlNo, authToken) {
  let lock = null;
  let auth = null;
  try {
    auth = requireAuthorizedUser_(authToken);
    const cfg = getConfig_(auth.props);
    const targetRow = Number(rowNumber);
    if (!Number.isInteger(targetRow) || targetRow < cfg.dataStartRow) {
      throw validationError_('Invalid row number for deletion.');
    }

    lock = acquireScriptLock_();

    const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
    const sheet = ss.getSheetByName(cfg.sheetEntries);
    if (!sheet) {
      throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
    }

    if (targetRow > sheet.getLastRow()) {
      throw validationError_('Target row no longer exists. Please refresh and try again.');
    }

    if (expectedSlNo !== undefined && expectedSlNo !== null && expectedSlNo !== '') {
      const actualSlNo = Number(sheet.getRange(targetRow, 2).getValue());
      if (actualSlNo !== Number(expectedSlNo)) {
        throw validationError_('This entry was modified or moved by another user. Please refresh and try again.');
      }
    }

    sheet.deleteRow(targetRow);
    renumberSlNo_(sheet, cfg.dataStartRow);
    SpreadsheetApp.flush();
    logEvent_('INFO', 'DELETE_DONATION', 'Deleted row=' + targetRow + ' slNo=' + (expectedSlNo || ''), { userEmail: auth.email, props: auth.props });
    const data = buildAppData_(ss, cfg);
    data.currentUser = auth.email;
    return data;
  } catch (err) {
    handleServerError_('DELETE_DONATION', err, 'Failed to delete donation.', auth ? auth.email : '', auth ? auth.props : null);
  } finally {
    if (lock && lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Escapes XML special characters and removes invalid XML 1.0 control chars.
 * @private
 */
function escapeXml_(str) {
  return String(str || '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Formats a number in Rs. for server-side PDF rendering.
 * @private
 */
function formatRsServer_(num) {
  return 'Rs. ' + Number(num || 0).toLocaleString('en-IN', { maximumFractionDigits: 2 });
}

/**
 * Formats a number with Indian locale grouping without currency prefix for PDF rows.
 * @private
 */
function formatNumberServer_(num) {
  return Number(num || 0).toLocaleString('en-IN', { maximumFractionDigits: 2 });
}

/**
 * Appends a validated donation row to Donations Entry.
 * @private
 */
function appendDonationRow_(ss, clean, cfg) {
  const sheet = ss.getSheetByName(cfg.sheetEntries);
  if (!sheet) {
    throw new Error('Sheet "' + cfg.sheetEntries + '" not found.');
  }

  const state = getSheetAppendState_(sheet, cfg.dataStartRow);
  const nextRow = state.lastDataRow + 1;
  const nextSlNo = state.maxSlNo + 1;
  const dateObj = parseIsoDate_(clean.date);

  const rowValues = [
    nextSlNo,
    dateObj,
    sanitizeCellText_(clean.donorName),
    clean.cash > 0 ? clean.cash : '',
    clean.bank > 0 ? clean.bank : '',
    '=E' + nextRow + '+F' + nextRow,
    sanitizeCellText_(clean.remarks),
    clean.donorType
  ];

  sheet.getRange(nextRow, 2, 1, 8).setValues([rowValues]);
  sheet.getRange(nextRow, 3).setNumberFormat('yyyy-mm-dd');
  console.log('appendDonationRow_: Added donation Sl No ' + nextSlNo + ' at row ' + nextRow + '.');
}

/**
 * Validates whether a YYYY-MM-DD string represents a real calendar date.
 * @private
 */
function isValidIsoDate_(iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return false;
  const parts = iso.split('-').map(Number);
  const y = parts[0];
  const m = parts[1];
  const d = parts[2];
  if (m < 1 || m > 12 || d < 1 || d > 31) return false;
  const dt = new Date(y, m - 1, d, 12, 0, 0);
  return dt.getFullYear() === y && (dt.getMonth() + 1) === m && dt.getDate() === d;
}

/**
 * Validates and normalizes incoming form payload.
 * @private
 */
function validatePayload_(payload, donorTypes) {
  if (!payload || typeof payload !== 'object') {
    throw validationError_('Invalid request payload.');
  }

  const date = String(payload.date || '').trim();
  if (!isValidIsoDate_(date)) {
    throw validationError_('Please enter a valid calendar date (YYYY-MM-DD).');
  }

  const donorName = String(payload.donorName || '').trim();
  if (!donorName) {
    throw validationError_('Donor name is required.');
  }
  if (donorName.length > MAX_DONOR_NAME_LEN) {
    throw validationError_('Donor name must be ' + MAX_DONOR_NAME_LEN + ' characters or fewer.');
  }

  const rawCash = payload.cash === '' || payload.cash === null || payload.cash === undefined ? 0 : Number(payload.cash);
  const rawBank = payload.bank === '' || payload.bank === null || payload.bank === undefined ? 0 : Number(payload.bank);
  if (!Number.isFinite(rawCash) || !Number.isFinite(rawBank) || rawCash < 0 || rawBank < 0) {
    throw validationError_('Cash and Bank/UPI amounts must be valid non-negative numbers.');
  }

  const cash = Math.round(rawCash * 100) / 100;
  const bank = Math.round(rawBank * 100) / 100;
  if (cash + bank <= 0) {
    throw validationError_('Enter a Cash or Bank/UPI amount greater than 0.');
  }

  const donorType = String(payload.donorType || '').trim();
  if (donorTypes.indexOf(donorType) === -1) {
    throw validationError_('Please select a valid Donor Type.');
  }

  const remarks = String(payload.remarks || '').trim();
  if (remarks.length > MAX_REMARKS_LEN) {
    throw validationError_('Remarks must be ' + MAX_REMARKS_LEN + ' characters or fewer.');
  }

  return {
    date: date,
    donorName: donorName,
    cash: cash,
    bank: bank,
    remarks: remarks,
    donorType: donorType
  };
}

/**
 * Builds summary KPIs, monthwise breakdown, and donor type breakdown.
 * @private
 */
function buildAnalyticsPayload_(entries, donorTypes) {
  let totalCash = 0;
  let totalBank = 0;
  const monthMap = {};
  const typeMap = {};

  donorTypes.forEach(function (t) {
    typeMap[t] = { type: t, count: 0, cash: 0, bank: 0, total: 0 };
  });

  entries.forEach(function (e) {
    totalCash += e.cash;
    totalBank += e.bank;

    const monthKey = e.date ? e.date.slice(0, 7) : 'Unknown';
    if (!monthMap[monthKey]) {
      monthMap[monthKey] = {
        monthKey: monthKey,
        monthLabel: formatMonthLabel_(monthKey),
        donors: 0,
        cash: 0,
        bank: 0,
        total: 0
      };
    }
    monthMap[monthKey].donors += 1;
    monthMap[monthKey].cash += e.cash;
    monthMap[monthKey].bank += e.bank;
    monthMap[monthKey].total += e.total;

    if (!typeMap[e.donorType]) {
      typeMap[e.donorType] = { type: e.donorType, count: 0, cash: 0, bank: 0, total: 0 };
    }
    typeMap[e.donorType].count += 1;
    typeMap[e.donorType].cash += e.cash;
    typeMap[e.donorType].bank += e.bank;
    typeMap[e.donorType].total += e.total;
  });

  const totalFunds = totalCash + totalBank;

  const monthly = Object.keys(monthMap)
    .sort()
    .map(function (key) {
      return monthMap[key];
    });

  let runningBalance = 0;
  monthly.forEach(function (m) {
    runningBalance += m.total;
    m.cumulative = runningBalance;
    m.share = totalFunds > 0 ? (m.total / totalFunds) * 100 : 0;
  });

  const byType = Object.keys(typeMap).map(function (key) {
    const item = typeMap[key];
    item.avg = item.count > 0 ? item.total / item.count : 0;
    item.share = totalFunds > 0 ? (item.total / totalFunds) * 100 : 0;
    return item;
  });

  return {
    entries: entries.slice().reverse(),
    donorTypes: donorTypes,
    summary: {
      totalFunds: totalFunds,
      totalCash: totalCash,
      totalBank: totalBank,
      totalCount: entries.length
    },
    monthly: monthly,
    byType: byType
  };
}

/**
 * Finds the last data row and highest Sl No in a single sheet read.
 * @private
 */
function getSheetAppendState_(sheet, dataStartRow) {
  const lastRow = sheet.getLastRow();
  if (lastRow < dataStartRow) {
    return { lastDataRow: dataStartRow - 1, maxSlNo: 0 };
  }

  const vals = sheet.getRange(dataStartRow, 2, lastRow - dataStartRow + 1, 5).getValues();
  let lastDataRow = dataStartRow - 1;
  let maxSlNo = 0;

  for (let i = 0; i < vals.length; i++) {
    const slCell = vals[i][0];
    const dateCell = vals[i][1];
    const nameCell = vals[i][2];
    const cashCell = vals[i][3];
    const bankCell = vals[i][4];

    if (slCell !== '' || dateCell !== '' || nameCell !== '' || cashCell !== '' || bankCell !== '') {
      lastDataRow = dataStartRow + i;
      const n = Number(slCell);
      if (!isNaN(n) && n > maxSlNo) {
        maxSlNo = n;
      }
    }
  }

  return { lastDataRow: lastDataRow, maxSlNo: maxSlNo };
}

/**
 * Renumbers Sl No sequentially starting at 1 for non-empty data rows.
 * @private
 */
function renumberSlNo_(sheet, dataStartRow) {
  const state = getSheetAppendState_(sheet, dataStartRow);
  if (state.lastDataRow < dataStartRow) return;
  const count = state.lastDataRow - dataStartRow + 1;
  const vals = sheet.getRange(dataStartRow, 2, count, 5).getValues();
  const seq = [];
  let nextNum = 1;

  for (let i = 0; i < count; i++) {
    const hasData = vals[i][1] !== '' || vals[i][2] !== '' || vals[i][3] !== '' || vals[i][4] !== '';
    if (hasData) {
      seq.push([nextNum]);
      nextNum += 1;
    } else {
      seq.push(['']);
    }
  }
  sheet.getRange(dataStartRow, 2, count, 1).setValues(seq);
}

/**
 * Parses numeric amount safely.
 * @private
 */
function parseAmount_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (!val) return 0;
  const num = Number(String(val).replace(/[^0-9.-]/g, ''));
  return isNaN(num) ? 0 : num;
}

/**
 * Formats Date or string as YYYY-MM-DD.
 * @private
 */
function formatDateIso_(rawDate, tz) {
  if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
    return Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd');
  }
  const str = String(rawDate || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.slice(0, 10);
  }
  return '';
}

/**
 * Parses YYYY-MM-DD into a local Date object at noon to avoid DST shifts.
 * @private
 */
function parseIsoDate_(iso) {
  const parts = iso.split('-').map(Number);
  return new Date(parts[0], parts[1] - 1, parts[2], 12, 0, 0);
}

/**
 * Formats YYYY-MM into 'Month YYYY' label.
 * @private
 */
function formatMonthLabel_(monthKey) {
  if (!/^\d{4}-\d{2}$/.test(monthKey)) return monthKey;
  const parts = monthKey.split('-').map(Number);
  const months = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];
  return months[parts[1] - 1] + ' ' + parts[0];
}
