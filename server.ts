// Fajr_akademiyasi — Express + Vite to'liq server (port 3000)
// Har bir API so'rovda sessiya, rol va teacher_id / parent_student egasini qat'iy tekshirish

import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import express, { type NextFunction, type Request, type Response } from 'express';
import {
  assertRlsWrite,
  computeAverageGrade,
  computePinLookup,
  createRlsContext,
  decryptPin,
  encryptPin,
  generateId,
  generateUniquePin,
  getOffsetDateISO,
  getParentStudentLinkOrThrow,
  getServerNowISO,
  getTeacherStudentOrThrow,
  getTodayISO,
  hashPin,
  hashToken,
  loadDb,
  sanitizeTimeZone,
  saveDb,
  verifyPinHash,
  type RlsActor,
} from './server/db.ts';
import { buildExcelXlsxBuffer, buildPdfReportBuffer } from './server/exportUtils.ts';
import { formatSurahSelectionSummary, getSurahByNumber } from './src/shared/quranData.ts';
import {
  bahodanBall,
  foizdanBaho,
  type AuthUser,
  type GradeLabel,
  type GradingMode,
  type HistoryPoint,
  type LessonRecord,
  type ParentChildSummary,
  type StudentSummary,
  type UserRole,
} from './src/shared/types.ts';
import {
  FIXED_COMPETITION_CONFIG,
  type CompetitionPhase,
  type CompetitionStatusPayload,
} from './src/shared/competition.ts';

interface AuthContext {
  role: UserRole;
  userId: string;
  email: string;
  tokenHash: string;
}

interface AuthedRequest extends Request {
  auth?: AuthContext;
}

const SESSION_COOKIE = 'fajr_session';
const OAUTH_STATE_COOKIE = 'fajr_oauth_state';
const SESSION_DAYS = 365;
const SESSION_RENEW_THRESHOLD_MS = 12 * 60 * 60 * 1000; // Har 12 soatda avtomatik yangilash
const PIN_MAX_ATTEMPTS = 5;
const PIN_LOCK_MS = 15 * 60 * 1000; // 15 daqiqa bloklash

// Cookie ni xavfsiz ajratib olish
function parseCookies(header?: string): Record<string, string> {
  const out: Record<string, string> = {};
  if (!header) return out;
  for (const part of header.split(';')) {
    const eq = part.indexOf('=');
    if (eq === -1) continue;
    const key = part.slice(0, eq).trim();
    const val = part.slice(eq + 1).trim();
    if (key) out[key] = decodeURIComponent(val);
  }
  return out;
}

function extractRawToken(req: Request): string | null {
  const authHeader = req.headers.authorization;
  if (authHeader && authHeader.startsWith('Bearer ')) {
    const token = authHeader.slice(7).trim();
    if (token) return token;
  }
  const cookies = parseCookies(req.headers.cookie);
  return cookies[SESSION_COOKIE] || null;
}

function isValidDateString(val: unknown): val is string {
  return typeof val === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(val);
}

function isValidTimeHHMM(val: unknown): val is string {
  if (typeof val !== 'string' || !/^\d{2}:\d{2}$/.test(val)) return false;
  const [h, m] = val.split(':').map(Number);
  return h >= 0 && h <= 23 && m >= 0 && m <= 59;
}

// Berilgan IANA vaqt zonasidagi mahalliy (YYYY-MM-DD, HH:MM) vaqtni aniq UTC epoch ms ga aylantirish
function zonedDateTimeToEpochMs(
  dateIso: string,
  timeHHMM: string,
  timeZone: string,
  second = 0
): number {
  const tz = sanitizeTimeZone(timeZone);
  const [y, m, d] = dateIso.split('-').map(Number);
  const [hh, mm] = timeHHMM.split(':').map(Number);
  const targetUtc = Date.UTC(y, m - 1, d, hh, mm, second);
  let guess = targetUtc;
  const fmt = new Intl.DateTimeFormat('en-US', {
    timeZone: tz,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hourCycle: 'h23',
  });
  for (let i = 0; i < 2; i += 1) {
    const parts = fmt.formatToParts(new Date(guess));
    const map: Record<string, number> = {};
    for (const p of parts) {
      if (p.type !== 'literal') map[p.type] = Number(p.value);
    }
    const asUtc = Date.UTC(
      map.year,
      (map.month || 1) - 1,
      map.day || 1,
      (map.hour || 0) % 24,
      map.minute || 0,
      map.second || 0
    );
    const diff = targetUtc - asUtc;
    if (diff === 0) break;
    guess += diff;
  }
  return guess;
}

function computeFixedCompetitionStatus(
  nowMs: number,
  viewerTz: string
): CompetitionStatusPayload {
  const tz = FIXED_COMPETITION_CONFIG.timeZone;
  const start_epoch_ms = zonedDateTimeToEpochMs(
    FIXED_COMPETITION_CONFIG.dateIso,
    FIXED_COMPETITION_CONFIG.startTimeHHMM,
    tz,
    0
  );
  const end_epoch_ms = zonedDateTimeToEpochMs(
    FIXED_COMPETITION_CONFIG.endDateIso,
    FIXED_COMPETITION_CONFIG.endTimeHHMM,
    tz,
    0
  );
  const tashkent_today_iso = getTodayISO(tz);

  let phase: CompetitionPhase = 'countdown';
  if (nowMs >= end_epoch_ms) {
    phase = 'ended';
  } else if (nowMs >= start_epoch_ms) {
    phase = 'today';
  } else {
    phase = 'countdown';
  }

  return {
    title: FIXED_COMPETITION_CONFIG.title,
    date_iso: FIXED_COMPETITION_CONFIG.dateIso,
    start_time_hhmm: FIXED_COMPETITION_CONFIG.startTimeHHMM,
    competition_timezone: tz,
    viewer_timezone: viewerTz,
    server_epoch_ms: nowMs,
    start_epoch_ms,
    end_epoch_ms,
    tashkent_today_iso,
    phase,
  };
}

function sanitizeText(input: unknown, maxLen: number): string {
  if (typeof input !== 'string') return '';
  return input.trim().slice(0, maxLen);
}

// Qurilmadan avtomatik kelgan IANA vaqt zonasini tekshirib olish
function getRequestTimeZone(req: Request): string {
  return sanitizeTimeZone(req.headers['x-timezone']);
}

// CSRF tekshiruvi: mutatsiya so'rovlari uchun X-Requested-With yoki Origin mosligi
function csrfGuard(req: Request, res: Response, next: NextFunction) {
  if (req.method === 'GET' || req.method === 'HEAD' || req.method === 'OPTIONS') {
    return next();
  }
  const customHeader = req.headers['x-requested-with'];
  if (customHeader === 'FajrApp') {
    return next();
  }
  // Agar Bearer token bo'lsa, cookie-CSRF xavfi yo'q
  if (req.headers.authorization?.startsWith('Bearer ')) {
    return next();
  }
  const origin = req.headers.origin;
  const host = (req.headers['x-forwarded-host'] as string) || req.headers.host;
  if (origin && host) {
    try {
      const originHost = new URL(origin).host;
      if (originHost === host) return next();
    } catch {
      // Noto'g'ri origin
    }
  }
  return res.status(403).json({ error: "Xavfsizlik tekshiruvidan o'tmadi." });
}

function isSecureRequest(req: Request): boolean {
  return (
    req.secure ||
    req.headers['x-forwarded-proto'] === 'https' ||
    process.env.NODE_ENV === 'production'
  );
}

function getBaseUrl(req: Request): string {
  const envUrl = process.env.APP_URL?.trim();
  if (envUrl && /^https?:\/\//i.test(envUrl) && !envUrl.includes('MY_APP_URL')) {
    return envUrl.replace(/\/+$/, '');
  }
  const proto = isSecureRequest(req) ? 'https' : 'http';
  const host = (req.headers['x-forwarded-host'] as string) || req.headers.host || 'localhost:3000';
  return `${proto}://${host}`;
}

function appendCookie(res: Response, cookieValue: string) {
  const existing = res.getHeader('Set-Cookie');
  if (!existing) {
    res.setHeader('Set-Cookie', cookieValue);
  } else if (Array.isArray(existing)) {
    res.setHeader('Set-Cookie', [...existing, cookieValue]);
  } else {
    res.setHeader('Set-Cookie', [String(existing), cookieValue]);
  }
}

function setSessionCookie(req: Request, res: Response, rawToken: string) {
  const maxAge = SESSION_DAYS * 24 * 60 * 60;
  const expiresUtc = new Date(Date.now() + maxAge * 1000).toUTCString();
  const parts = [
    `${SESSION_COOKIE}=${encodeURIComponent(rawToken)}`,
    'Path=/',
    'HttpOnly',
    `Max-Age=${maxAge}`,
    `Expires=${expiresUtc}`,
  ];
  if (isSecureRequest(req)) {
    parts.push('Secure', 'SameSite=None', 'Partitioned');
  } else {
    parts.push('SameSite=Lax');
  }
  appendCookie(res, parts.join('; '));
}

function clearSessionCookie(req: Request, res: Response) {
  const parts = [
    `${SESSION_COOKIE}=`,
    'Path=/',
    'HttpOnly',
    'Max-Age=0',
    'Expires=Thu, 01 Jan 1970 00:00:00 GMT',
  ];
  if (isSecureRequest(req)) {
    parts.push('Secure', 'SameSite=None', 'Partitioned');
  } else {
    parts.push('SameSite=Lax');
  }
  appendCookie(res, parts.join('; '));
}

function setOAuthStateCookie(req: Request, res: Response, value: string) {
  const parts = [
    `${OAUTH_STATE_COOKIE}=${encodeURIComponent(value)}`,
    'Path=/api/auth/google',
    'HttpOnly',
    'Max-Age=600',
  ];
  if (isSecureRequest(req)) {
    parts.push('Secure', 'SameSite=Lax');
  } else {
    parts.push('SameSite=Lax');
  }
  appendCookie(res, parts.join('; '));
}

function clearOAuthStateCookie(req: Request, res: Response) {
  const parts = [
    `${OAUTH_STATE_COOKIE}=`,
    'Path=/api/auth/google',
    'HttpOnly',
    'Max-Age=0',
    'Expires=Thu, 01 Jan 1970 00:00:00 GMT',
  ];
  if (isSecureRequest(req)) {
    parts.push('Secure', 'SameSite=Lax');
  } else {
    parts.push('SameSite=Lax');
  }
  appendCookie(res, parts.join('; '));
}

// Sessiyani avtomatik uzaytirish (brauzer / telefon qayta yoqilganda ham o'chib ketmasligi uchun)
function renewSessionIfNeeded(
  req: Request,
  res: Response,
  rawToken: string,
  tokenHash: string,
  force = false
) {
  const db = loadDb();
  const session = db.sessions.find((s) => s.token_hash === tokenHash);
  if (!session) return null;
  const now = Date.now();
  const expiresMs = new Date(session.expires_at).getTime();
  if (expiresMs <= now) return null;

  const fullDurationMs = SESSION_DAYS * 24 * 60 * 60 * 1000;
  const remainingMs = expiresMs - now;
  if (force || fullDurationMs - remainingMs >= SESSION_RENEW_THRESHOLD_MS) {
    session.expires_at = new Date(now + fullDurationMs).toISOString();
    saveDb(db);
    setSessionCookie(req, res, rawToken);
  }
  return session;
}

function createSessionForUser(
  req: Request,
  res: Response,
  role: UserRole,
  userId: string,
  email: string
): { user: AuthUser; token: string } {
  const db = loadDb();
  const rawToken = crypto.randomBytes(32).toString('hex');
  const tokenHash = hashToken(rawToken);
  const expiresAt = new Date(Date.now() + SESSION_DAYS * 24 * 60 * 60 * 1000).toISOString();

  db.sessions.push({
    token_hash: tokenHash,
    role,
    user_id: userId,
    email,
    created_at: new Date().toISOString(),
    expires_at: expiresAt,
  });
  const now = Date.now();
  db.sessions = db.sessions.filter((s) => new Date(s.expires_at).getTime() > now);
  saveDb(db);

  setSessionCookie(req, res, rawToken);
  const user = buildAuthUser({ role, userId, email, tokenHash })!;
  return { user, token: rawToken };
}

function createOrLoadUserAndSession(
  req: Request,
  res: Response,
  role: UserRole,
  rawEmail: string,
  rawIsm: string
): { user: AuthUser; token: string } {
  const db = loadDb();
  let userId = '';

  if (role === 'teacher') {
    let teacher = db.teachers.find((t) => t.email.toLowerCase() === rawEmail);
    if (!teacher) {
      const displayName = rawIsm || rawEmail.split('@')[0];
      const isFirstTeacher = db.teachers.length === 0;
      teacher = {
        id: generateId('tch'),
        email: rawEmail,
        ism: displayName,
        baholash_rejimi: 'percent',
        // Yangi ustoz huquqi hech qachon avtomatik berilmaydi — birinchi ustoz ham qo'lda tasdiqlanadi
        approved: false,
        is_primary_teacher: isFirstTeacher,
        approved_at: null,
        approved_by: null,
        created_at: new Date().toISOString(),
      };
      db.teachers.push(teacher);
    } else if (rawIsm && rawIsm.length >= 2 && teacher.ism !== rawIsm) {
      teacher.ism = rawIsm;
    }
    userId = teacher.id;
  } else {
    let parent = db.parents.find((p) => p.email.toLowerCase() === rawEmail);
    if (!parent) {
      const displayName = rawIsm || rawEmail.split('@')[0];
      parent = {
        id: generateId('par'),
        email: rawEmail,
        ism: displayName,
        created_at: new Date().toISOString(),
      };
      db.parents.push(parent);
    } else if (rawIsm && rawIsm.length >= 2 && parent.ism !== rawIsm) {
      parent.ism = rawIsm;
    }
    userId = parent.id;
  }

  saveDb(db);
  return createSessionForUser(req, res, role, userId, rawEmail);
}

// Sessiya autentifikatsiya middleware (muddatini avtomatik uzaytiradi)
function requireAuth(req: AuthedRequest, res: Response, next: NextFunction) {
  const rawToken = extractRawToken(req);
  if (!rawToken) {
    return res.status(401).json({ error: 'Avval tizimga kiring.' });
  }
  const tokenHash = hashToken(rawToken);
  const session = renewSessionIfNeeded(req, res, rawToken, tokenHash, false);
  if (!session) {
    return res.status(401).json({ error: 'Sessiya muddati tugagan. Qayta kiring.' });
  }
  req.auth = {
    role: session.role,
    userId: session.user_id,
    email: session.email,
    tokenHash,
  };
  next();
}

function requireRole(role: UserRole) {
  return (req: AuthedRequest, res: Response, next: NextFunction) => {
    if (!req.auth || req.auth.role !== role) {
      return res.status(403).json({ error: "Bu bo'limga kirish huquqingiz yo'q." });
    }
    next();
  };
}

// Har bir ustoz amali oldidan hisob qo'lda tasdiqlanganligini serverda qat'iy tekshirish
function requireApprovedTeacher(req: AuthedRequest, res: Response, next: NextFunction) {
  if (!req.auth || req.auth.role !== 'teacher') {
    return res.status(403).json({ error: "Bu bo'limga kirish huquqingiz yo'q." });
  }
  const db = loadDb();
  const teacher = db.teachers.find((t) => t.id === req.auth!.userId);
  if (!teacher || !teacher.approved) {
    return res.status(403).json({
      error: "Ustoz hisobingiz hali qo'lda tasdiqlanmagan.",
      code: 'TEACHER_NOT_APPROVED',
    });
  }
  next();
}

function getRlsActor(req: AuthedRequest, db: ReturnType<typeof loadDb>): RlsActor {
  const auth = req.auth!;
  if (auth.role === 'teacher') {
    const t = db.teachers.find((x) => x.id === auth.userId);
    return {
      role: 'teacher',
      userId: auth.userId,
      approved: Boolean(t?.approved),
      isPrimaryTeacher: Boolean(t?.is_primary_teacher),
    };
  }
  return { role: 'parent', userId: auth.userId };
}

function buildAuthUser(auth: AuthContext): AuthUser | null {
  const db = loadDb();
  const actor: RlsActor =
    auth.role === 'teacher'
      ? (() => {
          const t = db.teachers.find((x) => x.id === auth.userId);
          return {
            role: 'teacher' as const,
            userId: auth.userId,
            approved: Boolean(t?.approved),
            isPrimaryTeacher: Boolean(t?.is_primary_teacher),
          };
        })()
      : { role: 'parent', userId: auth.userId };

  const rls = createRlsContext(db, actor);
  const unread_count = rls.notifications().filter((n) => !n.oqilgan).length;

  if (auth.role === 'teacher') {
    const t = db.teachers.find((x) => x.id === auth.userId);
    if (!t) return null;
    return {
      role: 'teacher',
      id: t.id,
      email: t.email,
      ism: t.ism,
      baholash_rejimi: t.baholash_rejimi,
      approved: Boolean(t.approved),
      is_primary_teacher: Boolean(t.is_primary_teacher),
      unread_count,
    };
  }
  const p = db.parents.find((x) => x.id === auth.userId);
  if (!p) return null;
  return {
    role: 'parent',
    id: p.id,
    email: p.email,
    ism: p.ism,
    unread_count,
  };
}

// Bog'langan barcha ota-onalarga bildirishnoma yuborish
function notifyLinkedParents(
  teacherId: string,
  studentId: string,
  studentName: string,
  tur: 'davomat' | 'baho' | 'izoh' | 'xabar',
  sarlavha: string,
  matn: string
) {
  const db = loadDb();
  const links = db.parent_student.filter(
    (l) => l.teacher_id === teacherId && l.student_id === studentId
  );
  const nowIso = new Date().toISOString();
  for (const link of links) {
    db.notifications.unshift({
      id: generateId('ntf'),
      teacher_id: teacherId,
      student_id: studentId,
      student_ismi: studentName,
      foydalanuvchi_id: link.parent_id,
      foydalanuvchi_turi: 'parent',
      tur,
      sarlavha,
      matn,
      oqilgan: false,
      created_at: nowIso,
    });
  }
}

export function createApp() {
  const app = express();
  app.set('trust proxy', 1);
  app.set('etag', false);
  app.use(express.json({ limit: '256kb' }));
  app.use('/api', (_req: Request, res: Response, next: NextFunction) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, private');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    next();
  });
  app.use('/api', csrfGuard);

  // ==================== SOG'LIQ TEKSHIRUVI, SERVER VAQTI VA AUTENTIFIKATSIYA ====================

  app.get('/health', (_req: Request, res: Response) => {
    return res.status(200).json({ ok: true });
  });

  app.get('/api/health', (_req: Request, res: Response) => {
    return res.status(200).json({ ok: true });
  });

  // Qurilma soatiga tayanmasdan aniq server vaqtini qaytarish
  app.get('/api/time', (req: Request, res: Response) => {
    const tz = getRequestTimeZone(req);
    const now = new Date();
    return res.json({
      server_utc: now.toISOString(),
      server_epoch_ms: now.getTime(),
      today_iso: getTodayISO(tz),
      timezone: tz,
    });
  });

  app.get('/api/auth/config', (_req: Request, res: Response) => {
    const clientId = process.env.GOOGLE_CLIENT_ID?.trim() || '';
    const clientSecret = process.env.GOOGLE_CLIENT_SECRET?.trim() || '';
    const googleOAuthEnabled =
      process.env.GOOGLE_OAUTH_REDIRECT_ENABLED === 'true' &&
      clientId.endsWith('.apps.googleusercontent.com') &&
      clientSecret.length >= 10;
    return res.json({ googleOAuthEnabled });
  });

  app.get('/api/auth/me', (req: AuthedRequest, res: Response) => {
    const tz = getRequestTimeZone(req);
    const now = new Date();
    const serverTime = {
      server_utc: now.toISOString(),
      server_epoch_ms: now.getTime(),
      today_iso: getTodayISO(tz),
    };
    const rawToken = extractRawToken(req);
    if (!rawToken) {
      return res.json({ user: null, ...serverTime });
    }
    const tokenHash = hashToken(rawToken);
    // Ilova har ochilganda sessiya muddati va cookie avtomatik yangilanadi
    const session = renewSessionIfNeeded(req, res, rawToken, tokenHash, true);
    if (!session) {
      return res.json({ user: null, ...serverTime });
    }
    const user = buildAuthUser({
      role: session.role,
      userId: session.user_id,
      email: session.email,
      tokenHash,
    });
    return res.json({ user, expires_at: session.expires_at, ...serverTime });
  });

  // Sessiyani fonda avtomatik yangilash (autoRefreshToken ekvivalenti)
  app.post('/api/auth/refresh', (req: Request, res: Response) => {
    const tz = getRequestTimeZone(req);
    const now = new Date();
    const serverTime = {
      server_utc: now.toISOString(),
      server_epoch_ms: now.getTime(),
      today_iso: getTodayISO(tz),
    };
    const rawToken = extractRawToken(req);
    if (!rawToken) {
      return res.json({ user: null, ...serverTime });
    }
    const tokenHash = hashToken(rawToken);
    const session = renewSessionIfNeeded(req, res, rawToken, tokenHash, true);
    if (!session) {
      return res.json({ user: null, ...serverTime });
    }
    const user = buildAuthUser({
      role: session.role,
      userId: session.user_id,
      email: session.email,
      tokenHash,
    });
    return res.json({ user, expires_at: session.expires_at, ...serverTime });
  });

  // Google OAuth 2.0 (REDIRECT orqali — popup ishlatilmaydi)
  app.get('/api/auth/google/redirect', (req: Request, res: Response) => {
    const clientId = process.env.GOOGLE_CLIENT_ID?.trim();
    const clientSecret = process.env.GOOGLE_CLIENT_SECRET?.trim();
    const role: UserRole = req.query.role === 'parent' ? 'parent' : 'teacher';

    if (!clientId || !clientSecret) {
      return res.redirect('/?auth_error=oauth_not_configured');
    }

    const nonce = crypto.randomBytes(24).toString('hex');
    const statePayload = `${nonce}.${role}`;
    setOAuthStateCookie(req, res, statePayload);

    const redirectUri = `${getBaseUrl(req)}/api/auth/google/callback`;
    const authUrl = new URL('https://accounts.google.com/o/oauth2/v2/auth');
    authUrl.searchParams.set('client_id', clientId);
    authUrl.searchParams.set('redirect_uri', redirectUri);
    authUrl.searchParams.set('response_type', 'code');
    authUrl.searchParams.set('scope', 'openid email profile');
    authUrl.searchParams.set('access_type', 'offline');
    authUrl.searchParams.set('prompt', 'select_account');
    authUrl.searchParams.set('state', statePayload);

    return res.redirect(authUrl.toString());
  });

  app.get('/api/auth/google/callback', async (req: Request, res: Response) => {
    const clientId = process.env.GOOGLE_CLIENT_ID?.trim();
    const clientSecret = process.env.GOOGLE_CLIENT_SECRET?.trim();
    const code = typeof req.query.code === 'string' ? req.query.code : '';
    const state = typeof req.query.state === 'string' ? req.query.state : '';
    const cookies = parseCookies(req.headers.cookie);
    const expectedState = cookies[OAUTH_STATE_COOKIE] || '';
    clearOAuthStateCookie(req, res);

    if (!clientId || !clientSecret || !code || !state || !expectedState) {
      return res.redirect('/?auth_error=google_failed');
    }

    const stateBuf = Buffer.from(state, 'utf8');
    const expectedBuf = Buffer.from(expectedState, 'utf8');
    if (stateBuf.length !== expectedBuf.length || !crypto.timingSafeEqual(stateBuf, expectedBuf)) {
      return res.redirect('/?auth_error=google_state');
    }

    const rolePart = state.split('.')[1];
    const role: UserRole = rolePart === 'parent' ? 'parent' : 'teacher';

    try {
      const redirectUri = `${getBaseUrl(req)}/api/auth/google/callback`;
      const tokenRes = await fetch('https://oauth2.googleapis.com/token', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          code,
          client_id: clientId,
          client_secret: clientSecret,
          redirect_uri: redirectUri,
          grant_type: 'authorization_code',
        }),
      });
      if (!tokenRes.ok) {
        return res.redirect('/?auth_error=google_token');
      }
      const tokenData = (await tokenRes.json()) as { access_token?: string };
      if (!tokenData.access_token) {
        return res.redirect('/?auth_error=google_token');
      }

      const profileRes = await fetch('https://openidconnect.googleapis.com/v1/userinfo', {
        headers: { Authorization: `Bearer ${tokenData.access_token}` },
      });
      if (!profileRes.ok) {
        return res.redirect('/?auth_error=google_profile');
      }
      const profile = (await profileRes.json()) as { email?: string; name?: string };
      const rawEmail = typeof profile.email === 'string' ? profile.email.trim().toLowerCase() : '';
      const rawIsm = sanitizeText(profile.name, 80);
      if (!rawEmail) {
        return res.redirect('/?auth_error=google_email');
      }

      createOrLoadUserAndSession(req, res, role, rawEmail, rawIsm);
      return res.redirect('/');
    } catch {
      return res.redirect('/?auth_error=google_failed');
    }
  });

  // Google (Gmail) orqali kirish (USTOZ yoki OTA-ONA)
  app.post('/api/auth/google', (req: Request, res: Response) => {
    const role = req.body?.role;
    const rawEmail = typeof req.body?.email === 'string' ? req.body.email.trim().toLowerCase() : '';
    const rawIsm = sanitizeText(req.body?.ism, 80);

    if (role !== 'teacher' && role !== 'parent') {
      return res.status(400).json({ error: "Rol noto'g'ri tanlangan (ustoz yoki ota-ona)." });
    }
    if (!rawEmail || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(rawEmail)) {
      return res.status(400).json({ error: "To'g'ri Gmail elektron pochta manzilini kiriting." });
    }

    const { user, token } = createOrLoadUserAndSession(req, res, role, rawEmail, rawIsm);
    return res.json({ user, token });
  });

  app.post('/api/auth/logout', (req: Request, res: Response) => {
    const rawToken = extractRawToken(req);
    if (rawToken) {
      const db = loadDb();
      const th = hashToken(rawToken);
      db.sessions = db.sessions.filter((s) => s.token_hash !== th);
      saveDb(db);
    }
    clearSessionCookie(req, res);
    return res.json({ ok: true });
  });

  // ==================== USTOZ TASDIQLASH VA YO'NALISHLARI ====================
  // Yangi ustoz huquqi avtomatik berilmaydi; birinchi ustoz qo'lda tasdiqlanadi

  app.get(
    '/api/teacher/approval-status',
    requireAuth,
    requireRole('teacher'),
    (req: AuthedRequest, res: Response) => {
      const db = loadDb();
      const teacher = db.teachers.find((t) => t.id === req.auth!.userId);
      if (!teacher) return res.status(404).json({ error: 'Ustoz profili topilmadi.' });
      const hasAnyApproved = db.teachers.some((t) => t.approved);
      const canConfirmFirst = !hasAnyApproved && Boolean(teacher.is_primary_teacher);
      const requiresApprovalCode = Boolean(process.env.FIRST_TEACHER_APPROVAL_KEY?.trim());
      return res.json({
        approved: Boolean(teacher.approved),
        is_primary_teacher: Boolean(teacher.is_primary_teacher),
        can_confirm_first: canConfirmFirst,
        requires_approval_code: requiresApprovalCode,
      });
    }
  );

  // Birinchi ustozni qo'lda tasdiqlash (faqat tizimda hali birorta tasdiqlangan ustoz bo'lmaganda bir marta ishlaydi)
  app.post(
    '/api/teacher/confirm-first',
    requireAuth,
    requireRole('teacher'),
    (req: AuthedRequest, res: Response) => {
      const db = loadDb();
      const teacher = db.teachers.find((t) => t.id === req.auth!.userId);
      if (!teacher) return res.status(404).json({ error: 'Ustoz profili topilmadi.' });

      const hasAnyApproved = db.teachers.some((t) => t.approved);
      if (hasAnyApproved || !teacher.is_primary_teacher) {
        return res.status(403).json({
          error: "Birinchi ustoz allaqachon tasdiqlangan. Yangi ustozni asosiy ustoz tasdiqlashi shart.",
        });
      }

      const confirmEmail =
        typeof req.body?.confirm_email === 'string'
          ? req.body.confirm_email.trim().toLowerCase()
          : '';
      if (confirmEmail !== teacher.email.toLowerCase()) {
        return res.status(400).json({
          error: "Tasdiqlash uchun o'z Gmail manzilingizni aniq kiriting.",
        });
      }

      const requiredKey = process.env.FIRST_TEACHER_APPROVAL_KEY?.trim();
      if (requiredKey) {
        const suppliedKey =
          typeof req.body?.approval_code === 'string' ? req.body.approval_code.trim() : '';
        const a = Buffer.from(suppliedKey, 'utf8');
        const b = Buffer.from(requiredKey, 'utf8');
        if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) {
          return res.status(403).json({ error: "Tasdiqlash maxfiy kodi noto'g'ri." });
        }
      }

      teacher.approved = true;
      teacher.is_primary_teacher = true;
      teacher.approved_at = new Date().toISOString();
      teacher.approved_by = 'manual_first_teacher';
      saveDb(db);

      return res.json({ ok: true, user: buildAuthUser(req.auth!) });
    }
  );

  // Asosiy ustoz: tasdiqlanishini kutayotgan yangi ustozlar ro'yxati
  app.get(
    '/api/teacher/pending-teachers',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const db = loadDb();
      const me = db.teachers.find((t) => t.id === req.auth!.userId);
      if (!me?.is_primary_teacher) {
        return res.status(403).json({ error: "Faqat asosiy ustoz yangi ustozlarni tasdiqlay oladi." });
      }
      const rls = createRlsContext(db, getRlsActor(req, db));
      const pending = rls
        .teachers()
        .filter((t) => !t.approved)
        .map((t) => ({
          id: t.id,
          email: t.email,
          ism: t.ism,
          created_at: t.created_at,
        }));
      return res.json({ pending });
    }
  );

  // Asosiy ustoz: yangi ustozni qo'lda tasdiqlash
  app.post(
    '/api/teacher/approvals/:teacherId/approve',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const db = loadDb();
      const me = db.teachers.find((t) => t.id === req.auth!.userId);
      if (!me?.is_primary_teacher) {
        return res.status(403).json({ error: "Faqat asosiy ustoz yangi ustozlarni tasdiqlay oladi." });
      }
      const targetId = String(req.params.teacherId);
      const target = db.teachers.find((t) => t.id === targetId);
      if (!target) {
        return res.status(404).json({ error: 'Ustoz topilmadi.' });
      }
      target.approved = true;
      target.approved_at = new Date().toISOString();
      target.approved_by = me.id;
      saveDb(db);
      return res.json({ ok: true, teacher: { id: target.id, ism: target.ism, approved: true } });
    }
  );

  // Asosiy ustoz: kutilayotgan ustoz so'rovini rad etish
  app.post(
    '/api/teacher/approvals/:teacherId/reject',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const db = loadDb();
      const me = db.teachers.find((t) => t.id === req.auth!.userId);
      if (!me?.is_primary_teacher) {
        return res.status(403).json({ error: "Faqat asosiy ustoz so'rovlarni boshqara oladi." });
      }
      const targetId = String(req.params.teacherId);
      const target = db.teachers.find((t) => t.id === targetId && !t.approved);
      if (!target) {
        return res.status(404).json({ error: "Kutilayotgan ustoz so'rovi topilmadi." });
      }
      db.teachers = db.teachers.filter((t) => t.id !== targetId);
      db.sessions = db.sessions.filter((s) => !(s.role === 'teacher' && s.user_id === targetId));
      saveDb(db);
      return res.json({ ok: true });
    }
  );

  // Barcha so'rovlar faqat req.auth.userId (teacher_id) ma'lumotlarini RLS orqali qaytaradi
  app.get(
    '/api/teacher/dashboard',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.query.date) ? req.query.date : getTodayISO(tz);
      const db = loadDb();
      const teacher = db.teachers.find((t) => t.id === teacherId);
      if (!teacher) return res.status(404).json({ error: 'Ustoz profili topilmadi.' });

      const rls = createRlsContext(db, getRlsActor(req, db));
      const myStudents = rls.students().filter((s) => s.faol && !s.arxivlangan);
      const todayRecords = rls.dailyRecords().filter((r) => r.sana === sana);
      const todayLessons = rls.lessons().filter((l) => l.sana === sana);
      const todayAcks = rls.acknowledgements().filter((a) => a.sana === sana);

      let kelganlar = 0;
      let baholanganlar = 0;
      const gradedYodLessons: typeof todayLessons = [];

      const students: StudentSummary[] = myStudents.map((s) => {
        const rec = todayRecords.find((r) => r.student_id === s.id) || null;
        const yod = todayLessons.find((l) => l.student_id === s.id && l.tur === 'yod') || null;
        const mur = todayLessons.find((l) => l.student_id === s.id && l.tur === 'murojaa') || null;
        const ack = todayAcks.find((a) => a.student_id === s.id) || null;
        const link = db.parent_student.find(
          (l) => l.student_id === s.id && l.teacher_id === teacherId
        );
        const parent = link ? db.parents.find((p) => p.id === link.parent_id) : null;

        if (rec?.kelgan_vaqt) kelganlar += 1;
        const primaryGraded = yod?.baho ? yod : mur?.baho ? mur : null;
        if (primaryGraded) {
          baholanganlar += 1;
          gradedYodLessons.push(primaryGraded);
        }

        const todayYodSummary =
          yod && yod.sura_nomi
            ? yod.boshlanish_oyat && yod.tugash_oyat
              ? `${yod.sura_nomi} (${yod.boshlanish_oyat}–${yod.tugash_oyat})`
              : `${yod.sura_nomi}${yod.qator || yod.bet ? ` · ${yod.qator} qator, ${yod.bet} bet` : ''}`
            : mur?.suralar_tavsifi
            ? `Murojaa: ${mur.suralar_tavsifi}`
            : null;

        return {
          id: s.id,
          teacher_id: s.teacher_id,
          ism: s.ism,
          faol: s.faol,
          arxivlangan: s.arxivlangan,
          created_at: s.created_at,
          parent_linked: Boolean(link),
          parent_name: parent?.ism || null,
          today_attendance: rec
            ? { kelgan_vaqt: rec.kelgan_vaqt, chiqqan_vaqt: rec.chiqqan_vaqt }
            : null,
          today_evaluated: Boolean(primaryGraded || yod?.sura_raqam || mur?.suralar_raqamlari?.length),
          today_grade: primaryGraded?.baho || null,
          today_foiz:
            teacher.baholash_rejimi === 'percent' ? primaryGraded?.foiz ?? null : null,
          today_yod_summary: todayYodSummary,
          today_acknowledged: Boolean(ack),
          today_acknowledged_at: ack?.vaqt || null,
        };
      });

      const { ortacha_foiz, ortacha_baho } = computeAverageGrade(gradedYodLessons);

      // Yangi dizayn varianti uchun faqat o'qishga mo'ljallangan ko'rsatkichlar (asosiy mantiq o'zgarmaydi)
      const activeStudentIds = new Set(myStudents.map((s) => s.id));
      const teacherActiveLessons = db.lessons.filter(
        (l) => l.teacher_id === teacherId && activeStudentIds.has(l.student_id)
      );
      const teacherActiveRecords = db.daily_records.filter(
        (r) => r.teacher_id === teacherId && activeStudentIds.has(r.student_id)
      );

      let jamiYodlanganOyat = 0;
      for (const l of teacherActiveLessons) {
        if (l.tur !== 'yod') continue;
        if (typeof l.jami_oyat === 'number' && l.jami_oyat > 0) {
          jamiYodlanganOyat += l.jami_oyat;
        } else if (
          typeof l.boshlanish_oyat === 'number' &&
          typeof l.tugash_oyat === 'number' &&
          l.tugash_oyat >= l.boshlanish_oyat
        ) {
          jamiYodlanganOyat += l.tugash_oyat - l.boshlanish_oyat + 1;
        } else {
          jamiYodlanganOyat += Math.round((l.qator || 0) + (l.bet || 0) * 15);
        }
      }

      const activeDates = new Set<string>();
      for (const l of teacherActiveLessons) activeDates.add(l.sana);
      for (const r of teacherActiveRecords) {
        if (r.kelgan_vaqt) activeDates.add(r.sana);
      }

      const weekly_activity = Array.from({ length: 7 }, (_, idx) => {
        const dateStr = getOffsetDateISO(6 - idx, tz);
        return { sana: dateStr, has_lesson: activeDates.has(dateStr) };
      });

      const recentSurahNums: number[] = [];
      const seenSurahs = new Set<number>();
      const sortedLessonsDesc = [...teacherActiveLessons].sort((a, b) =>
        (b.updated_at || b.sana).localeCompare(a.updated_at || a.sana)
      );
      for (const l of sortedLessonsDesc) {
        if (typeof l.sura_raqam === 'number' && !seenSurahs.has(l.sura_raqam)) {
          seenSurahs.add(l.sura_raqam);
          recentSurahNums.push(l.sura_raqam);
        }
        if (Array.isArray(l.suralar_raqamlari)) {
          for (const n of l.suralar_raqamlari) {
            if (typeof n === 'number' && !seenSurahs.has(n)) {
              seenSurahs.add(n);
              recentSurahNums.push(n);
            }
          }
        }
        if (recentSurahNums.length >= 6) break;
      }

      return res.json({
        sana,
        baholash_rejimi: teacher.baholash_rejimi,
        stats: {
          jami_oquvchilar: myStudents.length,
          kelganlar,
          baholanganlar,
          ortacha_foiz: teacher.baholash_rejimi === 'percent' ? ortacha_foiz : null,
          ortacha_baho,
          jami_yodlangan_oyat: jamiYodlanganOyat,
        },
        students,
        weekly_activity,
        recent_surah_numbers: recentSurahNums,
      });
    }
  );

  // O'quvchilar ro'yxatini sahifalab yuklash (RLS + qidiruv)
  app.get(
    '/api/teacher/students',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.query.date) ? req.query.date : getTodayISO(tz);
      const page = Math.max(1, Number.parseInt(String(req.query.page || '1'), 10) || 1);
      const limit = Math.min(50, Math.max(1, Number.parseInt(String(req.query.limit || '10'), 10) || 10));
      const q = typeof req.query.q === 'string' ? req.query.q.trim().toLowerCase() : '';

      const db = loadDb();
      const teacher = db.teachers.find((t) => t.id === teacherId);
      if (!teacher) return res.status(404).json({ error: 'Ustoz profili topilmadi.' });

      const rls = createRlsContext(db, getRlsActor(req, db));
      const activeStudents = rls
        .students()
        .filter((s) => s.faol && !s.arxivlangan && (!q || s.ism.toLowerCase().includes(q)));

      const total = activeStudents.length;
      const totalPages = Math.max(1, Math.ceil(total / limit));
      const safePage = Math.min(page, totalPages);
      const slice = activeStudents.slice((safePage - 1) * limit, safePage * limit);

      const todayRecords = rls.dailyRecords().filter((r) => r.sana === sana);
      const todayLessons = rls.lessons().filter((l) => l.sana === sana);
      const todayAcks = rls.acknowledgements().filter((a) => a.sana === sana);
      const links = rls.parentStudentLinks();
      const parents = rls.parents();

      const items: StudentSummary[] = slice.map((s) => {
        const rec = todayRecords.find((r) => r.student_id === s.id) || null;
        const yod = todayLessons.find((l) => l.student_id === s.id && l.tur === 'yod') || null;
        const mur = todayLessons.find((l) => l.student_id === s.id && l.tur === 'murojaa') || null;
        const ack = todayAcks.find((a) => a.student_id === s.id) || null;
        const link = links.find((l) => l.student_id === s.id);
        const parent = link ? parents.find((p) => p.id === link.parent_id) : null;
        const primaryGraded = yod?.baho ? yod : mur?.baho ? mur : null;
        const todayYodSummary =
          yod && yod.sura_nomi
            ? `${yod.sura_nomi}${yod.qator || yod.bet ? ` · ${yod.qator} qator, ${yod.bet} bet` : ''}`
            : mur?.suralar_tavsifi
            ? `Murojaa: ${mur.suralar_tavsifi}`
            : null;

        return {
          id: s.id,
          teacher_id: s.teacher_id,
          ism: s.ism,
          faol: s.faol,
          arxivlangan: s.arxivlangan,
          created_at: s.created_at,
          parent_linked: Boolean(link),
          parent_name: parent?.ism || null,
          today_attendance: rec
            ? { kelgan_vaqt: rec.kelgan_vaqt, chiqqan_vaqt: rec.chiqqan_vaqt }
            : null,
          today_evaluated: Boolean(primaryGraded || yod?.sura_raqam || mur?.suralar_raqamlari?.length),
          today_grade: primaryGraded?.baho || null,
          today_foiz: teacher.baholash_rejimi === 'percent' ? primaryGraded?.foiz ?? null : null,
          today_yod_summary: todayYodSummary,
          today_acknowledged: Boolean(ack),
          today_acknowledged_at: ack?.vaqt || null,
        };
      });

      return res.json({
        items,
        pagination: {
          page: safePage,
          limit,
          total,
          total_pages: totalPages,
          has_more: safePage < totalPages,
        },
      });
    }
  );

  // Yangi o'quvchi qo'shish (global noyob 4 xonali PIN yaratiladi)
  app.post(
    '/api/teacher/students',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const ism = sanitizeText(req.body?.ism, 80);
      if (ism.length < 2) {
        return res.status(400).json({ error: "O'quvchi ismi kamida 2 ta harfdan iborat bo'lsin." });
      }
      const db = loadDb();
      const pin = generateUniquePin(db);
      const newStudent = {
        id: generateId('std'),
        teacher_id: teacherId,
        ism,
        pin_hash: hashPin(pin),
        pin_lookup: computePinLookup(pin),
        pin_encrypted: encryptPin(pin),
        faol: true,
        arxivlangan: false,
        arxivlangan_vaqt: null,
        created_at: new Date().toISOString(),
      };
      assertRlsWrite(db, 'students', getRlsActor(req, db), newStudent as unknown as Record<string, unknown>);
      db.students.push(newStudent);
      saveDb(db);

      return res.status(201).json({
        student: {
          id: newStudent.id,
          teacher_id: newStudent.teacher_id,
          ism: newStudent.ism,
          faol: newStudent.faol,
          arxivlangan: newStudent.arxivlangan,
          created_at: newStudent.created_at,
        },
        pin,
      });
    }
  );

  // O'quvchi PIN kodini ko'rish (FAQAT o'z ustozi uchun)
  app.get(
    '/api/teacher/students/:id/pin',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const studentId = String(req.params.id);
      const db = loadDb();
      try {
        const student = getTeacherStudentOrThrow(db, teacherId, studentId);
        let pin = decryptPin(student.pin_encrypted);
        if (!pin) {
          pin = generateUniquePin(db);
          student.pin_hash = hashPin(pin);
          student.pin_lookup = computePinLookup(pin);
          student.pin_encrypted = encryptPin(pin);
          saveDb(db);
        }
        return res.json({ student_id: student.id, ism: student.ism, pin });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // O'quvchi PIN kodini yangilash (global noyob yangi 4 xonali kod)
  app.post(
    '/api/teacher/students/:id/pin/regenerate',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const studentId = String(req.params.id);
      const db = loadDb();
      try {
        const student = getTeacherStudentOrThrow(db, teacherId, studentId);
        const newPin = generateUniquePin(db);
        student.pin_hash = hashPin(newPin);
        student.pin_lookup = computePinLookup(newPin);
        student.pin_encrypted = encryptPin(newPin);
        saveDb(db);
        return res.json({ student_id: student.id, ism: student.ism, pin: newPin });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // O'quvchi ma'lumotini tahrirlash (ism yoki faollik)
  app.patch(
    '/api/teacher/students/:id',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const studentId = String(req.params.id);
      const db = loadDb();
      try {
        const student = getTeacherStudentOrThrow(db, teacherId, studentId);
        assertRlsWrite(db, 'students', getRlsActor(req, db), student as unknown as Record<string, unknown>);
        if (typeof req.body?.ism === 'string') {
          const ism = sanitizeText(req.body.ism, 80);
          if (ism.length < 2) {
            return res.status(400).json({ error: "Ism kamida 2 ta harf bo'lishi kerak." });
          }
          student.ism = ism;
        }
        if (typeof req.body?.faol === 'boolean') {
          student.faol = req.body.faol;
        }
        saveDb(db);
        return res.json({
          id: student.id,
          ism: student.ism,
          faol: student.faol,
          arxivlangan: student.arxivlangan,
        });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // O'quvchini to'liq o'chirish: tarix alohida arxivga olinadi, faol bazadan, bog'lanishlardan,
  // PIN dan va ota-ona ko'rinishidan darhol to'liq yo'q qilinadi
  app.delete(
    '/api/teacher/students/:id',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const studentId = String(req.params.id);
      const db = loadDb();
      try {
        const student = getTeacherStudentOrThrow(db, teacherId, studentId);
        assertRlsWrite(db, 'students', getRlsActor(req, db), student as unknown as Record<string, unknown>);

        const archivedAt = new Date().toISOString();
        const studentDailyRecords = db.daily_records.filter(
          (r) => r.teacher_id === teacherId && r.student_id === studentId
        );
        const studentLessons = db.lessons.filter(
          (l) => l.teacher_id === teacherId && l.student_id === studentId
        );
        const studentComments = db.comments.filter(
          (c) => c.teacher_id === teacherId && c.student_id === studentId
        );
        const studentAcks = db.acknowledgements.filter(
          (a) => a.teacher_id === teacherId && a.student_id === studentId
        );

        // Tarixni PIN siz alohida arxiv jadvaliga saqlash
        db.archived_students.push({
          id: student.id,
          teacher_id: student.teacher_id,
          ism: student.ism,
          created_at: student.created_at,
          archived_at: archivedAt,
          daily_records: studentDailyRecords,
          lessons: studentLessons,
          comments: studentComments,
          acknowledgements: studentAcks,
        });

        // Faol barcha jadvallardan va ota-ona bog'lanishlaridan to'liq yo'q qilish
        db.students = db.students.filter((s) => !(s.id === studentId && s.teacher_id === teacherId));
        db.parent_student = db.parent_student.filter(
          (l) => !(l.student_id === studentId && l.teacher_id === teacherId)
        );
        db.daily_records = db.daily_records.filter(
          (r) => !(r.student_id === studentId && r.teacher_id === teacherId)
        );
        db.lessons = db.lessons.filter(
          (l) => !(l.student_id === studentId && l.teacher_id === teacherId)
        );
        db.comments = db.comments.filter(
          (c) => !(c.student_id === studentId && c.teacher_id === teacherId)
        );
        db.acknowledgements = db.acknowledgements.filter(
          (a) => !(a.student_id === studentId && a.teacher_id === teacherId)
        );
        db.notifications = db.notifications.filter(
          (n) => !(n.student_id === studentId && n.teacher_id === teacherId)
        );

        saveDb(db);

        return res.json({
          ok: true,
          deleted_student_id: studentId,
          archived: true,
        });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // Arxivga olingan o'quvchilar tarixi (faqat o'z ustozi uchun, RLS asosida)
  app.get(
    '/api/teacher/students/archived',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const db = loadDb();
      const rls = createRlsContext(db, getRlsActor(req, db));
      const archived = rls.archivedStudents().map((s) => ({
        id: s.id,
        ism: s.ism,
        arxivlangan_vaqt: s.archived_at,
        darslar_soni: s.lessons.length,
        davomat_soni: s.daily_records.length,
      }));
      return res.json({ archived });
    }
  );

  // Ustoz: Excel (.xlsx) hisobot eksporti (faqat o'z o'quvchilari — RLS)
  app.get(
    '/api/teacher/export/excel',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const tz = getRequestTimeZone(req);
      const today = getTodayISO(tz);
      const db = loadDb();
      const teacher = db.teachers.find((t) => t.id === teacherId)!;
      const rls = createRlsContext(db, getRlsActor(req, db));

      const students = rls.students().filter((s) => s.faol && !s.arxivlangan);
      const links = rls.parentStudentLinks();
      const parents = rls.parents();
      const records = rls.dailyRecords();
      const lessons = rls.lessons();

      const studentMap = new Map(students.map((s) => [s.id, s.ism]));
      const studentRows = students.map((s, idx) => {
        const link = links.find((l) => l.student_id === s.id);
        const parent = link ? parents.find((p) => p.id === link.parent_id) : null;
        const stLessons = lessons.filter((l) => l.student_id === s.id);
        const stDays = records.filter((r) => r.student_id === s.id && r.kelgan_vaqt).length;
        const { ortacha_foiz, ortacha_baho } = computeAverageGrade(stLessons);
        return [
          idx + 1,
          s.ism,
          parent ? parent.ism : "Bog'lanmagan",
          stDays,
          stLessons.length,
          teacher.baholash_rejimi === 'percent' && ortacha_foiz !== null ? `${ortacha_foiz}%` : '-',
          ortacha_baho || '-',
        ];
      });

      const sortedLessons = [...lessons].sort((a, b) => b.sana.localeCompare(a.sana));
      const lessonRows = sortedLessons.map((l) => [
        l.sana,
        studentMap.get(l.student_id) || "O'quvchi",
        l.tur === 'yod' ? 'Yangi dars (Yod)' : 'Murojaa',
        l.tur === 'yod' ? l.sura_nomi || '-' : l.suralar_tavsifi || '-',
        l.qator || 0,
        l.bet || 0,
        typeof l.foiz === 'number' ? `${l.foiz}%` : '-',
        l.baho || '-',
      ]);

      const buffer = buildExcelXlsxBuffer([
        {
          name: "O'quvchilar",
          headers: ['#', "O'quvchi ismi", 'Ota-ona', 'Kelgan kunlar', 'Darslar soni', "O'rtacha foiz", "O'rtacha baho"],
          rows: studentRows,
        },
        {
          name: 'Darslar tarixi',
          headers: ['Sana', "O'quvchi", 'Turi', 'Sura / Murojaa', 'Qator', 'Bet', 'Foiz', 'Baho'],
          rows: lessonRows,
        },
      ]);

      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        `attachment; filename="fajr_hisobot_${today}.xlsx"`
      );
      return res.send(buffer);
    }
  );

  // Ustoz: PDF (.pdf) hisobot eksporti (faqat o'z o'quvchilari — RLS)
  app.get(
    '/api/teacher/export/pdf',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const tz = getRequestTimeZone(req);
      const today = getTodayISO(tz);
      const db = loadDb();
      const teacher = db.teachers.find((t) => t.id === teacherId)!;
      const rls = createRlsContext(db, getRlsActor(req, db));

      const students = rls.students().filter((s) => s.faol && !s.arxivlangan);
      const records = rls.dailyRecords();
      const lessons = rls.lessons();
      const studentMap = new Map(students.map((s) => [s.id, s.ism]));
      const { ortacha_foiz, ortacha_baho } = computeAverageGrade(lessons);

      const studentLines = students.map((s, idx) => {
        const stLessons = lessons.filter((l) => l.student_id === s.id);
        const stDays = records.filter((r) => r.student_id === s.id && r.kelgan_vaqt).length;
        const avg = computeAverageGrade(stLessons);
        const gradeStr = avg.ortacha_baho
          ? avg.ortacha_foiz !== null && teacher.baholash_rejimi === 'percent'
            ? `${avg.ortacha_foiz}% (${avg.ortacha_baho})`
            : avg.ortacha_baho
          : 'Baholanmagan';
        return `${idx + 1}. ${s.ism} | Kelgan kun: ${stDays} | Darslar: ${stLessons.length} | Baho: ${gradeStr}`;
      });

      const lessonLines = [...lessons]
        .sort((a, b) => b.sana.localeCompare(a.sana))
        .slice(0, 60)
        .map((l) => {
          const name = studentMap.get(l.student_id) || "O'quvchi";
          const typeLabel = l.tur === 'yod' ? 'Yod' : 'Murojaa';
          const surah = l.tur === 'yod' ? l.sura_nomi || '-' : l.suralar_tavsifi || '-';
          const grade =
            typeof l.foiz === 'number'
              ? `${l.foiz}% (${l.baho || '-'})`
              : l.baho || '-';
          return `${l.sana} | ${name} | ${typeLabel}: ${surah} (${l.qator || 0} qator, ${l.bet || 0} bet) | ${grade}`;
        });

      const pdfBuffer = buildPdfReportBuffer({
        title: 'Fajr_akademiyasi - Ustoz hisoboti',
        subtitle: `Ustoz: ${teacher.ism} (${teacher.email})`,
        generatedAt: `${today} (${tz})`,
        summaryLines: [
          `Faol o'quvchilar soni: ${students.length}`,
          `Jami qayd etilgan darslar: ${lessons.length}`,
          `Umumiy o'rtacha baho: ${
            ortacha_baho
              ? ortacha_foiz !== null && teacher.baholash_rejimi === 'percent'
                ? `${ortacha_foiz}% (${ortacha_baho})`
                : ortacha_baho
              : "Ma'lumot yetarli emas"
          }`,
        ],
        sections: [
          { heading: "1. Faol o'quvchilar ro'yxati", lines: studentLines },
          { heading: '2. Oxirgi darslar va baholar', lines: lessonLines },
        ],
      });

      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', `attachment; filename="fajr_hisobot_${today}.pdf"`);
      return res.send(pdfBuffer);
    }
  );

  // O'quvchining kunlik yozuvini olish (ustoz uchun)
  app.get(
    '/api/teacher/students/:id/record',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const studentId = String(req.params.id);
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.query.date) ? req.query.date : getTodayISO(tz);
      const db = loadDb();
      try {
        const student = getTeacherStudentOrThrow(db, teacherId, studentId);
        const teacher = db.teachers.find((t) => t.id === teacherId)!;

        const attendance =
          db.daily_records.find(
            (r) => r.teacher_id === teacherId && r.student_id === studentId && r.sana === sana
          ) || null;
        const yod =
          db.lessons.find(
            (l) =>
              l.teacher_id === teacherId &&
              l.student_id === studentId &&
              l.sana === sana &&
              l.tur === 'yod'
          ) || null;
        const murojaa =
          db.lessons.find(
            (l) =>
              l.teacher_id === teacherId &&
              l.student_id === studentId &&
              l.sana === sana &&
              l.tur === 'murojaa'
          ) || null;
        const comments = db.comments
          .filter(
            (c) => c.teacher_id === teacherId && c.student_id === studentId && c.sana === sana
          )
          .sort((a, b) => a.created_at.localeCompare(b.created_at));
        const acknowledgement =
          db.acknowledgements.find(
            (a) => a.teacher_id === teacherId && a.student_id === studentId && a.sana === sana
          ) || null;

        const link = db.parent_student.find(
          (l) => l.teacher_id === teacherId && l.student_id === studentId
        );
        const parent = link ? db.parents.find((p) => p.id === link.parent_id) : null;

        // Oxirgi 14 ta yozilgan sana (darslar tarixi uchun)
        const dateSet = new Set<string>();
        db.daily_records
          .filter((r) => r.teacher_id === teacherId && r.student_id === studentId)
          .forEach((r) => dateSet.add(r.sana));
        db.lessons
          .filter((l) => l.teacher_id === teacherId && l.student_id === studentId)
          .forEach((l) => dateSet.add(l.sana));
        const recent_dates = Array.from(dateSet)
          .sort((a, b) => b.localeCompare(a))
          .slice(0, 14)
          .map((d) => {
            const dr = db.daily_records.find(
              (r) => r.teacher_id === teacherId && r.student_id === studentId && r.sana === d
            );
            const yl = db.lessons.find(
              (l) =>
                l.teacher_id === teacherId &&
                l.student_id === studentId &&
                l.sana === d &&
                l.tur === 'yod'
            );
            const ml = db.lessons.find(
              (l) =>
                l.teacher_id === teacherId &&
                l.student_id === studentId &&
                l.sana === d &&
                l.tur === 'murojaa'
            );
            const tc = db.comments.find(
              (c) =>
                c.teacher_id === teacherId &&
                c.student_id === studentId &&
                c.sana === d &&
                c.muallif_turi === 'teacher'
            );
            const yodSurahInfo = getSurahByNumber(yl?.sura_raqam || null);
            const murLegacyLatin =
              ml?.sura_dan_nomi && ml?.sura_gacha_nomi
                ? ml.sura_dan_nomi === ml.sura_gacha_nomi
                  ? ml.sura_dan_nomi
                  : `${ml.sura_dan_nomi} — ${ml.sura_gacha_nomi}`
                : null;
            const murTavsif = ml?.suralar_tavsifi || murLegacyLatin;
            const murArabcha = ml?.suralar_arabcha_tavsifi || null;

            return {
              sana: d,
              kelgan: Boolean(dr?.kelgan_vaqt),
              baho: yl?.baho || ml?.baho || null,
              foiz: teacher.baholash_rejimi === 'percent' ? yl?.foiz ?? null : null,
              sura_nomi: yl?.sura_nomi || null,
              sura_arabcha: yl?.sura_arabcha || yodSurahInfo?.arabcha || null,
              yod_qator: yl?.qator || 0,
              yod_bet: yl?.bet || 0,
              murojaa_tavsifi: murTavsif,
              murojaa_arabcha: murArabcha,
              murojaa_suralar_soni: ml?.suralar_raqamlari?.length || 0,
              murojaa_qator: ml?.qator || 0,
              murojaa_bet: ml?.bet || 0,
              murojaa_foiz: typeof ml?.foiz === 'number' ? ml.foiz : null,
              murojaa_baho: ml?.baho || null,
              ustoz_izohi: tc?.matn || null,
            };
          });

        return res.json({
          student: {
            id: student.id,
            teacher_id: student.teacher_id,
            ism: student.ism,
            faol: student.faol,
            teacher_ismi: teacher.ism,
            baholash_rejimi: teacher.baholash_rejimi,
            parent_linked: Boolean(link),
            parent_name: parent?.ism || null,
          },
          sana,
          attendance,
          yod,
          murojaa,
          comments,
          acknowledgement,
          recent_dates,
        });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // Davomat belgilash ("Darsga keldi" / "Darsdan chiqdi") — aniq server UTC vaqti + ota-onaga bildirishnoma
  app.post(
    '/api/teacher/students/:id/attendance',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const studentId = String(req.params.id);
      const tur = req.body?.tur;
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.body?.sana) ? req.body.sana : getTodayISO(tz);

      if (tur !== 'keldi' && tur !== 'chiqdi') {
        return res.status(400).json({ error: "Davomat turi 'keldi' yoki 'chiqdi' bo'lishi kerak." });
      }

      const db = loadDb();
      try {
        const student = getTeacherStudentOrThrow(db, teacherId, studentId);
        // Vaqt faqat serverdan olinadi (UTC ISO format), qurilma soatiga tayanilmaydi
        const nowIso = getServerNowISO();

        let rec = db.daily_records.find(
          (r) => r.teacher_id === teacherId && r.student_id === studentId && r.sana === sana
        );
        if (!rec) {
          rec = {
            id: generateId('dr'),
            teacher_id: teacherId,
            student_id: studentId,
            sana,
            kelgan_vaqt: null,
            chiqqan_vaqt: null,
            updated_at: nowIso,
          };
          db.daily_records.push(rec);
        }

        if (tur === 'keldi') {
          rec.kelgan_vaqt = nowIso;
          notifyLinkedParents(
            teacherId,
            studentId,
            student.ism,
            'davomat',
            'Darsga keldi',
            `${student.ism} darsga keldi (${sana}).`
          );
        } else {
          if (!rec.kelgan_vaqt) rec.kelgan_vaqt = nowIso;
          rec.chiqqan_vaqt = nowIso;
          notifyLinkedParents(
            teacherId,
            studentId,
            student.ism,
            'davomat',
            'Darsdan chiqdi',
            `${student.ism} darsdan chiqdi (${sana}).`
          );
        }
        rec.updated_at = nowIso;
        saveDb(db);

        return res.json({ attendance: rec });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // Kunlik baholash (yod, muroja'a, baho, ustoz izohi) — saqlash va tahrirlash
  app.put(
    '/api/teacher/students/:id/evaluation',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const studentId = String(req.params.id);
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.body?.sana) ? req.body.sana : getTodayISO(tz);

      const db = loadDb();
      try {
        const student = getTeacherStudentOrThrow(db, teacherId, studentId);
        const teacher = db.teachers.find((t) => t.id === teacherId)!;
        const mode: GradingMode = teacher.baholash_rejimi;
        const nowIso = new Date().toISOString();

        // 1. Yangi dars (yod) — qidiriladigan sura + mustaqil Qator va Bet + baholash
        const yodInput = req.body?.yod;
        let savedYod: LessonRecord | null = null;
        if (yodInput && typeof yodInput === 'object') {
          const suraRaqam = Number(yodInput.sura_raqam) || null;
          const suraInfo = getSurahByNumber(suraRaqam);
          const qator = Math.max(0, Number(yodInput.qator) || 0);
          const bet = Math.max(0, Number(yodInput.bet) || 0);

          let foiz: number | null = null;
          let baho: GradeLabel | null = null;

          if (mode === 'percent') {
            const rawFoiz =
              yodInput.foiz !== '' && yodInput.foiz !== null && yodInput.foiz !== undefined
                ? Number(yodInput.foiz)
                : null;
            if (rawFoiz !== null && !Number.isNaN(rawFoiz)) {
              foiz = Math.max(0, Math.min(100, Math.round(rawFoiz)));
              baho = foizdanBaho(foiz);
            }
          } else {
            // Oddiy rejim: faqat Yaxshi / O'rtacha / Yomon (foiz yo'q)
            const allowedSimple: GradeLabel[] = ['Yaxshi', "O'rtacha", 'Yomon'];
            if (allowedSimple.includes(yodInput.baho)) {
              baho = yodInput.baho;
            }
            foiz = null;
          }

          const hasYodContent = Boolean(suraInfo || qator > 0 || bet > 0 || baho || foiz !== null);
          const existingIdx = db.lessons.findIndex(
            (l) =>
              l.teacher_id === teacherId &&
              l.student_id === studentId &&
              l.sana === sana &&
              l.tur === 'yod'
          );

          if (hasYodContent) {
            let existing = existingIdx >= 0 ? db.lessons[existingIdx] : null;
            if (!existing) {
              existing = {
                id: generateId('ls'),
                teacher_id: teacherId,
                student_id: studentId,
                sana,
                tur: 'yod',
                qator,
                bet,
                baholash_rejimi: mode,
                updated_at: nowIso,
              };
              db.lessons.push(existing);
            }

            existing.sura_raqam = suraInfo?.raqam || null;
            existing.sura_nomi = suraInfo?.nomi || null;
            existing.sura_arabcha = suraInfo?.arabcha || null;
            existing.boshlanish_oyat = null;
            existing.tugash_oyat = null;
            existing.qator = qator;
            existing.bet = bet;
            existing.jami_oyat = null;
            existing.togri_oyat = null;
            existing.foiz = foiz;
            existing.baho = baho;
            existing.baholash_rejimi = mode;
            existing.updated_at = nowIso;
            savedYod = existing;
          } else if (existingIdx >= 0) {
            db.lessons.splice(existingIdx, 1);
          }
        }

        // 2. Murojaa — bitta, bir nechta yoki oraliq suralar + 0-100 baho + mustaqil Qator va Bet
        const murInput = req.body?.murojaa;
        let savedMurojaa: LessonRecord | null = null;
        const existingMurIdx = db.lessons.findIndex(
          (l) =>
            l.teacher_id === teacherId &&
            l.student_id === studentId &&
            l.sana === sana &&
            l.tur === 'murojaa'
        );

        if (murInput && typeof murInput === 'object') {
          const rawNumbers: number[] = Array.isArray(murInput.suralar_raqamlari)
            ? murInput.suralar_raqamlari
            : [];
          const summary = formatSurahSelectionSummary(rawNumbers);
          const qator = Math.max(0, Number(murInput.qator) || 0);
          const bet = Math.max(0, Number(murInput.bet) || 0);
          const rawScore =
            murInput.foiz !== '' && murInput.foiz !== null && murInput.foiz !== undefined
              ? Number(murInput.foiz)
              : null;
          const murFoiz =
            rawScore !== null && !Number.isNaN(rawScore)
              ? Math.max(0, Math.min(100, Math.round(rawScore)))
              : null;
          const murBaho: GradeLabel | null = murFoiz !== null ? foizdanBaho(murFoiz) : null;

          if (summary.numbers.length > 0 || qator > 0 || bet > 0 || murFoiz !== null) {
            let existingM = existingMurIdx >= 0 ? db.lessons[existingMurIdx] : null;
            if (!existingM) {
              existingM = {
                id: generateId('ls'),
                teacher_id: teacherId,
                student_id: studentId,
                sana,
                tur: 'murojaa',
                qator,
                bet,
                baholash_rejimi: 'percent',
                updated_at: nowIso,
              };
              db.lessons.push(existingM);
            }
            existingM.suralar_raqamlari = summary.numbers;
            existingM.suralar_nomlari = summary.latinNames;
            existingM.suralar_arabcha = summary.arabicNames;
            existingM.suralar_tavsifi = summary.latinSummary || null;
            existingM.suralar_arabcha_tavsifi = summary.arabicSummary || null;
            existingM.sura_dan_raqam = null;
            existingM.sura_dan_nomi = null;
            existingM.sura_gacha_raqam = null;
            existingM.sura_gacha_nomi = null;
            existingM.qator = qator;
            existingM.bet = bet;
            existingM.foiz = murFoiz;
            existingM.baho = murBaho;
            existingM.updated_at = nowIso;
            savedMurojaa = existingM;
          } else if (existingMurIdx >= 0) {
            db.lessons.splice(existingMurIdx, 1);
          }
        } else if (murInput === null && existingMurIdx >= 0) {
          db.lessons.splice(existingMurIdx, 1);
        }

        // 3. Ustoz izohi (300 belgigacha)
        const izohMatn = sanitizeText(req.body?.ustoz_izohi, 300);
        if (typeof req.body?.ustoz_izohi === 'string') {
          const existingComment = db.comments.find(
            (c) =>
              c.teacher_id === teacherId &&
              c.student_id === studentId &&
              c.sana === sana &&
              c.muallif_turi === 'teacher'
          );
          if (izohMatn.length > 0) {
            if (existingComment) {
              existingComment.matn = izohMatn;
              existingComment.created_at = nowIso;
            } else {
              db.comments.push({
                id: generateId('cm'),
                teacher_id: teacherId,
                student_id: studentId,
                sana,
                muallif_turi: 'teacher',
                muallif_id: teacherId,
                muallif_ismi: teacher.ism,
                matn: izohMatn,
                created_at: nowIso,
              });
            }
          } else if (existingComment) {
            db.comments = db.comments.filter((c) => c.id !== existingComment.id);
          }
        }

        // Ota-onaga yangi baho / dars haqida bildirishnoma yuborish
        const notifParts: string[] = [];
        if (savedYod?.sura_nomi) {
          const qty =
            savedYod.qator || savedYod.bet
              ? ` (${savedYod.qator} qator, ${savedYod.bet} bet)`
              : '';
          const gradeStr = savedYod.baho
            ? mode === 'percent' && typeof savedYod.foiz === 'number'
              ? ` — ${savedYod.foiz}% (${savedYod.baho})`
              : ` — ${savedYod.baho}`
            : '';
          notifParts.push(`Yangi dars: ${savedYod.sura_nomi}${qty}${gradeStr}`);
        }
        if (savedMurojaa?.suralar_tavsifi || typeof savedMurojaa?.foiz === 'number') {
          const mSura = savedMurojaa.suralar_tavsifi || 'Murojaa';
          const mScore =
            typeof savedMurojaa.foiz === 'number' ? ` — ${savedMurojaa.foiz}/100` : '';
          notifParts.push(`Murojaa: ${mSura}${mScore}`);
        }
        const summaryLine = notifParts.length > 0 ? notifParts.join(' · ') : 'Kunlik dars yangilandi';

        notifyLinkedParents(
          teacherId,
          studentId,
          student.ism,
          'baho',
          'Kunlik baho saqlandi',
          `${student.ism}: ${summaryLine}.${izohMatn ? ` Izoh: ${izohMatn}` : ''}`
        );

        saveDb(db);
        return res.json({ ok: true, yod: savedYod, murojaa: savedMurojaa });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // Ustoz sozlamalari (ism, baholash rejimi)
  app.patch(
    '/api/teacher/settings',
    requireAuth,
    requireRole('teacher'),
    requireApprovedTeacher,
    (req: AuthedRequest, res: Response) => {
      const teacherId = req.auth!.userId;
      const db = loadDb();
      const teacher = db.teachers.find((t) => t.id === teacherId);
      if (!teacher) return res.status(404).json({ error: 'Ustoz profili topilmadi.' });

      if (typeof req.body?.ism === 'string') {
        const ism = sanitizeText(req.body.ism, 80);
        if (ism.length < 2) {
          return res.status(400).json({ error: "Ism kamida 2 ta harf bo'lishi kerak." });
        }
        teacher.ism = ism;
      }
      if (req.body?.baholash_rejimi === 'percent' || req.body?.baholash_rejimi === 'simple') {
        teacher.baholash_rejimi = req.body.baholash_rejimi;
      }
      saveDb(db);

      return res.json({
        id: teacher.id,
        email: teacher.email,
        ism: teacher.ism,
        baholash_rejimi: teacher.baholash_rejimi,
      });
    }
  );

  // ==================== OTA-ONA YO'NALISHLARI ====================
  // PIN hech qachon qaytarilmaydi; faqat bog'langan farzandlar ma'lumoti ochiq

  app.get(
    '/api/parent/children',
    requireAuth,
    requireRole('parent'),
    (req: AuthedRequest, res: Response) => {
      const parentId = req.auth!.userId;
      const tz = getRequestTimeZone(req);
      const today = getTodayISO(tz);
      const db = loadDb();

      const links = db.parent_student.filter((l) => l.parent_id === parentId);
      const children: ParentChildSummary[] = [];

      for (const link of links) {
        const student = db.students.find(
          (s) =>
            s.id === link.student_id &&
            s.teacher_id === link.teacher_id &&
            s.faol &&
            !s.arxivlangan
        );
        const teacher = db.teachers.find((t) => t.id === link.teacher_id);
        if (!student || !teacher) continue;

        const rec = db.daily_records.find(
          (r) =>
            r.teacher_id === link.teacher_id &&
            r.student_id === student.id &&
            r.sana === today
        );
        const yod = db.lessons.find(
          (l) =>
            l.teacher_id === link.teacher_id &&
            l.student_id === student.id &&
            l.sana === today &&
            l.tur === 'yod'
        );
        const ack = db.acknowledgements.find(
          (a) =>
            a.teacher_id === link.teacher_id &&
            a.student_id === student.id &&
            a.parent_id === parentId &&
            a.sana === today
        );

        children.push({
          student_id: student.id,
          student_ismi: student.ism,
          teacher_id: teacher.id,
          teacher_ismi: teacher.ism,
          baholash_rejimi: teacher.baholash_rejimi,
          today_kelgan: rec?.kelgan_vaqt || null,
          today_chiqqan: rec?.chiqqan_vaqt || null,
          today_baho: yod?.baho || null,
          today_foiz: teacher.baholash_rejimi === 'percent' ? yod?.foiz ?? null : null,
          today_acknowledged: Boolean(ack),
        });
      }

      return res.json({ children });
    }
  );

  // 4 xonali PIN orqali farzandni bog'lash (noto'g'ri PIN ko'p kiritilsa 15 daqiqaga bloklanadi)
  app.post(
    '/api/parent/link-child',
    requireAuth,
    requireRole('parent'),
    (req: AuthedRequest, res: Response) => {
      const parentId = req.auth!.userId;
      const pin = typeof req.body?.pin === 'string' ? req.body.pin.trim() : '';
      const db = loadDb();
      const now = Date.now();

      // Bloklash holatini tekshirish
      let attempt = db.pin_attempts.find((a) => a.key === parentId);
      if (attempt?.locked_until && attempt.locked_until > now) {
        const remainingMin = Math.ceil((attempt.locked_until - now) / 60000);
        return res.status(429).json({
          error: `Ko'p marta noto'g'ri PIN kiritildi. Iltimos, ${remainingMin} daqiqadan so'ng qayta urinib ko'ring.`,
          locked_until: attempt.locked_until,
        });
      }

      if (!/^\d{4}$/.test(pin)) {
        return res.status(400).json({ error: 'PIN kod aniq 4 ta raqamdan iborat bo‘lishi kerak.' });
      }

      // Global noyob PIN bo'yicha qidirish (HMAC + scrypt tekshiruv; faqat faol va arxivlanmagan)
      const lookup = computePinLookup(pin);
      const student = db.students.find(
        (s) =>
          s.faol &&
          !s.arxivlangan &&
          s.pin_lookup === lookup &&
          verifyPinHash(pin, s.pin_hash)
      );

      if (!student) {
        if (!attempt) {
          attempt = { key: parentId, failed_count: 1, first_failed_at: now, locked_until: null };
          db.pin_attempts.push(attempt);
        } else {
          if (now - attempt.first_failed_at > PIN_LOCK_MS) {
            attempt.failed_count = 1;
            attempt.first_failed_at = now;
            attempt.locked_until = null;
          } else {
            attempt.failed_count += 1;
          }
        }

        if (attempt.failed_count >= PIN_MAX_ATTEMPTS) {
          attempt.locked_until = now + PIN_LOCK_MS;
          saveDb(db);
          return res.status(429).json({
            error:
              "5 marta noto'g'ri PIN kiritildi. Xavfsizlik sababli 15 daqiqaga vaqtincha bloklandi.",
            locked_until: attempt.locked_until,
          });
        }

        saveDb(db);
        const left = PIN_MAX_ATTEMPTS - attempt.failed_count;
        return res.status(400).json({
          error: `Noto'g'ri PIN kod. Qolgan urinishlar soni: ${left}.`,
          remaining_attempts: left,
        });
      }

      // Muvaffaqiyatli topildi — urinish hisoblagichini tozalash
      db.pin_attempts = db.pin_attempts.filter((a) => a.key !== parentId);

      // Allaqachon bog'langanligini tekshirish
      const existing = db.parent_student.find(
        (l) => l.parent_id === parentId && l.student_id === student.id
      );
      if (existing) {
        saveDb(db);
        return res.status(409).json({ error: 'Bu farzand allaqachon hisobingizga bog‘langan.' });
      }

      const parent = db.parents.find((p) => p.id === parentId)!;
      const teacher = db.teachers.find((t) => t.id === student.teacher_id)!;
      const nowIso = new Date().toISOString();

      db.parent_student.push({
        id: generateId('lnk'),
        parent_id: parentId,
        student_id: student.id,
        teacher_id: student.teacher_id,
        created_at: nowIso,
      });

      // Ustozga yangi ota-ona bog'langani haqida xabar
      db.notifications.unshift({
        id: generateId('ntf'),
        teacher_id: student.teacher_id,
        student_id: student.id,
        student_ismi: student.ism,
        foydalanuvchi_id: student.teacher_id,
        foydalanuvchi_turi: 'teacher',
        tur: 'boglanish',
        sarlavha: "Ota-ona bog'landi",
        matn: `${parent.ism} (${student.ism}ning ota-onasi) tizimga muvaffaqiyatli bog'landi.`,
        oqilgan: false,
        created_at: nowIso,
      });

      saveDb(db);
      // Hech qachon PIN maydonini qaytarmaymiz!
      return res.status(201).json({
        linked: {
          student_id: student.id,
          student_ismi: student.ism,
          teacher_id: teacher.id,
          teacher_ismi: teacher.ism,
        },
      });
    }
  );

  // Ota-ona: farzandining kunlik holati
  app.get(
    '/api/parent/children/:studentId/today',
    requireAuth,
    requireRole('parent'),
    (req: AuthedRequest, res: Response) => {
      const parentId = req.auth!.userId;
      const studentId = String(req.params.studentId);
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.query.date) ? req.query.date : getTodayISO(tz);
      const db = loadDb();

      try {
        const { link, student, teacher } = getParentStudentLinkOrThrow(db, parentId, studentId);

        const attendance =
          db.daily_records.find(
            (r) =>
              r.teacher_id === link.teacher_id && r.student_id === student.id && r.sana === sana
          ) || null;
        const rawYod =
          db.lessons.find(
            (l) =>
              l.teacher_id === link.teacher_id &&
              l.student_id === student.id &&
              l.sana === sana &&
              l.tur === 'yod'
          ) || null;
        // Oddiy rejimda foiz hech qachon ko'rsatilmaydi
        const yod = rawYod
          ? {
              ...rawYod,
              foiz: teacher.baholash_rejimi === 'percent' ? rawYod.foiz ?? null : null,
              jami_oyat: teacher.baholash_rejimi === 'percent' ? rawYod.jami_oyat ?? null : null,
              togri_oyat: teacher.baholash_rejimi === 'percent' ? rawYod.togri_oyat ?? null : null,
            }
          : null;

        const murojaa =
          db.lessons.find(
            (l) =>
              l.teacher_id === link.teacher_id &&
              l.student_id === student.id &&
              l.sana === sana &&
              l.tur === 'murojaa'
          ) || null;

        const comments = db.comments
          .filter(
            (c) =>
              c.teacher_id === link.teacher_id && c.student_id === student.id && c.sana === sana
          )
          .sort((a, b) => a.created_at.localeCompare(b.created_at));

        const acknowledgement =
          db.acknowledgements.find(
            (a) =>
              a.teacher_id === link.teacher_id &&
              a.student_id === student.id &&
              a.parent_id === parentId &&
              a.sana === sana
          ) || null;

        return res.json({
          student: {
            id: student.id,
            teacher_id: student.teacher_id,
            ism: student.ism,
            faol: student.faol,
            teacher_ismi: teacher.ism,
            baholash_rejimi: teacher.baholash_rejimi,
          },
          sana,
          attendance,
          yod,
          murojaa,
          comments,
          acknowledgement,
          recent_dates: [],
        });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // Ota-ona: haftalik / oylik tarix va grafik ma'lumotlari
  app.get(
    '/api/parent/children/:studentId/history',
    requireAuth,
    requireRole('parent'),
    (req: AuthedRequest, res: Response) => {
      const parentId = req.auth!.userId;
      const studentId = String(req.params.studentId);
      const range = req.query.range === 'month' ? 'month' : 'week';
      const days = range === 'month' ? 30 : 7;
      const tz = getRequestTimeZone(req);
      const db = loadDb();

      try {
        const { link, student, teacher } = getParentStudentLinkOrThrow(db, parentId, studentId);
        const startDate = getOffsetDateISO(days - 1, tz);

        const dateSet = new Set<string>();
        db.daily_records
          .filter(
            (r) =>
              r.teacher_id === link.teacher_id &&
              r.student_id === student.id &&
              r.sana >= startDate
          )
          .forEach((r) => dateSet.add(r.sana));
        db.lessons
          .filter(
            (l) =>
              l.teacher_id === link.teacher_id &&
              l.student_id === student.id &&
              l.sana >= startDate
          )
          .forEach((l) => dateSet.add(l.sana));

        const sortedDates = Array.from(dateSet).sort((a, b) => a.localeCompare(b));
        let kelganKunlar = 0;
        let jamiQator = 0;
        let jamiBet = 0;
        const gradedYods: LessonRecord[] = [];

        const records: HistoryPoint[] = sortedDates.map((sana) => {
          const dr = db.daily_records.find(
            (r) =>
              r.teacher_id === link.teacher_id && r.student_id === student.id && r.sana === sana
          );
          const yod = db.lessons.find(
            (l) =>
              l.teacher_id === link.teacher_id &&
              l.student_id === student.id &&
              l.sana === sana &&
              l.tur === 'yod'
          );
          const mur = db.lessons.find(
            (l) =>
              l.teacher_id === link.teacher_id &&
              l.student_id === student.id &&
              l.sana === sana &&
              l.tur === 'murojaa'
          );
          const tComment = db.comments.find(
            (c) =>
              c.teacher_id === link.teacher_id &&
              c.student_id === student.id &&
              c.sana === sana &&
              c.muallif_turi === 'teacher'
          );
          const ack = db.acknowledgements.find(
            (a) =>
              a.teacher_id === link.teacher_id &&
              a.student_id === student.id &&
              a.parent_id === parentId &&
              a.sana === sana
          );

          if (dr?.kelgan_vaqt) kelganKunlar += 1;
          jamiQator += (yod?.qator || 0) + (mur?.qator || 0);
          jamiBet += (yod?.bet || 0) + (mur?.bet || 0);
          if (yod?.baho) gradedYods.push(yod);

          const foiz = teacher.baholash_rejimi === 'percent' ? yod?.foiz ?? null : null;
          const ball =
            foiz !== null
              ? foiz
              : typeof mur?.foiz === 'number'
              ? mur.foiz
              : bahodanBall(yod?.baho);
          const yodSurahInfo = getSurahByNumber(yod?.sura_raqam || null);
          const murLegacy =
            mur?.sura_dan_nomi && mur?.sura_gacha_nomi
              ? mur.sura_dan_nomi === mur.sura_gacha_nomi
                ? mur.sura_dan_nomi
                : `${mur.sura_dan_nomi} — ${mur.sura_gacha_nomi}`
              : null;

          return {
            sana,
            kelgan_vaqt: dr?.kelgan_vaqt || null,
            chiqqan_vaqt: dr?.chiqqan_vaqt || null,
            yod_sura: yod?.sura_nomi || null,
            yod_sura_arabcha: yod?.sura_arabcha || yodSurahInfo?.arabcha || null,
            yod_oyatlar:
              yod?.boshlanish_oyat && yod?.tugash_oyat
                ? `${yod.boshlanish_oyat}–${yod.tugash_oyat}`
                : null,
            yod_qator: yod?.qator || 0,
            yod_bet: yod?.bet || 0,
            murojaa_oraligi: mur?.suralar_tavsifi || murLegacy,
            murojaa_arabcha: mur?.suralar_arabcha_tavsifi || null,
            murojaa_qator: mur?.qator || 0,
            murojaa_bet: mur?.bet || 0,
            murojaa_foiz: typeof mur?.foiz === 'number' ? mur.foiz : null,
            murojaa_baho: mur?.baho || null,
            foiz,
            baho: yod?.baho || null,
            ball,
            ustoz_izohi: tComment?.matn || null,
            tasdiqlangan: Boolean(ack),
          };
        });

        const { ortacha_foiz, ortacha_baho } = computeAverageGrade(gradedYods);

        return res.json({
          student_id: student.id,
          student_ismi: student.ism,
          teacher_ismi: teacher.ism,
          baholash_rejimi: teacher.baholash_rejimi,
          range,
          summary: {
            kelgan_kunlar: kelganKunlar,
            jami_qator: Math.round(jamiQator * 10) / 10,
            jami_bet: Math.round(jamiBet * 10) / 10,
            ortacha_foiz: teacher.baholash_rejimi === 'percent' ? ortacha_foiz : null,
            ortacha_baho,
          },
          records,
        });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // Ota-ona: "Tekshirdim" tasdiqlash tugmasi
  app.post(
    '/api/parent/children/:studentId/acknowledge',
    requireAuth,
    requireRole('parent'),
    (req: AuthedRequest, res: Response) => {
      const parentId = req.auth!.userId;
      const studentId = String(req.params.studentId);
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.body?.sana) ? req.body.sana : getTodayISO(tz);
      const db = loadDb();

      try {
        const { link, student } = getParentStudentLinkOrThrow(db, parentId, studentId);
        const parent = db.parents.find((p) => p.id === parentId)!;
        // Tasdiq vaqti ham faqat serverdan olinadi (UTC ISO)
        const nowIso = getServerNowISO();

        let ack = db.acknowledgements.find(
          (a) =>
            a.teacher_id === link.teacher_id &&
            a.student_id === student.id &&
            a.parent_id === parentId &&
            a.sana === sana
        );
        if (!ack) {
          ack = {
            id: generateId('ack'),
            teacher_id: link.teacher_id,
            parent_id: parentId,
            parent_ismi: parent.ism,
            student_id: student.id,
            sana,
            tur: 'kunlik_hisobot',
            vaqt: nowIso,
          };
          db.acknowledgements.push(ack);

          db.notifications.unshift({
            id: generateId('ntf'),
            teacher_id: link.teacher_id,
            student_id: student.id,
            student_ismi: student.ism,
            foydalanuvchi_id: link.teacher_id,
            foydalanuvchi_turi: 'teacher',
            tur: 'tasdiq',
            sarlavha: 'Ota-ona tasdiqladi',
            matn: `${parent.ism} (${student.ism}ning ota-onasi) ${sana} sanasidagi hisobotni ko'rib tasdiqladi.`,
            oqilgan: false,
            created_at: nowIso,
          });
          saveDb(db);
        }

        return res.json({ acknowledgement: ack });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // Ota-ona: ustozga qisqa izoh yozish
  app.post(
    '/api/parent/children/:studentId/comment',
    requireAuth,
    requireRole('parent'),
    (req: AuthedRequest, res: Response) => {
      const parentId = req.auth!.userId;
      const studentId = String(req.params.studentId);
      const tz = getRequestTimeZone(req);
      const sana = isValidDateString(req.body?.sana) ? req.body.sana : getTodayISO(tz);
      const matn = sanitizeText(req.body?.matn, 300);

      if (matn.length < 2) {
        return res.status(400).json({ error: 'Izoh matnini kiriting.' });
      }

      const db = loadDb();
      try {
        const { link, student } = getParentStudentLinkOrThrow(db, parentId, studentId);
        const parent = db.parents.find((p) => p.id === parentId)!;
        const nowIso = new Date().toISOString();

        const comment = {
          id: generateId('cm'),
          teacher_id: link.teacher_id,
          student_id: student.id,
          sana,
          muallif_turi: 'parent' as const,
          muallif_id: parentId,
          muallif_ismi: parent.ism,
          matn,
          created_at: nowIso,
        };
        db.comments.push(comment);

        db.notifications.unshift({
          id: generateId('ntf'),
          teacher_id: link.teacher_id,
          student_id: student.id,
          student_ismi: student.ism,
          foydalanuvchi_id: link.teacher_id,
          foydalanuvchi_turi: 'teacher',
          tur: 'izoh',
          sarlavha: `Ota-ona izohi (${parent.ism})`,
          matn: `${student.ism} bo'yicha: ${matn}`,
          oqilgan: false,
          created_at: nowIso,
        });

        saveDb(db);
        return res.status(201).json({ comment });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  );

  // ==================== XABARLAR VA BILDIRISHNOMALAR ====================

  app.get('/api/messages', requireAuth, (req: AuthedRequest, res: Response) => {
    const { role, userId } = req.auth!;
    const db = loadDb();
    const actor = getRlsActor(req, db);
    if (role === 'teacher' && !actor.approved) {
      return res.status(403).json({ error: "Ustoz hisobingiz hali tasdiqlanmagan." });
    }
    const rls = createRlsContext(db, actor);

    const filter = req.query.filter === 'unread' ? 'unread' : 'all';
    const page = Math.max(1, Number.parseInt(String(req.query.page || '1'), 10) || 1);
    const limit = Math.min(50, Math.max(1, Number.parseInt(String(req.query.limit || '15'), 10) || 15));

    const allItems = rls.notifications().sort((a, b) => b.created_at.localeCompare(a.created_at));
    const unreadCount = allItems.filter((m) => !m.oqilgan).length;
    const filteredItems = filter === 'unread' ? allItems.filter((m) => !m.oqilgan) : allItems;
    const total = filteredItems.length;
    const totalPages = Math.max(1, Math.ceil(total / limit));
    const safePage = Math.min(page, totalPages);
    const items = filteredItems.slice((safePage - 1) * limit, safePage * limit);

    // Faqat RLS bo'yicha ruxsat etilgan faol aloqa kontaktlari
    const contacts: Array<{
      student_id: string;
      student_ismi: string;
      counterpart_name: string;
      counterpart_role: UserRole;
    }> = [];

    const visibleStudents = rls.students().filter((s) => s.faol && !s.arxivlangan);
    const visibleLinks = rls.parentStudentLinks();

    if (role === 'teacher') {
      const visibleParents = rls.parents();
      for (const l of visibleLinks) {
        const st = visibleStudents.find((s) => s.id === l.student_id && s.teacher_id === userId);
        const par = visibleParents.find((p) => p.id === l.parent_id);
        if (st && par) {
          contacts.push({
            student_id: st.id,
            student_ismi: st.ism,
            counterpart_name: par.ism,
            counterpart_role: 'parent',
          });
        }
      }
    } else {
      const visibleTeachers = rls.teachers();
      for (const l of visibleLinks) {
        const st = visibleStudents.find((s) => s.id === l.student_id && s.teacher_id === l.teacher_id);
        const tch = visibleTeachers.find((t) => t.id === l.teacher_id);
        if (st && tch) {
          contacts.push({
            student_id: st.id,
            student_ismi: st.ism,
            counterpart_name: tch.ism,
            counterpart_role: 'teacher',
          });
        }
      }
    }

    return res.json({
      messages: items,
      contacts,
      total_all: allItems.length,
      unread_count: unreadCount,
      pagination: {
        page: safePage,
        limit,
        total,
        total_pages: totalPages,
        has_more: safePage < totalPages,
      },
    });
  });

  app.post('/api/messages/read-all', requireAuth, (req: AuthedRequest, res: Response) => {
    const { role, userId } = req.auth!;
    const db = loadDb();
    if (role === 'teacher' && !getRlsActor(req, db).approved) {
      return res.status(403).json({ error: "Ustoz hisobingiz hali tasdiqlanmagan." });
    }
    for (const n of db.notifications) {
      if (n.foydalanuvchi_id === userId && n.foydalanuvchi_turi === role) {
        n.oqilgan = true;
      }
    }
    saveDb(db);
    return res.json({ ok: true });
  });

  app.post('/api/messages/:id/read', requireAuth, (req: AuthedRequest, res: Response) => {
    const { role, userId } = req.auth!;
    const id = String(req.params.id);
    const db = loadDb();
    if (role === 'teacher' && !getRlsActor(req, db).approved) {
      return res.status(403).json({ error: "Ustoz hisobingiz hali tasdiqlanmagan." });
    }
    const item = db.notifications.find(
      (n) => n.id === id && n.foydalanuvchi_id === userId && n.foydalanuvchi_turi === role
    );
    if (!item) {
      return res.status(404).json({ error: 'Xabar topilmadi.' });
    }
    item.oqilgan = true;
    saveDb(db);
    return res.json({ ok: true });
  });

  // Ustoz va bog'langan ota-ona o'rtasida bevosita xabar yuborish
  app.post('/api/messages/send', requireAuth, (req: AuthedRequest, res: Response) => {
    const { role, userId } = req.auth!;
    const studentId = typeof req.body?.student_id === 'string' ? req.body.student_id : '';
    const matn = sanitizeText(req.body?.matn, 300);

    if (!studentId || matn.length < 2) {
      return res.status(400).json({ error: "O'quvchi va xabar matnini kiriting." });
    }

    const db = loadDb();
    const nowIso = new Date().toISOString();

    if (role === 'teacher') {
      try {
        const student = getTeacherStudentOrThrow(db, userId, studentId);
        const teacher = db.teachers.find((t) => t.id === userId)!;
        const links = db.parent_student.filter(
          (l) => l.teacher_id === userId && l.student_id === student.id
        );
        if (links.length === 0) {
          return res.status(400).json({ error: "Bu o'quvchiga hali ota-ona bog'lanmagan." });
        }
        notifyLinkedParents(
          userId,
          student.id,
          student.ism,
          'xabar',
          `Ustoz xabari (${teacher.ism})`,
          matn
        );
        // Ustozning o'z ro'yxatida ham yuborilgan xabar qayd etiladi
        db.notifications.unshift({
          id: generateId('ntf'),
          teacher_id: userId,
          student_id: student.id,
          student_ismi: student.ism,
          foydalanuvchi_id: userId,
          foydalanuvchi_turi: 'teacher',
          tur: 'xabar',
          sarlavha: `Yuborildi (${student.ism} ota-onasiga)`,
          matn,
          oqilgan: true,
          created_at: nowIso,
        });
        saveDb(db);
        return res.status(201).json({ ok: true });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    } else {
      try {
        const { link, student } = getParentStudentLinkOrThrow(db, userId, studentId);
        const parent = db.parents.find((p) => p.id === userId)!;

        db.notifications.unshift({
          id: generateId('ntf'),
          teacher_id: link.teacher_id,
          student_id: student.id,
          student_ismi: student.ism,
          foydalanuvchi_id: link.teacher_id,
          foydalanuvchi_turi: 'teacher',
          tur: 'xabar',
          sarlavha: `Ota-ona xabari (${parent.ism})`,
          matn: `${student.ism} bo'yicha: ${matn}`,
          oqilgan: false,
          created_at: nowIso,
        });
        db.notifications.unshift({
          id: generateId('ntf'),
          teacher_id: link.teacher_id,
          student_id: student.id,
          student_ismi: student.ism,
          foydalanuvchi_id: userId,
          foydalanuvchi_turi: 'parent',
          tur: 'xabar',
          sarlavha: `Ustozga yuborildi (${student.ism})`,
          matn,
          oqilgan: true,
          created_at: nowIso,
        });
        saveDb(db);
        return res.status(201).json({ ok: true });
      } catch (err: unknown) {
        const e = err as Error & { status?: number };
        return res.status(e.status || 403).json({ error: e.message });
      }
    }
  });

  // ==================== MUSOBAQA SANOQ TIZIMI (AVTOMATIK, O'ZGARTIRILMAYDI) ====================
  // Qat'iy sana: 16.12.2026 00:00 (Asia/Tashkent). Faqat o'qish uchun, server vaqti asosida.
  app.get('/api/competition/status', requireAuth, (req: AuthedRequest, res: Response) => {
    const viewerTz = getRequestTimeZone(req);
    res.setHeader('Cache-Control', 'no-store');
    return res.json(computeFixedCompetitionStatus(Date.now(), viewerTz));
  });

  return app;
}

function parseCliPort(argv: string[]): number | null {
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if ((arg === '--port' || arg === '-p') && argv[i + 1]) {
      const parsed = Number(argv[i + 1]);
      if (Number.isInteger(parsed) && parsed > 0) return parsed;
    } else if (arg.startsWith('--port=')) {
      const parsed = Number(arg.slice('--port='.length));
      if (Number.isInteger(parsed) && parsed > 0) return parsed;
    }
  }
  return null;
}

function parseCliHost(argv: string[]): string | null {
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--host' && argv[i + 1]) {
      return argv[i + 1];
    } else if (arg.startsWith('--host=')) {
      return arg.slice('--host='.length);
    }
  }
  return null;
}

async function startServer() {
  const app = createApp();
  const port = parseCliPort(process.argv) || Number(process.env.PORT) || 3000;
  const host = parseCliHost(process.argv) || '0.0.0.0';

  const serverRootDir = import.meta.dirname ?? path.dirname(fileURLToPath(import.meta.url));
  const distDir = path.resolve(serverRootDir, 'dist');
  const distIndex = path.join(distDir, 'index.html');
  const runningUnderTsx =
    process.execArgv.some((a) => a.includes('tsx')) ||
    process.argv.some((a) => a.includes('tsx'));
  const shouldServeDist =
    process.env.NODE_ENV === 'production' || (!runningUnderTsx && fs.existsSync(distIndex));

  if (shouldServeDist && fs.existsSync(distIndex)) {
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(distIndex);
    });
  } else {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      root: serverRootDir,
      server: { middlewareMode: true, allowedHosts: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  app.listen(port, host, () => {
    console.log(`Fajr_akademiyasi serveri http://${host}:${port} manzilida ishga tushdi`);
  });
}

// Bevosita ishga tushirilganda serverni yoqish (test importlarida qayta yoqilmasligi uchun)
const isMainModule =
  Boolean(process.argv[1]) &&
  (import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href ||
    path.resolve(process.argv[1]).endsWith('server.ts') ||
    path.resolve(process.argv[1]).endsWith('server.js'));

if (isMainModule) {
  startServer().catch((err) => {
    console.error('Serverni ishga tushirishda xatolik:', err);
    process.exit(1);
  });
}

