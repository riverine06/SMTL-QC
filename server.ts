import 'dotenv/config';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import express from 'express';

interface StoredPasscodeHash {
  salt: string;
  hash: string;
  updatedAt: string;
}

interface VerifiedPasscodeAuth {
  jti: string;
  label: string;
  pv: string;
}

interface RateLimitEntry {
  count: number;
  resetAt: number;
}

const PORT = Number(process.env.PORT) || 3000;
const AUTH_COOKIE_NAME = 'qc_passcode_auth';
const COOKIE_MAX_AGE_SEC = 10 * 365 * 24 * 60 * 60; // Persistent until password changed or explicit sign-out
const RATE_LIMIT_WINDOW_MS = 15 * 60 * 1000;
const MAX_FAILED_ATTEMPTS = 10;

const DATA_DIR = path.resolve(process.cwd(), '.data');
const STORE_FILE = path.resolve(DATA_DIR, 'passcode.json');

const SESSION_SECRET =
  (process.env.PASSCODE_SESSION_SECRET ?? '').trim() ||
  crypto.randomBytes(32).toString('hex');

function loadFirebaseProjectId(): string {
  const envProjectId = (process.env.FIREBASE_PROJECT_ID ?? '').trim();
  if (envProjectId) return envProjectId;
  try {
    const cfgPath = path.resolve(process.cwd(), 'firebase-applet-config.json');
    const raw = fs.readFileSync(cfgPath, 'utf8');
    const parsed = JSON.parse(raw) as { projectId?: unknown };
    if (typeof parsed.projectId === 'string' && parsed.projectId.trim()) {
      return parsed.projectId.trim();
    }
  } catch {
    // Ignore missing config file
  }
  return '';
}

const FIREBASE_PROJECT_ID = loadFirebaseProjectId();
const AUTHORIZED_OWNER_EMAIL = (
  (process.env.OWNER_EMAIL ?? '').trim() || 'abfaisal006@gmail.com'
).toLowerCase();

const revokedJtis = new Set<string>();
const failedAttemptsByIp = new Map<string, RateLimitEntry>();

let cachedGoogleCerts: {
  certs: Record<string, string>;
  expiresAt: number;
  fetchedAt: number;
} | null = null;

let claimedHashRecord: StoredPasscodeHash | null = loadStoredPasscodeHash();

function assertSafeStorePath(): void {
  if (!STORE_FILE.startsWith(DATA_DIR + path.sep)) {
    throw new Error('Invalid passcode store path.');
  }
}

function isValidHashRecordShape(candidate: unknown): candidate is StoredPasscodeHash {
  if (!candidate || typeof candidate !== 'object') return false;
  const parsed = candidate as Partial<StoredPasscodeHash>;
  return (
    typeof parsed.salt === 'string' &&
    typeof parsed.hash === 'string' &&
    /^[0-9a-f]{32}$/i.test(parsed.salt) &&
    /^[0-9a-f]{128}$/i.test(parsed.hash)
  );
}

function loadStoredPasscodeHash(): StoredPasscodeHash | null {
  try {
    assertSafeStorePath();
    if (!fs.existsSync(STORE_FILE)) return null;
    const raw = fs.readFileSync(STORE_FILE, 'utf8');
    const parsed = JSON.parse(raw) as Partial<StoredPasscodeHash>;
    if (isValidHashRecordShape(parsed)) {
      return {
        salt: parsed.salt,
        hash: parsed.hash,
        updatedAt:
          typeof parsed.updatedAt === 'string' ? parsed.updatedAt : new Date().toISOString(),
      };
    }
    return null;
  } catch {
    return null;
  }
}

function saveStoredPasscodeHash(record: StoredPasscodeHash): void {
  assertSafeStorePath();
  fs.mkdirSync(DATA_DIR, { recursive: true, mode: 0o700 });
  fs.writeFileSync(STORE_FILE, JSON.stringify(record, null, 2), {
    encoding: 'utf8',
    mode: 0o600,
  });
}

function getEnvPasscode(): string {
  return (process.env.TEAM_PASSCODE ?? '').trim();
}

function isPasscodeConfigured(): boolean {
  return Boolean(claimedHashRecord || getEnvPasscode());
}

function getCurrentPasscodeVersion(): string | null {
  // Custom Gmail-managed password overrides initial TEAM_PASSCODE secret once set.
  if (claimedHashRecord) {
    return crypto
      .createHmac('sha256', SESSION_SECRET)
      .update(`hash:${claimedHashRecord.salt}:${claimedHashRecord.hash}`)
      .digest('hex')
      .slice(0, 24);
  }
  const envPasscode = getEnvPasscode();
  if (envPasscode) {
    return crypto
      .createHmac('sha256', SESSION_SECRET)
      .update(`env:${envPasscode}`)
      .digest('hex')
      .slice(0, 24);
  }
  return null;
}

function hashPasscode(passcode: string): StoredPasscodeHash {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(passcode, salt, 64).toString('hex');
  return {
    salt,
    hash,
    updatedAt: new Date().toISOString(),
  };
}

function verifyPasscode(candidate: string): boolean {
  if (claimedHashRecord) {
    try {
      const derived = crypto.scryptSync(candidate, claimedHashRecord.salt, 64);
      const expected = Buffer.from(claimedHashRecord.hash, 'hex');
      if (derived.length !== expected.length) return false;
      return crypto.timingSafeEqual(derived, expected);
    } catch {
      return false;
    }
  }
  const envPasscode = getEnvPasscode();
  if (envPasscode) {
    const a = crypto.createHash('sha256').update(candidate).digest();
    const b = crypto.createHash('sha256').update(envPasscode).digest();
    return crypto.timingSafeEqual(a, b);
  }
  return false;
}

async function fetchGoogleSecureTokenCerts(
  forceRefresh = false
): Promise<Record<string, string>> {
  const now = Date.now();
  if (!forceRefresh && cachedGoogleCerts && now < cachedGoogleCerts.expiresAt) {
    return cachedGoogleCerts.certs;
  }
  if (forceRefresh && cachedGoogleCerts && now - cachedGoogleCerts.fetchedAt < 15_000) {
    return cachedGoogleCerts.certs;
  }
  const response = await fetch(
    'https://www.googleapis.com/robot/v1/metadata/x509/securetoken@system.gserviceaccount.com'
  );
  if (!response.ok) {
    throw new Error('Unable to fetch token verification certificates.');
  }
  const certs = (await response.json()) as Record<string, string>;
  const cc = response.headers.get('cache-control') || '';
  const maxAgeMatch = cc.match(/max-age=(\d+)/i);
  const maxAgeMs = maxAgeMatch ? Math.max(60, Number(maxAgeMatch[1])) * 1000 : 3600 * 1000;
  cachedGoogleCerts = { certs, expiresAt: now + maxAgeMs, fetchedAt: now };
  return certs;
}

function extractBearerToken(req: express.Request): string | null {
  const authHeader = req.headers.authorization;
  if (typeof authHeader === 'string' && authHeader.startsWith('Bearer ')) {
    const token = authHeader.slice('Bearer '.length).trim();
    return token || null;
  }
  return null;
}

async function verifyFirebaseGoogleOwnerToken(
  idToken: string
): Promise<{ ok: true; uid: string; email: string } | { ok: false; reason: 'invalid' | 'forbidden' }> {
  if (!FIREBASE_PROJECT_ID) {
    return { ok: false, reason: 'invalid' };
  }
  const parts = idToken.split('.');
  if (parts.length !== 3) {
    return { ok: false, reason: 'invalid' };
  }
  const [headerB64, payloadB64, sigB64] = parts;
  if (!headerB64 || !payloadB64 || !sigB64) {
    return { ok: false, reason: 'invalid' };
  }

  let header: { alg?: unknown; kid?: unknown };
  let payload: {
    aud?: unknown;
    iss?: unknown;
    sub?: unknown;
    exp?: unknown;
    iat?: unknown;
    email?: unknown;
    email_verified?: unknown;
    firebase?: { sign_in_provider?: unknown };
  };
  try {
    header = JSON.parse(Buffer.from(headerB64, 'base64url').toString('utf8'));
    payload = JSON.parse(Buffer.from(payloadB64, 'base64url').toString('utf8'));
  } catch {
    return { ok: false, reason: 'invalid' };
  }

  if (header.alg !== 'RS256' || typeof header.kid !== 'string' || !header.kid) {
    return { ok: false, reason: 'invalid' };
  }

  try {
    let certs = await fetchGoogleSecureTokenCerts(false);
    let certPem = certs[header.kid];
    if (!certPem) {
      certs = await fetchGoogleSecureTokenCerts(true);
      certPem = certs[header.kid];
    }
    if (!certPem) {
      return { ok: false, reason: 'invalid' };
    }

    const verifier = crypto.createVerify('RSA-SHA256');
    verifier.update(`${headerB64}.${payloadB64}`);
    verifier.end();
    const validSig = verifier.verify(certPem, Buffer.from(sigB64, 'base64url'));
    if (!validSig) {
      return { ok: false, reason: 'invalid' };
    }
  } catch {
    return { ok: false, reason: 'invalid' };
  }

  const nowSec = Math.floor(Date.now() / 1000);
  if (
    payload.aud !== FIREBASE_PROJECT_ID ||
    payload.iss !== `https://securetoken.google.com/${FIREBASE_PROJECT_ID}` ||
    typeof payload.sub !== 'string' ||
    !payload.sub ||
    payload.sub.length > 128 ||
    typeof payload.exp !== 'number' ||
    payload.exp <= nowSec ||
    typeof payload.iat !== 'number' ||
    payload.iat > nowSec + 300
  ) {
    return { ok: false, reason: 'invalid' };
  }

  if (
    payload.email_verified !== true ||
    typeof payload.email !== 'string' ||
    payload.firebase?.sign_in_provider !== 'google.com'
  ) {
    return { ok: false, reason: 'forbidden' };
  }

  if (payload.email.toLowerCase() !== AUTHORIZED_OWNER_EMAIL) {
    return { ok: false, reason: 'forbidden' };
  }

  return { ok: true, uid: payload.sub, email: payload.email };
}

function sanitizeLabel(input: unknown): string {
  if (typeof input !== 'string') return 'Team Member';
  const cleaned = input.replace(/[\u0000-\u001F\u007F]/g, '').trim().slice(0, 48);
  return cleaned || 'Team Member';
}

function issueAuthToken(labelInput?: unknown): { token: string; label: string } {
  const pv = getCurrentPasscodeVersion();
  if (!pv) {
    throw new Error('Password login is not configured.');
  }
  const jti = crypto.randomUUID();
  const label = sanitizeLabel(labelInput);
  const payload = Buffer.from(
    JSON.stringify({ jti, label, pv, issuedAt: Date.now() }),
    'utf8'
  ).toString('base64url');
  const signature = crypto
    .createHmac('sha256', SESSION_SECRET)
    .update(payload)
    .digest('base64url');
  return { token: `${payload}.${signature}`, label };
}

function verifyAuthToken(token: string): VerifiedPasscodeAuth | null {
  const currentPv = getCurrentPasscodeVersion();
  if (!currentPv) return null;

  const dotIdx = token.indexOf('.');
  if (dotIdx <= 0) return null;

  const payloadB64 = token.slice(0, dotIdx);
  const sigB64 = token.slice(dotIdx + 1);
  if (!payloadB64 || !sigB64) return null;

  const expectedSig = crypto
    .createHmac('sha256', SESSION_SECRET)
    .update(payloadB64)
    .digest('base64url');

  const sigBuf = Buffer.from(sigB64, 'utf8');
  const expectedBuf = Buffer.from(expectedSig, 'utf8');
  if (sigBuf.length !== expectedBuf.length || !crypto.timingSafeEqual(sigBuf, expectedBuf)) {
    return null;
  }

  try {
    const parsed = JSON.parse(Buffer.from(payloadB64, 'base64url').toString('utf8')) as {
      jti?: unknown;
      label?: unknown;
      pv?: unknown;
    };
    if (
      typeof parsed.jti !== 'string' ||
      typeof parsed.pv !== 'string' ||
      parsed.pv !== currentPv ||
      revokedJtis.has(parsed.jti)
    ) {
      return null;
    }
    return {
      jti: parsed.jti,
      label: sanitizeLabel(parsed.label),
      pv: parsed.pv,
    };
  } catch {
    return null;
  }
}

function parseCookies(cookieHeader: unknown): Record<string, string> {
  const out: Record<string, string> = {};
  if (typeof cookieHeader !== 'string' || !cookieHeader) return out;
  const parts = cookieHeader.split(';');
  for (const part of parts) {
    const eq = part.indexOf('=');
    if (eq <= 0) continue;
    const key = part.slice(0, eq).trim();
    const rawVal = part.slice(eq + 1).trim();
    if (!key) continue;
    try {
      out[key] = decodeURIComponent(rawVal);
    } catch {
      out[key] = rawVal;
    }
  }
  return out;
}

function extractRequestAuth(req: express.Request): VerifiedPasscodeAuth | null {
  const cookies = parseCookies(req.headers.cookie);
  const cookieToken = cookies[AUTH_COOKIE_NAME];
  if (cookieToken) {
    const verified = verifyAuthToken(cookieToken);
    if (verified) return verified;
  }
  const authHeader = req.headers.authorization;
  if (typeof authHeader === 'string' && authHeader.startsWith('Bearer ')) {
    return verifyAuthToken(authHeader.slice('Bearer '.length).trim());
  }
  return null;
}

function setPersistentAuthCookie(res: express.Response, token: string): void {
  const cookieValue = [
    `${AUTH_COOKIE_NAME}=${encodeURIComponent(token)}`,
    'Path=/',
    `Max-Age=${COOKIE_MAX_AGE_SEC}`,
    'HttpOnly',
    'Secure',
    'SameSite=None',
    'Partitioned',
  ].join('; ');
  res.setHeader('Set-Cookie', cookieValue);
}

function clearAuthCookie(res: express.Response): void {
  const cookieValue = [
    `${AUTH_COOKIE_NAME}=`,
    'Path=/',
    'Max-Age=0',
    'HttpOnly',
    'Secure',
    'SameSite=None',
    'Partitioned',
  ].join('; ');
  res.setHeader('Set-Cookie', cookieValue);
}

function verifySameOriginRequest(req: express.Request): boolean {
  const requestedWith = req.headers['x-requested-with'];
  if (typeof requestedWith === 'string' && requestedWith === 'XMLHttpRequest') {
    return true;
  }
  const origin = req.headers.origin;
  const expectedHost =
    (typeof req.headers['x-forwarded-host'] === 'string'
      ? req.headers['x-forwarded-host'].split(',')[0]?.trim()
      : undefined) || req.headers.host;
  if (typeof origin === 'string' && expectedHost) {
    try {
      const originUrl = new URL(origin);
      return originUrl.host === expectedHost;
    } catch {
      return false;
    }
  }
  return false;
}

function isRateLimited(ip: string): boolean {
  const now = Date.now();
  const entry = failedAttemptsByIp.get(ip);
  if (!entry) return false;
  if (entry.resetAt <= now) {
    failedAttemptsByIp.delete(ip);
    return false;
  }
  return entry.count >= MAX_FAILED_ATTEMPTS;
}

function recordFailedAttempt(ip: string): void {
  const now = Date.now();
  const entry = failedAttemptsByIp.get(ip);
  if (!entry || entry.resetAt <= now) {
    failedAttemptsByIp.set(ip, { count: 1, resetAt: now + RATE_LIMIT_WINDOW_MS });
  } else {
    entry.count += 1;
  }
}

function clearFailedAttempts(ip: string): void {
  failedAttemptsByIp.delete(ip);
}

function getClientIp(req: express.Request): string {
  return req.ip || req.socket.remoteAddress || 'unknown';
}

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);
  app.disable('x-powered-by');

  const apiRouter = express.Router();
  apiRouter.use(express.json({ limit: '32kb' }));

  apiRouter.get('/health', (_req, res) => {
    res.json({ ok: true });
  });

  apiRouter.get('/auth/passcode-status', (_req, res) => {
    const hasCustomPasscode = Boolean(claimedHashRecord);
    const hasEnvPasscode = Boolean(getEnvPasscode());
    const configured = hasCustomPasscode || hasEnvPasscode;
    res.json({
      configured,
      viaEnv: hasEnvPasscode && !hasCustomPasscode,
      hasCustomPasscode,
      canSetup: !configured,
    });
  });

  apiRouter.get('/auth/owner-status', async (req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    const bearer = extractBearerToken(req);
    if (!bearer) {
      res.json({ canManagePasscode: false });
      return;
    }
    const verified = await verifyFirebaseGoogleOwnerToken(bearer);
    res.json({ canManagePasscode: verified.ok });
  });

  apiRouter.post('/auth/setup-passcode', (req, res) => {
    if (!verifySameOriginRequest(req)) {
      res.status(403).json({ error: 'Cross-origin request rejected.' });
      return;
    }

    if (isPasscodeConfigured()) {
      res.status(409).json({ error: 'A team password is already configured.' });
      return;
    }

    const body = (req.body ?? {}) as {
      passcode?: unknown;
      confirmPasscode?: unknown;
      displayName?: unknown;
      autoSignIn?: unknown;
    };

    if (typeof body.passcode !== 'string') {
      res.status(400).json({ error: 'Password must be a text value.' });
      return;
    }

    const passcode = body.passcode.trim();
    if (passcode.length < 4 || passcode.length > 128) {
      res.status(400).json({ error: 'Password must be between 4 and 128 characters.' });
      return;
    }

    if (body.confirmPasscode !== undefined && body.confirmPasscode !== body.passcode) {
      res.status(400).json({ error: 'Password confirmation does not match.' });
      return;
    }

    const record = hashPasscode(passcode);
    try {
      saveStoredPasscodeHash(record);
    } catch {
      // Keep salted scrypt hash in memory if container storage is read-only.
    }
    claimedHashRecord = record;

    if (body.autoSignIn === false) {
      res.json({ ok: true, configured: true });
      return;
    }

    const issued = issueAuthToken(body.displayName);
    setPersistentAuthCookie(res, issued.token);
    res.json({
      ok: true,
      configured: true,
      auth: { label: issued.label, permanent: true },
    });
  });

  apiRouter.post('/auth/passcode-login', (req, res) => {
    if (!verifySameOriginRequest(req)) {
      res.status(403).json({ error: 'Cross-origin request rejected.' });
      return;
    }

    const ip = getClientIp(req);
    if (isRateLimited(ip)) {
      res.status(429).json({ error: 'Too many failed password attempts. Try again in 15 minutes.' });
      return;
    }

    if (!isPasscodeConfigured()) {
      res.status(400).json({ error: 'Password login has not been set up yet.' });
      return;
    }

    const body = (req.body ?? {}) as {
      passcode?: unknown;
      displayName?: unknown;
    };

    if (typeof body.passcode !== 'string' || !body.passcode.trim() || body.passcode.length > 128) {
      res.status(400).json({ error: 'Enter a valid password.' });
      return;
    }

    const candidate = body.passcode.trim();
    if (!verifyPasscode(candidate)) {
      recordFailedAttempt(ip);
      res.status(401).json({ error: 'Incorrect password.' });
      return;
    }

    clearFailedAttempts(ip);
    const issued = issueAuthToken(body.displayName);
    setPersistentAuthCookie(res, issued.token);
    res.json({
      ok: true,
      auth: { label: issued.label, permanent: true },
    });
  });

  apiRouter.post('/auth/change-passcode', async (req, res) => {
    if (!verifySameOriginRequest(req)) {
      res.status(403).json({ error: 'Cross-origin request rejected.' });
      return;
    }

    const bearer = extractBearerToken(req);
    if (!bearer) {
      res.status(401).json({ error: 'Sign in with Gmail to change the team password.' });
      return;
    }

    const ownerCheck = await verifyFirebaseGoogleOwnerToken(bearer);
    if (!ownerCheck.ok) {
      if (ownerCheck.reason === 'forbidden') {
        res.status(403).json({
          error: 'Only the authorized owner Gmail account can change the team password.',
        });
      } else {
        res.status(401).json({ error: 'Your Gmail verification expired. Please sign in again.' });
      }
      return;
    }

    const body = (req.body ?? {}) as {
      newPasscode?: unknown;
      confirmPasscode?: unknown;
    };

    if (typeof body.newPasscode !== 'string') {
      res.status(400).json({ error: 'New password must be a text value.' });
      return;
    }

    const newPasscode = body.newPasscode.trim();
    if (newPasscode.length < 4 || newPasscode.length > 128) {
      res.status(400).json({ error: 'New password must be between 4 and 128 characters.' });
      return;
    }

    if (body.confirmPasscode !== undefined && body.confirmPasscode !== body.newPasscode) {
      res.status(400).json({ error: 'New password confirmation does not match.' });
      return;
    }

    const nextRecord = hashPasscode(newPasscode);
    try {
      saveStoredPasscodeHash(nextRecord);
    } catch {
      // Keep updated salted hash in memory if filesystem is read-only.
    }
    claimedHashRecord = nextRecord;
    revokedJtis.clear();
    clearAuthCookie(res);

    res.json({
      ok: true,
      record: nextRecord,
    });
  });

  apiRouter.post('/auth/sync-passcode', async (req, res) => {
    if (!verifySameOriginRequest(req)) {
      res.status(403).json({ error: 'Cross-origin request rejected.' });
      return;
    }

    const bearer = extractBearerToken(req);
    if (!bearer) {
      res.status(401).json({ error: 'Gmail authentication required.' });
      return;
    }

    const ownerCheck = await verifyFirebaseGoogleOwnerToken(bearer);
    if (!ownerCheck.ok) {
      res.status(ownerCheck.reason === 'forbidden' ? 403 : 401).json({
        error: 'Unauthorized password sync.',
      });
      return;
    }

    const body = (req.body ?? {}) as Partial<StoredPasscodeHash>;
    if (
      !isValidHashRecordShape(body) ||
      typeof body.updatedAt !== 'string' ||
      Number.isNaN(Date.parse(body.updatedAt))
    ) {
      res.status(400).json({ error: 'Invalid password sync payload.' });
      return;
    }

    const incomingTime = Date.parse(body.updatedAt);
    const currentTime = claimedHashRecord ? Date.parse(claimedHashRecord.updatedAt) : 0;

    if (!claimedHashRecord || (!Number.isNaN(currentTime) && incomingTime > currentTime)) {
      const normalized: StoredPasscodeHash = {
        salt: body.salt,
        hash: body.hash,
        updatedAt: body.updatedAt,
      };
      try {
        saveStoredPasscodeHash(normalized);
      } catch {
        // Keep in memory if filesystem is read-only.
      }
      claimedHashRecord = normalized;
    }

    res.json({ ok: true });
  });

  apiRouter.get('/auth/session', (req, res) => {
    const auth = extractRequestAuth(req);
    if (!auth) {
      res.json({ authenticated: false });
      return;
    }
    res.json({
      authenticated: true,
      label: auth.label,
      permanent: true,
    });
  });

  apiRouter.post('/auth/logout', (req, res) => {
    if (!verifySameOriginRequest(req)) {
      res.status(403).json({ error: 'Cross-origin request rejected.' });
      return;
    }
    const auth = extractRequestAuth(req);
    if (auth) {
      if (revokedJtis.size > 2000) {
        revokedJtis.clear();
      }
      revokedJtis.add(auth.jti);
    }
    clearAuthCookie(res);
    res.json({ ok: true });
  });

  app.use('/api', apiRouter);

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (req, res, next) => {
      if (req.path.startsWith('/api/')) {
        next();
        return;
      }
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
