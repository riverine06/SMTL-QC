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

interface ActivePasscodeSession {
  jti: string;
  label: string;
  expiresAt: number;
}

interface RateLimitEntry {
  count: number;
  resetAt: number;
}

const PORT = Number(process.env.PORT) || 3000;
const SESSION_TTL_MS = 12 * 60 * 60 * 1000;
const RATE_LIMIT_WINDOW_MS = 15 * 60 * 1000;
const MAX_FAILED_ATTEMPTS = 10;

const DATA_DIR = path.resolve(process.cwd(), '.data');
const STORE_FILE = path.resolve(DATA_DIR, 'passcode.json');

const SESSION_SECRET =
  (process.env.PASSCODE_SESSION_SECRET ?? '').trim() ||
  crypto.randomBytes(32).toString('hex');

const activeSessions = new Map<string, ActivePasscodeSession>();
const failedAttemptsByIp = new Map<string, RateLimitEntry>();

let claimedHashRecord: StoredPasscodeHash | null = loadStoredPasscodeHash();

function assertSafeStorePath(): void {
  if (!STORE_FILE.startsWith(DATA_DIR + path.sep)) {
    throw new Error('Invalid passcode store path.');
  }
}

function loadStoredPasscodeHash(): StoredPasscodeHash | null {
  try {
    assertSafeStorePath();
    if (!fs.existsSync(STORE_FILE)) return null;
    const raw = fs.readFileSync(STORE_FILE, 'utf8');
    const parsed = JSON.parse(raw) as Partial<StoredPasscodeHash>;
    if (
      typeof parsed.salt === 'string' &&
      typeof parsed.hash === 'string' &&
      /^[0-9a-f]{32}$/i.test(parsed.salt) &&
      /^[0-9a-f]{128}$/i.test(parsed.hash)
    ) {
      return {
        salt: parsed.salt,
        hash: parsed.hash,
        updatedAt: typeof parsed.updatedAt === 'string' ? parsed.updatedAt : new Date().toISOString(),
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
  return Boolean(getEnvPasscode() || claimedHashRecord);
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
  const envPasscode = getEnvPasscode();
  if (envPasscode) {
    const a = crypto.createHash('sha256').update(candidate).digest();
    const b = crypto.createHash('sha256').update(envPasscode).digest();
    return crypto.timingSafeEqual(a, b);
  }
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
  return false;
}

function sanitizeLabel(input: unknown): string {
  if (typeof input !== 'string') return 'Team Member';
  const cleaned = input.replace(/[\u0000-\u001F\u007F]/g, '').trim().slice(0, 48);
  return cleaned || 'Team Member';
}

function pruneExpiredSessions(): void {
  const now = Date.now();
  for (const [jti, session] of activeSessions.entries()) {
    if (session.expiresAt <= now) {
      activeSessions.delete(jti);
    }
  }
}

function issueSession(labelInput?: unknown): { token: string; label: string; expiresAt: number } {
  pruneExpiredSessions();
  if (activeSessions.size > 500) {
    const oldestKey = activeSessions.keys().next().value;
    if (oldestKey) activeSessions.delete(oldestKey);
  }

  const jti = crypto.randomUUID();
  const label = sanitizeLabel(labelInput);
  const expiresAt = Date.now() + SESSION_TTL_MS;
  const payload = Buffer.from(JSON.stringify({ jti, label, exp: expiresAt }), 'utf8').toString(
    'base64url'
  );
  const signature = crypto
    .createHmac('sha256', SESSION_SECRET)
    .update(payload)
    .digest('base64url');
  const token = `${payload}.${signature}`;

  activeSessions.set(jti, { jti, label, expiresAt });
  return { token, label, expiresAt };
}

function verifyBearerHeader(authHeader: unknown): ActivePasscodeSession | null {
  if (typeof authHeader !== 'string' || !authHeader.startsWith('Bearer ')) {
    return null;
  }
  const token = authHeader.slice('Bearer '.length).trim();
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
      exp?: unknown;
    };
    if (
      typeof parsed.jti !== 'string' ||
      typeof parsed.exp !== 'number' ||
      parsed.exp <= Date.now()
    ) {
      return null;
    }
    const stored = activeSessions.get(parsed.jti);
    if (!stored || stored.expiresAt <= Date.now()) {
      activeSessions.delete(parsed.jti);
      return null;
    }
    return stored;
  } catch {
    return null;
  }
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
    const viaEnv = Boolean(getEnvPasscode());
    const configured = Boolean(viaEnv || claimedHashRecord);
    res.json({
      configured,
      viaEnv,
      canSetup: !configured,
    });
  });

  apiRouter.post('/auth/setup-passcode', (req, res) => {
    if (isPasscodeConfigured()) {
      res.status(409).json({ error: 'A team passcode is already configured.' });
      return;
    }

    const body = (req.body ?? {}) as {
      passcode?: unknown;
      confirmPasscode?: unknown;
      displayName?: unknown;
      autoSignIn?: unknown;
    };

    if (typeof body.passcode !== 'string') {
      res.status(400).json({ error: 'Passcode must be a text value.' });
      return;
    }

    const passcode = body.passcode.trim();
    if (passcode.length < 4 || passcode.length > 128) {
      res.status(400).json({ error: 'Passcode must be between 4 and 128 characters.' });
      return;
    }

    if (body.confirmPasscode !== undefined && body.confirmPasscode !== body.passcode) {
      res.status(400).json({ error: 'Passcode confirmation does not match.' });
      return;
    }

    const record = hashPasscode(passcode);
    try {
      saveStoredPasscodeHash(record);
    } catch {
      // In read-only containers, keep the salted scrypt hash in server memory.
    }
    claimedHashRecord = record;

    if (body.autoSignIn === false) {
      res.json({ ok: true, configured: true });
      return;
    }

    const session = issueSession(body.displayName);
    res.json({ ok: true, configured: true, session });
  });

  apiRouter.post('/auth/passcode-login', (req, res) => {
    const ip = getClientIp(req);
    if (isRateLimited(ip)) {
      res.status(429).json({ error: 'Too many failed passcode attempts. Try again in 15 minutes.' });
      return;
    }

    if (!isPasscodeConfigured()) {
      res.status(400).json({ error: 'Passcode login has not been set up yet.' });
      return;
    }

    const body = (req.body ?? {}) as {
      passcode?: unknown;
      displayName?: unknown;
    };

    if (typeof body.passcode !== 'string' || !body.passcode.trim() || body.passcode.length > 128) {
      res.status(400).json({ error: 'Enter a valid passcode.' });
      return;
    }

    const candidate = body.passcode.trim();
    if (!verifyPasscode(candidate)) {
      recordFailedAttempt(ip);
      res.status(401).json({ error: 'Incorrect passcode.' });
      return;
    }

    clearFailedAttempts(ip);
    const session = issueSession(body.displayName);
    res.json({ ok: true, session });
  });

  apiRouter.post('/auth/change-passcode', (req, res) => {
    const ip = getClientIp(req);
    if (isRateLimited(ip)) {
      res.status(429).json({ error: 'Too many failed passcode attempts. Try again in 15 minutes.' });
      return;
    }

    if (getEnvPasscode()) {
      res.status(409).json({
        error: 'Passcode is managed by the TEAM_PASSCODE environment secret and cannot be changed here.',
      });
      return;
    }

    if (!claimedHashRecord) {
      res.status(400).json({ error: 'No team passcode has been configured yet.' });
      return;
    }

    const body = (req.body ?? {}) as {
      currentPasscode?: unknown;
      newPasscode?: unknown;
      confirmPasscode?: unknown;
    };

    if (
      typeof body.currentPasscode !== 'string' ||
      !body.currentPasscode.trim() ||
      body.currentPasscode.length > 128
    ) {
      res.status(400).json({ error: 'Current passcode is required.' });
      return;
    }

    if (!verifyPasscode(body.currentPasscode.trim())) {
      recordFailedAttempt(ip);
      res.status(401).json({ error: 'Current passcode is incorrect.' });
      return;
    }

    if (typeof body.newPasscode !== 'string') {
      res.status(400).json({ error: 'New passcode must be a text value.' });
      return;
    }

    const newPasscode = body.newPasscode.trim();
    if (newPasscode.length < 4 || newPasscode.length > 128) {
      res.status(400).json({ error: 'New passcode must be between 4 and 128 characters.' });
      return;
    }

    if (body.confirmPasscode !== undefined && body.confirmPasscode !== body.newPasscode) {
      res.status(400).json({ error: 'New passcode confirmation does not match.' });
      return;
    }

    clearFailedAttempts(ip);
    const nextRecord = hashPasscode(newPasscode);
    try {
      saveStoredPasscodeHash(nextRecord);
    } catch {
      // Keep updated salted hash in memory if filesystem is read-only.
    }
    claimedHashRecord = nextRecord;
    activeSessions.clear();
    res.json({ ok: true });
  });

  apiRouter.get('/auth/session', (req, res) => {
    const session = verifyBearerHeader(req.headers.authorization);
    if (!session) {
      res.status(401).json({ authenticated: false });
      return;
    }
    res.json({
      authenticated: true,
      label: session.label,
      expiresAt: session.expiresAt,
    });
  });

  apiRouter.post('/auth/logout', (req, res) => {
    const session = verifyBearerHeader(req.headers.authorization);
    if (session) {
      activeSessions.delete(session.jti);
    }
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
