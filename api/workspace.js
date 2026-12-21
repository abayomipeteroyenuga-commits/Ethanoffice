import { neon } from '@neondatabase/serverless';
import { createRemoteJWKSet, jwtVerify } from 'jose';

export const config = { api: { bodyParser: { sizeLimit: '4mb' } } };

let sqlClient;
let jwks;
function getSql() {
  if (!process.env.DATABASE_URL) throw new Error('DATABASE_URL is not configured.');
  if (!sqlClient) sqlClient = neon(process.env.DATABASE_URL);
  return sqlClient;
}
function getJwks() {
  if (!process.env.NEON_AUTH_JWKS_URL) throw new Error('Neon Auth verification is not configured.');
  if (!jwks) jwks = createRemoteJWKSet(new URL(process.env.NEON_AUTH_JWKS_URL));
  return jwks;
}
async function authenticatedUser(req) {
  const header = req.headers.authorization || '';
  const match = /^Bearer\s+(.+)$/i.exec(header);
  if (!match) return null;
  const options = process.env.NEON_AUTH_BASE_URL ? { issuer: new URL(process.env.NEON_AUTH_BASE_URL).origin } : {};
  const { payload } = await jwtVerify(match[1], getJwks(), options);
  if (!payload.sub) return null;
  return String(payload.sub);
}
export default async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store, max-age=0');
  res.setHeader('Vary', 'Authorization');
  if (req.method !== 'GET' && req.method !== 'PUT') {
    res.setHeader('Allow', 'GET, PUT');
    return res.status(405).json({ error: 'Method not allowed.' });
  }
  try {
    const userId = await authenticatedUser(req);
    if (!userId) return res.status(401).json({ error: 'Please sign in to access your workspace.' });
    const sql = getSql();
    if (req.method === 'GET') {
      const rows = await sql`SELECT data, updated_at FROM public.office_workspaces WHERE user_id = ${userId} LIMIT 1`;
      return res.status(200).json({ workspace: rows[0]?.data ?? null, updatedAt: rows[0]?.updated_at ?? null });
    }
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
    const workspace = body?.workspace;
    if (!workspace || typeof workspace !== 'object' || Array.isArray(workspace)) {
      return res.status(400).json({ error: 'A valid workspace object is required.' });
    }
    const serialized = JSON.stringify(workspace);
    if (Buffer.byteLength(serialized, 'utf8') > 3_500_000) {
      return res.status(413).json({ error: 'Workspace is too large. Export large attachments separately.' });
    }
    const rows = await sql`
      INSERT INTO public.office_workspaces (user_id, data, updated_at)
      VALUES (${userId}, ${serialized}::jsonb, now())
      ON CONFLICT (user_id) DO UPDATE SET data = EXCLUDED.data, updated_at = now()
      RETURNING updated_at
    `;
    return res.status(200).json({ ok: true, updatedAt: rows[0]?.updated_at ?? null });
  } catch (error) {
    console.error('Ethan Office workspace API error:', error);
    if (error?.code === 'ERR_JWT_EXPIRED' || error?.code === 'ERR_JWS_SIGNATURE_VERIFICATION_FAILED' || error?.code === 'ERR_JWT_CLAIM_VALIDATION_FAILED') {
      return res.status(401).json({ error: 'Your session has expired. Please sign in again.' });
    }
    return res.status(500).json({ error: 'The cloud workspace could not be reached. Your local changes remain saved on this device.' });
  }
}
