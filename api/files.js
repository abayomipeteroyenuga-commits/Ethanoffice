import { neon } from '@neondatabase/serverless';
import { createRemoteJWKSet, jwtVerify } from 'jose';
import { put, del, get } from '@vercel/blob';
import { randomUUID } from 'node:crypto';
import { Readable } from 'node:stream';

export const config = { api: { bodyParser: { sizeLimit: '12mb' } } };

let sqlClient, jwks;
const MAX_FILE_BYTES = 8 * 1024 * 1024;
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
  const match = /^Bearer\\s+(.+)$/i.exec(req.headers.authorization || '');
  if (!match) return null;
  const options = process.env.NEON_AUTH_BASE_URL ? { issuer: new URL(process.env.NEON_AUTH_BASE_URL).origin } : {};
  const { payload } = await jwtVerify(match[1], getJwks(), options);
  return payload.sub ? String(payload.sub) : null;
}
function cleanName(value) {
  const name = String(value || 'untitled-file').replace(/[\\/\\\\\\u0000-\\u001f\\u007f]/g, '_').trim().slice(0, 180);
  return name || 'untitled-file';
}
function sendError(res, status, error) { return res.status(status).json({ error }); }

export default async function handler(req, res) {
  res.setHeader('Cache-Control', 'private, no-store, max-age=0');
  res.setHeader('Vary', 'Authorization');
  try {
    const userId = await authenticatedUser(req);
    if (!userId) return sendError(res, 401, 'Please sign in to access your cloud files.');
    const sql = getSql();

    if (req.method === 'GET' && req.query?.download) {
      const rows = await sql`SELECT blob_url, filename, content_type, size_bytes FROM public.office_cloud_files WHERE id = ${String(req.query.download)} AND user_id = ${userId} LIMIT 1`;
      if (!rows.length) return sendError(res, 404, 'Cloud file not found.');
      const row = rows[0];
      const blob = await get(row.blob_url, { access: 'private' });
      if (!blob || blob.statusCode !== 200 || !blob.stream) return sendError(res, 502, 'The private file could not be retrieved.');
      res.status(200);
      res.setHeader('Content-Type', row.content_type || 'application/octet-stream');
      res.setHeader('Content-Length', String(row.size_bytes));
      res.setHeader('Content-Disposition', "attachment; filename*=UTF-8''" + encodeURIComponent(row.filename));
      return Readable.fromWeb(blob.stream).pipe(res);
    }

    if (req.method === 'GET') {
      const rows = await sql`SELECT id, filename, content_type, size_bytes, created_at FROM public.office_cloud_files WHERE user_id = ${userId} ORDER BY created_at DESC LIMIT 200`;
      return res.status(200).json({ ok: true, files: rows });
    }

    if (req.method === 'POST') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
      const filename = cleanName(body?.filename);
      const contentType = String(body?.contentType || 'application/octet-stream').slice(0, 160);
      const encoded = String(body?.fileData || '');
      const match = /^data:[^;,]+;base64,([A-Za-z0-9+/=]+)$/.exec(encoded);
      if (!match) return sendError(res, 400, 'A valid file upload is required.');
      const buffer = Buffer.from(match[1], 'base64');
      if (!buffer.length) return sendError(res, 400, 'The selected file is empty.');
      if (buffer.length > MAX_FILE_BYTES) return sendError(res, 413, 'Cloud uploads are limited to 8 MB per file.');
      const id = randomUUID();
      const pathname = `users/${encodeURIComponent(userId)}/${id}/${filename}`;
      const blob = await put(pathname, buffer, { access: 'private', addRandomSuffix: false, contentType });
      try {
        await sql`INSERT INTO public.office_cloud_files (id, user_id, pathname, blob_url, filename, content_type, size_bytes) VALUES (${id}, ${userId}, ${blob.pathname}, ${blob.url}, ${filename}, ${contentType}, ${buffer.length})`;
      } catch (error) {
        await del(blob.url).catch(() => {});
        throw error;
      }
      return res.status(201).json({ ok: true, file: { id, filename, content_type: contentType, size_bytes: buffer.length, created_at: new Date().toISOString() } });
    }

    if (req.method === 'DELETE') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
      const id = String(body?.id || '');
      if (!id) return sendError(res, 400, 'A file ID is required.');
      const rows = await sql`SELECT blob_url FROM public.office_cloud_files WHERE id = ${id} AND user_id = ${userId} LIMIT 1`;
      if (!rows.length) return sendError(res, 404, 'Cloud file not found.');
      await del(rows[0].blob_url);
      await sql`DELETE FROM public.office_cloud_files WHERE id = ${id} AND user_id = ${userId}`;
      return res.status(200).json({ ok: true });
    }

    res.setHeader('Allow', 'GET, POST, DELETE');
    return sendError(res, 405, 'Method not allowed.');
  } catch (error) {
    console.error('Ethan Office cloud files API error:', error);
    if (error?.code === 'ERR_JWT_EXPIRED' || error?.code === 'ERR_JWS_SIGNATURE_VERIFICATION_FAILED' || error?.code === 'ERR_JWT_CLAIM_VALIDATION_FAILED') {
      return sendError(res, 401, 'Your session has expired. Please sign in again.');
    }
    return sendError(res, 500, 'Cloud file operation failed. Please try again.');
  }
}
