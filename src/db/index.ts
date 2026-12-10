import { drizzle } from 'drizzle-orm/node-postgres';
import { Pool } from 'pg';
import * as schema from './schema.ts';

declare global {
  var _postgresPool: Pool | undefined;
}

function resolveSslConfig(host: string): boolean | { rejectUnauthorized: boolean } | undefined {
  const sslMode = (process.env.SQL_SSL || '').trim().toLowerCase();
  if (sslMode === 'false' || sslMode === 'disable' || sslMode === '0') {
    return undefined;
  }
  if (sslMode === 'verify-full' || sslMode === 'strict') {
    return { rejectUnauthorized: true };
  }
  if (sslMode) {
    return { rejectUnauthorized: false };
  }
  const lowerHost = host.toLowerCase();
  if (lowerHost.includes('.supabase.') || lowerHost.endsWith('.render.com')) {
    return { rejectUnauthorized: false };
  }
  return undefined;
}

export const createPool = () => {
  if (!global._postgresPool) {
    const host = (process.env.SQL_HOST || '').trim();
    const rawPort = (process.env.SQL_PORT || '').trim();
    const parsedPort = rawPort ? Number(rawPort) : undefined;
    const ssl = resolveSslConfig(host);

    global._postgresPool = new Pool({
      host: host || undefined,
      ...(parsedPort && Number.isFinite(parsedPort) ? { port: parsedPort } : {}),
      user: (process.env.SQL_USER || '').trim() || undefined,
      password: process.env.SQL_PASSWORD,
      database: (process.env.SQL_DB_NAME || '').trim() || undefined,
      ...(ssl !== undefined ? { ssl } : {}),
      max: 10,
      connectionTimeoutMillis: 15000,
    });

    global._postgresPool.on('error', (err) => {
      console.error('Unexpected error on idle SQL pool client:', err);
    });
  }
  return global._postgresPool;
};

const pool = createPool();

export const db = drizzle(pool, { schema });
