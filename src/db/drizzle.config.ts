import { defineConfig } from 'drizzle-kit';
import * as dotenv from 'dotenv';

dotenv.config();

const sqlHost = process.env.SQL_HOST;
const sqlDbName = process.env.SQL_DB_NAME;
const user = process.env.SQL_ADMIN_USER;
const password = process.env.SQL_ADMIN_PASSWORD;

if (!sqlHost) {
  throw new Error('SQL_HOST must be set in environment variables.');
}
if (!sqlDbName) {
  throw new Error('SQL_DB_NAME must be set in environment variables.');
}
if (!user) {
  throw new Error('SQL_ADMIN_USER must be set in environment variables.');
}
if (!password) {
  throw new Error('SQL_ADMIN_PASSWORD must be set in environment variables.');
}

const sqlPort = process.env.SQL_PORT ? Number(process.env.SQL_PORT) : undefined;
const sslMode = (process.env.SQL_SSL || '').trim().toLowerCase();
const sslConfig: boolean | { rejectUnauthorized: boolean } =
  sslMode === 'verify-full' || sslMode === 'strict'
    ? { rejectUnauthorized: true }
    : sslMode === 'true' || sslMode === 'require' || sslMode === '1'
    ? { rejectUnauthorized: false }
    : false;

export default defineConfig({
  schema: './src/db/schema.ts',
  out: './drizzle',
  dialect: 'postgresql',
  schemaFilter: ['public'],
  dbCredentials: {
    host: sqlHost,
    ...(sqlPort && Number.isFinite(sqlPort) ? { port: sqlPort } : {}),
    user,
    password,
    database: sqlDbName,
    ssl: sslConfig,
  },
  verbose: true,
});
