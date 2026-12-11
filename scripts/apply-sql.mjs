// Runs one SQL file against a Supabase database.
// Usage: DB_URL='postgresql://…' node scripts/apply-sql.mjs discussion-threads.sql
import fs from 'node:fs';
import pg from 'pg';

const [file] = process.argv.slice(2);
if (!file || !process.env.DB_URL) {
  console.error("Usage: DB_URL='postgresql://…' node scripts/apply-sql.mjs <file.sql>");
  process.exit(2);
}
const client = new pg.Client({ connectionString: process.env.DB_URL, ssl: { rejectUnauthorized: false } });
await client.connect();
try {
  await client.query(fs.readFileSync(file, 'utf8'));
  console.log(`Applied ${file}`);
} catch (e) {
  console.error(`ERROR: ${e.message}${e.detail ? ' — ' + e.detail : ''}${e.hint ? ' (' + e.hint + ')' : ''}`);
  process.exitCode = 1;
} finally {
  await client.end();
}
