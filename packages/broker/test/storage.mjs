import { DatabaseSync } from 'node:sqlite';
import { strict as assert } from 'node:assert';

// Synchronous SQLite adapter for exercising transactions and object restarts in Node.
export function storage() {
  const db = new DatabaseSync(':memory:');
  let alarm = null;
  let serial = 0;
  return {
    db,
    sql: {
      exec(sql, ...args) {
        if (!args.length && sql.trim().split(/;\s*(?=\w)/).length > 1) {
          db.exec(sql);
          return;
        }
        const rows = db.prepare(sql).all(...args);
        return Object.assign(rows, {
          toArray: () => rows.slice(),
          one() {
            assert.equal(rows.length, 1);
            return rows[0];
          },
          rowsWritten: db.prepare('SELECT changes() AS n').get().n,
        });
      },
    },
    async transaction(fn) { return fn(this); },
    transactionSync(fn) {
      const name = 'test' + ++serial;
      db.exec('SAVEPOINT ' + name);
      try {
        return fn();
      } catch (error) {
        db.exec('ROLLBACK TO ' + name);
        throw error;
      } finally {
        db.exec('RELEASE ' + name);
      }
    },
    async getAlarm() { return alarm; },
    async setAlarm(time) { alarm = Number(time); },
    async deleteAlarm() { alarm = null; },
  };
}
