// A database that belongs to an Access file (BaseAccess.cs): fields the editor cannot show unchanged keep what the file has.
import test from 'node:test';
import assert from 'node:assert/strict';
import { ensureShape, saveRecord } from '../../../src/MatOffice.Web/wwwroot/js/base/model.js';

const db = () => ensureShape({ tables: [{ id: 't1', name: 'Kunden', primaryKey: ['f1'], fields: [
  { id: 'f1', name: 'ID', type: 'autonumber' }, { id: 'f2', name: 'Firma', type: 'text', size: 50 }, { id: 'f3', name: 'Bild', type: 'text', size: 255, locked: true }],
rows: [{ id: 1, v: { f1: 1, f2: 'A', f3: '(Objekt)' } }] }] });

test('another field of the record changes, the locked one stays', () => {
  const d = db();
  assert.equal(saveRecord(d, d.tables[0], 1, { f2: 'B' }).ok, true);
  assert.deepEqual(d.tables[0].rows[0].v, { f1: 1, f2: 'B', f3: '(Objekt)' });
});

test('a locked field is refused by name', () => {
  const d = db();
  const r = saveRecord(d, d.tables[0], 1, { f3: 'anders' });
  assert.equal(r.ok, false);
  assert.equal(r.error.code, 'FieldLocked');
  assert.deepEqual(r.error.args, ['Bild']);
  assert.equal(d.tables[0].rows[0].v.f3, '(Objekt)');
});

test('a new record leaves it empty', () => {
  const d = db();
  const r = saveRecord(d, d.tables[0], null, { f2: 'C' });
  assert.equal(r.ok, true);
  assert.equal(r.row.v.f3, undefined);
});
