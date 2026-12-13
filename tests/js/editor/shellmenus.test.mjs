// The menus of an editor in a shell's bar, without a browser: node --test "tests/js/editor/*.test.mjs"
import test from 'node:test';
import assert from 'node:assert/strict';

// the little of a page that shellmenus.js and util.js touch
const listeners = {};
globalThis.document = {
  getElementById: () => null,
  documentElement: { lang: 'en' },
  addEventListener: (type, fn) => { (listeners[type] ||= []).push(fn); },
};
const sent = [];
globalThis.window = { MatUi: { appMenu: { set: menus => sent.push(menus) } } };

const { ShellMenus } = await import('../../../src/MatOffice.Web/wwwroot/js/editor/shellmenus.js');

function editor({ readOnly = false, bold = false, canUndo = true } = {}) {
  const ran = [];
  let refreshed = 0;
  const ribbon = {
    readOnly,
    tabs: [
      { id: 'home', label: 'Home', groups: [
        { label: 'Undo', items: [{ type: 'stack', rows: [
          [{ type: 'button', label: 'Undo', key: 'Mod+Z', disabled: () => !canUndo, run: () => ran.push('undo') }],
          [{ type: 'button', label: 'Redo', key: 'Mod+Y', disabled: () => true, run: () => ran.push('redo') }],
        ] }] },
        { label: 'Font', items: [
          { type: 'select', label: 'Font', options: [], change: () => {} },
          { type: 'toggle', label: 'Bold', key: 'Mod+B', active: () => bold, run: () => ran.push('bold') },
          { type: 'menu', label: 'Case', items: [{ label: 'UPPER', run: () => ran.push('upper') }, '-', { heading: 'x' }, { label: 'lower', run: () => ran.push('lower'), checked: () => true }] },
          { type: 'button', label: 'Hidden', hidden: () => true, run: () => ran.push('hidden') },
        ] },
      ] },
      { id: 'view', label: 'View', groups: [{ label: 'Show', items: [{ type: 'button', label: 'Zoom', edit: false, run: () => ran.push('zoom') }] }] },
      { id: 'table', label: 'Table', hidden: () => true, groups: [{ label: 'T', items: [{ type: 'button', label: 'Row', run: () => ran.push('row') }] }] },
    ],
    canRun: item => !(item.edit !== false && readOnly) && !item.disabled?.(),
    refresh: () => { refreshed += 1; },
  };
  const backstage = {
    sections: () => [{ id: 'info', label: 'Info' }, { id: 'download', label: 'Download' }, { id: 'print', label: 'Print' }],
    open: id => ran.push('backstage:' + id),
  };
  const menus = new ShellMenus({
    ribbon, backstage, session: { flush: () => ran.push('save') }, app: {}, doc: { signedIn: true }, config: { back: '/docs' }, print: () => ran.push('print'),
  });
  return { menus, ran, refreshed: () => refreshed };
}

test('the menus are MatOffice, File and one per tab of the ribbon that is shown', () => {
  const { menus } = editor();
  const built = menus.build();
  assert.deepEqual(built.map(m => m.label), ['MatOffice', 'Editor.Tab.File', 'Home', 'View']);
  assert.deepEqual(built[0].items.map(i => i.href || (i.separator ? '-' : i.label)), ['/About', '-', '/home', '/docs']);
  // File: save and print, then the sections of the backstage but print
  assert.deepEqual(built[1].items.map(i => i.command || '-'), ['file.save', 'file.print', '-', 'file.info', 'file.download']);
});

test('a tab: a stack flattened, a line between the groups, a toggle checked, a menu a submenu, selects and hidden items left out', () => {
  const { menus } = editor({ bold: true });
  const home = menus.build()[2].items;
  assert.deepEqual(home.map(i => i.label || '-'), ['Undo', 'Redo', '-', 'Bold', 'Case']);
  assert.equal(home[0].shortcut, 'Ctrl+Z');
  assert.equal(home[1].disabled, true, 'Redo cannot run');
  assert.equal(home[0].disabled, undefined, 'Undo can');
  assert.equal(home[3].checked, true, 'Bold is on');
  assert.deepEqual(home[4].items.map(i => i.label || '-'), ['UPPER', '-', 'lower']);
  assert.equal(home[4].items[2].checked, true);
  assert.ok(home.every(i => !i.command || /^[A-Za-z0-9._:-]{1,64}$/.test(i.command)), 'commands of the allowed characters');
});

test('a read-only document: what edits is disabled, what does not (edit: false) stays', () => {
  const { menus } = editor({ readOnly: true });
  const built = menus.build();
  assert.equal(built[2].items[3].disabled, true, 'Bold');
  assert.equal(built[3].items[0].disabled, undefined, 'Zoom');
  assert.equal(built[1].items[0].disabled, true, 'Save');
});

test('a chosen command runs as the ribbon would and refreshes it; one that cannot run or is unknown does nothing', () => {
  const { menus, ran, refreshed } = editor();
  const built = menus.build();
  const bold = built[2].items[3].command;
  for (const fn of listeners['mat:app-command']) fn({ detail: { command: bold } });
  assert.deepEqual(ran, ['bold']);
  assert.equal(refreshed(), 1);
  menus.run(built[2].items[1].command); // Redo is disabled
  menus.run('file.nothing');
  menus.run(built[1].items[3].command); // File, Info
  assert.deepEqual(ran, ['bold', 'backstage:info']);
});

test('the menus are sent again only when they changed', async () => {
  const { menus } = editor();
  sent.length = 0;
  menus.send();
  menus.send();
  assert.equal(sent.length, 1);
});

test('a tab with more entries than a menu holds gets a submenu per group', () => {
  const { menus } = editor();
  const many = Array.from({ length: 30 }, (_, i) => ({ type: 'button', label: 'B' + i, run: () => {} }));
  menus.ribbon.tabs = [{ id: 'big', label: 'Big', groups: [{ label: 'One', items: many }, { label: 'Two', items: many }] }];
  const big = menus.build()[2];
  assert.deepEqual(big.items.map(i => i.label), ['One', 'Two']);
  assert.equal(big.items[0].items.length, 30);
});
