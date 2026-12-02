/* MatOffice – the menus of an editor in a shell's bar: MatOS shows them in its status bar while MatOffice's window is in front, like the menu bar of a Mac
   (MatDesign docs/PLATFORM.md "The menus of the window in front"). They are built from what the editor already has:
   - MatOffice: about, the start page, back to the list
   - File: save, print, and the sections of the backstage (info, new, open, a copy, download, share, the versions, close)
   - one menu per tab of the ribbon, in its order: its buttons, its toggles as check items, its menus, splits and galleries as submenus, a line between the groups
     (a tab with more entries than a menu holds gets a submenu per group); selects, combos, numbers and colours stay in the ribbon
   Every entry says whether it can run now (the ribbon's own rule) and, for a toggle, whether it is on, so the menus are sent again after every refresh of the
   ribbon (a change, the selection): matui.js (MatUi.appMenu) gives them to the shell, which redraws only what changed. A chosen entry comes back as the event
   mat:app-command and runs as a click in the ribbon would, followed by the ribbon's refresh. Outside a shell nothing is sent (matui.js answers only a shell's hello). */
import { t, keyLabel } from './util.js';

const MAX_ITEMS = 40; // what a menu of the shell holds (docs/PLATFORM.md "Limits")

export class ShellMenus {
  /** @param {{ ribbon: any, backstage: any, session: any, app: any, doc: any, config: any, print: Function }} parts */
  constructor(parts) {
    Object.assign(this, parts);
    this.commands = new Map();
    this.last = '';
    this.timer = 0;
    document.addEventListener('mat:app-command', e => this.run(e.detail && e.detail.command));
  }

  /** The menus are sent again a moment after the last change (a refresh of the ribbon comes with every key and click). */
  update() {
    if (!window.MatUi || !window.MatUi.appMenu) return;
    clearTimeout(this.timer);
    this.timer = setTimeout(() => this.send(), 120);
  }

  send() {
    const menus = this.build();
    const json = JSON.stringify(menus);
    if (json === this.last) return;
    this.last = json;
    window.MatUi.appMenu.set(menus);
  }

  run(command) {
    const entry = this.commands.get(command);
    if (!entry || !entry.can()) return;
    entry.run();
    this.ribbon.refresh();
  }

  build() {
    this.commands = new Map();
    const d = this.doc;
    const menus = [];

    const app = [{ label: t('Editor.Menu.About'), href: '/About' }];
    if (d.signedIn) app.push({ separator: true }, { label: t('Editor.Menu.Home'), href: '/home' });
    if (this.config.back && this.config.back.charAt(0) === '/' && this.config.back.charAt(1) !== '/') app.push({ label: t('Editor.Back'), href: this.config.back });
    menus.push({ label: 'MatOffice', items: app });

    const file = [
      this.command('file.save', t('Editor.Menu.Save'), () => this.session.flush(), () => !this.ribbon.readOnly, 'Mod+S'),
      this.command('file.print', t('Editor.File.Print'), () => this.print(this.app), () => true, 'Mod+P'),
      { separator: true },
    ];
    for (const s of this.backstage.sections()) {
      if (s.id === 'print') continue;
      file.push(this.command('file.' + s.id, s.label, () => this.backstage.open(s.id), () => true));
    }
    menus.push({ label: t('Editor.Tab.File'), items: file });

    for (const tab of this.ribbon.tabs) {
      if (tab.hidden?.()) continue;
      const groups = (tab.groups || []).filter(g => !g.hidden?.()).map((g, gi) => ({ label: g.label, items: this.entries(g.items, `r.${tab.id}.${gi}`) })).filter(g => g.items.length);
      if (!groups.length) continue;
      const count = groups.reduce((n, g) => n + g.items.length + 1, -1);
      const items = [];
      if (count <= MAX_ITEMS) {
        groups.forEach((g, i) => { if (i) items.push({ separator: true }); items.push(...g.items); });
      } else {
        // too many for one menu: a submenu per group (a submenu holds no submenus: theirs are left out there)
        for (const g of groups) items.push({ label: g.label || tab.label, items: g.items.filter(x => !x.items) });
      }
      menus.push({ label: tab.label, items });
    }
    return menus;
  }

  /** The entries of a list of ribbon items (a stack's rows flattened, a menu, split or gallery as a submenu). */
  entries(list, prefix) {
    const out = [];
    let n = 0;
    const walk = items => {
      for (const item of items || []) {
        if (!item || item.hidden?.()) continue;
        const id = `${prefix}.${n++}`;
        const type = item.type || 'button';
        if (type === 'stack') { (item.rows || []).forEach(walk); continue; }
        if ((type === 'button' || type === 'toggle') && item.run && item.label) {
          const entry = this.command(id, item.label, () => item.run(), () => this.ribbon.canRun(item), item.key);
          if (type === 'toggle') entry.checked = !!item.active?.();
          out.push(entry);
        } else if ((type === 'menu' || type === 'split') && item.label) {
          const sub = this.subEntries(typeof item.items === 'function' ? item.items() : item.items, id);
          if (sub.length) out.push({ label: item.label, items: sub });
        } else if (type === 'gallery' && item.label) {
          const sub = (item.items || []).filter(e => e && e.run && e.label).map((e, i) => {
            const entry = this.command(`${id}.${i}`, e.label, () => e.run(), () => this.ribbon.canRun(item));
            if (e.active) entry.checked = !!e.active();
            return entry;
          });
          if (sub.length) out.push({ label: item.label, items: sub });
        }
      }
    };
    walk(list);
    return out;
  }

  /** The entries of a menu of the ribbon (its own rule for what can run: not in a read-only document unless edit: false, and not while disabled). */
  subEntries(list, prefix) {
    const out = [];
    (list || []).forEach((e, i) => {
      if (e === '-') { if (out.length && !out[out.length - 1].separator) out.push({ separator: true }); return; }
      if (!e || e.heading || e.hidden?.() || !e.run || !e.label) return;
      const entry = this.command(`${prefix}.${i}`, e.label, () => e.run(), () => !((e.edit !== false && this.ribbon.readOnly) || e.disabled?.()), e.key);
      const checked = e.checked?.();
      if (checked !== undefined) entry.checked = !!checked;
      out.push(entry);
    });
    while (out.length && out[out.length - 1].separator) out.pop();
    return out;
  }

  /** An entry that runs <run> when it is chosen in the shell, disabled while <can> says no. */
  command(id, label, run, can, key) {
    this.commands.set(id, { run, can });
    const entry = { label, command: id };
    if (!can()) entry.disabled = true;
    if (key) entry.shortcut = keyLabel(key);
    return entry;
  }
}
