import { addDays, addWorkdays, endOfMonth, parseSwissDate, toIsoDate } from './dateUtils';
import { validateFieldValue } from './validation';
import { computeDefault } from './defaults';
import { createFieldSettings } from './model';
import { ISpField } from './spTypes';
import { checkScriptSyntax, FormScriptHost, IScriptHostBridge } from './scriptEngine';
import { panelCssWidth } from './panelSize';
import { parseFormUrl } from './formUrl';
import { isHexColor, textColorOn } from './components/FormHeader';
import { setCulture, t } from './i18n';
import { en } from './i18n.en';
import { fr } from './i18n.fr';
import { it as italian } from './i18n.it';
import { easterSunday, isHoliday, parseCustomDays, workdayOptions } from './holidays';
import { SiteTime } from './siteTime';
import { datePlaceholder } from './dateUtils';
import { formatDate, parseDate } from './dateUtils';
import { isEmptyValue, valueToText } from './spTypes';
import { localizeDefinition } from './translate';
import { createDefinition } from './model';
import { buildFormLink, parseDateParam, parseSimpleValue, prefillParams, readUrlParams } from './urlPrefill';
import { checkScriptSource, findForbiddenCode, listTrustedHosts, parseCsp } from './scriptPolicy';
import { audienceKey, resolveForm, suggestKey, validateVariants } from './variants';
import { IFormDefinition, IFormVariant, normalizeDefinition } from './model';
import { canManagePermissions, isDefinitionPath, planFolderPermissions } from './folderSecurity';
/* eslint-disable @typescript-eslint/no-require-imports, @typescript-eslint/no-explicit-any */
const fs: any = require('fs');
const path: any = require('path');

function field(kind: ISpField['kind'], name: string = 'F'): ISpField {
  return { id: name, internalName: name, title: name, typeAsString: kind, kind, required: false, readOnly: false, choices: ['Offen', 'Erledigt'], description: '' };
}

describe('dateUtils', () => {
  it('überspringt Wochenenden bei Werktagen', () => {
    // Freitag, 6.11.2026 + 1 Werktag = Montag, 9.11.2026
    expect(toIsoDate(addWorkdays(new Date(2026, 10, 6), 1))).toBe('2026-11-09');
  });
  it('liefert das Monatsende', () => {
    expect(toIsoDate(endOfMonth(new Date(2028, 1, 10)))).toBe('2028-02-29');
  });
  it('liest Schweizer Datumsformat', () => {
    expect(toIsoDate(parseSwissDate('3.11.26') as Date)).toBe('2026-11-03');
    expect(parseSwissDate('31-12-2026')).toBeNull();
  });
});

describe('validation', () => {
  it('prüft Pflichtfelder', () => {
    expect(validateFieldValue(field('text'), createFieldSettings(), '', true)).toBe('Dieses Feld ist erforderlich.');
  });
  it('prüft E-Mail-Format und eigene Meldung', () => {
    const s = createFieldSettings();
    s.validation.pattern = 'email';
    expect(validateFieldValue(field('text'), s, 'kein-mail', false)).toContain('E-Mail');
    expect(validateFieldValue(field('text'), s, 'a@b.ch', false)).toBe('');
    s.validation.message = 'Bitte Firmenadresse';
    expect(validateFieldValue(field('text'), s, 'x', false)).toBe('Bitte Firmenadresse');
  });
  it('prüft Zahlenbereiche', () => {
    const s = createFieldSettings();
    s.validation.min = 1000;
    s.validation.max = 99999;
    expect(validateFieldValue(field('number'), s, '999', false)).toContain('mindestens');
    expect(validateFieldValue(field('number'), s, '5000', false)).toBe('');
  });
  it('prüft Schweizer Telefonnummern', () => {
    const s = createFieldSettings();
    s.validation.pattern = 'phoneCH';
    expect(validateFieldValue(field('text'), s, '041 123 45 67', false)).toBe('');
    expect(validateFieldValue(field('text'), s, '+41 41 123 45 67', false)).toBe('');
    expect(validateFieldValue(field('text'), s, '123', false)).not.toBe('');
  });
});

describe('defaults', () => {
  it('berechnet Formeln mit Feldwerten', () => {
    const s = createFieldSettings();
    s.defaultValue = { mode: 'formula', formula: "field('Prio') === 'Hoch' ? 'eilig' : 'normal'" };
    expect(computeDefault(field('text'), s, { Prio: 'Hoch' }, undefined).value).toBe('eilig');
  });
  it('meldet Formelfehler', () => {
    const s = createFieldSettings();
    s.defaultValue = { mode: 'formula', formula: 'gibtsNicht()' };
    expect(computeDefault(field('text'), s, {}, undefined).error).toContain('Formelfehler');
  });
  it('wandelt Datumsergebnisse um', () => {
    const s = createFieldSettings();
    s.defaultValue = { mode: 'formula', formula: 'addDays(today(), 0)' };
    expect(computeDefault(field('date'), s, {}, undefined).value).toBe(toIsoDate(new Date()));
  });
});

describe('scriptEngine', () => {
  it('führt Handler aus und meldet Syntaxfehler', () => {
    const values: Record<string, unknown> = { Status: 'Offen' };
    const flags: Record<string, boolean> = {};
    const errors: string[] = [];
    const bridge: IScriptHostBridge = {
      mode: 'edit',
      urlParams: {},
      hasField: () => true,
      fieldKind: () => 'text',
      getValue: (n) => values[n] as string,
      setValue: (n, v) => {
        values[n] = v;
      },
      getFlag: (n, f) => !!flags[`${n}.${f}`],
      setFlag: (n, f, v) => {
        flags[`${n}.${f}`] = v;
      },
      getTitle: () => '',
      setTitle: () => undefined,
      showMessage: () => undefined,
      reportError: (t) => errors.push(t)
    };
    const host = new FormScriptHost(bridge);
    host.run("form.field('Status').onChange(v => { form.field('Notiz').visible = v === 'Erledigt'; });\nform.field('Notiz').validate(v => v ? '' : 'Notiz fehlt');");
    host.fireChange('Status', 'Erledigt');
    expect(flags['Notiz.visible']).toBe(true);
    expect(host.validate('Notiz', '')).toBe('Notiz fehlt');
    expect(errors).toHaveLength(0);
    expect(checkScriptSyntax('form.onReady(() => {')).not.toBe('');
  });
  it('reicht erhöhte Einträge und Folgeaktionen weiter', async () => {
    const calls: unknown[] = [];
    const bridge = { mode: 'new', urlParams: {}, reportError: (x: string) => calls.push(x), createElevated: async (target: string, fields: unknown) => { calls.push([target, fields]); return { id: '5' }; } } as unknown as IScriptHostBridge;
    const host = new FormScriptHost(bridge);
    host.run("form.onAfterSave(async id => { const r = await form.elevated.createItem('journal', { Ref: id }); if (r.id === '5' && id === 2) throw new Error('kaputt'); });");
    expect(await host.runAfterSave(1)).toBe('');
    expect(await host.runAfterSave(2)).toBe('kaputt');
    expect(calls).toEqual([['journal', { Ref: 1 }], ['journal', { Ref: 2 }]]);
  });
});

describe('panelSize', () => {
  it('liefert die Breite je Einstellung', () => {
    expect(panelCssWidth(undefined)).toBeUndefined();
    expect(panelCssWidth({ panelSize: 'default' })).toBeUndefined();
    expect(panelCssWidth({ panelSize: 'large' })).toBe('880px');
    expect(panelCssWidth({ panelSize: 'wide' })).toBe('90vw');
    expect(panelCssWidth({ panelSize: 'custom', panelWidth: 720 })).toBe('720px');
    expect(panelCssWidth({ panelSize: 'custom', panelWidth: 200 })).toBeUndefined();
  });
});

describe('formUrl', () => {
  it('erkennt SPListForm.aspx (Bearbeiten)', () => {
    const r = parseFormUrl(
      'https://contoso.sharepoint.com/sites/test/_layouts/15/SPListForm.aspx?PageType=6&List=57dc254f%2Db1a2%2D4764%2Da0b8%2D55ced2864615&ID=8&Source=https%3A%2F%2Fcontoso%2Esharepoint%2Ecom%2Fsites%2Ftest%2FLists%2FOrders%2FAllItems%2Easpx&ContentTypeId=0x0100ABC&RootFolder=%2Fsites%2Ftest%2FLists%2FOrders&loadFormWithNucleus=1'
    );
    expect(r && r.mode).toBe('edit');
    expect(r && r.listId).toBe('57dc254f-b1a2-4764-a0b8-55ced2864615');
    expect(r && r.itemId).toBe(8);
    expect(r && r.contentTypeId).toBe('0x0100ABC');
  });
  it('erkennt Neu mit Klammern in der Listen-ID', () => {
    const r = parseFormUrl('https://contoso.sharepoint.com/_layouts/15/SPListForm.aspx?PageType=8&List=%7B57DC254F-B1A2-4764-A0B8-55CED2864615%7D');
    expect(r && r.mode).toBe('new');
    expect(r && r.listId).toBe('57dc254f-b1a2-4764-a0b8-55ced2864615');
  });
  it('erkennt klassische Formularpfade', () => {
    const r = parseFormUrl('https://contoso.sharepoint.com/sites/test/Lists/Orders/DispForm.aspx?ID=3');
    expect(r && r.mode).toBe('display');
    expect(r && r.listPath).toBe('/sites/test/lists/orders');
  });
  it('ignoriert andere Seiten', () => {
    expect(parseFormUrl('https://contoso.sharepoint.com/sites/test/Lists/Orders/AllItems.aspx')).toBeUndefined();
  });
});

describe('FormHeader', () => {
  it('wählt lesbare Schrift auf farbigem Band', () => {
    expect(textColorOn('#0f6cbd')).toBe('#ffffff');
    expect(textColorOn('#ffd335')).toBe('#1b1a19');
    expect(isHexColor('#12ab9F')).toBe(true);
    expect(isHexColor('blau')).toBe(false);
  });
});

describe('i18n', () => {
  afterEach(() => setCulture('de-CH'));

  it('übersetzt mit Platzhaltern', () => {
    setCulture('en-US');
    expect(t('Mindestens {0} Zeichen eingeben.', 5)).toBe('Enter at least 5 characters.');
    setCulture('de-CH');
    expect(t('Mindestens {0} Zeichen eingeben.', 5)).toBe('Mindestens 5 Zeichen eingeben.');
  });

  it('hat für jeden Text im Quellcode alle Übersetzungen', () => {
    const missing: string[] = [];
    const pattern = /\bt\(\s*(?:'((?:[^'\\]|\\.)*)'|"((?:[^"\\]|\\.)*)")/g;
    const walk = (dir: string): void => {
      fs.readdirSync(dir).forEach((name: string) => {
        const full = path.join(dir, name);
        if (fs.statSync(full).isDirectory()) {
          walk(full);
        } else if (/\.tsx?$/.test(name) && !/\.test\.ts$/.test(name)) {
          const src = fs.readFileSync(full, 'utf8');
          let m: RegExpExecArray | null;
          while ((m = pattern.exec(src))) {
            const key = (m[1] !== undefined ? m[1] : m[2]).replace(/\\'/g, "'").replace(/\\"/g, '"');
            const holes = (x: string): string => (x.match(/\{\w+\}/g) || []).sort().join();
            [en, fr, italian].forEach((texts, i) => {
              if (!texts[key] || holes(texts[key]) !== holes(key)) {
                missing.push(`${['en', 'fr', 'it'][i]} ${name}: ${key}`);
              }
            });
          }
        }
      });
    };
    walk(path.resolve((process as any).cwd(), 'src'));
    expect(missing).toEqual([]);
  });

  it('formatiert und liest Datumswerte je Kultur', () => {
    setCulture('de-CH');
    expect(formatDate('2026-11-03')).toBe('03.11.2026');
    expect(toIsoDate(parseDate('3.11.26') as Date)).toBe('2026-11-03');
    setCulture('en-US');
    expect(formatDate('2026-11-03')).toBe('11/03/2026');
    expect(toIsoDate(parseDate('11/3/2026') as Date)).toBe('2026-11-03');
    expect(parseDate('31/31/2026')).toBeNull();
  });
});

describe('neue Spaltentypen', () => {
  it('stellt Mehrfachwerte, Begriffe und Links als Text dar', () => {
    expect(valueToText([{ id: 1, title: 'A' }, { id: 2, title: 'B' }])).toBe('A, B');
    expect(valueToText({ termGuid: 'x', label: 'Zürich' })).toBe('Zürich');
    expect(valueToText({ url: 'https://example.com', description: 'Beispiel' })).toBe('Beispiel');
    expect(isEmptyValue({ url: '', description: '' })).toBe(true);
    expect(isEmptyValue([])).toBe(true);
  });
});

describe('Übersetzung der Formularinhalte', () => {
  it('ersetzt Texte mit vorhandener Übersetzung', () => {
    const def = createDefinition(['Title']);
    def.titles.new = 'Neuer Auftrag';
    def.baseLanguage = 'de';
    def.translations = { en: { 'title.new': 'New order', [`tab.${def.tabs[0].id}`]: 'General', 'field.Title.label': '' } };
    const localized = localizeDefinition(def, 'en');
    expect(localized.titles.new).toBe('New order');
    expect(localized.tabs[0].label).toBe('General');
    expect(localized.fields.Title.label).toBeUndefined();
    expect(localizeDefinition(def, 'de').titles.new).toBe('Neuer Auftrag');
  });
});

describe('URL-Vorbelegung', () => {
  it('liest fd_-Parameter unabhängig von Gross-/Kleinschreibung', () => {
    const params = readUrlParams('https://contoso.sharepoint.com/_layouts/15/SPListForm.aspx?PageType=8&FD_Title=Heizung%20Service&fd_Status=Offen');
    expect(prefillParams(params)).toEqual({ title: 'Heizung Service', status: 'Offen' });
  });
  it('wandelt einfache Werte um', () => {
    const f = (kind: ISpField['kind']): ISpField => field(kind);
    expect(parseSimpleValue(f('boolean'), 'ja').value).toBe(true);
    expect(parseSimpleValue(f('multichoice'), 'Offen;Erledigt').value).toEqual(['Offen', 'Erledigt']);
    expect(parseSimpleValue(f('choice'), 'Unbekannt').error).toBeDefined();
    expect(parseSimpleValue(f('date'), '2026-12-24').value).toBe('2026-12-24');
    expect(parseSimpleValue(f('datetime'), '2026-12-24 14:30').value).toBe('2026-12-24T14:30');
    expect(parseSimpleValue(f('url'), 'https://example.com|Beispiel').value).toEqual({ url: 'https://example.com', description: 'Beispiel' });
    expect(parseDateParam('today+1')).toBe(toIsoDate(addDays(new Date(), 1)));
  });
  it('baut Links auf Formularseite und Listenansicht', () => {
    const opts = { webUrl: 'https://contoso.sharepoint.com/sites/test', listId: 'abc', listUrl: '/sites/test/Lists/Orders', contentTypeId: '0x0100', values: { Title: 'A & B', Status: '' } };
    expect(buildFormLink({ ...opts, viaListPanel: true })).toBe('https://contoso.sharepoint.com/sites/test/Lists/Orders?fdOpen=new&fd_Title=A%20%26%20B');
    expect(buildFormLink({ ...opts, viaListPanel: false })).toContain('/_layouts/15/SPListForm.aspx?PageType=8&List=%7Babc%7D');
  });
});

describe('Skript-Quellen', () => {
  const origin = 'https://contoso.sharepoint.com';
  const csp = parseCsp("frame-ancestors 'self' teams.microsoft.com, script-src 'unsafe-eval' 'self' 'nonce-abc' https: * https://cdn.contoso.ch/libs/ https://cdn.jsdelivr.net/npm/dayjs@1.11.13/dayjs.min.js *.cdn.office.net; report-uri /x");
  const reason = (url: string): string => checkScriptSource(url, origin, csp).reason;

  it('erlaubt den eigenen Tenant und freigegebene Quellen', () => {
    expect(reason('/sites/a/SiteAssets/lib.js')).toBe('tenant');
    expect(reason('https://CONTOSO.sharepoint.com/sites/a/SiteAssets/lib.js')).toBe('tenant');
    expect(reason('https://cdn.contoso.ch/libs/a/b.js')).toBe('admin');
    expect(reason('https://cdn.jsdelivr.net/npm/dayjs@1.11.13/dayjs.min.js')).toBe('admin');
    expect(reason('https://res-1.cdn.office.net/x.js')).toBe('admin');
  });
  it('lehnt alles andere ab', () => {
    ['https://evil.example/x.js', 'https://cdn.contoso.ch/other/x.js', 'https://cdn.contoso.ch/libs/../x.js', 'https://cdn.jsdelivr.net/npm/other.js', 'https://cdn.office.net/x.js', 'https://evilcdn.office.net/x.js', 'https://contoso.sharepoint.com.evil.example/x.js', '//evil.example/x.js', '\\\\evil.example/x.js', 'https://cdn.contoso.ch:8443/libs/x.js', 'https://fabrikam.sharepoint.com/x.js'].forEach((u) => expect([u, reason(u)]).toEqual([u, 'untrusted']));
    expect(reason('http://cdn.contoso.ch/libs/x.js')).toBe('notHttps');
    expect(reason('data:text/javascript,alert(1)')).toBe('notHttps');
    expect(reason('https://contoso.sharepoint.com@evil.example/x.js')).toBe('invalid');
    expect(reason('/_layouts/15/download.aspx?SourceUrl=/x.js')).toBe('notScript');
    expect(reason(' ')).toBe('empty');
  });
  it('lehnt externe Quellen ab, wenn keine Richtlinie lesbar ist, und verlangt alle Richtlinien', () => {
    expect(parseCsp(null)).toEqual([]);
    expect(checkScriptSource('https://cdn.contoso.ch/libs/x.js', origin, []).ok).toBe(false);
    const two = parseCsp('script-src https://a.example, script-src https://b.example');
    expect(checkScriptSource('https://a.example/x.js', origin, two).ok).toBe(false);
    expect(listTrustedHosts(csp)).toEqual(['*.cdn.office.net', 'https://cdn.contoso.ch/libs/', 'https://cdn.jsdelivr.net/npm/dayjs@1.11.13/dayjs.min.js']);
  });
  it('erkennt nachgeladenen Code', () => {
    ["import('https://x/y.js')", 'eval("1")', '(0, eval)("1")', "new Function('x')", "document.createElement('script')"].forEach((c) => expect(findForbiddenCode(c)).not.toBe(''));
    expect(findForbiddenCode("form.onReady(function () { form.field('Title').value = 'Evaluation'; });")).toBe('');
    const s = createFieldSettings();
    s.defaultValue = { mode: 'formula', formula: "eval('1')" };
    expect(computeDefault(field('text'), s, {}, undefined).error).toContain('eval');
  });
});

describe('Weitere Formulare', () => {
  const variant = (key: string, patch: Partial<IFormVariant> = {}): IFormVariant => ({ id: key, key, name: key, modes: ['new'], audience: [], definition: createDefinition([]), ...patch });
  const hr = { type: 'sharepoint' as const, id: '7', title: 'HR' };
  const it7 = { type: 'entra' as const, id: 'ABC', title: 'IT' };
  const root: IFormDefinition = { ...createDefinition(['Title']), variants: [variant('link'), variant('hr', { audience: [hr] }), variant('it', { audience: [it7] })] };
  const as = (...keys: string[]): ((g: typeof hr | typeof it7) => boolean) => (g: typeof hr | typeof it7): boolean => keys.indexOf(audienceKey(g)) >= 0;
  const pick = (mode: 'new' | 'edit', params: Record<string, string>, ...keys: string[]): string => {
    const r = resolveForm(root, mode, params, as(...keys));
    return `${r.variant ? r.variant.key : 'standard'}${r.notice ? '!' : ''}`;
  };

  it('wählt nach Parameter, Zielgruppe und Reihenfolge', () => {
    expect(pick('new', {})).toBe('standard');
    expect(pick('new', { fdform: 'LINK' })).toBe('link');
    expect(pick('new', {}, 'sharepoint:7', 'entra:abc')).toBe('hr');
    expect(pick('new', { fdForm: 'it' }, 'sharepoint:7', 'entra:abc')).toBe('it');
    expect(pick('new', { fdForm: 'it' })).toBe('standard!');
    expect(pick('new', { fdForm: 'gibtsnicht' }, 'sharepoint:7')).toBe('hr!');
    expect(pick('edit', { fdForm: 'hr' }, 'sharepoint:7')).toBe('standard');
  });
  it('prüft Schlüssel und behält Formulare beim Normalisieren', () => {
    expect(validateVariants(root.variants || [])).toBe('');
    expect(validateVariants([variant('a'), variant('A')])).toContain('mehrfach');
    expect(validateVariants([variant('a b')])).toContain('Schlüssel');
    expect(suggestKey('Störung Büro', ['stoerung-buero'])).toBe('stoerung-buero-2');
    const n = normalizeDefinition(JSON.parse(JSON.stringify(root)));
    expect((n.variants || []).map((v) => v.key)).toEqual(['link', 'hr', 'it']);
    expect(normalizeDefinition(createDefinition(['Title'])).variants).toEqual([]);
  });
  it('setzt den Schlüssel in den Link', () => {
    const opts = { webUrl: 'https://contoso.sharepoint.com/sites/test', listId: 'abc', listUrl: '/sites/test/Lists/Orders', contentTypeId: '0x0100', values: { Title: 'A' }, formKey: 'hr' };
    expect(buildFormLink({ ...opts, viaListPanel: true })).toContain('?fdOpen=new&fdForm=hr&fd_Title=A');
    expect(buildFormLink({ ...opts, viaListPanel: false })).toContain('&fdForm=hr&fd_Title=A');
  });
});

describe('Schutz des Definitionsordners', () => {
  const role = (Id: number, RoleTypeKind: number, Low: number): { Id: number; RoleTypeKind: number; BasePermissions: { Low: string } } => ({ Id, RoleTypeKind, BasePermissions: { Low: String(Low) } });
  const full = role(1, 5, 4294967295);
  const edit = role(6, 6, 1011030767);
  const contribute = role(3, 3, 1011028719);
  const read = role(2, 2, 138612833);
  const limited = role(5, 1, 134287360);

  it('ersetzt Schreibrollen durch Lesen und lässt Besitzer unverändert', () => {
    const plan = planFolderPermissions(
      [
        { PrincipalId: 3, RoleDefinitionBindings: [full] },
        { PrincipalId: 5, RoleDefinitionBindings: [edit, limited] },
        { PrincipalId: 4, RoleDefinitionBindings: [read] },
        { PrincipalId: 9, RoleDefinitionBindings: [read, contribute] }
      ],
      2
    );
    expect(plan).toEqual({ add: [5], remove: [{ principalId: 5, roleId: 6 }, { principalId: 9, roleId: 3 }] });
    expect(planFolderPermissions([{ PrincipalId: 5, RoleDefinitionBindings: [read, limited] }], 2).remove).toEqual([]);
    expect(canManagePermissions('4294967295')).toBe(true);
    expect(canManagePermissions('1011030767')).toBe(false);
  });
  it('akzeptiert Definitionen nur aus dem geschützten Ordner', () => {
    const ok = (p: string): boolean => isDefinitionPath(p, '/sites/a', 'FormDesigner');
    expect(ok('/sites/a/SiteAssets/FormDesigner/L_0x01.json')).toBe(true);
    ['/sites/a/SiteAssets/x.json', '/sites/b/SiteAssets/FormDesigner/x.json', '/sites/a/SiteAssets/FormDesigner/../x.json', '/sites/a/SiteAssets/FormDesigner/%2e%2e/x.json', '/sites/a/SiteAssets/FormDesigner/x.js', 'https://evil.example/x.json'].forEach((p) => expect([p, ok(p)]).toEqual([p, false]));
    expect(isDefinitionPath('/SiteAssets/FormDesigner/x.json', '/', 'FormDesigner')).toBe(true);
  });
});

describe('Feiertage', () => {
  it('berechnet Ostern und bewegliche Feiertage', () => {
    expect([2024, 2025, 2026, 2027, 2038].map((y) => toIsoDate(easterSunday(y)))).toEqual(['2024-03-31', '2025-04-20', '2026-04-05', '2027-03-28', '2038-04-25']);
    expect(isHoliday('2026-05-14', { days: ['ascension'], custom: [] })).toBe(true);
    expect(isHoliday('2026-06-04', { days: ['corpusChristi'], custom: [] })).toBe(true);
    expect(isHoliday('2026-05-14', { days: ['whitMonday'], custom: [] })).toBe(false);
  });
  it('überspringt Feiertage bei Werktagen', () => {
    const options = workdayOptions({ days: ['goodFriday', 'easterMonday'], custom: ['2026-04-08', '12-24'] });
    // Gründonnerstag + 1 Werktag: Karfreitag, Wochenende und Ostermontag fallen weg.
    expect(toIsoDate(addWorkdays('2026-04-02', 1, options))).toBe('2026-04-07');
    expect(toIsoDate(addWorkdays('2026-04-02', 2, options))).toBe('2026-04-09');
    expect(toIsoDate(addWorkdays('2026-04-07', -1, options))).toBe('2026-04-02');
    expect(toIsoDate(addWorkdays('2027-12-23', 1, options))).toBe('2027-12-27');
    const s = createFieldSettings();
    s.defaultValue = { mode: 'formula', formula: "addWorkdays('2026-04-02', 1)" };
    expect(computeDefault(field('date'), s, {}, undefined, options).value).toBe('2026-04-07');
  });
  it('liest eigene freie Tage', () => {
    expect(parseCustomDays('2026-12-31\n12-24, 02-29; 2026-02-30 x')).toEqual({ days: ['2026-12-31', '12-24', '02-29'], invalid: ['2026-02-30 x'] });
  });
});

describe('Zeitzone der Website', () => {
  const reply = (status: number, value?: string): any => ({ ok: status < 300, status, json: async () => ({ value }) });
  it('rechnet über SharePoint um und speichert Ergebnisse zwischen', async () => {
    const calls: string[] = [];
    const time = new SiteTime(async (p) => {
      calls.push(decodeURIComponent(p));
      return p.indexOf('utctolocaltime') > 0 ? reply(200, '2026-12-29T14:30:00') : reply(200, '2026-12-29T13:30:00Z');
    });
    expect(await time.toSite('2026-12-29T13:30:00Z')).toBe('2026-12-29T14:30');
    expect(await time.toSite('2026-12-29T13:30:00Z')).toBe('2026-12-29T14:30');
    expect(await time.toUtc('2026-12-29T14:30')).toBe('2026-12-29T13:30:00Z');
    expect(calls).toHaveLength(2);
    expect(calls[1]).toContain("localtimetoutc('2026-12-29T14:30:00')");
  });
  it('weicht nur bei fehlender Unterstützung auf den Browser aus', async () => {
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const missing = new SiteTime(async () => reply(404));
    expect(await missing.toUtc(await missing.toSite('2026-12-29T13:30:00Z'))).toBe('2026-12-29T13:30:00.000Z');
    warn.mockRestore();
    await expect(new SiteTime(async () => reply(503)).toUtc('2026-12-29T14:30')).rejects.toThrow('503');
  });
});

describe('Anlagen und Sprachen', () => {
  afterEach(() => setCulture('de-CH'));
  it('behandelt gelöschte Anlagen als leer', () => {
    expect(isEmptyValue([{ name: 'a.pdf', url: '/a.pdf', deleted: true }])).toBe(true);
    expect(isEmptyValue([{ name: 'a.pdf', url: '/a.pdf' }])).toBe(false);
    expect(valueToText([{ name: 'a.pdf' }, { name: 'b.pdf', url: '/b', deleted: true }])).toBe('a.pdf');
  });
  it('wählt die Sprache nach der Kultur der Seite', () => {
    const save = (culture: string): string => {
      setCulture(culture);
      return t('Speichern');
    };
    expect(['de-CH', 'fr-CH', 'it-CH', 'en-US', 'es-ES'].map(save)).toEqual(['Speichern', 'Enregistrer', 'Salva', 'Save', 'Save']);
    setCulture('fr-CH');
    expect(datePlaceholder()).toBe('JJ.MM.AAAA');
    expect(createDefinition(['Title']).baseLanguage).toBe('fr');
    setCulture('it-IT');
    expect(datePlaceholder()).toBe('GG/MM/AAAA');
  });
});
