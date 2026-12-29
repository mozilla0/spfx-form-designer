/**
 * Richtlinie für externe Skript-Quellen.
 * Erlaubt sind nur Dateien aus dem eigenen Tenant (gleiche Domain wie die Seite) und Quellen, die im
 * SharePoint Admin Center unter «Erweitert › Skriptquellen» freigegeben sind. SharePoint liefert diese
 * Liste in der Content Security Policy jeder modernen Seite mit; dafür sind keine Adminrechte nötig.
 */
import { t } from './i18n';

/** Externe Skript-Datei, die vor dem Formular-Skript geladen wird. */
export interface IScriptSource {
  url: string;
  /** Globaler Name der Bibliothek (UMD), im Skript als form.libs.<Name> verfügbar. */
  globalName?: string;
}

/** Je CSP-Richtlinie eine Liste von Quellen. Eine URL muss alle Richtlinien erfüllen. */
export type TrustedPolicies = string[][];

export type ScriptSourceReason = 'tenant' | 'admin' | 'empty' | 'invalid' | 'notHttps' | 'notScript' | 'untrusted';

export interface IScriptSourceCheck {
  ok: boolean;
  /** Normalisierte, absolute URL. */
  url: string;
  reason: ScriptSourceReason;
}

/** Liest die script-src-Quellen aus dem Wert eines CSP-Headers (mehrere Richtlinien durch Komma getrennt). */
export function parseCsp(header: string | null | undefined): TrustedPolicies {
  const out: TrustedPolicies = [];
  (header || '').split(',').forEach((policy) => {
    const directives: Record<string, string[]> = {};
    policy.split(';').forEach((d) => {
      const [name, ...values] = d.trim().split(/\s+/);
      const key = name.toLowerCase();
      if (key && !directives[key]) {
        directives[key] = values;
      }
    });
    const list = directives['script-src-elem'] || directives['script-src'] || directives['default-src'];
    if (list) {
      out.push(list);
    }
  });
  return out;
}

const HOST_SOURCE = /^(?:(https?):\/\/)?(\*\.)?([a-z0-9][a-z0-9.-]*)(?::(\d+))?(\/[^?#]*)?$/i;

function safeDecode(value: string): string {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}

/**
 * Prüft eine URL gegen einen CSP-Eintrag. Schlüsselwörter ('self', 'unsafe-eval' …), «*» und reine
 * Schemas (https:) gelten bewusst nicht als Freigabe einer Quelle.
 */
export function matchesSource(url: URL, expression: string): boolean {
  const m = HOST_SOURCE.exec(expression);
  if (!m) {
    return false;
  }
  const [, scheme, wildcard, hostPart, port, path] = m;
  // http-Einträge gelten gemäss CSP auch für https; http-URLs selbst sind nie erlaubt.
  if (url.protocol !== 'https:' || (scheme && !/^https?$/i.test(scheme))) {
    return false;
  }
  const host = hostPart.toLowerCase();
  const actual = url.hostname.toLowerCase();
  if (wildcard ? actual.slice(-(host.length + 1)) !== `.${host}` : actual !== host) {
    return false;
  }
  if ((url.port || '443') !== (port || '443')) {
    return false;
  }
  if (!path || path === '/') {
    return true;
  }
  const wanted = safeDecode(path);
  const given = safeDecode(url.pathname);
  return wanted.charAt(wanted.length - 1) === '/' ? given.indexOf(wanted) === 0 : given === wanted;
}

/** Prüft eine Skript-Quelle. «origin» ist die Domain der SharePoint-Seite, z. B. https://contoso.sharepoint.com */
export function checkScriptSource(raw: string, origin: string, trusted: TrustedPolicies): IScriptSourceCheck {
  const text = (raw || '').trim();
  if (!text) {
    return { ok: false, url: '', reason: 'empty' };
  }
  let url: URL;
  try {
    url = new URL(text, `${origin}/`);
  } catch {
    return { ok: false, url: text, reason: 'invalid' };
  }
  if (url.username || url.password) {
    return { ok: false, url: text, reason: 'invalid' };
  }
  if (url.protocol !== 'https:') {
    return { ok: false, url: url.href, reason: 'notHttps' };
  }
  if (url.origin === new URL(origin).origin) {
    // Nur echte Skript-Dateien, keine Seiten oder Weiterleitungen aus dem Tenant.
    return /\.m?js$/i.test(url.pathname) ? { ok: true, url: url.href, reason: 'tenant' } : { ok: false, url: url.href, reason: 'notScript' };
  }
  const ok = trusted.length > 0 && trusted.every((policy) => policy.some((s) => matchesSource(url, s)));
  return { ok, url: url.href, reason: ok ? 'admin' : 'untrusted' };
}

export function describeCheck(check: IScriptSourceCheck): string {
  switch (check.reason) {
    case 'tenant':
      return t('Erlaubt: Datei aus dem eigenen Tenant');
    case 'admin':
      return t('Erlaubt: in den vertrauenswürdigen Skriptquellen freigegeben');
    case 'empty':
      return t('Bitte eine URL angeben.');
    case 'invalid':
      return t('Abgelehnt: ungültige URL');
    case 'notHttps':
      return t('Abgelehnt: nur https ist erlaubt');
    case 'notScript':
      return t('Abgelehnt: aus dem eigenen Tenant sind nur .js-Dateien erlaubt');
    default:
      return t('Abgelehnt: ausserhalb des Tenants und nicht im SharePoint Admin Center freigegeben');
  }
}

/** Hosts aus der Richtlinie zur Anzeige im Designer, ohne Schlüsselwörter und Nonces. */
export function listTrustedHosts(trusted: TrustedPolicies): string[] {
  const seen: Record<string, boolean> = {};
  trusted.forEach((p) =>
    p.forEach((s) => {
      if (HOST_SOURCE.test(s)) {
        seen[s] = true;
      }
    })
  );
  return Object.keys(seen).sort();
}

const FORBIDDEN: Array<{ pattern: RegExp; label: string }> = [
  { pattern: /\bimport\s*\(/, label: 'import()' },
  { pattern: /\bimportScripts\b/, label: 'importScripts' },
  { pattern: /\beval\b\s*[()]/, label: 'eval' },
  { pattern: /\bFunction\s*\(/, label: 'new Function' },
  { pattern: /createElement(?:NS)?\s*\([^)]*script/i, label: "createElement('script')" },
  { pattern: /<\s*script/i, label: '<script>' },
  { pattern: /\bdocument\s*\.\s*write/, label: 'document.write' },
  { pattern: /\b(?:SPComponentLoader|SystemJS|requirejs)\b/, label: 'SPComponentLoader / SystemJS / requirejs' }
];

/**
 * Findet Konstrukte, mit denen ein Skript die Quellenprüfung umgehen und Code nachladen würde.
 * Leitplanke gegen Versehen, keine Sandbox: Verschleierter Code wird nicht erkannt.
 */
export function findForbiddenCode(code: string | undefined): string {
  const hits = FORBIDDEN.filter((f) => f.pattern.test(code || '')).map((f) => f.label);
  return hits.join(', ');
}
