import { SPComponentLoader } from '@microsoft/sp-loader';
import { t } from './i18n';
import { checkScriptSource, describeCheck, IScriptSource, parseCsp, TrustedPolicies } from './scriptPolicy';

let trustedCache: Promise<TrustedPolicies> | undefined;

async function readPolicies(): Promise<TrustedPolicies> {
  const page = new URL(window.location.href);
  page.hash = '';
  const res = await fetch(page.href, { credentials: 'same-origin', cache: 'no-store' });
  if (!res.ok) {
    throw new Error(`HTTP ${res.status}`);
  }
  // Durchgesetzte Richtlinien haben Vorrang; im Berichtsmodus steht die Liste im Report-Only-Header.
  const enforced = parseCsp(res.headers.get('Content-Security-Policy'));
  return enforced.length ? enforced : parseCsp(res.headers.get('Content-Security-Policy-Report-Only'));
}

/**
 * Vertrauenswürdige Skriptquellen des Tenants aus der Content Security Policy der aktuellen Seite.
 * Ein Fehler wird nicht zwischengespeichert, damit ein neuer Versuch möglich ist.
 */
export function getTrustedPolicies(refresh: boolean = false): Promise<TrustedPolicies> {
  if (!trustedCache || refresh) {
    const current = readPolicies();
    trustedCache = current;
    current.catch(() => {
      if (trustedCache === current) {
        trustedCache = undefined;
      }
    });
  }
  return trustedCache;
}

/** Prüft alle Quellen; die Liste des Tenants wird nur bei Quellen ausserhalb des Tenants gelesen. */
export async function verifyScriptSources(sources: IScriptSource[]): Promise<string[]> {
  const origin = window.location.origin;
  let trusted: TrustedPolicies = [];
  if (sources.some((s) => checkScriptSource(s.url, origin, []).reason === 'untrusted')) {
    // Ist die Liste nicht lesbar, bleibt sie leer: Externe Quellen werden dann abgelehnt.
    trusted = await getTrustedPolicies().catch(() => []);
  }
  return sources.map((s) => {
    const check = checkScriptSource(s.url, origin, trusted);
    if (!check.ok) {
      throw new Error(t('Skript-Quelle «{0}»: {1}', s.url, describeCheck(check)));
    }
    return check.url;
  });
}

/** Prüft und lädt die Skript-Quellen der Reihe nach. Wirft, sobald eine Quelle nicht erlaubt ist. */
export async function loadScriptSources(sources: IScriptSource[] | undefined): Promise<Record<string, unknown>> {
  const libs: Record<string, unknown> = {};
  const list = sources || [];
  if (!list.length) {
    return libs;
  }
  // Zuerst alle prüfen, erst danach laden.
  const urls = await verifyScriptSources(list);
  for (let i = 0; i < list.length; i++) {
    const name = (list[i].globalName || '').trim();
    try {
      const lib = await SPComponentLoader.loadScript<unknown>(urls[i], name ? { globalExportsName: name } : undefined);
      if (name) {
        libs[name] = lib || (window as unknown as Record<string, unknown>)[name];
      }
    } catch (e) {
      throw new Error(t('Skript-Quelle «{0}» konnte nicht geladen werden: {1}', list[i].url, (e as Error).message));
    }
  }
  return libs;
}
