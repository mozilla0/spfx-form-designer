import { SPHttpClientResponse } from '@microsoft/sp-http';

type Post = (path: string) => Promise<SPHttpClientResponse>;

function pad(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

/** Ortszeit des Browsers als JJJJ-MM-TTTHH:mm. */
function browserLocal(utc: string): string {
  const d = new Date(utc);
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

/**
 * Rechnet Datumswerte zwischen UTC und der Zeitzone der Website um.
 * SharePoint rechnet selbst (inkl. Sommerzeit); Ergebnisse werden zwischengespeichert.
 * Unterstützt die Website den Aufruf nicht, gilt für Lesen und Schreiben einheitlich die Browser-Zeitzone.
 */
export class SiteTime {
  private readonly cache: Record<string, string> = {};
  private supported: boolean | undefined;

  constructor(private readonly post: Post) {}

  /** UTC (ISO) → Ortszeit der Website als JJJJ-MM-TTTHH:mm. */
  public async toSite(utc: string): Promise<string> {
    const iso = new Date(utc).toISOString();
    const r = await this.convert('utctolocaltime', iso);
    return r === undefined ? browserLocal(iso) : r.slice(0, 16);
  }

  /** Ortszeit der Website (JJJJ-MM-TTTHH:mm) → UTC (ISO). */
  public async toUtc(local: string): Promise<string> {
    const r = await this.convert('localtimetoutc', `${local}:00`);
    return r === undefined ? new Date(`${local}:00`).toISOString() : `${r.slice(0, 19)}Z`;
  }

  private async convert(method: string, value: string): Promise<string | undefined> {
    if (this.supported === false) {
      return undefined;
    }
    const key = `${method}|${value}`;
    if (this.cache[key]) {
      return this.cache[key];
    }
    const res = await this.post(`/_api/web/regionalsettings/timezone/${method}('${encodeURIComponent(value)}')`);
    if (!res.ok) {
      if (this.supported === undefined && (res.status === 400 || res.status === 404)) {
        this.supported = false;
        console.warn('[Form Designer] Site time zone is not available, using the browser time zone.');
        return undefined;
      }
      throw new Error(`HTTP ${res.status} (${method})`);
    }
    const body = await res.json();
    const result = String(body.value || body.UTCToLocalTime || body.LocalTimeToUTC || '');
    if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/.test(result)) {
      throw new Error(`Unexpected response (${method})`);
    }
    this.supported = true;
    this.cache[key] = result;
    return result;
  }
}
