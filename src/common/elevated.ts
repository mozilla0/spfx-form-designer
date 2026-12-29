import { AadHttpClient, AadHttpClientFactory, HttpClientResponse } from '@microsoft/sp-http';
import { SpService } from './spService';
import { t } from './i18n';

/** Tenant-Eigenschaft (Storage Entity) mit der Adresse der API; nur Administratoren können sie setzen. */
const CONFIG_KEY = 'FormDesignerApi';

interface IElevatedConfig {
  /** Basisadresse der Azure Function, z. B. https://func-formdesigner.azurewebsites.net */
  url: string;
  /** App-ID-URI der App-Registrierung, z. B. api://<Client-ID> */
  resource: string;
}

export type ElevatedCreate = (target: string, fields: Record<string, unknown>) => Promise<{ id: string }>;

/**
 * Erstellt Elemente in Listen, auf die die angemeldete Person keine Rechte hat.
 * Geschrieben wird durch die Azure Function im Ordner «api»; sie entscheidet anhand ihrer eigenen
 * Freigabeliste, welche Ziele, Spalten und Personen erlaubt sind.
 */
export function createElevatedClient(sp: SpService, aad: AadHttpClientFactory): ElevatedCreate {
  let config: Promise<IElevatedConfig> | undefined;

  const readConfig = async (): Promise<IElevatedConfig> => {
    const r = await sp.get(`/_api/web/GetStorageEntity('${CONFIG_KEY}')`);
    if (!r || !r.Value) {
      throw new Error(t('Die API für Einträge mit erhöhten Rechten ist im Tenant nicht eingerichtet (Tenant-Eigenschaft {0}).', CONFIG_KEY));
    }
    const parsed = JSON.parse(r.Value) as IElevatedConfig;
    if (!parsed.resource || new URL(parsed.url).protocol !== 'https:') {
      throw new Error(t('Die Tenant-Eigenschaft {0} ist ungültig.', CONFIG_KEY));
    }
    return parsed;
  };

  return async (target, fields) => {
    if (!config) {
      config = readConfig();
      config.catch(() => {
        config = undefined;
      });
    }
    const { url, resource } = await config;
    const client = await aad.getClient(resource);
    const res: HttpClientResponse = await client.post(`${url.replace(/\/$/, '')}/api/items`, AadHttpClient.configurations.v1, {
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ target, fields })
    });
    const body = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(body.error || `HTTP ${res.status}`);
    }
    return { id: String(body.id) };
  };
}
