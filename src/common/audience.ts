import { MSGraphClientFactory } from '@microsoft/sp-http';
import { IAudienceGroup } from './model';
import { SpService } from './spService';
import { audienceKey, MembershipCheck } from './variants';

/** checkMemberGroups erlaubt höchstens 20 Gruppen je Aufruf. */
const GRAPH_BATCH = 20;

/**
 * Ermittelt, zu welchen Zielgruppen die angemeldete Person gehört.
 * Kann eine Mitgliedschaft nicht geprüft werden, gilt sie als nicht vorhanden (Standardformular).
 */
export async function loadMembership(groups: IAudienceGroup[], sp: SpService, graph: MSGraphClientFactory): Promise<MembershipCheck> {
  const member: Record<string, boolean> = {};
  const spGroups = groups.filter((g) => g.type === 'sharepoint');
  const entra = groups.filter((g) => g.type === 'entra');

  const loadSp = async (): Promise<void> => {
    const ids = await sp.getCurrentUserGroupIds();
    spGroups.forEach((g) => {
      member[audienceKey(g)] = ids.indexOf(g.id) >= 0;
    });
  };
  const loadEntra = async (): Promise<void> => {
    const client = await graph.getClient('3');
    for (let i = 0; i < entra.length; i += GRAPH_BATCH) {
      const groupIds = entra.slice(i, i + GRAPH_BATCH).map((g) => g.id);
      const r = await client.api('/me/checkMemberGroups').post({ groupIds });
      ((r && r.value) || []).forEach((id: string) => {
        member[audienceKey({ type: 'entra', id, title: '' })] = true;
      });
    }
  };
  const warn = (e: Error): void => console.warn(`[Form Designer] Zielgruppen konnten nicht geprüft werden: ${e.message}`);
  await Promise.all([spGroups.length ? loadSp().catch(warn) : undefined, entra.length ? loadEntra().catch(warn) : undefined]);
  return (g) => member[audienceKey(g)] === true;
}
