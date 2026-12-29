/**
 * Schutz des Definitionsordners: Nur wer Berechtigungen verwalten darf (Besitzer), behält Schreibrechte.
 * Formular-Skripte laufen mit den Rechten der Person, die das Formular öffnet; wer Definitionen ändern
 * darf, könnte sonst Code in deren Namen ausführen.
 */

/** Untere 32 Bit von SPBasePermissions. */
const WRITE = 0x2 | 0x4 | 0x8 | 0x10 | 0x800; // Hinzufügen, Bearbeiten, Löschen, Genehmigen, Listen verwalten
const MANAGE_PERMISSIONS = 0x2000000;

export interface IRoleDefinition {
  Id: number;
  RoleTypeKind: number;
  BasePermissions: { Low: string | number };
}

export interface IRoleAssignment {
  PrincipalId: number;
  RoleDefinitionBindings: IRoleDefinition[];
}

export interface IPermissionPlan {
  /** Principals, die Lesen erhalten. */
  add: number[];
  /** Zu entfernende Schreibrollen. */
  remove: Array<{ principalId: number; roleId: number }>;
}

export function canManagePermissions(low: string | number): boolean {
  return (Number(low) & MANAGE_PERMISSIONS) !== 0;
}

function isWriteRole(r: IRoleDefinition): boolean {
  return !canManagePermissions(r.BasePermissions.Low) && (Number(r.BasePermissions.Low) & WRITE) !== 0;
}

/** Ermittelt, welche Rollen ersetzt werden müssen. Leerer Plan = Ordner ist geschützt. */
export function planFolderPermissions(assignments: IRoleAssignment[], readRoleId: number): IPermissionPlan {
  const plan: IPermissionPlan = { add: [], remove: [] };
  assignments.forEach((a) => {
    const write = a.RoleDefinitionBindings.filter(isWriteRole);
    if (!write.length) {
      return;
    }
    if (!a.RoleDefinitionBindings.some((r) => r.Id === readRoleId)) {
      plan.add.push(a.PrincipalId);
    }
    write.forEach((r) => plan.remove.push({ principalId: a.PrincipalId, roleId: r.Id }));
  });
  return plan;
}

/** Nur JSON-Dateien direkt im geschützten Ordner der eigenen Website gelten als Definition. */
export function isDefinitionPath(path: string, webServerRelativeUrl: string, folderName: string): boolean {
  const base = `${webServerRelativeUrl.replace(/\/$/, '')}/SiteAssets/${folderName}/`.toLowerCase();
  const value = path.toLowerCase();
  return value.indexOf(base) === 0 && /^[^/\\%]+\.json$/.test(value.slice(base.length));
}
