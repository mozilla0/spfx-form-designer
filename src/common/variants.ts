/**
 * Weitere Formulare desselben Inhaltstyps und die Auswahl des passenden Formulars
 * per URL-Parameter (fdForm=<Schlüssel>) oder Zielgruppe.
 */
import { FormMode, IAudienceGroup, IFormDefinition, IFormVariant } from './model';
import { t } from './i18n';

export const FORM_PARAM: string = 'fdForm';

/** Prüft, ob die angemeldete Person zur Gruppe gehört. */
export type MembershipCheck = (group: IAudienceGroup) => boolean;

export interface IResolvedForm {
  definition: IFormDefinition;
  variant?: IFormVariant;
  /** Hinweis, wenn das angeforderte Formular nicht verwendet werden konnte. */
  notice?: string;
}

export function audienceKey(g: IAudienceGroup): string {
  return `${g.type}:${g.id.toLowerCase()}`;
}

/** Alle Zielgruppen einer Definition ohne Doppelte. */
export function audiencesOf(definitions: IFormDefinition[]): IAudienceGroup[] {
  const map: Record<string, IAudienceGroup> = {};
  definitions.forEach((d) =>
    (d.variants || []).forEach((v) =>
      v.audience.forEach((g) => {
        map[audienceKey(g)] = g;
      })
    )
  );
  return Object.keys(map).map((k) => map[k]);
}

export function requestedFormKey(params: Record<string, string> | undefined): string {
  const name = Object.keys(params || {}).filter((k) => k.toLowerCase() === FORM_PARAM.toLowerCase())[0];
  return name ? (params as Record<string, string>)[name].trim() : '';
}

/**
 * Reihenfolge: 1. fdForm-Parameter (sofern Formulartyp und Zielgruppe passen),
 * 2. erstes Formular mit passender Zielgruppe, 3. Standardformular.
 */
export function resolveForm(root: IFormDefinition, mode: FormMode, params: Record<string, string> | undefined, isMember: MembershipCheck): IResolvedForm {
  const variants = root.variants || [];
  const allowed = (v: IFormVariant): boolean => !v.audience.length || v.audience.some(isMember);
  const fits = (v: IFormVariant): boolean => v.modes.indexOf(mode) >= 0;
  const wanted = requestedFormKey(params);
  let notice: string | undefined;

  if (wanted) {
    const hit = variants.filter((v) => v.key.toLowerCase() === wanted.toLowerCase())[0];
    if (hit && fits(hit) && allowed(hit)) {
      return { definition: hit.definition, variant: hit };
    }
    if (!hit) {
      notice = t('Das Formular «{0}» gibt es nicht. Es wird das passende Formular angezeigt.', wanted);
    } else if (fits(hit)) {
      notice = t('Das Formular «{0}» ist nicht für dich freigegeben. Es wird das passende Formular angezeigt.', hit.name);
    }
  }
  const auto = variants.filter((v) => v.audience.length > 0 && fits(v) && allowed(v))[0];
  return auto ? { definition: auto.definition, variant: auto, notice } : { definition: root, notice };
}

/** Prüft Namen und Schlüssel. Liefert eine Fehlermeldung oder einen leeren Text. */
export function validateVariants(variants: IFormVariant[]): string {
  const seen: Record<string, boolean> = {};
  for (const v of variants) {
    if (!v.name.trim()) {
      return t('Jedes Formular braucht einen Namen.');
    }
    if (!/^[A-Za-z0-9_-]+$/.test(v.key)) {
      return t('Formular «{0}»: Der Schlüssel darf nur Buchstaben, Ziffern, - und _ enthalten.', v.name);
    }
    if (seen[v.key.toLowerCase()]) {
      return t('Der Schlüssel «{0}» ist mehrfach vergeben.', v.key);
    }
    if (!v.modes.length) {
      return t('Formular «{0}»: Mindestens einen Formulartyp auswählen.', v.name);
    }
    seen[v.key.toLowerCase()] = true;
  }
  return '';
}

/** Schlüssel aus dem Namen, eindeutig innerhalb der bestehenden Formulare. */
export function suggestKey(name: string, taken: string[]): string {
  const base =
    name
      .toLowerCase()
      .replace(/ä/g, 'ae')
      .replace(/ö/g, 'oe')
      .replace(/ü/g, 'ue')
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-+|-+$/g, '') || 'formular';
  const used = taken.map((x) => x.toLowerCase());
  let key = base;
  for (let i = 2; used.indexOf(key) >= 0; i++) {
    key = `${base}-${i}`;
  }
  return key;
}
