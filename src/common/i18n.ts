import { en } from './i18n.en';
import { fr } from './i18n.fr';
import { it } from './i18n.it';

/**
 * Übersetzung der Oberfläche. Die deutschen Texte sind zugleich die Schlüssel;
 * i18n.en.ts, i18n.fr.ts und i18n.it.ts enthalten die Übersetzungen. Platzhalter: {0}, {1}, …
 */

export type Language = 'de' | 'en' | 'fr' | 'it';

export const LANGUAGES: Language[] = ['de', 'fr', 'it', 'en'];

const TEXTS: Record<Exclude<Language, 'de'>, Record<string, string>> = { en, fr, it };

let language: Language = 'de';
let culture: string = 'de-CH';

/** Setzt Sprache und Kultur anhand der Seiten-Kultur, z. B. «de-CH» oder «en-US». */
export function setCulture(cultureName: string | undefined): void {
  culture = cultureName || 'de-CH';
  const prefix = culture.slice(0, 2).toLowerCase() as Language;
  language = LANGUAGES.indexOf(prefix) >= 0 ? prefix : 'en';
}

export function getLanguage(): Language {
  return language;
}

export function getCulture(): string {
  return culture;
}

export function languageName(lang: Language): string {
  const names: Record<Language, string> = { de: t('Deutsch'), en: t('Englisch'), fr: t('Französisch'), it: t('Italienisch') };
  return names[lang];
}

export function t(key: string, ...args: Array<string | number>): string {
  const text = language === 'de' ? key : TEXTS[language][key] || en[key] || key;
  return args.length ? text.replace(/\{(\d+)\}/g, (m, i: string) => (args[Number(i)] !== undefined ? String(args[Number(i)]) : m)) : text;
}
