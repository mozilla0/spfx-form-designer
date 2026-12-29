import { addDays, IWorkdayOptions, toIsoDate } from './dateUtils';
import { t } from './i18n';

/** Feiertage, die im Designer einzeln gewählt werden. Bewegliche hängen an Ostern. */
export type HolidayKey =
  | 'newYear' | 'berchtold' | 'epiphany' | 'joseph' | 'goodFriday' | 'easterMonday' | 'labourDay' | 'ascension' | 'whitMonday' | 'corpusChristi'
  | 'nationalDayCH' | 'assumption' | 'allSaints' | 'immaculateConception' | 'christmas' | 'stStephen';

export interface IHolidaySettings {
  days: HolidayKey[];
  /** Weitere freie Tage: JJJJ-MM-TT (einmalig) oder MM-TT (jedes Jahr). */
  custom: string[];
}

/** Fester Tag als MM-TT oder Abstand zum Ostersonntag in Tagen. */
const RULES: Record<HolidayKey, string | number> = {
  newYear: '01-01',
  berchtold: '01-02',
  epiphany: '01-06',
  joseph: '03-19',
  goodFriday: -2,
  easterMonday: 1,
  labourDay: '05-01',
  ascension: 39,
  whitMonday: 50,
  corpusChristi: 60,
  nationalDayCH: '08-01',
  assumption: '08-15',
  allSaints: '11-01',
  immaculateConception: '12-08',
  christmas: '12-25',
  stStephen: '12-26'
};

export function holidayOptions(): Array<{ key: HolidayKey; text: string }> {
  return [
    { key: 'newYear', text: t('Neujahr') },
    { key: 'berchtold', text: t('Berchtoldstag (2. Januar)') },
    { key: 'epiphany', text: t('Heilige Drei Könige') },
    { key: 'joseph', text: t('Josefstag') },
    { key: 'goodFriday', text: t('Karfreitag') },
    { key: 'easterMonday', text: t('Ostermontag') },
    { key: 'labourDay', text: t('Tag der Arbeit') },
    { key: 'ascension', text: t('Auffahrt') },
    { key: 'whitMonday', text: t('Pfingstmontag') },
    { key: 'corpusChristi', text: t('Fronleichnam') },
    { key: 'nationalDayCH', text: t('Bundesfeier (1. August)') },
    { key: 'assumption', text: t('Mariä Himmelfahrt') },
    { key: 'allSaints', text: t('Allerheiligen') },
    { key: 'immaculateConception', text: t('Mariä Empfängnis') },
    { key: 'christmas', text: t('Weihnachten') },
    { key: 'stStephen', text: t('Stephanstag') }
  ];
}

/** Ostersonntag nach dem gregorianischen Kalender (Meeus/Jones/Butcher). */
export function easterSunday(year: number): Date {
  const a = year % 19;
  const b = Math.floor(year / 100);
  const c = year % 100;
  const d = Math.floor(b / 4);
  const e = b % 4;
  const g = Math.floor((8 * b + 13) / 25);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4);
  const k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31);
  const day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(year, month - 1, day);
}

export function isHoliday(d: unknown, settings: IHolidaySettings | undefined): boolean {
  if (!settings) {
    return false;
  }
  const iso = toIsoDate(d);
  const monthDay = iso.slice(5);
  if (settings.custom.some((x) => x === iso || x === monthDay)) {
    return true;
  }
  if (!settings.days.length) {
    return false;
  }
  const easter = easterSunday(Number(iso.slice(0, 4)));
  return settings.days.some((key) => {
    const rule = RULES[key];
    return typeof rule === 'number' ? toIsoDate(addDays(easter, rule)) === iso : rule === monthDay;
  });
}

export function workdayOptions(settings: IHolidaySettings | undefined): IWorkdayOptions {
  return { isHoliday: (d) => isHoliday(d, settings) };
}

/** Liest die Eingabe des Designers (ein Datum pro Zeile oder mit Komma getrennt). */
export function parseCustomDays(text: string): { days: string[]; invalid: string[] } {
  const days: string[] = [];
  const invalid: string[] = [];
  text
    .split(/[\n,;]+/)
    .map((x) => x.trim())
    .filter(Boolean)
    .forEach((x) => {
      const m = /^(?:(\d{4})-)?(\d{2})-(\d{2})$/.exec(x);
      // Schaltjahr als Prüfjahr, damit 02-29 als jährlicher Tag gilt.
      const d = m ? new Date(Number(m[1] || 2000), Number(m[2]) - 1, Number(m[3])) : undefined;
      (m && d && d.getMonth() === Number(m[2]) - 1 && d.getDate() === Number(m[3]) ? days : invalid).push(x);
    });
  return { days, invalid };
}
