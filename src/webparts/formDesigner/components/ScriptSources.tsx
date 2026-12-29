import * as React from 'react';
import { DefaultButton, IconButton, Link, MessageBar, MessageBarType, Stack, Text, TextField } from '@fluentui/react';
import { checkScriptSource, describeCheck, IScriptSource, listTrustedHosts, TrustedPolicies } from '../../../common/scriptPolicy';
import { getTrustedPolicies } from '../../../common/scriptLoader';
import styles from './FormDesigner.module.scss';
import { t } from '../../../common/i18n';

export interface IScriptSourcesProps {
  sources: IScriptSource[];
  onChange: (sources: IScriptSource[]) => void;
}

/** Verwaltet externe Skript-Dateien und zeigt, ob sie im Tenant erlaubt sind. */
export const ScriptSources: React.FC<IScriptSourcesProps> = (p) => {
  const [trusted, setTrusted] = React.useState<TrustedPolicies | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [showList, setShowList] = React.useState<boolean>(false);
  const alive = React.useRef<boolean>(true);

  const load = (refresh: boolean): void => {
    setError('');
    getTrustedPolicies(refresh)
      .then((x) => alive.current && setTrusted(x))
      .catch((e: Error) => alive.current && setError(e.message));
  };

  React.useEffect(() => {
    alive.current = true;
    load(false);
    return () => {
      alive.current = false;
    };
  }, []);

  const set = (i: number, patch: Partial<IScriptSource>): void => p.onChange(p.sources.map((s, idx) => (idx === i ? { ...s, ...patch } : s)));
  const hosts = trusted ? listTrustedHosts(trusted) : [];

  return (
    <section className={styles.panel} style={{ marginTop: 16 }} aria-label={t('Skript-Quellen')}>
      <p className={styles.panelTitle}>{t('Skript-Quellen')}</p>
      <span className={styles.hint}>
        {t('Externe .js-Dateien, die vor dem Formular-Skript geladen werden. Erlaubt sind Dateien aus dem eigenen Tenant und Quellen, die im SharePoint Admin Center unter «Erweitert › Skriptquellen» freigegeben sind.')}
      </span>
      <Stack tokens={{ childrenGap: 12 }} styles={{ root: { marginTop: 12 } }}>
        {p.sources.map((s, i) => {
          const check = checkScriptSource(s.url, window.location.origin, trusted || []);
          const pending = check.reason === 'untrusted' && !trusted && !error;
          return (
            <Stack key={i} horizontal wrap verticalAlign="start" tokens={{ childrenGap: 8 }}>
              <Stack.Item grow={3} styles={{ root: { minWidth: 260 } }}>
                <TextField
                  label={t('URL der Skript-Datei')}
                  placeholder="/sites/service/SiteAssets/lib.js"
                  value={s.url}
                  onChange={(_, v) => set(i, { url: v || '' })}
                  description={pending ? t('Wird geprüft …') : check.ok ? describeCheck(check) : undefined}
                  errorMessage={pending || check.ok ? undefined : describeCheck(check)}
                />
              </Stack.Item>
              <Stack.Item grow={1} styles={{ root: { minWidth: 160 } }}>
                <TextField label={t('Globaler Name (optional)')} placeholder="dayjs" value={s.globalName || ''} onChange={(_, v) => set(i, { globalName: v || '' })} description={s.globalName ? `form.libs.${s.globalName}` : undefined} />
              </Stack.Item>
              <IconButton iconProps={{ iconName: 'Delete' }} ariaLabel={t('Skript-Quelle entfernen')} title={t('Skript-Quelle entfernen')} onClick={() => p.onChange(p.sources.filter((_, idx) => idx !== i))} styles={{ root: { marginTop: 29 } }} />
            </Stack>
          );
        })}
        <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 16 }}>
          <DefaultButton text={t('Skript-Quelle hinzufügen')} iconProps={{ iconName: 'Add' }} onClick={() => p.onChange(p.sources.concat([{ url: '' }]))} />
          <Link onClick={() => setShowList(!showList)} aria-expanded={showList}>
            {t('Freigegebene Quellen des Tenants anzeigen')}
          </Link>
          <Link onClick={() => load(true)}>{t('Neu einlesen')}</Link>
        </div>
        {(error || (trusted && !trusted.length)) && (
          <MessageBar messageBarType={MessageBarType.warning}>
            {t('Die freigegebenen Skriptquellen konnten nicht gelesen werden. Bis dahin sind nur Dateien aus dem eigenen Tenant erlaubt.')} {error}
          </MessageBar>
        )}
        {showList && hosts.length > 0 && (
          <div>
            <Text variant="small" block>{t('Aus der Content Security Policy dieser Seite (inkl. Standardquellen von Microsoft):')}</Text>
            <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
              {hosts.map((h) => (
                <li key={h}>
                  <code>{h}</code>
                </li>
              ))}
            </ul>
          </div>
        )}
      </Stack>
    </section>
  );
};
