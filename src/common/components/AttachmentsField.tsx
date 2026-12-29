import * as React from 'react';
import { DefaultButton, IconButton, Link, Stack, Text } from '@fluentui/react';
import { FieldValue, IAttachmentValue } from '../spTypes';
import { errorText } from '../theme';
import { t } from '../i18n';

export interface IAttachmentsFieldProps {
  label: string;
  value: FieldValue;
  readOnly?: boolean;
  disabled?: boolean;
  onChange: (value: FieldValue) => void;
}

/** In SharePoint nicht erlaubte Zeichen in Dateinamen. */
const INVALID_NAME = /["*:<>?/\\|]/;

/** Anlagen anzeigen, hinzufügen und zum Löschen vormerken. Geschrieben wird erst beim Speichern. */
export const AttachmentsField: React.FC<IAttachmentsFieldProps> = (p) => {
  const input = React.useRef<HTMLInputElement>(null);
  const [error, setError] = React.useState<string>('');
  const all: IAttachmentValue[] = Array.isArray(p.value) ? (p.value as IAttachmentValue[]) : [];
  const visible = all.filter((a) => !a.deleted);

  const add = (files: File[]): void => {
    const next = all.slice();
    const rejected: string[] = [];
    files.forEach((file) => {
      const exists = next.some((a) => !a.deleted && a.name.toLowerCase() === file.name.toLowerCase());
      if (exists || !file.size || INVALID_NAME.test(file.name)) {
        rejected.push(file.name);
      } else {
        next.push({ name: file.name, file });
      }
    });
    setError(rejected.length ? t('Nicht hinzugefügt (leer, bereits vorhanden oder ungültiger Name): {0}', rejected.join(', ')) : '');
    p.onChange(next);
  };

  const remove = (item: IAttachmentValue): void => {
    p.onChange(item.url ? all.map((a) => (a === item ? { ...a, deleted: true } : a)) : all.filter((a) => a !== item));
  };

  return (
    <Stack tokens={{ childrenGap: 6 }}>
      {visible.length > 0 && (
        <ul aria-label={p.label} style={{ listStyle: 'none', margin: 0, padding: 0 }}>
          {visible.map((a) => (
            <li key={a.name} style={{ display: 'flex', alignItems: 'center', gap: 8, minHeight: 32 }}>
              {a.url ? (
                <Link href={encodeURI(a.url).replace(/#/g, '%23')} target="_blank" rel="noopener noreferrer">
                  {a.name}
                </Link>
              ) : (
                <Text>{a.name}</Text>
              )}
              {!p.readOnly && <IconButton iconProps={{ iconName: 'Delete' }} disabled={p.disabled} title={t('{0} entfernen', a.name)} ariaLabel={t('{0} entfernen', a.name)} onClick={() => remove(a)} />}
            </li>
          ))}
        </ul>
      )}
      {p.readOnly && !visible.length && <Text>–</Text>}
      {!p.readOnly && (
        <>
          <input
            ref={input}
            type="file"
            multiple
            aria-label={p.label}
            style={{ display: 'none' }}
            onChange={(e) => {
              const files = Array.prototype.slice.call(e.target.files || []) as File[];
              e.target.value = '';
              add(files);
            }}
          />
          <DefaultButton text={t('Datei hinzufügen')} iconProps={{ iconName: 'Attach' }} disabled={p.disabled} onClick={() => input.current && input.current.click()} styles={{ root: { alignSelf: 'flex-start' } }} />
        </>
      )}
      {error && (
        <Text variant="small" styles={errorText} role="alert">
          {error}
        </Text>
      )}
    </Stack>
  );
};
