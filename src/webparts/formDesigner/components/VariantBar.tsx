import * as React from 'react';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, Dropdown, ITag, Label, MessageBar, MessageBarType, PrimaryButton, Stack, TagPicker, Text, TextField } from '@fluentui/react';
import { FormMode, IAudienceGroup, IFormDefinition, IFormVariant, newId } from '../../../common/model';
import { SpService } from '../../../common/spService';
import { audienceKey, FORM_PARAM, suggestKey, validateVariants } from '../../../common/variants';
import styles from './FormDesigner.module.scss';
import { subtextBelow } from '../../../common/theme';
import { t } from '../../../common/i18n';

export interface IVariantBarProps {
  sp: SpService;
  root: IFormDefinition;
  /** Leer = Standardformular. */
  variantId: string;
  onSwitch: (id: string) => void;
  /** «switchTo» wechselt gleichzeitig zum angegebenen Formular (leer = Standard). */
  onChange: (root: IFormDefinition, switchTo?: string) => void;
}

interface IGroupTag extends ITag {
  group: IAudienceGroup;
}

const MODES: FormMode[] = ['new', 'edit', 'display'];

function toTag(group: IAudienceGroup): IGroupTag {
  return { key: audienceKey(group), name: `${group.title} (${group.type === 'entra' ? 'Entra ID' : 'SharePoint'})`, group };
}

/** Auswahl und Verwaltung weiterer Formulare desselben Inhaltstyps. */
export const VariantBar: React.FC<IVariantBarProps> = (p) => {
  const variants = p.root.variants || [];
  const [edited, setEdited] = React.useState<IFormVariant | undefined>(undefined);
  const [isNew, setIsNew] = React.useState<boolean>(false);
  const [keyTouched, setKeyTouched] = React.useState<boolean>(false);
  const [searchError, setSearchError] = React.useState<string>('');
  const current = variants.filter((v) => v.id === p.variantId)[0];
  const index = current ? variants.indexOf(current) : -1;
  const modeLabel: Record<FormMode, string> = { new: t('Neu'), edit: t('Bearbeiten'), display: t('Anzeigen') };

  const create = (): void => {
    // Kopie des aktuell bearbeiteten Formulars als Ausgangslage.
    const source: IFormDefinition = { ...(current ? current.definition : p.root), variants: undefined };
    const name = t('Weiteres Formular');
    setIsNew(true);
    setKeyTouched(false);
    setSearchError('');
    setEdited({ id: newId('form'), name, key: suggestKey(name, variants.map((v) => v.key)), modes: ['new'], audience: [], definition: JSON.parse(JSON.stringify(source)) as IFormDefinition });
  };

  const move = (delta: number): void => {
    const next = variants.slice();
    const [item] = next.splice(index, 1);
    next.splice(index + delta, 0, item);
    p.onChange({ ...p.root, variants: next });
  };

  const applied = (v: IFormVariant): IFormVariant[] => (isNew ? variants.concat([v]) : variants.map((x) => (x.id === v.id ? v : x)));
  const error = edited ? validateVariants(applied(edited)) : '';

  const search = async (filter: string, selected?: ITag[]): Promise<ITag[]> => {
    if (filter.trim().length < 2) {
      return [];
    }
    try {
      setSearchError('');
      const taken = (selected || []).map((s) => s.key);
      return (await p.sp.searchGroups(filter)).map(toTag).filter((x) => taken.indexOf(x.key) < 0);
    } catch (e) {
      setSearchError((e as Error).message);
      return [];
    }
  };

  return (
    <div className={styles.toolbar}>
      <Dropdown
        label={t('Formular')}
        selectedKey={current ? current.id : ''}
        options={[{ key: '', text: t('Standardformular') }].concat(variants.map((v) => ({ key: v.id, text: v.name })))}
        styles={{ root: { minWidth: 220 } }}
        onChange={(_, o) => o && p.onSwitch(String(o.key))}
      />
      <DefaultButton text={t('Weiteres Formular')} iconProps={{ iconName: 'Add' }} onClick={create} />
      {current && (
        <>
          <DefaultButton
            text={t('Einstellungen und Zielgruppe')}
            iconProps={{ iconName: 'People' }}
            onClick={() => {
              setIsNew(false);
              setKeyTouched(true);
              setSearchError('');
              setEdited(current);
            }}
          />
          <DefaultButton iconProps={{ iconName: 'Up' }} ariaLabel={t('Höhere Priorität')} title={t('Höhere Priorität')} disabled={index <= 0} onClick={() => move(-1)} styles={{ root: { minWidth: 32, padding: 0 } }} />
          <DefaultButton iconProps={{ iconName: 'Down' }} ariaLabel={t('Tiefere Priorität')} title={t('Tiefere Priorität')} disabled={index >= variants.length - 1} onClick={() => move(1)} styles={{ root: { minWidth: 32, padding: 0 } }} />
          <Text variant="small">
            {FORM_PARAM}={current.key} · {current.modes.map((m) => modeLabel[m]).join(', ')} · {current.audience.length ? current.audience.map((g) => g.title).join(', ') : t('nur per Link')}
          </Text>
        </>
      )}

      {edited && (
        <Dialog hidden={false} minWidth={520} onDismiss={() => setEdited(undefined)} dialogContentProps={{ type: DialogType.normal, title: isNew ? t('Weiteres Formular') : t('Einstellungen und Zielgruppe') }} modalProps={{ isBlocking: true }}>
          <Stack tokens={{ childrenGap: 12 }}>
            {isNew && <Text>{t('Das neue Formular startet als Kopie von «{0}» und lässt sich danach unabhängig gestalten.', current ? current.name : t('Standardformular'))}</Text>}
            <TextField
              label={t('Name')}
              value={edited.name}
              onChange={(_, v) => {
                const name = v || '';
                setEdited({ ...edited, name, key: keyTouched ? edited.key : suggestKey(name, variants.map((x) => x.key)) });
              }}
            />
            <TextField
              label={t('Schlüssel für den Aufruf')}
              prefix={`${FORM_PARAM}=`}
              value={edited.key}
              onChange={(_, v) => {
                setKeyTouched(true);
                setEdited({ ...edited, key: (v || '').trim() });
              }}
            />
            <div>
              <Label>{t('Gilt für')}</Label>
              <Stack horizontal tokens={{ childrenGap: 20 }} role="group" aria-label={t('Gilt für')}>
                {MODES.map((m) => (
                  <Checkbox key={m} label={modeLabel[m]} checked={edited.modes.indexOf(m) >= 0} onChange={(_, c) => setEdited({ ...edited, modes: MODES.filter((x) => (x === m ? !!c : edited.modes.indexOf(x) >= 0)) })} />
                ))}
              </Stack>
            </div>
            <div>
              <Label htmlFor="fd-audience">{t('Zielgruppe (Gruppen)')}</Label>
              <TagPicker
                inputProps={{ id: 'fd-audience', placeholder: t('Gruppe suchen') }}
                selectedItems={edited.audience.map(toTag)}
                onResolveSuggestions={search}
                resolveDelay={300}
                pickerSuggestionsProps={{ noResultsFoundText: t('Keine Gruppen gefunden'), loadingText: t('Suche …') }}
                onChange={(items) => setEdited({ ...edited, audience: ((items || []) as IGroupTag[]).map((x) => x.group) })}
              />
              <Text variant="small" styles={subtextBelow}>
                {t('Mitglieder dieser Gruppen sehen das Formular automatisch. Passen mehrere, gewinnt das oberste. Ohne Zielgruppe öffnet es sich nur über einen Link mit dem Schlüssel.')}
              </Text>
            </div>
            <MessageBar messageBarType={MessageBarType.info}>{t('Ausgeblendete Felder sind kein Zugriffsschutz: Die Werte bleiben in Listenansichten und über die API lesbar.')}</MessageBar>
            {searchError && <MessageBar messageBarType={MessageBarType.error}>{searchError}</MessageBar>}
            {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
          </Stack>
          <DialogFooter>
            {!isNew && (
              <DefaultButton
                text={t('Formular löschen')}
                iconProps={{ iconName: 'Delete' }}
                onClick={() => {
                  p.onChange({ ...p.root, variants: variants.filter((v) => v.id !== edited.id) }, '');
                  setEdited(undefined);
                }}
              />
            )}
            <DefaultButton text={t('Abbrechen')} onClick={() => setEdited(undefined)} />
            <PrimaryButton
              text={isNew ? t('Erstellen') : t('Übernehmen')}
              disabled={!!error}
              onClick={() => {
                p.onChange({ ...p.root, variants: applied(edited) }, edited.id);
                setEdited(undefined);
              }}
            />
          </DialogFooter>
        </Dialog>
      )}
    </div>
  );
};
